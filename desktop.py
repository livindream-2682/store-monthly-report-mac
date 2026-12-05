"""Configuration, quarter suggestions and native Windows file drops."""
import ctypes
import json
import os
import queue
from pathlib import Path
import tempfile

import openpyxl

import app
import report


def config_paths():
    if os.getenv('APPDATA'):
        yield Path(os.environ['APPDATA']) / '门店月度数据整理' / 'config.json'
    yield Path.home() / '.门店月度数据整理' / 'config.json'


def load_config():
    for path in config_paths():
        try:
            data = json.loads(path.read_text(encoding='utf-8'))
            if isinstance(data, dict):
                return {k: v for k, v in data.items() if isinstance(v, str)}
        except (OSError, ValueError):
            continue
    return {}


def save_config(config):
    for path in config_paths():
        pending = None
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            with tempfile.NamedTemporaryFile(dir=path.parent, encoding='utf-8', mode='w', delete=False) as stream:
                pending = Path(stream.name)
                json.dump(config, stream, ensure_ascii=False)
            pending.replace(path)
            return
        except OSError:
            continue
        finally:
            if pending:
                try:
                    pending.unlink(missing_ok=True)
                except OSError:
                    pass


def consecutive(months):
    return len(months) == 3 and all(1 <= m <= 12 for m in months) and all(
        right == left % 12 + 1 for left, right in zip(months, months[1:]))


def suggest_quarter(month, previous=None):
    if not month:
        return None
    if previous:
        try:
            book = openpyxl.load_workbook(previous, read_only=True, data_only=True)
            try:
                values = [report.parse_month(app.clean(row[0])) for row in
                          book['季度'].iter_rows(min_row=3, max_row=5, max_col=1, values_only=True)]
                if all(values) and consecutive(values) and month in values:
                    return values
            finally:
                book.close()
        except Exception:
            # Preview is optional. Full validation reports unreadable files.
            pass
    start = ((month - 1) // 3) * 3 + 1
    return list(range(start, start + 3))


def preview_month(path):
    book = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        sheets = [book['所有门店']] if '所有门店' in book else book.worksheets
        candidates = []
        for sheet in sheets:
            sheet.reset_dimensions()
            headers = [app.header(value) for value in next(sheet.values, ())]
            columns = [i for i, h in enumerate(headers, 1) if h in ('轮次', '月份', '期间')]
            if len(columns) == 1 and {'总得分率','总分得分率','总得分率_标准'}.intersection(headers):
                candidates.append((sheet, columns[0]))
        if len(candidates) == 1:
            sheet, column = candidates[0]
            for (value,) in sheet.iter_rows(min_row=2,min_col=column,max_col=column,values_only=True):
                month = report.parse_month(app.clean(value))
                if month:
                    return month
    finally:
        book.close()


class WindowsDrop:
    def __init__(self, window, callback):
        from ctypes import wintypes

        self.events = queue.SimpleQueue()
        self.window = window
        self.callback = callback
        self.closed = False
        user = ctypes.WinDLL('user32', use_last_error=True)
        shell = ctypes.WinDLL('shell32', use_last_error=True)
        hwnd = wintypes.HWND
        lresult = ctypes.c_ssize_t
        proc_type = ctypes.WINFUNCTYPE(lresult, hwnd, wintypes.UINT,
                                       wintypes.WPARAM, wintypes.LPARAM)
        user.GetAncestor.argtypes = [hwnd, wintypes.UINT]
        user.GetAncestor.restype = hwnd
        user.GetCursorPos.argtypes = [ctypes.POINTER(wintypes.POINT)]
        user.GetCursorPos.restype = wintypes.BOOL
        setter = user.SetWindowLongPtrW if ctypes.sizeof(ctypes.c_void_p) == 8 else user.SetWindowLongW
        setter.argtypes = [hwnd, ctypes.c_int, ctypes.c_void_p]
        setter.restype = ctypes.c_void_p
        user.CallWindowProcW.argtypes = [ctypes.c_void_p, hwnd, wintypes.UINT,
                                         wintypes.WPARAM, wintypes.LPARAM]
        user.CallWindowProcW.restype = lresult
        shell.DragAcceptFiles.argtypes = [hwnd, wintypes.BOOL]
        shell.DragAcceptFiles.restype = None
        shell.DragQueryFileW.argtypes = [ctypes.c_void_p, wintypes.UINT,
                                         wintypes.LPWSTR, wintypes.UINT]
        shell.DragQueryFileW.restype = wintypes.UINT
        shell.DragFinish.argtypes = [ctypes.c_void_p]
        shell.DragFinish.restype = None

        window.update_idletasks()
        child_hwnd = window.winfo_id()
        self.hwnd = user.GetAncestor(child_hwnd, 2) or child_hwnd
        self.user, self.shell, self.setter = user, shell, setter

        @proc_type
        def receive(handle, message, wparam, lparam):
            if message != 0x0233:
                return user.CallWindowProcW(self.original, handle, message, wparam, lparam)
            try:
                files = []
                drop = ctypes.c_void_p(wparam)
                count = shell.DragQueryFileW(drop, 0xFFFFFFFF, None, 0)
                for index in range(count):
                    size = shell.DragQueryFileW(drop, index, None, 0)
                    buffer = ctypes.create_unicode_buffer(size + 1)
                    if shell.DragQueryFileW(drop, index, buffer, size + 1):
                        files.append(buffer.value)
                point = wintypes.POINT()
                if user.GetCursorPos(ctypes.byref(point)):
                    self.events.put((files, point.x, point.y))
            except Exception:
                pass
            finally:
                try:
                    shell.DragFinish(drop)
                except Exception:
                    pass
            return 0

        self.receive = receive
        self.original = setter(self.hwnd, -4, ctypes.cast(receive, ctypes.c_void_p))
        if not self.original:
            raise OSError('Unable to register file drop handler')
        try:
            shell.DragAcceptFiles(self.hwnd, True)
        except Exception:
            try:
                setter(self.hwnd, -4, self.original)
            except Exception:
                pass
            raise

    def drain(self):
        """Deliver queued drops on the Tk thread."""
        while not self.closed:
            try:
                files, x, y = self.events.get_nowait()
            except queue.Empty:
                break
            try:
                widget = self.window.winfo_containing(x, y)
                self.callback(files, widget)
            except Exception:
                continue

    def close(self):
        if self.closed:
            return
        self.closed = True
        try:
            self.shell.DragAcceptFiles(self.hwnd, False)
        except Exception:
            pass
        try:
            self.setter(self.hwnd, -4, self.original)
        except Exception:
            pass
