import math
import csv
import os
import queue
import subprocess
import sys
import threading
import zipfile
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

import openpyxl
import app
import desktop
import report
import comparison


class Application(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('门店月度数据自动整理')
        self.geometry('780x760'); self.resizable(False,False)
        self.configure(bg='#F3F6FA')
        self.font='PingFang SC' if sys.platform=='darwin' else 'Microsoft YaHei UI'
        style=ttk.Style(self)
        try: style.theme_use('clam')
        except tk.TclError: pass
        style.configure('.',font=(self.font,10),background='#F3F6FA',foreground='#0F172A')
        style.configure('TFrame',background='#F3F6FA')
        style.configure('Card.TFrame',background='#FFFFFF',relief='solid',borderwidth=1,bordercolor='#E2E8F0')
        style.configure('CardInner.TFrame',background='#FFFFFF',relief='flat',borderwidth=0)
        style.configure('Card.TLabel',background='#FFFFFF',foreground='#0F172A')
        style.configure('Card.TRadiobutton',background='#FFFFFF',foreground='#0F172A')
        style.configure('Muted.TLabel',background='#FFFFFF',foreground='#64748B')
        style.configure('Title.TLabel',background='#F3F6FA',foreground='#0F172A',font=(self.font,18,'bold'))
        style.configure('Primary.TButton',font=(self.font,11,'bold'),foreground='white',background='#2563EB',padding=(16,9))
        style.map('Primary.TButton',background=[('active','#1D4ED8'),('disabled','#93C5FD')])
        style.configure('Horizontal.TProgressbar',background='#2563EB',troughcolor='#DBEAFE',borderwidth=0)
        self.current=tk.StringVar(); self.previous=tk.StringVar(); self.threshold=tk.StringVar(value='')
        self.months=tk.StringVar(); self.status=tk.StringVar(value='准备就绪')
        self.results=queue.SimpleQueue(); self.busy=False; self.settings=desktop.load_config()
        self.file_entries={}; self.preview_revision=0; self.month_revision=0; self.manual_months=False; self.drop=None
        root=ttk.Frame(self,padding=20); root.pack(fill='both',expand=True)
        ttk.Label(root,text='门店月度数据自动整理',style='Title.TLabel').pack(anchor='w')
        ttk.Label(root,text='自动校验并生成全店、低分清单、月度/季度及跨月对比报告 · 源文件只读不修改',foreground='#64748B').pack(anchor='w',pady=(2,12))
        self.file_card=ttk.Frame(root,style='Card.TFrame',padding=14); self.file_card.pack(fill='x',pady=(0,10))
        ttk.Label(self.file_card,text='① 数据文件导入',font=(self.font,11,'bold'),style='Card.TLabel').pack(anchor='w',pady=(0,6))
        self.file_row(self.file_card,'当月全店数据（必选）',self.current)
        self.file_row(self.file_card,'上月完整报告（可选，用于月度/季度对比）',self.previous)
        self.settings_card=ttk.Frame(root,style='Card.TFrame',padding=14); self.settings_card.pack(fill='x',pady=(0,10))
        ttk.Label(self.settings_card,text='② 统计口径与季度设置',font=(self.font,11,'bold'),style='Card.TLabel').pack(anchor='w',pady=(0,6))
        line=ttk.Frame(self.settings_card,style='CardInner.TFrame'); line.pack(fill='x')
        ttk.Label(line,text='低分标准',style='Card.TLabel').pack(side='left',padx=(0,8))
        for val in ('70','80'): ttk.Radiobutton(line,text=f'< {val} 分',variable=self.threshold,value=val,style='Card.TRadiobutton',command=self.threshold_changed).pack(side='left',padx=(0,10))
        ttk.Radiobutton(line,text='自定义',variable=self.threshold,value='custom',style='Card.TRadiobutton',command=self.threshold_changed).pack(side='left')
        self.custom=ttk.Entry(line,width=6); self.custom.pack(side='left',padx=(6,3))
        ttk.Label(line,text='分 · 按新总得分率严格小于',style='Muted.TLabel').pack(side='left')
        self.threshold.set(self.settings.get('threshold','')); self.custom.insert(0,self.settings.get('custom',''))
        self.months.set(self.settings.get('months',''))
        monthline=ttk.Frame(self.settings_card,style='CardInner.TFrame'); monthline.pack(fill='x',pady=(8,0))
        ttk.Label(monthline,text='本季度连续三个月',style='Card.TLabel').pack(side='left')
        ttk.Entry(monthline,textvariable=self.months,width=16).pack(side='left',padx=8)
        self.quarter_hint=ttk.Label(monthline,text='示例：7,8,9',style='Muted.TLabel'); self.quarter_hint.pack(side='left')
        self.months.trace_add('write',self.months_changed); self.threshold_changed()
        self.actions_card=ttk.Frame(root,style='Card.TFrame',padding=14); self.actions_card.pack(fill='both',expand=True)
        ttk.Label(self.actions_card,text='③ 执行进度与结果',font=(self.font,11,'bold'),style='Card.TLabel').pack(anchor='w',pady=(0,8))
        self.run_button=ttk.Button(self.actions_card,text='检查并生成报告',style='Primary.TButton',command=self.run); self.run_button.pack(fill='x')
        self.progress=ttk.Progressbar(self.actions_card,mode='determinate',maximum=5); self.progress.pack(fill='x',pady=(12,6))
        steps=ttk.Frame(self.actions_card,style='CardInner.TFrame'); steps.pack(fill='x')
        self.step_names=('1 当月检查','2 上月检查','3 跨月匹配','4 生成工作表','5 保存报告')
        self.step_labels=[]
        for text in self.step_names:
            label=ttk.Label(steps,text=text,style='Muted.TLabel'); label.pack(side='left',expand=True); self.step_labels.append(label)
        ttk.Label(self.actions_card,textvariable=self.status,style='Muted.TLabel').pack(anchor='w',pady=(8,0))
        self.result_bar=tk.Frame(self.actions_card,bg='#ECFDF5',highlightthickness=1,highlightbackground='#A7F3D0',padx=10,pady=8)
        self.result_text=tk.Label(self.result_bar,text='',bg='#ECFDF5',fg='#15803D',font=(self.font,10,'bold'),anchor='w')
        self.result_text.pack(fill='x',pady=(0,6))
        actions=tk.Frame(self.result_bar,bg='#ECFDF5'); actions.pack(anchor='w')
        self.open_report_button=ttk.Button(actions,text='打开报告'); self.open_report_button.pack(side='left',padx=(0,8))
        self.open_folder_button=ttk.Button(actions,text='打开所在文件夹'); self.open_folder_button.pack(side='left')
        self._poll_id=self.after(100,self.poll_results); self.protocol('WM_DELETE_WINDOW',self.close)
        self.center_window()
        if sys.platform=='win32': self.after_idle(self.enable_drop)

    def center_window(self):
        self.update_idletasks()
        w=max(self.winfo_width(),self.winfo_reqwidth())
        h=max(self.winfo_height(),self.winfo_reqheight()+16)
        self.geometry(f'{w}x{h}+{(self.winfo_screenwidth()-w)//2}+{max(0,(self.winfo_screenheight()-h)//2)}')

    def file_row(self,root,label,var):
        block=ttk.Frame(root,style='CardInner.TFrame'); block.pack(fill='x',pady=(0,6))
        heading=ttk.Label(block,text=label,style='Card.TLabel'); heading.grid(row=0,column=0,sticky='w',pady=(2,3))
        zone=tk.Frame(block,bg='#F8FAFC',highlightthickness=1,highlightbackground='#E2E8F0')
        zone.grid(row=1,column=0,sticky='nsew',padx=(0,8))
        display=tk.Label(zone,text='拖入 .xlsx 文件到此处，或点击右侧选择',bg='#F8FAFC',fg='#64748B',font=(self.font,9),anchor='w',justify='left',wraplength=540)
        display.pack(fill='x',anchor='w',padx=10,pady=10)
        buttons=ttk.Frame(block,style='CardInner.TFrame'); buttons.grid(row=1,column=1,sticky='n')
        ttk.Button(buttons,text='选择文件',command=lambda:self.choose(var)).pack(fill='x')
        clear=ttk.Button(buttons,text='清空',command=lambda:self.clear_file(var)); clear.pack(fill='x',pady=(4,0))
        setattr(self,'clear_current' if var is self.current else 'clear_previous',clear)
        block.columnconfigure(0,weight=1)
        for widget in (block,heading,zone,display,buttons,*buttons.winfo_children()):
            self.file_entries[str(widget)]=var
        var.trace_add('write',lambda *_:self.refresh_file_card(var,zone,display))
        self.refresh_file_card(var,zone,display)

    def refresh_file_card(self,var,zone,display):
        path=var.get().strip(); selected=bool(path)
        bg='#EFF6FF' if selected else '#F8FAFC'
        zone.configure(bg=bg,highlightbackground='#93C5FD' if selected else '#E2E8F0')
        display.configure(bg=bg,fg='#0F172A' if selected else '#64748B',
                          text=(Path(path).name+'  ·  '+path if selected else '拖入 .xlsx 文件到此处，或点击右侧选择'))
        getattr(self,'clear_current' if var is self.current else 'clear_previous').state(['!disabled'] if selected else ['disabled'])

    def clear_file(self,var):
        if self.busy:return
        var.set(''); self.manual_months=False; self.preview_files=None; self.remember(); self.request_preview()

    def threshold_changed(self):
        self.custom.configure(state='normal' if self.threshold.get()=='custom' else 'disabled')
        self.remember()
    def choose(self,var):
        if self.busy: return
        path=filedialog.askopenfilename(title='选择 Excel 文件',initialdir=self.settings.get('open_dir'),filetypes=[('Excel 工作簿','*.xlsx')])
        if path:
            self.assign_file(var,path)
            self.request_preview()

    def remember(self):
        self.settings.update(threshold=self.threshold.get(),custom=self.custom.get(),months=self.months.get())
        desktop.save_config(self.settings)

    def close(self):
        poll_id=getattr(self,'_poll_id',None)
        if poll_id is not None:
            try: self.after_cancel(poll_id)
            except Exception: pass
            self._poll_id=None
        if self.drop:
            try: self.drop.close()
            except Exception: pass
        try: self.remember()
        except Exception: pass
        try: self.quit()
        except Exception: pass
        self.destroy()

    def enable_drop(self):
        try: self.drop=desktop.WindowsDrop(self,self.dropped)
        except Exception: pass  # The file picker remains available.

    def assign_file(self,var,path):
        if var is self.current and path!=var.get():
            self.manual_months=False
        var.set(path)
        self.settings['open_dir']=str(Path(path).parent)
        self.remember()

    def dropped(self,paths,widget):
        if self.busy: return
        paths=[path for path in paths if Path(path).suffix.lower()=='.xlsx']
        if not paths: return
        slot=self.file_entries.get(str(widget),self.current if not self.current.get() or len(paths)>1 else self.previous)
        self.assign_file(slot,paths[0])
        if len(paths)>1 and slot is self.current:
            self.assign_file(self.previous,paths[1])
        self.request_preview()

    def months_changed(self,*_):
        self.month_revision+=1
        self.manual_months=bool(self.months.get().strip())
        if hasattr(self,'quarter_hint'):
            self.quarter_hint.configure(text='已手动修改' if self.manual_months else '自动识别中…')

    def set_months(self,months):
        if months:
            self.months.set(','.join(map(str,months)))
            self.manual_months=False
            self.remember()

    def request_preview(self):
        current=self.current.get().strip()
        previous=self.previous.get().strip()
        files=(current,previous)
        if self.busy or not current or files==getattr(self,'preview_files',None): return
        self.preview_files=files
        self.preview_revision+=1
        revision=self.preview_revision
        edit=self.month_revision
        def job():
            try: return desktop.suggest_quarter(desktop.preview_month(current),previous)
            except Exception: return None
        def done(months):
            if revision==self.preview_revision and not self.busy and edit==self.month_revision and not self.manual_months:
                self.set_months(months)
                if hasattr(self,'quarter_hint'):
                    self.quarter_hint.configure(text='自动识别：沿用上月季度' if previous and months else '自动识别：自然季度' if months else '无法识别季度')
        self.submit(job,done)

    def submit(self,job,callback,status=None):
        if status: self.status.set(status)
        def work():
            try: self.results.put((callback,job(),None))
            except Exception as error: self.results.put((callback,None,error))
        threading.Thread(target=work,daemon=True).start()

    def poll_results(self):
        if self.drop:
            try:
                self.drop.drain()
            except Exception:
                # Dropping files is optional; keep the regular UI poll alive.
                pass
        try:
            while True:
                callback,result,error=self.results.get_nowait()
                if error is not None:
                    self.finish('已停止，请检查提示。')
                    self.show_error(error)
                else:
                    try: callback(result)
                    except Exception as exc:
                        self.finish('已停止，请检查提示。')
                        self.show_error(exc)
        except queue.Empty: pass
        self._poll_id=self.after(100,self.poll_results)

    def finish(self,status='准备就绪'):
        self.busy=False; self.run_button.configure(text='检查并生成报告'); self.run_button.state(['!disabled']); self.status.set(status)

    def stage(self,number):
        labels=['读取并检查当月数据','读取上月报告','跨月低分门店匹配','生成报告工作表','保存报告']
        self.progress['value']=number-1
        for index,label in enumerate(self.step_labels,1):
            if index < number: label.configure(text=f'✓ {label.cget("text").split(" ",1)[-1]}',foreground='#15803D',font=(self.font,9,'bold'))
            elif index == number: label.configure(foreground='#2563EB',font=(self.font,9,'bold'))
            else: label.configure(foreground='#94A3B8',font=(self.font,9))
        self.status.set(f'{number}/5 {labels[number-1]}')

    def show_error(self,error):
        if not isinstance(error,app.ValidationError):
            messagebox.showerror('已停止生成',str(error),parent=self)
            return
        dialog=tk.Toplevel(self)
        dialog.title(f'已停止生成 · 共 {len(error.errors)} 项错误')
        dialog.transient(self)
        dialog.geometry('700x420')
        dialog.configure(bg='#F3F6FA')
        content='\n'.join(f'{i}. {line}' for i,line in enumerate(error.errors,1))
        body=scrolledtext.ScrolledText(dialog,wrap='word',padx=10,pady=10)
        body.pack(fill='both',expand=True,padx=12,pady=12)
        body.insert('1.0',content); body.configure(state='disabled')
        buttons=ttk.Frame(dialog,padding=(12,0,12,12)); buttons.pack(fill='x')
        def copy_errors():
            self.clipboard_clear(); self.clipboard_append(content)
        def export_errors():
            name=filedialog.asksaveasfilename(parent=dialog,title='导出错误清单',
                defaultextension='.txt',filetypes=[('文本文件','*.txt'),('CSV 文件','*.csv')])
            if not name: return
            try:
                path=Path(name)
                if path.suffix.lower() not in ('.txt','.csv'):
                    raise ValueError('文件扩展名须为 .txt 或 .csv。')
                for var in (self.current,self.previous):
                    source=Path(var.get())
                    if var.get() and path.exists() and source.exists() and path.samefile(source):
                        raise ValueError('请选择不同的文件，避免覆盖源文件。')
                if path.suffix.lower()=='.csv':
                    with path.open('w',encoding='utf-8-sig',newline='') as stream:
                        writer=csv.writer(stream)
                        writer.writerow(['序号','错误'])
                        writer.writerows(enumerate(error.errors,1))
                else: path.write_text(content,encoding='utf-8')
            except (OSError,ValueError) as exc:
                messagebox.showerror('导出失败',str(exc),parent=dialog)
        ttk.Button(buttons,text='复制全部错误',command=copy_errors).pack(side='left',padx=(0,8))
        ttk.Button(buttons,text='导出错误清单（.txt/.csv）',command=export_errors).pack(side='left')
        ttk.Button(buttons,text='关闭',command=dialog.destroy).pack(side='right')
        dialog.bind('<Escape>',lambda _:dialog.destroy())
        dialog.lift(); dialog.focus_force()
        self.center_dialog(dialog)

    def select_option(self,title,choices):
        dialog=tk.Toplevel(self)
        dialog.title(title); dialog.transient(self)
        frame=ttk.Frame(dialog,padding=14); frame.pack(fill='both',expand=True)
        selection=ttk.Combobox(frame,values=choices,state='readonly',width=50)
        selection.current(0); selection.pack(fill='x',pady=(0,10))
        result=[]
        def accept():
            result.append(selection.get()); dialog.destroy()
        ttk.Button(frame,text='确定',command=accept).pack(side='left')
        ttk.Button(frame,text='取消',command=dialog.destroy).pack(side='right')
        dialog.bind('<Return>',lambda _:accept())
        dialog.bind('<Escape>',lambda _:dialog.destroy())
        selection.focus_set()
        dialog.geometry('520x130')
        self.center_dialog(dialog)
        self.wait_window(dialog)
        return result[0] if result else None

    def center_dialog(self,dialog):
        dialog.update_idletasks()
        x=self.winfo_rootx()+(self.winfo_width()-dialog.winfo_width())//2
        y=self.winfo_rooty()+(self.winfo_height()-dialog.winfo_height())//2
        dialog.geometry(f'+{max(0,x)}+{max(0,y)}')

    def read_stage(self,kind,selected=None):
        ctx=self.context; is_previous=(kind=='previous'); path=ctx[kind]
        self.stage(2 if is_previous else 1)
        def read():
            try: return report.read_input(path,ctx['threshold'],selected,previous=is_previous)
            except (ValueError,OSError,openpyxl.utils.exceptions.InvalidFileException,zipfile.BadZipFile) as error:
                return {'errors':getattr(error,'errors',[str(error)])}
        self.submit(read,lambda result:self.read_done(kind,result))

    def read_done(self,kind,result):
        if 'errors' in result:
            label='当月数据' if kind=='current' else '上月报告'
            self.context['errors'].extend(f'{label} · {error}' for error in result['errors'])
        elif 'all_records' not in result:
            selected=self.select_option('选择期间',result['periods'])
            if selected is None: self.finish(); return
            self.read_stage(kind,selected); return
        else:
            self.context['data' if kind=='current' else 'prev']=result
        if kind=='current' and self.context['previous']:
            self.read_stage('previous'); return
        if kind=='current': self.context['prev']=None
        if self.context['errors']: raise app.ValidationError(self.context['errors'])
        self.compare_stage()

    def compare_stage(self,selected=None):
        ctx=self.context
        self.stage(3)
        def check():
            quarter=desktop.suggest_quarter(report.parse_month(ctx['data']['selected_period']),ctx['previous'])
            return comparison.prepare(ctx['data'],ctx['prev'],selected),quarter
        self.submit(check,self.compare_done)

    def compare_done(self,result):
        compare,quarter=result
        if 'choices' in compare:
            selected=self.select_option('选择上月低分门店表',compare['choices'])
            if selected is None: self.finish(); return
            self.compare_stage(selected.strip()); return
        ctx=self.context; data=ctx['data']; prev=ctx['prev']; threshold=ctx['threshold']
        if not self.manual_months: self.set_months(quarter)
        ctx['months']=self.valid_months()
        if report.parse_month(data['selected_period']) not in ctx['months']:
            raise ValueError('当月轮次的月份不属于所选季度，请修改季度月份。')
        message=f'当月：{data["selected_period"]}\n全店记录：{len(data["all_records"])} 条\n低分记录：{len(data["records"])} 条\n低分标准：< {threshold:g} 分'
        message+='\n上月：'+(prev['selected_period'] if prev else '未上传，相关历史数据留空')
        if prev:
            message+=f'\n上月低分门店：{len(compare["cohort"])} 家；当月匹配：{len(compare["paired"])} 家'
            if compare['warnings']: message+=f'\n对比数据核查提示：{len(compare["warnings"])} 项，详见生成表底部。'
        self.status.set('数据检查完成，等待确认。')
        if not messagebox.askyesno('检查完成',message+'\n\n是否生成报告？',parent=self): self.finish(); return
        dest=filedialog.asksaveasfilename(title='保存报告',initialdir=self.settings.get('save_dir'),defaultextension='.xlsx',initialfile='门店月度整理报告.xlsx',filetypes=[('Excel 工作簿','*.xlsx')])
        if not dest: self.finish(); return
        forbidden=[Path(ctx['current']).resolve()]+([Path(ctx['previous']).resolve()] if ctx['previous'] else [])
        if Path(dest).resolve() in forbidden: raise ValueError('请选择新的文件名，避免覆盖输入文件。')
        self.settings['save_dir']=str(Path(dest).parent)
        self.remember()
        self.stage(4)
        self.submit(lambda:report.generate(data,prev,threshold,ctx['months'],dest,compare,
                    progress=lambda n:self.results.put((lambda stage:self.stage(stage),n,None))),
                    lambda _:self.generated(dest))

    def generated(self,dest):
        self.finish('报告已生成。')
        self.progress['value']=5
        for label in self.step_labels:
            label.configure(text=f'✓ {label.cget("text").split(" ",1)[-1]}',foreground='#15803D',font=(self.font,9,'bold'))
        def open_path(path):
            try:
                if sys.platform=='win32': os.startfile(path)
                else: subprocess.Popen(['open' if sys.platform=='darwin' else 'xdg-open',path])
            except OSError as error:
                messagebox.showerror('打开失败',str(error),parent=self)
        self.result_text.configure(text='✓ 报告已保存：'+Path(dest).name)
        self.open_report_button.configure(command=lambda:open_path(dest))
        self.open_folder_button.configure(command=lambda:open_path(str(Path(dest).parent)))
        self.result_bar.pack(fill='x',pady=(8,0))
        self.update_idletasks()
        req_h=self.winfo_reqheight()+16
        if req_h>self.winfo_height():
            self.geometry(f'{self.winfo_width()}x{req_h}')
        dialog=tk.Toplevel(self)
        dialog.title('生成完成'); dialog.transient(self); dialog.configure(bg='#F3F6FA'); dialog.resizable(False,False)
        box=ttk.Frame(dialog,padding=18); box.pack(fill='both',expand=True)
        ttk.Label(box,text='✓ 报告已生成并保存',font=(self.font,12,'bold'),foreground='#15803D').pack(anchor='w')
        ttk.Label(box,text=str(dest),wraplength=500,foreground='#334155').pack(anchor='w',pady=(6,14))
        btn_row=ttk.Frame(box); btn_row.pack(fill='x')
        ttk.Button(btn_row,text='打开报告',style='Primary.TButton',command=lambda:open_path(dest)).pack(side='left',padx=(0,8))
        ttk.Button(btn_row,text='打开所在文件夹',command=lambda:open_path(str(Path(dest).parent))).pack(side='left')
        ttk.Button(btn_row,text='关闭',command=dialog.destroy).pack(side='right')
        dialog.bind('<Escape>',lambda _:dialog.destroy())
        dialog.lift(); dialog.focus_force()
        self.center_dialog(dialog)

    def valid_months(self):
        try: months=[int(x) for x in app.clean(self.months.get()).replace('，',',').split(',')]
        except ValueError: months=[]
        if not desktop.consecutive(months):
            raise ValueError('季度月份须为按时间顺序排列的连续三个月，例如 7,8,9。')
        return months

    def run(self):
        if self.busy: return
        try:
            current=self.current.get().strip(); previous=self.previous.get().strip()
            if not current: raise ValueError('请选择当月全店数据文件。')
            if not self.threshold.get(): raise ValueError('请选择低分门店判定标准。')
            threshold=float(self.custom.get() if self.threshold.get()=='custom' else self.threshold.get())
            if not math.isfinite(threshold) or not 0<threshold<=100: raise ValueError('门槛应大于0且不超过100。')
            if self.manual_months: self.valid_months()
            self.context={'current':current,'previous':previous,'threshold':threshold,'errors':[]}
            self.remember()
            self.result_bar.pack_forget()
            for text,label in zip(self.step_names,self.step_labels):
                label.configure(text=text,foreground='#94A3B8',font=(self.font,9))
            self.busy=True; self.run_button.configure(text='正在处理…'); self.run_button.state(['disabled']); self.read_stage('current')
        except Exception as e:
            if self.busy: self.finish('已停止，请检查提示。')
            messagebox.showerror('已停止生成',str(e),parent=self)

if __name__=='__main__':
    if len(sys.argv) in (6,7) and sys.argv[1]=='--self-check':
        data=report.read_input(sys.argv[2],float(sys.argv[4]))
        previous=report.read_input(sys.argv[6],float(sys.argv[4]),previous=True) if len(sys.argv)==7 else None
        report.generate(data,previous,float(sys.argv[4]),[int(x) for x in sys.argv[5].split(',')],sys.argv[3])
    else:
        if sys.platform=='win32':
            try:
                import ctypes
                try: ctypes.windll.shcore.SetProcessDpiAwareness(1)
                except Exception: ctypes.windll.user32.SetProcessDPIAware()
            except Exception: pass
        Application().mainloop()
