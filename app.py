import copy
import math
import os
import re
import statistics
import tempfile
import unicodedata
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent
TEMPLATE = BASE / 'data' / 'template.xlsx'
SECTIONS = ['状态准备', '待客之道', '建立联系', '发掘线索', '展示体验', '达成交易', '建立长远联系']
ALIASES = {'发掘线索': ('发掘线索', '发觉线索')}
PI = {'非常愿意': 5, '比较愿意': 4, '中立': 3, '中立(无明确倾向)': 3, '中立（无明确倾向）': 3, '比较不愿意': 2, '非常不愿意': 1}

class ValidationError(ValueError):
    def __init__(self, errors):
        self.errors = list(errors)
        super().__init__('\n'.join(self.errors))


def clean(v):
    if v is None:
        return ''
    text = str(v).translate({0x200B: None, 0xFEFF: None, 0x3000: 32, 0xA0: 32})
    text = ''.join(unicodedata.normalize('NFKC', c) if '\uff01' <= c <= '\uff5e' else c for c in text)
    return ' '.join(text.split()).replace('其它', '其他')


def header(v):
    return ''.join(clean(v).split())


def save_workbook(book, destination, sources=()):
    target = Path(destination).resolve()
    for source in sources:
        if source and (target == Path(source).resolve() or
                       (target.exists() and Path(source).exists() and target.samefile(source))):
            raise ValueError('请选择新的文件名，避免覆盖输入文件。')
    with tempfile.NamedTemporaryFile(dir=target.parent, suffix='.xlsx', delete=False) as pending:
        staging = Path(pending.name)
    try:
        book.save(staging)
        os.replace(staging, target)
    finally:
        staging.unlink(missing_ok=True)

def header_values(sheet):
    # Excel may report a huge used range for formatting alone; use real header cells.
    cells={col:cell.value for (row,col),cell in sheet._cells.items() if row==1 and cell.value is not None and cell.value!=''}
    last=max(cells,default=0)
    return [cells.get(col) for col in range(1,last+1)]

def populated_rows(sheet, min_row=2, column=None):
    # Iterating to sheet.max_row can materialize millions of empty formatted cells.
    return sorted({row for (row,col),cell in sheet._cells.items()
                   if row>=min_row and (column is None or col==column) and cell.value is not None and cell.value!=''})

def row_values(sheet,row,width):
    return [sheet.cell(row,col).value for col in range(1,width+1)]

def rate(value):
    if value is None or isinstance(value, bool): return None
    try:
        if isinstance(value, str):
            value = clean(value)
            if not value: return None
            n = float(value[:-1]) / 100 if value.endswith('%') else float(value)
        else: n = float(value)
        if not math.isfinite(n): return None
        if 1 < n <= 100: n /= 100
        return n if 0 <= n <= 1 else None
    except (ValueError, TypeError): return None

def mean(values):
    values = [v for v in values if v is not None]
    return statistics.mean(values) if values else None

def rounded(n):
    return Decimal(str(n)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)

def new_total_rate(value):
    if value is None: return None
    return float((Decimal(str(value))*100).quantize(Decimal('1'), rounding=ROUND_HALF_UP)/100)

def ranks(values):
    order = sorted(range(len(values)), key=values.__getitem__)
    out = [0.0] * len(values)
    i = 0
    while i < len(order):
        j = i + 1
        while j < len(order) and values[order[j]] == values[order[i]]: j += 1
        for k in order[i:j]: out[k] = (i + 1 + j) / 2
        i = j
    return out

def corr(x, y):
    mx, my = mean(x), mean(y)
    dx, dy = [v-mx for v in x], [v-my for v in y]
    denom = math.sqrt(sum(v*v for v in dx) * sum(v*v for v in dy))
    if not denom: return None
    return max(-1.0, min(1.0, sum(a*b for a,b in zip(dx,dy))/denom))

def correlations(records, section):
    pairs = [(r[section], r['pi']) for r in records if r[section] is not None and r['pi'] is not None]
    if len(pairs) < 3: return len(pairs), None, None, '有效配对少于3条'
    x, y = map(list, zip(*pairs))
    p = corr(x,y)
    if p is None: return len(pairs), None, None, '环节得分或PI赋分没有变化'
    return len(pairs), p, corr(ranks(x), ranks(y)), ''

def find_fields(sheet):
    headers = [header(value) for value in header_values(sheet)]
    def one(label, matches, required=True):
        indexes = [i for i,h in enumerate(headers) if matches(h)]
        if len(indexes) > 1: raise ValueError(f'字段“{label}”匹配到多列，请检查表头。')
        if not indexes and required: raise ValueError(f'缺少字段：{label}')
        return indexes[0] if indexes else None
    fields = {'score': one('总得分率', lambda h: h in ('总得分率', '总分得分率', '总得分率_标准')),
              'area': one('区域', lambda h: h in ('区域', '大区', '所属区域')),
              'period': one('轮次', lambda h: h in ('轮次', '月份', '期间'), False),
              'store': next((headers.index(h) for h in ('门店编号', '店铺编号', '门店代码', '店铺代码', '门店名称', '店铺名称') if h in headers), None),
              'pi': one('C1购买意愿', lambda h: bool(re.match(r'^C1(?![-\d])', h, re.I)) and '得分' not in h and '总分' not in h, False)}
    for section in SECTIONS:
        names = ALIASES.get(section, (section,))
        fields[section] = one(section+'得分率', lambda h: any(h.startswith(n) for n in names) and ('得分率' in h), False)
    return fields

def load_data(path, threshold, selected_period=None):
    book = openpyxl.load_workbook(path, data_only=True)
    matches = []
    for s in book.worksheets:
        try: matches.append((s, find_fields(s)))
        except ValueError: pass
    if len(matches) != 1: raise ValueError('未能唯一识别数据源工作表。请确保只有一张表同时包含“总得分率”和“区域”表头。')
    sheet, fields = matches[0]
    width=len(header_values(sheet))
    data = [(row,row_values(sheet,row,width)) for row in populated_rows(sheet)]
    periods = sorted({clean(row[fields['period']]) for _,row in data if fields['period'] is not None and clean(row[fields['period']])})
    if len(periods) > 1 and selected_period is None: return {'periods': periods}
    if selected_period and selected_period not in periods: raise ValueError('所选月份不在源数据中。')
    warnings, records, excluded = [], [], 0
    for idx, row in data:
        if selected_period and clean(row[fields['period']]) != selected_period: continue
        store = clean(row[fields['store']]) if fields['store'] is not None else ''
        location = f'第 {idx} 行' + (f'（{store}）' if store else '')
        score = new_total_rate(rate(row[fields['score']]))
        if score is None:
            warnings.append(f'{location}：总得分率缺失或无效，无法判定，已排除'); continue
        if Decimal(str(score)) >= Decimal(str(threshold)) / Decimal(100):
            excluded += 1
            warnings.append(f'{location}：总得分率 {score:.2%}，不低于所选门槛，已排除')
            continue
        area = clean(row[fields['area']])
        if not area: warnings.append(f'{location}：区域缺失，不参与区域统计')
        pival = clean(row[fields['pi']]) if fields['pi'] is not None else ''
        pv = PI.get(pival)
        if pv is None: warnings.append(f'{location}：C1购买意愿缺失或无法识别，PI相关性不采用该记录')
        rec = {'row': idx, 'area': area, 'score': score, 'pi': pv}
        for section in SECTIONS:
            col = fields[section]
            rec[section] = rate(row[col]) if col is not None else None
            if col is not None and rec[section] is None: warnings.append(f'{location}：{section}得分率缺失或无效')
        records.append(rec)
    for section in SECTIONS:
        if fields[section] is None: warnings.append(f'缺少“{section}得分率”字段，对应结果留空')
    if fields['pi'] is None: warnings.append('缺少 C1 购买意愿字段，PI相关性留空')
    return {'book':book, 'sheet':sheet, 'fields':fields, 'records':records, 'excluded':excluded, 'warnings':warnings, 'periods':periods, 'selected_period':selected_period or (periods[0] if len(periods)==1 else ''),
            'input_path':path if isinstance(path,(str,Path)) else None}

def copy_cell(src, dst, copy_value=True):
    if copy_value: dst.value = src.value
    if src.has_style:
        dst.font = copy.copy(src.font); dst.fill = copy.copy(src.fill); dst.border = copy.copy(src.border)
        dst.alignment = copy.copy(src.alignment); dst.number_format = src.number_format; dst.protection = copy.copy(src.protection)

def copy_rows(src, dst, first, last, at, maxcol):
    delta = at-first
    for r in range(first,last+1):
        dst.row_dimensions[r+delta].height = src.row_dimensions[r].height
        for col in range(1,maxcol+1):
            c = src.cell(r,col)
            if c.__class__.__name__ != 'MergedCell': copy_cell(c,dst.cell(r+delta,col))
    for m in src.merged_cells.ranges:
        if first <= m.min_row and m.max_row <= last and m.max_col <= maxcol:
            dst.merge_cells(start_row=m.min_row+delta,end_row=m.max_row+delta,start_column=m.min_col,end_column=m.max_col)

def clear_range(s, r1, r2, c1, c2):
    for row in s.iter_rows(min_row=r1,max_row=r2,min_col=c1,max_col=c2):
        for c in row:
            if c.__class__.__name__ != 'MergedCell': c.value = None


def text_width(value):
    return sum(2 if unicodedata.east_asian_width(char) in ('F','W','A') else 1 for char in value)


def fit_labels(sheet, columns, first_row=1, grow_rows=True):
    """Give long dynamic labels room, while retaining template alignment and styling."""
    merged_anchors={(area.min_row,area.min_col) for area in sheet.merged_cells.ranges}
    for column in columns:
        letter=get_column_letter(column)
        dimension=sheet.column_dimensions[letter]
        cells=[cell for (row,col),cell in sheet._cells.items()
               if col==column and row>=first_row and isinstance(cell.value,str) and cell.data_type!='f'
               and (row,col) not in merged_anchors]
        if not cells: continue
        needed=max(text_width(cell.value)+3 for cell in cells)
        dimension.width=max(dimension.width,min(56,needed))
        for cell in cells:
            if text_width(cell.value)+3<=dimension.width: continue
            alignment=copy.copy(cell.alignment)
            if grow_rows:
                alignment.wrap_text=True
                height=16*math.ceil((text_width(cell.value)+3)/max(1,dimension.width-3))
                row=sheet.row_dimensions[cell.row]
                row.height=min(409,max(row.height or 15,height))
            else:
                alignment.wrap_text=False
                alignment.shrink_to_fit=True
            cell.alignment=alignment


def write_warning(sheet, row, message, last_col):
    sheet.merge_cells(start_row=row,start_column=1,end_row=row,end_column=last_col)
    cell=sheet.cell(row,1,message)
    cell.alignment=Alignment(wrap_text=True,vertical='top')
    width=sum(sheet.column_dimensions[get_column_letter(i)].width for i in range(1,last_col+1))
    sheet.row_dimensions[row].height=min(409,max(18,18*math.ceil(text_width(message)/max(10,width-8))))

def ordered(groups, key):
    def rounded_mean(values):
        numbers=[Decimal(str(v)) for v in values if v is not None]
        return float((sum(numbers)/len(numbers)).quantize(Decimal('0.01'),rounding=ROUND_HALF_UP)) if numbers else None
    vals = [(area, rounded_mean([r[key] for r in rows])) for area,rows in groups.items()]
    return sorted(vals, key=lambda item: (item[1] is None, rounded(item[1]) if item[1] is not None else 0, item[0]))

def write_rank(sheet, top, col, groups, key, loss_only=False):
    if loss_only:
        rows=[]
        for area,records in groups.items():
            numbers=[Decimal(str(record[key])) for record in records if record[key] is not None]
            loss=float((Decimal(1)-sum(numbers)/len(numbers)).quantize(Decimal('0.01'),rounding=ROUND_HALF_UP)) if numbers else None
            rows.append((area,loss))
        rows.sort(key=lambda item:(item[1] is None,-item[1] if item[1] is not None else 0,item[0]))
    else: rows = ordered(groups, key)
    last = None; rank = 0
    for i,(area,value) in enumerate(rows):
        r = top+i
        if value is not None:
            rr = rounded(value)
            if loss_only and rr == 0:
                sheet.cell(r,col,'-')
            else:
                if rr != last: rank = i+1; last = rr
                sheet.cell(r,col,rank)
            sheet.cell(r,col+2,value)
            if not loss_only:
                numbers=[Decimal(str(record[key])) for record in groups[area] if record[key] is not None]
                loss=(Decimal(1)-sum(numbers)/len(numbers)).quantize(Decimal('0.01'),rounding=ROUND_HALF_UP)
                sheet.cell(r,col+3,float(loss))
        sheet.cell(r,col+1,area)

def shrink_rank_table(sheet, template, top, col, count, source_header, source_data):
    sheet.unmerge_cells(start_row=top,start_column=col,end_row=top,end_column=col+3)
    sheet.merge_cells(start_row=top,start_column=col,end_row=top,end_column=col+2)
    header=sheet.cell(top+1,col+2)
    header.value='失分率'; header._style=copy.copy(template.cell(source_header,col+3)._style)
    for row in range(top+2,top+2+count):
        sheet.cell(row,col+2)._style=copy.copy(template.cell(source_data,col+3)._style)
    for row in range(top,top+2+count):
        cell=sheet.cell(row,col+3); cell.value=None; cell._style=None

def generate(data, threshold, destination=None):
    wb = openpyxl.load_workbook(TEMPLATE)
    template27, template12 = wb['2-7'], wb['12-18']
    out27 = wb.create_sheet('结果2-7'); out12 = wb.create_sheet('结果12-18')
    for src,dst in [(template27,out27),(template12,out12)]:
        for key, dim in src.column_dimensions.items(): dst.column_dimensions[key].width = dim.width
        dst.sheet_view.showGridLines = src.sheet_view.showGridLines
    records = data['records']
    helper = wb.create_sheet('计算数据')
    helper.sheet_state = 'hidden'
    helper.append(['源表行号','区域','总得分率',*SECTIONS,'PI赋分'])
    for rec in records: helper.append([rec['row'],rec['area'],rec['score'],*[rec[s] for s in SECTIONS],rec['pi']])
    last = max(2, len(records)+1)
    def average_formula(column):
        return f"=ROUND(AVERAGE('计算数据'!{column}2:{column}{last}),2)"
    def area_formula(column, area_cell):
        criteria = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({area_cell},"~","~~"),"*","~*"),"?","~?")'
        return f"=ROUND(AVERAGEIF('计算数据'!$B$2:$B${last},{criteria},'计算数据'!${column}$2:${column}${last}),2)"
    groups = defaultdict(list)
    for rec in records:
        if rec['area']: groups[rec['area']].append(rec)
    areas = sorted(groups)
    n = len(areas)
    # The top 24 rows have a fixed structure. Clear all historical figures.
    copy_rows(template27,out27,1,24,1,14)
    for cell, label in {'B9':'当月数量','C9':'当月占比','D9':'上月数量','E9':'上月占比'}.items(): out27[cell]=label
    clear_range(out27,3,7,2,6); clear_range(out27,3,8,9,10); clear_range(out27,3,8,13,14)
    clear_range(out27,10,10,10,10); clear_range(out27,10,10,14,14)
    clear_range(out27,10,12,2,5); clear_range(out27,16,23,2,5)
    values = [mean([r['score'] for r in records])] + [mean([r[k] for r in records]) for k in SECTIONS]
    for row,v in enumerate(values,16):
        if v is not None:
            out27.cell(row,3,average_formula(get_column_letter(row-13))); out27.cell(row,4,f'=1-C{row}')
    copy_rows(template27,out27,25,26,25,14)
    for cell, label in {'B26':'当月总分','C26':'上月总分','H26':'当月总分','I26':'当月低分门店总分'}.items(): out27[cell]=label
    for i,area in enumerate(areas):
        row = 27+i; copy_rows(template27,out27,27,27,row,14)
        clear_range(out27,row,row,1,14)
        out27.cell(row,1,area); out27.cell(row,7,area)
        v = mean([r['score'] for r in groups[area]])
        if v is not None: out27.cell(row,9,area_formula('C',f'G{row}'))
    nextrow = 27+n+2
    copy_rows(template27,out27,33,34,nextrow,14)
    out27.cell(nextrow,1,f'低分门店各区域占比（<{threshold:g}%）')
    for i,area in enumerate(areas):
        row=nextrow+2+i; copy_rows(template27,out27,35,35,row,14); clear_range(out27,row,row,1,14)
        out27.cell(row,1,area)
        criteria=f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(A{row},"~","~~"),"*","~*"),"?","~?")'
        out27.cell(row,2,f"=COUNTIF('计算数据'!$B$2:$B${last},{criteria})")
    if not records: out27['A13']='当月无低分门店'
    copy_rows(template12,out12,1,2,1,19)
    count = max(n,len(SECTIONS))
    for i in range(count):
        r = 3+i
        copy_rows(template12,out12,3,3,r,19); clear_range(out12,r,r,1,19)
        if i >= n:
            for c in range(1,5):
                cell=out12.cell(r,c); cell.value=None; cell._style=None
        if i >= len(SECTIONS):
            for c in range(6,9):
                cell=out12.cell(r,c); cell.value=None; cell._style=None
    write_rank(out12,3,1,groups,'score')
    for i,section in enumerate(SECTIONS):
        r=3+i; out12.cell(r,6,section); v=mean([x[section] for x in records])
        if v is not None:
            column=get_column_letter(i+4)
            out12.cell(r,7,average_formula(column))
            out12.cell(r,8,f"=ROUND(1-AVERAGE('计算数据'!{column}2:{column}{last}),2)")
    top=3+count+2
    copy_rows(template12,out12,12,13,top,19)
    for i in range(n):
        copy_rows(template12,out12,14,14,top+2+i,19); clear_range(out12,top+2+i,top+2+i,1,19)
    for col,section in zip((1,6,11,16),SECTIONS[:4]):
        write_rank(out12,top+2,col,groups,section,loss_only=True)
        shrink_rank_table(out12,template12,top,col,n,13,14)
    top2=top+2+n+2
    copy_rows(template12,out12,19,20,top2,19)
    for i in range(n):
        copy_rows(template12,out12,21,21,top2+2+i,19); clear_range(out12,top2+2+i,top2+2+i,1,19)
    for col,section in zip((1,6,11),SECTIONS[4:]):
        write_rank(out12,top2+2,col,groups,section,loss_only=True)
        shrink_rank_table(out12,template12,top2,col,n,20,21)
    # Keep source data as displayed input values, independent of external formulas.
    wb.remove(wb['<70低分门店']); wb.remove(template27); wb.remove(template12)
    raw=wb.create_sheet('源数据',0); source=data['sheet']
    meaningful={1,*populated_rows(source)}
    last_data_col=max((c.column for c in source._cells.values() if c.row in meaningful and c.value is not None and c.value!=''),default=1)
    for c in list(source._cells.values()):
        if c.row in meaningful and c.column<=last_data_col and c.__class__.__name__!='MergedCell' and (c.value is not None or c.has_style):
            copy_cell(c,raw.cell(c.row,c.column))
    for key,dim in source.column_dimensions.items(): raw.column_dimensions[key].width = dim.width
    last_data_row=max(meaningful)
    for m in source.merged_cells.ranges:
        if m.max_row<=last_data_row and m.max_col<=last_data_col: raw.merge_cells(str(m))
    out27.title='2-7'; out12.title='12-18'
    pi=wb.create_sheet('PI相关性分析')
    pi.append(['低分门店七大环节与PI赋分相关性分析'])
    pi.merge_cells('A1:E1')
    pi.append(['环节名称','皮尔逊相关系数（Pearson）','斯皮尔曼相关系数（Spearman）','有效配对数','无法计算原因'])
    green=PatternFill('solid',fgColor='A9DC8C'); light_green=PatternFill('solid',fgColor='DAF2D0'); heading=Font(name='微软雅黑',bold=True,color='000000')
    thin=Side(style='thin',color='B8C9A3')
    for row in pi.iter_rows(min_row=1,max_row=2,min_col=1,max_col=5):
        for c in row: c.fill=green if c.row==1 else light_green; c.font=heading; c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
    for section in SECTIONS:
        count,p,s,reason=correlations(records,section); pi.append([section,p,s,count,reason])
    for row in pi.iter_rows(min_row=2,max_row=9,min_col=1,max_col=5):
        for c in row:
            c.border=Border(left=thin,right=thin,top=thin,bottom=thin)
            if c.row>2: c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
            if c.column in (2,3) and c.row>2: c.number_format='0.00'
    for col,width in zip('ABCDE',(22,28,30,16,32)): pi.column_dimensions[col].width=width
    pi.row_dimensions[1].height=24; pi.row_dimensions[2].height=35
    pi['A11']=f'筛选条件：总得分率 < {threshold:g}%；期间：{data["selected_period"] or "未指定"}；有效低分记录：{len(records)}'
    pi.merge_cells('A11:E11'); pi['A12']='相关性基于每条记录的环节得分率与同一记录的 C1 赋分；不代表因果关系。'; pi.merge_cells('A12:E12')
    pi['A14']='数据检查提示'
    for i,warning in enumerate(data['warnings'],15):
        write_warning(pi,i,warning,5)
    fit_labels(out12,(2,7,12,17),3)
    if not data['warnings']: pi['A15']='无异常提示'
    wb.calculation = openpyxl.workbook.properties.CalcProperties(calcMode='auto',fullCalcOnLoad=True,forceFullCalc=True)
    if destination is not None:
        save_workbook(wb, destination, (data.get('input_path'),))
    return wb

class App(tk.Tk):
    def __init__(self):
        super().__init__(); self.title('低分门店数据自动整理'); self.geometry('650x370'); self.resizable(False,False)
        self.path=tk.StringVar(); self.threshold=tk.StringVar(value='')
        frame=ttk.Frame(self,padding=24); frame.pack(fill='both',expand=True)
        ttk.Label(frame,text='低分门店数据自动整理',font=('Microsoft YaHei',16,'bold')).pack(anchor='w',pady=(0,16))
        ttk.Label(frame,text='选择数据源 Excel 文件').pack(anchor='w')
        row=ttk.Frame(frame); row.pack(fill='x',pady=(5,16)); ttk.Entry(row,textvariable=self.path).pack(side='left',fill='x',expand=True); ttk.Button(row,text='选择文件',command=self.choose).pack(side='left',padx=(8,0))
        ttk.Label(frame,text='开始整理前，请选择低分门店判定标准（严格小于）').pack(anchor='w')
        row=ttk.Frame(frame); row.pack(fill='x',pady=8)
        for val in ('70','80'): ttk.Radiobutton(row,text=f'< {val} 分',variable=self.threshold,value=val).pack(side='left',padx=(0,15))
        ttk.Radiobutton(row,text='自定义',variable=self.threshold,value='custom').pack(side='left'); self.custom=ttk.Entry(row,width=8); self.custom.pack(side='left',padx=8); ttk.Label(row,text='分').pack(side='left')
        ttk.Label(frame,text='生成前会提示异常数据，原始文件不会被修改。',foreground='#555555').pack(anchor='w',pady=(12,18))
        ttk.Button(frame,text='检查数据并生成',command=self.run).pack(anchor='w')
    def choose(self):
        p=filedialog.askopenfilename(title='选择数据源',filetypes=[('Excel 工作簿','*.xlsx')]);
        if p: self.path.set(p)
    def run(self):
        try:
            path=self.path.get().strip()
            if not path: raise ValueError('请先选择数据源文件。')
            if not self.threshold.get(): raise ValueError('请先选择低分门店判定标准。')
            threshold=float(self.custom.get() if self.threshold.get()=='custom' else self.threshold.get())
            if not math.isfinite(threshold) or not 0 < threshold <= 100: raise ValueError('门槛应大于 0 且不超过 100。')
            data=load_data(path,threshold)
            if 'records' not in data:
                choice=simpledialog.askstring('选择期间','发现多个期间，请输入其中一个完整名称：\n'+'\n'.join(data['periods']),parent=self)
                if choice is None: return
                data=load_data(path,threshold,choice.strip())
            warnings=data['warnings']; text=f'低分记录：{len(data["records"])} 条\n不符合门槛已排除：{data["excluded"]} 条\n异常提示：{len(warnings)} 条'
            if warnings:
                text+='\n\n'+'\n'.join(warnings[:20])
                if len(warnings)>20: text+=f'\n……还有 {len(warnings)-20} 条，完整提示将写入输出文件。'
            if not messagebox.askyesno('请核对数据',text+'\n\n是否继续生成？',parent=self): return
            dest=filedialog.asksaveasfilename(title='保存结果',defaultextension='.xlsx',initialfile='低分门店整理结果.xlsx',filetypes=[('Excel 工作簿','*.xlsx')])
            if not dest: return
            if Path(path).resolve()==Path(dest).resolve(): raise ValueError('请选择其他文件名，避免覆盖源数据。')
            generate(data,threshold,dest)
            messagebox.showinfo('完成',f'已生成：\n{dest}',parent=self)
        except Exception as e: messagebox.showerror('无法完成',str(e),parent=self)

if __name__=='__main__': App().mainloop()
