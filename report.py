"""Workbook processing for the standalone low-score report."""
import copy
import math
import re
from functools import lru_cache
import unicodedata
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter
import app

BASE = Path(__file__).resolve().parent
TEMPLATE = BASE / 'data' / 'template_v2.xlsx'
SECTIONS = app.SECTIONS
SINGLE_CHOICE = set('D1 D3 E1 E4 F1 F5 F7 G1 G3 G4 H1 H5 H6-1 H6-2 H7 I1 I5 I6 J1 J5 J6'.split())
EXTRA = {
    'E3': ['其他，请说明'], 'E7': ['其他，请说明'], 'H3': ['其他，请说明'], 'H9': ['其他，请说明'],
    'I3': ['店内其他的活动/服务/优惠等，请说明'],
    'I4': ['店内其他的活动/服务/优惠等，请说明'],
    'J2': ['其他，请说明'], 'J3': ['其他，请说明'],
}
AI_LABELS = [
    '我会主动推荐该店而不是其他店铺',
    '在被问及的情况下，我很乐意推荐该店，但是也有其他店铺体验同样良好',
    '我的购物体验尚可接受，但还没有好到可以推荐给其他人',
    '在被问及的情况下，我不会推荐其他人到访该店铺，因为我的购物体验很差',
    '我的购物体验非常差，我会主动告诉他人不要到访该店铺',
]
PI_LABELS = ['非常愿意', '比较愿意', '中立（无明确倾向）', '比较不愿意', '非常不愿意']

def norm(s):
    return re.sub(r'\s+', '', unicodedata.normalize('NFKC', app.clean(s)))

def round_rate(value):
    if value is None: return None
    return float(Decimal(str(value)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))

def mean_rate(values):
    values=[Decimal(str(value)) for value in values if value is not None]
    return float((sum(values)/len(values)).quantize(Decimal('0.01'),rounding=ROUND_HALF_UP)) if values else None

def mean_raw(values):
    values=[Decimal(str(value)) for value in values if value is not None]
    return sum(values)/len(values) if values else None

def mean_loss_rate(values):
    average=mean_raw(values)
    return round_rate(Decimal(1)-average) if average is not None else None

def adjusted_shares(counts, label):
    total=sum(counts)
    if not total: return [None]*len(counts)
    shares=[int((Decimal(n)*100/Decimal(total)).quantize(Decimal('1'),rounding=ROUND_HALF_UP)) for n in counts]
    shares[2]+=100-sum(shares)
    if shares[2]<0 or shares[2]>100:
        raise ValueError(f'{label}占比取整后无法仅通过调整中立项使合计为100%：中立项会变成{shares[2]}%，请检查数据。')
    return [n/100 for n in shares]

def ai_index(value):
    v=norm(value)
    return next((i for i,s in enumerate(AI_LABELS) if norm(s)==v), None)

def pi_index(value):
    v=norm(value)
    if v==norm('中立'): return 2
    return next((i for i,s in enumerate(PI_LABELS) if norm(s)==v), None)

@lru_cache(maxsize=1)
def report_template():
    return openpyxl.load_workbook(TEMPLATE)

def question_specs():
    wb=report_template()
    s=wb['七大环节']; result=[]
    for row in range(1,s.max_row+1):
        text=s.cell(row,1).value
        m=re.match(r'^([CDEFGHIJ]\d+(?:-\d+)?)(?=\D)',str(text or ''))
        if not m: continue
        code=m.group(1); options=[]; r=row+1
        while r<=s.max_row and app.clean(s.cell(r,1).value):
            options.append((r,str(s.cell(r,1).value).strip())); r+=1
        result.append({'code':code,'row':row,'end':r,'options':options,'extra':EXTRA.get(code,[])})
    return result

def locate_sheet(book):
    if '所有门店' in book: return book['所有门店']
    matches=[]
    for sheet in book:
        headers={app.header(value) for value in app.header_values(sheet)}
        if headers.intersection({'店铺名称','门店名称'}) and headers.intersection({'总得分率','总分得分率','总得分率_标准'}): matches.append(sheet)
    if len(matches)!=1: raise ValueError('无法唯一识别全店数据表：请提供名为“所有门店”的工作表，或确保只有一张表含店铺名称和总得分率。')
    return matches[0]

def read_input(path, threshold, period=None, previous=False):
    wb=openpyxl.load_workbook(path,data_only=True)
    try: sheet=locate_sheet(wb)
    except ValueError as error: raise app.ValidationError([str(error)]) from error
    headers=[app.header(value) for value in app.header_values(sheet)]
    errors=[]
    def find(label, candidates):
        found=[i for i,h in enumerate(headers) if candidates(h)]
        if len(found)!=1:
            reason='缺少字段' if not found else '字段重复，匹配列 '+ '、'.join(get_column_letter(i+1) for i in found)
            errors.append(f'{sheet.title} 第1行：{reason}“{label}”。')
            return None
        return found[0]
    sample_columns=[i for i,h in enumerate(headers) if h in ('样本编号','样本ID','样本编码')]
    fields={'sample':sample_columns[0] if sample_columns else None,
            'score':find('总得分率',lambda h:h in ('总得分率','总分得分率','总得分率_标准')),
            'new_score':next((i for i,h in enumerate(headers) if h=='\u65b0\u603b\u5f97\u5206\u7387'),None),
            'area':find('区域',lambda h:h in ('区域','大区','所属区域')),
            'period':find('轮次',lambda h:h in ('轮次','月份','期间')),
            'ai':find('B1推荐意愿',lambda h:bool(re.match(r'^B1(?![-\d])',h)) and '得分' not in h),
            'pi':find('C1购买意愿',lambda h:bool(re.match(r'^C1(?![-\d])',h)) and '得分' not in h)}
    fields['store_name']=find('店铺名称',lambda h:h in ('店铺名称','门店名称'))
    for section in SECTIONS:
        aliases=app.ALIASES.get(section,(section,))
        fields[section]=find(section+'总得分率',lambda h:any(h.startswith(a) for a in aliases) and '得分率' in h)
    specs=question_specs(); qfields={}
    if not previous:
        for q in specs:
            code=q['code']
            qfields[code]=find(code,lambda h:bool(re.match('^'+re.escape(code)+r'(?![\d-])',h)) and '【得分】' not in h and '【总分】' not in h)
    def value(row, column):
        return row[column] if column is not None else None
    if previous and '季度' not in wb:
        errors.append('上月报告缺少“季度”工作表。')
    raw=[]
    for row in app.populated_rows(sheet):
        values=app.row_values(sheet,row,len(headers))
        # Ignore blank/whitespace cells and stray content beyond the header range.
        if any(app.clean(cell) for cell in values):
            raw.append((row,values))
    periods=sorted({app.clean(value(r,fields['period'])) for _,r in raw if app.clean(value(r,fields['period']))})
    selected=app.clean(period) if period else periods[0] if len(periods)==1 else None
    if period and selected not in periods: errors.append(f'{sheet.title}：所选期间不存在。')
    records=[]; all_records=[]
    for index,row in raw:
        this_period=app.clean(value(row,fields['period']))
        if selected and this_period and this_period!=selected: continue
        before=len(errors)
        sample=app.clean(value(row,fields['sample'])) if fields['sample'] is not None else ''
        store_name=app.clean(value(row,fields['store_name']))
        location=f'{sheet.title} 第{index}行'+(f'（{store_name}）' if store_name else '')
        if fields['period'] is not None and not this_period: errors.append(location+'：轮次为空。')
        if fields['store_name'] is not None and not store_name: errors.append(location+'：店铺名称为空。')
        raw_score=app.rate(value(row,fields['score'])); score=app.new_total_rate(raw_score)
        if previous and fields['new_score'] is not None:
            stored=app.rate(value(row,fields['new_score']))
            if stored is None or stored != app.new_total_rate(raw_score): errors.append(location+'：新总得分率无效或与总得分率四舍五入结果不一致。')
            else: score=stored
        area=app.clean(value(row,fields['area']))
        if fields['score'] is not None and score is None: errors.append(location+'：总得分率缺失或无效。')
        if fields['area'] is not None and not area: errors.append(location+'：区域为空。')
        aival=app.clean(value(row,fields['ai'])); pival=app.clean(value(row,fields['pi']))
        ai=ai_index(aival) if aival else None; pi=pi_index(pival) if pival else None
        if aival and ai is None: errors.append(location+f'：B1推荐意愿答案无法识别：{aival}')
        if pival and pi is None: errors.append(location+f'：C1购买意愿答案无法识别：{pival}')
        rec={'row':index,'sample':sample,'store_name':store_name,'area':area,'score':score,'raw_score':raw_score,'ai_index':ai,'pi_index':pi,'pi':5-pi if pi is not None else None}
        for sec in SECTIONS:
            section_rate=app.rate(value(row,fields[sec]))
            if fields[sec] is not None and section_rate is None: errors.append(location+f'：{sec}得分率缺失或无效。')
            rec[sec]=section_rate
        low=score is not None and Decimal(str(score)) < Decimal(str(threshold))/Decimal(100)
        if low or score is None:
            for q in specs if not previous else []:
                text=app.clean(value(row,qfields[q['code']]))
                opts=[v for _,v in q['options']]+q['extra']
                known={norm(v):v for v in opts}
                vals=[x.strip() for x in re.split('[;；]',text) if app.clean(x)]
                unknown=[v for v in vals if norm(v) not in known]
                if unknown: errors.append(location+f'：{q["code"]} 答案无法对应固定选项：'+'；'.join(unknown))
                rec[q['code']]=list(dict.fromkeys(known[norm(x)] for x in vals if norm(x) in known))
                if q['code'] in SINGLE_CHOICE and len(rec[q['code']])>1:
                    errors.append(location+f'：{q["code"]} 是单选题，但该记录包含多个选项。')
        if len(errors)==before:
            all_records.append(rec)
            if low: records.append(rec)
    if fields['period'] is not None and not periods:
        errors.append(f'{sheet.title}：轮次为空，无法确定月份。')
    if errors: raise app.ValidationError(errors)
    if len(periods)>1 and not period: return {'periods':periods}
    if not all_records: raise app.ValidationError([f'{sheet.title}：所选期间没有有效数据记录。'])
    for key,label in [('ai_index','AI'),('pi_index','PI')]:
        try: adjusted_shares(count_choices(all_records,key)[0],label)
        except ValueError as error: errors.append(f'{sheet.title}：{error}')
    if errors: raise app.ValidationError(errors)
    notes=[]
    for key,label in [('ai_index','B1推荐意愿'),('pi_index','C1购买意愿')]:
        blanks=sum(r[key] is None for r in all_records)
        if blanks: notes.append(f'{label}有{blanks}条空白，未计入该题分母')
    return {'book':wb,'sheet':sheet,'fields':fields,'records':records,'all_records':all_records,'periods':periods,
            'selected_period':selected,'warnings':notes, 'excluded':len(all_records)-len(records), 'specs':specs,'input_path':path if isinstance(path,(str,Path)) else None}

def count_choices(records,key):
    counts=Counter(r[key] for r in records if r[key] is not None)
    return [counts[i] for i in range(5)],sum(counts.values())

def metrics(records,threshold):
    low=[r for r in records if Decimal(str(r['score']))<Decimal(str(threshold))/Decimal(100)]
    n=len(records); ai,na=count_choices(records,'ai_index'); pi,np=count_choices(records,'pi_index')
    ai_shares=adjusted_shares(ai,'AI'); pi_shares=adjusted_shares(pi,'PI')
    return {'n':n,'low':low,'mean':mean_rate(r['score'] for r in records),
            'lowrate':div(len(low),n),'ai':ai,'na':na,'pi':pi,'np':np,'ai_shares':ai_shares,'pi_shares':pi_shares,
            'ai_index':round_rate(ai_shares[0]-ai_shares[4]) if na else None,'pi_index':pi_shares[0] if np else None,
            'bins':[sum(Decimal(str(r['score']))<Decimal('0.60') for r in records),sum(Decimal('0.60')<=Decimal(str(r['score']))<Decimal('0.80') for r in records),sum(Decimal(str(r['score']))>=Decimal('0.80') for r in records)]}

def group(records):
    out=defaultdict(list)
    for row in records: out[row['area']].append(row)
    return out

def div(a,b):
    return float((Decimal(a)/Decimal(b)).quantize(Decimal('0.01'),rounding=ROUND_HALF_UP)) if b else None

def style_copy(src,dst):
    for key,dim in src.column_dimensions.items(): dst.column_dimensions[key].width=dim.width
    dst.sheet_view.showGridLines=src.sheet_view.showGridLines
    dst.freeze_panes=src.freeze_panes
    app.copy_rows(src,dst,1,src.max_row,1,src.max_column)

def fill_27(wb, data, prev, threshold, template):
    old=wb['2-7']; idx=wb.index(old); wb.remove(old); s=wb.create_sheet('2-7',idx)
    for k,d in template.column_dimensions.items(): s.column_dimensions[k].width=d.width
    app.copy_rows(template,s,1,24,1,14)
    app.clear_range(s,3,7,2,6); app.clear_range(s,3,8,9,10); app.clear_range(s,3,8,13,14)
    app.clear_range(s,10,10,10,10); app.clear_range(s,10,10,14,14); app.clear_range(s,10,12,2,5); app.clear_range(s,16,23,2,5)
    cur=metrics(data['all_records'],threshold); pre=metrics(prev['all_records'],threshold) if prev else None
    for row,m in ((3,cur),(4,pre)):
        if m:
            for col,v in enumerate([m['mean'],m['lowrate'],len(m['low']),m['ai_index'],m['pi_index']],2): s.cell(row,col,v)
    if pre:
        for col,key in ((5,'ai_index'),(6,'pi_index')):
            if cur[key] is not None and pre[key] is not None: s.cell(5,col,cur[key]-pre[key])
    s['A6']=f'当月低分门店<60%占比'; s['C6']=div(sum(Decimal(str(r['score']))<Decimal('0.60') for r in cur['low']),len(cur['low']))
    for i in range(5):
        s.cell(3+i,9,cur['ai'][i]); s.cell(3+i,10,cur['ai_shares'][i])
        s.cell(3+i,13,cur['pi'][i]); s.cell(3+i,14,cur['pi_shares'][i])
    s['I8']=cur['na']; s['J8']=1 if cur['na'] else None; s['M8']=cur['np']; s['N8']=1 if cur['np'] else None
    s['J10']=cur['ai_index']; s['N10']=cur['pi_index']
    for cell,label in {'B9':'当月数量','C9':'当月占比','D9':'上月数量','E9':'上月占比'}.items(): s[cell]=label
    for i in range(3):
        s.cell(10+i,2,cur['bins'][i]); s.cell(10+i,3,div(cur['bins'][i],cur['n']))
        if pre: s.cell(10+i,4,pre['bins'][i]); s.cell(10+i,5,div(pre['bins'][i],pre['n']))
    keys=['score']+SECTIONS
    for row in range(17,24):
        for col in range(1,6): s.cell(row,col).font=copy.copy(template.cell(17,col).font)
    section_gaps=[]
    for i,key in enumerate(keys,16):
        whole=mean_rate(r[key] for r in data['all_records']); low=mean_rate(r[key] for r in cur['low'])
        s.cell(i,2,whole); s.cell(i,3,low)
        if low is not None: s.cell(i,4,mean_loss_rate(r[key] for r in cur['low']))
        if whole is not None and low is not None:
            s.cell(i,5,f'=B{i}-C{i}')
            if i>16: section_gaps.append((i,Decimal(str(whole))-Decimal(str(low))))
    if section_gaps:
        cutoff=sorted((gap for _,gap in section_gaps),reverse=True)[min(1,len(section_gaps)-1)]
        for row,gap in section_gaps:
            if gap>=cutoff:
                for col in range(1,6):
                    font=copy.copy(s.cell(row,col).font); font.bold=True; font.color='FFFF0000'; s.cell(row,col).font=font
    if not cur['low']: s['A13']='当月无低分门店'
    allgroups=group(data['all_records']); lowgroups=group(cur['low']); pregroups=group(prev['all_records']) if prev else {}
    areas=sorted(set(allgroups)|set(pregroups)); n=len(areas)
    app.copy_rows(template,s,25,26,25,14)
    for cell,label in {'B26':'当月总分','C26':'上月总分','H26':'当月总分','I26':'当月低分门店总分'}.items(): s[cell]=label
    for i,area in enumerate(areas):
        r=27+i; app.copy_rows(template,s,27,27,r,14); app.clear_range(s,r,r,1,14)
        s.cell(r,1,area); s.cell(r,7,area)
        a=mean_rate(x['score'] for x in allgroups.get(area,[])); b=mean_rate(x['score'] for x in pregroups.get(area,[])); low=mean_rate(x['score'] for x in lowgroups.get(area,[]))
        s.cell(r,2,a); s.cell(r,3,b); s.cell(r,8,a); s.cell(r,9,low)
        if a is not None and b is not None: s.cell(r,4,f'=B{r}-C{r}')
    top=27+n+2; app.copy_rows(template,s,33,34,top,14); s.cell(top,1,f'低分门店各区域占比（<{threshold:g}%）')
    area_ranking=sorted(areas,key=lambda x:(-div(len(lowgroups.get(x,[])),len(allgroups.get(x,[]))) if allgroups.get(x) else 1,x))
    for i,area in enumerate(area_ranking):
        r=top+2+i; app.copy_rows(template,s,35,35,r,14); app.clear_range(s,r,r,1,14)
        total=len(allgroups.get(area,[])); low=len(lowgroups.get(area,[])); s.cell(r,1,area); s.cell(r,2,low); s.cell(r,3,total or None)
        if total: s.cell(r,4,f'=ROUND(B{r}/C{r},2)')

def low_list_band(score, total_low):
    points=int((Decimal(str(score))*100).quantize(Decimal('1'),rounding=ROUND_HALF_UP))
    if total_low>20:
        if points<40: return '<40'
    else:
        if points<60: return '<60'
    edge=min(90,(points//10)*10)
    return f'{edge}-{edge+10}'

def fill_low_list(wb, data, template):
    s=wb.create_sheet('低分门店清单',2)
    source_cols=[1,2,*range(4,18),19]
    for new,old in enumerate(source_cols,1):
        src_letter=get_column_letter(old); dst_letter=get_column_letter(new)
        s.column_dimensions[dst_letter].width=template.column_dimensions[src_letter].width
        for row in (1,2):
            src=template.cell(row,old)
            if src.__class__.__name__!='MergedCell': app.copy_cell(src,s.cell(row,new))
    s.merge_cells('A1:L1'); s.merge_cells('O1:Q1')
    total_low=len(data['records'])
    for row in range(1,max(2,total_low+2)+1): s.row_dimensions[row].height=30
    ordered=sorted(data['records'],key=lambda r:(r['score'],r['store_name'],r['row']))
    area_groups=group(ordered)
    area_order=sorted(area_groups,key=lambda area:(sum(Decimal(str(r['score'])) for r in area_groups[area])/len(area_groups[area]),area))
    by_area=[r for area in area_order for r in sorted(area_groups[area],key=lambda r:(r['score'],r['store_name'],r['row']))]
    for i,(record,area_record) in enumerate(zip(ordered,by_area),3):
        for new,old in enumerate(source_cols,1): app.copy_cell(template.cell(3,old),s.cell(i,new))
        for new,old in enumerate(source_cols[:12],1): s.cell(i,new).font=copy.copy(template.cell(30,old).font)
        score=round_rate(record['score']); band=low_list_band(score,total_low)
        vals=[i-2,record['store_name'],record['area'],score,band]+[record[x] for x in SECTIONS]
        for col,value in enumerate(vals,1): s.cell(i,col,value)
        for col,value in enumerate([area_record['area'],area_record['store_name'],round_rate(area_record['score'])],15): s.cell(i,col,value)
        if Decimal(str(score))<Decimal('0.60'):
            for col in range(1,13):
                font=copy.copy(s.cell(i,col).font); font.bold=True; font.color='FFFF0000'; s.cell(i,col).font=font
        if i-2<len(by_area) and area_record['area']!=by_area[i-2]['area']:
            for col in range(15,18):
                cell=s.cell(i,col); border=copy.copy(cell.border)
                border.bottom=openpyxl.styles.Side(style='thick',color='FFFF0000'); cell.border=border

def fill_questions(wb, data, template):
    s=wb.create_sheet('七大环节')
    for k,d in template.column_dimensions.items(): s.column_dimensions[k].width=d.width
    specs=data['specs']; by_row={q['row']:q for q in specs}; q=None; offset=0; total=len(data['records'])
    for source_row in range(1,template.max_row+1):
        if source_row in by_row:
            q=by_row[source_row]
            counts=Counter(v for r in data['records'] for v in r[q['code']])
            responses=sum(bool(r[q['code']]) for r in data['records'])
            labels=[label for _,label in q['options']]+q['extra']
            shares={label:div(counts[label],responses) for label in labels}
            if responses and q['code'] in SINGLE_CHOICE:
                points={label:100*counts[label]//responses for label in labels}
                order=sorted(labels,key=lambda label:100*counts[label]%responses,reverse=True)
                for label in order[:100-sum(points.values())]:
                    points[label]+=1
                shares={label:value/100 for label,value in points.items()}
        if q and source_row==q['end']:
            for label in q['extra']:
                offset+=1; target=source_row+offset-1
                app.copy_rows(template,s,source_row-1,source_row-1,target,3)
                s.cell(target,1,label); s.cell(target,2,counts[label]); s.cell(target,3).value=shares[label]
            target=source_row+offset; app.copy_rows(template,s,source_row,source_row,target,3)
            s.cell(target,2,responses); s.cell(target,3,div(responses,total)); q=None
            continue
        target=source_row+offset; app.copy_rows(template,s,source_row,source_row,target,3)
        if q and source_row>q['row']:
            label=str(template.cell(source_row,1).value).strip()
            s.cell(target,2,counts[label]); s.cell(target,3).value=shares[label]
    s['A1']='七大环节统计（当月低分门店）'

def parse_month(period):
    m=re.search(r'(?<!\d)(1[0-2]|0?[1-9])\s*月',period)
    return int(m.group(1)) if m else None

def fiscal(period):
    m=re.search(r'FY\s*(\d+)\s*Q\s*([1-4])',period,re.I)
    return (m.group(1),m.group(2)) if m else None

def quarter_sheet(wb, data, prev, months, threshold, template):
    s=wb.create_sheet('季度'); style_copy(template,s)
    current_month=parse_month(data['selected_period'])
    if current_month is None or current_month not in months: raise ValueError('当月轮次的月份无法识别或不属于所选季度，请检查轮次和季度月份。')
    for i,month in enumerate(months):
        s.cell(3+i,1,f'{month}月'); s.cell(9+i,1,f'{month}月'); s.cell(14,2+i,f'{month}月'); s.cell(24,2+i,f'{month}月')
        s.cell(3+i,2,None); [setattr(s.cell(9+i,c),'value',None) for c in (2,3,4)]
        for r in range(15,22): s.cell(r,2+i,None)
    for r in range(25,max(29,s.max_row+1)):
        for c in range(1,5): s.cell(r,c,None)
    history={}; area_history=defaultdict(dict)
    if prev:
        previous_month=parse_month(prev['selected_period'])
        if previous_month is None: raise ValueError('上月报告的轮次无法识别月份。')
        expected=12 if current_month==1 else current_month-1
        if previous_month!=expected: raise ValueError(f'上月报告为{previous_month}月，不是当月的上一个月份。')
        same=(previous_month in months and months.index(previous_month)<months.index(current_month))
        curfy,prevfy=fiscal(data['selected_period']),fiscal(prev['selected_period'])
        if curfy and prevfy and curfy!=prevfy: same=False
        if same:
            prior=prev['book']['季度']
            for i in range(3):
                label=app.clean(prior.cell(3+i,1).value); month=parse_month(label)
                if month in months and months.index(month)<months.index(current_month):
                    history[month]={'mean':prior.cell(3+i,2).value}
            for i in range(3):
                month=parse_month(app.clean(prior.cell(9+i,1).value))
                if month in history: history[month]['bins']=[prior.cell(9+i,c).value for c in (2,3,4)]
            for col in range(2,5):
                month=parse_month(app.clean(prior.cell(14,col).value))
                if month in history: history[month]['sections']=[prior.cell(r,col).value for r in range(15,22)]
            for col in range(2,5):
                month=parse_month(app.clean(prior.cell(24,col).value))
                if month not in history: continue
                for r in app.populated_rows(prior,min_row=25,column=1):
                    area=app.clean(prior.cell(r,1).value)
                    if area: area_history[area][month]=prior.cell(r,col).value
    m=metrics(data['all_records'],threshold)
    history[current_month]={'mean':m['mean'],'bins':[div(x,m['n']) for x in m['bins']],
                            'sections':[mean_rate(r[x] for r in data['all_records']) for x in SECTIONS]}
    allgroups=group(data['all_records']); lowgroups=group(m['low'])
    for area,items in allgroups.items(): area_history[area][current_month]=div(len(lowgroups.get(area,[])),len(items))
    for month,values in history.items():
        i=months.index(month); s.cell(3+i,2,values.get('mean'))
        for col,value in enumerate(values.get('bins',[]),2): s.cell(9+i,col,value)
        for row,value in enumerate(values.get('sections',[]),15): s.cell(row,2+i,value)
    for i,area in enumerate(sorted(area_history),25):
        if i>28: app.copy_rows(template,s,25,25,i,4)
        s.cell(i,1,area)
        for j,month in enumerate(months,2): s.cell(i,j,area_history[area].get(month))

def generate(data, prev, threshold, months, dest=None, comparison_data=None, progress=None):
    if len(months)!=3 or any(not 1<=n<=12 for n in months) or months[1]!=months[0]%12+1 or months[2]!=months[1]%12+1:
        raise ValueError('季度月份须为按时间顺序排列的连续三个月，例如 7,8,9。')
    template=report_template()
    import comparison
    if comparison_data is None: comparison_data=comparison.prepare(data,prev)
    if 'choices' in comparison_data: raise ValueError('上月报告有多张低分门店表，请选择用于对比的工作表。')
    wb=app.generate(data,threshold)
    source=wb['源数据']; source.title='所有门店'
    headers=[app.header(c.value) for c in source[1]]
    new_col=headers.index('\u65b0\u603b\u5f97\u5206\u7387')+1 if '\u65b0\u603b\u5f97\u5206\u7387' in headers else source.max_column+1
    source.cell(1,new_col,'\u65b0\u603b\u5f97\u5206\u7387')
    for record in data['all_records']:
        source.cell(record['row'],new_col,record['score']).number_format='0%'
    low=wb.create_sheet(f'<{threshold:g}低分门店',1)
    for k,d in source.column_dimensions.items(): low.column_dimensions[k].width=d.width
    for col in range(1,source.max_column+1): app.copy_cell(source.cell(1,col),low.cell(1,col))
    for outrow,record in enumerate(data['records'],2):
        for col in range(1,source.max_column+1): app.copy_cell(source.cell(record['row'],col),low.cell(outrow,col))
        for key in SECTIONS:
            cell=low.cell(outrow,data['fields'][key]+1); cell.value=record[key]; cell.number_format='0%'
        low.cell(outrow,new_col,record['score']).number_format='0%'
    fill_27(wb,data,prev,threshold,template['2-7'])
    fill_low_list(wb,data,template['低分门店清单'])
    fill_questions(wb,data,template['七大环节'])
    quarter_sheet(wb,data,prev,months,threshold,template['季度'])
    comparison.write(wb,comparison_data)
    app.fit_labels(wb['2-7'],(1,7),27)
    app.fit_labels(wb['低分门店清单'],(2,3,15,16),3,grow_rows=False)
    app.fit_labels(wb['季度'],(1,),25)
    wb.calculation=openpyxl.workbook.properties.CalcProperties(calcMode='auto',fullCalcOnLoad=True,forceFullCalc=True)
    if dest is not None:
        if progress: progress(5)
        app.save_workbook(wb,dest,(data.get('input_path'),prev.get('input_path') if prev else None))
    return wb
