"""Compare an existing previous-month low-score cohort with current stores."""
import copy
import math
from functools import lru_cache
import re
from collections import defaultdict
from decimal import Decimal
from pathlib import Path

import openpyxl
import app
import report

TEMPLATE = Path(__file__).resolve().parent / 'data' / 'comparison_template.xlsx'

@lru_cache(maxsize=1)
def comparison_template():
    return openpyxl.load_workbook(TEMPLATE,data_only=True).worksheets[0]

def cohort_sheets(book):
    pattern=r'^(?:(?:[<＜]\s*\d+(?:\.\d+)?\s*)|(?:\d{1,2}月))?低分门店$'
    matches=[]
    for s in book:
        if not re.match(pattern,s.title.strip()): continue
        if re.match(r'^\d{1,2}月',s.title.strip()):
            headers={app.header(value) for value in app.header_values(s)}
            if not headers.intersection({'店铺名称','门店名称'}) or '总得分率' not in headers: continue
        matches.append(s.title)
    return matches

def question_list(template):
    out=[]
    for row in range(7,33):
        section=app.clean(template.cell(row,1).value); title=app.clean(template.cell(row,2).value)
        match=re.match(r'^([D-J]\d+(?:-\d+)?)',title)
        if not match: raise ValueError(f'对比表模板第{row}行题号无法识别。')
        out.append({'section':section,'title':title,'code':match.group(1)})
    return out

def score_columns(sheet, questions, errors):
    headers=[app.header(value) for value in app.header_values(sheet)]; result={}
    for q in questions:
        code=q['code']; pattern=re.compile('^'+re.escape(code)+r'(?![\d-])')
        score=[i for i,h in enumerate(headers) if pattern.match(h) and h.endswith('【得分】')]
        total=[i for i,h in enumerate(headers) if pattern.match(h) and h.endswith('【总分】')]
        if len(score)>1 or len(total)>1: errors.append(f'{sheet.title} 第1行：{code} 得分或总分字段重复。')
        result[code]=(score[0] if score else None,total[0] if total else None)
    return result

def question_loss(sheet,row,cols):
    a,b=cols
    if a is None or b is None: return None
    score,total=sheet.cell(row,a+1).value,sheet.cell(row,b+1).value
    if isinstance(score,bool) or isinstance(total,bool): return None
    try:
        score=Decimal(str(score)); total=Decimal(str(total))
        if not score.is_finite() or not total.is_finite() or total<=0 or score<0 or score>total: return None
        return Decimal(1)-score/total
    except (ArithmeticError,ValueError,TypeError): return None

def period_compatibility(data,prev):
    current=report.parse_month(data['selected_period']); previous=report.parse_month(prev['selected_period'])
    if current is None or previous is None or previous!=(12 if current==1 else current-1):
        raise ValueError('上月报告的轮次不是当月的上一个月份，或无法识别月份。')
    cur,old=report.fiscal(data['selected_period']),report.fiscal(prev['selected_period'])
    if cur and old:
        cy,cq=int(cur[0]),int(cur[1]); py,pq=int(old[0]),int(old[1])
        valid=(cy==py and cq in (pq,pq+1)) or (pq==4 and cq==1 and cy==py+1)
        if not valid: raise ValueError('当月和上月报告的财年或季度不连续，请检查轮次。')

def prepare(data,prev,selected_sheet=None):
    if prev is None: return {'available':False}
    errors=[]
    try: period_compatibility(data,prev)
    except ValueError as error: errors.append(str(error))
    names=cohort_sheets(prev['book'])
    if not names: raise ValueError('上月报告中未找到低分门店数据表（如“<70低分门店”）。')
    if len(names)>1 and not selected_sheet: return {'choices':names}
    name=selected_sheet or names[0]
    if name not in names: raise ValueError('所选低分门店表不存在。')
    sheet=prev['book'][name]; headers=[app.header(value) for value in app.header_values(sheet)]
    def field(label,choices):
        hits=[i for i,h in enumerate(headers) if h in choices]
        if len(hits)!=1:
            errors.append(f'{name} 第1行：'+('缺少' if not hits else '重复')+f'“{label}”表头。')
            return None
        return hits[0]
    store=field('店铺名称',('店铺名称','门店名称'))
    area=field('区域',('区域','大区','所属区域'))
    score=field('总得分率',('总得分率','总分得分率','总得分率_标准'))
    new_score=next((i for i,h in enumerate(headers) if h=='\u65b0\u603b\u5f97\u5206\u7387'),None)
    period=field('轮次',('轮次','月份','期间'))
    cohort=[]; seen={}
    previous_full=defaultdict(list)
    for record in prev['all_records']: previous_full[record['store_name']].append(record)
    current=defaultdict(list)
    for record in data['all_records']: current[record['store_name']].append(record)
    reported_duplicates=set()
    for row in app.populated_rows(sheet):
        values=app.row_values(sheet,row,len(headers))
        if not any(app.clean(value) for value in values): continue
        def value(column):
            return values[column] if column is not None else None
        store_name=app.clean(value(store))
        location=f'{name} 第{row}行'+(f'（{store_name}）' if store_name else '')
        before=len(errors)
        if store is not None and not store_name: errors.append(location+'：店铺名称为空。')
        if store_name in seen: errors.append(location+f'：店铺名称与第{seen[store_name]}行重复。')
        if store_name: seen.setdefault(store_name,row)
        raw_score=app.rate(value(score)); stored_score=app.new_total_rate(raw_score)
        if new_score is not None:
            candidate=app.rate(value(new_score))
            if candidate is None or candidate != app.new_total_rate(raw_score): errors.append(location+'：新总得分率无效或与总得分率四舍五入结果不一致。')
            else: stored_score=candidate
        old_area=app.clean(value(area)); old_period=app.clean(value(period))
        if score is not None and stored_score is None: errors.append(location+'：总得分率无效。')
        full_matches=previous_full.get(store_name,[])
        if store_name and len(full_matches)!=1:
            rows='、'.join(str(record['row']) for record in full_matches)
            reason=f'匹配到上月全店数据第 {rows} 行' if rows else '上月全店数据中找不到同名门店'
            errors.append(location+f'：{reason}，无法唯一匹配原始得分率。')
        if area is not None and not old_area: errors.append(location+'：区域为空。')
        if period is not None and old_period!=prev['selected_period']:
            errors.append(location+'：轮次与上月全店数据不一致。')
        matches=current.get(store_name,[])
        if len(matches)>1 and store_name not in reported_duplicates:
            reported_duplicates.add(store_name)
            rows='、'.join(str(record['row']) for record in matches)
            errors.append(f'{data["sheet"].title} 第 {rows} 行（{store_name}）：当月门店名称重复，无法跨月匹配。')
        if len(errors)==before and full_matches and len(matches)<=1:
            cohort.append({'name':store_name,'area':old_area,'score':full_matches[0]['score'],
                           'row':row,'current':matches[0] if matches else None})
    template=comparison_template()
    questions=question_list(template)
    oldcols=score_columns(sheet,questions,errors)
    newcols=score_columns(data['sheet'],questions,errors)
    if errors: raise app.ValidationError(errors)
    paired=[r for r in cohort if r['current']]
    warnings=[]
    for r in cohort:
        if r['current'] is None: warnings.append(f'未匹配到当月数据：{r["name"]}（上月区域：{r["area"]}）')
        elif r['area']!=r['current']['area']: warnings.append(f'区域变化：{r["name"]}，上月 {r["area"]} → 当月 {r["current"]["area"]}')
    details=[]
    if not paired: warnings.append('没有与当月匹配的上月低分门店，两月对比结果留空。')
    for q in questions:
        code=q['code']; old_values=[]; new_values=[]; missing=[]
        for record in paired:
            a=question_loss(sheet,record['row'],oldcols[code]); b=question_loss(data['sheet'],record['current']['row'],newcols[code])
            if a is None or b is None:
                months=[]
                if a is None: months.append('上月')
                if b is None: months.append('当月')
                missing.append(record['name']+'（'+'、'.join(months)+'）')
                continue
            old_values.append(a); new_values.append(b)
        old_rate=report.mean_rate(old_values); new_rate=report.mean_rate(new_values)
        delta=report.round_rate(new_rate-old_rate) if old_rate is not None and new_rate is not None else None
        details.append({**q,'old':old_rate,'new':new_rate,'delta':delta,'n':len(old_values)})
        if missing: warnings.append(f'{code}：{len(missing)}家门店两月得分或可得总分缺失/无效，未计入该题：'+ '、'.join(missing))
    details.sort(key=lambda q:(q['delta'] is None,q['delta'] if q['delta'] is not None else 0,q['code']))
    section_results=[]
    for section in report.SECTIONS:
        valid=[q for q in details if q['section']==section and q['delta'] is not None and not (q['old']==0 and q['new']==0)]
        improved=sum(q['delta']<0 for q in valid); n=len(valid)
        if not n: status='无有效失分题目'
        elif improved==n: status='全部改善'
        elif all(q['delta']==0 for q in valid): status='全部持平'
        elif all(q['delta']>0 for q in valid): status='全部恶化'
        elif improved>n/2: status='多数改善'
        elif improved>0: status='部分改善'
        else: status='无改善'
        delta=report.mean_rate(q['delta'] for q in valid)
        section_results.append({'section':section,'n':n,'improved':improved,'delta':delta,'status':status})
    section_results.sort(key=lambda x:(x['delta'] is None,x['delta'] if x['delta'] is not None else 0,x['section']))
    for r in cohort:
        if r['current']:
            r['old_loss']=report.round_rate(Decimal(1)-Decimal(str(r['score'])))
            r['new_loss']=report.round_rate(Decimal(1)-Decimal(str(r['current']['score'])))
            r['delta']=report.round_rate(r['new_loss']-r['old_loss'])
        else: r['old_loss']=report.round_rate(Decimal(1)-Decimal(str(r['score']))); r['new_loss']=None; r['delta']=None
    cohort.sort(key=lambda r:(r['delta'] is None,r['delta'] if r['delta'] is not None else 0,r['name']))
    groups=defaultdict(list)
    for r in paired: groups[r['current']['area']].append(r)
    areas=[]
    for area,items in groups.items():
        old=report.mean_rate(Decimal(1)-Decimal(str(r['score'])) for r in items)
        new=report.mean_rate(Decimal(1)-Decimal(str(r['current']['score'])) for r in items)
        areas.append({'area':area,'n':len(items),'old':old,'new':new,'delta':report.round_rate(new-old),'improved':sum(r['delta']<0 for r in items)})
    areas.sort(key=lambda r:(r['delta'],r['area']))
    return {'available':True,'sheet':name,'cohort':cohort,'paired':paired,'questions':details,'sections':section_results,
            'areas':areas,'warnings':warnings,'previous_period':prev['selected_period'],'current_period':data['selected_period']}

def pp(value):
    if value is None: return None
    number=int(Decimal(str(value))*100)
    return f'{number}pp'

def delta_style(cell,delta):
    font=copy.copy(cell.font)
    font.color='FF548235' if delta is not None and delta<0 else 'FFFF0000' if delta is not None and delta>0 else 'FF000000'
    font.bold=delta is not None and delta!=0
    cell.font=font

def write(wb,comparison):
    template=comparison_template()
    s=wb.create_sheet('上月低分门店对比')
    for col,dim in template.column_dimensions.items(): s.column_dimensions[col].width=dim.width
    s.column_dimensions['E'].width=max(s.column_dimensions['E'].width or 0,18)
    for first,last in [(1,3),(5,6),(34,35),(44,45)]: app.copy_rows(template,s,first,last,first,13)
    available=comparison['available']
    previous=report.parse_month(comparison['previous_period']) if available else None
    current=report.parse_month(comparison['current_period']) if available else None
    previous_label=f'{previous}月' if previous else '上月'
    current_label=f'{current}月' if current else '当月'
    for cell,value in {'A2':f'{current_label}整体平均分','C2':f'{previous_label}整体平均分',
                       'C6':f'{previous_label}失分率','D6':f'{current_label}失分率',
                       'D45':f'{previous_label}失分率','E45':f'{current_label}失分率',
                       'G45':f'{previous_label}得分率','H45':f'{current_label}得分率'}.items(): s[cell]=value
    s['E2']='得分率差额'
    if available:
        cohort=comparison['cohort']; paired=comparison['paired']; questions=comparison['questions']; sections=comparison['sections']; areas=comparison['areas']
        s['A5']=f'聚焦{previous_label}{len(cohort)}家低分门店（题目失分率，匹配{len(paired)}家）'
        if paired:
            old=report.mean_rate(r['score'] for r in paired); new=report.mean_rate(r['current']['score'] for r in paired)
            difference=report.round_rate(new-old); s['A3']=new; s['C3']=old
            s['E3']=('提升' if difference>0 else '下降' if difference<0 else '持平')+(f'{abs(int(Decimal(str(difference))*100))}pp' if difference else '')
            delta_style(s['E3'],-difference)
    else:
        cohort=[]; paired=[]; areas=[]
        s['A5']='聚焦上月低分门店（题目失分率）'
        questions=[{**q,'old':None,'new':None,'delta':None} for q in question_list(template)]
        sections=[{'section':name,'n':None,'improved':None,'delta':None,'status':None} for name in report.SECTIONS]
    for row,item in enumerate(questions,7):
        app.copy_rows(template,s,7,7,row,5)
        points=int(Decimal(str(item['delta']))*100) if item['delta'] is not None else None
        for col,value in enumerate([item['section'],item['title'],item['old'],item['new'],points],1): s.cell(row,col,value)
        s.cell(row,5).number_format='0"pp"'
        delta_style(s.cell(row,5),item['delta'])
    for row,item in enumerate(sections,36):
        app.copy_rows(template,s,36,36,row,5)
        values=[item['section'],item['n'],item['improved'],pp(item['delta']),item['status']]
        for col,value in enumerate(values,1): s.cell(row,col,value)
        delta_style(s.cell(row,4),item['delta'])
    for row,item in enumerate(cohort,46):
        app.copy_rows(template,s,46,46,row,8)
        now=item['current']; values=[row-45,item['name'],now['area'] if now else item['area'],item['old_loss'],item['new_loss'],pp(item['delta']),item['score'],now['score'] if now else None]
        for col,value in enumerate(values,1): s.cell(row,col,value)
        delta_style(s.cell(row,6),item['delta'])
    if available:
        card_start=max(46,46+len(cohort)-6); app.copy_cell(template['J82'],s.cell(card_start,10))
        s.merge_cells(start_row=card_start,start_column=10,end_row=card_start+5,end_column=13)
        count=sum(r['delta']<0 for r in paired); rate=report.div(count,len(paired))
        s.cell(card_start,10,f'改善率：\n{int(Decimal(str(rate))*100)}%' if rate is not None else '改善率：\n无有效配对')
    else:
        s['A46']='未上传上月报告'
    region_title=max(48,46+len(cohort)+2)
    app.copy_rows(template,s,89,90,region_title,6)
    s.cell(region_title+1,3,f'{previous_label}失分率'); s.cell(region_title+1,4,f'{current_label}失分率')
    for row,item in enumerate(areas,region_title+2):
        app.copy_rows(template,s,91,91,row,6)
        rate=report.div(item['improved'],item['n']); display=f'{item["improved"]}/{item["n"]} ({int(Decimal(str(rate))*100)}%)'
        values=[item['area'],item['n'],item['old'],item['new'],pp(item['delta']),display]
        for col,value in enumerate(values,1): s.cell(row,col,value)
        delta_style(s.cell(row,5),item['delta']); delta_style(s.cell(row,6),item['delta'])
    if available and comparison['warnings']:
        at=region_title+len(areas)+4; s.cell(at,1,'数据核查说明')
        for row,warning in enumerate(comparison['warnings'],at+1):
            app.write_warning(s,row,warning,8)
    app.fit_labels(s,(2,3),46)
    s.freeze_panes=None
    return s
