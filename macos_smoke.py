"""Exercise the packaged app using generated, non-sensitive sample workbooks."""
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl
import comparison
import report

def build_input(path,month,scores,rename_third=False):
    template=openpyxl.load_workbook(report.TEMPLATE,data_only=True)['七大环节']
    questions=report.question_specs()
    comp_template=openpyxl.load_workbook(comparison.TEMPLATE,data_only=True).worksheets[0]
    comparison_questions=comparison.question_list(comp_template)
    headers=['店铺名称','轮次','区域','总得分率','B1推荐意愿','C1购买意愿']
    headers.extend(s+'总得分率' for s in report.SECTIONS)
    headers.extend(str(template.cell(q['row'],1).value) for q in questions)
    for q in comparison_questions:
        headers.extend([q['code']+'题【得分】',q['code']+'题【总分】'])
    wb=openpyxl.Workbook(); ws=wb.active; ws.title='所有门店'; ws.append(headers)
    for i,score in enumerate(scores):
        name='示例门店'+str(i+1)
        if rename_third and i==2: name='未匹配的示例门店'
        values=[name,f'FY26 Q4-{month}月','示例区域'+str(i%2+1),score,report.AI_LABELS[i%5],report.PI_LABELS[i%5]]
        values.extend([.8,.7,.6,.5,.4,.3,.2])
        values.extend(q['options'][0][1] for q in questions)
        for q in comparison_questions: values.extend([1,2])
        ws.append(values)
    wb.save(path)

def main():
    if len(sys.argv)<2: raise SystemExit('请提供独立程序的可执行文件路径。')
    command=sys.argv[1:]
    with tempfile.TemporaryDirectory() as tmp:
        tmp=Path(tmp); prev_source=tmp/'prev.xlsx'; prev_report=tmp/'prev-report.xlsx'
        current=tmp/'current.xlsx'; result=tmp/'result.xlsx'
        build_input(prev_source,8,[.45,.55,.65,.85])
        build_input(current,9,[.65,.60,.80,.90],True)
        modified=openpyxl.load_workbook(current); sheet=modified['所有门店']; columns=report.app.header_values(sheet)
        d1=columns.index('D1题【得分】')+1; d3=columns.index('D3题【得分】')+1
        for row in range(2,6): sheet.cell(row,d1,1.5); sheet.cell(row,d3,.5)
        modified.save(current)
        subprocess.run(command+['--self-check',str(prev_source),str(prev_report),'70','7,8,9'],check=True,timeout=120)
        subprocess.run(command+['--self-check',str(current),str(result),'80','7,8,9',str(prev_report)],check=True,timeout=120)
        wb=openpyxl.load_workbook(result,data_only=False)
        assert '上月低分门店对比' in wb.sheetnames
        s=wb['上月低分门店对比']
        assert s.freeze_panes is None and s['A3'].value==.63 and s['C3'].value==.50
        assert s['E3'].value=='提升13pp' and s['B48'].value=='示例门店3' and s['E48'].value is None
        low=wb['低分门店清单']; assert '样本编号' not in [c.value for c in low[2]]
        assert all(low.row_dimensions[r].height==30 for r in range(1,low.max_row+1))
        ranks=wb['12-18']; assert [ranks.cell(13,c).value for c in (1,2,3,4)]==['排名','区域','失分率',None]
        assert wb['2-7']['A17'].font.bold and wb['2-7']['A17'].font.color.rgb=='FFFF0000'
        section=next(r for r in range(36,43) if s.cell(r,1).value=='状态准备')
        assert s.cell(section,5).value=='部分改善'
        prev_precise=tmp/'prev-precise.xlsx'; prev_precise_report=tmp/'prev-precise-report.xlsx'
        current_precise=tmp/'current-precise.xlsx'; precise_result=tmp/'precise-result.xlsx'
        build_input(prev_precise,8,[.594,.85,.80,.90])
        build_input(current_precise,9,[.645,.696,.80,.596])
        subprocess.run(command+['--self-check',str(prev_precise),str(prev_precise_report),'70','7,8,9'],check=True,timeout=120)
        legacy=openpyxl.load_workbook(prev_precise_report); old_low=legacy['<70低分门店']
        col=report.app.header_values(old_low).index('总得分率')+1; old_low.cell(2,col,.59); legacy.save(prev_precise_report)
        subprocess.run(command+['--self-check',str(current_precise),str(precise_result),'70','7,8,9',str(prev_precise_report)],check=True,timeout=120)
        result2=openpyxl.load_workbook(precise_result); comp=result2['上月低分门店对比']
        assert comp['A3'].value==.65 and comp['C3'].value==.59 and comp['E3'].value=='提升6pp'
        detail=result2['低分门店清单']
        names=[detail.cell(r,2).value for r in range(3,detail.max_row+1)]
        assert '示例门店2' not in names
        assert any(detail.cell(r,2).value=='示例门店4' and detail.cell(r,4).value==.60 and detail.cell(r,5).value=='60-70' for r in range(3,detail.max_row+1))
        print('合成数据检查通过：跨月匹配、新总得分率筛选、分值区间及显示差额。')

if __name__=='__main__': main()
