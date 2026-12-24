"""她原来的五张资金报表：直接在原表上改。账户 30 → 20 行，范围改接报表本里的取数表，日期默认跟首页。
只适用 2026-12-24 传来的《资金台帐.xlsx》（资金日报表 · 混合录入版）。"""
import re

import xlmod
from openpyxl import load_workbook
from lay_my import *
from sty import *

HIDE = lambda f: FormulaRule(formula=[f], font=Font(color='FFF2F2F2'))      # 没用到的行不显示 0
KEEP = ['汇报表', '月度汇报表', '收支分类报表', '收支报表', '任意时间段收支报表']


def cells(ws):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith('='):
                yield c


def adapt(src):
    wb = load_workbook(src)
    assert wb['汇报表']['A38'].value == '合计' and wb['汇报表']['A73'].value == '合计' and wb['月度汇报表']['A52'].value == '合计' and wb['收支报表']['B49'].value.startswith('支出总额')
    xlmod.delete_rows(wb, wb['汇报表'], 63, 72, check=False)            # 第 21～30 个账户（② ③）
    xlmod.delete_rows(wb, wb['汇报表'], 28, 37, check=False)            # ①
    xlmod.delete_rows(wb, wb['月度汇报表'], 42, 51, check=False)
    for n in [n for n in wb.sheetnames if n not in KEEP]:
        del wb[n]
    for n in list(wb.defined_names):
        del wb.defined_names[n]
    for f in wb._fonts:                                               # 字型统一成微软雅黑（原来有一半是 Noto Sans，Windows 没有）
        f.name = FN
        f.scheme = None
    n = 0
    for ws in wb:
        for c in cells(ws):
            v = c.value.replace('基础资料!', '取_基础!')
            v = re.sub(r'SUMIFS\(账户期初,账户表,(\$?[A-Z]+\$?\d+),账户启用,"<="&([^,]+),账户启用,"<>"\)\+SUMIFS\(账户期初,账户表,\1,账户启用,""\)', r'SUMIFS(账户期初,账户表,\1,账户启用,"<="&\2)', v)
            v = re.sub(r'SUMIFS\(账户期初,账户启用,"<="&(EOMONTH\(DATE\(管理年度,\d+,1\),0\)),账户启用,"<>"\)\+SUMIFS\(账户期初,账户启用,""\)', r'SUMIFS(账户期初,账户启用,"<="&\1)', v)
            assert '账户启用,"")' not in v, (ws.title, c.coordinate, v)
            n += v != c.value
            c.value = v
    ws = wb['汇报表']
    assert ws['A28'].value == '合计' and ws['A53'].value == '合计' and ws['A30'].value.startswith('②'), [ws[a].value for a in ('A28', 'A53', 'A30')]
    sub = lambda w, rng, a, b: [setattr(c, 'value', c.value.replace(a, b)) for row in w[rng] for c in row if isinstance(c.value, str)]
    sub(ws, 'B8:B27', '账户启用,"<="&$B$3', '账户启用,"<="&$E$3'); sub(ws, 'L33:L52', '账户启用,"<="&$K$31', '账户启用,"<="&EOMONTH($K$31,0)')
    ws['B3'].value, ws['E3'].value, ws['B31'].value, ws['K31'].value = '=月初', '=月末', '=截止日', '=月初'
    ws['A1'].value = '汇报表 · 资金日报、货币资金日报、多帐户汇总'
    ws['C31'].value = '默认是首页那个月最后录到的一天；要看别的天，直接把这格改成那一天。'
    ws['L31'].value = '默认跟首页的月份；要看别的月，填该月 1 号。内部转入/转出不算收入也不算支出。'
    assert str(ws['B53'].value) == '216'; ws['B53'].value = None             # 她手打的一个数，不是公式
    ws['A6'].value = '① 资金日报（账户口径）'; ws.column_dimensions['A'].width = 14
    ws.freeze_panes = 'C8'
    ws.sheet_view.selection[0].activeCell = ws.sheet_view.selection[0].sqref = 'B3'
    ws = wb['月度汇报表']
    assert ws['A42'].value == '合计'
    sub(ws, 'B22:B41', '账户启用,"<="&$B$20', '账户启用,"<="&EOMONTH($B$20,0)')
    ws['B20'].value = '=月初'; ws['C20'].value = '默认跟首页的月份；要看别的月，填该月 1 号'
    ws['A1'].value = '="月度汇报表 · "&管理年度&" 年 · 按月看，内部转入和内部转出单独两列"'
    for r in range(5, 17):
        ws[f'A{r}'].number_format = 'yyyy"年"m"月"'
    assert ws['H17'].value.startswith('年末资金总额'); ws['H17'].value = '＝12 月末'
    ws = wb['收支分类报表']
    ws['A1'].value = '="收支分类报表 · "&管理年度&" 年 · 按收支类别 × 12 个月"'
    ws = wb['收支报表']
    ws['A1'].value = '="收支报表 · "&管理年度&" 年 · 收入、支出上下两块分开列，× 12 个月"'
    ws['A2'].value = '收入按「客户」归集、支出分两块：按「收支类别」和按「供应商」各来一遍。客户、供应商按本年金额从大到小排，自动列出来，不用填；放不下的、没选客户或供应商的，合在「未列示」。看哪一年在首页改。'
    for c in range(3, 15):                                           # 原来「未列示」从 3 月起多减了前面几个月，改成只减自己这个月
        x = CL(c)
        ws[f'{x}6'].value = f'=ROUND({x}4-SUM({x}7:{x}47),2)'; ws[f'{x}51'].value = f'=ROUND({x}49-SUM({x}52:{x}91),2)'; ws[f'{x}95'].value = f'=ROUND({x}93-SUM({x}96:{x}135),2)'
    for k in range(1, 42):
        ws[f'B{6 + k}'].value = f'=IFERROR(INDEX(客_名,MATCH({k},客_年次,0)),"")'
    for k in range(1, 41):
        ws[f'B{51 + k}'].value = f'=IFERROR(INDEX(类别表,MATCH({k},类别支累,0)),"")'
        ws[f'B{95 + k}'].value = f'=IFERROR(INDEX(供_名,MATCH({k},供_年次,0)),"")'
    assert ws['B95'].value.startswith('未列示'); ws['B95'].value = '未列示／没选供应商'
    for p, q in ((7, 47), (52, 91), (96, 135)):
        ws.conditional_formatting.add(f'O{p}:P{q}', HIDE(f'$B{p}=""'))
    ws = wb['任意时间段收支报表']
    assert ws['J7'].value.startswith('未列示'); ws['J7'].value = '未列示／没选供应商'
    ws['B3'].value, ws['B4'].value = '=月初', '=月末'
    ws['A2'].value = '默认跟首页的月份，要看别的时间直接改两个日期。左边按客户，中间按收支类别，右边按供应商，客户和供应商按金额从大到小排。放不下的合在「未列示」。'
    for k in range(1, 42):
        r = 7 + k
        ws[f'B{r}'].value = f'=IFERROR(INDEX(客_名,MATCH({k},客_段次,0)),"")'; ws[f'F{r}'].value = f'=IFERROR(INDEX(类别表,MATCH({k},类别支累,0)),"")'; ws[f'J{r}'].value = f'=IFERROR(INDEX(供_名,MATCH({k},供_段次,0)),"")'
        ws[f'C{r}'].value = f'=IF($B{r}="","",ROUND(SUMIFS(流水收入,流水客户,$B{r},流水日期,">="&$B$3,流水日期,"<="&$B$4,流水属性,"<>内部转账"),2))'
    if hasattr(ws, 'array_formulae'):
        pass
    for n_ in KEEP:
        w = wb[n_]
        link(w, {'汇报表': 'I3', '月度汇报表': 'J1', '收支分类报表': 'Q1', '收支报表': 'Q1', '任意时间段收支报表': 'M1'}[n_], '首页', '← 首页')
        if n_ != '汇报表':
            setup(w)
        else:
            w.page_setup.orientation = 'landscape'; w.page_setup.paperSize = 9
    for w in wb:
        for c in cells(w):
            assert '取_基础!$K' not in c.value and '取_基础!$M' not in c.value and '数据录入' not in c.value, (w.title, c.coordinate, c.value)
    return wb


if __name__ == '__main__':
    import sys
    wb = adapt(sys.argv[1])
    for a in ('B8', 'C8', 'B28', 'BM8', 'C33', 'L33', 'Q53', 'H3'):
        print(a, wb['汇报表'][a].value)
    for a in ('G5', 'B22', 'H22', 'B42', 'A41'):
        print(a, wb['月度汇报表'][a].value)
    print({w.title: [str(m) for m in w.merged_cells.ranges] for w in wb})
