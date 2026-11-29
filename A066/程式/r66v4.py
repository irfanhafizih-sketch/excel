"""A066 fourth revision (四次修改, 2026-11-29) on the workbook the client uploaded that day
(A066_竣辉建筑安装财务模板-2026.10.25(1).xlsx, her data stays as it is). The 7 problems of 《账套问题.docx》 plus
the slow formulas:
1 止 dates: a 止 date that is the 1st of a month (what WPS stores when you type 2026-2 or pick a month) means the
  end of that month, on every sheet (利润表, 资产负债表, 首页截止日, the statement sheets); the yellow cells show
  yyyy年m月 for such a date; 工资表 / 工资汇总 / 用工成本表 show the actual first and last day.
2 利润表 管理费用: no formula error (项目-期间费 booked on a project is project cost; 办公室-工资 paid is back pay, the
  cost is the attendance of the month). A 管理费用明细 block under the notes shows what the figure is made of.
3 项目账 / 项目利润表: 印花税（估算）＝开票额（不含税）×印花税率; 企业所得税（估算）＝（毛利−分摊管理费）×所得税率
  （小微 5%，亏了不算）under 分摊管理费; 进项发票 by type and rate (专票 13/9/6/3%, 普票 1%) next to ①.
4 异地预缴 (税款 / 异地预缴税款 with a project) is that project's cost under both 税金口径; under 估算 the company
  statements add it (and 印花税) to the estimate. New 支出项目「异地预缴税款」.
5 欠薪: a person's wages are counted from his first attendance month when that is before 考勤起算月 (张滨: 2024-03).
6 月报打印: a print sheet with 利润表（本月、本年累计）and 资产负债表（期末、年初）for the 首页 截止日 month.
7 资产负债表: 预付账款明细 (every supplier we paid more than 应付登记) under 往来款按对象.
8 Speed: see perf().
The edits check the formulas and row numbers of the 11-29 upload (asserts); they are not for later files."""
import re
from copy import copy

from openpyxl.formatting.rule import Rule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.properties import PageSetupProperties

import xlmod
from r66common import add_name, copy_style, esc
from r66v3 import empty, fix_panes

KAO_ROWS = range(2, 2002)
SHOU_ROWS = range(2, 5002)
FU_ROWS = range(2, 4002)
REN_ROWS = range(2, 502)          # _表 人员 rows
MONTH_FMT = 'yyyy"年"m"月"'


def sub1(text, old, new, count=1):
    """replace `old` by `new` exactly `count` times (assert)"""
    n = text.count(old)
    assert n == count, (n, count, old, text[:300])
    return text.replace(old, new)


def set_f(ws, ref, old, new, count=1):
    ws[ref].value = sub1(ws[ref].value, old, new, count)


# ======================================================================================== 1. 止 dates
END_CELLS = [  # (sheet of the formula, cell, selector as written in the formula, default)
    ('_参数', 'B3', '首页!$F$4'),
    ('_汇', 'B32', '利润表!$E$3'),
    ('_汇', 'B33', '资产负债表!$C$3'),
    ('资金报表', 'H4', 'H3'),
    ('账户明细', 'G4', 'G3'),
    ('应收账款', 'D3', 'C3'),
    ('应收对账', 'H4', 'G4'),
    ('应付账款', 'D3', 'C3'),
    ('应付对账', 'Q3', 'P3'),
    ('个人往来', 'F4', 'F3'),
    ('发票统计', 'C4', 'B4'),
    ('项目账', 'AJ8', '$B$5'),
    ('项目利润表', 'AQ4', '$F$3'),
    ('盈亏平衡表', 'E4', 'E3'),
]
# yellow date cells (起 and 止) that get the yyyy年m月 look when the date is the 1st of a month
DATE_INPUTS = {'首页': ['F4'], '利润表': ['C3', 'E3'], '资产负债表': ['C3'], '资金报表': ['F3', 'H3'],
               '账户明细': ['E3', 'G3'], '应收账款': ['C3', 'G3'], '应收对账': ['G3', 'G4'],
               '应付账款': ['C3', 'H3'], '应付对账': ['L3', 'P3'], '个人往来': ['D3', 'F3'], '发票统计': ['B3', 'B4'],
               '项目账': ['B4', 'B5'], '项目利润表': ['C3', 'F3'], '盈亏平衡表': ['C3', 'E3']}


def month_end(x):
    return f'IF(DAY({x})=1,DATE(YEAR({x}),MONTH({x})+1,0),INT({x}))'


def period_ends(wb):
    for sheet, ref, sel in END_CELLS:
        ws = wb[sheet]
        set_f(ws, ref, f'IF(ISNUMBER({sel}),INT({sel}),', f'IF(ISNUMBER({sel}),{month_end(sel)},')
    dxf = DifferentialStyle(numFmt=NumberFormat(numFmtId=300, formatCode=MONTH_FMT))
    for sheet, refs in DATE_INPUTS.items():
        ws = wb[sheet]
        for ref in refs:
            ws.conditional_formatting.add(ref, Rule(type='expression', dxf=dxf,
                                                    formula=[f'AND(ISNUMBER({ref}),DAY({ref})=1)']))
    # the month sheets: show the real first and last day
    ws = wb['工资表']
    set_f(ws, 'E3', '="实际："&YEAR($AR$3)&"年"&MONTH($AR$3)&"月"',
          '="实际："&TEXT($AR$3,"yyyy年m月d日")&"～"&TEXT($AR$4,"m月d日")')
    ws = wb['工资汇总']
    set_f(ws, 'E3', '="实际："&YEAR($AJ$3)&"年"&MONTH($AJ$3)&"月 ～ "&YEAR($AJ$4)&"年"&MONTH($AJ$4)&"月"',
          '="实际："&TEXT($AJ$3,"yyyy年m月d日")&" ～ "&TEXT($AJ$4,"yyyy年m月d日")')
    ws = wb['用工成本表']
    set_f(ws, 'I3', '="实际："&YEAR($AH$3)&"年"&MONTH($AH$3)&"月 ～ "&YEAR($AH$4)&"年"&MONTH($AH$4)&"月"',
          '="实际："&TEXT($AH$3,"yyyy年m月d日")&" ～ "&TEXT($AH$4,"yyyy年m月d日")')
    # wording next to the yellow cells
    ws = wb['利润表']
    assert ws['F3'].value == '← 填日期（空着＝首页报表年度的年初～截止日）'
    ws['F3'] = '← 填日期（空着＝首页报表年度的年初～截止日）；止只填年月（或那个月 1 号）＝到那个月最后一天'
    ws = wb['资产负债表']
    assert ws['D3'].value == '← 填日期（空着＝首页截止日）'
    ws['D3'] = '← 填日期（空着＝首页截止日）；只填年月（或那个月 1 号）＝那个月最后一天'
    h = wb['首页']
    old = '空着＝最后一笔记录（收支、应收、应付、考勤）那年 / 那天。改了年度、截止日期，所有报表跟着变。'
    assert h['B5'].value == old
    h['B5'] = (old + '各表的「止」、截止日期只填年月（例如 2026-2，或那个月 1 号）＝到那个月最后一天（2026-2-28）；'
                     '要到某一天就填那一天。')


# ======================================================================================== 2. 参数, 支出项目
def params(wb):
    ws = wb['基本信息']
    assert ws['A18'].value == '欠薪抹零（元）' and str(ws['A19'].value).startswith('税金口径：实缴')
    assert 'A19:B23' in {str(m) for m in ws.merged_cells.ranges}
    empty(ws, ['A24', 'B24', 'A25', 'B25'])
    h = {r: ws.row_dimensions[r].height for r in range(18, 26)}
    xlmod.shift_region(wb, ws, 19, 23, 1, 2, dr=2)
    for r in (19, 20):
        ws.row_dimensions[r].height = h[18]
        copy_style(ws['A18'], ws[f'A{r}'])
        copy_style(ws['B18'], ws[f'B{r}'])
    for k in range(5):                                  # the note keeps its row heights
        ws.row_dimensions[21 + k].height = h[19 + k]
    ws['A19'] = '印花税率（估算用）'
    ws['B19'] = 0.0003
    ws['B19'].number_format = '0.000%'
    ws['A20'] = '企业所得税率（估算用）'
    ws['B20'] = 0.05
    ws['B20'].number_format = '0%'
    for ref, title, err in (('B19', '印花税率', '填 0～1% 的税率（建筑安装合同万分之三＝0.03%）'),
                            ('B20', '企业所得税率', '填 0～25%（小微企业实际税负 5%）')):
        dv = DataValidation(type='decimal', operator='between', formula1='0', formula2='0.3', allow_blank=True,
                            showErrorMessage=True, errorTitle=title, error=err)
        dv.add(ref)
        ws.add_data_validation(dv)
    ws['A21'] = (ws['A21'].value.replace(
        '估算＝按开票的销项税−收到的专票进项税估算（原来的算法）。',
        '估算＝按开票的销项税−收到的专票进项税估算（原来的算法），再加附加税、印花税（开票额不含税×印花税率）；'
        '两种口径下异地预缴的税（「税款」或「异地预缴税款」选了项目的）都算那个项目的成本（预缴的税不能用进项抵）。')
        + '\n印花税率、企业所得税率：只在税金口径选「估算」时用。【项目账】【项目利润表】的企业所得税（估算）＝'
          '（毛利−分摊管理费）×企业所得税率，亏损的项目不算；选「实缴」时交的企业所得税已经在税金里（本地税分摊），不另算。')
    p = wb['_参数']
    empty(p, ['A22', 'B22', 'A23', 'B23'])
    p['A22'], p['B22'] = '印花税率', '=IF(ISNUMBER(基本信息!$B$19),MAX(0,基本信息!$B$19),0.0003)'
    p['A23'], p['B23'] = '所得税率', '=IF(ISNUMBER(基本信息!$B$20),MAX(0,基本信息!$B$20),0.05)'
    for r in (22, 23):
        copy_style(p['A21'], p[f'A{r}'])
        copy_style(p['B21'], p[f'B{r}'])
    add_name(wb, 'P_印花税率', '_参数!$B$22')
    add_name(wb, 'P_所得税率', '_参数!$B$23')
    # ④ 支出项目: 异地预缴税款 (归类 税费) right after 税款's block
    r = next(r for r in range(6, 106) if ws[f'M{r}'].value in (None, ''))
    assert ws[f'M{r - 1}'].value == '办公室-社保费' and r == 32, r
    for c in 'MNO':
        copy_style(ws[f'{c}{r - 1}'], ws[f'{c}{r}'])
    ws[f'M{r}'], ws[f'N{r}'] = '异地预缴税款', '税费'


# ======================================================================================== 5. 欠薪: per-person start
def wage_start(wb):
    t = wb['_表']
    empty(t, ['AS1', 'AS2', 'AT2', 'AS501', 'AT501'])
    for r in REN_ROWS:
        t[f'AS{r}'] = (f'=IF(T{r}="",P_考勤起算,IF(COUNTIFS(考_姓名,{esc(f"T{r}")},考_有效,1)=0,P_考勤起算,'
                       f'MIN(P_考勤起算,_xlfn.MINIFS(考_月,考_姓名,{esc(f"T{r}")},考_有效,1))))')
        t[f'AT{r}'] = f'=YEAR(AS{r})*100+MONTH(AS{r})'
    add_name(wb, '人员_起算', '_表!$AS$2:$AS$501')
    add_name(wb, '人员_起算年月', '_表!$AT$2:$AT$501')
    k = wb['_考']
    for r in KAO_ROWS:
        set_f(k, f'AN{r}', f'C{r}>=P_起算年月', f'C{r}>=IFERROR(INDEX(人员_起算年月,MATCH(D{r},人员_姓名,0)),P_起算年月)')
    s = wb['_收']
    for r in SHOU_ROWS:
        set_f(s, f'Z{r}', f'B{r}>=P_考勤起算', f'B{r}>=IFERROR(INDEX(人员_起算,MATCH(X{r},人员_姓名,0)),P_考勤起算)')
    # the wage sheets: 欠薪 = 期初 + 考勤应付（计提的）+ 发放（冲工资的）; 计提 / 冲工资 carry each person's start
    ws = wb['工资表']
    for r in range(7, 157):
        f = ws[f'Z{r}'].value
        f = sub1(f, f'SUMIFS(考_应付,考_姓名,AL{r},考_年月,">="&P_起算年月,考_年月,"<="&$AR$5)',
                 f'SUMIFS(考_应付,考_姓名,AL{r},考_计提,1,考_年月,"<="&$AR$5)')
        f = sub1(f, f'IF(AO{r}=1,SUMIFS(收_净额,收_归类,"工资发放",收_人员,AL{r},收_日期,">="&P_考勤起算,收_日期,"<="&$AR$4),0)',
                 f'SUMIFS(收_净额,收_冲工资,1,收_人员,AL{r},收_日期,"<="&$AR$4)')
        ws[f'Z{r}'] = f
    co_old = ('SUMIFS(考_应付,考_年月,">="&P_起算年月,考_年月,"<="&{m})'
              '+SUMIFS(工资汇总!$BP$8:$BP$5007,收_日期,">="&P_考勤起算,收_日期,"<="&{d})')
    co_new = 'SUMIFS(考_应付,考_计提,1,考_年月,"<="&{m})+SUMIFS(收_净额,收_冲工资,1,收_日期,"<="&{d})'
    set_f(ws, 'Z3', co_old.format(m='$AR$5', d='$AR$4'), co_new.format(m='$AR$5', d='$AR$4'))
    g = wb['工资汇总']
    set_f(g, 'AJ10', co_old.format(m='$AJ$6', d='$AJ$4'), co_new.format(m='$AJ$6', d='$AJ$4'))
    for r in range(32, 92):
        f = g[f'N{r}'].value
        f = sub1(f, co_old.format(m=f'BM{r}', d=f'BL{r}'), co_new.format(m=f'BM{r}', d=f'BL{r}'))
        f = sub1(f, f'SUMIFS(考_应付,考_姓名,$AK$5,考_年月,">="&P_起算年月,考_年月,"<="&BM{r})'
                    f'+SUMIFS(工资汇总!$BP$8:$BP$5007,收_人员,$AK$5,收_日期,">="&P_考勤起算,收_日期,"<="&BL{r})',
                 f'SUMIFS(考_应付,考_姓名,$AK$5,考_计提,1,考_年月,"<="&BM{r})'
                 f'+SUMIFS(收_净额,收_冲工资,1,收_人员,$AK$5,收_日期,"<="&BL{r})')
        g[f'N{r}'] = f
    for r in range(8, 508):
        for col, cmp_m, cmp_d, m, d in (('AQ', '<', '<', '$AJ$5', '$AJ$3'), ('AU', '<=', '<=', '$AJ$6', '$AJ$4')):
            f = g[f'{col}{r}'].value
            f = sub1(f, f'SUMIFS(考_应付,考_姓名,AM{r},考_年月,">="&P_起算年月,考_年月,"{cmp_m}"&{m})',
                     f'SUMIFS(考_应付,考_姓名,AM{r},考_计提,1,考_年月,"{cmp_m}"&{m})')
            f = sub1(f, f'IF(AO{r}=1,SUMIFS(收_净额,收_归类,"工资发放",收_人员,AM{r},收_日期,">="&P_考勤起算,收_日期,"{cmp_d}"&{d}),0)',
                     f'SUMIFS(收_净额,收_冲工资,1,收_人员,AM{r},收_日期,"{cmp_d}"&{d})')
            g[f'{col}{r}'] = f
        old = (f'=IF(OR(AL{r}="",$AJ$3>=P_考勤起算),0,IF(OR(SUMIFS(考_应发,考_姓名,AM{r},考_年月,">="&$AJ$5,考_年月,"<"&P_起算年月)<>0,'
               f'SUMIFS(收_净额,收_归类,"工资发放",收_人员,AM{r},收_日期,">="&$AJ$3,收_日期,"<"&P_考勤起算)<>0),1,0))')
        assert g[f'AV{r}'].value == old, (r, g[f'AV{r}'].value)
        g[f'AV{r}'] = (f'=IF(OR(AL{r}="",AN{r}=1,AO{r}=0),0,IF(OR(SUMIFS(考_应发,考_姓名,AM{r},考_计提,0,考_年月,">="&$AJ$5,'
                       f'考_年月,"<="&$AJ$6)<>0,SUMIFS(收_净额,收_归类,"工资发放",收_人员,AM{r},收_冲工资,0,收_过账,0,'
                       f'收_日期,">="&$AJ$3,收_日期,"<="&$AJ$4)<>0),1,0))')
    # wording
    set_f(g, 'E4', '="欠薪从考勤起算月（"&YEAR(P_考勤起算)&"年"&MONTH(P_考勤起算)&"月）开始算：建账前欠薪＋应发－已发"',
          '="欠薪从考勤起算月（"&YEAR(P_考勤起算)&"年"&MONTH(P_考勤起算)&"月）开始算，在那以前就录了考勤的人从他第一个考勤月算：'
          '建账前欠薪＋应发－已发"')
    a2 = ws['A2'].value
    ws['A2'] = sub1(a2, '（建账前欠薪＋考勤起算月以来的应发－已发－抹零）',
                    '（建账前欠薪＋考勤起算月以来的应发－已发－抹零；在考勤起算月以前就录了考勤的人，从他第一个考勤月算）')
    p = wb['项目账']
    set_f(p, 'G14', '=TEXT(P_考勤起算,"yyyy年m月")&"起，',
          '=TEXT(P_考勤起算,"yyyy年m月")&"起（在那以前就录了考勤的人从他第一个考勤月起），')
    b = wb['资产负债表']
    b['A29'] = sub1(b['A29'].value, '考勤应发（考勤起算月以后）', '考勤应发（考勤起算月以后；在那以前就录了考勤的人从他第一个考勤月起）')
    lr = wb['利润表']
    lr['A39'] = sub1(lr['A39'].value, '考勤起算月以后；', '考勤起算月以后，在那以前就录了考勤的人从他第一个考勤月起；')


# ======================================================================================== 3/4. 税金（估算）
def _args(f, head):
    """the argument text of the first call that starts with `head` (e.g. 'SUMIFS(应_销项税,')"""
    i = f.index(head) + len(head)
    depth, j = 1, i
    while depth:
        depth += {'(': 1, ')': -1}.get(f[j], 0)
        j += 1
    return f[i:j - 1]


EST = '*(1+P_附加税率)'


def est_plus(f, prepaid=True):
    """估算 = (销项税−进项税)×(1＋附加) ＋ 印花税（开票额不含税×印花税率）［＋ 异地预缴］"""
    assert f.count(EST) == 1, f
    xs = _args(f, 'SUMIFS(应_销项税,')
    add = f'+(SUMIFS(应_开票额,{xs})-SUMIFS(应_销项税,{xs}))*P_印花税率'
    if prepaid:
        add += '+SUMIFS(收_异地税,' + xs.replace('应_日期', '收_日期').replace('应_项目', '收_项目') + ')'
    return f.replace(EST, EST + add)


def tax_company(wb):
    """利润表 row 18, 资产负债表 J13/K13, 盈亏平衡表 row 9, 项目利润表 AQ91: 印花税 and 异地预缴 join the estimate"""
    cells = {'利润表': [f'{CL(c)}18' for c in range(2, 17)], '资产负债表': ['J13', 'K13'],
             '盈亏平衡表': [f'{CL(c)}9' for c in range(2, 15)], '项目利润表': ['AQ91']}
    for sheet, refs in cells.items():
        ws = wb[sheet]
        for ref in refs:
            ws[ref] = est_plus(ws[ref].value)
    ws = wb['利润表']
    ws['A38'] = sub1(ws['A38'].value, '估算＝销项税（开票额 × 税率 ÷ (1＋税率)）− 进项税（应付登记里的专票），再乘 (1＋附加税率)，',
                     '估算＝销项税（开票额 × 税率 ÷ (1＋税率)）− 进项税（应付登记里的专票），再乘 (1＋附加税率)，再加印花税'
                     '（开票额不含税 × 印花税率）和异地预缴的税（预缴的不能用进项抵，两种口径都算成本），')
    ws = wb['资产负债表']
    ws['A30'] = sub1(ws['A30'].value, '选估算时＝按发票估算的税金（同利润表）− 已交的税费 ＋ 期初，',
                     '选估算时＝按发票估算的税金（同利润表，含印花税、异地预缴）− 已交的税费 ＋ 期初，')


def xiangmu_zhang(wb):
    ws = wb['项目账']
    assert ws['A24'].value == '毛利' and ws['A25'].value == '分摊管理费' and ws['A26'].value == '净利'
    xlmod.insert_rows(wb, ws, 24, 1, style_from=23)       # 印花税（估算）, under 增值税及附加 / 分摊的本地税
    xlmod.insert_rows(wb, ws, 27, 1, style_from=26)       # 企业所得税（估算）, under 分摊管理费
    assert ws['A25'].value == '毛利' and ws['A26'].value == '分摊管理费' and ws['A28'].value == '净利'
    for r in (24, 27):
        ws.merge_cells(f'A{r}:B{r}')
    est = 'P_税金口径="估算"'
    for c, start in (('C', '$AJ$7'), ('D', '$AJ$6')):
        old21 = ws[f'{c}21'].value
        vat = old21[old21.index('IF($AJ$3="",0,') + len('IF($AJ$3="",0,'):old21.rindex(f'),{c}22+{c}23)')]
        assert vat.startswith('(SUMIFS(应_销项税,') and vat.endswith(EST), vat
        ws[f'{c}21'] = f'={c}22+{c}23+{c}24'
        set_f(ws, f'{c}22', 'IF(OR($AJ$3="",P_税金口径="估算"),0,', 'IF($AJ$3="",0,')
        set_f(ws, f'{c}23', 'IF(OR($AJ$3="",P_税金口径="估算"),0,', f'IF($AJ$3="",0,IF({est},{vat},')
        ws[f'{c}23'] = ws[f'{c}23'].value[:-1] + '))'
        dates = f'应_日期,">="&{start},应_日期,"<="&$AJ$8'
        ws[f'{c}24'] = (f'=IF(OR($AJ$3="",P_税金口径<>"估算"),0,(SUMIFS(应_开票额,应_项目,$AJ$4,{dates})'
                        f'-SUMIFS(应_销项税,应_项目,$AJ$4,{dates}))*P_印花税率)')
        assert ws[f'{c}25'].value == f'={c}14-{c}20-{c}21', ws[f'{c}25'].value
        ws[f'{c}27'] = f'=IF(OR($AJ$3="",P_税金口径<>"估算"),0,ROUND(MAX(0,{c}25-{c}26)*P_所得税率,2))'
        assert ws[f'{c}28'].value == f'={c}25-{c}26', ws[f'{c}28'].value
        ws[f'{c}28'] = f'={c}25-{c}26-{c}27'
        assert ws[f'{c}29'].value == f'=IF(N({c}14)=0,"",{c}28/{c}14)', ws[f'{c}29'].value
    ws['E21'] = '=IF(P_税金口径="估算","＝下面三行：异地预缴＋增值税及附加（估算）＋印花税（估算）","＝下面三行：异地预缴＋分摊的本地税")'
    ws['A22'] = '　其中：异地预缴'
    assert ws['E22'].value == '收支登记「税款」选了这个项目的（异地预缴）'
    ws['E22'] = '收支登记「税款」「异地预缴税款」选了这个项目的：实缴、估算都算这个项目的成本（预缴的税不能用进项抵）'
    assert ws['A23'].value == '\u3000\u3000\u3000\u3000分摊的本地税'
    ws['A23'] = '=IF(P_税金口径="估算","　　　　增值税及附加（估算）","　　　　分摊的本地税")'
    ws['E23'] = ('=IF(P_税金口径="估算","开票销项税−收到的专票进项税，再乘（1＋附加税率）",'
                 '"没选项目的税款（本地交的）按当年开票额分到各项目，见【费用分摊】④")')
    ws['A24'] = '=IF(P_税金口径="估算","　　　　印花税（估算）","　　　　印花税")'
    ws['E24'] = ('=IF(P_税金口径="估算","开票额（不含税）×印花税率 "&TEXT(P_印花税率,"0.000%")&"（【基本信息】①）",'
                 '"实缴：交的印花税在上面「分摊的本地税」里")')
    ws['A27'] = '企业所得税（估算）'
    ws['E27'] = ('=IF(P_税金口径="估算","（毛利−分摊管理费）×企业所得税率 "&TEXT(P_所得税率,"0%")&"，亏损不算",'
                 '"实缴：交的企业所得税在上面税金里（本地税分摊），不另算")')
    assert ws['E28'].value == '毛利−分摊管理费'
    ws['E28'] = '毛利−分摊管理费−企业所得税'
    g18 = ws['G18'].value
    ws['G18'] = sub1(g18, '改成「估算」＝开票销项税−收到的专票进项税，再加附加税。',
                     '改成「估算」＝开票销项税−收到的专票进项税，再加附加税、印花税（开票额不含税×印花税率）。'
                     '两种口径下，异地预缴的税（「税款」或「异地预缴税款」选了这个项目）都算这个项目的成本；'
                     '企业所得税（估算）只在估算时算：（毛利−分摊管理费）×所得税率。')
    jinxiang(wb, ws)


JX_ROWS = [('专票 13%', '专票13%'), ('专票 9%', '专票9%'), ('专票 6%', '专票6%'), ('专票 3%', '专票3%'),
           ('普票 1%', '普票1%')]


def jinxiang(wb, ws):
    """③ 进项发票 of the selected project (N7:S17): 应付登记 已开票 by 发票类型 × 税率"""
    f = wb['_付']
    empty(f, ['T1', 'U1', 'T2', 'U2', 'T4001', 'U4001'])
    f['T1'], f['U1'] = '票档', '票税额'
    for r in FU_ROWS:
        f[f'T{r}'] = f'=IF(H{r}=0,"",IF(K{r}="","未填类型",K{r})&ROUND(J{r}*100,2)&"%")'
        f[f'U{r}'] = f'=IF(H{r}=0,0,ROUND(H{r}*J{r}/(1+J{r}),2))'
    add_name(wb, '付_票档', '_付!$T$2:$T$4001')
    add_name(wb, '付_票税额', '_付!$U$2:$U$4001')
    empty(ws, [f'{c}{r}' for r in range(7, 18) for c in 'NOPQRS'])
    sec, head, lab, num, tot = ws['A7'], ws['C8'], ws['A15'], ws['D15'], ws['A20']
    ws.merge_cells('N7:S7')
    copy_style(sec, ws['N7'])
    ws['N7'] = '③ 进项发票（这个项目收到的票：【应付登记】已开票金额，按发票类型、税率）'
    for c, t in zip('NPQRS', ('发票类型 / 税率', '本期\n价税合计', '本期\n税额', '开工至今\n价税合计', '开工至今\n税额')):
        copy_style(head, ws[f'{c}8'])
        ws[f'{c}8'] = t
    copy_style(head, ws['O8'])
    ws.merge_cells('N8:O8')
    per = {'P': ('付_已开票', '$AJ$7'), 'Q': ('付_票税额', '$AJ$7'), 'R': ('付_已开票', '$AJ$6'), 'S': ('付_票税额', '$AJ$6')}
    rows = JX_ROWS + [('其他（别的税率、没填类型）', None), ('合计', '')]
    for i, (label, key) in enumerate(rows):
        r = 9 + i
        ws.merge_cells(f'N{r}:O{r}')
        style = tot if key == '' else lab
        copy_style(style, ws[f'N{r}'])
        copy_style(style, ws[f'O{r}'])
        ws[f'N{r}'] = label
        for c, (col, start) in per.items():
            copy_style(tot if key == '' else num, ws[f'{c}{r}'])
            ws[f'{c}{r}'].number_format = num.number_format
            dates = f'付_开票日期,">="&{start},付_开票日期,"<="&$AJ$8'
            if key is None:
                ws[f'{c}{r}'] = f'={c}15-SUM({c}9:{c}13)'
            elif key == '':
                ws[f'{c}{r}'] = f'=IF($AJ$3="",0,SUMIFS({col},付_项目,$AJ$4,{dates}))'
            else:
                ws[f'{c}{r}'] = f'=IF($AJ$3="",0,SUMIFS({col},付_项目,$AJ$4,付_票档,"{key}",{dates}))'
    ws.merge_cells('N16:S17')
    copy_style(ws['G8'], ws['N16'])
    ws['N16'] = ('按【应付登记】的已开票金额（价税合计）、开票日期（空着＝那一行的日期）、税率和发票类型（空着＝【基本信息】⑦'
                 '供应商的默认）；税额＝价税合计×税率÷（1＋税率）。只有专票的税额能抵扣，上面「估算」的进项税只算专票。')


def xiangmu_lrb(wb):
    """项目利润表: Q／R follow the 税金口径 (估算: 增值税附加印花 | 异地预缴; 实缴: 异地预缴 | 分摊本地税); a new column
    企业所得税（估算） between 分摊管理费 and 净利; the reconciliation adds it back (the company 利润表 has no income tax)"""
    ws = wb['项目利润表']
    assert ws['T6'].value == '分摊管理费' and ws['U6'].value == '净利' and ws['V6'].value == '净利率'
    assert ws['Q6'].value == '=IF(P_税金口径="估算","税金（估算）","异地预缴税")'
    assert ws['R6'].value == '=IF(P_税金口径="估算","—","分摊本地税")'
    ws['Q6'] = '=IF(P_税金口径="估算","增值税附加印花（估算）","异地预缴税")'
    ws['R6'] = '=IF(P_税金口径="估算","异地预缴税","分摊本地税")'
    for r in range(8, 68):
        q, rr = ws[f'Q{r}'].value, ws[f'R{r}'].value
        dates = f'收_项目,$AA{r},收_日期,">="&$AR{r},收_日期,"<="&$AQ$4'
        yd = f'SUMIFS(收_异地税,{dates})'
        assert q.endswith(f',{yd}))'), q
        ws[f'Q{r}'] = est_plus(q, prepaid=False)
        ws[f'R{r}'] = sub1(rr, f'=IF($B{r}="","",IF(P_税金口径="估算",0,', f'=IF($B{r}="","",IF(P_税金口径="估算",{yd},')
        assert ws[f'U{r}'].value == f'=IF($B{r}="","",S{r}-T{r})', ws[f'U{r}'].value
    xlmod.insert_cols(wb, ws, CI('U'), 1, style_from=CI('T'))
    assert ws['V6'].value == '净利' and ws['F72'].value == '=IF(ISNUMBER($C$3),$V$7,"")'
    ws['U6'] = '企业所得税\n（估算）'
    ws['U7'] = '=SUM(U8:U67)'
    for r in range(8, 68):
        ws[f'U{r}'] = f'=IF($B{r}="","",IF(P_税金口径="估算",ROUND(MAX(0,S{r}-T{r})*P_所得税率,2),0))'
        ws[f'V{r}'] = f'=IF($B{r}="","",S{r}-T{r}-U{r})'
    ws['F72'] = '=IF(ISNUMBER($C$3),$V$7+$U$7,"")'
    assert ws['B72'].value == '各项目净利合计（上面合计行「净利」）'
    ws['B72'] = '各项目净利合计＋企业所得税（估算）（公司利润表不扣所得税）'
    ws['G72'] = '每个工程项目：确认收入−直接成本−税金−分摊管理费'
    # 估算: the taxes the company estimate has and the projects do not (no project / more than 60 projects)
    for col, f in (('AV', '=IF($B{r}="",0,SUMIFS(应_销项税,应_项目,$AB{r},应_日期,">="&$AR$3,应_日期,"<="&$AR$4))'),
                   ('AW', '=IF($B{r}="",0,SUMIFS(应_开票额,应_项目,$AB{r},应_日期,">="&$AR$3,应_日期,"<="&$AR$4))')):
        empty(ws, [f'{col}8', f'{col}67'])
        for r in range(8, 68):
            ws[f'{col}{r}'] = f.format(r=r)
    f74 = ws['F74'].value
    old = '(SUMIFS(付_进项税,付_开票日期,">="&$AR$3,付_开票日期,"<="&$AR$4)-SUM($AN$8:$AN$67))*(1+P_附加税率)'
    d = '日期,">="&$AR$3,应_日期,"<="&$AR$4'
    new = (old + '-(SUMIFS(应_销项税,应_' + d + ')-SUM($AV$8:$AV$67))*(1+P_附加税率)'
           '-((SUMIFS(应_开票额,应_' + d + ')-SUM($AW$8:$AW$67))-(SUMIFS(应_销项税,应_' + d + ')-SUM($AV$8:$AV$67)))*P_印花税率'
           '-(SUMIFS(收_异地税,收_日期,">="&$AR$3,收_日期,"<="&$AR$4)-SUM($R$8:$R$67))')
    ws['F74'] = sub1(f74, old, new)
    set_f(ws, 'B74', '"加：上面那些应付里专票的进项税（公司少交的税）"', '"加减：没进任何项目的进项税、销项税、印花税和异地预缴（估算）"')
    a2 = ws['A2'].value
    if '税金按【基本信息】①「税' in a2:
        ws['A2'] = a2 + '估算时税金＝增值税及附加＋印花税（开票额不含税×印花税率），异地预缴单独一列（两种口径都算成本）；' \
                        '企业所得税（估算）＝（毛利−分摊管理费）×所得税率，亏损不算，实缴时是 0（交的所得税在本地税里）。'


# ======================================================================================== 7. 资产负债表: 预付账款明细
PRE_N = 30


def prepaid(wb):
    h = wb['_汇']
    assert h['A249'].value == '供应商' and h['D249'].value == '余额负债日' and h['A752'].value == '不在名单里的'
    empty(h, ['E249', 'F249', 'E250', 'F749'])
    h['E249'], h['F249'] = '预付', '预付序'
    for r in range(250, 750):
        h[f'E{r}'] = f'=IF(ROUND(D{r},2)<0,1,0)'
        h[f'F{r}'] = f'=N(F{r - 1})+E{r}'
    ws = wb['资产负债表']
    assert ws['A67'].value == '合计（＝上面往来款：左边减右边）'
    empty(ws, [f'{c}{r}' for r in range(69, 69 + PRE_N + 5) for c in 'ABCDEF'])
    t0 = 69
    ws.merge_cells(f'A{t0}:F{t0}')
    copy_style(ws['A34'], ws[f'A{t0}'])
    ws[f'A{t0}'] = ('="预付账款按供应商（截至 "&TEXT(汇_负债日,"yyyy/m/d")&"）：付给他的钱比【应付登记】登记的应付多＝预付'
                    '（还没送货、还没结算，或者付错了家），合计就是上面的预付账款。每一笔看【应付对账】选这个供应商"')
    for c, t in zip('ABCDEF', ('供应商', '预付金额', '应付（期初＋应付登记）', '已付（冲应付的付款）', '最后一次付款', '说明')):
        copy_style(ws[f'{c}35'], ws[f'{c}{t0 + 1}'])
        ws[f'{c}{t0 + 1}'] = t
    for k in range(1, PRE_N + 1):
        r = t0 + 1 + k
        for c in 'ABCDEF':
            copy_style(ws[f'{c}36'], ws[f'{c}{r}'])
        for c in 'CD':                   # the 往来款 block has names / dates in these columns
            ws[f'{c}{r}'].number_format = ws[f'B{r}'].number_format
            ws[f'{c}{r}'].alignment = copy(ws[f'B{r}'].alignment)
        m = f'MATCH({k},_汇!$F$250:$F$749,0)'
        ws[f'A{r}'] = f'=IFERROR(INDEX(_汇!$A$250:$A$749,{m})&"","")'
        ws[f'B{r}'] = f'=IF($A{r}="","",-INDEX(_汇!$D$250:$D$749,{m}))'
        e = esc(f'$A{r}')
        ws[f'C{r}'] = (f'=IF($A{r}="","",INDEX(_汇!$B$250:$B$749,{m})+SUMIFS(付_应付额,付_供应商,{e},付_日期,"<="&汇_日负债日))')
        ws[f'D{r}'] = f'=IF($A{r}="","",-SUMIFS(收_净额,收_供应商,{e},收_冲应付,1,收_日期,"<="&汇_日负债日))'
        ws[f'E{r}'] = (f'=IF($A{r}="","",IF(COUNTIFS(收_供应商,{e},收_冲应付,1,收_日期,"<="&汇_日负债日)=0,"",'
                       f'_xlfn.MAXIFS(收_日期,收_供应商,{e},收_冲应付,1,收_日期,"<="&汇_日负债日)))')
        ws[f'E{r}'].number_format = 'yyyy/mm/dd'
        ws[f'F{r}'] = f'=IF($A{r}="","","多付了 "&TEXT(B{r},"#,##0.00"))'
    r1 = t0 + 2 + PRE_N
    for c in 'ABCDEF':
        copy_style(ws[f'{c}66'], ws[f'{c}{r1}'])
        copy_style(ws[f'{c}67'], ws[f'{c}{r1 + 1}'])
    ws[f'A{r1}'] = f'="其他（不在供应商名单里的、超过 {PRE_N} 家的）"'
    ws[f'B{r1}'] = f'=ROUND(汇_预付负债日-SUM(B{t0 + 2}:B{t0 + 1 + PRE_N}),2)'
    ws[f'A{r1 + 1}'] = '合计（＝上面预付账款）'
    ws[f'B{r1 + 1}'] = f'=ROUND(SUM(B{t0 + 2}:B{r1}),2)'
    ws[f'E{r1 + 1}'] = f'=IF(ROUND(B{r1 + 1}-C8,2)=0,"✓ 跟上面一致","✗ 跟上面差 "&TEXT(B{r1 + 1}-C8,"#,##0.00"))'
    ws.print_area = f'A1:F{r1 + 1}'


# ======================================================================================== 2. 利润表: 管理费用明细
MG_N = 40


def mgmt_detail(wb):
    s = wb['_收']
    empty(s, ['AX1', 'AX2', 'AX5001'])
    s['AX1'] = '管理费'
    for r in SHOU_ROWS:
        s[f'AX{r}'] = (f'=IF(OR(AC{r}="待摊费用",AND(AC{r}="公司费用",AB{r}<>"财务费用",AB{r}<>"营业外支出",'
                       f'AB{r}<>"未分类")),1,0)')
    add_name(wb, '收_管理费', '_收!$AX$2:$AX$5001')
    ws = wb['利润表']
    assert ws['A40'].value.startswith('管理费用＝费用归属「待摊费用」的全部')
    per = '收_日期,">"&汇_日利润起前,收_日期,"<="&汇_日利润止'
    # helpers in S:V (one row per 支出项目 / 收入项目), list in A:C
    h0 = 44
    items = [('支出项目_名称', 100), ('收入项目_名称', 40)]
    empty(ws, [f'{c}{r}' for r in range(42, h0 + 141) for c in 'ABCSTUV'])
    r = h0
    for nm, n in items:
        for i in range(1, n + 1):
            ws[f'S{r}'] = f'=INDEX({nm},{i})&""'
            ws[f'T{r}'] = f'=IF(S{r}="",0,-SUMIFS(收_净额,收_收支项目,{esc(f"S{r}")},收_管理费,1,{per}))'
            ws[f'U{r}'] = f'=IF(OR(S{r}="",ROUND(T{r},2)=0,COUNTIF($S${h0}:S{r - 1},{esc(f"S{r}")})>0),0,1)' \
                if r > h0 else f'=IF(OR(S{r}="",ROUND(T{r},2)=0),0,1)'
            ws[f'V{r}'] = f'=N(V{r - 1})+U{r}'
            r += 1
    hl = r - 1
    for c in 'STUV':
        ws.column_dimensions[c].hidden = True
    t0 = 42
    ws.merge_cells(f'A{t0}:P{t0}')
    copy_style(ws['A31'], ws[f'A{t0}'])
    ws[f'A{t0}'] = ('="管理费用明细（本期 "&TEXT(汇_利润起,"yyyy/m/d")&"～"&TEXT(汇_利润止,"yyyy/m/d")&"）：上面「管理费用」本期是这些加起来"')
    for c, t in zip('ABC', ('收支项目', '本期金额', '说明')):
        copy_style(ws['A5'], ws[f'{c}{t0 + 1}'])
        ws[f'{c}{t0 + 1}'] = t
    ws.merge_cells(f'C{t0 + 1}:P{t0 + 1}')
    lab, num = ws['A20'], ws['B20']
    r = t0 + 2
    copy_style(lab, ws[f'A{r}'])
    copy_style(num, ws[f'B{r}'])
    ws[f'A{r}'] = '管理人员工资（考勤：在办公室、没分到工程项目的）'
    ws[f'B{r}'] = '=SUMIFS(考_未分摊,考_计提,1,考_月,">"&汇_日利润起前,考_月,"<="&汇_日利润止)'
    ws[f'C{r}'] = '工资按考勤那个月算（单价×天数），发工资的时候是还欠薪，不再算一遍'
    for k in range(1, MG_N + 1):
        r = t0 + 2 + k
        copy_style(lab, ws[f'A{r}'])
        copy_style(num, ws[f'B{r}'])
        m = f'MATCH({k},$V${h0}:$V${hl},0)'
        ws[f'A{r}'] = f'=IFERROR(INDEX($S${h0}:$S${hl},{m}),"")'
        ws[f'B{r}'] = f'=IF($A{r}="","",INDEX($T${h0}:$T${hl},{m}))'
    r += 1
    copy_style(lab, ws[f'A{r}'])
    copy_style(num, ws[f'B{r}'])
    ws[f'A{r}'] = '其他（收支项目不在【基本信息】③④里的）'
    ws[f'B{r}'] = (f'=ROUND(-SUMIFS(收_净额,收_管理费,1,{per})-SUMIF($U${h0}:$U${hl},1,$T${h0}:$T${hl}),2)')
    r += 1
    copy_style(ws['A24'], ws[f'A{r}'])
    copy_style(ws['B24'], ws[f'B{r}'])
    ws[f'A{r}'] = '合计（＝上面管理费用本期）'
    ws[f'B{r}'] = f'=ROUND(SUM(B{t0 + 2}:B{r - 1}),2)'
    ws[f'C{r}'] = f'=IF(ROUND(B{r}-B20,2)=0,"✓ 跟上面「管理费用」本期一致","✗ 跟上面差 "&TEXT(B{r}-B20,"#,##0.00"))'
    r += 1
    copy_style(lab, ws[f'A{r}'])
    copy_style(num, ws[f'B{r}'])
    ws[f'A{r}'] = '参考：记在工程项目上的零星费用（不在管理费用）'
    ws[f'B{r}'] = f'=-SUMIFS(收_净额,收_成本类,"其他直接费",收_归属,"项目成本",{per})-SUMIFS(收_净额,收_成本类,"管理费用",收_归属,"项目成本",{per})'
    ws[f'C{r}'] = '例如「项目-期间费」「办公室-办公费」选了工程项目的：算那个项目的成本（营业成本「其他直接费」），不进管理费用'
    r += 1
    ws.merge_cells(f'A{r}:P{r + 1}')
    copy_style(ws['A40'], ws[f'A{r}'])
    ws[f'A{r}'] = ('要把某一笔算进管理费用：【收支登记】那一行的「项目名称」不选工程项目（选办公室），或者「费用归属」选待摊费用。'
                   '发给办公室人员的工资不算这里（工资按考勤月份算在第一行）；【工资汇总】可以看每个人应发、已发、欠薪。')
    for rr in range(t0 + 2, r):
        ws.merge_cells(f'C{rr}:P{rr}')


# ======================================================================================== 数据校验, 首页
def checks(wb):
    ws = wb['数据校验']
    assert ws['B41'].value.startswith('往来款没填对象的余额') and ws['A43'].value.startswith('④')
    empty(ws, [f'{c}42' for c in 'ABCDEF'])
    for c in 'ABCDEF':
        copy_style(ws[f'{c}41'], ws[f'{c}42'])
    ws['A42'] = 18
    ws['B42'] = '收支项目「异地预缴税款」没选工程项目的笔数（不知道是哪个项目交的，按本地税分摊）'
    ws['C42'] = ('=COUNTIFS(收_收支项目,"异地预缴税款",收_有效,1)-COUNTIFS(收_收支项目,"异地预缴税款",收_有效,1,收_项目,"?*")')
    ws['D42'] = '=IF(C42>0,"⚠","✓")'
    f4 = ws['F4'].value
    assert f4.endswith('+IF(ABS(C41)>=0.01,1,0)'), f4
    ws['F4'] = f4 + '+IF(C42>0,1,0)'


# ======================================================================================== 6. 月报打印
LR_ROWS = range(6, 26)       # 利润表 rows printed (一、收入合计 … 净利率)
BS_ROWS = range(6, 22)       # 资产负债表 rows printed (货币资金 … 合计)


def month_print(wb):
    lr, bs, home = wb['利润表'], wb['资产负债表'], wb['首页']
    assert lr['A6'].value == '一、收入合计' and lr['A24'].value.startswith('六、净利润') and lr['A25'].value.startswith('　　净利率')
    assert bs['A21'].value == '资产合计' and bs['D21'].value == '负债和所有者权益合计' and bs['A23'].value.startswith('核对')
    ws = wb.create_sheet('月报打印', index=wb.sheetnames.index('资产负债表') + 1)
    ws.sheet_properties.tabColor = copy(lr.sheet_properties.tabColor)
    ws.sheet_view.showGridLines = False
    for c, w in zip('ABCDEFGH', (32, 14, 14, 30, 15, 15, 3, 70)):
        ws.column_dimensions[c].width = w
    thin = Side(style='thin', color='FF808080')
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    f_title = Font(name='微软雅黑', size=16, bold=True)
    f_head = Font(name='微软雅黑', size=10, bold=True)
    f_txt = Font(name='微软雅黑', size=10)
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)

    def cell(ref, v, font=f_txt, fmt=None, align=None, border=False, src=None):
        c = ws[ref]
        if src is not None:
            copy_style(src, c)
        c.value = v
        c.font = font
        if fmt:
            c.number_format = fmt
        if align is not None:
            c.alignment = align
        if border:
            c.border = box
        return c

    money = lr['B11'].number_format
    pct = lr['B17'].number_format
    # ---- page 1: 利润表
    ws.merge_cells('A1:F1')
    cell('A1', '=P_公司&" 利 润 表"', f_title, align=center)
    ws.row_dimensions[1].height = 30
    cell('A2', '="编制单位："&P_公司')
    ws.merge_cells('C2:D2')
    cell('C2', '="所属期间："&P_年度&" 年 "&MONTH(P_截止)&" 月"&IF(P_截止<>DATE(YEAR(P_截止),MONTH(P_截止)+1,0),'
               '"（到 "&DAY(P_截止)&" 日）","")', align=Alignment(horizontal='center'))
    cell('F2', '单位：元', align=Alignment(horizontal='right'))
    ws.merge_cells('A3:D3')
    for ref, t in (('A3', '项　　　目'), ('E3', '本月金额'), ('F3', '本年累计金额')):
        cell(ref, t, f_head, align=center, border=True)
    for c in 'BCD':
        ws[f'{c}3'].border = box
    for i, r in enumerate(LR_ROWS):
        pr = 4 + i
        ws.merge_cells(f'A{pr}:D{pr}')
        bold = lr[f'A{r}'].font.b
        cell(f'A{pr}', f'=利润表!$A${r}&""', Font(name='微软雅黑', size=10, bold=bold), border=True,
             align=Alignment(vertical='center'))
        for c in 'BCD':
            ws[f'{c}{pr}'].border = box
        is_pct = r in (17, 25)
        fmt = pct if is_pct else money
        if is_pct:
            num, den = (16, 6) if r == 17 else (24, 6)
            e = f'=IF(N(E{4 + den - 6})=0,"",E{4 + num - 6}/E{4 + den - 6})'
        else:
            e = f'=IF(YEAR(P_截止)<>P_年度,"",INDEX(利润表!$D${r}:$O${r},MONTH(P_截止)))'
        cell(f'E{pr}', e, Font(name='微软雅黑', size=10, bold=bold), fmt, border=True)
        cell(f'F{pr}', f'=利润表!$C${r}', Font(name='微软雅黑', size=10, bold=bold), fmt, border=True)
    last = 4 + len(LR_ROWS) - 1
    cell(f'A{last + 2}', '负责人：', f_txt)
    cell(f'D{last + 2}', '审核：', f_txt)
    cell(f'F{last + 2}', '制表：', f_txt)
    p2 = last + 4
    ws.row_breaks.append(Break(id=p2 - 1))
    # ---- page 2: 资产负债表
    ws.merge_cells(f'A{p2}:F{p2}')
    cell(f'A{p2}', '=P_公司&" 资 产 负 债 表"', f_title, align=center)
    ws.row_dimensions[p2].height = 30
    cell(f'A{p2 + 1}', '="编制单位："&P_公司')
    ws.merge_cells(f'C{p2 + 1}:D{p2 + 1}')
    cell(f'C{p2 + 1}', '="日期："&TEXT(汇_负债日,"yyyy 年 m 月 d 日")', align=Alignment(horizontal='center'))
    cell(f'F{p2 + 1}', '单位：元', align=Alignment(horizontal='right'))
    for c, t in zip('ABCDEF', ('资　　产', '期末余额', '年初余额', '负债和所有者权益', '期末余额', '年初余额')):
        cell(f'{c}{p2 + 2}', t, f_head, align=center, border=True)
    for i, r in enumerate(BS_ROWS):
        pr = p2 + 3 + i
        for lab, end, beg, (cl, ce, cb) in (('A', 'C', 'B', 'ABC'), ('D', 'F', 'E', 'DEF')):
            bold = bs[f'{lab}{r}'].font.b
            fb = Font(name='微软雅黑', size=10, bold=bold)
            cell(f'{cl}{pr}', f'=资产负债表!${lab}${r}&""', fb, border=True, align=Alignment(vertical='center', wrap_text=True))
            cell(f'{ce}{pr}', f'=IF(资产负债表!${lab}${r}="","",资产负债表!${end}${r})', fb, money, border=True)
            cell(f'{cb}{pr}', f'=IF(资产负债表!${lab}${r}="","",资产负债表!${beg}${r})', fb, money, border=True)
    chk = p2 + 3 + len(BS_ROWS)
    cell(f'A{chk}', '核对：资产−负债−所有者权益（应为 0）', f_txt, border=True)
    cell(f'B{chk}', '=资产负债表!$C$23', f_txt, money, border=True)
    cell(f'C{chk}', '=资产负债表!$B$23', f_txt, money, border=True)
    cell(f'A{chk + 2}', '负责人：', f_txt)
    cell(f'D{chk + 2}', '审核：', f_txt)
    cell(f'F{chk + 2}', '制表：', f_txt)
    end = chk + 2
    # ---- how to use (not printed)
    link = lr['Q1']
    copy_style(link, ws['H1'])
    ws['H1'] = '← 回首页'
    ws['H1'].hyperlink = copy(link.hyperlink)
    ws['H1'].hyperlink.ref = 'H1'
    notes = ['月报打印（装订用）：第 1 页利润表（本月、本年累计），第 2 页资产负债表（期末、年初）。灰线以外不打印。',
             '1. 到【首页】把「截止日期」改成要装订的那个月：只填年月就行（例如 2026-1，算到 1 月 31 日）；「报表年度」空着或填那一年。',
             '2. 【资产负债表】右上角的黄格日期要空着（空着＝首页截止日）；【利润表】不用改。',
             '3. 回到这张表，文件 → 打印（打印范围已经设好，A4 竖着，两页）。',
             '4. 打完把【首页】截止日期清空（空着＝最后一笔记录那天），其他表就回到平常的样子。',
             '本月金额＝【利润表】那个月那一列；本年累计＝【利润表】「年累计」那一列（年初～截止日）；资产负债表＝【资产负债表】期末、年初两列。',
             '=IF(汇_负债日<>P_截止,"⚠ 【资产负债表】黄格填了 "&TEXT(汇_负债日,"yyyy-m-d")&"，跟首页截止日 "&TEXT(P_截止,"yyyy-m-d")'
             '&" 不一样：资产负债表不是这个月的，把那个黄格清空",IF(YEAR(P_截止)<>P_年度,"⚠ 首页报表年度跟截止日期不是同一年：'
             '报表年度空着或改成截止日期那一年","✓ 现在打出来是 "&P_年度&" 年 "&MONTH(P_截止)&" 月的利润表、"&TEXT(P_截止,"yyyy-m-d")&" 的资产负债表"))']
    for i, t in enumerate(notes):
        c = ws[f'H{3 + i}']
        c.value = t
        c.font = Font(name='微软雅黑', size=10, bold=(i == 0), color='FFC00000' if i == len(notes) - 1 else None)
        c.alignment = Alignment(vertical='top')    # one line each: a wrapped note would make the printed rows tall
    ws.print_area = f'A1:F{end}'
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = True
    # 首页: link under 报表
    assert home['B44'].value == '盈亏平衡表' and all(home.cell(45, c).value in (None, '') for c in range(2, 13))
    for c in 'BCDEF':
        copy_style(home[f'{c}43'], home[f'{c}45'])
    home['B45'] = '月报打印'
    home['B45'].hyperlink = copy(home['B43'].hyperlink)
    home['B45'].hyperlink.location = "'月报打印'!A1"
    home['B45'].hyperlink.ref = 'B45'
    home.merge_cells('C45:F45')
    home['C45'] = '每月装订：利润表（本月、本年累计）、资产负债表'
    return end


# ======================================================================================== run, report
def run_all(wb, log=print, perf_on=True):
    fix_panes(wb)
    period_ends(wb)
    log('止日期')
    params(wb)
    wage_start(wb)
    log('参数、欠薪起算')
    tax_company(wb)
    xiangmu_zhang(wb)
    log('项目账')
    xiangmu_lrb(wb)
    log('项目利润表')
    prepaid(wb)
    mgmt_detail(wb)
    checks(wb)
    end = month_print(wb)
    log('预付明细、管理费用明细、月报打印')
    rep = {'month_print_end': end}
    if perf_on:
        rep['perf'] = perf(wb)
        log('效能', rep['perf'])
    return rep


def _find(ws, col, text, r0, r1):
    for r in range(r0, r1 + 1):
        if ws[f'{col}{r}'].value == text:
            return r
    return None


def report(wb, rep):
    """key figures of the recalculated workbook (data_only)"""
    ok = True
    lr = wb['利润表']
    r = _find(lr, 'A', '合计（＝上面管理费用本期）', 42, 120)
    print('   利润表 管理费用 本期', lr['B20'].value, '2026年2月', lr['E20'].value, '| 明细合计', lr[f'B{r}'].value, lr[f'C{r}'].value)
    ok &= str(lr[f'C{r}'].value).startswith('✓')
    g = wb['工资汇总']
    r = _find(g, 'B', '张滨', 8, 307)
    print('   工资汇总 张滨：应发', g[f'F{r}'].value, '已发', g[f'G{r}'].value, '期末欠薪', g[f'H{r}'].value, '备注', g[f'I{r}'].value)
    ok &= abs((g[f'H{r}'].value or 0) - 46085.5) < 0.005
    b = wb['资产负债表']
    r = _find(b, 'A', '合计（＝上面预付账款）', 69, 120)
    rows = [(b[f'A{k}'].value, b[f'B{k}'].value) for k in range(71, 71 + PRE_N) if b[f'A{k}'].value]
    print('   资产负债表 预付账款', b['C8'].value, '明细', rows, '合计', b[f'B{r}'].value, b[f'E{r}'].value)
    ok &= str(b[f'E{r}'].value).startswith('✓')
    print('   资产负债表 应付工资', b['F8'].value, '核对', b['B23'].value, b['C23'].value)
    p = wb['项目账']
    print('   项目账', p['B3'].value, {p[f'A{k}'].value: (p[f'C{k}'].value, p[f'D{k}'].value) for k in range(21, 30)})
    print('   项目账 ③ 进项', {p[f'N{k}'].value: (p[f'P{k}'].value, p[f'Q{k}'].value, p[f'R{k}'].value, p[f'S{k}'].value)
                         for k in range(9, 16)})
    m = wb['月报打印']
    print('   月报打印', m['C2'].value, m['H9'].value)
    d = wb['数据校验']
    print('   数据校验 ✗', d['C4'].value, '⚠', d['F4'].value, '| 异地预缴税款没选项目', d['C42'].value)
    print('   首页 截止', wb['_参数']['B3'].value, '本年净利润', wb['首页']['E8'].value)
    return ok


def _split_top(s):
    """split a function's argument text on the top-level commas"""
    out, depth, cur, q = [], 0, '', False
    for ch in s:
        if ch == '"':
            q = not q
        if not q:
            if ch == '(':
                depth += 1
            elif ch == ')':
                depth -= 1
            elif ch == ',' and depth == 0:
                out.append(cur)
                cur = ''
                continue
        cur += ch
    out.append(cur)
    return out


def nest_and(f):
    """=IF(AND(a1,…,an),1,0) → =IF(a1,IF(a2,…IF(an,1,0)…,0),0): AND inside IF evaluates every argument (no short
    circuit), so the COUNTIFS of an empty name slot ran anyway"""
    assert f.startswith('=IF(AND(') and f.endswith('),1,0)'), f[:80]
    args = _split_top(f[len('=IF(AND('):-len('),1,0)')])
    assert len(args) >= 2, f[:80]
    out = '1'
    for a in reversed(args):
        out = f'IF({a},{out},0)'
    return '=' + out


def nest_if_and(f):
    """=IF(AND(a1,…,an),X,Y) with Y a literal → =IF(a1,IF(a2,…IF(an,X,Y)…,Y),Y)"""
    assert f.startswith('=IF(AND('), f[:80]
    i = len('=IF(AND(')
    depth, j, q = 1, i, False
    while depth:
        ch = f[j]
        if ch == '"':
            q = not q
        elif not q:
            depth += {'(': 1, ')': -1}.get(ch, 0)
        j += 1
    args = _split_top(f[i:j - 1])
    assert f[j] == ',' and f.endswith(')'), f[:80]
    rest = _split_top(f[j + 1:-1])
    assert len(rest) == 2 and rest[1] in ('0', '""', '1'), (rest, f[:80])
    out = rest[0]
    for a in reversed(args):
        out = f'IF({a},{out},{rest[1]})'
    return '=' + out


def perf(wb):
    """the heavy spots: LibreOffice full recalc 23 s on her 11-29 file; per sheet (freezing one sheet at a time):
    应付账款 4.9 s, 个人往来 4.0 s, 资金报表 2.3 s, 发票统计 1.9 s, 项目利润表 1.8 s, 工资表 1.3 s, _考 1.2 s.
    AND()/OR() inside IF evaluate every argument, so the list flags scanned 收/付/考 for all 500 empty name slots;
    the report SUMIFS compared supplier names as text with 3–5 criteria each."""
    done = {}
    S = wb['_收']
    P = wb['_付']
    # ① number keys in the helpers (supplier = its row in 供应商_名称; 0 = none)
    empty(S, ['AY1', 'AZ1', 'BA1', 'BB1', 'BC1', 'BD1', 'BE1', 'BF1', 'BG1', 'BH1', 'AY2', 'BH5001'])
    empty(P, ['V1', 'W1', 'V2', 'W4001'])
    S['AY1'], S['AZ1'], S['BA1'], S['BB1'] = '个人往来人', '供应商序', '冲付序', '直付序'
    S['BC1'], S['BD1'], S['BE1'] = '账户序', '转出序', '转入序'
    S['BF1'], S['BG1'], S['BH1'] = '人员序', '冲工资人', '工资人'
    P['V1'], P['W1'] = '供应商序', '应付序'
    for r in SHOU_ROWS:
        S[f'AY{r}'] = (f'=IF(OR(T{r}="个人借款",T{r}="报销还款",T{r}="备用金",T{r}="代收代付",AND(T{r}="工资发放",AA{r}=1)),X{r},'
                       f'IF(T{r}="往来款",AF{r},""))')
        S[f'AZ{r}'] = f'=IF(M{r}="",0,IFERROR(MATCH({esc(f"M{r}")},供应商_名称,0),0))'
        S[f'BA{r}'] = f'=IF(Y{r}=1,AZ{r},0)'
        S[f'BB{r}'] = f'=IF(AND(Y{r}=0,OR(T{r}="材料款",T{r}="分包款",T{r}="机械费")),AZ{r},0)'
        S[f'BC{r}'] = f'=IF(E{r}="",0,IFERROR(MATCH({esc(f"E{r}")},账户_名称,0),0))'
        S[f'BD{r}'] = f'=IF(T{r}="内部转账",BC{r},0)'
        S[f'BE{r}'] = f'=IF(T{r}="内部转账",IFERROR(MATCH({esc(f"O{r}")},账户_名称,0),0),0)'
        S[f'BF{r}'] = f'=IF(X{r}="",0,IFERROR(MATCH({esc(f"X{r}")},人员_姓名,0),0))'
        S[f'BG{r}'] = f'=IF(Z{r}=1,BF{r},0)'
        S[f'BH{r}'] = f'=IF(T{r}="工资发放",BF{r},0)'
    for r in FU_ROWS:
        P[f'V{r}'] = f'=IF(E{r}="",0,IFERROR(MATCH({esc(f"E{r}")},供应商_名称,0),0))'
        P[f'W{r}'] = f'=IF(V{r}=0,0,IF(OR(应付账款!$N$3="全部",F{r}=应付账款!$N$3),V{r},0))'
    for nm, col, rows in (('收_个人往来人', 'AY', 5001), ('收_供应商序', 'AZ', 5001), ('收_冲付序', 'BA', 5001),
                          ('收_直付序', 'BB', 5001), ('收_账户序', 'BC', 5001), ('收_转出序', 'BD', 5001),
                          ('收_转入序', 'BE', 5001), ('收_人员序', 'BF', 5001), ('收_冲工资人', 'BG', 5001),
                          ('收_工资人', 'BH', 5001), ('付_供应商序', 'V', 4001), ('付_应付序', 'W', 4001)):
        add_name(wb, nm, f'{"_收" if nm[0] == "收" else "_付"}!${col}$2:${col}${rows}')
    done['_收 AY:BH、_付 V:W 键'] = 10 * 5000 + 2 * 4000
    # ② 应付账款: the list flag (500 slots) in short-circuit order, the supplier list (150 rows) by number keys
    f = wb['应付账款']
    for r in range(6, 506):
        e, k = esc(f'BA{r}'), r - 5
        old = (f'=IF(AND(BA{r}<>"",OR(AND(BC{r}=1,OR(BB{r}<>0,COUNTIFS(收_供应商,{e},收_归类,"材料款",收_日期,"<="&$D$3)'
               f'+COUNTIFS(收_供应商,{e},收_归类,"分包款",收_日期,"<="&$D$3)+COUNTIFS(收_供应商,{e},收_归类,"机械费",收_日期,"<="&$D$3)>0)),'
               f'COUNTIFS(付_供应商,{e},付_有效,1,付_类型,$Z$3,付_日期,"<="&$D$3)>0)),1,0)')
        new = (f'=IF(BA{r}="",0,IF(COUNTIFS(付_应付序,{k},付_有效,1,付_日期,"<="&$D$3)>0,1,IF(BC{r}<>1,0,IF(BB{r}<>0,1,'
               f'IF(COUNTIFS(收_冲付序,{k},收_日期,"<="&$D$3)+COUNTIFS(收_直付序,{k},收_日期,"<="&$D$3)>0,1,0)))))')
        set_f(f, f'CA{r}', old, new)
    for r in range(6, 206):           # project slots of ②
        g = f[f'CB{r}'].value
        assert g.startswith(f'=IF(AND(INDEX(项目_名称,{r - 5})<>"",OR('), (r, g[:60])
        f[f'CB{r}'] = nest_and(g)
    assert f['CB206'].value is None
    three = ''.join(f'{"+" if i else ""}SUMIFS(收_净额,收_供应商,$Y{{r}},收_冲应付,0,收_归类,"{t}",收_日期,">="&$I$3,收_日期,"<="&$D$3)'
                    for i, t in enumerate(('材料款', '分包款', '机械费')))
    n = 0
    for r in range(19, 169):
        for c in 'DEHIJKLMNPRTV':
            v = f[f'{c}{r}'].value
            m = v.count(f'付_供应商,$Y{r},付_类型,$Z$3,')
            assert m >= 1, (r, c, v[:80])
            f[f'{c}{r}'] = v.replace(f'付_供应商,$Y{r},付_类型,$Z$3,', f'付_应付序,$W{r},')
            n += m
        for c in 'DFU':
            v = f[f'{c}{r}'].value
            assert v.count(f'收_供应商,$Y{r},收_冲应付,1,') == 1, (r, c, v[:80])
            f[f'{c}{r}'] = v.replace(f'收_供应商,$Y{r},收_冲应付,1,', f'收_冲付序,$W{r},')
            n += 1
        set_f(f, f'S{r}', '(' + three.format(r=r) + ')', f'SUMIFS(收_净额,收_直付序,$W{r},收_日期,">="&$I$3,收_日期,"<="&$D$3)')
        n += 3
    done['应付账款 CA/CB 500、清单 SUMIFS'] = n
    # ②b 发票统计: the supplier flags (500 slots) and the supplier list (rows 40–89) by the supplier number
    v = wb['发票统计']
    for r in range(5, 505):
        k = r - 4
        e = esc(f'INDEX(供应商_名称,{k})')
        set_f(v, f'CB{r}', f'COUNTIFS(付_供应商,{e},', f'COUNTIFS(付_供应商序,{k},', count=2)
    n = 0
    for r in range(40, 90):
        for c in 'CDFGHIJLM':
            set_f(v, f'{c}{r}', f'付_供应商,{esc(f"$A{r}")},', f'付_供应商序,$P{r},')
            n += 1
    done['发票统计 CB 500、清单 SUMIFS'] = n
    # ②c 资金报表 ① 各账户 (40 slots × 30 SUMIFS) and 个人往来's 个人户 transfers: account number instead of the name
    z = wb['资金报表']
    n = 0
    for r in range(5, 45):
        e, k = esc(f'$AB{r}'), r - 4
        for c in ('AF', 'AG', 'AH', 'AJ', 'AK', 'AL', 'AM', 'AN', 'AO', 'AP', 'AQ', 'AR', 'AS', 'AT', 'AU', 'AV', 'AW',
                  'AX', 'AY', 'BH', 'BI', 'BJ', 'BK', 'BL', 'BM'):
            v = z[f'{c}{r}'].value
            m0 = v.count(e)
            assert m0 >= 1, (r, c, v[:80])
            v = v.replace(f'收_对方账户,{e},收_归类,"内部转账",', f'收_转入序,{k},')
            v = v.replace(f'收_账户,{e},收_归类,"内部转账",', f'收_转出序,{k},')
            v = v.replace(f'收_账户,{e},', f'收_账户序,{k},')
            assert e not in v, (r, c, v[:120])
            z[f'{c}{r}'] = v
            n += m0
    g = wb['个人往来']
    for r in range(10, 50):
        for c in ('BF', 'BG', 'BH'):
            set_f(g, f'{c}{r}', f'收_对方账户,{esc(f"BB{r}")},收_归类,"内部转账",', f'收_转入序,{r - 9},')
            n += 1
    done['资金报表、个人往来 账户 SUMIFS'] = n
    # ②d 期末余额表: the five person blocks (500 slots each) by the person number
    q = wb['期末余额表']
    n = 0
    for base, cat, pairs in (
            (908, '应付工资', [('考_计提,1,考_姓名,{e},', '考_计提人,{k},'), ('收_冲工资,1,收_人员,{e},', '收_冲工资人,{k},')]),
            (1409, '个人借款', [('收_归类,"个人借款",收_人员,{e},', '收_人员序,{k},收_归类,"个人借款",')]),
            (1910, '备用金', [('收_归类,"备用金",收_人员,{e},', '收_人员序,{k},收_归类,"备用金",')]),
            (2411, '代收代付', [('收_归类,"代收代付",收_人员,{e},', '收_人员序,{k},收_归类,"代收代付",'),
                            ('收_归类,"工资发放",收_过账,1,收_人员,{e},', '收_人员序,{k},收_归类,"工资发放",收_过账,1,')]),
            (2912, '个人垫付', [('收_归类,"报销还款",收_人员,{e},', '收_人员序,{k},收_归类,"报销还款",')])):
        for r in range(base + 1, base + 501):
            k = r - base
            assert q[f'AA{r}'].value == f'="{cat}"' and q[f'AB{r}'].value == f'=INDEX(人员_姓名,{k})&""', (r, q[f'AA{r}'].value)
            e = esc(f'INDEX(人员_姓名,{k})&""')
            for a, b in pairs:
                set_f(q, f'AD{r}', a.format(e=e), b.format(k=k))
                n += 1
    done['期末余额表 人员 SUMIFS'] = n
    # ③ 个人往来: who has 往来 — one COUNTIFS on the 收 key instead of six
    g = wb['个人往来']
    for r in range(10, 510):
        m = f'BM{r}'
        six = (f'COUNTIFS(收_人员,{m},收_归类,"个人借款",收_日期,"<="&$F$4)+COUNTIFS(收_人员,{m},收_归类,"报销还款",收_日期,"<="&$F$4)'
               f'+COUNTIFS(收_人员,{m},收_归类,"备用金",收_日期,"<="&$F$4)+COUNTIFS(收_人员,{m},收_归类,"代收代付",收_日期,"<="&$F$4)'
               f'+COUNTIFS(收_人员,{m},收_归类,"工资发放",收_过账,1,收_日期,"<="&$F$4)'
               f'+COUNTIFS(收_往来对象,{m},收_归类,"往来款",收_日期,"<="&$F$4)')
        set_f(g, f'CB{r}', six, f'COUNTIFS(收_个人往来人,{m},收_日期,"<="&$F$4)')
    done['个人往来 CB'] = 500
    # ④ AND guards → nested IF (list flags of 500/200 name slots; the 收/付/考 rows that look up the project)
    for sheet, col, rows, head in (('工资表', 'CB', range(7, 507), 'AV{r}<>""'),
                                   ('用工成本表', 'CA', range(11, 511), 'BG{r}<>""'),
                                   ('应付对账', 'CA', range(6, 206), 'INDEX(项目_名称,{k})<>"",$Z$3<>""'),
                                   ('应收账款', 'CH', range(7, 207), '$BY{r}<>""'),
                                   ('_收', 'AJ', SHOU_ROWS, 'AC{r}="项目成本",W{r}<>""'),
                                   ('_付', 'R', FU_ROWS, 'N{r}=1,D{r}<>""'),
                                   ('_考', 'AN', KAO_ROWS, 'K{r}=1,E{r}=0')):
        ws = wb[sheet]
        k0 = rows[0] - 1
        for r in rows:
            v = ws[f'{col}{r}'].value
            assert v.startswith('=IF(AND(' + head.format(r=r, k=r - k0) + ','), (sheet, r, v[:70])
            ws[f'{col}{r}'] = nest_if_and(v)
        done[f'{sheet} {col}'] = len(rows)
    # ⑤ _考 抹零 sort: SMALL only for the keys there are (2000 × SMALL over 2000 before)
    k = wb['_考']
    empty(k, ['BX1', 'BY1', 'BZ1', 'BY2', 'BZ2001'])
    k['BX1'] = '=COUNT($BK$2:$BK$2001)'
    # person number keys for 工资汇总 (136 people × 10 SUMIFS compared the name as text)
    k['BY1'], k['BZ1'] = '人员序', '计提人'
    for r in KAO_ROWS:
        k[f'BY{r}'] = f'=IF(D{r}="",0,IFERROR(MATCH({esc(f"D{r}")},人员_姓名,0),0))'
        k[f'BZ{r}'] = f'=IF(AN{r}=1,BY{r},0)'
    add_name(wb, '考_人员序', '_考!$BY$2:$BY$2001')
    add_name(wb, '考_计提人', '_考!$BZ$2:$BZ$2001')
    h = wb['工资汇总']
    n = 0
    for r in range(8, 508):
        a, m = f'$AH{r}', f'AM{r}'
        for c, pairs in (('AQ', [(f'考_姓名,{m},考_计提,1,', f'考_计提人,{a},'), (f'收_冲工资,1,收_人员,{m},', f'收_冲工资人,{a},')]),
                         ('AR', [(f'考_姓名,{m},', f'考_人员序,{a},')]),
                         ('AS', [(f'考_姓名,{m},', f'考_人员序,{a},', 2)]),
                         ('AT', [(f'收_归类,"工资发放",收_人员,{m},', f'收_工资人,{a},')]),
                         ('AU', [(f'考_姓名,{m},考_计提,1,', f'考_计提人,{a},'), (f'收_冲工资,1,收_人员,{m},', f'收_冲工资人,{a},')]),
                         ('AV', [(f'考_姓名,{m},考_计提,0,', f'考_人员序,{a},考_计提,0,'),
                                 (f'收_归类,"工资发放",收_人员,{m},', f'收_工资人,{a},')]),
                         ('BQ', [(f'考_姓名,{m},', f'考_人员序,{a},')])):
            for pr in pairs:
                set_f(h, f'{c}{r}', pr[0], pr[1], pr[2] if len(pr) > 2 else 1)
                n += pr[2] if len(pr) > 2 else 1
        assert f'AL{r}' in h[f'AL{r}'].coordinate and h[f'AL{r}'].value == f'=INDEX(人员_姓名,$AH{r})&""', (r, h[f'AL{r}'].value)
    done['工资汇总 人员 SUMIFS'] = n
    for r in KAO_ROWS:
        n = r - 1
        set_f(k, f'BP{r}', f'=IFERROR(SMALL($BK$2:$BK$2001,{n}),"")', f'=IF({n}>$BX$1,"",SMALL($BK$2:$BK$2001,{n}))')
    done['_考 BP'] = len(KAO_ROWS)
    # ⑥ 发票登记: WPS made the row-colour rule cover A5:XFD15 (16384 columns)
    ws = wb['发票登记']
    for cf in list(ws.conditional_formatting):
        if str(cf.sqref) == 'A5:XFD15':
            rules = cf.rules
            del ws.conditional_formatting._cf_rules[cf]
            for rule in rules:
                ws.conditional_formatting.add('A5:T15', rule)
            done['发票登记 条件格式 A5:XFD15→A5:T15'] = 1
    return done
