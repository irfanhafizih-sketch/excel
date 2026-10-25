"""A066 third revision (三次修改, 2026-10-25): the 12 problems found after the second revision, fixed on the workbook the
client uploaded on 10.24 (her data stays as it is).
- 资金报表 / 账户明细 (2–6): 收入、支出 follow the column the amount was entered in: a negative amount in the 支出 column
  (a payment that came back) lowers 支出 instead of counting as 收入; 个人借款 (net) and money coming back into a
  personal account go to the new column 「本期其他资金流入」.
- 项目利润表 (1): 补充协议、签证、结算调整（扣款为负）、应收总额 next to 合同额 (【应收登记】 up to 止).
- 考勤工资 (7–10): column 「加班项目」: the 加班/补贴 of that row goes to that project (no 加班项目 = spread by days as
  before); 扣款 no longer lowers the labour cost, it is 营业外收入; a person whose wages are all paid except less than
  基本信息 ① 「欠薪抹零」 (default 1 元) gets that remainder written off (营业外收入) on his last month; 项目5～8 visible
  in 考勤工资 and 工资表.
- 应付账款 (11): 期初未付（本期起前一天）＋本期应付－本期已付＝期末未付; the cumulative figures move to the right.
- 首页截止日 when empty (12): the last date in 收支登记、应收登记、应付登记 or 考勤工资 (was 收支登记 only).
These edits use the row numbers and formulas of the 10.24 upload (asserts check them); they are not for later files."""
import re
from copy import copy

from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.cell_range import MultiCellRange
from openpyxl.worksheet.datavalidation import DataValidation

import xlmod
from r66common import add_name, copy_style, esc

KAO_ROWS = range(2, 2002)
SHOU_ROWS = range(2, 5002)
SLOTS = [('P', 'Q', 'R', 'D'), ('S', 'T', 'U', 'F'), ('V', 'W', 'X', 'H'), ('Y', 'Z', 'AA', 'J'),
         ('AB', 'AC', 'AD', 'L'), ('AE', 'AF', 'AG', 'N'), ('AH', 'AI', 'AJ', 'P'), ('AK', 'AL', 'AM', 'R')]
# (_考 project, days, amount, 考勤工资 project column)


def fix_panes(wb):
    """WPS saves the scroll position as the pane's top-left cell; xlmod re-freezes at that cell after structural
    edits, so put it back to the real freeze cell first."""
    for ws in wb.worksheets:
        p = ws.sheet_view.pane
        if p is not None and p.state in ('frozen', 'frozenSplit'):
            p.topLeftCell = f'{CL(int(p.xSplit or 0) + 1)}{int(p.ySplit or 0) + 1}'


def empty(ws, refs):
    for ref in refs:
        assert ws[ref].value in (None, ''), (ws.title, ref, ws[ref].value)


def style_col(ws, src, dst, rows):
    for r in rows:
        copy_style(ws[f'{src}{r}'], ws[f'{dst}{r}'])


def remerge(ws, old, new):
    """replace merged range `old` by `new` (after a shift the old range's placeholder cells may already be gone, so
    drop the range itself instead of unmerging cell by cell)"""
    hit = [mr for mr in ws.merged_cells.ranges if mr.coord == old]
    assert len(hit) == 1, (ws.title, old)
    ws.merged_cells.remove(hit[0])
    ws.merge_cells(new)


# ---------------------------------------------------------------- 1. names: 考_应发 split into 应付 / 计成本
# 考_应发 (J) stays what the worker is owed for the month (单价×天数＋加班补贴－扣款); 考_应付 = 应发 − 抹零 is what
# the wage liability uses; 考_计成本 = 单价×天数＋加班补贴 is the labour cost (扣款 and 抹零 are 营业外收入).
SWAPS = {  # sheet -> (cells to 考_应付, cells to 考_计成本, cells that keep 考_应发)
    '工资表': (['Z3'] + [f'Z{r}' for r in range(7, 157)], [], [f'X{r}' for r in range(7, 157)]),
    '工资汇总': ([f'AQ{r}' for r in range(8, 508)] + [f'AU{r}' for r in range(8, 508)] + ['AJ10']
             + [f'N{r}' for r in range(32, 92)], [],
             ['AJ8'] + [f'AS{r}' for r in range(8, 508)] + [f'AV{r}' for r in range(8, 508)]
             + [f'L{r}' for r in range(32, 92)]),
    '资产负债表': (['E8', 'F8'], ['J11', 'K11', 'J23', 'K23'], []),
    '期末余额表': ([f'AD{r}' for r in range(909, 1409)], [], []),
    '利润表': ([], [f'{CL(c)}{r}' for r in (13, 26) for c in range(2, 17)], []),
    '项目利润表': ([], ['AM86'], []),
    '盈亏平衡表': ([], [f'{CL(c)}8' for c in range(2, 15)], []),
    '数据校验': ([], [], [f'F{r}' for r in range(502, 652)]),
}


def swap_names(wb):
    done = {}
    for ws in wb.worksheets:
        hits = {c.coordinate for c in ws._cells.values() if isinstance(c.value, str) and '考_应发' in c.value}
        if not hits:
            continue
        pay, cost, keep = SWAPS.get(ws.title, ([], [], []))
        assert hits == set(pay) | set(cost) | set(keep), (ws.title, sorted(hits - set(pay) - set(cost) - set(keep))[:5],
                                                          sorted((set(pay) | set(cost) | set(keep)) - hits)[:5])
        for refs, new in ((pay, '考_应付'), (cost, '考_计成本')):
            for ref in refs:
                ws[ref].value = ws[ref].value.replace('考_应发', new)
        done[ws.title] = (len(pay), len(cost), len(keep))
    assert set(done) == set(SWAPS), set(SWAPS) - set(done)
    return done


# ---------------------------------------------------------------- 2. 参数: 最后记录日, 欠薪抹零
def params(wb):
    p = wb['_参数']
    assert p['A5'].value == '最后流水日'
    p['A5'] = '最后记录日'
    p['B5'] = ('=IF(MAX(收_日期,应_日期,付_日期,考_月)>0,MAX(收_日期,应_日期,付_日期,考_月),'
               'IF(ISNUMBER(基本信息!$B$8),基本信息!$B$8,DATE(2026,1,1)))')
    # 基本信息 ①: one more setting under 税金口径, the note moves down a row (first: the move would also shift a
    # formula that already points at B18)
    ws = wb['基本信息']
    assert ws['A17'].value == '税金口径' and str(ws['A18'].value).startswith('税金口径：')
    empty(ws, ['A23', 'B23'])
    h = {r: ws.row_dimensions[r].height for r in range(17, 24)}
    xlmod.shift_region(wb, ws, 18, 22, 1, 2, dr=1)
    ws.row_dimensions[18].height = h[17]            # the setting row; the note keeps its total height
    ws.row_dimensions[23].height = max(h[18] or 15, h[23] or 15)
    copy_style(ws['A17'], ws['A18'])
    copy_style(ws['B17'], ws['B18'])
    ws['A18'] = '欠薪抹零（元）'
    ws['B18'] = 1
    ws['B18'].number_format = '0.00'
    dv = DataValidation(type='decimal', operator='between', formula1='0', formula2='1000', allow_blank=True,
                        showErrorMessage=True, errorTitle='欠薪抹零', error='填 0～1000 的金额（0＝不抹零）')
    dv.add('B18')
    ws.add_data_validation(dv)
    ws['A19'] = (ws['A19'].value + '\n欠薪抹零：每个月的工资到下个月发完以后（隔几个月才再来上班的，到他再来的前一个月），'
                 '只剩不到这个数的零头（例如应发 200.8 只发了 200），零头记到那个月的营业外收入，欠薪就是 0；填 0＝不抹。')
    empty(p, ['A21', 'B21'])
    p['A21'] = '欠薪抹零'
    p['B21'] = '=IF(ISNUMBER(基本信息!$B$18),MAX(0,基本信息!$B$18),1)'
    copy_style(p['A20'], p['A21'])
    copy_style(p['B20'], p['B21'])
    add_name(wb, 'P_抹零', '_参数!$B$21')
    # 首页 wording
    h = wb['首页']
    h['H4'] = h['H4'].value.replace('（最后一笔流水 ', '（最后一笔记录 ')
    h['A2'] = h['A2'].value.replace('空着＝最后一笔流水那天', '空着＝最后一笔记录那天：收支、应收、应付、考勤里最晚的日期')
    h['B5'] = h['B5'].value.replace('空着＝最后一笔流水那年 / 那天', '空着＝最后一笔记录（收支、应收、应付、考勤）那年 / 那天')


# ---------------------------------------------------------------- 3. 收: 收入额 / 其他流入 / 支出额 for the fund reports
SHOU_NEW = [
    ('AU', '收入额', '=IF(OR(S{r}=0,T{r}="内部转账",T{r}="个人借款"),0,H{r})'),
    ('AV', '其他流入', '=IF(S{r}=0,0,IF(T{r}="个人借款",H{r}-I{r},IF(AND(T{r}<>"内部转账",U{r}="个人户"),MAX(-I{r},0),0)))'),
    ('AW', '支出额', '=IF(OR(S{r}=0,T{r}="内部转账",T{r}="个人借款"),0,IF(U{r}="个人户",MAX(I{r},0),I{r}))'),
]


def shou(wb):
    ws = wb['_收']
    assert ws['H1'].value == '收入' and ws['I1'].value == '支出' and ws['T1'].value == '归类' and ws['U1'].value == '账户类型'
    for col, title, f in SHOU_NEW:
        empty(ws, [f'{col}1', f'{col}2'])
        ws[f'{col}1'] = title
        for r in SHOU_ROWS:
            ws[f'{col}{r}'] = f.format(r=r)
        add_name(wb, '收_' + title, f'_收!${col}$2:${col}$5001')


# ---------------------------------------------------------------- 4. 资金报表
def zijin(wb):
    ws = wb['资金报表']
    assert ws['E8'].value.startswith('本期收入') and ws['F8'].value.startswith('互转转入')
    assert ws['P123'].value.startswith('全年收入') and ws['Q123'].value.startswith('全年支出')
    # helpers (rows 5..44, one per account)
    per = '收_日期,">="&$B$5,收_日期,"<="&$D$5'
    yr = '收_日期,">="&$AA$4,收_日期,"<="&$AA$5'
    empty(ws, ['BL4', 'BM4', 'BL5', 'BM5'])
    ws['BL4'], ws['BM4'] = '其他流入', '全年其他流入'
    for r in range(5, 45):
        assert ws[f'AI{r}'].value == f'=ROUND(AF{r}+AG{r}+BH{r}-AH{r}-BI{r},2)'
        acc = f'收_账户,{esc(f"$AB{r}")}'
        one = lambda name, when: f'=IF($AB{r}="",0,ROUND(SUMIFS({name},{acc},{when}),2))'
        ws[f'AG{r}'], ws[f'AH{r}'], ws[f'BL{r}'] = one('收_收入额', per), one('收_支出额', per), one('收_其他流入', per)
        ws[f'AX{r}'], ws[f'AY{r}'], ws[f'BM{r}'] = one('收_收入额', yr), one('收_支出额', yr), one('收_其他流入', yr)
        ws[f'AI{r}'] = f'=ROUND(AF{r}+AG{r}+BL{r}+BH{r}-AH{r}-BI{r},2)'
    # ① columns F..K -> G..L, new F = 其他资金流入;  ④ Q..S -> R..T, new Q
    ws.print_area = None
    xlmod.shift_region(wb, ws, 7, 31, 6, 11, dc=1)
    xlmod.shift_region(wb, ws, 122, 146, 17, 19, dc=1)
    ws.print_area = 'A1:T204'
    style_col(ws, 'E', 'F', range(8, 32))
    ws['F8'] = '本期其他资金流入\n（个人借款、个人户收回的钱）'
    ws['E8'] = '本期收入\n（不含账户互转、个人借款）'
    ws['H8'] = '本期支出\n（不含账户互转；退回来的冲减）'
    n = 0
    for r in range(9, 31):
        e = ws[f'E{r}'].value or ''
        m = re.match(r'=SUMIFS\(\$AG\$5:\$AG\$44,\$AE\$5:\$AE\$44,(\d)\)$', e)
        if e.startswith('=IF($Z'):
            ws[f'F{r}'] = f'=IF($Z{r}=0,"",INDEX($BL$5:$BL$44,$Z{r}))'
            n += 1
        elif m:
            ws[f'F{r}'] = f'=SUMIFS($BL$5:$BL$44,$AE$5:$AE$44,{m.group(1)})'
        elif e == '=SUM($AG$5:$AG$44)':
            ws[f'F{r}'] = '=SUM($BL$5:$BL$44)'
        else:
            raise AssertionError(('资金报表', r, e))
    assert n == 18, n
    ws['A7'] = ('① 各账户本期收支（收入、支出按【收支登记】的收入栏、支出栏算：支出栏记的负数＝打出去又退回来的钱，冲减支出；'
                '个人借款（借进来减还回去的净额，负数＝还的比借的多）、个人户收回的钱放「其他资金流入」；账户之间互转单独两列；'
                '期初＝起日前一天的余额）')
    ws['A2'] = ws['A2'].value.replace(
        '支出栏记的负数（退款、借进来的钱）按实际方向算成收入。',
        '收入、支出按【收支登记】记在哪一栏算：支出栏记的负数（材料款、工资打出去又退回来）冲减支出，不算收入；'
        '老板们的个人借款（支出栏记负数借进来、正数还回去）不算收入支出，单独放「本期其他资金流入」（净额）；'
        '个人户里支出栏记的负数（工人退回到他手上的钱）也放「其他资金流入」。')
    assert '其他资金流入' in ws['A2'].value
    # ② check against ① (rev2 compared with 支出 instead of 期末)
    ws['E89'] = ('=IF(ROUND(C89-(J30-D30),2)=0,"✓ 本期净增加＝①全部账户期末−期初",'
                 '"⚠ 跟①全部账户余额的变化差 "&ROUND(C89-(J30-D30),2))')
    # ④
    style_col(ws, 'P', 'Q', range(123, 147))
    ws['Q123'] = '全年其他资金流入\n（个人借款、个人户收回的）'
    ws['R123'] = '全年支出\n（不含互转；退回的冲减）'
    for r in range(124, 146):
        p = ws[f'P{r}'].value
        m = re.match(r'=SUMIFS\(\$AX\$5:\$AX\$44,\$AE\$5:\$AE\$44,(\d)\)$', p or '')
        if p == f'=IF($Z{r}=0,"",INDEX($AX$5:$AX$44,$Z{r}))':
            ws[f'Q{r}'] = f'=IF($Z{r}=0,"",INDEX($BM$5:$BM$44,$Z{r}))'
        elif m:
            ws[f'Q{r}'] = f'=SUMIFS($BM$5:$BM$44,$AE$5:$AE$44,{m.group(1)})'
        elif p == '=SUM($AX$5:$AX$44)':
            ws[f'Q{r}'] = '=SUM($BM$5:$BM$44)'
        else:
            raise AssertionError(('资金报表 ④', r, p))
    remerge(ws, 'A122:R122', 'A122:T122')
    assert ws['R146'].value == '=$AA$9'
    ws['R146'] = None
    ws['A146'] = '="其中：账户之间互转（全年转入＝全年转出）"&IF(ROUND(S145-T145,2)=0," ✓"," ⚠ 对不上，看【数据校验】")'
    for c in 'FGHIJK':
        ws.column_dimensions[c].width = 14
    for c in 'LMNOPQ':
        ws.column_dimensions[c].width = 15
    for c in 'RST':
        ws.column_dimensions[c].width = 13


# ---------------------------------------------------------------- 5. 账户明细
def zhanghu(wb):
    ws = wb['账户明细']
    assert ws['E8'].value == '收入' and ws['F8'].value == '支出' and ws['G8'].value == '余额' and ws['L8'].value.startswith('收支登记')
    ws.print_area = None
    xlmod.shift_region(wb, ws, 5, 1508, 6, 12, dc=1)
    ws.print_area = 'A1:M1508'
    for old, new in (('A1:L1', 'A1:M1'), ('A2:L2', 'A2:M2'), ('H4:L4', 'H4:M4')):
        remerge(ws, old, new)
    style_col(ws, 'E', 'F', range(5, 1509))
    # summary (rows 5-6)
    ws['E5'] = '本期收入\n（不含互转、个人借款）'
    ws['F5'] = '其他资金流入\n（个人借款、个人户收回的）'
    ws['H5'] = '本期支出\n（不含互转；退回的冲减）'
    acc = esc('$AA$3')
    when = '收_日期,">="&$E$4,收_日期,"<="&$G$4'
    for col, name in (('E', '收_收入额'), ('F', '收_其他流入'), ('H', '收_支出额')):
        ws[f'{col}6'] = f'=ROUND(IF($AA$3="",SUMIFS({name},{when}),SUMIFS({name},收_账户,{acc},{when})),2)'
    assert ws['J6'].value == '=ROUND(D6+E6+G6-H6-I6,2)', ws['J6'].value
    ws['J6'] = '=ROUND(D6+E6+F6+G6-H6-I6,2)'
    # listing: E 收入, F 其他资金流入, G 支出, H 余额
    ws['F8'] = '其他资金流入'
    for r in range(9, 1509):
        y, v, w = f'$Y{r}', f'$V{r}', f'$W{r}'
        tr = f'INDEX(收_归类,{y})="内部转账"'
        assert ws[f'H{r}'].value == f'=IF({y}=0,"",ROUND({"$D$6" if r == 9 else f"H{r - 1}"}+E{r}-G{r},2))', (r, ws[f'H{r}'].value)
        ws[f'E{r}'] = (f'=IF({y}=0,"",IF({w}=1,INDEX(收_流出,{y}),IF({v}=1,INDEX(收_流入,{y})+INDEX(收_流出,{y}),'
                       f'IF({tr},INDEX(收_流入,{y}),INDEX(收_收入额,{y})))))')
        ws[f'F{r}'] = f'=IF({y}=0,"",IF(OR({w}=1,{v}=1,{tr}),0,INDEX(收_其他流入,{y})))'
        ws[f'G{r}'] = (f'=IF({y}=0,"",IF({w}=1,INDEX(收_流入,{y}),IF({v}=1,INDEX(收_流入,{y})+INDEX(收_流出,{y}),'
                       f'IF({tr},INDEX(收_流出,{y}),INDEX(收_支出额,{y})))))')
        ws[f'H{r}'] = f'=IF({y}=0,"",ROUND({"$D$6" if r == 9 else f"H{r - 1}"}+E{r}+F{r}-G{r},2))'
    a2 = ws['A2'].value
    i = a2.find('（上面汇总')
    assert i > 0
    ws['A2'] = (a2[:i] + '（收入、支出按【收支登记】记在哪一栏算：支出栏记的负数＝打出去又退回来的钱，冲减支出；个人借款、'
                '个人户里支出栏记负数收回来的钱放「其他资金流入」；账户之间互转上面汇总单独列「互转转入」「互转转出」，'
                '下面每一笔照收入、支出列。）')
    for c, w_ in (('E', 19), ('F', 19), ('G', 19), ('H', 19), ('I', 13), ('J', 14), ('K', 16), ('L', 28), ('M', 9)):
        ws.column_dimensions[c].width = w_


# ---------------------------------------------------------------- 6. 项目利润表
def xiangmu(wb):
    ws = wb['项目利润表']
    assert ws['F6'].value == '合同额' and ws['G6'].value == '收入'
    ying = '+SUMIFS(考_营业外,考_计提,1,考_年月,">="&(YEAR($AM$3)*100+MONTH($AM$3)),考_年月,"<="&(YEAR($AM$4)*100+MONTH($AM$4)))'
    assert ws['AL81'].value == '其他收入' and ws['AM81'].value.startswith('=SUMIFS(收_净额,收_归类,"其他收入"')
    ws['AM81'] = ws['AM81'].value + ying
    f77 = ws['F77'].value
    assert f77.startswith('=IF(ISNUMBER($C$3),SUMIFS(收_净额,收_归类,"其他收入"') and f77.endswith(',"")')
    ws['F77'] = f77[:-len(',"")')] + ying + ',"")'
    ws['B77'] = '加：其他收入（利息收入等）、工资扣款和欠薪抹零（营业外收入）'
    ws['G77'] = '工资扣款、欠薪抹零是公司的营业外收入，不算到项目'
    # 4 columns after 合同额
    xlmod.insert_cols(wb, ws, 7, 4, style_from=6)
    nc = lambda L: CL(CI(L) + 4) if CI(L) >= 7 else L          # old column -> new
    key, stop = nc('W'), f'${nc("AM")}$4'
    ws['G6'], ws['H6'], ws['I6'], ws['J6'] = '补充协议', '签证', '结算调整\n（扣款为负）', '应收总额'
    for r in range(8, 68):
        assert ws[f'{key}{r}'].value == f'=IF($B{r}="","",SUBSTITUTE(SUBSTITUTE(SUBSTITUTE($B{r},"~","~~"),"*","~*"),"?","~?"))'
        s = lambda t: f'SUMIFS(应_金额,应_项目,${key}{r},应_类型,"{t}",应_日期,"<="&{stop})'
        ws[f'G{r}'] = f'=IF($B{r}="","",{s("补充协议")})'
        ws[f'H{r}'] = f'=IF($B{r}="","",{s("签证")})'
        ws[f'I{r}'] = f'=IF($B{r}="","",{s("结算调整")}-{s("扣款")})'
        ws[f'J{r}'] = f'=IF($B{r}="","",N(F{r})+G{r}+H{r}+I{r})'
    for c in 'GHIJ':
        ws[f'{c}7'] = f'=SUM({c}8:{c}67)'
    # header bands: contract columns belong to 「项目」, the period text starts right after them
    remerge(ws, 'A4:F4', 'A4:J4')
    remerge(ws, 'A5:F5', 'A5:J5')
    for r, old, new in ((3, 'K3:W3', 'G3:W3'),):
        v = ws['K3'].value
        st = copy(ws['K3']._style)
        ws.unmerge_cells(old)
        ws['K3'] = None
        ws['G3'] = v
        ws['G3']._style = st
        ws.merge_cells(new)
    # reconciliation block: 说明 right after 金额
    for r in range(71, 82):
        ref = f'K{r}:U{r}'
        if ref not in {str(m) for m in ws.merged_cells.ranges}:
            continue
        v, st = ws[f'K{r}'].value, copy(ws[f'K{r}']._style)
        ws.unmerge_cells(ref)
        ws[f'K{r}'] = None
        for c in range(7, 11):
            ws.cell(r, c).value = None
        ws[f'G{r}'] = v
        ws[f'G{r}']._style = st
        ws.merge_cells(f'G{r}:U{r}')
    ws['A2'] = ws['A2'].value.replace(
        '每个工程项目一行；',
        '每个工程项目一行；合同额后面是【应收登记】到「止」日的补充协议、签证、结算调整（扣款为负），加起来＝应收总额'
        '（跟【应收账款】一样，不含建账前的期初应收）；')
    ws['A2'] = ws['A2'].value.replace('人工按考勤；', '人工按考勤（工资按天数分到工地，加班补贴算加班项目；扣款不减人工，记公司营业外收入）；')


# ---------------------------------------------------------------- 7. 考勤工资 + _考
def kaoqin(wb):
    ws = wb['考勤工资']
    assert (ws['U4'].value, ws['V4'].value, ws['W4'].value) == ('加班/补贴', '扣款', '备注')
    xlmod.insert_cols(wb, ws, 22, 1, style_from=21)
    ws['V4'] = '加班项目\n（空＝按天数分）'
    ws.column_dimensions['V'].width = 12
    for dv in ws.data_validations.dataValidation:
        sq = str(dv.sqref)
        if dv.type == 'decimal':
            assert sq.endswith('S5:W1903'), sq
            dv.sqref = MultiCellRange(sq.replace('S5:W1903', 'S5:U1903 W5:W1903'))
        elif dv.type == 'list' and dv.formula1 == '项目列表':
            proj = dv
    ndv = copy(proj)
    ndv.sqref = MultiCellRange('V5:V1903')
    ws.add_data_validation(ndv)
    for c in 'LMNOPQRS':
        ws.column_dimensions[c].hidden = False
    ws['A2'] = ws['A2'].value.replace(
        '在公司（办公室）的天数项目选「办公室」，进管理费再摊。',
        '在公司（办公室）的天数项目选「办公室」，进管理费再摊。加班/补贴：「加班项目」选了哪个项目，这一行的加班补贴就全算'
        '那个项目的人工（可以选这一行没有的工地，会自动补进空的项目栏）；空着＝按天数分到各工地。扣款（罚款等）记公司的'
        '营业外收入，不冲减人工成本，工人的应发＝单价×天数＋加班补贴－扣款。一个月的工资到下个月发完以后只剩不到 1 元零头的'
        '（【基本信息】①「欠薪抹零」可以改），自动抹掉记那个月的营业外收入。')
    assert '加班项目' in ws['A2'].value
    # ---- _考
    k = wb['_考']
    heads = {'BF': '加班项目', 'BG': '加班', 'BH': '扣款', 'BI': '加班槽', 'BJ': '计成本', 'BK': '序键', 'BL': '抹零',
             'BM': '应付', 'BN': '营业外'}
    # BP..BW: every person-month (last row of that person in that month) sorted by person, then month; the check after
    # each month: what is left of the wages up to that month once the payments of the following month (or up to the
    # month before his next month on site) are in, less what was already written off; under P_抹零 = written off
    table = {'BP': '序', 'BQ': '行', 'BR': '人', 'BS': '月', 'BT': '查到', 'BU': '余额', 'BV': '已抹', 'BW': '本次抹'}
    for c, h in list(heads.items()) + list(table.items()) + [('BO', None)]:
        empty(k, [f'{c}1', f'{c}2'])
        k[f'{c}1'] = h
    raw = lambda col, r: f'TRIM(INDEX(考勤工资!${col}$4:${col}$19899,$A{r}+1)&"")'
    for r in KAO_ROWS:
        e = esc(f'D{r}')
        base = (f'IF(F{r}="月薪",I{r}*IF(H{r}>0,G{r}/H{r},1/MAX(1,COUNTIFS(考_姓名,{e},考_年月,C{r}))),I{r}*G{r})')
        assert k[f'J{r}'].value == (f'=IF(OR(K{r}=0,E{r}=1),0,ROUND({base}+N(INDEX(考勤工资!$U$4:$U$19899,$A{r}+1))'
                                    f'-N(INDEX(考勤工资!$W$4:$W$19899,$A{r}+1)),2))'), (r, k[f'J{r}'].value)
        amts = '+'.join(f'{a}{r}' for _, _, a, _ in SLOTS)
        assert k[f'L{r}'].value == f'=J{r}-({amts})'
        k[f'BF{r}'] = f'={raw("V", r)}'
        k[f'BG{r}'] = f'=IF(K{r}=1,N(INDEX(考勤工资!$U$4:$U$19899,$A{r}+1)),0)'
        k[f'BH{r}'] = f'=IF(K{r}=1,N(INDEX(考勤工资!$W$4:$W$19899,$A{r}+1)),0)'
        # slot of the overtime: the slot with that project, else the first empty slot, else -1
        f = '-1'
        for i in range(8, 0, -1):
            f = f'IF({raw(SLOTS[i - 1][3], r)}="",{i},{f})'
        for i in range(8, 0, -1):
            f = f'IF({raw(SLOTS[i - 1][3], r)}=BF{r},{i},{f})'
        k[f'BI{r}'] = f'=IF(OR(BF{r}="",K{r}=0),0,{f})'
        k[f'BJ{r}'] = f'=IF(OR(K{r}=0,E{r}=1),0,ROUND({base}+BG{r},2))'
        k[f'J{r}'] = f'=IF(OR(K{r}=0,E{r}=1),0,ROUND(BJ{r}-BH{r},2))'
        for i, (p, q, a, col) in enumerate(SLOTS, 1):
            assert k[f'{p}{r}'].value == f'={raw(col, r)}', (r, p, k[f'{p}{r}'].value)
            assert k[f'{a}{r}'].value == (f'=IF(OR(J{r}=0,G{r}=0,{p}{r}=""),0,IF(IFERROR(INDEX(项目_类型,MATCH({p}{r},'
                                          f'项目_名称,0)),"")="工程",J{r}*{q}{r}/G{r},0))'), (r, a, k[f'{a}{r}'].value)
            k[f'{p}{r}'] = f'=IF($BI{r}={i},$BF{r},{raw(col, r)})'
            k[f'{a}{r}'] = (f'=IF(OR(BJ{r}=0,{p}{r}=""),0,IF(IFERROR(INDEX(项目_类型,MATCH({p}{r},项目_名称,0)),"")="工程",'
                            f'IF(G{r}=0,0,(BJ{r}-IF(BI{r}>0,BG{r},0))*{q}{r}/G{r})+IF(BI{r}={i},BG{r},0),0))')
        k[f'L{r}'] = f'=BJ{r}-({amts})'
        k[f'BK{r}'] = (f'=IF(AN{r}=0,"",IF(COUNTIFS(考_姓名,{e},考_计提,1,考_年月,C{r},考_n,">"&A{r})>0,"",'
                       f'IFERROR(MATCH(D{r},人员_姓名,0),600+MATCH(D{r},考_姓名,0))*1000000+C{r}))')
        k[f'BL{r}'] = f'=IF(BK{r}="",0,IFERROR(INDEX($BW$2:$BW$2001,MATCH(BK{r},$BP$2:$BP$2001,0)),0))'
        k[f'BM{r}'] = f'=J{r}-BL{r}'
        k[f'BN{r}'] = f'=IF(AN{r}=1,BH{r}+BL{r},0)'
        # sorted table, slot r - 1
        n = esc(f'BR{r}')
        prev = '0' if r == 2 else f'IF(BR{r - 1}=BR{r},BV{r - 1},0)'
        k[f'BP{r}'] = f'=IFERROR(SMALL($BK$2:$BK$2001,{r - 1}),"")'
        k[f'BQ{r}'] = f'=IF(BP{r}="","",MATCH(BP{r},$BK$2:$BK$2001,0))'
        k[f'BR{r}'] = f'=IF(BQ{r}="","",INDEX($D$2:$D$2001,BQ{r}))'
        k[f'BS{r}'] = f'=IF(BQ{r}="","",INDEX($C$2:$C$2001,BQ{r}))'
        k[f'BT{r}'] = (f'=IF(BQ{r}="","",IF(BR{r + 1}=BR{r},MAX(DATE(INT(BS{r}/100),MOD(BS{r},100)+2,1)-1,'
                       f'DATE(INT(BS{r + 1}/100),MOD(BS{r + 1},100),1)-1),2958465))')
        k[f'BU{r}'] = (f'=IF(BQ{r}="","",ROUND(SUMIFS(人员_期初欠薪,人员_姓名,{n})+SUMIFS(期初_金额,期初_类型,"应付工资",期初_对象,{n})'
                       f'+SUMIFS(考_应发,考_姓名,{n},考_计提,1,考_年月,"<="&BS{r})+SUMIFS(收_净额,收_冲工资,1,收_人员,{n},'
                       f'收_日期,"<="&BT{r}),2))')
        k[f'BW{r}'] = (f'=IF(BQ{r}="",0,IF(AND(ABS(BU{r}-{prev})>=0.005,ABS(BU{r}-{prev})<P_抹零),ROUND(BU{r}-{prev},2),0))')
        k[f'BV{r}'] = f'=IF(BQ{r}="",0,{prev}+BW{r})'
        m = k[f'M{r}'].value
        assert m.startswith('=IF(AND(D')
        k[f'M{r}'] = (f'=IF(AND(BF{r}<>"",BI{r}=-1),"✗ 8 个项目栏都填满了，加班项目「"&BF{r}&"」放不下（这一行的加班先按天数分，'
                      f'另起一行填加班）",IF(AND(BF{r}<>"",BG{r}=0,K{r}=1),"⚠ 填了加班项目「"&BF{r}&"」，没填加班/补贴金额",'
                      + m[1:] + '))')
    for c, h in heads.items():
        add_name(wb, '考_' + h, f'_考!${c}$2:${c}$2001')


# ---------------------------------------------------------------- 8. 工资表 / 工资汇总 / 利润表 / 资产负债表 notes and rows
def wages(wb):
    t = wb['工资表']
    for c in 'LMNOPQRS':
        t.column_dimensions[c].hidden = False
    t['AF5'] = '人工成本\n（按天数分，加班按加班项目）'
    t['A2'] = t['A2'].value.replace('（建账前欠薪＋考勤起算月以来的应发－已发）',
                                    '（建账前欠薪＋考勤起算月以来的应发－已发－抹零）')
    t['A2'] = t['A2'].value.replace('列出这个月考勤的每一行：每个工地几天、应发多少；',
                                    '列出这个月考勤的每一行：每个工地几天（8 个工地都显示）、应发多少（单价×天数＋加班补贴－扣款）；')
    for r in range(7, 157):
        old = t[f'AA{r}'].value
        note = f'INDEX(考勤工资!$X$4:$X$19899,AI{r}+1)&""'
        assert old == (f'=IF(AP{r}="",IF(AI{r}>0,{note},""),IF(IF(AI{r}>0,{note},"")="",AP{r},AP{r}&"；"&'
                       f'IF(AI{r}>0,{note},"")))'), (r, old)
        t[f'AA{r}'] = (f'=MID(IF(AP{r}="","","；"&AP{r})&IF(AI{r}=0,"",IF({note}="","","；"&{note})'
                       f'&IF(INDEX(考_加班项目,AI{r})="","","；加班补贴算「"&INDEX(考_加班项目,AI{r})&"」")'
                       f'&IF(INDEX(考_抹零,AI{r})=0,"","；欠薪零头 "&TEXT(INDEX(考_抹零,AI{r}),"0.00")&" 抹掉（营业外收入）")),2,500)')
    s = wb['工资汇总']
    assert s['K7'].value == '合计（＝应发合计）'
    s['K7'] = '合计（＝应发＋扣款）'
    s['A2'] = s['A2'].value.replace('＋应发－已发＝期末欠薪', '＋应发－已发－抹零＝期末欠薪').replace(
        '人工金额＝考勤应发按天数分到各工地，在办公室的算「公司管理」，合计＝应发合计',
        '人工金额＝工资（单价×天数）按天数分到各工地，加班补贴算加班项目（没填按天数分），在办公室的算「公司管理」；'
        '扣款不减人工（记营业外收入），所以合计＝应发＋扣款')
    assert '抹零' in s['A2'].value and '应发＋扣款' in s['A2'].value
    empty(s, ['BQ7', 'BQ8'])
    s['BQ7'] = '抹零'
    for r in range(8, 508):
        s[f'BQ{r}'] = (f'=IF(OR(AL{r}="",AN{r}=1),0,SUMIFS(考_抹零,考_姓名,AM{r},考_年月,">="&$AJ$5,考_年月,"<="&$AJ$6))')
    for r in range(8, 308):
        i = s[f'I{r}'].value
        assert i.endswith(',""))))'), (r, i)
        s[f'I{r}'] = (i[:-len('""))))')] + f'IF(INDEX($BQ$8:$BQ$507,AY{r})=0,"","欠薪零头 "&TEXT(INDEX($BQ$8:$BQ$507,AY{r}),'
                      f'"0.00")&" 已抹掉（记营业外收入）")' + '))))')
    # 资产负债表: 营业外收入 in the cumulative profit
    b = wb['资产负债表']
    for col, when in (('J', '汇_日年初前'), ('K', '汇_日负债日')):
        assert b[f'{col}7'].value == f'=SUMIFS(收_净额,收_归类,"其他收入",收_日期,"<="&{when})'
        b[f'{col}7'] = b[f'{col}7'].value + f'+SUMIFS(考_营业外,考_计提,1,考_月,"<="&{when})'
    b['I7'] = '其他收入（含工资扣款、欠薪抹零）'
    # 盈亏平衡表 note
    y = wb['盈亏平衡表']
    y['A23'] = y['A23'].value.replace('利息收入、营业外支出、未分类收支不算在这里',
                                      '利息收入、工资扣款和欠薪抹零（营业外收入）、营业外支出、未分类收支不算在这里')
    # 利润表: new row 9 营业外收入
    p = wb['利润表']
    crits = {}
    for c in range(2, 17):
        L = CL(c)
        m = re.match(r'=SUMIFS\(考_计成本,(考_计提,1,考_月,[^()]*)\)-SUMIFS\(考_未分摊', p[f'{L}13'].value)
        assert m, (L, p[f'{L}13'].value[:80])
        crits[L] = m.group(1)
        assert p[f'{L}6'].value == f'={L}7+{L}8', (L, p[f'{L}6'].value)
    xlmod.insert_rows(wb, p, 9, 1, style_from=8)
    p['A9'] = '　　营业外收入（工资扣款、欠薪抹零）'
    for L, cr in crits.items():
        p[f'{L}9'] = f'=SUMIFS(考_营业外,{cr})'
        p[f'{L}6'] = f'={L}7+{L}8+{L}9'
    p['A2'] = p['A2'].value.replace('应付登记挂账的、考勤应发的工资都算进成本',
                                    '应付登记挂账的、考勤的工资（单价×天数＋加班补贴）都算进成本，工资扣款和欠薪抹零记营业外收入')
    p['A39'] = p['A39'].value.replace('考勤工资按考勤应发算（考勤起算月以后）',
                                      '考勤工资按考勤算（单价×天数＋加班补贴，考勤起算月以后；扣款、欠薪抹零不减成本，记收入合计里的营业外收入）')
    assert '营业外收入' in p['A2'].value and '营业外收入' in p['A39'].value


# ---------------------------------------------------------------- 9. 应付账款: by 本期起
def yingfu(wb):
    ws = wb['应付账款']
    assert ws['D17'].value == '期初应付' and ws['T17'].value == '本期应付' and ws['U17'].value == '本期已付'
    for r in range(19, 169):
        x, y, w = f'$X{r}', f'$Y{r}', f'$W{r}'
        bb = f'{x}*INDEX($BB$6:$BB$505,{w})'
        reg = f'SUMIFS(付_应付额,付_供应商,{y},付_类型,$Z$3,付_日期,'
        pay = f'SUMIFS(收_净额,收_供应商,{y},收_冲应付,1,收_日期,'
        assert ws[f'D{r}'].value == f'=IF({w}=0,"",{bb})'
        assert ws[f'G{r}'].value == f'=IF({w}=0,"",E{r}-F{r})'
        assert ws[f'I{r}'].value == f'=IF({w}=0,"",E{r}-D{r}-H{r})'
        ws[f'D{r}'] = f'=IF({w}=0,"",{bb}+{reg}"<"&$I$3)+{x}*{pay}"<"&$I$3))'
        ws[f'E{r}'] = f'=IF({w}=0,"",{reg}">="&$I$3,付_日期,"<="&$D$3))'
        ws[f'F{r}'] = f'=IF({w}=0,"",-{x}*{pay}">="&$I$3,收_日期,"<="&$D$3))'
        ws[f'G{r}'] = f'=IF({w}=0,"",D{r}+E{r}-F{r})'
        ws[f'I{r}'] = f'=IF({w}=0,"",{reg}"<="&$D$3)-H{r})'
        direct = '+'.join(f'SUMIFS(收_净额,收_供应商,{y},收_冲应付,0,收_归类,"{t}",收_日期,">="&$I$3,收_日期,"<="&$D$3)'
                          for t in ('材料款', '分包款', '机械费'))
        ws[f'S{r}'] = f'=IF({w}=0,"",-{x}*({direct}))'
        ws[f'T{r}'] = f'=IF({w}=0,"",{bb}+{reg}"<="&$D$3))'
        ws[f'U{r}'] = f'=IF({w}=0,"",-{x}*{pay}"<="&$D$3))'
    heads = {'D17': '期初未付\n（本期起前一天）', 'E17': '本期应付\n（登记）', 'F17': '本期已付', 'G17': '期末未付\n（负数＝多付了）',
             'H17': '已开票\n（累计到截至日）', 'I17': '未开票\n（累计登记−已开票）', 'S17': '本期直接付款\n（没登记应付）',
             'T17': '累计应付\n（期初＋登记）', 'U17': '累计已付', 'V17': '本期开票'}
    for ref, v in heads.items():
        ws[ref] = v
    # summary by type (rows 7..10)
    for r in range(7, 11):
        assert ws[f'D{r}'].value == f'=C{r}+SUMIFS(付_应付额,付_类型,B{r},付_日期,"<="&$D$3)'
        ws[f'C{r}'] = (f'=SUMIFS($BB$6:$BB$505,供应商_类型,B{r})+SUMIFS(付_应付额,付_类型,B{r},付_日期,"<"&$I$3)'
                       f'+SUMIFS(收_净额,$BF$6:$BF$5005,B{r},收_日期,"<"&$I$3)')
        ws[f'D{r}'] = f'=SUMIFS(付_应付额,付_类型,B{r},付_日期,">="&$I$3,付_日期,"<="&$D$3)'
        ws[f'E{r}'] = f'=-SUMIFS(收_净额,$BF$6:$BF$5005,B{r},收_日期,">="&$I$3,收_日期,"<="&$D$3)'
        ws[f'F{r}'] = f'=C{r}+D{r}-E{r}'
        ws[f'H{r}'] = f'=SUMIFS(付_应付额,付_类型,B{r},付_日期,"<="&$D$3)-G{r}'
    for ref, v in {'C6': '期初未付\n（本期起前一天）', 'D6': '本期应付\n（登记）', 'E6': '本期已付', 'F6': '期末未付\n（负数＝多付了）',
                   'G6': '已开票\n（累计到截至日）', 'H6': '未开票\n（累计登记−已开票）'}.items():
        ws[ref] = v
    ws['A5'] = '汇总：按类型（本期起～截至日；包工包料的分包，材料那部分算材料）'
    ws['A14'] = '① 按供应商（本期起～截至日；只列有数的；类型选了就只看这一类）'
    ws.unmerge_cells('T16:V16')
    ws['T16'] = '累计（到截至日）'
    ws.merge_cells('T16:U16')
    ws['V16'] = '本期'
    copy_style(ws['T16'], ws['V16'])
    empty(ws, ['D16', 'E16', 'F16', 'G16'])
    ws['D16'] = '本期（本期起～截至日）'
    copy_style(ws['T16'], ws['D16'])
    ws.merge_cells('D16:G16')
    a2 = ws['A2'].value
    old = '应付＝期初＋【应付登记】；已付＝【收支登记】里「供应商名称」选了这家的付款（专户、老板/员工微信付的都算）；'
    assert old in a2
    ws['A2'] = a2.replace(old, '期初未付＝本期起前一天还欠的（建账期初＋以前登记的应付－以前付的）；本期应付＝本期起～截至日【应付登记】'
                               '的；本期已付＝这段时间【收支登记】里「供应商名称」选了这家的付款（专户、老板/员工微信付的都算）；'
                               '期末未付＝期初＋本期应付－本期已付；开票、未开票和右边的「累计应付、累计已付」都是到截至日累计的；')


def restore_print_areas(path):
    """put back the print areas that end at a row worked out by a formula (openpyxl drops them when it loads the
    file): replace the entry when there is one, else add it next to the other print areas, in sheet order"""
    import shutil
    import zipfile
    from revise66 import DYNAMIC_PRINT_AREAS
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'xl/workbook.xml':
                text = data.decode('utf-8')
                sheets = re.findall(r'<sheet [^>]*?name="([^"]+)"', text)
                for sheet, area in DYNAMIC_PRINT_AREAS.items():
                    idx = sheets.index(sheet)
                    entry = f'<definedName name="_xlnm.Print_Area" localSheetId="{idx}">{area}</definedName>'
                    pat = re.compile(rf'<definedName name="_xlnm.Print_Area" localSheetId="{idx}"[^>]*>[^<]*</definedName>')
                    text, n = pat.subn(lambda m: entry, text)
                    if n:
                        continue
                    later = [m for m in re.finditer(r'<definedName name="_xlnm.Print_Area" localSheetId="(\d+)"', text)
                             if int(m.group(1)) > idx]
                    at = later[0].start() if later else text.index('</definedNames>')
                    text = text[:at] + entry + text[at:]
                data = text.encode('utf-8')
            zout.writestr(item, data)
    shutil.move(tmp, path)


def run_all(wb, log=print):
    fix_panes(wb)
    rep = {'swaps': swap_names(wb)}
    params(wb)
    log('参数')
    shou(wb)
    zijin(wb)
    log('资金报表')
    zhanghu(wb)
    log('账户明细')
    xiangmu(wb)
    log('项目利润表')
    kaoqin(wb)
    log('考勤工资')
    wages(wb)
    log('工资、利润表')
    yingfu(wb)
    log('应付账款')
    return rep
