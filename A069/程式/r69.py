"""The 2026-11-03 revision of A069 (机械零部件加工销售财务, one workbook saved by WPS), applied in place to her upload:
1 销售登记: 合同总金额 — every row of a contract shows the total of all rows with that 合同号.
2 资金台帐: credit cards are accounts (基础资料 ② type 信用卡; balance negative = still owed; not 可用资金, not 票据).
  Swiping a card into a bank account and paying a card off are two-row 内部转账; 资金日报 / 资金月报 / 首页 show
  信用卡 on their own line.
3 销售登记 / 采购登记: 已收 / 未收 (已付 / 未付) for every row — a customer's receipts (a supplier's payments) are spread
  over his rows oldest first after the opening balance; a receipt whose 关联单号 is a 合同号 goes to that contract
  first — and 发票状态: the 发票 column takes 已开立 / 未开立 / 不开票; blank = 已开立 when 发票登记 has an invoice whose
  对应合同/单号 is the row's 合同号 / 出库单号 / 入库单号, else the unit's setting (未开立 or 不开票).
Every formula that gets changed is first checked against the upload (assert), so this fits her 2026-11-03 file."""
import re
from copy import copy

from openpyxl.formatting.rule import Rule
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter as CL
from openpyxl.workbook.defined_name import DefinedName

import xlmod

IDEO_SPACE, NBSP = '　', '\xa0'
SALES_ROWS = range(5, 1505)          # 销售登记 / 采购登记 data rows
HELP_SALES = range(2, 1502)          # _销 / _采 rows (row = n + 1)
HELP_CASH = range(2, 3002)           # _资
HELP_UNIT = range(2, 302)            # _位
HELP_TICKET = range(2, 802)          # _票


def norm(x):
    """the clean-up _资!O (关联键) does to a 关联单号: first word only, no spaces, () made full-width"""
    s = f'TRIM(IFERROR(LEFT({x},FIND(" ",{x})-1),{x})&"")'
    for a, b in ((' ', ''), (IDEO_SPACE, ''), (NBSP, ''), ('(', '（'), (')', '）')):
        s = f'SUBSTITUTE({s},"{a}","{b}")'
    return s


def esc(x):
    """so that * ? ~ in a name are taken literally by SUMIFS / COUNTIFS"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(f, src, dst):
    return Translator(f, origin=src).translate_formula(dst)


def rewrite(ws, col, rows, old, new, r0):
    """every row of a filled-down column: check it is `old` (written for row r0) moved to that row, then put `new`"""
    for r in rows:
        ref = f'{col}{r}'
        want = tr(old, f'{col}{r0}', ref)
        assert ws[ref].value == want, (ws.title, ref, str(ws[ref].value)[:300], want[:300])
        ws[ref].value = tr(new, f'{col}{r0}', ref)


def replace_in(ws, ref, old, new, count=1):
    v = ws[ref].value
    assert isinstance(v, str) and v.count(old) == count, (ws.title, ref, str(v)[:300], old)
    ws[ref].value = v.replace(old, new)


def grow_note(ws, ref, old_text):
    """a note in a merged cell got longer: make its row taller in proportion (row heights don't follow merged text)"""
    r = ws[ref].row
    h = ws.row_dimensions[r].height
    if h:
        ws.row_dimensions[r].height = max(h, round(h * len(ws[ref].value) / len(old_text)) + 2)


def set_text(ws, ref, old, new):
    assert ws[ref].value == old, (ws.title, ref, ws[ref].value, old)
    ws[ref].value = new


def add_name(wb, name, ref):
    assert name not in wb.defined_names, name
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def add_helper(wb, ws, col, header, f2, rows, name):
    """a new filled-down column on a hidden helper sheet, with a name for its data rows"""
    for r in [1] + list(rows):
        assert ws[f'{col}{r}'].value is None, (ws.title, col, r)
    ws[f'{col}1'] = header
    for r in rows:
        ws[f'{col}{r}'] = tr(f2, f'{col}2', f'{col}{r}')
    add_name(wb, name, f'{ws.title}!${col}$2:${col}${rows[-1]}')


def fix_panes(wb):
    """WPS saves the scroll position as the pane's top-left cell; xlmod re-freezes at that cell after structural
    edits, so put it back to the real freeze cell first."""
    for ws in wb.worksheets:
        p = ws.sheet_view.pane
        if p is not None and p.state in ('frozen', 'frozenSplit'):
            p.topLeftCell = f'{CL(int(p.xSplit or 0) + 1)}{int(p.ySplit or 0) + 1}'


# ---------------------------------------------------------------- 发票登记 / _票: key of 对应合同/单号
def tickets(wb):
    t = wb['_票']
    assert t['N1'].value == '对应单号' and t['V1'].value == '排序键' and t['W1'].value is None
    add_helper(wb, t, 'W', '单号键', f'=IF(N2="","","#"&{norm("N2")})', HELP_TICKET, '票_单号键')
    ws = wb['发票登记']
    set_text(ws, 'I4', '对应合同/单号', '对应合同/单号\n（合同号、出库或入库单号）')
    old, a2 = '红字发票价税合计填负数。', ws['A2'].value
    replace_in(ws, 'A2', old, old + '「对应合同/单号」填合同号、出库单号或入库单号（一张票只填一个号），【销售登记】【采购登记】'
                                  '那几行的发票状态就自动显示「已开立」。')
    grow_note(ws, 'A2', a2)


# ---------------------------------------------------------------- _销: 合同总额, receipts spread over the rows, 发票状态
KS = 'TRIM(INDEX(销售登记!$K$4:$K$1048576,$A2+1)&"")'
KP = 'TRIM(INDEX(采购登记!$K$4:$K$1048576,$A2+1)&"")'


def sales_helpers(wb):
    s = wb['_销']
    heads = {'F1': '合同号', 'L1': '金额', 'M1': '待定价', 'O1': '开票', 'P1': '出库单号', 'S1': '有效', 'T1': '计入往来',
             'V1': '校验', 'Z1': '排序键', 'AA1': '品名规格'}
    for ref, v in heads.items():
        assert s[ref].value == v, (ref, s[ref].value)
    # 开票 (needs an invoice, feeds 应开票): the old 是 / 否 still work
    rewrite(s, 'O', HELP_SALES,
            f'=IF({KS}="是",1,IF({KS}="否",0,IF(E2>0,INDEX(位_要开票,E2),1)))',
            f'=IF(OR({KS}="是",{KS}="已开立",{KS}="未开立"),1,IF(OR({KS}="否",{KS}="不开票"),0,'
            f'IF(E2>0,INDEX(位_要开票,E2),1)))', 2)
    cols = [
        ('AB', '合同键', f'=IF(F2="","","#"&{norm("F2")})', '销_合同键'),
        ('AC', '合同总额', f'=IF(OR(S2<>1,AB2=""),"",ROUND(SUMIFS(销_金额,销_合同键,{esc("AB2")},销_有效,1),2))',
         '销_合同总额'),
        ('AD', '合同别家', f'=IF(OR(S2<>1,AB2="",E2=0),0,COUNTIFS(销_合同键,{esc("AB2")},销_有效,1,销_单位号,"<>"&E2))',
         '销_合同别家'),
        ('AE', '正额', '=IF(AND(T2=1,M2=0,L2>0),L2,0)', '销_正额'),
        ('AF', '冲减', '=IF(AND(T2=1,L2<0),-L2,0)', '销_冲减'),
        ('AG', '指定回款', f'=IF(OR(AE2=0,AB2=""),0,ROUND(SUMIFS(资_净额,资_归类,"收客户货款",资_单位号,E2,'
                        f'资_关联键,{esc("AB2")}),2))', '销_指定回款'),
        ('AH', '合同先前', f'=IF(OR(AE2=0,AB2=""),0,SUMIFS(销_正额,销_单位号,E2,销_合同键,{esc("AB2")},'
                        f'销_排序键,"<"&Z2))', '销_合同先前'),
        ('AI', '指定分到', '=IF(AE2=0,0,ROUND(MAX(0,MIN(AE2,AG2-AH2)),2))', '销_指定分到'),
        ('AJ', '剩余', '=ROUND(AE2-AI2,2)', '销_剩余'),
        ('AK', '通用先前', '=IF(AJ2=0,0,SUMIFS(销_剩余,销_单位号,E2,销_排序键,"<"&Z2))', '销_通用先前'),
        ('AL', '通用分到', '=IF(AJ2=0,0,ROUND(MAX(0,MIN(AJ2,INDEX(位_收款池,E2)-AK2)),2))', '销_通用分到'),
        ('AM', '已收', '=IF(OR(T2<>1,L2<0,M2=1),"",ROUND(AI2+AL2,2))', '销_已收'),
        ('AN', '未收', '=IF(OR(T2<>1,L2<0,M2=1),"",ROUND(AE2-AI2-AL2,2))', '销_未收'),
        ('AO', '出库键', f'=IF(P2="","","#"&{norm("P2")})', '销_出库键'),
        ('AP', '票数', f'=IF(OR(S2<>1,E2=0),0,IF(AB2="",0,COUNTIFS(票_单号键,{esc("AB2")},票_方向,"开出",票_计入往来,1,'
                      f'票_单位号,E2))+IF(AO2="",0,COUNTIFS(票_单号键,{esc("AO2")},票_方向,"开出",票_计入往来,1,'
                      f'票_单位号,E2)))', '销_票数'),
        ('AQ', '发票状态', f'=IF(S2<>1,"",IF(OR({KS}="已开立",{KS}="未开立"),{KS},IF(OR({KS}="不开票",{KS}="否"),"不开票",'
                        f'IF(AP2>0,"已开立",IF(O2=1,"未开立","不开票")))))', '销_发票状态'),
    ]
    for col, head, f, name in cols:
        add_helper(wb, s, col, head, f, HELP_SALES, name)
    old = (f'IF(NOT(OR({KS}="是",{KS}="否",{KS}="")),"⚠ 开票只填是、否（空＝按往来单位的设置）",')
    new = (f'IF(NOT(OR({KS}="已开立",{KS}="未开立",{KS}="不开票",{KS}="是",{KS}="否",{KS}="")),'
           f'"⚠ 发票只填已开立、未开立、不开票（空＝按往来单位的设置）",'
           f'IF(AD2>0,"⚠ 合同号「"&F2&"」还有别的客户的行：一个合同号只能是一家客户",')
    v2 = s['V2'].value
    assert v2.count(old) == 1 and v2.endswith('))')
    rewrite(s, 'V', HELP_SALES, v2, v2.replace(old, new) + ')', 2)


def purchase_helpers(wb):
    p = wb['_采']
    heads = {'F1': '采购单号', 'L1': '金额', 'M1': '待定价', 'O1': '开票', 'Q1': '有效', 'R1': '计入往来', 'T1': '校验',
             'X1': '排序键', 'Y1': '品名规格'}
    for ref, v in heads.items():
        assert p[ref].value == v, (ref, p[ref].value)
    rewrite(p, 'O', HELP_SALES,
            f'=IF({KP}="是",1,IF({KP}="否",0,IF(E2>0,INDEX(位_要开票,E2),1)))',
            f'=IF(OR({KP}="是",{KP}="已开立",{KP}="未开立"),1,IF(OR({KP}="否",{KP}="不开票"),0,'
            f'IF(E2>0,INDEX(位_要开票,E2),1)))', 2)
    cols = [
        ('Z', '正额', '=IF(AND(R2=1,M2=0,L2>0),L2,0)', '采_正额'),
        ('AA', '冲减', '=IF(AND(R2=1,L2<0),-L2,0)', '采_冲减'),
        ('AB', '先前', '=IF(Z2=0,0,SUMIFS(采_正额,采_单位号,E2,采_排序键,"<"&X2))', '采_先前'),
        ('AC', '分到', '=IF(Z2=0,0,ROUND(MAX(0,MIN(Z2,INDEX(位_付款池,E2)-AB2)),2))', '采_分到'),
        ('AD', '已付', '=IF(OR(R2<>1,L2<0,M2=1),"",AC2)', '采_已付'),
        ('AE', '未付', '=IF(OR(R2<>1,L2<0,M2=1),"",ROUND(Z2-AC2,2))', '采_未付'),
        ('AF', '入库键', f'=IF(F2="","","#"&{norm("F2")})', '采_入库键'),
        ('AG', '票数', f'=IF(OR(Q2<>1,E2=0,AF2=""),0,COUNTIFS(票_单号键,{esc("AF2")},票_方向,"收到",票_计入往来,1,'
                      f'票_单位号,E2))', '采_票数'),
        ('AH', '发票状态', f'=IF(Q2<>1,"",IF(OR({KP}="已开立",{KP}="未开立"),{KP},IF(OR({KP}="不开票",{KP}="否"),"不开票",'
                        f'IF(AG2>0,"已开立",IF(O2=1,"未开立","不开票")))))', '采_发票状态'),
    ]
    for col, head, f, name in cols:
        add_helper(wb, p, col, head, f, HELP_SALES, name)
    old = (f'IF(NOT(OR({KP}="是",{KP}="否",{KP}="")),"⚠ 开票只填是、否（空＝按往来单位的设置）",')
    new = (f'IF(NOT(OR({KP}="已开立",{KP}="未开立",{KP}="不开票",{KP}="是",{KP}="否",{KP}="")),'
           f'"⚠ 发票只填已开立、未开立、不开票（空＝按往来单位的设置）",')
    t2 = p['T2'].value
    assert t2.count(old) == 1
    rewrite(p, 'T', HELP_SALES, t2, t2.replace(old, new), 2)


def unit_helpers(wb):
    """per customer / supplier: what is left to spread over the rows after the opening balance (and, for a customer,
    after the receipts that named a contract)"""
    u = wb['_位']
    heads = {'A1': 'n', 'I1': '期初应收', 'J1': '期初应付', 'R1': '是客户', 'S1': '是供应商', 'T1': '有效', 'AS1': '末行'}
    for ref, v in heads.items():
        assert u[ref].value == v, (ref, u[ref].value)
    cols = [
        ('AT', '回款全部', '=IF(T2<>1,0,ROUND(SUMIFS(资_净额,资_单位号,$A2,资_归类,"收客户货款"),2))', '位_回款全部'),
        ('AU', '指定已用', '=IF(T2<>1,0,ROUND(SUMIFS(销_指定分到,销_单位号,$A2),2))', '位_指定已用'),
        ('AV', '发货冲减', '=IF(T2<>1,0,ROUND(SUMIFS(销_冲减,销_单位号,$A2),2))', '位_发货冲减'),
        ('AW', '收款池', '=IF(T2<>1,0,ROUND(AT2-AU2+AV2-IF(R2=1,I2,0),2))', '位_收款池'),
        ('AX', '付款全部', '=IF(T2<>1,0,ROUND(SUMIFS(资_支出额,资_单位号,$A2,资_归类,"付供应商货款"),2))', '位_付款全部'),
        ('AY', '到货冲减', '=IF(T2<>1,0,ROUND(SUMIFS(采_冲减,采_单位号,$A2),2))', '位_到货冲减'),
        ('AZ', '付款池', '=IF(T2<>1,0,ROUND(AX2+AY2-IF(S2=1,J2,0),2))', '位_付款池'),
    ]
    for col, head, f, name in cols:
        add_helper(wb, u, col, head, f, HELP_UNIT, name)


# ---------------------------------------------------------------- 销售登记 / 采购登记 sheets
def _show(name, helper):
    return f'=IFERROR(IF(INDEX({helper}_末行,ROW()-ROW($A$4))=0,"",INDEX({name},ROW()-ROW($A$4))),"")'


def _cf(ws, rng, formula, dxf, prio):
    rule = Rule(type='expression', formula=[formula])
    rule.dxfId = dxf
    rule.priority = prio
    ws.conditional_formatting.add(rng, rule)


def _invoice_dv(ws, col, prompt):
    dv = [d for d in ws.data_validations.dataValidation if str(d.sqref) == f'{col}5:{col}1504']
    assert len(dv) == 1 and dv[0].formula1 == '"是,否"', [str(d.sqref) for d in ws.data_validations.dataValidation]
    dv[0].formula1 = '"已开立,未开立,不开票"'
    dv[0].prompt = prompt


def sales_sheet(wb):
    ws = wb['销售登记']
    assert ws['O4'].value == '金额\n（自动）' and ws['P4'].value == '这一行的问题\n（自动）' and ws['Q1'].value == '← 回首页'
    assert ws['K4'].value == '开票\n（空＝按单位设置）'
    assert ws['L3'].value.startswith('=IF(COUNTIFS(A4:A3505,"<>",P4:P3505,"")>0')
    xlmod.insert_cols(wb, ws, 16, 4, style_from=15)
    assert ws['T4'].value == '这一行的问题\n（自动）' and ws['U1'].value == '← 回首页'
    heads = {'P': ('合同总金额\n（自动，同合同号合计）', '销_合同总额', 16),
             'Q': ('已收款\n（自动，先欠先还）', '销_已收', 13.5),
             'R': ('未收款\n（自动）', '销_未收', 13.5),
             'S': ('发票状态\n（自动）', '销_发票状态', 9)}
    for col, (head, name, width) in heads.items():
        ws[f'{col}4'] = head
        for r in SALES_ROWS:
            ws[f'{col}{r}'] = _show(name, '销')
        ws.column_dimensions[col].width = width
    for r in SALES_ROWS:
        ws[f'S{r}'].number_format = 'General'
        al = copy(ws[f'S{r}'].alignment)
        al.horizontal = 'center'
        ws[f'S{r}'].alignment = al
    # row 3: subtotals of what is visible under 已收 / 未收; the "no formula on the right" warning moves next to 问题
    warn = ws['L3'].value
    assert 'T4:T3505' in warn
    ws.unmerge_cells('L3:T3')
    ws['S3'] = warn
    ws['S3']._style = copy(ws['L3']._style)
    for ref in ('L3', 'M3', 'N3', 'O3', 'P3', 'Q3', 'R3', 'T3'):
        ws[ref].value = None
        ws[ref]._style = copy(ws['G3']._style)
    ws.merge_cells('S3:T3')
    ws['P3'] = '已收／未收'
    ws['P3']._style = copy(ws['H3']._style)
    for col in 'QR':
        ws[f'{col}3'] = f'=SUBTOTAL(9,{col}4:{col}3505)'
        ws[f'{col}3']._style = copy(ws['I3']._style)
    ws['K4'] = '发票\n（空＝按单位设置）'
    ws.column_dimensions['K'].width = 9
    _invoice_dv(ws, 'K', '已开立／未开立／不开票。空着：【发票登记】有这个合同号或出库单号的发票就算已开立，'
                         '否则按【往来单位】这家的设置（要开票＝未开立）')
    _cf(ws, 'R5:R1504', 'AND(ISNUMBER(R5),R5>0.005)', 3, 5)
    _cf(ws, 'S5:S1504', 'S5="未开立"', 3, 6)
    _cf(ws, 'S5:S1504', 'S5="已开立"', 4, 7)
    old, a2 = '灰底是示例行。', ws['A2'].value
    replace_in(ws, 'A2', old, '右边自动出：合同总金额（同一个合同号所有行加起来，扣款负数行也算）；已收款、未收款（这家客户的回款'
                              '先冲期初欠款，再按发货日期先欠先还分到每一行；资金台帐收货款那一行关联单号填了合同号的，先分到那个合同；'
                              '退货扣款负数行也冲到最早没收清的行）；发票状态（发票列选已开立／未开立／不开票）。' + old)
    grow_note(ws, 'A2', a2)


def purchase_sheet(wb):
    ws = wb['采购登记']
    assert ws['M4'].value == '金额\n（自动）' and ws['N4'].value == '这一行的问题\n（自动）' and ws['O1'].value == '← 回首页'
    assert ws['K4'].value == '要票\n（空＝按单位设置）'
    assert ws['L3'].value.startswith('=IF(COUNTIFS(A4:A3505,"<>",N4:N3505,"")>0')
    xlmod.insert_cols(wb, ws, 14, 3, style_from=13)
    assert ws['Q4'].value == '这一行的问题\n（自动）' and ws['R1'].value == '← 回首页'
    heads = {'N': ('已付款\n（自动，先欠先还）', '采_已付', 13.5),
             'O': ('未付款\n（自动）', '采_未付', 13.5),
             'P': ('发票状态\n（自动）', '采_发票状态', 9)}
    for col, (head, name, width) in heads.items():
        ws[f'{col}4'] = head
        for r in SALES_ROWS:
            ws[f'{col}{r}'] = _show(name, '采')
        ws.column_dimensions[col].width = width
    for r in SALES_ROWS:
        ws[f'P{r}'].number_format = 'General'
        al = copy(ws[f'P{r}'].alignment)
        al.horizontal = 'center'
        ws[f'P{r}'].alignment = al
    warn = ws['L3'].value
    assert 'Q4:Q3505' in warn
    ws.unmerge_cells('L3:Q3')
    ws['P3'] = warn
    ws['P3']._style = copy(ws['L3']._style)
    for ref in ('L3', 'M3', 'N3', 'O3', 'Q3'):
        ws[ref].value = None
        ws[ref]._style = copy(ws['G3']._style)
    ws.merge_cells('P3:Q3')
    ws['M3'] = '已付／未付'
    ws['M3']._style = copy(ws['H3']._style)
    for col in 'NO':
        ws[f'{col}3'] = f'=SUBTOTAL(9,{col}4:{col}3505)'
        ws[f'{col}3']._style = copy(ws['I3']._style)
    ws['K4'] = '发票\n（空＝按单位设置）'
    ws.column_dimensions['K'].width = 9
    _invoice_dv(ws, 'K', '已开立／未开立／不开票（供应商开票给我们）。空着：【发票登记】有这个入库单号收到的发票就算已开立，'
                         '否则按【往来单位】这家的设置（要票＝未开立，不要＝不开票）')
    _cf(ws, 'O5:O1504', 'AND(ISNUMBER(O5),O5>0.005)', 3, 5)
    _cf(ws, 'P5:P1504', 'P5="未开立"', 3, 6)
    _cf(ws, 'P5:P1504', 'P5="已开立"', 4, 7)
    old, a2 = '灰底是示例行。', ws['A2'].value
    replace_in(ws, 'A2', old, '右边自动出：已付款、未付款（付这家供应商的钱先冲期初欠款，再按到货日期先欠先还分到每一行；退货扣款'
                              '负数行也冲到最早没付清的行）；发票状态（发票列选已开立／未开立／不开票）。' + old)
    grow_note(ws, 'A2', a2)


# ---------------------------------------------------------------- 资金台帐: 收货款 can name a 合同号; credit cards
def cash_sheet(wb):
    ws = wb['资金台帐']
    set_text(ws, 'H4', '关联单号\n（付审批过的款、固定支出选）', '关联单号\n（付款选审批单、固定支出；收货款可填合同号）')
    set_text(ws, 'K4', '本账户余额\n（按上下顺序）', '本账户余额\n（按上下顺序；信用卡负数＝欠款）')
    old, a2 = '灰底是示例行。', ws['A2'].value
    replace_in(ws, 'A2', old, '收客户货款时客户指定付哪个合同的，关联单号填合同号（钱先分到那个合同，【销售登记】右边看每一行已收、未收）。'
                              '信用卡在【基础资料】②账户加一行、类型选「信用卡」：刷卡把钱转进银行、从银行还信用卡都记两行「内部转账」'
                              '（刷卡：信用卡支出、银行收入；还款：银行支出、信用卡收入），手续费另记一行；直接刷信用卡付的费用、货款，'
                              '账户选那张信用卡、按用途选类别。信用卡的余额负数＝还欠多少。' + old)
    grow_note(ws, 'A2', a2)
    dv = [d for d in ws.data_validations.dataValidation if str(d.sqref) == 'H5:H3004']
    assert len(dv) == 1
    dv[0].prompt = '付审批过的款选审批单号，固定支出选编号；收客户货款时客户指定付哪个合同的，填合同号（钱先分到那个合同）'
    dv[0].promptTitle = '提示'
    dv[0].showInputMessage = True
    # the example receipt names a contract
    assert ws['C5'].value == '收客户货款' and ws['D5'].value == '示例客户' and ws['H5'].value is None and ws['J5'].value == '示例'
    ws['H5'] = 'HT2610-02'
    ws['J5'] = '示例：客户说这笔付 HT2610-02，关联单号填合同号'
    z = wb['_资']
    y2 = z['Y2'].value
    old = 'IF(AND(O2<>"",AF2=0,AG2=0),"✗ 关联单号在【付款审批】【固定支出】里都找不到",'
    new = ('IF(AND(O2<>"",F2<>"收客户货款",AF2=0,AG2=0),"✗ 关联单号在【付款审批】【固定支出】里都找不到",'
           f'IF(AND(O2<>"",F2="收客户货款",I2>0,COUNTIFS(销_合同键,{esc("O2")},销_单位号,I2,销_有效,1)=0),'
           '"⚠ 关联单号「"&MID(O2,2,99)&"」在【销售登记】里没有这家客户的这个合同号（这笔钱按先欠先还分）",')
    assert y2.count(old) == 1
    rewrite(z, 'Y', HELP_CASH, y2, y2.replace(old, new) + ')', 2)


# ---------------------------------------------------------------- credit cards in 基础资料 and the money reports
def accounts(wb):
    t = wb['_表']
    for k in range(1, 16):
        r = k + 1
        set_text(t, f'D{r}', f'=IF(A{r}="",0,IF(B{r}="票据",0,1))', f'=IF(A{r}="",0,IF(OR(B{r}="票据",B{r}="信用卡"),0,1))')
    b = wb['基础资料']
    dv = [d for d in b.data_validations.dataValidation if str(d.sqref) == 'B12:B26']
    assert len(dv) == 1 and dv[0].formula1 == '"银行,微信,支付宝,现金,票据"'
    dv[0].formula1 = '"银行,微信,支付宝,现金,票据,信用卡"'
    old = '贴息另记一行「承兑贴息」。'
    replace_in(b, 'G10', old, old + '类型选「信用卡」的：期初余额填建账日前一天欠的钱（负数，欠 6000 填 -6000），不算可用资金；'
                                    '刷卡把钱转进银行、从银行还信用卡都记两行内部转账，余额负数＝还欠多少。')
    set_text(b, 'C48', '转账手续费', '转账手续费、刷信用卡（POS）扣的手续费')
    set_text(b, 'C61', '信用卡里花的钱要算费用的，按用途分开记',
             '信用卡没在②账户里建的才用这个；建了信用卡账户的，还款记两行「内部转账」（银行支出、信用卡收入）')
    daily(wb)
    monthly(wb)
    home(wb)
    for name, last in (('资金计划', 17), ('待审批付款单', 16)):
        ws = wb[name]
        for r in range(3, last + 1):
            k = r - 2
            set_text(ws, f'BD{r}', f'=IF(BC{r}=1,INDEX(账户_可用,{k}),0)',
                     f'=IF(BC{r}=1,IF(INDEX(账户_类型,{k})="信用卡",2,INDEX(账户_可用,{k})),0)')
    v = wb['数据校验']
    for k in range(1, 16):
        replace_in(v, f'AF{k}', f'=IF(INDEX(账户_名称,{k})="",0,', f'=IF(OR(INDEX(账户_名称,{k})="",INDEX(账户_类型,{k})="信用卡"),0,')
    set_text(v, 'B33', '账户余额是负数的账户个数（按日期算到截止日）', '账户余额是负数的账户个数（按日期算到截止日；信用卡不算）')


def daily(wb):
    ws = wb['资金日报']
    for k in range(1, 19):
        r = k + 6
        old = (f'=IF({k}<=$AB$6,IF({k}>$AO$21,0,IFERROR(MATCH({k},$AO$7:$AO$21,0),0)),IF({k}=$AB$6+1,-1,'
               f'IF({k}=$AB$6+2,-2,IF({k}=$AB$6+3,-3,0))))')
        new = (f'=IF({k}<=$AB$6,IF({k}>$AO$21,0,IFERROR(MATCH({k},$AO$7:$AO$21,0),0)),IF({k}=$AB$6+1,-1,'
               f'IF({k}=$AB$6+2,-2,IF({k}=$AB$6+3,IF($AB$30>0,-4,-3),IF(AND($AB$30>0,{k}=$AB$6+4),-3,0)))))')
        set_text(ws, f'AP{r}', old, new)
        lists = {'B': ('"可用资金合计","手上票据","全公司实际收支"', '"信用卡合计"'),
                 'C': ('"不含票据","承兑汇票","不含内部转账"', '"负数＝还欠"'),
                 'D': ('$AB$18,$AB$24,""', '$AB$31'), 'E': ('$AB$19,$AB$25,$AB$12', '$AB$32'),
                 'F': ('$AB$20,$AB$26,$AB$13', '$AB$33'), 'G': ('$AB$21,$AB$27,""', '$AB$34'),
                 'H': ('$AB$22,$AB$28,$AB$14', '$AB$35'), 'I': ('$AB$23,$AB$29,$AB$15', '$AB$36')}
        for col, (old_args, extra) in lists.items():
            old_c = f'CHOOSE(-$AP{r},{old_args})'
            replace_in(ws, f'{col}{r}', old_c, f'CHOOSE(-$AP{r},{old_args},{extra})')
    for k in range(1, 16):
        r = k + 6
        set_text(ws, f'AG{r}', f'=IF(AND(AN{r}=1,INDEX(账户_可用,{k})=0),1,0)', f'=IF(AND(AN{r}=1,INDEX(账户_类型,{k})="票据"),1,0)')
    cells = [('信用卡数', '=COUNTIF($AE$7:$AE$21,"信用卡")')] + [
        (f'信用卡_{lab}', f'=ROUND(SUMIFS(${c}$7:${c}$21,$AE$7:$AE$21,"信用卡"),2)')
        for lab, c in (('昨', 'AH'), ('今收', 'AI'), ('今支', 'AJ'), ('今余', 'AK'), ('月收', 'AL'), ('月支', 'AM'))]
    for i, (lab, f) in enumerate(cells):
        r = 30 + i
        assert ws[f'AA{r}'].value is None and ws[f'AB{r}'].value is None
        ws[f'AA{r}'], ws[f'AB{r}'] = lab, f
    rules = [rule for cf in ws.conditional_formatting if str(cf.sqref) == 'A7:I24' for rule in cf.rules
             if rule.formula == ['OR($AP7=-1,$AP7=-2)']]
    assert len(rules) == 1
    rules[0].formula = ['OR($AP7=-1,$AP7=-2,$AP7=-4)']
    old = '手上票据＝承兑汇票账户（基础资料里类型是「票据」的）。'
    replace_in(ws, 'A25', old, old + '信用卡（类型「信用卡」的账户）另算一行，负数＝还欠多少，不算可用资金。')
    old, a2 = '下面合计：可用资金（银行、微信、现金……）、手上票据（承兑汇票，不能直接花）、', ws['A2'].value
    replace_in(ws, 'A2', old, old + '信用卡（负数＝还欠多少）、')
    grow_note(ws, 'A2', a2)


def monthly(wb):
    ws = wb['资金月报']
    for k in range(1, 18):
        r = k + 6
        old = (f'=IF({k}<=$AB$14,IF({k}>$AO$21,0,IFERROR(MATCH({k},$AO$7:$AO$21,0),0)),IF({k}=$AB$14+1,-1,'
               f'IF({k}=$AB$14+2,-2,0)))')
        new = (f'=IF({k}<=$AB$14,IF({k}>$AO$21,0,IFERROR(MATCH({k},$AO$7:$AO$21,0),0)),IF({k}=$AB$14+1,-1,'
               f'IF({k}=$AB$14+2,-2,IF(AND($AB$48>0,{k}=$AB$14+3),-3,0))))')
        set_text(ws, f'AP{r}', old, new)
        lists = {'A': ('"可用资金合计","手上票据"', '"信用卡合计"'), 'C': ('"不含票据","承兑汇票"', '"负数＝还欠"'),
                 'D': ('$AB$24,$AB$28', '$AB$49'), 'E': ('$AB$25,$AB$29', '$AB$50'),
                 'F': ('$AB$26,$AB$30', '$AB$51'), 'G': ('$AB$27,$AB$31', '$AB$52')}
        for col, (old_args, extra) in lists.items():
            replace_in(ws, f'{col}{r}', f'CHOOSE(-$AP{r},{old_args})', f'CHOOSE(-$AP{r},{old_args},{extra})')
        # 说明: a card's negative balance is what is still owed, not a mistake
        h = ws[f'H{r}'].value
        head = f'=IF($AP{r}=0,"",'
        assert h.startswith(head + f'IF(N(G{r})<-0.005,"⚠ 余额是负数：漏记了收入，还是记错了账户？"') and h.endswith(')')
        card = (f'IF(OR($C{r}="信用卡",$AP{r}=-3),IF(ROUND(N(D{r})+N(E{r})-N(F{r})-N(G{r}),2)<>0,"⚠ 月初＋收入－支出≠月末",'
                f'IF(N(G{r})<-0.005,"还欠 "&TEXT(-N(G{r}),"#,##0.00"),IF(N(G{r})>0.005,"多还了 "&TEXT(N(G{r}),"#,##0.00"),'
                f'"还清了"))),')
        ws[f'H{r}'] = head + card + h[len(head):] + ')'
    for k in range(1, 16):
        r = k + 6
        set_text(ws, f'AG{r}', f'=IF(AND(AN{r}=1,INDEX(账户_可用,{k})=0),1,0)', f'=IF(AND(AN{r}=1,INDEX(账户_类型,{k})="票据"),1,0)')
    cells = [('信用卡数', '=COUNTIF($AE$7:$AE$21,"信用卡")')] + [
        (f'信用卡_{lab}', f'=ROUND(SUMIFS(${c}$7:${c}$21,$AE$7:$AE$21,"信用卡"),2)')
        for lab, c in (('初', 'AH'), ('收', 'AI'), ('支', 'AJ'), ('末', 'AK'))]
    for i, (lab, f) in enumerate(cells):
        r = 48 + i
        assert ws[f'AA{r}'].value is None and ws[f'AB{r}'].value is None
        ws[f'AA{r}'], ws[f'AB{r}'] = lab, f
    old = '手上票据＝承兑汇票账户（基础资料里类型是「票据」的）。'
    replace_in(ws, 'A24', old, old + '信用卡另算一行（负数＝还欠多少，不算可用资金）。')


def home(wb):
    ws = wb['首页']
    g8 = ws['G8'].value
    for k in range(1, 16):
        assert g8.count(f'INDEX(账户_可用,{k})=0') == 1
        g8 = g8.replace(f'INDEX(账户_可用,{k})=0', f'INDEX(账户_类型,{k})="票据"')
    ws['G8'] = g8
    n = 0
    for row in ws.iter_rows(min_row=11, max_row=15):
        for c in row:
            v = c.value
            if isinstance(v, str) and '"（不算可用）"' in v:
                k = int(re.search(r'IF\(INDEX\(账户_可用,(\d+)\)=0,"（不算可用）",""\)', v).group(1))
                old = f'IF(INDEX(账户_可用,{k})=0,"（不算可用）","")'
                c.value = v.replace(old, f'IF(INDEX(账户_类型,{k})="信用卡","（信用卡）",{old})')
                n += 1
    assert n == 15, n
    # row 10 (a thin gap so far): what is still owed on the credit cards
    for ref in ('B10', 'C10', 'D10', 'E10'):
        assert ws[ref].value is None
    ws['B10'] = '信用卡还欠'
    ws['C10'] = '=-' + g8[1:].replace('"票据"', '"信用卡"')
    for col in 'BCDE':
        ws[f'{col}10']._style = copy(ws[f'{col}9']._style)
    ws.merge_cells('C10:D10')                   # like C9:D9 above it
    ws.row_dimensions[10].height = ws.row_dimensions[9].height
    guide(ws)


GUIDE = [
    ('刷信用卡把钱转进银行（如刷 6000 到工行）',
     '信用卡先在【基础资料】②账户加一行，类型选「信用卡」（期初余额填建账日欠的钱，负数）。【资金台帐】记两行「内部转账」：'
     '信用卡账户支出 6000、工行收入 6000（日期都写钱到工行那天）；扣的手续费另记一行（工行支出，类别「手续费」）'),
    ('还信用卡（一次还清或分几次还）',
     '【资金台帐】每还一次记两行「内部转账」：付钱的账户（如工行）支出、那张信用卡收入，金额一样。信用卡账户的余额负数＝还欠多少，'
     '首页「信用卡还欠」、资金日报、资金月报都看得到'),
    ('直接刷信用卡付费用、货款',
     '【资金台帐】账户选那张信用卡，类别按用途选（付货款选「付供应商货款」、往来单位选供应商），记在支出栏'),
    ('客户说这笔钱付哪个合同',
     '【资金台帐】收客户货款那一行，关联单号填合同号：钱先分到那个合同的发货；不填就按发货日期先欠先还。'
     '【销售登记】右边看每一行已收、未收，按合同号筛选看一个合同'),
    ('标记发票开了没有',
     '【销售登记】【采购登记】「发票」列选已开立／未开立／不开票；【发票登记】「对应合同/单号」填了合同号、出库或入库单号的，'
     '那几行自动显示已开立'),
]


def guide(ws):
    assert ws['B86'].value == '月底' and ws['B88'].value == '注意' and ws['B87'].value is None
    xlmod.insert_rows(ws.parent, ws, 87, len(GUIDE), style_from=86)
    for i, (what, how) in enumerate(GUIDE):
        r = 87 + i
        ws[f'B{r}'], ws[f'D{r}'] = what, how
        for col in 'BCDEFGHIJKL':
            ws[f'{col}{r}']._style = copy(ws[f'{col}86']._style)
        ws.merge_cells(f'B{r}:C{r}')
        ws.merge_cells(f'D{r}:L{r}')
        ws.row_dimensions[r].height = max(32, 16 * -(-len(how) // 60) + 2)
    assert ws[f'B{88 + len(GUIDE)}'].value == '注意'


def run_all(wb, log=print):
    fix_panes(wb)
    tickets(wb)
    unit_helpers(wb)
    sales_helpers(wb)
    purchase_helpers(wb)
    log('helpers')
    sales_sheet(wb)
    purchase_sheet(wb)
    log('销售登记、采购登记')
    cash_sheet(wb)
    accounts(wb)
    log('资金台帐、信用卡')
