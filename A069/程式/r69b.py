"""The 2026-11-08 revision of A069 (机械零部件加工销售财务), applied in place to her 2026.11.05 file:
1 新【销售合同登记】(her 客户明细帐: 合同日期、客户、合同号、产品、规格、数量、单价、金额、合同合计、预付、欠款、备注、工期) —
  one product a row, the 合同号 on every row (date and customer only on the contract's first row). Right of the inputs,
  automatic: 已发货数量 / 未发货 per row; on the contract's first row 合同合计金额、已发货金额、已收款（含预付）、欠款、
  已开票 and 完成情况 (已发货、已付款、已开票 …), from 销售登记 (shipments with that 合同号), 资金台帐 (收客户货款; the
  关联单号 = 合同号 money stays with the contract, a prepayment before anything is shipped too) and 发票登记 (对应合同/单号
  = 合同号 or one of its 出库单号).
2 销售登记 takes the contract's data: 合同号 from a dropdown of open contracts, 客户 / 产品名称 / 规格 / 单位 / 单价 come
  by default (light green formulas she can type over; 产品 and 规格 have dropdowns of that contract's lines when there are
  several). The shipment row is the sales record — nothing else to enter.
3 formula fixes: 销售登记 Q5 (已收款) and 往来单位 O61:O62 (现在) had been cleared; the =F*H she put in 金额 (I) of
  销售登记 / 采购登记 made empty rows count as used (35 + 34 rows of ✗ 没填日期) — now =IF(AND(ISNUMBER(F),ISNUMBER(H)),F*H,"")
  in every row (shows the amount, empty rows stay empty).
Every changed formula / text is checked against her upload first (assert), so this fits only her 2026-11-05 file."""
import re
from copy import copy

from openpyxl.formatting.rule import Rule
from openpyxl.styles import PatternFill, Alignment, Font
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

import xlmod
from r69 import norm, esc, tr, rewrite, replace_in, set_text, add_name, grow_note, fix_panes

CON, HC = '销售合同登记', '_合'
CON_ROWS = range(5, 1505)              # 销售合同登记 data rows
HELP_CON = range(2, 1502)              # _合 rows (n = row - 1)
SALES_ROWS = range(5, 1505)
HELP_SALES = range(2, 1502)
GREEN = PatternFill(fill_type='solid', fgColor='FFE2EFDA', bgColor='FFE2EFDA')
CON_LAST = 'V'

# ------------------------------------------------------------------ 销售合同登记: columns
# (letter, header, width, style source column in 销售登记)
CON_COLS = [
    ('A', '合同日期★\n（同一合同只填第一行）', 12.5, 'A'),
    ('B', '客户★\n（同上）', 13, 'B'),
    ('C', '合同号★\n（快工单合同编号，每行都填）', 15, 'C'),
    ('D', '产品名称', 18, 'D'),
    ('E', '规格型号', 14, 'E'),
    ('F', '数量', 9, 'F'),
    ('G', '单位', 6, 'G'),
    ('H', '单价', 11, 'H'),
    ('I', '金额\n（数量×单价，可改）', 14, 'I'),
    ('J', '含税／不含税', 8, 'J'),
    ('K', '工期／交货期', 10, 'N'),
    ('L', '备注', 16, 'N'),
    ('M', '合同状态\n（空＝执行中）', 9, 'K'),
    ('N', '已发货数量\n（自动）', 11, 'O'),
    ('O', '未发货数量\n（自动）', 11, 'O'),
    ('P', '合同合计金额\n（自动）', 13.5, 'O'),
    ('Q', '已发货金额\n（自动）', 13.5, 'O'),
    ('R', '预付／已收款\n（自动）', 13.5, 'O'),
    ('S', '欠款\n（自动，合同额－已收）', 13.5, 'O'),
    ('T', '已开票\n（自动）', 13.5, 'O'),
    ('U', '完成情况\n（自动）', 30, 'S'),
    ('V', '这一行的问题\n（自动）', 38, 'T'),
]
CON_NOTE = ('★ 签一个销售合同登一次，一个产品一行（跟原来的客户明细帐一样）。合同号（快工单合同编号）每一行都要填，同一个合同的第二行起'
            '合同日期、客户可以空着（按第一行）；含税、工期、备注、合同状态填在第一行。金额空着＝数量×单价（淡绿是公式，可以直接改填）。'
            '右边自动跟进：每个产品已发货、未发货的数量；合同第一行出合同合计金额、已发货金额、预付／已收款、欠款、已开票、完成情况。'
            '发货在【销售登记】选这个合同号（客户、产品、规格、单价自动带，填日期、数量就登完）；收客户货款在【资金台帐】关联单号填合同号'
            '（发货前收的就是预付）；开票在【发票登记】对应合同/单号填合同号或出库单号。合同作废、或者不再发了的，合同状态选「作废」「结束」。')


def R(col):
    """the contract sheet cell of this helper row"""
    return f'INDEX({CON}!${col}$4:${col}$1048576,$A2+1)'


# ------------------------------------------------------------------ _合: one row per contract row
HKEYS = [('n', 'n'), ('date', '日期'), ('cusraw', '客户原文'), ('no', '合同号'), ('key', '合同键'), ('prod', '产品'),
         ('spec', '规格'), ('qty', '数量'), ('unit', '计量单位'), ('price', '单价'), ('hasp', '有单价'), ('amt', '金额'),
         ('tax', '含税'), ('term', '工期'), ('memo', '备注'), ('straw', '状态原文'), ('rowno', '录入行'), ('last', '末行'),
         ('first_i', '首行号'), ('first', '首行'), ('cdate', '合同日期'), ('ccus', '合同客户原文'), ('unitno', '单位号'),
         ('unitname', '单位'), ('status', '状态'), ('valid', '有效'), ('cnt', '计入'), ('pkey', '品名键'), ('lkey', '行键'),
         ('pfirst_i', '品名首行号'), ('pfirst', '品名首'), ('psort', '品名序键'), ('ppos', '品名位'), ('plist', '品名清单'),
         ('ssort', '规格序键'), ('spos', '规格位'), ('slist', '规格清单'), ('shipq', '已发数量'), ('shipa', '已发金额'),
         ('ctot', '合同合计'), ('cqty', '合同数量'), ('cship', '已发货额'), ('cneg', '扣款退货'), ('cshipq', '已发数量合计'),
         ('dsg', '指定回款'), ('dsgused', '指定已用'), ('cpos', '已发正额'), ('reserve', '预留'), ('rowrcv', '行已收'),
         ('rcv', '已收款'), ('inv', '已开票'), ('needinv', '要开票'), ('efftot', '有效合计'), ('owe', '欠款'),
         ('sship', '发货状态'), ('srcv', '收款状态'), ('sinv', '开票状态'), ('done', '完成情况'), ('open', '开放'),
         ('opencum', '开放累计'), ('olist', '合同清单'), ('check', '校验')]
L = {k: CL(i + 1) for i, (k, _) in enumerate(HKEYS)}
HN = {k: f'合_{h}' for k, h in HKEYS}


def _h(k):
    return f'{L[k]}2'


def helper_formulas(unit_match):
    c = _h
    e = lambda x: esc(x)
    k = c('key')
    one = f'IF(OR({c("first")}<>1,{c("unitno")}=0),0,'
    f = {
        'date': f'=IF(ISNUMBER({R("A")}),IF(AND({R("A")}>=36526,{R("A")}<73051),INT({R("A")}),0),0)',
        'cusraw': f'=TRIM({R("B")}&"")',
        'no': f'=TRIM({R("C")}&"")',
        'key': f'=IF({c("no")}="","","#"&{norm(c("no"))})',
        'prod': f'=TRIM({R("D")}&"")',
        'spec': f'=TRIM({R("E")}&"")',
        'qty': f'=IF(ISNUMBER({R("F")}),{R("F")},0)',
        'unit': f'=TRIM({R("G")}&"")',
        'price': f'=IF(ISNUMBER({R("H")}),{R("H")},0)',
        'hasp': f'=IF(ISNUMBER({R("H")}),1,0)',
        'amt': f'=IF(ISNUMBER({R("I")}),ROUND({R("I")},2),ROUND({c("qty")}*{c("price")},2))',
        'tax': f'=TRIM({R("J")}&"")',
        'term': f'=TRIM({R("K")}&"")',
        'memo': f'=TRIM({R("L")}&"")',
        'straw': f'=TRIM({R("M")}&"")',
        'rowno': f'=ROW({CON}!$A$4)+$A2',
        'last': (f'=IF(OR(TRIM({R("A")}&"")<>"",{c("cusraw")}<>"",{c("no")}<>"",{c("prod")}<>"",TRIM({R("F")}&"")<>"",'
                 f'TRIM({R("H")}&"")<>"",TRIM({R("I")}&"")<>""),{c("rowno")},0)'),
        'first_i': f'=IF({k}="",0,IFERROR(MATCH({e(k)},{HN["key"]},0),0))',
        'first': f'=IF(AND({c("first_i")}>0,{c("first_i")}=$A2),1,0)',
        'cdate': f'=IF({c("first_i")}=0,0,INDEX({HN["date"]},{c("first_i")}))',
        'ccus': f'=IF({c("first_i")}=0,"",INDEX({HN["cusraw"]},{c("first_i")}))',
        'unitno': '=' + unit_match,
        'unitname': f'=IF({c("unitno")}>0,INDEX(位_简称,{c("unitno")}),{c("ccus")})',
        'status': (f'=IF({c("first_i")}=0,"",IF({c("first")}=1,IF(COUNTIFS({HN["key"]},{e(k)},{HN["straw"]},"作废")>0,"作废",'
                   f'IF(COUNTIFS({HN["key"]},{e(k)},{HN["straw"]},"结束")>0,"结束","")),INDEX({HN["status"]},{c("first_i")})))'),
        'valid': (f'=IF(AND({c("last")}>0,{k}<>"",{c("cdate")}>0,{c("unitno")}>0,OR({c("qty")}<>0,{c("amt")}<>0)),1,0)'),
        'cnt': f'=IF(AND({c("valid")}=1,{c("status")}<>"作废"),1,0)',
        'pkey': f'=IF(OR({k}="",{c("prod")}=""),"",{k}&"|"&{c("prod")})',
        'lkey': f'=IF({c("pkey")}="","",{c("pkey")}&"|"&{c("spec")})',
        'pfirst_i': f'=IF({c("pkey")}="",0,IFERROR(MATCH({e(c("pkey"))},{HN["pkey"]},0),0))',
        'pfirst': f'=IF(AND({c("pfirst_i")}=$A2,{c("cnt")}=1),1,0)',
        'psort': f'=IF({c("pfirst")}=1,{c("first_i")}*10000+$A2,"")',
        'ppos': f'=IF({c("psort")}="","",COUNTIF({HN["psort"]},"<"&{c("psort")})+1)',
        'plist': f'=IFERROR(INDEX({HN["prod"]},MATCH($A2,{HN["ppos"]},0)),"")',
        'ssort': f'=IF(AND({c("cnt")}=1,{c("pfirst_i")}>0),{c("pfirst_i")}*10000+$A2,"")',
        'spos': f'=IF({c("ssort")}="","",COUNTIF({HN["ssort"]},"<"&{c("ssort")})+1)',
        'slist': f'=IFERROR(INDEX({HN["spec"]},MATCH($A2,{HN["spos"]},0)),"")',
        'shipq': f'=IF({c("cnt")}<>1,0,SUMIFS(销_数量,销_合同行,$A2,销_有效,1))',
        'shipa': f'=IF({c("cnt")}<>1,0,ROUND(SUMIFS(销_金额,销_合同行,$A2,销_有效,1),2))',
        'ctot': f'=IF({c("first")}<>1,0,ROUND(SUMIFS({HN["amt"]},{HN["key"]},{e(k)},{HN["cnt"]},1),2))',
        'cqty': f'=IF({c("first")}<>1,0,SUMIFS({HN["qty"]},{HN["key"]},{e(k)},{HN["cnt"]},1))',
        'cship': f'={one}ROUND(SUMIFS(销_金额,销_合同键,{e(k)},销_单位号,{c("unitno")},销_有效,1,销_金额,">0"),2))',
        'cneg': f'={one}ROUND(SUMIFS(销_金额,销_合同键,{e(k)},销_单位号,{c("unitno")},销_有效,1,销_金额,"<0"),2))',
        'cshipq': f'=IF({c("first")}<>1,0,SUMIFS({HN["shipq"]},{HN["key"]},{e(k)}))',
        'dsg': f'={one}ROUND(SUMIFS(资_净额,资_归类,"收客户货款",资_单位号,{c("unitno")},资_关联键,{e(k)}),2))',
        'dsgused': f'={one}ROUND(SUMIFS(销_指定分到,销_合同键,{e(k)},销_单位号,{c("unitno")}),2))',
        'cpos': f'={one}ROUND(SUMIFS(销_正额,销_合同键,{e(k)},销_单位号,{c("unitno")}),2))',
        'reserve': (f'=IF(OR({c("first")}<>1,{c("cnt")}<>1,{c("status")}<>""),0,'
                    f'ROUND(MAX(0,MIN({c("dsg")}-{c("dsgused")},{c("ctot")}-{c("cpos")})),2))'),
        'rowrcv': f'={one}ROUND(SUMIFS(销_已收,销_合同键,{e(k)},销_单位号,{c("unitno")}),2))',
        'rcv': f'=ROUND({c("rowrcv")}+{c("reserve")},2)',
        'inv': (f'={one}ROUND(SUMIFS(票_价税合计,票_单号键,{e(k)},票_方向,"开出",票_计入往来,1,票_单位号,{c("unitno")})'
                f'+SUMIFS(销_出库票额,销_合同键,{e(k)},销_单位号,{c("unitno")}),2))'),
        'needinv': f'=IF({c("unitno")}=0,1,INDEX(位_要开票,{c("unitno")}))',
        'efftot': f'=IF({c("status")}="结束",{c("cship")},MAX({c("ctot")},{c("cship")}))',
        'owe': f'=ROUND({c("efftot")}+{c("cneg")}-{c("rcv")},2)',
        'sship': (f'=IF({c("first")}<>1,"",IF({c("cship")}<=0.005,"未发货",IF(OR(AND({c("ctot")}>0,{c("cship")}>={c("ctot")}-0.005),'
                  f'AND({c("ctot")}<=0,{c("cqty")}>0,{c("cshipq")}>={c("cqty")}-0.0001),{c("status")}="结束"),"已发货","部分发货")))'),
        'srcv': (f'=IF({c("first")}<>1,"",IF({c("rcv")}<=0.005,"未付款",IF({c("rcv")}>={c("efftot")}+{c("cneg")}-0.005,"已付款",'
                 f'IF({c("cship")}<=0.005,"已预付","部分付款"))))'),
        'sinv': (f'=IF({c("first")}<>1,"",IF({c("needinv")}=0,"不开票",IF({c("inv")}<=0.005,"未开票",'
                 f'IF({c("inv")}>={c("efftot")}+{c("cneg")}-0.005,"已开票","部分开票"))))'),
        'done': (f'=IF({c("first")}<>1,"",IF({c("status")}="作废","作废",IF(AND({c("sship")}="已发货",{c("srcv")}="已付款",'
                 f'OR({c("sinv")}="已开票",{c("sinv")}="不开票")),"✓ 已完成（"&{c("sship")}&"、"&{c("srcv")}&"、"&{c("sinv")}&"）",'
                 f'{c("sship")}&"、"&{c("srcv")}&"、"&{c("sinv")})&IF({c("status")}="结束","（已结束）","")))'),
        'open': f'=IF(AND({c("first")}=1,{c("cnt")}=1,{c("status")}="",{c("sship")}<>"已发货"),1,0)',
        'olist': f'=IFERROR(INDEX({HN["no"]},MATCH($A2,{HN["opencum"]},0)),"")',
    }
    a = R('A')
    bad_num = ','.join(f'AND(TRIM({R(x)}&"")<>"",NOT(ISNUMBER({R(x)})))' for x in 'FHI')
    chain = [
        (f'{c("no")}=""', '"✗ 没填合同号（同一个合同每一行都要填）"'),
        (f'AND({c("first")}=1,{c("date")}=0)', f'IF(TRIM({a}&"")<>"",IF(ISTEXT({a}),"✗ 日期是文字：有「.」的用查找替换换成「-」",'
                                               f'"✗ 日期看不懂（输 10-8 或 2026/10/8，不要用 10.8）"),"✗ 合同第一行要填合同日期")'),
        (f'AND({c("first")}=1,{c("cusraw")}="")', '"✗ 合同第一行要填客户"'),
        (f'{c("unitno")}=0', f'"✗ 「"&{c("ccus")}&"」不在【往来单位】里，先去加一行"'),
        (f'INDEX(位_是客户,MAX(1,{c("unitno")}))=0', f'"✗ 「"&{c("unitname")}&"」在往来单位里不是客户（两边都有往来的，类型改成「客户和供应商」）"'),
        (f'AND({c("first")}=0,{c("cusraw")}<>"",{c("cusraw")}<>{c("ccus")})',
         f'"✗ 同一个合同号「"&{c("no")}&"」第一行的客户是「"&{c("ccus")}&"」，这一行不一样"'),
        (f'OR({bad_num})', '"✗ 数量、单价、金额要填数字"'),
        (f'AND({c("qty")}=0,{c("amt")}=0)', '"⚠ 没填数量、金额"'),
        (f'AND({c("first")}=0,{c("date")}>0,{c("date")}<>{c("cdate")})', '"⚠ 合同日期跟这个合同第一行不一样（按第一行算）"'),
        (f'{c("prod")}=""', '"⚠ 没填产品名称（销售登记选不到这一项）"'),
        (f'COUNTIFS({HN["lkey"]},{e(c("lkey"))},{HN["cnt"]},1)>1', '"⚠ 同一个合同里产品、规格一样的有两行：规格写清楚，发货才分得清"'),
        (f'NOT(OR({c("straw")}="",{c("straw")}="作废",{c("straw")}="结束"))', '"⚠ 合同状态只填作废、结束（空＝执行中）"'),
        (f'AND({c("cnt")}=1,{c("qty")}>0,{c("shipq")}>{c("qty")}+0.0001)',
         f'"⚠ 发货超过合同数量（合同 "&{c("qty")}&"，已发 "&{c("shipq")}&"）"'),
        (f'AND({c("first")}=1,{c("cdate")}<P_建账日)', '"ℹ 建账日以前签的合同：建账前发的货、收的钱不在这本账里（都结清了的合同状态选「结束」）"'),
        (f'{c("status")}="作废"', '"ℹ 作废"'),
    ]
    ch = '""'
    for cond, msg in reversed(chain):
        ch = f'IF({cond},{msg},{ch})'
    f['check'] = f'=IF({c("last")}=0,"",{ch})'
    return f


def contract_helper(wb):
    """the hidden _合 sheet (one row per contract row) and its names"""
    assert HC not in wb.sheetnames
    s = wb['_销']
    e2 = s['E2'].value
    assert e2.count('TRIM(C2&"")') == 4, e2
    unit_match = e2[1:].replace('TRIM(C2&"")', f'TRIM({_h("ccus")}&"")')
    h = wb.create_sheet(HC)
    h.sheet_state = 'hidden'
    f = helper_formulas(unit_match)
    for k, head in HKEYS:
        h[f'{L[k]}1'] = head
    for r in HELP_CON:
        h[f'A{r}'] = r - 1
        for k, _ in HKEYS:
            if k in ('n', 'opencum'):
                continue
            h[f'{L[k]}{r}'] = tr(f[k], f'{L[k]}2', f'{L[k]}{r}')
        h[f'{L["opencum"]}{r}'] = f'={L["open"]}{r}' if r == 2 else f'={L["opencum"]}{r - 1}+{L["open"]}{r}'
    last = HELP_CON[-1]
    for k, head in HKEYS:
        add_name(wb, HN[k], f'{HC}!${L[k]}$2:${L[k]}${last}')
    add_name(wb, '合同列表', f'OFFSET({HC}!${L["olist"]}$2,0,0,MAX(1,{HC}!${L["opencum"]}${last}),1)')
    return h


# ------------------------------------------------------------------ the 销售合同登记 sheet
def _style(dst, src):
    dst._style = copy(src._style)


def contract_sheet(wb):
    assert CON not in wb.sheetnames
    src = wb['销售登记']
    ws = wb.create_sheet(CON, index=wb.sheetnames.index('销售登记'))
    ws.sheet_properties.tabColor = copy(src.sheet_properties.tabColor)
    ws.sheet_view.showGridLines = False
    if src.sheet_properties.pageSetUpPr is not None:
        ws.sheet_properties.pageSetUpPr = copy(src.sheet_properties.pageSetUpPr)
    # rows 1-4 (like 销售登记: title and note over the input columns A:M, 回首页 right of the last column)
    last = CON_ROWS[-1]
    ws['A1'] = '销售合同登记'
    _style(ws['A1'], src['A1'])
    for col, *_ in CON_COLS[1:13]:
        _style(ws[f'{col}1'], src['B1'])
    ws.merge_cells('A1:M1')
    ws['W1'] = '← 回首页'
    _style(ws['W1'], src['U1'])
    ws['W1'].hyperlink = Hyperlink(ref='W1', location='首页!A1', display='← 回首页')
    ws['A2'] = CON_NOTE
    _style(ws['A2'], src['A2'])
    for col, *_ in CON_COLS[1:13]:
        _style(ws[f'{col}2'], src['B2'])
    ws.merge_cells('A2:M2')
    ws.row_dimensions[1].height = src.row_dimensions[1].height
    ws.row_dimensions[2].height = 82
    ws.row_dimensions[3].height = src.row_dimensions[3].height
    ws.row_dimensions[4].height = 44
    ws['A3'] = '筛选后看得见的行合计'
    for col in 'ABCDE':
        _style(ws[f'{col}3'], src['A3'])
    ws.merge_cells('A3:E3')
    ws['F3'] = f'=SUBTOTAL(9,F4:F{last})'
    _style(ws['F3'], src['F3'])
    ws['H3'] = '金额'
    _style(ws['H3'], src['H3'])
    ws['I3'] = f'=SUBTOTAL(9,I4:I{last})'
    _style(ws['I3'], src['I3'])
    ws['M3'] = '自动'
    _style(ws['M3'], src['P3'])
    for col in 'NO':
        ws[f'{col}3'] = f'=SUBTOTAL(9,{col}4:{col}{last})'
        _style(ws[f'{col}3'], src['F3'])
    for col in 'PQRST':
        ws[f'{col}3'] = f'=SUBTOTAL(9,{col}4:{col}{last})'
        _style(ws[f'{col}3'], src['Q3'])
    ws['U3'] = (f'=IF(COUNTIFS(C4:C{last},"<>",V4:V{last},"")>0,COUNTIFS(C4:C{last},"<>",V4:V{last},"")'
                f'&" 行右边没公式：选上一行右边灰色几格往下拉","")')
    for col in 'UV':
        _style(ws[f'{col}3'], src['S3'])
    ws.merge_cells('U3:V3')
    for col, head, width, sc in CON_COLS:
        ws[f'{col}4'] = head
        _style(ws[f'{col}4'], src[f'{sc}4'])
        ws.column_dimensions[col].width = width
    # data rows: styles from 销售登记 row 100 (a plain row: rows 5-8 still have the grey example look)
    for r in CON_ROWS:
        for col, head, width, sc in CON_COLS:
            _style(ws[f'{col}{r}'], src[f'{sc}100'])
        ws[f'N{r}'].number_format = 'General;[Red]-General;"-"'
        ws[f'O{r}'].number_format = 'General;[Red]-General;"-"'
        ws[f'I{r}'] = f'=IF(AND(ISNUMBER(F{r}),ISNUMBER(H{r})),F{r}*H{r},"")'
        ws[f'I{r}'].fill = copy(GREEN)
        n = 'ROW()-ROW($A$4)'
        ws[f'N{r}'] = f'=IFERROR(IF(INDEX({HN["cnt"]},{n})<>1,"",INDEX({HN["shipq"]},{n})),"")'
        ws[f'O{r}'] = (f'=IFERROR(IF(OR(INDEX({HN["cnt"]},{n})<>1,INDEX({HN["qty"]},{n})=0),"",'
                       f'INDEX({HN["qty"]},{n})-INDEX({HN["shipq"]},{n})),"")')
        top = f'OR(INDEX({HN["first"]},{n})<>1,INDEX({HN["status"]},{n})="作废")'
        for col, key in (('P', 'ctot'), ('Q', 'cship'), ('R', 'rcv'), ('S', 'owe'), ('T', 'inv')):
            ws[f'{col}{r}'] = f'=IFERROR(IF({top},"",INDEX({HN[key]},{n})),"")'
        ws[f'U{r}'] = f'=IFERROR(IF(INDEX({HN["first"]},{n})<>1,"",INDEX({HN["done"]},{n})),"")'
        ws[f'V{r}'] = (f'=IFERROR(IF(INDEX({HN["last"]},{n})=0,"",IF(INDEX({HN["check"]},{n})="","✓",'
                       f'INDEX({HN["check"]},{n}))),"")')
        al = copy(ws[f'U{r}'].alignment)
        al.horizontal = 'left'
        ws[f'U{r}'].alignment = al
    last = CON_ROWS[-1]
    # dropdowns and number checks (like 销售登记)
    def add_dv(dv, rng):
        ws.add_data_validation(dv)
        dv.add(rng)
    for d in src.data_validations.dataValidation:
        sq = str(d.sqref)
        if sq in ('A5:A1504', 'F5:F1504', 'H5:H1504', 'I5:I1504'):
            add_dv(DataValidation(type=d.type, operator=d.operator, formula1=d.formula1, formula2=d.formula2,
                                  allow_blank=True, showErrorMessage=d.showErrorMessage, errorTitle=d.errorTitle,
                                  error=d.error, errorStyle=d.errorStyle), f'{sq[0]}5:{sq[0]}{last}')
        if sq == 'B5:B1048576':
            add_dv(DataValidation(type='list', formula1='客户列表', allow_blank=True, showErrorMessage=True,
                                  errorStyle='warning', error='请从下拉里选；新客户先去【往来单位】加一行',
                                  showInputMessage=True, prompt='合同第一行选客户；同一个合同的其他行可以空着'), f'B5:B{last}')
    add_dv(DataValidation(type='list', formula1='"含税,不含税"', allow_blank=True, showErrorMessage=False), f'J5:J{last}')
    add_dv(DataValidation(type='list', formula1='"作废,结束"', allow_blank=True, showErrorMessage=True, errorStyle='warning',
                          error='只填作废、结束；空着＝执行中', showInputMessage=True,
                          prompt='空着＝执行中；作废＝不算了；结束＝剩下的不发了（按已发的算完成）'), f'M5:M{last}')
    add_dv(DataValidation(type='textLength', operator='lessThanOrEqual', formula1='60', allow_blank=True,
                          showErrorMessage=False, showInputMessage=True,
                          prompt='快工单的合同编号；同一个合同每一行都填一样的号（复制下来就行）'), f'C5:C{last}')
    # conditional formats (same colours as 销售登记: dxf 0 red, 3 orange, 4 green)
    def cf(rng, formula, dxf, prio):
        rule = Rule(type='expression', formula=[formula])
        rule.dxfId = dxf
        rule.priority = prio
        ws.conditional_formatting.add(rng, rule)
    cf(f'V5:V{last}', 'LEFT(V5,1)="✗"', 0, 1)
    cf(f'V5:V{last}', 'LEFT(V5,1)="⚠"', 3, 2)
    cf(f'V5:V{last}', 'V5="✓"', 4, 3)
    cf(f'U5:U{last}', 'LEFT(U5,1)="✓"', 4, 4)
    cf(f'S5:S{last}', 'AND(ISNUMBER(S5),S5>0.005)', 3, 5)
    cf(f'O5:O{last}', 'AND(ISNUMBER(O5),O5>0.0001)', 3, 6)
    ws.freeze_panes = 'D5'
    ws.auto_filter.ref = f'A4:{CON_LAST}{last}'
    ws.print_title_rows = '4:4'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = src.page_setup.paperSize
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins = copy(src.page_margins)
    return ws


def prefill(wb):
    """her one contract that 销售登记 already names (BF261103-099, row 5; her 客户明细帐 202611: 11-03 抽油杆接箍 2800×13)"""
    s = wb['销售登记']
    assert [s[f'{c}5'].value for c in 'BCDEFGH'] == ['陕西中科博发', 'BF261103-099', '抽油杆接箍', '1-1/16-10UN', 2800, '件', 13]
    ws = wb[CON]
    import datetime
    for col, v in zip('ABCDEFGH', [datetime.datetime(2026, 11, 3), '陕西中科博发', 'BF261103-099', '抽油杆接箍', '1-1/16-10UN',
                                   2800, '件', 13]):
        ws[f'{col}5'] = v
    ws['L5'] = '按销售登记第 5 行补登的，请对一下合同'


# ------------------------------------------------------------------ _销: the link of every 销售登记 row to its contract
def sales_links(wb):
    s = wb['_销']
    assert s['AQ1'].value == '发票状态' and s['AR1'].value is None
    c = lambda k: f'{k}2'
    k = 'AB2'
    cols = [
        ('AR', '合同首行', f'=IF({k}="",0,IFERROR(MATCH({esc(k)},{HN["key"]},0),0))'),
        ('AS', '合同单位号', f'=IF(AR2=0,0,INDEX({HN["unitno"]},AR2))'),
        ('AT', '合同客户', f'=IF(AR2=0,"",IF(AS2>0,INDEX(位_简称,AS2),INDEX({HN["ccus"]},AR2)))'),
        ('AU', '合同状态', f'=IF(AR2=0,"",INDEX({HN["status"]},AR2))'),
        ('AV', '品名数', f'=IF(AR2=0,0,COUNTIFS({HN["key"]},{esc(k)},{HN["pfirst"]},1))'),
        ('AW', '品名起', f'=IF(AV2=0,0,COUNTIF({HN["psort"]},"<"&AR2*10000)+1)'),
        ('AX', '唯一品名', f'=IF(AV2<>1,"",INDEX({HN["plist"]},AW2))'),
        ('AY', '品名首行', f'=IF(OR(AR2=0,G2=""),0,IFERROR(MATCH({esc(k + chr(38) + chr(34) + "|" + chr(34) + chr(38) + "G2")},{HN["pkey"]},0),0))'),
        ('AZ', '规格数', f'=IF(AY2=0,0,COUNTIFS({HN["pkey"]},{esc(k + chr(38) + chr(34) + "|" + chr(34) + chr(38) + "G2")},{HN["cnt"]},1))'),
        ('BA', '规格起', f'=IF(AZ2=0,0,COUNTIF({HN["ssort"]},"<"&AY2*10000)+1)'),
        ('BB', '唯一规格', f'=IF(AZ2<>1,"",INDEX({HN["slist"]},BA2))'),
        ('BC', '合同行', (f'=IF(OR(AY2=0,AND(AS2>0,E2>0,AS2<>E2)),0,IF(AZ2=1,IF(OR(H2="",H2=INDEX({HN["spec"]},AY2)),AY2,0),'
                       f'IFERROR(MATCH({esc(k + chr(38) + chr(34) + "|" + chr(34) + chr(38) + "G2" + chr(38) + chr(34) + "|" + chr(34) + chr(38) + "H2")},{HN["lkey"]},0),0)))')),
        ('BD', '合同单价', f'=IF(BC2=0,"",IF(INDEX({HN["hasp"]},BC2)=1,INDEX({HN["price"]},BC2),""))'),
        ('BE', '合同单位', f'=IF(BC2=0,"",INDEX({HN["unit"]},BC2))'),
        ('BF', '出库首', f'=IF(AO2="",0,IF(MATCH({esc("AO2")},销_出库键,0)=$A2,1,0))'),
        ('BG', '出库票额', (f'=IF(OR(BF2=0,E2=0),0,ROUND(SUMIFS(票_价税合计,票_单号键,{esc("AO2")},票_方向,"开出",票_计入往来,1,'
                         f'票_单位号,E2),2))')),
    ]
    for col, head, f in cols:
        assert s[f'{col}1'].value is None
        s[f'{col}1'] = head
        for r in HELP_SALES:
            s[f'{col}{r}'] = tr(f, f'{col}2', f'{col}{r}')
        add_name(wb, f'销_{head}', f'_销!${col}$2:${col}${HELP_SALES[-1]}')
    # 校验: the contract checks, before 还没定价 (a row whose spec is not picked has no price yet)
    v2 = s['V2'].value
    a = 'IF(M2=1,"⚠ 还没定价'
    assert v2.count(a) == 1 and v2.endswith('))')
    q = f'INDEX({HN["qty"]},MAX(1,BC2))'
    sq = f'INDEX({HN["shipq"]},MAX(1,BC2))'
    new = v2.replace(a, (
        'IF(AND(AS2>0,E2>0,AS2<>E2),"✗ 合同「"&F2&"」在【销售合同登记】是「"&AT2&"」的，这一行的客户不一样",'
        'IF(AU2="作废","⚠ 合同「"&F2&"」在【销售合同登记】已作废",'
        'IF(AND(AR2>0,G2<>"",AY2=0),"⚠ 合同「"&F2&"」里没有这个产品（规格、单价自己填）",'
        'IF(AND(AY2>0,AZ2>1,BC2=0),"⚠ 这个产品合同里有几个规格：规格从下拉选，单价才带得出来",'
        f'IF(AND(BC2>0,{q}>0,{sq}>{q}+0.0001),"⚠ 这一项发货超过合同数量（合同 "&{q}&"，已发 "&{sq}&"）",') + a)
    # 合同总金额: a contract in 销售合同登记 shows its own total (else the 发货 rows with that 合同号, as before)
    ac = s['AC2'].value
    old_ac = ('=IF(OR(S2<>1,AB2=""),"",ROUND(SUMIFS(销_金额,销_合同键,SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(AB2,"~","~~"),'
              '"*","~*"),"?","~?"),销_有效,1),2))')
    assert ac == old_ac, ac
    new_ac = (f'=IF(OR(S2<>1,AB2=""),"",IF(AND(AR2>0,INDEX({HN["cnt"]},MAX(1,AR2))=1),INDEX({HN["ctot"]},MAX(1,AR2)),'
              'ROUND(SUMIFS(销_金额,销_合同键,SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(AB2,"~","~~"),"*","~*"),"?","~?"),'
              '销_有效,1),2)))')
    rewrite(s, 'AC', HELP_SALES, old_ac, new_ac, 2)
    rewrite(s, 'V', HELP_SALES, v2, new + ')' * 5, 2)


# ------------------------------------------------------------------ 销售登记: contract data by default, dropdowns, headers
SHOW = 'IFERROR(INDEX({name},ROW()-ROW($A$4)),"")'


def sales_sheet(wb):
    ws = wb['销售登记']
    heads = {'B4': ('客户★', '客户★\n（有合同自动带）'),
             'C4': ('合同号\n（快工单合同编号）', '合同号\n（从下拉选合同）'),
             'D4': ('产品名称', '产品名称\n（选了合同从下拉选）'),
             'E4': ('规格型号', '规格型号\n（合同带，几个规格下拉选）'),
             'H4': ('单价', '单价\n（合同带，可改）'),
             'I4': ('金额\n（空＝数量×单价）', '金额\n（数量×单价，可改）'),
             'P4': ('合同总金额\n（自动，同合同号合计）', '合同总金额\n（自动，按合同登记）')}
    for ref, (old, new) in heads.items():
        set_text(ws, ref, old, new)
    defaults = {'B': '销_合同客户', 'D': '销_唯一品名', 'E': '销_唯一规格', 'G': '销_合同单位', 'H': '销_合同单价'}
    filled = {c: 0 for c in defaults}
    for r in SALES_ROWS:
        for col, name in defaults.items():
            cell = ws[f'{col}{r}']
            if cell.value is None:
                cell.value = '=' + SHOW.format(name=name)
                cell.fill = copy(GREEN)
                filled[col] += 1
        cell = ws[f'I{r}']
        v = cell.value
        assert v is None or v == f'=F{r}*H{r}' or isinstance(v, (int, float)), (r, v)
        if v is None or isinstance(v, str):
            cell.value = f'=IF(AND(ISNUMBER(F{r}),ISNUMBER(H{r})),F{r}*H{r},"")'
            cell.fill = copy(GREEN)
    # Q5 (已收款) had been cleared
    assert ws['Q5'].value is None and ws['Q6'].value == '=IFERROR(IF(INDEX(销_末行,ROW()-ROW($A$4))=0,"",INDEX(销_已收,ROW()-ROW($A$4))),"")'
    ws['Q5'] = ws['Q6'].value
    # dropdowns: open contracts; the contract's products; that product's specs (no error box: any text can still be typed)
    dvs = {str(d.sqref): d for d in ws.data_validations.dataValidation}
    assert 'C5:C1504' not in dvs and 'D5:D1504' not in dvs and dvs['E5:E1504'].type is None
    ws.data_validations.dataValidation.remove(dvs['E5:E1504'])
    def add_dv(f1, rng, prompt):
        d = DataValidation(type='list', formula1=f1, allow_blank=True, showErrorMessage=False, showInputMessage=True,
                           prompt=prompt)
        ws.add_data_validation(d)
        d.add(rng)
    add_dv('合同列表', 'C5:C1504', '下拉是【销售合同登记】里还没发完的合同；别的合同号也可以直接打')
    add_dv(f'IF(_销!$AV2>0,OFFSET({HC}!${L["plist"]}$2,_销!$AW2-1,0,_销!$AV2,1),{HC}!${L["plist"]}$1505)', 'D5:D1504',
           '选了合同号：下拉是这个合同的产品（只有一个产品就自动带）；没有合同的照原来打')
    add_dv(f'IF(_销!$AZ2>0,OFFSET({HC}!${L["slist"]}$2,_销!$BA2-1,0,_销!$AZ2,1),{HC}!${L["slist"]}$1505)', 'E5:E1504',
           '合同里这个产品只有一个规格就自动带，几个规格从下拉选；没有合同的照送货单写，同一产品每次写法一样')
    old, a2 = '右边自动出：', ws['A2'].value
    replace_in(ws, 'A2', old, '有合同的：先在【销售合同登记】登合同，发货时合同号从下拉选，客户、产品、规格、单位、单价自动带'
                              '（淡绿格是公式，可以直接改填），填发货日期、数量、出库单号就登完了，这一行就是销售记录；'
                              '合同的发货、收款、开票进度在【销售合同登记】看。' + old)
    grow_note(ws, 'A2', a2)
    return filled


def purchase_amounts(wb):
    ws = wb['采购登记']
    set_text(ws, 'I4', '金额\n（空＝数量×单价）', '金额\n（数量×单价，可改）')
    for r in SALES_ROWS:
        cell = ws[f'I{r}']
        v = cell.value
        assert v is None or v == f'=F{r}*H{r}' or isinstance(v, (int, float)), (r, v)
        if v is None or isinstance(v, str):
            cell.value = f'=IF(AND(ISNUMBER(F{r}),ISNUMBER(H{r})),F{r}*H{r},"")'
            cell.fill = copy(GREEN)


# ------------------------------------------------------------------ 往来单位 O61:O62 (现在) had been cleared
def units_fix(wb):
    ws = wb['往来单位']
    o60 = ws['O60'].value
    assert o60.startswith('=IFERROR(IF(INDEX(位_有效,ROW()-ROW($A$4))<>1,') and ws['O63'].value == o60
    for r in (61, 62):
        assert ws[f'O{r}'].value is None
        ws[f'O{r}'] = o60


# ------------------------------------------------------------------ money named to a contract stays with it; 资金台帐 check
def receipts(wb):
    u = wb['_位']
    assert u['BA1'].value is None
    for r in range(2, 302):
        set_text(u, f'AW{r}', f'=IF(T{r}<>1,0,ROUND(AT{r}-AU{r}+AV{r}-IF(R{r}=1,I{r},0),2))',
                 f'=IF(T{r}<>1,0,ROUND(AT{r}-AU{r}-BA{r}+AV{r}-IF(R{r}=1,I{r},0),2))')
        u[f'BA{r}'] = f'=IF(T{r}<>1,0,ROUND(SUMIFS({HN["reserve"]},{HN["unitno"]},$A{r}),2))'
    u['BA1'] = '合同预留'
    add_name(wb, '位_合同预留', '_位!$BA$2:$BA$301')
    z = wb['_资']
    y2 = z['Y2'].value
    old = ('IF(AND(O2<>"",F2="收客户货款",I2>0,COUNTIFS(销_合同键,SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(O2,"~","~~"),"*","~*"),"?","~?"),'
           '销_单位号,I2,销_有效,1)=0),"⚠ 关联单号「"&MID(O2,2,99)&"」在【销售登记】里没有这家客户的这个合同号（这笔钱按先欠先还分）",')
    new = ('IF(AND(O2<>"",F2="收客户货款",I2>0,COUNTIFS(销_合同键,SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(O2,"~","~~"),"*","~*"),"?","~?"),'
           f'销_单位号,I2,销_有效,1)+COUNTIFS({HN["key"]},SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(O2,"~","~~"),"*","~*"),"?","~?"),'
           f'{HN["unitno"]},I2,{HN["first"]},1)=0),"⚠ 关联单号「"&MID(O2,2,99)&"」在【销售合同登记】【销售登记】里都没有这家客户的'
           '这个合同号（这笔钱按先欠先还分）",')
    assert y2.count(old) == 1
    rewrite(z, 'Y', range(2, 3002), y2, y2.replace(old, new), 2)
    ws = wb['资金台帐']
    dv = [d for d in ws.data_validations.dataValidation if str(d.sqref) == 'H5:H3004']
    assert len(dv) == 1
    dv[0].prompt = ('付审批过的款选审批单号，固定支出选编号；收客户货款时客户指定付哪个合同的，填合同号'
                    '（钱记在那个合同上，发货前收的算预付，【销售合同登记】看已收、欠款）')


# ------------------------------------------------------------------ _参 (print range of the new sheet)
def params(wb):
    p = wb['_参']
    assert p['A30'].value is None and p['B29'].value == '=SUM($F$2:$F$4)'
    p['A30'] = '合同末行'
    p['B30'] = f'=MAX(MAX({HN["last"]}),5)+1'
    add_name(wb, 'P_合同末行', '_参!$B$30')


# ------------------------------------------------------------------ 首页
HOME_GUIDE = [
    ('签了销售合同',
     '【销售合同登记】一个产品一行：合同日期、客户、合同号（快工单合同编号，每一行都填）、产品、规格、数量、单价；同一个合同的第二行起'
     '合同日期、客户可以空着。右边自动出合同合计金额、已发货、预付／已收款、欠款、已开票和完成情况'),
    ('按合同发货',
     '【销售登记】合同号从下拉选，客户、产品（几个产品从下拉选）、规格、单位、单价自动带（淡绿，可以改）；填发货日期、数量、出库单号'
     '就登完了，这一行就是销售记录'),
    ('客户先付预付款、指定付哪个合同',
     '【资金台帐】收客户货款，关联单号填合同号：钱记在那个合同上（还没发货的算预付，不会拿去冲别的欠款），【销售合同登记】看已收、欠款'),
    ('合同作废、剩下的不发了',
     '【销售合同登记】那个合同的「合同状态」选「作废」（整个不算）或「结束」（按已发的算完成，指定给它的钱多出来的再去冲别的欠款）'),
]


def home(wb):
    ws = wb['首页']
    replace_in(ws, 'A2', '【销售登记】（发货）', '【销售合同登记】（签合同）、【销售登记】（发货）')
    # navigation: next to 快工单核对
    assert ws['B52'].value == '快工单核对' and ws['F52'].value is None and ws['G52'].value is None
    ws['F52'] = CON
    ws['F52']._style = copy(ws['F51']._style)
    ws['F52'].hyperlink = Hyperlink(ref='F52', location=f'{CON}!A1', display=CON)
    ws['G52'] = '签一个合同登一次：发货、收款、开票进度自动跟'
    for col in 'GH':
        ws[f'{col}52']._style = copy(ws[f'{col}51']._style)
    ws.merge_cells('G52:H52')
    # 常见情况怎么记: after 标记发票开了没有 (row 91), before the gap and 注意
    assert ws['B91'].value == '标记发票开了没有' and ws['B92'].value is None and ws['B93'].value == '注意'
    xlmod.insert_rows(wb, ws, 92, len(HOME_GUIDE), style_from=91)
    for i, (what, how) in enumerate(HOME_GUIDE):
        r = 92 + i
        ws[f'B{r}'], ws[f'D{r}'] = what, how
        for col in 'BCDEFGHIJKL':
            ws[f'{col}{r}']._style = copy(ws[f'{col}91']._style)
        ws.merge_cells(f'B{r}:C{r}')
        ws.merge_cells(f'D{r}:L{r}')
        ws.row_dimensions[r].height = max(32, 16 * -(-len(how) // 60) + 2)
    n = len(HOME_GUIDE)
    assert ws[f'B{93 + n}'].value == '注意'
    r99 = 99 + n
    replace_in(ws, f'B{r99}', '销售和采购各 1500 行', '销售合同、销售和采购各 1500 行')
    return n


# ------------------------------------------------------------------ 数据校验
# Its hidden columns AA:CH are indexed by the sheet row (AH r = problems among 资金台帐 helper rows 1..r, the ④ list
# finds the k-th problem with MATCH(k, AH, 0)), so whole rows must not be inserted there: ① gets its new line by moving
# A9:G16 down one row (cells only), the capacity check goes into the 销售登记 line, ④ gets a section at the bottom.
LIST_TOP, LIST_N = 460, 30          # ④ 销售合同登记: header row 459, problem rows 460..489


def checks(wb):
    from openpyxl.formatting.formatting import ConditionalFormattingList
    v = wb['数据校验']
    assert [v[f'B{r}'].value for r in range(8, 16)] == ['资金台帐', '销售登记', '采购登记', '发票登记', '付款审批',
                                                        '采购计划', '往来单位', '固定支出']
    assert v['B16'].value.startswith('「右边没公式」') and all(v[f'{c}17'].value is None for c in 'ABCDEFG')
    cfs = [(str(cf.sqref), list(cf.rules)) for cf in v.conditional_formatting]
    assert sorted(s for s, _ in cfs) == ['B1:B459', 'D1:D459'], cfs
    v.conditional_formatting = ConditionalFormattingList()
    xlmod.shift_region(wb, v, 16, 16, 1, 7, dr=1)          # the note
    xlmod.shift_region(wb, v, 9, 15, 1, 7, dr=1)           # 销售登记 … 固定支出
    last = LIST_TOP + LIST_N - 1
    for sq, rules in cfs:
        for rule in rules:
            v.conditional_formatting.add(sq.replace('459', str(last)), rule)
    for col in 'ABCDEFG':
        v[f'{col}9']._style = copy(v[f'{col}10']._style)
    v['B9'] = CON
    v['B9'].hyperlink = Hyperlink(ref='B9', location=f"'{CON}'!A1", display=CON)
    v['C9'] = f'=COUNTIF({HN["check"]},"✗*")'
    v['D9'] = '=IF(C9>0,"✗","✓")'
    v['E9'] = f'=COUNTIF({HN["check"]},"⚠*")'
    v['F9'] = f'=COUNTIFS({CON}!$C$4:$C$3505,"<>",{CON}!$V$4:$V$3505,"")'
    v['G9'] = '没填合同号、合同第一行没填合同日期或客户、客户不在往来单位表；发货超过合同数量、同一合同里产品规格重复（⚠）'
    for r in range(8, 17):
        v[f'A{r}'] = r - 7
        v.row_dimensions[r].height = 30
    v.row_dimensions[17].height = 28
    c4, f4 = v['C4'].value, v['F4'].value
    assert c4.startswith('=C8+C10+C11+C12+C13+C14+C15+C16+IF(C20>0'), c4[:80]
    assert f4.startswith('=E8+IF(F8>0,1,0)+E10+IF(F10>0,1,0)+E11+'), f4[:80]
    v['C4'] = c4.replace('=C8+C10+', '=C8+C9+C10+', 1)
    v['F4'] = f4.replace('=E8+IF(F8>0,1,0)+E10+', '=E8+IF(F8>0,1,0)+E9+IF(F9>0,1,0)+E10+', 1)
    h = wb['首页']
    b39 = h['B39'].value
    assert b39.count('N(数据校验!$C$8)+N(数据校验!$C$10)+') == 2, b39[:300]
    h['B39'] = b39.replace('N(数据校验!$C$8)+N(数据校验!$C$10)+', 'N(数据校验!$C$8)+N(数据校验!$C$9)+N(数据校验!$C$10)+')
    # 示例行; capacity (in the 销售登记 line, so nothing else moves)
    assert v['B38'].value.startswith('示例行还没删')
    old = '+COUNTIF(销售登记!$N:$N,"示例*")'
    replace_in(v, 'C38', old, old + f'+COUNTIF({CON}!$L:$L,"示例*")')
    set_text(v, 'B51', '销售登记超过 1500 行', '销售登记、销售合同登记超过 1500 行')
    replace_in(v, 'C51', 'INDEX(销售登记!$A:$A,1048576))', 'INDEX(销售登记!$A:$A,1048576))'
               f'+COUNTA(INDEX({CON}!$C:$C,ROW({CON}!$C$4)+1501):INDEX({CON}!$C:$C,1048576))')
    # ④ the rows with a problem: a section for 销售合同登记 after 固定支出 (437..457), like the 销售登记 one (165..225)
    assert v['B437'].value.startswith('="固定支出：共 ') and v['A457'].value.startswith('=IF(IF(20>$AO$50')
    for r in range(458, last + 1):
        assert all(v[f'{c}{r}'].value is None for c in 'ABCDEFG'), r
    for r in range(1, 1501):
        assert v[f'AP{r}'].value is None and v[f'CI{r}'].value is None, r
        ai, cb = v[f'AI{r}'].value, v[f'CB{r}'].value
        assert cb == f'=IF(OR(LEFT(INDEX(销_校验,{r}),1)="✗",LEFT(INDEX(销_校验,{r}),1)="⚠"),1,0)', (r, cb)
        v[f'AP{r}'] = ai.replace('AI', 'AP').replace('CB', 'CI')
        v[f'CI{r}'] = cb.replace('销_校验', HN['check'])
    hd = LIST_TOP - 1
    v[f'B{hd}'] = f'="{CON}：共 "&$AP$1500&" 行有问题"&IF($AP$1500>{LIST_N},"（只列前 {LIST_N} 行）","")'
    for col in 'ABCDEFG':
        v[f'{col}{hd}']._style = copy(v[f'{col}165']._style)
    v.merge_cells(f'B{hd}:G{hd}')
    v.row_dimensions[hd].height = v.row_dimensions[165].height
    for k in range(1, LIST_N + 1):
        r = LIST_TOP + k - 1
        a = f'$A{r}'
        v[f'A{r}'] = (f'=IF(IF({k}>$AP$1500,0,IFERROR(MATCH({k},$AP$1:$AP$1500,0),0))=0,"",'
                      f'IF({k}>$AP$1500,0,IFERROR(MATCH({k},$AP$1:$AP$1500,0),0)))')
        v[f'B{r}'] = f'=IF({a}="","",INDEX({HN["check"]},{a}))'
        v[f'C{r}'] = f'=IF({a}="","","{CON}")'
        v[f'D{r}'] = f'=IF({a}="","",INDEX({HN["rowno"]},{a}))'
        v[f'E{r}'] = f'=IF({a}="","",IF(INDEX({HN["cdate"]},{a})=0,"",INDEX({HN["cdate"]},{a})))'
        v[f'F{r}'] = f'=IF({a}="","",INDEX({HN["amt"]},{a}))'
        v[f'G{r}'] = (f'=IF({a}="","",INDEX({HN["no"]},{a})&"｜"&INDEX({HN["unitname"]},{a})&"｜"&INDEX({HN["prod"]},{a})'
                      f'&IF(INDEX({HN["spec"]},{a})="",""," "&INDEX({HN["spec"]},{a})))')
        for col in 'ABCDEFG':
            v[f'{col}{r}']._style = copy(v[f'{col}166']._style)
        v.row_dimensions[r].height = v.row_dimensions[166].height
    # the print range ends at the last listed problem (AZ1)
    assert v['AZ1'].value == '=MAX(62,MAX(AZ62:AZ459))' and v['AZ459'].value == '=IF(A459<>"",ROW(),0)'
    v['AZ1'] = f'=MAX(62,MAX(AZ62:AZ{last}))'
    for r in range(460, last + 1):
        assert v[f'AZ{r}'].value is None
        v[f'AZ{r}'] = f'=IF(A{r}<>"",ROW(),0)'
    # hidden helper columns: AA:AO and CA:CH are hidden groups; AP, CI join them
    cd = v.column_dimensions
    assert (cd['AA'].min, cd['AA'].max, cd['AA'].hidden) == (27, 41, True), (cd['AA'].min, cd['AA'].max)
    assert (cd['CA'].min, cd['CA'].max, cd['CA'].hidden) == (79, 86, True), (cd['CA'].min, cd['CA'].max)
    cd['AA'].max = 42
    cd['CA'].max = 87
    for k in ('AP', 'CI'):
        if k in cd and cd[k].min is None:
            del cd[k]


# ------------------------------------------------------------------ the 首页 reminder for contracts (a row after 46)
def home_reminder(wb):
    ws = wb['首页']
    assert ws['B46'].value.startswith('=IF(N(数据校验!$C$50)+N(数据校验!$C$51)') and ws['B47'].value is None
    assert ws['B48'].value.startswith('各张表')
    xlmod.insert_rows(wb, ws, 47, 1, style_from=46)
    first = f'{HN["first"]},1,{HN["cnt"]},1'
    left = f'COUNTIFS({first},{HN["status"]},"",{HN["sship"]},"<>已发货")'
    owe = f'COUNTIFS({first},{HN["status"]},"<>作废",{HN["sship"]},"已发货",{HN["srcv"]},"<>已付款")'
    ws['B47'] = (f'=IF({left}+{owe}=0,"","销售合同：还没发完 "&{left}&" 个，发完了还没收清 "&{owe}'
                 f'&" 个（看【销售合同登记】右边的完成情况）")')
    for col in 'BCDEFGHIJKL':
        ws[f'{col}47']._style = copy(ws[f'{col}46']._style)
    assert 'B46:L46' in [str(m) for m in ws.merged_cells.ranges]
    ws.merge_cells('B47:L47')


def run_all(wb, log=print):
    fix_panes(wb)
    contract_sheet(wb)
    contract_helper(wb)
    prefill(wb)
    log('销售合同登记、_合')
    sales_links(wb)
    filled = sales_sheet(wb)
    purchase_amounts(wb)
    units_fix(wb)
    log('销售登记 defaults', filled)
    receipts(wb)
    params(wb)
    checks(wb)
    n = home(wb)
    home_reminder(wb)
    log('首页、数据校验', n)
