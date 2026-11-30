"""A094 录入本（三）：销售单（照茗博家具销售单样张，可以直接打印）、填写说明、提示文字，和 build_entry。
销售单：右边黄格选客户、起止日期（或单据编号）；空着＝最后录的那一张单的客户和日期。一页 6 行（三等分针式打印纸放得下），超过自动接下一页，
最后一页印合计、应收金额、金额大写；格子是固定的（合并储存格照样张），只印用到的页。"""
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.styles import Alignment, Font, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.pagebreak import Break
from ebase94 import *
import entry94
import entry94b
import guide94

BLACK = Side(style='thin', color='FF000000')
BOX = Border(left=BLACK, right=BLACK, top=BLACK, bottom=BLACK)
SF = '宋体'
F_SLIP_T = Font(name=SF, size=16, bold=True)
F_SLIP = Font(name=SF, size=10)
F_SLIP_B = Font(name=SF, size=10, bold=True)
F_SLIP_S = Font(name=SF, size=9)
CTR = Alignment(horizontal='center', vertical='center')
LFT = Alignment(horizontal='left', vertical='center')
RGT = Alignment(horizontal='right', vertical='center')
SHRINK_L = Alignment(horizontal='left', vertical='center', shrink_to_fit=True)
SLIP_COLS = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I']
SEL = dict(cust='O3', a='O4', b='O5', no='O6')
XD_HC = 'K'                           # 隐藏：这一行明细是销货登记第几行
NAME_L, NAME_V = 'T', 'U'             # 隐藏的名称格


def s_(k):
    return xs_(k)


def sheet_xd(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    widths(ws, {'A': 6, 'B': 30, 'C': 18, 'D': 6, 'E': 10, 'F': 11, 'G': 14, 'H': 6, 'I': 16, 'J': 4, 'K': 6, 'L': 2,
                'M': 2, 'N': 10, 'O': 22, 'P': 2, 'Q': 62, 'T': 12, 'U': 14})
    ws.column_dimensions[XD_HC].hidden = True
    for c in (NAME_L, NAME_V):
        ws.column_dimensions[c].hidden = True
    # ── 右边：选择（不印）
    ws['N2'] = '选择要印的单（黄格）'
    ws['N2'].font = F_SECTION
    for (k, ref), lab in zip(SEL.items(), ['客户', '起始日期', '截止日期', '单据编号']):
        r = int(ref[1:])
        cl = ws[f'N{r}']
        cl.value, cl.font, cl.alignment = lab, F_PLAIN, RGT
        cell = ws[ref]
        cell.font, cell.fill, cell.border, cell.alignment = F_INPUT, fill('FFFFFF00'), BORDER, LFT
        if k in ('a', 'b'):
            cell.number_format = DATE
        if k == 'no':
            cell.number_format = TEXT
    dv(ws, '=客户下拉', SEL['cust'], warn=True, error='不在【客户】表里（照样可以用，要跟销货登记填的一样）')
    notes = ['空着＝最后录的那一行的客户、那个客户最后录的那一天的单。',
             '选了客户、日期空着＝这个客户最后录的那一天的单；',
             '填起始日期＝那一天，再填截止日期＝那段期间的全部。',
             '填了单据编号就只印那一张（客户、日期不看）。',
             '一页 6 行，多的接下一页，只印用到的页；最后一页印合计和金额大写。',
             '印之前先看打印预览，纸张大小在打印设置里选。']
    for i, t in enumerate(notes):          # 一行一句、不换行（这几列是销售单的列，高度不能改）
        c = ws[f'Q{3 + i}']
        c.value, c.font, c.alignment = t, F_NOTE, LFT
    info = [('N9', '="印 "&单_行数&" 行、"&单_页数&" 页"&IF(单_行数>' + str(SLIP_K * SLIP_P) + ',"（超过 ' + str(SLIP_K * SLIP_P) +
             ' 行：只印前面的，缩短日期再印）","")'),
            ('N10', '=IF(单_行数=0,IF(单_号<>"","没有这个单据编号的销货","这个客户、这段日期没有销货"),'
                    '"本单已收 "&TEXT(单_已收,"#,##0.00")&"，未收 "&TEXT(单_合计金额-单_已收,"#,##0.00"))'),
            ('N11', '=IF(单_红字>0,"这个客户、这段日期有 "&单_红字&" 行红字没印（先到【销货登记】改好）","")')]
    for ref, f in info:
        c = ws[ref]
        c.value, c.font, c.alignment = f, F_WARN, LFT
    # ── 隐藏的名称格
    cu, du, mc, mf = s_('cu'), s_('du'), s_('mc'), s_('mf')
    sel = lambda k: f"'{XD}'!${SEL[k][0]}${SEL[k][1:]}"
    items = [
        ('单_末行', f'=IFERROR(LOOKUP(2,1/({s_("ok")}=1),ROW({s_("ok")})-{R0 - 1}),0)', INT),
        ('单_号', f'=TRIM({sel("no")}&"")', GEN),
        ('单_客户', f'=IF(TRIM({sel("cust")}&"")<>"",TRIM({sel("cust")}&""),IF(单_末行>0,INDEX({cu},单_末行),""))', GEN),
        ('单_客末', f'=IFERROR(LOOKUP(2,1/(({s_("ok")}=1)*({cu}=单_客户)),{du}),0)', DATE),
        ('单_起', f'=IF(ISNUMBER({sel("a")}),INT({sel("a")}),单_客末)', DATE),
        ('单_止', f'=IF(ISNUMBER({sel("b")}),INT({sel("b")}),IF(ISNUMBER({sel("a")}),单_起,单_客末))', DATE),
        ('单_行数', f'=INDEX({mc},{N_XS})', INT),
        ('单_页数', f'=MIN({SLIP_P},MAX(1,ROUNDUP(单_行数/{SLIP_K},0)))', INT),
        ('单_首行', f'=IF(单_行数>0,IFERROR(MATCH(0.5,{mc},1),0)+1,0)', INT),
        ('单_合计数量', f'=SUMIFS({s_("q")},{mf},1)', NUM),
        ('单_合计金额', f'=SUMIFS({s_("a")},{mf},1)', MONEY0),
        ('单_已收', f'=SUMIFS({s_("rv")},{mf},1)', MONEY0),
        ('单_大写', f'={cn_upper("单_合计金额")}', GEN),
        ('单_单数', f'=COUNTIFS({mf},1,{s_("nw")},1)+IF(单_首行>0,IF(INDEX({s_("nw")},单_首行)=0,1,0),0)', INT),
        ('单_编号文字', f'=IF(单_首行=0,"",INDEX({s_("bn")},单_首行)&IF(单_单数>1," 等"&单_单数&"张",""))', GEN),
        ('单_日期文字', f'=IF(单_行数=0,"",IF(单_号<>"",TEXT(INDEX({du},单_首行),"yyyy-mm-dd"),IF(单_起=单_止,TEXT(单_起,"yyyy-mm-dd"),'
                    f'TEXT(单_起,"yyyy-mm-dd")&" 至 "&TEXT(单_止,"yyyy-mm-dd"))))', GEN),
        ('单_客户显示', f'=IF(单_号<>"",IF(单_首行>0,INDEX({cu},单_首行),""),单_客户)', GEN),
        ('单_地址', f'=IF(单_首行=0,"",INDEX({s_("addr")},单_首行)&"")', GEN),
        ('单_电话', f'=IF(单_首行=0,"",INDEX({s_("phone")},单_首行)&"")', GEN),
        ('单_结算', f'=IFERROR(LOOKUP(2,1/(({mf}=1)*(LEN({s_("way")})>0)),{s_("way")})&"","")', GEN),
        ('单_红字', f'=IF(单_号<>"",COUNTIFS({s_("err")},1,{s_("bn")},单_号),COUNTIFS({s_("err")},1,{cu},单_客户,{du},">="&单_起,{du},"<="&单_止))',
         INT),
        ('单_标题', f'=IF(TRIM({setting("title")}&"")<>"",TRIM({setting("title")}&""),TRIM({setting("shop")}&"")&"销售单")', GEN),
    ]
    for i, (name, f, fmt) in enumerate(items):
        r = 2 + i
        helper(ws, r, NAME_L, name)
        helper(ws, r, NAME_V, f, fmt)
        nm(name, f"'{XD}'!${NAME_V}${r}")
    # ── 每一页
    for p in range(1, SLIP_P + 1):
        s = 1 + (p - 1) * SLIP_ROWS
        used = f'{p}<=单_页数'
        last = f'{p}=单_页数'
        heights = [26, 16, 16, 16] + [16] * SLIP_K + [16, 18, 14, 14]
        for i, h in enumerate(heights):
            ws.row_dimensions[s + i].height = h
        ws.merge_cells(f'A{s}:I{s}')
        t = ws[f'A{s}']
        t.value, t.font, t.alignment = f'=IF({used},单_标题,"")', F_SLIP_T, CTR
        r = s + 1
        ws.merge_cells(f'A{r}:C{r}')
        ws.merge_cells(f'E{r}:I{r}')
        ws[f'A{r}'] = f'=IF({used},"日期："&单_日期文字,"")'
        ws[f'E{r}'] = f'=IF({used},"单据编号："&单_编号文字,"")'
        ws[f'A{r}'].font = ws[f'E{r}'].font = F_SLIP
        ws[f'A{r}'].alignment, ws[f'E{r}'].alignment = SHRINK_L, Alignment(horizontal='right', vertical='center', shrink_to_fit=True)
        r = s + 2
        for rg, f in ((f'A{r}:B{r}', '"购货单位："&单_客户显示'), (f'C{r}:F{r}', '"地址："&单_地址'), (f'G{r}:I{r}', '"电话："&单_电话')):
            ws.merge_cells(rg)
            cell = ws[rg.split(':')[0]]
            cell.value, cell.font, cell.alignment = f'=IF({used},{f},"")', F_SLIP, SHRINK_L
        r = s + 3
        for cl, h in zip(SLIP_COLS, ['行号', '品　　名', '规　格', '单位', '数量', '单价', '金额', '件数', '备注']):
            cell = ws[f'{cl}{r}']
            cell.value, cell.font, cell.alignment = f'=IF({used},"{h}","")', F_SLIP, CTR
        for j in range(1, SLIP_K + 1):
            r = s + 3 + j
            k = (p - 1) * SLIP_K + j
            hc = f'${XD_HC}{r}'
            helper(ws, r, XD_HC, f'=IF({k}<=单_行数,IFERROR(MATCH({k}-0.5,{mc},1),0)+1,0)', INT)
            ix = hc
            f = {'A': f'=IF({ix}>0,{k},"")',
                 'B': f'=IF({ix}>0,INDEX({s_("name")},{ix})&"","")',
                 'C': f'=IF({ix}>0,INDEX({s_("spec")},{ix})&"","")',
                 'D': f'=IF({ix}>0,INDEX({s_("unit")},{ix})&"","")',
                 'E': f'=IF({ix}>0,IF(INDEX({s_("q")},{ix})=0,"",INDEX({s_("q")},{ix})),"")',
                 'F': f'=IF({ix}>0,IF(ISNUMBER(INDEX({s_("price")},{ix})),INDEX({s_("price")},{ix}),""),"")',
                 'G': f'=IF({ix}>0,INDEX({s_("a")},{ix}),"")',
                 'H': f'=IF({ix}>0,IF(ISNUMBER(INDEX({s_("pcs")},{ix})),INDEX({s_("pcs")},{ix})*INDEX({s_("sg")},{ix}),""),"")',
                 'I': f'=IF({ix}>0,IF(INDEX({s_("tc")},{ix})<>1,INDEX(销货类型,INDEX({s_("tc")},{ix}))&" ","")&INDEX({s_("note")},{ix})&"","")'}
            fm = {'E': '0.00;-0.00;""', 'F': '#,##0.00;-#,##0.00;""', 'G': '#,##0.00;-#,##0.00;0.00', 'H': '0;-0;""'}
            for cl, v in f.items():
                cell = ws[f'{cl}{r}']
                cell.value, cell.font = v, F_SLIP
                cell.alignment = CTR if cl in ('A', 'D', 'H') else (Alignment(horizontal='right', vertical='center')
                                                                     if cl in ('E', 'F', 'G') else SHRINK_L)
                if cl in fm:
                    cell.number_format = fm[cl]
        r = s + 4 + SLIP_K
        d0, d1 = s + 4, s + 3 + SLIP_K
        pq, pa = f'SUM(E{d0}:E{d1})', f'SUM(G{d0}:G{d1})'
        ws.merge_cells(f'D{r}:F{r}')
        ws.merge_cells(f'G{r}:I{r}')
        tot = {'A': f'=IF({used},IF({last},"合计","小计"),"")',
               'B': f'=IF({used},IF({last},"合计数量："&TEXT(单_合计数量,"0.00"),"本页数量："&TEXT({pq},"0.00")),"")',
               'C': f'=IF({used},IF({last},"合计金额："&TEXT(单_合计金额,"#,##0.00"),"本页金额："&TEXT({pa},"#,##0.00")),"")',
               'D': f'=IF({used},IF({last},"应收金额："&TEXT(单_合计金额,"#,##0.00"),"（接下页）"),"")',
               'G': f'=IF({used},IF({last},"金额大写："&单_大写,""),"")'}
        for cl, v in tot.items():
            cell = ws[f'{cl}{r}']
            cell.value, cell.font = v, F_SLIP
            cell.alignment = CTR if cl == 'A' else SHRINK_L
        r = s + 5 + SLIP_K
        ws.merge_cells(f'A{r}:B{r}')
        ws.merge_cells(f'D{r}:F{r}')
        ws.merge_cells(f'G{r}:I{r}')
        for cl, v, al in (('A', f'=IF({used},"结算方式："&单_结算,"")', SHRINK_L), ('C', f'=IF({used},"送货人签字：","")', RGT),
                          ('G', f'=IF({used},"提货人签字：","")', LFT)):
            cell = ws[f'{cl}{r}']
            cell.value, cell.font, cell.alignment = v, F_SLIP, al
        r = s + 6 + SLIP_K
        ws.merge_cells(f'A{r}:C{r}')
        ws.merge_cells(f'D{r}:H{r}')
        for cl, v, al in (('A', f'=IF({used},"地址："&TRIM({setting("addr")}&""),"")', SHRINK_L),
                          ('D', f'=IF({used},TRIM({setting("bank")}&""),"")', SHRINK_L),
                          ('I', f'=IF({used},{p}&"/"&单_页数,"")', RGT)):
            cell = ws[f'{cl}{r}']
            cell.value, cell.font, cell.alignment = v, F_SLIP_S, al
        r = s + 7 + SLIP_K
        ws.merge_cells(f'A{r}:C{r}')
        cell = ws[f'A{r}']
        cell.value, cell.font, cell.alignment = f'=IF({used},"电话/微信："&TRIM({setting("tel")}&""),"")', F_SLIP_S, SHRINK_L
        ws.merge_cells(f'J{s + 3}:J{s + 5 + SLIP_K}')
        side = ws[f'J{s + 3}']
        side.value = f'=IF({used},TRIM({setting("copies")}&""),"")'
        side.font = F_SLIP_S
        side.alignment = Alignment(horizontal='center', vertical='center', text_rotation=255, wrap_text=True)
        if p < SLIP_P:
            ws.row_breaks.append(Break(id=s + SLIP_ROWS - 1))
    # 框线：用到的页才画（表头、明细、合计、结算）
    pg = f'INT((ROW()-1)/{SLIP_ROWS})+1<=单_页数'
    rel = f'MOD(ROW()-1,{SLIP_ROWS})'
    rule = f'AND({pg},{rel}>=3,{rel}<={5 + SLIP_K})'
    ws.conditional_formatting.add(f'A1:I{SLIP_ROWS * SLIP_P}', FormulaRule(formula=[rule], border=BOX))
    ws.freeze_panes = None
    ws.sheet_view.showGridLines = False
    ROW_BREAKS[XD] = True
    ENTRY_PRINT[XD] = f"'{XD}'!$A$1:INDEX('{XD}'!$J$1:$J${SLIP_ROWS * SLIP_P},单_页数*{SLIP_ROWS})"
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.scale = 100
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top = ws.page_margins.bottom = 0.2
    ws.page_margins.header = ws.page_margins.footer = 0
    ws.print_options.horizontalCentered = True


def sheet_guide(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '填写说明', 'B')
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 120
    r = 3
    for kind, text in guide94.ENTRY_GUIDE:
        cell = ws.cell(r, 2, text)
        if kind == 'h':
            cell.font = F_SECTION
            ws.row_dimensions[r].height = 22
        else:
            cell.font = F_PLAIN
            cell.alignment = A_WRAP
            ws.row_dimensions[r].height = max(18, 16 * (1 + len(text) // 62))
        r += 1


def sheet_msg(ws):
    ws.sheet_state = 'hidden'
    for i, m in enumerate(MSGS, 1):
        ws.cell(i, 1, m)
    nm('提示', f"'{MSG}'!$A$1:$A${len(MSGS)}")


def build_entry():
    MSGS[1:] = []
    NAMES.clear()
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    for s in ENTRY_SHEETS:
        wb.create_sheet(s)
    sheet_guide(wb[GD])
    entry94.sheet_jc(wb[JC])
    USED.clear()
    for s, fn in ((SP, lambda w: entry94.sheet_sp(w)), (KH, lambda w: entry94.sheet_party(w, 'kh')),
                  (GY, lambda w: entry94.sheet_party(w, 'gy')), (XS, entry94b.sheet_xs), (JH, entry94b.sheet_jh),
                  (SK, lambda w: entry94b.sheet_pay(w, 'sk')), (FK, lambda w: entry94b.sheet_pay(w, 'fk')),
                  (TZ, entry94b.sheet_tz), (YD, entry94b.sheet_yd)):
        fn(wb[s])
        fit_tips(wb[s])
    sheet_xd(wb[XD])
    entry94.sheet_jc_helpers(wb[JC])
    sheet_msg(wb[MSG])
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    wb.active = wb.sheetnames.index(XS)
    return wb
