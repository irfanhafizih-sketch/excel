"""A013 report book: 客户结算单 and 厂商结算单, both made from the 订货台账.
客户结算单: pick a customer and the dates (空＝首页的月份); the orders (拉货日期, else 订货日期) and the money (资金台帐 客户回款, and
            客户直付厂家) come in date order with the running 未收 balance, then 本期合计 and the signature lines.
厂商结算单: pick a plant and the dates; the orders it made, grouped by 产品 + 配方价 like the plant's own 应收款明细表, then 杂项, what
            we bought from it, 上期结转, every payment (ours and the customers' paid straight to the plant) and 期末应付.
Only the rows used are printed (the print area ends at a row worked out by a formula)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, Alignment
from rbase13 import *
from ledger13 import GID, h_moves, h_delta, per, before

LMAX = 300               # lines on one 客户结算单
LINE0 = 13               # first line row (row 11 header, row 12 上期结转)
F_BIG_TITLE = Font(name=FONT, size=16, bold=True)
A_CENTER = Alignment(horizontal='center', vertical='center')
A_RIGHT = Alignment(horizontal='right', vertical='center')


def val(rng, i):
    """the entry cell as it is (number or text); "" when it is empty"""
    return f'IF(INDEX({rng},{i})&""="","",INDEX({rng},{i}))'


def boxes_row(ws, boxes):
    for label, f, a, b, fm in boxes:
        for cc in range(CI(a), CI(b) + 1):
            head(ws, 7, cc, None)
            total(ws, 8, cc, None, fm)
        head(ws, 7, a, label)
        c_ = total(ws, 8, a, '=' + f, fm)
        c_.alignment = Alignment(horizontal='center', vertical='center', shrink_to_fit=True)
        if a != b:
            ws.merge_cells(f'{a}7:{b}7')
            ws.merge_cells(f'{a}8:{b}8')
    ws.row_dimensions[7].height = 30
    ws.row_dimensions[8].height = 22


def print_setup(ws, title_rows):
    ws.print_title_rows = title_rows
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5


# ===================================================================================== 客户结算单
def build_kj(ws, r):
    sel, d0, d1 = '选客户序', '客户结算起', '客户结算止'
    cols = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J']
    last = 'J'
    hc = ['L', 'M', 'N', 'O']            # key, src (1 order, 2 money, 3 paid to plant), i, seg
    lab, valc = 'Q', 'R'
    title(ws, '客户结算单（选客户和起止日期，打印给客户核对、结账）', last)
    note(ws, '黄格选客户（下拉）和起止日期：客户空着＝应收汇总的第一个，日期空着＝【首页】的月份。上期结转＝起始日以前欠我们的；'
             '明细按日期排（拉货日期，没填按订货日期），货款是【订货台账】这个客户的订单，收款是【资金台帐】选了这个客户的'
             '「客户回款」和【客户直付厂家】（打给厂里的也算收到）。右边是记到这一行的未收余额（负数＝客户预付）。'
             '直接打印：只打第 5 行以下用到的行（每页重复表头）。', last, height=52)
    plain(ws, 3, 'A', '客户').font = F_TOTAL
    ws.merge_cells('B3:C3')
    inp(ws, 3, 'B')
    plain(ws, 3, 'D', '起始日').font = F_TOTAL
    ws.merge_cells('E3:F3')
    inp(ws, 3, 'E', None, DATE_CN)
    plain(ws, 3, 'G', '截止日').font = F_TOTAL
    inp(ws, 3, 'H', None, DATE_CN)
    ws.merge_cells('I3:J3')
    plain(ws, 3, 'I', '（客户空着＝应收汇总第一个；日期空着＝首页的月份）').font = F_HELPER
    dv_list(ws, '=dwd_cus_list', 'B3')

    pre = h_moves(r, sel, lambda rng: before(rng, d0))
    cur = h_moves(r, sel, lambda rng: per(rng, d0, d1))
    g = lambda body: f'=IF({sel}=0,0,{body})'
    items = [
        (sel, f'=IF({tr("$B$3")}="",IFERROR(MATCH(1,dwd_k_ar,0),0),IFERROR(MATCH({esc(tr("$B$3"))},dwd_name,0),0))', INT),
        (d0, '=IF(ISNUMBER($E$3),INT($E$3),月初)', DATE),
        (d1, '=IF(ISNUMBER($H$3),INT($H$3),月末)', DATE),
        ('客户名称', f'=IF({sel}=0,"",INDEX(dwd_name,{sel}))', None),
        ('客户全称', f'=IF({sel}=0,"",INDEX(dwd_full,{sel}))', None),
        ('客户期初', g(f'ROUND(INDEX(dwd_h0,{sel})+{h_delta(pre)},2)'), MONEY),
        ('客户本期货款', g(cur['sale']), MONEY),
        ('客户本期收款', g(f'{cur["cash"]}+{cur["zfc"]}'), MONEY),
        ('客户期末', '=ROUND(客户期初+客户本期货款-客户本期收款,2)', MONEY),
        ('客户本期吨数', g(f'SUMIFS({r.dh("qty_u")},{r.dh("cus_i")},{sel},{r.dh("ok")},1,{r.dh("cat_i")},{CPT["饲料"]},'
                          f'{per(r.dh("date_u"), d0, d1)})'), NUM),
        ('客户笔数', '=COUNT(jsd_kh)', INT),
        ('客户列数', f'=MIN(客户笔数,{LMAX})', INT),
        ('客户打印止', f'={LINE0 - 1}+客户列数+4', INT),
    ]
    hidden_names(ws, items, lab, valc, row0=3)
    ROWS['kj'] = {name: 3 + i for i, (name, _, _) in enumerate(items)}
    ROWS['kj_cols'] = dict(val=valc, hc=hc, last=last)

    ws.merge_cells(f'A4:{last}4')
    c_ = plain(ws, 4, 'A', f'=IF({sel}=0,IF({tr("$B$3")}="","（还没有客户的往来：先在录入本记订货、收款）","✘ 选的客户不在【往来单位】"),'
                           f'IF({d0}>{d1},"✘ 起始日比截止日晚",IF(客户笔数>{LMAX},"⚠ 这段期间有 "&客户笔数&" 笔，只列前 {LMAX} 笔'
                           f'（本期合计、期末是对的）：把期间缩短，分几张打",IF(INDEX(dwd_type_i,{sel})<>{DWT["客户"]},"注意：选的不是客户类型的单位",'
                           f'IF({tr("$B$3")}="","（客户空着：先显示应收汇总的第一个客户，在 B3 下拉选别的）","")))))')
    c_.border = Border()
    cf_bad(ws, 'A4', 'OR(LEFT($A$4,1)="✘",LEFT($A$4,1)="⚠")')
    ws.merge_cells(f'A5:{last}5')
    c_ = ws.cell(5, 1, '=公司名&"　结算单"')
    c_.font, c_.alignment = F_BIG_TITLE, A_CENTER
    ws.row_dimensions[5].height = 30
    ws.merge_cells('A6:F6')
    ws.cell(6, 1, '="客户："&客户名称&IF(AND(客户全称<>"",客户全称<>客户名称),"（"&客户全称&"）","")').font = F_TOTAL
    ws.merge_cells(f'G6:{last}6')
    c_ = ws.cell(6, 7, f'="结算期间："&TEXT({d0},"yyyy年m月d日")&" 至 "&TEXT({d1},"yyyy年m月d日")')
    c_.font, c_.alignment = F_TOTAL, A_RIGHT
    boxes_row(ws, [('上期结转（期初未收）', '客户期初', 'A', 'B', MONEY), ('本期货款', '客户本期货款', 'C', 'C', MONEY),
                   ('本期饲料（吨）', '客户本期吨数', 'D', 'E', NUM), ('本期收款', '客户本期收款', 'F', 'G', MONEY),
                   ('期末未收', '客户期末', 'H', 'H', MONEY),
                   ('期末未收（大写）', f'IF(客户期末<0,"（预收）","")&{upper("客户期末")}', 'I', 'J', None)])
    ws.merge_cells(f'A9:{last}9')
    contact = '&IF(联系人&电话="","","　联系人："&联系人&" "&电话)'
    c_ = ws.cell(9, 1, f'=结算说明{contact}')
    c_.font, c_.alignment = F_NOTE, A_WRAP
    ws.merge_cells(f'A10:{last}10')
    c_ = ws.cell(10, 1, '=IF(收款账户="","","收款账户："&收款账户)')
    c_.font, c_.alignment = F_NOTE, A_WRAP
    ws.row_dimensions[9].height = 30
    heads(ws, 11, 'A', ['序号', '日期', '产品／摘要', '数量', '单位', '单价', '货款金额', '收款金额', '未收余额', '备注'], height=22)
    for c in cols:
        plain(ws, 12, c)
    plain(ws, 12, 'B', '上期结转')
    plain(ws, 12, 'C', f'="（"&TEXT({d0},"yyyy年m月d日")&" 以前未收）"')
    plain(ws, 12, 'I', '=客户期初', MONEY)
    for c, w in zip(cols, [5, 11, 30, 8, 5, 10, 13, 13, 14, 30]):
        ws.column_dimensions[c].width = w

    dh = lambda k: r.dh(k)
    note_dh = (f'INDEX({dh("note")},{{i}})&""&IF(AND(ISNUMBER(INDEX({dh("pick")},{{i}})),ISNUMBER(INDEX({dh("date")},{{i}}))),'
               f'IF(INT(INDEX({dh("pick")},{{i}}))<>INT(INDEX({dh("date")},{{i}})),IF(INDEX({dh("note")},{{i}})&""="","","，")&"订货 "'
               f'&TEXT(INDEX({dh("date")},{{i}}),"m月d日"),""),"")')
    zmemo = f'IF(INDEX({r.zj("memo")},{{i}})&""="","","："&INDEX({r.zj("memo")},{{i}}))'
    acct = f'INDEX({r.acc("name")},INDEX({r.zj("acct_i")},{{i}}))&""'
    znote = f'IF(INDEX({r.zj("note")},{{i}})&""="","","，"&INDEX({r.zj("note")},{{i}}))'
    # column: (format, order row, money row, plant row, 本期合计, signature, date line)
    spec = [
        ('A', INT, 'K', 'K', 'K', '""', '""', '""'),
        ('B', DATE, 'D', 'D', 'D', '"本期合计"', '"客户签章："', '"日期："'),
        ('C', None, f'INDEX({dh("prod")},{{i}})&""',
         f'IF(-INDEX({r.zj("h")},{{i}})<0,"退款","收款")&{zmemo}',
         f'"直付厂家（"&INDEX({r.dw("name")},INDEX({r.zf("mfr_i")},{{i}}))&"）"', '""', '""', '""'),
        ('D', NUM, val(dh('qty'), '{i}'), '""', '""', '""', '""', '""'),
        ('E', None, f'IFERROR(INDEX({r.cp("unit")},INDEX({dh("prod_i")},{{i}}))&"","")', '""', '""', '""', '""', '""'),
        ('F', NUM, val(dh('price'), '{i}'), '""', '""', '""', '"本公司签章："', '"日期："'),
        ('G', MONEY, f'INDEX({dh("amt_u")},{{i}})', '""', '""', '客户本期货款', '""', '""'),
        ('H', MONEY, '""', f'-INDEX({r.zj("h")},{{i}})', f'INDEX({r.zf("amt_u")},{{i}})', '客户本期收款', '""', '""'),
        ('I', MONEY, 'BAL', 'BAL', 'BAL', '客户期末', '""', '""'),
        ('J', None, note_dh, f'{acct}&{znote}',
         f'INDEX({r.zf("note")},{{i}})&""', '""', '""', '""'),
    ]
    end = LINE0 + LMAX + 3
    for k in range(1, LMAX + 5):
        x = LINE0 + k - 1
        key, src, ii, sg = (f'${h}{x}' for h in hc)
        helper(ws, x, hc[3], f'=IF({k}<=客户列数,1,IF({k}=客户列数+1,2,IF({k}=客户列数+3,3,IF({k}=客户列数+4,4,0))))', INT)
        helper(ws, x, hc[0], f'=IF({sg}=1,SMALL(jsd_kh,{k}),0)', INT)
        helper(ws, x, hc[1], f'=IF({key}=0,0,IF(MOD({key},100000)>=90000,3,IF(MOD({key},100000)>=50000,2,1)))', INT)
        helper(ws, x, hc[2], f'=IF({key}=0,0,MOD({key},100000)-CHOOSE({src},0,50000,90000))', INT)
        for colx, fm, a_, b_, c3, tot, s3, s4 in spec:
            def one(e):
                if e == 'K':
                    return str(k)
                if e == 'D':
                    return f'INT({key}/100000)'
                if e == 'BAL':
                    return f'ROUND(N(I{x - 1})+N(G{x})-N(H{x}),2)'
                return e.replace('{i}', ii)
            fa, fb, fc = one(a_), one(b_), one(c3)
            line = fa if fa == fb == fc else f'CHOOSE({src},{fa},{fb},{fc})'
            f = f'=IF({sg}=1,{line},IF({sg}=2,{tot},IF({sg}=3,{s3},IF({sg}=4,{s4},""))))'
            c_ = ws.cell(x, CI(colx), f)
            c_.font = F_PLAIN
            if fm:
                c_.number_format = fm
    rng = f'A{LINE0}:{last}{end}'
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'${hc[3]}{LINE0}=1'], border=BORDER))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'${hc[3]}{LINE0}=2'], border=BORDER, fill=FILL_TOTAL,
                                                   font=Font(bold=True)))
    for h in hc + [lab, valc]:
        ws.column_dimensions[h].hidden = True
    ws.freeze_panes = 'A12'
    print_setup(ws, '11:11')
    t = ws.title
    PRINT[t] = f"'{t}'!$A$5:INDEX('{t}'!${last}$1:${last}${end},'{t}'!${valc}${ROWS['kj']['客户打印止']})"
    ROWS['kj_cols']['end'] = end


# ===================================================================================== 厂商结算单
NP, NMX, NPAY = 60, 30, 40           # most product groups, 杂项 lines, payment lines on one statement
CL0 = 12                             # first line row (row 11 header)
SEGS = ['产品', '产品合计', '杂项', '杂项小计', '采购', '应付合计', '空1', '上期结转', '付款', '付款合计', '期末应付', '大写', '空2', '签章',
        '日期']
SEG = {s: i + 1 for i, s in enumerate(SEGS)}


def build_cj(ws, r):
    sel, d0, d1 = '选厂商序', '厂商结算起', '厂商结算止'
    last = 'H'
    hcs = ['J', 'K', 'L', 'M']           # seg, k, key / gid, src
    lab, valc = 'O', 'P'
    title(ws, '厂商结算单（按订货台账生成，跟厂商的应收款明细表对）', last)
    note(ws, '黄格选生产厂商（下拉）和起止日期：厂商空着＝第一个生产厂商，日期空着＝【首页】的月份。产品是【订货台账】这段期间这个厂商做的订单'
             '（按拉货日期，没填按订货日期），同一个产品、同一个配方价合成一行，跟厂商账单的品名、数量、配方价、金额一行一行对；'
             '杂项＝【厂商杂项】；付款＝【资金台帐】「付厂商货款」和【客户直付厂家】。期末应付正数＝我们欠厂商，负数＝我们预付'
             '（厂商账单上的「应收余额」）。对不上的：先看有没有漏记的订单、配方价填错的、杂项没记的。', last, height=60)
    plain(ws, 3, 'A', '生产厂商').font = F_TOTAL
    ws.merge_cells('B3:C3')
    inp(ws, 3, 'B')
    plain(ws, 3, 'D', '起始日').font = F_TOTAL
    inp(ws, 3, 'E', None, DATE_CN)
    plain(ws, 3, 'F', '截止日').font = F_TOTAL
    inp(ws, 3, 'G', None, DATE_CN)
    plain(ws, 3, 'H', '（空着＝首页的月份）').font = F_HELPER
    dv_list(ws, '=dwd_mfr_list', 'B3')

    pre = h_moves(r, sel, lambda rng: before(rng, d0))
    g = lambda body: f'=IF({sel}=0,0,{body})'
    T = lambda n_: f'厂T{n_}'
    items = [
        (sel, f'=IF({tr("$B$3")}="",IFERROR(MATCH(1,dwd_km,0),0),IFERROR(MATCH({esc(tr("$B$3"))},dwd_name,0),0))', INT),
        (d0, '=IF(ISNUMBER($E$3),INT($E$3),月初)', DATE),
        (d1, '=IF(ISNUMBER($G$3),INT($G$3),月末)', DATE),
        ('厂商名称', f'=IF({sel}=0,"",INDEX(dwd_name,{sel}))', None),
        ('厂商全称', f'=IF({sel}=0,"",INDEX(dwd_full,{sel}))', None),
        ('厂商期初', g(f'-ROUND(INDEX(dwd_h0,{sel})+{h_delta(pre)},2)'), MONEY),
        ('厂商产品', '=SUM(csd_cost)', MONEY),
        ('厂商数量', '=SUM(csd_qty)', NUM),
        ('厂商杂项', g(f'SUMIFS({r.zx("amt_u")},{r.zx("mfr_i")},{sel},{per(r.zx("date_u"), d0, d1)})'), MONEY),
        ('厂商采购', g(f'SUMIFS({r.cg("amt_u")},{r.cg("sup_i")},{sel},{per(r.cg("date_u"), d0, d1)})'), MONEY),
        ('厂商应付', '=ROUND(厂商产品+厂商杂项+厂商采购,2)', MONEY),
        ('厂商付款', g(f'SUMIFS({r.zj("h")},{r.zj("unit_i")},{sel},{per(r.zj("date_u"), d0, d1)})'
                       f'+SUMIFS({r.zf("amt_u")},{r.zf("mfr_i")},{sel},{per(r.zf("date_u"), d0, d1)})'), MONEY),
        ('厂商期末', '=ROUND(厂商期初+厂商应付-厂商付款,2)', MONEY),
        ('厂商缺价笔数', '=SUM(csd_nc)', INT),
        ('厂商缺价数量', '=SUMIFS(csd_qty,csd_nc,1)', NUM),
        ('厂商品种数', '=COUNT(csd_first)', INT),
        ('厂商杂项数', '=COUNT(csd_zx)', INT),
        ('厂商付款数', '=COUNT(csd_pay)', INT),
        (T(1), f'=MIN(厂商品种数,{NP})', INT),
        (T(2), f'={T(1)}+1', INT),
        (T(3), f'={T(2)}+MIN(厂商杂项数,{NMX})', INT),
        (T(4), f'={T(3)}+IF(厂商杂项数>0,1,0)', INT),
        (T(5), f'={T(4)}+IF(ABS(厂商采购)>0.005,1,0)', INT),
        (T(6), f'={T(5)}+1', INT),
        (T(7), f'={T(6)}+1', INT),
        (T(8), f'={T(7)}+1', INT),
        (T(9), f'={T(8)}+MIN(厂商付款数,{NPAY})', INT),
        (T(10), f'={T(9)}+1', INT),
        (T(11), f'={T(10)}+1', INT),
        (T(12), f'={T(11)}+1', INT),
        (T(13), f'={T(12)}+1', INT),
        (T(14), f'={T(13)}+1', INT),
        (T(15), f'={T(14)}+1', INT),
        ('厂商打印止', f'={CL0 - 1}+{T(15)}', INT),
    ]
    hidden_names(ws, items, lab, valc, row0=3)
    ROWS['cj'] = {name: 3 + i for i, (name, _, _) in enumerate(items)}

    ws.merge_cells(f'A4:{last}4')
    c_ = plain(ws, 4, 'A', f'=IF({sel}=0,IF({tr("$B$3")}="","（还没有生产厂商：先在【往来单位】加，类型选生产厂商）","✘ 选的厂商不在【往来单位】"),'
                           f'IF({d0}>{d1},"✘ 起始日比截止日晚",IF(OR(厂商品种数>{NP},厂商杂项数>{NMX},厂商付款数>{NPAY}),'
                           f'"⚠ 行数太多，只列前面的（合计、期末是对的）：把期间缩短",IF(厂商缺价笔数>0,"⚠ 有 "&厂商缺价笔数&" 笔订单还没填配方价'
                           f'（金额先算 0）：在【配方价】或订货台账填上",""))))')
    c_.border = Border()
    cf_bad(ws, 'A4', 'OR(LEFT($A$4,1)="✘",LEFT($A$4,1)="⚠")')
    ws.merge_cells(f'A5:{last}5')
    c_ = ws.cell(5, 1, '=厂商全称&" — "&公司名&"　结算单"')
    c_.font, c_.alignment = F_BIG_TITLE, A_CENTER
    ws.row_dimensions[5].height = 30
    ws.merge_cells('A6:D6')
    ws.cell(6, 1, '="生产厂商："&厂商名称&IF(AND(厂商全称<>"",厂商全称<>厂商名称),"（"&厂商全称&"）","")').font = F_TOTAL
    ws.merge_cells(f'E6:{last}6')
    c_ = ws.cell(6, 5, f'="结算期间："&TEXT({d0},"yyyy年m月d日")&" 至 "&TEXT({d1},"yyyy年m月d日")')
    c_.font, c_.alignment = F_TOTAL, A_RIGHT
    boxes_row(ws, [('上期结转（期初应付）', '厂商期初', 'A', 'B', MONEY), ('本期产品（配方价）', '厂商产品', 'C', 'C', MONEY),
                   ('本期数量', '厂商数量', 'D', 'D', NUM), ('杂项及采购', '厂商杂项+厂商采购', 'E', 'F', MONEY),
                   ('本期付款（含客户直付）', '厂商付款', 'G', 'G', MONEY), ('期末应付', '厂商期末', 'H', 'H', MONEY)])
    ws.merge_cells(f'A9:{last}9')
    c_ = ws.cell(9, 1, f'="期末应付（大写）："&IF(厂商期末<0,"（预付）","")&{upper("厂商期末")}&"　　正数＝我们欠厂商，负数＝我们预付'
                       f'（厂商账单上的应收余额）。"&IF(厂商缺价笔数>0,"有 "&厂商缺价笔数&" 笔订单（"&TEXT(厂商缺价数量,"0.##")&"）还没有配方价，'
                       f'金额先算 0。","")')
    c_.font, c_.alignment = F_TOTAL, A_WRAP
    ws.row_dimensions[9].height = 30
    heads(ws, 11, 'A', ['序号', '日期', '品名／项目', '数量', '单位', '配方价', '金额', '备注'], height=22)
    for c, w in zip('ABCDEFGH', [5, 11, 36, 9, 6, 11, 14, 34]):
        ws.column_dimensions[c].width = w

    dw_name = r.dw('name')
    end = CL0 + NP + NMX + NPAY + 15 - 1
    tlist = ','.join(T(n_) for n_ in range(1, 15))
    for x_ in range(1, end - CL0 + 2):
        x = CL0 + x_ - 1
        sg, kk, key, src = (f'${h}{x}' for h in hcs)
        nested = '0'
        for n_ in range(15, 0, -1):
            nested = f'IF({x_}<={T(n_)},{n_},{nested})'
        helper(ws, x, hcs[0], f'={nested}', INT)
        helper(ws, x, hcs[1], f'=IF({sg}=0,0,{x_}-CHOOSE({sg},0,{tlist}))', INT)
        helper(ws, x, hcs[2], (f'=IF({sg}={SEG["产品"]},SMALL(csd_first,{kk}),IF({sg}={SEG["杂项"]},SMALL(csd_zx,{kk}),'
                               f'IF({sg}={SEG["付款"]},SMALL(csd_pay,{kk}),0)))'), '0')
        helper(ws, x, hcs[3], f'=IF({sg}={SEG["付款"]},IF(MOD({key},10000)>=5000,2,1),0)', INT)
        pi = f'INT({key}/{GID})'
        pc = f'MOD({key},{GID})'
        zk = f'MOD({key},1000)'
        pj = f'(MOD({key},10000)-IF({src}=2,5000,0))'
        cells = {
            'A': [(SEG['产品'], str(kk)), (SEG['杂项'], str(kk)), (SEG['付款'], str(kk))],
            'B': [(SEG['杂项'], f'INT({key}/1000)'), (SEG['付款'], f'INT({key}/10000)'), (SEG['签章'], '"厂商签章："'),
                  (SEG['日期'], '"日期："')],
            'C': [(SEG['产品'], f'INDEX({r.cp("mname_u")},{pi})&""'), (SEG['产品合计'], '"产品合计"'),
                  (SEG['杂项'], f'INDEX({r.zx("item")},{zk})&""'), (SEG['杂项小计'], '"杂项小计"'),
                  (SEG['采购'], '"向厂商采购的原料（【原料采购】表）"'), (SEG['应付合计'], '"本期应付合计"'),
                  (SEG['上期结转'], f'"上期结转（"&TEXT({d0},"yyyy年m月d日")&" 以前应付；负数＝我们预付）"'),
                  (SEG['付款'], f'IF({src}=2,"客户直付（"&INDEX({dw_name},INDEX({r.zf("cus_i")},{pj}))&"）",'
                                f'IF(INDEX({r.zj("h")},{pj})<0,"厂商退款（","付款（")&INDEX({r.acc("name")},INDEX({r.zj("acct_i")},{pj}))&"）")'),
                  (SEG['付款合计'], '"本期付款合计"'), (SEG['期末应付'], '"期末应付（负数＝我们预付）"'),
                  (SEG['大写'], f'"期末应付（大写）："&IF(厂商期末<0,"（预付）","")&{upper("厂商期末")}')],
            'D': [(SEG['产品'], f'SUMIFS(csd_qty,csd_all,{key})'), (SEG['产品合计'], '厂商数量')],
            'E': [(SEG['产品'], f'INDEX({r.cp("unit")},{pi})&""')],
            'F': [(SEG['产品'], f'IF({pc}=0,"未填",{pc}/100)'), (SEG['签章'], '"本公司签章："'), (SEG['日期'], '"日期："')],
            'G': [(SEG['产品'], f'SUMIFS(csd_cost,csd_all,{key})'), (SEG['产品合计'], '厂商产品'),
                  (SEG['杂项'], f'INDEX({r.zx("amt_u")},{zk})'), (SEG['杂项小计'], '厂商杂项'), (SEG['采购'], '厂商采购'),
                  (SEG['应付合计'], '厂商应付'), (SEG['上期结转'], '厂商期初'),
                  (SEG['付款'], f'IF({src}=2,INDEX({r.zf("amt_u")},{pj}),INDEX({r.zj("h")},{pj}))'),
                  (SEG['付款合计'], '厂商付款'), (SEG['期末应付'], '厂商期末')],
            'H': [(SEG['产品'], f'"订单 "&COUNTIF(csd_all,{key})&" 笔"&IF(INDEX({r.cp("name")},{pi})&""<>INDEX({r.cp("mname_u")},{pi})&"",'
                                f'"（"&INDEX({r.cp("name")},{pi})&"）","")'),
                  (SEG['杂项'], f'INDEX({r.zx("note")},{zk})&""'),
                  (SEG['付款'], f'IF({src}=2,INDEX({r.zf("note")},{pj})&"",INDEX({r.zj("memo")},{pj})&"")')],
        }
        for colx, pairs in cells.items():
            f = '""'
            for s_, e in reversed(pairs):
                f = f'IF({sg}={s_},{e},{f})'
            c_ = ws.cell(x, CI(colx), '=' + f)
            c_.font = F_PLAIN
            if colx == 'D':
                c_.number_format = NUM
            elif colx == 'F':
                c_.number_format = MONEY
            elif colx == 'G':
                c_.number_format = MONEY
            elif colx == 'B':
                c_.number_format = DATE
    rng = f'A{CL0}:{last}{end}'
    line = ','.join(f'${hcs[0]}{CL0}={SEG[s]}' for s in ('产品', '杂项', '付款', '上期结转', '采购'))
    tot = ','.join(f'${hcs[0]}{CL0}={SEG[s]}' for s in ('产品合计', '杂项小计', '应付合计', '付款合计', '期末应付'))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'OR({line})'], border=BORDER))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'OR({tot})'], border=BORDER, fill=FILL_TOTAL, font=Font(bold=True)))
    for h in hcs + [lab, valc]:
        ws.column_dimensions[h].hidden = True
    ws.freeze_panes = 'A12'
    print_setup(ws, '11:11')
    t = ws.title
    PRINT[t] = f"'{t}'!$A$5:INDEX('{t}'!${last}$1:${last}${end},'{t}'!${valc}${ROWS['cj']['厂商打印止']})"
    ROWS['cj_cols'] = dict(val=valc, hcs=hcs, last=last, end=end, line0=CL0)
