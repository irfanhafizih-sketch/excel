"""A084 report book: 客户对账单, 供应商对账单. Pick one customer / supplier and the dates (空＝首页的期间); the goods (her own
销售 / 采购 columns) and the money of that period come in date order with the running 未收 / 未付 balance, then 本期合计 and the
signature line. Only the rows used are printed (the print area ends at a row worked out by a formula)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, Alignment
from rbase84 import *

LMAX = 300               # lines on one statement
LINE0 = 13               # first line row (row 11 header, row 12 上期结转)
F_BIG_TITLE = Font(name=FONT, size=16, bold=True)
A_CENTER = Alignment(horizontal='center', vertical='center')


def val(rng, i):
    """the entry cell as it is (number or text); "" when it is empty"""
    return f'IF(INDEX({rng},{i})&""="","",INDEX({rng},{i}))'


def spec(r, kind):
    """columns: (letter, header, width, number format, goods row, money row, 本期合计 row, (signature row, date row))"""
    acct = f'INDEX({r.acc("name")},INDEX({r.zj("acct_i")},{{i}}))&""'
    note = lambda k: f'IF(INDEX({r.zj(k)},{{i}})&""="","",INDEX({r.zj(k)},{{i}})&"")'
    if kind == 'kh':
        x, z = r.xs, r.zj
        return [
            ('A', '序号', 5, INT, 'K', 'K', '', ''),
            ('B', '日期', 14, DATE_CN, 'D', 'D', '"本期合计"', ('"客户签章："', '"日期："')),
            ('C', '规格／摘要', 28, None, f'INDEX({x("spec")},{{i}})&""',
             f'IF(INDEX({z("recv")},{{i}})<0,"退款","收款")&IF({note("memo")}="","","："&{note("memo")})', '', ''),
            ('D', '数量', 8, NUM, val(x('qty'), '{i}'), '""', '', ''),
            ('E', '单价', 10, NUM, val(x('price'), '{i}'), '""', '', ''),
            ('F', '销售金额', 13, MONEY, f'INDEX({x("amt_u")},{{i}})', '""', '客户本期交易', ('"本公司签章："', '"日期："')),
            ('G', '收款金额', 13, MONEY, '""', f'INDEX({z("recv")},{{i}})', '客户本期收付', ''),
            ('H', '未收余额', 14, MONEY, 'BAL', 'BAL', '客户期末', ''),
            ('I', '要发票', 7, None, f'IF(INDEX({x("inv_u")},{{i}})=1,"是","否")', '""', '', ''),
            ('J', '备注', 22, None, f'INDEX({x("note")},{{i}})&""', f'{acct}&IF({note("note")}="","","，"&{note("note")})', '', ''),
        ]
    c, z = r.cg, r.zj
    return [
        ('A', '序号', 5, INT, 'K', 'K', '', ''),
        ('B', '日期', 14, DATE_CN, 'D', 'D', '"本期合计"', ('"供应商签章："', '"日期："')),
        ('C', '长度', 8, NUM, val(c('len'), '{i}'), f'IF(INDEX({z("paid")},{{i}})<0,"退款","付款")', '', ''),
        ('D', '宽度', 11, None, val(c('wid'), '{i}'), '""', '', ''),
        ('E', '厚度', 11, None, val(c('thk'), '{i}'), '""', '', ''),
        ('F', '平方数', 9, NUM, val(c('sqm'), '{i}'), '""', '供应商平方数', ''),
        ('G', '单价', 8, NUM, val(c('price'), '{i}'), '""', '', ''),
        ('H', '采购金额', 13, MONEY, f'INDEX({c("amt_u")},{{i}})', '""', '供应商本期交易', ('"本公司签章："', '"日期："')),
        ('I', '型号', 13, None, f'INDEX({c("model")},{{i}})&""', '""', '', ''),
        ('J', '付款金额', 13, MONEY, '""', f'INDEX({z("paid")},{{i}})', '供应商本期收付', ''),
        ('K', '未付余额', 14, MONEY, 'BAL', 'BAL', '供应商期末', ''),
        ('L', '要发票', 7, None, f'IF(INDEX({c("inv_u")},{{i}})=1,"是","否")', '""', '', ''),
        ('M', '摘要／备注', 30, None, f'INDEX({c("note")},{{i}})&""',
         f'{acct}&IF({note("memo")}="","","："&{note("memo")})&IF({note("note")}="","","，"&{note("note")})', '', ''),
    ]


def build_st(ws, r, kind):
    kh = kind == 'kh'
    who = '客户' if kh else '供应商'
    p = 'khd' if kh else 'gyd'
    sel, d0, d1 = f'选{who}序', f'{who}对账起', f'{who}对账止'
    cols = spec(r, kind)
    last = cols[-1][0]
    nlast = CI(last)
    hc = [CL(nlast + 2 + j) for j in range(4)]           # key, src, i, seg
    lab, valc = CL(nlast + 7), CL(nlast + 8)
    T = r.xs if kh else r.cg
    pi = 'cus_i' if kh else 'sup_i'
    cash, zi, zd = r.zj('recv' if kh else 'paid'), r.zj(pi), r.zj('date_u')
    F = r.xx if kh else r.jx
    P = r.kh if kh else r.gy
    bal_col = [c for c in cols if c[4] == 'BAL'][0][0]
    in_col = 'F' if kh else 'H'
    out_col = 'G' if kh else 'J'

    title(ws, f'{who}对账单（选{who}和起止日期，打印给{who}核对）', last)
    note(ws, f'黄格选{who}（下拉）和起止日期：{who}空着＝{"应收" if kh else "应付"}汇总的第一个，日期空着＝【首页】的期间。'
             f'上期结转＝起始日以前{"欠我们" if kh else "欠他"}的；明细按日期排，{"销售" if kh else "采购"}和{"收款" if kh else "付款"}'
             f'在同一张表，右边是记到这一行的{"未收" if kh else "未付"}余额（负数＝{"客户预付" if kh else "我们预付"}）。'
             f'{"收款" if kh else "付款"}是【资金台帐】{who}栏选了这个{who}的（一次{"收" if kh else "付"}好几笔记一行就行，不用一笔对一笔）。'
             '直接打印：只打第 5 行以下用到的行（每页重复表头）。', last, height=52)
    plain(ws, 3, 'A', who).font = F_TOTAL
    ws.merge_cells('B3:C3')
    inp(ws, 3, 'B')
    plain(ws, 3, 'D', '起始日').font = F_TOTAL
    inp(ws, 3, 'E', None, DATE_CN)
    plain(ws, 3, 'F', '截止日').font = F_TOTAL
    if kh:
        inp(ws, 3, 'G', None, DATE_CN)
        hint0 = 'H'
    else:
        ws.merge_cells('G3:H3')
        inp(ws, 3, 'G', None, DATE_CN)
        hint0 = 'I'
    ws.merge_cells(f'{hint0}3:{last}3')
    plain(ws, 3, hint0, f'（{who}空着＝{"应收" if kh else "应付"}汇总的第一个；日期空着＝首页的期间）').font = F_HELPER
    dv_list(ws, f'={p}_dd_list', 'B3')

    trade = f'{T("amt_u")},{T(pi)},{sel},{T("ok")},1'
    need = f'{trade},{T("inv_u")},1'
    invs = f'{F("total")},{F("party_i")},{sel},{F("use")},1'
    inper = lambda rng: f'{rng},">="&{d0},{rng},"<="&{d1}'
    g = lambda body: f'=IF({sel}=0,0,{body})'
    items = [
        (sel, f'=IF({tr("$B$3")}="",IFERROR(MATCH(1,{p}_k,0),0),IFERROR(MATCH({esc(tr("$B$3"))},{p}_name,0),0))', INT),
        (d0, '=IF(ISNUMBER($E$3),INT($E$3),起日)', DATE),
        (d1, '=IF(ISNUMBER($G$3),INT($G$3),止日)', DATE),
        (f'{who}名称', f'=IF({sel}=0,"",INDEX({p}_name,{sel}))', None),
        (f'{who}开票名称', f'=IF({sel}=0,"",TRIM(INDEX({P("nm_u")},{sel})&""))', None),
        (f'{who}期初', g(f'ROUND(N(INDEX({P("open")},{sel}))+SUMIFS({trade},{T("date_u")},"<"&{d0})-SUMIFS({cash},{zi},{sel},{zd},"<"&{d0}),2)'), MONEY),
        (f'{who}本期交易', g(f'SUMIFS({trade},{inper(T("date_u"))})'), MONEY),
        (f'{who}本期收付', g(f'SUMIFS({cash},{zi},{sel},{inper(zd)})'), MONEY),
        (f'{who}期末', f'=ROUND({who}期初+{who}本期交易-{who}本期收付,2)', MONEY),
        (f'{who}平方数', '=0' if kh else g(f'SUMIFS({r.cg("sqm")},{r.cg("sup_i")},{sel},{r.cg("ok")},1,{inper(r.cg("date_u"))})'), QTY),
        (f'{who}期初未开票', g(f'ROUND(N(INDEX({P("inv0")},{sel}))+SUMIFS({need},{T("date_u")},"<"&{d0})-SUMIFS({invs},{F("date_u")},"<"&{d0}),2)'), MONEY),
        (f'{who}本期需开票', g(f'SUMIFS({need},{inper(T("date_u"))})'), MONEY),
        (f'{who}本期已开票', g(f'SUMIFS({invs},{inper(F("date_u"))})'), MONEY),
        (f'{who}期末未开票', f'=ROUND({who}期初未开票+{who}本期需开票-{who}本期已开票,2)', MONEY),
        (f'{who}单要票', f'=IF({sel}=0,0,INDEX({p}_need_u,{sel}))', INT),
        (f'{who}笔数', f'=COUNT(dz_{kind})', INT),
        (f'{who}列数', f'=MIN({who}笔数,{LMAX})', INT),
        (f'{who}打印止', f'={LINE0 - 1}+{who}列数+4', INT),
    ]
    hidden_names(ws, items, lab, valc, row0=3)
    ROWS[f'st_{kind}'] = {name: 3 + i for i, (name, _, _) in enumerate(items)}
    ROWS[f'st_{kind}_cols'] = dict(val=valc, hc=hc, bal=bal_col, inc=in_col, out=out_col, last=last)

    # row 4: status
    ws.merge_cells(f'A4:{last}4')
    c_ = plain(ws, 4, 'A', f'=IF({sel}=0,IF({tr("$B$3")}="","（还没有{who}的往来：先在录入本记{"销售、收款" if kh else "采购、付款"}）",'
                           f'"✘ 选的{who}不在【{who}】表"),IF({d0}>{d1},"✘ 起始日比截止日晚",IF({who}笔数>{LMAX},"⚠ 这段期间有 "&{who}笔数&'
                           f'" 笔，只列前 {LMAX} 笔（本期合计、期末是对的）：把期间缩短，分几张打",IF({tr("$B$3")}="",'
                           f'"（{who}空着：先显示{"应收" if kh else "应付"}汇总的第一个{who}，在 B3 下拉选别的）",""))))')
    c_.border = Border()
    cf_bad(ws, 'A4', 'OR(LEFT($A$4,1)="✘",LEFT($A$4,1)="⚠")')
    # row 5..10: the printed head
    ws.merge_cells(f'A5:{last}5')
    c_ = ws.cell(5, 1, '=公司名&"　对账单"')
    c_.font, c_.alignment = F_BIG_TITLE, A_CENTER
    ws.row_dimensions[5].height = 30
    mid = 'F' if kh else 'G'
    ws.merge_cells(f'A6:{mid}6')
    ws.cell(6, 1, f'="{who}："&{who}名称&IF(AND({who}开票名称<>"",{who}开票名称<>{who}名称),"（"&{who}开票名称&"）","")').font = F_TOTAL
    m2 = CL(CI(mid) + 1)
    ws.merge_cells(f'{m2}6:{last}6')
    c_ = ws.cell(6, CI(m2), f'="对账期间："&TEXT({d0},"yyyy年m月d日")&" 至 "&TEXT({d1},"yyyy年m月d日")')
    c_.font, c_.alignment = F_TOTAL, Alignment(horizontal='right', vertical='center')
    if kh:
        boxes = [('上期结转（期初未收）', f'{who}期初', 'A', 'B', MONEY), ('本期销售', f'{who}本期交易', 'C', 'C', MONEY),
                 ('本期收款', f'{who}本期收付', 'D', 'E', MONEY), ('期末未收', f'{who}期末', 'F', 'G', MONEY),
                 ('期末未收（大写）', f'IF({who}期末<0,"（预收）","")&{upper(who + "期末")}', 'H', 'J', None)]
    else:
        boxes = [('上期结转（期初未付）', f'{who}期初', 'A', 'B', MONEY), ('本期平方数', f'{who}平方数', 'C', 'E', QTY),
                 ('本期采购', f'{who}本期交易', 'F', 'G', MONEY), ('本期付款', f'{who}本期收付', 'H', 'I', MONEY),
                 ('期末未付', f'{who}期末', 'J', 'K', MONEY),
                 ('期末未付（大写）', f'IF({who}期末<0,"（预付）","")&{upper(who + "期末")}', 'L', 'M', None)]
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
    ws.row_dimensions[7].height = 20
    ws.row_dimensions[8].height = 22
    ws.merge_cells(f'A9:{last}9')
    dz = '开票' if kh else '收票'
    ws.cell(9, 1, (f'="发票：'
                   + f'"&IF(AND({who}单要票=0,{who}本期需开票=0,{who}本期已开票=0,ABS({who}期末未开票)<0.005),"这个{who}不要发票",'
                   f'"本期要{dz}的{"销售" if kh else "采购"} "&{money_text(who + "本期需开票")}&"，本期已{dz} "&{money_text(who + "本期已开票")}'
                   f'&"；截至 "&TEXT({d1},"yyyy年m月d日")&IF({who}期末未开票>=0.005," 还没{dz} "&{money_text(who + "期末未开票")},'
                   f'IF({who}期末未开票<=-0.005," 多{"开" if kh else "收"}了 "&{money_text("-" + who + "期末未开票")}," 票已{"开" if kh else "收"}齐")))')
            ).font = F_PLAIN
    ws.merge_cells(f'A10:{last}10')
    contact = '&IF(联系人&电话="","","　联系人："&联系人&" "&电话)'
    bank = '&IF(收款账户="","","　收款账户："&收款账户)' if kh else ''
    c_ = ws.cell(10, 1, f'=对账说明{contact}{bank}')
    c_.font, c_.alignment = F_NOTE, A_WRAP
    ws.row_dimensions[10].height = 34
    # row 11 header, row 12 上期结转
    heads(ws, 11, 'A', [c[1] for c in cols], height=22)
    for c in cols:
        plain(ws, 12, c[0])
    plain(ws, 12, 'B', '上期结转')
    plain(ws, 12, 'C', f'="（"&TEXT({d0},"yyyy年m月d日")&" 以前{"未收" if kh else "未付"}）"')
    plain(ws, 12, bal_col, f'={who}期初', MONEY)
    for c in cols:
        ws.column_dimensions[c[0]].width = c[2]
    # the lines: seg 1 = a row of goods / money, 2 = 本期合计, 3 = signatures (对方、本公司), 4 = 日期
    end = LINE0 + LMAX + 3
    shown = f'{who}列数'
    for k in range(1, LMAX + 5):
        x = LINE0 + k - 1
        key, src, ii, sg = (f'${h}{x}' for h in hc)
        helper(ws, x, hc[3], f'=IF({k}<={shown},1,IF({k}={shown}+1,2,IF({k}={shown}+3,3,IF({k}={shown}+4,4,0))))', INT)
        helper(ws, x, hc[0], f'=IF({sg}=1,SMALL(dz_{kind},{k}),0)', INT)
        helper(ws, x, hc[1], f'=IF({key}=0,0,IF(MOD({key},100000)>=50000,2,1))', INT)
        helper(ws, x, hc[2], f'=IF({key}=0,0,MOD({key},100000)-IF({src}=2,50000,0))', INT)
        for colx, hdr, _, fm, goods, money, tot, sign in cols:
            def one(e):
                if e == 'K':
                    return str(k)
                if e == 'D':
                    return f'INT({key}/100000)'
                if e == 'BAL':
                    return f'ROUND(N({colx}{x - 1})+N({in_col}{x})-N({out_col}{x}),2)'
                return e.replace('{i}', ii) if e else '""'
            gf, mf = one(goods), one(money)
            line = gf if gf == mf else f'IF({src}=1,{gf},{mf})'
            s3, s4 = sign or ('""', '""')
            f = f'=IF({sg}=1,{line},IF({sg}=2,{tot or chr(34) * 2},IF({sg}=3,{s3},IF({sg}=4,{s4},""))))'
            c_ = ws.cell(x, CI(colx), f)
            c_.font = F_PLAIN
            if fm:
                c_.number_format = fm
            if hdr == '要发票':
                c_.alignment = A_CENTER
    rng = f'A{LINE0}:{last}{end}'
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'${hc[3]}{LINE0}=1'], border=BORDER))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'${hc[3]}{LINE0}=2'], border=BORDER, fill=FILL_TOTAL,
                                                   font=Font(bold=True)))
    for h in hc + [lab, valc]:
        ws.column_dimensions[h].hidden = True
    ws.freeze_panes = 'A12'
    ws.print_title_rows = '11:11'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    t = ws.title
    PRINT[t] = f"'{t}'!$A$5:INDEX('{t}'!${last}$1:${last}${end},'{t}'!${valc}${ROWS[f'st_{kind}'][f'{who}打印止']})"
    ROWS[f'st_{kind}_cols']['end'] = end
