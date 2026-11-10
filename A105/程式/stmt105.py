"""A105 report book: 委托方对账单, 供应商对账单. Pick one 委托方 / 供应商 and the dates (空＝首页年份 1 月 1 日到选的月底); the settlements
(costs) and the money of that period come in date order with the running 未收 / 未付 balance, then 本期合计 and the signature lines.
Only the rows used are printed (the print area ends at a row worked out by a formula)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, Alignment
from rbase105 import *
from calc105 import esc, tr

LMAX = 300               # lines on one statement
LINE0 = 13               # first line row (row 11 header, row 12 上期结转)
F_BIG_TITLE = Font(name=FONT, size=16, bold=True)
A_CENTER = Alignment(horizontal='center', vertical='center')


def val(rng, i):
    return f'IF(INDEX({rng},{i})&""="","",INDEX({rng},{i}))'


def spec(r, kind):
    """columns: (letter, header, width, number format, document row, money row, 本期合计 row, (signature row, date row))"""
    acct = f'INDEX({r.acc("name")},INDEX({r.zj("acct_i")},{{i}}))&""'
    note = lambda k: f'IF(INDEX({r.zj(k)},{{i}})&""="","",INDEX({r.zj(k)},{{i}})&"")'
    if kind == 'kh':
        x, z = r.js, r.zj
        return [
            ('A', '序号', 7, INT, 'K', 'K', '', ''),
            ('B', '日期', 16, DATE_CN, 'D', 'D', '"本期合计"', ('"委托方签章："', '"日期："')),
            ('C', '结算单号／摘要', 32, None, f'INDEX({x("no")},{{i}})&""',
             f'IF(INDEX({z("recv")},{{i}})<0,"退款","收款")&IF({note("memo")}="","","："&{note("memo")})', '', ''),
            ('D', '合同号', 14, None, f'INDEX({x("con")},{{i}})&""', note('con'), '', ''),
            ('E', '服务月份', 10, 'yyyy"年"m"月"', f'INDEX({x("rd")},{{i}})', '""', '', ''),
            ('F', '服务费（含税）', 14, MONEY, f'INDEX({x("amt_u")},{{i}})', '""', '委托方本期交易', ('"本公司签章："', '"日期："')),
            ('G', '收款金额', 14, MONEY, '""', f'INDEX({z("recv")},{{i}})', '委托方本期收付', ''),
            ('H', '未收余额', 14, MONEY, 'BAL', 'BAL', '委托方期末', ''),
            ('I', '确认状态', 8, None, f'IF(INDEX({x("status")},{{i}})&""="","待确认",INDEX({x("status")},{{i}})&"")', '""', '', ''),
            ('J', '备注', 28, None, f'INDEX({x("note")},{{i}})&""', f'{acct}&IF({note("note")}="","","，"&{note("note")})', '', ''),
        ]
    c, z = r.cb, r.zj
    return [
        ('A', '序号', 7, INT, 'K', 'K', '', ''),
        ('B', '日期', 16, DATE_CN, 'D', 'D', '"本期合计"', ('"供应商签章："', '"日期："')),
        ('C', '摘要', 32, None, f'INDEX({c("memo")},{{i}})&""',
         f'IF(INDEX({z("paid")},{{i}})<0,"退款","付款")&IF({note("memo")}="","","："&{note("memo")})', '', ''),
        ('D', '成本类别', 12, None, f'INDEX({c("cat")},{{i}})&""', '""', '', ''),
        ('E', '合同号／活动', 16, None, f'INDEX({c("con")},{{i}})&IF(INDEX({c("act")},{{i}})&""="",""," "&INDEX({c("act")},{{i}}))', '""', '', ''),
        ('F', '金额（含税）', 14, MONEY, f'INDEX({c("amt_u")},{{i}})', '""', '供应商本期交易', ('"本公司签章："', '"日期："')),
        ('G', '付款金额', 14, MONEY, '""', f'INDEX({z("paid")},{{i}})', '供应商本期收付', ''),
        ('H', '未付余额', 14, MONEY, 'BAL', 'BAL', '供应商期末', ''),
        ('I', '要发票', 7, None, f'IF(INDEX({c("need_u")},{{i}})=1,"是","否")', '""', '', ''),
        ('J', '备注', 28, None, f'INDEX({c("note")},{{i}})&""', f'{acct}&IF({note("note")}="","","，"&{note("note")})', '', ''),
    ]


def build_st(ws, r, kind):
    kh = kind == 'kh'
    who = '委托方' if kh else '供应商'
    p = 'khd' if kh else 'gyd'
    sel, d0, d1 = f'选{who}序', f'{who}对账起', f'{who}对账止'
    cols = spec(r, kind)
    last = cols[-1][0]
    nlast = CI(last)
    hc = [CL(nlast + 2 + j) for j in range(4)]           # key, src, i, seg
    lab, valc = CL(nlast + 7), CL(nlast + 8)
    P = r.kh if kh else r.gy
    pi = 'cus_i' if kh else 'sup_i'
    cash, zi, zd = r.zj('recv' if kh else 'paid'), r.zj(pi), r.zj('date_u')
    if kh:
        doc, ddate, dparty = r.js('amt_u'), r.js('rd'), r.js('cus_i')
    else:
        doc, ddate, dparty = r.cb('amt_u'), r.cb('date_u'), r.cb('sup_i')
    F = r.xx if kh else r.jx
    bal_col = [c for c in cols if c[4] == 'BAL'][0][0]
    in_col, out_col = 'F', 'G'

    title(ws, f'{who}对账单（选{who}和起止日期，打印给{who}核对）', last)
    note(ws, f'黄格选{who}（下拉）和起止日期：{who}空着＝{"应收" if kh else "应付"}账款的第一个，日期空着＝【首页】年份的 1 月 1 日到选的月底。'
             f'上期结转＝起始日以前{"欠我们" if kh else "欠他"}的；明细按日期排，{"服务费结算" if kh else "成本登记"}和{"收款" if kh else "付款"}'
             f'在同一张表，右边是记到这一行的{"未收" if kh else "未付"}余额（负数＝{"预收" if kh else "预付"}）。'
             f'{"服务费按服务月份的月底那天列，" if kh else ""}{"收款" if kh else "付款"}是【资金台帐】{who}栏选了这个{who}的。'
             '直接打印：只打第 5 行以下用到的行（每页重复表头）。', last, height=52)
    plain(ws, 3, 'A', who).font = F_TOTAL
    ws.merge_cells('B3:C3')
    inp(ws, 3, 'B')
    plain(ws, 3, 'D', '起始日').font = F_TOTAL
    inp(ws, 3, 'E', None, DATE_CN)
    plain(ws, 3, 'F', '截止日').font = F_TOTAL
    inp(ws, 3, 'G', None, DATE_CN)
    ws.merge_cells(f'H3:{last}3')
    plain(ws, 3, 'H', f'（空着＝{"应收" if kh else "应付"}账款第一个；日期空着＝本年初到选的月底）').font = F_HELPER
    dv_list(ws, f'={p}_dd', 'B3')

    trade = f'{doc},{dparty},{sel}'
    invs = f'{F("total")},{F("party_i")},{sel},{F("use")},1'
    inper = lambda rng_: f'{rng_},">="&{d0},{rng_},"<="&{d1}'
    g = lambda body: f'=IF({sel}=0,0,{body})'
    if kh:
        need = f'{trade},{r.js("need_u")},1'
        need_before = f'SUMIFS({need},{ddate},"<"&{d0})'
        need_in = f'SUMIFS({need},{inper(ddate)})'
    else:
        need = f'{trade},{r.cb("need_u")},1'
        dn = f'{r.zj("dneed")},{r.zj("sup_i")},{sel}'
        need_before = f'(SUMIFS({need},{ddate},"<"&{d0})+SUMIFS({dn},{zd},"<"&{d0}))'
        need_in = f'(SUMIFS({need},{inper(ddate)})+SUMIFS({dn},{inper(zd)}))'
    items = [
        (sel, f'=IF({tr("$B$3")}="",IFERROR(MATCH(1,{p}_k,0),IFERROR(MATCH(1,{p}_kx,0),0)),IFERROR(MATCH({esc(tr("$B$3"))},{p}_name,0),0))',
         INT),
        (d0, '=IF(ISNUMBER($E$3),INT($E$3),MAX(年初,开账日期))', DATE),
        (d1, '=IF(ISNUMBER($G$3),INT($G$3),月末)', DATE),
        (f'{who}名称', f'=IF({sel}=0,"",INDEX({p}_name,{sel}))', None),
        (f'{who}开票名称', f'=IF({sel}=0,"",TRIM(INDEX({P("nm_u")},{sel})&""))', None),
        (f'{who}期初', g(f'ROUND(N(INDEX({P("open")},{sel}))+SUMIFS({trade},{ddate},"<"&{d0})-SUMIFS({cash},{zi},{sel},{zd},"<"&{d0}),2)'), MONEY),
        (f'{who}本期交易', g(f'SUMIFS({trade},{inper(ddate)})'), MONEY),
        (f'{who}本期收付', g(f'SUMIFS({cash},{zi},{sel},{inper(zd)})'), MONEY),
        (f'{who}期末', f'=ROUND({who}期初+{who}本期交易-{who}本期收付,2)', MONEY),
        (f'{who}期初未开票', g(f'ROUND(N(INDEX({P("inv0")},{sel}))+{need_before}-SUMIFS({invs},{F("date_u")},"<"&{d0}),2)'), MONEY),
        (f'{who}本期需开票', g(need_in), MONEY),
        (f'{who}本期已开票', g(f'SUMIFS({invs},{inper(F("date_u"))})'), MONEY),
        (f'{who}期末未开票', f'=ROUND({who}期初未开票+{who}本期需开票-{who}本期已开票,2)', MONEY),
        (f'{who}单要票', f'=IF({sel}=0,0,INDEX({p}_need,{sel}))', INT),
        (f'{who}笔数', f'=COUNT(dz_{kind})', INT),
        (f'{who}列数', f'=MIN({who}笔数,{LMAX})', INT),
        (f'{who}打印止', f'={LINE0 - 1}+{who}列数+4', INT),
    ]
    hidden_names(ws, items, lab, valc, row0=3)
    ROWS[f'st_{kind}'] = {name: 3 + i for i, (name, _, _) in enumerate(items)}
    ROWS[f'st_{kind}_cols'] = dict(val=valc, hc=hc, bal=bal_col, inc=in_col, out=out_col, last=last)

    ws.merge_cells(f'A4:{last}4')
    c_ = plain(ws, 4, 'A', f'=IF({sel}=0,IF({tr("$B$3")}="","（还没有{who}的往来：先在录入本记{"服务费结算、收款" if kh else "成本登记、付款"}）",'
                           f'"✘ 选的{who}不在【{who}】表"),IF({d0}>{d1},"✘ 起始日比截止日晚",IF({who}笔数>{LMAX},"⚠ 这段期间有 "&{who}笔数&'
                           f'" 笔，只列前 {LMAX} 笔（本期合计、期末是对的）：把期间缩短，分几张打",IF({tr("$B$3")}="",'
                           f'"（{who}空着：先显示{"应收" if kh else "应付"}账款的第一个{who}，在 B3 下拉选别的）",""))))')
    c_.border = Border()
    cf_bad(ws, 'A4', 'OR(LEFT($A$4,1)="✘",LEFT($A$4,1)="⚠")')
    ws.merge_cells(f'A5:{last}5')
    c_ = ws.cell(5, 1, '=公司名&"　对账单"')
    c_.font, c_.alignment = F_BIG_TITLE, A_CENTER
    ws.row_dimensions[5].height = 30
    ws.merge_cells('A6:F6')
    ws.cell(6, 1, f'="{who}："&{who}名称&IF(AND({who}开票名称<>"",{who}开票名称<>{who}名称),"（"&{who}开票名称&"）","")').font = F_TOTAL
    ws.merge_cells(f'G6:{last}6')
    c_ = ws.cell(6, 7, f'="对账期间："&TEXT({d0},"yyyy年m月d日")&" 至 "&TEXT({d1},"yyyy年m月d日")')
    c_.font, c_.alignment = F_TOTAL, Alignment(horizontal='right', vertical='center')
    boxes = [(f'上期结转（期初未{"收" if kh else "付"}）', f'{who}期初', 'A', 'B', MONEY),
             (f'本期{"服务费" if kh else "成本"}', f'{who}本期交易', 'C', 'D', MONEY),
             (f'本期{"收款" if kh else "付款"}', f'{who}本期收付', 'E', 'F', MONEY),
             (f'期末未{"收" if kh else "付"}', f'{who}期末', 'G', 'H', MONEY),
             (f'期末未{"收" if kh else "付"}（大写）', f'IF({who}期末<0,"（预{"收" if kh else "付"}）","")&{upper(who + "期末")}', 'I', 'J', None)]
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
    ws.row_dimensions[7].height = 32
    ws.row_dimensions[8].height = 22
    ws.merge_cells(f'A9:{last}9')
    dz = '开票' if kh else '收票'
    ws.cell(9, 1, (f'=IF({sel}=0,"","发票："'                 # nothing to say before a party is picked
                   f'&IF(AND({who}单要票=0,{who}本期需开票=0,{who}本期已开票=0,ABS({who}期末未开票)<0.005),"这个{who}不要发票",'
                   f'"本期要{dz}的 "&{money_text(who + "本期需开票")}&"，本期已{dz} "&{money_text(who + "本期已开票")}'
                   f'&"；截至 "&TEXT({d1},"yyyy年m月d日")&IF({who}期末未开票>=0.005," 还没{dz} "&{money_text(who + "期末未开票")},'
                   f'IF({who}期末未开票<=-0.005," 多{"开" if kh else "收"}了 "&{money_text("-" + who + "期末未开票")}," 票已{"开" if kh else "收"}齐"))))')
            ).font = F_PLAIN
    ws.merge_cells(f'A10:{last}10')
    contact = '&IF(对账联系人="","","　联系人："&对账联系人)'
    bank = '&IF(收款账户="","","　收款账户："&收款账户)' if kh else ''
    c_ = ws.cell(10, 1, f'=对账说明{contact}{bank}')
    c_.font, c_.alignment = F_NOTE, A_WRAP
    ws.row_dimensions[10].height = 34
    heads(ws, 11, 'A', [c[1] for c in cols], height=22)
    for c in cols:
        plain(ws, 12, c[0])
    plain(ws, 12, 'B', '上期结转')
    plain(ws, 12, 'C', f'="（"&TEXT({d0},"yyyy年m月d日")&" 以前未{"收" if kh else "付"}）"')
    plain(ws, 12, bal_col, f'={who}期初', MONEY)
    for c in cols:
        ws.column_dimensions[c[0]].width = c[2]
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
            if hdr in ('要发票', '确认状态'):
                c_.alignment = A_CENTER
    rng_ = f'A{LINE0}:{last}{end}'
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'${hc[3]}{LINE0}=1'], border=BORDER))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'${hc[3]}{LINE0}=2'], border=BORDER, fill=FILL_TOTAL,
                                                    font=Font(bold=True)))
    for h in hc + [lab, valc]:
        ws.column_dimensions[h].hidden = True
    ws.freeze_panes = 'A12'
    ws.print_title_rows = '11:11'
    landscape(ws)
    ws.print_options.horizontalCentered = True
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    t = ws.title
    PRINT[t] = f"'{t}'!$A$5:INDEX('{t}'!${last}$1:${last}${end},'{t}'!${valc}${ROWS[f'st_{kind}'][f'{who}打印止']})"
    ROWS[f'st_{kind}_cols']['end'] = end
