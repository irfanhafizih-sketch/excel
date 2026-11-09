"""A101 report book: 客户对账单, 供应商对账单. Pick one customer / supplier and the dates (空＝首页的期间); the goods (销售出库 /
采购入库 rows, and for a supplier also the 运杂费 he is owed for other suppliers' goods) and the money of that period come in date
order with the running 未收 / 未付 balance, then 本期合计 and the signature lines. Only the rows used are printed."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, Alignment
from rbase101 import *
from calc101 import pct

LMAX = 300               # lines on one statement
LINE0 = 13               # first line row (row 11 header, row 12 上期结转)
F_BIG_TITLE = Font(name=FONT, size=16, bold=True)
A_CENTER = Alignment(horizontal='center', vertical='center')


def val(rng, i):
    """the entry cell as it is (number or text); "" when it is empty"""
    return f'IF(INDEX({rng},{i})&""="","",INDEX({rng},{i}))'


def spec(r, kind):
    """columns: (letter, header, width, number format, goods, freight, money, 本期合计 row, (signature row, date row))"""
    acct = f'INDEX({r.acc("name")},MAX(1,INDEX({r.zj("acct_i")},{{i}})))&""'
    note = lambda k: f'IF(INDEX({r.zj(k)},{{i}})&""="","",INDEX({r.zj(k)},{{i}})&"")'
    if kind == 'kh':
        x, z = r.xs, r.zj
        prod = f'IF(INDEX({x("prod")},{{i}})&""="","其他："&INDEX({x("note")},{{i}}),INDEX({x("prod")},{{i}})&"")'
        unit = (f'IF(TRIM(INDEX({x("unit")},{{i}})&"")="",IF(N(INDEX({x("prod_i")},{{i}}))>0,INDEX({r.sp("unit")},MAX(1,INDEX({x("prod_i")},{{i}})))&"",""),'
                f'INDEX({x("unit")},{{i}})&"")')
        return [
            ('A', '序号', 5, INT, 'K', None, 'K', '', None),
            ('B', '日期', 13, DATE_CN, 'D', None, 'D', '"本期合计"', ('"客户签章："', '"日期："')),
            ('C', '单号', 11, None, f'INDEX({x("no")},{{i}})&""', None, '""', '', None),
            ('D', '商品／摘要', 26, None, prod, None,
             f'IF(INDEX({z("recv")},{{i}})<0,"退款","收款")&IF({note("memo")}="","","："&{note("memo")})', '', None),
            ('E', '数量', 9, QTY, val(x('qty'), '{i}'), None, '""', '', None),
            ('F', '单位', 6, None, unit, None, '""', '', None),
            ('G', '单价', 10, NUM4, val(x('price'), '{i}'), None, '""', '', None),
            ('H', '销售金额', 13, MONEY, f'INDEX({x("amt_u")},{{i}})', None, '""', '客户本期交易', ('"本公司签章："', '"日期："')),
            ('I', '收款金额', 13, MONEY, '""', None, f'INDEX({z("recv")},{{i}})', '客户本期收付', None),
            ('J', '未收余额', 14, MONEY, 'BAL', None, 'BAL', '客户期末', None),
            ('K', '备注', 24, None, f'INDEX({x("note")},{{i}})&""', None, f'{acct}&IF({note("note")}="","","，"&{note("note")})', '', None),
        ]
    c, z = r.cg, r.zj
    prod = f'IF(INDEX({c("prod")},{{i}})&""="","其他："&INDEX({c("note")},{{i}}),INDEX({c("prod")},{{i}})&"")'
    unit = (f'IF(TRIM(INDEX({c("unit")},{{i}})&"")="",IF(N(INDEX({c("prod_i")},{{i}}))>0,INDEX({r.sp("unit")},MAX(1,INDEX({c("prod_i")},{{i}})))&"",""),'
            f'INDEX({c("unit")},{{i}})&"")')
    deduct = (f'IF(AND(INDEX({c("dw")},{{i}})&""="",INDEX({c("di")},{{i}})&""=""),"",{pct("INDEX(" + c("dw") + ",{i})")}'
              f'+{pct("INDEX(" + c("di") + ",{i})")})')
    freight = (f'"运杂费（"&INDEX({r.gy("name")},MAX(1,INDEX({c("sup_i")},{{i}})))&"："&INDEX({c("prod")},{{i}})&"）"')
    return [
        ('A', '序号', 5, INT, 'K', 'K', 'K', '', None),
        ('B', '日期', 13, DATE_CN, 'D', 'D', 'D', '"本期合计"', ('"供应商签章："', '"日期："')),
        ('C', '单号', 11, None, f'INDEX({c("no")},{{i}})&""', f'INDEX({c("no")},{{i}})&""', '""', '', None),
        ('D', '商品／摘要', 24, None, prod, freight,
         f'IF(INDEX({z("paid")},{{i}})<0,"退款","付款")&IF({note("memo")}="","","："&{note("memo")})', '', None),
        ('E', '称重数量', 9, QTY, val(c('wq'), '{i}'), '""', '""', '', None),
        ('F', '扣水扣杂', 7, PCT, deduct, '""', '""', '', None),
        ('G', '结算数量', 9, QTY, val(c('qty'), '{i}'), '""', '""', '', None),
        ('H', '单位', 6, None, unit, '""', '""', '', None),
        ('I', '单价', 9, NUM4, val(c('price'), '{i}'), '""', '""', '', None),
        ('J', '货款金额', 13, MONEY, f'INDEX({c("amt_u")},{{i}})', '""', '""', '供应商本期货款', ('"本公司签章："', '"日期："')),
        ('K', '运杂费', 11, MONEY, f'INDEX({c("own")},{{i}})-INDEX({c("amt_u")},{{i}})', f'INDEX({c("oth")},{{i}})', '""', '供应商本期运杂费', None),
        ('L', '付款金额', 13, MONEY, '""', '""', f'INDEX({z("paid")},{{i}})', '供应商本期收付', None),
        ('M', '未付余额', 14, MONEY, 'BAL', 'BAL', 'BAL', '供应商期末', None),
        ('N', '备注', 22, None, f'INDEX({c("note")},{{i}})&""', f'INDEX({c("note")},{{i}})&""',
         f'{acct}&IF({note("note")}="","","，"&{note("note")})', '', None),
    ]


def build_st(ws, r, kind):
    kh = kind == 'kh'
    who = '客户' if kh else '供应商'
    p = 'kd' if kh else 'gd2'
    sel, d0, d1 = f'选{who}序', f'{who}对账起', f'{who}对账止'
    cols = spec(r, kind)
    last = cols[-1][0]
    nlast = CI(last)
    hc = [CL(nlast + 2 + j) for j in range(4)]           # key, src, i, seg
    lab, valc = CL(nlast + 7), CL(nlast + 8)
    P = r.kh if kh else r.gy
    z = r.zj
    bal_col = [c for c in cols if c[4] == 'BAL'][0][0]
    plus = ['H'] if kh else ['J', 'K']
    minus = 'I' if kh else 'L'

    title(ws, f'{who}对账单（选{who}和起止日期，打印给{who}核对）', last)
    note(ws, f'黄格选{who}（下拉）和起止日期：{who}空着＝{"应收" if kh else "应付"}账款的第一个，日期空着＝【首页】的期间。'
             f'上期结转＝起始日以前{"欠我们" if kh else "欠他"}的；明细按日期排，{"销售" if kh else "采购（含运杂费）"}和{"收款" if kh else "付款"}'
             f'在同一张表，右边是记到这一行的{"未收" if kh else "未付"}余额（负数＝{"客户预付" if kh else "我们预付"}）。'
             f'{"收款" if kh else "付款"}是【资金台帐】{who}栏选了这个{who}的（一次{"收" if kh else "付"}好几笔记一行就行）。'
             + ('' if kh else '替别的供应商的货付给这家的运杂费（物流、司机）也列在这里。')
             + '直接打印：只打第 5 行以下用到的行（每页重复表头）。', last, height=52)
    plain(ws, 3, 'A', who).font = F_TOTAL
    ws.merge_cells('B3:C3')
    inp(ws, 3, 'B')
    plain(ws, 3, 'D', '起始日').font = F_TOTAL
    inp(ws, 3, 'E', None, DATE_CN)
    plain(ws, 3, 'F', '截止日').font = F_TOTAL
    ws.merge_cells('G3:H3')
    inp(ws, 3, 'G', None, DATE_CN)
    ws.merge_cells(f'I3:{last}3')
    plain(ws, 3, 'I', f'（{who}空着＝{"应收" if kh else "应付"}账款的第一个；日期空着＝首页的期间）').font = F_HELPER
    dv_list(ws, f'={p}_name', 'B3')

    if kh:
        x = r.xs
        trade = lambda crit: f'SUMIFS({x("amt_u")},{x("cus_i")},{sel},{x("ok")},1,{crit})'
        trade2 = None
        cash = lambda crit: f'SUMIFS({z("recv")},{z("cus_i")},{sel},{crit})'
        need = lambda crit: f'SUMIFS({x("amt_u")},{x("cus_i")},{sel},{x("ok")},1,{x("need_u")},1,{crit})'
        F, dd = r.xx, x('date_u')
    else:
        x = r.cg
        trade = lambda crit: f'(SUMIFS({x("own")},{x("sup_i")},{sel},{crit})+SUMIFS({x("oth")},{x("fpu")},{sel},{crit}))'
        trade2 = lambda crit: f'SUMIFS({x("amt_u")},{x("sup_i")},{sel},{x("ok")},1,{crit})'
        cash = lambda crit: f'SUMIFS({z("paid")},{z("sup_i")},{sel},{crit})'
        need = lambda crit: f'SUMIFS({x("amt_u")},{x("sup_i")},{sel},{x("need")},1,{crit})'
        F, dd = r.jx, x('date_u')
    invs = lambda crit: f'SUMIFS({F("total")},{F("party_i")},{sel},{F("use")},1,{crit})'
    before = lambda rng_: f'{rng_},"<"&{d0}'
    upto = lambda rng_: f'{rng_},"<="&{d1}'
    inper = lambda rng_: f'{rng_},">="&{d0},{rng_},"<="&{d1}'
    g = lambda body: f'=IF({sel}=0,0,{body})'
    items = [
        (sel, f'=IF({tr_("$B$3")}="",IFERROR(MATCH(1,{p}_k,0),0),IFERROR(MATCH({esc_(tr_("$B$3"))},{p}_name,0),0))', INT),
        (d0, '=IF(ISNUMBER($E$3),INT($E$3),起日)', DATE),
        (d1, '=IF(ISNUMBER($G$3),INT($G$3),止日)', DATE),
        (f'{who}名称', f'=IF({sel}=0,"",INDEX({p}_name,{sel}))', None),
        (f'{who}开票名称', f'=IF({sel}=0,"",TRIM(INDEX({P("nm_u")},{sel})&""))', None),
        (f'{who}期初', g(f'ROUND(INDEX({p}_open,{sel})+{trade(before(dd))}-{cash(before(z("date_u")))},2)'), MONEY),
        (f'{who}本期交易', g(f'ROUND({trade(inper(dd))},2)'), MONEY),
        (f'{who}本期收付', g(f'ROUND({cash(inper(z("date_u")))},2)'), MONEY),
        (f'{who}期末', f'=ROUND({who}期初+{who}本期交易-{who}本期收付,2)', MONEY),
        (f'{who}期初未开票', g(f'ROUND(INDEX({p}_inv0o,{sel})+{need(before(dd))}-{invs(before(F("date_u")))},2)'), MONEY),
        (f'{who}本期需开票', g(f'ROUND({need(inper(dd))},2)'), MONEY),
        (f'{who}本期已开票', g(f'ROUND({invs(inper(F("date_u")))},2)'), MONEY),
        (f'{who}期末未开票', f'=ROUND({who}期初未开票+{who}本期需开票-{who}本期已开票,2)', MONEY),
        (f'{who}单要票', (f'=IF({sel}=0,0,INDEX({P("need_u")},{sel}))' if kh else f'=IF({sel}=0,0,IF(INDEX({P("need_u")},{sel})="无票",0,1))'), INT),
        (f'{who}笔数', f'=COUNT(dz_{kind})', INT),
        (f'{who}列数', f'=MIN({who}笔数,{LMAX})', INT),
        (f'{who}打印止', f'={LINE0 - 1}+{who}列数+4', INT),
    ]
    if not kh:
        items.insert(7, (f'{who}本期货款', g(f'ROUND({trade2(inper(dd))},2)'), MONEY))
        items.insert(8, (f'{who}本期运杂费', f'=ROUND({who}本期交易-{who}本期货款,2)', MONEY))
    hidden_names(ws, items, lab, valc, row0=3)
    ROWS[f'st_{kind}'] = {name: 3 + i for i, (name, _, _) in enumerate(items)}
    ROWS[f'st_{kind}_cols'] = dict(val=valc, hc=hc, bal=bal_col, last=last)

    # row 4: status
    ws.merge_cells(f'A4:{last}4')
    c_ = plain(ws, 4, 'A', f'=IF({sel}=0,IF({tr_("$B$3")}="","（还没有{who}的往来：先在录入本记{"销售、收款" if kh else "采购、付款"}）",'
                           f'"✘ 选的{who}不在【{who}】表"),IF({d0}>{d1},"✘ 起始日比截止日晚",IF({who}笔数>{LMAX},"⚠ 这段期间有 "&{who}笔数&'
                           f'" 笔，只列前 {LMAX} 笔（本期合计、期末是对的）：把期间缩短，分几张打",IF({tr_("$B$3")}="",'
                           f'"（{who}空着：先显示{"应收" if kh else "应付"}账款的第一个{who}，在 B3 下拉选别的）",""))))')
    c_.border = Border()
    cf_bad(ws, 'A4', 'OR(LEFT($A$4,1)="✘",LEFT($A$4,1)="⚠")')
    # rows 5..10: the printed head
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
        boxes = [('上期结转（期初未收）', f'{who}期初', 'A', 'C', MONEY), ('本期销售', f'{who}本期交易', 'D', 'E', MONEY),
                 ('本期收款', f'{who}本期收付', 'F', 'G', MONEY), ('期末未收', f'{who}期末', 'H', 'I', MONEY),
                 ('期末未收（大写）', f'IF({who}期末<0,"（预收）","")&{upper(who + "期末")}', 'J', 'K', None)]
    else:
        boxes = [('上期结转（期初未付）', f'{who}期初', 'A', 'C', MONEY), ('本期货款', f'{who}本期货款', 'D', 'E', MONEY),
                 ('本期运杂费', f'{who}本期运杂费', 'F', 'G', MONEY), ('本期付款', f'{who}本期收付', 'H', 'I', MONEY),
                 ('期末未付', f'{who}期末', 'J', 'K', MONEY),
                 ('期末未付（大写）', f'IF({who}期末<0,"（预付）","")&{upper(who + "期末")}', 'L', 'N', None)]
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
    dz_ = '开票' if kh else '收票'
    ws.cell(9, 1, (f'="发票："&IF(AND({who}单要票=0,{who}本期需开票=0,{who}本期已开票=0,ABS({who}期末未开票)<0.005),'
                   f'"这个{who}不要发票",'
                   f'"本期要{dz_}的{"销售" if kh else "采购"} "&{money_text(who + "本期需开票")}&"，本期已{dz_} "&{money_text(who + "本期已开票")}'
                   f'&"；截至 "&TEXT({d1},"yyyy年m月d日")&IF({who}期末未开票>=0.005," 还没{dz_} "&{money_text(who + "期末未开票")},'
                   f'IF({who}期末未开票<=-0.005," 多{"开" if kh else "收"}了 "&{money_text("-" + who + "期末未开票")}," 票已{"开" if kh else "收"}齐")))')
            ).font = F_PLAIN
    ws.merge_cells(f'A10:{last}10')
    c_ = ws.cell(10, 1, '请核对：同一天先列货、再列钱；有不对的地方请告诉我们。')
    c_.font, c_.alignment = F_NOTE, A_WRAP
    # row 11 header, row 12 上期结转
    heads(ws, 11, 'A', [c[1] for c in cols], height=22)
    for c in cols:
        plain(ws, 12, c[0])
    plain(ws, 12, 'B', '上期结转')
    plain(ws, 12, 'D', f'="（"&TEXT({d0},"yyyy年m月d日")&" 以前{"未收" if kh else "未付"}）"')
    plain(ws, 12, bal_col, f'={who}期初', MONEY)
    for c in cols:
        ws.column_dimensions[c[0]].width = c[2]
    # the lines: seg 1 = a row of goods / freight / money, 2 = 本期合计, 3 = signatures, 4 = 日期
    end = LINE0 + LMAX + 3
    shown = f'{who}列数'
    for k in range(1, LMAX + 5):
        x_ = LINE0 + k - 1
        key, src, ii, sg = (f'${h}{x_}' for h in hc)
        helper(ws, x_, hc[3], f'=IF({k}<={shown},1,IF({k}={shown}+1,2,IF({k}={shown}+3,3,IF({k}={shown}+4,4,0))))', INT)
        helper(ws, x_, hc[0], f'=IF({sg}=1,SMALL(dz_{kind},{k}),0)', INT)
        if kh:
            helper(ws, x_, hc[1], f'=IF({key}=0,0,IF(MOD({key},100000)>=50000,3,1))', INT)
        else:
            helper(ws, x_, hc[1], f'=IF({key}=0,0,IF(MOD({key},100000)>=50000,3,IF(MOD({key},100000)>=20000,2,1)))', INT)
        helper(ws, x_, hc[2], f'=IF({key}=0,0,MOD({key},100000)-CHOOSE({src},0,20000,50000))', INT)
        for colx, hdr, _, fm, goods, frt, money, tot, sign in cols:
            def one(e_):
                if e_ == 'K':
                    return str(k)
                if e_ == 'D':
                    return f'INT({key}/100000)'
                if e_ == 'BAL':
                    pl = '+'.join(f'N({pc}{x_})' for pc in plus)
                    return f'ROUND(N({bal_col}{x_ - 1})+{pl}-N({minus}{x_}),2)'
                return e_.replace('{i}', ii) if e_ else '""'
            gf, mf = one(goods), one(money)
            ff = one(frt) if frt is not None else gf
            if gf == mf == ff:
                line = gf
            elif kh:
                line = f'IF({src}=1,{gf},{mf})'
            else:
                line = f'CHOOSE({src},{gf},{ff},{mf})'
            s3, s4 = sign or ('""', '""')
            f = f'=IF({sg}=1,{line},IF({sg}=2,{tot or chr(34) * 2},IF({sg}=3,{s3},IF({sg}=4,{s4},""))))'
            c_ = ws.cell(x_, CI(colx), f)
            c_.font = F_PLAIN
            if fm:
                c_.number_format = fm
    rng_ = f'A{LINE0}:{last}{end}'
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'${hc[3]}{LINE0}=1'], border=BORDER))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'${hc[3]}{LINE0}=2'], border=BORDER, fill=FILL_TOTAL,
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


def tr_(x):
    return f'TRIM({x}&"")'
