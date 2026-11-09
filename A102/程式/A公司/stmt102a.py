"""A102 A公司 report book: 加工结算单. Pick one customer and the dates (空＝首页选的月份); the 生产日报 rows, 收入调整 and receipts
of that period come in date order with the running 未收 balance, then 本期合计, the 加工费 summed up by 计价对象 and 单价 (up to
three prices per 计价对象 in one period, plus the typed-over difference), and the signature lines. Only the rows used are printed."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, Alignment
from rbase102a import *

LMAX = 400               # dated lines on one statement
LINE0 = 13               # first line row (row 11 header, row 12 上期结转)
NCAND = SLOTS * 3 + 1    # summary candidates: 12 计价对象 × 3 prices + 手改差额
F_BIG_TITLE = Font(name=FONT, size=16, bold=True)
A_CENTER = Alignment(horizontal='center', vertical='center')
COLS = [('A', '序号', 5, INT), ('B', '日期', 13, DATE_CN), ('C', '内容', 36, None), ('D', '原石进场\n（吨）', 11, TON),
        ('E', '投料\n（吨）', 11, TON), ('F', '产量\n（吨）', 11, TON), ('G', '加工费', 13, MONEY), ('H', '调整', 12, MONEY),
        ('I', '收款', 13, MONEY), ('J', '未收余额', 14, MONEY), ('K', '备注', 20, None)]
HC = ['M', 'N', 'O', 'P', 'Q']          # key, src, i, seg, candidate row
TXT = 'R'                               # the products of a 生产日报 line as text
LAB, VAL = 'S', 'T'
CC = dict(name='V', lo='W', hi='X', nmid='Y', mid='Z', ns='AA', price='AB', tons='AC', amt='AD', act='AE', k='AF')


def build_js(ws, r):
    last = 'K'
    sc, tz, zj, xx = r.sc, r.tz, r.zj, r.xx
    sel, d0, d1 = '结算客户序', '结算起', '结算止'
    title(ws, '加工结算单（选客户和起止日期，打印给客户签字确认）', last)
    note(ws, '黄格选客户（下拉）和起止日期：客户空着＝【加工收入对账】的第一个客户，日期空着＝【首页】选的月份。上期结转＝起始日以前客户欠的；'
             '明细按日期排：每天的生产（投料、各产品产量、加工费）、收入调整、收款都在一张表，右边是记到这一行的未收余额（负数＝客户先付的）。'
             '下面是这段期间的加工费按计价对象和单价汇总（跟加工单价表一样一个价一行），最后是签章。直接打印：只打第 5 行以下用到的行。', last, height=52)
    plain(ws, 3, 'A', '客户').font = F_TOTAL
    ws.merge_cells('B3:C3')
    inp(ws, 3, 'B')
    plain(ws, 3, 'D', '起始日').font = F_TOTAL
    inp(ws, 3, 'E', None, DATE_CN)
    plain(ws, 3, 'F', '截止日').font = F_TOTAL
    ws.merge_cells('G3:H3')
    inp(ws, 3, 'G', None, DATE_CN)
    ws.merge_cells(f'I3:{last}3')
    plain(ws, 3, 'I', '（客户空着＝加工收入对账的第一个；日期空着＝首页选的月份）').font = F_HELPER
    dv_list(ws, '=kd_list', 'B3')

    kh_nm = r.kh('nm_u')
    crit = f'{sc("cus_i")},{sel},{sc("ok")},1,{per(sc("date_u"), d0, d1)}'
    g = lambda body: f'=IF({sel}=0,0,{body})'
    lt = lambda rg: f'{rg},"<"&{d0}'
    inper = lambda rg: per(rg, d0, d1)
    cand_rng = lambda k: f'${CC[k]}${LINE0}:${CC[k]}${LINE0 + NCAND - 1}'
    items = [
        (sel, f'=IF({tr("$B$3")}="",IFERROR(MATCH(1,kd_k,0),IF(INDEX(kd_name,1)<>"",1,0)),IFERROR(MATCH({esc(tr("$B$3"))},kd_name,0),0))', INT),
        (d0, '=IF(ISNUMBER($E$3),INT($E$3),月初)', DATE),
        (d1, '=IF(ISNUMBER($G$3),INT($G$3),月末)', DATE),
        ('结算客户名', f'=IF({sel}=0,"",INDEX(kd_name,{sel}))', None),
        ('结算开票名', f'=IF({sel}=0,"",{tr(f"INDEX({kh_nm},{sel})")})', None),
        ('结算期初', g(f'ROUND(N(INDEX({r.kh("open")},{sel}))+SUMIFS({sc("fee_u")},{sc("cus_i")},{sel},{lt(sc("date_u"))})'
                       f'+SUMIFS({tz("amt_u")},{tz("cus_i")},{sel},{lt(tz("date_u"))})-SUMIFS({zj("recv")},{zj("cus_i")},{sel},{lt(zj("date_u"))}),2)'),
         MONEY),
        ('结算加工费', g(f'SUMIFS({sc("fee_u")},{sc("cus_i")},{sel},{inper(sc("date_u"))})'), MONEY),
        ('结算调整', g(f'SUMIFS({tz("amt_u")},{tz("cus_i")},{sel},{inper(tz("date_u"))})'), MONEY),
        ('结算收款', g(f'SUMIFS({zj("recv")},{zj("cus_i")},{sel},{inper(zj("date_u"))})'), MONEY),
        ('结算期末', '=ROUND(结算期初+结算加工费+结算调整-结算收款,2)', MONEY),
        ('结算进场', g(f'SUMIFS({sc("recv")},{crit})'), TON),
        ('结算投料', g(f'SUMIFS({sc("feed")},{crit})'), TON),
        ('结算产量', g(f'SUMIFS({sc("qsum")},{crit})'), TON),
        ('结算要票', f'=IF({sel}=0,0,N(INDEX({r.kh("need_u")},{sel})))', INT),
        ('结算期初未开票', g(f'ROUND(N(INDEX({r.kh("inv0")},{sel}))+IF(结算要票=1,SUMIFS({sc("fee_u")},{sc("cus_i")},{sel},{lt(sc("date_u"))})'
                             f'+SUMIFS({tz("amt_u")},{tz("cus_i")},{sel},{tz("bad")},0,{lt(tz("date_u"))}),0)'
                             f'-SUMIFS({xx("total")},{xx("party_i")},{sel},{xx("use")},1,{lt(xx("date_u"))}),2)'), MONEY),
        ('结算本期应开票', g(f'IF(结算要票=1,ROUND(结算加工费+SUMIFS({tz("amt_u")},{tz("cus_i")},{sel},{tz("bad")},0,{inper(tz("date_u"))}),2),0)'),
         MONEY),
        ('结算本期已开票', g(f'SUMIFS({xx("total")},{xx("party_i")},{sel},{xx("use")},1,{inper(xx("date_u"))})'), MONEY),
        ('结算期末未开票', '=ROUND(结算期初未开票+结算本期应开票-结算本期已开票,2)', MONEY),
        ('结算没单价', g(f'COUNTIFS({sc("np")},">0",{crit})'), INT),
        ('结算笔数', '=COUNT(jd_key)', INT),
        ('结算列数', f'=MIN(结算笔数,{LMAX})', INT),
        ('结算汇总数', f'=MAX({cand_rng("k")})', INT),
        ('结算汇总合计', f'=SUMIFS({cand_rng("amt")},{cand_rng("act")},1)', MONEY),
        ('结算打印止', f'={LINE0 - 1}+结算列数+结算汇总数+7', INT),
    ]
    hidden_names(ws, items, LAB, VAL, row0=3)
    ROWS['js'] = {name: 3 + i for i, (name, _, _) in enumerate(items)}

    # summary candidates (hidden V..AF, rows LINE0..): slot s, price level lv (1 lowest, 2 middle, 3 highest), and 手改差额
    for k, key in CC.items():
        helper(ws, LINE0 - 1, key, k)
    for c in range(1, NCAND + 1):
        x = LINE0 + c - 1
        h = lambda k: f'${CC[k]}{x}'
        if c == NCAND:
            helper(ws, x, CC['name'], '手改加工费的差额（生产日报手改过加工费的）', None)
            helper(ws, x, CC['price'], '=""', None)
            helper(ws, x, CC['amt'], g(f'SUMIFS({sc("diff")},{crit})'), MONEY)
            helper(ws, x, CC['act'], f'=IF(ABS({h("amt")})>0.005,1,0)', INT)
        else:
            s, lv = (c - 1) // 3 + 1, (c - 1) % 3 + 1
            p_ = sc(f'p{s}')
            q_ = sc(slot_qty(s))
            nmx = (OBJ_FIXED[0] + '（按投料吨数）' if s == 1 else OBJ_FIXED[1] + '（按产量合计）' if s == 2 else None)
            helper(ws, x, CC['name'], nmx if nmx else f'=INDEX({r.pr("show")},{s - 2})&""', None)
            helper(ws, x, CC['ns'], g(f'COUNTIFS({crit},{p_},">=0")+COUNTIFS({crit},{p_},"<0")'), INT)
            helper(ws, x, CC['lo'], f'=IF({h("ns")}=0,0,_xlfn.MINIFS({p_},{crit}))', PRICE)
            helper(ws, x, CC['hi'], f'=IF({h("ns")}=0,0,_xlfn.MAXIFS({p_},{crit}))', PRICE)
            helper(ws, x, CC['nmid'], f'=IF({h("ns")}=0,0,COUNTIFS({crit},{p_},">"&{h("lo")},{p_},"<"&{h("hi")}))', INT)
            helper(ws, x, CC['mid'], f'=IF({h("nmid")}=0,0,_xlfn.MINIFS({p_},{crit},{p_},">"&{h("lo")},{p_},"<"&{h("hi")}))', PRICE)
            ex = {1: f'{h("ns")}>0', 2: f'{h("nmid")}>0', 3: f'AND({h("ns")}>0,{h("hi")}>{h("lo")})'}[lv]
            pr = {1: h('lo'), 2: h('mid'), 3: h('hi')}[lv]
            helper(ws, x, CC['act'], f'=IF({ex},1,0)', INT)
            helper(ws, x, CC['price'], f'=IF({h("act")}=0,"",{pr})', PRICE)
            helper(ws, x, CC['tons'], f'=IF({h("act")}=0,0,SUMIFS({q_},{crit},{p_},{h("price")}))', TON)
            helper(ws, x, CC['amt'], f'=IF({h("act")}=0,0,{h("tons")}*{h("price")})', MONEY)
        helper(ws, x, CC['k'], f'={"0" if c == 1 else CC["k"] + str(x - 1)}+{h("act")}', INT)

    # row 4: status
    ws.merge_cells(f'A4:{last}4')
    c_ = plain(ws, 4, 'A', (f'=IF({sel}=0,IF({tr("$B$3")}="","（还没有客户：先在录入本【客户】表填客户）","✘ 选的客户不在【客户】表"),'
                            f'IF({d0}>{d1},"✘ 起始日比截止日晚",IF(结算笔数>{LMAX},"⚠ 这段期间有 "&结算笔数&" 笔，只列前 {LMAX} 笔（合计、期末是对的）：'
                            f'把期间缩短，分几张打",IF(ABS(结算汇总合计-结算加工费)>0.01,"⚠ 这段期间有的计价对象单价超过 3 种，下面的汇总列不全'
                            f'（以本期加工费为准）",IF(结算没单价>0,"注意：这段期间有 "&结算没单价&" 天有吨数没有单价（没算钱），到录入本【加工单价】补上",'
                            f'IF({tr("$B$3")}="","（客户空着：先显示加工收入对账的第一个客户，在 B3 下拉选别的）",""))))))'))
    c_.border = Border()
    cf_bad(ws, 'A4', 'OR(LEFT($A$4,1)="✘",LEFT($A$4,1)="⚠")')
    cf_remind(ws, 'A4', 'LEFT($A$4,2)="注意"')
    # rows 5..10: the printed head
    ws.merge_cells(f'A5:{last}5')
    c_ = ws.cell(5, 1, '=公司名&"　加工结算单"')
    c_.font, c_.alignment = F_BIG_TITLE, A_CENTER
    ws.row_dimensions[5].height = 30
    ws.merge_cells('A6:F6')
    ws.cell(6, 1, '="客户："&结算客户名&IF(AND(结算开票名<>"",结算开票名<>结算客户名),"（"&结算开票名&"）","")').font = F_TOTAL
    ws.merge_cells(f'G6:{last}6')
    c_ = ws.cell(6, 7, f'="结算期间："&TEXT({d0},"yyyy年m月d日")&" 至 "&TEXT({d1},"yyyy年m月d日")')
    c_.font, c_.alignment = F_TOTAL, Alignment(horizontal='right', vertical='center')
    boxes = [('上期结转（期初未收）', '结算期初', 'A', 'B', MONEY), ('本期加工费', '结算加工费', 'C', 'C', MONEY),
             ('本期调整', '结算调整', 'D', 'E', MONEY), ('本期收款', '结算收款', 'F', 'G', MONEY), ('期末未收', '结算期末', 'H', 'I', MONEY),
             ('期末未收（大写）', f'IF(结算期末<0,"（预收）","")&{upper("结算期末")}', 'J', 'K', None)]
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
    ws.cell(9, 1, ('="发票："&IF(AND(结算要票=0,结算本期应开票=0,结算本期已开票=0,ABS(结算期末未开票)<0.005),"这个客户不要发票",'
                   f'"本期要开票的加工费 "&{money_text("结算本期应开票")}&"，本期已开票 "&{money_text("结算本期已开票")}'
                   f'&"；截至 "&TEXT({d1},"yyyy年m月d日")&IF(结算期末未开票>=0.005," 还没开票 "&{money_text("结算期末未开票")},'
                   f'IF(结算期末未开票<=-0.005," 多开了 "&{money_text("-结算期末未开票")}," 票已开齐")))')).font = F_PLAIN
    ws.merge_cells(f'A10:{last}10')
    c_ = ws.cell(10, 1, '=结算说明&IF(联系人&电话="","","　联系人："&联系人&" "&电话)&IF(收款账户="","","　收款账户："&收款账户)')
    c_.font, c_.alignment = F_NOTE, A_WRAP
    ws.row_dimensions[10].height = 34
    heads(ws, 11, 'A', [c[1] for c in COLS], height=30)
    for c in COLS:
        plain(ws, 12, c[0])
        ws.column_dimensions[c[0]].width = c[2]
    plain(ws, 12, 'B', '上期结转')
    plain(ws, 12, 'C', f'="（"&TEXT({d0},"yyyy年m月d日")&" 以前未收）"')
    plain(ws, 12, 'J', '=结算期初', MONEY)

    # the lines: seg 1 = a dated row, 2 = 本期合计, 5 = summary header, 6 = summary item, 7 = summary total, 3 = signatures, 4 = dates
    n, m = '结算列数', '结算汇总数'
    end = LINE0 + LMAX + NCAND + 7
    qtext = '&'.join(f'IF(N(INDEX({sc(q)},{{i}}))<>0,"、"&INDEX({r.pr("show")},{k + 1})&" "&ROUND(INDEX({sc(q)},{{i}}),2),"")'
                     for k, q in enumerate(QK))
    for k in range(1, LMAX + NCAND + 8):
        x = LINE0 + k - 1
        key, src, ii, sg, cd = (f'${h}{x}' for h in HC)
        helper(ws, x, HC[3], (f'=IF({k}<={n},1,IF({k}={n}+1,2,IF({k}={n}+3,5,IF(AND({k}>{n}+3,{k}<={n}+3+{m}),6,IF({k}={n}+4+{m},7,'
                              f'IF({k}={n}+6+{m},3,IF({k}={n}+7+{m},4,0)))))))'), INT)
        helper(ws, x, HC[0], f'=IF({sg}=1,SMALL(jd_key,{k}),0)', '0')
        helper(ws, x, HC[1], f'=IF({key}=0,0,IF(MOD({key},100000)>=20000,3,IF(MOD({key},100000)>=10000,2,1)))', INT)
        helper(ws, x, HC[2], f'=IF({key}=0,0,MOD({key},100000)-IF({src}=3,20000,IF({src}=2,10000,0)))', INT)
        helper(ws, x, HC[4], f'=IF({sg}=6,IFERROR(MATCH({k}-{n}-3,{cand_rng("k")},0),0),0)', INT)
        I = lambda g_, k_: f'INDEX({g_(k_)},{ii})'
        cv = lambda k_: f'INDEX({cand_rng(k_)},{cd})'
        helper(ws, x, TXT, f'=IF(AND({sg}=1,{src}=1),MID({qtext.replace("{i}", ii)},2,300),"")', None)
        txt = f'${TXT}{x}'
        lines = {
            'A': (f'{k}', '""', '""', '""', '""'),
            'B': (f'INT({key}/100000)', '"本期合计"', '"加工费汇总"', '""', '""'),
            'C': (f'IF({src}=1,IF({txt}="",IF(N({I(sc, "feed")})<>0,"投料","原石进场"),{txt}),'
                  f'IF({src}=2,"调整："&{I(tz, "kind")}&IF({I(tz, "note")}&""="","","："&{I(tz, "note")}),'
                  f'IF({I(zj, "recv")}<0,"退款","收款")&IF({I(zj, "memo")}&""="","","："&{I(zj, "memo")})))',
                  '""', '"计价对象"', f'{cv("name")}', '"合计"'),
            'D': (f'IF({src}=1,IF(N({I(sc, "recv")})=0,"",{I(sc, "recv")}),"")', '结算进场', '"单价（元/吨）"', f'{cv("price")}', '""'),
            'E': (f'IF({src}=1,IF(N({I(sc, "feed")})=0,"",{I(sc, "feed")}),"")', '结算投料', '""', '""', '""'),
            'F': (f'IF({src}=1,IF(N({I(sc, "qsum")})=0,"",{I(sc, "qsum")}),"")', '结算产量', '"吨数"',
                  f'IF({cv("tons")}=0,"",{cv("tons")})', '""'),
            'G': (f'IF({src}=1,{I(sc, "fee_u")},"")', '结算加工费', '"金额"', f'{cv("amt")}', '结算汇总合计'),
            'H': (f'IF({src}=2,{I(tz, "amt_u")},"")', '结算调整', '""', '""', '""'),
            'I': (f'IF({src}=3,{I(zj, "recv")},"")', '结算收款', '""', '""', '""'),
            'J': (f'ROUND(N(J{x - 1})+N(G{x})+N(H{x})-N(I{x}),2)', '结算期末', '""', '""', '""'),
            'K': (f'IF({src}=1,{I(sc, "note")}&"",IF({src}=3,INDEX({r.acc("name")},MAX(1,{I(zj, "acct_i")}))&IF({I(zj, "note")}&""="","",'
                  f'"，"&{I(zj, "note")}),""))', '""', '""', '""', '""'),
        }
        sign = {'B': ('"客户（签章）："', '"日期："'), 'H': ('"加工方（签章）："', '"日期："')}
        for colx, hdr, w, fm in COLS:
            s1, s2, s5, s6, s7 = lines[colx]
            s3, s4 = sign.get(colx, ('""', '""'))
            f = (f'=IF({sg}=1,{s1},IF({sg}=2,{s2},IF({sg}=5,{s5},IF({sg}=6,{s6},IF({sg}=7,{s7},IF({sg}=3,{s3},'
                 f'IF({sg}=4,{s4},"")))))))')
            c_ = ws.cell(x, CI(colx), f)
            c_.font = F_PLAIN
            if colx == 'D':
                c_.number_format = '#,##0.00##;[Red]-#,##0.00##;"-"'
            elif fm:
                c_.number_format = fm
            if colx == 'C':
                c_.alignment = A_WRAP
    rng_ = f'A{LINE0}:{last}{end}'
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'OR(${HC[3]}{LINE0}=1,${HC[3]}{LINE0}=6)'], border=BORDER))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'OR(${HC[3]}{LINE0}=2,${HC[3]}{LINE0}=7)'], border=BORDER, fill=FILL_TOTAL,
                                                    font=Font(bold=True)))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'${HC[3]}{LINE0}=5'], border=BORDER, fill=FILL_HEAD,
                                                    font=Font(bold=True, color='FFFFFFFF')))
    for h in HC + [TXT, LAB, VAL] + list(CC.values()):
        ws.column_dimensions[h].hidden = True
    ws.freeze_panes = 'A12'
    ws.print_title_rows = '11:11'
    landscape(ws)
    ws.print_options.horizontalCentered = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$5:INDEX('{t}'!${last}$1:${last}${end},'{t}'!${VAL}${ROWS['js']['结算打印止']})"
    ROWS['js_cols'] = dict(end=end, line0=LINE0)
