"""A108 report book: 客户对账单 and 供应商对账单. Pick one customer / supplier and the dates (空＝首页的期间). The statement keeps the
streams apart, each in its own section with 上期结转, the lines in date order with a running balance, and 本期合计:
  客户: 一、货款（销售和收款）  二、代购（代购款和替他买的东西）  三、往来款（借款、押金等）
  供应商: 一、货款（采购和付款，含代购采购）  二、往来款（押金、借款等）
The section name goes in column B and its explanation in D and E: a cell whose neighbour holds a formula (even one that gives "")
cannot run over into it, so every piece has to fit its own column.
A section with nothing in it is left out. The lines of each section come from a chain of MINIFS in hidden columns (the next
对账键 after the one above, over the entry sheets that feed that section), so no helper sheet is needed; the visible grid works out
which section and which line each row is (sections stack one under the other) and the print area ends at the signature lines."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, Alignment
from rbase108 import *

LINE0 = 11               # first row of the grid
GEN = "General"
CAPS = {'kh': (300, 150, 100), 'gy': (300, 100)}
BIG = '9E+15'
F_BIG_TITLE = Font(name=FONT, size=16, bold=True)
A_CENTER = Alignment(horizontal='center', vertical='center')
COLS = [('A', 7, INT), ('B', 12, 'yyyy-mm-dd'), ('C', 12, None), ('D', 24, None), ('E', 24, None), ('F', 8, QTY), ('G', 10, NUM4),
        ('H', 13, MONEY), ('I', 13, MONEY), ('J', 14, MONEY), ('K', 22, None)]
FIELDS = ['no', 'desc', 'name', 'qty', 'price', 'plus', 'minus', 'note']     # → C D E F G H I K
SRC_CG, SRC_XS, SRC_DG, SRC_WT, SRC_ZJ = 2, 1, 3, 4, 5


def val(rng, i):
    """the entry cell as it is (number or text); "" when it is empty"""
    return f'IF(INDEX({rng},{i})&""="","",INDEX({rng},{i}))'


def sections(r, kind, P):
    """per section: title, column headers (C, D, E, H, I, J), sources [(src code, key range, criteria)], line content
    {field: {src: expr}} ({i} = the entry row), and the opening / plus / minus formulas for the statement's dates"""
    sel, d0, d1 = f'{P}_sel', f'{P}_d0', f'{P}_d1'
    x, cg, dg, z, w = r.xs, r.cg, r.dg, r.zj, r.wt
    before = lambda rg: f'{rg},"<"&{d0}'
    inper = lambda rg: f'{rg},">="&{d0},{rg},"<="&{d1}'
    acct = f'INDEX({r.acc("name")},MAX(1,INDEX({z("acct_i")},{{i}})))&IF(INDEX({z("note")},{{i}})&""="","","，"&INDEX({z("note")},{{i}}))'
    memo = f'INDEX({z("memo")},{{i}})&""'
    wtyp, wnote = f'INDEX({w("typ")},{{i}})&""', f'INDEX({w("note")},{{i}})&""'
    pos = lambda e: f'IF({e}>0,{e},"")'
    neg = lambda e: f'IF({e}<0,-{e},"")'
    wd = lambda k_: f'INDEX({w(k_)},{{i}})'
    pt = 1 if kind == 'kh' else 2
    zsrc = lambda zs: (SRC_ZJ, z('zkey'), f'{z("pt")},{pt},{z("pi")},{sel},{z("zs")},{zs}')
    wsrc = lambda flag: (SRC_WT, w('wkey'), f'{w("pt")},{pt},{w("pi")},{sel},{w(flag)},1')
    wl_row = sel if kind == 'kh' else f'({N_KH}+{sel})'
    wl_sec = dict(
        title='往来款', sub=('借款、押金等', '正数＝对方欠我们'), heads=('', '摘要', '说明', '增加', '减少', '往来款余额'),
        sources=[wsrc('f_wl'), zsrc(3)],
        lines={'desc': {SRC_WT: wtyp, SRC_ZJ: f'INDEX({z("cat")},{{i}})&""'}, 'name': {SRC_WT: wnote, SRC_ZJ: memo},
               'plus': {SRC_WT: pos(wd('d_wl')), SRC_ZJ: pos(f'INDEX({z("wl")},{{i}})')},
               'minus': {SRC_WT: neg(wd('d_wl')), SRC_ZJ: neg(f'INDEX({z("wl")},{{i}})')}, 'note': {SRC_ZJ: acct}},
        open=(f'INDEX(wd_open,{wl_row})+SUMIFS({z("wl")},{z("pt")},{pt},{z("pi")},{sel},{before(z("date_u"))})'
              f'+SUMIFS({w("d_wl")},{w("pt")},{pt},{w("pi")},{sel},{before(w("date_u"))})'),
        plus=(f'SUMIFS({z("wl")},{z("pt")},{pt},{z("pi")},{sel},{z("wl")},">0",{inper(z("date_u"))})'
              f'+SUMIFS({w("d_wl")},{w("pt")},{pt},{w("pi")},{sel},{w("d_wl")},">0",{inper(w("date_u"))})'),
        minus=(f'-SUMIFS({z("wl")},{z("pt")},{pt},{z("pi")},{sel},{z("wl")},"<0",{inper(z("date_u"))})'
               f'-SUMIFS({w("d_wl")},{w("pt")},{pt},{w("pi")},{sel},{w("d_wl")},"<0",{inper(w("date_u"))})'))
    if kind == 'kh':
        model = f'INDEX({x("model")},{{i}})&""'
        trade = dict(
            title='货款', sub=('销售和收款', ''), heads=('单号', '型号／摘要', '品名／说明', '销售金额', '收款金额', '未收余额'),
            sources=[(SRC_XS, x('skey'), f'{x("cus_i")},{sel}'), wsrc('f_ar'), zsrc(1)],
            lines={'no': {SRC_XS: f'INDEX({x("no")},{{i}})&""'},
                   'desc': {SRC_XS: f'IF({model}="","折让／其他",{model})', SRC_WT: wtyp,
                            SRC_ZJ: f'IF(INDEX({z("recv")},{{i}})<0,"退款","收款")'},
                   'name': {SRC_XS: f'IF({model}="",INDEX({x("note")},{{i}})&"",INDEX({x("name")},{{i}})&"")', SRC_WT: wnote, SRC_ZJ: memo},
                   'qty': {SRC_XS: val(x('qty'), '{i}')}, 'price': {SRC_XS: val(x('price'), '{i}')},
                   'plus': {SRC_XS: f'INDEX({x("amt_u")},{{i}})', SRC_WT: pos(wd('d_ar'))},
                   'minus': {SRC_WT: neg(wd('d_ar')), SRC_ZJ: f'INDEX({z("recv")},{{i}})'},
                   'note': {SRC_XS: f'IF({model}="","",INDEX({x("note")},{{i}})&"")', SRC_ZJ: acct}},
            open=(f'INDEX(kd_open,{sel})+SUMIFS({x("amt_u")},{x("cus_i")},{sel},{x("ok")},1,{before(x("date_u"))})'
                  f'-SUMIFS({z("recv")},{z("cus_i")},{sel},{before(z("date_u"))})+SUMIFS({w("d_ar")},{w("pt")},1,{w("pi")},{sel},{before(w("date_u"))})'),
            plus=(f'SUMIFS({x("amt_u")},{x("cus_i")},{sel},{x("ok")},1,{inper(x("date_u"))})'
                  f'+SUMIFS({w("d_ar")},{w("pt")},1,{w("pi")},{sel},{w("d_ar")},">0",{inper(w("date_u"))})'),
            minus=(f'SUMIFS({z("recv")},{z("cus_i")},{sel},{inper(z("date_u"))})'
                   f'-SUMIFS({w("d_ar")},{w("pt")},1,{w("pi")},{sel},{w("d_ar")},"<0",{inper(w("date_u"))})'))
        dgsec = dict(
            title='代购', sub=('代购款和替你买的东西', '正数＝钱还在我们这里'),
            heads=('代购单号', '型号／摘要', '品名／内容', '收代购款', '代购支出', '代购余款'),
            sources=[(SRC_CG, cg('dkey'), f'{cg("dcus")},{sel}'), (SRC_DG, dg('ikey'), f'{dg("cus_i")},{sel}'), wsrc('f_dg'), zsrc(2)],
            lines={'no': {SRC_CG: f'INDEX({cg("dg")},{{i}})&""', SRC_DG: f'INDEX({dg("no")},{{i}})&""'},
                   'desc': {SRC_CG: f'INDEX({cg("model")},{{i}})&""', SRC_DG: f'IF(INDEX({dg("mc")},{{i}})=2,"代购差价","代购服务费")',
                            SRC_WT: wtyp, SRC_ZJ: f'IF(INDEX({z("dgk")},{{i}})<0,"退代购余款","收代购款")'},
                   'name': {SRC_CG: f'INDEX({cg("name")},{{i}})&""', SRC_DG: f'INDEX({dg("content")},{{i}})&""', SRC_WT: wnote, SRC_ZJ: memo},
                   'qty': {SRC_CG: val(cg('qty'), '{i}')}, 'price': {SRC_CG: val(cg('price'), '{i}')},
                   'plus': {SRC_WT: pos(wd('d_dg')), SRC_ZJ: pos(f'INDEX({z("dgk")},{{i}})')},
                   'minus': {SRC_CG: f'INDEX({cg("amt_u")},{{i}})', SRC_DG: f'INDEX({dg("incf")},{{i}})', SRC_WT: neg(wd('d_dg')),
                             SRC_ZJ: neg(f'INDEX({z("dgk")},{{i}})')},
                   'note': {SRC_CG: f'INDEX({cg("note")},{{i}})&""', SRC_DG: f'INDEX({dg("note")},{{i}})&""', SRC_ZJ: acct}},
            open=(f'INDEX(kd_dg0,{sel})+SUMIFS({z("dgk")},{z("cus_i")},{sel},{before(z("date_u"))})'
                  f'+SUMIFS({w("d_dg")},{w("pt")},1,{w("pi")},{sel},{before(w("date_u"))})'
                  f'-SUMIFS({cg("amt_u")},{cg("dcus")},{sel},{cg("ok")},1,{before(cg("date_u"))})'
                  f'-SUMIFS({dg("incf")},{dg("cus_i")},{sel},{dg("d_u")},">0",{before(dg("d_u"))})'),
            plus=(f'SUMIFS({z("dgk")},{z("cus_i")},{sel},{z("dgk")},">0",{inper(z("date_u"))})'
                  f'+SUMIFS({w("d_dg")},{w("pt")},1,{w("pi")},{sel},{w("d_dg")},">0",{inper(w("date_u"))})'),
            minus=(f'SUMIFS({cg("amt_u")},{cg("dcus")},{sel},{cg("ok")},1,{inper(cg("date_u"))})'
                   f'+SUMIFS({dg("incf")},{dg("cus_i")},{sel},{inper(dg("d_u"))})'
                   f'-SUMIFS({z("dgk")},{z("cus_i")},{sel},{z("dgk")},"<0",{inper(z("date_u"))})'
                   f'-SUMIFS({w("d_dg")},{w("pt")},1,{w("pi")},{sel},{w("d_dg")},"<0",{inper(w("date_u"))})'))
        return [trade, dgsec, wl_sec]
    model = f'INDEX({cg("model")},{{i}})&""'
    dgno = f'INDEX({cg("dg")},{{i}})&""'
    cnote = f'INDEX({cg("note")},{{i}})&""'
    trade = dict(
        title='货款', sub=('采购和付款，含代购采购', ''), heads=('单号', '型号／摘要', '品名／说明', '采购金额', '付款金额', '未付余额'),
        sources=[(SRC_CG, cg('skey'), f'{cg("sup_i")},{sel}'), wsrc('f_ap'), zsrc(1)],
        lines={'no': {SRC_CG: f'INDEX({cg("no")},{{i}})&""'},
               'desc': {SRC_CG: f'IF({model}="","折让／返利",{model})', SRC_WT: wtyp, SRC_ZJ: f'IF(INDEX({z("paid")},{{i}})<0,"退款","付款")'},
               'name': {SRC_CG: f'IF({model}="",{cnote},INDEX({cg("name")},{{i}})&"")', SRC_WT: wnote, SRC_ZJ: memo},
               'qty': {SRC_CG: val(cg('qty'), '{i}')}, 'price': {SRC_CG: val(cg('price'), '{i}')},
               'plus': {SRC_CG: f'INDEX({cg("amt_u")},{{i}})', SRC_WT: pos(wd('d_ap'))},
               'minus': {SRC_WT: neg(wd('d_ap')), SRC_ZJ: f'INDEX({z("paid")},{{i}})'},
               'note': {SRC_CG: f'IF({dgno}="",IF({model}="","",{cnote}),"代购："&{dgno}&IF({cnote}="","","，"&{cnote}))', SRC_ZJ: acct}},
        open=(f'INDEX(gd2_open,{sel})+SUMIFS({cg("amt_u")},{cg("sup_i")},{sel},{cg("ok")},1,{before(cg("date_u"))})'
              f'-SUMIFS({z("paid")},{z("sup_i")},{sel},{before(z("date_u"))})+SUMIFS({w("d_ap")},{w("pt")},2,{w("pi")},{sel},{before(w("date_u"))})'),
        plus=(f'SUMIFS({cg("amt_u")},{cg("sup_i")},{sel},{cg("ok")},1,{inper(cg("date_u"))})'
              f'+SUMIFS({w("d_ap")},{w("pt")},2,{w("pi")},{sel},{w("d_ap")},">0",{inper(w("date_u"))})'),
        minus=(f'SUMIFS({z("paid")},{z("sup_i")},{sel},{inper(z("date_u"))})'
               f'-SUMIFS({w("d_ap")},{w("pt")},2,{w("pi")},{sel},{w("d_ap")},"<0",{inper(w("date_u"))})'))
    wl_sec = dict(wl_sec, sub=('押金、借款等', '正数＝对方欠我们'))
    return [trade, wl_sec]


def build_st(ws, r, kind):
    kh = kind == 'kh'
    who = '客户' if kh else '供应商'
    P = 'kdz' if kh else 'gdz'
    caps = CAPS[kind]
    secs = sections(r, kind, P)
    ns = len(secs)
    last = 'K'
    sel, d0, d1, lo, hi = (f'{P}_{k}' for k in ('sel', 'd0', 'd1', 'lo', 'hi'))
    base = 'kd' if kh else 'gd2'
    PT = r.kh if kh else r.gy
    # hidden columns: M seg, N s, O j; the blocks from Q on; names in two columns after the blocks
    hseg, hs, hj = 'M', 'N', 'O'
    col0 = CI('Q')
    blocks = []
    for si, sec in enumerate(secs):
        nsrc = len(sec['sources'])
        names_ = [f'q{q}' for q in range(nsrc)] + ['key', 'src', 'row', 'date'] + FIELDS
        cols = {k: CL(col0 + j) for j, k in enumerate(names_)}
        col0 += len(names_) + 1
        blocks.append(cols)
    lab, valc = CL(col0), CL(col0 + 1)

    title(ws, f'{who}对账单（选{who}和起止日期，打印给{who}核对）', last)
    if kh:
        txt = ('黄格选客户（下拉）和起止日期：客户空着＝有往来的第一个客户，日期空着＝【首页】的期间。三块账分开列，没有的那块不列：'
               '一、货款（卖给他的货、他付的货款，右边是记到这一行的未收余额，负数＝预收）；二、代购（他付的代购款、替他买的东西和代购服务费／差价，'
               '右边是代购余款，正数＝钱还在我们这里，负数＝他要补）；三、往来款（借款、押金等，正数＝他欠我们）。最上面是三块的期末和合计。'
               '直接打印：只打第 5 行以下用到的行。')
    else:
        txt = ('黄格选供应商（下拉）和起止日期：供应商空着＝有往来的第一个供应商，日期空着＝【首页】的期间。一、货款：买他的货（含替客户代购的，'
               '备注写代购单号）、付给他的钱，右边是记到这一行的未付余额（负数＝预付）；二、往来款（押金、借款等，正数＝他欠我们），没有就不列。'
               '直接打印：只打第 5 行以下用到的行。')
    note(ws, txt, last, height=52)
    plain(ws, 3, 'A', who).font = F_TOTAL
    ws.merge_cells('B3:C3')
    inp(ws, 3, 'B')
    plain(ws, 3, 'D', '起始日（空＝首页的）').font = F_TOTAL
    inp(ws, 3, 'E', None, DATE_CN)
    plain(ws, 3, 'F', '截止日').font = F_TOTAL
    ws.merge_cells('G3:H3')
    inp(ws, 3, 'G', None, DATE_CN)
    ws.merge_cells(f'I3:{last}3')
    plain(ws, 3, 'I', f'（{who}空着＝有往来的第一个；日期空着＝首页的期间）').font = F_HELPER
    dv_list(ws, f'={base}_name', 'B3')

    # ---- the names: selection, dates, per section opening / plus / minus / count / shown
    items = [
        (sel, f'=IF({tr_("$B$3")}="",IFERROR(MATCH(1,{base}_k_any,0),0),IFERROR(MATCH({esc_(tr_("$B$3"))},{base}_name,0),0))', INT),
        (d0, '=IF(ISNUMBER($E$3),INT($E$3),起日)', DATE),
        (d1, '=IF(ISNUMBER($G$3),INT($G$3),止日)', DATE),
        (lo, f'={d0}*{SKM}-1', GEN),
        (hi, f'={d1}*{SKM}+{SKM - 1}', GEN),
        (f'{P}_name', f'=IF({sel}=0,"",INDEX({base}_name,{sel}))', None),
        (f'{P}_iname', f'=IF({sel}=0,"",TRIM(INDEX({PT("nm_u")},{sel})&""))', None),
    ]
    g = lambda body: f'=IF({sel}=0,0,{body})'
    for si, sec in enumerate(secs, 1):
        cnt = '+'.join(f'COUNTIFS({crit},{key},">"&{lo},{key},"<="&{hi})' for _, key, crit in sec['sources'])
        items += [
            (f'{P}_o{si}', g(f'ROUND({sec["open"]},2)'), MONEY),
            (f'{P}_p{si}', g(f'ROUND({sec["plus"]},2)'), MONEY),
            (f'{P}_m{si}', g(f'ROUND({sec["minus"]},2)'), MONEY),
            (f'{P}_c{si}', f'=ROUND({P}_o{si}+{P}_p{si}-{P}_m{si},2)', MONEY),
            (f'{P}_n{si}', g(cnt), INT),
            (f'{P}_nn{si}', f'=MIN({P}_n{si},{caps[si - 1]})', INT),
        ]
    for si in range(1, ns + 1):
        others = [f'{P}_sh{t}=0' for t in range(si + 1, ns + 1)]
        force = f',AND({",".join(others)})' if si == 1 and others else ''
        items.append((f'{P}_sh{si}', (f'=IF(AND({sel}>0,OR({P}_n{si}>0,ABS({P}_o{si})>0.005,ABS({P}_c{si})>0.005{force})),1,0)'), INT))
    for si in range(1, ns + 1):
        items.append((f'{P}_z{si}', f'={P}_sh{si}*(5+{P}_nn{si})', INT))
        items.append((f'{P}_cz{si}', '=' + '+'.join(f'{P}_z{t}' for t in range(1, si + 1)), INT))
        items.append((f'{P}_rk{si}', '=' + '+'.join([f'{P}_sh{t}' for t in range(1, si)] + ['1']), INT))
    zt = f'{P}_cz{ns}'
    items += [(f'{P}_end', f'={LINE0 - 1}+{zt}+2', INT),
              (f'{P}_over', '=' + '+'.join(f'IF({P}_n{si}>{caps[si - 1]},1,0)' for si in range(1, ns + 1)), INT)]
    if kh:
        x, cg, dg = r.xs, r.cg, r.dg
        before = lambda rg: f'{rg},"<"&{d0}'
        inper = lambda rg: f'{rg},">="&{d0},{rg},"<="&{d1}'
        need = lambda crit: (f'(SUMIFS({x("amt_u")},{x("cus_i")},{sel},{x("ok")},1,{x("need_u")},1,{crit(x("date_u"))})'
                             f'+SUMIFS({cg("amt_u")},{cg("dcus")},{sel},{cg("dneed")},1,{crit(cg("date_u"))})'
                             f'+SUMIFS({dg("incf")},{dg("cus_i")},{sel},{dg("need_u")},1,{dg("d_u")},">0",{crit(dg("d_u"))}))')
        F = r.xx
        items += [(f'{P}_net', f'=ROUND({P}_c1-{P}_c2+{P}_c3,2)', MONEY)]
    else:
        cg = r.cg
        before = lambda rg: f'{rg},"<"&{d0}'
        inper = lambda rg: f'{rg},">="&{d0},{rg},"<="&{d1}'
        need = lambda crit: f'SUMIFS({cg("amt_u")},{cg("sup_i")},{sel},{cg("need")},1,{crit(cg("date_u"))})'
        F = r.jx
    invs = lambda crit: f'SUMIFS({F("total")},{F("party_i")},{sel},{F("use")},1,{crit(F("date_u"))})'
    items += [
        (f'{P}_ni0', g(f'ROUND(INDEX({base}_inv0o,{sel})+{need(before)}-{invs(before)},2)'), MONEY),
        (f'{P}_nip', g(f'ROUND({need(inper)},2)'), MONEY),
        (f'{P}_nid', g(f'ROUND({invs(inper)},2)'), MONEY),
        (f'{P}_ni1', f'=ROUND({P}_ni0+{P}_nip-{P}_nid,2)', MONEY),
        (f'{P}_want', (f'=IF({sel}=0,0,INDEX({base}_need,{sel}))' if kh else f'=IF({sel}=0,0,IF(INDEX({base}_need,{sel})="无票",0,1))'), INT),
    ]
    hidden_names(ws, items, lab, valc, row0=3)
    ROWS[f'st_{kind}'] = {name: 3 + i for i, (name, _, _) in enumerate(items)}

    # row 4: status
    ws.merge_cells(f'A4:{last}4')
    c_ = plain(ws, 4, 'A', f'=IF({sel}=0,IF({tr_("$B$3")}="","（还没有{who}的往来：先在录入本记{"销售、代购、收款" if kh else "采购、付款"}）",'
                           f'"✘ 选的{who}不在【{who}】表"),IF({d0}>{d1},"✘ 起始日比截止日晚",IF({P}_over>0,"⚠ 这段期间笔数太多，有一块只列了前面的'
                           f'（本期合计、余额是对的）：把期间缩短，分几张打",IF({tr_("$B$3")}="","（{who}空着：先显示有往来的第一个{who}，在 B3 下拉选别的）",""))))')
    c_.border = Border()
    cf_bad(ws, 'A4', 'OR(LEFT($A$4,1)="✘",LEFT($A$4,1)="⚠")')
    # rows 5..10: the printed head
    ws.merge_cells(f'A5:{last}5')
    c_ = ws.cell(5, 1, '=公司名&"　对账单"')
    c_.font, c_.alignment = F_BIG_TITLE, A_CENTER
    ws.row_dimensions[5].height = 30
    ws.merge_cells('A6:F6')
    ws.cell(6, 1, f'="{who}："&{P}_name&IF(AND({P}_iname<>"",{P}_iname<>{P}_name),"（"&{P}_iname&"）","")').font = F_TOTAL
    ws.merge_cells(f'G6:{last}6')
    c_ = ws.cell(6, 7, f'="对账期间："&TEXT({d0},"yyyy年m月d日")&" 至 "&TEXT({d1},"yyyy年m月d日")')
    c_.font, c_.alignment = F_TOTAL, Alignment(horizontal='right', vertical='center')
    if kh:
        boxes = [('货款：期末未收', f'{P}_c1', 'A', 'C', MONEY), ('代购：期末余款', f'{P}_c2', 'D', 'D', MONEY),
                 ('往来款：期末余额', f'{P}_c3', 'E', 'F', MONEY), ('合计：对方欠我们', f'{P}_net', 'G', 'H', MONEY),
                 ('合计（大写）', f'IF({P}_net<0,"（我们欠对方）","")&{upper(P + "_net")}', 'I', 'K', None)]
    else:
        boxes = [('上期结转（期初未付）', f'{P}_o1', 'A', 'C', MONEY), ('本期采购（含调整）', f'{P}_p1', 'D', 'D', MONEY),
                 ('本期付款（含抵账）', f'{P}_m1', 'E', 'F', MONEY), ('期末未付', f'{P}_c1', 'G', 'H', MONEY),
                 ('期末未付（大写）', f'IF({P}_c1<0,"（预付）","")&{upper(P + "_c1")}', 'I', 'K', None)]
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
    ws.cell(9, 1, (f'=IF({sel}=0,"","发票："&IF(AND({P}_want=0,{P}_nip=0,{P}_nid=0,ABS({P}_ni1)<0.005),"这个{who}不要发票",'
                   f'"本期要{dz_}的{"销售和代购" if kh else "采购"} "&{money_text(P + "_nip")}&"，本期已{dz_} "&{money_text(P + "_nid")}'
                   f'&"；截至 "&TEXT({d1},"yyyy年m月d日")&IF({P}_ni1>=0.005," 还没{dz_} "&{money_text(P + "_ni1")},'
                   f'IF({P}_ni1<=-0.005," 多{"开" if kh else "收"}了 "&{money_text("-" + P + "_ni1")}," 票已{"开" if kh else "收"}齐"))))')
            ).font = F_PLAIN
    ws.merge_cells(f'A10:{last}10')
    c_ = ws.cell(10, 1, '请核对：同一天先列货、再列钱；有不对的地方请告诉我们。')
    c_.font, c_.alignment = F_NOTE, A_WRAP
    for colx, w_, _ in COLS:
        ws.column_dimensions[colx].width = w_

    # ---- the blocks (hidden): line j of section s at row LINE0 + j - 1
    fcol = dict(zip(FIELDS, ['C', 'D', 'E', 'F', 'G', 'H', 'I', 'K']))
    for si, (sec, B, cap) in enumerate(zip(secs, blocks, caps), 1):
        codes = [src for src, _, _ in sec['sources']]
        basecode = SRC_CG if SRC_CG in codes else SRC_XS
        for j in range(1, cap + 1):
            rr = LINE0 + j - 1
            b = lambda k: f'{B[k]}{rr}'
            above = f'{B["key"]}{rr - 1}'
            prev = lo if j == 1 else above
            for q, (src, key, crit) in enumerate(sec['sources']):
                mf = f'_xlfn.MINIFS({key},{crit},{key},">"&{prev},{key},"<="&{hi})'
                helper(ws, rr, B[f'q{q}'], f'={mf}' if j == 1 else f'=IF({above}=0,0,{mf})', GEN)
            qs = [b(f'q{q}') for q in range(len(sec['sources']))]
            helper(ws, rr, B['key'], f'=IF(MAX({",".join(qs)})=0,0,MIN({",".join(f"IF({q}>0,{q},{BIG})" for q in qs)}))', GEN)
            off = f'MOD({b("key")},{SKM})'
            helper(ws, rr, B['src'], (f'=IF({b("key")}=0,0,IF({off}>={OFF_CASH},{SRC_ZJ},IF({off}>={OFF_ADJ},{SRC_WT},'
                                      f'IF({off}>={OFF_ORDER},{SRC_DG},{basecode}))))'), INT)
            helper(ws, rr, B['row'], f'=IF({b("key")}=0,0,{off}-CHOOSE({b("src")},0,0,{OFF_ORDER},{OFF_ADJ},{OFF_CASH}))', INT)
            helper(ws, rr, B['date'], f'=IF({b("key")}=0,"",INT({b("key")}/{SKM}))', DATE)
            for fld in FIELDS:
                opts = sec['lines'].get(fld, {})
                ch = ','.join(opts.get(code, '""').replace('{i}', b('row')) for code in range(1, 6))
                helper(ws, rr, B[fld], f'=IF({b("key")}=0,"",CHOOSE({b("src")},{ch}))', None)

    # ---- the visible grid
    n_grid = sum(5 + cap for cap in caps) + 2
    end = LINE0 + n_grid - 1
    sig = ('"客户签章："', '"本公司签章："') if kh else ('"供应商签章："', '"本公司签章："')
    for k in range(1, n_grid + 1):
        rr = LINE0 + k - 1
        cs = [f'{P}_cz{t}' for t in range(1, ns + 1)]
        sfx = '0'
        for t in range(ns, 0, -1):
            sfx = f'IF({k}<={cs[t - 1]},{t},{sfx})'
        helper(ws, rr, hs, f'={sfx}', INT)
        s_ = f'${hs}{rr}'
        p_ = f'({k}-CHOOSE({s_},{",".join(["0"] + cs[:-1])}))'
        nn = f'CHOOSE({s_},{",".join(f"{P}_nn{t}" for t in range(1, ns + 1))})'
        helper(ws, rr, hseg, (f'=IF({s_}=0,IF({k}={zt}+1,7,IF({k}={zt}+2,8,0)),IF({p_}=1,1,IF({p_}=2,2,IF({p_}=3,3,'
                              f'IF({p_}<=3+{nn},4,IF({p_}=4+{nn},5,6))))))'), INT)
        helper(ws, rr, hj, f'=IF(${hseg}{rr}=4,{p_}-3,0)', INT)
        seg, j = f'${hseg}{rr}', f'${hj}{rr}'
        pick = lambda fld: 'CHOOSE(' + s_ + ',' + ','.join(f'INDEX(${blocks[t][fld]}${LINE0}:${blocks[t][fld]}${LINE0 + caps[t] - 1},{j})'
                                                           for t in range(ns)) + ')'
        sec_pick = lambda vals: 'CHOOSE(' + s_ + ',' + ','.join(vals) + ')'
        title_v = sec_pick([f'CHOOSE({P}_rk{t + 1},"一、","二、","三、")&"{secs[t]["title"]}"' for t in range(ns)])
        hdr = lambda h: sec_pick([f'"{secs[t]["heads"][h]}"' for t in range(ns)])
        subt = lambda h: sec_pick([f'"{secs[t]["sub"][h]}"' for t in range(ns)])
        opn = sec_pick([f'{P}_o{t + 1}' for t in range(ns)])
        tot = lambda c: sec_pick([f'{P}_{c}{t + 1}' for t in range(ns)])
        cells = {
            'A': ['""', '"序号"', '""', j, '""', '""', '""', '""'],
            'B': [title_v, '"日期"', '"上期结转"', pick('date'), '"本期合计"', '""', sig[0], '"日期："'],
            'C': ['""', hdr(0), '""', pick('no'), '""', '""', '""', '""'],
            'D': [subt(0), hdr(1), f'"（"&TEXT({d0},"yyyy年m月d日")&" 以前）"', pick('desc'), '""', '""', '""', '""'],
            'E': [subt(1), hdr(2), '""', pick('name'), '""', '""', '""', '""'],
            'F': ['""', '"数量"', '""', pick('qty'), '""', '""', '""', '""'],
            'G': ['""', '"单价"', '""', pick('price'), '""', '""', '""', '""'],
            'H': ['""', hdr(3), '""', pick('plus'), tot('p'), '""', sig[1], '"日期："'],
            'I': ['""', hdr(4), '""', pick('minus'), tot('m'), '""', '""', '""'],
            'J': ['""', hdr(5), opn, f'ROUND(N(J{rr - 1})+N(H{rr})-N(I{rr}),2)', tot('c'), '""', '""', '""'],
            'K': ['""', '"备注"', '""', pick('note'), '""', '""', '""', '""'],
        }
        for colx, w_, fm in COLS:
            opts = cells[colx]
            c_ = ws.cell(rr, CI(colx), f'=IF({seg}=0,"",CHOOSE({seg},{",".join(opts)}))')
            c_.font = F_PLAIN
            if fm:
                c_.number_format = fm
    rng_ = f'A{LINE0}:{last}{end}'
    sc = f'${hseg}{LINE0}'
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'{sc}=1'], font=Font(bold=True, color='FF1F4E79')))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'{sc}=2'], border=BORDER, fill=FILL_HEAD,
                                                    font=Font(bold=True, color='FFFFFFFF')))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'OR({sc}=3,{sc}=4)'], border=BORDER))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'{sc}=5'], border=BORDER, fill=FILL_TOTAL, font=Font(bold=True)))
    hide = [hseg, hs, hj, lab, valc] + [c for B in blocks for c in B.values()]
    for h in hide:
        ws.column_dimensions[h].hidden = True
    for B in blocks:
        gap = CL(CI(max(B.values(), key=CI)) + 1)
        ws.column_dimensions[gap].hidden = True
    ws.column_dimensions['L'].width = 2
    ws.freeze_panes = 'A11'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    t = ws.title
    PRINT[t] = f"'{t}'!$A$5:INDEX('{t}'!${last}$1:${last}${end},'{t}'!${valc}${ROWS[f'st_{kind}'][f'{P}_end']})"
    ROWS[f'st_{kind}_grid'] = dict(line0=LINE0, end=end, seg=hseg, s=hs, j=hj, blocks=blocks, caps=caps, valc=valc)
