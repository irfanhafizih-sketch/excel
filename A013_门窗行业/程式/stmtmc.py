"""A013 门窗业 report book: 客户对账单 and 供应商对账单. Pick one party (B3) and the dates (E3, G3; 空＝【首页】那一年 1 月 1 日（不早于
开账日）到选的月末). The lines are 销售登记 (进货登记) rows and the 资金台帐 rows of that party (收客户款、退客户款、现款销售 / 付供应商款、
现付进货) in date order (同一天先登记的货、再收付款), found one after the other with MINIFS over the 对账键 the entry book worked out
(日期×100000＋来源＋行); the running balance is the 货款 余额 (客户：正＝他欠我们；供应商：正＝我们欠他)."""
from openpyxl.styles import Border, Alignment
from rbasemc import *
from reportmc import landscape, lined

BIG = '9E+15'
LINE0 = 9


def build_st(ws, r, kind):
    kh = kind == 'kh'
    who = '客户' if kh else '供应商'
    P = 'kdz' if kh else 'gdz'
    last = 'H'
    sel, d0, d1, lo, hi = (f'{P}_{k}' for k in ('sel', 'd0', 'd1', 'lo', 'hi'))
    x, j_, z = r.xs, r.jh, r.zj
    if kh:
        src1, k1, crit1 = XS, x('skey'), f'{x("cus_i")},{sel}'
        zs = 1
    else:
        src1, k1, crit1 = JH, j_('skey'), f'{j_("sup_i")},{sel}'
        zs = 2
    k2, crit2 = z('skey'), f'{z("party_i")},{sel},{z("sts")},{zs}'
    title(ws, f'="{who}对账单 · "&公司名', last)
    if kh:
        txt = ('黄格选客户（下拉）和起止日期：客户空着＝第一个有货款往来的客户，日期空着＝【首页】那一年 1 月 1 日（不早于开账日）到选的月末。'
               '列出这一段的赊销（销售登记）、现款销售和收款、退款（资金台帐），同一天先列货、再列钱；右边余额＝记到这一笔他还欠的（负数＝预收订金）。')
    else:
        txt = ('黄格选供应商（下拉）和起止日期：供应商空着＝第一个有货款往来的供应商，日期空着＝【首页】那一年 1 月 1 日（不早于开账日）到选的月末。'
               '列出这一段的赊购（进货登记）、现付进货和付款（资金台帐），同一天先列货、再列钱；右边余额＝记到这一笔还欠他的（负数＝预付）。')
    note(ws, txt, last, height=48)
    plain(ws, 3, 'A', who).font = F_TOTAL
    ws.merge_cells('B3:C3')
    inp(ws, 3, 'B')
    plain(ws, 3, 'D', '起始日').font = F_TOTAL
    inp(ws, 3, 'E', None, DATE_CN)
    plain(ws, 3, 'F', '截止日').font = F_TOTAL
    inp(ws, 3, 'G', None, DATE_CN)
    plain(ws, 3, 'H', f'（{who}空着＝第一个；日期空着＝首页那一年）').font = F_HELPER
    lst = 'wd_lc' if kh else 'wd_ls'
    dv_list(ws, f'={lst}', 'B3')
    kname = 'wd_kac' if kh else 'wd_kas'
    hval = lambda d: (f'ROUND(N(INDEX(wd_h0,{sel}))+SUMIFS({x("amt_u")},{x("cus_i")},{sel},{upto(x("date_u"), d)})'
                      f'-SUMIFS({j_("amt_u")},{j_("sup_i")},{sel},{upto(j_("date_u"), d)})+SUMIFS({z("hf")},{z("pid")},{sel},{upto(z("date_u"), d)}),2)')
    sign = '' if kh else '-'
    if kh:
        plus_p = (f'SUMIFS({x("amt_u")},{x("cus_i")},{sel},{per(x("date_u"), d0 + "-1", d1)})'
                  f'+SUMIFS({z("rev")},{z("party_i")},{sel},{per(z("date_u"), d0 + "-1", d1)})')
        minus_p = (f'-SUMIFS({z("hf")},{z("pid")},{sel},{z("sts")},1,{per(z("date_u"), d0 + "-1", d1)})'
                   f'+SUMIFS({z("rev")},{z("party_i")},{sel},{per(z("date_u"), d0 + "-1", d1)})')
    else:
        plus_p = (f'SUMIFS({j_("amt_u")},{j_("sup_i")},{sel},{per(j_("date_u"), d0 + "-1", d1)})'
                  f'+SUMIFS({z("buy")},{z("party_i")},{sel},{per(z("date_u"), d0 + "-1", d1)})')
        minus_p = (f'SUMIFS({z("hf")},{z("pid")},{sel},{z("sts")},2,{per(z("date_u"), d0 + "-1", d1)})'
                   f'+SUMIFS({z("buy")},{z("party_i")},{sel},{per(z("date_u"), d0 + "-1", d1)})')
    cnt = (f'COUNTIFS({crit1},{k1},">"&{lo},{k1},"<="&{hi})+COUNTIFS({crit2},{k2},">"&{lo},{k2},"<="&{hi})')
    items = [
        (sel, f'=IF(TRIM($B$3&"")="",IFERROR(MATCH(1,{kname},0),0),IFERROR(MATCH(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM($B$3&""),'
              f'"~","~~"),"*","~*"),"?","~?"),wd_name,0),0))', INT),
        (d0, '=IF(ISNUMBER($E$3),INT($E$3),年初点+1)', DATE),
        (d1, '=IF(ISNUMBER($G$3),INT($G$3),月末日)', DATE),
        (lo, f'={d0}*{SKM}-1', GEN),
        (hi, f'={d1}*{SKM}+{SKM - 1}', GEN),
        (f'{P}_name', f'=IF({sel}=0,"",INDEX(wd_name,{sel}))', None),
        (f'{P}_open', f'=IF({sel}=0,0,{sign}{hval(d0 + "-1")})', MONEY),
        (f'{P}_plus', f'=IF({sel}=0,0,ROUND({plus_p},2))', MONEY),
        (f'{P}_minus', f'=IF({sel}=0,0,ROUND({minus_p},2))', MONEY),
        (f'{P}_close', f'=ROUND({P}_open+{P}_plus-{P}_minus,2)', MONEY),
        (f'{P}_n', f'=IF({sel}=0,0,{cnt})', INT),
    ]
    for i, (name, f, fmt) in enumerate(items):
        rr = 2 + i
        helper(ws, rr, 'Y', name)
        helper(ws, rr, 'Z', f, fmt)
        nm(name, f"'{ws.title}'!$Z${rr}")
    ws.column_dimensions['Y'].hidden = True
    ws.column_dimensions['Z'].hidden = True
    # summary
    heads(ws, 5, 'A', [who, '', '期间', '', '期初余额', '本期' + ('销售' if kh else '进货'), '本期' + ('收款' if kh else '付款'), '期末余额'],
          height=22)
    ws.merge_cells('A5:B5')
    ws.merge_cells('C5:D5')
    ws.merge_cells('A6:B6')
    ws.merge_cells('C6:D6')
    plain(ws, 6, 'A', f'={P}_name').font = F_TOTAL
    plain(ws, 6, 'C', f'=TEXT({d0},"yyyy年m月d日")&" 至 "&TEXT({d1},"yyyy年m月d日")')
    for col_, n_ in (('E', 'open'), ('F', 'plus'), ('G', 'minus'), ('H', 'close')):
        total(ws, 6, col_, f'={P}_{n_}', MONEY)
    plain(ws, 7, 'A', (f'=IF({sel}=0,"（没有{who}）",IF({P}_close>0.005,"{"他还欠我们 " if kh else "我们还欠他 "}"&TEXT({P}_close,"#,##0.00")'
                       f'&" 元",IF({P}_close<-0.005,"{"预收他的订金 " if kh else "预付给他 "}"&TEXT(-{P}_close,"#,##0.00")&" 元","已结清"))'
                       f'&IF({P}_n>{L_ST},"；这一段有 "&{P}_n&" 笔，下面只列前 {L_ST} 笔",""))')).font = F_SECTION
    ws.merge_cells(f'A7:{last}7')
    ws[f'A7'].border = Border()
    hdr_ = ['序', '日期', '摘要', '项目／内容', '销售金额' if kh else '进货金额', '收款金额' if kh else '付款金额', '余额', '账户／备注']
    heads(ws, LINE0 - 1, 'A', hdr_, height=22)
    widths(ws, {'A': 6, 'B': 12, 'C': 14, 'D': 34, 'E': 14, 'F': 14, 'G': 15, 'H': 30})
    # hidden: L key, M src, N row
    K, S, N_ = 'L', 'M', 'N'
    for col_, h in ((K, '对账键'), (S, '来源'), (N_, '行')):
        head(ws, LINE0 - 1, col_, h, helper=True)
    xs_or_jh = (lambda k: x(k)) if kh else (lambda k: j_(k))
    for n in range(1, L_ST + 1):
        rr = LINE0 + n - 1
        prevk = lo if n == 1 else f'{K}{rr - 1}'
        a = f'_xlfn.MINIFS({k1},{crit1},{k1},">"&{prevk},{k1},"<="&{hi})'
        b = f'_xlfn.MINIFS({k2},{crit2},{k2},">"&{prevk},{k2},"<="&{hi})'
        guard = f'OR({sel}=0,{prevk}>={hi})' if n == 1 else f'{prevk}>={BIG}'
        helper(ws, rr, K, f'=IF({guard},{BIG},MIN(IF({a}=0,{BIG},{a}),IF({b}=0,{BIG},{b})))', GEN)
        key = f'{K}{rr}'
        helper(ws, rr, S, f'=IF({key}>={BIG},0,IF(MOD({key},{SKM})>={OFF_CASH},2,1))', INT)
        helper(ws, rr, N_, f'=IF({S}{rr}=0,0,MOD({key},{SKM})-IF({S}{rr}=2,{OFF_CASH},0))', INT)
        s, i = f'{S}{rr}', f'{N_}{rr}'
        g = lambda body: f'=IF({s}=0,"",{body})'
        e1 = lambda k: f'INDEX({xs_or_jh(k)},{i})'
        e2 = lambda k: f'INDEX({z(k)},{i})'
        cls = e2('cls')
        plain(ws, rr, 'A', g(str(n)), INT)
        plain(ws, rr, 'B', g(f'INT({key}/{SKM})'), 'yyyy-mm-dd')
        if kh:
            desc1 = f'"销售"&IF({e1("amt_u")}<0,"（退货）","")'
            item1 = f'TRIM({e1("proj")}&" "&{e1("item")})'
            plus1 = e1('amt_u')
            plus2 = f'IF({cls}=2,{e2("rev")},"")'
            minus2 = f'IF({cls}=2,{e2("rev")},-{e2("hf")})'
        else:
            desc1 = f'"进货"&IF({e1("amt_u")}<0,"（退货）","")'
            item1 = f'TRIM({e1("item")}&"")'
            plus1 = e1('amt_u')
            plus2 = f'IF({cls}=6,{e2("buy")},"")'
            minus2 = f'IF({cls}=6,{e2("buy")},{e2("hf")})'
        plain(ws, rr, 'C', g(f'IF({s}=1,{desc1},{e2("cat")}&"")'))
        plain(ws, rr, 'D', g(f'IF({s}=1,{item1},TRIM({e2("proj")}&" "&{e2("memo")}))'))
        plain(ws, rr, 'E', g(f'IF({s}=1,{plus1},{plus2})'), MONEY)
        plain(ws, rr, 'F', g(f'IF({s}=1,"",{minus2})'), MONEY)
        prevb = f'{P}_open' if n == 1 else f'G{rr - 1}'
        plain(ws, rr, 'G', g(f'ROUND(N({prevb})+N(E{rr})-N(F{rr}),2)'), MONEY)
        acct = f'INDEX({r.acc("name")},MAX(1,{e2("acct_i")}))&IF({e2("note")}&""="","","，"&{e2("note")})'
        plain(ws, rr, 'H', g(f'IF({s}=1,{e1("note")}&"",{acct})'))
        for col_ in 'ABCDEFGH':
            ws[f'{col_}{rr}'].border = Border()
    end = LINE0 + L_ST - 1
    lined(ws, f'A{LINE0}:H{end}', f'$M{LINE0}>0')
    for col_ in (K, S, N_):
        ws.column_dimensions[col_].hidden = True
    helper(ws, 2, 'X', f'={LINE0 - 1}+MAX(1,MIN({P}_n,{L_ST}))', INT)
    ws.column_dimensions['X'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$H$1:$H${end},'{t}'!$X$2)"
    ws.print_title_rows = f'{LINE0 - 1}:{LINE0 - 1}'
    ROWS[f'st_{kind}'] = LINE0
    ws.freeze_panes = f'A{LINE0}'
    landscape(ws)
