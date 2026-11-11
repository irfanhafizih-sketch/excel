"""A088 report book: the statements (pick one thing and the dates; the lines in date order with a running balance):
  账户明细     — one account (our own or a 挂靠单位 = its 流水帐): every 资金台帐 row on it (as the account or as the 对方账户)
  供应商对账单 — one 往来单位 (and optionally one 工地): 应付登记, payments (by us, by a 挂靠单位), 业主代付 and offsets; signature lines
  工地成本明细 — one 工地 (and optionally one 成本分类): every cost row and the fees / taxes of each invoice
  借款明细     — one person: loans out / in, repaid, offset, written off
The lines come from a chain of MINIFS in hidden columns (the next 对账键 after the one above, for each source) — no helper sheet. The
key of a row is 日期×1E5 + 来源偏移 + 行 (应付登记 0, 资金台帐 1 万, 往来调整 2 万, 销项发票 3 万), so 来源 = INT(MOD(键,1E5)/1E4)+1."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, Alignment
from rbase088 import *

LINE0 = 12
BIG = '9E+15'
F_BIG_TITLE = Font(name=FONT, size=16, bold=True)
A_CENTER = Alignment(horizontal='center', vertical='center')
SRC = {'yf': 1, 'zj': 2, 'wt': 3, 'xx': 4}


def val(rng, i):
    return f'IF(INDEX({rng},{i})&""="","",INDEX({rng},{i}))'


def build(ws, r, P, spec):
    """spec: title, note, pickers [(col, label, list name or None, fmt, name, formula of the index)], cap, sign (signature lines),
    cols [(letter, width, fmt, header, field or special)], sources [(src, key range, criteria)], fields {field: {src: expr with {i}}},
    open / plus / minus (formulas), head_boxes, extra names, party line"""
    cap = spec['cap']
    last = spec['last']
    title(ws, spec['title'], last)
    note(ws, spec['note'], last, height=spec.get('note_h', 52))
    # row 3: the pickers (yellow), dates
    for colx, label, lst, fmt in spec['pickers']:
        lab = CL(CI(colx) - 1)
        plain(ws, 3, lab, label).font = F_TOTAL
        inp(ws, 3, colx, None, fmt)
        if lst:
            dv_list(ws, f'={lst}', f'{colx}3')
    sel_items = spec['sel_items']
    items = list(sel_items) + [
        (f'{P}_lo', f'={P}_d0*{SKM}-1', GEN),
        (f'{P}_hi', f'={P}_d1*{SKM}+{SKM - 1}', GEN),
    ]
    g = lambda body: f'=IF({P}_sel<=0,0,{body})'
    cnt = '+'.join(f'COUNTIFS({crit},{key},">"&{P}_lo,{key},"<="&{P}_hi)' for _, key, crit in spec['sources'])
    items += [
        (f'{P}_o', g(f'ROUND({spec["open"]},2)'), MONEY),
        (f'{P}_p', g(f'ROUND({spec["plus"]},2)'), MONEY),
        (f'{P}_m', g(f'ROUND({spec["minus"]},2)'), MONEY),
        (f'{P}_c', f'=ROUND({P}_o+{P}_p-{P}_m,2)', MONEY),
        (f'{P}_n', g(cnt), INT),
        (f'{P}_nn', f'=MIN({P}_n,{cap})', INT),
        (f'{P}_end', f'={LINE0}+{P}_nn+{4 if spec["sign"] else 1}', INT),
    ] + spec.get('extra', [])
    hid0 = CI(spec['hid'])
    lab_c, val_c = CL(hid0), CL(hid0 + 1)
    hidden_names(ws, items, lab_c, val_c, row0=3)
    ROWS[f'st_{P}'] = {name: 3 + i for i, (name, _, _) in enumerate(items)}
    ROWS[f'st_{P}_valc'] = val_c
    # row 4: status
    ws.merge_cells(f'A4:{last}4')
    c_ = plain(ws, 4, 'A', '=' + spec['status'])
    c_.border = Border()
    cf_bad(ws, 'A4', 'OR(LEFT($A$4,1)="✘",LEFT($A$4,1)="⚠")')
    # rows 5..10: the printed head
    ws.merge_cells(f'A5:{last}5')
    c_ = ws.cell(5, 1, '=' + spec['head_title'])
    c_.font, c_.alignment = F_BIG_TITLE, A_CENTER
    ws.row_dimensions[5].height = 30
    split = spec.get('split', 'F')
    ws.merge_cells(f'A6:{CL(CI(split) - 1)}6')
    ws.cell(6, 1, '=' + spec['party']).font = F_TOTAL
    ws.merge_cells(f'{split}6:{last}6')
    c_ = ws.cell(6, CI(split), f'="期间："&TEXT({P}_d0,"yyyy年m月d日")&" 至 "&TEXT({P}_d1,"yyyy年m月d日")')
    c_.font, c_.alignment = F_TOTAL, Alignment(horizontal='right', vertical='center')
    for label, f, a, b, fm in spec['boxes']:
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
    for rr, txt in ((9, spec.get('line9')), (10, spec.get('line10'))):
        ws.merge_cells(f'A{rr}:{last}{rr}')
        if txt:
            c_ = ws.cell(rr, 1, txt)
            c_.font, c_.alignment = (F_PLAIN, A_WRAP) if txt.startswith('=') else (F_NOTE, A_WRAP)
    # row 11: the grid header
    for colx, w_, fm, hdr, _ in spec['cols']:
        head(ws, LINE0 - 1, colx, hdr)
        ws.column_dimensions[colx].width = w_
    ws.row_dimensions[LINE0 - 1].height = 32
    # ---- the chain (hidden): line j at row LINE0 + j (row LINE0 is 上期结转)
    nsrc = len(spec['sources'])
    keys = [f'q{q}' for q in range(nsrc)] + ['key', 'src', 'row', 'date'] + list(spec['fields'])
    B = {k: CL(hid0 + 3 + j) for j, k in enumerate(keys)}
    for j in range(1, cap + 1):
        rr = LINE0 + j
        b = lambda k: f'{B[k]}{rr}'
        above = f'{B["key"]}{rr - 1}'
        prev = f'{P}_lo' if j == 1 else above
        for q, (src, key, crit) in enumerate(spec['sources']):
            mf = f'_xlfn.MINIFS({key},{crit},{key},">"&{prev},{key},"<="&{P}_hi)'
            helper(ws, rr, B[f'q{q}'], f'={mf}' if j == 1 else f'=IF({above}=0,0,{mf})', GEN)
        qs = [b(f'q{q}') for q in range(nsrc)]
        helper(ws, rr, B['key'], f'=IF(MAX({",".join(qs)})=0,0,MIN({",".join(f"IF({q_}>0,{q_},{BIG})" for q_ in qs)}))', GEN)
        helper(ws, rr, B['src'], f'=IF({b("key")}=0,0,INT(MOD({b("key")},{SKM})/10000)+1)', INT)
        helper(ws, rr, B['row'], f'=IF({b("key")}=0,0,MOD({b("key")},10000))', INT)
        helper(ws, rr, B['date'], f'=IF({b("key")}=0,"",INT({b("key")}/{SKM}))', DATE)
        for fld, opts in spec['fields'].items():
            ch = ','.join(opts.get(code, '""').replace('{i}', b('row')) for code in range(1, 5))
            helper(ws, rr, B[fld], f'=IF({b("key")}=0,"",CHOOSE({b("src")},{ch}))', None)
    # ---- the visible grid
    n_grid = cap + (6 if spec['sign'] else 2)
    end = LINE0 + n_grid - 1
    hseg, hj = CL(hid0 + 2), CL(hid0 + 3 + len(keys))
    for k in range(1, n_grid + 1):
        rr = LINE0 + k - 1
        nn = f'{P}_nn'
        seg_f = f'IF({k}=1,1,IF({k}<=1+{nn},2,IF({k}=2+{nn},3,' + (f'IF({k}=4+{nn},5,IF({k}=5+{nn},6,0))' if spec['sign'] else '0') + ')))'
        helper(ws, rr, hseg, f'={seg_f}', INT)
        seg = f'${hseg}{rr}'
        for colx, w_, fm, hdr, what in spec['cols']:
            if callable(what):
                opts = what(rr, seg, B)
            else:
                opts = what
            c_ = ws.cell(rr, CI(colx), f'=IF({seg}=0,"",CHOOSE({seg},{",".join(opts)}))')
            c_.font = F_PLAIN
            if fm:
                c_.number_format = fm
    ws.column_dimensions[hseg].hidden = True
    rng_ = f'A{LINE0}:{last}{end}'
    sc = f'${hseg}{LINE0}'
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'OR({sc}=1,{sc}=2)'], border=BORDER))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'{sc}=3'], border=BORDER, fill=FILL_TOTAL, font=Font(bold=True)))
    for h in [lab_c, val_c] + list(B.values()):
        ws.column_dimensions[h].hidden = True
    ws.column_dimensions[CL(hid0 - 1)].width = 2
    ws.freeze_panes = f'A{LINE0}'
    landscape(ws)
    ws.print_options.horizontalCentered = True
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    t = ws.title
    PRINT[t] = f"'{t}'!$A$5:INDEX('{t}'!${last}$1:${last}${end},'{t}'!${val_c}${ROWS[f'st_{P}'][f'{P}_end']})"
    ROWS[f'st_{P}_grid'] = dict(line0=LINE0, end=end, seg=hseg, B=B, cap=cap)
    return B


def seg_cols(opening, line, total_, blank='""', sig=None, date_=None):
    """the CHOOSE list of one visible column: 1 上期结转, 2 a line, 3 本期合计, [4 blank, 5 signature, 6 date]"""
    out = [opening, line, total_]
    if sig is not None:
        out += [blank, sig, date_]
    return out


# ===================================================================================== 账户明细
def build_zm(ws, r):
    P = 'zm'
    z = r.zj
    a = f'{P}_sel'
    acct_name = lambda e: f'IF({e}<=0,"",INDEX(lb_acc_all,{e})&"")'
    sel_items = [
        (f'{P}_sel', (f'=IF(TRIM($B$3&"")="",IFERROR(MATCH(1,zm_has,0),1),IFERROR(MATCH({esc_(tr_("$B$3"))},lb_acc_all,0),-1))'), INT),
        (f'{P}_d0', f'=IF(ISNUMBER($E$3),INT($E$3),月初前+1)', DATE),
        (f'{P}_d1', f'=IF(ISNUMBER($G$3),INT($G$3),月末)', DATE),
        (f'{P}_name', f'=IF({a}<=0,"",INDEX(lb_acc_all,{a})&"")', None),
        (f'{P}_host', f'=IF({a}>{HOFF},{a}-{HOFF},0)', INT),
    ]
    other = (f'IF(INDEX({z("acct_i")},{{i}})={a},IF(INDEX({z("peer_i")},{{i}})>0,{acct_name("INDEX(" + z("peer_i") + ",{i})")},'
             f'IF(INDEX({z("unit")},{{i}})&""<>"",INDEX({z("unit")},{{i}})&"",INDEX({z("cat")},{{i}})&"")),{acct_name("INDEX(" + z("acct_i") + ",{i})")})')
    sgn = f'IF(INDEX({z("acct_i")},{{i}})={a},1,-1)*INDEX({z("net")},{{i}})'
    fields = {
        'no': {2: f'INDEX({z("no")},{{i}})&""'},
        'payer': {2: f'IF({sgn}>0,{other},{P}_name)'},
        'payee': {2: f'IF({sgn}>0,{P}_name,{other})'},
        'memo': {2: f'INDEX({z("memo")},{{i}})&""'},
        'site': {2: f'INDEX({z("site")},{{i}})&""'},
        'cat': {2: f'INDEX({z("cat")},{{i}})&""'},
        'inc': {2: f'IF({sgn}>0,{sgn},"")'},
        'out': {2: f'IF({sgn}<0,-{sgn},"")'},
        'note': {2: f'INDEX({z("note")},{{i}})&""'},
    }
    acc_open = f'INDEX(lb_acc_open,{a})'
    before = lambda rg: f'{rg},"<"&{P}_d0'
    inper = lambda rg: f'{rg},">="&{P}_d0,{rg},"<="&{P}_d1'
    spec = dict(
        title='账户明细（选一个账户或者挂靠单位，逐笔列出收支和余额）', last='L', cap=400, sign=False, hid='O',
        note=('黄格选账户（下拉：自己的账户、挂靠单位都可以；空着＝第一个有收支的账户）和起止日期（空着＝首页那个月）。选挂靠单位就是它的流水帐（以前的「挂靠A单位流水帐」）：'
              '业主付给它的、我们打给它的记收入（代收金额），它替我们付的、扣的管理费税费、转回给我们的记支出；上面另外列出按开票应扣的管理费税费、已扣、还欠我们的。'),
        pickers=[('B', '账户', 'lb_acc', None), ('E', '起始日（空＝首页的月初）', None, DATE_CN), ('G', '截止日', None, DATE_CN)],
        sel_items=sel_items,
        sources=[(2, z('zkey'), f'{z("acct_i")},{a}'), (2, z('zkey'), f'{z("peer_i")},{a}')],
        fields=fields,
        open=(f'N({acc_open})+SUMIFS({z("net")},{z("acct_i")},{a},{before(z("date_u"))})-SUMIFS({z("net")},{z("peer_i")},{a},{before(z("date_u"))})'),
        plus=(f'SUMIFS({z("net")},{z("acct_i")},{a},{z("net")},">0",{inper(z("date_u"))})'
              f'-SUMIFS({z("net")},{z("peer_i")},{a},{z("net")},"<0",{inper(z("date_u"))})'),
        minus=(f'-SUMIFS({z("net")},{z("acct_i")},{a},{z("net")},"<0",{inper(z("date_u"))})'
               f'+SUMIFS({z("net")},{z("peer_i")},{a},{z("net")},">0",{inper(z("date_u"))})'),
        extra=[(f'{P}_fee', f'=IF(zm_host=0,0,ROUND(SUMIFS({r.xx("fee")},{r.xx("ch")},zm_host,{r.xx("use")},1,{upto(r.xx("date_u"), P + "_d1")})'
                          f'+SUMIFS({r.wt("e_fee")},{r.wt("ch")},zm_host,{upto(r.wt("date_u"), P + "_d1")}),2))', MONEY),
               (f'{P}_ded', f'=IF(zm_host=0,0,ROUND(-SUMIFS({z("net")},{z("cls")},5,{z("gh")},zm_host,{upto(z("date_u"), P + "_d1")}),2))', MONEY),
               (f'{P}_undue', f'=ROUND({P}_fee-{P}_ded,2)', MONEY),
               (f'{P}_net', f'=ROUND({P}_c-{P}_undue,2)', MONEY)],
        status=(f'IF({a}=-1,"✘ 选的账户不在【基础资料】的账户表、也不是挂靠单位",IF({P}_d0>{P}_d1,"✘ 起始日比截止日晚",IF({P}_n>{400},'
                f'"⚠ 这段期间笔数太多，只列了前 400 笔（合计、余额是对的）：把期间缩短",IF(TRIM($B$3&"")="","（账户空着：先显示第一个有收支的账户，在 B3 下拉选别的）",""))))'),
        head_title=f'公司名&"　"&IF(zm_host>0,{P}_name&" 流水帐","账户明细")',
        party=f'"账户："&{P}_name&IF(zm_host>0,"（挂靠单位，代收代付）","")',
        boxes=[('期初余额', f'{P}_o', 'A', 'C', MONEY), ('本期收入', f'{P}_p', 'D', 'E', MONEY), ('本期支出', f'{P}_m', 'F', 'H', MONEY),
               ('期末余额', f'{P}_c', 'I', 'J', MONEY), ('（挂靠单位）还欠我们', f'IF(zm_host>0,{P}_net,"")', 'K', 'L', MONEY)],
        line9=(f'=IF(zm_host=0,"",'
               f'"挂靠单位：按开票应扣管理费税费 "&{money_text(P + "_fee")}&"，已扣 "&{money_text(P + "_ded")}&"，应扣未扣 "&{money_text(P + "_undue")}'
               f'&"；还欠我们＝期末余额－应扣未扣＝"&{money_text(P + "_net")}&"（都算到截止日）")'),
        line10='收入＝钱进这个账户（挂靠单位＝替我们代收的），支出＝钱出去；内部转账两边的账户都列。',
    )
    cols = [('A', 6, INT, '序号', ['""', 'J', '""']),
            ('B', 12, 'yyyy-mm-dd', '日期', ['"上期结转"', 'X:date', '"本期合计"']),
            ('C', 8, None, '编号', ['""', 'X:no', '""']),
            ('D', 18, None, '付款方', ['""', 'X:payer', '""']),
            ('E', 18, None, '收款方', ['""', 'X:payee', '""']),
            ('F', 26, None, '摘要', [f'"（"&TEXT({P}_d0,"yyyy年m月d日")&" 以前）"', 'X:memo', '""']),
            ('G', 12, None, '工地', ['""', 'X:site', '""']),
            ('H', 12, None, '收支类别', ['""', 'X:cat', '""']),
            ('I', 13, MONEY, '收入\n（代收金额）', ['""', 'X:inc', f'{P}_p']),
            ('J', 13, MONEY, '支出', ['""', 'X:out', f'{P}_m']),
            ('K', 14, MONEY, '余额', [f'{P}_o', 'BAL', f'{P}_c']),
            ('L', 14, None, '备注', ['""', 'X:note', '""'])]
    _finish(ws, r, P, spec, cols, fields, 'I', 'J', 'K')


def _finish(ws, r, P, spec, cols, fields, plus_c, minus_c, bal_c):
    """turn the cols spec ('X:field' = the chain value of the line, 'J' = line number, 'BAL' = running balance) into CHOOSE lists"""
    def mk(colx, opts):
        def f(rr, seg, B):
            out = []
            for o in opts:
                if o.startswith('X:'):
                    out.append(f'{B[o[2:]]}{rr}')
                elif o == 'J':
                    out.append(f'ROW()-{LINE0}')
                elif o == 'BAL':
                    out.append(f'ROUND(N({bal_c}{rr - 1})+N({plus_c}{rr})-N({minus_c}{rr}),2)')
                else:
                    out.append(o)
            return out
        return f
    full = []
    for colx, w_, fm, hdr, opts in cols:
        if spec['sign'] and len(opts) == 3:
            opts = opts + spec['sig_cols'].get(colx, ['""', '""', '""'])
        full.append((colx, w_, fm, hdr, mk(colx, opts)))
    fields_date = dict(fields)
    spec = dict(spec, cols=full, fields=fields_date)
    build(ws, r, P, spec)


# ===================================================================================== 供应商对账单
def build_dz(ws, r):
    P = 'dz'
    y, z, w = r.yf, r.zj, r.wt
    u = f'{P}_sel'
    s2 = f'{P}_site'
    sc = lambda rg: f'{rg},IF({s2}=0,">=0",{s2})'
    sel_items = [
        (f'{P}_sel', (f'=IF(TRIM($B$3&"")="",IFERROR(MATCH(1,dd_act_ap,0),0),IFERROR(MATCH({esc_(tr_("$B$3"))},dd_name,0),-1))'), INT),
        (f'{P}_site', f'=IF(TRIM($E$3&"")="",0,IFERROR(MATCH({esc_(tr_("$E$3"))},sd_name,0),-1))', INT),
        (f'{P}_d0', f'=IF(ISNUMBER($H$3),INT($H$3),开账日期)', DATE),
        (f'{P}_d1', f'=IF(ISNUMBER($J$3),INT($J$3),月末)', DATE),
        (f'{P}_name', f'=IF({u}<=0,"",INDEX(dd_name,{u}))', None),
        (f'{P}_iname', f'=IF({u}<=0,"",TRIM(INDEX({r.dw("nm_u")},{u})&""))', None),
        (f'{P}_sname', f'=IF({s2}<=0,"",INDEX(sd_name,{s2}))', None),
    ]
    acct = f'INDEX(lb_acc_all,MAX(1,INDEX({z("acct_i")},{{i}})))&""'
    fields = {
        'site': {1: f'INDEX({y("site")},{{i}})&""', 2: f'INDEX({z("site")},{{i}})&""', 3: f'INDEX({w("site")},{{i}})&""'},
        'ref': {1: f'IF(INDEX({y("dzno")},{{i}})&""<>"",INDEX({y("dzno")},{{i}})&"",INDEX({y("ht")},{{i}})&"")', 2: f'INDEX({z("ht")},{{i}})&""',
                3: f'INDEX({w("ht")},{{i}})&""'},
        'desc': {1: f'INDEX({y("cost")},{{i}})&IF(INDEX({y("content")},{{i}})&""="","","："&INDEX({y("content")},{{i}}))',
                 2: f'IF(INDEX({z("net")},{{i}})>0,"退款","付款")&IF(INDEX({z("memo")},{{i}})&""="","","："&INDEX({z("memo")},{{i}}))',
                 3: f'INDEX({w("typ")},{{i}})&IF(INDEX({w("note")},{{i}})&""="","","："&INDEX({w("note")},{{i}}))'},
        'qty': {1: val(y('qty'), '{i}')}, 'price': {1: val(y('price'), '{i}')},
        'plus': {1: f'INDEX({y("amt_u")},{{i}})'},
        'minus': {2: f'-INDEX({z("net")},{{i}})', 3: f'-INDEX({w("e_ap")},{{i}})'},
        'note': {1: f'INDEX({y("note")},{{i}})&""',
                 2: f'IF(INDEX({z("acct_i")},{{i}})>{HOFF},"挂靠单位付："&{acct},"我们付："&{acct})',
                 3: f'IF(INDEX({w("tc")},{{i}})=1,"业主代付","")'},
    }
    before = lambda rg: f'{rg},"<"&{P}_d0'
    inper = lambda rg: f'{rg},">="&{P}_d0,{rg},"<="&{P}_d1'
    spec = dict(
        title='供应商对账单（供应商、班组：应付、付款，打印给对方核对）', last='K', cap=300, sign=True, hid='N',
        note=('黄格选往来单位（下拉；空着＝有应付的第一个）、工地（空着＝所有工地）和起止日期（空着＝开账日到首页那个月底）。列出这段期间登的应付（应付登记）、'
              '付给他的钱（我们付的、挂靠单位替我们付的）、业主代付的和抵扣的，右边是记到这一行还欠他的（负数＝预付）。选了工地的，开账时的期初应付不算'
              '（期初不分工地）。直接打印：只打第 5 行以下用到的行。'),
        pickers=[('B', '单位', 'lb_unit', None), ('E', '工地（空＝全部）', 'lb_site', None), ('H', '起始日', None, DATE_CN),
                 ('J', '截止日', None, DATE_CN)],
        sel_items=sel_items,
        sources=[(1, y('ykey'), f'{y("u_i")},{u},{sc(y("s_i"))}'), (2, z('zkey'), f'{z("cls")},2,{z("u_i")},{u},{sc(z("s_i"))}'),
                 (3, w('wkey'), f'{w("u_i")},{u},{w("e_ap")},"<>0",{sc(w("s_i"))}')],
        fields=fields,
        open=(f'IF({s2}=0,INDEX(dd_ap0,{u}),0)+SUMIFS({y("amt_u")},{y("u_i")},{u},{sc(y("s_i"))},{before(y("date_u"))})'
              f'+SUMIFS({z("net")},{z("cls")},2,{z("u_i")},{u},{sc(z("s_i"))},{before(z("date_u"))})'
              f'+SUMIFS({w("e_ap")},{w("u_i")},{u},{sc(w("s_i"))},{before(w("date_u"))})'),
        plus=f'SUMIFS({y("amt_u")},{y("u_i")},{u},{sc(y("s_i"))},{inper(y("date_u"))})',
        minus=(f'-SUMIFS({z("net")},{z("cls")},2,{z("u_i")},{u},{sc(z("s_i"))},{inper(z("date_u"))})'
               f'-SUMIFS({w("e_ap")},{w("u_i")},{u},{sc(w("s_i"))},{inper(w("date_u"))})'),
        extra=[(f'{P}_inv', f'=IF({u}<=0,0,ROUND(SUMIFS({r.jx("total")},{r.jx("u_i")},{u},{r.jx("use")},1,{sc(r.jx("s_i"))},{inper(r.jx("date_u"))}),2))', MONEY)],
        status=(f'IF({u}=-1,"✘ 选的单位不在【往来单位】表",IF({s2}=-1,"✘ 选的工地不在【工地】表",IF({u}=0,"（还没有应付：先在录入本登应付登记）",'
                f'IF({P}_d0>{P}_d1,"✘ 起始日比截止日晚",IF({P}_n>300,"⚠ 这段期间笔数太多，只列了前 300 笔（合计、余额是对的）：把期间缩短，分几张打",'
                f'IF(TRIM($B$3&"")="","（单位空着：先显示有应付的第一个，在 B3 下拉选别的）",""))))))'),
        head_title='公司名&"　对账单"',
        party=f'"单位："&{P}_name&IF(AND({P}_iname<>"",{P}_iname<>{P}_name),"（"&{P}_iname&"）","")&IF({P}_sname<>"","　工地："&{P}_sname,"")',
        boxes=[('上期结转（期初未付）', f'{P}_o', 'A', 'C', MONEY), ('本期应付', f'{P}_p', 'D', 'E', MONEY), ('本期已付（含抵扣）', f'{P}_m', 'F', 'G', MONEY),
               ('期末未付', f'{P}_c', 'H', 'I', MONEY), ('期末未付（大写）', f'IF({P}_c<0,"（预付）","")&{upper(P + "_c")}', 'J', 'K', None)],
        line9=f'=IF({u}<=0,"","本期收到他的发票 "&{money_text(P + "_inv")}&"（进项发票，价税合计）")',
        line10='请核对：同一天先列应付、再列付款；有不对的地方请告诉我们。',
        sig_cols={'B': ['""', '"单位签章："', '"日期："'], 'H': ['""', '"本公司签章："', '"日期："']},
    )
    cols = [('A', 6, INT, '序号', ['""', 'J', '""']),
            ('B', 12, 'yyyy-mm-dd', '日期', ['"上期结转"', 'X:date', '"本期合计"']),
            ('C', 12, None, '工地', ['""', 'X:site', '""']),
            ('D', 14, None, '对账单号／合同', ['""', 'X:ref', '""']),
            ('E', 28, None, '内容／摘要', [f'"（"&TEXT({P}_d0,"yyyy年m月d日")&" 以前）"', 'X:desc', '""']),
            ('F', 8, QTY, '数量', ['""', 'X:qty', '""']),
            ('G', 10, NUM4, '单价', ['""', 'X:price', '""']),
            ('H', 13, MONEY, '应付金额', ['""', 'X:plus', f'{P}_p']),
            ('I', 13, MONEY, '付款／抵扣', ['""', 'X:minus', f'{P}_m']),
            ('J', 14, MONEY, '未付余额', [f'{P}_o', 'BAL', f'{P}_c']),
            ('K', 26, None, '备注', ['""', 'X:note', '""'])]
    _finish(ws, r, P, spec, cols, fields, 'H', 'I', 'J')


# ===================================================================================== 工地成本明细
def build_gc(ws, r):
    P = 'gc'
    y, z, w, x = r.yf, r.zj, r.wt, r.xx
    s = f'{P}_sel'
    k = f'{P}_k'
    kc = lambda rg: f'{rg},IF({k}=0,">=0",IF({k}={NK + 1},-1,{k}))'       # 成本分类 filter of the cost rows
    fc = f'IF(OR({k}=0,{k}={NK + 1}),1,-1)'                                 # the fee rows only when 全部 or 管理费、税费
    sel_items = [
        (f'{P}_sel', f'=IF(TRIM($B$3&"")="",IFERROR(MATCH(1,sd_act,0),0),IFERROR(MATCH({esc_(tr_("$B$3"))},sd_name,0),-1))', INT),
        (f'{P}_k', (f'=IF(TRIM($E$3&"")="",0,IF(TRIM($E$3&"")="管理费、税费",{NK + 1},IFERROR(MATCH({esc_(tr_("$E$3"))},lb_kc_all,0),-1)))'), INT),
        (f'{P}_d0', f'=IF(ISNUMBER($H$3),INT($H$3),月初前+1)', DATE),
        (f'{P}_d1', f'=IF(ISNUMBER($J$3),INT($J$3),月末)', DATE),
        (f'{P}_name', f'=IF({s}<=0,"",INDEX(sd_name,{s}))', None),
    ]
    acct = f'INDEX(lb_acc_all,MAX(1,INDEX({z("acct_i")},{{i}})))&""'
    fields = {
        'srcn': {1: '"应付登记"', 2: f'"资金台帐（"&{acct}&"付）"', 3: f'"往来调整（"&INDEX({w("typ")},{{i}})&"）"', 4: '"销项发票（按开票额算）"'},
        'cost': {1: f'INDEX({y("cost")},{{i}})&""', 2: f'INDEX({z("cost")},{{i}})&""',
                 3: f'IF(INDEX({w("tc")},{{i}})=2,"管理费、税费",INDEX({w("cost")},{{i}})&"")', 4: '"管理费、税费"'},
        'party': {1: f'INDEX({y("unit")},{{i}})&""', 2: f'INDEX({z("unit")},{{i}})&""', 3: f'INDEX({w("unit")},{{i}})&""',
                  4: f'INDEX({x("host")},{{i}})&""'},
        'ht': {1: f'INDEX({y("ht")},{{i}})&""', 2: f'INDEX({z("ht")},{{i}})&""', 3: f'INDEX({w("ht")},{{i}})&""', 4: f'INDEX({x("ht")},{{i}})&""'},
        'desc': {1: f'INDEX({y("content")},{{i}})&""', 2: f'INDEX({z("memo")},{{i}})&""',
                 3: f'IF(INDEX({w("tc")},{{i}})=2,INDEX({w("fx")},{{i}})&"","")&IF(INDEX({w("note")},{{i}})&""="","",IF(INDEX({w("tc")},{{i}})=2,"：","")&INDEX({w("note")},{{i}}))',
                 4: f'"发票 "&MID(INDEX({x("no")},{{i}}),2,30)&"，开票 "&TEXT(INDEX({x("total")},{{i}}),"#,##0.00")'},
        'amt': {1: f'INDEX({y("amt_u")},{{i}})', 2: f'-INDEX({z("net")},{{i}})', 3: f'INDEX({w("e_cost")},{{i}})+INDEX({w("e_fee")},{{i}})',
                4: f'N(INDEX({x("fee")},{{i}}))'},
    }
    inper = lambda rg: f'{rg},">="&{P}_d0,{rg},"<="&{P}_d1'
    before = lambda rg: f'{rg},"<"&{P}_d0'
    tot = lambda p: (f'SUMIFS({y("amt_u")},{y("s_i")},{s},{kc(y("k_i"))},{p(y("date_u"))})'
                     f'-SUMIFS({z("net")},{z("cls")},3,{z("s_i")},{s},{kc(z("k_i"))},{p(z("date_u"))})'
                     f'+SUMIFS({w("e_cost")},{w("s_i")},{s},{kc(w("k_i"))},{p(w("date_u"))})'
                     f'+IF({fc}=1,SUMIFS({x("fee")},{x("s_i")},{s},{x("use")},1,{p(x("date_u"))})+SUMIFS({w("e_fee")},{w("s_i")},{s},{p(w("date_u"))}),0)')
    spec = dict(
        title='工地成本明细（选工地和日期，逐笔列出每一笔成本费用）', last='I', cap=400, sign=False, hid='L',
        note=('黄格选工地（下拉；空着＝第一个工地）、成本分类（空着＝全部；选「管理费、税费」＝挂靠单位按开票额算的）和起止日期（空着＝首页那个月）。'
              '列出应付登记的、资金台帐直接付的工地费用、往来调整的（业主代付、借款抵扣、挂靠费税调整）和每张销项发票按开票额算的管理费税费。'),
        pickers=[('B', '工地', 'lb_site', None), ('E', '成本分类（空＝全部）', 'lb_cost', None), ('H', '起始日', None, DATE_CN),
                 ('J', '截止日', None, DATE_CN)],
        sel_items=sel_items,
        sources=[(1, y('ykey'), f'{y("s_i")},{s},{kc(y("k_i"))}'), (2, z('zkey'), f'{z("cls")},3,{z("s_i")},{s},{kc(z("k_i"))}'),
                 (3, w('wkey'), f'{w("s_i")},{s},{w("e_cost")},"<>0",{kc(w("k_i"))}'),
                 (3, w('wkey'), f'{w("s_i")},{s},{w("e_fee")},"<>0",{w("tc")},IF({fc}=1,2,-1)'),
                 (4, x('xkey'), f'{x("s_i")},{s},{x("use")},{fc}')],
        fields=fields,
        open=tot(before), plus=tot(inper), minus='0',
        extra=[],
        status=(f'IF({s}=-1,"✘ 选的工地不在【工地】表",IF({k}=-1,"✘ 选的成本分类不在【基础资料】的成本分类表",IF({s}=0,"（还没有工地：先在录入本【工地】加）",'
                f'IF({P}_d0>{P}_d1,"✘ 起始日比截止日晚",IF({P}_n>400,"⚠ 这段期间笔数太多，只列了前 400 笔（合计是对的）：把期间缩短","")))))'),
        head_title=f'"工地成本明细："&{P}_name',
        party=f'"工地："&{P}_name&IF({k}>0,"　成本分类："&IF({k}={NK + 1},"管理费、税费",INDEX(lb_kc_all,{k})),"")',
        split='E',
        boxes=[('起始日以前累计（开账以来）', f'{P}_o', 'A', 'C', MONEY), ('本期成本费用', f'{P}_p', 'D', 'F', MONEY),
               ('累计（开账以来）', f'{P}_c', 'G', 'I', MONEY)],
        line9=None,
        line10='金额是这个工地的成本（负数＝退货、扣款）；管理费、税费＝挂靠单位按开票额算应扣的（每张发票一行）。',
    )
    cols = [('A', 6, INT, '序号', ['""', 'J', '""']),
            ('B', 12, 'yyyy-mm-dd', '日期', ['"以前累计"', 'X:date', '"本期合计"']),
            ('C', 22, None, '来源', ['""', 'X:srcn', '""']),
            ('D', 13, None, '成本分类', ['""', 'X:cost', '""']),
            ('E', 16, None, '往来单位／挂靠单位', ['""', 'X:party', '""']),
            ('F', 13, None, '合同', ['""', 'X:ht', '""']),
            ('G', 44, None, '内容／摘要', [f'"（"&TEXT({P}_d0,"yyyy年m月d日")&" 以前，开账以来）"', 'X:desc', '""']),
            ('H', 14, MONEY, '金额', ['""', 'X:amt', f'{P}_p']),
            ('I', 15, MONEY, '累计', [f'{P}_o', 'CUM', f'{P}_c'])]
    cols = [(a, b, c, d, [o if o != 'CUM' else 'BAL' for o in e]) for a, b, c, d, e in cols]
    _finish(ws, r, P, spec, cols, fields, 'H', 'ZZ', 'I')


# ===================================================================================== 借款明细
def build_jm(ws, r):
    P = 'jm'
    z, w = r.zj, r.wt
    u = f'{P}_sel'
    sel_items = [
        (f'{P}_sel', f'=IF(TRIM($B$3&"")="",IFERROR(MATCH(1,dd_act_ln,0),0),IFERROR(MATCH({esc_(tr_("$B$3"))},dd_name,0),-1))', INT),
        (f'{P}_d0', f'=IF(ISNUMBER($E$3),INT($E$3),开账日期)', DATE),
        (f'{P}_d1', f'=IF(ISNUMBER($G$3),INT($G$3),月末)', DATE),
        (f'{P}_name', f'=IF({u}<=0,"",INDEX(dd_name,{u}))', None),
    ]
    acct = f'INDEX(lb_acc_all,MAX(1,INDEX({z("acct_i")},{{i}})))&""'
    fields = {
        'no': {2: f'INDEX({z("loan")},{{i}})&""', 3: f'INDEX({w("loan")},{{i}})&""'},
        'desc': {2: f'INDEX({z("cat")},{{i}})&IF(INDEX({z("memo")},{{i}})&""="","","："&INDEX({z("memo")},{{i}}))',
                 3: f'INDEX({w("typ")},{{i}})&IF(INDEX({w("note")},{{i}})&""="","","："&INDEX({w("note")},{{i}}))'},
        'plus': {2: f'IF(INDEX({z("net")},{{i}})<0,-INDEX({z("net")},{{i}}),"")', 3: f'IF(INDEX({w("e_ln")},{{i}})>0,INDEX({w("e_ln")},{{i}}),"")'},
        'minus': {2: f'IF(INDEX({z("net")},{{i}})>0,INDEX({z("net")},{{i}}),"")', 3: f'IF(INDEX({w("e_ln")},{{i}})<0,-INDEX({w("e_ln")},{{i}}),"")'},
        'note': {2: acct, 3: '""'},
    }
    before = lambda rg: f'{rg},"<"&{P}_d0'
    inper = lambda rg: f'{rg},">="&{P}_d0,{rg},"<="&{P}_d1'
    zl = lambda p, extra='': f'SUMIFS({z("net")},{z("cls")},">=7",{z("cls")},"<=10",{z("u_i")},{u}{extra},{p(z("date_u"))})'
    spec = dict(
        title='借款明细（选一个人，逐笔列出借出、收回、借入、归还、抵扣，跟以前的「借出」表一样）', last='H', cap=200, sign=False, hid='K',
        note=('黄格选往来单位（下拉；空着＝有借款的第一个）和起止日期（空着＝开账日到首页那个月底）。余额正数＝他欠我们（借给他的），负数＝我们欠他（他借给我们的）。'
              '工资抵扣、收不回来核销的在【往来调整】记。'),
        pickers=[('B', '借款人', 'lb_unit', None), ('E', '起始日', None, DATE_CN), ('G', '截止日', None, DATE_CN)],
        sel_items=sel_items,
        sources=[(2, z('zkey'), f'{z("cls")},">=7",{z("cls")},"<=10",{z("u_i")},{u}'), (3, w('wkey'), f'{w("u_i")},{u},{w("e_ln")},"<>0"')],
        fields=fields,
        open=f'INDEX(dd_ln0,{u})-{zl(before)}+SUMIFS({w("e_ln")},{w("u_i")},{u},{before(w("date_u"))})',
        plus=f'-{zl(inper, "," + z("net") + ",\"<0\"")}+SUMIFS({w("e_ln")},{w("u_i")},{u},{w("e_ln")},">0",{inper(w("date_u"))})',
        minus=f'{zl(inper, "," + z("net") + ",\">0\"")}-SUMIFS({w("e_ln")},{w("u_i")},{u},{w("e_ln")},"<0",{inper(w("date_u"))})',
        extra=[],
        status=(f'IF({u}=-1,"✘ 选的人不在【往来单位】表",IF({u}=0,"（还没有借款）",IF({P}_d0>{P}_d1,"✘ 起始日比截止日晚",IF({P}_n>200,'
                f'"⚠ 笔数太多，只列了前 200 笔（合计、余额是对的）",""))))'),
        head_title=f'公司名&"　借款明细"',
        party=f'"借款人："&{P}_name',
        split='D',
        boxes=[('期初余额', f'{P}_o', 'A', 'B', MONEY), ('本期借出／还给他', f'{P}_p', 'C', 'D', MONEY), ('本期收回／他借给我们', f'{P}_m', 'E', 'F', MONEY),
               ('期末余额（正＝他欠我们）', f'{P}_c', 'G', 'H', MONEY)],
        line9=None, line10=None,
    )
    cols = [('A', 6, INT, '序号', ['""', 'J', '""']),
            ('B', 12, 'yyyy-mm-dd', '日期', ['"上期结转"', 'X:date', '"本期合计"']),
            ('C', 12, None, '借款编号', ['""', 'X:no', '""']),
            ('D', 34, None, '摘要说明', [f'"（"&TEXT({P}_d0,"yyyy年m月d日")&" 以前）"', 'X:desc', '""']),
            ('E', 14, MONEY, '借出／还给他', ['""', 'X:plus', f'{P}_p']),
            ('F', 14, MONEY, '收回／他借给我们', ['""', 'X:minus', f'{P}_m']),
            ('G', 14, MONEY, '欠款余额', [f'{P}_o', 'BAL', f'{P}_c']),
            ('H', 18, None, '账户', ['""', 'X:note', '""'])]
    _finish(ws, r, P, spec, cols, fields, 'E', 'F', 'G')
