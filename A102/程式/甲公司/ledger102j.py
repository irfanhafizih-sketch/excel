"""A102 甲公司 report book: the calculation sheets.
  动账源 (hidden)  — one slot per inventory movement: 原石采购 (one per row; only the first truck of a 加工厂 × 品种 × day group is
                    active and carries the whole day), 委外加工 (7 per row: the input, 6 outputs), 销售明细 (one per row, grouped by day
                    like the purchases), 库存盘点 (one per row). Sort key = date×1E7 + order×1E6 + row: on one day purchases first,
                    then processing (input before its outputs), then sales, then the counts.
  库存流水 (visible) — the movements in that order; moving weighted average per 加工厂 × 品种 with SUMIFS over the rows above
                    (no circular reference). Costs are not rounded, so the pieces always add up.
  库存底稿 — per 加工厂 × 品种: 期初, the movements of the 首页 period, 期末.   月度底稿 — 利润表 lines per month.
  单位底稿 — per 往来单位: 货款 balances, period amounts, overdue buckets, invoices.   销售底稿 — the cost of every sales row.
  对账底稿 / 加工底稿 — sort keys of the lines on 往来对账单 and 加工对账."""
from rbase102j import *

E7, E6 = 10 ** 7, 10 ** 6
DY_COLS = [('src', '来源'), ('srow', '行序'), ('slot', '槽'), ('act', '有效'), ('key', '排序键'), ('rank', '顺序'), ('date', '日期'),
           ('kk', '库存键'), ('typ', '类型'), ('dq0', '数量'), ('inv', '入库金额'), ('w', '产出份额'), ('n', '车数'), ('nout', '没产出')]
DYc = cols_of(DY_COLS)


def build_dy(ws, r):
    C = DYc
    ws['A1'] = ('动账源（隐藏）：每一个进出库动作一个位置（原石采购、销售按加工厂＋品种＋日期合成一个，委外加工每行 1 个投料 6 个产出，盘点每行 1 个），'
                '排序键＝日期×1E7＋先后×1E6＋行（同一天先采购、再加工、再销售、最后盘点）；顺序＝库存流水里的位置')
    ws['A2'] = '动作数'
    last = D0 + DY_N - 1
    ws['B2'] = f'=COUNT({loc(DY, C["rank"], D0, last)})'
    nm('动账数', f"'{DY}'!$B$2")
    for k, h in DY_COLS:
        head(ws, 5, C[k], h, helper=True)
    keyrng = f'${C["key"]}${D0}:${C["key"]}${last}'
    rr = D0

    def emit(f):
        nonlocal rr
        c = lambda k: f'{C[k]}{rr}'
        f.setdefault('w', 0)
        f.setdefault('n', 0)
        f.setdefault('nout', 0)
        f.setdefault('inv', 0)
        f['rank'] = f'=IF({c("act")}=1,COUNTIF({keyrng},"<"&{c("key")})+1,"")'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k == 'w' else '0')
        rr += 1

    for i in range(1, N_CG + 1):
        e = lambda k: r.cell(CG, CGc[k], R0 + i - 1)
        c = lambda k: f'{C[k]}{rr}'
        g = f'N({e("gkey")})'
        emit({'src': 1, 'srow': i, 'slot': 1, 'typ': 1,
              'act': f'=IF(AND(N({e("ok")})=1,N({e("first")})=1),1,0)', 'date': f'=N({e("date_u")})', 'kk': f'=N({e("kk")})',
              'dq0': f'=IF({c("act")}=1,SUMIFS({r.cg("qty_u")},{r.cg("gkey")},{g}),0)',
              'inv': f'=IF({c("act")}=1,SUMIFS({r.cg("cost")},{r.cg("gkey")},{g}),0)',
              'n': f'=IF({c("act")}=1,COUNTIF({r.cg("gkey")},{g}),0)',
              'key': f'=IF({c("act")}=1,{c("date")}*{E7}+{E6}+{i},"")'})
    for j in range(1, N_JG + 1):
        e = lambda k: r.cell(JG, JGc[k], R0 + j - 1)
        for s in range(1, NSLOT + 1):
            c = lambda k: f'{C[k]}{rr}'
            f = {'src': 2, 'srow': j, 'slot': s, 'date': f'=N({e("date_u")})',
                 'key': f'=IF({c("act")}=1,{c("date")}*{E7}+{2 * E6}+{j * 10 + s},"")'}
            if s == 1:
                f.update({'typ': 2, 'act': f'=IF(AND(N({e("ok")})=1,N({e("qin_u")})<>0,N({e("kk_in")})>0),1,0)', 'kk': f'=N({e("kk_in")})',
                          'dq0': f'=IF({c("act")}=1,-N({e("qin_u")}),0)', 'nout': f'=IF(N({e("wsum")})=0,1,0)'})
            else:
                k_ = s - 1
                f.update({'typ': 3,
                          'act': (f'=IF(AND(N({e("ok")})=1,N({e(f"i{k_}")})>0,N({e(f"q{k_}")})<>0,N({e("wsum")})<>0),1,0)'),
                          'kk': f'=N({e("yard_i")})*100+MAX(0,N({e(f"i{k_}")}))',
                          'dq0': f'=IF({c("act")}=1,N({e(f"q{k_}")}),0)',
                          'w': f'=IF({c("act")}=1,N({e(f"wq{k_}")})/N({e("wsum")}),0)'})
            emit(f)
    for k in range(1, N_XS + 1):
        e = lambda kk: r.cell(XS, XSc[kk], R0 + k - 1)
        c = lambda kk: f'{C[kk]}{rr}'
        g = f'N({e("gkey")})'
        emit({'src': 3, 'srow': k, 'slot': 1, 'typ': 4,
              'act': f'=IF(AND(N({e("ok")})=1,N({e("first")})=1),1,0)', 'date': f'=N({e("date_u")})', 'kk': f'=N({e("kk")})',
              'dq0': f'=IF({c("act")}=1,-SUMIFS({r.xs("qty_u")},{r.xs("gkey")},{g}),0)',
              'n': f'=IF({c("act")}=1,COUNTIF({r.xs("gkey")},{g}),0)',
              'key': f'=IF({c("act")}=1,{c("date")}*{E7}+{3 * E6}+{k},"")'})
    for m in range(1, N_PD + 1):
        e = lambda kk: r.cell(PD, PDc[kk], R0 + m - 1)
        c = lambda kk: f'{C[kk]}{rr}'
        emit({'src': 4, 'srow': m, 'slot': 1, 'typ': 5,
              'act': f'=IF(N({e("ok")})=1,1,0)', 'date': f'=N({e("date_u")})', 'kk': f'=N({e("kk")})',
              'dq0': f'=IF({c("act")}=1,N({e("qty")}),0)',
              'key': f'=IF({c("act")}=1,{c("date")}*{E7}+{4 * E6}+{m},"")'})
    assert rr - 1 == last
    for k, _ in DY_COLS:
        nm(f'dy_{k}', loc(DY, C[k], D0, last))


# ===================================================================================== 库存流水
LS_VIS = [('seq', '序'), ('date', '日期'), ('yard', '加工厂'), ('pz', '品种'), ('typ_t', '类型'), ('desc', '说明'), ('qin', '入库（吨）'),
          ('qout', '出库（吨）'), ('dv', '金额\n（出库为负）'), ('price', '单价'), ('qa', '结存（吨）'), ('va', '结存金额'), ('avg', '结存均价'),
          ('tip', '提示')]
LS_HID = [('dr', '动账行'), ('src', '来源'), ('srow', '行序'), ('slot', '槽'), ('kk', '库存键'), ('typ', '类型码'), ('dq0', '数量'),
          ('inv', '入库金额'), ('w', '份额'), ('n', '车数'), ('nout', '没产出'), ('cat', '类别'), ('qb', '之前结存'), ('vb', '之前金额'),
          ('uc', '出库单价'), ('fb', '按进价'), ('dq', '数量变动')]
LSc = cols_of(LS_VIS)
LSc.update(cols_of(LS_HID, start=len(LS_VIS) + 2))


def build_ls(ws, r):
    C = LSc
    last_vis = C['tip']
    title(ws, '库存流水（每个加工厂、每个品种的进出，按日期排；成本按移动加权平均算）', last_vis)
    note(ws, '原石采购（同一天、同一个加工厂、同一个品种的几车合成一行）、委外加工的投料和产出、销售出库（同一天的几车合成一行）、库存盘点，按日期排'
             '（同一天先采购、再加工、再销售、最后盘点）。每个加工厂的每个品种分开算：出库单价＝出库前的结存金额÷结存数量（移动加权平均）；'
             '加工产出＝这一批投料的成本＋加工费，按产出吨数×分摊系数分；盘点＝实盘－账面，按当时的均价调。库存是 0 还出库的，先按最近的进价算'
             '（橙色）；卖得比库存多的红字（先卖后记加工的，把委外加工的日期记早一点）。表头可以筛选。', last_vis, height=58)
    ws.freeze_panes = f'C{D0}'
    for k, h in LS_VIS:
        head(ws, D0 - 1, C[k], h)
    for k, h in LS_HID:
        head(ws, D0 - 1, C[k], h, helper=True)
    ws.row_dimensions[D0 - 1].height = 32
    widths(ws, {'A': 6, 'B': 11, 'C': 10, 'D': 13, 'E': 9, 'F': 24, 'G': 10, 'H': 10, 'I': 13, 'J': 9, 'K': 11, 'L': 13, 'M': 9, 'N': 30})
    for p in range(1, NL + 1):
        rr = D0 + p - 1
        c = lambda k: f'${C[k]}{rr}'
        a = lambda k: f'${C[k]}${D0}:${C[k]}{rr - 1}'
        dr = c('dr')
        g = lambda body: f'=IF({dr}="","",{body})'
        f = {'dr': f'=IF({p}>动账数,"",MATCH({p},dy_rank,0))'}
        for k in ('src', 'srow', 'slot', 'kk', 'typ', 'dq0', 'inv', 'w', 'n', 'nout', 'date'):
            f[k] = g(f'INDEX(dy_{k},{dr})')
        kk, typ = c('kk'), c('typ')
        pzi = f'MOD({kk},100)'
        f['cat'] = g(f'N(INDEX({r.pz("cat_i")},{pzi}))')
        q0 = f'SUMIFS({r.qk("qty_u")},{r.qk("kk")},{kk})'
        v0 = f'SUMIFS({r.qk("amt_u")},{r.qk("kk")},{kk})'
        ref = f'N(INDEX({r.pz("ref")},{pzi}))'
        if p == 1:
            f['qb'] = g(q0)
            f['vb'] = g(v0)
            last_in = f'IF({q0}>0,{v0}/{q0},{ref})'
            inputs = '0'
        else:
            f['qb'] = g(f'{q0}+SUMIFS({a("dq")},{a("kk")},{kk})')
            f['vb'] = g(f'{v0}+SUMIFS({a("dv")},{a("kk")},{kk})')
            last_in = (f'IFERROR(LOOKUP(2,1/(({a("kk")}={kk})*({a("dq")}>0)*({a("dv")}>0)),{a("dv")}/{a("dq")}),'
                       f'IF({q0}>0,{v0}/{q0},{ref}))')
            inputs = f'(-SUMIFS({a("dv")},{a("src")},2,{a("srow")},{c("srow")},{a("slot")},1))'
        qb, vb = c('qb'), c('vb')
        need = f'OR({typ}=2,{typ}=4,{typ}=5)'
        ok_avg = f'AND({qb}>0.0005,{vb}>=0)'
        f['uc'] = g(f'IF({need},IF({ok_avg},{vb}/{qb},{last_in}),"")')
        f['fb'] = g(f'IF({need},IF({ok_avg},0,1),0)')
        f['dq'] = g(f'IF({typ}=5,{c("dq0")}-{qb},{c("dq0")})')
        dq, uc = c('dq'), c('uc')
        f['dv'] = g(f'IF({typ}=1,{c("inv")},IF({typ}=3,({inputs}+N(INDEX({r.jg("fee_net")},{c("srow")})))*{c("w")},{dq}*{uc}))')
        f['qa'] = g(f'{qb}+{dq}')
        f['va'] = g(f'{vb}+{c("dv")}')
        sr, n = c('srow'), c('n')
        grp = lambda who: f'INDEX({r.dw("name")},MAX(1,{who}))&IF({n}>1," 等 "&{n}&" 车","")'
        jno = f'"加工 "&IF(INDEX({r.jg("no")},{sr})&""="","（第"&({sr}+{R0 - 1})&"行）",INDEX({r.jg("no")},{sr})&"")'
        f.update({
            'seq': g(str(p)),
            'yard': g(f'INDEX({r.dw("name")},MAX(1,INT({kk}/100)))&""'),
            'pz': g(f'INDEX({r.pz("name")},MAX(1,{pzi}))&""'),
            'typ_t': g(f'CHOOSE({typ},"{TYP_NAMES[0]}","{TYP_NAMES[1]}","{TYP_NAMES[2]}","{TYP_NAMES[3]}","{TYP_NAMES[4]}")'),
            'desc': g(f'IF({typ}=1,{grp("INDEX(" + r.cg("sup_i") + "," + sr + ")")},IF({typ}=4,{grp("INDEX(" + r.xs("cus_i") + "," + sr + ")")},'
                      f'IF({typ}=5,"账面 "&TEXT({qb},"0.00")&" 吨，实盘 "&TEXT({c("dq0")},"0.00")&" 吨",{jno})))'),
            'qin': g(f'IF({dq}>0,{dq},"")'),
            'qout': g(f'IF({dq}<0,-{dq},"")'),
            'price': g(f'IF({dq}=0,"",ABS({c("dv")}/{dq}))'),
            'avg': g(f'IF({c("qa")}>0.0005,{c("va")}/{c("qa")},"")'),
            'tip': g(f'IF(AND({dq}<0,{qb}+{dq}<-0.0005),"负库存：出库前只有 "&TEXT({qb},"0.00")&" 吨",'
                     f'IF({c("fb")}=1,"注意：库存是 0，按最近的进价算",""))'),
        })
        vis = dict(LS_VIS)
        fm = {'date': DATE, 'qin': TONF, 'qout': TONF, 'dv': MONEY, 'price': UNIT, 'qa': TONF, 'va': MONEY, 'avg': UNIT, 'seq': INT}
        for k, v in f.items():
            if k in vis:
                plain(ws, rr, C[k], v, fm.get(k))
            else:
                helper(ws, rr, C[k], v)
    last = D0 + NL - 1
    cf_bad(ws, f'{last_vis}{D0}:{last_vis}{last}', f'LEFT(${last_vis}{D0},3)="负库存"')
    cf_remind(ws, f'{last_vis}{D0}:{last_vis}{last}', f'LEFT(${last_vis}{D0},2)="注意"')
    for k, _ in LS_HID:
        ws.column_dimensions[C[k]].hidden = True
    for k in ('date', 'kk', 'typ', 'dq', 'dv', 'cat', 'uc', 'nout', 'src', 'srow', 'qa', 'va', 'tip'):
        nm(f'ls_{k}', loc(LS, C[k], D0, last))
    ws.auto_filter.ref = f'A{D0 - 1}:{last_vis}{last}'
    landscape(ws)
    ws.print_title_rows = f'{D0 - 1}:{D0 - 1}'
    helper(ws, 2, C['dr'], f'={D0 - 1}+MAX(1,MIN({NL},动账数))', INT)
    PRINT[LS] = f"'{LS}'!$A$1:INDEX('{LS}'!${last_vis}$1:${last_vis}${last},'{LS}'!${C['dr']}$2)"
    ROWS['ls'] = dict(first=D0, cols=C)


# ===================================================================================== 库存底稿
KD_COLS = ([('yk', '加工厂号'), ('pz', '品种序'), ('yard_i', '加工厂序'), ('kk', '库存键'), ('yname', '加工厂'), ('pname', '品种'), ('cat', '类别'),
            ('q0', '开账数量'), ('v0', '开账金额'), ('qo', '期初数量'), ('vo', '期初金额')] +
           [(f'{a}{t}', f'{TYP_NAMES[t - 1]}{"数量" if a == "q" else "金额"}') for t in range(1, 6) for a in 'qv'] +
           [('qc', '期末数量'), ('vc', '期末金额'), ('avg', '均价'), ('act', '列'), ('kr', '累计原石'), ('kf', '累计成品')])
KDc = cols_of(KD_COLS)


def build_kd(ws, r):
    C = KDc
    ws['A1'] = f'库存底稿（隐藏）：前 {N_YD} 个加工厂 × 每个品种一行：首页期间的期初、采购入库、加工投料、加工产出、销售出库、盘点、期末（数量、金额）'
    for k, h in KD_COLS:
        head(ws, 5, C[k], h, helper=True)
    rr = D0
    for yk in range(1, N_YD + 1):
        for pz in range(1, N_PZ + 1):
            c = lambda k: f'{C[k]}{rr}'
            kk = c('kk')
            prev = lambda k: '0' if rr == D0 else f'{C[k]}{rr - 1}'
            f = {'yk': yk, 'pz': pz,
                 'yard_i': f'=IFERROR(MATCH({yk},{r.dw("kj")},0),0)',
                 'kk': f'=IF({c("yard_i")}>0,{c("yard_i")}*100+{pz},0)',
                 'yname': f'=IF({c("yard_i")}=0,"",INDEX({r.dw("name")},{c("yard_i")})&"")',
                 'pname': f'=INDEX({r.pz("name")},{pz})&""',
                 'cat': f'=N(INDEX({r.pz("cat_i")},{pz}))',
                 'q0': f'=IF({kk}=0,0,SUMIFS({r.qk("qty_u")},{r.qk("kk")},{kk}))',
                 'v0': f'=IF({kk}=0,0,SUMIFS({r.qk("amt_u")},{r.qk("kk")},{kk}))'}
            on = f'AND({kk}>0,{c("pname")}<>"")'
            f['qo'] = f'=IF({on},{c("q0")}+SUMIFS(ls_dq,ls_kk,{kk},{before("ls_date", "起日")}),0)'
            f['vo'] = f'=IF({on},{c("v0")}+SUMIFS(ls_dv,ls_kk,{kk},{before("ls_date", "起日")}),0)'
            for t in range(1, 6):
                f[f'q{t}'] = f'=IF({on},SUMIFS(ls_dq,ls_kk,{kk},ls_typ,{t},{per("ls_date")}),0)'
                f[f'v{t}'] = f'=IF({on},SUMIFS(ls_dv,ls_kk,{kk},ls_typ,{t},{per("ls_date")}),0)'
            f['qc'] = f'={c("qo")}+' + '+'.join(c(f'q{t}') for t in range(1, 6))
            f['vc'] = f'={c("vo")}+' + '+'.join(c(f'v{t}') for t in range(1, 6))
            f['avg'] = f'=IF({c("qc")}>0.0005,{c("vc")}/{c("qc")},"")'
            moved = ','.join([f'ABS({c("qo")})>0.0005', f'ABS({c("vo")})>0.005'] +
                             [f'ABS({c(f"q{t}")})>0.0005' for t in range(1, 6)] + [f'ABS({c(f"v{t}")})>0.005' for t in range(1, 6)])
            f['act'] = f'=IF(AND({on},{c("cat")}>0,OR({moved})),1,0)'
            f['kr'] = f'={prev("kr")}+IF(AND({c("act")}=1,{c("cat")}=1),1,0)'
            f['kf'] = f'={prev("kf")}+IF(AND({c("act")}=1,{c("cat")}=2),1,0)'
            for k, v in f.items():
                helper(ws, rr, C[k], v, None if k in ('yname', 'pname') else INT if k in ('yk', 'pz', 'yard_i', 'kk', 'cat', 'act', 'kr', 'kf')
                       else MONEY if k.startswith('v') else TONF)
            rr += 1
    last = rr - 1
    for k, _ in KD_COLS:
        nm(f'kd_{k}', loc(KD, C[k], D0, last))
    ROWS['kd_n'] = last - D0 + 1


# ===================================================================================== 月度底稿
YD_COLS = ([('m', '月'), ('d0', '起'), ('d1', '止'), ('s_amt', '销售含税'), ('s_vat', '销项税额'), ('rev', '营业收入'), ('s_qty', '销售吨数'),
            ('c_sale', '销售成本'), ('c_frt', '送货运费'), ('c_adj', '盘点盘亏'), ('c_noout', '加工没产出'), ('c_oth', '其他营业成本'),
            ('cogs', '营业成本'), ('gross', '毛利')] +
           [(f'e{k}', PL_ITEMS[k - 1]) for k in range(2, 10)] +
           [('op', '营业利润'), ('pbt', '利润总额'), ('net', '净利润'), ('q_buy', '采购原石吨数'), ('q_in', '加工投料吨数'),
            ('q_out', '加工产出吨数'), ('fee', '加工费（含税）'), ('vat_out', '销项税'), ('vat_in', '可抵扣进项税'), ('vat_paid', '交的增值税'),
            ('cash_in', '资金收入'), ('cash_out', '资金支出')])
YDc = cols_of(YD_COLS)
YD_N = 13


def build_yd(ws, r):
    C = YDc
    ws['A1'] = '月度底稿（隐藏）：第一行＝开账到首页年份年初前一天，下面 12 行＝首页年份每个月：利润表每一行'
    for k, h in YD_COLS:
        head(ws, 5, C[k], h, helper=True)
    for n in range(YD_N):
        rr = D0 + n
        c = lambda k: f'{C[k]}{rr}'
        P = lambda rng_: per(rng_, c('d0'), c('d1'))
        plk = lambda k: (f'SUMIFS({r.zj("pl_amt")},{r.zj("pl_i")},{k},{P(r.zj("date_u"))})'
                         f'+SUMIFS({r.fy("pl_amt")},{r.fy("pl_i")},{k},{P(r.fy("date_u"))})')
        f = {
            'm': n,
            'd0': '=开账日期' if n == 0 else f'=DATE(选年,{n},1)',
            'd1': '=年初-1' if n == 0 else f'=DATE(选年,{n + 1},0)',
            's_amt': f'=SUMIFS({r.xs("amt_u")},{P(r.xs("date_u"))})',
            's_vat': f'=SUMIFS({r.xs("vat_u")},{P(r.xs("date_u"))})',
            'rev': f'={c("s_amt")}-{c("s_vat")}',
            's_qty': f'=SUMIFS({r.xs("qty_u")},{P(r.xs("date_u"))})',
            'c_sale': f'=-SUMIFS(ls_dv,ls_typ,4,{P("ls_date")})',
            'c_frt': f'=SUMIFS({r.xs("fcost")},{P(r.xs("date_u"))})',
            'c_adj': f'=-SUMIFS(ls_dv,ls_typ,5,{P("ls_date")})',
            'c_noout': f'=-SUMIFS(ls_dv,ls_typ,2,ls_nout,1,{P("ls_date")})+SUMIFS({r.jg("fee_no")},{P(r.jg("date_u"))})',
            'c_oth': f'={plk(1)}',
            'cogs': f'={c("c_sale")}+{c("c_frt")}+{c("c_adj")}+{c("c_noout")}+{c("c_oth")}',
            'gross': f'={c("rev")}-{c("cogs")}',
        }
        for k in range(2, 10):
            f[f'e{k}'] = '=' + plk(k)
        f.update({
            'op': f'={c("gross")}-{c("e5")}-{c("e2")}-{c("e3")}-{c("e4")}+{c("e8")}',
            'pbt': f'={c("op")}+{c("e9")}-{c("e6")}',
            'net': f'={c("pbt")}-{c("e7")}',
            'q_buy': f'=SUMIFS(ls_dq,ls_typ,1,ls_cat,1,{P("ls_date")})',
            'q_in': f'=-SUMIFS(ls_dq,ls_typ,2,{P("ls_date")})',
            'q_out': f'=SUMIFS(ls_dq,ls_typ,3,{P("ls_date")})',
            'fee': f'=SUMIFS({r.jg("fee_u")},{P(r.jg("date_u"))})',
            'vat_out': f'={c("s_vat")}',
            'vat_in': (f'=SUMIFS({r.cg("ded")},{P(r.cg("date_u"))})+SUMIFS({r.cg("fded")},{P(r.cg("date_u"))})'
                       f'+SUMIFS({r.xs("fded")},{P(r.xs("date_u"))})+SUMIFS({r.jg("ded")},{P(r.jg("date_u"))})'
                       f'+SUMIFS({r.fy("ded")},{P(r.fy("date_u"))})'),
            'vat_paid': f'=SUMIFS({r.zj("vat")},{P(r.zj("date_u"))})',
            'cash_in': f'=SUMIFS({r.zj("net")},{r.zj("net")},">0",{r.zj("ct")},"<>7",{P(r.zj("date_u"))})',
            'cash_out': f'=-SUMIFS({r.zj("net")},{r.zj("net")},"<0",{r.zj("ct")},"<>7",{P(r.zj("date_u"))})',
        })
        for k, v in f.items():
            helper(ws, rr, C[k], v, INT if k == 'm' else DATE if k in ('d0', 'd1') else TONF if k.startswith('q') or k == 's_qty' else MONEY)
    for k, _ in YD_COLS:
        nm(f'yd_{k}', loc(YD, C[k], D0, D0 + YD_N - 1))


# ===================================================================================== 单位底稿
WD_COLS = [('i', '序'), ('name', '名称'), ('type_i', '类型码'), ('term', '账期'), ('h0', '开账货款'), ('o0', '开账其他'), ('inv0', '开账未开票'),
           ('contact', '联系人'), ('phone', '电话'), ('full', '全称'),
           ('dy0', '年初前变动'), ('ds0', '起日前变动'),
           ('sale', '本期销售'), ('fyr', '本期其他收入'), ('buy', '本期采购'), ('bfrt', '本期采购运费'), ('sfrt', '本期送货运费'),
           ('fee', '本期加工费'), ('fyp', '本期费用登记'), ('cash', '本期收付（冲货款）'),
           ('h_y0', '年初货款'), ('h_s0', '期初货款'), ('h_e', '期末货款'), ('o_y0', '年初其他'), ('o_e', '期末其他'),
           ('r_all', '到止日应收类'), ('p_all', '到止日应付类'), ('c_all', '到止日收付'),
           ('u0', '逾期'), ('u3', '逾期3'), ('u6', '逾期6'), ('u12', '逾期12'), ('owed', '欠的'), ('nd', '未到期'),
           ('ninv0', '期初未开票'), ('needp', '本期应开票'), ('invd', '本期已开票'), ('ninv1', '期末未开票'),
           ('s_n', '本期车数'), ('s_qty', '本期吨数'), ('s_amt', '本期含税'), ('s_net', '本期不含税'), ('s_cost', '本期成本'),
           ('s_frt', '本期运费'), ('last_cash', '最近收付'),
           ('act_ar', '列应收'), ('k_ar', '累计应收'), ('act_ap', '列应付'), ('k_ap', '累计应付'), ('act_i', '列发票'), ('k_ic', '累计客户发票'),
           ('k_is', '累计供应商发票'), ('act_s', '列销售'), ('k_s', '累计销售'), ('ka', '累计名称'), ('la', '名称清单'), ('kj', '累计加工厂'),
           ('lj', '加工厂清单')]
WDc = cols_of(WD_COLS)
WD_TEXT = {'name', 'contact', 'phone', 'full', 'la', 'lj'}
WD_INT = {'i', 'type_i', 'term', 's_n', 'act_ar', 'k_ar', 'act_ap', 'k_ap', 'act_i', 'k_ic', 'k_is', 'act_s', 'k_s', 'ka', 'kj'}


def h_parts(r, i, crit):
    """the pieces that move one unit's 货款 h (正＝对方欠我们); crit(date range) -> criteria text"""
    return dict(
        sale=f'SUMIFS({r.xs("amt_u")},{r.xs("cus_i")},{i},{crit(r.xs("date_u"))})',
        fyr=f'SUMIFS({r.fy("amt_u")},{r.fy("unit_i")},{i},{r.fy("ct")},4,{crit(r.fy("date_u"))})',
        buy=f'SUMIFS({r.cg("amt_u")},{r.cg("sup_i")},{i},{crit(r.cg("date_u"))})',
        bfrt=f'SUMIFS({r.cg("famt_u")},{r.cg("fpay_i")},{i},{crit(r.cg("date_u"))})',
        sfrt=f'SUMIFS({r.xs("famt_u")},{r.xs("fpay_i")},{i},{crit(r.xs("date_u"))})',
        fee=f'SUMIFS({r.jg("fee_u")},{r.jg("yard_i")},{i},{crit(r.jg("date_u"))})',
        fyp=f'SUMIFS({r.fy("amt_u")},{r.fy("unit_i")},{i},{r.fy("ct")},3,{crit(r.fy("date_u"))})',
        cash=f'SUMIFS({r.zj("h")},{r.zj("unit_i")},{i},{crit(r.zj("date_u"))})',
    )


def h_delta(m):
    return f'{m["sale"]}+{m["fyr"]}-({m["buy"]}+{m["bfrt"]}+{m["sfrt"]}+{m["fee"]}+{m["fyp"]})+{m["cash"]}'


def build_wd(ws, r):
    C = WDc
    ws['A1'] = '单位底稿（隐藏）：每个往来单位一行；货款正数＝对方欠我们，负数＝我们欠对方；期间看首页'
    for k, h in WD_COLS:
        head(ws, 5, C[k], h, helper=True)
    last = D0 + N_DW - 1
    rngc = lambda k: f'${C[k]}${D0}:${C[k]}${last}'
    for i in range(1, N_DW + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        on = f'{c("name")}<>""'
        z = lambda body: f'=IF({on},{body},0)'
        py = h_parts(r, i, lambda rng_: before(rng_, '年初'))
        ps = h_parts(r, i, lambda rng_: before(rng_, '起日'))
        pp = h_parts(r, i, lambda rng_: per(rng_))
        pa = h_parts(r, i, lambda rng_: upto(rng_, '止日'))
        f = {
            'i': i,
            'name': f'=TRIM(INDEX({r.dw("name")},{i})&"")',
            'type_i': f'=N(INDEX({r.dw("type_i")},{i}))',
            'term': f'=N(INDEX({r.dw("term_u")},{i}))',
            'h0': f'=N(INDEX({r.dw("h0")},{i}))',
            'o0': f'=N(INDEX({r.dw("o0")},{i}))',
            'inv0': f'=N(INDEX({r.dw("inv0")},{i}))',
            'contact': f'=TRIM(INDEX({r.dw("contact")},{i})&"")',
            'phone': f'=TRIM(INDEX({r.dw("phone")},{i})&"")',
            'full': f'=TRIM(INDEX({r.dw("nm_u")},{i})&"")',
            'dy0': z(h_delta(py)),
            'ds0': z(h_delta(ps)),
        }
        for k in ('sale', 'fyr', 'buy', 'bfrt', 'sfrt', 'fee', 'fyp', 'cash'):
            f[k] = z(pp[k])
        f.update({
            'h_y0': f'=ROUND({c("h0")}+{c("dy0")},2)',
            'h_s0': f'=ROUND({c("h0")}+{c("ds0")},2)',
            'h_e': (f'=ROUND({c("h_s0")}+{c("sale")}+{c("fyr")}-({c("buy")}+{c("bfrt")}+{c("sfrt")}+{c("fee")}+{c("fyp")})'
                    f'+{c("cash")},2)'),
            'o_y0': z(f'ROUND({c("o0")}+SUMIFS({r.zj("o")},{r.zj("unit_i")},{i},{before(r.zj("date_u"), "年初")}),2)'),
            'o_e': z(f'ROUND({c("o0")}+SUMIFS({r.zj("o")},{r.zj("unit_i")},{i},{upto(r.zj("date_u"), "止日")}),2)'),
            'r_all': z(f'{pa["sale"]}+{pa["fyr"]}'),
            'p_all': z(f'{pa["buy"]}+{pa["bfrt"]}+{pa["sfrt"]}+{pa["fee"]}+{pa["fyp"]}'),
            'c_all': z(pa['cash']),
        })
        ti = c('type_i')
        cus = f'{ti}=1'
        h0, p0 = c('h0'), f'(-{c("h0")})'
        op_due = lambda x0, x: f'IF({x0}<0,{x0},IF(EDATE(开账日期-1,{c("term")})<={x},{x0},0))'
        r_due = lambda x: (f'SUMIFS({r.xs("amt_u")},{r.xs("cus_i")},{i},{r.xs("due")},"<="&{x})'
                           f'+SUMIFS({r.fy("amt_u")},{r.fy("unit_i")},{i},{r.fy("ct")},4,{r.fy("due")},"<="&{x})')
        p_due = lambda x: (f'SUMIFS({r.cg("amt_u")},{r.cg("sup_i")},{i},{r.cg("due")},"<="&{x})'
                           f'+SUMIFS({r.cg("famt_u")},{r.cg("fpay_i")},{i},{r.cg("fdue")},"<="&{x})'
                           f'+SUMIFS({r.xs("famt_u")},{r.xs("fpay_i")},{i},{r.xs("fdue")},"<="&{x})'
                           f'+SUMIFS({r.jg("fee_u")},{r.jg("yard_i")},{i},{r.jg("due")},"<="&{x})'
                           f'+SUMIFS({r.fy("amt_u")},{r.fy("unit_i")},{i},{r.fy("ct")},3,{r.fy("due")},"<="&{x})')
        for tag, x in (('0', '止日'), ('3', 'EDATE(止日,-3)'), ('6', 'EDATE(止日,-6)'), ('12', 'EDATE(止日,-12)')):
            cust = f'MAX(0,{op_due(h0, x)}+{r_due(x)}-{c("p_all")}+{c("c_all")})'
            supp = f'MAX(0,{op_due(p0, x)}+{p_due(x)}-{c("r_all")}-{c("c_all")})'
            f['u' + tag] = z(f'ROUND(IF({cus},{cust},{supp}),2)')
        f['owed'] = f'=IF({cus},{c("h_e")},-{c("h_e")})'
        f['nd'] = f'=ROUND(MAX(0,{c("owed")}-{c("u0")}),2)'
        need_c = lambda crit: (f'SUMIFS({r.xs("amt_u")},{r.xs("cus_i")},{i},{r.xs("kind_i")},">0",{r.xs("kind_i")},"<3",'
                               f'{crit(r.xs("date_u"))})')
        need_s = lambda crit: '+'.join([
            f'SUMIFS({r.cg("amt_u")},{r.cg("sup_i")},{i},{r.cg("kind_i")},">0",{r.cg("kind_i")},"<3",{crit(r.cg("date_u"))})',
            f'SUMIFS({r.cg("famt_u")},{r.cg("fpay_i")},{i},{r.cg("fkind_i")},">0",{r.cg("fkind_i")},"<3",{crit(r.cg("date_u"))})',
            f'SUMIFS({r.xs("famt_u")},{r.xs("fpay_i")},{i},{r.xs("fkind_i")},">0",{r.xs("fkind_i")},"<3",{crit(r.xs("date_u"))})',
            f'SUMIFS({r.jg("fee_u")},{r.jg("yard_i")},{i},{r.jg("kind_i")},">0",{r.jg("kind_i")},"<3",{crit(r.jg("date_u"))})',
            f'SUMIFS({r.fy("amt_u")},{r.fy("unit_i")},{i},{r.fy("kind_i")},">0",{r.fy("kind_i")},"<3",{r.fy("ct")},3,{crit(r.fy("date_u"))})'])
        inv_ = lambda F, crit: f'SUMIFS({F("total")},{F("party_i")},{i},{F("use")},1,{crit(F("date_u"))})'
        b0 = lambda rng_: before(rng_, '起日')
        f.update({
            'ninv0': z(f'ROUND({c("inv0")}+IF({cus},{need_c(b0)}-{inv_(r.xx, b0)},{need_s(b0)}-{inv_(r.jx, b0)}),2)'),
            'needp': z(f'IF({cus},{need_c(per)},{need_s(per)})'),
            'invd': z(f'IF({cus},{inv_(r.xx, per)},{inv_(r.jx, per)})'),
            'ninv1': f'=ROUND({c("ninv0")}+{c("needp")}-{c("invd")},2)',
            's_n': z(f'COUNTIFS(sd_cus,{i},sd_ok,1,{per("sd_date")})'),
            's_qty': z(f'SUMIFS(sd_qty,sd_cus,{i},{per("sd_date")})'),
            's_amt': z(f'SUMIFS(sd_amt,sd_cus,{i},{per("sd_date")})'),
            's_net': z(f'SUMIFS(sd_net,sd_cus,{i},{per("sd_date")})'),
            's_cost': z(f'SUMIFS(sd_cost,sd_cus,{i},{per("sd_date")})'),
            's_frt': z(f'SUMIFS(sd_fcost,sd_cus,{i},{per("sd_date")})'),
            'last_cash': z(f'_xlfn.MAXIFS({r.zj("date_u")},{r.zj("unit_i")},{i},{r.zj("ct")},1,{upto(r.zj("date_u"), "止日")})'),
        })
        moved = (f'OR(ABS({c("h_s0")})>0.005,ABS({c("sale")}+{c("fyr")})>0.005,ABS({c("buy")}+{c("bfrt")}+{c("sfrt")}+{c("fee")}+{c("fyp")})>0.005,'
                 f'ABS({c("cash")})>0.005,ABS({c("h_e")})>0.005)')
        f.update({
            'act_ar': f'=IF(AND({on},{cus},{moved}),1,0)',
            'k_ar': f'={prev("k_ar")}+{c("act_ar")}',
            'act_ap': f'=IF(AND({on},{ti}<>1,{moved}),1,0)',
            'k_ap': f'={prev("k_ap")}+{c("act_ap")}',
            'act_i': (f'=IF(AND({on},OR(ABS({c("ninv0")})>0.005,ABS({c("needp")})>0.005,ABS({c("invd")})>0.005,'
                      f'ABS({c("ninv1")})>0.005)),1,0)'),
            'k_ic': f'={prev("k_ic")}+IF(AND({c("act_i")}=1,{cus}),1,0)',
            'k_is': f'={prev("k_is")}+IF(AND({c("act_i")}=1,{ti}<>1),1,0)',
            'act_s': f'=IF({c("s_n")}>0,1,0)',
            'k_s': f'={prev("k_s")}+{c("act_s")}',
            'ka': f'={prev("ka")}+IF({on},1,0)',
            'la': f'=IFERROR(INDEX({rngc("name")},MATCH({i},{rngc("ka")},0))&"","")',
            'kj': f'={prev("kj")}+IF(AND({on},{ti}=3),1,0)',
            'lj': f'=IFERROR(INDEX({rngc("name")},MATCH({i},{rngc("kj")},0))&"","")',
        })
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in WD_TEXT else INT if k in WD_INT else DATE if k == 'last_cash' else MONEY)
    for k, _ in WD_COLS:
        nm(f'wd_{k}', loc(WD, C[k], D0, last))
    nm('wd_list_all', f"OFFSET('{WD}'!${C['la']}${D0},0,0,MAX(1,MAX('{WD}'!${C['ka']}${D0}:${C['ka']}${last})),1)")
    nm('wd_list_yard', f"OFFSET('{WD}'!${C['lj']}${D0},0,0,MAX(1,MAX('{WD}'!${C['kj']}${D0}:${C['kj']}${last})),1)")
    widths(ws, {C['name']: 16})


# ===================================================================================== 销售底稿
SD_COLS = [('ok', '有效'), ('date', '日期'), ('cus', '客户序'), ('pz', '品种序'), ('qty', '吨数'), ('amt', '含税'), ('net', '不含税'),
           ('fcost', '运费成本'), ('uc', '单位成本'), ('cost', '销售成本'), ('gp', '毛利')]
SDc = cols_of(SD_COLS)


def build_sd(ws, r):
    C = SDc
    ws['A1'] = '销售底稿（隐藏）：销售明细每一行的成本＝吨数×这一天这个规格的出库单价（库存流水）'
    for k, h in SD_COLS:
        head(ws, 5, C[k], h, helper=True)
    for k_ in range(1, N_XS + 1):
        rr = D0 + k_ - 1
        e = lambda k: r.cell(XS, XSc[k], R0 + k_ - 1)
        c = lambda k: f'{C[k]}{rr}'
        f = {
            'ok': f'=N({e("ok")})',
            'date': f'=N({e("date_u")})',
            'cus': f'=N({e("cus_i")})',
            'pz': f'=N({e("pz_i")})',
            'qty': f'=N({e("qty_u")})',
            'amt': f'=N({e("amt_u")})',
            'net': f'={c("amt")}-N({e("vat_u")})',
            'fcost': f'=N({e("fcost")})',
            'uc': f'=IF({c("ok")}=0,0,IFERROR(N(INDEX(ls_uc,INDEX(dy_rank,{OFF_XS}+N({e("g1")})))),0))',
            'cost': f'={c("qty")}*{c("uc")}',
            'gp': f'={c("net")}-{c("cost")}-{c("fcost")}',
        }
        for k, v in f.items():
            helper(ws, rr, C[k], v, INT if k in ('ok', 'cus', 'pz') else DATE if k == 'date' else MONEY)
    for k, _ in SD_COLS:
        nm(f'sd_{k}', loc(SD, C[k], D0, D0 + N_XS - 1))


# ===================================================================================== 对账底稿（往来对账单要列的行）
ZD_SRC = [('xs', N_XS), ('cg', N_CG), ('cgf', N_CG), ('xsf', N_XS), ('jg', N_JG), ('fy', N_FY), ('zj', N_ZJ)]
ZD_OFF = {}
_o = 0
for _k, _n in ZD_SRC:
    ZD_OFF[_k] = _o
    _o += _n
ZD_N = _o
ZK = 100000              # key = date × ZK + line number


def build_zd(ws, r):
    ws['A1'] = '对账底稿（隐藏）：往来对账单要列的行（排序键＝日期×100000＋序号；同一天先列销售、采购、运费、加工费、费用，最后列收付款）'
    head(ws, 5, 'A', '对账键', helper=True)
    assert ZD_N < ZK
    sel, d0, d1 = '选单位序', '对账起', '对账止'
    rr = D0
    inp_ = lambda du: f'N({du})>={d0},N({du})<={d1}'
    for src, n in ZD_SRC:
        for i in range(1, n + 1):
            x = ZD_OFF[src] + i
            if src in ('xs', 'xsf'):
                e = lambda k: r.cell(XS, XSc[k], R0 + i - 1)
                cond = (f'N({e("cus_i")})={sel},N({e("ok")})=1' if src == 'xs' else f'N({e("fpay_i")})={sel},N({e("famt_u")})<>0')
            elif src in ('cg', 'cgf'):
                e = lambda k: r.cell(CG, CGc[k], R0 + i - 1)
                cond = (f'N({e("sup_i")})={sel},N({e("ok")})=1' if src == 'cg' else f'N({e("fpay_i")})={sel},N({e("famt_u")})<>0')
            elif src == 'jg':
                e = lambda k: r.cell(JG, JGc[k], R0 + i - 1)
                cond = f'N({e("yard_i")})={sel},N({e("ok")})=1,N({e("fee_u")})<>0'
            elif src == 'fy':
                e = lambda k: r.cell(FY, FYc[k], R0 + i - 1)
                cond = f'N({e("unit_i")})={sel},N({e("ok")})=1'
            else:
                e = lambda k: r.cell(ZJ, ZJc[k], R0 + i - 1)
                cond = f'N({e("unit_i")})={sel},N({e("h")})<>0'
            du = e('date_u')
            helper(ws, rr, 'A', f'=IF(AND({sel}>0,{cond},{inp_(du)}),N({du})*{ZK}+{x},"")', '0')
            rr += 1
    nm('zd_key', loc(ZD, 'A', D0, D0 + ZD_N - 1))
    widths(ws, {'A': 16})


# ===================================================================================== 加工底稿（加工对账要列的行、在加工厂的库存）
JDD_STOCK = [('pz', '品种序'), ('kk', '库存键'), ('name', '品种'), ('cat', '类别'), ('qo', '期初'), ('q1', '进场'), ('q3', '产出'), ('q2', '投料'),
             ('q4', '发货'), ('q5', '盘点'), ('qc', '期末'), ('act', '列'), ('k', '累计')]
JDDs = cols_of(JDD_STOCK, start=5)


def build_jdd(ws, r):
    ws['A1'] = '加工底稿（隐藏）：A＝加工单的键（日期×1000＋行），B＝费用登记的键，C＝付款的键（日期×10000＋行）；右边＝选的加工厂每个品种的数量'
    for col_, h in (('A', '加工单键'), ('B', '费用键'), ('C', '付款键')):
        head(ws, 5, col_, h, helper=True)
    sel, d0, d1 = '选加工厂序', '加工起', '加工止'
    assert N_JG < 1000 and N_FY < 10000 and N_ZJ < 10000
    for j in range(1, N_JG + 1):
        e = lambda k: r.cell(JG, JGc[k], R0 + j - 1)
        helper(ws, D0 + j - 1, 'A', f'=IF(AND({sel}>0,N({e("ok")})=1,N({e("yard_i")})={sel},N({e("date_u")})>={d0},N({e("date_u")})<={d1}),'
                                    f'N({e("date_u")})*1000+{j},"")', '0')
    for m in range(1, N_FY + 1):
        e = lambda k: r.cell(FY, FYc[k], R0 + m - 1)
        helper(ws, D0 + m - 1, 'B', f'=IF(AND({sel}>0,N({e("ok")})=1,N({e("unit_i")})={sel},N({e("date_u")})>={d0},N({e("date_u")})<={d1}),'
                                    f'N({e("date_u")})*10000+{m},"")', '0')
    for j in range(1, N_ZJ + 1):
        e = lambda k: r.cell(ZJ, ZJc[k], R0 + j - 1)
        helper(ws, D0 + j - 1, 'C', f'=IF(AND({sel}>0,N({e("h")})<>0,N({e("unit_i")})={sel},N({e("date_u")})>={d0},N({e("date_u")})<={d1}),'
                                    f'N({e("date_u")})*10000+{j},"")', '0')
    nm('jdd_jg', loc(JDD, 'A', D0, D0 + N_JG - 1))
    nm('jdd_fy', loc(JDD, 'B', D0, D0 + N_FY - 1))
    nm('jdd_pay', loc(JDD, 'C', D0, D0 + N_ZJ - 1))
    C = JDDs
    for k, h in JDD_STOCK:
        head(ws, 5, C[k], h, helper=True)
    for pz in range(1, N_PZ + 1):
        rr = D0 + pz - 1
        c = lambda k: f'{C[k]}{rr}'
        kk = c('kk')
        f = {'pz': pz, 'kk': f'=IF({sel}>0,{sel}*100+{pz},0)', 'name': f'=INDEX({r.pz("name")},{pz})&""',
             'cat': f'=N(INDEX({r.pz("cat_i")},{pz}))'}
        on = f'AND({kk}>0,{c("name")}<>"")'
        f['qo'] = (f'=IF({on},SUMIFS({r.qk("qty_u")},{r.qk("kk")},{kk})+SUMIFS(ls_dq,ls_kk,{kk},{before("ls_date", d0)}),0)')
        for t in range(1, 6):
            sgn = '-' if t in (2, 4) else ''
            f[f'q{t}'] = f'=IF({on},{sgn}SUMIFS(ls_dq,ls_kk,{kk},ls_typ,{t},{per("ls_date", d0, d1)}),0)'
        f['qc'] = f'={c("qo")}+{c("q1")}+{c("q3")}-{c("q2")}-{c("q4")}+{c("q5")}'
        f['act'] = (f'=IF(AND({on},OR(' + ','.join(f'ABS({c(k)})>0.0005' for k in ('qo', 'q1', 'q3', 'q2', 'q4', 'q5', 'qc')) + ')),1,0)')
        f['k'] = f'={"0" if pz == 1 else C["k"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k == 'name' else INT if k in ('pz', 'kk', 'cat', 'act', 'k') else TONF)
    for k, _ in JDD_STOCK:
        nm(f'jds_{k}', loc(JDD, C[k], D0, D0 + N_PZ - 1))
