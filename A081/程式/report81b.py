"""A081 report book, part 2: 库存表, 盘点表, 加工成本, 销售汇总, 采购汇总, 运费汇总."""
from rbase81 import *
from ledger81 import md_sum

N_COAL = MZ1 - R0 + 1
N_PARTY = WL1 - R0 + 1


def list_rows(ws, calc_cnt, n_show, first_row, cols, keyfn, fmts):
    """visible compact list: row i shows the i-th active item (cnt = running count column, keyfn(k) = expression for column)"""
    for i in range(n_show):
        rr = first_row + i
        m = f'IFERROR(MATCH({i + 1},{calc_cnt},0),0)'
        for c_, k in cols:
            plain(ws, rr, c_, f'=IF({m}=0,"",{keyfn(k, m)})', fmts.get(k))


def calc_block(ws, C, n, title_row=5):
    for k in C.m:
        head(ws, title_row, C[k], k, helper=True)
        ws.column_dimensions[C[k]].hidden = True


# ===================================================================================== 库存表
def build_kc(ws, r):
    C = Cols(KC, 'kc', N_COAL, start=30)
    title(ws, '库存表（每个煤种：月初、本月进出、月底结存、现在实时）', 'Y')
    note(ws, '首页选的公司（合计＝所有公司）和月份。入库＝采购入库＋卖给我们的集团内公司＋调拨进来（金额含运费、分摊的进货费用、内倒运费）；'
             '加工产出、加工投料是加工单的；出库＝销售出库＋调拨出去（按移动加权平均价）；盘盈盘亏＝盘点表的差额；最右边「现在」＝到最后一笔为止的实时库存。'
             '每一笔明细看【库存流水】（可以按煤种筛选）。', 'Y', height=50)
    ws['A3'] = '=集团名称&"　"&月份名&"　"&IF(选司序=0,"所有公司",选司)'
    ws['A3'].font = F_SECTION
    hdr = ['煤种', '类别', '大卡', '月初数量', '月初金额', '入库数量', '入库金额', '加工产出数量', '加工产出金额', '出库数量', '出库成本', '加工投料数量',
           '投料成本', '盘盈盘亏数量', '盘盈盘亏金额', '损耗数量', '损耗金额', '月底数量', '月底金额', '月底均价', '现在数量', '现在金额', '现在均价']
    heads(ws, 5, 'A', hdr, height=36)
    widths(ws, dict({'A': 18, 'B': 8, 'C': 7}, **{CL(i): 11 for i in range(4, 24)}))
    ws.freeze_panes = 'B6'
    keys = ['ci', 'name', 'kind', 'kcal', 'base_q', 'base_v', 'q_open', 'v_open', 'q_in', 'v_in', 'q_pin', 'v_pin', 'q_out', 'v_out',
            'q_pout', 'v_pout', 'q_diff', 'v_diff', 'q_loss', 'v_loss', 'q_end', 'v_end', 'q_now', 'v_now', 'act', 'cnt', 'rank', 'qty']
    for k in keys:
        C.add(k)
    calc_block(ws, C, N_COAL)
    S = lambda key, extra: f'SUMIFS(ls_{key},ls_co,司条件,ls_coal,{{ci}}{extra})'
    for i in range(N_COAL):
        rr, er = D0 + i, R0 + i
        c = lambda k: f'${C[k]}{rr}'
        ci = c('ci')
        s = lambda key, extra='': S(key, extra).replace('{ci}', ci)
        m = ',ls_ym,本月'
        typ = lambda t: f',ls_typ,"{t}"'
        f = {'ci': i + 1, 'name': f'={r.cell(MZ, MZc["name"], er)}&""', 'kind': f'={r.cell(MZ, MZc["kind"], er)}&""',
             'kcal': f'=IF(N({r.cell(MZ, MZc["kcal"], er)})=0,"",{r.cell(MZ, MZc["kcal"], er)})',
             'base_q': f'=SUMIFS({r.qk("qty")},{r.qk("co_i")},司条件,{r.qk("coal_i")},{ci})',
             'base_v': f'=SUMIFS({r.qk("amt")},{r.qk("co_i")},司条件,{r.qk("coal_i")},{ci})'}
        f['q_open'] = f'={c("base_q")}+{s("dq", ",ls_ym,c_ltm")}'
        f['v_open'] = f'={c("base_v")}+{s("dv", ",ls_ym,c_ltm")}'
        f['q_in'] = f'={s("dq", m + typ("采购入库"))}+{s("dq", m + typ("内部入库"))}+{s("dq", m + typ("调拨入"))}'
        f['v_in'] = f'={s("dv", m + typ("采购入库"))}+{s("dv", m + typ("内部入库"))}+{s("dv", m + typ("调拨入"))}+{s("dv", m + typ("内倒运费"))}'
        f['q_pin'] = '=' + s('dq', m + typ('加工产出'))
        f['v_pin'] = '=' + s('dv', m + typ('加工产出'))
        f['q_out'] = f'=-{s("dq", m + typ("销售出库"))}-{s("dq", m + typ("调拨出"))}'
        f['v_out'] = f'=-{s("dv", m + typ("销售出库"))}-{s("dv", m + typ("调拨出"))}'
        f['q_pout'] = '=-' + s('dq', m + typ('加工投料'))
        f['v_pout'] = '=-' + s('dv', m + typ('加工投料'))
        f['q_diff'] = '=' + s('dq', m + typ('盘点'))
        f['v_diff'] = '=' + s('dv', m + typ('盘点'))
        f['q_loss'] = '=-' + s('dq', m + typ('损耗'))
        f['v_loss'] = '=-' + s('dv', m + typ('损耗'))
        f['q_end'] = f'={c("base_q")}+{s("dq", ",ls_ym,c_le")}'
        f['v_end'] = f'={c("base_v")}+{s("dv", ",ls_ym,c_le")}'
        f['q_now'] = f'={c("base_q")}+{s("dq")}'
        f['v_now'] = f'={c("base_v")}+{s("dv")}'
        f['act'] = (f'=IF(AND({c("name")}<>"",OR(ABS({c("q_open")})>0.0005,ABS({c("v_open")})>0.005,ABS({c("q_end")})>0.0005,'
                    f'ABS({c("v_end")})>0.005,ABS({c("q_now")})>0.0005,{c("q_in")}<>0,{c("q_out")}<>0,{c("q_pin")}<>0,{c("q_pout")}<>0,'
                    f'{c("q_diff")}<>0,{c("q_loss")}<>0)),1,0)')
        f['cnt'] = f'={c("act")}' if i == 0 else f'=${C["cnt"]}{rr - 1}+{c("act")}'
        f['rank'] = f'=IF({c("v_end")}>0.005,{c("v_end")}+{i + 1}*1E-9,0)'
        f['qty'] = f'={c("q_end")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    for k in ('name', 'rank', 'qty', 'v_end', 'cnt'):
        C.nm(k)
    nm('kc_val', loc(KC, C['v_end'], D0, D0 + N_COAL - 1))
    n_show = 80
    vis = [('A', 'name'), ('B', 'kind'), ('C', 'kcal'), ('D', 'q_open'), ('E', 'v_open'), ('F', 'q_in'), ('G', 'v_in'), ('H', 'q_pin'),
           ('I', 'v_pin'), ('J', 'q_out'), ('K', 'v_out'), ('L', 'q_pout'), ('M', 'v_pout'), ('N', 'q_diff'), ('O', 'v_diff'),
           ('P', 'q_loss'), ('Q', 'v_loss'), ('R', 'q_end'), ('S', 'v_end'), ('U', 'q_now'), ('V', 'v_now')]
    fm = {k: (QTY if k.startswith('q_') else MONEY) for _, k in vis}
    fm['kcal'] = INT
    cnt = loc(KC, C['cnt'], D0, D0 + N_COAL - 1)
    list_rows(ws, cnt, n_show, D0, vis, lambda k, m: f'INDEX({loc(KC, C[k], D0, D0 + N_COAL - 1)},{m})', fm)
    for i in range(n_show):
        rr = D0 + i
        plain(ws, rr, 'T', f'=IF(OR(R{rr}="",N(R{rr})<=0.0005),"",S{rr}/R{rr})', MONEY)
        plain(ws, rr, 'W', f'=IF(OR(U{rr}="",N(U{rr})<=0.0005),"",V{rr}/U{rr})', MONEY)
    tr = D0 + n_show
    total(ws, tr, 'A', '合计')
    for c_ in 'DEFGHIJKLMNOPQRSUV':
        total(ws, tr, c_, f'=SUM({c_}{D0}:{c_}{tr - 1})', QTY if hdr[CI(c_) - 1].endswith('数量') else MONEY)
    total(ws, tr + 1, 'A', '核对：月初＋入库＋产出－出库－投料＋盘盈亏－损耗－月底（应为 0）')
    total(ws, tr + 1, 'S', f'=ROUND(E{tr}+G{tr}+I{tr}-K{tr}-M{tr}+O{tr}-Q{tr}-S{tr},2)', MONEY)
    total(ws, tr + 1, 'R', f'=ROUND(D{tr}+F{tr}+H{tr}-J{tr}-L{tr}+N{tr}-P{tr}-R{tr},3)', QTY)
    ROWS['kc_total'] = tr
    ROWS['kc_first'] = D0
    plain(ws, tr + 2, 'A', f'=IF(MAX({cnt})>{n_show},"只列了前 {n_show} 个煤种","")').font = F_WARN


# ===================================================================================== 盘点表
def build_pdb(ws, r):
    C = Cols(PDB, 'pdk', N_COAL, start=30)
    title(ws, '盘点表（月底盘点单：账面数量跟实际过磅数量比）', 'K')
    note(ws, '首页选的公司（盘点一家公司一张，选「合计」看不了）和月份。实盘数量在录入本【盘点损耗】填（类型＝盘点），这里自动算账面数量（盘点那天、'
             '当天所有进出之后）、盘盈盘亏和金额（按当时的移动加权平均价），并且已经调整了库存。这个月没盘的煤种显示月底账面数，可以打印出来拿去盘。'
             '损耗是另外记的损耗吨数。', 'K', height=50)
    ws['A3'] = '=IF(选司序=0,"请在首页选一家公司（盘点表一家公司一张）",选司&"　"&月份名&"盘点单")'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['煤种', '类别', '盘点日期', '盘点前账面数量', '实盘数量', '盘盈（＋）盘亏（－）', '账面单价', '差异金额', '本月损耗（吨）',
                       '月底结存数量', '状态'], height=36)
    widths(ws, {'A': 18, 'B': 8, 'C': 11, 'D': 13, 'E': 12, 'F': 13, 'G': 11, 'H': 13, 'I': 11, 'J': 12, 'K': 14})
    ws.freeze_panes = 'B6'
    keys = ['ci', 'name', 'kind', 'lastp', 'date', 'qb', 'cnt_q', 'dq', 'uc', 'dv', 'loss', 'q_end', 'act', 'cnt']
    for k in keys:
        C.add(k)
    calc_block(ws, C, N_COAL)
    for i in range(N_COAL):
        rr, er = D0 + i, R0 + i
        c = lambda k: f'${C[k]}{rr}'
        ci = c('ci')
        base = f'SUMIFS({r.qk("qty")},{r.qk("co_i")},选司序,{r.qk("coal_i")},{ci})'
        f = {'ci': i + 1, 'name': f'={r.cell(MZ, MZc["name"], er)}&""', 'kind': f'={r.cell(MZ, MZc["kind"], er)}&""',
             'lastp': f'=IF(选司序=0,0,_xlfn.MAXIFS(ls_p,ls_co,选司序,ls_coal,{ci},ls_ym,本月,ls_typ,"盘点"))'}
        has = f'{c("lastp")}>0'
        f['date'] = f'=IF({has},INDEX(ls_date,{c("lastp")}),"")'
        f['qb'] = f'=IF({has},INDEX(ls_qb,{c("lastp")}),"")'
        f['cnt_q'] = f'=IF({has},INDEX(ls_dq0,{c("lastp")}),"")'
        f['dq'] = f'=IF({has},INDEX(ls_dq,{c("lastp")}),"")'
        f['uc'] = f'=IF({has},INDEX(ls_uc,{c("lastp")}),"")'
        f['dv'] = f'=IF({has},INDEX(ls_dv,{c("lastp")}),"")'
        f['loss'] = f'=IF(选司序=0,0,-SUMIFS(ls_dq,ls_co,选司序,ls_coal,{ci},ls_ym,本月,ls_typ,"损耗"))'
        f['q_end'] = f'=IF(选司序=0,0,{base}+SUMIFS(ls_dq,ls_co,选司序,ls_coal,{ci},ls_ym,c_le))'
        f['act'] = f'=IF(AND(选司序>0,{c("name")}<>"",OR({has},ABS({c("q_end")})>0.0005,{c("loss")}<>0)),1,0)'
        f['cnt'] = f'={c("act")}' if i == 0 else f'=${C["cnt"]}{rr - 1}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    cnt = loc(PDB, C['cnt'], D0, D0 + N_COAL - 1)
    vis = [('A', 'name'), ('B', 'kind'), ('C', 'date'), ('D', 'qb'), ('E', 'cnt_q'), ('F', 'dq'), ('G', 'uc'), ('H', 'dv'), ('I', 'loss'),
           ('J', 'q_end')]
    fm = {'date': DATE, 'qb': QTY, 'cnt_q': QTY, 'dq': QTY, 'uc': MONEY, 'dv': MONEY, 'loss': QTY, 'q_end': QTY}
    n_show = 60
    list_rows(ws, cnt, n_show, D0, vis, lambda k, m: f'INDEX({loc(PDB, C[k], D0, D0 + N_COAL - 1)},{m})', fm)
    for i in range(n_show):
        rr = D0 + i
        plain(ws, rr, 'K', f'=IF(A{rr}="","",IF(C{rr}="","没盘点",IF(ABS(N(F{rr}))<0.0005,"相符",IF(N(F{rr})>0,"盘盈","盘亏"))))')
    cf_bad(ws, f'K{D0}:K{D0 + n_show - 1}', f'K{D0}="盘亏"')
    cf_remind(ws, f'K{D0}:K{D0 + n_show - 1}', f'K{D0}="没盘点"')
    tr = D0 + n_show
    total(ws, tr, 'A', '合计')
    for c_ in ('F', 'H', 'I'):
        total(ws, tr, c_, f'=SUM({c_}{D0}:{c_}{tr - 1})', MONEY if c_ == 'H' else QTY)
    ROWS['pd_total'] = tr
    for i, t in enumerate(['盘点人：', '监盘人：', '复核：', '日期：']):
        plain(ws, tr + 2, CL(1 + i * 3), t).font = F_TOTAL


# ===================================================================================== 加工成本
def build_jgb(ws, r):
    title(ws, '加工成本（加工费用怎么分摊、每张加工单的成本、实际配比）', 'P')
    note(ws, '首页选的公司（合计＝所有公司）和月份。① 本月加工费用＝资金台帐、费用登记里类型＝加工费用的＋工资表岗位＝加工的工资＋用途＝加工的设备折旧，'
             '按本月所有加工单的产出吨数平均分（每吨加工费）。② 每张加工单：投料按当时的移动加权平均价出库，加上分摊的加工费＝产出的成本。'
             '③ 实际配比：加工单记的投料，加上本月盘点的差额（盘亏通常是加工多用了），估算原料实际用了多少、各占多少；配比不知道的，'
             '先按这一栏估，再回去改煤种配方表。', 'P', height=62)
    ws['A3'] = '=集团名称&"　"&月份名&"　"&IF(选司序=0,"所有公司",选司)'
    ws['A3'].font = F_SECTION
    widths(ws, {'A': 26, 'B': 13, 'C': 9, 'D': 15, 'E': 10, 'F': 11, 'G': 15, 'H': 10, 'I': 11, 'J': 30, 'K': 10, 'L': 12, 'M': 12, 'N': 13,
                'O': 10, 'P': 10})
    section(ws, 5, '① 本月加工费用')
    items = [('资金台帐：加工费用', 'pj_cash'), ('费用登记：加工费用（欠着的）', 'pj_acc'), ('加工人员工资（含公司社保）', 'pj_wage'),
             ('加工设备折旧', 'pj_dep'), ('加工费用合计', 'pj'), ('本月加工产出（吨）', 'pj_base'), ('已分摊到加工单', 'pj_alloc'),
             ('没分摊出去（本月没有加工产出）', 'pj_left')]
    for i, (label, key) in enumerate(items):
        rr = 6 + i
        fn = total if key in ('pj', 'pj_left') else plain
        fn(ws, rr, 'A', label)
        fn(ws, rr, 'B', '=' + md_sum(key, 'sel', '本月', '本月'), QTY if key == 'pj_base' else MONEY)
    plain(ws, 14, 'A', '每吨加工费')
    plain(ws, 14, 'B', '=IFERROR(B10/B11,0)', MONEY)
    # ② 加工单
    r2 = 16
    section(ws, r2, '② 本月加工单')
    heads(ws, r2 + 1, 'A', ['日期', '加工单号', '类型', '产出 1', '吨数', '单位成本', '产出 2', '吨数', '单位成本', '投料', '投料吨数', '投料成本',
                            '分摊加工费', '产出总成本', '损耗吨数', '合作项目'], height=32)
    C = Cols(JGB, 'jgk', JG1 - R0 + 1, start=30)
    for k in ('j', 'act', 'cnt', 'in_cost', 'pool', 'v1', 'v2', 'q1', 'q2', 'in_txt'):
        C.add(k)
    calc_block(ws, C, JG1 - R0 + 1)
    for j in range(1, JG1 - R0 + 2):
        rr, er = D0 + j - 1, R0 + j - 1
        e = lambda k: r.cell(JG, JGc[k], er)
        c = lambda k: f'${C[k]}{rr}'
        f = {'j': j, 'act': f'=IF(AND(N({e("ok")})=1,N({e("ym")})=本月,OR(选司序=0,N({e("co_i")})=选司序)),1,0)'}
        f['cnt'] = f'={c("act")}' if j == 1 else f'=${C["cnt"]}{rr - 1}+{c("act")}'
        g = lambda body: f'=IF({c("act")}=0,0,{body})'
        f['in_cost'] = g(f'-SUMIFS(ls_dv,ls_src,2,ls_srow,{j},ls_typ,"加工投料")')
        f['pool'] = g(f'SUMIFS(dy_inv,dy_src,2,dy_srow,{j})')
        f['v1'] = g(f'SUMIFS(ls_dv,ls_src,2,ls_srow,{j},ls_slot,4)')
        f['v2'] = g(f'SUMIFS(ls_dv,ls_src,2,ls_srow,{j},ls_slot,5)')
        f['q1'] = g(f'N({e("q1")})')
        f['q2'] = g(f'IF(N({e("o2_i")})>0,N({e("q2")}),0)')
        txt = '&'.join(f'IF(N({e(f"iq{k}_u")})>0,{e(f"i{k}_u")}&" "&TEXT({e(f"iq{k}_u")},"0.##")&"吨 ","")' for k in (1, 2, 3))
        f['in_txt'] = f'=IF({c("act")}=0,"",{txt})'
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    cnt = loc(JGB, C['cnt'], D0, D0 + JG1 - R0)
    calc = lambda k: loc(JGB, C[k], D0, D0 + JG1 - R0)
    n_show = 50
    for i in range(n_show):
        rr = r2 + 2 + i
        m = f'IFERROR(MATCH({i + 1},{cnt},0),0)'
        ent = lambda k: f'INDEX({r.jg(k)},{m})'
        g = lambda body, fm=None: plain(ws, rr, body[0], f'=IF({m}=0,"",{body[1]})', fm)
        g(('A', ent('date')), DATE)
        g(('B', f'{ent("no")}&""'))
        g(('C', f'{ent("kind")}&""'))
        g(('D', f'{ent("o1")}&""'))
        g(('E', f'INDEX({calc("q1")},{m})'), QTY)
        g(('F', f'IFERROR(INDEX({calc("v1")},{m})/INDEX({calc("q1")},{m}),"")'), MONEY)
        g(('G', f'{ent("o2")}&""'))
        g(('H', f'IF(INDEX({calc("q2")},{m})=0,"",INDEX({calc("q2")},{m}))'), QTY)
        g(('I', f'IF(INDEX({calc("q2")},{m})=0,"",INDEX({calc("v2")},{m})/INDEX({calc("q2")},{m}))'), MONEY)
        g(('J', f'INDEX({calc("in_txt")},{m})'))
        g(('K', ent('in_q')), QTY)
        g(('L', f'INDEX({calc("in_cost")},{m})'), MONEY)
        g(('M', f'INDEX({calc("pool")},{m})'), MONEY)
        g(('N', f'INDEX({calc("v1")},{m})+INDEX({calc("v2")},{m})'), MONEY)
        g(('O', ent('loss_q')), QTY)
        g(('P', f'{ent("proj")}&""'))
    tr = r2 + 2 + n_show
    total(ws, tr, 'A', '合计')
    for c_ in 'EHKLMNO':
        total(ws, tr, c_, f'=SUM({c_}{r2 + 2}:{c_}{tr - 1})', MONEY if c_ in 'LMN' else QTY)
    ROWS['jg_list'] = (r2 + 2, tr)
    # ③ 实际配比
    r3 = tr + 2
    ROWS['jg_ratio'] = r3 + 2
    section(ws, r3, '③ 原料实际用了多少（本月：加工单记的投料＋盘点差额）')
    heads(ws, r3 + 1, 'A', ['原料煤种', '加工单记的投料（吨）', '本月盘点差额（盘亏为负）', '估算实际用量（吨）', '占比（按加工单）', '占比（估算实际）', '说明'],
          height=32)
    K = Cols(JGB, 'pbk', N_COAL, start=45)
    for k in ('ci', 'name', 'used', 'diff', 'est', 'act', 'cnt'):
        K.add(k)
    calc_block(ws, K, N_COAL)
    for i in range(N_COAL):
        rr, er = D0 + i, R0 + i
        c = lambda k: f'${K[k]}{rr}'
        f = {'ci': i + 1, 'name': f'={r.cell(MZ, MZc["name"], er)}&""',
             'used': f'=-SUMIFS(ls_dq,ls_co,司条件,ls_coal,{c("ci")},ls_ym,本月,ls_typ,"加工投料")',
             'diff': f'=SUMIFS(ls_dq,ls_co,司条件,ls_coal,{c("ci")},ls_ym,本月,ls_typ,"盘点")'}
        f['est'] = f'=IF({c("used")}>0,MAX(0,{c("used")}-MIN(0,{c("diff")})),0)'
        f['act'] = f'=IF({c("used")}>0,1,0)'
        f['cnt'] = f'={c("act")}' if i == 0 else f'=${K["cnt"]}{rr - 1}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, K[k], v)
    kc = lambda k: loc(JGB, K[k], D0, D0 + N_COAL - 1)
    n3 = 15
    for i in range(n3):
        rr = r3 + 2 + i
        m = f'IFERROR(MATCH({i + 1},{kc("cnt")},0),0)'
        plain(ws, rr, 'A', f'=IF({m}=0,"",INDEX({kc("name")},{m}))')
        plain(ws, rr, 'B', f'=IF({m}=0,"",INDEX({kc("used")},{m}))', QTY)
        plain(ws, rr, 'C', f'=IF({m}=0,"",INDEX({kc("diff")},{m}))', QTY)
        plain(ws, rr, 'D', f'=IF({m}=0,"",INDEX({kc("est")},{m}))', QTY)
        plain(ws, rr, 'E', f'=IF({m}=0,"",IFERROR(B{rr}/SUM({kc("used")}),""))', PCT)
        plain(ws, rr, 'F', f'=IF({m}=0,"",IFERROR(D{rr}/SUM({kc("est")}),""))', PCT)
        plain(ws, rr, 'G', f'=IF({m}=0,"",IF(N(C{rr})<0,"盘亏 "&TEXT(-C{rr},"0.##")&" 吨，可能是加工多用了（也可能是损耗）",""))')
    plain(ws, r3 + 2 + n3, 'A', '这一栏是按「盘亏都是加工用掉的」估的：如果这个月只做一种配煤产品，各原料的「占比（估算实际）」就是实际配比；'
                                '做了好几种的，要按各产品分开记加工单才分得出来。').font = F_NOTE
    ws.merge_cells(f'A{r3 + 2 + n3}:P{r3 + 2 + n3}')
    ws.row_dimensions[r3 + 2 + n3].height = 30


# ===================================================================================== 销售汇总、采购汇总、运费汇总
def _party_summary(ws, r, sheet, mode):
    C = Cols(sheet, {'xs': 'xsk', 'cg': 'cgk', 'yf': 'yfk'}[mode], N_PARTY, start=30)
    rb, zj = r.rb, r.zj
    yr = f'{rb("ym")},">="&年初月,{rb("ym")},c_le'
    yz = f'{zj("ym")},">="&年初月,{zj("ym")},c_le'
    if mode == 'xs':
        keys = ['P', 'name', 'kind', 'pco', 'trips', 'qty', 'gross', 'net', 'gp', 'recv', 'bal', 'credit', 'inv_y', 'unbilled', 'book', 'last1',
                'last2', 'act', 'cnt']
    elif mode == 'cg':
        keys = ['P', 'name', 'kind', 'pco', 'trips', 'qty', 'gross', 'net', 'paid', 'bal', 'inv_y', 'unbilled', 'book', 'last1', 'last2', 'act',
                'cnt']
    else:
        keys = ['P', 'name', 'kind', 'trips', 'fq', 'drv', 'gross', 'vat', 'paid', 'bal', 'inv_y', 'unbilled', 'last1', 'act', 'cnt']
    for k in keys:
        C.add(k)
    calc_block(ws, C, N_PARTY)
    for i in range(N_PARTY):
        rr, er = D0 + i, R0 + i
        c = lambda k: f'${C[k]}{rr}'
        P = c('P')
        e = lambda k: r.cell(WL, WLc[k], er)
        f = {'P': i + 1, 'name': f'={e("name")}&""', 'kind': f'={e("kind")}&""'}
        if 'pco' in keys:
            f['pco'] = f'=N({e("co_i")})'
        g = lambda body: f'=IF({c("name")}="",0,{body})'
        wd_bal = f'INDEX(wd_h_sel,{P})'
        if mode == 'xs':
            cnt2 = lambda t: f'COUNTIFS({rb("cus_i")},{P},{rb("co_i")},司条件,{rb("ok")},1,{rb("type")},"{t}",{yr})'
            sm = lambda col_, t: f'SUMIFS({rb(col_)},{rb("cus_i")},{P},{rb("co_i")},司条件,{rb("ok")},1,{rb("type")},"{t}",{yr})'
            f['trips'] = g(f'{cnt2("销售")}+{cnt2("直发")}')
            f['qty'] = g(f'{sm("sq_u", "销售")}+{sm("sq_u", "直发")}')
            f['gross'] = g(f'{sm("s_gross", "销售")}+{sm("s_gross", "直发")}+{sm("s_gross", "销售调价")}')
            f['net'] = g(f'{sm("s_net", "销售")}+{sm("s_net", "直发")}+{sm("s_net", "销售调价")}')
            f['gp'] = g(f'SUMIFS(cc_gp_v,cc_cus_i,{P},cc_co_i,司条件,cc_ym,">="&年初月,cc_ym,c_le)')
            f['recv'] = g(f'-SUMIFS({zj("net")},{zj("party_i")},{P},{zj("co_i")},司条件,{zj("type")},"收款",{zj("ok")},1,{zj("chk")},0,{yz})')
            f['bal'] = g(wd_bal)
            f['credit'] = g(f'N({e("credit_u")})')
            f['inv_y'] = g(f'SUMIFS({r.xx("total")},{r.xx("party_i")},{P},{r.xx("co_i")},司条件,{r.xx("ok")},1,{r.xx("ym")},">="&年初月,'
                           f'{r.xx("ym")},c_le)')
            allg = f'SUMIFS({rb("s_gross")},{rb("cus_i")},{P},{rb("co_i")},司条件,{rb("ok")},1,{rb("ym")},c_le)'
            alli = f'SUMIFS({r.xx("total")},{r.xx("party_i")},{P},{r.xx("co_i")},司条件,{r.xx("ok")},1,{r.xx("ym")},c_le)'
            allr = f'SUMIFS({zj("net")},{zj("party_i")},{P},{zj("co_i")},司条件,{zj("type")},"收款",{zj("ok")},1,{zj("chk")},0,{zj("ym")},c_le)'
            open_ = f'(SUMIFS({r.qw("ar")},{r.qw("party_i")},{P},{r.qw("co_i")},司条件)-SUMIFS({r.qw("ap")},{r.qw("party_i")},{P},{r.qw("co_i")},司条件))'
            f['unbilled'] = g(f'{allg}-{alli}')
            f['book'] = g(f'{open_}+{alli}-{allr}')
            f['last1'] = g(f'_xlfn.MAXIFS({rb("date")},{rb("cus_i")},{P},{rb("co_i")},司条件,{rb("ok")},1,{rb("ym")},c_le)')
            f['last2'] = g(f'_xlfn.MAXIFS({zj("date")},{zj("party_i")},{P},{zj("co_i")},司条件,{zj("type")},"收款",{zj("ok")},1,{zj("ym")},c_le)')
            f['act'] = (f'=IF(AND({c("name")}<>"",OR({c("kind")}="客户",{c("kind")}="内部公司",{c("trips")}>0),OR({c("trips")}>0,'
                        f'ABS({c("bal")})>0.005,{c("recv")}<>0,{c("inv_y")}<>0)),1,0)')
        elif mode == 'cg':
            pco = c('pco')
            cnt2 = lambda t: f'COUNTIFS({rb("sup_i")},{P},{rb("co_i")},司条件,{rb("ok")},1,{rb("type")},"{t}",{yr})'
            sm = lambda col_, t: f'SUMIFS({rb(col_)},{rb("sup_i")},{P},{rb("co_i")},司条件,{rb("ok")},1,{rb("type")},"{t}",{yr})'
            ic = lambda col_: f'IF({pco}>0,SUMIFS({rb(col_)},{rb("co_i")},{pco},{rb("to_i")},司条件,{rb("ok")},1,{yr}),0)'
            f['trips'] = g(f'{cnt2("采购")}+{cnt2("直发")}+IF({pco}>0,COUNTIFS({rb("co_i")},{pco},{rb("to_i")},司条件,{rb("ok")},1,'
                           f'{rb("in2_q")},">0",{yr}),0)')
            f['qty'] = g(f'{sm("bq_u", "采购")}+{sm("bq_u", "直发")}+{ic("in2_q")}')
            f['gross'] = g(f'{sm("b_gross", "采购")}+{sm("b_gross", "直发")}+{sm("b_gross", "采购调价")}+{ic("s_gross")}')
            f['net'] = g(f'{sm("b_net", "采购")}+{sm("b_net", "直发")}+{sm("b_net", "采购调价")}+{ic("s_net")}')
            f['paid'] = g(f'SUMIFS({zj("net")},{zj("party_i")},{P},{zj("co_i")},司条件,{zj("type")},"付款",{zj("ok")},1,{zj("chk")},0,{yz})*-1')
            f['bal'] = g(f'-{wd_bal}')
            f['inv_y'] = g(f'SUMIFS({r.jx("total")},{r.jx("party_i")},{P},{r.jx("co_i")},司条件,{r.jx("ok")},1,{r.jx("ym")},">="&年初月,'
                           f'{r.jx("ym")},c_le)')
            allg = (f'SUMIFS({rb("b_gross")},{rb("sup_i")},{P},{rb("co_i")},司条件,{rb("ok")},1,{rb("ym")},c_le)'
                    f'+IF({pco}>0,SUMIFS({rb("s_gross")},{rb("co_i")},{pco},{rb("to_i")},司条件,{rb("ok")},1,{rb("ym")},c_le),0)')
            alli = f'SUMIFS({r.jx("total")},{r.jx("party_i")},{P},{r.jx("co_i")},司条件,{r.jx("ok")},1,{r.jx("ym")},c_le)'
            allp = f'-SUMIFS({zj("net")},{zj("party_i")},{P},{zj("co_i")},司条件,{zj("type")},"付款",{zj("ok")},1,{zj("chk")},0,{zj("ym")},c_le)'
            open_ = f'(SUMIFS({r.qw("ap")},{r.qw("party_i")},{P},{r.qw("co_i")},司条件)-SUMIFS({r.qw("ar")},{r.qw("party_i")},{P},{r.qw("co_i")},司条件))'
            f['unbilled'] = g(f'{allg}-{alli}')
            f['book'] = g(f'{open_}+{alli}-({allp})')
            f['last1'] = g(f'_xlfn.MAXIFS({rb("date")},{rb("sup_i")},{P},{rb("co_i")},司条件,{rb("ok")},1,{rb("ym")},c_le)')
            f['last2'] = g(f'_xlfn.MAXIFS({zj("date")},{zj("party_i")},{P},{zj("co_i")},司条件,{zj("type")},"付款",{zj("ok")},1,{zj("ym")},c_le)')
            f['act'] = (f'=IF(AND({c("name")}<>"",{c("kind")}<>"客户",{c("kind")}<>"承运商",OR({c("trips")}>0,ABS({c("bal")})>0.005,'
                        f'{c("paid")}<>0,{c("inv_y")}<>0)),1,0)')
        else:
            sm = lambda col_: f'SUMIFS({rb(col_)},{rb("car_i")},{P},{rb("co_i")},司条件,{rb("ok")},1,{yr})'
            f['trips'] = g(f'COUNTIFS({rb("car_i")},{P},{rb("co_i")},司条件,{rb("ok")},1,{rb("f_drv")},"<>0",{yr})')
            f['fq'] = g(sm('fq_u'))
            f['drv'] = g(sm('f_drv'))
            f['gross'] = g(sm('f_gross'))
            f['vat'] = g(sm('f_vat'))
            f['paid'] = g(f'SUMIFS({zj("net")},{zj("party_i")},{P},{zj("co_i")},司条件,{zj("type")},"付款",{zj("ok")},1,{zj("chk")},0,{yz})*-1')
            f['bal'] = g(f'-{wd_bal}')
            f['inv_y'] = g(f'SUMIFS({r.jx("total")},{r.jx("party_i")},{P},{r.jx("co_i")},司条件,{r.jx("ok")},1,{r.jx("ym")},">="&年初月,'
                           f'{r.jx("ym")},c_le)')
            allg = f'SUMIFS({rb("f_gross")},{rb("car_i")},{P},{rb("co_i")},司条件,{rb("ok")},1,{rb("ym")},c_le)'
            alli = f'SUMIFS({r.jx("total")},{r.jx("party_i")},{P},{r.jx("co_i")},司条件,{r.jx("ok")},1,{r.jx("ym")},c_le)'
            f['unbilled'] = g(f'{allg}-{alli}')
            f['last1'] = g(f'_xlfn.MAXIFS({rb("date")},{rb("car_i")},{P},{rb("co_i")},司条件,{rb("ok")},1,{rb("ym")},c_le)')
            f['act'] = (f'=IF(AND({c("name")}<>"",OR({c("kind")}="承运商",{c("trips")}>0),OR({c("trips")}>0,ABS({c("bal")})>0.005,'
                        f'{c("paid")}<>0)),1,0)')
        f['cnt'] = f'={c("act")}' if i == 0 else f'=${C["cnt"]}{rr - 1}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    return C


def _summary_sheet(ws, r, sheet, mode, ttl, txt, vis, hdr):
    title(ws, ttl, CL(len(hdr)))
    note(ws, txt, CL(len(hdr)), height=50)
    ws['A3'] = '=集团名称&"　"&选年&"年1月～"&选月&"月　"&IF(选司序=0,"所有公司",选司)'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', hdr, height=36)
    widths(ws, dict({'A': 30}, **{CL(i): 13 for i in range(2, len(hdr) + 1)}))
    ws.freeze_panes = 'B6'
    C = _party_summary(ws, r, sheet, mode)
    cnt = loc(sheet, C['cnt'], D0, D0 + N_PARTY - 1)
    n_show = 150
    fm = {k: (INT if k == 'trips' else (QTY if k in ('qty', 'fq') else (DATE if k.startswith('last') else MONEY))) for _, k in vis}
    list_rows(ws, cnt, n_show, D0, vis, lambda k, m: (f'IF(INDEX({loc(sheet, C[k], D0, D0 + N_PARTY - 1)},{m})=0,"",'
                                                      f'INDEX({loc(sheet, C[k], D0, D0 + N_PARTY - 1)},{m}))') if k.startswith('last') else
              f'INDEX({loc(sheet, C[k], D0, D0 + N_PARTY - 1)},{m})', fm)
    tr = D0 + n_show
    total(ws, tr, 'A', '合计')
    for c_, k in vis[1:]:
        if not k.startswith('last') and k not in ('credit',):
            total(ws, tr, c_, f'=SUM({c_}{D0}:{c_}{tr - 1})', fm[k])
    plain(ws, tr + 1, 'A', f'=IF(MAX({cnt})>{n_show},"只列了前 {n_show} 个单位","")').font = F_WARN
    ROWS[f'{mode}_total'] = tr
    return C, tr


def build_xsh(ws, r):
    vis = [('A', 'name'), ('B', 'trips'), ('C', 'qty'), ('D', 'gross'), ('E', 'net'), ('F', 'gp'), ('H', 'recv'), ('I', 'bal'), ('J', 'credit'),
           ('L', 'inv_y'), ('M', 'unbilled'), ('N', 'book'), ('O', 'last1'), ('P', 'last2')]
    hdr = ['客户', '车数', '销售数量', '销售额（含税）', '收入（不含税）', '毛利', '吨煤毛利', '本年回款', '应收余额（负＝预收）', '信用额度', '额度提醒',
           '本年开票', '累计没开票', '账面应收（按开票）', '最后发货', '最后回款']
    C, tr = _summary_sheet(ws, r, XSH, 'xs', '销售汇总（应收：按客户）',
                           '本年到首页选的月：每个客户卖了多少车、多少吨、多少钱、毛利（车次利润），回款，月底还欠多少（实物应收＝按发货结算）、'
                           '开了多少票、还有多少没开票，账面应收＝开票金额－回款（跟代账会计的账对）。应收超过信用额度标红。点客户名可以去【往来对账】出对账单。',
                           vis, hdr)
    for i in range(150):
        rr = D0 + i
        plain(ws, rr, 'G', f'=IF(OR(A{rr}="",N(C{rr})=0),"",F{rr}/C{rr})', MONEY)
        plain(ws, rr, 'K', f'=IF(A{rr}="","",IF(AND(N(J{rr})>0,N(I{rr})>N(J{rr})),"超额度",IF(AND(N(J{rr})>0,N(I{rr})>0.8*N(J{rr})),"快到额度","")))')
    cf_bad(ws, f'K{D0}:K{D0 + 149}', f'K{D0}="超额度"')
    cf_remind(ws, f'K{D0}:K{D0 + 149}', f'K{D0}="快到额度"')


def build_cgh(ws, r):
    vis = [('A', 'name'), ('B', 'trips'), ('C', 'qty'), ('D', 'gross'), ('E', 'net'), ('F', 'paid'), ('G', 'bal'), ('H', 'inv_y'), ('I', 'unbilled'),
           ('J', 'book'), ('K', 'last1'), ('L', 'last2')]
    hdr = ['供应商', '车数', '采购数量', '采购额（含税）', '采购额（不含税）', '本年付款', '应付余额（负＝预付）', '本年到票', '累计没到票', '账面应付（按到票）',
           '最后进货', '最后付款']
    _summary_sheet(ws, r, CGH, 'cg', '采购汇总（应付：按供应商）',
                   '本年到首页选的月：每个供应商进了多少车、多少吨、多少钱，付了多少，月底还欠多少（负数＝预付的煤款、定金），收了多少进项票、还有多少没到票，'
                   '账面应付＝到票金额－付款。集团内的公司卖给我们的也在这里（类型＝内部公司）。', vis, hdr)


def build_yfh(ws, r):
    vis = [('A', 'name'), ('B', 'trips'), ('C', 'fq'), ('D', 'drv'), ('E', 'gross'), ('F', 'vat'), ('G', 'paid'), ('H', 'bal'), ('I', 'inv_y'),
           ('J', 'unbilled'), ('K', 'last1')]
    hdr = ['承运商', '车数', '运费数量（吨）', '应付司机运费', '运费价税合计', '运费进项税', '本年付款', '应付余额（负＝预付）', '本年到票', '累计没到票', '最后一车']
    _summary_sheet(ws, r, YFH, 'yf', '运费汇总（按承运商、平台）',
                   '日报每一车的运费：司机运费（运费单价×运费数量＋补助－信息费－装卸费＋奖罚－亏吨扣款，抹零的抹到 10 元），网络货运平台按税点算价税合计、'
                   '9% 进项税；付了多少、还欠多少、到了多少票。', vis, hdr)
