"""Compare the report sheets of the recalculated merged book with the model (tmodel112b.Rep), cell by cell: the hidden 底稿 sheets column by
column, then every visible report (首页, 利润表, 月度利润, 资产负债表, 单车利润, 车辆台账, 证照提醒, 客户统计, 应收账款, 应付账款, 外部车结算,
往来对账单, 司机汇总, 资金日记账, 商贸汇总, 费用明细)."""
from openpyxl.utils import get_column_letter as CL
from layout112 import *
from tmodel112 import rnd, N, T, isnum, from_ser
import rbase112 as RB
from rbase112 import ROWS
import ledger112b as LB
import report112 as R1
import report112b as R2
import report112c as R3

C_ = CT


def cn_int(n):
    t = ' 壹贰叁肆伍陆柒捌玖'
    unit = {1: '仟', 2: '佰', 3: '拾', 4: '亿' if n >= 100000000 else '', 5: '仟', 6: '佰', 7: '拾',
            8: '万' if (n // 10000) % 10000 > 0 else '', 9: '仟', 10: '佰', 11: '拾'}
    raw = ''
    for k in range(1, 13):
        dg = (n % 10 ** (13 - k)) // 10 ** (12 - k)
        raw += t[dg] + unit.get(k, '')
    s1 = raw.replace(' 仟', ' ').replace(' 佰', ' ').replace(' 拾', ' ')
    s1 = ' '.join(w for w in s1.split(' ') if w)
    return s1.replace(' 亿', '亿').replace(' 万', '万').replace(' ', '零')


def cn_upper(x):
    c = int(rnd(abs(x) * 100, 0))
    if c == 0:
        return '零元整'
    yuan, jiao, fen = c // 100, (c % 100) // 10, c % 10
    D = '零壹贰叁肆伍陆柒捌玖'
    s = ('负' if x < 0 else '') + (cn_int(yuan) + '元' if yuan > 0 else '')
    if c % 100 == 0:
        return s + '整'
    s += (D[jiao] + '角') if jiao > 0 else ('零' if yuan > 0 else '')
    s += (D[fen] + '分') if fen > 0 else '整'
    return s


def blank_if(cond, v):
    return '' if cond else v


# ===================================================================== hidden sheets
def hidden(C, E, R):
    lbv = [E.open, E.remind, E.days, R.last_m, E.last_date, max(1, E.alloc), E.stock0, R.name, R.Y, R.M, R.ms, R.m0, R.y1, R.cur, R.e,
           1 if 1 <= R.ms <= N_MON else 0, R.month_end, None, None, R.rcode, R.s0, R.s1, R.seg_name, R.spre, R.sd0, R.sd1, R.e_dep]
    from tmodel112 import ser
    import datetime as dt
    lbv[17] = ser(dt.date(R.Y, R.M, 1))
    lbv[18] = ser(dt.date(R.Y, 1, 1))
    for i, v in enumerate(lbv):
        C.check(RB.LB, f'B{3 + i}', v, f'lb{i}')
    for m, x in R.md.items():
        rr = LB.D0 + m - 1
        for k, _ in LB.MD_ITEMS:
            C.check(RB.MD, f'{LB.MDc[k]}{rr}', x[k], f'md {k} m{m}')
    for x in R.cv:
        rr = LB.D0 + x.j - 1
        for k, _ in LB.CV_ITEMS:
            C.check(RB.CLD, f'{LB.CVc[k]}{rr}', x[k], f'cv {k}')
    for x in R.wl:
        rr = LB.D0 + x.j - 1
        for k, _ in LB.WL_ITEMS:
            C.check(RB.WLD, f'{LB.WLc[k]}{rr}', x[k], f'wl {k}')
    for x in R.rd:
        rr = LB.D0 + x.j - 1
        for k, _ in LB.RY_ITEMS:
            C.check(RB.RYD, f'{LB.RYDc[k]}{rr}', x[k], f'rd {k}')
    for x in R.zh:
        rr = LB.D0 + x.j - 1
        for k, _ in LB.ZH_ITEMS:
            C.check(RB.ZHD, f'{LB.ZHc[k]}{rr}', x[k], f'zh {k}')
    for i, x in enumerate(R.tx):
        rr = LB.D0 + i
        for col_, k in zip('DEFGH', ['due', 'name', 'days', 'flag', 'key']):
            C.check(RB.TXD, f'{col_}{rr}', x[k], f'tx {k}')
    # 对账底稿、台账底稿
    nsrc = len(LB.DZ_SRC)
    kc, sc, rc = CL(2 + nsrc), CL(3 + nsrc), CL(4 + nsrc)
    srcs = [s for _, s in LB.DZ_SRC]
    for k in range(1, RB.N_LIST + 1):
        rr = LB.D0 + k - 1
        if k <= len(R.dz_list):
            key, s, j, _ = R.dz_list[k - 1]
            C.check(RB.DZD, f'{kc}{rr}', key, 'dk key')
            C.check(RB.DZD, f'{sc}{rr}', srcs.index(s) + 1, 'dk src')
            C.check(RB.DZD, f'{rc}{rr}', j, 'dk row')
        else:
            C.check(RB.DZD, f'{kc}{rr}', 0, 'dk key')
    nsrc = len(LB.TZ_SRC)
    kc, sc, rc = CL(2 + nsrc), CL(3 + nsrc), CL(4 + nsrc)
    srcs = [s for _, s in LB.TZ_SRC]
    for k in range(1, RB.N_TLIST + 1):
        rr = LB.D0 + k - 1
        if k <= len(R.t_list):
            key, s, j = R.t_list[k - 1]
            C.check(RB.TZD, f'{kc}{rr}', key, 'tk key')
            C.check(RB.TZD, f'{sc}{rr}', srcs.index(s) + 1, 'tk src')
            C.check(RB.TZD, f'{rc}{rr}', j, 'tk row')
        else:
            C.check(RB.TZD, f'{kc}{rr}', 0, 'tk key')
    for k in range(1, RB.N_GOODS + 1):
        C.check(RB.HWD, f'E{LB.D0 + k - 1}', R.hw[k - 1] if k <= len(R.hw) else '', 'goods')


# ===================================================================== balance sheet
def bs_values(E, R, side):
    t = R.e if side == 'e' else R.m0
    zh = [x.be if side == 'e' else x.by for x in R.zh]
    ztype = [x.type for x in R.zh]
    wl_h = [x.he if side == 'e' else x.hy for x in R.wl]
    wl_o = [x.oe if side == 'e' else x.oy for x in R.wl]
    wtype = [x.type for x in R.wl]
    rd_b = [x.be if side == 'e' else x.by for x in R.rd]
    rd_w = [x.we if side == 'e' else x.wy for x in R.rd]
    zsum = lambda eff: sum(r.net for r in E.zj if r.eff == eff and 1 <= r.mi <= t)
    car = E.qc_sum(6) + sum(x.isnew_e if side == 'e' else x.isnew_y for x in R.cv) - \
        sum(x.disp_e if side == 'e' else x.disp_y for x in R.cv) + zsum(C_['购车'])
    dc = -sum(r.net for r in E.zj if r.ok == 1 and r.eff == 0 and 1 <= r.mi <= t)
    stock = E.stock0 if t < 1 else R.md[t].s_stock
    pp = sum(R.prepaid(r, t) for r in E.fy)
    nbv = sum(x.nbv_e if side == 'e' else x.nbv_y for x in R.cv)
    tax = E.qc_sum(3) + R.md_sum('t_ftax', 1, t) + R.md_sum('s_tax', 1, t) + zsum(C_['缴税'])
    v = {}
    v['货币资金（对公、现金、微信、私卡正数）'] = sum(z for z, ty in zip(zh, ztype) if ty != 2) + sum(z for z, ty in zip(zh, ztype) if ty == 2 and z > 0)
    v['应收账款（客户欠的运费、货款）'] = sum(h for h, ty in zip(wl_h, wtype) if ty == 1 and h > 0)
    v['预付账款（预存加气站、预付供应商…）'] = sum(h for h, ty in zip(wl_h, wtype) if ty != 1 and h > 0)
    v['司机备用金（司机手上公司的钱）'] = sum(b for b in rd_b if b > 0)
    v['其他应收款（押金、借支）'] = sum(o for o in wl_o if o > 0) + E.qc_sum(4)
    v['应收车款（卖车还没收的）'] = max(0, -car)
    v['待查（资金台帐没分对类的，钱出去了）'] = max(0, dc)
    v['商贸库存'] = stock
    v['待摊费用（保险等还没摊完的）'] = pp
    v['车辆净值（原值－累计折旧）'] = nbv
    assets = sum(v.values())
    v['资产合计'] = assets
    L = {}
    L['应付账款（欠加气站、修理厂、外部车、供应商）'] = -sum(h for h, ty in zip(wl_h, wtype) if ty != 1 and h < 0)
    L['预收账款（客户预付的）'] = -sum(h for h, ty in zip(wl_h, wtype) if ty == 1 and h < 0)
    L['应付工资'] = sum(rd_w)
    L['公司欠司机的报销款'] = -sum(b for b in rd_b if b < 0)
    L['应交税费（按税点算的－交的）'] = tax
    L['借款'] = E.qc_sum(1) + zsum(C_['借款'])
    L['其他应付款（押金、私卡垫付…）'] = -sum(o for o in wl_o if o < 0) + E.qc_sum(5) - sum(z for z, ty in zip(zh, ztype) if ty == 2 and z < 0)
    L['应付车款（买车还没付的）'] = max(0, car)
    L['待查（资金台帐没分对类的，钱进来了）'] = max(0, -dc)
    liab = sum(L.values())
    v.update(L)
    v['负债合计'] = liab
    open_net = (sum(x.open for x in R.zh) + sum(x.h0 for x in R.wl if x.ok == 1) + sum(u.o0 for u in E.dw if u.ok == 1)
                + sum(p.b0 for p in E.ry if p.ok == 1) - sum(p.w0 for p in E.ry if p.ok == 1) + sum(c.onet for c in E.cl if c.ok == 1)
                + E.stock0 + sum(R.prepaid(r, 0) for r in E.fy) + E.qc_sum(4) - E.qc_sum(1) - E.qc_sum(3) - E.qc_sum(5) - E.qc_sum(6))
    R.open_net = open_net
    v['实收资本'] = E.qc_sum(2) + zsum(C_['股东投入'])
    v['未分配利润（开账倒算＋开账以来利润－股东取款）'] = open_net - E.qc_sum(2) + R.md_sum('c_pro', 1, t) + zsum(C_['股东取款'])
    eq = v['实收资本'] + v['未分配利润（开账倒算＋开账以来利润－股东取款）']
    v['所有者权益合计'] = eq
    v['负债和所有者权益合计'] = liab + eq
    v['核对（资产合计－负债和所有者权益合计，要是 0）'] = rnd(assets - (liab + eq))
    return v


def sheet_zc(C, E, R):
    ve, vy = bs_values(E, R, 'e'), bs_values(E, R, 'y')
    for text, rr in ROWS['zc'].items():
        if text in ve:
            C.check(RB.ZC, f'B{rr}', ve[text], 'bs e ' + text[:8])
            C.check(RB.ZC, f'C{rr}', vy[text], 'bs y ' + text[:8])
    C.check(RB.ZC, 'F2', R.open_net, 'open_net')
    chk = ROWS['zc_check']
    C.check(RB.ZC, f'B{chk}', 0, 'bs balanced e')
    C.check(RB.ZC, f'C{chk}', 0, 'bs balanced y')
    R.bs_e = ve


# ===================================================================== 利润表、月度利润
def sheet_lr(C, E, R):
    vm = lambda k: R.md_at(k, R.cur)
    vy = lambda k: R.md_sum(k, R.y1, R.e)
    for (text, style, segs), (_, rr) in zip(R1.PL, ROWS['lr_lines']):
        for blk, val in ((0, vm), (1, vy)):
            base = 2 + blk * 5
            vals = []
            for s in R1.SEGS:
                parts = segs.get(s, [])
                vals.append(sum((val(k) if sg == '+' else -val(k)) for sg, k in parts))
            if style == 2:
                C.check(RB.LR, f'{CL(base)}{rr}', vals[0], f'pl ref {text[:6]}')
                C.check(RB.LR, f'{CL(base + 4)}{rr}', vals[0], f'pl ref tot {text[:6]}')
                continue
            for j_, v in enumerate(vals):
                C.check(RB.LR, f'{CL(base + j_)}{rr}', v, f'pl {text[:8]} {R1.SEGS[j_]}{blk}')
            C.check(RB.LR, f'{CL(base + 4)}{rr}', sum(vals), f'pl {text[:8]} tot{blk}')


def sheet_yl(C, E, R):
    import datetime as dt
    o = from_ser(E.open)
    rr = 4
    for text, k, style in R1.YL_ROWS:
        tot = 0
        for m in range(1, 13):
            idx = (R.Y - o.year) * 12 + m - o.month + 1
            if 1 <= idx <= N_MON and idx <= R.ms:
                x = R.md[idx]
                if isinstance(k, tuple):
                    v = sum(x[q] for q in k)
                elif k == 'veh':
                    v = sum(x[f'g{g}'] for g in range(1, N_VG + 1))
                elif k == 'sm':
                    v = x.s_rv + x.s_mat
                else:
                    v = x[k]
                tot += v
            else:
                v = ''
            C.check(RB.YL, f'{CL(1 + m)}{rr}', v, f'yl {text[:6]} {m}')
        C.check(RB.YL, f'N{rr}', tot, f'yl {text[:6]} tot')
        rr += 1


# ===================================================================== 首页
def sheet_home(C, E, R):
    H = ROWS['home']
    for text, k in [('运输收入', 't_inc'), ('运输利润', 't_pro'), ('商贸收入', 's_inc'), ('商贸利润', 's_pro'), ('公共费用（净）', '-p_pro'),
                    ('公司利润', 'c_pro')]:
        neg = k.startswith('-')
        kk = k.lstrip('-')
        sg = -1 if neg else 1
        C.check(RB.HOME, f'B{H[text]}', sg * R.md_at(kk, R.cur), 'home ' + text)
        C.check(RB.HOME, f'C{H[text]}', sg * R.md_sum(kk, R.y1, R.e), 'home y ' + text)
    bs = R.bs_e
    vals = {'资金（所有账户）': sum(x.be for x in R.zh), '应收账款': bs['应收账款（客户欠的运费、货款）'],
            '应付账款（含外部车）': bs['应付账款（欠加气站、修理厂、外部车、供应商）'],
            '其中：外部车主还没付的': -sum(x.he for x in R.wl if x.type == 3 and x.he < 0),
            '司机备用金（司机手上的）': bs['司机备用金（司机手上公司的钱）'], '公司欠司机的报销款': bs['公司欠司机的报销款'],
            '应付工资': bs['应付工资'], '商贸库存': bs['商贸库存'], '资产负债表核对（要是 0）': bs['核对（资产合计－负债和所有者权益合计，要是 0）']}
    for text, v in vals.items():
        C.check(RB.HOME, f'B{H[text]}', v, 'home ' + text)
    C.check(RB.HOME, f'B{H["已经过期的"]}', sum(1 for x in R.tx if x.flag == 1 and x.days != '' and x.days < 0), 'home expired')
    C.check(RB.HOME, f'B{H["快到期的"]}', sum(1 for x in R.tx if x.flag == 1 and x.days != '' and x.days >= 0), 'home soon')
    for sh, rr in ROWS['home_cnt'].items():
        C.check(RB.HOME, f'B{rr}', E.cnt[sh][0], 'home red ' + sh)
        C.check(RB.HOME, f'C{rr}', E.cnt[sh][1], 'home warn ' + sh)
    C.check(RB.HOME, f'B{H["待查"]}', -sum(r.net for r in E.zj if r.ok == 1 and r.eff == 0), 'home 待查')
    lastd = from_ser(E.last_date)
    C.check(RB.HOME, 'G4', f'最后记账：{lastd.year}-{lastd.month}-{lastd.day}' if E.last_date > 0 else '最后记账：还没有', 'home G4')


# ===================================================================== 单车利润、车辆台账、证照提醒
def sheet_dc(C, E, R):
    col = {k: CL(1 + j) for j, (k, _, _, _) in enumerate(R2.DC_COLS)}
    rows = ROWS['dc']
    for text, flag in (('自有车合计', 'lo'), ('外部车合计', 'le')):
        for k in R2.DC_NUM:
            C.check(RB.DC, f'{col[k]}{rows[text]}', sum(x[k] for x in R.cv if x[flag] == 1), f'dc {text} {k}')
    tp = R.md_sum('t_pro', R.s0, R.s1)
    p5 = sum(x.pro for x in R.cv if x.lo == 1)
    p6 = sum(x.pro for x in R.cv if x.le == 1)
    C.check(RB.DC, f'{col["pro"]}{rows["不分车的"]}', tp - p5 - p6, 'dc 不分车')
    C.check(RB.DC, f'{col["pro"]}{rows["运输利润"]}', tp, 'dc 运输利润')
    for k in ('n', 'wt', 'vol', 'rev', 'ext'):
        C.check(RB.DC, f'{col[k]}{rows["运输利润"]}', sum(x[k] for x in R.cv if x.lo == 1) + sum(x[k] for x in R.cv if x.le == 1), f'dc tot {k}')
    own = [x for x in R.cv if x.lo == 1]
    ext = [x for x in R.cv if x.le == 1]
    lst = own + ext
    r0 = ROWS['dc_r0']
    for k in range(1, R2.N_DC + 1):
        rr = r0 + k - 1
        x = lst[k - 1] if k <= len(lst) else None
        for k2, h, w, f in R2.DC_COLS:
            if x is None:
                want = ''
            elif k2 == 'own':
                want = '自有' if x.own == 1 else '外部'
            else:
                want = x[k2]
            C.check(RB.DC, f'{col[k2]}{rr}', want, f'dc list {k2}')


def sheet_tz(C, E, R):
    pos = ROWS['tz_sum']
    j = R.t_j
    lst = R.t_list
    rows_of = {'ly': E.ly, 'fy': E.fy, 'zj': E.zj, 'gz': E.gz, 'tz': E.tz}
    get = lambda s, i: rows_of[s][i - 1]
    lys = [get(s, i) for _, s, i in lst if s == 'ly']
    zjs = [get(s, i) for _, s, i in lst if s == 'zj']
    gzs = [get(s, i) for _, s, i in lst if s == 'gz']
    tzs = [get(s, i) for _, s, i in lst if s == 'tz']
    vc = lambda r: -r.net if (r.eff == C_['车辆费用'] and r.ded == 0) else 0
    v = {'趟数': len(lys), '净重（吨）': sum(N(r.net) for r in lys), '方数': sum(N(r.vol) for r in lys),
         '运费收入': sum(r.fnet for r in lys), '外部车运费': sum(r.eu for r in lys)}
    for g in range(1, N_VG + 1):
        v[VG[g - 1]] = (sum(R.amort(r, R.t_m0, R.t_m1) for r in E.fy if r.v == j and j > 0 and r.grp == g)
                        + sum(vc(r) for r in zjs if r.grp == g))
    v['工资（提成＋工资表）'] = sum(r.cu for r in lys) + sum(N(r.total) for r in gzs)
    c = E.cl[max(1, j) - 1]
    if j == 0:
        v['折旧'] = 0
    else:
        v['折旧'] = max(0, R.dcum(c, min(R.t_m1, R.last_m)) - R.dcum(c, min(R.t_m0 - 1, R.last_m)))
    v['折让扣款（＋收入）'] = (sum(r.amt for r in tzs if r.typ == 5) - sum(r.amt for r in tzs if r.typ == 1)
                         + sum(r.amt for r in tzs if r.typ == 2))
    costs = v['外部车运费'] + sum(v[g] for g in VG) + v['工资（提成＋工资表）'] + v['折旧']
    v['利润'] = v['运费收入'] - costs + v['折让扣款（＋收入）']
    for text, ref in pos.items():
        C.check(RB.TZB, ref, v[text], 'tz ' + text)
    r0 = ROWS['tz_r0']
    for k in range(1, RB.N_TLIST + 1):
        rr = r0 + k - 1
        if k > len(lst):
            for jx in range(len(R2.TZ_COLS)):
                C.check(RB.TZB, f'{CL(1 + jx)}{rr}', '', 'tz list blank')
            continue
        key, s, i = lst[k - 1]
        r = get(s, i)
        txt = lambda x: '' if x is None else str(x)
        if s == 'ly':
            date, kind = r.du, '拉运'
            memo = f'{txt(r.goods)} {txt(r["from"])}→{txt(r.to)}' + ('' if txt(r.cust) == '' else ' ' + txt(r.cust)) + ('（商贸自运）' if r.isin == 1 else '')
            wt, vol, inc = N(r.net), N(r.vol), r.fnet
            out = cnt = r.eu + r.cu
            note = '外部车运费' if r.eu != 0 else (f'提成（{txt(r.drv)}）' if r.cu != 0 else '')
        elif s == 'fy':
            date, kind = r.du, '车辆费用'
            memo = f'{txt(r.cat)} {txt(r.unit)} {txt(r.memo)}'
            wt = vol = ''
            inc = 0
            out = N(r.amt)
            cnt = R.amort(r, R.t_m0, R.t_m1)
            note = (f'分 {r.n} 个月摊' if r.n > 1 else '') + ('从外部车运费扣（不算成本）' if r.costf == 0 else '')
        elif s == 'zj':
            date, kind = r.du, '资金台帐'
            memo = f'{txt(r.cat)} {txt(r.party)} {txt(r.memo)}'
            wt = vol = ''
            inc = 0
            out = cnt = vc(r)
            note = ''
        elif s == 'gz':
            date, kind = key // 100000, '工资'
            memo = '工资表：' + txt(E.ry[r.d - 1].name if r.d > 0 else '')
            wt = vol = ''
            inc = 0
            out = cnt = N(r.total)
            note = ''
        else:
            date, kind = r.du, '往来调整'
            memo = f'{txt(r.type)} {txt(r.memo)}'
            wt = vol = ''
            inc = r.amt if r.typ == 5 else (-r.amt if r.typ == 1 else 0)
            out = cnt = -r.amt if r.typ == 2 else 0
            note = ''
        vals = {'date': date, 'kind': kind, 'memo': memo, 'wt': wt, 'vol': vol, 'inc': inc, 'out': out, 'cnt': cnt, 'note': note}
        for jx, (k2, h, w, f) in enumerate(R2.TZ_COLS):
            C.check(RB.TZB, f'{CL(1 + jx)}{rr}', vals[k2], f'tz list {k2}')


def sheet_zz(C, E, R):
    keyed = sorted((x.key, i) for i, x in enumerate(R.tx) if x.key > 0)
    r0 = ROWS['zz_r0']
    for k in range(1, RB.N_ZLIST + 1):
        rr = r0 + k - 1
        if k > len(keyed):
            for j in range(9):
                C.check(RB.ZZ, f'{CL(1 + j)}{rr}', '', 'zz blank')
            continue
        x = R.tx[keyed[k - 1][1]]
        if x.kind == 1:
            c = E.cl[x.j - 1]
            kind = '自有车' if c.own_i == 1 else '外部车'
            drv, ph = c.drv, c.phone
        else:
            p = E.ry[x.j - 1]
            kind = '人员'
            drv, ph = p.name, p.phone
        vals = [k, kind, x.name, x.item, x.due, x.days, '已过期' if x.days < 0 else '快到期', '' if drv is None else str(drv),
                '' if ph is None else str(ph)]
        for j, v in enumerate(vals):
            C.check(RB.ZZ, f'{CL(1 + j)}{rr}', v, f'zz {j}')


# ===================================================================== 客户统计、应收、应付、外部车结算
def _listed(R, cum):
    n = max([x[cum] for x in R.wl] or [0])
    return [next(x for x in R.wl if x[cum] == k) for k in range(1, n + 1)]


def _table(C, sheet, cols, r0, n, rows, body, total_row=None):
    sums = {}
    for k in range(1, n + 1):
        rr = r0 + k - 1
        x = rows[k - 1] if k <= len(rows) else None
        for j, (key, h, w, f) in enumerate(cols):
            want = '' if x is None else body(key, x)
            C.check(sheet, f'{CL(1 + j)}{rr}', want, f'{sheet[:2]} {key}')
            if x is not None and isnum(want):
                sums[key] = sums.get(key, 0) + want
    if total_row:
        for j, (key, h, w, f) in enumerate(cols):
            if f in (RB.MONEYZ, RB.QTYZ, RB.CNT) and key not in ('lastr', 'lastp'):
                C.check(sheet, f'{CL(1 + j)}{total_row}', sums.get(key, 0), f'{sheet[:2]} tot {key}')


def sheet_kh(C, E, R):
    rows = _listed(R, 'ck')

    def body(k, x):
        if k == 'inc':
            return x.p_fee + x.p_mat + x.p_xs
        if k == 'gp':
            return x.p_fee + x.p_mat + x.p_xs - x.k_ext - x.k_comm - x.k_buy - x.k_in - x.k_tax
        return x[k]
    cols = R2.KH_COLS
    _table(C, RB.KH, cols, ROWS['kh_r0'], N_DW, rows, body)
    for j, (k, h, w, f) in enumerate(cols[2:], 2):
        C.check(RB.KH, f'{CL(1 + j)}5', sum(body(k, x) for x in rows), f'kh tot {k}')


def sheet_ys(C, E, R):
    def body(k, x):
        if k == 'adj':
            return x.he - (x.hb + x.p_fee + x.p_mat + x.p_xs - x.p_rec)
        if k == 'uninv':
            return x.bill_o - x.inv_o
        if k == 'lastr':
            return '' if x.lastr == 0 else x.lastr
        return x[k]
    _table(C, RB.YS, R3.YS_COLS, 6, N_DW, _listed(R, 'cr'), body, total_row=5)


def sheet_yf(C, E, R):
    def body(k, x):
        if k == 'type':
            return DW_TYPES[max(1, x.type) - 1]
        if k == 'hb':
            return -x.hb
        if k == 'he':
            return -x.he
        if k == 'ded':
            return x.p_ded + x.p_xk
        if k == 'adj':
            return -x.he - (-x.hb + x.p_fy + x.p_buy + x.p_ext - x.p_ded - x.p_xk - x.p_pay + x.p_rec)
        if k == 'uninv':
            return x.bill_i - x.inv_i
        if k == 'lastp':
            return '' if x.lastp == 0 else x.lastp
        return x[k]
    _table(C, RB.YF, R3.YF_COLS, 6, N_DW, _listed(R, 'cp'), body, total_row=5)


def sheet_wb(C, E, R):
    def body(k, x):
        j = x.j
        lys = [r for r in E.ly if r.q == j and r.own == 2 and R.bt(r.mi)]
        if k == 'trips':
            return len(lys)
        if k == 'wt':
            return sum(N(r.net) for r in lys)
        if k == 'vol':
            return sum(N(r.vol) for r in lys)
        if k == 'hb':
            return -x.hb
        if k == 'he':
            return -x.he
        return x[k]
    _table(C, RB.WB, R3.WB_COLS, 6, N_DW, _listed(R, 'cx'), body, total_row=5)
    _, r_head, r0 = ROWS['wb']
    ext = [x for x in R.cv if x.le == 1]
    for k in range(1, R3.N_EXTV + 1):
        rr = r0 + k - 1
        x = ext[k - 1] if k <= len(ext) else None
        if x is None:
            for j in range(len(R3.WV_COLS)):
                C.check(RB.WB, f'{CL(1 + j)}{rr}', '', 'wv blank')
            continue
        i = x.j

        def ded(g):
            a = sum(N(r.amt) for r in E.fy if r.v == i and r.costf == 0 and r.post == 1 and (g is None or r.grp == g) and R.bt(r.mi))
            b = sum(r.net for r in E.zj if r.v == i and r.ded == 1 and r.eff == C_['车辆费用'] and (g is None or r.grp == g) and R.bt(r.mi))
            return a - b
        vals = {'no': x.no, 'settle': '' if E.cl[i - 1].settle is None else str(E.cl[i - 1].settle), 'trips': x.n, 'wt': x.wt,
                'vol': x.vol, 'ext': x.ext, 'd1': ded(1), 'd2': ded(2), 'do': ded(None) - ded(1) - ded(2)}
        for j, (key, h, w, f) in enumerate(R3.WV_COLS):
            C.check(RB.WB, f'{CL(1 + j)}{rr}', vals[key], f'wv {key}')


# ===================================================================== 往来对账单
def sheet_dz(C, E, R):
    pos = ROWS['dz_info']
    lst = R.dz_list
    C.check(RB.DZ, pos['期初余额'], R.dz_open, 'dz open')
    C.check(RB.DZ, pos['期末余额'], R.dz_end, 'dz end')
    C.check(RB.DZ, pos['本期增加'], sum(d for *_, d in lst if d > 0), 'dz inc')
    C.check(RB.DZ, pos['本期减少'], sum(-d for *_, d in lst if d < 0), 'dz dec')
    x_row = int(pos['期初余额'][1:])
    want = ('（我们欠对方）' if R.dz_end < 0 else '') + cn_upper(abs(R.dz_end))
    C.check(RB.DZ, f'B{x_row + 1}', want, 'dz upper')
    r0 = ROWS['dz_r0']
    bal = R.dz_open
    rows_of = {'ly': E.ly, 'lye': E.ly, 'fy': E.fy, 'fyd': E.fy, 'cg': E.cg, 'cgf': E.cg, 'xs': E.xs, 'tz': E.tz, 'tzq': E.tz, 'zj': E.zj}
    txt = lambda x: '' if x is None else str(x)
    for k in range(1, RB.N_LIST + 1):
        rr = r0 + k - 1
        if k > len(lst):
            for j in range(len(R3.DZ_COLS)):
                C.check(RB.DZ, f'{CL(1 + j)}{rr}', '', 'dz blank')
            continue
        key, s, i, delta = lst[k - 1]
        r = rows_of[s][i - 1]
        kind = {'ly': '拉运', 'lye': '外部车运费', 'fy': '挂账费用', 'fyd': '扣款', 'cg': '进货', 'cgf': '运费', 'xs': '销售',
                'tz': txt(r.get('type')), 'tzq': '往来抵账', 'zj': '收款' if s == 'zj' and r.net > 0 else '付款'}[s]
        veh = txt(r.get('veh')) if s not in ('tz', 'tzq') else ''
        if s == 'ly':
            memo = f'{txt(r.goods)} {txt(r["from"])}→{txt(r.to)}' + ('' if txt(r.no) == '' else ' ' + txt(r.no))
        elif s == 'lye':
            memo = f'{txt(r.goods)} {txt(r["from"])}→{txt(r.to)}'
        elif s in ('fy', 'fyd'):
            memo = f'{txt(r.cat)} {txt(r.memo)}'
        elif s == 'cg':
            memo = txt(r.goods)
        elif s == 'cgf':
            memo = '运费 ' + txt(r.goods)
        elif s == 'xs':
            memo = txt(r.goods)
        elif s in ('tz', 'tzq'):
            memo = txt(r.memo)
        else:
            memo = f'{txt(r.cat)} {txt(r.memo)}'
        wt = N(r.net) if s in ('ly', 'lye', 'cg', 'xs') else ''
        vol = N(r.vol) if s in ('ly', 'lye') else ''
        price = N(r.price) if s in ('ly', 'xs') else (N(r.eprice) if s == 'lye' else '')
        bal = rnd(bal + delta)
        vals = {'date': key // 100000, 'kind': kind, 'veh': veh, 'memo': memo, 'wt': wt, 'vol': vol, 'price': price,
                'inc': delta if delta > 0 else '', 'dec': -delta if delta < 0 else '', 'bal': bal}
        for j, (k2, h, w, f) in enumerate(R3.DZ_COLS):
            C.check(RB.DZ, f'{CL(1 + j)}{rr}', vals[k2], f'dz {k2}')


# ===================================================================== 司机汇总、资金日记账
def sheet_sj(C, E, R):
    n = max([x.cnt for x in R.rd] or [0])
    rows = [next(x for x in R.rd if x.cnt == k and x.act == 1) for k in range(1, n + 1)]

    def body(k, x):
        if k == 'post':
            return POSTS[max(1, x.post) - 1]
        if k == 'dk2':
            return x.dk
        return x[k]
    _table(C, RB.SJ, R3.SJ_COLS, 6, N_RY, rows, body, total_row=5)


def sheet_zjr(C, E, R):
    r_acc, xt = ROWS['zjr_acc']
    sums = [0, 0, 0, 0]
    for x in R.zh:
        rr = r_acc + x.j - 1
        if x.ok != 1:
            vals = [''] * 6
        else:
            vals = [x.name, ACC_TYPES[max(1, x.type) - 1], x.d0, x.din, x.dout, x.d1]
            for i in range(4):
                sums[i] += vals[2 + i]
        for jj, v in enumerate(vals):
            C.check(RB.ZJR, f'{CL(1 + jj)}{rr}', v, f'zjr acc {jj}')
    for i, cl in enumerate('CDEF'):
        C.check(RB.ZJR, f'{cl}{xt}', sums[i], 'zjr acc tot')
    # ② 类别 × 账户
    r_h2, r_c, xtot = ROWS['zjr_cat']
    inr = lambda r: r.ok == 1 and R.j_d0 <= r.du <= R.j_d1
    for a in range(1, R3.N_ACCCOL + 1):
        x = R.zh[a - 1]
        C.check(RB.ZJR, f'{CL(1 + a)}{r_h2}', x.name if x.ok == 1 else '', 'zjr head')
    cats = []
    for c in E.cat:
        if c.catok == 1 and any(r.cat_i == c.j and inr(r) for r in E.zj):
            cats.append(c.j)
    if any(r.cat_i <= 0 and inr(r) for r in E.zj):
        cats.append(N_CAT + 1)
    colsum = [0] * (R3.N_ACCCOL + 2)
    for k in range(1, N_CAT + 2):
        rr = r_c + k - 1
        if k > len(cats):
            C.check(RB.ZJR, f'A{rr}', '', 'zjr cat blank')
            continue
        ci = cats[k - 1]
        none = ci == N_CAT + 1
        C.check(RB.ZJR, f'A{rr}', '（没选类别的）' if none else E.cat[ci - 1].name, 'zjr cat name')
        match = (lambda r: r.cat_i <= 0) if none else (lambda r, ci=ci: r.cat_i == ci)
        for a in range(1, R3.N_ACCCOL + 1):
            if R.zh[a - 1].ok != 1:
                C.check(RB.ZJR, f'{CL(1 + a)}{rr}', '', 'zjr cell blank')
                continue
            v = (sum(r.net for r in E.zj if match(r) and r.acc_i == a and r.ok == 1 and R.j_d0 <= r.du <= R.j_d1)
                 - sum(r.net for r in E.zj if match(r) and r.peer_i == a and r.eff == C_['内部转账'] and R.j_d0 <= r.du <= R.j_d1))
            colsum[a] += v
            C.check(RB.ZJR, f'{CL(1 + a)}{rr}', v, 'zjr cell')
        tot = (sum(r.net for r in E.zj if match(r) and r.ok == 1 and R.j_d0 <= r.du <= R.j_d1)
               - sum(r.net for r in E.zj if match(r) and r.eff == C_['内部转账'] and R.j_d0 <= r.du <= R.j_d1))
        colsum[R3.N_ACCCOL + 1] += tot
        C.check(RB.ZJR, f'{CL(2 + R3.N_ACCCOL)}{rr}', tot, 'zjr cat tot')
    for a in range(1, R3.N_ACCCOL + 2):
        C.check(RB.ZJR, f'{CL(1 + a)}{xtot}', colsum[a], 'zjr cat sum')
    # ③ 明细
    r_h3, r3 = ROWS['zjr_det']
    ai, ci = R.j_acc_i, R.j_cat_i
    T_ = C_['内部转账']
    lst = []
    for r in E.zj:
        jx = (r.ok == 1 and R.j_d0 <= r.du <= R.j_d1 and (ci == 0 or r.cat_i == ci)
              and ((ai == 0 and (r.eff != T_ or ci > 0)) or r.acc_i == ai or (r.eff == T_ and r.peer_i == ai)))
        if jx:
            jn = r.net if ai == 0 else (r.net if r.acc_i == ai else -r.net)
            lst.append((r, jn))
    bal = R.zh[ai - 1].d0 if ai > 0 else (sum(x.d0 for x in R.zh) if ai == 0 else 0)
    C.check(RB.ZJR, f'AB{r3 - 1}', bal, 'zjr open')
    txt = lambda x: '' if x is None else str(x)
    for k in range(1, RB.N_JLIST + 1):
        rr = r3 + k - 1
        if k > len(lst):
            C.check(RB.ZJR, f'A{rr}', '', 'zjr det blank')
            continue
        r, jn = lst[k - 1]
        bal = rnd(bal + jn)
        an = E.acc[r.acc_i - 1].name if r.acc_i > 0 else ''
        vals = [r.du, txt(an), txt(r.party), txt(r.veh), txt(r.cat), txt(r.memo), jn if jn > 0 else '', -jn if jn < 0 else '', bal]
        for j, v in enumerate(vals):
            C.check(RB.ZJR, f'{CL(1 + j)}{rr}', v, f'zjr det {j}')


# ===================================================================== 商贸汇总、费用明细
def sheet_smh(C, E, R):
    r_g = ROWS['smh_g']
    for k in range(1, RB.N_GOODS + 1):
        rr = r_g + k - 1
        g = R.hw[k - 1] if k <= len(R.hw) else ''
        C.check(RB.SM_, f'A{rr}', g, 'smh goods')
        if g == '':
            continue
        gl = g.lower()
        cgs = [r for r in E.cg if r.ok == 1 and T(r.goods).lower() == gl and R.bt(r.mi)]
        xss = [r for r in E.xs if r.ok == 1 and T(r.goods).lower() == gl and R.bt(r.mi)]
        vals = [sum(N(r.net) for r in cgs), sum(r.cost for r in cgs), sum(N(r.net) for r in xss), sum(r.rv for r in xss)]
        vals.append(vals[3] - vals[1])
        for j, v in enumerate(vals):
            C.check(RB.SM_, f'{CL(2 + j)}{rr}', v, f'smh g{j}')
    r_tot, r_c, xrow = ROWS['smh_c']
    rows = _listed(R, 'cs2')
    sums = [0] * 6
    for k in range(1, N_DW + 1):
        rr = r_c + k - 1
        x = rows[k - 1] if k <= len(rows) else None
        if x is None:
            C.check(RB.SM_, f'A{rr}', '', 'smh c blank')
            continue
        vals = [x.name, x.p_xs, x.p_mat, x.k_buy, x.k_in, x.s_tax]
        vals.append(vals[1] + vals[2] - vals[3] - vals[4] - vals[5])
        for j, v in enumerate(vals):
            C.check(RB.SM_, f'{CL(1 + j)}{rr}', v, f'smh c{j}')
            if j:
                sums[j - 1] += v
    for j, cl in enumerate('BCDEFG'):
        C.check(RB.SM_, f'{cl}{r_tot}', sums[j], 'smh c tot')
    C.check(RB.SM_, f'D{xrow}', sum(r.cost for r in E.cg if r.b == 0 and r.ok == 1 and R.bt(r.mi)), 'smh noassign')
    r_m = ROWS['smh_m']
    o = from_ser(E.open)
    for m in range(1, 13):
        idx = (R.Y - o.year) * 12 + m - o.month + 1
        for j, k in enumerate(['s_inc', 's_cost', 's_pro']):
            v = R.md[idx][k] if (1 <= idx <= N_MON and idx <= R.ms) else ''
            C.check(RB.SM_, f'{CL(2 + j)}{r_m + m - 1}', v, f'smh m {k}')


def sheet_fym(C, E, R):
    r0, tr_ = ROWS['fym']
    cats = [c for c in E.cat if c.catok == 1 and c.cattype in (C_['车辆费用'], C_['费用'])]
    o = from_ser(E.open)
    colsum = [0] * 13
    for k in range(1, N_CAT + 1):
        rr = r0 + k - 1
        if k > len(cats):
            C.check(RB.FYM, f'A{rr}', '', 'fym blank')
            continue
        c = cats[k - 1]
        C.check(RB.FYM, f'A{rr}', c.name, 'fym name')
        C.check(RB.FYM, f'B{rr}', '车辆费用' if c.cattype == C_['车辆费用'] else '费用', 'fym type')
        C.check(RB.FYM, f'C{rr}', ['运输', '商贸', '公共'][max(1, c.catbk) - 1], 'fym bk')
        tot = 0
        for m in range(1, 13):
            idx = (R.Y - o.year) * 12 + m - o.month + 1
            if idx < 1 or idx > N_MON or idx > R.ms:
                v = ''
            elif c.cattype == C_['车辆费用']:
                v = (sum(r.mamt for r in E.fy if r.s <= idx < r.e and r.costf == 1 and r.cat_i == c.j)
                     + sum(r.last for r in E.fy if r.e == idx and r.costf == 1 and r.cat_i == c.j)
                     + sum(-r.net for r in E.zj if r.mi == idx and r.cat_i == c.j and r.eff == C_['车辆费用'] and r.ded == 0))
            else:
                v = -sum(r.net for r in E.zj if r.mi == idx and r.eff == C_['费用'] and r.cat_i == c.j)
            C.check(RB.FYM, f'{CL(3 + m)}{rr}', v, f'fym m{m}')
            if v != '':
                tot += v
                colsum[m - 1] += v
        C.check(RB.FYM, f'P{rr}', tot, 'fym tot')
        colsum[12] += tot
    for m in range(1, 14):
        C.check(RB.FYM, f'{CL(3 + m)}{tr_}', colsum[m - 1], 'fym col tot')


def report(C, E, R):
    hidden(C, E, R)
    sheet_zc(C, E, R)
    sheet_lr(C, E, R)
    sheet_yl(C, E, R)
    sheet_home(C, E, R)
    sheet_dc(C, E, R)
    sheet_tz(C, E, R)
    sheet_zz(C, E, R)
    sheet_kh(C, E, R)
    sheet_ys(C, E, R)
    sheet_yf(C, E, R)
    sheet_wb(C, E, R)
    sheet_dz(C, E, R)
    sheet_sj(C, E, R)
    sheet_zjr(C, E, R)
    sheet_smh(C, E, R)
    sheet_fym(C, E, R)
