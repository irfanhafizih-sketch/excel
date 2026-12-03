"""A099：把独立模型（tmodel99）的数跟 LibreOffice 算好的合并验算档逐格比。compare(wb_values, M) → (ok, bad, 前几个不一样的)。"""
import datetime as dt

from openpyxl.utils import get_column_letter as CL
from openpyxl.utils.datetime import to_excel

from layout99 import *
import ledger99 as LG
import tmodel99 as TM
from rbase99 import ROWS, LR, ZC, HOME, MD, SD, WL, ZH, PT, ZJH, GZH, YJ, FYM, GC, GZ_T


def norm(v):
    if isinstance(v, dt.datetime):
        return float(to_excel(v))
    if isinstance(v, dt.time):
        return (v.hour * 3600 + v.minute * 60 + v.second) / 86400
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, (int, float)):
        return float(v)
    if v == '':
        return None
    return v


class Cmp:
    def __init__(self):
        self.ok = 0
        self.bad = []

    def eq(self, where, got, exp, tol=0.006):
        a, b = norm(got), norm(exp)
        if isinstance(a, float) and isinstance(b, float):
            good = abs(a - b) <= tol + 1e-9 * max(abs(a), abs(b))
        elif a is None and b is None:
            good = True
        elif a is None and b == 0.0 or b is None and a == 0.0:
            good = False
        else:
            good = (a == b) or (str(a) == str(b))
        if good:
            self.ok += 1
        else:
            self.bad.append((where, got, exp))
        return good


KD_KEYS = ['ono', 'kind', 'depd', 'bald', 'amon', 'du', 'om', 's_i', 'stp', 'pf', 'k1', 'k2', 'k3', 'seq', 'dup', 'sd', 'sm', 'shp', 'mk_i',
           'sl_i', 'an_i', 'kd_i', 'd1', 'a1', 'd2', 'a2', 'm1', 'm2', 'acm', 'cu', 'rev', 'pull', 'bkn', 'setd', 'stm', 'f', 'cu_e', 'f_up',
           'c_up', 'f_us', 'c_us', 'f_ur', 'c_ur', 'ok', 'adj', 'ref', 'bk', 'bkd', 'pin', 'rcv', 'due', 'cost', 'gp', 'st']
ZJ_KEYS = ['du', 'mi', 'acc_i', 'praw', 'peer_i', 'p_i', 's_i', 'cat', 'cat_i', 'ct', 'it', 'ok', 'eff', 'net', 'bal', 'pbal', 'kq']
GJ_KEYS = ['kd_r', 'ok', 'aok', 's_i', 'rd', 'rmi', 'sl_i', 'key']
YF_KEYS = ['du', 'mi', 'p_i', 'cat_i', 'it', 'ok']
DD_KEYS = ['is_hdr', 'hk', 'tot', 'st_c', 'st', 'ka', 'kb', 'du', 'mi', 'amt', 'stat', 'first', 'sv', 'skip', 'kskip']
LS_KEYS = ['is_hdr', 'hk', 'tot', 'st_c', 'st', 'stp', 'acc_i', 'dt', 'du', 'mi', 'aok', 'amt', 'scene', 'ka', 'hasbal', 'bv', 'cl', 'first', 'sv',
           'wv', 'rc', 'rcp', 'it', 'od', 'old', 'sk']
TK_KEYS = ['is_hdr', 'hk', 'tot', 'st_c', 'st', 'ka', 'du', 'mi', 'amt', 'stat', 'ok_s', 'first', 'sv']
GZ_KEYS = ['mu', 'mi', 'e_i', 'base', 'rest', 'att', 'leave', 'unrest', 'p_rt', 'p_dl', 'p_rb', 'p_an', 'comm', 'ot', 'fullb', 'lv', 'gross',
           'adv', 'net', 'ok', 'to_i']
KQ_KEYS = ['mu', 'mi', 'e_i', 'att', 'ok', 'key']


def red(tip):
    return bool(tip) and not str(tip).startswith('注意') and not str(tip).startswith('（')


def compare_entry(wb, M, C):
    def rows(sheet, cmap, items, keys, tipkey='tip', errkey='err', red_exp=None):
        """auto columns; the hidden 错 column (>0 = the row is left out) against the model's err; the visible 问题提示 is red when
        red_exp(x) (default: the row is left out)"""
        ws = wb[sheet]
        for i, x in enumerate(items):
            r = R0 + i
            for k in keys:
                if k in x:
                    C.eq(f'{sheet}!{cmap[k]}{r}({k})', ws[f'{cmap[k]}{r}'].value, x[k])
            if errkey in x:
                if 'err' in cmap:
                    C.eq(f'{sheet}!{cmap["err"]}{r}(错)', N_(ws[f'{cmap["err"]}{r}'].value) > 0, x[errkey] > 0)
                if tipkey in cmap:
                    want = red_exp(x) if red_exp else x[errkey] > 0
                    C.eq(f'{sheet}!{cmap[tipkey]}{r}(红字)', red(ws[f'{cmap[tipkey]}{r}'].value), want)
    rows(KD, KDc, M.KD, KD_KEYS)
    rows(GJ, GJc, M.GJ, GJ_KEYS)
    rows(ZJ, ZJc, M.ZJ, ZJ_KEYS, red_exp=lambda x: x['err'] > 0 or (x['ok'] == 1 and x['eff'] == 0))     # 待查：钱照算、红字
    rows(YF, YFc, M.YF, YF_KEYS)
    for sheet, cmap, R, keys in ((DD, DDc, M.DD, DD_KEYS), (LS, LSc, M.LS, LS_KEYS), (TK, TKc, M.TK, TK_KEYS)):
        ws = wb[sheet]
        for i, x in enumerate(R):
            r = R0 + i
            for k in keys:
                v = x.get(k)
                if k == 'st_c':
                    v = x['st_c']
                C.eq(f'{sheet}!{cmap[k]}{r}({k})', ws[f'{cmap[k]}{r}'].value, v)
    rows(KQ, KQc, M.KQ, KQ_KEYS, errkey='_')
    rows(GZ, GZc, M.GZ, GZ_KEYS, errkey='_')
    ws = wb[JC]
    for i, a in enumerate(M.acc):
        r = ACC0 + i
        C.eq(f'{JC}!{JCh["accok"]}{r}', ws[f'{JCh["accok"]}{r}'].value, a['ok'])
        if a['ok']:
            C.eq(f'{JC}!{ACCc["bal"]}{r}', ws[f'{ACCc["bal"]}{r}'].value, M.acct_bal(i + 1, 10 ** 6))
    for i, s in enumerate(M.st):
        r = ST0 + i
        C.eq(f'{JC}!{JCh["stok"]}{r}', ws[f'{JCh["stok"]}{r}'].value, s['ok'])
    for i, c in enumerate(M.cat):
        r = CAT0 + i
        C.eq(f'{JC}!{JCh["catok"]}{r}', ws[f'{JCh["catok"]}{r}'].value, c['ok'])
        C.eq(f'{JC}!{JCh["catitem"]}{r}', ws[f'{JCh["catitem"]}{r}'].value, c['item'])
    for i, k in enumerate(M.kw):
        C.eq(f'{JC}!{JCh["kwok"]}{KW0 + i}', ws[f'{JCh["kwok"]}{KW0 + i}'].value, k['ok'])
    ws = wb[DW]
    for i, d in enumerate(M.dw):
        r = R0 + i
        C.eq(f'{DW}!{DWc["ok"]}{r}', ws[f'{DWc["ok"]}{r}'].value, d['ok'])
        if d['ok']:
            p = i + 1
            ap = (d['ap0'] - d['pp0'] + sum(x['cu'] for x in M.KD if x['mk_i'] == p and x['shp'])
                  + sum(y['amt'] for y in M.YF if y['p_i'] == p and y['ok']) + sum(z['net'] for z in M.ZJ if z['p_i'] == p and z['eff'] == CT['付货款']))
            C.eq(f'{DW}!{DWc["ap"]}{r}', ws[f'{DWc["ap"]}{r}'].value, ap)
    ws = wb[YG]
    for i, e in enumerate(M.yg):
        r = R0 + i
        C.eq(f'{YG}!{YGc["ok"]}{r}', ws[f'{YGc["ok"]}{r}'].value, e['ok'])


def compare_report(wb, M, C):
    ws = wb[MD]
    for m in range(1, N_MON + 1):
        for k in LG.MD_COLS:
            C.eq(f'{MD}!{LG.MDc[k]}{1 + m}({k})', ws[f'{LG.MDc[k]}{1 + m}'].value, M.md[m][k])
    ws = wb[SD]
    for s in range(1, N_ST + 1):
        for k in LG.SD_COLS:
            if k == 's':
                continue
            C.eq(f'{SD}!{LG.SDc[k]}{1 + s}({k})', ws[f'{LG.SDc[k]}{1 + s}'].value, M.SD[s - 1][k])
    ws = wb[WL]
    for i, v in enumerate(M.WL):
        for k in ('name', 'type', 'ap1', 'apy', 'ap0', 'apo', 'cost', 'cost_e', 'n_e', 'acost', 'yfm', 'paym', 'n_unrec', 'a_unrec', 'used'):
            C.eq(f'{WL}!{LG.WLc[k]}{2 + i}({k})', ws[f'{LG.WLc[k]}{2 + i}'].value, v[k])
    for j, v in enumerate(M.PQ):
        for k in ('q', 'qname', 'or1', 'ory', 'oro', 'orm', 'qused'):
            C.eq(f'{WL}!{LG.WLc[k]}{2 + j}({k})', ws[f'{LG.WLc[k]}{2 + j}'].value, v[k])
    ws = wb[ZH]
    for a, v in enumerate(M.ZH, 1):
        for k in LG.ZH_COLS:
            C.eq(f'{ZH}!{LG.ZHc[k]}{1 + a}({k})', ws[f'{LG.ZHc[k]}{1 + a}'].value, v[k])
    ws = wb[ZC]
    for col in 'BCD':
        for k, v in M.BS[col].items():
            key = 'zc_' + k
            if key in ROWS:
                C.eq(f'{ZC}!{col}{ROWS[key]}({k})', ws[f'{col}{ROWS[key]}'].value, v)
    ws = wb[LR]
    from report99 import PL_LINES
    t, ty = M.t, M.ty
    for text, k, style in PL_LINES:
        if k == 'gp%':
            continue
        r = ROWS['lr_' + k]
        C.eq(f'{LR}!B{r}({k})', ws[f'B{r}'].value, M.md[t][k] if 1 <= t <= N_MON else 0)
        C.eq(f'{LR}!C{r}({k})', ws[f'C{r}'].value, M.md_sum(k, ty, t))
        for mm in range(1, 13):
            idx = (M.Y - M.oy) * 12 + mm - M.om + 1
            exp = M.md[idx][k] if 1 <= idx <= N_MON and idx <= t else None
            C.eq(f'{LR}!{CL(3 + mm)}{r}({k}{mm}月)', ws[f'{CL(3 + mm)}{r}'].value, exp)
    ws = wb[HOME]
    for k in ('inc', 'ccost', 'gp', 'sales', 'mgmt', 'np', 'n_ship', 'n_open'):
        r = ROWS['home_' + k]
        C.eq(f'{HOME}!B{r}', ws[f'B{r}'].value, M.md[t][k] if 1 <= t <= N_MON else 0)
        C.eq(f'{HOME}!D{r}', ws[f'D{r}'].value, M.md_sum(k, ty, t))
    used = [v for v in M.SD if v['used']]
    checks = [M.BS['B']['chk'], sum(v['n_bkun'] for v in used), sum(v['pun'] for v in used), sum(v['n_old'] for v in used),
              sum(v['n_unrec'] for v in M.WL), M.BS['B']['pool'], M.BS['B']['transit'], M.BS['B']['tbd']]
    for i, e in enumerate(checks):
        r = ROWS[f'home_chk{i}']
        C.eq(f'{HOME}!B{r}(检查{i})', ws[f'B{r}'].value, e)
    # 平台对账①②③（每家店一行）
    ws = wb[PT]
    keys1 = ['n_open', 'a_open', 'n_ship', 'a_ship', 'n_bk', 'a_bk', 'n_bkun', 'a_bkun', 'n_hit', 'n_miss', 'bkd']
    keys2 = ['ar0', 'a_ship', 'adj', 'tk_all', 'tk_rec', 'pin', 'pout', 'fd', 'alloc', 'f', 'ar1', 'pun', 'n_pend', 'n_old']
    for tab, keys in ((ROWS['pt_1'], keys1), (ROWS['pt_2'], keys2)):
        for j, k in enumerate(keys):
            C.eq(f'{PT}!{CL(2 + j)}{tab}(合计{k})', ws[f'{CL(2 + j)}{tab}'].value, sum(v[k] for v in used))
        for s, v in enumerate(M.SD, 1):
            r = tab + s
            C.eq(f'{PT}!A{r}', ws[f'A{r}'].value, v['name'] if v['used'] else None)
            for j, k in enumerate(keys):
                C.eq(f'{PT}!{CL(2 + j)}{r}({k})', ws[f'{CL(2 + j)}{r}'].value, v[k] if v['used'] else None)
    # 资金汇总①
    ws = wb[ZJH]
    top = ROWS['zjh_1']
    for a, v in enumerate(M.ZH, 1):
        r = top + a
        for j, k in enumerate(['by', 'b0', 'inm', 'outm', 'b1']):
            C.eq(f'{ZJH}!{CL(3 + j)}{r}({k})', ws[f'{CL(3 + j)}{r}'].value, v[k] if v['used'] else None)
    # 工资汇总①（本月工资表有这个人的才列，按员工表的顺序）
    ws = wb[GZH]
    people = [e for e in range(1, N_YG + 1) if any(g['e_i'] == e and g['mi'] == t and g['ok'] for g in M.GZ)]
    for i in range(min(len(people) + 2, N_YG)):
        r = 6 + i
        if i < len(people):
            e = people[i]
            g = [x for x in M.GZ if x['e_i'] == e and x['mi'] == t and x['ok']]
            C.eq(f'{GZH}!A{r}', ws[f'A{r}'].value, M.yg[e - 1]['name'])
            C.eq(f'{GZH}!P{r}(应发)', ws[f'P{r}'].value, sum(N_(x['gross']) for x in g))
            C.eq(f'{GZH}!R{r}(实发)', ws[f'R{r}'].value, sum(N_(x['net']) for x in g))
        else:
            C.eq(f'{GZH}!A{r}', ws[f'A{r}'].value, None)
    # 订单跟踪①（已发货没收清，按开单顺序）
    ws = wb[GZ_T]
    up = [x for x in M.KD if x['f_up']]
    for i in range(min(len(up) + 1, 30)):
        r = 5 + i
        C.eq(f'{GZ_T}!A{r}', ws[f'A{r}'].value, up[i]['ono'] if i < len(up) else None)
        if i < len(up):
            C.eq(f'{GZ_T}!G{r}(未收)', ws[f'G{r}'].value, up[i]['due'])


def N_(v):
    return float(v) if isinstance(v, (int, float)) else 0.0


# ===================================================================== the other report tables
def _months(M):
    """(column offset 1..12, month index or None when that month is not shown)"""
    out = []
    for mm in range(1, 13):
        idx = (M.Y - M.oy) * 12 + mm - M.om + 1
        out.append((mm, idx if 1 <= idx <= N_MON and idx <= M.t else None))
    return out


def _edate(M, k):
    import datetime as dt_
    y, m = M.oy + (M.om - 1 + k) // 12, (M.om - 1 + k) % 12 + 1
    return TM.ser(dt_.datetime(y, m, 1))


def compare_report2(wb, M, C):
    t, ty = M.t, M.ty
    yr = lambda m: ty < m <= t
    K, Z, L, T, G, Y, W = M.KD, M.ZJ, M.LS, M.TK, M.GJ, M.YF, M.GZ
    tr = TM.tr
    used = [v for v in M.SD if v['used']]
    # 平台对账③ 钱包
    ws = wb[PT]
    for s_, v in enumerate(M.SD, 1):
        r = ROWS['pt_3'] + s_
        on = v['used'] and v['acc'] > 0
        exp = [v['name'], M.acc[v['acc'] - 1]['name'] if on else None] + [v[k] for k in ('wb0', 'pin', 'pout', 'wd', 'fee_ls', 'dep_ls', 'uncl', 'wb1',
                                                                                         'wshow', 'wdiff', 'transit')]
        for j, e in enumerate(exp):
            C.eq(f'{PT}!{CL(1 + j)}{r}(钱包)', ws[f'{CL(1 + j)}{r}'].value, e if on else None)

    def lst(sheet, top, rows, cols, n=None):
        """list block: data rows top+1.. ; cols = [fn(x)] per column"""
        ws_ = wb[sheet]
        n = n if n is not None else len(rows) + 2
        from rbase99 import N_LIST
        for i in range(min(n, N_LIST)):
            r = top + 1 + i
            for j, fn in enumerate(cols):
                C.eq(f'{sheet}!{CL(1 + j)}{r}(清单)', ws_[f'{CL(1 + j)}{r}'].value, fn(rows[i]) if i < len(rows) else None)
    stn = lambda s_: M.st[s_ - 1]['name'] if s_ > 0 else None
    lst(PT, ROWS['pt_4'], [x for x in M.DD if x['sv'] == 1 and x['hit'] == 0 and x['mi'] == t],
        [lambda x: stn(x['st']), lambda x: x['ka'][1:], lambda x: x['time'], lambda x: x['goods'] or None, lambda x: x['amt'],
         lambda x: x['stat'] or None])
    lst(PT, ROWS['pt_5'], [x for x in L if x['rc'] == 1 and x['hit'] == 0 and x['old'] == 0 and not x['fd'] and x['mi'] == t],
        [lambda x: stn(x['st']), lambda x: x['dt'], lambda x: x['scene'] or None, lambda x: x['wv'], lambda x: x['ka'][1:] or None])
    o = lambda x, k: tr(x['o'].get(k)) or None
    lst(PT, ROWS['pt_6'], [x for x in K if x['om'] == t and x['bkn'] > 0 and abs(x['bkd'] or 0) >= 0.005],
        [lambda x: o(x, 'store'), lambda x: x['ono'], lambda x: o(x, 'cust'), lambda x: x['du'], lambda x: TM.N(x['o'].get('amt')),
         lambda x: x['bk'], lambda x: x['bkd']])
    # 订单跟踪
    lst(GZ_T, ROWS['gzt_1'], [x for x in K if x['f_up']],
        [lambda x: x['ono'], lambda x: o(x, 'store'), lambda x: o(x, 'cust'), lambda x: x['sd'],
         lambda x: TM.N(x['o'].get('amt')) + (x['adj'] or 0) - (x['ref'] or 0), lambda x: x['rcv'], lambda x: x['due'], lambda x: x['days'],
         lambda x: x['st']])
    lst(GZ_T, ROWS['gzt_2'], [x for x in K if x['f_us']],
        [lambda x: x['ono'], lambda x: o(x, 'store'), lambda x: o(x, 'cust'), lambda x: x['du'], lambda x: TM.N(x['o'].get('amt')),
         lambda x: x['rcv'], lambda x: M.cut - x['du'], lambda x: o(x, 'goods')])
    lst(GZ_T, ROWS['gzt_3'], [x for x in K if x['f_ur']],
        [lambda x: x['ono'], lambda x: o(x, 'store'), lambda x: o(x, 'cust'), lambda x: x['sd'], lambda x: o(x, 'maker'),
         lambda x: TM.N(x['o'].get('ecost')), lambda x: o(x, 'goods')])
    # 工厂对账①
    ws = wb[GC]
    keys = ['ap0', 'cost', 'cost_e', 'n_e', 'acost', 'yfm', 'paym', 'ap1', 'n_unrec']
    for j, k in enumerate(keys):
        C.eq(f'{GC}!{CL(3 + j)}5(合计{k})', ws[f'{CL(3 + j)}5'].value, sum(v[k] for v in M.WL))
    shown = [v for v in M.WL if v['used']]
    for i in range(len(M.WL)):
        r = 6 + i
        v = shown[i] if i < len(shown) else None
        C.eq(f'{GC}!A{r}', ws[f'A{r}'].value, v['name'] if v else None)
        C.eq(f'{GC}!B{r}', ws[f'B{r}'].value, (DW_TYPES[v['type'] - 1] if v['type'] else None) if v else None)
        for j, k in enumerate(keys):
            C.eq(f'{GC}!{CL(3 + j)}{r}({k})', ws[f'{CL(3 + j)}{r}'].value, v[k] if v else None)
    # 工厂对账② 选一家
    pick = M.view_gc if hasattr(M, 'view_gc') else None
    if pick:
        p = next((v['p'] for v in M.WL if v['name'] == pick), -1)
    else:
        p = shown[0]['p'] if shown else -1
    rows = [x for x in K if p >= 0 and x['mk_i'] == p and x['sm'] == t and x['shp']]
    ws = wb[GC]
    head = ws[f'E{ROWS["gc_pick"]}'].value
    if p < 0:
        C.eq(f'{GC}!E{ROWS["gc_pick"]}', head, '没有这个往来单位')
    else:
        nm_ = M.WL[p]['name']
        C.eq(f'{GC}!E{ROWS["gc_pick"]}', head, f'{nm_}：本月发货 {len(rows)} 单，成本 {sum(x["cu"] for x in rows):,.2f}')
    top = ROWS['gc_2']
    from rbase99 import N_LIST
    for i in range(N_LIST):
        r = top + 1 + i
        x = rows[i] if i < len(rows) else None
        exp = [None] * 9
        if x:
            ae = x['cu_e'] == 0
            exp = [x['ono'], o(x, 'store'), o(x, 'cust'), x['sd'], o(x, 'goods'), TM.N(x['o'].get('ecost')),
                   TM.N(x['o'].get('acost')) if ae else None, TM.N(x['o'].get('acost')) - TM.N(x['o'].get('ecost')) if ae else None,
                   _edate(M, x['acm'] - 1) if x['acm'] > 0 else None]
        for j, e in enumerate(exp):
            C.eq(f'{GC}!{CL(1 + j)}{r}(选一家)', ws[f'{CL(1 + j)}{r}'].value, e)
    # 销售业绩①
    ws = wb[YJ]
    live = [x for x in K if x['live']]
    tot = [0.0] * 9
    for e in range(1, N_YG + 2):
        r = 5 + e
        if e <= N_YG:
            on = M.yg[e - 1]['ok'] == 1 and M.yg[e - 1]['name']
            mine = lambda x, e=e: x['sl_i'] == e
            an = lambda x, e=e: x['an_i'] == e
        else:
            on = True
            mine = lambda x: x['sl_i'] <= 0
            an = None
        if not on:
            C.eq(f'{YJ}!A{r}', ws[f'A{r}'].value, None)
            continue
        cur = [x for x in live if mine(x) and x['om'] == t]
        vals = [len(cur), sum(TM.N(x['o'].get('amt')) for x in cur if x['kd_i'] == 1), sum(TM.N(x['o'].get('amt')) for x in cur if x['kd_i'] == 2),
                sum(TM.N(x['o'].get('amt')) for x in cur if x['kd_i'] == 3), sum(TM.N(x['o'].get('amt')) for x in cur),
                sum(TM.N(x['o'].get('amt')) for x in live if an and an(x) and x['om'] == t) if an else None,
                sum(TM.N(x['o'].get('amt')) for x in live if mine(x) and yr(x['om'])),
                sum(TM.N(x['o'].get('amt')) for x in live if an and an(x) and yr(x['om'])) if an else None,
                sum(TM.N(g['comm']) for g in W if g['e_i'] == e and g['mi'] == t and g['ok']) if an else None]
        if e <= N_YG:
            C.eq(f'{YJ}!A{r}', ws[f'A{r}'].value, M.yg[e - 1]['name'])
            C.eq(f'{YJ}!B{r}', ws[f'B{r}'].value, M.yg[e - 1]['dept'] or None)
        for j, e_ in enumerate(vals):
            C.eq(f'{YJ}!{CL(3 + j)}{r}(业绩)', ws[f'{CL(3 + j)}{r}'].value, e_)
            tot[j] += e_ or 0
    for j in range(9):
        C.eq(f'{YJ}!{CL(3 + j)}5(合计)', ws[f'{CL(3 + j)}5'].value, tot[j])
    # 销售业绩② 店铺
    for s_, v in enumerate(M.SD, 1):
        r = ROWS['yj_2'] + s_
        if not v['used']:
            C.eq(f'{YJ}!A{r}', ws[f'A{r}'].value, None)
            continue
        ys = (sum(x['rev'] for x in K if x['s_i'] == s_ and yr(x['sm'])) - sum(x['amt'] for x in T if x.get('ks') == s_ and yr(x.get('rm', 0)))
              + sum(g['amt'] for g in G if g['s_i'] == s_ and g['ok'] and yr(g['rmi'])) + sum(x['wv'] for x in L if x['st'] == s_ and x['fd'] and yr(x['mi'])))
        exp = [v['name'], ST_TYPES[v['type'] - 1] if v['type'] else None, v['n_open'], v['a_open'], v['n_ship'], v['a_ship'], v['tk_rec'], v['adj'],
               v['a_ship'] - v['tk_rec'] + v['adj'] + v['fd'], sum(TM.N(x['o'].get('amt')) for x in live if x['s_i'] == s_ and yr(x['om'])),
               sum(x['rev'] for x in K if x['s_i'] == s_ and yr(x['sm'])), ys]
        for j, e_ in enumerate(exp):
            C.eq(f'{YJ}!{CL(1 + j)}{r}(店铺)', ws[f'{CL(1 + j)}{r}'].value, e_)
    # 销售业绩③ 每个月
    top = ROWS['yj_3']
    sums = [0.0] * 8
    for mm, idx in _months(M):
        r = top + mm
        if idx is None:
            for j in range(1, 10):
                C.eq(f'{YJ}!{CL(1 + j)}{r}(月)', ws[f'{CL(1 + j)}{r}'].value, None)
            continue
        md = M.md[idx]
        exp = [md['n_open'], sum(TM.N(x['o'].get('amt')) for x in live if x['om'] == idx), md['n_ship'], md['rev'], md['ref'], md['adj'], md['inc'],
               md['gp'], (md['gp'] / md['inc']) if md['inc'] else None]
        for j, e_ in enumerate(exp):
            C.eq(f'{YJ}!{CL(2 + j)}{r}(月)', ws[f'{CL(2 + j)}{r}'].value, e_)
            if j < 8:
                sums[j] += e_
    for j in range(8):
        C.eq(f'{YJ}!{CL(2 + j)}{top + 13}(本年)', ws[f'{CL(2 + j)}{top + 13}'].value, sums[j])
    # 资金汇总①②③④
    ws = wb[ZJH]
    for a, v in enumerate(M.ZH, 1):
        r = ROWS['zjh_1'] + a
        on = v['used']
        exp = [v['name'], ACC_TYPES[v['type'] - 1] if v['type'] else None, v['by'], v['b0'], v['inm'], v['outm'], v['b1'],
               TM.r2(v['b0'] + v['inm'] - v['outm'] - v['b1'])]
        for j, e_ in enumerate(exp):
            C.eq(f'{ZJH}!{CL(1 + j)}{r}(账户)', ws[f'{CL(1 + j)}{r}'].value, e_ if on else None)
        r = ROWS['zjh_2'] + a
        exp = [v['name'], None, v['sk_in'], v['alloc_m'], v['sk_in'] - v['alloc_m']]
        for j, e_ in enumerate(exp):
            C.eq(f'{ZJH}!{CL(1 + j)}{r}(收款)', ws[f'{CL(1 + j)}{r}'].value, e_ if on else None)
    na = (sum(TM.N(x['o'].get('dep')) for x in K if x['a1'] == 0 and x['m1'] == t and x['ok'])
          + sum(TM.N(x['o'].get('bal')) for x in K if x['a2'] == 0 and x['m2'] == t and x['ok']))
    r = ROWS['zjh_2'] + N_ACC + 1
    for j, e_ in enumerate([0, na, -na]):
        C.eq(f'{ZJH}!{CL(3 + j)}{r}(没填账户)', ws[f'{CL(3 + j)}{r}'].value, e_)
    pt = CT['平台往来']
    for s_, v in enumerate(M.SD, 1):
        r = ROWS['zjh_3'] + s_
        on = v['used'] and 1 <= v['type'] <= 4
        exp = [v['name'], M.acc[v['acc'] - 1]['name'] if on and v['acc'] > 0 else None, v['wd'],
               sum(z['net'] for z in Z if z['eff'] == pt and z['s_i'] == s_ and z['mi'] == t), v['transit']]
        for j, e_ in enumerate(exp):
            C.eq(f'{ZJH}!{CL(1 + j)}{r}(在途)', ws[f'{CL(1 + j)}{r}'].value, e_ if on else None)
    r = ROWS['zjh_3'] + N_ST + 1
    exp = [0, sum(z['net'] for z in Z if z['eff'] == pt and z['s_i'] == 0 and z['mi'] == t),
           -sum(z['net'] for z in Z if z['eff'] == pt and z['s_i'] == 0 and 1 <= z['mi'] <= t)]
    for j, e_ in enumerate(exp):
        C.eq(f'{ZJH}!{CL(3 + j)}{r}(在途没填店铺)', ws[f'{CL(3 + j)}{r}'].value, e_)
    for k in range(1, N_CAT + 2):
        r = ROWS['zjh_4'] + k
        if k <= N_CAT:
            c_ = M.cat[k - 1]
            on = c_['ok'] == 1 and c_['name']
            rows = [z for z in Z if z['cat_i'] == k and z['ok']]
            lead = [c_['name'], CAT_TYPES[c_['type'] - 1] if c_['type'] else None]
        else:
            on = True
            rows = [z for z in Z if z['cat_i'] <= 0 and z['ok']]
            lead = None
        if not on:
            C.eq(f'{ZJH}!A{r}', ws[f'A{r}'].value, None)
            continue
        exp = [sum(z['net'] for z in rows if z['mi'] == t and z['net'] > 0), -sum(z['net'] for z in rows if z['mi'] == t and z['net'] < 0),
               sum(z['net'] for z in rows if yr(z['mi']) and z['net'] > 0), -sum(z['net'] for z in rows if yr(z['mi']) and z['net'] < 0)]
        if lead:
            C.eq(f'{ZJH}!A{r}', ws[f'A{r}'].value, lead[0])
            C.eq(f'{ZJH}!B{r}', ws[f'B{r}'].value, lead[1])
        for j, e_ in enumerate(exp):
            C.eq(f'{ZJH}!{CL(3 + j)}{r}(类别)', ws[f'{CL(3 + j)}{r}'].value, e_)
    # 费用明细①②③
    ws = wb[FYM]
    from report99c import FY_ITEMS, FY_INC
    ok_m = 1 <= t <= N_MON

    def month_row(r, fn, year_val, tag):
        C.eq(f'{FYM}!B{r}({tag})', ws[f'B{r}'].value, fn(t) if ok_m else 0)
        C.eq(f'{FYM}!C{r}({tag})', ws[f'C{r}'].value, year_val)
        for mm, idx in _months(M):
            C.eq(f'{FYM}!{CL(3 + mm)}{r}({tag}{mm}月)', ws[f'{CL(3 + mm)}{r}'].value, fn(idx) if idx else None)
    r = ROWS['fym_1']
    for text, k, _ in FY_ITEMS:
        month_row(r, lambda idx, k=k: M.md[idx][k], M.md_sum(k, ty, t), k)
        r += 1
    r += 1
    for text, k in FY_INC:
        month_row(r, lambda idx, k=k: M.md[idx][k], M.md_sum(k, ty, t), k)
        r += 1
    cats = [k for k in range(1, N_CAT + 1) if M.cat[k - 1]['ok'] == 1 and M.cat[k - 1]['name'] and M.cat[k - 1]['item'] > 0]
    top = ROWS['fym_2']
    for i in range(N_CAT):
        r = top + i
        if i >= len(cats):
            C.eq(f'{FYM}!A{r}', ws[f'A{r}'].value, None)
            continue
        k = cats[i]
        sign = 1 if M.cat[k - 1]['item'] in INCOME_ITEMS else -1

        def amt(pred, k=k, sign=sign):
            return sign * (sum(z['net'] for z in Z if z['cat_i'] == k and pred(z['mi']) and z['eff'] >= 5)
                           - sum(y['amt'] for y in Y if y['cat_i'] == k and pred(y['mi']) and y['ok']))
        C.eq(f'{FYM}!A{r}', ws[f'A{r}'].value, M.cat[k - 1]['name'])
        month_row(r, lambda idx, amt=amt: amt(lambda m, idx=idx: m == idx), amt(yr), f'类别{k}')
    r = ROWS['fym_3']
    for k in list(range(1, len(LS_CLS))) + [0]:
        month_row(r, lambda idx, k=k: sum(x['wv'] for x in L if x['cl'] == k and x['mi'] == idx and x['sv']),
                  sum(x['wv'] for x in L if x['cl'] == k and yr(x['mi']) and x['sv']), f'流水{k}')
        r += 1
    # 工资汇总①②③
    ws = wb[GZH]
    from report99c import GZH_COLS
    people = [e for e in range(1, N_YG + 1) if any(g['e_i'] == e and g['mi'] == t and g['ok'] for g in W)]
    tot = [0.0] * (len(GZH_COLS) - 2)
    for i in range(N_YG):
        r = 6 + i
        if i >= len(people):
            C.eq(f'{GZH}!A{r}', ws[f'A{r}'].value, None)
            continue
        e = people[i]
        gs = [g for g in W if g['e_i'] == e and g['mi'] == t and g['ok']]
        for j, (_, k, _, _) in enumerate(GZH_COLS):
            if k == 'name':
                e_ = M.yg[e - 1]['name']
            elif k == 'dept':
                e_ = M.yg[e - 1]['dept'] or None
            elif k == 'ded':
                e_ = sum(N_(g['late']) + N_(g['lv']) + N_(g['oth']) for g in gs)
            elif k == 'or':
                e_ = M.PQ[N_DW + e - 1]['or1']
            else:
                e_ = sum(N_(g[k]) for g in gs)
            C.eq(f'{GZH}!{CL(1 + j)}{r}({k})', ws[f'{CL(1 + j)}{r}'].value, e_)
            if j >= 2:
                tot[j - 2] += e_
    for j in range(len(tot)):
        C.eq(f'{GZH}!{CL(3 + j)}5(合计)', ws[f'{CL(3 + j)}5'].value, tot[j])
    ppl = [e for e in range(1, N_YG + 1) if any(g['e_i'] == e and yr(g['mi']) and g['ok'] for g in W)]
    top = ROWS['gzh_2']
    for i in range(N_YG):
        r = top + i
        if i >= len(ppl):
            C.eq(f'{GZH}!A{r}', ws[f'A{r}'].value, None)
            continue
        e = ppl[i]
        C.eq(f'{GZH}!A{r}', ws[f'A{r}'].value, M.yg[e - 1]['name'])
        C.eq(f'{GZH}!B{r}', ws[f'B{r}'].value, sum(N_(g['gross']) for g in W if g['e_i'] == e and yr(g['mi']) and g['ok']))
        for mm, idx in _months(M):
            e_ = sum(N_(g['gross']) for g in W if g['e_i'] == e and g['mi'] == idx and g['ok']) if idx else None
            C.eq(f'{GZH}!{CL(2 + mm)}{r}({mm}月)', ws[f'{CL(2 + mm)}{r}'].value, e_)
    r3 = ROWS['gzh_3']
    exp = [M.md[t]['w1'] if ok_m else 0, M.md[t]['w2'] if ok_m else 0, sum(N_(g['adv']) for g in W if g['mi'] == t and g['ok']),
           -sum(z['net'] for z in Z if z['eff'] == CT['发工资'] and z['mi'] == t), M.BS['B']['wage']]
    for i, e_ in enumerate(exp):
        C.eq(f'{GZH}!D{r3 + 1 + i}(应付工资)', ws[f'D{r3 + 1 + i}'].value, e_)


def compare_blank_and_counts(wb, M, C):
    """empty rows below the data show no tip (and 错＝0); the 首页 red/注意 counts equal what the entry sheets show"""
    D = M.D
    for sheet, cmap, n_used, r1 in ((KD, KDc, len(M.KD), KD1), (GJ, GJc, len(M.GJ), GJ1), (ZJ, ZJc, len(M.ZJ), ZJ1), (YF, YFc, len(M.YF), YF1),
                                    (KQ, KQc, len(M.KQ), KQ1), (GZ, GZc, len(M.GZ), GZ1), (DW, DWc, len(D['dw']), DW1), (YG, YGc, len(D['yg']), YG1),
                                    (QC, QCc, len(D['qc']), QC1), (DD, DDc, len(M.DD), DD1), (LS, LSc, len(M.LS), LS1), (TK, TKc, len(M.TK), TK1)):
        ws = wb[sheet]
        for r in sorted({R0 + n_used, R0 + n_used + 1, R0 + n_used + 2, r1}):
            if r > r1:
                continue
            C.eq(f'{sheet}!{cmap["tip"]}{r}(空行)', ws[f'{cmap["tip"]}{r}'].value, None)
            if 'err' in cmap:
                C.eq(f'{sheet}!{cmap["err"]}{r}(空行错)', N_(ws[f'{cmap["err"]}{r}'].value), 0)
    ranges = {'基础资料': [(JC, STc['tip'], ST0, ST1), (JC, ACCc['tip'], ACC0, ACC1), (JC, CATc['tip'], CAT0, CAT1), (JC, KWc['tip'], KW0, KW1)],
              '往来单位': [(DW, DWc['tip'], R0, DW1)], '员工': [(YG, YGc['tip'], R0, YG1)], '销售开单': [(KD, KDc['tip'], R0, KD1)],
              '改价登记': [(GJ, GJc['tip'], R0, GJ1)], '资金台帐': [(ZJ, ZJc['tip'], R0, ZJ1)], '应付登记': [(YF, YFc['tip'], R0, YF1)],
              '平台订单': [(DD, DDc['tip'], R0, DD1)], '平台流水': [(LS, LSc['tip'], R0, LS1)], '平台退款': [(TK, TKc['tip'], R0, TK1)],
              '考勤': [(KQ, KQc['tip'], R0, KQ1)], '工资表': [(GZ, GZc['tip'], R0, GZ1)], '期初余额': [(QC, QCc['tip'], R0, QC1)]}
    home = wb[HOME]
    for i, name in enumerate(COUNT_SHEETS):
        n_red = n_att = 0
        for sheet, col, r0, r1 in ranges[name]:
            ws = wb[sheet]
            ci = col_no(col)
            for row in ws.iter_rows(min_row=r0, max_row=r1, min_col=ci, max_col=ci, values_only=True):
                v = row[0]
                if v in (None, ''):
                    continue
                v = str(v)
                n_red += red(v)
                n_att += v.startswith('注意')
        r = ROWS['home_cnt0'] + i
        C.eq(f'{HOME}!B{r}(红字 {name})', home[f'B{r}'].value, n_red)
        C.eq(f'{HOME}!D{r}(注意 {name})', home[f'D{r}'].value, n_att)


def compare(wb, M, entry=True):
    C = Cmp()
    if entry:
        compare_entry(wb, M, C)
        compare_blank_and_counts(wb, M, C)
    compare_report(wb, M, C)
    compare_report2(wb, M, C)
    return C
