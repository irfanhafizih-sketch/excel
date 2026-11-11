"""Compare every figure of the A088 report book (one look of the 首页) with the expected values of view088 / tmodel088."""
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
from layout088 import *
from tmodel088 import xr, N, tx, raw, ser, day, eom, isnum, red, D, first_pos, chain
from view088 import md_period, per, upto
from rbase088 import (ROWS, HOME, LR, ZC, ZB, ZM, GW, GH, GS, GC, HH, YS, YFR, DZ, FP, WJ, JMS, NB, N_GD, VISIBLE, NALL)
import report088
from report088 import ZC_LINES, LR_KEYS, ENTRY_TIPS
import site088
from site088 import NSL, FIX, FIXK, NF, T_SLOT0, T_FIX0, T_H10, T_CAT0, T_FEE, T_H11, NT, G0
import stmt088
from ledger088 import PL, BAL_KEYS


def money(x):
    return f'{xr(x):,.2f}'


def cdate(n):
    d = day(n)
    return f'{d.year}年{d.month}月{d.day}日'


def cn_upper(x):
    """人民币大写 the way TEXT(n,"[DBNum2][$-804]0") writes it"""
    digits = '零壹贰叁肆伍陆柒捌玖'
    c = int(xr(abs(x) * 100, 0))
    yuan, jiao, fen = c // 100, (c % 100) // 10, c % 10

    def num(n):
        groups = []
        while n:
            groups.append(n % 10000)
            n //= 10000
        out = ''
        for gi in range(len(groups) - 1, -1, -1):
            v = groups[gi]
            if v == 0:
                continue
            ds = str(v) if gi == len(groups) - 1 else str(v).rjust(4, '0')
            pending, seen = False, False
            for p_, ch in enumerate(ds):
                if ch == '0':
                    if seen or gi != len(groups) - 1:
                        pending = True
                    continue
                if pending and (seen or out):
                    out += '零'
                pending = False
                seen = True
                out += digits[int(ch)] + ['', '拾', '佰', '仟'][len(ds) - 1 - p_]
            out += ['', '万', '亿'][gi]
        return out
    if c == 0:
        return '零元整'
    s = (num(yuan) + '元') if yuan > 0 else ''
    if c % 100 == 0:
        return s + '整'
    s += (digits[jiao] + '角') if jiao > 0 else ('零' if yuan > 0 else '')
    s += (digits[fen] + '分') if fen > 0 else '整'
    return s


def check_list(ck, B, sh, what, row0, items, cols, tols=None):
    tols = tols or {}
    for n, q in enumerate(items):
        x = row0 + n
        for colx, key in cols.items():
            want = key(q, n) if callable(key) else q[key]
            ck.eq(f'{what} 第{x}行 {colx}', B.v(sh, colx, x), want, tol=tols.get(colx, 0.006))
    first = next(iter(cols))
    ck.eq(f'{what} 第{row0 + len(items)}行应该空着', B.v(sh, first, row0 + len(items)), '')


def seq(q, n):
    return n + 1


def blank_after(V, m, v):
    return '' if ser(D(V['yr'], m, 1)) > V['m1'] else v


# ============================================================================= the whole look
def check_view(M, V, B, ck, label):
    L = label
    ck.eq(f'{L} 首页连上', tx(B.v(HOME, 'A3'))[:1], '✔')
    ck.eq(f'{L} 首页期间', B.v(HOME, 'E4'), f'期间：{V["period"]}（截止 {cdate(V["m1"])}）')
    md = V['md']
    # ---- 利润表
    lr = ROWS['lr']
    for k in LR_KEYS:
        for j, jj in enumerate([13, 14, 15] + list(range(1, 13))):
            want = md[jj - 1][k]
            if jj <= 12:
                want = blank_after(V, jj, want)
            ck.eq(f'{L} 利润表 {k} {CL(2 + j)}', B.v(LR, CL(2 + j), lr[k]), want, tol=0.0006 if k == 'gpr' else 0.006)
    # ---- 资产负债表
    bs = {'e': bsheet(M, V, 'e'), 'y': bsheet(M, V, 'y')}
    V['bs'] = bs
    zc = ROWS['zc']
    for col_, side in (('B', 'e'), ('C', 'y')):
        for k, _ in ZC_LINES:
            if k != 'h':
                ck.eq(f'{L} 资产负债表 {k} {col_}', B.v(ZC, col_, zc[k]), bs[side][k])
        ck.eq(f'{L} 资产负债表核对 {col_}', B.v(ZC, col_, zc['chk']), 0)
    check_zb(M, V, B, ck, L)
    check_lists(M, V, B, ck, L)
    check_home(M, V, B, ck, L)
    import check088b
    check088b.check_statements(M, V, B, ck, L)
    check088b.check_sites(M, V, B, ck, L)


def bsheet(M, V, side):
    d = V['m1'] if side == 'e' else V['y0']
    sfx = 'm1' if side == 'e' else 'y0'
    hk = 'Nm1' if side == 'e' else 'Ny0'
    oc = 'owe_i' if side == 'e' else 'oy'
    pos = lambda lst: sum(v for v in lst if v > 0)
    neg = lambda lst: -sum(v for v in lst if v < 0)
    p = md_period(M, V, V['o_'], d)
    b = dict(cash=p['cash'], hpos=pos([q[hk] for q in V['kd']]), ar=pos([q[oc] for q in V['hd']]), pre=neg([q['AP' + sfx] for q in V['dd']]),
             orec=pos([q['WL' + sfx] for q in V['dd']]), lnr=pos([q['LN' + sfx] for q in V['dd']]),
             dc=xr(-sum(z['net'] for z in M.zj if z['ok'] and z['cls'] == 0 and z['date_u'] <= d)),
             ap=pos([q['AP' + sfx] for q in V['dd']]), adv=neg([q[oc] for q in V['hd']]), hneg=neg([q[hk] for q in V['kd']]),
             opay=neg([q['WL' + sfx] for q in V['dd']]), lnp=neg([q['LN' + sfx] for q in V['dd']]),
             cap=xr(M.cap0 + sum(z['net'] for z in M.zj if z['cls'] >= 13 and z['date_u'] <= d)))
    b['ret0'] = xr(sum(N(a['open']) for a in M.acc) + sum(q['open'] for q in V['kd']) + sum(q['i0'] for q in V['hd']) - sum(q['rc0'] for q in V['hd'])
                   - sum(q['ap0'] for q in V['dd']) + sum(q['wl0'] for q in V['dd']) + sum(q['ln0'] for q in V['dd']) - M.cap0)
    b['ret1'] = V['md'][14]['np'] if side == 'e' else V['md'][15]['np']
    b['ta'] = b['cash'] + b['hpos'] + b['ar'] + b['pre'] + b['orec'] + b['lnr'] + b['dc']
    b['tl'] = b['ap'] + b['adv'] + b['hneg'] + b['opay'] + b['lnp']
    b['ret'] = b['ret0'] + b['ret1']
    b['te'] = b['cap'] + b['ret']
    b['tle'] = b['tl'] + b['te']
    b['chk'] = xr(b['ta'] - b['tl'] - b['te'])
    return b


# ============================================================================= 资金汇总
def acc_bal(M, jj, d):
    return xr(M.all_open[jj - 1] + sum(z['net'] for z in M.zj if z['acct_i'] == jj and z['date_u'] <= d)
              - sum(z['net'] for z in M.zj if z['peer_i'] == jj and z['date_u'] <= d))


def check_zb(M, V, B, ck, L):
    zb = ROWS['zb']
    m0, m1, y0 = V['m0'], V['m1'], V['y0']
    pm, py = per(m0, m1), per(y0, m1)
    tot = dict.fromkeys('DEFGHIJKL', 0)
    rows = []
    for jj in range(1, NA + 1):
        nm_ = M.all_names[jj - 1]
        x = zb['a0'] + jj - 1
        a = M.acc[jj - 1]
        if nm_ == '':
            ck.eq(f'{L} 资金汇总① 第{x}行空', B.v(ZB, 'A', x), '')
            continue
        mine = [z for z in M.zj if z['acct_i'] == jj]
        tome = [z for z in M.zj if z['peer_i'] == jj]
        q = {'A': raw(a['name']) if False else nm_, 'B': tx(a['type']), 'C': tx(a['owner']), 'D': acc_bal(M, jj, y0),
             'E': sum(z['net'] for z in mine if z['peer_i'] == 0 and z['net'] > 0 and py(z['date_u'])),
             'F': -sum(z['net'] for z in mine if z['peer_i'] == 0 and z['net'] < 0 and py(z['date_u'])),
             'G': acc_bal(M, jj, m0),
             'H': sum(z['net'] for z in mine if z['peer_i'] == 0 and z['net'] > 0 and pm(z['date_u'])),
             'I': -sum(z['net'] for z in mine if z['peer_i'] == 0 and z['net'] < 0 and pm(z['date_u'])),
             'J': (sum(z['net'] for z in mine if z['peer_i'] > 0 and z['net'] > 0 and pm(z['date_u']))
                   - sum(z['net'] for z in tome if z['net'] < 0 and pm(z['date_u']))),
             'K': (-sum(z['net'] for z in mine if z['peer_i'] > 0 and z['net'] < 0 and pm(z['date_u']))
                   + sum(z['net'] for z in tome if z['net'] > 0 and pm(z['date_u'])))}
        q['L'] = xr(q['G'] + q['H'] - q['I'] + q['J'] - q['K'])
        for k, v in q.items():
            ck.eq(f'{L} 资金汇总① {nm_} {k}', B.v(ZB, k, x), v)
        for k in tot:
            tot[k] += q[k]
        rows.append(q)
    for k, v in tot.items():
        ck.eq(f'{L} 资金汇总① 合计 {k}', B.v(ZB, k, zb['at']), v)
    V['zb_rows'] = rows
    for jj in range(1, NALL + 1):
        nm_ = M.all_names[jj - 1]
        x = zb['m0'] + jj - 1
        ck.eq(f'{L} 资金汇总② 第{x}行 账户', B.v(ZB, 'A', x), nm_)
        if nm_ == '':
            continue
        for m in range(1, 13):
            want = blank_after(V, m, acc_bal(M, jj, V['bounds'][m]))
            ck.eq(f'{L} 资金汇总② {nm_} {m}月', B.v(ZB, CL(1 + m), x), want)
    for q in V['kd']:
        x = zb['h0'] + q['h'] - 1
        ck.eq(f'{L} 资金汇总③ 第{x}行 挂靠单位', B.v(ZB, 'A', x), q['name'])
        if not q['name']:
            continue
        a = HOFF + q['h']
        want = {'B': q['Bm0'],
                'C': sum(z['net'] for z in M.zj if z['acct_i'] == a and z['net'] > 0 and pm(z['date_u']))
                - sum(z['net'] for z in M.zj if z['peer_i'] == a and z['net'] < 0 and pm(z['date_u'])),
                'D': -sum(z['net'] for z in M.zj if z['acct_i'] == a and z['net'] < 0 and pm(z['date_u']))
                + sum(z['net'] for z in M.zj if z['peer_i'] == a and z['net'] > 0 and pm(z['date_u'])),
                'E': q['Bm1'], 'F': xr(q['Fm1'] - q['Km1']), 'G': q['Nm1']}
        for k, v in want.items():
            ck.eq(f'{L} 资金汇总③ {q["name"]} {k}', B.v(ZB, k, x), v)


# ============================================================================= the listings
def check_lists(M, V, B, ck, L):
    sdn = lambda i: V['sd'][max(1, i) - 1]['name']
    kdn = lambda i: V['kd'][max(1, i) - 1]['name']
    ddn = lambda i: V['dd'][i - 1]['name'] if i else ''
    # ---- 合同汇总
    lst = V['hd_list']
    cols = {'A': seq, 'B': lambda q, n: sdn(q['site_i']), 'C': 'no', 'D': 'name', 'E': lambda q, n: ddn(q['own_i']),
            'F': lambda q, n: kdn(q['host_i']), 'G': 'amt', 'H': lambda q, n: '' if q['samt'] < 0 else q['samt'], 'I': 'Qm1', 'J': 'Tm1',
            'K': 'Pm1', 'L': 'Im1', 'M': 'Rm1', 'N': 'wp', 'O': 'owe_p', 'P': 'owe_i', 'Q': 'ratio', 'R': 'Fm1', 'S': 'remind', 'T': 'state'}
    check_list(ck, B, HH, f'{L} 合同汇总', ROWS['hh']['list0'], lst, cols, {'Q': 0.00001})
    for colx, key in (('G', 'amt'), ('I', 'Qm1'), ('J', 'Tm1'), ('K', 'Pm1'), ('L', 'Im1'), ('M', 'Rm1'), ('N', 'wp'), ('O', 'owe_p'),
                      ('P', 'owe_i'), ('R', 'Fm1')):
        ck.eq(f'{L} 合同汇总 合计 {key}', B.v(HH, colx, ROWS['hh']['tot']), sum(q[key] for q in V['hd']))
    # ---- 应收账款
    R_ = ROWS['ys']
    cols = {'A': seq, 'B': 'name', 'C': 'o_n', 'D': 'o_inv', 'E': 'o_rcv', 'F': 'o_oi', 'G': 'o_op', 'H': 'o_rni', 'I': 'o_a30', 'J': 'o_a90',
            'K': 'o_a180', 'L': 'o_a365', 'M': 'contact', 'N': 'phone'}
    check_list(ck, B, YS, f'{L} 应收账款①', R_['list1'], V['dd_o'], cols)
    for colx, key in (('C', 'o_n'), ('D', 'o_inv'), ('E', 'o_rcv'), ('F', 'o_oi'), ('G', 'o_op'), ('H', 'o_rni'), ('I', 'o_a30'),
                      ('J', 'o_a90'), ('K', 'o_a180'), ('L', 'o_a365')):
        ck.eq(f'{L} 应收账款① 合计 {key}', B.v(YS, colx, R_['tot1']), sum(q[key] for q in V['dd']))
    cols = {'A': seq, 'B': lambda q, n: sdn(q['site_i']), 'C': 'name', 'D': lambda q, n: ddn(q['own_i']), 'E': lambda q, n: kdn(q['host_i']),
            'F': 'Im1', 'G': 'Rm1', 'H': 'owe_i', 'I': 'owe_p', 'J': 'Tm1', 'K': 'a30', 'L': 'a90', 'M': 'a365', 'N': 'remind'}
    check_list(ck, B, YS, f'{L} 应收账款②', R_['list2'], V['hd_ar'], cols)
    # ---- 应付账款
    R_ = ROWS['yf']
    cols = {'A': seq, 'B': 'name', 'C': 'typ', 'D': 'APy0', 'E': 'reg_y', 'F': 'pus_y', 'G': 'pho_y', 'H': 'pow_y', 'I': 'padj_y', 'J': 'APm1',
            'K': 'reg_m', 'L': lambda q, n: xr(q['pus_m'] + q['pho_m'] + q['pow_m'] + q['padj_m']), 'M': 'u0',
            'N': lambda q, n: q['last'] if q['last'] else ''}
    check_list(ck, B, YFR, f'{L} 应付账款①', R_['list1'], V['dd_ap'], cols)
    for colx, key in (('D', 'APy0'), ('E', 'reg_y'), ('F', 'pus_y'), ('G', 'pho_y'), ('H', 'pow_y'), ('I', 'padj_y'), ('J', 'APm1'), ('K', 'reg_m'),
                      ('M', 'u0')):
        ck.eq(f'{L} 应付账款① 合计 {key}', B.v(YFR, colx, R_['tot1']), sum(q[key] for q in V['dd']))
    ck.eq(f'{L} 应付账款① 合计 本月已付', B.v(YFR, 'L', R_['tot1']), sum(q['pus_m'] + q['pho_m'] + q['pow_m'] + q['padj_m'] for q in V['dd']))
    ck.eq(f'{L} 应付账款② 标题', B.v(YFR, 'A', R_['tot2'] - 2),
          f'② 工地：{sdn(V["yf_site"]) if V["yf_site"] else "（没有工地）"}（开账以来，到首页那个月底；在 P3 选工地）')
    cols = {'A': seq, 'B': 'name', 'C': 'typ', 'D': 's_reg', 'E': 's_pus', 'F': 's_pho', 'G': 's_pow', 'H': 's_padj', 'I': 's_bal'}
    check_list(ck, B, YFR, f'{L} 应付账款②', R_['list2'], V['dd_s'], cols)
    for colx, key in (('D', 's_reg'), ('E', 's_pus'), ('F', 's_pho'), ('G', 's_pow'), ('H', 's_padj'), ('I', 's_bal')):
        ck.eq(f'{L} 应付账款② 合计 {key}', B.v(YFR, colx, R_['tot2']), sum(q[key] for q in V['dd']))
    # ---- 发票跟踪
    R_ = ROWS['fp']
    m1 = V['m1']
    bx = [q for q in M.xx if q['use'] and q['c_i'] == 0 and q['date_u'] <= m1]
    bj = [q for q in M.jx if q['use'] and q['u_i'] == 0 and q['date_u'] <= m1]
    want = ('✔ 发票都对上了合同、单位' if not (bx or bj) else
            f'✘ 销项发票 {len(bx)} 张没对上合同（{money(sum(q["total"] for q in bx))} 元，不算收入），进项发票 {len(bj)} 张没对上单位：到录入本发票表看红字，手选')
    ck.eq(f'{L} 发票跟踪 A4', B.v(FP, 'A4'), want)
    st = lambda q, n: (('还要开 ' + money(q['rni'])) if q['rni'] > 0.005 else ('开了还没收' if q['ani'] > 0.005 else ('开票、收款对上' if q['Im1'] > 0 else '')))
    cols = {'A': seq, 'B': lambda q, n: sdn(q['site_i']), 'C': 'name', 'D': lambda q, n: kdn(q['host_i']), 'E': 'invm', 'F': 'invy', 'G': 'Im1',
            'H': 'Rm1', 'I': 'rni', 'J': 'ani', 'K': 'Fm1', 'L': st}
    check_list(ck, B, FP, f'{L} 发票跟踪①', R_['list1'], V['hd_inv'], cols)
    for colx, key in (('E', 'invm'), ('F', 'invy'), ('G', 'Im1'), ('H', 'Rm1'), ('I', 'rni'), ('J', 'ani'), ('K', 'Fm1')):
        ck.eq(f'{L} 发票跟踪① 合计 {key}', B.v(FP, colx, R_['tot1']), sum(q[key] for q in V['hd']))
    cols = {'A': seq, 'B': 'name', 'C': 'typ', 'D': lambda q, n: '要' if q['need'] == 1 else '不要', 'E': 'need_c', 'F': 'invd_c', 'G': 'ninv',
            'H': 'paid_c', 'I': 'pni', 'J': 'invm', 'K': 'invy'}
    check_list(ck, B, FP, f'{L} 发票跟踪②', R_['list2'], V['dd_inv'], cols)
    for colx, key in (('E', 'need_c'), ('F', 'invd_c'), ('G', 'ninv'), ('H', 'paid_c'), ('I', 'pni'), ('J', 'invm'), ('K', 'invy')):
        ck.eq(f'{L} 发票跟踪② 合计 {key}', B.v(FP, colx, R_['tot2']), sum(q[key] for q in V['dd_inv']))
    cols = {'A': seq, 'B': 'name', 'C': 'typ', 'D': 't_need', 'E': 't_invd', 'F': 't_ninv', 'G': 't_paid', 'H': 't_pni'}
    check_list(ck, B, FP, f'{L} 发票跟踪③', R_['list3'], V['dd_t'], cols)
    for colx, key in (('D', 't_need'), ('E', 't_invd'), ('F', 't_ninv'), ('G', 't_paid'), ('H', 't_pni')):
        ck.eq(f'{L} 发票跟踪③ 合计 {key}', B.v(FP, colx, R_['tot3']), sum(q[key] for q in V['dd_t']))
    mt = dict.fromkeys('BCDEFG', 0)
    for m in range(1, 13):
        x = R_['m0'] + m - 1
        a, b = ser(D(V['yr'], m, 1)), ser(eom(V['yr'], m))
        inm = lambda d: isnum(d) and a <= d <= b
        row = {'B': sum(q['total'] for q in M.xx if q['use'] and q['c_i'] > 0 and inm(q['date_u'])),
               'C': sum(q['tax'] for q in M.xx if q['use'] and q['c_i'] > 0 and inm(q['date_u'])),
               'D': sum(1 for q in M.xx if q['first'] and q['c_i'] > 0 and inm(q['date_u'])),
               'E': sum(q['total'] for q in M.jx if q['use'] and inm(q['date_u'])),
               'F': sum(q['tax'] for q in M.jx if q['use'] and inm(q['date_u'])),
               'G': sum(1 for q in M.jx if q['first'] and inm(q['date_u']))}
        ck.eq(f'{L} 发票跟踪④ {m}月', B.v(FP, 'A', x), f'{m}月')
        for cc, w in row.items():
            ck.eq(f'{L} 发票跟踪④ {m}月 {cc}', B.v(FP, cc, x), w)
            mt[cc] += w
    for cc, w in mt.items():
        ck.eq(f'{L} 发票跟踪④ 全年 {cc}', B.v(FP, cc, R_['mt']), w)
    # ---- 往来借款
    R_ = ROWS['wj']
    cols = {'A': seq, 'B': 'name', 'C': 'typ', 'D': 'WLy0', 'E': 'wl_up', 'F': 'wl_dn', 'G': 'wl_adj', 'H': 'WLm1',
            'I': lambda q, n: '已结清' if abs(q['WLm1']) < 0.005 else ('对方欠我们' if q['WLm1'] > 0 else '我们欠对方')}
    check_list(ck, B, WJ, f'{L} 往来借款①', R_['list1'], V['dd_wl'], cols)
    for colx, key in (('D', 'WLy0'), ('E', 'wl_up'), ('F', 'wl_dn'), ('G', 'wl_adj'), ('H', 'WLm1')):
        ck.eq(f'{L} 往来借款① 合计 {key}', B.v(WJ, colx, R_['tot1']), sum(q[key] for q in V['dd_wl']))
    cols = {'A': seq, 'B': 'name', 'C': 'LNy0', 'D': 'ln_lent', 'E': 'ln_back', 'F': 'ln_borrow', 'G': 'ln_repay', 'H': 'ln_off', 'I': 'ln_wo',
            'J': 'LNm1', 'K': lambda q, n: q['ln_due'] if q['ln_due'] else '', 'L': 'ln_state'}
    check_list(ck, B, WJ, f'{L} 往来借款②', R_['list2'], V['dd_ln'], cols)
    for colx, key in (('C', 'LNy0'), ('D', 'ln_lent'), ('E', 'ln_back'), ('F', 'ln_borrow'), ('G', 'ln_repay'), ('H', 'ln_off'), ('I', 'ln_wo'),
                      ('J', 'LNm1')):
        ck.eq(f'{L} 往来借款② 合计 {key}', B.v(WJ, colx, R_['tot2']), sum(q[key] for q in V['dd_ln']))
    cols = {'A': seq, 'B': 'no', 'C': 'who', 'D': 'typ', 'E': lambda q, n: q['date'] if q['date'] else '', 'F': 'amt', 'G': 'rate',
            'H': lambda q, n: q['due'] if q['due'] else '', 'I': 'lent', 'J': 'back', 'K': 'off', 'L': 'bal', 'M': 'state'}
    check_list(ck, B, WJ, f'{L} 往来借款③', R_['list3'], V['jd_list'], cols, {'G': 0.00001})
    # ---- 挂靠单位往来
    R_ = ROWS['gw']
    ck.eq(f'{L} 挂靠单位往来 期间', B.v(GW, 'A3'),
          '期间：' + (V['period'] if tx(V['look'].get('gw')) == '本月' else (f'开账至{V["period"]}底' if tx(V['look'].get('gw')) == '开账以来'
                                                                            else f'{V["yr"]}年1月至{V["period"]}'))
          + '（在【首页】改年月，Q3 选本月／本年／开账以来）')
    cols = {'A': seq, 'B': 'name', 'C': 'nct', 'D': 'op', 'E': 'own', 'F': 'tin', 'G': 'dz', 'H': 'tout', 'I': 'fgl', 'J': 'ftax', 'K': 'fadj',
            'L': 'oth', 'M': 'cl', 'N': 'ded', 'O': 'Bm1', 'P': lambda q, n: xr(q['Fm1'] - q['Km1'])}
    check_list(ck, B, GW, f'{L} 挂靠单位往来①', R_['list1'], V['kd_list'], cols)
    for colx, key in (('C', 'nct'), ('D', 'op'), ('E', 'own'), ('F', 'tin'), ('G', 'dz'), ('H', 'tout'), ('I', 'fgl'), ('J', 'ftax'), ('K', 'fadj'),
                      ('L', 'oth'), ('M', 'cl'), ('N', 'ded'), ('O', 'Bm1')):
        ck.eq(f'{L} 挂靠单位往来① 合计 {key}', B.v(GW, colx, R_['tot1']), sum(q[key] for q in V['kd']))
    ck.eq(f'{L} 挂靠单位往来① 合计 应扣未扣', B.v(GW, 'P', R_['tot1']), xr(sum(q['Fm1'] for q in V['kd']) - sum(q['Km1'] for q in V['kd'])))
    cols = {'A': seq, 'B': lambda q, n: kdn(q['host_i']), 'C': lambda q, n: sdn(q['site_i']), 'D': 'p_n', 'E': 'p_inv', 'F': 'p_rcv', 'G': 'p_own',
            'H': 'p_fee', 'I': 'p_ded', 'J': 'p_undue', 'K': 'p_dz', 'L': 'p_in', 'M': 'p_out', 'N': 'p_bal', 'O': 'p_net'}
    check_list(ck, B, GW, f'{L} 挂靠单位往来②', R_['list2'], V['hd_pairs'], cols)
    # ---- 工地汇总
    R_ = ROWS['gh']
    gpr = lambda q, n: q['gpt']
    cols = {'A': seq, 'B': 'name', 'C': 'status', 'D': 'nct', 'E': 'camt', 'F': 'Qm1', 'G': 'Im', 'H': 'Iy', 'I': 'Im1', 'J': 'Rm1', 'K': 'owe_i',
            'L': 'costm', 'M': 'costy', 'N': 'costc', 'O': 'feec', 'P': 'gpm', 'Q': 'gpy', 'R': 'gpc', 'S': 'gpt'}
    check_list(ck, B, GH, f'{L} 工地汇总①', R_['list0'], V['sd_list'], cols)
    for colx, key in (('D', 'nct'), ('E', 'camt'), ('F', 'Qm1'), ('G', 'Im'), ('H', 'Iy'), ('I', 'Im1'), ('J', 'Rm1'), ('K', 'owe_i'), ('L', 'costm'),
                      ('M', 'costy'), ('N', 'costc'), ('O', 'feec'), ('P', 'gpm'), ('Q', 'gpy'), ('R', 'gpc'), ('S', 'gpt')):
        ck.eq(f'{L} 工地汇总① 合计 {key}', B.v(GH, colx, R_['tot']), sum(q[key] for q in V['sd']))
    sel = tx(V['look'].get('gh'))
    lo = V['m0'] if sel == '本月' else (V['y0'] if sel == '本年' else V['o_'])
    pr = per(lo, V['m1'])
    sites12 = [q['s'] for q in V['sd_list']][:12]
    for j in range(12):
        ck.eq(f'{L} 工地汇总② 表头 {j + 1}', B.v(GH, CL(3 + j), R_['hr']), V['sd_list'][j]['name'] if j < len(V['sd_list']) else '')
    mat, allrows = [], []
    for q_ in range(1, NK + 2):
        fee = q_ == NK + 1
        name = '管理费、税费（按开票算）' if fee else M.cost_names[q_ - 1]

        def val(sv):
            ok_s = (lambda s: s == sv) if sv != '>0' else (lambda s: s > 0)
            if fee:
                return xr(sum(x['fee'] for x in M.xx if x['live'] and ok_s(x['s_i']) and pr(x['date_u']))
                          + sum(w['e_fee'] for w in M.wt if ok_s(w['s_i']) and pr(w['date_u'])))
            return xr(sum(y['amt_u'] for y in M.yf if ok_s(y['s_i']) and y['k_i'] == q_ and pr(y['date_u']))
                      - sum(z['net'] for z in M.zj if z['cls'] == 3 and ok_s(z['s_i']) and z['k_i'] == q_ and pr(z['date_u']))
                      + sum(w['e_cost'] for w in M.wt if ok_s(w['s_i']) and w['k_i'] == q_ and pr(w['date_u'])))
        vals = [val(sites12[j]) if j < len(sites12) else 0 for j in range(12)]
        totv = val('>0')
        oth = xr(totv - sum(vals))
        allrows.append(vals + [oth, totv])
        if name and abs(totv) > 0.005:
            mat.append([name] + vals + [oth, totv])
    for n, row in enumerate(mat):
        x = R_['hr'] + 1 + n
        ck.eq(f'{L} 工地汇总② 第{x}行 序号', B.v(GH, 'A', x), n + 1)
        ck.eq(f'{L} 工地汇总② 第{x}行 成本分类', B.v(GH, 'B', x), row[0])
        for j, v in enumerate(row[1:]):
            ck.eq(f'{L} 工地汇总② 第{x}行 {CL(3 + j)}', B.v(GH, CL(3 + j), x), v)
    ck.eq(f'{L} 工地汇总② 第{R_["hr"] + 1 + len(mat)}行应该空着', B.v(GH, 'B', R_['hr'] + 1 + len(mat)), '')
    for j in range(14):
        ck.eq(f'{L} 工地汇总② 合计 {CL(3 + j)}', B.v(GH, CL(3 + j), R_['tr']), xr(sum(r_[j] for r_ in allrows)))
    # ---- 收支年表
    check_nb(M, V, B, ck, L)


def check_nb(M, V, B, ck, L):
    blocks = ROWS['nb']
    bd = V['bounds']
    for part, sign in (('inc', 1), ('exp', -1)):
        r0 = blocks[part]['r0']
        items = []
        for q_, c in enumerate(M.cats, 1):
            vals = []
            for m in range(1, 13):
                pr = per(bd[m - 1], bd[m])
                v = sum(z['net'] for z in M.zj if z['cat_i'] == q_ and 0 < z['acct_i'] <= NA and z['cls'] != 6 and
                        ((z['net'] > 0) if sign > 0 else (z['net'] < 0)) and pr(z['date_u']))
                vals.append(xr(v * sign))
            if sum(vals) != 0:
                items.append((c, vals))
        for n, (c, vals) in enumerate(items):
            x = r0 + n
            ck.eq(f'{L} 收支年表 {part} 第{x}行 类别', B.v(NB, 'A', x), raw(c['name']))
            ck.eq(f'{L} 收支年表 {part} 第{x}行 类型', B.v(NB, 'B', x), raw(c['type']))
            shown = []
            for m in range(1, 13):
                w = blank_after(V, m, vals[m - 1])
                shown.append(N(w) if w != '' else 0)
                ck.eq(f'{L} 收支年表 {part} {raw(c["name"])} {m}月', B.v(NB, CL(3 + m), x), w)
            ck.eq(f'{L} 收支年表 {part} {raw(c["name"])} 全年', B.v(NB, 'C', x), xr(sum(shown)))
        ck.eq(f'{L} 收支年表 {part} 第{r0 + len(items)}行应该空着', B.v(NB, 'A', r0 + len(items)), '')
        tr_ = blocks[part]['tot']
        allv = [0] * 12
        for c, vals in items:
            for m in range(12):
                allv[m] += vals[m]
        shown = []
        for m in range(1, 13):
            w = blank_after(V, m, xr(allv[m - 1]))
            shown.append(N(w) if w != '' else 0)
            ck.eq(f'{L} 收支年表 {part} 合计 {m}月', B.v(NB, CL(3 + m), tr_), w)
        ck.eq(f'{L} 收支年表 {part} 合计 全年', B.v(NB, 'C', tr_), xr(sum(shown)))
    r0 = blocks['hx']['r0']
    for i, (lab, sg) in enumerate((('挂靠单位转回给我们的', -1), ('我们打给挂靠单位的', 1))):
        x = r0 + i
        ck.eq(f'{L} 收支年表①另外 {lab}', B.v(NB, 'A', x), lab)
        shown = []
        for m in range(1, 13):
            pr = per(bd[m - 1], bd[m])
            v = xr(sg * sum(z['hx'] for z in M.zj if z['hx'] * sg > 0 and pr(z['date_u'])))
            w = blank_after(V, m, v)
            shown.append(N(w) if w != '' else 0)
            ck.eq(f'{L} 收支年表①另外 {lab} {m}月', B.v(NB, CL(3 + m), x), w)
        ck.eq(f'{L} 收支年表①另外 {lab} 全年', B.v(NB, 'C', x), xr(sum(shown)))
    r0 = blocks['site']['r0']
    for n, q in enumerate(V['sd_list']):
        x = r0 + n
        ck.eq(f'{L} 收支年表② 第{x}行 工地', B.v(NB, 'A', x), q['name'])
        ck.eq(f'{L} 收支年表② 第{x}行 状态', B.v(NB, 'B', x), q['status'])
        shown = []
        for m in range(1, 13):
            v = xr(xr(M.site_cost(q['s'], bd[m]), 13) - xr(M.site_cost(q['s'], bd[m - 1]), 13))
            v = xr(M.site_cost(q['s'], bd[m]) - M.site_cost(q['s'], bd[m - 1]))
            w = blank_after(V, m, v)
            shown.append(N(w) if w != '' else 0)
            ck.eq(f'{L} 收支年表② {q["name"]} {m}月', B.v(NB, CL(3 + m), x), w)
        ck.eq(f'{L} 收支年表② {q["name"]} 全年', B.v(NB, 'C', x), xr(sum(shown)))
    ck.eq(f'{L} 收支年表② 第{r0 + len(V["sd_list"])}行应该空着', B.v(NB, 'A', r0 + len(V['sd_list'])), '')
    names = dict(PL)
    for key in ('inv', BAL_KEYS[0]):
        blk = blocks[key]
        for i, k in enumerate(blk['keys']):
            x = blk['r0'] + i
            ck.eq(f'{L} 收支年表 {k} 名称', B.v(NB, 'A', x), names[k].strip())
            shown = []
            for m in range(1, 13):
                w = blank_after(V, m, V['md'][m - 1][k])
                shown.append(N(w) if w != '' else 0)
                ck.eq(f'{L} 收支年表 {k} {m}月', B.v(NB, CL(3 + m), x), w)
            if key == 'inv':
                ck.eq(f'{L} 收支年表 {k} 全年', B.v(NB, 'C', x), xr(sum(shown)))


# ============================================================================= 首页
def tip_counts(M, sh, cl, r0, r1):
    """red and 注意 counts of an entry tip range, from the model"""
    vals = []
    if sh == JC:
        if cl == 'A':
            vals = ['']
        elif cl == ACCc['tip']:
            vals = [a['tip'] for a in M.acc]
        elif cl == CATc['tip'] and r0 == CAT0:
            vals = [c['tip'] for c in M.cats]
        else:
            vals = [c['tip'] for c in M.costs]
    else:
        src = {GK: M.gk, GD: M.gd, HT: M.ht, DW: M.dw, ZJ: M.zj, YF: M.yf, CZ: M.cz, WT: M.wt, JK: M.jk, XX: M.xx, JX: M.jx}[sh]
        vals = [r['tip'] for r in src]
    return sum(1 for t in vals if red(t)), sum(1 for t in vals if tx(t).startswith('注意'))


def check_home(M, V, B, ck, L):
    md = V['md']
    x0 = ROWS['home_left']
    keys = ['inv', 'rcv', None, 'fee', 'gp', 'c_co', 'np', 'pay']
    for i, k in enumerate(keys):
        for colx, jj in (('B', 13), ('C', 14), ('D', 15)):
            p = md[jj - 1]
            if k is None:
                want = p['c_site'] + p['c_tax'] + p['fee_tax'] + p['fee_gl']
            elif k == 'fee':
                want = p['fee_tax'] + p['fee_gl']
            else:
                want = p[k]
            ck.eq(f'{L} 首页① 第{i + 1}项 {colx}', B.v(HOME, colx, x0 + i), want)
    be = V['bs']['e']
    right = [be['cash'], be['hpos'], be['hneg'], be['ar'], sum(q['owe_p'] for q in V['hd']), be['adv'], be['ap'],
             sum(q['u0'] for q in V['dd']), be['pre'], sum(q['pni'] for q in V['dd_inv']), sum(q['rni'] for q in V['hd']), be['orec'],
             be['lnr'], be['lnp'], 0]
    for i, w in enumerate(right):
        ck.eq(f'{L} 首页② 第{i + 1}项', B.v(HOME, 'G', ROWS['home_right'] + i), w)
    for j, q in enumerate(V['zb_rows'][:0]):
        pass
    for jj in range(1, NA + 1):
        x = ROWS['home_acc'] + jj - 1
        nm_ = M.all_names[jj - 1]
        ck.eq(f'{L} 首页③ 第{x}行 账户', B.v(HOME, 'A', x), nm_)
        if nm_:
            q = next(r for r in V['zb_rows'] if r['A'] == nm_)
            ck.eq(f'{L} 首页③ {nm_} 余额', B.v(HOME, 'B', x), q['L'])
    for i, (lab, sh, cl, r0, r1) in enumerate(ENTRY_TIPS):
        nr, nn = tip_counts(M, sh, cl, r0, r1)
        ck.eq(f'{L} 首页④ {lab} 红字', B.v(HOME, 'G', ROWS['home_tips'] + i), nr)
        ck.eq(f'{L} 首页④ {lab} 注意', B.v(HOME, 'H', ROWS['home_tips'] + i), nn)
    x = ROWS['home_checks']
    want = [be['dc'], sum(1 for q in M.xx if q['use'] and q['c_i'] == 0), sum(1 for q in M.jx if q['use'] and q['u_i'] == 0),
            sum(1 for q in V['hd'] if q['remind']), sum(1 for q in V['jd'] if tx(q['state']).startswith('逾期')),
            sum(1 for q in V['dd'] if q['APm1'] < -0.005), sum(1 for q in V['kd'] if q['Nm1'] < -0.005)]
    for k, w in enumerate(want):
        ck.eq(f'{L} 首页④ 检查 {k + 1}', B.v(HOME, 'G', x + k), w)
