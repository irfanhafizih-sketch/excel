"""A098：把 tmodel98 算的数放到两本的每一格（{(表, 格): 应该的值}），test98 跟 LibreOffice 算的逐格比。"""
from openpyxl.utils import get_column_letter as CL
from layout98 import *
import rbase98 as RB
import ledger98 as LG
import report98b as R2
from tmodel98 import rnd, isnum, tr, cn_upper, ymd, serial, N
from presets98 import RETAIL

E_ = ''


def put(out, sheet, ref, v):
    out[(sheet, ref)] = v


# ===================================================================================== 录入本
def entry_cells(E):
    out = {}
    # 基础资料：账户、类别的提示，隐藏的格子
    for i, a in enumerate(E['A']):
        put(out, JC, f'{ACCc["tip"]}{ACC0 + i}', a['tip'])
        put(out, JC, f'{JCH["acc_ok"]}{ACC0 + i}', a['ok'])
        put(out, JC, f'{JCH["acc_t"]}{ACC0 + i}', a['at'])
    for i, c in enumerate(E['C']):
        put(out, JC, f'{CATc["tip"]}{CAT0 + i}', c['tip'])
        put(out, JC, f'{JCH["cat_ok"]}{CAT0 + i}', c['ok'])
        put(out, JC, f'{JCH["cat_t"]}{CAT0 + i}', c['ct'])
        put(out, JC, f'{JCH["cat_i"]}{CAT0 + i}', c['it'])
    hcv = {'零售客户序': E['retail'], '国补单位序': E['gb'], '国补比例': E['gb_rate'], '国补上限': E['gb_cap'], '进货位置序': E['loc_jh'],
           '销货位置序': E['loc_xs'], '默认月数': E['life'], '默认残值率': E['salv'], '账龄天数': E['term'], '开账日': E['open'],
           '最后记录日': E['last'],
           '销货红字': sum(r['err'] for r in E['X']), '进货红字': sum(r['err'] for r in E['J']), '资金红字': sum(r['err'] for r in E['Z']),
           '调整红字': sum(r['err'] for r in E['T']), '往来调整红字': sum(r['err'] for r in E['W']), '资产红字': sum(r['err'] for r in E['F']),
           '销货注意': sum(1 for r in E['X'] if r['tip'].startswith('注意')), '进货注意': sum(1 for r in E['J'] if r['tip'].startswith('注意')),
           '资金注意': sum(1 for r in E['Z'] if r['tip'].startswith('注意')),
           '商品红字': sum(1 for p in E['P'] if p['tip'] and not p['tip'].startswith('注意') and not p['tip'].startswith('（')),
           '商品注意': sum(1 for p in E['P'] if p['tip'].startswith('注意')),
           '客户红字': sum(1 for k in E['K'] if k['tip'] and not k['tip'].startswith('注意')),
           '供应商红字': sum(1 for g in E['G'] if g['tip'] and not g['tip'].startswith('注意')),
           '商品个数': sum(p['ok'] for p in E['P']), '客户个数': sum(k['ok'] for k in E['K']), '供应商个数': sum(g['ok'] for g in E['G'])}
    for k, v in hcv.items():
        put(out, JC, f'{HC}{5 + HC_ITEMS.index(k)}', v)
    # 商品资料
    for i, p in enumerate(E['P']):
        r = R0 + i
        put(out, SP, f'{SPc["seq"]}{r}', p['seq'])
        if 'c0' not in p['src']:
            put(out, SP, f'{SPc["c0"]}{r}', p['c0'])
        if 'v0' not in p['src']:
            put(out, SP, f'{SPc["v0"]}{r}', p['v0'])
        put(out, SP, f'{SPc["tip"]}{r}', p['tip'])
        for k in ('ok', 'q0', 'pci', 'bri'):
            put(out, SP, f'{SPc[k]}{r}', p[k])
        if p['key']:
            put(out, SP, f'{SPc["gbr"]}{r}', p['gbr'])
    for sheet, C, rows in ((KH, KHc, E['K']), (GY, GYc, E['G'])):
        for i, k in enumerate(rows):
            r = R0 + i
            put(out, sheet, f'{C["seq"]}{r}', k['seq'])
            put(out, sheet, f'{C["tip"]}{r}', k['tip'])
            put(out, sheet, f'{C["ok"]}{r}', k['ok'])
            if sheet == KH:
                put(out, sheet, f'{C["kc"]}{r}', k['kc'])
    # 销货、进货
    for sheet, C, rows, kind in ((XS, XSc, E['X'], 'xs'), (JH, JHc, E['J'], 'jh')):
        n = len([1 for r in rows if r['ctt']]) + 3
        for rec in rows[:max(n, 1) + 5]:
            r = R0 + rec['i'] - 1
            src = rec['src']
            if 'no' not in src:
                put(out, sheet, f'{C["no"]}{r}', rec['no'])
            for k in ('name', 'cat', 'brand', 'price', 'amt'):
                if k not in src:
                    put(out, sheet, f'{C[k]}{r}', rec[k] if rec[k] is not None else '')
            put(out, sheet, f'{C["tip"]}{r}', rec['tip'])
            for k in ('du', 'tc', 'pi', 'q', 'a', 'ok'):
                put(out, sheet, f'{C[k]}{r}', rec[k])
            if rec['ctt']:
                put(out, sheet, f'{C["li"]}{r}', rec['li'])
            if kind == 'xs':
                if 'sub' not in src:
                    put(out, sheet, f'{C["sub"]}{r}', rec['sub'])
                put(out, sheet, f'{C["pay"]}{r}', rec['pay'])
                put(out, sheet, f'{C["sb"]}{r}', rec['sb'])
                put(out, sheet, f'{C["ci"]}{r}', rec['ci'])
                put(out, sheet, f'{C["cu"]}{r}', rec['pu'])
            else:
                put(out, sheet, f'{C["si"]}{r}', rec['si'])
                put(out, sheet, f'{C["su"]}{r}', rec['pu'])
    # 库存调整、往来调整
    for i, t in enumerate(E['T'][:len(E['T'])]):
        r = R0 + i
        if i > 40:
            break
        put(out, TZ, f'{TZc["name"]}{r}', t['name'])
        put(out, TZ, f'{TZc["tip"]}{r}', t['tip'])
        for k in ('du', 'tc', 'pi', 'li', 'l2', 'q', 'av', 'ok'):
            put(out, TZ, f'{TZc[k]}{r}', t[k])
    for i, w in enumerate(E['W'][:30]):
        r = R0 + i
        put(out, WT, f'{WTc["tip"]}{r}', w['tip'])
        for k in ('du', 'tc', 'ci', 'si', 'a', 'ok'):
            put(out, WT, f'{WTc[k]}{r}', w[k])
    # 资金台帐
    for i, z in enumerate(E['Z'][:90]):
        r = R0 + i
        put(out, ZJ, f'{ZJc["bal"]}{r}', rnd(z['bal']) if isnum(z['bal']) else '')
        if 'cat' not in z['src']:
            put(out, ZJ, f'{ZJc["cat"]}{r}', z['cat'])
        put(out, ZJ, f'{ZJc["tip"]}{r}', z['tip'])
        for k in ('key', 'pkey', 'ai', 'pi', 'ci', 'si', 'cti', 'ct', 'it', 'net', 'cls', 'ok'):
            put(out, ZJ, f'{ZJc[k]}{r}', z[k])
        if isnum(z['pbal']):
            put(out, ZJ, f'{ZJc["pbal"]}{r}', rnd(z['pbal']))
    # 固定资产
    for i, f in enumerate(E['F'][:20]):
        r = R0 + i
        put(out, FA, f'{FAc["seq"]}{r}', f['seq'])
        put(out, FA, f'{FAc["mdep"]}{r}', f['mdep'])
        put(out, FA, f'{FAc["tip"]}{r}', f['tip'])
        for k in ('ok', 'cap', 'bm', 'md'):
            put(out, FA, f'{FAc[k]}{r}', f[k])
        if f['ok']:
            put(out, FA, f'{FAc["p0"]}{r}', f['p0'])
    return out


# ===================================================================================== 报表本
def listing_rows(items, first, n, cols, out, sheet):
    """items = list of dicts in list order; cols = {column letter: fn(item) → value}; the rows after the list are empty"""
    for k in range(n):
        x = first + k
        it = items[k] if k < len(items) else None
        for c_, fn in cols.items():
            put(out, sheet, f'{c_}{x}', fn(it) if it is not None else '')
        if it is None and k > len(items) + 1:
            break


def report_cells(E, V, sel):
    out = {}
    MD = V['MD']
    mval, yval = V['mval'], V['yval']
    # ── 利润表
    from report98 import LR_ROWS
    for i, (txt, k, kind) in enumerate(LR_ROWS):
        x = 5 + i
        if kind == 'p':
            for col_, inc, gp in (('C', mval('inc'), mval('gp')), ('D', yval('inc'), yval('gp'))):
                put(out, RB.LR, f'{col_}{x}', gp / inc if inc else '')
            for mm in range(1, 13):
                inc, gp = MD[mm]['inc'], MD[mm]['gp']
                put(out, RB.LR, f'{CL(4 + mm)}{x}', gp / inc if inc else '')
            continue
        put(out, RB.LR, f'C{x}', mval(k))
        put(out, RB.LR, f'D{x}', yval(k))
        for mm in range(1, 13):
            put(out, RB.LR, f'{CL(4 + mm)}{x}', MD[mm][k])
    # ── 资产负债表
    left = ['cash', 'ar', 'gbar', 'prepay', 'orec', 'pend', 'inv', 'cur', 'fac', 'fad', 'fan', 'ta']
    right = ['ap', 'adv', 'opay', 'fapay', 'loan', 'tl', 'cap', 'ret', 'eq', 'tle']
    for i, k in enumerate(left):
        put(out, RB.ZC, f'C{5 + i}', V['BS']['e'][k])
        put(out, RB.ZC, f'D{5 + i}', V['BS']['b'][k])
    for i, k in enumerate(right):
        put(out, RB.ZC, f'G{5 + i}', V['BS']['e'][k])
        put(out, RB.ZC, f'H{5 + i}', V['BS']['b'][k])
    put(out, RB.ZC, 'C18', 0)
    put(out, RB.ZC, 'D18', 0)
    put(out, RB.ZC, 'C19', V['opening'])
    # ── 首页
    fee = lambda f: f('sell') + f('adm') + f('fin')
    rows = [(mval('inc'), yval('inc')), (mval('gp'), yval('gp')), None, (fee(mval), fee(yval)), (mval('np'), yval('np')),
            (mval('gbs'), yval('gbs')), (mval('pur'), yval('pur'))]
    for i, rv in enumerate(rows):
        x = 8 + i
        if rv is None:
            put(out, RB.HOME, f'B{x}', rows[1][0] / rows[0][0] if rows[0][0] else '')
            put(out, RB.HOME, f'C{x}', rows[1][1] / rows[0][1] if rows[0][1] else '')
        else:
            put(out, RB.HOME, f'B{x}', rv[0])
            put(out, RB.HOME, f'C{x}', rv[1])
    bs = V['BS']['e']
    for i, v in enumerate([bs['cash'], bs['ar'], bs['gbar'], bs['inv'], bs['ap'], bs['adv'], 0]):
        put(out, RB.HOME, f'B{17 + i}', v)
    for i, code in enumerate([2, 1, 3]):
        put(out, RB.HOME, f'G{7 + i}', sum(1 for s in V['SP'] if s['st'] == code))
    # ── 资金报表
    acs = [a for a in V['AC'] if a['ok']]
    put(out, RB.ZJB, 'C7', sum(a['bm'] for a in acs))
    put(out, RB.ZJB, 'F7', sum(a['be'] for a in acs))
    listing_rows(acs, 8, N_ACC, {'A': lambda a: E['A'][a['a'] - 1]['name'], 'B': lambda a: ACC_TYPES[a['at'] - 1], 'C': lambda a: a['bm'],
                                  'D': lambda a: a['inm'], 'E': lambda a: a['outm'], 'F': lambda a: a['be'], 'G': lambda a: a['iny'],
                                  'H': lambda a: a['outy']}, out, RB.ZJB)
    top2 = 10 + N_ACC
    kcs = [k for k in V['KC'] if k['fl2']]
    listing_rows(kcs, top2 + 2, N_CAT, {'A': lambda k: E['C'][k['k'] - 1]['name'], 'C': lambda k: k['cim'], 'D': lambda k: k['com'],
                                         'E': lambda k: k['ciy'], 'F': lambda k: k['coy']}, out, RB.ZJB)
    zrow = top2 + 2 + N_CAT
    zj = [r for r in E['Z'] if r['ok']]
    noc = lambda col, a_, b_: sum(r[col] for r in zj if r['cti'] <= 0 and a_ <= r['du'] <= b_)
    for col_, (k, a_) in zip('CDEF', (('inc', V['ms']), ('out', V['ms']), ('inc', V['ys']), ('out', V['ys']))):
        put(out, RB.ZJB, f'{col_}{zrow}', noc(k, a_, V['me']))
    # ── 往来款报表
    top1, top2w = 6, 11 + LG.N_CUS
    top3 = top2w + 5 + LG.N_SUP
    cus = [c for c in V['CU'] if c['fl']]
    cname = lambda c: '其他客户（不在客户表的）' if c['idx'] == LG.N_CUS else E['K'][c['c'] - 1]['key']
    listing_rows(cus, top1 + 2, LG.N_CUS, {'A': cname, 'C': lambda c: c['am'], 'D': lambda c: c['incm'], 'E': lambda c: c['rcvm'],
                                          'F': lambda c: c['adjm'], 'G': lambda c: c['ae'], 'H': lambda c: c['b30'], 'I': lambda c: c['b60'],
                                          'J': lambda c: c['b90'], 'K': lambda c: c['b90p'], 'L': lambda c: c['od'],
                                          'M': lambda c: c['lastr'] if c['lastr'] else ''}, out, RB.WL)
    allc = [c for c in V['CU'] if c['ok']]
    for col_, k in zip('CDEFG', ('am', 'incm', 'rcvm', 'adjm', 'ae')):
        put(out, RB.WL, f'{col_}{top1 + 1}', sum(c[k] for c in allc))
    sus = [s for s in V['SU'] if s['fl']]
    sname = lambda s: '其他供应商（不在供应商表的）' if s['idx'] == LG.N_SUP else E['G'][s['s'] - 1]['key']
    listing_rows(sus, top2w + 2, LG.N_SUP, {'A': sname, 'C': lambda s: s['pm'], 'D': lambda s: s['inm'], 'E': lambda s: s['paym'],
                                            'F': lambda s: s['adjm'], 'G': lambda s: s['pe'], 'H': lambda s: s['iny'],
                                            'M': lambda s: s['lastp'] if s['lastp'] else ''}, out, RB.WL)
    alls = [s for s in V['SU'] if s['ok']]
    for col_, k in zip('CDEFGH', ('pm', 'inm', 'paym', 'adjm', 'pe', 'iny')):
        put(out, RB.WL, f'{col_}{top2w + 1}', sum(s[k] for s in alls))
    kks = [k for k in V['KC'] if k['fl']]
    listing_rows(kks, top3 + 1, N_CAT, {'A': lambda k: E['C'][k['k'] - 1]['name'], 'B': lambda k: CAT_TYPES[k['ct'] - 1],
                                         'C': lambda k: k['balm'], 'D': lambda k: k['incm'], 'E': lambda k: k['decm'], 'F': lambda k: k['bale']},
                 out, RB.WL)
    # ── 进销存
    sps = [s for s in V['SP'] if s['fl']]
    P = E['P']
    stt = ['', '低于预警', '缺货', '负库存']
    cols = {'A': lambda s: P[s['p'] - 1]['key'], 'B': lambda s: P[s['p'] - 1]['name'], 'E': lambda s: s['qm'], 'F': lambda s: s['vm'],
            'G': lambda s: s['inq'], 'H': lambda s: s['inv'], 'I': lambda s: s['outq'], 'J': lambda s: s['outv'], 'K': lambda s: s['adjq'],
            'L': lambda s: s['adjv'], 'M': lambda s: s['qe'], 'N': lambda s: s['ve'],
            'O': lambda s: s['ve'] / s['qe'] if abs(s['qe']) > 0.00005 else '', 'P': lambda s: s['l1'], 'Q': lambda s: s['l2'],
            'R': lambda s: s['l3'], 'S': lambda s: s['l4'], 'T': lambda s: s['rev'], 'U': lambda s: s['rev'] - s['outv'],
            'V': lambda s: stt[s['st']]}
    listing_rows(sps, 7, N_SP, cols, out, RB.JXC)
    oks = [s for s in V['SP'] if s['ok']]
    for col_, k in zip('EFGHIJKLMNT', ('qm', 'vm', 'inq', 'inv', 'outq', 'outv', 'adjq', 'adjv', 'qe', 've', 'rev')):
        put(out, RB.JXC, f'{col_}6', sum(s[k] for s in oks))
    for j, col_ in enumerate('PQRS', 1):
        put(out, RB.JXC, f'{col_}6', sum(N(s[f'l{j}']) for s in oks))
    # ── 销售分析
    xs = [r for r in E['X'] if r['ok']]
    ms, me, ys = V['ms'], V['me'], V['ys']

    def grp_rows(key, n, names):
        rows = []
        for i in range(1, n + 2):
            g = i if i <= n else 0
            sel_ = [r for r in xs if (P[r['pi'] - 1][key] if r['pi'] > 0 else 0) == g]
            mm = [r for r in sel_ if ms <= r['du'] <= me]
            yy = [r for r in sel_ if ys <= r['du'] <= me]
            row = dict(g=g, mq=sum(r['q'] for r in mm), mr=sum(r['a'] for r in mm), mc=sum(r['cost'] for r in mm),
                       yq=sum(r['q'] for r in yy), yr=sum(r['a'] for r in yy), yc=sum(r['cost'] for r in yy))
            row['fl'] = 1 if any(abs(row[k]) > 0.005 for k in ('mq', 'mr', 'yq', 'yr')) else 0
            row['name'] = (names[g - 1] if g else ('其他（没选品类）' if key == 'pci' else '其他（没选品牌）'))
            rows.append(row)
        return rows
    M_ = sum(r['a'] for r in xs if ms <= r['du'] <= me)
    Y_ = sum(r['a'] for r in xs if ys <= r['du'] <= me)
    gcols = {'A': lambda g: g['name'], 'B': lambda g: g['mq'], 'C': lambda g: g['mr'], 'D': lambda g: g['mc'],
             'E': lambda g: g['mr'] - g['mc'], 'F': lambda g: (g['mr'] - g['mc']) / g['mr'] if g['mr'] else '',
             'G': lambda g: g['mr'] / M_ if M_ else '', 'H': lambda g: g['yq'], 'I': lambda g: g['yr'], 'J': lambda g: g['yc'],
             'K': lambda g: g['yr'] - g['yc'], 'L': lambda g: (g['yr'] - g['yc']) / g['yr'] if g['yr'] else '',
             'M': lambda g: g['yr'] / Y_ if Y_ else ''}
    pcr = grp_rows('pci', N_PC, E['PC'])
    listing_rows([g for g in pcr if g['fl']], 8, N_PC + 1, gcols, out, RB.XF)
    put(out, RB.XF, 'C7', sum(g['mr'] for g in pcr))
    put(out, RB.XF, 'I7', sum(g['yr'] for g in pcr))
    top2 = 11 + N_PC
    brr = grp_rows('bri', N_BR, E['BR'])
    listing_rows([g for g in brr if g['fl']], top2 + 2, N_BR + 1, gcols, out, RB.XF)
    top3 = top2 + 2 + N_BR + 3
    kinds = [lambda r: r['sb'] != 0, lambda r: r['sb'] == 0 and kc_of(E, r) == 1, lambda r: r['sb'] == 0 and kc_of(E, r) == 2,
             lambda r: r['sb'] == 0 and kc_of(E, r) >= 3]
    for i, fn in enumerate(kinds):
        x = top3 + 1 + i
        mm = [r for r in xs if fn(r) and ms <= r['du'] <= me]
        yy = [r for r in xs if fn(r) and ys <= r['du'] <= me]
        put(out, RB.XF, f'B{x}', sum(r['a'] for r in mm))
        put(out, RB.XF, f'C{x}', sum(r['a'] - r['cost'] for r in mm))
        put(out, RB.XF, f'F{x}', sum(r['a'] for r in yy))
        put(out, RB.XF, f'G{x}', sum(r['a'] - r['cost'] for r in yy))
        if i == 0:
            put(out, RB.XF, f'J{x}', sum(r['sb'] for r in mm))
            put(out, RB.XF, f'K{x}', sum(r['sb'] for r in yy))
    top4 = top3 + 8
    ranked = sorted([s for s in V['SP'] if s.get('rk') is not None], key=lambda s: -s['rk'])
    for k in range(1, RB.N_TOP + 1):
        x = top4 + k
        s = ranked[k - 1] if k <= len(ranked) else None
        if s is None:
            put(out, RB.XF, f'A{x}', '')
            put(out, RB.XF, f'B{x}', '')
            continue
        put(out, RB.XF, f'A{x}', k)
        put(out, RB.XF, f'B{x}', P[s['p'] - 1]['key'])
        put(out, RB.XF, f'F{x}', s['yq'])
        put(out, RB.XF, f'G{x}', s['yrev'])
        put(out, RB.XF, f'H{x}', s['yv'])
        put(out, RB.XF, f'K{x}', s['qe'])
    # ── 费用分析
    zj = [r for r in E['Z'] if r['ok']]
    feerows = []
    for kk, c in enumerate(E['C'], 1):
        if not (c['ok'] and c['ct'] == CT['费用']):
            continue
        mm = []
        for m_ in range(1, 13):
            a_ = serial(__import__('datetime').datetime(V['y'], m_, 1))
            from tmodel98 import eom
            b_ = eom(V['y'], m_)
            mm.append(-sum(r['net'] for r in zj if r['cls'] == CT['费用'] and r['cti'] == kk and a_ <= r['du'] <= b_))
        if any(abs(v) > 0.005 for v in mm):
            feerows.append(dict(k=kk, mm=mm, y=sum(mm[:V['m']]), cur=mm[V['m'] - 1]))
    yinc = yval('inc')
    fcols = {'A': lambda f: E['C'][f['k'] - 1]['name'], 'B': lambda f: ITEMS[E['C'][f['k'] - 1]['it'] - 1],
             **{CL(2 + m_): (lambda mm_: (lambda f: f['mm'][mm_ - 1]))(m_) for m_ in range(1, 13)},
             'O': lambda f: f['y'], 'P': lambda f: f['cur'], 'Q': lambda f: f['y'] / yinc if yinc else ''}
    listing_rows(feerows, 8, N_CAT, fcols, out, RB.FY)
    for m_ in range(1, 13):
        put(out, RB.FY, f'{CL(2 + m_)}7', sum(f['mm'][m_ - 1] for f in feerows) + MD[m_]['dep'])
    put(out, RB.FY, 'O7', sum(f['y'] for f in feerows) + yval('dep'))
    top2 = 11 + N_CAT
    for i, k in enumerate(['sell', 'adm', 'fin', 'tax']):
        x = top2 + 1 + i
        for m_ in range(1, 13):
            put(out, RB.FY, f'{CL(2 + m_)}{x}', MD[m_][k])
        put(out, RB.FY, f'O{x}', yval(k))
        put(out, RB.FY, f'P{x}', mval(k))
    # ── 经营分析
    kp = {7: (mval('inc'), yval('inc')), 8: (mval('gp'), yval('gp')), 10: (fee(mval), fee(yval)), 12: (mval('np'), yval('np')),
          16: (mval('pur'), yval('pur'))}
    for x, (a_, b_) in kp.items():
        put(out, RB.JY, f'B{x}', a_)
        put(out, RB.JY, f'C{x}', b_)
    put(out, RB.JY, 'B17', V['BS']['e']['inv'])
    for m_ in range(1, 13):
        x = 24 + m_
        put(out, RB.JY, f'B{x}', MD[m_]['inc'])
        put(out, RB.JY, f'C{x}', MD[m_]['gp'])
        put(out, RB.JY, f'E{x}', MD[m_]['np'])
    # ── 对账单
    out.update(stmt_cells(E, V, sel, 'kh'))
    out.update(stmt_cells(E, V, sel, 'gy'))
    return out


def kc_of(E, r):
    return E['K'][r['ci'] - 1]['kc'] if r['ci'] > 0 else 1


def stmt_cells(E, V, sel, kind):
    out = {}
    kh = kind == 'kh'
    sheet = RB.DKH if kh else RB.DGY
    name, a_, b_ = sel.get(kind, (None, None, None))
    if kh:
        rows = [c for c in V['CU'] if c['fl']]
        if name is None:
            first = rows[0] if rows else None
            name = '' if first is None or first['idx'] == LG.N_CUS else E['K'][first['c'] - 1]['key']
        keys, oks = [k['key'] for k in E['K']], [k['ok'] for k in E['K']]
    else:
        rows = [s for s in V['SU'] if s['fl']]
        if name is None:
            first = rows[0] if rows else None
            name = '' if first is None or first['idx'] == LG.N_SUP else E['G'][first['s'] - 1]['key']
        keys, oks = [g['key'] for g in E['G']], [g['ok'] for g in E['G']]
    from tmodel98 import first_pos
    p_ = first_pos(keys, name) if name else 0
    seq = p_ if p_ and oks[p_ - 1] == 1 else 0
    a = a_ if a_ else V['ms']
    b = b_ if b_ else max(a, V['me'])
    bal = V['ar'] if kh else V['ap']
    lines = []
    if kh:
        for r in E['X']:
            if r['ok'] and a <= r['du'] <= b and (r['ci'] == seq or (seq == E['gb'] and r['sb'] != 0)):
                amt = (r['ar'] if r['ci'] == seq else 0) + (r['sb'] if seq == E['gb'] else 0)
                lines.append((r['du'] * 100000 + r['i'], 'x', r, amt, 0))
        for j, z in enumerate(E['Z'], 1):
            if z['cls'] == CT['收货款'] and z['ci'] == seq and a <= z['du'] <= b:
                lines.append((z['du'] * 100000 + LG.DZ_ZJ + j, 'z', z, 0, z['net']))
        for k, w in enumerate(E['W'], 1):
            if w['ok'] and w['tc'] >= 3 and w['ci'] == seq and a <= w['du'] <= b:
                lines.append((w['du'] * 100000 + LG.DZ_WT + k, 'w', w, 0, w['a']))
    else:
        for r in E['J']:
            if r['ok'] and r['si'] == seq and a <= r['du'] <= b:
                lines.append((r['du'] * 100000 + r['i'], 'x', r, r['a'], 0))
        for j, z in enumerate(E['Z'], 1):
            if z['cls'] == CT['付货款'] and z['si'] == seq and a <= z['du'] <= b:
                lines.append((z['du'] * 100000 + LG.DZ_ZJ + j, 'z', z, 0, -z['net']))
        for k, w in enumerate(E['W'], 1):
            if w['ok'] and w['tc'] <= 2 and w['si'] == seq and a <= w['du'] <= b:
                lines.append((w['du'] * 100000 + LG.DZ_WT + k, 'w', w, 0, w['a']))
    lines.sort(key=lambda t: t[0])
    open_ = bal(seq, a - 1)
    run = open_
    cols = ('A', 'B', 'C', 'J', 'K', 'L') if kh else ('A', 'B', 'C', 'H', 'I', 'J')
    for k, (key, src, r, inc, dec) in enumerate(lines[:LG.N_DZ] if hasattr(LG, 'N_DZ') else lines):
        x = R2.DZR0 + k
        run += inc - dec
        put(out, sheet, f'{cols[0]}{x}', r['du'])
        put(out, sheet, f'{cols[3]}{x}', inc if src == 'x' else '')
        put(out, sheet, f'{cols[4]}{x}', dec if src != 'x' else '')
        put(out, sheet, f'{cols[5]}{x}', run)
    n = len(lines)
    x = R2.DZR0 + n
    put(out, sheet, f'{cols[0]}{x}', '本期合计')
    put(out, sheet, f'{cols[0]}{x + 1}', '期末余额')
    put(out, sheet, f'{cols[5]}{x + 1}', bal(seq, b))
    put(out, sheet, f'{cols[1]}{x + 2}', cn_upper(bal(seq, b)))
    put(out, sheet, f'{cols[3]}{x}', sum(t[3] for t in lines))
    put(out, sheet, f'{cols[4]}{x}', sum(t[4] for t in lines))
    return out
