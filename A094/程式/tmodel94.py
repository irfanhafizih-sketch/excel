"""A094 测试用的独立 Python 模型：照规则（不是照公式）算录入本每一个自动栏、提示，和报表本要的每一个数。
model(d) 算录入本、动账（移动加权平均）、核销；view(M, sel) 按一组黄格算报表。"""
import datetime as dt
import re
from decimal import Decimal, ROUND_HALF_UP
from math import ceil
from layout94 import *

EPOCH = dt.datetime(1899, 12, 30)
EPS = 0.00005


def serial(x):
    return (x - EPOCH).days


def rnd(x, n=2):
    d = Decimal(format(x, '.15g'))
    return float(d.quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def isnum(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool)


def tr(x):
    if x is None:
        return ''
    if isinstance(x, float) and x == int(x):
        x = int(x)
    return ' '.join(str(x).split())


def low(s):
    return s.lower()


def N(x):
    return x if isnum(x) else 0


def dateval(x):
    if x is None or tr(x) == '':
        return 0
    if isinstance(x, dt.datetime):
        v = serial(x)
    elif isnum(x):
        v = int(x)
    else:
        t = tr(x)[:10].strip().replace('.', '-').replace('/', '-')
        try:
            y, m, d_ = (int(p) for p in t.split('-'))
            v = serial(dt.datetime(y, m, d_))
        except Exception:
            return 0
    return v if D_MIN <= v <= D_MAX else 0


def numok(*xs):
    return all(tr(x) == '' or isnum(x) for x in xs)


def text_date(v):
    return (EPOCH + dt.timedelta(days=v)).strftime('%Y-%m-%d')


def red(tip):
    return bool(tip) and not tip.startswith('注意') and not tip.startswith('（')


def chain_tip(pairs):
    for cond, msg in pairs:
        if cond:
            return msg
    return ''


def first_pos(keys, text):
    """MATCH(esc(text), keys, 0): first row (1-based) whose key equals text (case-insensitive), 0 if none"""
    t = low(text)
    for i, k in enumerate(keys, 1):
        if low(k) == t:
            return i
    return 0


def lookup_pos(keys, oks, text):
    if text == '':
        return 0
    p = first_pos(keys, text)
    if p == 0:
        return -1
    return p if oks[p - 1] == 1 else -1


# ===================================================================================== 录入本
def masters(d):
    S = d['S']
    # 商品
    P = []
    rows = list(d['P']) + [None] * (N_SP - len(d['P']))
    keys = [tr((p or {}).get('code')) for p in rows]
    gkeys = []
    grows = list(d['G']) + [None] * (N_GY - len(d['G']))
    for g in grows:
        gkeys.append(tr((g or {}).get('name')))
    for i, p in enumerate(rows):
        p = p or {}
        key = keys[i]
        cost = p.get('cost')
        c0 = p['c0'] if 'c0' in p else (cost if isnum(cost) else '')
        q0 = p.get('q0')
        v0 = p['v0'] if 'v0' in p else (rnd(q0 * c0) if isnum(q0) and isnum(c0) else '')
        first = 1 if key != '' and first_pos(keys, key) == i + 1 else 0
        blank = all(tr(p.get(k)) == '' for k in SP_INPUT)
        sup = tr(p.get('sup'))
        tip = '' if blank else chain_tip([
            (key == '', '没填产品编码（这一行别的栏有内容）'),
            (first == 0, '产品编码跟上面的重复了（只认上面那一行）'),
            (tr(p.get('name')) == '', '没填品名'),
            (not numok(p.get('ppu'), cost, p.get('price'), p.get('warn'), q0, c0, v0), '件数、进价、售价、预警值、期初要填数字'),
            (isnum(q0) and q0 != 0 and not isnum(v0), '有期初数量，没有期初金额（填期初单价或金额）'),
            (N(q0) < 0, '注意：期初数量是负数'),
            (sup != '' and first_pos(gkeys, sup) == 0, '注意：默认供应商不在【供应商】表里')])
        ok = 1 if key != '' and first == 1 and not red(tip) else 0
        P.append(dict(src=p, key=key, first=first, ok=ok, tip=tip, c0=c0, v0=v0,
                      q0v=q0 if ok and isnum(q0) else 0, v0v=v0 if ok and isnum(q0) and isnum(v0) else 0,
                      name=tr(p.get('name')), spec=tr(p.get('spec')), unit=tr(p.get('unit')), cat=tr(p.get('cat')),
                      sup=sup, cost=N(cost), price=p.get('price'), ppu=p.get('ppu'),
                      warn=p.get('warn') if isnum(p.get('warn')) else -1, stop=tr(p.get('stop')),
                      seq=(i + 1) if key != '' else ''))
    # 客户（第一行是预填的 茗博客户）
    from presets94 import CUSTOMERS
    pre = [dict(zip(['name', 'addr', 'phone', 'contact', 'open', 'note'], r)) for r in CUSTOMERS]
    K = parties(pre + list(d['K']), N_KH, '客户')
    G = parties(list(d['G']), N_GY, '供应商')
    return P, K, G


def parties(rows, n, who):
    rows = rows + [None] * (n - len(rows))
    keys = [tr((x or {}).get('name')) for x in rows]
    out = []
    for i, x in enumerate(rows):
        x = x or {}
        key = keys[i]
        first = 1 if key != '' and first_pos(keys, key) == i + 1 else 0
        blank = all(tr(x.get(k)) == '' for k in ('name', 'addr', 'phone', 'contact', 'open', 'note'))
        tip = '' if blank else chain_tip([(key == '', f'没填{who}名称（这一行别的栏有内容）'),
                                          (first == 0, '名称跟上面的重复了（只认上面那一行）'),
                                          (not numok(x.get('open')), '期初要填数字')])
        ok = 1 if key != '' and first == 1 and not red(tip) else 0
        out.append(dict(src=x, key=key, first=first, ok=ok, tip=tip, seq=(i + 1) if key != '' else '',
                        open=N(x.get('open')), addr=x.get('addr'), phone=x.get('phone'), contact=x.get('contact')))
    return out


def disp(v):
    """INDEX(…)&"": the text a cell shows"""
    if v is None:
        return ''
    if isnum(v):
        return tr(v)
    return str(v)


def slip_rows(rows, n, open_, prefix, party_key, extra):
    """shared chain (du, party, nw, sq, no, bn) of a slip-style table; extra(i, row, state) fills the rest"""
    out = []
    rows = list(rows) + [None] * (n - len(rows))
    prev = None
    for i, x in enumerate(rows):
        x = x or {}
        r = dict(src=x)
        first = i == 0
        r['du'] = dateval(x.get('date')) if first or tr(x.get('date')) != '' else prev['du']
        pv = tr(x.get(party_key))
        r['pu'] = pv if first or pv != '' else prev['pu']
        r['nw'] = 1 if first else (1 if (r['du'] != prev['du'] or low(r['pu']) != low(prev['pu'])) else 0)
        r['sq'] = 1 if first else (prev['sq'] + 1 if r['nw'] == 1 and r['du'] == prev['du'] else (1 if r['nw'] == 1 else prev['sq']))
        extra(i, r)          # sets ctt (needs the name/amt the row shows)
        newno = f'{prefix}-{text_date(r["du"])}-{r["sq"]:05d}' if r['du'] > 0 else ''
        if 'no' in x:
            r['no'] = x['no']
        else:
            r['no'] = (newno if (first or r['nw'] == 1) else prev['bn']) if r['ctt'] == 1 else ''
        tn = tr(r['no'])
        r['bn'] = tn if tn != '' else ('' if first else prev['bn'])
        out.append(r)
        prev = r
    return out


def entry(d):
    S = d['S']
    opn = serial(S['open']) if isinstance(S['open'], dt.datetime) else N(S['open'])
    P, K, G = masters(d)
    pkeys, poks = [p['key'] for p in P], [p['ok'] for p in P]
    kkeys, koks = [k['key'] for k in K], [k['ok'] for k in K]
    gkeys, goks = [g['key'] for g in G], [g['ok'] for g in G]
    pre = lambda k, dflt: tr(S.get(k)) or dflt

    # ── 预订登记（先算：销货的单价要用预订价）
    def yd_extra(i, r):
        x = r['src']
        r['cu'] = r['pu']
        r['ci'] = 0 if r['cu'] == '' else max(0, lookup_pos(kkeys, koks, r['cu']))
        r['pi'] = lookup_pos(pkeys, poks, tr(x.get('code')))
        pp = P[r['pi'] - 1] if r['pi'] > 0 else None
        r['name'] = pp['name'] if pp else ''
        r['spec'] = pp['spec'] if pp else ''
        r['unit'] = pp['unit'] if pp else ''
        r['sup'] = pp['sup'] if pp else ''
        r['price'] = x['price'] if 'price' in x else ((pp['price'] if N(pp['price']) != 0 else '') if pp else '')
        q_ = x.get('qty')
        r['amt'] = x['amt'] if 'amt' in x else (rnd(q_ * r['price']) if isnum(q_) and isnum(r['price']) else '')
        r['ctt'] = 1 if ''.join(disp(x.get(k)) for k in ('date', 'cust', 'code', 'qty', 'dep', 'odate', 'ddate', 'void', 'note')) else 0
        r['phone'] = (disp(K[r['ci'] - 1]['phone']) if r['ci'] > 0 else '') if r['ctt'] == 1 else ''
        r['gk'] = f'{r["cu"]}|{tr(x.get("code"))}' if r['cu'] != '' and tr(x.get('code')) != '' else ''
    Y = slip_rows(d['Y'], N_YD, opn, pre('pre_yd', 'YD'), 'cust', yd_extra)
    ygk = [y['gk'] for y in Y]
    for y in Y:
        x = y['src']
        void = tr(x.get('void')) == VOID
        q_ = x.get('qty')
        y['tip'] = '' if y['ctt'] == 0 else chain_tip([
            (tr(x.get('date')) != '' and dateval(x.get('date')) == 0, '日期不对（例如 2026-12-01）'),
            (y['du'] == 0, '没填预订日期（一张单的第一行要填，下面可以空着）'),
            (y['du'] < opn, '（开账以前的不算）'),
            (y['cu'] == '', '没填客户名称（一张单的第一行要填，下面可以空着）'),
            (tr(x.get('code')) == '', '没填产品编码'),
            (y['pi'] == -1, '产品编码不在【商品资料】里（先加上；那一行有红字的也不算）'),
            (not numok(q_, y['price'], y['amt'], x.get('dep')), '数量、单价、金额、定金要填数字'),
            (N(q_) <= 0, '预订数量要填（正数）'),
            ((tr(x.get('odate')) != '' and dateval(x.get('odate')) == 0) or (tr(x.get('ddate')) != '' and dateval(x.get('ddate')) == 0),
             '订货日期、交货日期不对（例如 2026-12-01）'),
            (tr(x.get('void')) != '' and not void, f'作废栏只能选「{VOID}」'),
            (void, '（作废了，不核销；定金照样算收款，退给客户记收款登记负数）'),
            (y['cu'] != '' and y['ci'] == 0, '注意：客户不在【客户】表里（要跟销货登记的客户名称一样才会核销）')])
        rd = red(y['tip'])
        y['ok'] = 1 if y['ctt'] == 1 and y['du'] > 0 and y['du'] >= opn and y['pi'] > 0 and not rd and not void else 0
        y['dp'] = x.get('dep') if (y['ctt'] == 1 and y['du'] > 0 and y['du'] >= opn and not rd and isnum(x.get('dep'))) else 0
        y['err'] = 1 if rd else 0
        y['od'] = dateval(x.get('odate'))
        y['dd'] = dateval(x.get('ddate'))
        y['vd'] = 1 if (y['ctt'] == 1 and y['du'] >= opn and y['du'] > 0 and not rd and void) else 0
        y['qty'] = N(q_)

    # ── 销货登记
    def xs_extra(i, r):
        x = r['src']
        r['cu'] = r['pu']
        r['ci'] = 0 if r['cu'] == '' else max(0, lookup_pos(kkeys, koks, r['cu']))
        t = tr(x.get('type'))
        r['tc'] = 1 if t == '' else (XS_TYPES.index(t) + 1 if t in XS_TYPES else 0)
        r['sg'] = -1 if r['tc'] in (2, 3, 6) else 1
        r['pi'] = lookup_pos(pkeys, poks, tr(x.get('code')))
        pp = P[r['pi'] - 1] if r['pi'] > 0 else None
        r['name'] = x['name'] if 'name' in x else (pp['name'] if pp else '')
        r['spec'] = x['spec'] if 'spec' in x else (pp['spec'] if pp else '')
        r['unit'] = x['unit'] if 'unit' in x else (pp['unit'] if pp else '')
        if 'price' in x:
            r['price'] = x['price']
        elif pp and r['tc'] <= QTY_TYPES:
            ref = pp['price'] if N(pp['price']) != 0 else ''
            yp = first_pos(ygk, f'{r["cu"]}|{tr(x.get("code"))}')
            r['price'] = (Y[yp - 1]['price'] if N(Y[yp - 1]['price']) > 0 else ref) if yp else ref
        else:
            r['price'] = ''
        q_ = x.get('qty')
        r['amt'] = x['amt'] if 'amt' in x else (rnd(q_ * r['price']) if isnum(q_) and isnum(r['price']) else '')
        r['pcs'] = (abs(q_) * pp['ppu'] if isnum(q_) and N(pp['ppu']) > 0 else '') if pp else ''
        r['ctt'] = 1 if ''.join(disp(v) for v in (x.get('date'), x.get('cust'), x.get('type'), x.get('code'), r['name'], q_, r['amt'],
                                                  x.get('rcv'), x.get('note'))) else 0
        r['addr'] = (disp(K[r['ci'] - 1]['addr']) if r['ci'] > 0 else '') if r['ctt'] == 1 else ''
        r['phone'] = (disp(K[r['ci'] - 1]['phone']) if r['ci'] > 0 else '') if r['ctt'] == 1 else ''
    X = slip_rows(d['X'], N_XS, opn, pre('pre_xs', 'XSD'), 'cust', xs_extra)
    for r in X:
        x = r['src']
        q_ = x.get('qty')
        r['q'] = r['sg'] * abs(q_) if isnum(q_) and 1 <= r['tc'] <= QTY_TYPES else 0
        r['a'] = r['sg'] * abs(r['amt']) if isnum(r['amt']) else 0
        r['rv'] = r['sg'] * abs(x.get('rcv')) if isnum(x.get('rcv')) else 0
        r['unpaid'] = (r['a'] - r['rv'] if isnum(r['amt']) else '') if r['ctt'] == 1 else ''
        pp = P[r['pi'] - 1] if r['pi'] > 0 else None
        r['tip'] = '' if r['ctt'] == 0 else chain_tip([
            (tr(x.get('date')) != '' and dateval(x.get('date')) == 0, '日期不对（例如 2026-12-01）'),
            (r['du'] == 0, '没填日期（一张单的第一行要填，下面可以空着）'),
            (r['du'] < opn, '（开账以前的不算）'),
            (r['cu'] == '', '没填客户（一张单的第一行要填，下面可以空着）'),
            (r['tc'] == 0, '类型不认得（从下拉选：销售、退货、换货退回、换货发出、补差价、退款）'),
            (r['pi'] == -1, '产品编码不在【商品资料】里（先加上；那一行有红字的也不算）'),
            (not numok(q_, r['price'], r['amt'], x.get('rcv')), '数量、单价、金额、已收要填数字'),
            (not isnum(r['amt']), '没有金额（填单价，或直接填金额；送的填 0）'),
            (r['tc'] >= QTY_TYPES + 1 and isnum(q_), '注意：补差价、退款只算钱，数量不算'),
            (r['pi'] > 0 and r['tc'] <= QTY_TYPES and not isnum(q_), '注意：没填数量（只算钱，不出库）'),
            (r['pi'] == 0 and r['tc'] <= QTY_TYPES and isnum(q_), '注意：没有产品编码（只算钱，不算库存和成本）'),
            (pp is not None and pp['stop'] == '是', '注意：这个商品停用了'),
            (r['cu'] != '' and r['ci'] == 0, '注意：客户不在【客户】表里（应收汇总算在「其他客户」）')])
        r['ok'] = 1 if r['ctt'] == 1 and r['du'] > 0 and r['du'] >= opn and not red(r['tip']) else 0
        r['err'] = 1 if red(r['tip']) else 0

    # ── 进货登记
    def jh_extra(i, r):
        x = r['src']
        r['su'] = r['pu']
        r['si'] = 0 if r['su'] == '' else max(0, lookup_pos(gkeys, goks, r['su']))
        t = tr(x.get('type'))
        r['tc'] = 1 if t == '' else (JH_TYPES.index(t) + 1 if t in JH_TYPES else 0)
        r['sg'] = -1 if r['tc'] in (2, 3, 6) else 1
        r['pi'] = lookup_pos(pkeys, poks, tr(x.get('code')))
        pp = P[r['pi'] - 1] if r['pi'] > 0 else None
        r['name'] = x['name'] if 'name' in x else (pp['name'] if pp else '')
        r['spec'] = pp['spec'] if pp else ''
        r['unit'] = pp['unit'] if pp else ''
        if 'price' in x:
            r['price'] = x['price']
        else:
            r['price'] = (pp['cost'] if N(pp['src'].get('cost')) != 0 else '') if (pp and r['tc'] <= QTY_TYPES) else ''
        q_ = x.get('qty')
        r['amt'] = x['amt'] if 'amt' in x else (rnd(q_ * r['price']) if isnum(q_) and isnum(r['price']) else '')
        r['pcs'] = (abs(q_) * pp['ppu'] if isnum(q_) and N(pp['ppu']) > 0 else '') if pp else ''
        r['ctt'] = 1 if ''.join(disp(v) for v in (x.get('date'), x.get('sup'), x.get('type'), x.get('code'), r['name'], q_, r['amt'],
                                                  x.get('paid'), x.get('tag'), x.get('note'))) else 0
    J = slip_rows(d['J'], N_JH, opn, pre('pre_jh', 'JHD'), 'sup', jh_extra)
    for r in J:
        x = r['src']
        q_ = x.get('qty')
        r['q'] = r['sg'] * abs(q_) if isnum(q_) and 1 <= r['tc'] <= QTY_TYPES else 0
        r['a'] = r['sg'] * abs(r['amt']) if isnum(r['amt']) else 0
        r['pd'] = r['sg'] * abs(x.get('paid')) if isnum(x.get('paid')) else 0
        r['tg'] = tr(x.get('tag'))
        r['unpaid'] = (r['a'] - r['pd'] if isnum(r['amt']) else '') if r['ctt'] == 1 else ''
        pp = P[r['pi'] - 1] if r['pi'] > 0 else None
        tg = r['tg']
        r['tip'] = '' if r['ctt'] == 0 else chain_tip([
            (tr(x.get('date')) != '' and dateval(x.get('date')) == 0, '日期不对（例如 2026-12-01）'),
            (r['du'] == 0, '没填日期（一张单的第一行要填，下面可以空着）'),
            (r['du'] < opn, '（开账以前的不算）'),
            (r['su'] == '', '没填供应商（一张单的第一行要填，下面可以空着）'),
            (r['tc'] == 0, '类型不认得（从下拉选：进货、退货、换货退回、换货收货、补差价、退款）'),
            (r['pi'] == -1, '产品编码不在【商品资料】里（先加上；那一行有红字的也不算）'),
            (not numok(q_, r['price'], r['amt'], x.get('paid')), '数量、单价、金额、已付要填数字'),
            (not isnum(r['amt']), '没有金额（填单价，或直接填金额）'),
            (r['tc'] >= QTY_TYPES + 1 and isnum(q_), '注意：补差价、退款只算钱，数量不算'),
            (r['pi'] > 0 and r['tc'] <= QTY_TYPES and not isnum(q_), '注意：没填数量（只算钱，不入库）'),
            (r['pi'] == 0 and r['tc'] <= QTY_TYPES and isnum(q_), '注意：没有产品编码（只算钱，不算库存）'),
            (tg != '' and (r['pi'] <= 0 or r['tc'] in (2, 3) or r['tc'] >= QTY_TYPES + 1), '注意：退货、补差价、退款、没有产品编码的不核销预订'),
            (tg != '' and first_pos(ygk, f'{tg}|{tr(x.get("code"))}') == 0, '注意：这个客户没有预订这个产品（不会核销）'),
            (pp is not None and pp['stop'] == '是', '注意：这个商品停用了'),
            (r['su'] != '' and r['si'] == 0, '注意：供应商不在【供应商】表里（应付汇总算在「其他供应商」）')])
        r['ok'] = 1 if r['ctt'] == 1 and r['du'] > 0 and r['du'] >= opn and not red(r['tip']) else 0
        r['err'] = 1 if red(r['tip']) else 0

    # ── 收款、付款
    def pay(rows, n, who, pk, keys, oks):
        out = []
        rows = list(rows) + [None] * (n - len(rows))
        for x in rows:
            x = x or {}
            r = dict(src=x)
            r['du'] = dateval(x.get('date'))
            r['pu'] = tr(x.get(pk))
            r['idx'] = 0 if r['pu'] == '' else max(0, lookup_pos(keys, oks, r['pu']))
            blank = all(tr(x.get(k)) == '' for k in ('date', pk, 'amt', 'way', 'ref', 'note'))
            r['tip'] = '' if blank else chain_tip([
                (tr(x.get('date')) != '' and r['du'] == 0, '日期不对（例如 2026-12-01）'),
                (r['du'] == 0, '没填日期'),
                (r['du'] < opn, '（开账以前的不算）'),
                (r['pu'] == '', f'没填{who}'),
                (not isnum(x.get('amt')), '没填金额（要填数字）'),
                (r['pu'] != '' and r['idx'] == 0, f'注意：{who}不在【{who}】表里（汇总算在「其他{who}」）')])
            r['ok'] = 1 if r['du'] > 0 and r['du'] >= opn and not red(r['tip']) and not blank else 0
            r['err'] = 1 if red(r['tip']) else 0
            r['amt'] = N(x.get('amt'))
            out.append(r)
        return out
    SKr = pay(d['SK'], N_SK, '客户', 'cust', kkeys, koks)
    FKr = pay(d['FK'], N_FK, '供应商', 'sup', gkeys, goks)

    # ── 库存调整
    T = []
    for x in list(d['T']) + [None] * (N_TZ - len(d['T'])):
        x = x or {}
        r = dict(src=x)
        r['du'] = dateval(x.get('date'))
        t = tr(x.get('type'))
        r['tc'] = 0 if t == '' else (TZ_TYPES.index(t) + 1 if t in TZ_TYPES else 0)
        r['sg'] = 1 if r['tc'] == 1 else -1
        r['pi'] = lookup_pos(pkeys, poks, tr(x.get('code')))
        pp = P[r['pi'] - 1] if r['pi'] > 0 else None
        r['name'], r['spec'], r['unit'] = (pp['name'], pp['spec'], pp['unit']) if pp else ('', '', '')
        q_, a_ = x.get('qty'), x.get('amt')
        r['q'] = r['sg'] * abs(q_) if isnum(q_) and r['tc'] > 0 else 0
        r['av'] = abs(a_) if r['tc'] == 1 and isnum(a_) else ''
        blank = all(tr(x.get(k)) == '' for k in TZ_INPUT)
        r['tip'] = '' if blank else chain_tip([
            (tr(x.get('date')) != '' and r['du'] == 0, '日期不对（例如 2026-12-01）'),
            (r['du'] == 0, '没填日期'),
            (r['du'] < opn, '（开账以前的不算）'),
            (r['tc'] == 0, '没选类型（盘盈、盘亏、报损）'),
            (tr(x.get('code')) == '', '没填产品编码'),
            (r['pi'] == -1, '产品编码不在【商品资料】里（先加上；那一行有红字的也不算）'),
            (not numok(q_, a_), '数量、金额要填数字'),
            (N(q_) == 0, '没填数量'),
            (r['tc'] > 1 and isnum(a_), '注意：盘亏、报损按当时的平均成本算，金额不用填（不算）')])
        r['ok'] = 1 if r['du'] > 0 and r['du'] >= opn and r['pi'] > 0 and not red(r['tip']) and not blank else 0
        r['err'] = 1 if red(r['tip']) else 0
        T.append(r)
    return dict(S=S, opn=opn, P=P, K=K, G=G, X=X, J=J, SK=SKr, FK=FKr, T=T, Y=Y)


# ===================================================================================== 动账（移动加权平均）
def movements(E):
    P, X, J, T = E['P'], E['X'], E['J'], E['T']
    mv = []
    for i, r in enumerate(J, 1):
        if r['ok'] == 1 and r['pi'] > 0:
            mv.append(dict(key=r['pi'] * KEY_P + (r['du'] - D_BASE) * KEY_D + 1 * KEY_S + DY_JH + i, src=1, srow=i, p=r['pi'],
                           d=r['du'], dq=r['q'], aa=r['a'], rv=0, ba=0))
    for i, r in enumerate(X, 1):
        if r['ok'] == 1 and r['pi'] > 0:
            mv.append(dict(key=r['pi'] * KEY_P + (r['du'] - D_BASE) * KEY_D + 2 * KEY_S + DY_XS + i, src=2, srow=i, p=r['pi'],
                           d=r['du'], dq=-r['q'], aa=0, rv=r['a'], ba=1))
    for i, r in enumerate(T, 1):
        if r['ok'] == 1:
            av = r['av'] if isnum(r['av']) else -1
            mv.append(dict(key=r['pi'] * KEY_P + (r['du'] - D_BASE) * KEY_D + 3 * KEY_S + DY_TZ + i, src=3, srow=i, p=r['pi'],
                           d=r['du'], dq=r['q'], aa=max(0, av), rv=0, ba=0 if av >= 0 else 1))
    mv.sort(key=lambda m: m['key'])
    prev = None
    for m in mv:
        pp = P[m['p'] - 1]
        q0, v0 = pp['q0v'], pp['v0v']
        m['fs'] = 1 if prev is None or prev['p'] != m['p'] else 0
        m['qb'] = q0 if m['fs'] else prev['qa']
        m['vb'] = v0 if m['fs'] else prev['va']
        m['lb'] = ((v0 / q0 if q0 > EPS else max(0, pp['cost'])) if m['fs'] else prev['la'])
        good = m['qb'] > EPS and m['vb'] >= 0
        m['uc'] = m['vb'] / m['qb'] if good else m['lb']
        m['fb'] = 1 if m['ba'] == 1 and m['dq'] != 0 and not good else 0
        if m['ba'] == 0:
            m['dv'] = m['aa'] if (m['src'] != 1 or m['dq'] != 0 or m['qb'] > EPS) else 0
        elif m['dq'] < 0 and m['qb'] > EPS and abs(m['qb'] + m['dq']) < EPS:
            m['dv'] = -m['vb']
        else:
            m['dv'] = rnd(m['dq'] * m['uc'])
        m['cx'] = m['aa'] if (m['src'] == 1 and m['dq'] == 0 and m['qb'] <= EPS) else 0
        m['qa'] = m['qb'] + m['dq']
        m['va'] = m['vb'] + m['dv']
        m['la'] = m['va'] / m['qa'] if (m['qa'] > EPS and m['va'] >= 0) else m['lb']
        z = lambda k: 0 if m['fs'] else prev[k]
        m['cqi'] = z('cqi') + (m['dq'] if m['src'] == 1 else 0)
        m['cvi'] = z('cvi') + (m['dv'] if m['src'] == 1 else 0)
        m['cqo'] = z('cqo') + (-m['dq'] if m['src'] == 2 else 0)
        m['cvo'] = z('cvo') + (-m['dv'] if m['src'] == 2 else 0)
        m['crv'] = z('crv') + m['rv']
        prev = m
    for t, m in enumerate(mv, 1):
        m['t'] = t
    by_slot = {(m['src'], m['srow']): m for m in mv}
    for i, r in enumerate(X, 1):
        r['cost'] = -by_slot[(2, i)]['dv'] if (r['ok'] == 1 and r['pi'] > 0) else 0
        r['net'] = r['a'] - r['rv']
    for r in J:
        r['net'] = r['a'] - r['pd']
    return mv


def at(mv, p, x):
    """the last movement of product p on or before day x (None = before the first: the opening)"""
    best = None
    for m in mv:
        if m['p'] == p and m['d'] <= x:
            best = m
    return best


def qv(E, mv, p, x, k):
    m = at(mv, p, x)
    if m is None:
        pp = E['P'][p - 1]
        return {'qa': pp['q0v'], 'va': pp['v0v']}.get(k, 0)
    return m[k]


# ===================================================================================== 核销
def matching(E):
    Y, J, X = E['Y'], E['J'], E['X']
    gk = [f'{y["cu"]}|{y["pi"]}' if y['ok'] == 1 else '' for y in Y]
    for i, y in enumerate(Y, 1):
        y['gk2'] = gk[i - 1]
        y['first'] = 1 if gk[i - 1] != '' and first_pos(gk, gk[i - 1]) == i else 0
        y['g'] = first_pos(gk, gk[i - 1]) if gk[i - 1] != '' else 0
        y['gpi'] = y['pi'] if y['first'] else 0
    gpi = [y['gpi'] for y in Y]
    ev = []
    for i, y in enumerate(Y, 1):
        if y['g'] > 0:
            ev.append(dict(key=y['g'] * KEY_P + (y['du'] - D_BASE) * KEY_D + 1 * KEY_S + HX_YD + i, src=1, srow=i, g=y['g'], d=y['du'],
                           qty=y['qty']))
    for i, r in enumerate(J, 1):
        g = 0
        if r['ok'] == 1 and r['pi'] > 0 and r['q'] > 0:
            if r['tg'] != '':
                g = first_pos(gk, f'{r["tg"]}|{r["pi"]}')
            elif gpi.count(r['pi']) == 1:
                g = gpi.index(r['pi']) + 1
        r['g'] = g
        if g > 0:
            ev.append(dict(key=g * KEY_P + (r['du'] - D_BASE) * KEY_D + 2 * KEY_S + HX_JH + i, src=2, srow=i, g=g, d=r['du'], qty=r['q']))
    for i, r in enumerate(X, 1):
        g = 0
        if r['ok'] == 1 and r['pi'] > 0 and r['q'] > 0 and gpi.count(r['pi']) > 0:
            g = first_pos(gk, f'{r["cu"]}|{r["pi"]}')
        r['g'] = g
        if g > 0:
            ev.append(dict(key=g * KEY_P + (r['du'] - D_BASE) * KEY_D + 3 * KEY_S + HX_XS + i, src=3, srow=i, g=g, d=r['du'], qty=r['q']))
    ev.sort(key=lambda e: e['key'])
    prev = None
    for e in ev:
        e['fs'] = 1 if prev is None or prev['g'] != e['g'] else 0
        oa0 = 0 if e['fs'] else prev['oa']
        od0 = 0 if e['fs'] else prev['od']
        e['ma'] = min(e['qty'], oa0) if e['src'] == 2 else 0
        e['md'] = min(e['qty'], od0) if e['src'] == 3 else 0
        e['oa'] = oa0 + (e['qty'] if e['src'] == 1 else 0) - e['ma']
        e['od'] = od0 + (e['qty'] if e['src'] == 1 else 0) - e['md']
        e['cma'] = (0 if e['fs'] else prev['cma']) + e['ma']
        e['cmd'] = (0 if e['fs'] else prev['cmd']) + e['md']
        e['ak'] = (0 if e['fs'] else prev['ak']) + (e['qty'] if e['src'] == 1 else 0)
        prev = e
    for t, e in enumerate(ev, 1):
        e['t'] = t
    for i, r in enumerate(J, 1):
        r['mq'] = next((e['ma'] for e in ev if e['src'] == 2 and e['srow'] == i), 0) if r['g'] > 0 else 0
    for i, y in enumerate(Y, 1):
        if y['g'] > 0:
            e0 = next(e for e in ev if e['src'] == 1 and e['srow'] == i)
            y['ak'] = e0['ak']
            grp = [e for e in ev if e['g'] == y['g']]
            y['maf'], y['mdf'] = grp[-1]['cma'], grp[-1]['cmd']
            q = y['qty']
            y['arr'] = min(q, max(0, y['maf'] - (y['ak'] - q)))
            y['dlv'] = min(q, max(0, y['mdf'] - (y['ak'] - q)))
            y['adt'] = next(e['d'] for e in grp if e['cma'] > y['ak'] - 0.001) if y['arr'] >= q - EPS else 0
            y['odt'] = next(e['d'] for e in grp if e['cmd'] > y['ak'] - 0.001) if y['dlv'] >= q - EPS else 0
        else:
            y['ak'] = y['maf'] = y['mdf'] = y['arr'] = y['dlv'] = y['adt'] = y['odt'] = 0
        q = y['qty']
        if y['vd'] == 1:
            y['st'] = 6
        elif y['ok'] != 1:
            y['st'] = 0
        elif y['dlv'] >= q - EPS:
            y['st'] = 5
        elif y['arr'] >= q - EPS:
            y['st'] = 4
        elif y['arr'] > EPS:
            y['st'] = 3
        elif y['od'] > 0:
            y['st'] = 2
        else:
            y['st'] = 1
    return ev


def cn_int(n):
    n = int(n)
    digits = f'{n:012d}'
    units = {1: '仟', 2: '佰', 3: '拾', 4: '亿' if n >= 100000000 else '', 5: '仟', 6: '佰', 7: '拾',
             8: '万' if (n // 10000) % 10000 > 0 else '', 9: '仟', 10: '佰', 11: '拾'}
    T = ' 壹贰叁肆伍陆柒捌玖'
    raw = ''.join(T[int(digits[k - 1])] + units.get(k, '') for k in range(1, 13))
    s1 = raw.replace(' 仟', ' ').replace(' 佰', ' ').replace(' 拾', ' ')
    s1 = re.sub(' +', ' ', s1).strip(' ')
    return s1.replace(' 亿', '亿').replace(' 万', '万').replace(' ', '零')


def cn_upper(x):
    c = int(rnd(abs(x) * 100, 0))
    if c == 0:
        return '零元整'
    yuan, jiao, fen = c // 100, (c % 100) // 10, c % 10
    D_ = '零壹贰叁肆伍陆柒捌玖'
    out = ('负' if x < 0 else '') + (cn_int(yuan) + '元' if yuan > 0 else '')
    if c % 100 == 0:
        return out + '整'
    out += (D_[jiao] + '角') if jiao > 0 else ('零' if yuan > 0 else '')
    out += (D_[fen] + '分') if fen > 0 else '整'
    return out


def model(d):
    E = entry(d)
    E['mv'] = movements(E)
    E['ev'] = matching(E)
    E['last'] = max([r['du'] for tab in ('X', 'J', 'SK', 'FK', 'T', 'Y') for r in E[tab] if r['ok'] == 1] or [0])
    return E
