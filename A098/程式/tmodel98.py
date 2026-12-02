"""A098 测试用的独立 Python 模型：照规则（不是照公式）算录入本每一个自动栏、提示、资金台帐的余额，动账（移动加权平均），
和报表本按一组黄格要的每一个数（view）。"""
import calendar
import datetime as dt
from decimal import Decimal, ROUND_HALF_UP
from layout98 import *
from presets98 import RETAIL, CUSTOMERS

EPOCH = dt.datetime(1899, 12, 30)
EPS = 0.00005
N_CUS = N_KH + 1
N_SUP = N_GY + 1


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
    if isinstance(x, dt.datetime):
        return str(serial(x))
    if isinstance(x, float) and x == int(x):
        x = int(x)
    return ' '.join(str(x).split())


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


def red(tip):
    return bool(tip) and not tip.startswith('注意') and not tip.startswith('（')


def chain_tip(pairs):
    for cond, msg in pairs:
        if cond:
            return msg
    return ''


def wild(s):
    return any(ch in s for ch in '*?~')


def first_pos(keys, text):
    t = text.lower()
    for i, k in enumerate(keys, 1):
        if k.lower() == t:
            return i
    return 0


def lookup_pos(keys, oks, text):
    if text == '':
        return 0
    p = first_pos(keys, text)
    if p == 0:
        return -1
    return p if oks[p - 1] == 1 else -1


def pct(x):
    return (x / 100 if x > 1 else x) if isnum(x) else 0


def rate_of(x):
    if tr(x) == '':
        return ''
    if isnum(x):
        v = x
    else:
        t = tr(x)
        try:
            v = float(t.replace('%', '')) / (100 if '%' in t else 1)
        except ValueError:
            return ''
    return v / 100 if v >= 1 else v


def eom(y, m):
    return serial(dt.datetime(y, m, calendar.monthrange(y, m)[1]))


def ymd(v):
    d = EPOCH + dt.timedelta(days=v)
    return d.year, d.month, d.day


def mi(x):
    y, m, d = ymd(x)
    return y * 12 + m - (1 if x < eom(y, m) else 0)


def cn_int(n):
    T = ' 壹贰叁肆伍陆柒捌玖'
    s = f'{n:012d}'
    units = {1: '仟', 2: '佰', 3: '拾', 4: '亿' if n >= 100000000 else '', 5: '仟', 6: '佰', 7: '拾',
             8: '万' if (n // 10000) % 10000 > 0 else '', 9: '仟', 10: '佰', 11: '拾'}
    raw = ''.join(T[int(s[k - 1])] + units.get(k, '') for k in range(1, 13))
    for u in ('仟', '佰', '拾'):
        raw = raw.replace(' ' + u, ' ')
    t = ' '.join(raw.split())
    return t.replace(' 亿', '亿').replace(' 万', '万').replace(' ', '零')


def cn_upper(x):
    c = int(rnd(abs(x) * 100, 0))
    if c == 0:
        return '零元整'
    yuan, jiao, fen = c // 100, (c % 100) // 10, c % 10
    D = '零壹贰叁肆伍陆柒捌玖'
    out = '负' if x < 0 else ''
    if yuan > 0:
        out += cn_int(yuan) + '元'
    if c % 100 == 0:
        return out + '整'
    out += (D[jiao] + '角') if jiao > 0 else ('零' if yuan > 0 else '')
    out += (D[fen] + '分') if fen > 0 else '整'
    return out


# ===================================================================================== 录入本：主档
def masters(d):
    S = d['S']
    E = dict(S=S)
    E['open'] = dateval(S.get('open'))
    # 资金账户
    acc_rows = [d['A'][i] if i < len(d['A']) else (None,) * 5 for i in range(N_ACC)]
    names = [tr(r[0]) for r in acc_rows]
    A = []
    for i, r in enumerate(acc_rows):
        n, t, o, no, note = r
        nk = names[i]
        first = first_pos(names, nk) == i + 1 if nk else False
        at = len(ACC_TYPES) if tr(t) == '' else (ACC_TYPES.index(tr(t)) + 1 if tr(t) in ACC_TYPES else len(ACC_TYPES))
        blank = all(tr(x) == '' for x in (n, t, o, no, note))
        tip = '' if blank else chain_tip([
            (nk == '', '没填账户名称（这一行别的栏有内容）'), (not first, '账户名称跟上面的重复了（只认上面那一行）'),
            (wild(nk), '名称里不要有 * ? ~（会对错）'), (not numok(o), '期初余额要填数字'),
            (tr(t) != '' and tr(t) not in ACC_TYPES, '注意：类型不在清单里（按「其他」）')])
        ok = 1 if nk and first and not red(tip) else 0
        A.append(dict(name=nk, raw=n, at=at, open=N(o), ok=ok, tip=tip))
    E['A'] = A
    # 收支类别
    cat_rows = [d['C'][i] if i < len(d['C']) else (None,) * 5 for i in range(N_CAT)]
    cnames = [tr(r[0]) for r in cat_rows]
    C = []
    for i, r in enumerate(cat_rows):
        n, t, it, o, note = r
        nk = cnames[i]
        first = first_pos(cnames, nk) == i + 1 if nk else False
        tc = CAT_TYPES.index(tr(t)) + 1 if tr(t) in CAT_TYPES else 0
        raw = ITEMS.index(tr(it)) + 1 if tr(it) in ITEMS else 0
        if tc == CT['费用']:
            ci = raw if raw in ITEM_OK[tc] else ITEM_DEFAULT[tc]
        elif tc == CT['其他收入']:
            ci = raw if raw in ITEM_OK[tc] else ITEM_DEFAULT[tc]
        else:
            ci = 0
        bal_t = tc in (CT['往来款'], CT['借款'], CT['股东投入'])
        blank = all(tr(x) == '' for x in (n, t, it, o))
        tip = '' if blank else chain_tip([
            (nk == '', '没填类别名称（这一行别的栏有内容）'), (not first, '类别名称跟上面的重复了（只认上面那一行）'),
            (wild(nk), '名称里不要有 * ? ~（会对错）'),
            (tc == 0, '类型不认得（从下拉选：收货款、付货款、费用、其他收入、往来款、借款、股东投入、股东取款、购置资产、内部转账）'),
            (not numok(o), '期初余额要填数字'),
            (N(o) != 0 and not bal_t, '期初余额只有往来款、借款、股东投入才填（别的不算）'),
            (tc == CT['费用'] and tr(it) != '' and raw not in ITEM_OK[CT['费用']],
             '利润表项目不对（费用选销售费用、管理费用、财务费用、税金及附加、营业外支出、所得税费用）'),
            (tc == CT['其他收入'] and tr(it) != '' and raw not in ITEM_OK[CT['其他收入']],
             '利润表项目不对（其他收入选其他业务收入、营业外收入、冲减营业成本、冲减财务费用）'),
            (tc == CT['费用'] and tr(it) == '', '注意：没选利润表项目（按管理费用）'),
            (tc == CT['其他收入'] and tr(it) == '', '注意：没选利润表项目（按营业外收入）'),
            (tr(it) != '' and tc not in (CT['费用'], CT['其他收入']), '注意：只有费用、其他收入才看利润表项目（这一行不用选）')])
        ok = 1 if nk and first and tc > 0 and not red(tip) else 0
        C.append(dict(name=nk, ct=tc, it=ci, open=N(o), ok=ok, tip=tip))
    E['C'] = C
    # 位置、品类、品牌
    lrows = [d['L'][i] if i < len(d['L']) else (None, None) for i in range(N_LOC)]
    lnames = [tr(r[0]) for r in lrows]
    E['L'] = [dict(name=lnames[i], ok=1 if lnames[i] and first_pos(lnames, lnames[i]) == i + 1 else 0) for i in range(N_LOC)]
    from presets98 import PROD_CATS, BRANDS
    E['PC'] = [tr(x) for x in (d.get('PC') or PROD_CATS)] + [''] * (N_PC - len(d.get('PC') or PROD_CATS))
    E['BR'] = [tr(x) for x in (d.get('BR') or BRANDS)] + [''] * (N_BR - len(d.get('BR') or BRANDS))
    # 客户、供应商
    pre = [dict(zip(['name', 'kind', 'phone', 'addr', 'open', 'note'], r)) for r in CUSTOMERS]
    E['K'] = parties(pre + list(d['K']), N_KH, 'kh')
    E['G'] = parties(list(d['G']), N_GY, 'gy')
    ckeys = [k['key'] for k in E['K']]
    coks = [k['ok'] for k in E['K']]
    E['retail'] = max(0, lookup_pos(ckeys, coks, RETAIL))
    E['gb'] = max(0, lookup_pos(ckeys, coks, tr(S.get('gb_party')))) if tr(S.get('gb_party')) else 0
    E['gb_rate'] = 0.15 if tr(S.get('gb_rate')) == '' else pct(S.get('gb_rate'))
    E['gb_cap'] = max(0, S['gb_cap']) if isnum(S.get('gb_cap')) else 0
    lp = lambda k: (first_pos(lnames, tr(S.get(k))) or 1)
    E['loc_jh'], E['loc_xs'] = lp('loc_jh'), lp('loc_xs')
    E['life'] = int(S['life']) if isnum(S.get('life')) and S['life'] > 0 else 60
    E['salv'] = pct(S['salv']) if isnum(S.get('salv')) else 0.05
    E['term'] = S['term'] if isnum(S.get('term')) and S['term'] > 0 else 30
    # 商品
    prow = [(d['P'][i] if i < len(d['P']) else None) or {} for i in range(N_SP)]
    pkeys = [tr(p.get('code')) for p in prow]
    P = []
    for i, p in enumerate(prow):
        key = pkeys[i]
        first = 1 if key and first_pos(pkeys, key) == i + 1 else 0
        cost = p.get('cost')
        qs = [p.get(k) for k in SP_Q]
        q0 = sum(N(x) for x in qs)
        c0 = p['c0'] if 'c0' in p else (cost if isnum(cost) else '')
        v0 = p['v0'] if 'v0' in p else (rnd(q0 * c0) if q0 != 0 and isnum(c0) else '')
        cat, br = tr(p.get('cat')), tr(p.get('brand'))
        pci = first_pos(E['PC'], cat) if cat else 0
        bri = first_pos(E['BR'], br) if br else 0
        gbv = rate_of(p.get('gb'))
        gbr = E['gb_rate'] if tr(p.get('gb')) == '' else (gbv if isnum(gbv) else E['gb_rate'])
        blank = all(tr(p.get(k)) == '' for k in SP_INPUT)
        tip = '' if blank else chain_tip([
            (key == '', '没填型号（这一行别的栏有内容）'), (first == 0, '型号跟上面的重复了（只认上面那一行）'),
            (wild(key), '型号里不要有 * ? ~（会对错）'),
            (not numok(cost, p.get('price'), p.get('warn'), c0, v0, *qs), '进价、售价、预警值、期初要填数字'),
            (tr(p.get('gb')) != '' and not (isnum(gbv) and 0 <= gbv <= 1), '国补比例填 0%～100%（例如 15%）'),
            (q0 != 0 and not isnum(v0), '注意：有期初数量，没有期初金额（成本先按 0 算；填参考进价或期初单价）'),
            (any(N(x) < 0 for x in qs), '注意：期初数量是负数'),
            (any(N(qs[j]) != 0 and E['L'][j]['name'] == '' for j in range(4)), '注意：有期初数量的位置在【基础资料】④ 没有名称（数量照算，位置那栏是空的）'),
            (cat != '' and pci == 0, '注意：品类不在【基础资料】⑤ 的清单里（销售分析算在「其他」）'),
            (br != '' and bri == 0, '注意：品牌不在【基础资料】⑥ 的清单里（销售分析算在「其他」）')])
        ok = 1 if key and first == 1 and not red(tip) else 0
        P.append(dict(src=p, key=key, ok=ok, tip=tip, c0=c0, v0=v0, q0=q0, v0v=v0 if ok and isnum(v0) else 0,
                      qs=[N(x) for x in qs], name=tr(p.get('name')), cat=cat, brand=br, unit=tr(p.get('unit')), cost=N(cost),
                      price=p.get('price'), warn=p.get('warn') if isnum(p.get('warn')) else -1, stop=tr(p.get('stop')), pci=pci, bri=bri,
                      gbr=gbr, seq=(i + 1) if key else ''))
    E['P'] = P
    return E


def parties(rows, n, kind):
    rows = rows + [{}] * (n - len(rows))
    keys = [tr((r or {}).get('name')) for r in rows]
    out = []
    for i, r in enumerate(rows):
        r = r or {}
        key = keys[i]
        first = 1 if key and first_pos(keys, key) == i + 1 else 0
        inputs = KH_INPUT if kind == 'kh' else GY_INPUT
        blank = all(tr(r.get(k)) == '' for k in inputs)
        who = '客户' if kind == 'kh' else '供应商'
        pairs = [(key == '', f'没填{who}名称（这一行别的栏有内容）'), (first == 0, '名称跟上面的重复了（只认上面那一行）'),
                 (wild(key), '名称里不要有 * ? ~（会对错）'), (not numok(r.get('open')), '期初要填数字')]
        kc = 0
        if kind == 'kh':
            k = tr(r.get('kind'))
            kc = 1 if k == '' else (CUS_KINDS.index(k) + 1 if k in CUS_KINDS else 4)
            pairs.append((k != '' and k not in CUS_KINDS, '注意：类型不在清单里（按「其他」）'))
        tip = '' if blank else chain_tip(pairs)
        ok = 1 if key and first == 1 and not red(tip) else 0
        out.append(dict(key=key, ok=ok, tip=tip, open=N(r.get('open')), kc=kc, phone=tr(r.get('phone')), seq=(i + 1) if key else '',
                        src=r))
    return out


# ===================================================================================== 录入本：单据
def slip(E, rows, n, kind):
    """销货 (kind='xs') / 进货 ('jh') rows: the auto columns, tips, the values the report reads"""
    keys = [p['key'] for p in E['P']]
    poks = [p['ok'] for p in E['P']]
    ckeys, coks = [k['key'] for k in E['K']], [k['ok'] for k in E['K']]
    gkeys, goks = [g['key'] for g in E['G']], [g['ok'] for g in E['G']]
    lnames = [l['name'] for l in E['L']]
    S = E['S']
    xs = kind == 'xs'
    prefix = tr(S.get('pre_xs' if xs else 'pre_jh')) or ('XS' if xs else 'JH')
    types = XS_TYPES if xs else JH_TYPES
    out = []
    prev = None
    for i in range(n):
        r = rows[i] if i < len(rows) else {}
        pi = lookup_pos(keys, poks, tr(r.get('code')))
        typ = tr(r.get('type'))
        tc = 1 if typ == '' else (types.index(typ) + 1 if typ in types else 0)
        sg = -1 if tc in (2, 4) else 1
        pp = E['P'][pi - 1] if pi > 0 else None
        name = r['name'] if 'name' in r else (pp['name'] if pp else '')
        cat = pp['cat'] if pp else ''
        brand = pp['brand'] if pp else ''
        if 'price' in r:
            price = r['price'] if r['price'] is not None else ''
        else:
            ref = pp['price'] if xs and pp else (pp['cost'] if pp else 0)
            price = (ref if N(ref) != 0 else '') if (pp and tc <= QTY_TYPES) else ''
        qty = r.get('qty')
        if 'amt' in r:
            amt = r['amt']
        else:
            amt = rnd(qty * price) if isnum(qty) and isnum(price) else ''
        ctt = 1 if any(tr(r.get(k)) != '' for k in (('date', 'cust', 'type', 'code', 'qty', 'gb', 'note') if xs else
                                                     ('date', 'sup', 'type', 'code', 'qty', 'note'))) or tr(amt) != '' else 0
        du = dateval(r.get('date')) if (prev is None or tr(r.get('date')) != '') else prev['du']
        if xs:
            pu = tr(r.get('cust')) or RETAIL
        else:
            pu = tr(r.get('sup')) if (prev is None or tr(r.get('sup')) != '') else prev['pu']
        nw = 1 if prev is None else (1 if du != prev['du'] or pu != prev['pu'] else 0)
        sq = 1 if prev is None else ((prev['sq'] + 1 if du == prev['du'] else 1) if nw == 1 else prev['sq'])
        newno = f'{prefix}-{dt_text(du)}-{sq:03d}' if du > 0 else ''
        if 'no' in r:
            no = r['no']
        else:
            no = (newno if (prev is None or nw == 1) else prev['bn']) if ctt else ''
        bn = tr(no) if tr(no) != '' else ('' if prev is None else prev['bn'])
        dl = E['loc_xs'] if xs else E['loc_jh']
        lt = tr(r.get('loc'))
        if lt == '':
            li = dl
        else:
            p_ = first_pos(lnames, lt)
            li = p_ if p_ and E['L'][p_ - 1]['ok'] == 1 else -1
        q = sg * abs(qty) if isnum(qty) and 1 <= tc <= QTY_TYPES else 0
        a = sg * abs(amt) if isnum(amt) else 0
        rec = dict(src=r, i=i + 1, ctt=ctt, du=du, pu=pu, nw=nw, sq=sq, bn=bn, no=no, tc=tc, sg=sg, pi=pi, li=li, name=name, cat=cat,
                   brand=brand, price=price, amt=amt, q=q, a=a)
        stop = pp is not None and pp['stop'] == YES
        if xs:
            ci = max(0, lookup_pos(ckeys, coks, pu))
            isgb = tr(r.get('gb')) == YES
            if 'sub' in r:
                sub = r['sub']
            elif isgb and isnum(amt):
                rate = pp['gbr'] if pp else E['gb_rate']
                raw = rnd(abs(amt) * rate)
                sub = min(raw, E['gb_cap'] * max(1, abs(N(qty)))) if E['gb_cap'] > 0 else raw
            else:
                sub = ''
            sb = sg * abs(sub) if isgb and isnum(sub) else 0
            pay = (a - sb if isnum(amt) else '') if ctt else ''
            tip = chain_tip([
                (tr(r.get('date')) != '' and dateval(r.get('date')) == 0, '日期不对（例如 2026-12-01）'),
                (du == 0, '没填日期（第一行要填，下面可以空着）'),
                (du < E['open'], '（开账以前的不算）'),
                (tc == 0, '类型不认得（从下拉选：销售、退货、补差价、退款）'),
                (pi == -1, '型号不在【商品资料】里（先加上；那一行有红字的也不算）'),
                (li == -1, '出库位置不在【基础资料】④ 的位置清单里'),
                (not numok(qty, price, amt, sub), '数量、单价、金额、国补补贴要填数字'),
                (not isnum(amt), '没有金额（填单价，或直接填金额；送的填 0）'),
                (tr(r.get('gb')) != '' and not isgb, f'国补填「{YES}」或空着'),
                (isgb and isnum(sub) and isnum(amt) and abs(N(sub)) > abs(N(amt)) + 0.005, '国补补贴比金额还多'),
                (not isgb and tr(sub) != '', f'注意：国补没选「{YES}」，填的补贴不算'),
                (isgb and E['gb'] == 0, '注意：【基础资料】的国补往来单位不在【客户】表里（补贴算在「其他客户」）'),
                (tc >= QTY_TYPES + 1 and isnum(qty), '注意：补差价、退款只算钱，数量不算'),
                (pi > 0 and tc <= QTY_TYPES and not isnum(qty), '注意：没填数量（只算钱，不出库）'),
                (pi == 0 and tc <= QTY_TYPES and isnum(qty), '注意：没有型号（只算钱，不算库存和成本）'),
                (stop, '注意：这个型号停用了'),
                (tr(r.get('cust')) != '' and ci == 0, '注意：客户不在【客户】表里（应收汇总算在「其他客户」）')]) if ctt else ''
            rec.update(ci=ci, sub=sub, sb=sb, pay=pay, ar=a - sb)
        else:
            si = max(0, lookup_pos(gkeys, goks, pu)) if pu else 0
            tip = chain_tip([
                (tr(r.get('date')) != '' and dateval(r.get('date')) == 0, '日期不对（例如 2026-12-01）'),
                (du == 0, '没填日期（一张单的第一行要填，下面可以空着）'),
                (du < E['open'], '（开账以前的不算）'),
                (pu == '', '没填供应商（一张单的第一行要填，下面可以空着）'),
                (tc == 0, '类型不认得（从下拉选：进货、退货、补差价、退款）'),
                (pi == -1, '型号不在【商品资料】里（先加上；那一行有红字的也不算）'),
                (li == -1, '入库位置不在【基础资料】④ 的位置清单里'),
                (not numok(qty, price, amt), '数量、单价、金额要填数字'),
                (not isnum(amt), '没有金额（填单价，或直接填金额）'),
                (tc >= QTY_TYPES + 1 and isnum(qty), '注意：补差价、退款只算钱，数量不算'),
                (pi > 0 and tc <= QTY_TYPES and not isnum(qty), '注意：没填数量（只算钱，不入库）'),
                (pi == 0 and tc <= QTY_TYPES and isnum(qty), '注意：没有型号（只算钱，不算库存）'),
                (stop, '注意：这个型号停用了'),
                (pu != '' and si == 0, '注意：供应商不在【供应商】表里（应付汇总算在「其他供应商」）')]) if ctt else ''
            rec.update(si=si)
        rec['tip'] = tip
        rec['ok'] = 1 if ctt and du > 0 and du >= E['open'] and not red(tip) else 0
        rec['err'] = 1 if red(tip) else 0
        out.append(rec)
        prev = rec
    return out


def dt_text(v):
    y, m, d = ymd(v)
    return f'{y:04d}{m:02d}{d:02d}'


def tz_rows(E, rows):
    keys, poks = [p['key'] for p in E['P']], [p['ok'] for p in E['P']]
    lnames = [l['name'] for l in E['L']]
    out = []
    for i in range(N_TZ):
        r = rows[i] if i < len(rows) else {}
        du = dateval(r.get('date'))
        typ = tr(r.get('type'))
        tc = 0 if typ == '' else (TZ_TYPES.index(typ) + 1 if typ in TZ_TYPES else 0)
        sg = 1 if tc == 2 else (-1 if tc in (3, 4) else 0)
        pi = lookup_pos(keys, poks, tr(r.get('code')))

        def li_of(t, default):
            if t == '':
                return default
            p_ = first_pos(lnames, t)
            return p_ if p_ and E['L'][p_ - 1]['ok'] == 1 else -1
        li = li_of(tr(r.get('loc')), E['loc_xs'])
        l2 = 0 if tr(r.get('loc2')) == '' else li_of(tr(r.get('loc2')), 0)
        qty, amt = r.get('qty'), r.get('amt')
        q = (abs(qty) if tc == 1 else sg * abs(qty)) if isnum(qty) else 0
        av = abs(amt) if tc == 2 and isnum(amt) else -1
        blank = all(tr(r.get(k)) == '' for k in TZ_INPUT)
        tip = '' if blank else chain_tip([
            (tr(r.get('date')) != '' and du == 0, '日期不对（例如 2026-12-01）'), (du == 0, '没填日期'), (du < E['open'], '（开账以前的不算）'),
            (tc == 0, '没选类型（调拨、盘盈、盘亏、报损）'), (tr(r.get('code')) == '', '没填型号'),
            (pi == -1, '型号不在【商品资料】里（先加上；那一行有红字的也不算）'), (li == -1, '位置不在【基础资料】④ 的位置清单里'),
            (tc == 1 and tr(r.get('loc2')) == '', '调拨要填调入位置'), (tc == 1 and l2 == -1, '调入位置不在【基础资料】④ 的位置清单里'),
            (tc == 1 and l2 == li, '调入位置跟调出位置一样'), (not numok(qty, amt), '数量、金额要填数字'), (N(qty) == 0, '没填数量'),
            (tc != 1 and tr(r.get('loc2')) != '', '注意：只有调拨才看调入位置'),
            (tc != 2 and isnum(amt), '注意：只有盘盈才看金额（盘亏、报损按当时的平均成本）')])
        ok = 1 if du > 0 and du >= E['open'] and pi > 0 and not red(tip) and not blank else 0
        out.append(dict(src=r, du=du, tc=tc, sg=sg, pi=pi, li=li, l2=l2, q=q, av=av, ok=ok, tip=tip, err=1 if red(tip) else 0,
                        name=E['P'][pi - 1]['name'] if pi > 0 else ''))
    return out


def wt_rows(E, rows):
    ckeys, coks = [k['key'] for k in E['K']], [k['ok'] for k in E['K']]
    gkeys, goks = [g['key'] for g in E['G']], [g['ok'] for g in E['G']]
    out = []
    for i in range(N_WT):
        r = rows[i] if i < len(rows) else {}
        du = dateval(r.get('date'))
        typ = tr(r.get('type'))
        tc = 0 if typ == '' else (WT_TYPES.index(typ) + 1 if typ in WT_TYPES else 0)
        cu, su = tr(r.get('cust')), tr(r.get('sup'))
        ci = -1 if cu == '' else max(0, lookup_pos(ckeys, coks, cu))
        si = -1 if su == '' else max(0, lookup_pos(gkeys, goks, su))
        amt = r.get('amt')
        sup_t, cus_t = tc in (1, 2), tc in (3, 4)
        blank = all(tr(r.get(k)) == '' for k in WT_INPUT)
        tip = '' if blank else chain_tip([
            (tr(r.get('date')) != '' and du == 0, '日期不对（例如 2026-12-01）'), (du == 0, '没填日期'), (du < E['open'], '（开账以前的不算）'),
            (tc == 0, '没选类型（返利抵货款、价保补差、销售折让、坏账核销）'),
            (sup_t and su == '', '返利抵货款、价保补差要填供应商'), (cus_t and cu == '', '销售折让、坏账核销要填客户'),
            (sup_t and cu != '', '返利抵货款、价保补差只填供应商（客户不用填）'), (cus_t and su != '', '销售折让、坏账核销只填客户（供应商不用填）'),
            (not isnum(amt) or N(amt) == 0, '金额要填数字（正数）'),
            (sup_t and si == 0, '注意：供应商不在【供应商】表里（应付汇总算在「其他供应商」）'),
            (cus_t and ci == 0, '注意：客户不在【客户】表里（应收汇总算在「其他客户」）')])
        ok = 1 if du > 0 and du >= E['open'] and tc > 0 and not red(tip) and not blank else 0
        out.append(dict(src=r, du=du, tc=tc, ci=ci, si=si, a=abs(amt) if isnum(amt) else 0, ok=ok, tip=tip, err=1 if red(tip) else 0))
    return out


def zj_rows(E, rows):
    A, C = E['A'], E['C']
    anames, aoks = [a['name'] for a in A], [a['ok'] for a in A]
    cnames, coks = [c['name'] for c in C], [c['ok'] for c in C]
    ckeys, cuoks = [k['key'] for k in E['K']], [k['ok'] for k in E['K']]
    gkeys, goks = [g['key'] for g in E['G']], [g['ok'] for g in E['G']]
    cur = {i + 1: A[i]['open'] if True else 0 for i in range(N_ACC)}
    cur = {i + 1: N(A[i]['raw']) * 0 + A[i]['open'] for i in range(N_ACC)}
    out = []
    for i in range(N_ZJ):
        r = rows[i] if i < len(rows) else {}
        du = dateval(r.get('date'))
        a, peer = tr(r.get('acct')), tr(r.get('peer'))
        cus, sup = tr(r.get('cus')), tr(r.get('sup'))
        inc, out_ = r.get('inc'), r.get('out')
        if a == '':
            ai = 1 if A[0]['ok'] == 1 else 0
        else:
            p_ = first_pos(anames, a)
            ai = p_ if p_ and aoks[p_ - 1] == 1 else -1
        if peer == '':
            pi = 0
        else:
            p_ = first_pos(anames, peer)
            pi = (-2 if p_ == ai else p_) if p_ and aoks[p_ - 1] == 1 else -1
        ok = 1 if (du > 0 and du >= E['open'] and ai > 0 and (tr(inc) != '' or tr(out_) != '') and (tr(inc) == '' or tr(out_) == '')
                   and (tr(inc) == '' or isnum(inc)) and (tr(out_) == '' or isnum(out_))) else 0
        key = ai if ok else ''
        pkey = pi if ok and pi > 0 else ''
        bal = pbal = ''
        if key != '':
            bal = cur[key] + N(inc) - N(out_)
            cur[key] = bal
        if pkey != '':
            pbal = cur[pkey] - N(inc) + N(out_)
            cur[pkey] = pbal
        ci_raw = lookup_pos(ckeys, cuoks, cus)

        def catof(n_, fb=None):
            return n_ if first_pos(cnames, n_) else (fb or n_)
        if 'cat' in r:
            cat = r['cat']
        elif peer == '' and cus == '' and sup == '':
            cat = catof('收货款') if N(inc) > 0 else ''
        elif peer != '':
            cat = catof('内部转账')
        elif cus != '':
            if E['gb'] > 0 and ci_raw == E['gb']:
                cat = catof('收国补补贴', '收货款')
            elif N(out_) > 0:
                cat = catof('退客户款', '收货款')
            else:
                cat = catof('收货款')
        else:
            cat = catof('供应商退款', '付货款') if N(inc) > 0 else catof('付货款')
        ck = tr(cat)
        if ck == '':
            cti = 0
        else:
            p_ = first_pos(cnames, ck)
            cti = p_ if p_ and coks[p_ - 1] == 1 else -1
        ct = C[cti - 1]['ct'] if cti > 0 else 0
        it = C[cti - 1]['it'] if cti > 0 else 0
        ci = (E['retail'] if ct == CT['收货款'] else 0) if cus == '' else max(0, ci_raw)
        si = 0 if sup == '' else max(0, lookup_pos(gkeys, goks, sup))
        net = N(inc) - N(out_) if ok else 0
        if ok == 0:
            cls = 0
        elif pkey != '':
            cls = CT['内部转账']
        elif ct == CT['收货款']:
            cls = CT['收货款']
        elif ct == CT['付货款']:
            cls = CT['付货款'] if sup != '' else 0
        elif CT['费用'] <= ct <= CT['购置资产']:
            cls = ct
        else:
            cls = 0
        neg = key != '' and N(bal) < -0.005 and (A[ai - 1]['at'] if ai > 0 else 0) != ACC_TYPES.index('个人卡') + 1
        blank = all(tr(r.get(k)) == '' for k in ZJ_INPUT)
        tip = '' if blank else chain_tip([
            (tr(r.get('date')) != '' and du == 0, '日期不对（例如 2026-12-01）'), (du == 0, '没填日期'),
            (du < E['open'], '（开账以前的不算：开账那天账上的钱填在【基础资料】② 账户的期初余额）'),
            (ai == -1, '账户不在【基础资料】② 的账户表里'), (ai == 0, '【基础资料】② 还没有账户'),
            ((tr(inc) != '' and not isnum(inc)) or (tr(out_) != '' and not isnum(out_)), '金额要填数字'),
            (tr(inc) != '' and tr(out_) != '', '一行只填收入或支出一边'), (tr(inc) == '' and tr(out_) == '', '没填金额'),
            (pi == -1, '对方账户不在【基础资料】② 的账户表里'), (pi == -2, '对方账户跟本账户一样'),
            (ck == '', '收支类别没选（房租、工资、水电、税费…从下拉选）'),
            (cti == -1, '收支类别不在【基础资料】③ 的表里（或那一行有红字）'),
            (ct == CT['内部转账'] and pi <= 0, '内部转账要填对方账户'), (pi > 0 and ct != CT['内部转账'], '填了对方账户的，收支类别要选内部转账'),
            (cus != '' and sup != '', '客户、供应商只填一个'), (ct == CT['付货款'] and sup == '', '付货款要填供应商'),
            (cus != '' and ct != CT['收货款'], '注意：填了客户，收支类别不是收货款（客户的应收不冲）'),
            (sup != '' and ct != CT['付货款'], '注意：填了供应商，收支类别不是付货款（应付不冲）'),
            (ct == CT['收货款'] and cus != '' and ci_raw <= 0, '注意：客户不在【客户】表里（应收汇总算在「其他客户」）'),
            (ct == CT['付货款'] and sup != '' and si == 0, '注意：供应商不在【供应商】表里（应付汇总算在「其他供应商」）'),
            (neg, '注意：这个账户记到这一行余额是负数（漏记了收入，或者先记了后面的支出）')])
        out.append(dict(src=r, du=du, ai=ai, pi=pi, ok=ok, key=key, pkey=pkey, bal=bal, pbal=pbal, cat=cat, cti=cti, ct=ct, it=it, ci=ci,
                        si=si, net=net, cls=cls, tip=tip, err=1 if red(tip) else 0, inc=N(inc), out=N(out_)))
    return out


def fa_rows(E, rows):
    out = []
    mopen = mi_month(E['open'])
    for i in range(N_FA):
        r = rows[i] if i < len(rows) else {}
        S_ = dateval(r.get('date'))
        D_ = dateval(r.get('dd'))
        ms = (ymd(S_)[0] * 12 + ymd(S_)[1]) if S_ > 0 else 0
        n = int(r['life']) if isnum(r.get('life')) and r['life'] > 0 else E['life']
        sv = pct(r['salv']) if isnum(r.get('salv')) else E['salv']
        cost = r.get('cost')
        cap = rnd(N(cost) * (1 - sv))
        md = (ymd(D_)[0] * 12 + ymd(D_)[1]) if D_ > 0 else 999999
        nm_, pre = tr(r.get('name')), r.get('pre')
        tip = '' if all(tr(r.get(k)) == '' for k in ('name', 'date', 'cost', 'dd')) else chain_tip([
            (nm_ == '', '资产名称没填'), (tr(r.get('date')) != '' and S_ == 0, '购入日期不对（例如 2026-12-01）'), (S_ == 0, '没填购入日期'),
            (not isnum(cost) or N(cost) <= 0, '原值要填正数'),
            (tr(r.get('life')) != '' and not (isnum(r.get('life')) and r['life'] > 0), '折旧月数填正数（例如 60）'),
            (tr(r.get('salv')) != '' and not (isnum(r.get('salv')) and r['salv'] >= 0 and pct(r['salv']) < 1), '残值率填 0%～99%'),
            (tr(pre) != '' and S_ >= E['open'], '开账以后买的不用填开账前已提折旧'),
            (tr(pre) != '' and (not isnum(pre) or pre < 0), '开账前已提折旧要填数字'),
            (N(pre) > cap + 0.005, '开账前已提折旧比可提总额（原值×(1－残值率)）还多'),
            (tr(r.get('dd')) != '' and D_ == 0, '处置日期不对'), (D_ > 0 and D_ < S_, '处置日期比购入日期早'),
            (D_ > 0 and D_ < E['open'], '（开账以前已经处置了，不算）')])
        err = 1 if red(tip) else 0
        ok = 1 if err == 0 and S_ > 0 and isnum(cost) and cost > 0 and (D_ == 0 or D_ >= E['open']) else 0
        mdep = rnd(cap / n) if ok else ''
        if ok and S_ < E['open']:
            p0 = pre if isnum(pre) else min(cap, N(mdep) * max(0, min(mopen - 1, md - 1) - ms))
        else:
            p0 = 0
        bm = max(ms, mopen - 1)
        out.append(dict(src=r, name=nm_, du=S_, dd=D_, cost=N(cost), ms=ms, n=n, sv=sv, cap=cap, md=md, ok=ok, mdep=mdep, p0=p0, bm=bm,
                        tip=tip, err=err, seq=(i + 1) if nm_ else ''))
    return out


def mi_month(v):
    y, m, _ = ymd(v)
    return y * 12 + m


def accd(f, x):
    """accumulated depreciation of asset f at day x (not capped by 计提止 here)"""
    if f['ok'] == 0:
        return 0
    return min(f['cap'], f['p0'] + N(f['mdep']) * max(0, min(mi(x), f['md'] - 1) - f['bm']))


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
        if r['ok'] == 1 and r['pi'] > 0 and r['tc'] > 1:
            av = r['av']
            mv.append(dict(key=r['pi'] * KEY_P + (r['du'] - D_BASE) * KEY_D + 3 * KEY_S + DY_TZ + i, src=3, srow=i, p=r['pi'],
                           d=r['du'], dq=r['q'], aa=max(0, av), rv=0, ba=0 if av >= 0 else 1))
    mv.sort(key=lambda m: m['key'])
    prev = None
    for m in mv:
        pp = P[m['p'] - 1]
        q0, v0 = pp['q0'], pp['v0v']
        m['fs'] = 1 if prev is None or prev['p'] != m['p'] else 0
        m['qb'] = q0 if m['fs'] else prev['qa']
        m['vb'] = v0 if m['fs'] else prev['va']
        m['lb'] = ((v0 / q0 if q0 > EPS else max(0, pp['cost'])) if m['fs'] else prev['la'])
        good = m['qb'] > EPS and m['vb'] >= 0
        m['uc'] = m['vb'] / m['qb'] if good else m['lb']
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
    by_slot = {(m['src'], m['srow']): m for m in mv}
    for i, r in enumerate(X, 1):
        r['cost'] = -by_slot[(2, i)]['dv'] if (r['ok'] == 1 and r['pi'] > 0) else 0
    return mv


def model(d):
    E = masters(d)
    E['X'] = slip(E, d['X'], N_XS, 'xs')
    E['J'] = slip(E, d['J'], N_JH, 'jh')
    E['T'] = tz_rows(E, d['T'])
    E['W'] = wt_rows(E, d['W'])
    E['Z'] = zj_rows(E, d['Z'])
    E['F'] = fa_rows(E, d['F'])
    E['mv'] = movements(E)
    oks = [r for r in E['X'] + E['J'] + E['Z'] + E['T'] + E['W'] if r['ok'] == 1]
    E['last'] = max([r['du'] for r in oks], default=0)
    return E


# ===================================================================================== 报表本：按一组黄格
def last_mv(E, p, x):
    best = None
    for m in E['mv']:
        if m['p'] == p and m['d'] <= x:
            best = m
    return best


def qv(E, p, x, k):
    m = last_mv(E, p, x)
    if m is None:
        pp = E['P'][p - 1]
        return {'qa': pp['q0'], 'va': pp['v0v']}.get(k, 0)
    return m[k]


def cumv(E, p, x, k):
    m = last_mv(E, p, x)
    return 0 if m is None else m[k]


def inv_at(E, x):
    return sum(p['v0v'] for p in E['P'] if p['ok']) + sum(m['dv'] for m in E['mv'] if m['d'] <= x)


def view(E, year=None, month=None):
    V = {}
    base = E['last'] if E['last'] > 0 else (E['open'] if E['open'] > 0 else serial(dt.datetime.now()))
    y = year if year else ymd(base)[0]
    m = max(1, min(12, month)) if month else ymd(base)[1]
    ms = serial(dt.datetime(y, m, 1))
    me = eom(y, m)
    ys = serial(dt.datetime(y, 1, 1))
    V.update(y=y, m=m, ms=ms, me=me, mb=ms - 1, ys=ys, yb=ys - 1, b=max(ys - 1, E['open'] - 1), open=E['open'])
    V['cap_end'] = eom(*ymd(max(E['last'], E['open']))[:2])
    accx = lambda f, x: rnd(accd(f, min(x, V['cap_end'])))
    X, J, T, W, Z, F = E['X'], E['J'], E['T'], E['W'], E['Z'], E['F']
    xs = [r for r in X if r['ok']]
    jh = [r for r in J if r['ok']]
    wt = [r for r in W if r['ok']]
    zj = [r for r in Z if r['ok']]
    mvs = E['mv']
    # ── 月度
    def month_bounds(k):
        if k == 0:
            return max(1, E['open']), ys - 1
        return serial(dt.datetime(y, k, 1)), eom(y, k)
    MD = []
    for k in range(13):
        a, b = month_bounds(k)
        inn = lambda du: a <= du <= b
        row = {}
        row['rev'] = sum(r['a'] for r in xs if inn(r['du']))
        row['gbs'] = sum(r['a'] for r in xs if inn(r['du']) and r['sb'] != 0)
        row['sub'] = sum(r['sb'] for r in xs if inn(r['du']))
        row['zr'] = sum(r['a'] for r in wt if r['tc'] == 3 and inn(r['du']))
        zsum = lambda cond: sum(r['net'] for r in zj if inn(r['du']) and cond(r))
        row['o7'] = zsum(lambda r: r['cls'] == CT['其他收入'] and r['it'] == IT['其他业务收入'])
        row['cogs'] = sum(r['cost'] for r in xs if inn(r['du']))
        row['adj'] = -sum(mm['dv'] for mm in mvs if mm['src'] == 3 and inn(mm['d']))
        row['cx'] = sum(mm['cx'] for mm in mvs if inn(mm['d'])) + sum(r['a'] for r in jh if r['pi'] == 0 and inn(r['du']))
        row['fl'] = (sum(r['a'] for r in wt if r['tc'] <= 2 and inn(r['du']))
                     + zsum(lambda r: r['cls'] == CT['其他收入'] and r['it'] == IT['冲减营业成本']))
        for j in range(1, 7):
            row[f'e{j}'] = -zsum(lambda r, j=j: r['cls'] == CT['费用'] and r['it'] == j)
        row['o8'] = zsum(lambda r: r['cls'] == CT['其他收入'] and r['it'] == IT['营业外收入'])
        row['o10'] = zsum(lambda r: r['cls'] == CT['其他收入'] and r['it'] == IT['冲减财务费用'])
        if k == 0:
            row['dep'] = sum((accx(f, ys - 1) - accx(f, E['open'] - 1)) if ys - 1 >= E['open'] else 0 for f in F)
            row['fal'] = sum(f['cost'] - accx(f, f['dd']) for f in F if f['ok'] and f['dd'] > 0 and E['open'] <= f['dd'] <= ys - 1)
        else:
            row['dep'] = sum(accx(f, eom(y, k)) - accx(f, serial(dt.datetime(y, k, 1)) - 1) for f in F)
            row['fal'] = sum(f['cost'] - accx(f, f['dd']) for f in F if f['ok'] and f['dd'] > 0 and ymd(f['dd'])[:2] == (y, k))
        row['bad'] = sum(r['a'] for r in wt if r['tc'] == 4 and inn(r['du']))
        row['inc'] = row['rev'] - row['zr'] + row['o7']
        row['cost'] = row['cogs'] + row['adj'] + row['cx'] - row['fl']
        row['gp'] = row['inc'] - row['cost']
        row['tax'], row['sell'] = row['e4'], row['e1']
        row['adm'] = row['e2'] + row['dep']
        row['fin'] = row['e3'] - row['o10']
        row['op'] = row['gp'] - row['tax'] - row['sell'] - row['adm'] - row['fin']
        row['nin'] = row['o8']
        row['nout'] = row['e5'] + row['bad'] + row['fal']
        row['tot'] = row['op'] + row['nin'] - row['nout']
        row['itx'] = row['e6']
        row['np'] = row['tot'] - row['itx']
        row['pur'] = sum(r['a'] for r in jh if inn(r['du']))
        row['inv'] = inv_at(E, b) if k else 0
        MD.append(row)
    V['MD'] = MD
    V['mval'] = lambda kk: MD[m][kk]
    V['yval'] = lambda kk: sum(MD[i][kk] for i in range(1, m + 1))
    # ── 客户
    gb = E['gb']

    def ar(c, x):
        o = E['K'][c - 1]['open'] if c > 0 else 0
        v = o + sum(r['ar'] for r in xs if r['ci'] == c and r['du'] <= x)
        if c == gb:
            v += sum(r['sb'] for r in xs if r['du'] <= x)
        v -= sum(r['net'] for r in zj if r['cls'] == CT['收货款'] and r['ci'] == c and r['du'] <= x)
        v -= sum(r['a'] for r in wt if r['tc'] >= 3 and r['ci'] == c and r['du'] <= x)
        return v

    def incr(c, a, b):
        v = sum(r['ar'] for r in xs if r['ci'] == c and a <= r['du'] <= b)
        if c == gb:
            v += sum(r['sb'] for r in xs if a <= r['du'] <= b)
        return v
    CU = []
    for idx in range(1, N_CUS + 1):
        c = idx if idx <= N_KH else 0
        ok = E['K'][c - 1]['ok'] if c > 0 else 1
        row = dict(idx=idx, c=c, ok=ok)
        if ok:
            row.update(ae=ar(c, me), ab=ar(c, V['b']), am=ar(c, ms - 1), incm=incr(c, ms, me), incy=incr(c, ys, me),
                       rcvm=sum(r['net'] for r in zj if r['cls'] == CT['收货款'] and r['ci'] == c and ms <= r['du'] <= me),
                       adjm=sum(r['a'] for r in wt if r['tc'] >= 3 and r['ci'] == c and ms <= r['du'] <= me))
            pos = max(0, row['ae'])
            cc = lambda d_: min(pos, max(0, incr(c, me - d_ + 1, me)))
            row.update(b30=cc(30), b60=cc(60) - cc(30), b90=cc(90) - cc(60), b90p=pos - cc(90), od=pos - cc(E['term']))
            row['lastr'] = max([r['du'] for r in zj if r['cls'] == CT['收货款'] and r['ci'] == c and r['du'] <= me], default=0)
            isg = c == gb
            row.update(arp_e=0 if isg else max(0, row['ae']), gbp_e=max(0, row['ae']) if isg else 0, arn_e=max(0, -row['ae']),
                       arp_b=0 if isg else max(0, row['ab']), gbp_b=max(0, row['ab']) if isg else 0, arn_b=max(0, -row['ab']))
            row['fl'] = 1 if any(abs(row[k]) > 0.005 for k in ('am', 'incm', 'rcvm', 'adjm', 'ae')) else 0
        else:
            row.update({k: 0 for k in ('ae', 'ab', 'am', 'incm', 'incy', 'rcvm', 'adjm', 'b30', 'b60', 'b90', 'b90p', 'od', 'lastr', 'arp_e',
                                        'gbp_e', 'arn_e', 'arp_b', 'gbp_b', 'arn_b', 'fl')})
        CU.append(row)
    V['CU'] = CU
    V['ar'] = ar
    # ── 供应商
    def ap(s, x):
        o = E['G'][s - 1]['open'] if s > 0 else 0
        return (o + sum(r['a'] for r in jh if r['si'] == s and r['du'] <= x)
                + sum(r['net'] for r in zj if r['cls'] == CT['付货款'] and r['si'] == s and r['du'] <= x)
                - sum(r['a'] for r in wt if r['tc'] <= 2 and r['si'] == s and r['du'] <= x))
    SU = []
    for idx in range(1, N_SUP + 1):
        s = idx if idx <= N_GY else 0
        ok = E['G'][s - 1]['ok'] if s > 0 else 1
        row = dict(idx=idx, s=s, ok=ok)
        if ok:
            row.update(pe=ap(s, me), pb=ap(s, V['b']), pm=ap(s, ms - 1),
                       inm=sum(r['a'] for r in jh if r['si'] == s and ms <= r['du'] <= me),
                       iny=sum(r['a'] for r in jh if r['si'] == s and ys <= r['du'] <= me),
                       paym=-sum(r['net'] for r in zj if r['cls'] == CT['付货款'] and r['si'] == s and ms <= r['du'] <= me),
                       adjm=sum(r['a'] for r in wt if r['tc'] <= 2 and r['si'] == s and ms <= r['du'] <= me))
            row['lastp'] = max([r['du'] for r in zj if r['cls'] == CT['付货款'] and r['si'] == s and r['du'] <= me], default=0)
            row['fl'] = 1 if any(abs(row[k]) > 0.005 for k in ('pm', 'inm', 'paym', 'adjm', 'pe')) else 0
        else:
            row.update({k: 0 for k in ('pe', 'pb', 'pm', 'inm', 'iny', 'paym', 'adjm', 'lastp', 'fl')})
        SU.append(row)
    V['SU'] = SU
    V['ap'] = ap
    # ── 收支类别
    KC = []
    for kk, c in enumerate(E['C'], 1):
        row = dict(k=kk, ok=c['ok'], ct=c['ct'])
        if c['ok']:
            s_ = lambda x: sum(r['net'] for r in zj if r['cti'] == kk and r['cls'] == c['ct'] and r['du'] <= x)
            bal = lambda x: (c['open'] - s_(x) if c['ct'] == CT['往来款'] else
                             (c['open'] + s_(x) if c['ct'] in (CT['借款'], CT['股东投入']) else (-s_(x) if c['ct'] == CT['股东取款'] else 0)))
            inc_ = sum(r['inc'] for r in zj if r['cti'] == kk and r['cls'] == c['ct'] and ms <= r['du'] <= me)
            out_ = sum(r['out'] for r in zj if r['cti'] == kk and r['cls'] == c['ct'] and ms <= r['du'] <= me)
            row.update(bale=bal(me), balb=bal(V['b']), balm=bal(ms - 1),
                       incm=out_ if c['ct'] == CT['往来款'] else inc_, decm=inc_ if c['ct'] == CT['往来款'] else out_)
            row['fl'] = 1 if c['ct'] in (CT['往来款'], CT['借款'], CT['股东投入']) and any(
                abs(row[k_]) > 0.005 for k_ in ('balm', 'incm', 'decm', 'bale')) else 0
            tot = lambda col, a_, b_: sum(r[col] for r in zj if r['cti'] == kk and a_ <= r['du'] <= b_)
            row.update(cim=tot('inc', ms, me), com=tot('out', ms, me), ciy=tot('inc', ys, me), coy=tot('out', ys, me))
            row['fl2'] = 1 if any(abs(row[k_]) > 0.005 for k_ in ('cim', 'com', 'ciy', 'coy')) else 0
        else:
            row.update({k_: 0 for k_ in ('bale', 'balb', 'balm', 'incm', 'decm', 'fl', 'cim', 'com', 'ciy', 'coy', 'fl2')})
        KC.append(row)
    V['KC'] = KC
    # ── 资金账户
    AC = []
    pc = ACC_TYPES.index('个人卡') + 1
    for a_i, a in enumerate(E['A'], 1):
        row = dict(a=a_i, ok=a['ok'], at=a['at'])
        if a['ok']:
            bal = lambda x: (a['open'] + sum(r['net'] for r in zj if r['ai'] == a_i and r['du'] <= x)
                             - sum(r['net'] for r in zj if r['pkey'] == a_i and r['du'] <= x))
            flow = lambda c1, c2, a_, b_: (sum(r[c1] for r in zj if r['ai'] == a_i and a_ <= r['du'] <= b_)
                                           + sum(r[c2] for r in zj if r['pkey'] == a_i and a_ <= r['du'] <= b_))
            row.update(be=bal(me), bb=bal(V['b']), bm=bal(ms - 1), inm=flow('inc', 'out', ms, me), outm=flow('out', 'inc', ms, me),
                       iny=flow('inc', 'out', ys, me), outy=flow('out', 'inc', ys, me))
            row['cash_e'] = max(0, row['be']) if a['at'] == pc else row['be']
            row['cash_b'] = max(0, row['bb']) if a['at'] == pc else row['bb']
            row['neg_e'] = max(0, -row['be']) if a['at'] == pc else 0
            row['neg_b'] = max(0, -row['bb']) if a['at'] == pc else 0
        else:
            row.update({k: 0 for k in ('be', 'bb', 'bm', 'inm', 'outm', 'iny', 'outy', 'cash_e', 'cash_b', 'neg_e', 'neg_b')})
        AC.append(row)
    V['AC'] = AC
    # ── 商品
    SP_ = []
    for p_i, p in enumerate(E['P'], 1):
        row = dict(p=p_i, ok=p['ok'])
        if p['ok']:
            row['qm'], row['vm'] = qv(E, p_i, ms - 1, 'qa'), qv(E, p_i, ms - 1, 'va')
            row['qe'], row['ve'] = qv(E, p_i, me, 'qa'), qv(E, p_i, me, 'va')
            for k, kind in (('inq', 'cqi'), ('inv', 'cvi'), ('outq', 'cqo'), ('outv', 'cvo'), ('rev', 'crv')):
                row[k] = cumv(E, p_i, me, kind) - cumv(E, p_i, ms - 1, kind)
            row['adjq'] = row['qe'] - row['qm'] - row['inq'] + row['outq']
            row['adjv'] = row['ve'] - row['vm'] - row['inv'] + row['outv']
            for k, kind in (('yq', 'cqo'), ('yv', 'cvo'), ('yrev', 'crv')):
                row[k] = cumv(E, p_i, me, kind) - cumv(E, p_i, ys - 1, kind)
            for j in range(1, N_LOC + 1):
                if E['L'][j - 1]['ok']:
                    v = p['qs'][j - 1]
                    v += sum(r['q'] for r in jh if r['pi'] == p_i and r['li'] == j and r['du'] <= me)
                    v -= sum(r['q'] for r in xs if r['pi'] == p_i and r['li'] == j and r['du'] <= me)
                    for t in T:
                        if t['ok'] and t['pi'] == p_i and t['du'] <= me:
                            if t['li'] == j:
                                v += -t['q'] if t['tc'] == 1 else t['q']
                            if t['tc'] == 1 and t['l2'] == j:
                                v += t['q']
                    row[f'l{j}'] = v
                else:
                    row[f'l{j}'] = ''
            act = row['qm'] != 0 or row['inq'] != 0 or row['outq'] != 0 or row['yq'] != 0
            w = p['warn']
            row['st'] = 3 if row['qe'] < -EPS else (2 if row['qe'] <= EPS and act else (1 if w >= 0 and row['qe'] <= w + EPS else 0))
            nz = lambda k, e=EPS: abs(row[k]) > e
            row['fl'] = 1 if (nz('qm') or nz('vm', 0.005) or nz('inq') or nz('outq') or nz('qe') or nz('ve', 0.005) or nz('inv', 0.005)
                              or nz('outv', 0.005) or nz('adjv', 0.005) or nz('rev', 0.005)) else 0
            row['rk'] = (row['yrev'] + (N_SP + 1 - p_i) * 1e-7) if (abs(row['yrev']) > 0.005 or row['yq'] != 0) else None
        else:
            row.update(fl=0, st=0, rk=None)
        SP_.append(row)
    V['SP'] = SP_
    # ── 资产
    FA_ = []
    for f in F:
        held = lambda x: f['ok'] and f['du'] <= x and (f['dd'] == 0 or f['dd'] > x)
        row = dict(ce=f['cost'] if held(me) else 0, cb=f['cost'] if held(V['b']) else 0,
                   dpe=accx(f, me) if held(me) else 0, dpb=accx(f, V['b']) if held(V['b']) else 0,
                   pe=f['cost'] if f['ok'] and f['du'] >= E['open'] and f['du'] <= me else 0,
                   pb=f['cost'] if f['ok'] and f['du'] >= E['open'] and f['du'] <= V['b'] else 0)
        FA_.append(row)
    V['FA'] = FA_
    # ── 资产负债表
    pend = lambda x: -sum(r['net'] for r in zj if r['cls'] == 0 and r['du'] <= x)
    opening = (sum(a['open'] for a in E['A'] if a['ok']) + sum(k['open'] for k in E['K'] if k['ok']) + sum(p['v0v'] for p in E['P'] if p['ok'])
               + sum(f['cost'] - f['p0'] for f in F if f['ok'] and f['du'] < E['open'])
               + sum(c['open'] for c in E['C'] if c['ok'] and c['ct'] == CT['往来款']) - sum(g['open'] for g in E['G'] if g['ok'])
               - sum(c['open'] for c in E['C'] if c['ok'] and c['ct'] == CT['借款'])
               - sum(c['open'] for c in E['C'] if c['ok'] and c['ct'] == CT['股东投入']))
    V['opening'] = opening
    cum_e = MD[0]['np'] + V['yval']('np')
    cum_b = MD[0]['np']
    BS = {}
    for tag, x, cum in (('e', me, cum_e), ('b', V['b'], cum_b)):
        s = lambda key, rows: sum(r[key] for r in rows)
        bs = {}
        bs['cash'] = s(f'cash_{tag}', AC)
        bs['ar'] = s(f'arp_{tag}', CU)
        bs['gbar'] = s(f'gbp_{tag}', CU)
        sk = 'pe' if tag == 'e' else 'pb'
        bs['prepay'] = sum(max(0, -r[sk]) for r in SU)
        bk = 'bale' if tag == 'e' else 'balb'
        bs['orec'] = sum(max(0, r[bk]) for r in KC if r['ct'] == CT['往来款'])
        bs['pend'] = pend(x)
        bs['inv'] = inv_at(E, x)
        bs['cur'] = bs['cash'] + bs['ar'] + bs['gbar'] + bs['prepay'] + bs['orec'] + bs['pend'] + bs['inv']
        bs['fac'] = s(f'c{tag}', FA_)
        bs['fad'] = s(f'dp{tag}', FA_)
        bs['fan'] = bs['fac'] - bs['fad']
        bs['ta'] = bs['cur'] + bs['fan']
        bs['ap'] = sum(max(0, r[sk]) for r in SU)
        bs['adv'] = s(f'arn_{tag}', CU)
        bs['opay'] = sum(max(0, -r[bk]) for r in KC if r['ct'] == CT['往来款']) + s(f'neg_{tag}', AC)
        bs['fapay'] = s(f'p{tag}', FA_) + sum(r['net'] for r in zj if r['cls'] == CT['购置资产'] and r['du'] <= x)
        bs['loan'] = sum(r[bk] for r in KC if r['ct'] == CT['借款'])
        bs['tl'] = bs['ap'] + bs['adv'] + bs['opay'] + bs['fapay'] + bs['loan']
        bs['cap'] = sum(r[bk] for r in KC if r['ct'] == CT['股东投入'])
        bs['ret'] = opening + cum - sum(r[bk] for r in KC if r['ct'] == CT['股东取款'])
        bs['eq'] = bs['cap'] + bs['ret']
        bs['tle'] = bs['tl'] + bs['eq']
        bs['chk'] = bs['ta'] - bs['tle']
        BS[tag] = bs
    V['BS'] = BS
    return V
