"""Expected figures of the A088 statements (账户明细, 供应商对账单, 工地成本明细, 借款明细) and the 工地1..工地12 sheets for one look,
from the independent model; compared cell by cell (the visible grid, the head, the boxes)."""
from layout088 import *
from tmodel088 import xr, N, tx, raw, ser, day, eom, isnum, isdate, D, first_pos
from view088 import per
from rbase088 import ZM, DZ, GC, JMS, GS, N_GD, NALL
from stmt088 import LINE0
from site088 import NSL, FIX, FIXK, NF, T_SLOT0, T_FIX0, T_H10, T_CAT0, T_FEE, T_H11, NT, G0
from check088 import money, cdate, cn_upper


def dval(v, default):
    if isdate(v):
        return ser(v)
    if isnum(v):
        return int(v)
    return default


def tot(rows, key):
    return xr(sum(N(r[key]) for r in rows))


# ============================================================================= the statements
def grid_check(B, ck, L, sheet, cols, opening, lines, total, sig=None, tail=2):
    """opening / each line / total: dict column → value; sig = (signature row, date row) dicts; the rows after are empty"""
    rows = [opening] + lines + [total]
    if sig:
        rows += [{}, sig[0], sig[1]]
    for n, row in enumerate(rows):
        x = LINE0 + n
        for c in cols:
            ck.eq(f'{L} {sheet} 第{x}行 {c}', B.v(sheet, c, x), row.get(c, ''))
    for t in range(tail):
        x = LINE0 + len(rows) + t
        for c in cols:
            ck.eq(f'{L} {sheet} 第{x}行 {c}（空）', B.v(sheet, c, x), '')


def running(lines, plus, minus, bal, start):
    b = start
    for j, ln in enumerate(lines, 1):
        b = xr(N(b) + N(ln.get(plus, '')) - N(ln.get(minus, '')))
        ln[bal] = b
        ln['A'] = j


def check_statements(M, V, B, ck, L):
    zm(M, V, B, ck, L)
    dz(M, V, B, ck, L)
    gc(M, V, B, ck, L)
    jm(M, V, B, ck, L)


def inrange(d0, d1):
    return lambda d: isnum(d) and d0 <= d <= d1


def zm(M, V, B, ck, L):
    b3, e3, g3 = V['look']['zm']
    has = lambda k: M.all_names[k - 1] != '' and any(z['acct_i'] == k or z['peer_i'] == k for z in M.zj)
    if tx(b3) == '':
        a = next((k for k in range(1, NALL + 1) if has(k)), 1)
    else:
        a = first_pos(M.all_names, tx(b3)) or -1
    d0 = dval(e3, V['m0'] + 1)
    d1 = dval(g3, V['m1'])
    name = M.all_names[a - 1] if a > 0 else ''
    host = a - HOFF if a > HOFF else 0
    pr = inrange(d0, d1)
    mine = [z for z in M.zj if a > 0 and z['ok'] and (z['acct_i'] == a or z['peer_i'] == a)]
    if a > 0:
        o = xr(M.all_open[a - 1] + sum(z['net'] for z in M.zj if z['acct_i'] == a and z['date_u'] < d0)
               - sum(z['net'] for z in M.zj if z['peer_i'] == a and z['date_u'] < d0))
        p = xr(sum(z['net'] for z in M.zj if z['acct_i'] == a and z['net'] > 0 and pr(z['date_u']))
               - sum(z['net'] for z in M.zj if z['peer_i'] == a and z['net'] < 0 and pr(z['date_u'])))
        m = xr(-sum(z['net'] for z in M.zj if z['acct_i'] == a and z['net'] < 0 and pr(z['date_u']))
               + sum(z['net'] for z in M.zj if z['peer_i'] == a and z['net'] > 0 and pr(z['date_u'])))
    else:
        o = p = m = 0
    c = xr(o + p - m)
    rows = sorted([z for z in mine if pr(z['date_u'])], key=lambda z: z['zkey'])
    n = len(rows)
    nn = min(n, 400)
    lines = []
    for z in rows[:nn]:
        sgn = (1 if z['acct_i'] == a else -1) * z['net']
        if z['acct_i'] == a:
            other = M.all_names[z['peer_i'] - 1] if z['peer_i'] > 0 else (raw(z['unit']) if raw(z['unit']) != '' else raw(z['cat']))
        else:
            other = M.all_names[z['acct_i'] - 1] if z['acct_i'] > 0 else ''
        lines.append({'B': z['date_u'], 'C': raw(z['no']), 'D': other if sgn > 0 else name, 'E': name if sgn > 0 else other,
                      'F': raw(z['memo']), 'G': raw(z['site']), 'H': raw(z['cat']), 'I': sgn if sgn > 0 else '', 'J': -sgn if sgn < 0 else '',
                      'L': raw(z['note'])})
    running(lines, 'I', 'J', 'K', o)
    if host:
        fee = M.fee_of(lambda r_: r_['ch'] == host, d1)
        ded = xr(-sum(z['net'] for z in M.zj if z['cls'] == 5 and z['gh'] == host and z['date_u'] <= d1))
    else:
        fee = ded = 0
    undue = xr(fee - ded)
    net = xr(c - undue)
    status = ('✘ 选的账户不在【基础资料】的账户表、也不是挂靠单位' if a == -1 else '✘ 起始日比截止日晚' if d0 > d1 else
              '⚠ 这段期间笔数太多，只列了前 400 笔（合计、余额是对的）：把期间缩短' if n > 400 else
              '（账户空着：先显示第一个有收支的账户，在 B3 下拉选别的）' if tx(b3) == '' else '')
    S = ZM
    ck.eq(f'{L} {S} 状态', B.v(S, 'A4'), status)
    ck.eq(f'{L} {S} 标题', B.v(S, 'A5'), M.title + '　' + (name + ' 流水帐' if host > 0 else '账户明细'))
    ck.eq(f'{L} {S} 账户', B.v(S, 'A6'), '账户：' + name + ('（挂靠单位，代收代付）' if host > 0 else ''))
    ck.eq(f'{L} {S} 期间', B.v(S, 'F6'), f'期间：{cdate(d0)} 至 {cdate(d1)}')
    for cc, v in (('A8', o), ('D8', p), ('F8', m), ('I8', c), ('K8', net if host > 0 else '')):
        ck.eq(f'{L} {S} {cc}', B.v(S, cc), v)
    ck.eq(f'{L} {S} 第9行', B.v(S, 'A9'), '' if host == 0 else
          f'挂靠单位：按开票应扣管理费税费 {money(fee)}，已扣 {money(ded)}，应扣未扣 {money(undue)}；还欠我们＝期末余额－应扣未扣＝{money(net)}（都算到截止日）')
    opening = {'B': '上期结转', 'F': f'（{cdate(d0)} 以前）', 'K': o}
    total = {'B': '本期合计', 'I': p, 'J': m, 'K': c}
    grid_check(B, ck, L, S, 'ABCDEFGHIJKL', opening, lines, total)


def dz(M, V, B, ck, L):
    b3, e3, h3, j3 = V['look']['dz']
    if tx(b3) == '':
        u = next((q['u'] for q in V['dd'] if q['act_ap']), 0)
    else:
        u = first_pos(M.dw_names, tx(b3)) or -1
    s2 = 0 if tx(e3) == '' else (first_pos(M.gd_names, tx(e3)) or -1)
    d0 = dval(h3, M.open)
    d1 = dval(j3, V['m1'])
    name = M.dw_names[u - 1] if u > 0 else ''
    iname = tx(M.dw[u - 1]['nm_u']) if u > 0 else ''
    sname = M.gd_names[s2 - 1] if s2 > 0 else ''
    sf = (lambda s: True) if s2 == 0 else (lambda s: s == s2)
    pr = inrange(d0, d1)
    before = lambda d: d < d0
    ys = [y for y in M.yf if u > 0 and y['ok'] and y['u_i'] == u and sf(y['s_i'])]
    zs = [z for z in M.zj if u > 0 and z['cls'] == 2 and z['u_i'] == u and sf(z['s_i'])]
    ws = [w for w in M.wt if u > 0 and w['u_i'] == u and w['e_ap'] != 0 and sf(w['s_i'])]
    if u > 0:
        o = xr((V['dd'][u - 1]['ap0'] if s2 == 0 else 0) + sum(y['amt_u'] for y in ys if before(y['date_u']))
               + sum(z['net'] for z in zs if before(z['date_u'])) + sum(w['e_ap'] for w in ws if before(w['date_u'])))
        p = xr(sum(y['amt_u'] for y in ys if pr(y['date_u'])))
        m = xr(-sum(z['net'] for z in zs if pr(z['date_u'])) - sum(w['e_ap'] for w in ws if pr(w['date_u'])))
        inv = xr(sum(q['total'] for q in M.jx if q['u_i'] == u and q['use'] and sf(q['s_i']) and pr(q['date_u'])))
    else:
        o = p = m = inv = 0
    c = xr(o + p - m)
    items = ([(y['ykey'], 1, y) for y in ys if pr(y['date_u'])] + [(z['zkey'], 2, z) for z in zs if pr(z['date_u'])]
             + [(w['wkey'], 3, w) for w in ws if pr(w['date_u'])])
    items.sort(key=lambda t: t[0])
    n = len(items)
    nn = min(n, 300)
    lines = []
    for key, src, r_ in items[:nn]:
        if src == 1:
            ln = {'C': raw(r_['site']), 'D': raw(r_['dzno']) if raw(r_['dzno']) != '' else raw(r_['ht']),
                  'E': raw(r_['cost']) + ('' if raw(r_['content']) == '' else '：' + raw(r_['content'])),
                  'F': r_['qty'] if raw(r_['qty']) != '' else '', 'G': r_['price'] if raw(r_['price']) != '' else '', 'H': r_['amt_u'],
                  'K': raw(r_['note'])}
        elif src == 2:
            acct = M.all_names[max(1, r_['acct_i']) - 1]
            ln = {'C': raw(r_['site']), 'D': raw(r_['ht']),
                  'E': ('退款' if r_['net'] > 0 else '付款') + ('' if raw(r_['memo']) == '' else '：' + raw(r_['memo'])),
                  'I': -r_['net'], 'K': ('挂靠单位付：' if r_['acct_i'] > HOFF else '我们付：') + acct}
        else:
            ln = {'C': raw(r_['site']), 'D': raw(r_['ht']), 'E': raw(r_['typ']) + ('' if raw(r_['note']) == '' else '：' + raw(r_['note'])),
                  'I': -r_['e_ap'], 'K': '业主代付' if r_['tc'] == 1 else ''}
        ln['B'] = key // SKM
        lines.append(ln)
    running(lines, 'H', 'I', 'J', o)
    status = ('✘ 选的单位不在【往来单位】表' if u == -1 else '✘ 选的工地不在【工地】表' if s2 == -1 else '（还没有应付：先在录入本登应付登记）' if u == 0 else
              '✘ 起始日比截止日晚' if d0 > d1 else '⚠ 这段期间笔数太多，只列了前 300 笔（合计、余额是对的）：把期间缩短，分几张打' if n > 300 else
              '（单位空着：先显示有应付的第一个，在 B3 下拉选别的）' if tx(b3) == '' else '')
    S = DZ
    ck.eq(f'{L} {S} 状态', B.v(S, 'A4'), status)
    ck.eq(f'{L} {S} 标题', B.v(S, 'A5'), M.title + '　对账单')
    party = ('单位：' + name + (f'（{iname}）' if (iname != '' and iname.lower() != name.lower()) else '')
             + (f'　工地：{sname}' if sname != '' else ''))
    ck.eq(f'{L} {S} 单位', B.v(S, 'A6'), party)
    ck.eq(f'{L} {S} 期间', B.v(S, 'F6'), f'期间：{cdate(d0)} 至 {cdate(d1)}')
    for cc, v in (('A8', o), ('D8', p), ('F8', m), ('H8', c), ('J8', ('（预付）' if c < 0 else '') + cn_upper(c))):
        ck.eq(f'{L} {S} {cc}', B.v(S, cc), v)
    ck.eq(f'{L} {S} 第9行', B.v(S, 'A9'), '' if u <= 0 else f'本期收到他的发票 {money(inv)}（进项发票，价税合计）')
    opening = {'B': '上期结转', 'E': f'（{cdate(d0)} 以前）', 'J': o}
    total = {'B': '本期合计', 'H': p, 'I': m, 'J': c}
    sig = ({'B': '单位签章：', 'H': '本公司签章：'}, {'B': '日期：', 'H': '日期：'})
    grid_check(B, ck, L, S, 'ABCDEFGHIJK', opening, lines, total, sig)


def gc(M, V, B, ck, L):
    b3, e3, h3, j3 = V['look']['gc']
    if tx(b3) == '':
        s = next((q['s'] for q in V['sd'] if q['act']), 0)
    else:
        s = first_pos(M.gd_names, tx(b3)) or -1
    t = tx(e3)
    k = 0 if t == '' else (NK + 1 if t == '管理费、税费' else (first_pos(M.cost_names, t) or -1))
    d0 = dval(h3, V['m0'] + 1)
    d1 = dval(j3, V['m1'])
    name = M.gd_names[s - 1] if s > 0 else ''
    kc = (lambda q: True) if k == 0 else ((lambda q: False) if k == NK + 1 else (lambda q: q == k))
    fc = k in (0, NK + 1)
    pr = inrange(d0, d1)
    before = lambda d: d < d0

    def total_of(p_):
        if s <= 0:
            return 0
        v = (sum(y['amt_u'] for y in M.yf if y['s_i'] == s and kc(y['k_i']) and p_(y['date_u']))
             - sum(z['net'] for z in M.zj if z['cls'] == 3 and z['s_i'] == s and kc(z['k_i']) and p_(z['date_u']))
             + sum(w['e_cost'] for w in M.wt if w['s_i'] == s and kc(w['k_i']) and p_(w['date_u'])))
        if fc:
            v += (sum(q['fee'] for q in M.xx if q['live'] and q['s_i'] == s and p_(q['date_u']))
                  + sum(w['e_fee'] for w in M.wt if w['s_i'] == s and p_(w['date_u'])))
        return xr(v)
    o, p = total_of(before), total_of(pr)
    c = xr(o + p)
    keys = {}
    if s > 0:
        for y in M.yf:
            if y['ok'] and y['s_i'] == s and kc(y['k_i']) and pr(y['date_u']):
                keys[y['ykey']] = (1, y)
        for z in M.zj:
            if z['cls'] == 3 and z['s_i'] == s and kc(z['k_i']) and pr(z['date_u']):
                keys[z['zkey']] = (2, z)
        for w in M.wt:
            if w['ok'] and w['s_i'] == s and pr(w['date_u']) and ((w['e_cost'] != 0 and kc(w['k_i'])) or (w['e_fee'] != 0 and fc and w['tc'] == 2)):
                keys[w['wkey']] = (3, w)
        if fc:
            for q in M.xx:
                if q['live'] and q['s_i'] == s and pr(q['date_u']):
                    keys[q['xkey']] = (4, q)
    items = sorted(keys.items())
    n = len(items)
    nn = min(n, 400)
    lines = []
    for key, (src, r_) in items[:nn]:
        if src == 1:
            ln = {'C': '应付登记', 'D': raw(r_['cost']), 'E': raw(r_['unit']), 'F': raw(r_['ht']), 'G': raw(r_['content']), 'H': r_['amt_u']}
        elif src == 2:
            ln = {'C': f'资金台帐（{M.all_names[max(1, r_["acct_i"]) - 1]}付）', 'D': raw(r_['cost']), 'E': raw(r_['unit']), 'F': raw(r_['ht']),
                  'G': raw(r_['memo']), 'H': -r_['net']}
        elif src == 3:
            f2 = r_['tc'] == 2
            ln = {'C': f'往来调整（{raw(r_["typ"])}）', 'D': '管理费、税费' if f2 else raw(r_['cost']), 'E': raw(r_['unit']), 'F': raw(r_['ht']),
                  'G': (raw(r_['fx']) if f2 else '') + ('' if raw(r_['note']) == '' else ('：' if f2 else '') + raw(r_['note'])),
                  'H': r_['e_cost'] + r_['e_fee']}
        else:
            ln = {'C': '销项发票（按开票额算）', 'D': '管理费、税费', 'E': raw(r_['host']), 'F': raw(r_['ht']),
                  'G': f'发票 {r_["no"][1:31]}，开票 {money(r_["total"])}', 'H': N(r_['fee'])}
        ln['B'] = key // SKM
        lines.append(ln)
    running(lines, 'H', 'ZZ', 'I', o)
    status = ('✘ 选的工地不在【工地】表' if s == -1 else '✘ 选的成本分类不在【基础资料】的成本分类表' if k == -1 else
              '（还没有工地：先在录入本【工地】加）' if s == 0 else '✘ 起始日比截止日晚' if d0 > d1 else
              '⚠ 这段期间笔数太多，只列了前 400 笔（合计是对的）：把期间缩短' if n > 400 else '')
    S = GC
    ck.eq(f'{L} {S} 状态', B.v(S, 'A4'), status)
    ck.eq(f'{L} {S} 标题', B.v(S, 'A5'), '工地成本明细：' + name)
    kname = ('管理费、税费' if k == NK + 1 else M.cost_names[k - 1]) if k > 0 else ''
    ck.eq(f'{L} {S} 工地', B.v(S, 'A6'), '工地：' + name + (f'　成本分类：{kname}' if k > 0 else ''))
    ck.eq(f'{L} {S} 期间', B.v(S, 'E6'), f'期间：{cdate(d0)} 至 {cdate(d1)}')
    for cc, v in (('A8', o), ('D8', p), ('G8', c)):
        ck.eq(f'{L} {S} {cc}', B.v(S, cc), v)
    opening = {'B': '以前累计', 'G': f'（{cdate(d0)} 以前，开账以来）', 'I': o}
    total = {'B': '本期合计', 'H': p, 'I': c}
    grid_check(B, ck, L, S, 'ABCDEFGHI', opening, lines, total)


def jm(M, V, B, ck, L):
    b3, e3, g3 = V['look']['jm']
    if tx(b3) == '':
        u = next((q['u'] for q in V['dd'] if q['act_ln']), 0)
    else:
        u = first_pos(M.dw_names, tx(b3)) or -1
    d0 = dval(e3, M.open)
    d1 = dval(g3, V['m1'])
    name = M.dw_names[u - 1] if u > 0 else ''
    pr = inrange(d0, d1)
    zs = [z for z in M.zj if u > 0 and 7 <= z['cls'] <= 10 and z['u_i'] == u]
    ws = [w for w in M.wt if u > 0 and w['u_i'] == u and w['e_ln'] != 0]
    if u > 0:
        o = xr(V['dd'][u - 1]['ln0'] - sum(z['net'] for z in zs if z['date_u'] < d0) + sum(w['e_ln'] for w in ws if w['date_u'] < d0))
        p = xr(-sum(z['net'] for z in zs if z['net'] < 0 and pr(z['date_u'])) + sum(w['e_ln'] for w in ws if w['e_ln'] > 0 and pr(w['date_u'])))
        m = xr(sum(z['net'] for z in zs if z['net'] > 0 and pr(z['date_u'])) - sum(w['e_ln'] for w in ws if w['e_ln'] < 0 and pr(w['date_u'])))
    else:
        o = p = m = 0
    c = xr(o + p - m)
    items = sorted([(z['zkey'], 2, z) for z in zs if pr(z['date_u'])] + [(w['wkey'], 3, w) for w in ws if pr(w['date_u'])], key=lambda t: t[0])
    n = len(items)
    nn = min(n, 200)
    lines = []
    for key, src, r_ in items[:nn]:
        if src == 2:
            ln = {'C': raw(r_['loan']), 'D': raw(r_['cat']) + ('' if raw(r_['memo']) == '' else '：' + raw(r_['memo'])),
                  'E': -r_['net'] if r_['net'] < 0 else '', 'F': r_['net'] if r_['net'] > 0 else '',
                  'H': M.all_names[max(1, r_['acct_i']) - 1]}
        else:
            ln = {'C': raw(r_['loan']), 'D': raw(r_['typ']) + ('' if raw(r_['note']) == '' else '：' + raw(r_['note'])),
                  'E': r_['e_ln'] if r_['e_ln'] > 0 else '', 'F': -r_['e_ln'] if r_['e_ln'] < 0 else ''}
        ln['B'] = key // SKM
        lines.append(ln)
    running(lines, 'E', 'F', 'G', o)
    status = ('✘ 选的人不在【往来单位】表' if u == -1 else '（还没有借款）' if u == 0 else '✘ 起始日比截止日晚' if d0 > d1 else
              '⚠ 笔数太多，只列了前 200 笔（合计、余额是对的）' if n > 200 else '')
    S = JMS
    ck.eq(f'{L} {S} 状态', B.v(S, 'A4'), status)
    ck.eq(f'{L} {S} 标题', B.v(S, 'A5'), M.title + '　借款明细')
    ck.eq(f'{L} {S} 借款人', B.v(S, 'A6'), '借款人：' + name)
    ck.eq(f'{L} {S} 期间', B.v(S, 'D6'), f'期间：{cdate(d0)} 至 {cdate(d1)}')
    for cc, v in (('A8', o), ('C8', p), ('E8', m), ('G8', c)):
        ck.eq(f'{L} {S} {cc}', B.v(S, cc), v)
    opening = {'B': '上期结转', 'D': f'（{cdate(d0)} 以前）', 'G': o}
    total = {'B': '本期合计', 'E': p, 'F': m, 'G': c}
    grid_check(B, ck, L, S, 'ABCDEFGH', opening, lines, total)


# ============================================================================= 工地1..工地12
def check_sites(M, V, B, ck, L):
    picks = V['look'].get('sites') or {}
    for k in range(1, N_GD + 1):
        site_sheet(M, V, B, ck, L, k, picks.get(k, (None, None, None, None)))


def site_sheet(M, V, B, ck, L, k, pick):
    s_txt, h_txt, y_, m_ = pick
    S = GS[k - 1]
    named = [q['s'] for q in V['sd'] if q['act']]
    if tx(s_txt) == '':
        s_raw = named[k - 1] if k <= len(named) else 0
    else:
        s_raw = first_pos(M.gd_names, tx(s_txt)) or -1
    h = 0 if tx(h_txt) == '' else (first_pos(M.gk_names, tx(h_txt)) or -1)
    s = 0 if (s_raw <= 0 or h < 0) else s_raw
    yy = int(N(y_)) if isnum(y_) else V['yr']
    mm = max(1, min(12, int(N(m_)))) if isnum(m_) else (V['mo'] if yy == V['yr'] else 12)
    o_ = V['o_']
    m1 = ser(eom(yy, mm))
    m0 = max(ser(D(yy, mm, 1)) - 1, o_)
    y0 = max(ser(D(yy, 1, 1)) - 1, o_)
    starts = [m0, y0, o_]
    hd = V['hd']
    hok = (lambda hh: True) if h <= 0 else (lambda hh: hh == h)
    mine = [q for q in hd if s > 0 and q['ok'] and q['site_i'] == s and hok(q['host_i'])]
    nc = len(mine)
    nh = sum(1 for q in hd if s > 0 and q['site_i'] == s and q['pf'])
    ncs = min(nc, NSL)
    L1 = 1 + 2 * ncs + (2 if nc > NSL else 0)
    # the slots
    def irw(ci, d):
        I_, R_, W_ = M.ar_parts(M.ht[ci - 1], d)
        return I_, R_, xr(W_)
    slots = []
    dates = starts + [m1]
    for j in range(1, NSL + 1):
        if j <= nc:
            q = mine[j - 1]
            v = {'nm': q['name']}
            for tag, d in zip(('0', '1', '2', 'e'), dates):
                v['I' + tag], v['R' + tag], v['W' + tag] = irw(q['i'], d)
        else:
            v = {'nm': ''}
            for tag in ('0', '1', '2', 'e'):
                v['I' + tag] = v['R' + tag] = v['W' + tag] = 0
        slots.append(v)
    # totals of the selection
    T = {}
    for tag, d in zip(('0', '1', '2', 'e'), dates):
        if s == 0:
            T['I' + tag] = T['R' + tag] = T['W' + tag] = 0
            continue
        to = lambda x: isnum(x) and x <= d
        i0s = sum(q['i0'] for q in hd if q['ok'] and q['site_i'] == s and hok(q['host_i']))
        r0s = sum(q['rc0'] for q in hd if q['ok'] and q['site_i'] == s and hok(q['host_i']))
        T['I' + tag] = xr(i0s + sum(x['total'] for x in M.xx if x['use'] and x['s_i'] == s and hok(x['ch']) and to(x['date_u'])))
        T['R' + tag] = xr(r0s + sum(z['net'] for z in M.zj if z['cls'] == 1 and z['s_i'] == s and hok(z['ch']) and to(z['date_u']))
                          + sum(w['e_rcv'] for w in M.wt if w['s_i'] == s and hok(w['ch']) and to(w['date_u'])))
        T['W' + tag] = xr(sum(w['e_wo'] for w in M.wt if w['s_i'] == s and hok(w['ch']) and to(w['date_u'])))
    rest = {'nm': f'其余{nc - NSL}份合同' if nc > NSL else ''}
    for kk in ('I0', 'I1', 'I2', 'Ie', 'R0', 'R1', 'R2', 'Re', 'W0', 'W1', 'W2', 'We'):
        rest[kk] = xr(T[kk] - sum(v[kk] for v in slots)) if nc > NSL else 0
    slots.append(rest)
    for v in slots:
        for p_ in range(3):
            Is, Rs, Ws = v[f'I{p_}'], v[f'R{p_}'], v[f'W{p_}']
            v[f'rec{p_}'] = xr(max(0, min(v['Ie'], v['Re'] + v['We']) - Is))
            v[f'unr{p_}'] = xr(v['Ie'] - Is - v[f'rec{p_}'])
            v[f'prv{p_}'] = xr(min(v['Re'] - Rs, max(0, Is - Rs - Ws)))
    # categories of the whole site
    cats = []
    for q in range(1, NK + 1):
        kn = M.cost_names[q - 1]
        vals = []
        for p_ in range(3):
            pr = per(starts[p_], m1)
            if s == 0 or kn == '':
                vals.append(0)
                continue
            vals.append(xr(sum(y['amt_u'] for y in M.yf if y['s_i'] == s and y['k_i'] == q and pr(y['date_u']))
                           - sum(z['net'] for z in M.zj if z['cls'] == 3 and z['s_i'] == s and z['k_i'] == q and pr(z['date_u']))
                           + sum(w['e_cost'] for w in M.wt if w['s_i'] == s and w['k_i'] == q and pr(w['date_u']))))
        if any(abs(v) > 0.005 for v in vals):
            cats.append((kn, vals))
    nk = len(cats)
    A_ = L1 + NF
    C_ = A_ + 1 + nk + 1 + 3
    # the table
    tbl = {}
    tbl[1] = dict(lab='一、销售额', no='1' if L1 == 1 else ('1=2' if L1 == 2 else ('1=2+3' if L1 == 3 else f'1=2+…+{L1}')),
                  v=[xr(T['Ie'] - T[f'I{p_}']) for p_ in range(3)])
    for j, v in enumerate(slots, 1):
        for part, word, key in ((0, '已收款', 'rec'), (1, '未收款', 'unr')):
            tt = T_SLOT0 + 2 * (j - 1) + part
            lab = '' if v['nm'] == '' else (('其中：' if part == 0 else '　　　') + v['nm'] + f'开具发票销售额（{word}）')
            tbl[tt] = dict(lab=lab, no=tt, v=[v[f'{key}{p_}'] for p_ in range(3)])
    fx_code = {kk: i + 1 for i, kk in enumerate(FX_KEYS)}
    F = {}
    for p_ in range(3):
        pr = per(starts[p_], m1)
        f = {}
        for kk in FX_KEYS:
            f[kk] = xr(sum(x[kk] for x in M.xx if x['use'] and x['s_i'] == s and hok(x['ch']) and pr(x['date_u']))
                       + sum(w['e_fee'] for w in M.wt if w['s_i'] == s and hok(w['ch']) and w['fxc'] == fx_code[kk] and pr(w['date_u'])))
        f['h2'] = sum(f[t] for t in TAX_FX)
        f['h3'] = f['gl'] + f['qt']
        hacc = (lambda a: a == HOFF + h) if h > 0 else (lambda a: a > HOFF)
        for dk in (1, 2, 3):
            f[f'd{dk}'] = xr(-sum(z['net'] for z in M.zj if hacc(z['acct_i']) and z['s_i'] == s and z['dz'] == dk and pr(z['date_u'])))
        f['h4'] = f['d1'] + f['d2'] + f['d3']
        f['r2'] = xr(sum(v[f'prv{p_}'] for v in slots))
        f['r1'] = xr(T['Re'] - T[f'R{p_}'] - f['r2'])
        f['h5'] = f['r1'] + f['r2']
        f['k1'] = f['h3']
        f['k2'] = f['h2'] + f['h4']
        f['h6'] = f['k1'] + f['k2']
        f['s1'] = xr(tbl[1]['v'][p_] - f['r1'] - (T['We'] - T[f'W{p_}']))
        f['s2'] = xr(T[f'I{p_}'] - T[f'R{p_}'] - T[f'W{p_}'])
        f['s3'] = f['r2']
        f['h7'] = f['s1'] + f['s2'] - f['s3']
        f['h8'] = f['h5'] - f['h6']
        hh_ok = (lambda x: x == h) if h > 0 else (lambda x: x > 0)
        f['t1'] = xr(sum(z['hx'] for z in M.zj if hh_ok(z['hh']) and z['s_i'] == s and z['hx'] > 0 and pr(z['date_u'])))
        f['t2'] = xr(-sum(z['hx'] for z in M.zj if hh_ok(z['hh']) and z['s_i'] == s and z['hx'] < 0 and pr(z['date_u'])))
        flow = (sum(z['net'] for z in M.zj if hacc(z['acct_i']) and z['s_i'] == s and pr(z['date_u']))
                - sum(z['net'] for z in M.zj if hacc(z['peer_i']) and z['s_i'] == s and pr(z['date_u'])))
        ded = -sum(z['net'] for z in M.zj if z['cls'] == 5 and hh_ok(z['gh']) and z['s_i'] == s and pr(z['date_u']))
        f['h9'] = xr(flow - (f['h2'] + f['h3']) + ded)
        f['t3'] = xr(f['h9'] - (f['h8'] + f['t1'] - f['t2']))
        F[p_] = f
    for i, (kk, lab) in enumerate(FIX):
        n = L1 + i + 1
        nf = lambda key: L1 + FIXK.index(key) + 1
        no = {'h2': f'{n}={n + 1}+…+{n + 6}', 'h3': f'{n}={n + 1}+{n + 2}', 'h4': f'{n}={n + 1}+{n + 2}+{n + 3}', 'h5': f'{n}={n + 1}+{n + 2}',
              'h6': f'{n}={n + 1}+{n + 2}', 'k1': f'{n}={nf("h3")}', 'k2': f'{n}={nf("h2")}+{nf("h4")}', 'h7': f'{n}={n + 1}+{n + 2}-{n + 3}',
              's3': f'{n}={nf("r2")}', 'h8': f'{n}={nf("h5")}-{nf("h6")}', 'h9': f'{n}={nf("h8")}+{n + 1}-{n + 2}+{n + 3}'}.get(kk, str(n))
        tbl[T_FIX0 + i] = dict(lab=lab, no=no, v=[F[p_][kk] for p_ in range(3)])
    n10 = A_ + 1
    fee_v = []
    whole = []
    for p_ in range(3):
        pr = per(starts[p_], m1)
        fee_v.append(0 if s == 0 else xr(sum(x['fee'] for x in M.xx if x['live'] and x['s_i'] == s and pr(x['date_u']))
                                         + sum(w['e_fee'] for w in M.wt if w['s_i'] == s and pr(w['date_u']))))
        whole.append(0 if s == 0 else xr(sum(x['total'] for x in M.xx if x['use'] and x['s_i'] == s and pr(x['date_u']))))
    h10 = [xr(sum(c[1][p_] for c in cats) + fee_v[p_]) for p_ in range(3)]
    tbl[T_H10] = dict(lab='十、工地成本费用（整个工地，不分挂靠单位）', no=f'{n10}={n10 + 1}' + (f'+…+{n10 + nk + 1}' if nk > 0 else ''), v=h10)
    for q, (kn, vals) in enumerate(cats, 1):
        tbl[T_CAT0 + q - 1] = dict(lab=('其中：' if q == 1 else '　　　') + kn, no=str(n10 + q), v=vals)
    tbl[T_FEE] = dict(lab=('其中：' if nk == 0 else '　　　') + '管理费、税费（挂靠单位按开票额算的）', no=str(n10 + nk + 1), v=fee_v)
    n11 = n10 + nk + 2
    gp = [xr(whole[p_] - h10[p_]) for p_ in range(3)]
    tbl[T_H11] = dict(lab='十一、工地毛利（整个工地：销售额－成本费用）', no=str(n11), v=gp)
    tbl[T_H11 + 1] = dict(lab='　　　毛利率', no='', v=['' if abs(whole[p_]) < 0.005 else f'{xr(gp[p_] / whole[p_] * 100, 1):.1f}%' for p_ in range(3)])
    i0all = sum(q['i0'] for q in hd if q['ok'] and q['site_i'] == s) if s > 0 else 0
    cost0 = V['sd'][max(1, s) - 1]['cost0']
    tbl[T_H11 + 2] = dict(lab='　　　开工累计毛利（含开账前的开票和成本）', no=str(n11 + 2), v=['', '', xr(i0all + whole[2] - h10[2] - cost0) if s > 0 else 0])
    # the grid rows
    order = []
    if s > 0:
        order = [1] + list(range(2, L1 + 1)) + [T_FIX0 + i for i in range(NF)] + [T_H10] + [T_CAT0 + q for q in range(nk)] + [T_FEE] + \
                [T_H11, T_H11 + 1, T_H11 + 2]
        assert len(order) == C_, (len(order), C_)
    for p, tt in enumerate(order, 1):
        x = G0 + p - 1
        d = tbl[tt]
        ck.eq(f'{L} {S} 第{x}行 项目', B.v(S, 'A', x), d['lab'])
        ck.eq(f'{L} {S} 第{x}行 栏次', B.v(S, 'B', x), d['no'])
        for j, cc in enumerate('CDE'):
            ck.eq(f'{L} {S} 第{x}行 {d["lab"].strip()} {cc}', B.v(S, cc, x), d['v'][j])
    x = G0 + len(order)
    for cc in 'ABCDE':
        ck.eq(f'{L} {S} 第{x}行 {cc}（空）', B.v(S, cc, x), '')
    # the head
    sd = V['sd'][max(1, s) - 1]
    if s == 0:
        ttl = f'（还没有第 {k} 个工地：在录入本【工地】加，或者在 H3 选工地）'
    else:
        ttl = sd['name'] + '工地运营情况'
    ck.eq(f'{L} {S} 标题', B.v(S, 'A1'), ttl)
    if s == 0:
        hostlab = ''
    elif h > 0:
        hostlab = M.gk_names[h - 1]
    elif nh == 0:
        hostlab = '（这个工地还没有合同）'
    elif nh == 1:
        first = next((q for q in hd if q['ok'] and q['site_i'] == s), None)
        hostlab = M.gk_names[max(1, first['host_i'] if first else 1) - 1]
    else:
        hostlab = f'全部挂靠单位（{nh} 家）'
    ck.eq(f'{L} {S} 挂靠单位名称', B.v(S, 'A2'), '挂靠单位名称：' + hostlab)
    ck.eq(f'{L} {S} 项目名称', B.v(S, 'C2'), '项目名称：' + ('' if s == 0 else (sd['full'] or sd['name'])))
    ck.eq(f'{L} {S} 甲方', B.v(S, 'A3'), '甲方：' + ('' if s == 0 else sd['owner']))
    c3 = ('✘ H4 选的挂靠单位不在【挂靠单位】表' if h < 0 else '✘ H3 选的工地不在【工地】表' if s_raw < 0 else '' if s == 0 else
          f'合同 {nc} 份' + (f'（只列前 {NSL} 份，其余合在一起）' if nc > NSL else ''))
    ck.eq(f'{L} {S} C3', B.v(S, 'C3'), c3)
    ck.eq(f'{L} {S} 结算所属时间', B.v(S, 'A4'), f'结算所属时间：{yy}年{mm:02d}月')
