"""泓溢鞋业 test model, the list sheets: 报关单利润, 应收账款, 报关差异, 运杂费分摊, 合同清单, 单张报关单, 应付汇总, 供应商明细, 应付跟踪,
发票跟踪, 付款计划, 供应商对账单, 代垫运费汇总, 工资汇总, 费用付款明细, 首页, 记账凭证, 明细账 — each worked out from the model and
compared cell by cell (and the row after each list must be empty)."""
from tmodelhy import *
from layouthy import *
from tviewhy import cv, MONTHS

MODES = ['指定合同', '同一柜号', '同一天装柜', '按月分摊', '没分出去']


def rows_check(ck, ws, sheet, r0, items, cols, endcol='A', tag=''):
    for n, it in enumerate(items):
        r = r0 + n
        for c_, f in cols:
            ck.eq(f'{sheet}!{c_}{r} {tag}', cv(ws, f'{c_}{r}'), f(it, n + 1))
    ck.eq(f'{sheet}!{endcol}{r0 + len(items)} (清单下一行要空) {tag}', cv(ws, f'{endcol}{r0 + len(items)}'), '')


def nzd(d):
    return '' if not d else d


def check_lists(ck, wb, V, R):
    b = V.b
    _bgl(ck, wb, V, R)
    _ys(ck, wb, V, R)
    _ysm(ck, wb, V, R)
    _yym(ck, wb, V, R)
    _bgc(ck, wb, V, R)
    _yzf(ck, wb, V, R)
    _htq(ck, wb, V, R)
    _dzb(ck, wb, V, R)
    _yfh(ck, wb, V, R)
    _gym(ck, wb, V, R)
    _yfg(ck, wb, V, R)
    _fpg(ck, wb, V, R)
    _fkj(ck, wb, V, R)
    _gdz(ck, wb, V, R)
    _ddh(ck, wb, V, R)
    _gzh(ck, wb, V, R)
    _fkm(ck, wb, V, R)
    _home(ck, wb, V, R)
    _pz(ck, wb, V, R)
    _mx(ck, wb, V, R)


# ===================================================================================== 报关单
def _bgl(ck, wb, V, R):
    ws = wb['报关单利润']
    items = [g for g in V.bg if g['yl']]
    G = lambda k: (lambda g, x: g[k])
    cols = [('A', lambda g, x: x), ('B', G('load')), ('C', G('dno')), ('D', G('cno')), ('E', G('cname')), ('F', G('da')), ('G', G('au')),
            ('H', G('dif')), ('I', G('rate')), ('J', G('rev')), ('K', G('cost')), ('L', G('sd1')), ('M', G('sd2')),
            ('N', lambda g, x: g['kded'] + g['kfee']), ('O', G('fa')), ('P', G('fm')), ('Q', G('adv')), ('R', G('adj')), ('S', G('gp')),
            ('T', G('reb')), ('U', G('cp')), ('V', G('mexp')), ('W', G('np')), ('X', G('mg')), ('Y', G('recv')), ('Z', G('left')),
            ('AA', G('apl'))]
    rows_check(ck, ws, '报关单利润', 7, items, cols)
    for c_, k in (('F', 'da'), ('G', 'au'), ('H', 'dif'), ('J', 'rev'), ('K', 'cost'), ('L', 'sd1'), ('M', 'sd2'), ('O', 'fa'), ('P', 'fm'),
                  ('Q', 'adv'), ('R', 'adj'), ('S', 'gp'), ('T', 'reb'), ('U', 'cp'), ('V', 'mexp'), ('W', 'np'), ('Y', 'recv'), ('Z', 'left'),
                  ('AA', 'apl')):
        ck.eq(f'报关单利润!{c_}6 合计', cv(ws, f'{c_}6'), xr(sum(g[k] for g in items)))
    ck.eq('报关单利润!N6 合计', cv(ws, 'N6'), xr(sum(g['kded'] + g['kfee'] for g in items)))


def _ys(ck, wb, V, R):
    b = V.b
    ws = wb['应收账款']
    Y = R['ys']
    cus = [w for j, w in sorted(V.wd.items()) if w['lcf']]
    nm_ = '全部客户' if V.ys_c == 0 else ('没有这个客户' if V.ys_c < 0 else V.b.party(V.ys_c)['name'])
    ck.eq(f'应收账款!B{Y["top"] + 1} 合计名', cv(ws, f'B{Y["top"] + 1}'), f'合计（{nm_}）')
    ck.eq('应收账款!G4 提示', cv(ws, 'G4'), '✘ 往来单位里没有这个名字（空着＝全部）' if V.ys_c < 0 else '')
    W = lambda k: (lambda w, x: w[k])
    cols = [('A', lambda w, x: x), ('B', W('name')), ('C', W('y0b')), ('D', W('ship')), ('E', W('ded')), ('F', W('rec')), ('G', W('bM')),
            ('H', W('rM')), ('I', W('kM')), ('J', W('a30')), ('K', W('a60')), ('L', W('a90')), ('M', W('a90p')), ('N', W('aoth')),
            ('O', lambda w, x: nzd(w['lastr']))]
    rows_check(ck, ws, '应收账款', Y['list0'], cus, cols, tag='客户')
    for c_, k in (('C', 'y0b'), ('D', 'ship'), ('E', 'ded'), ('F', 'rec'), ('G', 'bM'), ('I', 'kM'), ('J', 'a30'), ('K', 'a60'),
                  ('L', 'a90'), ('M', 'a90p'), ('N', 'aoth')):
        ck.eq(f'应收账款!{c_}{Y["top"] + 1} 合计', cv(ws, f'{c_}{Y["top"] + 1}'), xr(sum(w[k] for w in cus)))
    al = [g for g in V.bg if g['alf']]
    st = lambda g: ('已收清' if abs(g['left']) < 0.005 else '多收了' if g['left'] < 0 else '部分收汇' if g['recv'] > 0.005 else '未收汇')
    G = lambda k: (lambda g, x: g[k])
    cols2 = [('A', lambda g, x: x), ('B', G('cno')), ('C', G('dno')), ('D', G('load')), ('E', G('post')), ('F', G('cname')), ('G', G('ar')),
             ('H', G('spec')), ('I', G('fifo')), ('J', G('recv')), ('K', G('left')), ('L', G('days')), ('M', lambda g, x: st(g)),
             ('N', lambda g, x: nzd(g['lastr']))]
    rows_check(ck, ws, '应收账款', Y['b0'] + 3, al, cols2, tag='报关单')
    for c_, k in (('G', 'ar'), ('H', 'spec'), ('I', 'fifo'), ('J', 'recv'), ('K', 'left')):
        ck.eq(f'应收账款!{c_}{Y["b0"] + 2} 报关单合计', cv(ws, f'{c_}{Y["b0"] + 2}'), xr(sum(g[k] for g in al)))
    zr = [z for z in b.zj if z['kind'] == 2 and z['ctype'] == CT['收货款'] and V.y0d <= z['date_u'] <= V.me and V.ys_c in (0, z['party_i'])]
    fpu = lambda z: sum(x['usd'] for x in b.fp if x['zrow'] == z.i)
    cols3 = [('A', lambda z, x: x), ('B', lambda z, x: z['date_u']), ('C', lambda z, x: tr(z.t.get('ref'))),
             ('D', lambda z, x: b.acc[z['acct_i'] - 1]['name']), ('E', lambda z, x: tr(z.t.get('party'))), ('F', lambda z, x: z['net']),
             ('G', lambda z, x: N(z.t.get('fee'))), ('H', lambda z, x: z['rusd']), ('I', lambda z, x: xr(z['rspec'] + fpu(z))),
             ('J', lambda z, x: xr(z['rusd'] - z['rspec'] - fpu(z))), ('K', lambda z, x: tr(z.t.get('cno'))),
             ('L', lambda z, x: tr(z.t.get('memo')))]
    rows_check(ck, ws, '应收账款', Y['c0'] + 3, zr, cols3, tag='收汇')
    fr = [p for p in b.fp if p['ok'] and p['usd'] != 0 and V.y0d <= p['date_u'] <= V.me and V.ys_c in (0, p['cus'])]
    cols4 = [('A', lambda p, x: x), ('B', lambda p, x: p['date_u']), ('C', lambda p, x: tr(p.t.get('ref'))),
             ('D', lambda p, x: tr(p.t.get('cno'))), ('E', lambda p, x: p['usd']), ('F', lambda p, x: tr(p.t.get('note')))]
    rows_check(ck, ws, '应收账款', Y['d0'] + 2, fr, cols4, tag='按合同分配')


def _matrix(ck, wb, V, R, sheet, key, listed, items, sel):
    """应付月表 / 应收月表: listed = [(j, fn(item, col) -> value)] in order; items = labels; the 合计 block adds the blocks"""
    ws = wb[sheet]
    M_ = R[key]
    t0, b0, ni = M_['t0'], M_['b0'], M_['ni']
    cols = ['D'] + [chr(ord('E') + m - 1) for m in MONTHS] + ['Q']
    nm_ = '全部' if sel == 0 else ('没有这个名字' if sel < 0 else V.b.party(sel)['name'])
    ck.eq(f'{sheet}!B{t0} 合计名', cv(ws, f'B{t0}'), f'合计（{nm_}）')
    ck.eq(f'{sheet}!G4 提示', cv(ws, 'G4'), '✘ 往来单位里没有这个名字（空着＝全部）' if sel < 0 else '')
    tot = {}
    for x, (j, fn) in enumerate(listed, 1):
        first = b0 + (x - 1) * ni
        ck.eq(f'{sheet}!A{first}', cv(ws, f'A{first}'), x)
        ck.eq(f'{sheet}!B{first}', cv(ws, f'B{first}'), V.b.party(j)['name'])
        for n, lab in enumerate(items):
            row = first + n
            ck.eq(f'{sheet}!C{row}', cv(ws, f'C{row}'), lab)
            for c_ in cols:
                v = fn(lab, c_)
                ck.eq(f'{sheet}!{c_}{row} {lab}', cv(ws, f'{c_}{row}'), v)
                tot.setdefault((lab, c_), []).append(v)
    end = b0 + len(listed) * ni
    ck.eq(f'{sheet}!C{end} (清单下一块要空)', cv(ws, f'C{end}'), '')
    return ws, tot, t0


def _mcol(V, c_):
    """the column of a month sheet: ('old',) for D, ('m', m) for E..P, ('y',) for Q"""
    if c_ == 'D':
        return ('old', 0)
    if c_ == 'Q':
        return ('y', 0)
    return ('m', ord(c_) - ord('E') + 1)


def _st_pay(ap, paid, left, inv, owe):
    if abs(ap) < 0.005 and abs(paid) < 0.005 and abs(inv) < 0.005:
        return ''
    return '多付' if left < -0.005 else '已付清' if left <= 0.005 else '部分付' if paid > 0.005 else '未付'


def _st_inv(ap, paid, left, inv, owe):
    if abs(ap) < 0.005 and abs(paid) < 0.005 and abs(inv) < 0.005:
        return ''
    return '多开票' if owe < -0.005 else '已开票' if owe <= 0.005 else '部分开票' if inv > 0.005 else '未开票'


def _yym(ck, wb, V, R):
    items = ['应付货款', '已付', '尚欠', '已开票', '未开票', '已付没收票', '最近付款日', '付款状态', '开票状态']
    keys = {'应付货款': 'ap1', '已付': 'paid1', '尚欠': 'left1', '已开票': 'inv1', '未开票': 'owe1', '已付没收票': 'pni1'}
    Y = V.Y

    def cells(js):
        def batches(c_):
            kind, m = _mcol(V, c_)
            out = []
            for c in V.pc:
                if c['sup'] not in js:
                    continue
                if kind == 'old' and c['bym'] < Y * 100 + 1 and c['l1']:
                    out.append(c)
                elif kind == 'm' and m <= V.Mo and c['bym'] == Y * 100 + m and c['l1']:
                    out.append(c)
            return out

        def val(lab, c_):
            kind, m = _mcol(V, c_)
            if kind == 'y':
                vs = [val(lab, chr(ord('E') + k - 1)) for k in MONTHS]
                if lab == '最近付款日':
                    mx = max([v for v in vs if v != ''] + [0])
                    return nzd(mx)
                if lab in ('付款状态', '开票状态'):
                    a = [val(x, 'Q') for x in ('应付货款', '已付', '尚欠', '已开票', '未开票')]
                    return (_st_pay if lab == '付款状态' else _st_inv)(*a)
                return xr(sum(v for v in vs if v != ''))
            if kind == 'm' and m > V.Mo:
                return ''
            if lab in ('付款状态', '开票状态'):
                a = [val(x, c_) for x in ('应付货款', '已付', '尚欠', '已开票', '未开票')]
                return (_st_pay if lab == '付款状态' else _st_inv)(*[N(v) for v in a])
            bs = batches(c_)
            if lab == '最近付款日':
                return nzd(max([c['lastp'] for c in bs] + [0]))
            return xr(sum(c[keys[lab]] for c in bs))
        return val
    listed = [(j, cells({j})) for j, w in sorted(V.wd.items()) if w['lsm']]
    ws, tot, t0 = _matrix(ck, wb, V, R, '应付月表', 'yym', listed, items, V.yy_s)
    allv = cells({j for j, _f in listed})
    for n, lab in enumerate(items):
        for c_ in ['D'] + [chr(ord('E') + m - 1) for m in MONTHS] + ['Q']:
            ck.eq(f'应付月表!{c_}{t0 + n} 合计 {lab}', cv(ws, f'{c_}{t0 + n}'), allv(lab, c_))
    if V.yy_s == 0:
        # independent of the list flag: this year's batches are all there, paid and invoiced or not
        yr = [c for c in V.pc if c['bcode'] // 1000 == Y and c['bym'] <= Y * 100 + V.Mo]
        for lab, k_ in (('应付货款', 'ap1'), ('已付', 'paid1'), ('已开票', 'inv1')):
            ck.eq(f'应付月表 本年合计{lab}＝今年每一批的（不管付清、收齐票没有）', cv(ws, f'Q{t0 + items.index(lab)}'),
                  xr(sum(c[k_] for c in yr)))


def _st_rec(ar, recv, left):
    if abs(ar) < 0.005 and abs(recv) < 0.005:
        return ''
    return '多收了' if left < -0.005 else '已收清' if left <= 0.005 else '部分收汇' if recv > 0.005 else '未收汇'


def _ysm(ck, wb, V, R):
    items = ['报关单（张）', '应收（美元）', '已收汇', '未收汇', '最近收汇日', '收汇状态']
    keys = {'应收（美元）': 'ar', '已收汇': 'recv', '未收汇': 'left'}
    Y = V.Y

    def cells(js):
        def decls(c_):
            kind, m = _mcol(V, c_)
            if kind == 'old':
                return [g for g in V.bg if g['cus'] in js and g['ym'] < Y * 100 + 1 and g['al']]
            return [g for g in V.bg if g['cus'] in js and g['ym'] == Y * 100 + m and g['yl']]

        def val(lab, c_):
            kind, m = _mcol(V, c_)
            if kind == 'y':
                vs = [val(lab, chr(ord('E') + k - 1)) for k in MONTHS]
                if lab == '最近收汇日':
                    return nzd(max([v for v in vs if v != ''] + [0]))
                if lab == '收汇状态':
                    return _st_rec(*[val(x, 'Q') for x in ('应收（美元）', '已收汇', '未收汇')])
                s_ = sum(v for v in vs if v != '')
                return s_ if lab == '报关单（张）' else xr(s_)
            if kind == 'm' and m > V.Mo:
                return ''
            if lab == '收汇状态':
                return _st_rec(*[N(val(x, c_)) for x in ('应收（美元）', '已收汇', '未收汇')])
            gs = decls(c_)
            if lab == '报关单（张）':
                return len(gs)
            if lab == '最近收汇日':
                return nzd(max([g['lastr'] for g in gs] + [0]))
            return xr(sum(g[keys[lab]] for g in gs))
        return val
    listed = [(j, cells({j})) for j, w in sorted(V.wd.items()) if w['lcm']]
    ws, tot, t0 = _matrix(ck, wb, V, R, '应收月表', 'ysm', listed, items, V.yr_c)
    allv = cells({j for j, _f in listed})
    for n, lab in enumerate(items):
        for c_ in ['D'] + [chr(ord('E') + m - 1) for m in MONTHS] + ['Q']:
            ck.eq(f'应收月表!{c_}{t0 + n} 合计 {lab}', cv(ws, f'{c_}{t0 + n}'), allv(lab, c_))


def _bgc(ck, wb, V, R):
    b = V.b
    ws = wb['报关差异']
    items = [x for x in b.ck if x['diff'] and x['pst'] and V.y0d <= x['post_u'] <= V.me]
    t = lambda k: (lambda x, n: tr(x.t.get(k)))
    cols = [('A', lambda x, n: n), ('B', lambda x, n: x['e_load']), ('C', lambda x, n: tr(x['cno'])), ('D', lambda x, n: x['e_dno']),
            ('E', lambda x, n: tr(x['sup'])), ('F', t('ord')), ('G', t('item')), ('H', lambda x, n: N(x.t.get('qty'))),
            ('I', lambda x, n: x['aqty_u']), ('J', lambda x, n: N(x.t.get('qty')) - x['aqty_u']), ('K', lambda x, n: N(x.t.get('price'))),
            ('L', lambda x, n: x['ap']), ('M', lambda x, n: N(x['amt'])), ('N', lambda x, n: x['aamt_u']),
            ('O', lambda x, n: N(x['amt']) - x['aamt_u']), ('P', t('note'))]
    rows_check(ck, ws, '报关差异', 7, items, cols)


def _yzf(ck, wb, V, R):
    b = V.b
    ws = wb['运杂费分摊']
    advrec = V.yd_key('advrec')
    tot = {c_: 0.0 for c_ in 'BCDEFGHI'}
    for m in MONTHS:
        r = 5 + m
        ym = V.c_y0 + m - 1
        ck.eq(f'运杂费分摊!A{r}', cv(ws, f'A{r}'), f'{V.Y}年{m}月')
        if ym > V.c_ym:
            for c_ in 'BCDEFGHI':
                ck.eq(f'运杂费分摊!{c_}{r}', cv(ws, f'{c_}{r}'), '')
            continue
        k = f'm{m}'
        vals = {'B': xr(sum(z['v2'] for z in b.zj if z['ctype'] == CT['运杂费'] and z['kind'] == 2 and z['ym'] == ym)),
                'C': xr(sum(x[k] for x in V.yd1 if x['frt'] == 1) - advrec[k]), 'D': xr(-advrec[k])}
        vals['E'] = xr(vals['C'] - vals['D'])
        vals['F'] = xr(sum(g['fa'] for g in V.bg if g['ym'] == ym))
        vals['G'] = xr(sum(g['fm'] for g in V.bg if g['ym'] == ym))
        vals['H'] = xr(sum(z['frt'] for z in b.zj if z['fmode'] == 5 and z['fym'] == ym))
        vals['I'] = xr(sum(g['au'] for g in V.bg if g['ym'] == ym))
        for c_, v in vals.items():
            ck.eq(f'运杂费分摊!{c_}{r}', cv(ws, f'{c_}{r}'), v)
            tot[c_] += v
    for c_, v in tot.items():
        ck.eq(f'运杂费分摊!{c_}18 合计', cv(ws, f'{c_}18'), xr(v))
    c0 = R['yzf']['c0']
    items = [z for z in b.zj if z['kind'] == 2 and z['ctype'] == CT['运杂费'] and V.c_y0 <= z['fym'] <= V.c_ym]
    cols = [('A', lambda z, n: n), ('B', lambda z, n: z['date_u']), ('C', lambda z, n: tr(z.t.get('party'))), ('D', lambda z, n: tr(z['cat'])),
            ('E', lambda z, n: -z['gross'] * z['rate_u']), ('F', lambda z, n: DATE(z['aym'] // 100, z['aym'] % 100, 1)),
            ('G', lambda z, n: xr(z['alloc'] * z['rate_u'])), ('H', lambda z, n: z['frt']),
            ('I', lambda z, n: '' if z['fmode'] == 0 else MODES[z['fmode'] - 1]), ('J', lambda z, n: tr(z.t.get('cno'))),
            ('K', lambda z, n: tr(z.t.get('box'))), ('L', lambda z, n: nzd(z['load_u'])), ('M', lambda z, n: tr(z.t.get('memo')))]
    rows_check(ck, ws, '运杂费分摊', c0 + 3, items, cols)


def _htq(ck, wb, V, R):
    b = V.b
    ws = wb['合同清单']
    items = [g for g in V.bg if g['yl']]
    cols = [('A', lambda g, n: n), ('B', lambda g, n: g['cno']), ('C', lambda g, n: b.ck[g['p'] - 1]['cdate']), ('D', lambda g, n: g['load']),
            ('E', lambda g, n: g['dno']), ('F', lambda g, n: g['cname']), ('G', lambda g, n: g['dq']), ('H', lambda g, n: g['da']),
            ('I', lambda g, n: g['au']), ('J', lambda g, n: b.ck[g['p'] - 1]['ngrp'])]
    rows_check(ck, ws, '合同清单', 7, items, cols, tag='出口合同')
    n0 = R['htq']['n0']
    nx = [n for n in V.nx if n['yl']]
    cols2 = [('A', lambda n, x: x), ('B', lambda n, x: n['sno']), ('C', lambda n, x: n['sdate']), ('D', lambda n, x: n['sname']),
             ('E', lambda n, x: n['cno']), ('F', lambda n, x: n['qty']), ('G', lambda n, x: n['cost']), ('H', lambda n, x: n['label']),
             ('I', lambda n, x: n['post'])]
    rows_check(ck, ws, '合同清单', n0 + 3, nx, cols2, tag='内销合同')
    ck.eq(f'合同清单!G{n0 + 2} 合计', cv(ws, f'G{n0 + 2}'), xr(sum(n['cost'] for n in nx)))


def _dzb(ck, wb, V, R):
    b = V.b
    ws = wb['单张报关单']
    D = R['dzb']
    sel = V.sel('单张报关单', 'B3')
    if tr(sel) == '':
        cand = [g for g in V.bg if g['ok'] and g['post'] <= V.me]
        g = max(cand, key=lambda g: g['sk']) if cand else None
    else:
        g = next((x for x in V.bg if x['cno'] == tr(sel)), None)
    if g is None:
        ck.eq('单张报关单!A4', cv(ws, 'A4'), '（没有这张报关单）')
        return
    p = g['p']
    h = b.ck[p - 1]
    ck.eq('单张报关单!A4', cv(ws, 'A4'), f'出口合同号 {g["cno"]}　报关单号 {g["dno"]}　客户 {g["cname"]}')
    vals = {'B6': g['load'], 'B7': g['post'], 'B8': h['cdate'], 'B9': g['rate'], 'B10': tr(h.t.get('box')),
            'E6': g['dq'], 'E7': g['aq'], 'E8': g['da'], 'E9': g['au'], 'E10': g['dif'],
            'H6': g['rev'], 'H7': g['cost'], 'H8': g['kded'] + g['kfee'], 'H9': g['sd1'], 'H10': g['sd2'], 'H11': g['fa'], 'H12': g['fm'],
            'H13': g['adv'], 'H14': g['adj'], 'K6': g['gp'], 'K7': g['reb'], 'K8': g['rbk'], 'K9': g['cp'], 'K10': g['mexp'], 'K11': g['np'],
            'K12': g['mg'], 'K13': g['apl'],
            'N6': g['ar'], 'N7': g['spec'], 'N8': g['fifo'], 'N9': g['recv'], 'N10': g['left'], 'N11': g['days']}
    for ref, v in vals.items():
        ck.eq(f'单张报关单!{ref}', cv(ws, ref), v)
    lines = [x for x in b.ck if x['did'] == p and x['ok']]
    t = lambda k: (lambda x, n: tr(x.t.get(k)))
    cols = [('A', lambda x, n: n), ('B', t('ord')), ('C', t('item')), ('D', t('prod')), ('E', t('spec')), ('F', lambda x, n: N(x.t.get('qty'))),
            ('G', lambda x, n: N(x.t.get('price'))), ('H', lambda x, n: N(x['amt'])), ('I', lambda x, n: x['aqty_u']), ('J', lambda x, n: x['ap']),
            ('K', lambda x, n: x['aamt_u']), ('L', lambda x, n: tr(x['sup'])), ('M', lambda x, n: x['iqty_u']),
            ('N', lambda x, n: N(x.t.get('bprice'))), ('O', lambda x, n: x['bamt_u']), ('P', lambda x, n: x['reb_u']), ('Q', t('note'))]
    rows_check(ck, ws, '单张报关单', D['lines'], lines, cols, tag='货物')
    grp = sorted([x for x in b.ck if x['did'] == p and x['gnz']], key=lambda x: x['gr'])
    nxg = {n['gid']: n for n in V.nx}
    cols = [('A', lambda x, n: n), ('B', lambda x, n: tr(x['sno'])), ('C', lambda x, n: x['sdate_u']), ('D', lambda x, n: tr(x['sup'])),
            ('E', lambda x, n: nxg[x['gid']]['qty']), ('F', lambda x, n: x['gcost']), ('G', lambda x, n: nxg[x['gid']]['label']),
            ('H', lambda x, n: nzd(batch_due(nxg[x['gid']]['bkey'] % 10000000) if nxg[x['gid']]['bkey'] else 0)),
            ('I', lambda x, n: nxg[x['gid']]['left'])]
    rows_check(ck, ws, '单张报关单', D['groups'], grp, cols, tag='内销合同')
    # 运杂费 shared to this declaration
    def ds(z):
        if z['kind'] != 2 or z['ctype'] != CT['运杂费']:
            return 0.0
        v = sum(x['cny'] for x in b.fp if x['zrow'] == z.i and x['did'] == p)
        if z['fmode'] == 1 and z['did'] == p:
            v += z['frt']
        if z['fmode'] == 2 and z['boxid'] == g['boxid'] and g['boxid'] > 0:
            v += g['dw'] * z['frate']
        if z['fmode'] == 3 and z['load_u'] == g['load']:
            v += g['dw'] * z['frate']
        if z['fmode'] == 4 and z['fym'] == g['ym']:
            v += g['dw'] * z['frate']
        return xr(v)
    fr = [z for z in b.zj if ds(z) != 0]

    def mode_txt(z):
        if sum(x['cny'] for x in b.fp if x['zrow'] == z.i) != 0:
            return '按合同分配' + ('＋' + MODES[z['fmode'] - 1] if z['fmode'] > 0 else '')
        return '' if z['fmode'] == 0 else MODES[z['fmode'] - 1]
    cols = [('A', lambda z, n: n), ('B', lambda z, n: z['date_u']), ('C', lambda z, n: tr(z.t.get('party'))), ('D', lambda z, n: tr(z['cat'])),
            ('E', lambda z, n: -z['gross'] * z['rate_u']), ('F', lambda z, n: mode_txt(z)),
            ('G', lambda z, n: DATE(z['aym'] // 100, z['aym'] % 100, 1)), ('H', lambda z, n: ds(z)), ('I', lambda z, n: tr(z.t.get('memo')))]
    rows_check(ck, ws, '单张报关单', D['frt'], fr, cols, tag='运杂费')
    kd = [q for q in b.kk if q['ok'] and q['did'] == p]
    cols = [('A', lambda q, n: n), ('B', lambda q, n: q['date_u']), ('C', lambda q, n: tr(q.t.get('type'))), ('D', lambda q, n: q['cusd_u']),
            ('E', lambda q, n: q['v1']), ('F', lambda q, n: tr(q.t.get('sup'))), ('G', lambda q, n: q['scny_u']),
            ('H', lambda q, n: '' if q['scny_u'] == 0 else KK_MODES[q['mode_i'] - 1]), ('I', lambda q, n: tr(q.t.get('note'))),
            ('J', lambda q, n: '' if q['rr'] == 0 else q['rr'])]
    rows_check(ck, ws, '单张报关单', D['kk'], kd, cols, tag='扣款')

    def dr(z):
        if z['rusd'] == 0:
            return 0.0
        return xr((z['rspec'] if z['did'] == p else 0.0) + sum(x['usd'] for x in b.fp if x['zrow'] == z.i and x['did'] == p))
    rc = [z for z in b.zj if dr(z) != 0]
    cols = [('A', lambda z, n: n), ('B', lambda z, n: z['date_u']), ('C', lambda z, n: tr(z.t.get('ref'))),
            ('D', lambda z, n: b.acc[z['acct_i'] - 1]['name']), ('E', lambda z, n: z['rusd']), ('F', lambda z, n: dr(z)),
            ('G', lambda z, n: tr(z.t.get('memo')))]
    rows_check(ck, ws, '单张报关单', D['rc'], rc, cols, tag='收汇')

    def ddz(d_):
        if not d_['ok']:
            return 0.0
        if d_['mode'] == 3:
            if d_['date_u'] != g['load']:
                return 0.0
            return xr(d_['rate'] * sum(x['bamt_u'] for x in b.ck if x['did'] == p and x['sup_i'] == d_['sup_i'] and x['pst']))
        return xr(d_['amt_u']) if d_['did'] == p and d_['mode'] > 0 else 0.0
    dd = [d_ for d_ in b.dd if ddz(d_) != 0]
    cols = [('A', lambda d_, n: n), ('B', lambda d_, n: d_['date_u']), ('C', lambda d_, n: tr(d_.t.get('sup'))),
            ('D', lambda d_, n: N(d_.t.get('cbm'))), ('E', lambda d_, n: N(d_['price'])), ('F', lambda d_, n: d_['amt_u']),
            ('G', lambda d_, n: ddz(d_)), ('H', lambda d_, n: tr(d_.t.get('note')))]
    rows_check(ck, ws, '单张报关单', D['dd'], dd, cols, tag='代垫运费')


# ===================================================================================== 供应商
def _yfh(ck, wb, V, R):
    ws = wb['应付汇总']
    Y = R['yfh']
    sup = [w for j, w in sorted(V.wd.items()) if w['ls']]
    W = lambda k: (lambda w, x: w[k])
    cols = [('A', lambda w, x: x), ('B', W('name')), ('C', W('y0')), ('D', W('buy')), ('E', W('sded')), ('F', W('pay')), ('G', W('oth')),
            ('H', W('be')), ('I', W('itot1')), ('J', W('noinv')), ('K', W('pni')), ('L', lambda w, x: nzd(w['lastp']))]
    rows_check(ck, ws, '应付汇总', Y['list0'], sup, cols)
    for c_, k in (('C', 'y0'), ('D', 'buy'), ('E', 'sded'), ('F', 'pay'), ('G', 'oth'), ('H', 'be'), ('I', 'itot1'), ('J', 'noinv'), ('K', 'pni')):
        ck.eq(f'应付汇总!{c_}{Y["top"] + 1} 合计', cv(ws, f'{c_}{Y["top"] + 1}'), xr(sum(w[k] for w in sup)))
    for key in ('b', 'p'):
        r0 = Y[key]
        for n, w in enumerate(sup):
            r = r0 + n
            ck.eq(f'应付汇总!B{r} {key}', cv(ws, f'B{r}'), w['name'])
            for m in MONTHS:
                c_ = chr(ord('B') + m)
                ck.eq(f'应付汇总!{c_}{r} {w["name"]} {key}{m}', cv(ws, f'{c_}{r}'), '' if m > V.Mo else w[f'{key}{m}'])
        ck.eq(f'应付汇总!B{r0 + len(sup)} (空)', cv(ws, f'B{r0 + len(sup)}'), '')


def _gym(ck, wb, V, R):
    b = V.b
    ws = wb['供应商明细']
    S = b.sys
    j, d0, d1 = V.gm()
    w = V.wd.get(j)
    if not j:
        return
    oap = (w['oap'] + sum(x['bamt_u'] for x in b.ck if x['sup_i'] == j and x['pst'] and x['post_u'] < d0)
           - sum(x['v3'] for x in b.kk if x['sup_i'] == j and x['mode_i'] == 1 and x['ok'] and x['date_u'] < d0)
           - sum(x['pay'] for x in b.zj if x['party_i'] == j and x['date_u'] < d0)
           - sum(x['v'] for x in b.sg if x['s1'] == S['ap'] and x['aux'] == j and x['ok'] and x['date_u'] < d0))
    oni = (w['oni'] + sum(x['bamt_u'] for x in b.ck if x['sup_i'] == j and x['pst'] and x['post_u'] < d0)
           - sum(x['v3'] for x in b.kk if x['sup_i'] == j and x['mode_i'] == 1 and x['ok'] and x['date_u'] < d0)
           - sum(x['v'] for x in b.sg if x['s1'] == S['ap'] and x['aux'] == j and x['ok'] and x['date_u'] < d0)
           - sum(x['amt_u'] for x in b.fj if x['sup_i'] == j and x['ok'] and x['date_e'] < d0))
    ck.eq('供应商明细!P6 上期结欠', cv(ws, 'P6'), xr(oap))
    ck.eq('供应商明细!R6 上期未开票', cv(ws, 'R6'), xr(oni))
    keys = []
    for x in b.ck:
        if x['pst'] and x['sup_i'] == j and d0 <= x['post_u'] <= d1:
            keys.append(((x['post_u'] - 40000) * 100000 + x.i, 0, x))
    for x in b.zj:
        if x['pay'] != 0 and x['party_i'] == j and d0 <= x['date_u'] <= d1:
            keys.append(((x['date_u'] - 40000) * 100000 + 20000 + x.i, 2, x))
    for x in b.kk:
        if x['ok'] and x['mode_i'] == 1 and x['sup_i'] == j and x['scny_u'] != 0 and d0 <= x['date_u'] <= d1:
            keys.append(((x['date_u'] - 40000) * 100000 + 30000 + x.i, 3, x))
    for x in b.fj:
        if x['ok'] and x['sup_i'] == j and d0 <= x['date_e'] <= d1:
            keys.append(((x['date_e'] - 40000) * 100000 + 40000 + x.i, 4, x))
    for x in b.sg:
        if x['ok'] and x['s1'] == S['ap'] and x['aux'] == j and x['v'] != 0 and d0 <= x['date_u'] <= d1:
            keys.append(((x['date_u'] - 40000) * 100000 + 50000 + x.i, 5, x))
    keys.sort(key=lambda k: k[0])
    bal, ni = xr(oap), xr(oni)
    tot = {'M': 0.0, 'N': 0.0, 'O': 0.0, 'Q': 0.0}
    for n, (kv, src, x) in enumerate(keys):
        r = 7 + n
        date = kv // 100000 + 40000
        M_ = x['bamt_u'] if src == 0 else ''
        N_ = x['pay'] if src == 2 else ''
        O_ = x['v3'] if src == 3 else (x['v'] if src == 5 else '')
        Q_ = x['amt_u'] if src == 4 else ''
        bal = xr(bal + N(M_) - N(N_) - N(O_))
        ni = xr(ni + N(M_) - N(O_) - N(Q_))
        for k_, v in (('M', M_), ('N', N_), ('O', O_), ('Q', Q_)):
            tot[k_] += N(v)
        if src == 0:
            h = b.ck[x['did'] - 1]
            Bt = x['e_dno']
            C_, D_, E_, F_ = h['cdate'], tr(h['cno']), x['sdate_u'], tr(x['sno'])
            G_, H_, I_, J_ = tr(x.t.get('ord')), tr(x.t.get('item')), tr(x.t.get('prod')), tr(x.t.get('spec'))
            K_, L_ = x['iqty_u'], N(x.t.get('bprice'))
            S_ = tr(x.t.get('note'))
        else:
            C_ = E_ = G_ = H_ = I_ = J_ = K_ = L_ = ''
            if src == 2:
                Bt = f'付款 {b.acc[max(1, x["acct_i"]) - 1]["name"]} {tr(x.t.get("batch"))}'
                D_, F_, S_ = '', '', tr(x.t.get('memo'))
            elif src == 3:
                Bt, D_, F_, S_ = tr(x.t.get('type')), tr(x.t.get('cno')), '', tr(x.t.get('note'))
            elif src == 5:
                Bt, D_, F_, S_ = f'手工凭证 {x["vno"]}', '', '', tr(x.t.get('memo'))
            else:
                Bt = '发票（没写收票日期）' if x['date_u'] == 0 else '收到发票'
                D_, F_ = '', tr(x.t.get('sno'))
                S_ = f'{tr(x.t.get("ino"))} {tr(x.t.get("note"))}'
        exp = {'A': date, 'B': Bt, 'C': C_, 'D': D_, 'E': E_, 'F': F_, 'G': G_, 'H': H_, 'I': I_, 'J': J_, 'K': K_, 'L': L_, 'M': M_, 'N': N_,
               'O': O_, 'P': bal, 'Q': Q_, 'R': ni, 'S': S_}
        for c_, v in exp.items():
            ck.eq(f'供应商明细!{c_}{r}', cv(ws, f'{c_}{r}'), v)
    ck.eq(f'供应商明细!A{7 + len(keys)} (下一行空)', cv(ws, f'A{7 + len(keys)}'), '')
    for c_, v in tot.items():
        ck.eq(f'供应商明细!{c_}4 本期合计', cv(ws, f'{c_}4'), xr(v))
    ck.eq('供应商明细!P4', cv(ws, 'P4'), xr(xr(oap) + xr(tot['M']) - xr(tot['N']) - xr(tot['O'])))
    ck.eq('供应商明细!R4', cv(ws, 'R4'), xr(xr(oni) + xr(tot['M']) - xr(tot['O']) - xr(tot['Q'])))


def _yfg(ck, wb, V, R):
    ws = wb['应付跟踪']
    items = [c for c in V.pc if c['l1f']]
    C = lambda k: (lambda c, x: c[k])
    cols = [('A', lambda c, x: x), ('B', C('sname')), ('C', C('label')), ('D', C('from')), ('E', C('to')), ('F', C('due')), ('G', C('qty')),
            ('H', C('ap1')), ('I', C('inv1')), ('J', C('paid1')), ('K', C('left1')), ('L', C('owe1')), ('M', C('st')),
            ('N', lambda c, x: '' if c['od'] == 0 else c['od']), ('O', C('ist')),
            ('P', lambda c, x: xr(max(0.0, min(c['left1'], c['inv1'] - c['paid1'])))), ('Q', lambda c, x: nzd(c['lastp']))]
    rows_check(ck, ws, '应付跟踪', R['yfg']['list0'], items, cols)
    for c_, k in (('H', 'ap1'), ('I', 'inv1'), ('J', 'paid1'), ('K', 'left1'), ('L', 'owe1'), ('G', 'qty')):
        ck.eq(f'应付跟踪!{c_}6 合计', cv(ws, f'{c_}6'), xr(sum(c[k] for c in items)))
    ck.eq('应付跟踪!P6 合计', cv(ws, 'P6'), xr(sum(max(0.0, min(c['left1'], c['inv1'] - c['paid1'])) for c in items)))
    ck.eq('应付跟踪!Q6 最近付款日', cv(ws, 'Q6'), nzd(max([c['lastp'] for c in items] + [0])))
    nm_ = '全部供应商' if V.yg_s == 0 else ('没有这家' if V.yg_s < 0 else V.b.party(V.yg_s)['name'])
    ck.eq('应付跟踪!B6 合计名', cv(ws, 'B6'), f'合计（{nm_}）')
    ck.eq('应付跟踪!G4 提示', cv(ws, 'G4'), '✘ 往来单位里没有这个名字（空着＝全部）' if V.yg_s < 0 else '')


def _fpg(ck, wb, V, R):
    b = V.b
    ws = wb['发票跟踪']
    F = R['fpg']
    items = [w for j, w in sorted(V.wd.items()) if w['lf']]
    cols = [('A', lambda w, x: x), ('B', lambda w, x: w['name']), ('C', lambda w, x: w['noinv'] + w['itot1']), ('D', lambda w, x: w['itot1']),
            ('E', lambda w, x: w['noinv']), ('F', lambda w, x: w['ptot1']), ('G', lambda w, x: w['pni']),
            ('H', lambda w, x: sum(1 for c in V.pc if c['sup'] == w['i'] and c['owe1'] > 0.005 and c['l1']))]
    rows_check(ck, ws, '发票跟踪', F['list0'], items, cols, tag='供应商')
    fy = [x for x in b.fj if x['ok'] and (x['date_u'] == 0 or V.y0d <= x['date_u'] <= V.me)]
    t = lambda k: (lambda x, n: tr(x.t.get(k)))
    cols = [('A', lambda x, n: n), ('B', lambda x, n: nzd(x['date_u'])), ('C', t('sup')), ('D', t('batch')), ('E', t('sno')), ('F', t('ino')),
            ('G', lambda x, n: x['amt_u']), ('H', lambda x, n: x['to']), ('I', t('note'))]
    rows_check(ck, ws, '发票跟踪', F['c0'] + 3, fy, cols, tag='发票')


def _fkj(ck, wb, V, R):
    b = V.b
    ws = wb['付款计划']
    F = R['fkj']
    items = sorted([c for c in V.pc if c['l2']], key=lambda c: c['bkey'])

    def st(c):
        if c['left2'] <= 0.005:
            return '已付清'
        if c['owe2'] > 0.005:
            return '欠部分票' if c['can'] > 0.005 else '欠票不能付'
        return '可以付'
    md = lambda n: f'{date_of(n).month}月{date_of(n).day}日'
    cols = [('A', lambda c, x: x), ('B', lambda c, x: c['sname']), ('C', lambda c, x: c['label']),
            ('D', lambda c, x: f'{md(c["from"])}～{md(c["to"])}'), ('E', lambda c, x: c['due']), ('F', lambda c, x: c['ap2']),
            ('G', lambda c, x: c['inv2']), ('H', lambda c, x: c['paid2']), ('I', lambda c, x: c['left2']), ('J', lambda c, x: c['can']),
            ('K', lambda c, x: c['owe2']), ('L', lambda c, x: '' if c['payd'] == 0 else c['payd']), ('M', lambda c, x: st(c))]
    rows_check(ck, ws, '付款计划', F['top'], items, cols, tag='批次')
    for c_, k in (('F', 'ap2'), ('G', 'inv2'), ('H', 'paid2'), ('I', 'left2'), ('J', 'can'), ('K', 'owe2'), ('L', 'payd')):
        ck.eq(f'付款计划!{c_}6 合计', cv(ws, f'{c_}6'), xr(sum(c[k] for c in items)))
    keys = {c['bkey'] for c in items}
    lines = sorted([x for x in b.ck if x['bkey'] in keys], key=lambda x: x['bkey'] * 10000 + x.i)
    t = lambda k: (lambda x, n: tr(x.t.get(k)))
    cols = [('A', lambda x, n: tr(x['sup'])), ('B', lambda x, n: x['e_load']), ('C', lambda x, n: x['due_u']), ('D', t('ord')), ('E', t('item')),
            ('F', t('prod')), ('G', t('spec')), ('H', lambda x, n: x['iqty_u']), ('I', lambda x, n: N(x.t.get('bprice'))),
            ('J', lambda x, n: x['bamt_u']), ('K', lambda x, n: tr(b.ck[x['did'] - 1]['cno'])), ('L', lambda x, n: tr(x['batch'])),
            ('M', t('note'))]
    rows_check(ck, ws, '付款计划', F['l0'] + 2, lines, cols, tag='货')


def _gdz(ck, wb, V, R):
    b = V.b
    ws = wb['供应商对账单']
    j, bc, d0, d1 = V.gd()
    if not j:
        return
    p = b.party(j)
    name = p['name']
    if bc > 0:
        head = f'{name}{date_of(d0).year}年{date_of(d0).month}月{date_of(d0).day}-{date_of(d1).day}日对账单'
    else:
        f_ = lambda n: f'{date_of(n).year}年{date_of(n).month}月{date_of(n).day}日'
        head = f'{name}{f_(d0)}至{f_(d1)}对账单'
    ck.eq('供应商对账单!A5', cv(ws, 'A5'), head)
    ck.eq('供应商对账单!A6', cv(ws, 'A6'), '供应商：' + (p['full'] or name))
    goods = [x for x in b.ck if x['pst'] and x['sup_i'] == j and ((x['bcode'] == bc) if bc > 0 else (d0 <= x['post_u'] <= d1))]
    dds = [x for x in b.dd if x['ok'] and x['sup_i'] == j and d0 <= x['date_u'] <= d1]
    kks = [x for x in b.kk if x['ok'] and x['sup_i'] == j and x['scny_u'] != 0 and
           ((x['bkey'] == j * 10000000 + bc or (x['bkey'] == 0 and d0 <= x['date_u'] <= d1)) if bc > 0 else (d0 <= x['date_u'] <= d1))]
    ded = [('d', x) for x in dds] + [('k', x) for x in kks]
    rows = []
    prev = None
    for n, x in enumerate(goods, 1):
        first = prev is None or prev['did'] != x['did']
        rows.append(['line', n, x['e_load'] if first else '', tr(x.t.get('ord')), tr(x.t.get('item')), tr(x.t.get('prod')),
                     tr(x.t.get('spec')), x['iqty_u'], N(x.t.get('bprice')), x['bamt_u'], tr(x.t.get('note'))])
        prev = x
    gq, ga = xr(sum(x['iqty_u'] for x in goods)), xr(sum(x['bamt_u'] for x in goods))
    rows.append(['tot', '合计', '', '', '', '', '', gq, '', ga, ''])
    if ded:
        rows.append(['blank'] + [''] * 10)
        rows.append(['title', '', '', '应扣材料款项明细', '', '', '', '', '', '', ''])
        rows.append(['head', '序号', '', '材料名称', '', '数量', '', '单位', '单价', '金额', '备注'])
        damt = 0.0
        dded = 0.0
        for n, (k, x) in enumerate(ded, 1):
            if k == 'd':
                nm_ = f'{date_of(x["date_u"]).year}/{date_of(x["date_u"]).month}/{date_of(x["date_u"]).day}柜运费'
                nt = '退私账' + ('' if not tr(x.t.get('note')) else ' ' + tr(x.t.get('note')))
                rows.append(['ded', n, '', nm_, '', N(x.t.get('cbm')), '', '方', N(x['price']), x['amt_u'], nt])
                damt += x['amt_u']
            else:
                dd_ = date_of(x['date_u'])
                nm_ = f'{dd_.year}/{dd_.month}/{dd_.day}{tr(x.t.get("type"))}' + ('' if not tr(x.t.get('cno')) else ' ' + tr(x.t.get('cno')))
                nt = KK_MODES[x['mode_i'] - 1] + ('' if not tr(x.t.get('note')) else ' ' + tr(x.t.get('note')))
                rows.append(['ded', n, '', nm_, '', '', '', '', '', x['scny_u'], nt])
                damt += x['scny_u']
                if x['mode_i'] == 1:
                    dded += x['scny_u']
        rows.append(['dtot', '合计', '', '', '', '', '', '', '', xr(damt), ''])
        rows.append(['net', '', '', '应付货款（扣抵货款后）', '', '', '', '', '', xr(ga - xr(dded)), ''])
        rows.append(['blank'] + [''] * 10)
    else:
        rows.append(['blank'] + [''] * 10)
    rows.append(['sign', '', '', '供应商确认（签章）：', '', '', '', '', '', '', b.d['settings'].get('name') or CO])
    for n, rw in enumerate(rows):
        r = 8 + n
        for c_, v in zip('ABCDEFGHIJ', rw[1:]):
            ck.eq(f'供应商对账单!{c_}{r} {rw[0]}', cv(ws, f'{c_}{r}'), v)
    ck.eq(f'供应商对账单!C{8 + len(rows)} (签章下一行空)', cv(ws, f'C{8 + len(rows)}'), '')


def _ddh(ck, wb, V, R):
    b = V.b
    ws = wb['代垫运费汇总']
    D = R['ddh']
    items = [w for j, w in sorted(V.wd.items()) if w['la']]
    cols = [('A', lambda w, x: x), ('B', lambda w, x: w['name']), ('C', lambda w, x: b.party(w['i'])['frt']), ('D', lambda w, x: w['av0']),
            ('E', lambda w, x: w['avy']), ('F', lambda w, x: w['rvy']), ('G', lambda w, x: w['avb'])]
    rows_check(ck, ws, '代垫运费汇总', D['list0'], items, cols)
    for c_, k in (('D', 'av0'), ('E', 'avy'), ('F', 'rvy'), ('G', 'avb')):
        ck.eq(f'代垫运费汇总!{c_}6 合计', cv(ws, f'{c_}6'), xr(sum(w[k] for w in items)))
    for key in ('av', 'rv'):
        r0 = D[key]
        for n, w in enumerate(items):
            for m in MONTHS:
                c_ = chr(ord('B') + m)
                ck.eq(f'代垫运费汇总!{c_}{r0 + n} {w["name"]} {key}{m}', cv(ws, f'{c_}{r0 + n}'), '' if m > V.Mo else w[f'{key}{m}'])


def _gzh(ck, wb, V, R):
    b = V.b
    ws = wb['工资汇总']
    G = R['gzh']
    emps = [e for e in b.yg if any(x['emp_i'] == e['i'] and x['ok'] and V.c_y0 <= x['ym'] <= V.c_ym for x in b.gz)]
    yy = lambda x: V.c_y0 <= x['ym'] <= V.c_ym
    tot = {}
    for n, e in enumerate(emps):
        r = G['top'] + n
        ck.eq(f'工资汇总!B{r}', cv(ws, f'B{r}'), e['name'])
        ck.eq(f'工资汇总!C{r}', cv(ws, f'C{r}'), e['pos'])
        for m in MONTHS:
            c_ = chr(ord('C') + m)
            v = '' if m > V.Mo else sum(x['n_u'] for x in b.gz if x['emp_i'] == e['i'] and x['ok'] and x['ym'] == V.c_y0 + m - 1)
            ck.eq(f'工资汇总!{c_}{r} {e["name"]} {m}月', cv(ws, f'{c_}{r}'), v)
            tot[c_] = tot.get(c_, 0.0) + N(v)
        pv = sum(x['g_u'] for x in b.gz if x['emp_i'] == e['i'] and x['ok'] and yy(x))
        qv = sum(x['n_u'] for x in b.gz if x['emp_i'] == e['i'] and x['ok'] and yy(x))
        ck.eq(f'工资汇总!P{r}', cv(ws, f'P{r}'), pv)
        ck.eq(f'工资汇总!Q{r}', cv(ws, f'Q{r}'), qv)
        lv = e['leave']
        ck.eq(f'工资汇总!R{r}', cv(ws, f'R{r}'), f'离职 {date_of(lv).isoformat()}' if lv and lv <= V.me else '')
        tot['P'] = tot.get('P', 0.0) + pv
        tot['Q'] = tot.get('Q', 0.0) + qv
    ck.eq(f'工资汇总!A{G["top"] + len(emps)} (空)', cv(ws, f'A{G["top"] + len(emps)}'), '')
    for c_, v in tot.items():
        ck.eq(f'工资汇总!{c_}6 合计', cv(ws, f'{c_}6'), xr(v))
    m0 = G['m0']
    wrow = V.yd_key('wage')
    lines = [('应发工资', lambda x: x['g_u']), ('社保', lambda x: N(x.t.get('social'))), ('个税', lambda x: N(x.t.get('iit'))),
             ('其他扣款', lambda x: N(x.t.get('oded'))), ('实发工资（计提）', lambda x: x['n_u']), ('发工资（资金台帐）', None), ('月底还没发的', 'bal')]
    for k, (lab, f) in enumerate(lines):
        r = m0 + 2 + k
        ck.eq(f'工资汇总!B{r}', cv(ws, f'B{r}'), lab)
        for m in MONTHS:
            c_ = chr(ord('C') + m)
            ym = V.c_y0 + m - 1
            if m > V.Mo:
                v = ''
            elif f is None:
                v = xr(sum(z['v2'] for z in b.zj if z['ctype'] == CT['发工资'] and z['kind'] == 2 and z['ok'] and z['ym'] == ym))
            elif f == 'bal':
                v = xr(-wrow[f'e{m}'])
            else:
                v = xr(sum(f(x) for x in b.gz if x['ok'] and x['ym'] == ym))
            ck.eq(f'工资汇总!{c_}{r} {lab} {m}月', cv(ws, f'{c_}{r}'), v)
        if f is None:
            v = xr(sum(z['v2'] for z in b.zj if z['ctype'] == CT['发工资'] and z['kind'] == 2 and z['ok'] and V.c_y0 <= z['ym'] <= V.c_ym))
        elif f == 'bal':
            v = xr(-wrow['be'])
        else:
            v = xr(sum(f(x) for x in b.gz if x['ok'] and yy(x)))
        ck.eq(f'工资汇总!P{r} {lab} 本年', cv(ws, f'P{r}'), v)


def _fkm(ck, wb, V, R):
    b = V.b
    ws = wb['费用付款明细']
    F = R['fkm']
    sel = lambda z: z['ok'] and z['net'] < 0 and z['ym'] == V.c_ym and z['kind'] != 1 and z['ctype'] != CT['付货款']
    cats = []
    for k in range(0, len(b.cat) + 1):
        zs = [z for z in b.zj if z['cat_i'] == k and sel(z)]
        amt = xr(-sum(z['v1'] for z in zs))
        if abs(amt) >= 0.005:
            cats.append(('（没选类别）' if k == 0 else b.cat[k - 1]['name'], len(zs), amt))
    cols = [('A', lambda c, x: x), ('B', lambda c, x: c[0]), ('C', lambda c, x: c[1]), ('D', lambda c, x: c[2])]
    rows_check(ck, ws, '费用付款明细', F['top'], cats, cols, tag='类别')
    ck.eq('费用付款明细!D3 合计', cv(ws, 'D3'), xr(sum(c[2] for c in cats)))
    zs = sorted([z for z in b.zj if sel(z)], key=lambda z: (z['cat_i'] + 1) * 100000000 + (z['date_u'] - 40000) * 10000 + z.i)

    def h_(z):
        if tr(z.t.get('cno')):
            return tr(z.t.get('cno'))
        bm = z.t.get('bm')
        if tr(bm):
            if isinstance(bm, dt.date):
                return f'{bm.year}年{bm.month}月账单'
            return tr(bm) + '账单'
        return ''
    cols = [('A', lambda z, n: n), ('B', lambda z, n: '（没选类别）' if z['cat_i'] == 0 else tr(z['cat'])), ('C', lambda z, n: z['date_u']),
            ('D', lambda z, n: b.acc[z['acct_i'] - 1]['name']), ('E', lambda z, n: tr(z.t.get('party'))), ('F', lambda z, n: tr(z.t.get('memo'))),
            ('G', lambda z, n: -z['v1']), ('H', lambda z, n: h_(z)), ('I', lambda z, n: z['vno'])]
    rows_check(ck, ws, '费用付款明细', F['l0'] + 2, zs, cols, tag='每一笔')


# ===================================================================================== 首页
def _home(ck, wb, V, R):
    ws = wb['首页']
    pl = V.pl()
    bs = V.bs()
    r0 = R['home_pl']
    left = [1, 2, None, 5, 6, 7, 8, 9, 15]
    for i, no in enumerate(left):
        r = r0 + i
        for c_, col in (('B', 'C'), ('C', 'D')):
            v = xr(pl[col][1] - pl[col][2]) if no is None else pl[col][no]
            ck.eq(f'首页!{c_}{r}', cv(ws, f'{c_}{r}'), v)
    zb = V.zb()
    rr = R['home_right']
    usd = xr(sum(x['bM'] for x in zb if x and x['cur'] == '美元'))
    right = [bs['C'][1], usd, xr(sum(w['bM'] for w in V.wd.values() if w['lc'])), bs['C'][2], bs['C'][14], bs['C'][3],
             V.yd_key('refund')['be'], V.yd_key('adv')['be'], bs['C']['check'], 0.0, bs['C']['pending']]
    for i, v in enumerate(right):
        ck.eq(f'首页!G{rr + i}', cv(ws, f'G{rr + i}'), v)
    rb = R['home_biz']
    b = V.b
    biz = [sum(1 for g in V.bg if g['yl']), xr(sum(g['cp'] for g in V.bg if g['yl'])),
           sum(1 for g in V.bg if g['al'] and g['left'] > 0.005), xr(sum(g['left'] for g in V.bg if g['al'])),
           xr(sum(w['a90p'] for w in V.wd.values() if w['lc'])), xr(sum(c['left1'] for c in V.pc if c['l1'] and c['st'] == '逾期')),
           xr(sum(c['owe1'] for c in V.pc if c['l1'])),
           sum(1 for x in b.ck if x['diff'] and x['pst'] and V.y0d <= x['post_u'] <= V.me)]
    for i, v in enumerate(biz):
        ck.eq(f'首页!B{rb + i}', cv(ws, f'B{rb + i}'), v)
    from reporthy import ENTRY_TIPS
    rt = R['home_tips']
    for i, (label, sh, cl, r0_, r1_) in enumerate(ENTRY_TIPS):
        vals = [wb[sh][f'{cl}{r}'].value for r in range(r0_, r1_ + 1)]
        vals = [str(v) for v in vals if v not in (None, '')]
        red = sum(1 for v in vals if not v.startswith('注意') and not v.startswith('（'))
        note = sum(1 for v in vals if v.startswith('注意'))
        ck.eq(f'首页!G{rt + i} {label} 红字', cv(ws, f'G{rt + i}'), red)
        ck.eq(f'首页!H{rt + i} {label} 注意', cv(ws, f'H{rt + i}'), note)
    ra = R['home_acc']
    for j, x in enumerate(zb):
        r = ra + j
        if x is None:
            ck.eq(f'首页!A{r} (空)', cv(ws, f'A{r}'), '')
            continue
        ck.eq(f'首页!A{r}', cv(ws, f'A{r}'), x['name'])
        ck.eq(f'首页!B{r}', cv(ws, f'B{r}'), x['bM'])
        ck.eq(f'首页!D{r}', cv(ws, f'D{r}'), x['kM'])


# ===================================================================================== 记账凭证、明细账
def vouchers(V):
    """the month's vouchers in order: list of (vno, [(科目代码, value)])"""
    b = V.b
    ym = V.c_ym
    out = []
    by_key = {}
    for ln in V.lines:
        if ln['vkey']:
            by_key.setdefault(ln['vkey'], []).append(ln)
    z = []
    for r in sorted([r for r in b.ck if r['vn'] and r['ym'] == ym], key=lambda r: r['vn']):
        z.append(r['vkey'])
    for src in (b.kk, b.dd):
        z += [r['vkey'] for r in src if r['ok'] and r['ym'] == ym]
    z += [r['vkey'] for r in b.gz if r['mfirst'] and r['ym'] == ym]
    z += [r['avkey'] for r in b.zj if r['acr'] > 0 and r['aym'] == ym]
    z += [r['vkey'] for r in sorted([r for r in b.sg if r['first'] and r['ym'] == ym], key=lambda r: r['vn'])]
    for n, k in enumerate(z, 1):
        ls = [ln for ln in by_key.get(k, []) if ln['ym'] == ym or ln['src'] == 'ck']
        out.append((f'转-{n:03d}', [(b.km[ln['s'] - 1]['code'], xr(ln['v'])) for ln in ls]))
    if V.hx_nfx > 0:
        ls = [(b.km[it['s'] - 1]['code'], it['adjM']) for it in V.hx if abs(it['adjM']) >= 0.005]
        ls.append((b.km[b.sys['fx'] - 1]['code'], V.fxr[V.Mo]))
        out.append((f'转-{len(z) + 1:03d}', ls))
    for r in sorted([r for r in b.zj if r['ok'] and r['ym'] == ym], key=lambda r: r['vn']):
        ls = [ln for ln in by_key.get(r['vkey'], [])]
        out.append((f'记-{r["vn"]:03d}', [(b.km[ln['s'] - 1]['code'], xr(ln['v'])) for ln in ls]))
    return out


def _pz(ck, wb, V, R):
    ws = wb['记账凭证']
    top = R['pz']['top']
    exp = vouchers(V)
    got = {}
    order = []
    r = top
    while True:
        vno = ws[f'A{r}'].value
        if vno in (None, ''):
            break
        if vno not in got:
            got[vno] = []
            order.append(vno)
        dr, cr = N(ws[f'H{r}'].value), N(ws[f'I{r}'].value)
        got[vno].append((str(ws[f'D{r}'].value or ''), xr(dr - cr)))
        r += 1
    ck.eq('记账凭证 凭证张数', len(order), len(exp))
    ck.eq('记账凭证 凭证顺序', '|'.join(order), '|'.join(v for v, _ in exp))
    for vno, ls in exp:
        ck.eq(f'记账凭证 {vno} 分录', sorted(got.get(vno, [])), sorted(ls), tol=0)
        ck.eq(f'记账凭证 {vno} 借＝贷', xr(sum(v for _, v in got.get(vno, []))), 0.0)
    ck.eq('记账凭证!H3＝I3', N(ws['H3'].value), N(ws['I3'].value))


def _mx(ck, wb, V, R):
    """明细账: opening balance and every line of the selected 科目 (往来单位／账户, 合同, 期间)"""
    b = V.b
    ws = wb['明细账']
    sname = V.sel('明细账', 'B3')
    if not tr(sname):
        return
    s = b.subj_idx(sname)
    km = b.km[s - 1]
    at = km['aux']
    aux_t = V.sel('明细账', 'D3')
    aux = (b.acc_idx(aux_t) if at == 1 else b.party_idx(aux_t)) if tr(aux_t) else 0
    cno = V.sel('明细账', 'F3')
    did = 0 if not tr(cno) else next((g['p'] for g in V.bg if g['cno'] == tr(cno)), -1)
    h3, j3 = V.sel('明细账', 'H3'), V.sel('明细账', 'J3')
    d0 = max(V.y0d, serial(h3) if isinstance(h3, dt.date) else V.y0d)
    d1 = min(DATE(V.Y, 12, 31), serial(j3) if isinstance(j3, dt.date) else V.me)
    cls = km['cls']
    lb = V.y0d if cls >= 4 else 0
    m0 = date_of(d0).month - 1

    def ldate(ln):
        if ln['src'] == 'gz' or (ln['src'] == 'zj' and ln['slot'] >= 5):
            return eom(ln['ym'] // 100, ln['ym'] % 100)
        return ln['date']

    def match(ln):
        if ln['s'] != s:
            return False
        if aux > 0:
            want = ln['acc'] if (ln['src'] == 'zj' and ln['slot'] in (1, 2) and (ln['slot'] == 1 or b.zj[ln['i'] - 1]['kind'] == 1)) else ln['party']
            if ln['src'] == 'zj' and ln['slot'] in (3, 4):
                return False
            if ln['src'] in ('ck',) and ln['slot'] in (2, 3, 4, 5):
                return False
            if ln['src'] == 'kk' and ln['slot'] in (1, 4):
                return False
            if ln['src'] == 'dd' and ln['slot'] == 2:
                return False
            if ln['src'] == 'gz':
                return False
            if want != aux:
                return False
        if did != 0:
            if ln['src'] == 'gz':
                return False
            if ln['did'] != did:
                return False
        return True
    ls = [ln for ln in V.lines if match(ln)]
    # opening
    if did > 0:
        base = 0.0
    elif cls >= 4:
        base = sum(V.fxr[m] for m in MONTHS if m <= m0) if (km['key'] == 'fx' and aux == 0) else 0.0
    else:
        if aux == 0:
            base = V.yd1[s - 1]['open']
        elif at == 1:
            a = b.acc[aux - 1]
            base = a['open_c'] if a['s'] == s else 0.0
        else:
            w = V.wd[aux]
            base = {'ar': w['oarc'], 'ap': -w['oap'], 'adv': w['oadv']}.get(km['key'], 0.0)
        if aux:
            base += sum(q['net'] for q in b.qc if q['s'] == s and q['aux'] == aux and q['ok'])
        base += sum(it['cum'][m0] for it in V.hx if it['s'] == s and (aux == 0 or (it['i'] == aux and it['typ'] == (1 if at == 1 else 2))))
    before = 0.0
    for ln in ls:
        d_ = ldate(ln)
        if ln['src'] == 'gz' or (ln['src'] == 'zj' and ln['slot'] >= 5):
            ok_ = ln['ym'] < ym_of(d0) and ln['ym'] >= (V.c_y0 if cls >= 4 else 0)
        else:
            ok_ = d_ < d0 and d_ >= lb
        if ok_:
            before += ln['v']
    opening = xr(base + before)
    ck.eq('明细账!I7 期初', cv(ws, 'I7'), opening)
    items = []
    off = {'zj': 1000000, 'ck': 2000000, 'kk': 3000000, 'dd': 4000000, 'gz': 5000000, 'sg': 6000000}
    for ln in ls:
        d_ = ldate(ln)
        if d0 <= d_ <= d1:
            items.append(((d_ - 40000) * 10000000 + off[ln['src']] + ln['i'] * 10 + ln['slot'], d_, ln['v']))
    if did == 0:
        for j_, it in enumerate([None] + V.hx):
            pass
        hx_rows = []
        for k, it in enumerate(V.hx, start=1):
            if it['s'] != s:
                continue
            if aux > 0 and not (it['i'] == aux and it['typ'] == (1 if at == 1 else 2)):
                continue
            for m in MONTHS:
                v = it['adj'][m]
                d_ = DATE(V.Y, m + 1, 0)
                if abs(v) >= 0.005 and d0 <= d_ <= d1:
                    hx_rows.append(((d_ - 40000) * 10000000 + 7000000 + k * 100 + m, d_, v))
        if km['key'] == 'fx' and aux == 0:
            for m in MONTHS:
                v = V.fxr[m]
                d_ = DATE(V.Y, m + 1, 0)
                if abs(v) >= 0.005 and d0 <= d_ <= d1:
                    hx_rows.append(((d_ - 40000) * 10000000 + 7000000 + m, d_, v))
        items += hx_rows
    items.sort(key=lambda x: x[0])
    bal = opening
    for n, (kv, d_, v) in enumerate(items):
        r = 8 + n
        bal = xr(bal + v)
        ck.eq(f'明细账!A{r} 日期', cv(ws, f'A{r}'), d_)
        ck.eq(f'明细账!G{r} 借', cv(ws, f'G{r}'), v if v > 0 else '')
        ck.eq(f'明细账!H{r} 贷', cv(ws, f'H{r}'), -v if v < 0 else '')
        ck.eq(f'明细账!I{r} 余额', cv(ws, f'I{r}'), bal)
    ck.eq(f'明细账!C{8 + len(items)} (下一行空)', cv(ws, f'C{8 + len(items)}'), '')
