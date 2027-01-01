"""逐格对数：python3 test.py <暂存夹> [nice|hard|big|few|real] [第几组 …] [--reuse]"""
import sys, os, datetime as dt, collections as Co, time
import openpyxl
from tkit import *
import demo, check, build, view, pz, kit_v
from dat import write

D = dt.date; AL = 3                                                          # 工资、费用那两张：0、1 两家、2 共用、3 全部
#   y, mo＝看哪个月；pl/bs/an/km/fd/zc＝None 是两家合计；od＝工单毛利(公司, 期间, 找什么)；du＝代收代付期间；iv＝发票(公司, 1 开给客户 2 供应商)；pt＝应收应付(公司, 边)；st＝对账单(公司, 单位, 边, 从, 到)；ac＝账户明细(第几个, 从, 到)
VIEWS_ = [
    dict(y=None, mo=None, pl=None, bs=None, an=None, rk='本月', od=(None, '本月', None), pj=None, du='本月', fy=AL, iv=(None, 1), pt=(0, 1), st=(0, '物流A公司', 1, None, None), gz=AL, fd=('本月', None), ac=(0, None, None), zc=None, km=None, pz=0, dy=1),
    dict(y=2026, mo=12, pl=0, bs=1, an=1, rk='本年累计', od=(0, '本年累计', '物流'), pj=0, du='本年累计', fy=0, iv=(0, 1), pt=(1, 2), st=(1, '配件商B', 2, D(2026, 11, 20), D(2027, 1, 25)), gz=0, fd=('本年累计', 1), ac=(4, D(2026, 11, 20), D(2027, 1, 5)), zc=1, km=0, pz=1, dy=3),
    dict(y=2027, mo=1, pl=1, bs=0, an=0, rk='本年累计', od=(1, '本月', '9'), pj=1, du='本年累计', fy=1, iv=(1, 2), pt=(0, 2), st=(1, '保险A公司', 1, None, None), gz=2, fd=('本月', 0), ac=(2, None, None), zc=0, km=1, pz=0, dy=2),
    dict(y=2027, mo=2, pl=None, bs=0, an=None, rk='本年累计', od=(None, '本年累计', None), pj=None, du='本月', fy=2, iv=(None, 2), pt=(1, 1), st=(0, '油品商D', 2, None, None), gz=1, fd=('本年累计', None), ac=(5, None, None), zc=None, km=None, pz=1, dy=1),
]


def last_day(m):
    L = [m.start] + [z['day'] for X in (m.W, m.E, m.M, m.G, m.F, m.V) for z in X] + [z['day'] for z in m.B if z['good']] + [max([z['day']] + ([z['zp']] if z['zp'] else [])) for z in m.A]; return max(L)


def caps_of(dat):
    return dict({k: max(40, len(v) + 25) for k, v in dat['表'].items()}, 用=max(60, len(check.Model(dat).L) + 30))


def picks(dat, v, m):
    co = m.co[:NC]; nm = lambda i: '两家合计' if i is None else '两家合计' if i == AL else m.co[i]; no = next((z['no'] for z in reversed(m.W) if len(z['parts']) > 1), None); s, a = v['st'], v['ac']
    return {('首页', 'C4'): v['y'], ('首页', 'C5'): v['mo'], ('利润表', 'B3'): nm(v['pl']), ('资产负债表', 'B3'): nm(v['bs']), ('经营分析', 'B3'): nm(v['an']), ('经营分析', 'B63'): v['rk'], ('工单毛利', 'B3'): nm(v['od'][0]), ('工单毛利', 'D3'): v['od'][1], ('工单毛利', 'F3'): v['od'][2], ('工单毛利', 'S3'): no, ('配件核对', 'B3'): nm(v['pj']), ('代收代付', 'B38'): v['du'], ('费用明细', 'B3'): nm(v['fy']), ('发票跟进', 'B3'): nm(v['iv'][0]), ('发票跟进', 'D3'): ('开给客户的', '供应商给我们的')[v['iv'][1] - 1],
            ('应收应付', 'B3'): co[v['pt'][0]], ('应收应付', 'D3'): QW[v['pt'][1] - 1], ('对账单', 'B3'): co[s[0]], ('对账单', 'E3'): s[1], ('对账单', 'H3'): QW[s[2] - 1], ('对账单', 'J3'): s[3], ('对账单', 'J4'): s[4], ('工资汇总', 'B3'): nm(v['gz']), ('资金汇总', 'B3'): v['fd'][0], ('资金汇总', 'D3'): nm(v['fd'][1]), ('账户明细', 'B3'): m.acc[a[0]], ('账户明细', 'E3'): a[1], ('账户明细', 'F3'): a[2], ('资产折旧', 'B3'): nm(v['zc']), ('科目余额表', 'B3'): nm(v['km']), ('记账凭证', 'B3'): co[v['pz']], ('凭证打印', 'B3'): v['dy']}, no


def book(path, dat, v, m, tmp):
    def pick(wb):
        for (sh, a), x in picks(dat, v, m)[0].items():
            wb[sh][a].value = x
    os.makedirs(tmp, exist_ok=True); os.environ['CW_TMP'] = tmp; build._merged(path, lambda wb: write(wb, dat), pick, {k: max(5, len(x) + 5) for k, x in dat['表'].items()}, caps_of(dat))


def entry(c, m, dat):
    """录入本自动算的栏"""
    def row(sh, i, k, want, tol=.011):
        c.eq(sh, f'{C[sh][k]}{T0 + i}', want, k, tol)
    for z in m.W:
        for k, v in (('工', z['g']), ('配', z['p']), ('计', z['je']), ('本', z['cc']), ('毛', z['ml']), ('挂', z['gs'])):
            k in C[WX] and row(WX, z['i'], k, v)
    for z in m.G:
        for k, v in (('底', z['底']), ('业', z['业']), ('提', z['提']), ('应发', z['应']), ('实发', z['实']), ('总额', z['总'])):
            k in C[GZ] and row(GZ, z['i'], k, v)


def check_view(wb, dat, m, v, tag, bk):
    wb = openpyxl.load_workbook(wb, data_only=True) if isinstance(wb, str) else wb; c = Cmp(wb, tag); L = last_day(m); y = v['y'] or L.year; mo = v['mo'] or (L.month if y == L.year else 12); w = View(m, y, mo); no = picks(dat, v, m)[1]; part = (lambda n, f: f())
    X = balance_sheet(c, w, v['bs'], bk); income(c, w, v['pl'], bk); home(c, w, X); analysis(c, w, v['an'], v['rk']); orders(c, w, *v['od'], no); parts(c, w, v['pj'], bk); dues(c, w, v['du']); expense(c, w, v['fy']); invoices(c, w, *v['iv'], bk)
    party(c, w, '应收应付', *v['pt']); statement(c, w, *v['st']); wages(c, w, v['gz']); assets(c, w, v['zc']); trial(c, w, v['km'], bk); voucher_list(c, w, v['pz'])
    biz = [('修', [(z['day'], z['acc'], z['co'], z['ss']) for z in m.W if z['acc'] and z['ss']]), ('采', [(z['day'], z['acc'], z['co'], -z['je']) for z in m.B if z['good'] and z['acc'] and z['je']]), ('费', [(z['day'], z['acc'], z['co'], -z['je']) for z in m.E if z['acc'] and z['je']])]; biz = [(t[2], q[1]) for t, q in zip(bk.biz, biz)]; funds(c, w, v['fd'][1], v['fd'][0], biz)
    i, a, b = v['ac']; acc = m.acc[i]; lo = max(m.start, a or w.beg); pos = lambda q: (max(0, q), max(0, -q)); rows = []
    for d, q, s, z in m.cash[acc]:
        rows.append((d, *((z['sr'], z['zo']) if s == '资' else (z['zo'], z['sr']) if s == '转' else pos(q))))
    account(c, w, acc, lo, b or max(w.end, lo), rows)
    totals(c, bk); ws = '利润表'; names = [t for t, *_ in PL]; gp = 5 + next(i for i, t in enumerate(names) if t.strip() == '毛利')
    for q in 'BCEFGHIJ':
        x = N(c.v(ws, f'{q}5'))
        for r, top in ((5 + len(PL), gp), (6 + len(PL), 4 + len(PL))):
            c.eq(ws, f'{q}{r}', N(c.v(ws, f'{q}{top}')) / x if abs(x) > .004 else 0, '毛利率、净利率', .0002)
    r = 15
    while c.v('首页', f'B{r}'):
        c.info = getattr(c, 'info', []) + [f"{c.v('首页', f'B{r}')}：{c.v('首页', f'E{r}')}"]; r += 1
    return c


def data(kind):
    if kind == 'real':
        import real; return real.make()
    if kind == 'big':
        return demo.make(D(2026, 1, 1), 14, (150, 90), True, 11)
    return demo.make() if kind == 'nice' else demo.hard()


def one(k, kind, out):
    if kind == 'few':                                                       # 清单故意只留几行：列不下的时候合计还是要对
        view.N_GD, view.N_DD, view.N_DZ, view.N_WP_, view.N_BY, kit_v.N_ZM = 9, 7, 5, 4, 6, 4
    dat = data(kind); v = dict(VIEWS_[k]); f = f'{out}/{kind}{k}/m.xlsx'; m = check.Model(dat); os.makedirs(os.path.dirname(f), exist_ok=True)
    if kind == 'real':
        v['st'] = (0, '鸿盛物流', 1, None, None); v['ac'] = (v['ac'][0] % len(m.acc), None, None)
    t = time.time(); '--reuse' in sys.argv or book(f, dat, v, m, os.path.dirname(f)); build.report(False, None); bk = build.report.bk; c = check_view(f, dat, m, v, f'{kind}{k}', bk); entry(c, m, dat)
    print(f'{kind} 第 {k} 组：比了 {c.n} 个，不一样 {len(c.bad)} 个，{time.time() - t:.0f} 秒'); g = Co.Counter(x[1] for x in c.bad); g and print(' ', dict(g)); [print('  ', *[str(y)[:150] for y in x]) for x in c.bad[:int(os.environ.get('SHOW', 14))]]; print('   ' + '｜'.join(c.info)[:700] if k == 0 or c.bad else ''); return len(c.bad)


if __name__ == '__main__':
    a = [x for x in sys.argv[1:] if not x.startswith('--')]; ks = [int(x) for x in a[2:]] or range(len(VIEWS_)); sys.exit(1 if sum(one(k, a[1], a[0]) for k in ks) else 0)
