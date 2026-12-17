"""A118 test (第二版): the test book (tdata118) written into a merged book (entry + report sheets), recalculated in LibreOffice for a few views
(首页 year / month, the report selectors), then every computed cell compared with the Python model (tmodel118 entry, tmodel118b report).
usage: A118_SMALL=1 python3 -B test118.py <recalc.py> <work dir> [--clean] [--reuse] [--views=1,3]
       python3 -B test118.py <recalc.py> <out dir> --pair [--merged <file>]     (full size 示范/: build both books and compare once)
       python3 -B test118.py --check <merged recalculated xlsx> [--demo-small|--demo] [--entry]   (compare an already recalculated book)"""
import datetime as dt
import os
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout118 import *
import tmodel118 as TM
from tmodel118 import Entry, TR, gen, N, isnum, serial, xround
import demo118
import fill118
import build118
import rbase118 as RB

T = CT
D = dt.date


def val(x):
    if isinstance(x, (dt.datetime, dt.date)):
        return serial(x)
    if isinstance(x, dt.time):
        return (x.hour * 3600 + x.minute * 60 + x.second) / 86400
    return x


class Cmp:
    def __init__(self):
        self.n = 0
        self.bad = []

    def eq(self, where, got, exp):
        self.n += 1
        got, exp = val(got), val(exp)
        if (got is None or got == '') and (exp is None or exp == ''):
            return True
        if isinstance(exp, bool):
            exp = 1 if exp else 0
        if isinstance(exp, (int, float)):
            if isinstance(got, (int, float)) and not isinstance(got, bool) and abs(got - exp) <= 0.006:
                return True
            if isinstance(got, bool) and int(got) == exp:
                return True
            if (got is None or got == '') and abs(exp) < 0.006:
                return True
        elif isinstance(exp, str) and isinstance(got, str) and got == exp:
            return True
        elif isinstance(exp, str) and isinstance(got, (int, float)) and gen(got) == exp:
            return True
        self.bad.append((where, got, exp))
        return False


# ===================================================================== entry book
def _rows(c, ws, cmap, rows, keys, label, extra=None):
    """compare keys of each model row with the sheet (row R0 + i)"""
    for i, x in enumerate(rows):
        r = R0 + i
        for k in keys:
            c.eq(f'{label}{r} {k}', ws[f'{cmap[k]}{r}'].value, x[k])
        if extra:
            extra(i, r, x)


def _blank_below(c, ws, cmap, n, keys, label, zero=()):
    """the two rows below the data (formulas, nothing typed) must be blank"""
    for r in (R0 + n, R0 + n + 1):
        for k in keys:
            c.eq(f'{label}{r} {k} (空行)', ws[f'{cmap[k]}{r}'].value, 0 if k in zero else '')


def cmp_entry(c, wb, en):
    # ---------------- 基础资料
    jc = wb[JC]
    hcv = [en.open, en.rate, en.skp, en.days, en.rdc, en.mbc, en.last_day, en.last_mi]
    for i, (nm_, e) in enumerate(zip(HC_ITEMS, hcv)):
        c.eq(f'基础资料 {nm_}', jc[f'{HC}{5 + i}'].value, e)
    jt = TM.jc_tips(en)
    c.eq('基础资料 ①提示', jc[f'A{max(SET.values()) + 1}'].value, jt['set'])
    for i, a in enumerate(en.acc):
        r = ACC0 + i
        c.eq(f'账户{r} 类型码', jc[f'{JCh["acc_t"]}{r}'].value, a['t'])
        c.eq(f'账户{r} 有效', jc[f'{JCh["acc_ok"]}{r}'].value, a['ok'])
        c.eq(f'账户{r} 当前余额', jc[f'{ACCc["bal"]}{r}'].value, a['bal'])
        c.eq(f'账户{r} 提示', jc[f'{ACCc["tip"]}{r}'].value, jt['acc'][i])
    for i, m in enumerate(en.map):
        r = MAP0 + i
        c.eq(f'对照{r} 码', jc[f'{JCh["map_c"]}{r}'].value, m['c'])
        c.eq(f'对照{r} 有效', jc[f'{JCh["map_ok"]}{r}'].value, m['ok'])
        c.eq(f'对照{r} 提示', jc[f'{MAPc["tip"]}{r}'].value, jt['map'][i])
    for i, x in enumerate(en.cars):
        r = CAR0 + i
        c.eq(f'挂账车{r} 键', jc[f'{JCh["car_k"]}{r}'].value, x['k'])
        c.eq(f'挂账车{r} 单位', jc[f'{JCh["car_p"]}{r}'].value, x['pu'])
        c.eq(f'挂账车{r} 提示', jc[f'{CARc["tip"]}{r}'].value, jt['car'][i])
    for i, x in enumerate(en.src):
        r = SRC0 + i
        c.eq(f'来源{r} 单位', jc[f'{JCh["src_p"]}{r}'].value, x['p'])
        c.eq(f'来源{r} 提示', jc[f'{SRCc["tip"]}{r}'].value, jt['src'][i])
    for i, x in enumerate(en.posts):
        r = POST0 + i
        c.eq(f'岗位{r} 计入', jc[f'{JCh["post_to"]}{r}'].value, x['to'])
        c.eq(f'岗位{r} 提成', jc[f'{JCh["post_ext"]}{r}'].value, x['ext'])
        c.eq(f'岗位{r} 有效', jc[f'{JCh["post_ok"]}{r}'].value, x['ok'])
        c.eq(f'岗位{r} 提示', jc[f'{POSTc["tip"]}{r}'].value, jt['post'][i])
    cnts = TM.counts(en)
    nsh = len(COUNT_SHEETS)
    for i, sh in enumerate(COUNT_SHEETS):
        c.eq(f'红字数 {sh}', jc[f'{HC2}{5 + i}'].value, cnts[sh][0])
        c.eq(f'注意数 {sh}', jc[f'{HC2}{5 + nsh + i}'].value, cnts[sh][1])
    # ---------------- 收支类别
    lb = wb[LB]
    cats, lines = TM.lb_tips(en)
    for i, x in enumerate(en.cats):
        r = R0 + i
        for k in ('ok', 'ct', 'plc', 'ln', 'dd'):
            c.eq(f'类别{r} {k}', lb[f'{LBc[k]}{r}'].value, x[k])
        c.eq(f'类别{r} first', lb[f'{LBc["first"]}{r}'].value, 1 if x['first'] else 0)
        c.eq(f'类别{r} tip', lb[f'{LBc["tip"]}{r}'].value, cats[i])
    for i, x in enumerate(en.lines):
        r = R0 + i
        c.eq(f'行{r} ok', lb[f'{LNc["ok"]}{r}'].value, x['ok'])
        c.eq(f'行{r} bc', lb[f'{LNc["bc"]}{r}'].value, x['bc'])
        c.eq(f'行{r} tip', lb[f'{LNc["tip"]}{r}'].value, lines[i])
    # ---------------- 往来单位
    dw = wb[DW]
    tips = TM.dw_tips(en)
    for i, x in enumerate(en.dw):
        r = R0 + i
        g = lambda k: dw[f'{DWc[k]}{r}'].value
        for k, e in (('ok', x['ok']), ('type_i', x['ti']), ('first', 1 if x['first'] else 0), ('side', x['side']), ('days_u', x['days']),
                     ('inv_i', x['inv_i']), ('mrate_u', x['mrate']), ('kw_u', x['kw']), ('full_u', x['full']), ('tip', tips[i])):
            c.eq(f'往来{r} {k}', g(k), e)
    # ---------------- 员工
    yg = wb[YG]
    tips = TM.yg_tips(en)
    for i, x in enumerate(en.yg):
        r = R0 + i
        g = lambda k: yg[f'{YGc[k]}{r}'].value
        if 'to' not in x['raw']:
            c.eq(f'员工{r} to', g('to'), x['to_txt'])
        if 'ext' not in x['raw']:
            c.eq(f'员工{r} ext', g('ext'), x['ext_txt'])
        if 'rate' not in x['raw']:
            c.eq(f'员工{r} rate', g('rate'), x['rate_txt'])
        for k, e in (('ok', x['ok']), ('first', 1 if x['first'] else 0), ('post_i', x['pi']), ('to_i', x['to_i']), ('ext_i', x['ext']),
                     ('rate_u', x['rate_u']), ('ecum', x['ecum']), ('alias_u', x['alias_u']), ('tip', tips[i])):
            c.eq(f'员工{r} {k}', g(k), e)
    el = [TR(x['name']) for x in en.yg if x['ok'] == 1 and x['ext'] == 1]
    for i in range(len(en.yg)):
        c.eq(f'员工{R0 + i} el', yg[f'{YGc["el"]}{R0 + i}'].value, gen(el[i]) if i < len(el) else '')
    # ---------------- 期初余额
    qc = wb[QC]
    tips = TM.qc_tips(en)
    for i, x in enumerate(en.qc):
        r = R0 + i
        c.eq(f'期初{r} ok', qc[f'{QCc["ok"]}{r}'].value, x['ok'])
        c.eq(f'期初{r} it', qc[f'{QCc["it"]}{r}'].value, x['it'])
        c.eq(f'期初{r} tip', qc[f'{QCc["tip"]}{r}'].value, tips[i])
    # ---------------- 资金流水
    zj = wb[ZJ]
    keys = ['flag', 'ak', 'st', 'rk', 'tsum', 'ok', 'du', 'mi', 'acc_i', 'acc_t', 'cat_i', 'ct', 'plc', 'ln', 'dd', 'p', 'e', 'pu', 'kk',
            'lr', 'intr', 'peer_i', 'eff', 'net', 'outp', 'dsc', 'dza', 'sk', 'ik', 'bal', 'tot', 'tip']

    def zx(i, r, x):
        c.eq(f'资金{r} pk', zj[f'{ZJc["pk"]}{r}'].value, x['peer_i'])
        c.eq(f'资金{r} err', zj[f'{ZJc["err"]}{r}'].value, 1 if TM.is_red(x['tip']) else 0)
    _rows(c, zj, ZJc, en.zj, keys, '资金', zx)
    _blank_below(c, zj, ZJc, len(en.zj), ['tip', 'tot', 'bal'], '资金')
    # ---------------- 应收应付登记
    ys = wb[YS]
    keys = ['ok', 'du', 'mi', 'p', 'cat_i', 'ctv', 'plc', 'dd', 'e', 'hamt', 'pj', 'kk', 'dza', 'sk', 'tip']

    def yx(i, r, x):
        c.eq(f'登记{r} kind_i', ys[f'{YSc["kind_i"]}{r}'].value, x['ki'])
        c.eq(f'登记{r} err', ys[f'{YSc["err"]}{r}'].value, 1 if TM.is_red(x['tip']) else 0)
    _rows(c, ys, YSc, en.ys, keys, '登记', yx)
    _blank_below(c, ys, YSc, len(en.ys), ['tip'], '登记')
    # ---------------- 汽修_结算单导入
    js = wb[JS]
    keys = ['rdate', 'plate', 'payer', 'btype', 'amt', 'cost', 'gp', 'emp', 'comm', 'ym', 'cnt', 'tip', 'flag', 'hdr', 'od', 'dat', 'bnd',
            'bs', 'ids', 'idt', 'sds', 'sd', 'dst', 'rd', 'pk', 'key', 'keye', 'first', 'src', 'cust', 'catraw', 'sp', 'cp', 'pa', 'mapc',
            'tc', 'ok', 'mi', 'er', 'e1', 'e2', 'sh', 'baseu', 'c1', 'c2', 'pm', 'pkc', 'pkd', 'model', 'itxt']

    def jx(i, r, x):
        c.eq(f'结算{r} br', js[f'{JSc["br"]}{r}'].value, r if x['bnd'] else '')
        c.eq(f'结算{r} err', js[f'{JSc["err"]}{r}'].value, 1 if TM.is_red(x['tip']) else 0)
    _rows(c, js, JSc, en.js, keys, '结算', jx)
    _blank_below(c, js, JSc, len(en.js), ['tip', 'dat', 'cnt', 'ok', 'payer', 'amt', 'rdate'], '结算', zero=('dat', 'cnt', 'ok'))
    c.eq('结算 统计', js['AD1'].value, en.js_stats)
    # ---------------- 补录调整
    bl = wb[BL]
    _rows(c, bl, BLc, en.bl, ['inv', 'cost', 'ap', 'ok', 'du', 'mi', 'p', 'sk', 'tip'], '补录',
          lambda i, r, x: c.eq(f'补录{r} kind_i', bl[f'{BLc["kind_i"]}{r}'].value, x['ki']))
    _blank_below(c, bl, BLc, len(en.bl), ['tip'], '补录')
    # ---------------- 管理费计提
    gf = wb[GF]
    _rows(c, gf, GFc, en.gf, ['ok', 'du', 'mi', 'p', 'kx', 'tip'], '管理费计提')
    _blank_below(c, gf, GFc, len(en.gf), ['tip'], '管理费计提')
    # ---------------- 工资表
    gz = wb[GZ]

    def gx(i, r, x):
        for k in GZ_CALC:
            if k not in x['row']:
                c.eq(f'工资{r} {k}', gz[f'{GZc[k]}{r}'].value, x['val'][k])
    _rows(c, gz, GZc, en.gz, ['gross', 'net', 'cost', 'ok', 'du', 'mi', 'e', 'to_i', 'kx', 'tip'], '工资', gx)
    _blank_below(c, gz, GZc, len(en.gz), ['tip', 'gross'], '工资')
    # ---------------- 贷款台账
    dk = wb[DK]
    tips = TM.dk_tips(en)
    for i, x in enumerate(en.dk):
        r = R0 + i
        g = lambda k: dk[f'{DKc[k]}{r}'].value
        if 'pay' not in x['raw']:
            c.eq(f'贷款{r} pay', g('pay'), x['pay'])
        for k, e in (('ok', x['ok']), ('meth_i', x['mi']), ('mode_i', x['mode']), ('pay_u', x['pay_u']), ('rem0', x['rem0']), ('p', x['p']),
                     ('tip', tips[i])):
            c.eq(f'贷款{r} {k}', g(k), e)
    # ---------------- 销项、进项发票
    for sh, rows in ((XF, en.xf), (JF, en.jf)):
        ws = wb[sh]
        keys = ['party', 'date_u', 'amt', 'tax', 'total', 'use', 'tip', 'flag', 'is_hdr', 'hr', 'no', 'other', 'status', 'goods', 'fmt',
                'data', 'dkey', 'party_i', 'mi']
        _rows(c, ws, FPc, rows, keys, sh)
        _blank_below(c, ws, FPc, len(rows), ['tip', 'use'], sh, zero=('use',))


# ===================================================================== report book
def cmp_report(c, wb, en, rp):
    import treport118
    treport118.compare(c, wb, en, rp)


# ===================================================================== run
VIEWS = {
    1: dict(),
    2: dict(year=2026, month=7, kd=('人保财险', D(2026, 6, 1), D(2026, 8, 31)), gd=('华彩漆料行', D(2026, 6, 1), D(2026, 7, 31)),
            hk=('鸿运物流', '是'), tc='王强', dc=(D(2026, 6, 15), D(2026, 7, 31)), dcm='桂A·H6608', zr=D(2026, 7, 10), fp='平安财险'),
    3: dict(year=2026, month=5, kd=('不在表里的', None, None), hk=('鸿运物流', None), fp='不在表里的'),
    4: dict(year=2027, month=None, gd=('恒通汽配', None, D(2026, 8, 31)), tc='陈伟', zr=D(2026, 8, 31), dcm='不在的车'),
}


def set_view(wb, v):
    h = wb[RB.HOME]
    h['B4'] = v.get('year')
    h['D4'] = v.get('month')
    if 'kd' in v:
        u, a, b = v['kd']
        ws = wb[RB.KD]
        ws['B3'], ws['D3'], ws['F3'] = u, a, b
    if 'gd' in v:
        u, a, b = v['gd']
        ws = wb[RB.GDZ]
        ws['B3'], ws['D3'], ws['F3'] = u, a, b
    if 'hk' in v:
        ws = wb[RB.HK]
        ws['B3'], ws['E3'] = v['hk']
    if 'tc' in v:
        wb[RB.TC]['B3'] = v['tc']
    if 'dc' in v:
        ws = wb[RB.DC]
        ws['B3'], ws['D3'] = v['dc']
    if 'dcm' in v:
        wb[RB.DCM]['B3'] = v['dcm']
    if 'zr' in v:
        wb[RB.ZR]['B3'] = v['zr']
    if 'fp' in v:
        wb[RB.FP]['B3'] = v['fp']


def model_check(src, book, view=None, entry=True, report=True):
    """a recalculated merged book (data_only) against the model"""
    en = Entry(book)
    c = Cmp()
    wb = load_workbook(src, data_only=True) if isinstance(src, str) else src
    if entry:
        cmp_entry(c, wb, en)
    if report:
        from tmodel118b import Report
        cmp_report(c, wb, en, Report(en, view or {}))
    print(f'model check: {c.n} compared, {len(c.bad)} wrong', flush=True)
    for b in c.bad[:60]:
        print('   ', b)
    return c


def run(recalc, work, clean=False, reuse=False, views=None):
    """each view: the test book with that view's 基础资料① (tdata118.VIEW_SETTINGS), recalculated with the view's report selections;
    the entry book is compared in the first view and in every view that changes 基础资料①, the report book in every view"""
    from tmodel118b import Report
    import tdata118
    base_book = tdata118.make(clean=clean)
    total = Cmp()
    first = min(views) if views else min(VIEWS)
    for vi, view in VIEWS.items():
        if views and vi not in views:
            continue
        st = tdata118.VIEW_SETTINGS.get(vi)
        book = dict(base_book, settings=dict(base_book['settings'], **st)) if st else base_book
        en = Entry(book)
        path = os.path.join(work, f'v{vi}.xlsx')
        t0 = time.time()
        if not (reuse and os.path.exists(path)):
            info = build118.recalc_merged(path, recalc, lambda wb: fill118.fill(wb, book), lambda wb, view=view: set_view(wb, view),
                                          fill118.sizes(book))
            print(f'view {vi}: recalc', round(time.time() - t0), 's', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')},
                  flush=True)
            for k_, e in (info.get('error_summary') or {}).items():
                print('   ', k_, e.get('count'), e.get('locations', [])[:10])
        wb = load_workbook(path, data_only=True)
        c = Cmp()
        if vi == first or st:
            cmp_entry(c, wb, en)
        cmp_report(c, wb, en, Report(en, view))
        print(f'view {vi}: {c.n} compared, {len(c.bad)} wrong', flush=True)
        for b in c.bad[:60]:
            print('   ', b)
        total.n += c.n
        total.bad += c.bad
    print('TOTAL', total.n, 'compared,', len(total.bad), 'wrong')
    return total


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    views = None
    for a in sys.argv:
        if a.startswith('--views='):
            views = [int(x) for x in a.split('=')[1].split(',')]
    if '--check' in sys.argv:
        if '--demo' in sys.argv or '--demo-small' in sys.argv:
            book = demo118.make(small='--demo-small' in sys.argv)
        else:
            import tdata118
            book = tdata118.make(clean='--clean' in sys.argv)
        model_check(args[0], book, report='--entry' not in sys.argv)
    elif '--pair' in sys.argv:
        mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
        if mp in args:
            args.remove(mp)
        book = demo118.make(small=False)
        rep = getattr(demo118, 'REPORT_VIEW', None)
        info = build118.main(args[1], args[0], book=book, merged_path=mp, demo=True,
                             fill_report=(lambda wb: set_view(wb, rep)) if rep else None)
        model_check(info['src'], book, view=rep)
    else:
        os.makedirs(args[1], exist_ok=True)
        run(args[0], args[1], clean='--clean' in sys.argv, reuse='--reuse' in sys.argv, views=views)
