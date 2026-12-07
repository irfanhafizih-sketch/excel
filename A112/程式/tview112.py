"""Compare the recalculated merged book (entry + report sheets) with the independent model (tmodel112 / tmodel112b), cell by cell."""
import datetime as dt
from layout112 import *
from tmodel112 import ser, isnum, T

TOL = 0.005


def norm(x):
    if isinstance(x, dt.datetime):
        if x.hour or x.minute or x.second:
            return (x - dt.datetime(1899, 12, 30)).total_seconds() / 86400
        return ser(x.date())
    if isinstance(x, dt.date):
        return ser(x)
    if isinstance(x, dt.time):
        return (x.hour * 3600 + x.minute * 60 + x.second) / 86400
    if x is None:
        return ''
    if isinstance(x, bool):
        return x
    return x


class Cmp:
    def __init__(self, wb):
        self.wb = wb
        self.ok = 0
        self.bad = []

    def val(self, sheet, ref):
        return norm(self.wb[sheet][ref].value)

    def eq(self, a, b):
        a, b = norm(a), norm(b)
        if (a == '' or a is None) and (b == '' or b is None):
            return True
        if isnum(a) and isnum(b):
            return abs(a - b) <= TOL * max(1, 0 if abs(b) < 1e6 else abs(b) * 1e-9)
        if isnum(a) and b == '':
            return abs(a) < TOL and False
        return str(a) == str(b)

    def check(self, sheet, ref, want, what=''):
        got = self.val(sheet, ref)
        if self.eq(got, want):
            self.ok += 1
        else:
            self.bad.append((f'{sheet}!{ref}({what})', got, norm(want)))


# ===================================================================== entry book
def _rows(C, sh, rows, keys, getter=None):
    for r in rows:
        rr = R0 + r.j - 1
        for k in keys:
            want = getter(r, k) if getter else r.get(k, '')
            C.check(sh, f'{XcolS(sh)[k]}{rr}', want, k)


_COLS = {CLV: CLc, RY: RYc, DW: DWc, XL: XLc, LY: LYc, FY: FYc, ZJ: ZJc, GZ: GZc, CG: CGc, XS: XSc, KC: KCc, TZ: TZc, FP: FPc, QC: QCc}


def XcolS(sh):
    return _COLS[sh]


def entry(C, E):
    # 基础资料
    C.check(JC, f'A{max(SET.values()) + 1}', E.set_tip, 'set_tip')
    hcv = [E.open, E.remind, E.days, E.rate, E.alloc, E.salv, E.vmonths, E.stock0, E.last_date, E.last_m]
    for i, v in enumerate(hcv):
        C.check(JC, f'{HC}{5 + i}', v, HC_ITEMS[i])
    for a in E.acc:
        rr = ACC0 + a.j - 1
        for k in ('acctype', 'accfirst', 'accok'):
            C.check(JC, f'{JCh[k]}{rr}', a[k], k)
        C.check(JC, f'{ACCc["bal"]}{rr}', a.bal, 'acc bal')
        C.check(JC, f'{ACCc["tip"]}{rr}', a.tip, 'acc tip')
    for c_ in E.cat:
        rr = CAT0 + c_.j - 1
        for k in ('cattype', 'catbk', 'catgrp', 'catmon', 'catfirst', 'catok', 'catvc'):
            C.check(JC, f'{JCh[k]}{rr}', c_[k], k)
        C.check(JC, f'{VCL}{rr}', c_.vcl, 'vcl')
        C.check(JC, f'{CATc["tip"]}{rr}', c_.tip, 'cat tip')
    for i, sh in enumerate(COUNT_SHEETS):
        rn, wn = E.cnt[sh]
        C.check(JC, f'{HC2}{5 + i}', rn, f'red {sh}')
        C.check(JC, f'{HC2}{5 + len(COUNT_SHEETS) + i}', wn, f'warn {sh}')
    # 车辆信息
    def clget(r, k):
        if k.startswith('e') and k[1:].isdigit():
            return r.e[int(k[1:]) - 1]
        return r.get(k, '')
    _rows(C, CLV, E.cl, ['months', 'remind', 'next', 'mdep', 'prem', 'tip', 'ok', 'key', 'first', 'own_i', 'kind_i', 'mv', 'q', 'mode_i',
                         'e1', 'e2', 'e3', 'e4', 'e5', 'e6', 'mind', 'fa', 'acq', 's1', 'cap', 'base', 'n', 'last', 'adj', 'di', 'end',
                         'adjm', 'cumd', 'onet', 'isnew', 'gain', 'cnt'], clget)
    _rows(C, RY, E.ry, ['bk', 'remind', 'tip', 'ok', 'first', 'post_i', 'bk_i', 'v', 'e1', 'e2', 'mind', 'cnt'])
    _rows(C, DW, E.dw, ['tip', 'ok', 'type_i', 'first', 'rate_u', 'frate_u', 'cnt'])
    _rows(C, XL, E.xl, ['tip', 'ok', 'nk', 'f', 'vk', 'way_i', 'cway_i', 'mway_i', 'price_u', 'eprice_u', 'cust_i', 'dup', 'cnt', 'ul'])
    _rows(C, LY, E.ly, ['drv', 'cust', 'goods', 'from', 'to', 'net', 'coef', 'vol', 'way', 'price', 'fee', 'mprice', 'mat', 'eprice', 'efee',
                        'cprice', 'comm', 'tip', 'ok', 'du', 'mi', 'v', 'own', 'd', 'p', 'isin', 'rf', 'rr', 'way_i', 'qty', 'cway_i', 'cqty',
                        'mway_i', 'mqty', 'fnet', 'q', 'cu', 'eu', 'mu', 'ftax', 'mtax', 'sk', 'ske', 'vk', 'err'])
    _rows(C, FY, E.fy, ['drv', 'amt', 'pay', 'ded', 'months', 'tip', 'ok', 'du', 'mi', 'v', 'own', 'd', 'p', 'cat_i', 'grp', 'pay_i', 'ded_i',
                        'q', 'pre', 'n', 's', 'e', 'mamt', 'last', 'costf', 'post', 'sk', 'skd', 'vk', 'err'])
    _rows(C, ZJ, E.zj, ['cat', 'bk', 'bal', 'tip', 'key', 'pkey', 'pbal', 'ok', 'du', 'mi', 'acc_i', 'acc_t', 'cat_i', 'ct', 'grp', 'p', 'd',
                        'v', 'own', 'q', 'ded', 'peer_i', 'bk_u', 'eff', 'net', 'su', 'sk', 'vk', 'err'])
    _rows(C, GZ, E.gz, ['veh', 'base', 'total', 'tip', 'ok', 'du', 'mi', 'd', 'v', 'bk', 'vk', 'err'])
    _rows(C, CG, E.cg, ['net', 'amt', 'tip', 'ok', 'du', 'mi', 'p', 'fp', 'b', 'cost', 'fp_u', 'sk', 'fsk', 'err'])
    _rows(C, XS, E.xs, ['net', 'amt', 'rate', 'tax', 'tip', 'ok', 'du', 'mi', 'p', 'rv', 'sk', 'err'])
    _rows(C, KC, E.kc, ['tip', 'ok', 'du', 'mi'])
    _rows(C, TZ, E.tz, ['bk', 'tip', 'ok', 'du', 'mi', 'typ', 'p', 'd', 'q', 'v', 'bk_u', 'sk', 'qsk', 'vk', 'err'])
    _rows(C, FP, E.fp, ['tip', 'ok', 'du', 'mi', 'p', 'dir_i'])
    _rows(C, QC, E.qc, ['tip', 'ok', 'it'])


def compare(wb, E, R=None, do_entry=True):
    C = Cmp(wb)
    if do_entry:
        entry(C, E)
    if R is not None:
        import tview112b
        tview112b.report(C, E, R)
    return C
