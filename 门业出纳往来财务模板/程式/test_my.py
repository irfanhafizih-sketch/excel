"""usage: test_my.py <她的 资金台帐.xlsx> <暂存夹> [demo|hard|past|total|supplier|big ...]  不写就全跑（同时跑，约一分钟）"""
import datetime as dt, os, sys, time
here = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, here)
from openpyxl import load_workbook
import build_my, check_my, demo_my
from lay_my import *
SMALL = {LS: 700, XS: 400, RK: 500}


def getter(path):
    wb = load_workbook(path, data_only=True); K = {}
    def get(s, r, c):
        if s not in K:
            K[s] = [row for row in wb[s].iter_rows(values_only=True)]
        g = K[s]
        return g[r - 1][c - 1] if r <= len(g) and c <= len(g[r - 1]) else None
    return get


CASES = {'demo': dict(), 'hard': dict(hard=1), 'past': dict(hard=1, ym=(2026, 11)), 'total': dict(hard=1, mode='总金额', style=lambda i: i % 5, ym=(None, None)), 'supplier': dict(hard=1, ym=(2026, 12), stmt=('供应商', '冠')),
         'big': dict(last=dt.date(2027, 12, 31), per=(27, 25, 60), caps=CAP)}


def run(src, tmp, name):
    t = time.time(); c = CASES[name]
    dat = demo_my.make(hard=bool(c.get('hard')), **{k: c[k] for k in ('last', 'per') if k in c})
    dat['模式'] = c.get('mode', dat['模式']); ym = c.get('ym', (None, None)); stmt = c.get('stmt', ('客户', '恒信工程'))
    def pick(wb):
        wb['首页']['C4'].value, wb['首页']['C5'].value = ym; wb['对账单']['B3'].value, wb['对账单']['B4'].value = stmt
    m = os.path.join(tmp, f'{name}.xlsx')
    laid = {LS: len(dat['流水']) + 5, XS: len(dat['销售']) + 5, RK: len(dat['入库']) + 5}
    build_my._merged(m, src, lambda wb: demo_my.write(wb, dat, c.get('style', lambda i: 0)), pick, laid, c.get('caps', SMALL))
    r = check_my.compare(getter(m), dat, *ym, stmt=stmt)
    print(f'{name}: 流水 {len(dat["流水"])}、销售 {len(dat["销售"])}、入库 {len(dat["入库"])} 行；{r.n:,} 项，{len(r.bad)} 项不一样，{round(time.time() - t)} 秒', *r.bad[:12], sep='\n   ', flush=True)
    if r.bad:
        raise SystemExit(1)


if __name__ == '__main__':
    src, tmp = sys.argv[1:3]
    os.makedirs(tmp, exist_ok=True)
    build_my.together(*[(run, src, tmp, n) for n in (sys.argv[3:] or list(CASES))])
