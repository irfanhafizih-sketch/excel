"""逐月比：python3 allmonth.py <暂存夹> nice [hard:0 …] [--reuse]。资料里每一个月都选一次，矿山、分析用的币、期间轮流换，整套报表跟独立模型逐格比"""
import os, sys, time
import build, demo, model, tkit
from ekit import *
from linktest import Office
from test import merged, run, caps_of
from lay import *


def main(tmp, kinds, reuse):
    tot = [0, 0]
    for kind in kinds:
        t = time.time(); path = f'{tmp}/{kind.replace(":", "")}/_merged.xlsx'; dat = demo.make(*tkit.kind_(kind))
        if reuse and os.path.exists(path): build.report(False, caps_of(dat, kind))
        else: merged(path, dat, kind)
        m = model.Model(dat); L = tkit.last_day(m); base = tkit.default_sels(m); ym = [(y, k) for y in range(m.start.year, L.year + 1) for k in range(1, 13) if (m.start.year, m.start.month) <= (y, k) <= (L.year, L.month)]
        sels = [{**base[i % 4], '年': y, '月': k, '账从': None, '账到': None, '从': None, '到': None} for i, (y, k) in enumerate(ym)]
        obs = [0] + list(m.obs); cys = [None] + list(m.ccys)[:3]
        def more(i, m, bk):
            ob, cy = obs[i % len(obs)], cys[(i // 2) % len(cys)]; per = ['本月', '本年累计'][i % 2]
            return {('首页', 'J4'): ob or '全部矿山', ('首页', 'J5'): cy or m.bc, ('各矿对比', 'B3'): per, ('产销存', 'B3'): per, ('销售分析', 'B3'): ['本年累计', '本月'][i % 2], ('折算报表', 'B3'): m.ccys[i % 2]}
        keep = tkit.default_sels, model.select; tkit.default_sels, model.select = (lambda m: sels), more; o = Office()
        try:
            doc = o.open(path, False); n, bad = run(doc, dat, f'{kind} 逐月', build.report.bk, m); tot[0] += n; tot[1] += len(bad); doc.close(True)
        finally:
            o.close(); tkit.default_sels, model.select = keep
        print('  ', kind, len(sels), '个月', round(time.time() - t), '秒', flush=True)
    print('合计比了', tot[0], '格，不同', tot[1]); return tot[1]


if __name__ == '__main__':
    a = sys.argv[1:]; sys.exit(main(os.path.abspath(a[0]), [x for x in a[1:] if x[0] != '-'] or ['nice'], '--reuse' in a) > 0)
