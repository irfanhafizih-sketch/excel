"""逐格对数：go <套> test.py <暂存夹> [none few nice hard hard:2 big …] [--reuse]
每一种假资料（demo.make(种类)）合并成一个文件算好，换四组选法，报表每一格跟 model.Model 独立算的比。要 slot。
model.py 可以有：Model（必要）、compare(c, w, m, sel, bk) 比自己的表、entry(c, m) 比自己录入表的公式栏、select(k, m, bk) → {(表, 格): 值} 第 k 组自己的表怎么选"""
import warnings; warnings.filterwarnings("ignore", message="Print area")
import os, sys, time
import build, demo, model, tkit
from dk import write
from ekit import Live, errors, pick
from lay import *
from linktest import Office


def caps_of(dat, kind):
    return dict(CAP) if kind[:3] == 'big' else {k: len(dat['表'][k]) + 25 for k in LEDGERS}


def merged(path, dat, kind):
    os.makedirs(os.path.dirname(path), exist_ok=True); build._merged(path, lambda wb: write(wb, dat), None, {k: len(dat['表'][k]) + 3 for k in LEDGERS}, caps_of(dat, kind))


def run(doc, dat, tag, bk, m=None, only=None, ent=True, show=12):
    """开着的文件换几组选法逐项比；回传 (比了几格, 不同的)"""
    m = m or model.Model(dat); n, bad = 0, []; more = getattr(model, 'select', lambda k, m, bk: {})
    for k, sel in enumerate(tkit.default_sels(m)):
        if only is not None and k not in only:
            continue
        sel['自己'] = more(k, m, bk); pick(doc, {**tkit.cells(sel, bk), **sel['自己']}); c = tkit.check(Live(doc), m, sel, f'{tag}/{k + 1}', bk, getattr(model, 'compare', lambda *a: None)); n += c.n; bad += c.bad
        if ent and k == (only or [0])[0] and LK in doc.Sheets.ElementNames and FY in doc.Sheets.ElementNames:
            e = tkit.Cmp(Live(doc), f'{tag}/录入'); tkit.entry(e, m); hasattr(model, 'entry') and model.entry(e, m); n += e.n; bad += e.bad
    er = errors(doc); bad += [(tag, '错误值', er)] if er else []; print('✓' if not bad else '✗', tag, '比了', n, '格，不同', len(bad), flush=True); [print('   ', *map(str, b), flush=True) for b in bad[:show]]
    return n, bad


if __name__ == '__main__':
    tmp = os.path.abspath(sys.argv[1]); a = [x for x in sys.argv[2:] if x[0] != '-'] or ['none', 'few', 'nice', 'hard']; tot = [0, 0]
    for kind in a:
        t = time.time(); path = f'{tmp}/{kind}/_merged.xlsx'; dat = demo.make(*tkit.kind_(kind))
        if '--reuse' in sys.argv and os.path.exists(path):
            build.report(False, caps_of(dat, kind))
        else:
            merged(path, dat, kind)
        o = Office()
        try:
            doc = o.open(path, False); n, bad = run(doc, dat, kind, build.report.bk); tot[0] += n; tot[1] += len(bad); doc.close(True)
        finally:
            o.close()
        print('  ', kind, {k: len(v) for k, v in dat['表'].items()}, round(time.time() - t), '秒', flush=True)
    print('合计比了', tot[0], '格，不同', tot[1]); sys.exit(tot[1] > 0)
