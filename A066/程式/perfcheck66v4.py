"""perfcheck66v4.py <有 perf 的驗算檔> <--noperf 的驗算檔>: the performance rewrite (r66v4.perf) must change no
value. Opens each recalculated copy in LibreOffice, sets the same yellow cells (three settings: as uploaded, a
second period with 全部 types / another person / 年报, a third with 分包 / 自定义), recalculates and compares every
cell of every sheet (the new key columns of _收 AY:BH, _付 V:W, _考 BX:BZ left out)."""
import datetime
import os
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from linktest import Office

SKIP = {'_收': set(range(50, 60)), '_付': {21, 22}, '_考': {75, 76, 77}}   # 0-based columns: AY..BH, V..W, BX..BZ


def serial(y, m, d):
    return float((datetime.date(y, m, d) - datetime.date(1899, 12, 30)).days)


VARIANTS = [
    ('原样', {}),
    ('全部类型、张滨、年报', {('应付账款', 'M3'): '', ('应付账款', 'C3'): serial(2026, 6, 30), ('应付账款', 'H3'): serial(2026, 1, 1),
                       ('个人往来', 'B3'): '张滨', ('个人往来', 'D3'): serial(2025, 1, 1), ('个人往来', 'F3'): serial(2026, 6, 30),
                       ('资金报表', 'B3'): '年报', ('资金报表', 'D3'): serial(2025, 12, 31),
                       ('工资汇总', 'C3'): serial(2025, 1, 1), ('工资汇总', 'C4'): serial(2026, 6, 30), ('工资汇总', 'L3'): '张',
                       ('工资表', 'C3'): serial(2026, 6, 15), ('发票统计', 'B3'): serial(2025, 1, 1), ('发票统计', 'B4'): serial(2025, 12, 31),
                       ('应付对账', 'B3'): '', ('应收账款', 'C3'): serial(2026, 6, 30), ('首页', 'F4'): serial(2026, 6, 30)}),
    ('分包、自定义', {('应付账款', 'M3'): '分包', ('资金报表', 'B3'): '自定义', ('资金报表', 'F3'): serial(2026, 3, 1),
                  ('资金报表', 'H3'): serial(2026, 5, 31), ('个人往来', 'B3'): '', ('用工成本表', 'C3'): serial(2025, 6, 1),
                  ('用工成本表', 'G3'): serial(2026, 3, 1)}),
]


def snapshot(d):
    out = {}
    for name in d.Sheets.ElementNames:
        sh = d.Sheets.getByName(name)
        cur = sh.createCursor()
        cur.gotoEndOfUsedArea(False)
        addr = cur.getRangeAddress()
        rng = sh.getCellRangeByPosition(0, 0, addr.EndColumn, addr.EndRow)
        out[name] = rng.getDataArray()
    return out


def run(path, o):
    d = o.open(path, update=False)
    res = []
    for tag, sets in VARIANTS:
        for (sh, ref), v in sets.items():
            c = d.Sheets.getByName(sh).getCellRangeByName(ref)
            if isinstance(v, str):
                c.setString(v)
            else:
                c.setValue(v)
        t = time.time()
        d.calculateAll()
        print(f'  {os.path.basename(path)} {tag}: calculateAll {time.time() - t:.1f}s', flush=True)
        res.append(snapshot(d))
    d.close(True)
    return res


def same(x, y):
    if x == y:
        return True
    if isinstance(x, float) and isinstance(y, float):
        return abs(x - y) <= 1e-6 * max(1.0, abs(x))
    return False


def main(a, b):
    o = Office(trusted=list({os.path.dirname(os.path.abspath(p)) for p in (a, b)}))
    A, B = run(os.path.abspath(a), o), run(os.path.abspath(b), o)
    o.close()
    total = 0
    for (tag, _), sa, sb in zip(VARIANTS, A, B):
        n = 0
        for name in sa:
            ra, rb = sa[name], sb[name]
            for r in range(max(len(ra), len(rb))):
                xa = ra[r] if r < len(ra) else ()
                xb = rb[r] if r < len(rb) else ()
                for c in range(max(len(xa), len(xb))):
                    if c in SKIP.get(name, ()):
                        continue
                    x = xa[c] if c < len(xa) else ''
                    y = xb[c] if c < len(xb) else ''
                    if not same(x, y):
                        n += 1
                        if n <= 10:
                            print(f'  ✗ {tag} {name}!R{r + 1}C{c + 1}: {x!r} | {y!r}')
        print(f'{tag}: {sum(len(v) for v in sa.values())} rows compared, {n} differences', flush=True)
        total += n
    print('ALL SAME' if total == 0 else f'DIFFERENCES {total}')
    return total == 0


if __name__ == '__main__':
    sys.exit(0 if main(sys.argv[1], sys.argv[2]) else 1)
