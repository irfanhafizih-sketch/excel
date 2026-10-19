"""Open a demo report book on its own in LibreOffice, refresh its link to the demo entry book (separate file),
and compare every 示范核对 figure with the merged-copy recalculation."""
import os
import sys
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import load_workbook
from linktest import Office, cell, refresh

report, merged = sys.argv[1], sys.argv[2]
extra = [a.split('!') for a in sys.argv[3:]]
m = load_workbook(merged, data_only=True)
ws = m['示范核对']
rows = [(r, ws[f'A{r}'].value, ws[f'B{r}'].value, ws[f'D{r}'].value) for r in range(5, ws.max_row + 1) if ws[f'B{r}'].value is not None]
o = Office(trusted=[os.path.dirname(os.path.abspath(report))])
d = None
bad = 0
try:
    t0 = time.time()
    d = o.open(report)
    # LibreOffice fills its link cache lazily: recalc, refresh twice, recalc, then read twice and require the same figures
    snap = lambda: [cell(d, '示范核对', f'D{r}') for r, *_ in rows]
    d.calculateAll()
    refresh(o, d)
    refresh(o, d)
    d.calculateAll()
    first = snap()
    refresh(o, d)
    d.calculateAll()
    rounds = 'stable' if snap() == first else 'CHANGED between reads'
    print('report opened + links refreshed in', round(time.time() - t0, 1), 's;', rounds)
    for r, label, old, merged_val in rows:
        live = cell(d, '示范核对', f'D{r}')
        same = isinstance(live, float) and isinstance(merged_val, (int, float)) and abs(live - merged_val) < 0.005
        bad += not same
        tag = 'ok ' if same else 'XX '
        diff = round(live - old, 2) if isinstance(live, float) else None
        print(f'{tag} {label}: 旧表 {old:,.2f} | 新帐套(连动) {live if not isinstance(live, float) else format(live, ",.2f")} | 差 {diff}')
    for sh, ref in extra:
        print(f'    {sh}!{ref} =', cell(d, sh, ref), '| merged:', m[sh][ref].value)
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
print('linked values different from merged copy:', bad)
