"""linkcheck75.py <folder with the three books> <values.pkl from build75> [--change]

Real three-file test in LibreOffice: open the fund book and the report book on their own, let them pull the other
books through their external links, and compare every formula value of the fund book and of the visible report
sheets with what build75 computed on merged copies.
--change: first add a row to the fund book (FBC美元银行 receives 1,000.00 on 2026-06-30) and save it, then check
that the fund book's balance and check column, and the report book's account report, subject balance and month
summary pick it up.
"""
import os
import pickle
import shutil
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from calc75 import read_sheet
from layout75 import ACCT_SHEET, CASH, CASH_SHEET, ENTRY, REPORT
from linktest import Office, cell, refresh
from xml75 import SST, Pkg, edit_cells

NEW_ROW = dict(date=46203, account='FBC美元银行', category='主营业务收入', amount=1000.0, memo='连动测试')


def same(a, b):
    if isinstance(b, float):
        return isinstance(a, float) and abs(a - b) <= 0.005 + 1e-9 * abs(b)
    return (a or '') == (b or '')


def first_empty_row(pkg):
    import re
    x = pkg.sheet_xml(CASH_SHEET)
    used = {int(m.group(1)) for m in re.finditer(r'<c r="A(\d+)"[^>]*?>(?:<v>)', x)}
    return max(r for r in used if r >= 6) + 1


def add_row(path):
    p = Pkg(path)
    sst = SST(p)
    r = first_empty_row(p)
    x = p.sheet_xml(CASH_SHEET)
    x = edit_cells(x, {f'A{r}': dict(num=NEW_ROW['date']), f'B{r}': dict(text=NEW_ROW['account']),
                       f'E{r}': dict(text=NEW_ROW['category']), f'G{r}': dict(text=NEW_ROW['memo']),
                       f'H{r}': dict(num=NEW_ROW['amount'])}, sst)
    p.set_sheet_xml(CASH_SHEET, x)
    sst.save()
    p.save(path)
    return r


def stable_read(o, d, sheets):
    d.calculateAll()
    refresh(o, d)
    refresh(o, d)
    d.calculateAll()
    live = {s: read_sheet(d.Sheets.getByName(s)) for s in sheets}
    for k in range(6):
        refresh(o, d)
        d.calculateAll()
        again = {s: read_sheet(d.Sheets.getByName(s)) for s in sheets}
        if again == live:
            return live, k + 2
        live = again
    return live, None


def compare(live, want, label):
    bad = n = 0
    for s, vals in live.items():
        for k, v in want.get(s, {}).items():
            n += 1
            if not same(vals.get(k, ''), v):
                bad += 1
                if bad <= 15:
                    print('   XX', label, s, k, '| linked:', repr(vals.get(k))[:60], '| merged:', repr(v)[:60])
    print(f'   {label}: {n} formula cells compared, {bad} different')
    return bad


def main(folder, values, change=False):
    vals = pickle.load(open(values, 'rb'))
    work = os.path.join(folder, '_linktest')
    os.makedirs(work, exist_ok=True)
    for f in (ENTRY, CASH, REPORT):
        shutil.copy(os.path.join(folder, f), os.path.join(work, f))
    if change:
        r = add_row(os.path.join(work, CASH))
        print('added row', r, 'to the fund book:', NEW_ROW)
    o = Office(trusted=[work])
    bad = 0
    d = None
    try:
        t0 = time.time()
        d = o.open(os.path.join(work, CASH))
        live, rounds = stable_read(o, d, [ACCT_SHEET, CASH_SHEET])
        print(f'fund book opened + links refreshed in {time.time() - t0:.0f}s (stable after {rounds} reads)')
        if not change:
            bad += compare(live, {s: vals['cash'][s] for s in (ACCT_SHEET, CASH_SHEET)}, 'fund book')
        else:
            acct = live[ACCT_SHEET]
            row = next(k for k in range(5, 25) if cell(d, ACCT_SHEET, f'E{k}') == NEW_ROW['account'])
            print('   资金账户', NEW_ROW['account'], '当前余额', cell(d, ACCT_SHEET, f'K{row}'), cell(d, ACCT_SHEET, f'L{row}'),
                  '| 笔数', cell(d, ACCT_SHEET, 'B5'), '| 检查', cell(d, ACCT_SHEET, 'B7'))
            rr = r
            print('   新行: 币种', cell(d, CASH_SHEET, f'D{rr}'), '折美元', cell(d, CASH_SHEET, f'M{rr}'), '余额', cell(d, CASH_SHEET, f'N{rr}'),
                  '对方科目', cell(d, CASH_SHEET, f'U{rr}'), '核对', repr(cell(d, CASH_SHEET, f'S{rr}')))
        d.close(True)
        d = None
        t0 = time.time()
        d = o.open(os.path.join(work, REPORT))
        visible = [s for s in d.Sheets.ElementNames if d.Sheets.getByName(s).IsVisible]
        live, rounds = stable_read(o, d, visible)
        print(f'report book opened + links refreshed in {time.time() - t0:.0f}s (stable after {rounds} reads)')
        if not change:
            bad += compare(live, {s: vals['report'][s] for s in visible}, 'report book (visible sheets)')
        else:
            for k in range(5, 25):
                if cell(d, '资金账户余额表', f'A{k}') == NEW_ROW['account']:
                    print('   资金账户余额表', [cell(d, '资金账户余额表', f'{c}{k}') for c in 'ABCDEFG'])
            for k in range(7, 460):
                if cell(d, '科目余额表', f'A{k}') == '100211':
                    print('   科目余额表 100211', [cell(d, '科目余额表', f'{c}{k}') for c in 'ABHIP'])
            print('   首页', cell(d, '首页', 'B12'))
            print('   数据校验', cell(d, '数据校验', 'C3'), '|', cell(d, '数据校验', 'C47'))
    finally:
        if d is not None:
            d.close(True)
        o.close()
    return bad


if __name__ == '__main__':
    sys.exit(1 if main(sys.argv[1], sys.argv[2], '--change' in sys.argv) else 0)
