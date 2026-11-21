"""linkcheck92.py <放两本的资料夹> [--change]

真的两个檔分开开（LibreOffice）：只开 A092-2_账户明细，更新链接（读到两次一样、至少三次），首页、_账户、_流水、每张明细
第 1～3 行每一格跟檔里存的值（build92 照公式算的）比，再数所有表显示错误值的公式格（明细第 5 行以下是 FILTER 的结果，
这里的 LibreOffice 24.2 没有 FILTER，不算）。
--change：先把资金日报表【数据录入】第一笔的收入改大 1000（另存一份到暂存资料夹），再开明细本，看首页、那个账户的明细跟着变。"""
import datetime as dt
import os
import shutil
import sys
import tempfile
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from openpyxl import load_workbook

import book2_92
from layout92 import *
from linktest import Office, refresh

EPOCH = dt.datetime(1899, 12, 30)


def norm(v):
    if isinstance(v, dt.datetime):
        return (v - EPOCH).total_seconds() / 86400
    if isinstance(v, bool):
        return int(v)
    return '' if v is None else v


def same(a, b):
    if isinstance(b, (int, float)):
        return isinstance(a, (int, float)) and abs(a - b) < 0.005
    return (a or '') == (b or '')


def main():
    folder = sys.argv[1]
    change = '--change' in sys.argv
    if change:
        tmp = tempfile.mkdtemp(prefix='lc92_')
        for f in (BOOK1, BOOK2):
            shutil.copy(os.path.join(folder, f), tmp)
        wb = load_workbook(os.path.join(tmp, BOOK1))
        ws = wb['数据录入']
        r = next(r for r in range(R1, R2 + 1) if ws[f'D{r}'].value and isinstance(ws[f'G{r}'].value, (int, float)))
        acc, old = ws[f'D{r}'].value, ws[f'G{r}'].value
        ws[f'G{r}'] = old + 1000
        wb.save(os.path.join(tmp, BOOK1))
        print('changed', BOOK1, f'数据录入!G{r}', acc, old, '->', old + 1000)
        folder = tmp
    want = load_workbook(os.path.join(folder, BOOK2), data_only=True)
    sheets = [s for s in want.sheetnames]
    o = Office(trusted=[os.path.abspath(folder)])
    bad = 0
    try:
        t0 = time.time()
        d = o.open(os.path.join(folder, BOOK2))
        plan = {}
        for s in sheets:
            ws = want[s]
            if s == book2_92.MFLOW:
                rng = f'A{R1}:{book2_92.LASTC}{R2}'
                r0, c0 = R1, 1
            elif s == book2_92.MACC:
                rng, r0, c0 = f'A{ACC1}:L{ACC2}', ACC1, 1
            elif s == book2_92.HOME:
                rng, r0, c0 = f'A{ACC1}:K{ACC2 + 1}', ACC1, 1
            else:
                rng, r0, c0 = 'A1:O3', 1, 1
            plan[s] = (rng, r0, c0)

        def snap():
            out = {}
            for s, (rng, r0, c0) in plan.items():
                out[s] = d.Sheets.getByName(s).getCellRangeByName(rng).getDataArray()
            return out
        d.calculateAll()
        refresh(o, d)
        refresh(o, d)
        d.calculateAll()
        live, rounds, stable = snap(), 1, False
        while rounds < 8:
            refresh(o, d)
            d.calculateAll()
            again = snap()
            rounds += 1
            stable = again == live
            live = again
            if stable and rounds >= 3:
                break
        print(BOOK2, 'opened + links refreshed in', round(time.time() - t0, 1), 's;', f'stable after {rounds} reads' if stable else 'still CHANGING')
        n = nz = nb = 0
        for s, (rng, r0, c0) in plan.items():
            arr = live[s]
            ws = want[s]
            for i, row in enumerate(arr):
                for j, lv in enumerate(row):
                    r, c = r0 + i, c0 + j
                    if s not in (book2_92.MFLOW, book2_92.MACC, book2_92.HOME) and (r, c) in ((1, 1), (1, 2), (3, 15)):
                        continue                              # 「← 返回首页」是文字；O3 核对要加 FILTER 的结果（这里的 LibreOffice 没有 FILTER）
                    wv = norm(ws.cell(r, c).value)
                    if change and s not in (book2_92.MFLOW,):
                        pass
                    n += 1
                    nz += isinstance(wv, (int, float)) and abs(wv) > 0.005
                    if not same(lv, wv):
                        nb += 1
                        if nb <= 25:
                            print('  XX', s, ws.cell(r, c).coordinate, '| linked:', repr(lv)[:60], '| saved:', repr(wv)[:60])
        print(f'  compared {n} cells ({nz} numbers not zero); different from the saved values: {nb}')
        errs = []
        for k in range(d.Sheets.Count):
            sh = d.Sheets.getByIndex(k)
            q = sh.queryFormulaCells(4)
            for a in q.getRangeAddresses():
                if sh.Name not in (book2_92.HOME, book2_92.MACC, book2_92.MFLOW) and a.StartRow >= 4:
                    continue                                  # 明细第 5 行起：FILTER（这里的 LibreOffice 没有）
                errs.append(f'{sh.Name}!R{a.StartRow + 1}C{a.StartColumn + 1}')
        print('  formula cells showing an error (FILTER area left out):', len(errs), errs[:10])
        bad = (0 if change else nb) + len(errs)
        if change:
            print('  (--change: the differences above are the cells that followed the change)')
        d.close(True)
    finally:
        o.close()
    print('linkcheck:', 'ALL SAME' if not bad else f'{bad} problems')
    sys.exit(1 if bad else 0)


if __name__ == '__main__':
    main()
