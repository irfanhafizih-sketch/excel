"""build75.py <her entry book> <her report book> <output folder>

Makes the three books from her two:
  A075-1_录入本     her entry book without the cash sheet and the account table
  A075-3_资金台帐   the cash sheet (her rows) + 资金账户 (five accounts) + the lists it reads from the entry book
  A075-2_报表本     her report book reading the cash sheet and accounts from the fund book
In all three every range built with INDEX is rewritten as a plain range and the "calculate always" flags are gone
(that is what made WPS recalculate everything on every edit). Values are computed with LibreOffice on merged copies
(each external reference pointed at a local copy of the other book's values) and written into the books, and the
external-link caches are filled, so each book opens showing the right numbers even before its links are updated.
Writes values.pkl (every computed value) into the output folder for check75.py.
"""
import os
import pickle
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import extlink75
from calc75 import LO, merge_external, read_sheet
from cash75 import make_cash
from entry75 import build_entry
from inject75 import inject
from layout75 import CASH, ENTRY, REPORT
from report75 import build_report
from xml75 import Pkg


def log(*a):
    print(time.strftime('%H:%M:%S'), *a, flush=True)


def all_values(doc):
    """{sheet: {(r, c): value}} of every non-empty cell, and of the formula cells alone"""
    allv, fv = {}, {}
    for sh in doc.Sheets.ElementNames:
        s = doc.Sheets.getByName(sh)
        allv[sh] = read_sheet(s, formulas_only=False)
        fv[sh] = read_sheet(s)
        for k, v in fv[sh].items():           # errors and "" results as computed
            if v != '':
                allv[sh][k] = v
    return allv, fv


def main(entry_in, report_in, out):
    os.makedirs(out, exist_ok=True)
    work = os.path.join(out, '_work')
    os.makedirs(work, exist_ok=True)
    log('entry book')
    entry, st_e = build_entry(entry_in)
    log('  ', st_e)
    log('fund book')
    cash, accts, renamed, st_c = make_cash(entry_in)
    log('  ', st_c, 'renamed rows', renamed)
    log('report book')
    report, st_r = build_report(report_in)
    log('  ', st_r)
    entry.save(os.path.join(work, ENTRY))
    cash.save(os.path.join(work, CASH))
    report.save(os.path.join(work, REPORT))

    lo = LO()
    try:
        log('LibreOffice: entry book')
        doc, _ = lo.open(os.path.join(work, ENTRY))
        doc.calculateAll()
        e_all, e_f = all_values(doc)
        e_sheets = list(doc.Sheets.ElementNames)
        doc.close(True)
        log('LibreOffice: fund book (entry values merged in)')
        m = Pkg(os.path.join(work, CASH))
        merge_external(m, {1: e_all})
        m.save(os.path.join(work, 'merged_cash.xlsx'))
        doc, _ = lo.open(os.path.join(work, 'merged_cash.xlsx'))
        doc.calculateAll()
        c_all, c_f = all_values(doc)
        doc.close(True)
        c_sheets = list(cash.sheets)
        c_all = {k: v for k, v in c_all.items() if k in c_sheets}
        c_f = {k: v for k, v in c_f.items() if k in c_sheets}
        log('LibreOffice: report book (both merged in)')
        m = Pkg(os.path.join(work, REPORT))
        merge_external(m, {1: e_all, 2: c_all})
        m.save(os.path.join(work, 'merged_report.xlsx'))
        t0 = time.time()
        doc, t_load = lo.open(os.path.join(work, 'merged_report.xlsx'))
        doc.calculateAll()
        log(f'   load {t_load:.0f}s, recalculation {time.time() - t0 - t_load:.0f}s')
        r_f = {}
        for sh in doc.Sheets.ElementNames:
            if sh in report.sheets:
                r_f[sh] = read_sheet(doc.Sheets.getByName(sh))
        doc.close(True)
    finally:
        lo.close()

    log('values into the books, link caches')
    st = inject(entry, e_f)
    log('   entry', sum(a for a, b in st.values()), 'formulas,', sum(b for a, b in st.values()), 'filled')
    st = inject(cash, c_f)
    log('   fund ', sum(a for a, b in st.values()), 'formulas,', sum(b for a, b in st.values()), 'filled')
    extlink75.write_cache(cash, 1, e_sheets, e_all, extlink75.referenced(cash, 1))
    st = inject(report, r_f)
    log('   report', sum(a for a, b in st.values()), 'formulas,', sum(b for a, b in st.values()), 'filled')
    extlink75.write_cache(report, 1, e_sheets, e_all, extlink75.referenced(report, 1))
    extlink75.write_cache(report, 2, c_sheets, c_all, extlink75.referenced(report, 2))
    entry.save(os.path.join(out, ENTRY))
    cash.save(os.path.join(out, CASH))
    report.save(os.path.join(out, REPORT))
    pickle.dump(dict(entry=e_f, entry_all=e_all, cash=c_f, cash_all=c_all, report=r_f, accounts=accts,
                     renamed=renamed), open(os.path.join(out, '_work', 'values.pkl'), 'wb'))
    for f in (ENTRY, CASH, REPORT):
        log(f'   {f}: {os.path.getsize(os.path.join(out, f)) / 1e6:.1f} MB')
    log('done')


if __name__ == '__main__':
    main(*sys.argv[1:4])
