"""A 'book' = every input of the entry book as plain Python (settings, masters, rows by sheet). fill_book() writes it into the entry
workbook; tmodel.Model() works it out independently. The demo modules return one from book(); the tests add bad rows to it."""
from dfill import *


def fill_book(wb, b):
    s = dict(b['settings'])
    put_settings(wb, **s)
    if MULTI and b.get('companies'):
        put_companies(wb, b['companies'])
    put_accounts(wb, b['accounts'], b.get('companies'))
    put_categories(wb, b['categories'])
    for k, vals in b.get('lists', {}).items():
        put_list(wb, k, vals)
    put_rows(wb, DW_T, b['units'])
    if HAS_INV:
        put_rows(wb, SP_T, b['items'])
    if QUOTE:
        put_rows(wb, BJ_T, b['rows'].get('bj', []))
    if HAS_PROJ:
        put_rows(wb, PJ_T, b.get('projects', []))
    tables = {'zj': ZJ_T, 'fy': FY_T, 'tz': TZ_T, 'fp': FP_T, 'qc': QC_T}
    if HAS_FA:
        tables['zc'] = ZC_T
    if HAS_INV:
        tables.update(xs=XS_T, cg=CG_T, kt=KT_T)
    if HAS_PROD:
        tables['sc'] = SC_T
    if HAS_SVC:
        tables['sv'] = SV_T
    if HAS_STORE:
        tables['st'] = ST_T
    for k, t in tables.items():
        rows = b['rows'].get(k, [])
        assert len(rows) <= t.n, (k, len(rows), t.n)
        put_rows(wb, t, rows)
