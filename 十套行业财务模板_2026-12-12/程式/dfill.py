"""Writing data rows into the entry book (demo / test data): rows are dicts {key: value} by the layout's column keys."""
import datetime as dt
from layout import *


def put_rows(wb, t, rows, start=0):
    ws = wb[t.sheet]
    for i, row in enumerate(rows):
        r = t.r0 + start + i
        assert r <= t.r1, (t.sheet, 'too many rows', len(rows))
        for k, v in row.items():
            if v is None:
                continue
            ws[f'{t.c[k]}{r}'] = v


def put_settings(wb, **kv):
    ws = wb[JC]
    for k, v in kv.items():
        ws[f'B{SET[k]}'] = v


def xr(x, n=2):
    """Excel / LibreOffice ROUND (15 significant digits, then half away from zero): demo amounts the entry book works out again
    with ROUND(数量*单价,2) must round the same way (Python's round() can differ by 0.01 on x.xx5)"""
    from decimal import Decimal, ROUND_HALF_UP
    if x == 0:
        return 0.0
    return float(Decimal(repr(float(f'{x:.15g}'))).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def put_accounts(wb, accs, cos=None):
    """accs: (name, company index, type, opening, note); the company index points into cos (the book's companies; the CFG's when
    the book has none)"""
    cos = list(cos or COMPANIES)
    ws = wb[JC]
    a = JC_ACC
    for i in range(N_ACC):
        r = JC0 + i
        for k in ('name', 'type', 'open', 'note') + (('co',) if MULTI else ()):
            ws[f'{a[k]}{r}'] = None
    for i, p in enumerate(accs):
        r = JC0 + i
        ws[f'{a["name"]}{r}'] = p[0]
        if MULTI:
            ws[f'{a["co"]}{r}'] = cos[p[1] - 1] if isinstance(p[1], int) else p[1]
        ws[f'{a["type"]}{r}'] = p[2]
        if len(p) > 3 and p[3] is not None:
            ws[f'{a["open"]}{r}'] = p[3]
        if len(p) > 4 and p[4]:
            ws[f'{a["note"]}{r}'] = p[4]


def put_companies(wb, names):
    ws = wb[JC]
    for i in range(8):
        ws[f'{JC_CO[0]}{JC0 + i}'] = names[i] if i < len(names) else None


def put_list(wb, key, values):
    ws = wb[JC]
    c = JC_LST[key]
    for i in range(N_LST):
        ws[f'{c}{JC0 + i}'] = values[i] if i < len(values) else None


def put_categories(wb, cats):
    ws = wb[JC]
    c = JC_CAT
    for i in range(N_CAT):
        r = JC0 + i
        p = cats[i] if i < len(cats) else (None, None, None, None)
        ws[f'{c["name"]}{r}'] = p[0]
        ws[f'{c["type"]}{r}'] = p[1]
        ws[f'{c["pl"]}{r}'] = p[2] or None
        ws[f'{c["note"]}{r}'] = (p[3] or None) if len(p) > 3 else None


def d(y, m, day):
    return dt.date(y, m, day)
