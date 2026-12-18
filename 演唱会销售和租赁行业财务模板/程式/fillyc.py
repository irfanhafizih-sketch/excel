"""Write a "book" (dict of settings and rows) into the entry book built by entryyc.build_entry.
book keys: set {name, open, alloc, ratio, days}, accounts [(name, type, open, note)], commission {base, mode, rate, tiers},
classes [(name, n, res, to, seg)], categories [(name, type, seg, pl, cf, note)] (None = the presets), products [dict], units [dict],
employees [dict], opening [dict], and the light sheets zj xs zl cg tz zc fy wt gz sg: lists of dicts {key: value} (a value for a
calculated key types over its default formula). A row dict may be None: an empty row (formulas only)."""
import datetime as dt
from layoutyc import *
import presetsyc as P

SHEET_OF = {'zj': ZJ, 'xs': XS, 'zl': ZL, 'cg': CG, 'tz': TZ, 'zc': ZC, 'fy': FY, 'wt': WT, 'gz': GZ, 'sg': SG}


def sizes(book):
    return {SHEET_OF[k]: len(book.get(k) or []) for k in SHEET_OF}


def _put(ws, col_, r, v):
    ws[f'{col_}{r}'] = v


def fill(wb, book):
    jc = wb[JC]
    s_ = book.get('set') or {}
    for k, row in SET.items():
        if k in s_:
            jc[f'B{row}'] = s_[k]
    if 'accounts' in book:
        for r in range(ACC0, ACC1 + 1):
            for k in ('name', 'type', 'open', 'note'):
                jc[f'{ACCc[k]}{r}'] = None
        for i, (n_, t_, o_, note_) in enumerate(book['accounts']):
            r = ACC0 + i
            jc[f'{ACCc["name"]}{r}'] = n_
            jc[f'{ACCc["type"]}{r}'] = t_
            jc[f'{ACCc["open"]}{r}'] = o_
            jc[f'{ACCc["note"]}{r}'] = note_
    cm = book.get('commission')
    if cm:
        for j, s in enumerate(('s', 'r')):
            col_ = CMc[s]
            jc[f'{col_}{CM_ROWS["base"]}'] = cm['base'][j]
            jc[f'{col_}{CM_ROWS["mode"]}'] = cm['mode'][j]
            jc[f'{col_}{CM_ROWS["rate"]}'] = cm['rate'][j]
            for i in range(1, N_TIER + 1):
                t = cm['tiers'][j][i - 1] if i - 1 < len(cm['tiers'][j]) else (None, None)
                jc[f'{col_}{CM_ROWS[f"t{i}"]}'] = t[0]
                jc[f'{col_}{CM_ROWS[f"r{i}"]}'] = t[1]
    for i, row in enumerate(book.get('classes') or []):
        r = CL0 + i
        for k, v in zip(('name', 'n', 'res', 'to', 'seg'), row):
            if k != 'name':
                jc[f'{CLc[k]}{r}'] = v
    if book.get('categories') is not None:
        ws = wb[LB]
        for r in range(R0, CAT1 + 1):
            for k in ('name', 'type', 'seg', 'pl', 'cf', 'note'):
                ws[f'{LBc[k]}{r}'] = None
        for i, row in enumerate(book['categories']):
            for k, v in zip(('name', 'type', 'seg', 'pl', 'cf', 'note'), row):
                ws[f'{LBc[k]}{R0 + i}'] = v
    for key, sheet, cmap in (('products', SP, SPc), ('units', DW, DWc), ('employees', YG, YGc), ('opening', QC, QCc)):
        rows = book.get(key)
        if rows is None:
            continue
        ws = wb[sheet]
        if key == 'units':
            for r in range(R0, R0 + len(P.UNITS)):
                for k in ('name', 'type', 'note'):
                    ws[f'{cmap[k]}{r}'] = None
        for i, row in enumerate(rows):
            for k, v in row.items():
                ws[f'{cmap[k]}{R0 + i}'] = v
    for key, sheet in SHEET_OF.items():
        rows = book.get(key) or []
        ws = wb[sheet]
        cmap = SPECS[sheet][1]
        for i, row in enumerate(rows):
            if not row:
                continue
            for k, v in row.items():
                ws[f'{cmap[k]}{R0 + i}'] = v
