"""Write a "book" (dict of settings and rows) into the entry book built by entryjd.build_entry (酒店公寓).
book keys: set {name, open, alloc, ratio, days, asof}, accounts [(name, type, open, note)], classes [(name, n, res, to, seg)],
categories [(name, type, seg, pl, cf, note)] (None = the presets), rooms / units / employees / opening: lists of dicts {key: value}
(units replaces the preset 散客 rows too), and the light sheets zj zs gy zc fy wt gz sg: lists of dicts {key: value} (a value for a
calculated key types over its default formula). A row dict may be None: an empty row (formulas only)."""
from layoutjd import *
import presetsjd as P

SHEET_OF = {'zj': ZJ, 'zs': ZS, 'gy': GY, 'zc': ZC, 'fy': FY, 'wt': WT, 'gz': GZ, 'sg': SG}


def sizes(book):
    return {SHEET_OF[k]: len(book.get(k) or []) for k in SHEET_OF}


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
    for i, row in enumerate(book.get('classes') or []):
        r = CL0 + i
        for k, v in zip(('name', 'n', 'res', 'to', 'seg'), row):
            if k != 'name':
                jc[f'{CLc[k]}{r}'] = v
    if book.get('categories') is not None:
        ws = wb[LB]
        for r in range(R0, CAT1 + 1):
            for k in LB_INPUT:
                ws[f'{LBc[k]}{r}'] = None
        for i, row in enumerate(book['categories']):
            for k, v in zip(('name', 'type', 'seg', 'pl', 'cf', 'note'), row):
                ws[f'{LBc[k]}{R0 + i}'] = v
    for key, sheet, cmap in (('rooms', FJ, FJc), ('units', DW, DWc), ('employees', YG, YGc), ('opening', QC, QCc)):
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
