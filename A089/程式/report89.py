"""Build the A089 report book (报表本, 第四版): the mirrors and hidden 底稿, then the visible reports. ext=True: the real book (reads
the entry book over the external link '[1]表'!); ext=False: local references (the merged check copy LibreOffice recalculates)."""
from openpyxl.workbook.defined_name import DefinedName
from rbase89 import *
import ledger89a as LA
import ledger89b as LBb
import ledger89c as LC
import report89a as RA
import report89b as RB
import report89c as RC


def build_report(wb, ext=True):
    NAMES.clear()
    PRINT.clear()
    M.clear()
    MROWS.clear()
    ROWS.clear()
    r = R(ext)
    sh = {}
    for n in REPORT_SHEETS:
        sh[n] = wb.create_sheet(n)
    for n in HIDDEN + SHOWN_HIDDEN:
        sh[n].sheet_state = 'hidden'
    LA.build_lb(sh[LB], r, HOME)
    LA.build_qd(sh[QD], r)
    LBb.build_xm(sh[MIRROR[XS]], r)
    LBb.build_gm(sh[MIRROR[GJ]], r)
    LBb.build_zm(sh[MIRROR[ZJ]], r)
    LBb.build_hm(sh[MIRROR[HB]], r)
    LBb.build_wm(sh[MIRROR[GZ]], r)
    LBb.build_tm(sh[MIRROR[TZ]], r)
    LC.build_kd(sh[KD], r)
    LC.build_sd(sh[SD], r)
    LC.build_md(sh[MD], r)
    RA.build(sh, r)
    RB.build(sh, r)
    RC.build(sh, r)
    entry_names = {n.lower() for n in wb.defined_names.keys()} if not ext else set()
    for name, ref in NAMES.items():
        assert name.lower() not in entry_names, ('report name clashes with an entry name', name)
        check_name(name)
        wb.defined_names[name] = DefinedName(name, attr_text=ref)
    for ws in wb.worksheets:
        if ws.title in REPORT_SHEETS:
            cf_first(ws)
    return wb
