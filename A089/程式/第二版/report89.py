"""Build the A089 report book (报表本): the hidden 底稿 and the visible reports. ext=True: the real book (reads the entry book over
the external link '[1]表'!); ext=False: local references (the merged check copy that LibreOffice recalculates)."""
from openpyxl.workbook.defined_name import DefinedName
from rbase89 import *
import ledger89a as LA
import ledger89b as LBb
import ledger89c as LC
import ledger89d as LD
import report89a as RA
import report89b as RB
import report89c as RC


def build_report(wb, ext=True):
    NAMES.clear()
    PRINT.clear()
    CD_NEXT[0] = 1
    r = R(ext)
    sh = {}
    for n in REPORT_SHEETS:
        sh[n] = wb.create_sheet(n)
    for n in HIDDEN:
        sh[n].sheet_state = 'hidden'
    LA.build_lb(sh[LB], r)
    LA.build_jgd(sh[JGD], r)
    LBb.build_xd(sh[XD], r)
    LD.build_xs(sh[PXS], r)
    LC.build_gd(sh[GDD], r)
    LC.build_zd(sh[ZD], r)
    LC.build_qd(sh[QD], r)
    LC.build_gzd(sh[GZD], r)
    LC.build_hbd(sh[HBD], r)
    LC.build_tzd(sh[TZD], r)
    LC.build_fyd(sh[FYD], r)
    LC.build_pdd(sh[PDD], r)
    LC.build_fpd(sh[FPD], r)
    LC.build_rwd(sh[RWD], r)
    LC.build_lsd(sh[LSD], r)
    LD.build_kd(sh[KD], r)
    LD.build_sd(sh[SD], r)
    LD.build_wd(sh[WD], r)
    LD.build_rd(sh[RD], r)
    LD.build_md(sh[MD], r)
    RA.build(sh, r)
    RB.build(sh, r)
    RC.build(sh, r)
    entry_names = set(wb.defined_names.keys()) if not ext else set()
    for name, ref in NAMES.items():
        assert name not in entry_names, ('report name clashes with an entry name', name)
        check_name(name)
        wb.defined_names[name] = DefinedName(name, attr_text=ref)
    for ws in wb.worksheets:
        if ws.title in VISIBLE:
            fit_widths(ws)
    return wb
