"""报表本: all sheets. build_report(wb, ext): ext=True writes '[1]表名'! (the entry book as external link 1), ext=False points at the
same sheets in this book (the merged copy that LibreOffice recalculates for checking)."""
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout_wd import *
from rbase_wd import *
import rbase_wd as RB
import ledger_wd as LD
import report_wd_a as RA
import report_wd_b as RBB
import report_wd_c as RC
import guide_wd as G


def build_report(wb, ext, entry_names=None):
    """add the report sheets to wb (an empty workbook, or the entry book itself when ext=False)"""
    RB.NAMES.clear()
    RB.ROWS.clear()
    RB.PRINT.clear()
    r = R(ext)
    first_new = len(wb.sheetnames)
    ws = {s: wb.create_sheet(s) for s in VISIBLE}
    hidden = LD.build_ledgers(wb, r)
    LD.stmt_extras(hidden)
    RA.build_lr(ws[LR])
    RA.build_zcb(ws[ZCB])
    RA.build_dpl(ws[DPL], True)
    RA.build_dpl(ws[PPL], False)
    RA.build_jcl(ws[JCL])
    RBB.build_ddm(ws[DDM])
    RBB.build_kys(ws[KYS])
    RBB.build_kdz(ws[KDZ])
    RBB.build_gbt(ws[GBT])
    RC.build_kcz(ws[KCZ])
    RC.build_gyw(ws[GYW])
    RC.build_gdz(ws[GDZ])
    RC.build_fyh(ws[FYH])
    RC.build_zjh(ws[ZJH])
    RC.build_jyf(ws[JYF])
    RC.build_jz(ws[JZ])
    RC.build_sm(ws[SM])
    RC.build_home(ws[HOME], r)
    for s in VISIBLE:
        cf_first(ws[s])
    if entry_names:
        clash = set(n.lower() for n in entry_names) & set(n.lower() for n in RB.NAMES)
        assert not clash, ('报表本的名称跟录入本的一样', sorted(clash))
    for name, ref in RB.NAMES.items():
        wb.defined_names[name] = DefinedName(name, attr_text=ref)
    wb.active = first_new
    return ws, hidden
