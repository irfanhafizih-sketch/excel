"""Assemble the A091 report book (book 3) into a workbook (alone with ext links, or into the merged check copy)."""
from rbase91 import *
import rbase91 as RB
import report91a as A
import report91b as B
import report91c as C

REPORT_ORDER = [HOME, PLS, BSS, KHL, YSZ, KDZ, YFZ, GDZ, YFG, FPG, ZJR, FYM, SJJ, JZ, BSM] + REPORT_HIDDEN


def build_report(wb, merged):
    RB.CTX[0] = Ctx(3, merged)
    ws = {}
    for name in REPORT_ORDER:
        ws[name] = wb.create_sheet(name)
    RB.build_rlb(ws[RLB])
    RB.build_wd(ws[WD])
    RB.build_md(ws[MD])
    A.build_pl(ws[PLS])
    A.build_bs(ws[BSS])
    A.build_khl(ws[KHL])
    B.build_ysz(ws[YSZ])
    B.build_yfz(ws[YFZ])
    B.build_kdz(ws[KDZ])
    B.build_gdz(ws[GDZ])
    C.build_yfg(ws[YFG])
    C.build_fpg(ws[FPG])
    C.build_zjr(ws[ZJR])
    C.build_fym(ws[FYM])
    C.build_sjj(ws[SJJ])
    C.build_jz(ws[JZ])
    C.build_bsm(ws[BSM])
    A.build_home(ws[HOME])
    for name in REPORT_HIDDEN:
        ws[name].sheet_state = 'hidden'
    return ws
