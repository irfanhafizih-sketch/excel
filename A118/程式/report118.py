"""A118 report book: puts every sheet together (build_report). ext=True: the real report book (reads the entry book through
'[1]表'!); ext=False: the merged check book (entry sheets in the same workbook)."""
from openpyxl.workbook.defined_name import DefinedName
from rbase118 import *
import ledger118 as LG
import ledger118b as LB2
import report118a as RA
import report118b as RB
import report118c as RC
import report118d as RD


def build_report(wb, ext=True):
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    LG.M.clear()
    r = R(ext)
    s = {n: wb.create_sheet(n) for n in REPORT_SHEETS}
    LG.sheet_lb(s[LBR], r)
    LG.sheet_mzj(s[MZJ], r)
    LG.sheet_mjs(s[MJS], r)
    LG.sheet_mxb(s[MXB], r)
    LG.sheet_mfp(s[MFP], r)
    LG.sheet_mzd(s[MZD], r)
    LB2.sheet_dd(s[DDG])
    LB2.sheet_md(s[MDG])
    LB2.sheet_gl(s[GLD])
    LB2.sheet_wl(s[WLD])
    LB2.sheet_zh(s[ZHD])
    LB2.sheet_dz(s[DZD])
    RA.sheet_lr(s[LR])
    RA.sheet_zc(s[ZC])
    RA.sheet_sz(s[SZ])
    RA.sheet_sn(s[SN])
    RD.sheet_zr(s[ZR])
    RB.sheet_jy(s[JY])
    RD.sheet_dc(s[DC])
    RD.sheet_dcm(s[DCM])
    RB.sheet_hk(s[HK])
    RB.sheet_ysr(s[YSR])
    RB.sheet_stmt(s[KD], 'kd')
    RB.sheet_yf(s[YF])
    RB.sheet_stmt(s[GDZ], 'gd')
    RB.sheet_wj(s[WJ])
    RC.sheet_gl(s[GL])
    RC.sheet_tc(s[TC])
    RC.sheet_gzh(s[GZH])
    RD.sheet_fp(s[FP])
    RC.sheet_fym(s[FYM])
    RC.sheet_zjh(s[ZJH])
    RC.sheet_kcb(s[KCB])
    RC.sheet_sm(s[SM])
    RA.sheet_home(s[HOME])
    for n in VISIBLE:
        section_jumps(s[n])
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    entry_names = set(wb.defined_names.keys()) if not ext else set()
    low = {k.lower() for k in entry_names}
    for k, v in NAMES.items():
        assert k not in entry_names and k.lower() not in low, ('report name clashes with an entry name', k)
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb
