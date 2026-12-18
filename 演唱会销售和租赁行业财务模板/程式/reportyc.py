"""Build the report book (演唱会-2_报表本): hidden 列表, 主档镜像, the mirrors of the light entry sheets, the 底稿, then the reports.
build_report(wb, ext, phys, used, demo): ext=True → refers to the entry book as '[1]表'!; ext=False → local refs (the merged check book)."""
from openpyxl.workbook.defined_name import DefinedName
from rbaseyc import *
import ledgeryc as L1
import ledgeryc2 as L2
import ledgeryc3 as L3
import reportyc_a as RA
import reportyc_b as RB
import reportyc_c as RC


def build_report(wb, ext, phys=None, used=None, demo=False):
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    L1.M.clear()
    L1.MROWS.clear()
    L3.COLS.clear()
    r = R(ext)
    s = {n: wb.create_sheet(n) for n in REPORT_SHEETS}
    L1.sheet_lb(s[LBR], r)
    L1.sheet_mzd(s[MZD], r)
    for sh in LIGHT:
        L1.MIRROR_BUILD[sh](s[MIRROR[sh]], r)
    L2.build_chd(s[CHD])
    L2.build_ygd(s[YGD])
    L2.build_ydd(s[YDD])
    L2.build_wld(s[WLD])
    L2.build_zhd(s[ZHD])
    L2.build_kmd(s[KMD])
    L3.build_pzd(s[PZD])
    RA.build_lr(s[LR])
    RA.build_bk(s[BK])
    RA.build_bs(s[BS])
    RA.build_xl(s[XL])
    RA.build_bl(s[BL])
    RB.build_jy(s[JY])
    RB.build_yj(s[YJ])
    RB.build_gzh(s[GZH])
    RB.build_jxc(s[JXC])
    RB.build_zlh(s[ZLH])
    RB.build_wl(s[WL])
    RB.build_zjh(s[ZJH])
    RB.build_fym(s[FYM])
    RC.build_kmb(s[KMB])
    RC.build_pzl(s[PZL])
    RC.build_pz(s[PZ])
    RC.build_sm(s[SM], phys or {}, used or {}, demo)
    RA.build_home(s[HOME], r, demo)
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    existing = {k.lower() for k in wb.defined_names.keys()}
    for name, ref in NAMES.items():
        assert name.lower() not in existing, ('报表本的名称跟录入本的一样', name)
        wb.defined_names[name] = DefinedName(name, attr_text=ref)
    for n in VISIBLE:
        cf_first(s[n])
    wb.active = wb.sheetnames.index(HOME)
    return wb
