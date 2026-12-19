"""Build the report book (酒店公寓-2_报表本): hidden 列表, 主档镜像, the mirrors of the light entry sheets, the 底稿, then the reports.
build_report(wb, ext, phys, used, demo): ext=True → refers to the entry book as '[1]表'!; ext=False → local refs (the merged check book)."""
from openpyxl.workbook.defined_name import DefinedName
from rbasejd import *
import ledgerjd as L1
import ledgerjd2 as L2
import ledgerjd3 as L3
import reportjd_a as RA
import reportjd_b as RB
import reportjd_c as RC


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
    L2.build_fjd(s[FJD])
    L2.build_ydd(s[YDD])
    L2.build_wld(s[WLD])
    L2.build_zhd(s[ZHD])
    L2.build_kmd(s[KMD])
    L3.build_pzd(s[PZD])
    RA.build_lr(s[LR])
    RA.build_yt(s[YT])
    RA.build_bs(s[BS])
    RA.build_xl(s[XL])
    RB.build_jy(s[JY])
    RB.build_fs(s[FS])
    RB.build_qd(s[QD])
    RB.build_dd(s[DD])
    RB.build_gyz(s[GYZ])
    RB.build_yjt(s[YJT])
    RB.build_wl(s[WL])
    RB.build_zjh(s[ZJH])
    RB.build_fym(s[FYM])
    RB.build_gzh(s[GZH])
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
