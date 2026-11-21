"""Assemble the sheets of book 1 (进销存) and book 2 (资金台帐) into a workbook (alone, or into the merged check copy)."""
from base91 import *
import jxc91a as A
import jxc91b as B
import jxc91c as C
import zj91 as Z
import guide91 as G


def build_jxc(wb, merged):
    ctx = Ctx(1, merged)
    ws = {}
    for name in JXC_ORDER:
        ws[name] = wb.create_sheet(name)
    G.guide_jxc(ws[GD])
    A.build_jc(ws[JC])
    A.build_gy(ws[GY])
    A.build_wl(ws[WL])
    A.build_qk(ws[QK])
    A.build_rk(ws[RK])
    A.build_fh(ws[FH])
    A.build_ck(ws[CK], ctx)
    A.build_xg(ws[XG], ctx)
    B.build_lb(ws[LB])
    B.build_rkj(ws[RKJ])
    B.build_kcj(ws[KCJ])
    B.build_ckj(ws[CKJ])
    B.build_pcj(ws[PCJ])
    B.build_xgj(ws[XGJ])
    A.rk_marks(ws[RK])
    C.build_hz(ws[HZ])
    C.build_rb(ws[RB])
    C.build_dz(ws[DZ])
    C.build_sh(ws[SH])
    C.build_wt(ws[WT])
    for name in JXC_INPUT:
        date_widths(ws[name])
    for name in JXC_HIDDEN:
        ws[name].sheet_state = 'hidden'
    return ws


def build_zjb(wb, merged):
    ctx = Ctx(2, merged)
    ws = {}
    for name in ZJB_ORDER:
        ws[name] = wb.create_sheet(name)
    G.guide_zjb(ws[ZSM])
    Z.build_zzh(ws[ZZH])
    Z.build_wlm(ws[WLM], ctx)
    Z.build_qw(ws[QW])
    Z.build_zj(ws[ZJ])
    Z.build_tz(ws[TZ])
    Z.build_fp(ws[JX], '进项')
    Z.build_fp(ws[XX], '销项')
    Z.build_zc(ws[ZLB])
    Z.build_zye(ws[ZYE])
    for name in (ZZH, QW, ZJ, TZ):
        date_widths(ws[name])
    for name in ZJB_HIDDEN:
        ws[name].sheet_state = 'hidden'
    return ws
