"""Assemble the A097 report book (book 3): [1] = 资金台帐, [2] = 工程合同 (merged=True: every sheet local)."""
from base97 import *
import ledger97
import report97a as ra
import report97b as rb


def build_report(wb, merged):
    ctx = Ctx(3, merged)
    ws = {}
    for name in REPORT_ORDER:
        ws[name] = wb.create_sheet(name)
    ledger97.build_ledgers(ws, ctx)
    ra.build_cash_names(ws[BD])
    ra.build_home(ws[HOME], ctx)
    ra.build_pl(ws[PL], ctx)
    ra.build_bs(ws[BS], ctx)
    ra.build_cfs(ws[CFS], ctx)
    ra.build_cos(ws[COS], ctx)
    rb.build_gcl(ws[GCL], ctx)
    rb.build_xmm(ws[XMM], ctx)
    rb.build_arp(ws[ARP], ctx)
    rb.build_app(ws[APP], ctx)
    rb.build_wlr(ws[WLR], ctx)
    rb.build_zjh(ws[ZJH], ctx)
    rb.build_taxc(ws[TAXC], ctx)
    rb.build_taxa(ws[TAXA], ctx)
    rb.build_fph(ws[FPH], ctx)
    rb.build_rg(ws[RG], ctx)
    for name in REPORT_HIDDEN:
        ws[name].sheet_state = 'hidden'
    for name in REPORT_ORDER:
        if name in REPORT_HIDDEN:
            continue
        lists = name in (GCL, ARP, APP, WLR)
        page(ws[name], fit_w=3 if name == GCL else 1, portrait=name == BS, rows='4:4' if lists else None,
             cols='A:B' if name == GCL else None)
        wrap_note(ws[name])
    names = set()
    for name, (book, ref) in NAMES.items():
        if book == 3:
            names.add(name)
    for name in names:
        assert name not in ('开账日', '开账年'), name
    return ws
