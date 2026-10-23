"""Build A080-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests)."""
from openpyxl.workbook.defined_name import DefinedName
from rbase80 import *
import ledger80

TABS = {HOME: TAB_NAVY, YS: TAB_GREEN, LR: TAB_GREEN, XL: TAB_GREEN, BSH: TAB_GREEN, YGB: TAB_ORANGE, JYC: TAB_ORANGE, SPB: TAB_ORANGE,
        GZD: TAB_PURPLE, WLY: TAB_PURPLE, ZJB: TAB_BLUE, FYF: TAB_BLUE, TXM: TAB_BLUE, GZH: TAB_BLUE, SFC: TAB_BLUE, SM: TAB_GRAY}


def build_report(wb, ext=True):
    NAMES.clear()
    ROWS.clear()
    assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS), set(REPORT_SHEETS) & set(ENTRY_SHEETS)   # the merged test copy holds both books
    r = R(ext)
    s = {}
    for n in REPORT_SHEETS:
        s[n] = wb.create_sheet(n)
        if n in TABS:
            s[n].sheet_properties.tabColor = TABS[n]
    import report80a, report80b, report80c
    home_names(s[HOME], r)
    ledger80.build_jd(s[JD], r)
    ledger80.build_rd(s[RD], r)
    ledger80.build_pdd(s[PDD], r)
    ledger80.build_sd(s[SD], r)
    ledger80.build_md(s[MD], r)
    ledger80.build_wd(s[WD], r)
    report80c.build_gzd(s[GZD], r)            # defines 选客户序 / 对账起 / 对账止 used by 查询底稿
    ledger80.build_cx(s[CXD], r)
    for n, fn in [(YS, report80a.build_ys), (LR, report80a.build_lr), (XL, report80a.build_xl), (BSH, report80a.build_bs),
                  (YGB, report80b.build_ygb), (JYC, report80b.build_jyc), (SPB, report80b.build_spb), (ZJB, report80b.build_zjb),
                  (WLY, report80c.build_wly), (FYF, report80c.build_fyf), (TXM, report80c.build_txm), (GZH, report80c.build_gzh),
                  (SFC, report80c.build_sfc), (SM, report80c.build_sm), (HOME, report80a.build_home)]:
        fn(s[n], r)
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    wb.move_sheet(s[HOME], offset=-wb.index(s[HOME]))
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb
