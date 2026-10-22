"""Build A081-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests)."""
from openpyxl.workbook.defined_name import DefinedName
from rbase81 import *
import ledger81
from ledger81 import md_sum

SHEETS = [HOME, LR, MR, BSH, KC, PDB, JGB, CC, LS, XSH, CGH, YFH, DZ, ZJB, FYF, SF, SFH, HTZ, CXQ, HZB, SM, DY, MD, PJD, WD]
TABS = {HOME: TAB_NAVY, LR: TAB_GREEN, MR: TAB_GREEN, BSH: TAB_GREEN, KC: TAB_ORANGE, PDB: TAB_ORANGE, JGB: TAB_ORANGE, CC: TAB_ORANGE,
        LS: TAB_ORANGE, XSH: TAB_PURPLE, CGH: TAB_PURPLE, YFH: TAB_PURPLE, DZ: TAB_PURPLE, ZJB: TAB_BLUE, FYF: TAB_BLUE, SF: TAB_BLUE,
        SFH: TAB_BLUE, HTZ: TAB_GRAY, CXQ: TAB_GRAY, HZB: TAB_GRAY, SM: TAB_GRAY}


def build_report(wb, ext=True, only=None):
    """only: build just these visible reports (the core calculation sheets are always built)"""
    NAMES.clear()
    ROWS.clear()
    assert not set(SHEETS) & set(ENTRY_SHEETS), set(SHEETS) & set(ENTRY_SHEETS)     # the merged test copy holds both books
    r = R(ext)
    s = {}
    for n in SHEETS:
        s[n] = wb.create_sheet(n)
        if n in TABS:
            s[n].sheet_properties.tabColor = TABS[n]
    import report81a, report81b, report81c
    home = s[HOME]
    home_names(home, r)
    ledger81.build_dy(s[DY], r)
    ledger81.build_ls(s[LS], r)
    ledger81.build_cc(s[CC], r)
    ledger81.build_md(s[MD], r)
    ledger81.build_pj(s[PJD], r)
    ledger81.build_wd(s[WD], r)
    builders = {HOME: report81a.build_home, LR: report81a.build_lr, MR: report81a.build_mr, BSH: report81a.build_bs,
                KC: report81b.build_kc, PDB: report81b.build_pdb, JGB: report81b.build_jgb, XSH: report81b.build_xsh,
                CGH: report81b.build_cgh, YFH: report81b.build_yfh, DZ: report81c.build_dz, ZJB: report81c.build_zjb,
                FYF: report81c.build_fyf, SF: report81c.build_sf, SFH: report81c.build_sfh, HTZ: report81c.build_htz,
                CXQ: report81c.build_cxq, HZB: report81c.build_hzb, SM: report81c.build_sm}
    order = [LR, MR, BSH, KC, PDB, JGB, XSH, CGH, YFH, DZ, ZJB, FYF, SF, SFH, HTZ, CXQ, HZB, SM, HOME]
    for n in order:
        if only is None or n in only or n == HOME:
            builders[n](s[n], r)
    for n in (DY, MD, PJD, WD):
        s[n].sheet_state = 'hidden'
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb
