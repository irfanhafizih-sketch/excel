"""Report book: 首页 (selectors, the month at a glance, what to fix), 使用说明, and build_report() putting every sheet together."""
from openpyxl.workbook.defined_name import DefinedName
from rbase import *
import r_ledger as LG
import r_report_a as RA
import r_report_b as RB
import guide
from r_ledger import ydm, ydy


def visible_sheets():
    out = [HOME, LR, SZ, SZN, ZCB, ZJH, WLG, DZ, FPG, FYM]
    if HAS_INV:
        out += [JXC, XSFX]
    if HAS_PROD:
        out.append(SCB)
    if HAS_PROJ:
        out.append(PJB)
    if HAS_STORE:
        out.append(STB)
    if HAS_FA:
        out.append(ZJB)
    for x in CFG.get('report_extra_sheets', []):     # a name, or (name, after which sheet)
        if isinstance(x, tuple):
            out.insert(out.index(x[1]) + 1, x[0])
        else:
            out.append(x)
    out.append(SM)
    return out


def build_report(wb, ext):
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    r = R(ext)
    LG.specs()
    vis = visible_sheets()
    sh = {n: wb.create_sheet(n) for n in vis}
    home_names(sh[HOME], r)
    LG.build_mirrors(wb, r)
    if HAS_PROD:
        LG.build_chd(wb, CHM, 'chm', prod_in=False)
        LG.build_scd(wb)
    if HAS_INV:
        LG.build_chd(wb)
    if HAS_PROJ:
        import r_proj
        r_proj.build_pjd(wb)
    LG.build_ydd(wb)
    LG.build_lbd(wb)
    LG.build_wld(wb)
    LG.build_zhd(wb)
    RA.build_lr(sh[LR])
    RA.build_sz(sh[SZ])
    RA.build_szn(sh[SZN])
    RA.build_zcb(sh[ZCB])
    RB.build_zjh(sh[ZJH])
    RB.build_wlg(sh[WLG])
    RB.build_dz(sh[DZ], r)
    RB.build_fpg(sh[FPG])
    RA.build_fym(sh[FYM])
    if HAS_INV:
        RB.build_jxc(sh[JXC])
        RB.build_xsfx(sh[XSFX])
    if HAS_FA:
        RB.build_zjb(sh[ZJB])
    if HAS_PROD:
        import r_prod
        r_prod.build_scb(sh[SCB])
    if HAS_PROJ:
        r_proj.build_pjb(sh[PJB])
    if HAS_STORE:
        import r_store
        r_store.build_stb(sh[STB])
    for extra_mod in CFG.get('report_modules', []):
        import importlib
        importlib.import_module(extra_mod).build(wb, sh, r)
    build_home(sh[HOME], vis)
    build_sm(sh[SM])
    for ws in wb.worksheets:
        if ws.title in vis:
            cf_first(ws)
    for k, v in NAMES.items():
        if k in wb.defined_names:
            raise AssertionError(('report name clashes with an entry name', k))
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 首页
def build_home(ws, vis):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '=报_帐套名称&" · 首页（"&期间&"）"', 'H')
    note(ws, ('【示范版：公司、往来单位、商品和数字都是模拟的】' if guide.DEMO[0] else '')
             + '黄格选年份、月份' + ('、公司' if MULTI else '') + '（空着＝最后一笔记录那个月' + ('、所有公司合计' if MULTI else '')
             + '），每张报表跟着变。报表从录入本取数：两本放同一个资料夹，打开时选「更新链接」。', 'H', height=30)
    plain(ws, 4, 'A', '年份')
    plain(ws, 4, 'C', '月份')
    if MULTI:
        plain(ws, 4, 'E', '公司')
        dv_list(ws, '=lb_co_name', 'F4')
    auto(ws, 4, 'G', '=期间&IF(ISNUMBER($B$4),"","（最后一笔记录的月份）")')
    widths(ws, {'A': 30, 'B': 16, 'C': 16, 'D': 14, 'E': 22, 'F': 16, 'G': 16, 'H': 30})
    rows = {}
    x = 6
    section(ws, x, '① 经营（利润表）', 'A')
    x += 1
    heads(ws, x, 'A', ['项目', '本月', '本年累计'])
    x += 1
    items = [('rev', '销售额（营业收入）'), ('cost', '营业成本'), ('gross', '毛利')]
    for k, lab in items:
        rows[k] = x
        plain(ws, x, 'A', lab)
        auto(ws, x, 'B', '=' + ydm(k, '本月序'), MONEY)
        auto(ws, x, 'C', '=' + ydy(k), MONEY)
        x += 1
    rows['fee'] = x
    plain(ws, x, 'A', '费用（税金、销售、管理、财务）')
    auto(ws, x, 'B', '=' + '+'.join(ydm(k, '本月序') for k in ('taxf', 'sell', 'adm', 'fin')), MONEY)
    auto(ws, x, 'C', '=' + '+'.join(ydy(k) for k in ('taxf', 'sell', 'adm', 'fin')), MONEY)
    x += 1
    rows['np'] = x
    total(ws, x, 'A', '净利润')
    total(ws, x, 'B', '=' + ydm('np', '本月序'), MONEY)
    total(ws, x, 'C', '=' + ydy('np'), MONEY)
    x += 1
    rows['win'] = x
    plain(ws, x, 'A', '赚了还是亏了')
    for c_ in 'BC':
        auto(ws, x, c_, f'=IF({c_}{rows["np"]}>0.005,"赚了",IF({c_}{rows["np"]}<-0.005,"亏了","持平"))')
    cf_bad(ws, f'B{x}:C{x}', f'B{x}="亏了"')
    cf_good(ws, f'B{x}:C{x}', f'B{x}="赚了"')
    x += 2
    s = ROWS['sz']
    section(ws, x, '② 钱（月度收支表：当月实际进出）', 'A')
    x += 1
    heads(ws, x, 'A', ['项目', '本月', '本年累计'])
    x += 1
    for k, lab, rk in (('inc', '收入合计', 'inc_tot'), ('exp', '支出合计（不含借款）', 'exp_tot'), ('gap', '资金缺口（正数＝够付）', 'gap'),
                       ('bal', '月末资金（所有账户）', 'bal_e')):
        rows[k] = x
        (total if k == 'gap' else plain)(ws, x, 'A', lab)
        auto(ws, x, 'B', f"='{SZ}'!C{s[rk]}", MONEY)
        auto(ws, x, 'C', f"='{SZ}'!D{s[rk]}" if k != 'bal' else None, MONEY)
        x += 1
    cf_bad(ws, f'B{rows["gap"]}:C{rows["gap"]}', f'AND(ISNUMBER(B{rows["gap"]}),B{rows["gap"]}<0)')
    x += 1
    b = ROWS['bs']
    w = ROWS['wlg']
    section(ws, x, '③ 往来、库存、发票（月末）', 'A')
    x += 1
    heads(ws, x, 'A', ['项目', '金额', '说明'])
    x += 1
    f = ROWS['fpg']
    lst = [('ar', '客户欠我们的（应收账款）', f"='{ZCB}'!B{b['ar']}", ''),
           ('over', '  其中超过账期的', f"='{WLG}'!J{w['ar0'] - 1}", '看【往来跟进】①'),
           ('ap', '我们欠供应商的（应付账款）', f"='{ZCB}'!E{b['ap']}", ''),
           ('inv', '库存（存货）', f"='{ZCB}'!B{b['inv']}", '')]
    lst += [('noi', '还没开的发票', f"='{FPG}'!E{f['it']}", '要开票的销售还没开的（看【发票跟踪】）'),
            ('nor', '还没收到的发票', f"='{FPG}'!E{f['rt']}", ''),
            ('susp', '待查（资金台帐没分类的钱）', f"='{ZCB}'!B{b['susp_a']}-'{ZCB}'!E{b['susp_l']}", '资金台帐里红字的行，改好就没了')]
    for k, lab, fm, nt in lst:
        rows[k] = x
        plain(ws, x, 'A', lab)
        auto(ws, x, 'B', fm, MONEY)
        plain(ws, x, 'C', nt)
        x += 1
    cf_remind(ws, f'B{rows["susp"]}', f'ABS(B{rows["susp"]})>0.005')
    x += 1
    rows['chk'] = x
    plain(ws, x, 'A', '资产负债表核对（0 才对）')
    auto(ws, x, 'B', f"='{ZCB}'!B{b['chk']}", MONEY)
    auto(ws, x, 'C', f"='{ZCB}'!C{b['chk']}", MONEY)
    cf_bad(ws, f'B{x}:C{x}', f'ABS(B{x})>0.005')
    x += 2
    # ④ 录入本要改的
    section(ws, x, '④ 录入本要改的（红字的行，这些行先不算）', 'A')
    x += 1
    heads(ws, x, 'A', ['录入表', '红字行数'])
    x += 1
    rows['err0'] = x
    errs = [(DW, DWM), (ZJ, ZJM), (FY, FYM_), (TZ, TZM), (FP, FPM), (QC, QCM)]
    if HAS_INV:
        errs = [(DW, DWM), (SP, SPM), (ZJ, ZJM), (XS, XSM), (CG, CGM), (KT, KTM)] + errs[2:]
    if HAS_FA:
        errs.append((ZC, ZCM))
    if HAS_PROD:
        errs.insert(errs.index((KT, KTM)) + 1, (SC, SCM))
    if QUOTE:
        errs.insert(errs.index((SP, SPM)) + 1, (BJ, BJM))
    if HAS_PROJ:
        errs.insert(1 + (1 if HAS_INV else 0), (PJ, PJM))
    if HAS_SVC:
        errs.insert(errs.index((ZJ, ZJM)) + 1, (SV, SVM))
    if HAS_STORE:
        errs.insert(errs.index((ZJ, ZJM)), (ST, STM))
    errs += list(CFG.get('home_errs', []))
    for sh_, m_ in errs:
        plain(ws, x, 'A', sh_)
        auto(ws, x, 'B', f'=SUM({mr(m_, "err")})', INT)
        cf_bad(ws, f'B{x}', f'B{x}>0')
        x += 1
    rows['err1'] = x - 1
    x += 1
    # ⑤ 报表目录
    section(ws, x, '⑤ 报表目录（点名字跳过去）', 'A')
    x += 1
    for n_ in vis[1:]:
        jump(ws, x, 'A', n_, f"'{n_}'!A1")
        ws.cell(x, 2, guide.REPORT_DESC.get(n_, '')).font = F_PLAIN
        ws.merge_cells(f'B{x}:H{x}')
        x += 1
    ROWS['home'] = rows
    landscape(ws, portrait=True)


def build_sm(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{IND_NAME} · 使用说明（报表本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide.report_guide():
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            units = sum(2 if ord(ch) > 255 else 1 for ch in line)
            ws.row_dimensions[x].height = 16 * (-(-units // 100)) + 4
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
    landscape(ws, portrait=True)
