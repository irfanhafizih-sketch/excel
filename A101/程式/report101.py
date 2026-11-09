"""Build A101-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests). Everything follows the 首页 dates (起始日期 B4,
截止日期 D4): flows are 起始～截止, balances and stock are as of 截止, the monthly 利润表 shows the year of 截止."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Alignment
from openpyxl.workbook.defined_name import DefinedName
from rbase101 import *
import ledger101
from ledger101 import PL, PL_ROW, PERIODS, BOLD, period_line
import stmt101
import guide101

TABS = {HOME: TAB_NAVY, LR: TAB_GREEN, ZC: TAB_GREEN, JXC: TAB_ORANGE, LS: TAB_ORANGE, CK: TAB_ORANGE, ML: TAB_GREEN, YS: TAB_BLUE,
        YF: TAB_BLUE, DK: TAB_BLUE, DG: TAB_BLUE, ZB: TAB_BLUE, FPH: TAB_PURPLE, SM: TAB_GRAY}


def build_report(wb, ext=True):
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS), set(REPORT_SHEETS) & set(ENTRY_SHEETS)
    r = R(ext)
    s = {}
    for n in REPORT_SHEETS:
        s[n] = wb.create_sheet(n)
        if n in TABS:
            s[n].sheet_properties.tabColor = TABS[n]
    home_names(s[HOME], r)
    ledger101.build_dy(s[DY], r)
    ledger101.build_ls(s[LS], r)
    ledger101.build_sd(s[SD], r)
    ledger101.build_wd(s[WD], r)
    ledger101.build_ad(s[AD], r)
    ledger101.build_md(s[MD], r)
    ledger101.build_pd(s[KD], r, 'kh')
    ledger101.build_pd(s[GD2], r, 'gy')
    stmt101.build_st(s[DK], r, 'kh')
    stmt101.build_st(s[DG], r, 'gy')
    ledger101.build_dz(s[DZ], r)
    build_lr(s[LR], r)
    build_zc(s[ZC], r)
    build_jxc(s[JXC], r)
    build_ck(s[CK], r)
    build_ml(s[ML], r)
    build_party(s[YS], r, 'kh')
    build_party(s[YF], r, 'gy')
    build_zb(s[ZB], r)
    build_fph(s[FPH], r)
    build_sm(s[SM])
    build_home(s[HOME], r)
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    wb.move_sheet(s[HOME], offset=-wb.index(s[HOME]))
    clash = {k.lower() for k in NAMES} & {k.lower() for k in wb.defined_names.keys()}
    assert not clash, clash
    low = [k.lower() for k in NAMES]
    assert len(low) == len(set(low)), [k for k in NAMES if low.count(k.lower()) > 1]
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def landscape(ws):
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def lined(ws, rng_, flag):
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def nz_date(e):
    return f'IF(N({e})=0,"",{e})'


def listing(ws, r_head, n, kname, cols, hid, height=36, skip=0):
    """a list under header row r_head (skip = rows left free between the header and the list, e.g. a totals row): row x shows the
    x-th item (MATCH(x, running count)); cols = (letter, header, width, fmt, fn(i, x) -> formula body of item i); returns the last row"""
    heads(ws, r_head, cols[0][0], [c[1] for c in cols], height=height)
    for colx, _, w, _, _ in cols:
        if w:
            ws.column_dimensions[colx].width = w
    r_head += skip
    for x in range(1, n + 1):
        rr = r_head + x
        helper(ws, rr, hid, f'=IFERROR(MATCH({x},{kname},0),0)', INT)
        i = f'${hid}{rr}'
        for colx, _, _, fm, fn in cols:
            body = fn(i, x)
            plain(ws, rr, colx, f'=IF({i}=0,"",{body})', fm).border = Border()
    last = r_head + n
    lined(ws, f'{cols[0][0]}{r_head + 1}:{cols[-1][0]}{last}', f'${hid}{r_head + 1}>0')
    ws.column_dimensions[hid].hidden = True
    return last


def print_rows(ws, hc, top, kname, last_col, last_row):
    """print down to the last listed row: hc2 = the row number"""
    helper(ws, 2, hc, f'={top}+MAX(1,MAX({kname}))', INT)
    ws.column_dimensions[hc].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last_col}$1:${last_col}${last_row},'{t}'!${hc}$2)"


def I(p, key):
    return lambda i, x: f'INDEX({p}_{key},{i})'


# ===================================================================================== 利润表
def build_lr(ws, r):
    title(ws, '利润表（本期、本年累计、每个月；不含税）', 'O')
    note(ws, '营业收入＝销售出库的不含税金额；销售成本按移动加权平均（看【库存流水】）；盘点盘亏、损耗、其他出入库单独一行；只记金额的采购行（折让、扣款）'
             '冲减或增加营业成本。费用、其他收入按【资金台帐】的收支类别（类别的「报表项目」决定进哪一行），折旧按【固定资产】每月算。'
             '本期＝首页的起止日期，本年累计＝截止日期那一年的 1 月 1 日到截止日期，右边是那一年的每个月（还没到的月份空着）。', 'O', height=48)
    period_line(ws, 3, 'O', '月份是截止日期那一年')
    hdr = ['项目', '本期', '本年累计'] + [f'{m}月' for m in range(1, 13)]
    heads(ws, 4, 'A', hdr, height=22)
    widths(ws, {'A': 40, 'B': 14, 'C': 14})
    for j in range(3, 16):
        ws.column_dimensions[CL(j + 1)].width = 12
    ws.freeze_panes = 'B5'
    for idx_, (k, lab) in enumerate(PL):
        rr = 5 + idx_
        c_ = plain(ws, rr, 'A', lab)
        fm = PCT if k == 'gpr' else MONEY
        for j in range(14):
            col_ = CL(2 + j)
            v = f'INDEX(md_{k},{j + 1})'
            if j >= 2:
                m = j - 1
                v = f'IF(DATE(年份,{m},1)>止日,"",{v})'
            cc = plain(ws, rr, col_, '=' + v, fm)
            if k in BOLD:
                cc.font = F_TOTAL
        if k in BOLD:
            c_.font = F_TOTAL
            for j in range(15):
                ws.cell(rr, 1 + j).fill = FILL_TOTAL
    ROWS['lr'] = {k: 5 + i for i, (k, _) in enumerate(PL)}
    landscape(ws)
    ws.print_area = f'A1:O{5 + len(PL) - 1}'


# ===================================================================================== 资产负债表
ZC_LINES = [('h', '资产'), ('cash', '货币资金（所有资金账户）'), ('ar', '应收账款（客户欠我们的）'), ('pre', '预付账款（先付给供应商的）'),
            ('orec', '其他应收款（押金、借支等）'), ('dc', '待查款项（资金台帐类别没选对的；负数＝多收的）'), ('inv', '存货（库存成本）'),
            ('fa', '固定资产原值'), ('fdep', '减：累计折旧'), ('fan', '固定资产净值'), ('ta', '资产合计'),
            ('h', '负债'), ('ap', '应付账款（欠供应商的）'), ('adv', '预收账款（客户先付的）'), ('tax', '应交税费（负数＝留抵）'),
            ('opay', '其他应付款'), ('eqp', '应付设备款（负数＝预付）'), ('loan', '借款'), ('tl', '负债合计'),
            ('h', '所有者权益'), ('cap', '实收资本（股东投入）'), ('ret', '未分配利润'), ('ret0', '    其中：开账时（倒算）'),
            ('ret1', '          开账以来的利润'), ('te', '所有者权益合计'), ('tle', '负债和所有者权益合计'),
            ('chk', '核对：资产－负债－所有者权益（应该是 0）')]
ZC_BOLD = {'ta', 'tl', 'te', 'tle', 'chk'}


def build_zc(ws, r):
    title(ws, '资产负债表（截止日期、年初）', 'D')
    note(ws, '期末＝首页截止日期那天，年初＝那一年的 1 月 1 日（开账那年＝开账那天）。应收、应付按每个客户、供应商分正负：客户多付的算预收、'
             '先付给供应商的算预付。存货＝库存流水算的库存成本。应交税费＝开账时的＋销项税额－进项税额－交的增值税。未分配利润＝开账时倒算的'
             '（开账那天的资产－负债－实收资本）＋开账以来的净利润。最后一行核对应该是 0。', 'D', height=48)
    period_line(ws, 3, 'D')
    heads(ws, 4, 'A', ['项目', '期末（截止日）', '年初', '说明'], height=22)
    widths(ws, {'A': 44, 'B': 16, 'C': 16, 'D': 46})
    ws.freeze_panes = 'B5'
    x = r.zj
    open_eq = (f'(SUM({r.acc("open")})+SUM(kd_open)-SUM(gd2_open)+SUM(sd_v0)+N({r.helper("期初其他应收")})+SUM(ad_ov)'
               f'-N({r.helper("期初应交税费")})-N({r.helper("期初其他应付")})-N({r.helper("期初借款")})-N({r.helper("期初实收资本")}))')
    notes = {'cash': '资金汇总的期末', 'ar': '应收账款表正数的加起来', 'inv': '进销存的期末金额', 'tax': '销项－进项－交的增值税',
             'chk': '不是 0：看首页「要处理的问题」'}
    rows = {}
    for i, (k, lab) in enumerate(ZC_LINES):
        rows.setdefault(k, 5 + i) if k != 'h' else None
    rows = {k: 5 + i for i, (k, _) in enumerate(ZC_LINES) if k != 'h'}
    for col_, d, side in (('B', '止日', 'e'), ('C', '年初点', 'y')):
        b = 'b1' if side == 'e' else 'by'
        upto = lambda rng_: f'{rng_},"<="&{d}'
        cls7 = lambda code_: f'SUMIFS({x("net")},{x("cls")},7,{x("plc")},{code_},{upto(x("date_u"))})'
        R_ = lambda k: f'{col_}{rows[k]}'
        f = {
            'cash': f'=ROUND(SUM({r.acc("open")})+SUMIFS({x("net")},{upto(x("date_u"))})-SUMIFS({x("net")},{x("peer_i")},">0",{upto(x("date_u"))}),2)',
            'ar': f'=SUMIF(kd_{b},">0")',
            'pre': f'=-SUMIF(gd2_{b},"<0")',
            'orec': f'=ROUND(N({r.helper("期初其他应收")})-{cls7(11)},2)',
            'dc': f'=ROUND(-SUMIFS({x("net")},{x("ok")},1,{x("cls")},0,{upto(x("date_u"))}),2)',
            'inv': f'=ROUND(SUM(sd_v0)+SUMIFS(ls_dv,{upto("ls_dt")}),2)',
            'fa': f'=SUM(ad_c{side})',
            'fdep': f'=SUM(ad_a{side})',
            'fan': f'={R_("fa")}-{R_("fdep")}',
            'ta': f'={R_("cash")}+{R_("ar")}+{R_("pre")}+{R_("orec")}+{R_("dc")}+{R_("inv")}+{R_("fan")}',
            'ap': f'=SUMIF(gd2_{b},">0")',
            'adv': f'=-SUMIF(kd_{b},"<0")',
            'tax': (f'=ROUND(N({r.helper("期初应交税费")})+SUMIFS({r.xs("tax")},{upto(r.xs("date_u"))})-SUMIFS({r.cg("tax")},{upto(r.cg("date_u"))})'
                    f'+SUMIFS({x("net")},{x("cls")},5,{upto(x("date_u"))}),2)'),
            'opay': f'=ROUND(N({r.helper("期初其他应付")})+{cls7(12)},2)',
            'eqp': (f'=ROUND(SUMIFS(ad_cost,ad_ok,1,ad_S,">="&开账日期,{upto("ad_S")})+SUMIFS({x("net")},{x("cls")},8,{upto(x("date_u"))}),2)'),
            'loan': f'=ROUND(N({r.helper("期初借款")})+{cls7(13)},2)',
            'tl': f'={R_("ap")}+{R_("adv")}+{R_("tax")}+{R_("opay")}+{R_("eqp")}+{R_("loan")}',
            'cap': f'=ROUND(N({r.helper("期初实收资本")})+{cls7(14)},2)',
            'ret0': f'=ROUND({open_eq},2)',
            'ret1': f'=INDEX(md_np,{15 if side == "e" else 16})',
            'ret': f'={R_("ret0")}+{R_("ret1")}',
            'te': f'={R_("cap")}+{R_("ret")}',
            'tle': f'={R_("tl")}+{R_("te")}',
            'chk': f'=ROUND({R_("ta")}-{R_("tl")}-{R_("te")},2)',
        }
        for k, v in f.items():
            c_ = plain(ws, rows[k], col_, v, MONEY)
            if k in ZC_BOLD:
                c_.font = F_TOTAL
    for i, (k, lab) in enumerate(ZC_LINES):
        rr = 5 + i
        if k == 'h':
            section(ws, rr, lab)
            continue
        c_ = plain(ws, rr, 'A', lab)
        plain(ws, rr, 'D', notes.get(k, '')).font = F_HELPER
        if k in ZC_BOLD:
            c_.font = F_TOTAL
            for cc in 'ABCD':
                ws[f'{cc}{rr}'].fill = FILL_TOTAL
    cf_bad(ws, f'B{rows["chk"]}:C{rows["chk"]}', f'ABS(B{rows["chk"]})>0.005')
    ROWS['zc'] = rows
    landscape(ws)
    ws.print_area = f'A1:D{5 + len(ZC_LINES) - 1}'


# ===================================================================================== 进销存
def build_jxc(ws, r):
    last_col = 'O'
    title(ws, '进销存（按商品；数量是基本单位，金额是成本）', last_col)
    note(ws, '每个有进出或者有库存的商品一行。期初＝起始日以前（含开账时的期初库存），采购入库＝本期买进来的（退货给供应商的减掉），销售出库＝本期卖出去的'
             '（客户退货减掉）和它的成本，其他＝盘盈盘亏、损耗、其他出入库，期末＝期初＋入库－出库＋其他。成本按移动加权平均（所有仓库一起算），'
             '每一笔看【库存流水】，各仓库的数量看【仓库库存】。', last_col, height=48)
    period_line(ws, 3, last_col)
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', '="共 "&MAX(sd_k)&" 个商品；期末库存成本 "&' + money_text('SUM(sd_ve)')).font = F_PLAIN
    ws['A4'].border = Border()
    S = lambda key: I('sd', key)
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '商品', 18, None, S('name')), ('C', '规格', 10, None, S('spec')),
            ('D', '单位', 6, None, S('unit')), ('E', '期初数量', 11, QTY, S('qs')), ('F', '期初金额', 13, MONEY, S('vs')),
            ('G', '采购入库\n数量', 11, QTY, S('bq')), ('H', '采购入库\n金额', 13, MONEY, S('bv')),
            ('I', '销售出库\n数量', 11, QTY, S('sq')), ('J', '销售成本', 13, MONEY, S('sv')),
            ('K', '盘点损耗等\n数量（＋入－出）', 12, QTY, S('oq')), ('L', '盘点损耗等\n金额', 12, MONEY, S('ov')),
            ('M', '期末数量', 11, QTY, S('qe')), ('N', '期末金额', 13, MONEY, S('ve')), ('O', '期末均价', 10, NUM4, S('avg'))]
    last = listing(ws, 5, N_SP, 'sd_k', cols, 'Q', height=44, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for colx in 'CDEGIKMO':
        total(ws, 6, colx)
    for colx, key in (('F', 'vs'), ('H', 'bv'), ('J', 'sv'), ('L', 'ov'), ('N', 've')):
        total(ws, 6, colx, f'=SUM(sd_{key})', MONEY)
    ws.freeze_panes = 'C7'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, 'R', 6, 'sd_k', last_col, last)
    ROWS['jxc'] = dict(list0=7, cols={k: c[0] for k, c in zip(['seq', 'name', 'spec', 'unit', 'qs', 'vs', 'bq', 'bv', 'sq', 'sv', 'oq', 'ov',
                                                                'qe', 've', 'avg'], cols)})


# ===================================================================================== 仓库库存
def build_ck(ws, r):
    last_col = 'H'
    title(ws, '仓库库存（截止日每个仓库每个商品的数量）', last_col)
    note(ws, '每个仓库、每个商品一行（数量不是 0 的）：数量＝开账时的期初＋采购－销售＋盘点盘盈盘亏、损耗、其他出入库＋调进－调出，算到截止日。'
             '金额＝数量×这个商品截止日的平均成本（成本是所有仓库一起算的，跟进销存的期末金额只差小数）。负数＝这个仓库卖的比进的多（调拨或采购漏记了？）。',
         last_col, height=48)
    period_line(ws, 3, last_col, '这张表只看截止日期')
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', '="共 "&MAX(wd_k)&" 行；金额合计 "&' + money_text('SUM(wd_val)')).font = F_PLAIN
    ws['A4'].border = Border()
    W = lambda key: I('wd', key)
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '仓库', 12, None, W('whn')), ('C', '商品', 18, None, W('name')),
            ('D', '规格', 10, None, lambda i, x: f'INDEX(sd_spec,INDEX(wd_i,{i}))'),
            ('E', '单位', 6, None, lambda i, x: f'INDEX(sd_unit,INDEX(wd_i,{i}))'), ('F', '数量', 12, QTY, W('qty')),
            ('G', '平均成本', 10, NUM4, lambda i, x: f'INDEX(sd_avgc,INDEX(wd_i,{i}))'), ('H', '金额', 13, MONEY, W('val'))]
    n = N_SP * N_WH
    last = listing(ws, 5, n, 'wd_k', cols, 'J', height=30, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for colx in 'CDEFG':
        total(ws, 6, colx)
    total(ws, 6, 'H', '=SUM(wd_val)', MONEY)
    cf_bad(ws, f'F7:F{last}', 'AND(ISNUMBER(F7),F7<0)')
    ws.freeze_panes = 'A7'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, 'K', 6, 'wd_k', last_col, last)
    ROWS['ck'] = dict(list0=7, cols=dict(whn='B', name='C', qty='F', avg='G', val='H'))


# ===================================================================================== 销售毛利
def build_ml(ws, r):
    last_col = 'P'
    title(ws, '销售毛利（按商品、按客户；不含税）', last_col)
    note(ws, '销售收入＝销售出库的不含税金额（客户退货、折让减掉），销售成本＝出库时的移动加权平均成本（看【库存流水】），毛利＝收入－成本。'
             '只记金额的销售行（折让、代收运费等）没有商品，算在按商品的「只记金额的」一行、算在按客户那家客户。'
             '盘点盘亏、损耗不在这里（在利润表单独一行）。', last_col, height=48)
    period_line(ws, 3, last_col)
    section(ws, 4, '① 按商品')
    section(ws, 4, '② 按客户', 'J')
    S = lambda key: I('sd', key)
    gpr = lambda p: (lambda i, x: f'IF(ABS(INDEX({p}_rev,{i}))<0.005,"",INDEX({p}_gp,{i})/INDEX({p}_rev,{i}))')
    cols1 = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '商品', 18, None, S('name')), ('C', '单位', 6, None, S('unit')),
             ('D', '销售数量', 11, QTY, S('sq')), ('E', '销售收入', 13, MONEY, S('rev')), ('F', '销售成本', 13, MONEY, S('sv')),
             ('G', '毛利', 13, MONEY, S('gp')), ('H', '毛利率', 8, PCT, gpr('sd'))]
    K_ = lambda key: I('kd', key)
    cols2 = [('J', '序号', 5, INT, lambda i, x: str(x)), ('K', '客户', 16, None, K_('name')), ('L', '销售收入', 13, MONEY, K_('rev')),
             ('M', '销售成本', 13, MONEY, K_('cogs')), ('N', '毛利', 13, MONEY, K_('gp')), ('O', '毛利率', 8, PCT, gpr('kd')),
             ('P', '占全部毛利', 9, PCT, lambda i, x: f'IF(ABS(SUM(kd_gp))<0.005,"",INDEX(kd_gp,{i})/SUM(kd_gp))')]
    ws.column_dimensions['I'].width = 2
    last1 = listing(ws, 5, N_SP, 'sd_k_m', cols1, 'R', height=30, skip=2)
    last2 = listing(ws, 5, N_KH, 'kd_k_m', cols2, 'S', height=30, skip=2)
    rev_all = f'SUMIFS({r.xs("net")},{r.xs("ok")},1,{per(r.xs("date_u"))})'
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for colx in 'CD':
        total(ws, 6, colx)
    total(ws, 6, 'E', f'={rev_all}', MONEY)
    total(ws, 6, 'F', '=SUM(sd_sv)', MONEY)
    total(ws, 6, 'G', '=E6-F6', MONEY)
    total(ws, 6, 'H', '=IF(ABS(E6)<0.005,"",G6/E6)', PCT)
    plain(ws, 7, 'B', '只记金额的（折让、运费等）')
    plain(ws, 7, 'E', f'=ROUND({rev_all}-SUM(sd_rev),2)', MONEY)
    plain(ws, 7, 'G', '=E7', MONEY)
    total(ws, 6, 'J')
    total(ws, 6, 'K', '合计')
    total(ws, 6, 'L', '=SUM(kd_rev)', MONEY)
    total(ws, 6, 'M', '=SUM(kd_cogs)', MONEY)
    total(ws, 6, 'N', '=L6-M6', MONEY)
    total(ws, 6, 'O', '=IF(ABS(L6)<0.005,"",N6/L6)', PCT)
    total(ws, 6, 'P')
    ws.freeze_panes = 'A8'
    landscape(ws)
    ws.print_title_rows = '5:5'
    helper(ws, 2, 'T', '=7+MAX(1,MAX(sd_k_m),MAX(kd_k_m))', INT)
    ws.column_dimensions['T'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last_col}$1:${last_col}${max(last1, last2)},'{t}'!$T$2)"
    ROWS['ml'] = dict(list0=8, tot=6, adj=7, c1=dict(name='B', sq='D', rev='E', cogs='F', gp='G', gpr='H'),
                      c2=dict(name='K', rev='L', cogs='M', gp='N', gpr='O', share='P'))


# ===================================================================================== 应收账款 / 应付账款
def build_party(ws, r, kind):
    kh = kind == 'kh'
    who, p = ('客户', 'kd') if kh else ('供应商', 'gd2')
    v, od = ('收', '逾期') if kh else ('付', '到期没付')
    P = lambda key: I(p, key)
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', who, 16, None, P('name')),
            ('C', f'期初应{v}', 13, MONEY, P('b0')), ('D', f'本期应{v}\n（{"销售" if kh else "采购＋运杂费"}）', 14, MONEY, P('bill')),
            ('E', f'本期{v}款', 13, MONEY, P('cash')), ('F', f'期末应{v}\n（负数＝预{v}）', 14, MONEY, P('b1')),
            ('G', '还没到期', 13, MONEY, P('nd')), ('H', f'{od}\n1～30 天', 12, MONEY, lambda i, x: f'INDEX({p}_u0,{i})-INDEX({p}_u30,{i})'),
            ('I', f'{od}\n31～60 天', 12, MONEY, lambda i, x: f'INDEX({p}_u30,{i})-INDEX({p}_u60,{i})'),
            ('J', f'{od}\n61～90 天', 12, MONEY, lambda i, x: f'INDEX({p}_u60,{i})-INDEX({p}_u90,{i})'),
            ('K', f'{od}\n90 天以上', 12, MONEY, P('u90')), ('L', '账期（天）', 7, INT, P('term')),
            ('M', f'最近一次{v}款', 13, DATE, lambda i, x: nz_date(f'INDEX({p}_last_cash,{i})')), ('N', '联系人', 10, None, P('contact')),
            ('O', '电话', 13, None, P('phone'))]
    last_col = 'O'
    title(ws, f'{"应收" if kh else "应付"}账款（按{who}；期间、截止日期在【首页】改）', last_col)
    note(ws, (f'每个有往来的{who}一行。期初＝起始日以前{"欠我们" if kh else "我们欠他"}的（含【{who}】表的期初），本期应{v}＝这段期间的'
              f'{"销售（含税金额，退货、折让减掉）" if kh else "采购（含税金额）和欠他的运杂费"}，本期{v}款＝【资金台帐】{"收客户款" if kh else "付供应商款"}，'
              f'期末＝期初＋本期应{v}－本期{v}款。{od}按{who}的账期（天）算：这家所有的{v}款先冲最早的。对账明细打印【{who}对账单】。'),
         last_col, height=48)
    period_line(ws, 3, last_col)
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', f'="共 "&MAX({p}_k)&" 个{who}；期末{"客户欠我们" if kh else "我们欠供应商"} "&{money_text(f"SUMIF({p}_b1,{chr(34)}>0{chr(34)})")}'
                      f'&"，其中{od} "&{money_text(f"SUM({p}_u0)")}&"，{od} 30 天以上 "&{money_text(f"SUM({p}_u30)")}').font = F_PLAIN
    ws['A4'].border = Border()
    n = N_KH if kh else N_GY
    last = listing(ws, 5, n, f'{p}_k', cols, 'Q', height=44, skip=1)
    sums = {'C': 'b0', 'D': 'bill', 'E': 'cash', 'F': 'b1', 'G': 'nd', 'K': 'u90'}
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for colx, key in sums.items():
        total(ws, 6, colx, f'=SUM({p}_{key})', MONEY)
    total(ws, 6, 'H', f'=SUM({p}_u0)-SUM({p}_u30)', MONEY)
    total(ws, 6, 'I', f'=SUM({p}_u30)-SUM({p}_u60)', MONEY)
    total(ws, 6, 'J', f'=SUM({p}_u60)-SUM({p}_u90)', MONEY)
    for colx in 'LMNO':
        total(ws, 6, colx)
    cf_remind(ws, f'H7:K{last}', 'N(H7)>0.005')
    ws.freeze_panes = 'C7'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, 'R', 6, f'{p}_k', last_col, last)
    ROWS[f'party_{kind}'] = dict(list0=7, cols={'name': 'B', 'b0': 'C', 'bill': 'D', 'cash': 'E', 'b1': 'F', 'nd': 'G', 'b1_30': 'H',
                                               'b31': 'I', 'b61': 'J', 'u90': 'K', 'term': 'L', 'last_cash': 'M', 'contact': 'N'})


# ===================================================================================== 资金汇总
def build_zb(ws, r):
    last_col = 'H'
    title(ws, '资金汇总（每个账户、每个收支类别）', last_col)
    note(ws, '① 每个资金账户：期初（起始日以前）、本期收入、支出（不含内部转账）、转入、转出、期末。② 本期每个收支类别的收入、支出（内部转账两边都算在'
             '「内部转账」那一行）。类别没选或者选错的在最后一行「待查」：到录入本【资金台帐】看红字。', last_col, height=48)
    period_line(ws, 3, last_col)
    section(ws, 4, '① 资金账户')
    heads(ws, 5, 'A', ['账户', '类型', '期初', '收入', '支出', '转入', '转出', '期末'], height=22)
    widths(ws, {'A': 18, 'B': 10, 'C': 14, 'D': 14, 'E': 14, 'F': 13, 'G': 13, 'H': 14})
    x = r.zj
    a0 = 6
    for j in range(1, N_ACC + 1):
        rr = a0 + j - 1
        nmv = f'TRIM(INDEX({r.acc("name")},{j})&"")'
        g = lambda body: f'=IF($A{rr}="","",{body})'
        own = lambda crit: f'SUMIFS({x("net")},{x("acct_i")},{j},{crit})'
        plain(ws, rr, 'A', f'={nmv}')
        plain(ws, rr, 'B', g(f'INDEX({r.acc("type")},{j})&""'))
        plain(ws, rr, 'C', g(f'ROUND(N(INDEX({r.acc("open")},{j}))+SUMIFS({x("net")},{x("acct_i")},{j},{x("date_u")},"<="&起前)'
                             f'-SUMIFS({x("net")},{x("peer_i")},{j},{x("date_u")},"<="&起前),2)'), MONEY)
        plain(ws, rr, 'D', g(own(f'{x("net")},">0",{x("peer_i")},0,{per(x("date_u"))}')), MONEY)
        plain(ws, rr, 'E', g('-' + own(f'{x("net")},"<0",{x("peer_i")},0,{per(x("date_u"))}')), MONEY)
        plain(ws, rr, 'F', g(f'-SUMIFS({x("net")},{x("peer_i")},{j},{per(x("date_u"))})'), MONEY)
        plain(ws, rr, 'G', g('-' + own(f'{x("peer_i")},">0",{per(x("date_u"))}')), MONEY)
        plain(ws, rr, 'H', g(f'ROUND(C{rr}+D{rr}-E{rr}+F{rr}-G{rr},2)'), MONEY)
    at = a0 + N_ACC
    total(ws, at, 'A', '合计')
    total(ws, at, 'B')
    for colx in 'CDEFGH':
        total(ws, at, colx, f'=SUM({colx}{a0}:{colx}{at - 1})', MONEY)
    lined(ws, f'A{a0}:H{at - 1}', f'$A{a0}<>""')
    c0 = at + 2
    section(ws, c0, '② 本期收支类别')
    heads(ws, c0 + 1, 'A', ['收支类别', '类型', '收入', '支出', '净额（收入－支出）'], height=22)
    for j in range(1, N_CAT + 1):
        rr = c0 + 1 + j
        g = lambda body: f'=IF($A{rr}="","",{body})'
        plain(ws, rr, 'A', f'=TRIM(INDEX({r.cat("name")},{j})&"")')
        plain(ws, rr, 'B', g(f'INDEX({r.cat("type")},{j})&""'))
        plain(ws, rr, 'C', g(f'SUMIFS({x("net")},{x("cat_i")},{j},{x("net")},">0",{per(x("date_u"))})'), MONEY)
        plain(ws, rr, 'D', g(f'-SUMIFS({x("net")},{x("cat_i")},{j},{x("net")},"<0",{per(x("date_u"))})'), MONEY)
        plain(ws, rr, 'E', g(f'C{rr}-D{rr}'), MONEY)
    rq = c0 + 2 + N_CAT
    plain(ws, rq, 'A', '待查（类别没选或不在类别表）')
    plain(ws, rq, 'C', f'=SUMIFS({x("net")},{x("cat_i")},0,{x("net")},">0",{per(x("date_u"))})', MONEY)
    plain(ws, rq, 'D', f'=-SUMIFS({x("net")},{x("cat_i")},0,{x("net")},"<0",{per(x("date_u"))})', MONEY)
    plain(ws, rq, 'E', f'=C{rq}-D{rq}', MONEY)
    cf_bad(ws, f'C{rq}:E{rq}', f'ABS(N($E{rq}))+ABS(N($C{rq}))>0.005')
    total(ws, rq + 1, 'A', '合计')
    total(ws, rq + 1, 'B')
    for colx in 'CDE':
        total(ws, rq + 1, colx, f'=SUM({colx}{c0 + 2}:{colx}{rq})', MONEY)
    lined(ws, f'A{c0 + 2}:E{rq - 1}', f'$A{c0 + 2}<>""')
    ROWS['zb'] = dict(a0=a0, at=at, c0=c0 + 2, cq=rq, ct=rq + 1)
    landscape(ws)
    ws.print_area = f'A1:H{rq + 1}'


# ===================================================================================== 发票汇总
def build_fph(ws, r):
    last_col = 'M'
    title(ws, '发票汇总（开出、收到的发票；期间在【首页】改）', last_col)
    note(ws, '把电子税务局导出的发票整张贴到录入本【销项发票】【进项发票】，这里自动汇总（作废的不算，红字发票照算）。① 本期销项按税率；② 本期进项按抵扣方式'
             '（专票按票上的税额，农产品收购发票和免税农产品发票按金额×扣除率）；③ 截止日那一年每个月的销项税额－可抵扣进项税额（只是按发票估算，'
             '实际以申报为准；负数＝留抵）；④⑤ 每个要发票的客户、开了票的供应商：未开票（未收票）＝期初＋本期要开的－已开的。', last_col, height=60)
    period_line(ws, 3, last_col)
    x, j = r.xx, r.jx
    nx = f'COUNTIFS({x("use")},1,{x("party_i")},0,{per(x("date_u"))})+COUNTIFS({j("use")},1,{j("party_i")},0,{per(j("date_u"))})'
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', f'=IF({nx}=0,"✔ 本期的发票都认出了单位","✘ 有发票没认出对方单位：到录入本发票表看红字，手选「对应单位」")')
    ws['A4'].border = Border()
    cf_bad(ws, 'A4', 'LEFT($A$4,1)="✘"')
    section(ws, 6, '① 本期销项（按税率）')
    heads(ws, 7, 'A', ['税率', '张数', '金额', '税额', '价税合计'], height=22)
    widths(ws, {'A': 16, 'B': 8, 'C': 14, 'D': 13, 'E': 14, 'F': 2, 'G': 16, 'H': 8, 'I': 14, 'J': 13, 'K': 14, 'L': 14, 'M': 14})
    band = lambda rv: f'{x("rate_u")},">="&{rv - 0.0005},{x("rate_u")},"<"&{rv + 0.0005}'
    tot = lambda col_: f'SUMIFS({x(col_)},{x("use")},1,{per(x("date_u"))})'
    for k_, (rv, lab) in enumerate(zip(RATES + [None], RATE_LABELS)):
        rr = 8 + k_
        plain(ws, rr, 'A', lab)
        if rv is not None:
            plain(ws, rr, 'B', f'=COUNTIFS({x("first")},1,{band(rv)},{per(x("date_u"))})', INT)
            for colx, col_ in (('C', 'amt'), ('D', 'tax'), ('E', 'total')):
                plain(ws, rr, colx, f'=SUMIFS({x(col_)},{x("use")},1,{band(rv)},{per(x("date_u"))})', MONEY)
        else:
            plain(ws, rr, 'B', f'=COUNTIFS({x("first")},1,{per(x("date_u"))})-SUM(B8:B{rr - 1})', INT)
            for colx, col_ in (('C', 'amt'), ('D', 'tax'), ('E', 'total')):
                plain(ws, rr, colx, f'=ROUND({tot(col_)}-SUM({colx}8:{colx}{rr - 1}),2)', MONEY)
    rt = 8 + len(RATE_LABELS)
    total(ws, rt, 'A', '合计')
    for colx in 'BCDE':
        total(ws, rt, colx, f'=SUM({colx}8:{colx}{rt - 1})', INT if colx == 'B' else MONEY)
    section(ws, 6, '② 本期进项（按抵扣方式）', 'G')
    heads(ws, 7, 'G', ['抵扣方式', '张数', '金额', '税额', '价税合计', '可抵扣进项税'], height=22)
    for k_, lab in enumerate(DK_TYPES):
        rr = 8 + k_
        plain(ws, rr, 'G', lab)
        crit = f'{j("dkc")},{k_ + 1},{per(j("date_u"))}'
        plain(ws, rr, 'H', f'=COUNTIFS({j("first")},1,{crit})', INT)
        for colx, col_ in (('I', 'amt'), ('J', 'tax'), ('K', 'total'), ('L', 'ded')):
            plain(ws, rr, colx, f'=SUMIFS({j(col_)},{j("use")},1,{crit})', MONEY)
    total(ws, 11, 'G', '合计')
    for colx in 'HIJKL':
        total(ws, 11, colx, f'=SUM({colx}8:{colx}10)', INT if colx == 'H' else MONEY)
    m0 = rt + 2
    section(ws, m0, '③ 每个月（截止日那一年）')
    heads(ws, m0 + 1, 'A', ['月份', '销项金额', '销项税额', '进项金额', '可抵扣进项税', '销项－可抵扣\n（负数＝留抵）'], height=30)
    for m in range(1, 13):
        rr = m0 + 1 + m
        lo, hi = f'DATE(年份,{m},1)-1', f'DATE(年份,{m + 1},1)-1'
        mper = lambda rng_: f'{rng_},">"&{lo},{rng_},"<="&{hi}'
        plain(ws, rr, 'A', f'=年份&"年{m}月"')
        plain(ws, rr, 'B', f'=SUMIFS({x("amt")},{x("use")},1,{mper(x("date_u"))})', MONEY)
        plain(ws, rr, 'C', f'=SUMIFS({x("tax")},{x("use")},1,{mper(x("date_u"))})', MONEY)
        plain(ws, rr, 'D', f'=SUMIFS({j("amt")},{j("use")},1,{mper(j("date_u"))})', MONEY)
        plain(ws, rr, 'E', f'=SUMIFS({j("ded")},{j("use")},1,{mper(j("date_u"))})', MONEY)
        plain(ws, rr, 'F', f'=C{rr}-E{rr}', MONEY)
    mt = m0 + 14
    total(ws, mt, 'A', '全年')
    for colx in 'BCDEF':
        total(ws, mt, colx, f'=SUM({colx}{m0 + 2}:{colx}{mt - 1})', MONEY)
    l0 = mt + 2
    section(ws, l0, '④ 客户未开票（要发票的）')
    section(ws, l0, '⑤ 供应商未收票（有票的）', 'G')
    K_ = lambda key: I('kd', key)
    G_ = lambda key: I('gd2', key)
    cols1 = [('A', '客户', 16, None, K_('name')), ('B', '期初未开票', 13, MONEY, K_('ninv0')), ('C', '本期要开票', 14, MONEY, K_('needp')),
             ('D', '本期已开票', 13, MONEY, K_('invd')), ('E', '期末未开票\n（负数＝多开了）', 14, MONEY, K_('ninv1'))]
    cols2 = [('G', '供应商', 16, None, G_('name')), ('H', '期初未收票', 12, MONEY, G_('ninv0')), ('I', '本期要收票', 14, MONEY, G_('needp')),
             ('J', '本期已收票', 13, MONEY, G_('invd')), ('K', '期末未收票\n（负数＝多收了）', 14, MONEY, G_('ninv1'))]
    last1 = listing(ws, l0 + 1, N_KH, 'kd_k_i', cols1, 'O', height=30, skip=1)
    last2 = listing(ws, l0 + 1, N_GY, 'gd2_k_i', cols2, 'P', height=30, skip=1)
    total(ws, l0 + 2, 'A', '合计')
    for colx, key in (('B', 'ninv0'), ('C', 'needp'), ('D', 'invd'), ('E', 'ninv1')):
        total(ws, l0 + 2, colx, f'=SUM(kd_{key})', MONEY)
    total(ws, l0 + 2, 'G', '合计')
    for colx, key in (('H', 'ninv0'), ('I', 'needp'), ('J', 'invd'), ('K', 'ninv1')):
        total(ws, l0 + 2, colx, f'=SUM(gd2_{key})', MONEY)
    ws.freeze_panes = 'A6'
    landscape(ws)
    helper(ws, 2, 'Q', f'={l0 + 2}+MAX(1,MAX(kd_k_i),MAX(gd2_k_i))', INT)
    ws.column_dimensions['Q'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last_col}$1:${last_col}${max(last1, last2)},'{t}'!$Q$2)"
    ROWS['fph'] = dict(r0=8, rt=rt, m0=m0 + 2, mt=mt, l0=l0 + 3, lt=l0 + 2)


# ===================================================================================== 使用说明
def build_sm(ws):
    title(ws, f'{CO} · 使用说明（录入本＋报表本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide101.GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            ws.row_dimensions[x].height = max(16, 16 * (1 + len(line) // 70))
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 首页
ENTRY_TIPS = [('基础资料（设置）', JC, 'A', 23, 23), ('基础资料（仓库）', JC, WHc['tip'], WH0, WH1),
              ('基础资料（账户）', JC, ACCc['tip'], ACC0, ACC1), ('基础资料（收支类别）', JC, CATc['tip'], CAT0, CAT1),
              ('商品', SP, SPc['tip'], R0, SP1), ('客户', KH, PTc['tip'], R0, KH1), ('供应商', GY, PTc['tip'], R0, GY1),
              ('采购入库', CG, CGc['tip'], R0, CG1), ('销售出库', XS, XSc['tip'], R0, XS1), ('库存调整', TZ, TZc['tip'], R0, TZ1),
              ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1), ('固定资产', GD, GDc['tip'], R0, GD1), ('销项发票', XX, FPc['tip'], R0, XX1),
              ('进项发票', JX, FPc['tip'], R0, JX1)]


def build_home(ws, r):
    title(ws, '=公司名&" · 账务首页"', 'H', height=30)
    note(ws, '黄格改起止日期：起始日期空着＝今年 1 月 1 日（不早于开账日期），截止日期空着＝录入本【基础资料】的截止日期（那里也空着＝今天）。'
             '利润、进出、收付按起止日期，欠款、库存、资金算到截止日期。天天记的都在录入本：采购入库、销售出库、库存调整、资金台帐（每一笔钱），'
             '发票从电子税务局导出整张贴进去。两本放同一个文件夹，先打开录入本，再打开这本、点「更新链接」（「启用内容」）。点表名可以跳过去。', 'H', height=48)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(开账日期>0,"✔ 录入本已连上（开账日期："&TEXT(开账日期,"yyyy年m月d日")&"）",{no_link}),{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:H3')
    cf_bad(ws, 'A3', 'LEFT($A$3,1)="✘"')
    plain(ws, 4, 'A', '起始日期（空＝今年 1 月 1 日）').font = F_TOTAL
    plain(ws, 4, 'C', '截止日期（空＝录入本的截止日期）').font = F_TOTAL
    ws.merge_cells('E4:H4')
    plain(ws, 4, 'E', '="期间："&期间').font = F_SECTION
    widths(ws, {'A': 32, 'B': 16, 'C': 30, 'D': 16, 'E': 3, 'F': 32, 'G': 16, 'H': 12})
    ws.freeze_panes = 'A5'
    rr = 6
    section(ws, rr, '① 本期（起始日～截止日）')
    heads(ws, rr + 1, 'A', ['项目', '金额'])
    md = lambda k: f'INDEX(md_{k},1)'
    zb = ROWS['zb']
    left = [('营业收入（不含税）', '=' + md('rev'), LR), ('销售成本', '=' + md('cs'), ML), ('毛利', '=' + md('gp'), ML),
            ('毛利率', '=' + md('gpr'), ML),
            ('费用（税金及附加、销售、管理、财务）', f'={md("tax")}+{md("sell")}+{md("admin")}+{md("fin")}', LR),
            ('净利润', '=' + md('np'), LR), ('采购入库（成本）', '=SUM(sd_bv)', JXC),
            ('收客户款', f'=SUMIFS({r.zj("recv")},{per(r.zj("date_u"))})', YS),
            ('付供应商款', f'=SUMIFS({r.zj("paid")},{per(r.zj("date_u"))})', YF)]
    for i, (label, f, sh) in enumerate(left):
        c_ = plain(ws, rr + 2 + i, 'A', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, rr + 2 + i, 'B', f, PCT if label == '毛利率' else MONEY)
    section(ws, rr, '② 截止日', 'F')
    heads(ws, rr + 1, 'F', ['项目', '金额'])
    zr = lambda k: f"='{ZC}'!B{ROWS['zc'][k]}"
    right = [('应收账款（客户欠我们）', zr('ar'), YS), ('其中逾期', '=SUM(kd_u0)', YS), ('预收账款（客户先付的）', zr('adv'), YS),
             ('应付账款（我们欠供应商）', zr('ap'), YF), ('其中到期没付', '=SUM(gd2_u0)', YF), ('存货（库存成本）', zr('inv'), JXC),
             ('资金余额（所有账户）', zr('cash'), ZB), ('应交税费（负数＝留抵）', zr('tax'), ZC),
             ('还没开的票（要发票的客户）', '=SUMIF(kd_ninv1,">0")', FPH), ('还没收到的票', '=SUMIF(gd2_ninv1,">0")', FPH)]
    for i, (label, f, sh) in enumerate(right):
        c_ = plain(ws, rr + 2 + i, 'F', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, rr + 2 + i, 'G', f, MONEY)
    ROWS['home_left'] = rr + 2
    ROWS['home_right'] = rr + 2
    rr = rr + 2 + max(len(left), len(right)) + 1
    section(ws, rr, '③ 要处理的问题（录入表里红字的行数；橙色「注意」看一下就行）')
    heads(ws, rr + 1, 'A', ['录入表／报表', '红字', '注意'])
    ROWS['home_tips'] = rr + 2
    for i, (label, sh, cl, r0, r1) in enumerate(ENTRY_TIPS):
        x = rr + 2 + i
        rng_ = r.c(sh, cl, r0, r1)
        c_ = plain(ws, x, 'A', f'=HYPERLINK("[{ENTRY_FILE}]\'{sh}\'!A1","{label}")' if r.ext else label)
        if r.ext:
            c_.font = F_LINK
        plain(ws, x, 'B', f'=SUMPRODUCT((LEN({rng_})>0)*(LEFT({rng_},2)<>"注意")*(LEFT({rng_},1)<>"（"))', INT)
        plain(ws, x, 'C', f'=SUMPRODUCT((LEFT({rng_},2)="注意")*1)', INT)
        cf_bad(ws, f'B{x}', f'B{x}>0')
        cf_remind(ws, f'C{x}', f'C{x}>0')
    x = rr + 2 + len(ENTRY_TIPS)
    chk = f"'{ZC}'!B{ROWS['zc']['chk']}"
    checks = [('库存流水（负库存；库存是 0 按参考成本）', LS, '=COUNTIF(ls_tip,"负库存*")', '=COUNTIF(ls_tip,"注意*")'),
              (f'库存流水放不下（超过 {NL} 个动作）', LS, f'=MAX(0,动账数-{NL})', '=0'),
              ('资产负债表核对不是 0', ZC, f'=IF(OR(ABS(N({chk}))>0.005,ABS(N(\'{ZC}\'!C{ROWS["zc"]["chk"]}))>0.005),1,0)', '=0'),
              ('仓库库存是负数的', CK, f'=COUNTIF(wd_qty,"<-0.00005")', '=0')]
    for i, (label, sh, f1, f2) in enumerate(checks):
        y = x + i
        c_ = plain(ws, y, 'A', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, y, 'B', f1, INT)
        plain(ws, y, 'C', f2, INT)
        cf_bad(ws, f'B{y}', f'B{y}>0')
        cf_remind(ws, f'C{y}', f'C{y}>0')
    ROWS['home_checks'] = x
    section(ws, rr, '④ 资金账户（截止日余额）', 'F')
    heads(ws, rr + 1, 'F', ['账户', '余额', '类型'])
    a0 = zb['a0']
    ROWS['home_acc'] = rr + 2
    for j in range(N_ACC):
        y = rr + 2 + j
        plain(ws, y, 'F', f"='{ZB}'!A{a0 + j}&\"\"").border = Border()
        plain(ws, y, 'G', f"=IF(F{y}=\"\",\"\",'{ZB}'!H{a0 + j})", MONEY).border = Border()
        plain(ws, y, 'H', f"=IF(F{y}=\"\",\"\",'{ZB}'!B{a0 + j})").border = Border()
    lined(ws, f'F{rr + 2}:H{rr + 1 + N_ACC}', f'$F{rr + 2}<>""')
    end = max(x + len(checks), rr + 2 + N_ACC) + 1
    section(ws, end, '⑤ 报表目录（点名字跳过去）')
    for i, n in enumerate(VISIBLE[1:]):
        c_ = plain(ws, end + 1 + i, 'A', f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        c_.font = F_LINK
    ws.print_area = f'A1:H{end + len(VISIBLE)}'
    landscape(ws)
