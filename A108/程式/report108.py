"""Build A108-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests). Everything follows the 首页 dates (起始日期 B4,
截止日期 D4): flows are 起始～截止, balances and stock are as of 截止, the monthly 利润表 shows the year of 截止."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Alignment
from openpyxl.workbook.defined_name import DefinedName
from rbase108 import *
import ledger108
from ledger108 import PL, PL_ROW, PERIODS, BOLD, period_line
import stmt108
import guide108

TABS = {HOME: TAB_NAVY, LR: TAB_GREEN, ZC: TAB_GREEN, JXC: TAB_ORANGE, LS: TAB_ORANGE, ML: TAB_GREEN, DGH: TAB_PURPLE, WLH: TAB_PURPLE,
        YS: TAB_BLUE, YF: TAB_BLUE, DK: TAB_BLUE, DGS: TAB_BLUE, ZB: TAB_BLUE, FPH: TAB_PURPLE, SM: TAB_GRAY}
DG_CAP = 60              # 代购汇总 ① 最多列几个客户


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
    ledger108.build_dy(s[DY], r)
    ledger108.build_ls(s[LS], r)
    ledger108.build_sd(s[SD], r)
    ledger108.build_md(s[MD], r)
    ledger108.build_kd(s[KD], r)
    ledger108.build_gd(s[GD2], r)
    ledger108.build_wd(s[WD], r)
    ledger108.build_dd(s[DD], r)
    stmt108.build_st(s[DK], r, 'kh')
    stmt108.build_st(s[DGS], r, 'gy')
    build_lr(s[LR], r)
    build_zc(s[ZC], r)
    build_jxc(s[JXC], r)
    build_ml(s[ML], r)
    build_dgh(s[DGH], r)
    build_wlh(s[WLH], r)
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


def summary(ws, row, last_col, f):
    ws.merge_cells(f'A{row}:{last_col}{row}')
    plain(ws, row, 'A', f).font = F_PLAIN
    ws[f'A{row}'].border = Border()


# ===================================================================================== 利润表
def build_lr(ws, r):
    title(ws, '利润表（本期、本年累计、每个月；不含税）', 'O')
    note(ws, '营业收入＝自营销售的不含税金额；销售成本按移动加权平均（看【库存流水】）；盘点盘亏、损坏报废、其他出入库单独一行；只记金额的采购行（折让、返利）'
             '冲减或增加营业成本。代购收益＝交付了的代购单的服务费、差价（不含税；代购买的东西不算收入也不算成本）。费用、其他收益按【资金台帐】的收支类别'
             '（类别的「报表项目」决定进哪一行），坏账、往来款核销按【往来调整】。本期＝首页的起止日期，本年累计＝截止日期那一年的 1 月 1 日到截止日期，'
             '右边是那一年的每个月（还没到的月份空着）。', 'O', height=48)
    period_line(ws, 3, 'O', '月份是截止日期那一年')
    hdr = ['项目', '本期', '本年累计'] + [f'{m}月' for m in range(1, 13)]
    heads(ws, 4, 'A', hdr, height=22)
    widths(ws, {'A': 42, 'B': 14, 'C': 14})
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
ZC_LINES = [('h', '资产'), ('cash', '货币资金（所有资金账户）'), ('ar', '应收账款（客户欠的货款）'), ('pre', '预付账款（先付给供应商的货款）'),
            ('dgr', '应收代购款（代购余款不够、客户要补的）'), ('orec', '其他应收款（往来款：对方欠我们的）'),
            ('dc', '待查款项（资金台帐类别、单位没对上的；负数＝多收的）'), ('inv', '存货（库存成本）'), ('ta', '资产合计'),
            ('h', '负债'), ('ap', '应付账款（欠供应商的货款）'), ('adv', '预收账款（客户先付的货款）'),
            ('dgp', '预收代购款（替客户保管的代购余款）'), ('opay', '其他应付款（往来款：我们欠对方的）'), ('tax', '应交税费（负数＝留抵）'),
            ('loan', '短期借款'), ('tl', '负债合计'),
            ('h', '所有者权益'), ('cap', '实收资本（股东投入）'), ('ret', '未分配利润'), ('ret0', '    其中：开账时（倒算）'),
            ('ret1', '          开账以来的利润'), ('te', '所有者权益合计'), ('tle', '负债和所有者权益合计'),
            ('chk', '核对：资产－负债－所有者权益（应该是 0）')]
ZC_BOLD = {'ta', 'tl', 'te', 'tle', 'chk'}


def build_zc(ws, r):
    title(ws, '资产负债表（截止日期、年初）', 'D')
    note(ws, '期末＝首页截止日期那天，年初＝那一年的 1 月 1 日（开账那年＝开账那天）。每个单位的三块账分开按正负放：货款（客户欠的＝应收、先付的＝预收；'
             '欠供应商的＝应付、先付给供应商的＝预付）、代购（替客户保管的余款＝预收代购款，不够要客户补的＝应收代购款）、往来款（对方欠我们＝其他应收，'
             '我们欠对方＝其他应付）。存货＝库存流水算的自营库存成本（代购的东西不是我们的库存）。应交税费＝开账时的＋销项税额＋代购收益的税额－进项税额'
             '－交的增值税。未分配利润＝开账时倒算的（开账那天的资产－负债－实收资本）＋开账以来的净利润。最后一行核对应该是 0。', 'D', height=60)
    period_line(ws, 3, 'D')
    heads(ws, 4, 'A', ['项目', '期末（截止日）', '年初', '说明'], height=22)
    widths(ws, {'A': 46, 'B': 16, 'C': 16, 'D': 46})
    ws.freeze_panes = 'B5'
    x = r.zj
    open_eq = (f'(SUM({r.acc("open")})+SUM(kd_open)-SUM(kd_dg0)+SUM(wd_open)-SUM(gd2_open)+SUM(sd_v0)-N({r.helper("期初应交税费")})'
               f'-N({r.helper("期初借款")})-N({r.helper("期初实收资本")}))')
    notes = {'cash': '资金汇总的期末', 'ar': '应收账款表正数的加起来', 'dgp': '代购汇总的期末余款（正数）', 'orec': '往来款汇总正数的加起来',
             'inv': '进销存的期末金额', 'tax': '销项＋代购收益税额－进项－交的增值税', 'chk': '不是 0：看首页「要处理的问题」'}
    rows = {k: 5 + i for i, (k, _) in enumerate(ZC_LINES) if k != 'h'}
    for col_, d, side in (('B', '止日', 'e'), ('C', '年初点', 'y')):
        b = 'b1' if side == 'e' else 'by'
        dgb = 'dgb1' if side == 'e' else 'dgby'
        up = lambda rng_: f'{rng_},"<="&{d}'
        R_ = lambda k: f'{col_}{rows[k]}'
        f = {
            'cash': f'=ROUND(SUM({r.acc("open")})+SUMIFS({x("net")},{up(x("date_u"))})-SUMIFS({x("net")},{x("peer_i")},">0",{up(x("date_u"))}),2)',
            'ar': f'=SUMIF(kd_{b},">0")',
            'pre': f'=-SUMIF(gd2_{b},"<0")',
            'dgr': f'=-SUMIF(kd_{dgb},"<0")',
            'orec': f'=SUMIF(wd_{b},">0")',
            'dc': f'=ROUND(-SUMIFS({x("net")},{x("ok")},1,{x("cls")},0,{up(x("date_u"))}),2)',
            'inv': f'=ROUND(SUM(sd_v0)+SUMIFS(ls_dv,{up("ls_dt")}),2)',
            'ta': f'={R_("cash")}+{R_("ar")}+{R_("pre")}+{R_("dgr")}+{R_("orec")}+{R_("dc")}+{R_("inv")}',
            'ap': f'=SUMIF(gd2_{b},">0")',
            'adv': f'=-SUMIF(kd_{b},"<0")',
            'dgp': f'=SUMIF(kd_{dgb},">0")',
            'opay': f'=-SUMIF(wd_{b},"<0")',
            'tax': (f'=ROUND(N({r.helper("期初应交税费")})+SUMIFS({r.xs("tax")},{up(r.xs("date_u"))})-SUMIFS({r.cg("tax")},{up(r.cg("date_u"))})'
                    f'+SUMIFS({r.dg("inct")},{r.dg("d_u")},">0",{up(r.dg("d_u"))})+SUMIFS({x("net")},{x("cls")},9,{up(x("date_u"))}),2)'),
            'loan': f'=ROUND(N({r.helper("期初借款")})+SUMIFS({x("net")},{x("cls")},5,{up(x("date_u"))}),2)',
            'tl': f'={R_("ap")}+{R_("adv")}+{R_("dgp")}+{R_("opay")}+{R_("tax")}+{R_("loan")}',
            'cap': f'=ROUND(N({r.helper("期初实收资本")})+SUMIFS({x("net")},{x("cls")},6,{up(x("date_u"))}),2)',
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
    title(ws, '进销存（自营库存，按型号；金额是成本）', last_col)
    note(ws, '每个有进出或者有库存的型号一行。期初＝起始日以前（含开账时的期初库存），采购入库＝本期买进来的（退货给供应商的减掉），销售出库＝本期卖出去的'
             '（客户退货减掉）和它的成本，其他＝盘点盘盈盘亏、损坏报废、其他出入库，期末＝期初＋入库－出库＋其他。成本按移动加权平均，每一笔看【库存流水】。'
             '替客户代购的东西不在这里（看【代购汇总】）。', last_col, height=48)
    period_line(ws, 3, last_col)
    summary(ws, 4, last_col, '="共 "&MAX(sd_k)&" 个型号；期末库存成本 "&' + money_text('SUM(sd_ve)'))
    S = lambda key: I('sd', key)
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '型号', 16, None, S('model')), ('C', '品名', 18, None, S('name')),
            ('D', '单位', 6, None, S('unit')), ('E', '期初数量', 10, QTY, S('qs')), ('F', '期初金额', 13, MONEY, S('vs')),
            ('G', '采购入库\n数量', 10, QTY, S('bq')), ('H', '采购入库\n金额', 13, MONEY, S('bv')),
            ('I', '销售出库\n数量', 10, QTY, S('sq')), ('J', '销售成本', 13, MONEY, S('sv')),
            ('K', '盘点损坏等\n数量（＋入－出）', 12, QTY, S('oq')), ('L', '盘点损坏等\n金额', 12, MONEY, S('ov')),
            ('M', '期末数量', 10, QTY, S('qe')), ('N', '期末金额', 13, MONEY, S('ve')), ('O', '期末均价', 10, NUM4, S('avg'))]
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
    ROWS['jxc'] = dict(list0=7, cols={k: c[0] for k, c in zip(['seq', 'model', 'name', 'unit', 'qs', 'vs', 'bq', 'bv', 'sq', 'sv', 'oq', 'ov',
                                                                'qe', 've', 'avg'], cols)})


# ===================================================================================== 销售毛利
def build_ml(ws, r):
    last_col = 'P'
    title(ws, '销售毛利（自营销售，按型号、按客户；不含税）', last_col)
    note(ws, '销售收入＝自营销售的不含税金额（客户退货、折让减掉），销售成本＝出库时的移动加权平均成本（看【库存流水】），毛利＝收入－成本。'
             '只记金额的销售行（折让、运费等）没有型号，算在按型号的「只记金额的」一行、算在按客户那家客户。代购的收益不在这里（看【代购汇总】，'
             '利润表单独一行）；盘点盘亏、损坏报废在利润表单独一行。', last_col, height=48)
    period_line(ws, 3, last_col)
    section(ws, 4, '① 按型号')
    section(ws, 4, '② 按客户', 'J')
    S = lambda key: I('sd', key)
    gpr = lambda p: (lambda i, x: f'IF(ABS(INDEX({p}_rev,{i}))<0.005,"",INDEX({p}_gp,{i})/INDEX({p}_rev,{i}))')
    cols1 = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '型号', 16, None, S('model')), ('C', '品名', 16, None, S('name')),
             ('D', '销售数量', 10, QTY, S('sq')), ('E', '销售收入', 13, MONEY, S('rev')), ('F', '销售成本', 13, MONEY, S('sv')),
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
    helper(ws, 2, 'T', '=7+MAX(1,MAX(sd_k_m),MAX(kd_k_m))', INT)
    ws.column_dimensions['T'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$P$1:$P${max(last1, last2)},'{t}'!$T$2)"
    ROWS['ml'] = dict(list0=8, tot=6, only=7)


# ===================================================================================== 代购汇总
def build_dgh(ws, r):
    last_col = 'M'
    title(ws, '代购汇总（客户先付钱、委托我们代买的；期间在【首页】改）', last_col)
    note(ws, '① 按客户：期初代购余款＋本期收的代购款－退还的－替他买的（代购采购）－代购收益（服务费、差价）＋调整（代购余款抵货款、货款转代购款）＝期末余款，'
             '正数＝钱还在我们这里（资产负债表的预收代购款），负数＝客户要补（应收代购款）。② 按代购单（本期有进出、还没交付、或者还有待补款的）：'
             '已采购、收益、应扣客户款（＝已采购＋收益）到截止日；客户的代购款按单的先后扣（先登的单先扣），扣不够的是待客户补。'
             '代购的东西不进库存，代购采购的钱照样欠供应商（在应付账款里）。', last_col, height=60)
    period_line(ws, 3, last_col)
    summary(ws, 4, last_col, ('="替客户保管的代购余款 "&' + money_text('SUMIF(kd_dgb1,">0")') + '&"，客户要补的 "&'
                              + money_text('-SUMIF(kd_dgb1,"<0")') + '&"；本期代购收益（含税）"&' + money_text('SUM(kd_dginc)')
                              + '&"，不含税 "&' + money_text('SUM(kd_dgincn)')))
    section(ws, 5, f'① 按客户（最多列 {DG_CAP} 个）')
    K_ = lambda key: I('kd', key)
    cols1 = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '客户', 16, None, K_('name')),
             ('C', '期初代购余款', 13, MONEY, K_('dgb0')), ('D', '本期收代购款', 13, MONEY, K_('dgin')),
             ('E', '本期退还', 12, MONEY, K_('dgout')), ('F', '本期代购采购', 13, MONEY, K_('dgbuy')),
             ('G', '本期代购收益', 12, MONEY, K_('dginc')), ('H', '本期调整\n（转货款等）', 12, MONEY, K_('dgadj')),
             ('I', '期末代购余款\n（负数＝客户要补）', 14, MONEY, K_('dgb1')), ('J', '进行中的\n代购单', 9, INT, K_('dgopen'))]
    last1 = listing(ws, 6, DG_CAP, 'kd_k_dg', cols1, 'O', height=36, skip=1)
    total(ws, 7, 'A')
    total(ws, 7, 'B', '合计')
    for colx, key in (('C', 'dgb0'), ('D', 'dgin'), ('E', 'dgout'), ('F', 'dgbuy'), ('G', 'dginc'), ('H', 'dgadj'), ('I', 'dgb1'),
                      ('J', 'dgopen')):
        total(ws, 7, colx, f'=SUM(kd_{key})', INT if key == 'dgopen' else MONEY)
    cf_bad(ws, f'I8:I{last1}', 'AND(ISNUMBER(I8),I8<-0.005)')
    top2 = last1 + 2
    section(ws, top2, '② 按代购单')
    Dd = lambda key: I('dd', key)
    cols2 = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '代购单号', 16, None, Dd('no')),
             ('C', '下单日期', 13, DATE, lambda i, x: nz_date(f'INDEX(dd_date,{i})')), ('D', '客户', 13, None, Dd('party')),
             ('E', '代购内容', 12, None, Dd('content')), ('F', '计费方式', 13, None, Dd('mode')),
             ('G', '已采购\n（到截止日）', 12, MONEY, Dd('c1')), ('H', '代购收益', 12, MONEY, Dd('i1')),
             ('I', '应扣客户款', 14, MONEY, Dd('ch1')), ('J', '已用预付款扣', 12, MONEY, Dd('paid1')),
             ('K', '待客户补', 12, MONEY, Dd('due1')), ('L', '交付日期', 12, DATE, lambda i, x: nz_date(f'INDEX(dd_d_u,{i})')),
             ('M', '进度', 16, None, Dd('state'))]
    last2 = listing(ws, top2 + 1, N_DG, 'dd_k', cols2, 'P', height=36)
    cf_remind(ws, f'K{top2 + 2}:K{last2}', f'N(K{top2 + 2})>0.005')
    ws.column_dimensions['E'].width = 18
    ws.freeze_panes = 'A6'
    landscape(ws)
    helper(ws, 2, 'Q', f'={top2 + 1}+MAX(1,MAX(dd_k))', INT)
    ws.column_dimensions['Q'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$M$1:$M${last2},'{t}'!$Q$2)"
    ROWS['dgh'] = dict(list1=8, tot1=7, list2=top2 + 2)


# ===================================================================================== 往来款汇总
def build_wlh(ws, r):
    last_col = 'I'
    title(ws, '往来款汇总（借款、押金、员工借支等；跟货款、代购分开）', last_col)
    note(ws, '① 每个有往来款的单位一行（客户、供应商、其他往来单位）：期初＋本期增加（我们付出去、借出去的）－本期减少（收回来的、对方借给我们的）'
             '＋调整（往来款抵货款、核销）＝期末，正数＝对方欠我们（其他应收款），负数＝我们欠对方（其他应付款）。往来款在【资金台帐】选往来款的类别'
             '（借出款、借入款、押金保证金、员工借支、其他往来）并填单位。② 银行借款、股东投入（不分单位）。', last_col, height=48)
    period_line(ws, 3, last_col)
    z = r.zj
    section(ws, 4, '② 借款、股东投入')
    heads(ws, 5, 'A', ['', '项目', '期初', '本期增加', '本期减少', '期末'], height=22)
    for k_, (lab, cls, h0) in enumerate((('短期借款（银行借款）', 5, '期初借款'), ('实收资本（股东投入）', 6, '期初实收资本'))):
        rr = 6 + k_
        bal = lambda d: f'ROUND(N({r.helper(h0)})+SUMIFS({z("net")},{z("cls")},{cls},{upto(z("date_u"), d)}),2)'
        plain(ws, rr, 'B', lab)
        plain(ws, rr, 'C', '=' + bal('起前'), MONEY)
        plain(ws, rr, 'D', f'=SUMIFS({z("net")},{z("cls")},{cls},{z("net")},">0",{per(z("date_u"))})', MONEY)
        plain(ws, rr, 'E', f'=-SUMIFS({z("net")},{z("cls")},{cls},{z("net")},"<0",{per(z("date_u"))})', MONEY)
        plain(ws, rr, 'F', '=' + bal('止日'), MONEY)
    section(ws, 9, '① 按单位（正数＝对方欠我们，负数＝我们欠对方）')
    summary(ws, 10, last_col, ('="其他应收（对方欠我们）"&' + money_text('SUMIF(wd_b1,">0")') + '&"，其他应付（我们欠对方）"&'
                               + money_text('-SUMIF(wd_b1,"<0")')))
    W = lambda key: I('wd', key)
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)),
            ('B', '单位类型', 16, None, lambda i, x: f'CHOOSE(INDEX(wd_typ,{i}),"客户","供应商","其他往来单位")'),
            ('C', '单位', 16, None, W('name')), ('D', '期初', 13, MONEY, W('b0')),
            ('E', '本期增加\n（付出、借出）', 13, MONEY, W('up')), ('F', '本期减少\n（收回、借入）', 13, MONEY, W('dn')),
            ('G', '本期调整\n（抵账、核销）', 13, MONEY, W('adj')), ('H', '期末', 13, MONEY, W('b1')),
            ('I', '状态', 14, None, lambda i, x: (f'IF(ABS(INDEX(wd_b1,{i}))<0.005,"已结清",IF(INDEX(wd_b1,{i})>0,"对方欠我们",'
                                                 f'"我们欠对方"))'))]
    last = listing(ws, 11, N_WD, 'wd_k', cols, 'K', height=36, skip=1)
    total(ws, 12, 'A')
    total(ws, 12, 'B', '合计')
    total(ws, 12, 'C')
    for colx, key in (('D', 'b0'), ('E', 'up'), ('F', 'dn'), ('G', 'adj'), ('H', 'b1')):
        total(ws, 12, colx, f'=SUM(wd_{key})', MONEY)
    total(ws, 12, 'I')
    ws.freeze_panes = 'A6'
    landscape(ws)
    print_rows(ws, 'L', 12, 'wd_k', last_col, last)
    ROWS['wlh'] = dict(loan=6, cap=7, tot=12, list0=13)


# ===================================================================================== 应收账款 / 应付账款
def build_party(ws, r, kind):
    kh = kind == 'kh'
    who, p = ('客户', 'kd') if kh else ('供应商', 'gd2')
    v, od = ('收', '逾期') if kh else ('付', '到期没付')
    Ix = lambda key: I(p, key)
    if kh:
        cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', who, 16, None, Ix('name')),
                ('C', '期初应收', 13, MONEY, Ix('b0')), ('D', '本期销售', 13, MONEY, Ix('sale')), ('E', '本期收款', 13, MONEY, Ix('rcv')),
                ('F', '本期调整\n（抵账、核销）', 12, MONEY, Ix('adjp')), ('G', '期末应收\n（负数＝预收）', 14, MONEY, Ix('b1'))]
    else:
        cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', who, 16, None, Ix('name')),
                ('C', '期初应付', 13, MONEY, Ix('b0')), ('D', '本期采购\n（自营）', 13, MONEY, Ix('pown')),
                ('E', '本期采购\n（代购）', 12, MONEY, Ix('pdg')), ('F', '本期付款', 13, MONEY, Ix('pay')),
                ('G', '本期调整\n（抵账）', 12, MONEY, Ix('adjp')), ('H', '期末应付\n（负数＝预付）', 14, MONEY, Ix('b1'))]
    n0 = len(cols)
    L_ = lambda k: CL(n0 + 1 + k)
    cols += [(L_(0), '还没到期', 12, MONEY, Ix('nd')),
             (L_(1), f'{od}\n30 天内', 11, MONEY, lambda i, x: f'INDEX({p}_u0,{i})-INDEX({p}_u30,{i})'),
             (L_(2), f'{od}\n31～60 天', 11, MONEY, lambda i, x: f'INDEX({p}_u30,{i})-INDEX({p}_u60,{i})'),
             (L_(3), f'{od}\n61～90 天', 11, MONEY, lambda i, x: f'INDEX({p}_u60,{i})-INDEX({p}_u90,{i})'),
             (L_(4), f'{od}\n90 天以上', 11, MONEY, Ix('u90')),
             (L_(5), f'最近一次{v}款', 12, DATE, lambda i, x: nz_date(f'INDEX({p}_last,{i})'))]
    if kh:
        cols.append((L_(6), '代购余款\n（另见代购汇总）', 13, MONEY, Ix('dgb1')))
    cols.append((CL(len(cols) + 1), '往来款\n（另见往来款汇总）', 13, MONEY, Ix('wl1')))
    cols.append((CL(len(cols) + 1), '联系人', 10, None, Ix('contact')))
    last_col = cols[-1][0]
    title(ws, f'{"应收" if kh else "应付"}账款（按{who}的货款；期间、截止日期在【首页】改）', last_col)
    note(ws, (f'每个货款有往来的{who}一行。期初＝起始日以前{"欠我们" if kh else "我们欠他"}的货款（含【{who}】表的期初），本期{"销售" if kh else "采购"}'
              f'{"" if kh else "分自营进货和替客户代购的"}，本期{v}款＝【资金台帐】{"收货款" if kh else "付货款"}，本期调整＝【往来调整】的抵账、核销，'
              f'期末＝期初＋本期{"销售" if kh else "采购"}－本期{v}款＋调整。{od}按账期（天）算，这家所有的{v}款先冲最早到期的。'
              + ('代购余款、往来款是另外两块账，列在右边方便看，不算在应收里。' if kh else '往来款（押金等）是另外一块账，列在右边方便看。')),
         last_col, height=48)
    period_line(ws, 3, last_col)
    tot_b1 = f'SUMIF({p}_b1,{chr(34)}>0{chr(34)})'
    summary(ws, 4, last_col, f'="共 "&MAX({p}_k)&" 个{who}；期末{"客户欠我们" if kh else "我们欠供应商"} "&{money_text(tot_b1)}'
                             f'&"，其中{od} "&{money_text(f"SUM({p}_u0)")}&"，{od} 30 天以上 "&{money_text(f"SUM({p}_u30)")}')
    n = N_KH if kh else N_GY
    hid = CL(len(cols) + 2)
    last = listing(ws, 5, n, f'{p}_k', cols, hid, height=60, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    keys = {c[0]: c for c in cols}
    sums = {'b0': None, 'sale': None, 'rcv': None, 'adjp': None, 'b1': None, 'pown': None, 'pdg': None, 'pay': None, 'nd': None,
            'u90': None, 'dgb1': None, 'wl1': None}
    colkey = {}
    for c in cols[2:]:
        fn = c[4]
        for k in sums:
            if fn(1, 1) == f'INDEX({p}_{k},1)':
                colkey[c[0]] = k
    for c in cols[2:]:
        colx = c[0]
        if colx in colkey:
            total(ws, 6, colx, f'=SUM({p}_{colkey[colx]})', MONEY)
        elif c[1].startswith(od):
            lo_, hi_ = {f'{od}\n30 天内': ('u0', 'u30'), f'{od}\n31～60 天': ('u30', 'u60'), f'{od}\n61～90 天': ('u60', 'u90')}[c[1]]
            total(ws, 6, colx, f'=SUM({p}_{lo_})-SUM({p}_{hi_})', MONEY)
        else:
            total(ws, 6, colx)
    od_cols = [c[0] for c in cols if c[1].startswith(od)]
    cf_remind(ws, f'{od_cols[0]}7:{od_cols[-1]}{last}', f'N({od_cols[0]}7)>0.005')
    ws.freeze_panes = 'C7'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, CL(len(cols) + 3), 6, f'{p}_k', last_col, last)
    names = ['seq', 'name'] + ([('b0'), 'sale', 'rcv', 'adjp', 'b1'] if kh else ['b0', 'pown', 'pdg', 'pay', 'adjp', 'b1'])
    names += ['nd', 'b30', 'b60', 'b90', 'u90', 'last'] + (['dgb1'] if kh else []) + ['wl1', 'contact']
    ROWS[f'party_{kind}'] = dict(list0=7, cols=dict(zip(names, [c[0] for c in cols])))


# ===================================================================================== 资金汇总
def build_zb(ws, r):
    last_col = 'I'
    title(ws, '资金汇总（每个账户的收支、余额；期间在【首页】改）', last_col)
    note(ws, '① 每个账户：期初余额（起始日以前，含【基础资料】的期初余额）＋本期收入－本期支出＋转入－转出＝期末余额，跟资金台帐那个账户记到截止日的余额一样。'
             '内部转账（账户之间倒钱）只算转入、转出。② 本期每个收支类别的收入、支出。这不是利润表：收付货款、代购款、往来款、借款、股东投入都算在里面。',
             last_col, height=36)
    period_line(ws, 3, last_col)
    z = r.zj
    pz = per(z('date_u'))
    section(ws, 5, '① 账户')
    heads(ws, 6, 'A', ['账户', '类型', '期初余额', '本期收入', '本期支出', '转入（内部转账）', '转出（内部转账）', '期末余额', '账号'], height=36)
    at = 7
    a0 = at + 1
    for jj in range(1, N_ACC + 1):
        x = a0 + jj - 1
        g = lambda body: f'=IF($A{x}="","",{body})'
        plain(ws, x, 'A', f'=TRIM(INDEX({r.acc("name")},{jj})&"")').border = Border()
        plain(ws, x, 'B', g(f'TRIM(INDEX({r.acc("type")},{jj})&"")')).border = Border()
        plain(ws, x, 'C', g(f'ROUND(N(INDEX({r.acc("open")},{jj}))+SUMIFS({z("net")},{z("acct_i")},{jj},{z("date_u")},"<="&起前)'
                            f'-SUMIFS({z("net")},{z("peer_i")},{jj},{z("date_u")},"<="&起前),2)'), MONEY).border = Border()
        plain(ws, x, 'D', g(f'SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},0,{z("net")},">0",{pz})'), MONEY).border = Border()
        plain(ws, x, 'E', g(f'-SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},0,{z("net")},"<0",{pz})'), MONEY).border = Border()
        plain(ws, x, 'F', g(f'SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},">0",{z("net")},">0",{pz})'
                            f'-SUMIFS({z("net")},{z("peer_i")},{jj},{z("net")},"<0",{pz})'), MONEY).border = Border()
        plain(ws, x, 'G', g(f'-SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},">0",{z("net")},"<0",{pz})'
                            f'+SUMIFS({z("net")},{z("peer_i")},{jj},{z("net")},">0",{pz})'), MONEY).border = Border()
        plain(ws, x, 'H', g(f'ROUND(C{x}+D{x}-E{x}+F{x}-G{x},2)'), MONEY).border = Border()
        plain(ws, x, 'I', g(f'INDEX({r.acc("no")},{jj})&""')).border = Border()
    a1 = a0 + N_ACC - 1
    lined(ws, f'A{a0}:I{a1}', f'$A{a0}<>""')
    total(ws, at, 'A', '合计')
    total(ws, at, 'B')
    for cc in 'CDEFGH':
        total(ws, at, cc, f'=SUM({cc}{a0}:{cc}{a1})', MONEY)
    total(ws, at, 'I')
    ROWS['zb'] = dict(a0=a0, at=at)
    s0 = a1 + 2
    section(ws, s0, '② 本期收支类别（有收支的）')
    heads(ws, s0 + 1, 'A', ['收支类别', '类型', '收入', '支出', '收入－支出', '笔数'], height=24)
    i1 = s0 + 2
    for jj in range(1, N_CAT + 1):
        x = i1 + jj - 1
        e = lambda k: r.cell(JC, CATc[k], CAT0 + jj - 1)
        helper(ws, x, 'K', f'=IF(TRIM({e("name")}&"")="",0,IF(COUNTIFS({z("cat_i")},{jj},{z("ok")},1,{pz})>0,1,0))', INT)
        helper(ws, x, 'L', f'=SUM($K${i1}:K{x})', INT)
        helper(ws, x, 'M', f'=IFERROR(MATCH({jj},$L${i1}:$L${i1 + N_CAT - 1},0),0)', INT)
        it = f'$M{x}'
        g = lambda body: f'=IF({it}=0,"",{body})'
        plain(ws, x, 'A', g(f'INDEX({r.cat("name")},{it})&""')).border = Border()
        plain(ws, x, 'B', g(f'INDEX({r.cat("type")},{it})&""')).border = Border()
        plain(ws, x, 'C', g(f'SUMIFS({z("net")},{z("cat_i")},{it},{z("net")},">0",{z("peer_i")},0,{pz})'), MONEY).border = Border()
        plain(ws, x, 'D', g(f'-SUMIFS({z("net")},{z("cat_i")},{it},{z("net")},"<0",{z("peer_i")},0,{pz})'), MONEY).border = Border()
        plain(ws, x, 'E', g(f'ROUND(C{x}-D{x},2)'), MONEY).border = Border()
        plain(ws, x, 'F', g(f'COUNTIFS({z("cat_i")},{it},{z("ok")},1,{pz})'), INT).border = Border()
    i9 = i1 + N_CAT - 1
    lined(ws, f'A{i9 - N_CAT + 1}:F{i9}', f'$M{i1}>0')
    for cc in 'KLM':
        ws.column_dimensions[cc].hidden = True
    ROWS['zb']['cat0'] = i1
    widths(ws, {'A': 18, 'B': 12, 'C': 14, 'D': 14, 'E': 14, 'F': 15, 'G': 15, 'H': 15, 'I': 22})
    helper(ws, 2, 'N', f'={i1 - 1}+MAX(1,MAX(L{i1}:L{i9}))', INT)
    ws.column_dimensions['N'].hidden = True
    ws.freeze_panes = 'B5'
    landscape(ws)
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$I$1:$I${i9},'{t}'!$N$2)"


# ===================================================================================== 发票汇总
def build_fph(ws, r):
    last_col = 'P'
    title(ws, '发票汇总（开出、收到的发票；期间在【首页】改）', last_col)
    note(ws, '把电子税务局导出的发票整张贴到录入本【销项发票】【进项发票】，这里自动汇总。① 本期按税率：张数、金额、税额、价税合计（作废的不算，红字发票照算；'
             '基础信息格式没有税率就按税额÷金额）。② 截止日期那一年每个月。③ 按客户（要开票的、或者开了票的）：未开票＝期初未开票＋要开票的销售和代购'
             '（代购单要发票的：替他买的＋收益）－已开的发票；④ 按供应商（专票、普票的采购，含代购采购）：未收票＝期初未收票＋采购－已收的发票。',
             last_col, height=48)
    period_line(ws, 3, last_col)
    x, j = r.xx, r.jx
    nx = f'COUNTIFS({x("use")},1,{x("party_i")},0,{per(x("date_u"))})+COUNTIFS({j("use")},1,{j("party_i")},0,{per(j("date_u"))})'
    summary(ws, 4, last_col, f'=IF({nx}=0,"✔ 本期的发票都认出了对方单位","✘ 有发票没认出对方单位：到录入本发票表看红字，手选「对应单位」")')
    cf_bad(ws, 'A4', 'LEFT($A$4,1)="✘"')
    section(ws, 6, '① 本期按税率')
    heads(ws, 7, 'A', ['税率', '销项张数', '销项金额', '销项税额', '销项价税合计', '进项张数', '进项金额', '进项税额', '进项价税合计',
                       '销项税额－进项税额'], height=30)
    for k, lab in enumerate(RATE_LABELS, 1):
        rr = 7 + k
        xc = lambda F: f'{F("rb")},{k},{per(F("date_u"))}'
        plain(ws, rr, 'A', lab)
        plain(ws, rr, 'B', f'=COUNTIFS({x("first")},1,{xc(x)})', INT)
        plain(ws, rr, 'C', f'=SUMIFS({x("amt")},{x("use")},1,{xc(x)})', MONEY)
        plain(ws, rr, 'D', f'=SUMIFS({x("tax")},{x("use")},1,{xc(x)})', MONEY)
        plain(ws, rr, 'E', f'=SUMIFS({x("total")},{x("use")},1,{xc(x)})', MONEY)
        plain(ws, rr, 'F', f'=COUNTIFS({j("first")},1,{xc(j)})', INT)
        plain(ws, rr, 'G', f'=SUMIFS({j("amt")},{j("use")},1,{xc(j)})', MONEY)
        plain(ws, rr, 'H', f'=SUMIFS({j("tax")},{j("use")},1,{xc(j)})', MONEY)
        plain(ws, rr, 'I', f'=SUMIFS({j("total")},{j("use")},1,{xc(j)})', MONEY)
        plain(ws, rr, 'J', f'=ROUND(D{rr}-H{rr},2)', MONEY)
    tr0 = 8 + len(RATE_LABELS)
    total(ws, tr0, 'A', '合计')
    for cc in 'BCDEFGHIJ':
        total(ws, tr0, cc, f'=SUM({cc}8:{cc}{tr0 - 1})', INT if cc in 'BF' else MONEY)
    m_sec = tr0 + 2
    section(ws, m_sec, '="② 按月（截止日期那一年："&YEAR(止日)&" 年）"')
    heads(ws, m_sec + 1, 'A', ['月份', '销项价税合计', '销项税额', '进项价税合计', '进项税额', '销项税额－进项税额', '销项张数', '进项张数'], height=30)
    m0 = m_sec + 2
    for m in range(1, 13):
        rr = m0 + m - 1
        helper(ws, rr, 'W', f'=DATE(YEAR(止日),{m},1)', DATE)
        helper(ws, rr, 'X', f'=DATE(YEAR(止日),{m + 1},1)-1', DATE)
        inm = lambda rng_: f'{rng_},">="&$W{rr},{rng_},"<="&$X{rr}'
        plain(ws, rr, 'A', f'=YEAR(止日)&"年{m}月"')
        plain(ws, rr, 'B', f'=SUMIFS({x("total")},{x("use")},1,{inm(x("date_u"))})', MONEY)
        plain(ws, rr, 'C', f'=SUMIFS({x("tax")},{x("use")},1,{inm(x("date_u"))})', MONEY)
        plain(ws, rr, 'D', f'=SUMIFS({j("total")},{j("use")},1,{inm(j("date_u"))})', MONEY)
        plain(ws, rr, 'E', f'=SUMIFS({j("tax")},{j("use")},1,{inm(j("date_u"))})', MONEY)
        plain(ws, rr, 'F', f'=ROUND(C{rr}-E{rr},2)', MONEY)
        plain(ws, rr, 'G', f'=COUNTIFS({x("first")},1,{inm(x("date_u"))})', INT)
        plain(ws, rr, 'H', f'=COUNTIFS({j("first")},1,{inm(j("date_u"))})', INT)
    mt = m0 + 12
    total(ws, mt, 'A', '全年')
    for cc in 'BCDEFGH':
        total(ws, mt, cc, f'=SUM({cc}{m0}:{cc}{mt - 1})', INT if cc in 'GH' else MONEY)
    ws.column_dimensions['W'].hidden = True
    ws.column_dimensions['X'].hidden = True
    top = mt + 2
    sec = []
    for kind, label, verb, c0, hid in (('kh', '③ 按客户（要开票的、或者开了票的）', '开', 'A', 'R'),
                                       ('gy', '④ 按供应商（要收票的、或者收了票的）', '收', 'I', 'S')):
        p = 'kd' if kind == 'kh' else 'gd2'
        section(ws, top, label, c0)
        P = lambda key: I(p, key)
        cc0 = CI(c0)
        cols = [(CL(cc0), '序号', None, INT, lambda i, xx: str(xx)), (CL(cc0 + 1), '客户' if kind == 'kh' else '供应商', None, None, P('name')),
                (CL(cc0 + 2), f'期初未{verb}票', None, MONEY, P('ninv0')), (CL(cc0 + 3), f'本期应{verb}票', None, MONEY, P('needp')),
                (CL(cc0 + 4), f'本期已{verb}票', None, MONEY, P('invd')), (CL(cc0 + 5), f'期末未{verb}票', None, MONEY, P('ninv1')),
                (CL(cc0 + 6), '状态', None, None, lambda i, xx: (f'IF(ABS(INDEX({p}_ninv1,{i}))<0.005,"已{verb}齐",IF(INDEX({p}_ninv1,{i})>0,'
                                                               f'"还要{verb} "&{money_text(f"INDEX({p}_ninv1,{i})")},"多{verb}了 "&'
                                                               f'{money_text(f"-INDEX({p}_ninv1,{i})")}))'))]
        n = N_KH if kind == 'kh' else N_GY
        last = listing(ws, top + 1, n, f'{p}_k_i', cols, hid, height=30)
        sc = cols[-1][0]
        cf_remind(ws, f'{sc}{top + 2}:{sc}{last}', f'LEFT({sc}{top + 2},2)="还要"')
        cf_bad(ws, f'{sc}{top + 2}:{sc}{last}', f'LEFT({sc}{top + 2},1)="多"')
        sec.append(dict(top=top, list0=top + 2, last=last, c0=c0))
    widths(ws, {'A': 10, 'B': 14, 'C': 13, 'D': 13, 'E': 14, 'F': 14, 'G': 13, 'H': 14, 'I': 13, 'J': 14, 'K': 13, 'L': 13, 'M': 13,
                'N': 13, 'O': 14})
    ROWS['fph'] = dict(r0=8, tot=tr0, m0=m0, mt=mt, sec=sec)
    ws.freeze_panes = 'A5'
    landscape(ws)
    helper(ws, 2, 'T', f'={top + 1}+MAX(1,MAX(kd_k_i),MAX(gd2_k_i))', INT)
    ws.column_dimensions['T'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$O$1:$O${max(s_['last'] for s_ in sec)},'{t}'!$T$2)"


# ===================================================================================== 使用说明
def build_sm(ws):
    title(ws, f'{CO} · 使用说明（录入本＋报表本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide108.GUIDE:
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
ENTRY_TIPS = [('基础资料（设置）', JC, 'A', 21, 21), ('基础资料（账户）', JC, ACCc['tip'], ACC0, ACC1),
              ('基础资料（其他往来单位）', JC, OTc['tip'], OT0, OT1), ('基础资料（收支类别）', JC, CATc['tip'], CAT0, CAT1),
              ('商品', SP, SPc['tip'], R0, SP1), ('客户', KH, KHc['tip'], R0, KH1), ('供应商', GY, GYc['tip'], R0, GY1),
              ('采购', CG, CGc['tip'], R0, CG1), ('销售', XS, XSc['tip'], R0, XS1), ('代购单', DG, DGc['tip'], R0, DG1),
              ('库存调整', TZ, TZc['tip'], R0, TZ1), ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1), ('往来调整', WT, WTc['tip'], R0, WT1),
              ('销项发票', XX, FPc['tip'], R0, XX1), ('进项发票', JX, FPc['tip'], R0, JX1)]


def build_home(ws, r):
    title(ws, '=公司名&" · 账务首页"', 'H', height=30)
    note(ws, '黄格改起止日期：起始日期空着＝今年 1 月 1 日，截止日期空着＝录入本【基础资料】的截止日期（那里也空着＝今天）。本期的收入、费用、收付款按起止日期，'
             '欠款、代购余款、往来款、库存、资金都算到截止日期。每个客户的账分三块：货款（应收账款）、代购（代购汇总）、往来款（往来款汇总），对账单三块分开列。'
             '天天记的都在录入本：采购、销售、代购单、资金台帐，发票从电子税务局导出整张贴进去。两本放同一个文件夹，先打开录入本，再打开这本、点「更新链接」'
             '（「启用内容」）。点表名可以跳过去。', 'H', height=60)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(开账日期>0,"✔ 录入本已连上（开账日期："&TEXT(开账日期,"yyyy年m月d日")&"）",{no_link}),{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:H3')
    cf_bad(ws, 'A3', 'LEFT($A$3,1)="✘"')
    plain(ws, 4, 'A', '起始日期（空＝今年 1 月 1 日）').font = F_TOTAL
    plain(ws, 4, 'C', '截止日期（空＝录入本的截止日期）').font = F_TOTAL
    ws.merge_cells('E4:H4')
    plain(ws, 4, 'E', '="期间："&期间').font = F_SECTION
    widths(ws, {'A': 34, 'B': 16, 'C': 30, 'D': 16, 'E': 3, 'F': 34, 'G': 16, 'H': 12})
    ws.freeze_panes = 'A5'
    rr = 6
    section(ws, rr, '① 本期（起始日～截止日）')
    heads(ws, rr + 1, 'A', ['项目', '金额'])
    lr = ROWS['lr']
    z = r.zj
    left = [('营业收入（自营销售，不含税）', f"='{LR}'!B{lr['rev']}", LR), ('销售毛利', f"='{LR}'!B{lr['gp']}", LR),
            ('代购收益（不含税）', f"='{LR}'!B{lr['dgi']}", LR),
            ('费用（税金及附加、销售、管理、财务）', f"='{LR}'!B{lr['tax']}+'{LR}'!B{lr['sell']}+'{LR}'!B{lr['admin']}+'{LR}'!B{lr['fin']}", LR),
            ('净利润', f"='{LR}'!B{lr['np']}", LR),
            ('收客户货款', f'=SUMIFS({z("recv")},{per(z("date_u"))})', ZB), ('付供应商货款', f'=SUMIFS({z("paid")},{per(z("date_u"))})', ZB),
            ('收代购款（扣掉退还的）', f'=SUMIFS({z("dgk")},{per(z("date_u"))})', DGH)]
    for i, (label, f, sh) in enumerate(left):
        c_ = plain(ws, rr + 2 + i, 'A', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, rr + 2 + i, 'B', f, MONEY)
    section(ws, rr, '② 截止日', 'F')
    heads(ws, rr + 1, 'F', ['项目', '金额'])
    zc = ROWS['zc']
    right = [('应收货款（客户欠我们）', f"='{ZC}'!B{zc['ar']}", YS), ('预收货款（客户先付的）', f"='{ZC}'!B{zc['adv']}", YS),
             ('其中逾期', '=SUM(kd_u0)', YS), ('应付货款（我们欠供应商）', f"='{ZC}'!B{zc['ap']}", YF),
             ('预付货款（先付给供应商的）', f"='{ZC}'!B{zc['pre']}", YF), ('代购余款（替客户保管的）', f"='{ZC}'!B{zc['dgp']}", DGH),
             ('代购：客户要补的', f"='{ZC}'!B{zc['dgr']}", DGH), ('往来款：对方欠我们', f"='{ZC}'!B{zc['orec']}", WLH),
             ('往来款：我们欠对方', f"='{ZC}'!B{zc['opay']}", WLH), ('库存（成本）', f"='{ZC}'!B{zc['inv']}", JXC),
             ('资金余额（所有账户）', f"='{ZC}'!B{zc['cash']}", ZB), ('资产负债表核对（应该是 0）', f"='{ZC}'!B{zc['chk']}", ZC)]
    for i, (label, f, sh) in enumerate(right):
        c_ = plain(ws, rr + 2 + i, 'F', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, rr + 2 + i, 'G', f, MONEY)
    chk_row = rr + 2 + len(right) - 1
    cf_bad(ws, f'G{chk_row}', f'ABS(N(G{chk_row}))>0.005')
    ROWS['home_left'] = rr + 2
    ROWS['home_right'] = rr + 2
    rr = rr + 2 + max(len(left), len(right)) + 1
    section(ws, rr, '③ 资金账户（截止日余额）')
    heads(ws, rr + 1, 'A', ['账户', '余额', '类型'])
    a0 = ROWS['zb']['a0']
    ROWS['home_acc'] = rr + 2
    for j in range(N_ACC):
        x = rr + 2 + j
        plain(ws, x, 'A', f"='{ZB}'!A{a0 + j}&\"\"").border = Border()
        plain(ws, x, 'B', f"=IF(A{x}=\"\",\"\",'{ZB}'!H{a0 + j})", MONEY).border = Border()
        plain(ws, x, 'C', f"=IF(A{x}=\"\",\"\",'{ZB}'!B{a0 + j})").border = Border()
    lined(ws, f'A{rr + 2}:C{rr + 1 + N_ACC}', f'$A{rr + 2}<>""')
    section(ws, rr, '④ 要处理的问题（录入表里红字的行数；橙色「注意」看一下就行）', 'F')
    heads(ws, rr + 1, 'F', ['录入表', '红字', '注意'])
    ROWS['home_tips'] = rr + 2
    for i, (label, sh, cl, r0, r1) in enumerate(ENTRY_TIPS):
        x = rr + 2 + i
        rng_ = r.c(sh, cl, r0, r1)
        c_ = plain(ws, x, 'F', f'=HYPERLINK("[{ENTRY_FILE}]\'{sh}\'!A1","{label}")' if r.ext else label)
        if r.ext:
            c_.font = F_LINK
        plain(ws, x, 'G', f'=SUMPRODUCT((LEN({rng_})>0)*(LEFT({rng_},2)<>"注意")*(LEFT({rng_},1)<>"（"))', INT)
        plain(ws, x, 'H', f'=SUMPRODUCT((LEFT({rng_},2)="注意")*1)', INT)
        cf_bad(ws, f'G{x}', f'G{x}>0')
        cf_remind(ws, f'H{x}', f'H{x}>0')
    x = rr + 2 + len(ENTRY_TIPS)
    checks = [('库存流水：负库存（卖的比库存多）', '=COUNTIF(ls_tip,"负库存*")', LS, INT),
              ('库存流水：动作超过 6,000 个（成本不全）', f'=MAX(0,动账数-{NL})', LS, INT),
              ('资金台帐：待查款项（类别、单位没对上）', f"='{ZC}'!B{zc['dc']}", ZC, MONEY),
              ('代购：交付了还要客户补的钱', '=SUM(dd_due1)', DGH, MONEY)]
    ROWS['home_checks'] = x
    for k, (label, f, sh, fm) in enumerate(checks):
        c_ = plain(ws, x + k, 'F', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, x + k, 'G', f, fm)
        cf_remind(ws, f'G{x + k}', f'ABS(N(G{x + k}))>0.005')
    rr2 = max(rr + 2 + N_ACC, x + len(checks)) + 1
    section(ws, rr2, '⑤ 报表目录（点名字跳过去）', 'A')
    for i, n in enumerate(VISIBLE[1:]):
        c_ = plain(ws, rr2 + 1 + i, 'A', f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        c_.font = F_LINK
    end = rr2 + len(VISIBLE)
    ws.print_area = f'A1:H{end}'
    landscape(ws)
