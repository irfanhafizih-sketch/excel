"""Build A088-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests). Everything follows the 首页 year and month (B4, D4;
empty = the month of the last record): flows are 本月 / 本年 / 开账以来, balances are as of that month's end."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Alignment, Font
from openpyxl.workbook.defined_name import DefinedName
from rbase088 import *
import ledger088
from ledger088 import PL, PL_ROW, MD_PERIODS, BAL_KEYS, site_cost
import site088
import stmt088
import guide088

TABS = {HOME: TAB_NAVY, LR: TAB_GREEN, ZC: TAB_GREEN, ZB: TAB_BLUE, ZM: TAB_BLUE, GW: TAB_PURPLE, GH: TAB_ORANGE, GC: TAB_ORANGE,
        HH: TAB_BLUE, YS: TAB_BLUE, YFR: TAB_BLUE, DZ: TAB_BLUE, FP: TAB_PURPLE, WJ: TAB_PURPLE, JMS: TAB_PURPLE, NB: TAB_GREEN, SM: TAB_GRAY}
for _g in GS:
    TABS[_g] = TAB_ORANGE
NUM_PERIOD = {'本月': 13, '本年': 14, '开账以来': 15, '开账至年初': 16}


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
    ledger088.build_lb(s[LB], r)
    ledger088.build_hd(s[HD], r)
    ledger088.build_kd(s[KD], r)
    ledger088.build_dd(s[DD], r)
    ledger088.build_sd(s[SD], r)
    ledger088.build_md(s[MD], r)
    build_lr(s[LR], r)
    build_zc(s[ZC], r)
    build_zb(s[ZB], r)
    stmt088.build_zm(s[ZM], r)
    build_gw(s[GW], r)
    site088.build_gh(s[GH], r)
    for k, g in enumerate(GS, 1):
        site088.build_site(s[g], r, k)
    stmt088.build_gc(s[GC], r)
    build_hh(s[HH], r)
    build_ys(s[YS], r)
    build_yf(s[YFR], r)
    stmt088.build_dz(s[DZ], r)
    build_fp(s[FP], r)
    build_wj(s[WJ], r)
    stmt088.build_jm(s[JMS], r)
    build_nb(s[NB], r)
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


def lined(ws, rng_, flag):
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def nz_date(e):
    return f'IF(N({e})=0,"",{e})'


def listing(ws, r_head, n, kname, cols, hid, height=36, skip=0):
    """a list under header row r_head: row x shows the x-th item (MATCH(x, running count)); cols = (letter, header, width, fmt,
    fn(i, x) -> formula body of item i); returns the last row"""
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
    helper(ws, 2, hc, f'={top}+MAX(1,MAX({kname}))', INT)
    ws.column_dimensions[hc].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!${last_col}$1:${last_col}${last_row},'{t}'!${hc}$2)"


def jump(ws, row, col_, target, text):
    """a link to another part of the same sheet (the lists below a long list are far down)"""
    c_ = plain(ws, row, col_, f'=HYPERLINK("#\'{ws.title}\'!A{target}","{text}（第 {target} 行）")')
    c_.font = F_LINK
    c_.border = Border()


def I(p, key):
    return lambda i, x: f'INDEX({p}_{key},{i})'


def summary(ws, row, last_col, f):
    ws.merge_cells(f'A{row}:{last_col}{row}')
    plain(ws, row, 'A', f).font = F_PLAIN
    ws[f'A{row}'].border = Border()


def md(k, j):
    return f'INDEX(md_{k},{j})'


# ===================================================================================== 利润表
LR_KEYS = ['inv', 'c_site', 'c_tax', 'fee_tax', 'fee_gl', 'gp', 'gpr', 'c_co', 'bad', 'oi', 'np']
LR_BOLD = {'inv', 'gp', 'np'}


def build_lr(ws, r):
    title(ws, '利润表（工程收入按开票算，含税；本月、本年、开账以来、每个月）', 'P')
    note(ws, '工程收入＝挂靠单位开给业主的发票（对上合同的，价税合计）。工地成本＝应付登记的（有工地的）、资金台帐直接付的工地费用、业主代付的（没有登应付的）、'
             '借款抵扣算成本的；挂靠单位按开票额算的税金、管理费单独两行（按【挂靠单位】【合同台账】的费率）。公司费用＝资金台帐的公司费用、没填工地的应付登记。'
             '坏账损失＝往来调整的坏账核销。本月、本年＝首页选的那个月、那一年 1 月到那个月；右边是那一年每个月（还没到的月份空着）。', 'P', height=48)
    period_line(ws, 3, 'P', '月份是那一年')
    heads(ws, 4, 'A', ['项目', '本月', '本年', '开账以来'] + [f'{m}月' for m in range(1, 13)], height=22)
    widths(ws, {'A': 40, 'B': 15, 'C': 15, 'D': 16})
    for j in range(5, 17):
        ws.column_dimensions[CL(j)].width = 14
    ws.freeze_panes = 'B5'
    labels = dict(PL)
    for idx_, k in enumerate(LR_KEYS):
        rr = 5 + idx_
        c_ = plain(ws, rr, 'A', labels[k])
        fm = PCT if k == 'gpr' else MONEY
        for j, jj in enumerate([13, 14, 15] + list(range(1, 13))):
            v = md(k, jj)
            if jj <= 12:
                v = f'IF(DATE(年份,{jj},1)>月末,"",{v})'
            cc = plain(ws, rr, CL(2 + j), '=' + v, fm)
            if k in LR_BOLD:
                cc.font = F_TOTAL
        if k in LR_BOLD:
            c_.font = F_TOTAL
            for j in range(16):
                ws.cell(rr, 1 + j).fill = FILL_TOTAL
    ROWS['lr'] = {k: 5 + i for i, k in enumerate(LR_KEYS)}
    landscape(ws)
    ws.print_area = f'A1:P{5 + len(LR_KEYS) - 1}'


# ===================================================================================== 资产负债表
ZC_LINES = [('h', '资产'), ('cash', '货币资金（自己的账户）'), ('hpos', '挂靠单位还欠我们（它账上的钱－应扣未扣的管理费税费）'),
            ('ar', '应收工程款（已开票－已收）'), ('pre', '预付款（付给供应商、班组的比登的应付多）'), ('orec', '其他应收款（往来款：押金、备用金等）'),
            ('lnr', '借出款（借给别人的）'), ('dc', '待查款项（资金台帐类别、单位没对上的）'), ('ta', '资产合计'),
            ('h', '负债'), ('ap', '应付款（欠供应商、班组的）'), ('adv', '预收工程款（已收比已开票多）'), ('hneg', '欠挂靠单位（它替我们垫的、要扣的比收的多）'),
            ('opay', '其他应付款（往来款）'), ('lnp', '借入款（别人借给我们的）'), ('tl', '负债合计'),
            ('h', '所有者权益'), ('cap', '实收资本（股东投入－取用）'), ('ret', '未分配利润'), ('ret0', '    其中：开账时（倒算）'),
            ('ret1', '          开账以来的利润'), ('te', '所有者权益合计'), ('tle', '负债和所有者权益合计'),
            ('chk', '核对：资产－负债－所有者权益（应该是 0）')]
ZC_BOLD = {'ta', 'tl', 'te', 'tle', 'chk'}


def build_zc(ws, r):
    title(ws, '资产负债表（简表：月末、年初；最后一行核对应该是 0）', 'D')
    note(ws, '月末＝首页那个月底，年初＝那一年的 1 月 1 日（开账那年＝开账那天）。挂靠单位按每家分正负：它还欠我们的算资产，我们欠它的算负债；工程款按每份合同分正负'
             '（已开票比已收多＝应收，已收比已开票多＝预收）；供应商、班组按每家分（欠他的＝应付，多付的＝预付）；往来款、借款按每个单位分正负。'
             '未分配利润＝开账时倒算的（开账那天的资产－负债－实收资本）＋开账以来的净利润。', 'D', height=48)
    period_line(ws, 3, 'D')
    heads(ws, 4, 'A', ['项目', '月末', '年初', '说明'], height=22)
    widths(ws, {'A': 50, 'B': 16, 'C': 16, 'D': 40})
    ws.freeze_panes = 'B5'
    z = r.zj
    notes = {'cash': '资金汇总的月末', 'hpos': '挂靠单位往来', 'ar': '合同汇总的欠款（按开票）', 'ap': '应付账款', 'chk': '不是 0：看首页「要处理的问题」'}
    rows = {k: 5 + i for i, (k, _) in enumerate(ZC_LINES) if k != 'h'}
    open_eq = (f'SUM({r.acc("open")})+SUM(kd_open)+SUM(hd_i0)-SUM(hd_rc0)-SUM(dd_ap0)+SUM(dd_wl0)+SUM(dd_ln0)-N({r.helper("期初实收资本")})')
    for col_, d, sfx, hsfx, oc in (('B', '月末', 'm1', 'Nm1', 'owe_i'), ('C', '年初前', 'y0', 'Ny0', 'oy')):
        up = lambda rng_: upto(rng_, d)
        R_ = lambda k: f'{col_}{rows[k]}'
        f = {
            'cash': (f'=ROUND(SUM({r.acc("open")})+SUMIFS({z("net")},{z("acct_i")},"<={NA}",{up(z("date_u"))})'
                     f'-SUMIFS({z("net")},{z("peer_i")},">0",{z("peer_i")},"<={NA}",{up(z("date_u"))}),2)'),
            'hpos': f'=SUMIF(kd_{hsfx},">0")',
            'ar': f'=SUMIF(hd_{oc},">0")',
            'pre': f'=-SUMIF(dd_AP{sfx},"<0")',
            'orec': f'=SUMIF(dd_WL{sfx},">0")',
            'lnr': f'=SUMIF(dd_LN{sfx},">0")',
            'dc': f'=ROUND(-SUMIFS({z("net")},{z("ok")},1,{z("cls")},0,{up(z("date_u"))}),2)',
            'ap': f'=SUMIF(dd_AP{sfx},">0")',
            'adv': f'=-SUMIF(hd_{oc},"<0")',
            'hneg': f'=-SUMIF(kd_{hsfx},"<0")',
            'opay': f'=-SUMIF(dd_WL{sfx},"<0")',
            'lnp': f'=-SUMIF(dd_LN{sfx},"<0")',
            'cap': f'=ROUND(N({r.helper("期初实收资本")})+SUMIFS({z("net")},{z("cls")},">=13",{up(z("date_u"))}),2)',
            'ret0': f'=ROUND({open_eq},2)',
            'ret1': f'={md("np", 15 if col_ == "B" else 16)}',
        }
        f['ta'] = '=' + '+'.join(R_(k) for k in ('cash', 'hpos', 'ar', 'pre', 'orec', 'lnr', 'dc'))
        f['tl'] = '=' + '+'.join(R_(k) for k in ('ap', 'adv', 'hneg', 'opay', 'lnp'))
        f['ret'] = f'={R_("ret0")}+{R_("ret1")}'
        f['te'] = f'={R_("cap")}+{R_("ret")}'
        f['tle'] = f'={R_("tl")}+{R_("te")}'
        f['chk'] = f'=ROUND({R_("ta")}-{R_("tl")}-{R_("te")},2)'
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


# ===================================================================================== 资金汇总
def build_zb(ws, r):
    last_col = 'L'
    title(ws, '资金汇总（自己的账户：本月、本年的收支和月底余额；挂靠单位账上的钱另外一块）', last_col)
    note(ws, '① 每个自己的账户：月初余额＋本月收入－本月支出＋转入－转出＝月末余额（跟资金台帐那个账户记到月底的余额一样）；内部转账（含打给挂靠单位、挂靠单位转回来的）'
             '只算转入、转出。② 每个月底的余额。③ 挂靠单位账上替我们存着的钱（不是我们自己的资金，算「挂靠单位还欠我们」），月初、本月收支、月末。',
             last_col, height=48)
    period_line(ws, 3, last_col)
    z = r.zj
    pm = lambda rg: per(rg, '月初前', '月末')
    py = lambda rg: per(rg, '年初前', '月末')
    section(ws, 5, '① 自己的账户')
    heads(ws, 6, 'A', ['账户', '类型', '所属', '年初余额', '本年收入', '本年支出', '月初余额', '本月收入', '本月支出', '本月转入', '本月转出', '月末余额'],
          height=36)
    at = 7
    a0 = at + 1
    bal = lambda jj, d: (f'ROUND(N(INDEX(lb_acc_open,{jj}))+SUMIFS({z("net")},{z("acct_i")},{jj},{upto(z("date_u"), d)})'
                         f'-SUMIFS({z("net")},{z("peer_i")},{jj},{upto(z("date_u"), d)}),2)')
    for jj in range(1, NA + 1):
        x = a0 + jj - 1
        g = lambda body: f'=IF($A{x}="","",{body})'
        cells = {
            'A': f'=INDEX(lb_acc_all,{jj})&""',
            'B': g(f'TRIM(INDEX({r.acc("type")},{jj})&"")'), 'C': g(f'TRIM(INDEX({r.acc("owner")},{jj})&"")'),
            'D': g(bal(jj, '年初前')),
            'E': g(f'SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},0,{z("net")},">0",{py(z("date_u"))})'),
            'F': g(f'-SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},0,{z("net")},"<0",{py(z("date_u"))})'),
            'G': g(bal(jj, '月初前')),
            'H': g(f'SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},0,{z("net")},">0",{pm(z("date_u"))})'),
            'I': g(f'-SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},0,{z("net")},"<0",{pm(z("date_u"))})'),
            'J': g(f'SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},">0",{z("net")},">0",{pm(z("date_u"))})'
                   f'-SUMIFS({z("net")},{z("peer_i")},{jj},{z("net")},"<0",{pm(z("date_u"))})'),
            'K': g(f'-SUMIFS({z("net")},{z("acct_i")},{jj},{z("peer_i")},">0",{z("net")},"<0",{pm(z("date_u"))})'
                   f'+SUMIFS({z("net")},{z("peer_i")},{jj},{z("net")},">0",{pm(z("date_u"))})'),
            'L': g(f'ROUND(G{x}+H{x}-I{x}+J{x}-K{x},2)'),
        }
        for cc, v in cells.items():
            plain(ws, x, cc, v, None if cc in 'ABC' else MONEY).border = Border()
    a1 = a0 + NA - 1
    lined(ws, f'A{a0}:L{a1}', f'$A{a0}<>""')
    total(ws, at, 'A', '合计')
    for cc in 'BC':
        total(ws, at, cc)
    for cc in 'DEFGHIJKL':
        total(ws, at, cc, f'=SUM({cc}{a0}:{cc}{a1})', MONEY)
    # ② month-end balances
    m0 = a1 + 2
    section(ws, m0, '="② 每个月底的余额（"&年份&" 年；自己的账户在上，挂靠单位账上的在下）"')
    heads(ws, m0 + 1, 'A', ['账户'] + [f'{m}月底' for m in range(1, 13)], height=22)
    mrow0 = m0 + 2
    for jj in range(1, NALL + 1):
        x = mrow0 + jj - 1
        plain(ws, x, 'A', f'=INDEX(lb_acc_all,{jj})&""').border = Border()
        for m in range(1, 13):
            d = f'月界{m}'
            plain(ws, x, CL(1 + m), f'=IF($A{x}="","",IF(DATE(年份,{m},1)>月末,"",{bal(jj, d)}))', MONEY).border = Border()
        if jj == NA:
            pass
    lined(ws, f'A{mrow0}:M{mrow0 + NALL - 1}', f'$A{mrow0}<>""')
    # ③ 挂靠单位 accounts this month
    h0 = mrow0 + NALL + 1
    section(ws, h0, '③ 挂靠单位账上替我们存着的钱（本月）')
    heads(ws, h0 + 1, 'A', ['挂靠单位', '月初账上余额', '本月收入（代收、转入）', '本月支出（代付、扣费、转回）', '月末账上余额', '应扣未扣管理费税费',
                            '还欠我们'], height=36)
    hr0 = h0 + 2
    for h in range(1, NH + 1):
        x = hr0 + h - 1
        a = HOFF + h
        g = lambda body: f'=IF($A{x}="","",{body})'
        plain(ws, x, 'A', f'=INDEX(kd_name,{h})&""').border = Border()
        plain(ws, x, 'B', g(f'INDEX(kd_Bm0,{h})'), MONEY).border = Border()
        plain(ws, x, 'C', g(f'SUMIFS({z("net")},{z("acct_i")},{a},{z("net")},">0",{pm(z("date_u"))})-SUMIFS({z("net")},{z("peer_i")},{a},{z("net")},"<0",{pm(z("date_u"))})'),
              MONEY).border = Border()
        plain(ws, x, 'D', g(f'-SUMIFS({z("net")},{z("acct_i")},{a},{z("net")},"<0",{pm(z("date_u"))})+SUMIFS({z("net")},{z("peer_i")},{a},{z("net")},">0",{pm(z("date_u"))})'),
              MONEY).border = Border()
        plain(ws, x, 'E', g(f'INDEX(kd_Bm1,{h})'), MONEY).border = Border()
        plain(ws, x, 'F', g(f'ROUND(INDEX(kd_Fm1,{h})-INDEX(kd_Km1,{h}),2)'), MONEY).border = Border()
        plain(ws, x, 'G', g(f'INDEX(kd_Nm1,{h})'), MONEY).border = Border()
    lined(ws, f'A{hr0}:G{hr0 + NH - 1}', f'$A{hr0}<>""')
    widths(ws, {'A': 18, 'B': 13, 'C': 14, 'D': 14, 'E': 13, 'F': 13, 'G': 13, 'H': 13, 'I': 13, 'J': 13, 'K': 13, 'L': 14, 'M': 13})
    ws.freeze_panes = 'B5'
    landscape(ws)
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$M${hr0 + NH - 1}"
    ROWS['zb'] = dict(a0=a0, at=at, m0=mrow0, h0=hr0)


# ===================================================================================== 挂靠单位往来
def build_gw(ws, r):
    last_col = 'P'
    title(ws, '挂靠单位往来（每家挂靠单位替我们代收代付、应扣管理费税费、还欠我们多少）', last_col)
    note(ws, '① 每家挂靠单位：期初（还欠我们）＋业主付给它的工程款＋我们打给它的－它替我们付的（供应商、费用等）－转回给我们的－按开票应扣的管理费、税费－调整＋其他＝期末'
             '（还欠我们；负数＝我们欠它）。「其中已扣」是它实际扣了的（扣了就不再欠，不影响还欠我们）。期间在 Q3 选（本月／本年／开账以来，空着＝本年）。'
             '② 挂靠单位 × 工地：开账以来到首页那个月底。看一家挂靠单位逐笔的流水：【账户明细】选它。', last_col, height=60)
    period_line(ws, 3, 'O', txt='"期间："&IF(TRIM($Q$3&"")="本月",期间,IF(TRIM($Q$3&"")="开账以来","开账至"&期间&"底",年份&"年1月至"&期间))&"（在【首页】改年月，Q3 选本月／本年／开账以来）"')
    plain(ws, 3, 'P', '期间：').font = F_TOTAL
    ws['P3'].border = Border()
    inp(ws, 3, 'Q')
    dv_list(ws, '本月,本年,开账以来', 'Q3')
    hidden_names(ws, [('挂期前', '=IF(TRIM($Q$3&"")="本月",月初前,IF(TRIM($Q$3&"")="开账以来",开账前,年初前))', DATE),
                      ('挂期末', '=月末', DATE)], 'X', 'Y', row0=2)
    section(ws, 5, '① 每家挂靠单位')
    K = lambda key: I('kd', key)
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '挂靠单位', 16, None, K('name')), ('C', '合同数', 6, INT, K('nct')),
            ('D', '期初\n（还欠我们）', 13, MONEY, K('op')), ('E', '业主付款\n（代收）', 13, MONEY, K('own')), ('F', '我方转入', 13, MONEY, K('tin')),
            ('G', '代付\n（供应商等）', 13, MONEY, K('dz')), ('H', '转回我方', 13, MONEY, K('tout')), ('I', '应扣管理费', 12, MONEY, K('fgl')),
            ('J', '应扣税费', 12, MONEY, K('ftax')), ('K', '调整', 10, MONEY, K('fadj')), ('L', '其他', 10, MONEY, K('oth')),
            ('M', '期末\n（还欠我们）', 14, MONEY, K('cl')), ('N', '其中已扣', 12, MONEY, K('ded')),
            ('O', '月末账上余额', 13, MONEY, K('Bm1')), ('P', '应扣未扣', 12, MONEY, lambda i, x: f'ROUND(INDEX(kd_Fm1,{i})-INDEX(kd_Km1,{i}),2)')]
    last1 = listing(ws, 6, NH, 'kd_k', cols, 'S', height=44, skip=1)
    total(ws, 7, 'A')
    total(ws, 7, 'B', '合计')
    total(ws, 7, 'C', '=SUM(kd_nct)', INT)
    for colx, key in (('D', 'op'), ('E', 'own'), ('F', 'tin'), ('G', 'dz'), ('H', 'tout'), ('I', 'fgl'), ('J', 'ftax'), ('K', 'fadj'), ('L', 'oth'),
                      ('M', 'cl'), ('N', 'ded'), ('O', 'Bm1')):
        total(ws, 7, colx, f'=SUM(kd_{key})', MONEY)
    total(ws, 7, 'P', '=ROUND(SUM(kd_Fm1)-SUM(kd_Km1),2)', MONEY)
    cf_bad(ws, f'M8:M{last1}', 'AND(ISNUMBER(M8),M8<-0.005)')
    top2 = last1 + 2
    section(ws, top2, '② 挂靠单位 × 工地（开账以来，到首页那个月底）')
    Hd = lambda key: I('hd', key)
    cols2 = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '挂靠单位', 16, None, lambda i, x: f'INDEX(kd_name,INDEX(hd_host_i,{i}))'),
             ('C', '工地', 6, None, lambda i, x: f'INDEX(sd_name,INDEX(hd_site_i,{i}))'), ('D', '合同数', 13, INT, Hd('p_n')),
             ('E', '累计开票\n（含开账前）', 13, MONEY, Hd('p_inv')), ('F', '累计收款\n（含开账前）', 13, MONEY, Hd('p_rcv')),
             ('G', '其中业主\n付到挂靠单位', 13, MONEY, Hd('p_own')), ('H', '应扣管理费\n税费', 13, MONEY, Hd('p_fee')), ('I', '已扣', 12, MONEY, Hd('p_ded')),
             ('J', '应扣未扣', 12, MONEY, Hd('p_undue')), ('K', '代付', 10, MONEY, Hd('p_dz')), ('L', '我方转入', 10, MONEY, Hd('p_in')),
             ('M', '已转回', 14, MONEY, Hd('p_out')), ('N', '账上余额\n（这个工地）', 12, MONEY, Hd('p_bal')),
             ('O', '还欠我们\n（这个工地）', 13, MONEY, Hd('p_net'))]
    last2 = listing(ws, top2 + 1, NC, 'hd_kp', cols2, 'T', height=44)
    widths(ws, {'A': 5, 'B': 16, 'C': 13, 'D': 14, 'E': 15, 'F': 14, 'G': 14, 'H': 14, 'I': 13, 'J': 13, 'K': 13, 'L': 13, 'M': 15,
                'N': 14, 'O': 14, 'P': 13})
    ws.freeze_panes = 'C6'
    landscape(ws)
    helper(ws, 2, 'U', f'={top2 + 1}+MAX(1,MAX(hd_kp))', INT)
    ws.column_dimensions['U'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$P$1:$P${last2},'{t}'!$U$2)"
    ROWS['gw'] = dict(list1=8, tot1=7, list2=top2 + 2)


# ===================================================================================== 合同汇总
def build_hh(ws, r):
    last_col = 'T'
    title(ws, '合同汇总（每份合同：进度、暂扣保证金、开票、收款、欠款、提醒；到首页那个月底）', last_col)
    note(ws, '每份合同一行（录入本【合同台账】的顺序）。应收进度款＝累计确认产值－扣除费用－暂扣保证金（还没到期的）；已收含业主代付；欠款按进度＝应收进度款－已收，'
             '按开票＝已开票－已收（都扣掉核销的坏账）。应扣管理费税费＝按这份合同的开票、挂靠单位和合同的费率算的（含调整）。提醒：截止日期快到或者过了还没收清、'
             '竣工验收表和结算书没领回、保证金快到期。', last_col, height=48)
    period_line(ws, 3, last_col)
    H = lambda key: I('hd', key)
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '工地', 11, None, lambda i, x: f'INDEX(sd_name,MAX(1,INDEX(hd_site_i,{i})))'),
            ('C', '合同编号', 14, None, H('no')), ('D', '合同简称', 12, None, H('name')),
            ('E', '业主', 13, None, lambda i, x: f'IF(INDEX(hd_own_i,{i})=0,"",INDEX(dd_name,INDEX(hd_own_i,{i})))'),
            ('F', '挂靠单位', 13, None, lambda i, x: f'INDEX(kd_name,MAX(1,INDEX(hd_host_i,{i})))'),
            ('G', '合同金额', 13, MONEY, H('amt')), ('H', '结算金额', 13, MONEY, lambda i, x: f'IF(INDEX(hd_samt,{i})<0,"",INDEX(hd_samt,{i}))'),
            ('I', '累计确认产值', 13, MONEY, H('Qm1')), ('J', '暂扣保证金', 12, MONEY, H('Tm1')), ('K', '应收进度款', 13, MONEY, H('Pm1')),
            ('L', '已开票', 13, MONEY, H('Im1')), ('M', '已收\n（含业主代付）', 13, MONEY, H('Rm1')), ('N', '其中\n业主代付', 11, MONEY, H('wp')),
            ('O', '欠款\n（按进度）', 13, MONEY, H('owe_p')), ('P', '欠款\n（按开票）', 13, MONEY, H('owe_i')), ('Q', '回款比例', 8, PCT, H('ratio')),
            ('R', '应扣管理费\n税费', 12, MONEY, H('Fm1')), ('S', '提醒', 28, None, H('remind')), ('T', '状态', 8, None, H('state'))]
    last = listing(ws, 5, NC, 'hd_k', cols, 'V', height=44, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for colx in 'CDEFHQST':
        total(ws, 6, colx)
    for colx, key in (('G', 'amt'), ('I', 'Qm1'), ('J', 'Tm1'), ('K', 'Pm1'), ('L', 'Im1'), ('M', 'Rm1'), ('N', 'wp'), ('O', 'owe_p'), ('P', 'owe_i'),
                      ('R', 'Fm1')):
        total(ws, 6, colx, f'=SUM(hd_{key})', MONEY)
    cf_remind(ws, f'S7:S{last}', 'LEN(S7)>0')
    widths(ws, {'C': 25, 'G': 15, 'H': 14, 'I': 15, 'J': 14, 'K': 15, 'L': 15, 'M': 15, 'N': 13, 'O': 15, 'P': 15, 'R': 14})
    ws.freeze_panes = 'E7'
    landscape(ws)
    print_rows(ws, 'W', 6, 'hd_k', last_col, last)
    ROWS['hh'] = dict(list0=7, tot=6)


# ===================================================================================== 应收账款
def build_ys(ws, r):
    last_col = 'N'
    title(ws, '应收账款（业主：按业主、按合同；到首页那个月底）', last_col)
    note(ws, '① 每个业主（有合同的）：合同数、已开票、已收（含业主代付）、欠款（按开票、按进度）、已收未开票、账龄（按开票日期，收款先冲最早的发票：30 天以上没收的、'
             '90 天以上、180 天以上、1 年以上）。② 每份有欠款或者有往来的合同。', last_col, height=48)
    period_line(ws, 3, last_col)
    section(ws, 5, '① 按业主')
    D_ = lambda key: I('dd', key)
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '业主', 18, None, D_('name')), ('C', '合同数', 7, INT, D_('o_n')),
            ('D', '已开票', 14, MONEY, D_('o_inv')), ('E', '已收', 14, MONEY, D_('o_rcv')), ('F', '欠款\n（按开票）', 14, MONEY, D_('o_oi')),
            ('G', '欠款\n（按进度）', 14, MONEY, D_('o_op')), ('H', '已收未开票', 12, MONEY, D_('o_rni')), ('I', '30天以上\n没收的', 12, MONEY, D_('o_a30')),
            ('J', '90天以上', 12, MONEY, D_('o_a90')), ('K', '180天以上', 12, MONEY, D_('o_a180')), ('L', '1年以上', 12, MONEY, D_('o_a365')),
            ('M', '联系人', 10, None, D_('contact')), ('N', '电话', 14, None, D_('phone'))]
    last1 = listing(ws, 6, NU, 'dd_k_o', cols, 'P', height=44, skip=1)
    total(ws, 7, 'A')
    total(ws, 7, 'B', '合计')
    total(ws, 7, 'C', '=SUM(dd_o_n)', INT)
    for colx, key in (('D', 'o_inv'), ('E', 'o_rcv'), ('F', 'o_oi'), ('G', 'o_op'), ('H', 'o_rni'), ('I', 'o_a30'), ('J', 'o_a90'), ('K', 'o_a180'),
                      ('L', 'o_a365')):
        total(ws, 7, colx, f'=SUM(dd_{key})', MONEY)
    total(ws, 7, 'M')
    total(ws, 7, 'N')
    top2 = last1 + 2
    section(ws, top2, '② 按合同（有欠款或者有开票、收款的）')
    jump(ws, 5, 'F', top2, '↓ ② 按合同')
    jump(ws, top2, 'F', 5, '↑ ① 按业主')
    H = lambda key: I('hd', key)
    cols2 = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '工地', 18, None, lambda i, x: f'INDEX(sd_name,MAX(1,INDEX(hd_site_i,{i})))'),
             ('C', '合同', 7, None, H('name')),
             ('D', '业主', 14, None, lambda i, x: f'IF(INDEX(hd_own_i,{i})=0,"",INDEX(dd_name,INDEX(hd_own_i,{i})))'),
             ('E', '挂靠单位', 14, None, lambda i, x: f'INDEX(kd_name,MAX(1,INDEX(hd_host_i,{i})))'),
             ('F', '已开票', 14, MONEY, H('Im1')), ('G', '已收', 14, MONEY, H('Rm1')), ('H', '欠款\n（按开票）', 12, MONEY, H('owe_i')),
             ('I', '欠款\n（按进度）', 12, MONEY, H('owe_p')), ('J', '暂扣保证金', 12, MONEY, H('Tm1')), ('K', '30天以上\n没收的', 12, MONEY, H('a30')),
             ('L', '90天以上', 12, MONEY, H('a90')), ('M', '1年以上', 10, MONEY, H('a365')), ('N', '提醒', 14, None, H('remind'))]
    last2 = listing(ws, top2 + 1, NC, 'hd_k_ar', cols2, 'Q', height=44)
    widths(ws, {'A': 5, 'B': 16, 'C': 12, 'D': 15, 'E': 15, 'F': 15, 'G': 15, 'H': 15, 'I': 15, 'J': 14, 'K': 14, 'L': 14, 'M': 13,
                'N': 26})
    ws.freeze_panes = 'C6'
    landscape(ws)
    helper(ws, 2, 'R', f'={top2 + 1}+MAX(1,MAX(hd_k_ar))', INT)
    ws.column_dimensions['R'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$N$1:$N${last2},'{t}'!$R$2)"
    ROWS['ys'] = dict(list1=8, tot1=7, list2=top2 + 2)


# ===================================================================================== 应付账款
def build_yf(ws, r):
    last_col = 'N'
    title(ws, '应付账款（供应商、班组：我们付的、挂靠单位付的、业主代付的；到首页那个月底）', last_col)
    note(ws, '① 每个有应付的单位：年初应付＋本年应付（应付登记）－我们付的－挂靠单位替我们付的－业主代付的－其他抵扣（借款抵扣、往来抵账）＝月末应付（负数＝预付：付的比登的多，'
             '看看是不是漏登应付）。到期没付按账期（天）算，付款先冲最早的。② 选一个工地（P3），看这个工地欠谁多少（开账以来；开账时的期初应付不分工地，不在这里）。'
             '逐笔看【供应商对账单】。', last_col, height=60)
    period_line(ws, 3, 'M')
    plain(ws, 3, 'O', '② 的工地：').font = F_TOTAL
    ws['O3'].border = Border()
    inp(ws, 3, 'P')
    dv_list(ws, '=lb_site', 'P3')
    hidden_names(ws, [('应付工地', f'=IF(TRIM($P$3&"")="",IFERROR(MATCH(1,sd_act,0),0),IFERROR(MATCH({esc_(tr_("$P$3"))},sd_name,0),0))', INT)],
                 'X', 'Y', row0=2)
    section(ws, 5, '① 每个单位')
    D_ = lambda key: I('dd', key)
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '单位', 16, None, D_('name')), ('C', '类型', 6, None, D_('typ')),
            ('D', '年初应付', 13, MONEY, D_('APy0')), ('E', '本年应付', 13, MONEY, D_('reg_y')), ('F', '我们付', 13, MONEY, D_('pus_y')),
            ('G', '挂靠单位付', 13, MONEY, D_('pho_y')), ('H', '业主代付', 12, MONEY, D_('pow_y')), ('I', '其他抵扣', 11, MONEY, D_('padj_y')),
            ('J', '月末应付\n（负数＝预付）', 14, MONEY, D_('APm1')), ('K', '本月应付', 12, MONEY, D_('reg_m')),
            ('L', '本月已付', 12, MONEY, lambda i, x: f'ROUND(INDEX(dd_pus_m,{i})+INDEX(dd_pho_m,{i})+INDEX(dd_pow_m,{i})+INDEX(dd_padj_m,{i}),2)'),
            ('M', '到期没付', 12, MONEY, D_('u0')), ('N', '最近付款', 12, DATE, lambda i, x: nz_date(f'INDEX(dd_last,{i})'))]
    last1 = listing(ws, 6, NU, 'dd_k_ap', cols, 'R', height=44, skip=1)
    total(ws, 7, 'A')
    total(ws, 7, 'B', '合计')
    total(ws, 7, 'C')
    for colx, key in (('D', 'APy0'), ('E', 'reg_y'), ('F', 'pus_y'), ('G', 'pho_y'), ('H', 'pow_y'), ('I', 'padj_y'), ('J', 'APm1'), ('K', 'reg_m'),
                      ('M', 'u0')):
        total(ws, 7, colx, f'=SUM(dd_{key})', MONEY)
    total(ws, 7, 'L', '=ROUND(SUM(dd_pus_m)+SUM(dd_pho_m)+SUM(dd_pow_m)+SUM(dd_padj_m),2)', MONEY)
    total(ws, 7, 'N')
    cf_remind(ws, f'M8:M{last1}', 'N(M8)>0.005')
    cf_bad(ws, f'J8:J{last1}', 'AND(ISNUMBER(J8),J8<-0.005)')
    top2 = last1 + 2
    section(ws, top2, '="② 工地："&IF(应付工地=0,"（没有工地）",INDEX(sd_name,应付工地))&"（开账以来，到首页那个月底；在 P3 选工地）"')
    jump(ws, 5, 'F', top2, '↓ ② 一个工地欠谁多少')
    jump(ws, top2, 'J', 5, '↑ ① 每个单位')
    cols2 = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '单位', 16, None, D_('name')), ('C', '类型', 6, None, D_('typ')),
             ('D', '应付（这个工地）', 13, MONEY, D_('s_reg')), ('E', '我们付', 13, MONEY, D_('s_pus')), ('F', '挂靠单位付', 13, MONEY, D_('s_pho')),
             ('G', '业主代付', 13, MONEY, D_('s_pow')), ('H', '其他抵扣', 12, MONEY, D_('s_padj')), ('I', '余额（这个工地）', 11, MONEY, D_('s_bal'))]
    last2 = listing(ws, top2 + 1, NU, 'dd_k_s', cols2, 'S', height=36, skip=1)
    total(ws, top2 + 2, 'A')
    total(ws, top2 + 2, 'B', '合计')
    total(ws, top2 + 2, 'C')
    for colx, key in (('D', 's_reg'), ('E', 's_pus'), ('F', 's_pho'), ('G', 's_pow'), ('H', 's_padj'), ('I', 's_bal')):
        total(ws, top2 + 2, colx, f'=SUM(dd_{key})', MONEY)
    widths(ws, {'A': 5, 'B': 16, 'C': 8, 'D': 15, 'E': 14, 'F': 14, 'G': 14, 'H': 13, 'I': 14, 'J': 15, 'K': 13, 'L': 13, 'M': 13,
                'N': 12})
    ws.freeze_panes = 'C6'
    landscape(ws)
    helper(ws, 2, 'T', f'={top2 + 2}+MAX(1,MAX(dd_k_s))', INT)
    ws.column_dimensions['T'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$N$1:$N${last2},'{t}'!$T$2)"
    ROWS['yf'] = dict(list1=8, tot1=7, list2=top2 + 3, tot2=top2 + 2)


# ===================================================================================== 发票跟踪
def build_fp(ws, r):
    last_col = 'L'
    title(ws, '发票跟踪（销项：已收未开票、已开未收；进项：已付未收票；到首页那个月底）', last_col)
    note(ws, '把电子税务局导出的发票整张贴到录入本【销项发票】【进项发票】，这里自动对。① 每份合同：已开票（含开账前）、已收（含业主代付）→ 已收未开票、已开未收。'
             '② 每个要发票的供应商、班组：要票的应付（登的）、已收票 → 未收票；已付（我们付、挂靠单位付、业主代付、抵扣的）→ 已付未收票。③ 选一个工地（N3）看。'
             '④ 那一年每个月开的票、收的票。', last_col, height=48)
    period_line(ws, 3, 'K')
    plain(ws, 3, 'M', '③ 的工地：').font = F_TOTAL
    ws['M3'].border = Border()
    inp(ws, 3, 'N')
    dv_list(ws, '=lb_site', 'N3')
    hidden_names(ws, [('票工地', f'=IF(TRIM($N$3&"")="",IFERROR(MATCH(1,sd_act,0),0),IFERROR(MATCH({esc_(tr_("$N$3"))},sd_name,0),0))', INT)],
                 'X', 'Y', row0=2)
    x, j = r.xx, r.jx
    bad_x = f'COUNTIFS({x("use")},1,{x("c_i")},0,{upto(x("date_u"), "月末")})'
    bad_j = f'COUNTIFS({j("use")},1,{j("u_i")},0,{upto(j("date_u"), "月末")})'
    bad_amt = f'SUMIFS({x("total")},{x("use")},1,{x("c_i")},0,{upto(x("date_u"), "月末")})'
    summary(ws, 4, last_col, (f'=IF({bad_x}+{bad_j}=0,"✔ 发票都对上了合同、单位","✘ 销项发票 "&{bad_x}&" 张没对上合同（"&{money_text(bad_amt)}'
                              f'&" 元，不算收入），进项发票 "&{bad_j}&" 张没对上单位：到录入本发票表看红字，手选")'))
    cf_bad(ws, 'A4', 'LEFT($A$4,1)="✘"')
    section(ws, 5, '① 销项：每份合同')
    H = lambda key: I('hd', key)
    cols = [('A', '序号', 5, INT, lambda i, x_: str(x_)), ('B', '工地', 14, None, lambda i, x_: f'INDEX(sd_name,MAX(1,INDEX(hd_site_i,{i})))'),
            ('C', '合同', 12, None, H('name')), ('D', '挂靠单位', 14, None, lambda i, x_: f'INDEX(kd_name,MAX(1,INDEX(hd_host_i,{i})))'),
            ('E', '本月开票', 13, MONEY, H('invm')), ('F', '本年开票', 13, MONEY, H('invy')), ('G', '已开票\n（含开账前）', 14, MONEY, H('Im1')),
            ('H', '已收\n（含业主代付）', 14, MONEY, H('Rm1')), ('I', '已收未开票', 13, MONEY, H('rni')), ('J', '已开未收', 13, MONEY, H('ani')),
            ('K', '应扣管理费税费', 13, MONEY, H('Fm1')), ('L', '状态', 16, None,
                                                    lambda i, x_: f'IF(INDEX(hd_rni,{i})>0.005,"还要开 "&{money_text(f"INDEX(hd_rni,{i})")},IF(INDEX(hd_ani,{i})>0.005,"开了还没收",IF(INDEX(hd_Im1,{i})>0,"开票、收款对上","")))')]
    last1 = listing(ws, 6, NC, 'hd_k_inv', cols, 'P', height=44, skip=1)
    total(ws, 7, 'A')
    total(ws, 7, 'B', '合计')
    for colx in 'CDL':
        total(ws, 7, colx)
    for colx, key in (('E', 'invm'), ('F', 'invy'), ('G', 'Im1'), ('H', 'Rm1'), ('I', 'rni'), ('J', 'ani'), ('K', 'Fm1')):
        total(ws, 7, colx, f'=SUM(hd_{key})', MONEY)
    cf_remind(ws, f'L8:L{last1}', 'LEFT(L8,2)="还要"')
    top2 = last1 + 2
    section(ws, top2, '② 进项：每个要发票的供应商、班组（开账以来）')
    D_ = lambda key: I('dd', key)
    cols2 = [('A', '序号', 5, INT, lambda i, x_: str(x_)), ('B', '单位', 14, None, D_('name')), ('C', '类型', 12, None, D_('typ')),
             ('D', '要不要票', 14, None, lambda i, x_: f'IF(INDEX(dd_need,{i})=1,"要","不要")'), ('E', '要票的应付', 13, MONEY, D_('need_c')),
             ('F', '已收票', 13, MONEY, D_('invd_c')), ('G', '未收票', 14, MONEY, D_('ninv')), ('H', '已付', 14, MONEY, D_('paid_c')),
             ('I', '已付未收票', 13, MONEY, D_('pni')), ('J', '本月收票', 13, MONEY, D_('invm')), ('K', '本年收票', 13, MONEY, D_('invy'))]
    last2 = listing(ws, top2 + 1, NU, 'dd_k_inv', cols2, 'Q', height=36, skip=1)
    total(ws, top2 + 2, 'A')
    total(ws, top2 + 2, 'B', '合计')
    for colx in 'CD':
        total(ws, top2 + 2, colx)
    for colx, key in (('E', 'need_c'), ('F', 'invd_c'), ('G', 'ninv'), ('H', 'paid_c'), ('I', 'pni'), ('J', 'invm'), ('K', 'invy')):
        total(ws, top2 + 2, colx, f'=SUMIFS(dd_{key},dd_act_inv,1)', MONEY)
    cf_remind(ws, f'I{top2 + 3}:I{last2}', f'N(I{top2 + 3})>0.005')
    top3 = last2 + 2
    section(ws, top3, '="③ 工地："&IF(票工地=0,"（没有工地）",INDEX(sd_name,票工地))&"（进项，开账以来；在 N3 选工地）"')
    cols3 = [('A', '序号', 5, INT, lambda i, x_: str(x_)), ('B', '单位', 14, None, D_('name')), ('C', '类型', 12, None, D_('typ')),
             ('D', '要票的应付', 14, MONEY, D_('t_need')), ('E', '已收票', 13, MONEY, D_('t_invd')), ('F', '未收票', 13, MONEY, D_('t_ninv')),
             ('G', '已付', 14, MONEY, D_('t_paid')), ('H', '已付未收票', 14, MONEY, D_('t_pni'))]
    last3 = listing(ws, top3 + 1, NU, 'dd_k_t', cols3, 'R', height=30, skip=1)
    total(ws, top3 + 2, 'A')
    total(ws, top3 + 2, 'B', '合计')
    total(ws, top3 + 2, 'C')
    for colx, key in (('D', 't_need'), ('E', 't_invd'), ('F', 't_ninv'), ('G', 't_paid'), ('H', 't_pni')):
        total(ws, top3 + 2, colx, f'=SUMIFS(dd_{key},dd_act_t,1)', MONEY)
    top4 = last3 + 2
    section(ws, top4, '="④ 每个月（"&年份&" 年）"')
    jump(ws, 5, 'F', top2, '↓ ② 进项：每个单位')
    jump(ws, 5, 'I', top3, '↓ ③ 工地')
    jump(ws, 5, 'K', top4, '↓ ④ 每个月')
    for t_ in (top2, top3, top4):
        jump(ws, t_, 'I' if t_ != top3 else 'J', 5, '↑ ① 销项')
    heads(ws, top4 + 1, 'A', ['月份', '销项价税合计', '销项税额', '销项张数', '进项价税合计', '进项税额', '进项张数'], height=30)
    m0 = top4 + 2
    for m in range(1, 13):
        rr = m0 + m - 1
        a, b = f'DATE(年份,{m},1)', f'EOMONTH(DATE(年份,{m},1),0)'
        inm = lambda rg: f'{rg},">="&{a},{rg},"<="&{b}'
        plain(ws, rr, 'A', f'{m}月')
        plain(ws, rr, 'B', f'=SUMIFS({x("total")},{x("use")},1,{x("c_i")},">0",{inm(x("date_u"))})', MONEY)
        plain(ws, rr, 'C', f'=SUMIFS({x("tax")},{x("use")},1,{x("c_i")},">0",{inm(x("date_u"))})', MONEY)
        plain(ws, rr, 'D', f'=COUNTIFS({x("first")},1,{x("c_i")},">0",{inm(x("date_u"))})', INT)
        plain(ws, rr, 'E', f'=SUMIFS({j("total")},{j("use")},1,{inm(j("date_u"))})', MONEY)
        plain(ws, rr, 'F', f'=SUMIFS({j("tax")},{j("use")},1,{inm(j("date_u"))})', MONEY)
        plain(ws, rr, 'G', f'=COUNTIFS({j("first")},1,{inm(j("date_u"))})', INT)
    mt = m0 + 12
    widths(ws, {'A': 6, 'B': 14, 'C': 12, 'D': 14, 'E': 14, 'F': 14, 'G': 15, 'H': 15, 'I': 14, 'J': 14, 'K': 14, 'L': 18})
    total(ws, mt, 'A', '全年')
    for cc in 'BCDEFG':
        total(ws, mt, cc, f'=SUM({cc}{m0}:{cc}{mt - 1})', INT if cc in 'DG' else MONEY)
    ws.freeze_panes = 'A6'
    landscape(ws)
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$L${mt}"
    ROWS['fp'] = dict(list1=8, tot1=7, list2=top2 + 3, tot2=top2 + 2, list3=top3 + 3, tot3=top3 + 2, m0=m0, mt=mt)


# ===================================================================================== 往来借款
def build_wj(ws, r):
    last_col = 'M'
    title(ws, '往来借款（往来款：押金、备用金；借款：借出、借入、抵扣；到首页那个月底）', last_col)
    note(ws, '① 往来款（押金保证金、备用金、其他往来）每个单位：年初＋本年付出（交出去、借出去的）－本年收回＋调整（往来抵账）＝月末，正数＝对方欠我们，负数＝我们欠对方。'
             '② 借款每个人：年初＋本年借出－本年收回－本年借入＋本年归还－抵扣（工资抵扣等）－核销＝月末，正数＝他欠我们，负数＝我们欠他；登了借款编号的显示最早的'
             '约定还款日。③ 【借款】登了编号的每一笔。逐笔看【借款明细】。', last_col, height=60)
    period_line(ws, 3, last_col)
    section(ws, 5, '① 往来款')
    D_ = lambda key: I('dd', key)
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '单位', 16, None, D_('name')), ('C', '类型', 7, None, D_('typ')),
            ('D', '年初', 13, MONEY, D_('WLy0')), ('E', '本年付出', 13, MONEY, D_('wl_up')), ('F', '本年收回', 13, MONEY, D_('wl_dn')),
            ('G', '本年调整', 12, MONEY, D_('wl_adj')), ('H', '月末', 13, MONEY, D_('WLm1')),
            ('I', '状态', 12, None, lambda i, x: f'IF(ABS(INDEX(dd_WLm1,{i}))<0.005,"已结清",IF(INDEX(dd_WLm1,{i})>0,"对方欠我们","我们欠对方"))')]
    last1 = listing(ws, 6, NU, 'dd_k_wl', cols, 'O', height=36, skip=1)
    total(ws, 7, 'A')
    total(ws, 7, 'B', '合计')
    total(ws, 7, 'C')
    for colx, key in (('D', 'WLy0'), ('E', 'wl_up'), ('F', 'wl_dn'), ('G', 'wl_adj'), ('H', 'WLm1')):
        total(ws, 7, colx, f'=SUMIFS(dd_{key},dd_act_wl,1)', MONEY)
    total(ws, 7, 'I')
    top2 = last1 + 2
    section(ws, top2, '② 借款（每个人）')
    cols2 = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '借款人', 16, None, D_('name')), ('C', '年初余额', 7, MONEY, D_('LNy0')),
             ('D', '本年借出', 13, MONEY, D_('ln_lent')), ('E', '本年收回', 13, MONEY, D_('ln_back')), ('F', '本年借入', 13, MONEY, D_('ln_borrow')),
             ('G', '本年归还', 12, MONEY, D_('ln_repay')), ('H', '本年抵扣', 13, MONEY, D_('ln_off')), ('I', '本年核销', 12, MONEY, D_('ln_wo')),
             ('J', '月末余额\n（正＝他欠我们）', 14, MONEY, D_('LNm1')), ('K', '最早约定\n还款日', 12, DATE, lambda i, x: nz_date(f'INDEX(dd_ln_due,{i})')),
             ('L', '状态', 10, None, D_('ln_state'))]
    last2 = listing(ws, top2 + 1, NU, 'dd_k_ln', cols2, 'P', height=36, skip=1)
    total(ws, top2 + 2, 'A')
    total(ws, top2 + 2, 'B', '合计')
    for colx, key in (('C', 'LNy0'), ('D', 'ln_lent'), ('E', 'ln_back'), ('F', 'ln_borrow'), ('G', 'ln_repay'), ('H', 'ln_off'), ('I', 'ln_wo'),
                      ('J', 'LNm1')):
        total(ws, top2 + 2, colx, f'=SUMIFS(dd_{key},dd_act_ln,1)', MONEY)
    total(ws, top2 + 2, 'K')
    total(ws, top2 + 2, 'L')
    cf_remind(ws, f'L{top2 + 3}:L{last2}', f'L{top2 + 3}="逾期"')
    top3 = last2 + 2
    section(ws, top3, '③ 登了编号的借款（【借款】表）')
    jump(ws, 5, 'D', top2, '↓ ② 借款')
    jump(ws, 5, 'G', top3, '↓ ③ 编号借款')
    jump(ws, top2, 'D', 5, '↑ ① 往来款')
    jump(ws, top3, 'F', 5, '↑ ① 往来款')
    J_ = lambda key: I('jd', key)
    cols3 = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '借款编号', 12, None, J_('no')), ('C', '对方', 13, None, J_('who')),
             ('D', '类型', 13, None, J_('typ')), ('E', '借款日期', 12, DATE, lambda i, x: nz_date(f'INDEX(jd_date,{i})')),
             ('F', '约定金额', 13, MONEY, J_('amt')), ('G', '年利率', 8, PCT2, J_('rate')),
             ('H', '约定还款日', 12, DATE, lambda i, x: nz_date(f'INDEX(jd_due,{i})')), ('I', '借出／借入', 13, MONEY, J_('lent')),
             ('J', '已还', 13, MONEY, J_('back')), ('K', '抵扣、核销', 13, MONEY, J_('off')), ('L', '没还的', 13, MONEY, J_('bal')),
             ('M', '状态', 14, None, J_('state'))]
    last3 = listing(ws, top3 + 1, NJ, 'jd_k', cols3, 'Q', height=30)
    cf_remind(ws, f'M{top3 + 2}:M{last3}', f'LEFT(M{top3 + 2},2)="逾期"')
    widths(ws, {'A': 5, 'B': 16, 'C': 13, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14, 'J': 15, 'K': 13, 'L': 13, 'M': 14})
    ws.freeze_panes = 'C6'
    landscape(ws)
    helper(ws, 2, 'R', f'={top3 + 1}+MAX(1,MAX(jd_k))', INT)
    ws.column_dimensions['R'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$M$1:$M${last3},'{t}'!$R$2)"
    ROWS['wj'] = dict(list1=8, tot1=7, list2=top2 + 3, tot2=top2 + 2, list3=top3 + 2)


# ===================================================================================== 收支年表
def build_nb(ws, r):
    last_col = 'O'
    title(ws, '收支年表（选的那一年每个月：收支、各工地成本、月底余额）', last_col)
    note(ws, '年份＝首页选的那一年，还没到的月份空着。① 自己账户的收入、支出按收支类别（不含内部转账；挂靠单位账上的收支看【挂靠单位往来】），下面另列跟挂靠单位之间转的钱（转回给我们的、我们打给它的）。② 每个工地每个月的成本费用'
             '（含挂靠单位按开票额算的管理费税费）。③ 每个月的经营数。④ 每个月底的资金和往来余额（净额）。', last_col, height=48)
    period_line(ws, 3, last_col)
    z = r.zj
    mcols = [CL(4 + m) for m in range(12)]            # D..O = 1..12 月 ; C = 全年
    hdr = ['项目', '类型', '全年'] + [f'{m}月' for m in range(1, 13)]
    blank_after = lambda m, v: f'IF(DATE(年份,{m},1)>月末,"",{v})'
    pm = lambda m, rg: per(rg, f'月界{m - 1}', f'月界{m}')
    rr = 5
    blocks = {}
    for part, sign, lab in (('inc', '>0', '① 收入（自己的账户）'), ('exp', '<0', '① 支出（自己的账户）')):
        section(ws, rr, lab)
        heads(ws, rr + 1, 'A', hdr, height=22)
        r0 = rr + 2
        # hidden per category: 12 months + flag + running count (columns R.., from the right)
        base = 18 if part == 'inc' else 34
        for q in range(1, NCAT + 1):
            hr = r0 + q - 1
            for m in range(1, 13):
                v = (f'SUMIFS({z("net")},{z("cat_i")},{q},{z("acct_i")},"<={NA}",{z("cls")},"<>6",{z("net")},"{sign}",{pm(m, z("date_u"))})')
                helper(ws, hr, CL(base + m - 1), f'=ROUND({"-" if part == "exp" else ""}{v},2)', MONEY)
            helper(ws, hr, CL(base + 12), f'=IF(SUM({CL(base)}{hr}:{CL(base + 11)}{hr})<>0,1,0)', INT)
            helper(ws, hr, CL(base + 13), f'={"0" if q == 1 else CL(base + 13) + str(hr - 1)}+{CL(base + 12)}{hr}', INT)
        cr = f'${CL(base + 13)}${r0}:${CL(base + 13)}${r0 + NCAT - 1}'
        for q in range(1, NCAT + 1):
            hr = r0 + q - 1
            ix = f'${CL(base + 14)}{hr}'
            helper(ws, hr, CL(base + 14), f'=IFERROR(MATCH({q},{cr},0),0)', INT)
            plain(ws, hr, 'A', f'=IF({ix}=0,"",INDEX({r.cat("name")},{ix})&"")').border = Border()
            plain(ws, hr, 'B', f'=IF({ix}=0,"",INDEX({r.cat("type")},{ix})&"")').border = Border()
            for m in range(1, 13):
                src = f'${CL(base + m - 1)}${r0}:${CL(base + m - 1)}${r0 + NCAT - 1}'
                plain(ws, hr, mcols[m - 1], f'=IF({ix}=0,"",{blank_after(m, f"INDEX({src},{ix})")})', MONEY).border = Border()
            plain(ws, hr, 'C', f'=IF({ix}=0,"",ROUND(SUM(D{hr}:O{hr}),2))', MONEY).border = Border()
        lined(ws, f'A{r0}:O{r0 + NCAT - 1}', f'${CL(base + 14)}{r0}>0')
        tr_ = r0 + NCAT
        total(ws, tr_, 'A', '合计')
        total(ws, tr_, 'B')
        for m in range(1, 13):
            total(ws, tr_, mcols[m - 1], f'={blank_after(m, f"ROUND(SUM({CL(base + m - 1)}{r0}:{CL(base + m - 1)}{r0 + NCAT - 1}),2)")}', MONEY)
        total(ws, tr_, 'C', f'=ROUND(SUM(D{tr_}:O{tr_}),2)', MONEY)
        for c_ in range(base, base + 15):
            ws.column_dimensions[CL(c_)].hidden = True
        blocks[part] = dict(r0=r0, tot=tr_)
        rr = tr_ + 2
    # ① (另外) own accounts <-> 挂靠单位: internal transfers, not in ① above (hx > 0 = into the 挂靠单位, < 0 = back to us)
    section(ws, rr, '① 另外：自己的账户跟挂靠单位之间转的钱（内部转账，上面的收支不含）')
    heads(ws, rr + 1, 'A', hdr, height=22)
    r0 = rr + 2
    for i, (lab, sign, neg) in enumerate((('挂靠单位转回给我们的', '<0', '-'), ('我们打给挂靠单位的', '>0', ''))):
        hr = r0 + i
        plain(ws, hr, 'A', lab)
        plain(ws, hr, 'B', '内部转账')
        for m in range(1, 13):
            v = f'ROUND({neg}SUMIFS({z("hx")},{z("hx")},"{sign}",{pm(m, z("date_u"))}),2)'
            plain(ws, hr, mcols[m - 1], '=' + blank_after(m, v), MONEY)
        plain(ws, hr, 'C', f'=ROUND(SUM(D{hr}:O{hr}),2)', MONEY)
    blocks['hx'] = dict(r0=r0)
    rr = r0 + 3
    # ② each site's costs by month
    section(ws, rr, '② 各工地的成本费用（含挂靠单位按开票额算的管理费税费）')
    heads(ws, rr + 1, 'A', ['工地', '状态', '全年'] + [f'{m}月' for m in range(1, 13)], height=22)
    r0 = rr + 2
    for x_ in range(1, NS + 1):
        hr = r0 + x_ - 1
        helper(ws, hr, 'Q', f'=IFERROR(MATCH({x_},sd_k,0),0)', INT)
        ix = f'$Q{hr}'
        plain(ws, hr, 'A', f'=IF({ix}=0,"",INDEX(sd_name,{ix}))').border = Border()
        plain(ws, hr, 'B', f'=IF({ix}=0,"",INDEX(sd_status,{ix}))').border = Border()
        for m in range(1, 13):
            v = f'ROUND({site_cost(r, ix, f"月界{m}")}-({site_cost(r, ix, f"月界{m - 1}")}),2)'
            plain(ws, hr, mcols[m - 1], f'=IF({ix}=0,"",{blank_after(m, v)})', MONEY).border = Border()
        plain(ws, hr, 'C', f'=IF({ix}=0,"",ROUND(SUM(D{hr}:O{hr}),2))', MONEY).border = Border()
    lined(ws, f'A{r0}:O{r0 + NS - 1}', f'$Q{r0}>0')
    ws.column_dimensions['Q'].hidden = True
    blocks['site'] = dict(r0=r0)
    rr = r0 + NS + 1
    # ③ operating figures by month, ④ month-end balances
    for lab, keys in (('③ 每个月的经营数', ['inv', 'rcv', 'pay', 'c_site', 'c_tax', 'fee_tax', 'fee_gl', 'c_co', 'np']),
                      ('④ 每个月底的余额（净额）', list(BAL_KEYS))):
        section(ws, rr, lab)
        heads(ws, rr + 1, 'A', ['项目', '', '全年' if keys[0] == 'inv' else ''] + [f'{m}月' for m in range(1, 13)], height=22)
        r0 = rr + 2
        names = dict(PL)
        for i, k in enumerate(keys):
            hr = r0 + i
            plain(ws, hr, 'A', names[k].strip())
            for m in range(1, 13):
                plain(ws, hr, mcols[m - 1], f'={blank_after(m, md(k, m))}', MONEY)
            if keys[0] == 'inv':
                plain(ws, hr, 'C', f'=ROUND(SUM(D{hr}:O{hr}),2)', MONEY)
        blocks[keys[0]] = dict(r0=r0, keys=keys)
        rr = r0 + len(keys) + 1
    widths(ws, {'A': 30, 'B': 10, 'C': 15})
    for c_ in mcols:
        ws.column_dimensions[c_].width = 14
    ws.freeze_panes = 'D5'
    landscape(ws)
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:$O${rr}"
    ROWS['nb'] = blocks


# ===================================================================================== 使用说明
def build_sm(ws):
    title(ws, f'{CO} · 使用说明（录入本＋报表本）', 'B')
    widths(ws, {'A': 4, 'B': 124})
    x = 3
    for head_, body in guide088.GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            ws.row_dimensions[x].height = max(16, 16 * (1 + len(line) // 62))
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 首页
ENTRY_TIPS = [('基础资料（设置）', JC, 'A', SET['base'] + 3, SET['base'] + 3), ('基础资料（账户）', JC, ACCc['tip'], ACC0, ACC1),
              ('基础资料（收支类别）', JC, CATc['tip'], CAT0, CAT1), ('基础资料（成本分类）', JC, KCc['tip'], KC0, KC1),
              ('挂靠单位', GK, GKc['tip'], R0, GK1), ('工地', GD, GDc['tip'], R0, GD1), ('合同台账', HT, HTc['tip'], R0, HT1),
              ('往来单位', DW, DWc['tip'], R0, DW1), ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1), ('应付登记', YF, YFc['tip'], R0, YF1),
              ('产值确认', CZ, CZc['tip'], R0, CZ1), ('往来调整', WT, WTc['tip'], R0, WT1), ('借款', JK, JKc['tip'], R0, JK1),
              ('销项发票', XX, XXc['tip'], R0, XX1), ('进项发票', JX, JXc['tip'], R0, JX1)]


def build_home(ws, r):
    title(ws, '=公司名&" · 账务首页（挂靠承接工程）"', 'H', height=30)
    note(ws, '黄格选年、月：空着＝录入本最后一笔记录的那个月（不晚于录入本的截止日期）。本月、本年的收入、成本、收付款按选的那个月、那一年 1 月到那个月，余额都是那个月底的。'
             '挂靠单位替我们代收代付的钱记在资金台帐的挂靠单位「账户」下，不算我们自己的资金，算「挂靠单位还欠我们」。两本放同一个文件夹，先打开录入本，再打开这本、'
             '点「更新链接」（「启用内容」）。点表名可以跳过去。', 'H', height=60)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(开账日期>0,"✔ 录入本已连上（开账日期："&TEXT(开账日期,"yyyy年m月d日")&"）",{no_link}),{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:H3')
    cf_bad(ws, 'A3', 'LEFT($A$3,1)="✘"')
    plain(ws, 4, 'A', '年（空＝最近记账的那个月）').font = F_TOTAL
    plain(ws, 4, 'C', '月').font = F_TOTAL
    ws.merge_cells('E4:H4')
    plain(ws, 4, 'E', '="期间："&期间&"（截止 "&TEXT(月末,"yyyy年m月d日")&"）"').font = F_SECTION
    widths(ws, {'A': 34, 'B': 15, 'C': 15, 'D': 15, 'E': 3, 'F': 36, 'G': 16, 'H': 14})
    ws.freeze_panes = 'A5'
    rr = 6
    section(ws, rr, '① 本月、本年')
    heads(ws, rr + 1, 'A', ['项目', '本月', '本年', '开账以来'])
    lr = ROWS['lr']
    left = [('工程收入（开票，含税）', 'inv', LR), ('收到工程款（含业主代付）', 'rcv', NB), ('工地成本费用（含管理费税费）', None, GH),
            ('其中挂靠单位的管理费税费', 'fee', LR), ('工地毛利', 'gp', LR), ('公司费用', 'c_co', LR), ('净利润', 'np', LR),
            ('付供应商、班组款', 'pay', NB)]
    for i, (label, k, sh) in enumerate(left):
        x = rr + 2 + i
        c_ = plain(ws, x, 'A', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        for colx, jj in (('B', 13), ('C', 14), ('D', 15)):
            if k is None:
                v = '+'.join(md(kk, jj) for kk in ('c_site', 'c_tax', 'fee_tax', 'fee_gl'))
            elif k == 'fee':
                v = f'{md("fee_tax", jj)}+{md("fee_gl", jj)}'
            else:
                v = md(k, jj)
            plain(ws, x, colx, '=' + v, MONEY)
    ROWS['home_left'] = rr + 2
    section(ws, rr, '② 月底余额', 'F')
    heads(ws, rr + 1, 'F', ['项目', '金额'])
    zc = ROWS['zc']
    right = [('自己账户的资金', f"='{ZC}'!B{zc['cash']}", ZB), ('挂靠单位还欠我们', f"='{ZC}'!B{zc['hpos']}", GW),
             ('我们欠挂靠单位', f"='{ZC}'!B{zc['hneg']}", GW), ('应收工程款（按开票）', f"='{ZC}'!B{zc['ar']}", YS),
             ('欠款（按进度，所有合同）', '=SUM(hd_owe_p)', HH), ('预收工程款', f"='{ZC}'!B{zc['adv']}", YS),
             ('应付供应商、班组', f"='{ZC}'!B{zc['ap']}", YFR), ('其中到期没付', '=SUM(dd_u0)', YFR), ('预付（付的比登的多）', f"='{ZC}'!B{zc['pre']}", YFR),
             ('已付未收票（供应商）', '=SUMIFS(dd_pni,dd_act_inv,1)', FP), ('已收未开票（合同）', '=SUM(hd_rni)', FP),
             ('往来款：对方欠我们', f"='{ZC}'!B{zc['orec']}", WJ), ('借出款', f"='{ZC}'!B{zc['lnr']}", WJ),
             ('借入款', f"='{ZC}'!B{zc['lnp']}", WJ), ('资产负债表核对（应该是 0）', f"='{ZC}'!B{zc['chk']}", ZC)]
    for i, (label, f, sh) in enumerate(right):
        c_ = plain(ws, rr + 2 + i, 'F', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, rr + 2 + i, 'G', f, MONEY)
    chk_row = rr + 2 + len(right) - 1
    cf_bad(ws, f'G{chk_row}', f'ABS(N(G{chk_row}))>0.005')
    ROWS['home_right'] = rr + 2
    rr = rr + 2 + max(len(left), len(right)) + 1
    section(ws, rr, '③ 资金账户（月底余额）')
    heads(ws, rr + 1, 'A', ['账户', '余额', '类型'])
    a0 = ROWS['zb']['a0']
    ROWS['home_acc'] = rr + 2
    for j in range(NA):
        x = rr + 2 + j
        plain(ws, x, 'A', f"='{ZB}'!A{a0 + j}&\"\"").border = Border()
        plain(ws, x, 'B', f"=IF(A{x}=\"\",\"\",'{ZB}'!L{a0 + j})", MONEY).border = Border()
        plain(ws, x, 'C', f"=IF(A{x}=\"\",\"\",'{ZB}'!B{a0 + j})").border = Border()
    lined(ws, f'A{rr + 2}:C{rr + 1 + NA}', f'$A{rr + 2}<>""')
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
    xx, jx = r.xx, r.jx
    checks = [('资金台帐：待查款项（类别、单位没对上的）', f"='{ZC}'!B{zc['dc']}", ZC, MONEY),
              ('销项发票：没对上合同的（张）', f'=COUNTIFS({xx("use")},1,{xx("c_i")},0)', FP, INT),
              ('进项发票：没对上单位的（张）', f'=COUNTIFS({jx("use")},1,{jx("u_i")},0)', FP, INT),
              ('合同：有提醒的（份）', '=SUMPRODUCT((LEN(hd_remind)>0)*1)', HH, INT),
              ('借款：逾期没还的（笔）', '=SUMPRODUCT((LEFT(jd_state,2)="逾期")*1)', WJ, INT),
              ('供应商：付的比登的应付多（家）', '=COUNTIFS(dd_APm1,"<-0.005")', YFR, INT),
              ('挂靠单位：我们欠它的（家）', '=COUNTIFS(kd_Nm1,"<-0.005")', GW, INT)]
    ROWS['home_checks'] = x
    for k, (label, f, sh, fm) in enumerate(checks):
        c_ = plain(ws, x + k, 'F', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, x + k, 'G', f, fm)
        cf_remind(ws, f'G{x + k}', f'ABS(N(G{x + k}))>0.005')
    rr2 = max(rr + 2 + NA, x + len(checks)) + 1
    section(ws, rr2, '⑤ 报表目录（点名字跳过去）', 'A')
    for i, n in enumerate(VISIBLE[1:]):
        c_ = plain(ws, rr2 + 1 + i // 2, 'A' if i % 2 == 0 else 'C', f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        c_.font = F_LINK
    end = rr2 + 1 + len(VISIBLE) // 2
    ws.print_area = f'A1:H{end}'
    landscape(ws)
