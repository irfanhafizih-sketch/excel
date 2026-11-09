"""Build A104-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests). Everything follows the 首页 年份 (B4) and
月份 (D4): 资产负债表 at the month end, 利润表 for the month and the year to date, 科目余额表, 记账凭证 of that month …"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, Alignment
from openpyxl.workbook.defined_name import DefinedName
from rbase104 import *
from calc104 import esc
import ledger104 as L
import guide104

TABS = {HOME: TAB_NAVY, BS: TAB_GREEN, PL: TAB_GREEN, KB: TAB_GREEN, PZ: TAB_GREEN, OP: TAB_ORANGE, YS: TAB_PURPLE, KDZ: TAB_PURPLE,
        YF: TAB_PURPLE, GDZ: TAB_PURPLE, ZB: TAB_BLUE, HB: TAB_BLUE, SM: TAB_GRAY}
ITEM = ITEM_I
N_GL = 60                    # 总账 lines on the 科目余额表
N_VL = 30                    # lines of one voucher
N_DIR = 400                  # vouchers listed in the month directory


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
    L.build_hx(s[HX], r)
    L.build_yd(s[YD], r)
    L.build_dg(s[DG], r)
    L.build_wl(s[WL], r)
    L.build_dz(s[DZ], r, (f"'{KDZ}'!$B$3", f"'{KDZ}'!$D$3", f"'{KDZ}'!$F$3"), (f"'{GDZ}'!$B$3", f"'{GDZ}'!$D$3", f"'{GDZ}'!$F$3"))
    build_pl(s[PL], r)
    build_bs(s[BS], r)
    build_kb(s[KB], r)
    build_pz(s[PZ], r)
    build_op(s[OP], r)
    build_ys(s[YS], r)
    build_stmt(s[KDZ], r, 'kh')
    build_yf(s[YF], r)
    build_stmt(s[GDZ], r, 'gy')
    build_zb(s[ZB], r)
    build_hb(s[HB], r)
    build_sm(s[SM])
    build_home(s[HOME], r)
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    wb.move_sheet(s[HOME], offset=-wb.index(s[HOME]))
    clash = set(NAMES) & set(wb.defined_names.keys())
    assert not clash, clash
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def landscape(ws, portrait=False):
    ws.page_setup.orientation = 'portrait' if portrait else 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def lined(ws, rng_, flag):
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def nz_date(e):
    return f'IF(N({e})=0,"",{e})'


def period_line(ws, row, last, text='="期间："&期间&"（在【首页】改年份、月份）"'):
    ws.merge_cells(f'A{row}:{last}{row}')
    plain(ws, row, 'A', text).font = F_SECTION
    ws[f'A{row}'].border = Border()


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


def ydsum(col, item, extra=''):
    return f'SUMIFS(yd_{col},yd_item,{ITEM[item]},yd_typ,1{extra})'


# ===================================================================================== 利润表
PL_LINES = [('一、营业收入', 1, ('rev', ['营业收入'])), ('减：营业成本', 2, ('exp', ['营业成本'])), ('税金及附加', 3, ('exp', ['税金及附加'])),
            ('销售费用', 4, ('exp', ['销售费用'])), ('管理费用', 5, ('exp', ['管理费用'])), ('财务费用', 6, ('exp', ['财务费用'])),
            ('其中：汇兑损益（收益以“－”号填列）', 7, ('fx', None)), ('二、营业利润（亏损以“－”号填列）', 8, '1-2-3-4-5-6'),
            ('加：营业外收入', 9, ('rev', ['营业外收入'])), ('减：营业外支出', 10, ('exp', ['营业外支出'])),
            ('三、利润总额（亏损总额以“－”号填列）', 11, '8+9-10'), ('减：所得税费用', 12, ('exp', ['所得税费用'])),
            ('四、净利润（净亏损以“－”号填列）', 13, '11-12')]


def build_pl(ws, r):
    ws.sheet_view.showGridLines = False
    title(ws, '利润表（小企业会计准则；年份、月份在【首页】改）', 'P')
    note(ws, '本月＝首页选的月份，本年累计＝那一年 1 月到选的月份；右边是这一年 1～12 月。数来自记账凭证：资金台帐每一行、订单出货（收入、成本）、'
             '采购、费用登记、手工凭证和月末调汇。财务费用里的汇兑损益：美元账户、美元客户月末按月末汇率调整的差额和结汇、购汇的差额（收益是负数）。', 'P', height=40)
    c = ws.cell(3, 1, '="编制单位："&公司名&"　　"&期间&"　　单位：元"')
    c.font = F_PLAIN
    heads(ws, 4, 'A', ['项目', '行次', '本月金额', '本年累计金额'])
    for m in range(1, 13):
        h = head(ws, 4, 4 + m, m)
        h.number_format = MONTH_HDR
    widths(ws, {'A': 40, 'B': 5, 'C': 15, 'D': 15})
    for m in range(1, 13):
        ws.column_dimensions[CL(4 + m)].width = 12
    ws.freeze_panes = 'C5'
    cols = [('C', 'mnet'), ('D', 'ynet')] + [(CL(4 + m), f'm{m}') for m in range(1, 13)]
    rows = {}
    row = 5
    for lab, no, spec in PL_LINES:
        is_total = isinstance(spec, str)
        (total if is_total else plain)(ws, row, 'A', lab)
        (total if is_total else auto)(ws, row, 'B', no, INT)
        rows[no] = row
        for c_, k in cols:
            put = total if is_total else auto
            if is_total:
                toks, num = [], ''
                for ch in spec + ' ':
                    if ch.isdigit():
                        num += ch
                    else:
                        if num:
                            toks.append(f'{c_}{rows[int(num)]}')
                            num = ''
                        if ch.strip():
                            toks.append(ch)
                put(ws, row, c_, '=ROUND(' + ''.join(toks) + ',2)', MONEY)
            else:
                kind, items = spec
                if kind == 'fx':
                    f = f"'{YD}'!{L.YDc[k]}{L.yd_row('fx')}"
                else:
                    f = '+'.join(ydsum(k, it) for it in items)
                    if kind == 'rev':
                        f = f'-({f})'
                put(ws, row, c_, f'=ROUND({f},2)', MONEY)
        row += 1
    ROWS['pl'] = rows
    landscape(ws)
    ws.print_area = f'A1:P{row - 1}'


# ===================================================================================== 资产负债表
def build_bs(ws, r):
    ws.sheet_view.showGridLines = False
    title(ws, '资产负债表（小企业会计准则；日期在【首页】改）', 'H')
    note(ws, '期末余额＝首页选的月份的月末，年初余额＝那一年 1 月 1 日（开账晚于年初的，是开账那天）。美元账户、美元客户按月末汇率折人民币（月末调汇）。'
             '应收账款按每个客户分正负：欠我们的放应收账款、先收的定金放预收账款；应付账款按每个供应商（先付的放预付账款）；其他应收、其他应付按每个明细'
             '（个人卡按每个账户）分正负；未分配利润含本年利润。最下面核对应为 0。', 'H', height=52)
    widths(ws, {'A': 30, 'B': 5, 'C': 15, 'D': 15, 'E': 30, 'F': 5, 'G': 15, 'H': 15})
    ws.cell(3, 1, '="编制单位："&公司名').font = F_PLAIN
    ws.cell(3, 5, '=TEXT(月末日,"yyyy年m月d日")&"　　单位：元"').font = F_PLAIN
    heads(ws, 4, 'A', ['资产', '行次', '期末余额', '年初余额', '负债和所有者权益', '行次', '期末余额', '年初余额'])
    ar_r, ap_r, pc_r = L.yd_row('ar'), L.yd_row('ap'), L.yd_row('pcard')
    yc = L.YDc

    def cell(key, col):
        return f"'{YD}'!${yc[col]}${key}"

    def item(name, b):
        return ydsum(b, name)

    def party(b, typ, op):
        return f'SUMIFS(yd_{b},yd_typ,{typ}' + (f',yd_{b},"{op}0")' if op else ')')

    def pool(b, sign):
        op = '>' if sign > 0 else '<'
        pc = cell(pc_r, b)
        parts = [ydsum(b, '其他应收款', f',yd_{b},"{op}0"'), ydsum(b, '其他应付款', f',yd_{b},"{op}0"'),
                 f'-{"MAX" if sign > 0 else "MIN"}({pc},0)',
                 f'SUMIFS(yd_{b},yd_typ,2,yd_s,{SYS["pcard"]},yd_{b},"{op}0")',
                 f'{"MAX" if sign > 0 else "MIN"}({pc}-SUMIFS(yd_{b},yd_typ,2,yd_s,{SYS["pcard"]}),0)']
        s_ = '+'.join(parts).replace('+-', '-')
        return s_ if sign > 0 else f'-({s_})'

    left = [('流动资产：', None, None), ('货币资金', 1, lambda b: item('货币资金', b)),
            ('应收账款', 2, lambda b: f'{item("应收账款", b)}-{party(b, 3, None)}+{party(b, 3, ">")}'),
            ('预付账款', 3, lambda b: f'{item("预付账款", b)}+{party(b, 4, ">")}'),
            ('其他应收款', 4, lambda b: pool(b, 1)),
            ('存货', 5, lambda b: item('存货', b)),
            ('流动资产合计', 6, 'sum:1-5'),
            ('非流动资产：', None, None),
            ('固定资产原价', 7, lambda b: item('固定资产原价', b)),
            ('减：累计折旧', 8, lambda b: f'-{item("累计折旧", b)}'),
            ('固定资产账面价值', 9, 'diff:7-8'),
            ('其他非流动资产', 10, lambda b: item('其他非流动资产', b)),
            ('非流动资产合计', 11, 'sum:9,10'),
            ('资产总计', 12, 'sum:6,11')]
    right = [('流动负债：', None, None), ('短期借款', 13, lambda b: f'-{item("短期借款", b)}'),
             ('应付账款', 14, lambda b: f'-({item("应付账款", b)}-{party(b, 4, None)}+{party(b, 4, "<")})'),
             ('预收账款', 15, lambda b: f'-({item("预收账款", b)}+{party(b, 3, "<")})'),
             ('应付职工薪酬', 16, lambda b: f'-{item("应付职工薪酬", b)}'),
             ('应交税费', 17, lambda b: f'-{item("应交税费", b)}'),
             ('其他应付款', 18, lambda b: pool(b, -1)),
             ('流动负债合计', 19, 'sum:13-18'),
             ('非流动负债：', None, None),
             ('长期借款', 20, lambda b: f'-{item("长期借款", b)}'),
             ('非流动负债合计', 21, 'sum:20'),
             ('负债合计', 22, 'sum:19,21'),
             ('所有者权益：', None, None),
             ('实收资本', 23, lambda b: f'-{item("实收资本", b)}'),
             ('资本公积', 24, lambda b: f'-{item("资本公积", b)}'),
             ('盈余公积', 25, lambda b: f'-{item("盈余公积", b)}'),
             ('未分配利润', 26, lambda b: f'-({item("未分配利润", b)}' + (f'+SUMIFS(yd_be,yd_cls,">=4",yd_typ,1))' if b == 'be' else ')')),
             ('所有者权益合计', 27, 'sum:23-26'),
             ('负债和所有者权益总计', 28, 'sum:22,27')]
    Lr = {}

    def fill_side(side, c_lab, c_no, c_end, c_start, row0):
        row = row0
        for lab, no, f in side:
            is_total = isinstance(f, str)
            if no is None:
                plain(ws, row, c_lab, lab).font = F_SECTION
                plain(ws, row, c_no); plain(ws, row, c_end); plain(ws, row, c_start)
            else:
                put = total if is_total else auto
                (total if is_total else plain)(ws, row, c_lab, ('　' if not is_total else '') + lab)
                put(ws, row, c_no, no, INT)
                Lr[no] = row
                for c_, b in ((c_end, 'be'), (c_start, 'y0')):
                    if is_total:
                        kind, spec = f.split(':')
                        if kind == 'sum':
                            refs = []
                            for part in spec.split(','):
                                if '-' in part:
                                    a_, b_ = map(int, part.split('-'))
                                    refs += [f'{c_}{Lr[x]}' for x in range(a_, b_ + 1)]
                                else:
                                    refs.append(f'{c_}{Lr[int(part)]}')
                            put(ws, row, c_, '=ROUND(' + '+'.join(refs) + ',2)', MONEY)
                        else:
                            a_, b_ = map(int, spec.split('-'))
                            put(ws, row, c_, f'=ROUND({c_}{Lr[a_]}-{c_}{Lr[b_]},2)', MONEY)
                    else:
                        put(ws, row, c_, f'=ROUND({f(b)},2)', MONEY)
            row += 1
        return row

    end_l = fill_side(left, 'A', 'B', 'C', 'D', 5)
    end_r = fill_side(right, 'E', 'F', 'G', 'H', 5)
    last = max(end_l, end_r) + 1
    ws.merge_cells(f'A{last}:B{last}')
    ws.merge_cells(f'A{last + 1}:B{last + 1}')
    plain(ws, last, 'A', '核对：资产－负债和权益（应为 0）')
    auto(ws, last, 'C', f'=ROUND(C{Lr[12]}-G{Lr[28]},2)', MONEY)
    auto(ws, last, 'D', f'=ROUND(D{Lr[12]}-H{Lr[28]},2)', MONEY)
    cf_bad(ws, f'C{last}:D{last}', f'ABS(C{last})>=0.01')
    plain(ws, last + 1, 'A', '其中：待查（科目没选对的钱）')
    pend = L.yd_row('pending')
    auto(ws, last + 1, 'C', f"={cell(pend, 'be')}", MONEY)
    auto(ws, last + 1, 'D', f"={cell(pend, 'y0')}", MONEY)
    cf_bad(ws, f'C{last + 1}:D{last + 1}', f'ABS(C{last + 1})>=0.01')
    ROWS['bs'] = dict(Lr)
    ROWS['bs_check'] = last
    ROWS['bs_pending'] = last + 1
    landscape(ws, portrait=True)
    ws.print_area = f'A1:H{last + 1}'


# ===================================================================================== 科目余额表
N_KB = 2 * N_KM + N_ACC + N_KH + N_GY          # lines: 总账, 明细, 资金账户, 客户, 供应商


def build_kb(ws, r):
    ws.sheet_view.showGridLines = False
    title(ws, '科目余额表（年份、月份在【首页】改）', 'K')
    note(ws, '按科目代码排：每个总账科目一行（粗体），下面缩进的是它的明细科目和辅助核算（每个资金账户、客户、供应商），没有数的不列。期初＝选的月份的月初，'
             '本期＝那个月，本年累计＝1 月到那个月；损益类科目的余额是本年累计（年底自动转进未分配利润）。合计只加总账，借方＝贷方才对。', 'K', height=40)
    ws.freeze_panes = 'C8'
    widths(ws, {'A': 9, 'B': 30, 'C': 5, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14, 'J': 14, 'K': 14})
    period_line(ws, 3, 'K', '="期间："&期间&"（本年累计：1～"&选月&"月）　　编制单位："&公司名')
    for a, b, t in (('A', 'A', '代码'), ('B', 'B', '科目名称'), ('C', 'C', '方向'), ('D', 'E', '期初余额'), ('F', 'G', '本期发生额'),
                    ('H', 'I', '本年累计发生额'), ('J', 'K', '期末余额')):
        if a != b:
            ws.merge_cells(f'{a}4:{b}4')
            head(ws, 4, a, t); head(ws, 4, b, None)
            head(ws, 5, a, '借方'); head(ws, 5, b, '贷方')
        else:
            ws.merge_cells(f'{a}4:{a}5')
            head(ws, 4, a, t); head(ws, 5, a, None)
    vals = [('D', 'MAX({bm},0)'), ('E', 'MAX(-{bm},0)'), ('F', '{mdr}'), ('G', '{mcr}'), ('H', '{ydr}'), ('I', '{ycr}'),
            ('J', 'MAX({be},0)'), ('K', 'MAX(-{be},0)')]
    k0 = 8
    last = k0 + N_KB - 1
    for n in range(1, N_KB + 1):
        row = k0 + n - 1
        helper(ws, row, 'M', f'=IFERROR(MATCH({n},yd_rg,0),0)', INT)
        helper(ws, row, 'N', f'=IFERROR(MATCH({n},yd_rd,0),0)', INT)
        helper(ws, row, 'O', f'=IF($M{row}>0,1,0)', INT)
        g, d = f'$M{row}', f'$N{row}'
        p_ = f'({g}+{d})'
        blank = f'{p_}=0'
        plain(ws, row, 'A', f'=IF({blank},"",IF({g}>0,INDEX(yd_glc,{g})&"",INDEX(yd_code,{d})&""))').border = Border()
        plain(ws, row, 'B', (f'=IF({blank},"",IF({g}>0,INDEX(yd_gln,{g})&"",IF(INDEX(yd_typ,{d})=1,"　　"&INDEX(yd_dname,{d}),'
                             f'"　　　"&INDEX(yd_name,{d}))))')).border = Border()
        plain(ws, row, 'C', f'=IF({blank},"",INDEX(yd_dirn,{p_})&"")').border = Border()
        sm = lambda k: f'IF({g}>0,SUMIFS(yd_{k},yd_glc,INDEX(yd_glc,{g}),yd_typ,1),INDEX(yd_{k},{d}))'
        dd_ = {k: sm(k) for k in ('bm', 'mdr', 'mcr', 'ydr', 'ycr', 'be')}
        for c_, tpl in vals:
            plain(ws, row, c_, f'=IF({blank},"",ROUND({tpl.format(**dd_)},2))', MONEY).border = Border()
    lined(ws, f'A{k0}:K{last}', f'($M{k0}+$N{k0})>0')
    ws.conditional_formatting.add(f'A{k0}:K{last}', FormulaRule(formula=[f'$O{k0}=1'], font=Font(bold=True)))
    total(ws, 6, 'A'); total(ws, 6, 'B', '合计（总账）'); total(ws, 6, 'C')
    for c_ in 'DEFGHIJK':
        total(ws, 6, c_, f'=ROUND(SUMIFS({c_}{k0}:{c_}{last},$O${k0}:$O${last},1),2)', MONEY)
    plain(ws, 7, 'B', '核对：借方－贷方（应为 0）')
    for a, b in (('D', 'E'), ('F', 'G'), ('H', 'I'), ('J', 'K')):
        auto(ws, 7, a, f'=ROUND({a}6-{b}6,2)', MONEY)
    cf_bad(ws, 'D7:J7', 'AND(ISNUMBER(D7),ABS(D7)>=0.01)')
    for c_ in 'MNOP':
        ws.column_dimensions[c_].hidden = True
    ROWS['kb'] = dict(k0=k0, tot=6, last=last)
    landscape(ws)
    helper(ws, 2, 'P', f'={k0 - 1}+MAX(1,MAX(yd_rg),MAX(yd_rd))', INT)
    PRINT[KB] = f"'{KB}'!$A$1:INDEX('{KB}'!$K$1:$K${last},'{KB}'!$P$2)"
    ws.print_title_rows = '4:5'


# ===================================================================================== 记账凭证
def build_pz(ws, r):
    ws.sheet_view.showGridLines = False
    zj, dd, cg, fy, sg = r.zj, r.dd, r.cg, r.fy, r.sg
    title(ws, '记账凭证（月份在【首页】改，凭证号在 B3 选；可以直接打印）', 'E', height=28)
    note(ws, '资金台帐每一行是一张记账凭证（记-001 起按月编号）。转账凭证（转-001 起）每月按顺序：采购明细每一行、费用登记每一行、订单出货'
             '（收入和结转成本）、手工凭证、最后一张月末调汇（美元账户、美元客户按月末汇率调整，差额记汇兑损益）。下面的「本月凭证目录」列出这个月所有凭证。',
             'E', height=48)
    widths(ws, {'A': 30, 'B': 16, 'C': 28, 'D': 15, 'E': 15})
    plain(ws, 3, 'A', '凭证号（下拉选；空＝本月第一张）').font = F_TOTAL
    inp(ws, 3, 'B', None)
    plain(ws, 3, 'C', '="期间："&期间').font = F_SECTION
    # ---- hidden helpers in Q:R
    H = {}
    hs = [('n_cg', f'=COUNTIFS({cg("ym")},c_ym,{cg("ok")},1)'), ('n_fy', f'=COUNTIFS({fy("ym")},c_ym,{fy("ok")},1)'),
          ('n_dd', f'=COUNTIFS({dd("sym")},c_ym,{dd("post")},1)'), ('n_sg', f'=COUNTIFS({sg("ym")},c_ym,{sg("first")},1)'),
          ('n_fx', '=IF(hx_nfx>0,1,0)'), ('a1', '={n_cg}'), ('a2', '={a1}+{n_fy}'), ('a3', '={a2}+{n_dd}'), ('a4', '={a3}+{n_sg}'),
          ('n_z', '={a4}+{n_fx}'), ('n_j', f'=COUNTIFS({zj("ym")},c_ym,{zj("ok")},1)'),
          ('sel', '=IF(TRIM($B$3&"")="",IF({n_z}>0,"转-001",IF({n_j}>0,"记-001","")),TRIM($B$3&""))'),
          ('word', '=LEFT({sel},1)'), ('n', '=IFERROR(VALUE(MID({sel},3,9)),0)'),
          ('t0', ('=IF({word}="记",IF(AND({n}>=1,{n}<={n_j}),1,0),IF({word}="转",IF({n}<1,0,IF({n}<={a1},2,IF({n}<={a2},3,'
                  'IF({n}<={a3},4,IF({n}<={a4},5,IF(AND({n}={a4}+1,{n_fx}=1),6,0)))))),0))')),
          ('key', '=c_ym*10000+{n}'),
          ('p', (f'=IF({{t0}}=1,IFERROR(MATCH({{key}},{zj("vk")},0),0),IF({{t0}}=2,IFERROR(MATCH({{key}},{cg("vk")},0),0),'
                 f'IF({{t0}}=3,IFERROR(MATCH({{key}},{fy("vk")},0),0),IF({{t0}}=4,IFERROR(MATCH({{key}},{dd("vk")},0),0),'
                 f'IF({{t0}}=5,IFERROR(MATCH({{key}},{sg("vk")},0),0),0)))))')),
          ('t', '=IF(AND({t0}>=1,{t0}<=5,{p}=0),0,{t0})'),
          ('nfx', '=hx_nfx')]
    for i, (k, f) in enumerate(hs):
        H[k] = f'$R${3 + i}'
    for i, (k, f) in enumerate(hs):
        helper(ws, 3 + i, 'Q', k)
        helper(ws, 3 + i, 'R', f.format(**H), None if k in ('sel', 'word') else INT)
    T, P, N_ = H['t'], H['p'], H['nfx']
    ix = lambda name: f'INDEX({name},{P})'
    c_ = ws.cell(5, 1, '记　账　凭　证')
    c_.font = Font(name=FONT, size=16, bold=True)
    c_.alignment = Alignment(horizontal='center')
    ws.merge_cells('A5:E5')
    date_f = (f'IF({T}=0,"",CHOOSE({T},{ix(zj("date_u"))},{ix(cg("date_u"))},{ix(fy("date_u"))},{ix(dd("ship_e"))},'
              f'{ix(sg("date_u"))},月末日))')
    plain(ws, 6, 'A', '="单位："&公司名')
    plain(ws, 6, 'B', f'=IF({T}=0,"","日期："&TEXT({date_f},"yyyy-mm-dd"))')
    plain(ws, 6, 'C', f'="凭证号："&IF({T}=0,"（这个月没有这张凭证）",{H["sel"]})')
    plain(ws, 6, 'D', '附件：　　张')
    heads(ws, 7, 'A', ['摘要', '总账科目', '明细科目', '借方金额', '贷方金额'])
    # ---- candidate lines (hidden T:Y on rows 8..37): value, subject, aux, memo, rank
    acc_name, kh_name, gy_name = r.acc('name'), r.kh('name'), r.gy('name')
    for i in range(1, N_VL + 1):
        row = 7 + i
        q = f'$Y{row}'
        helper(ws, row, 'Y', f'=IF({T}<>5,0,IFERROR(MATCH(({H["key"]})*100+{i},{sg("lk")},0),0))', INT)
        fxpos = f'MATCH({i},hx_rc,0)'

        def opt(lst, default='0'):
            return lst if lst is not None else default
        v_zj = {1: ix(zj('v1')), 2: ix(zj('v2')), 3: ix(zj('v3'))}.get(i, '0')
        v_cg = ix(cg(f'v{i}')) if i <= 7 else '0'
        v_fy = {1: ix(fy('v1')), 2: ix(fy('v2'))}.get(i, '0')
        v_dd = ix(dd(f'v{i}')) if i <= 8 else '0'
        v_sg = f'IF({q}=0,0,INDEX({sg("v")},{q}))'
        v_fx = f'IF({i}<={N_},INDEX(hx_adjM,{fxpos}),IF({i}={N_}+1,hxf_adjM,0))'
        helper(ws, row, 'T', f'=IF({T}=0,0,N(CHOOSE({T},{v_zj},{v_cg},{v_fy},{v_dd},{v_sg},{v_fx})))', MONEY)
        s_zj = {1: ix(zj('s1')), 2: ix(zj('s2')), 3: str(SYS['fx'])}.get(i, '0')
        s_cg = str(SYS[CG_SUBJ[i - 1]]) if i <= 7 else '0'
        s_fy = {1: ix(fy('s1')), 2: str(SYS['ap'])}.get(i, '0')
        s_dd = str(SYS[DD_SUBJ[i - 1]]) if i <= 8 else '0'
        s_sg = f'IF({q}=0,0,INDEX({sg("s1")},{q}))'
        s_fx = f'IF({i}<={N_},INDEX(hx_s,{fxpos}),IF({i}={N_}+1,{SYS["fx"]},0))'
        helper(ws, row, 'U', f'=IF({T}=0,0,N(CHOOSE({T},{s_zj},{s_cg},{s_fy},{s_dd},{s_sg},{s_fx})))', INT)
        t2 = ix(zj('t2'))
        a_zj = {1: f'INDEX({acc_name},{ix(zj("acct_i"))})',
                2: f'IF({t2}=1,INDEX({acc_name},{ix(zj("a2"))}),IF({t2}=2,INDEX({kh_name},{ix(zj("a2"))}),IF({t2}=3,INDEX({gy_name},{ix(zj("a2"))}),"")))'}.get(i, '""')
        a_cg = f'INDEX({gy_name},{ix(cg("sup_i"))})' if i == 7 else '""'
        a_fy = f'INDEX({gy_name},{ix(fy("sup_i"))})' if i == 2 else '""'
        a_dd = f'INDEX({kh_name},{ix(dd("cus_i"))})' if i == 1 else '""'
        a_fx = f'IF({i}<={N_},INDEX(hx_name,{fxpos}),"")'
        helper(ws, row, 'V', f'=IF({T}=0,"",CHOOSE({T},{a_zj},{a_cg},{a_fy},{a_dd},"",{a_fx})&"")', None)
        m_zj = f'{ix(zj("memo"))}&""'
        m_cg = f'"采购："&{ix(cg("ord"))}&" "&{ix(cg("goods"))}'
        m_fy = f'IF(TRIM({ix(fy("memo"))}&"")="","费用："&{ix(fy("ord"))},{ix(fy("memo"))}&"")'
        m_dd = f'"出货："&{ix(dd("no"))}&" "&{ix(dd("cus"))}'
        m_sg = f'IF({q}=0,"",INDEX({sg("memo")},{q})&"")'
        m_fx = '"月末调汇（月末汇率 "&TEXT(INDEX(hx_rate_m,1,选月+1),"0.0000")&"）"'
        helper(ws, row, 'W', f'=IF({T}=0,"",CHOOSE({T},{m_zj},{m_cg},{m_fy},{m_dd},{m_sg},{m_fx}))', None)
        v = f'$T{row}'
        helper(ws, row, 'X', (f'=IF(ABS({v})<0.005,"",IF({v}>0,COUNTIF($T$8:$T{row},">=0.005"),'
                              f'COUNTIF($T$8:$T${7 + N_VL},">=0.005")+COUNTIF($T$8:$T{row},"<=-0.005")))'), INT)
    H['nl'] = '$R$2'
    helper(ws, 2, 'Q', 'nl')
    helper(ws, 2, 'R', f'=MAX(5,COUNT($X$8:$X${7 + N_VL}))', INT)
    vend = 7 + N_VL + 2
    for j in range(1, N_VL + 3):
        row = 7 + j
        st = f'$AA{row}'
        helper(ws, row, 'AA', f'=IF({j}<={H["nl"]},1,IF({j}={H["nl"]}+1,2,IF({j}={H["nl"]}+2,3,0)))', INT)
        helper(ws, row, 'Z', f'=IFERROR(MATCH({j},$X$8:$X${7 + N_VL},0),0)' if j <= N_VL else '=0', INT)
        q = f'$Z{row}'
        s_ = f'INDEX($U$8:$U${7 + N_VL},{q})'
        aux = f'INDEX($V$8:$V${7 + N_VL},{q})'
        v = f'INDEX($T$8:$T${7 + N_VL},{q})'
        helper(ws, row, 'AB', f'=IF(AND({st}=1,{q}>0),IF({v}>0,{v},0),0)', MONEY)
        helper(ws, row, 'AC', f'=IF(AND({st}=1,{q}>0),IF({v}<0,-{v},0),0)', MONEY)
        line = f'AND({st}=1,{q}>0)'
        plain(ws, row, 'A', f'=IF({line},INDEX($W$8:$W${7 + N_VL},{q}),IF({st}=2,"合计",IF({st}=3,"制单："&制单人,"")))', wrap=True)
        plain(ws, row, 'B', f'=IF({line},INDEX({r.km("gl")},{s_})&"",IF({st}=3,"审核："&审核人,""))')
        det = f'TRIM(INDEX({r.km("det")},{s_})&"")'
        plain(ws, row, 'C', f'=IF({line},IF({aux}="",{det},IF({det}="",{aux},{det}&"—"&{aux})),IF({st}=3,"记账：",""))')
        plain(ws, row, 'D', f'=IF({line},IF($AB{row}>0,$AB{row},""),IF({st}=2,ROUND(SUM($AB$8:$AB${vend}),2),""))', MONEY)
        plain(ws, row, 'E', f'=IF({line},IF($AC{row}>0,$AC{row},""),IF({st}=2,ROUND(SUM($AC$8:$AC${vend}),2),""))', MONEY)
        for c in 'ABCDE':
            ws[f'{c}{row}'].border = Border()
        ws.row_dimensions[row].height = 18
    lined(ws, f'A8:E{vend}', 'OR($AA8=1,$AA8=2)')
    ws.conditional_formatting.add(f'A8:E{vend}', FormulaRule(formula=['$AA8=2'], font=Font(bold=True), fill=FILL_TOTAL))
    c_ = ws.cell(4, 1, (f'=IF({H["n_z"]}+{H["n_j"]}=0,"这个月还没有凭证",IF({T}=0,"这个月没有这张凭证（看下面的凭证目录）",'
                        f'IF(ROUND(SUM($AB$8:$AB${vend})-SUM($AC$8:$AC${vend}),2)<>0,"借贷不平，请检查","")))'))
    c_.font = F_WARN
    ws.cell(4, 3, f'=IF(AND({T}=6,{N_}+1>{N_VL}),"调汇的客户太多，只列了前 {N_VL - 1} 行","")').font = F_WARN
    tr_ = vend
    for c in ('Q', 'R', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC'):
        ws.column_dimensions[c].hidden = True
    ROWS['pz'] = dict(top=8, H=H)
    helper(ws, 2, 'S', f'=7+{H["nl"]}+2', INT)
    ws.column_dimensions['S'].hidden = True
    PRINT[PZ] = f"'{PZ}'!$A$1:INDEX('{PZ}'!$E$1:$E${vend},'{PZ}'!$S$2)"
    landscape(ws, portrait=True)
    # ---- 本月凭证目录
    d0 = vend + 3
    section(ws, d0, '="本月凭证目录："&期间&"（转账凭证在前，记账凭证在后）"')
    heads(ws, d0 + 1, 'A', ['摘要', '凭证号', '日期', '借方合计', '来源'])
    head(ws, d0 + 1, 'G', '凭证号', helper=True)
    for k in range(1, N_DIR + 1):
        row = d0 + 1 + k
        isz = f'{k}<={H["n_z"]}'
        n = f'IF({isz},{k},{k}-{H["n_z"]})'
        helper(ws, row, 'H', (f'=IF({isz},IF({k}<={H["a1"]},2,IF({k}<={H["a2"]},3,IF({k}<={H["a3"]},4,IF({k}<={H["a4"]},5,6)))),'
                              f'IF({k}-{H["n_z"]}<={H["n_j"]},1,0))'), INT)
        tt = f'$H{row}'
        key = f'(c_ym*10000+{n})'
        mt = lambda name: f'IFERROR(MATCH({key},{name},0),0)'
        helper(ws, row, 'I', (f'=IF({tt}=0,0,IF({tt}=6,-1,IF({tt}=1,{mt(zj("vk"))},IF({tt}=2,{mt(cg("vk"))},IF({tt}=3,{mt(fy("vk"))},'
                              f'IF({tt}=4,{mt(dd("vk"))},{mt(sg("vk"))}))))))'), INT)
        pp = f'$I{row}'
        g = lambda name: f'INDEX({name},{pp})'
        vno = f'IF({tt}=0,"",IF({tt}=1,"记-","转-")&TEXT({n},"000"))'
        helper(ws, row, 'G', f'={vno}', None)
        ok_ = f'OR({tt}=6,AND({tt}>=1,{pp}>0))'
        plain(ws, row, 'A', (f'=IF(NOT({ok_}),"",CHOOSE({tt},{g(zj("memo"))}&"","采购："&{g(cg("ord"))}&" "&{g(cg("goods"))},'
                             f'IF(TRIM({g(fy("memo"))}&"")="","费用："&{g(fy("ord"))},{g(fy("memo"))}&""),"出货："&{g(dd("no"))}&" "&{g(dd("cus"))},'
                             f'{g(sg("memo"))}&"","月末调汇"))')).border = Border()
        plain(ws, row, 'B', f'=IF(NOT({ok_}),"",$G{row})').border = Border()
        plain(ws, row, 'C', (f'=IF(NOT({ok_}),"",CHOOSE({tt},{g(zj("date_u"))},{g(cg("date_u"))},{g(fy("date_u"))},{g(dd("ship_e"))},'
                             f'{g(sg("date_u"))},月末日))'), DATE).border = Border()
        plain(ws, row, 'D', (f'=IF(NOT({ok_}),"",CHOOSE({tt},{g(zj("vtot"))},{g(cg("vtot"))},{g(fy("vtot"))},{g(dd("vtot"))},'
                             f'{g(sg("vtot"))},ROUND(SUM(hx_mdr)+hxf_mdr,2)))'), MONEY).border = Border()
        plain(ws, row, 'E', f'=IF(NOT({ok_}),"",CHOOSE({tt},"资金台帐","采购明细","费用登记","订单出货","手工凭证","月末调汇"))').border = Border()
    dlast = d0 + 1 + N_DIR
    lined(ws, f'A{d0 + 2}:E{dlast}', f'$B{d0 + 2}<>""')
    ws.cell(d0, 4, f'=IF({H["n_z"]}+{H["n_j"]}>{N_DIR},"这个月超过 {N_DIR} 张，只列前 {N_DIR} 张","")').font = F_WARN
    for c in 'GHI':
        ws.column_dimensions[c].hidden = True
    nm('L_凭证', f"OFFSET('{PZ}'!$G${d0 + 2},0,0,MAX(1,MIN({N_DIR},{H['n_z']}+{H['n_j']})),1)")
    from openpyxl.worksheet.datavalidation import DataValidation
    dvv = DataValidation(type='list', formula1='L_凭证', allow_blank=True)
    dvv.showErrorMessage = False
    ws.add_data_validation(dvv)
    dvv.add('B3')
    ROWS['pz_dir'] = d0 + 2




# ===================================================================================== 订单利润
def build_op(ws, r):
    D = lambda key: (lambda i, x: f'INDEX(dg_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '订单号', 13, None, D('no')), ('C', '客户', 13, None, D('cus')),
            ('D', '方式', 6, None, lambda i, x: f'IF(INDEX(dg_mode,{i})=2,"代理","买断")'),
            ('E', '币种', 6, None, lambda i, x: f'IF(INDEX(dg_cur,{i})=2,"美元","人民币")'),
            ('F', '下单日期', 11, DATE, lambda i, x: nz_date(f'INDEX(dg_date_u,{i})')),
            ('G', '出货日期', 11, DATE, lambda i, x: f'IF(INDEX(dg_shipped,{i})=1,INDEX(dg_ship_e,{i}),"")'),
            ('H', '销售额／佣金\n（原币）', 13, MONEY, D('base')),
            ('I', '出货汇率', 8, FXF, lambda i, x: f'IF(INDEX(dg_rev,{i})=0,"",INDEX(dg_rate,{i}))'),
            ('J', '收入\n（人民币）', 13, MONEY, D('rev')), ('K', '采购成本\n（不含税）', 13, MONEY, D('cost')),
            ('L', '订单费用', 11, MONEY, D('exp')), ('M', '进项税转出', 10, MONEY, D('vout')),
            ('N', '毛利', 12, MONEY, D('gp')), ('O', '毛利率', 7, PCT, D('gpr')),
            ('P', '已收（原币）', 13, MONEY, D('recv')), ('Q', '未收（原币）\n（负数＝多收）', 13, MONEY, D('left')),
            ('R', '状态', 16, None, D('state'))]
    last_col = 'R'
    title(ws, '订单利润（每个订单：收入、采购成本、订单费用、毛利；年份、月份在【首页】改）', last_col)
    note(ws, '列出还没出货的订单和今年（到选的月份）出货的订单。收入＝出货那天的销售额（代理订单＝佣金）×出货汇率；采购成本＝【采购明细】这个订单的货'
             '（不含税）加开账前采购成本；订单费用＝资金台帐、费用登记填了订单号的运费、货代、报关、验货、样品…（【科目表】订单费用＝是）；'
             '进项税转出＝出口退税不退的部分。毛利只算已经出货的订单。都算到选的月份月末。', last_col, height=48)
    period_line(ws, 3, last_col, '="期间："&期间&"（今年出货的，加上到月末还没出货的）"')
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', ('="今年已出货 "&COUNTIFS(dg_list,1,dg_shipped,1)&" 个订单，收入 "&TEXT(SUMIFS(dg_rev,dg_list,1),"#,##0.00")&'
                       '"，毛利 "&TEXT(SUMIFS(dg_gp,dg_list,1),"#,##0.00")&"；还没出货 "&COUNTIFS(dg_list,1,dg_shipped,0)&" 个"')).font = F_PLAIN
    ws['A4'].border = Border()
    last = listing(ws, 5, N_DD, 'dg_rc', cols, 'T', height=44, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计（已出货）')
    for c_ in 'CDEFGHIOPQR':
        total(ws, 6, c_)
    for c_, k in (('J', 'rev'), ('K', 'cost'), ('L', 'exp'), ('M', 'vout'), ('N', 'gp')):
        total(ws, 6, c_, f'=ROUND(SUMIFS(dg_{k},dg_list,1,dg_shipped,1),2)', MONEY)
    total(ws, 6, 'O', '=IF(J6=0,"",N6/J6)', PCT)
    cf_remind(ws, f'R7:R{last}', 'OR(LEFT($R7,2)="逾期",LEFT($R7,4)="未出货，")')
    ws.freeze_panes = 'C7'
    ws.auto_filter.ref = f'A5:{last_col}{last}'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, 'U', 6, 'dg_rc', last_col, last)
    ROWS['op'] = dict(list0=7, tot=6)


# ===================================================================================== 应收账款
def build_ys(ws, r):
    C = lambda key: (lambda i, x: f'INDEX(wc_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '客户', 16, None, C('name')),
            ('C', '币种', 6, None, lambda i, x: f'IF(INDEX(wc_cur,{i})=2,"美元","人民币")'),
            ('D', '年初余额\n（原币）', 13, MONEY, C('b0')), ('E', '本年出货\n（原币）', 13, MONEY, C('ship')),
            ('F', '本年收款\n（原币）', 13, MONEY, C('recv')), ('G', '期末余额（原币）\n（负数＝预收）', 14, MONEY, C('bM')),
            ('H', '月末汇率', 8, FXF, lambda i, x: f'IF(INDEX(wc_cur,{i})=2,INDEX(wc_rM,{i}),"")'),
            ('I', '期末折人民币\n（账面）', 14, MONEY, C('kM')),
            ('J', '还没到期\n（原币）', 12, MONEY, C('notdue')),
            ('K', '逾期 30 天内', 12, MONEY, lambda i, x: f'INDEX(wc_od0,{i})-INDEX(wc_od30,{i})'),
            ('L', '逾期 31～90 天', 12, MONEY, lambda i, x: f'INDEX(wc_od30,{i})-INDEX(wc_od90,{i})'),
            ('M', '逾期 90 天以上', 12, MONEY, C('od90')),
            ('N', '最近收款日', 11, DATE, lambda i, x: nz_date(f'INDEX(wc_last,{i})'))]
    last_col = 'N'
    title(ws, '应收账款（按客户，原币；年份、月份在【首页】改）', last_col)
    note(ws, '每个有往来的客户一行，金额都是客户的币种（美元客户按美元）。年初＝那一年 1 月 1 日的余额（含【客户】表的期初），本年出货＝订单出货'
             '（买断＝销售金额，代理＝佣金），本年收款＝资金台帐填了这个客户的钱（退款是负数），期末＝年初＋出货－收款，负数＝预收（先收的定金）。'
             '期末折人民币＝账面（美元按月末汇率调过汇）。逾期按每个订单的尾款到期日（出货日＋账期），这家所有的收款先冲最早到期的。', last_col, height=52)
    period_line(ws, 3, last_col, '="截止："&TEXT(月末日,"yyyy年m月d日")&"（"&期间&"）"')
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', ('="美元客户期末 "&TEXT(SUMIFS(wc_bM,wc_list,1,wc_cur,2),"#,##0.00")&" 美元、人民币客户 "&'
                       'TEXT(SUMIFS(wc_bM,wc_list,1,wc_cur,1),"#,##0.00")&" 元；折人民币合计 "&TEXT(SUMIFS(wc_kM,wc_list,1),"#,##0.00")&'
                       '"；逾期（美元）"&TEXT(SUMIFS(wc_od0,wc_list,1,wc_cur,2),"#,##0.00")')).font = F_PLAIN
    ws['A4'].border = Border()
    last = listing(ws, 5, N_KH, 'wc_rc', cols, 'P', height=44, skip=2)
    for rr, cur, lab in ((6, 2, '美元客户合计（美元）'), (7, 1, '人民币客户合计（元）')):
        total(ws, rr, 'A')
        total(ws, rr, 'B', lab)
        total(ws, rr, 'C')
        for c_, k in (('D', 'b0'), ('E', 'ship'), ('F', 'recv'), ('G', 'bM'), ('I', 'kM'), ('J', 'notdue'), ('M', 'od90')):
            total(ws, rr, c_, f'=ROUND(SUMIFS(wc_{k},wc_list,1,wc_cur,{cur}),2)', MONEY)
        total(ws, rr, 'H')
        total(ws, rr, 'K', f'=ROUND(SUMIFS(wc_od0,wc_list,1,wc_cur,{cur})-SUMIFS(wc_od30,wc_list,1,wc_cur,{cur}),2)', MONEY)
        total(ws, rr, 'L', f'=ROUND(SUMIFS(wc_od30,wc_list,1,wc_cur,{cur})-SUMIFS(wc_od90,wc_list,1,wc_cur,{cur}),2)', MONEY)
        total(ws, rr, 'N')
    cf_remind(ws, f'K8:M{last}', 'N(K8)>0.005')
    ws.freeze_panes = 'C8'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, 'Q', 7, 'wc_rc', last_col, last)
    ROWS['ys'] = dict(list0=8)


# ===================================================================================== 应付账款
def build_yf(ws, r):
    C = lambda key: (lambda i, x: f'INDEX(ws_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '供应商', 16, None, C('name')),
            ('C', '年初余额\n（负数＝预付）', 14, MONEY, C('y0')), ('D', '本年采购、费用', 14, MONEY, C('buy')),
            ('E', '本年付款', 13, MONEY, C('pay')), ('F', '期末余额\n（负数＝预付）', 14, MONEY, C('bE')),
            ('G', '还没到期', 13, MONEY, C('notdue')),
            ('H', '到期没付\n30 天内', 12, MONEY, lambda i, x: f'INDEX(ws_od0,{i})-INDEX(ws_od30,{i})'),
            ('I', '到期没付\n31～90 天', 12, MONEY, lambda i, x: f'INDEX(ws_od30,{i})-INDEX(ws_od90,{i})'),
            ('J', '到期没付\n90 天以上', 12, MONEY, C('od90')),
            ('K', '最近付款日', 11, DATE, lambda i, x: nz_date(f'INDEX(ws_last,{i})'))]
    last_col = 'K'
    title(ws, '应付账款（按供应商，人民币；年份、月份在【首页】改）', last_col)
    note(ws, '每个有往来的供应商一行。年初＝那一年 1 月 1 日欠他的（含【供应商】表的期初），本年采购、费用＝【采购明细】（含税）＋【费用登记】，'
             '本年付款＝资金台帐填了这个供应商的钱（退回来的是负数），期末＝年初＋采购费用－付款，负数＝预付。到期日＝到货（登记）日期＋账期，'
             '这家所有的付款先冲最早到期的。', last_col, height=48)
    period_line(ws, 3, last_col, '="截止："&TEXT(月末日,"yyyy年m月d日")&"（"&期间&"）"')
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', ('="共 "&MAX(ws_rc)&" 个供应商；期末欠供应商 "&TEXT(SUMIFS(ws_bE,ws_list,1,ws_bE,">0"),"#,##0.00")&'
                       '"，预付 "&TEXT(-SUMIFS(ws_bE,ws_list,1,ws_bE,"<0"),"#,##0.00")&"，到期没付 "&TEXT(SUMIFS(ws_od0,ws_list,1),"#,##0.00")')).font = F_PLAIN
    ws['A4'].border = Border()
    last = listing(ws, 5, N_GY, 'ws_rc', cols, 'M', height=44, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for c_, k in (('C', 'y0'), ('D', 'buy'), ('E', 'pay'), ('F', 'bE'), ('G', 'notdue'), ('J', 'od90')):
        total(ws, 6, c_, f'=ROUND(SUMIFS(ws_{k},ws_list,1),2)', MONEY)
    total(ws, 6, 'H', '=ROUND(SUMIFS(ws_od0,ws_list,1)-SUMIFS(ws_od30,ws_list,1),2)', MONEY)
    total(ws, 6, 'I', '=ROUND(SUMIFS(ws_od30,ws_list,1)-SUMIFS(ws_od90,ws_list,1),2)', MONEY)
    total(ws, 6, 'K')
    cf_remind(ws, f'H7:J{last}', 'N(H7)>0.005')
    ws.freeze_panes = 'C7'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, 'N', 6, 'ws_rc', last_col, last)
    ROWS['yf'] = dict(list0=7)


# ===================================================================================== 客户对账单 / 供应商对账单
def build_stmt(ws, r, kind):
    kh = kind == 'kh'
    zj, dd, cg, fy = r.zj, r.dd, r.cg, r.fy
    who = '客户' if kh else '供应商'
    ws.sheet_view.showGridLines = False
    title(ws, f'{who}对账单（B3 选{who}，D3、F3 改起止日期）', 'G')
    note(ws, (f'B3 选一个{who}（空着＝【应收账款】第一个），D3 起始日期（空＝今年 1 月 1 日，不早于开账），F3 截止日期（空＝首页选的月份的月末）。'
              f'{"出货按订单的出货日期（买断＝销售金额，代理＝佣金），收款是资金台帐填了这个客户的钱；金额是客户的币种。" if kh else "采购、费用按登记的日期（含税），付款是资金台帐填了这个供应商的钱。"}'
              f'按日期排，逐行算余额。'), 'G', height=40)
    plain(ws, 3, 'A', f'{who}').font = F_TOTAL
    inp(ws, 3, 'B', None)
    plain(ws, 3, 'C', '起始日期').font = F_TOTAL
    inp(ws, 3, 'D', None, DATE_CN)
    plain(ws, 3, 'E', '截止日期').font = F_TOTAL
    inp(ws, 3, 'F', None, DATE_CN)
    widths(ws, {'A': 12, 'B': 34, 'C': 14, 'D': 15, 'E': 15, 'F': 15, 'G': 16})
    p = 'wc' if kh else 'ws'
    sel = 'dz_kc' if kh else 'dz_ks'
    s0, s1 = ('dz_k0', 'dz_k1') if kh else ('dz_s0', 'dz_s1')
    opening = 'dz_kopen' if kh else 'dz_sopen'
    cur_txt = f'IF(INDEX(wc_cur,{sel})=2,"美元","人民币")' if kh else '"人民币"'
    c_ = ws.cell(4, 1, f'=IF({sel}=0,"（没有这个{who}）",INDEX({p}_name,{sel})&"　"&TEXT({s0},"yyyy年m月d日")&" 至 "&TEXT({s1},"yyyy年m月d日")&"　币种："&{cur_txt})')
    c_.font = F_SECTION
    ws.merge_cells('A4:F4')
    heads(ws, 5, 'A', ['日期', '摘要', '订单号', '出货（应收增加）' if kh else '采购、费用（应付增加）', '收款' if kh else '付款',
                       '余额' if kh else '余额（欠他的）', '单据号／凭证'], height=32)
    plain(ws, 6, 'A', f'=IF({sel}=0,"",{s0})', DATE)
    plain(ws, 6, 'B', '上期结转（起始日以前）')
    plain(ws, 6, 'F', f'=IF({sel}=0,"",{opening})', MONEY)
    keyname = 'dz_kkey' if kh else 'dz_skey'
    last = 6 + L.N_ST + 4
    who_sign = '客户确认（签章）：' if kh else '供应商确认（签章）：'
    for n in range(1, L.N_ST + 5):
        row = 6 + n
        helper(ws, row, 'J', f'=IFERROR(SMALL({keyname},{n}),"")' if n <= L.N_ST else '=""', '0')
        k = f'$J{row}'
        helper(ws, row, 'K', f'=IF({k}="","",MOD({k},100000))', INT)
        prev = '1' if n == 1 else f'$L{row - 1}'
        helper(ws, row, 'L', f'=IF({k}<>"",1,IF({prev}=1,2,IF({prev}=2,3,IF({prev}=3,4,IF({prev}=4,5,0)))))', INT)
        src = f'$K{row}'
        st = f'$L{row}'
        if kh:
            isord = f'{src}<2000'
            i_o, i_z = src, f'({src}-2000)'
            inc = f'IF({isord},INDEX({dd("base_o")},{i_o}),0)'
            dec = f'IF({isord},0,-INDEX({zj("aro")},{i_z}))'
            fields = {
                'A': (f'IF({st}=1,INT({k}/100000),"")', DATE),
                'B': (f'IF({st}=1,IF({isord},"出货 "&INDEX({dd("goods")},{i_o}),INDEX({zj("memo")},{i_z})&""),{{foot}})', None),
                'C': (f'IF({st}=1,IF({isord},INDEX({dd("no")},{i_o}),INDEX({zj("ord")},{i_z}))&"","")', None),
                'G': (f'IF({st}=1,IF({isord},INDEX({dd("vno")},{i_o}),INDEX({zj("vno")},{i_z}))&"","")', None),
            }
            show_inc, show_dec = f'IF({isord},{inc},"")', f'IF({isord},"",{dec})'
        else:
            iscg, isfy = f'{src}<4000', f'AND({src}>4000,{src}<6000)'
            i_c, i_f, i_z = src, f'({src}-4000)', f'({src}-6000)'
            inc = f'IF({iscg},-INDEX({cg("v7")},{i_c}),IF({isfy},-INDEX({fy("v2")},{i_f}),0))'
            dec = f'IF(OR({iscg},{isfy}),0,INDEX({zj("v2")},{i_z}))'
            fields = {
                'A': (f'IF({st}=1,INT({k}/100000),"")', DATE),
                'B': (f'IF({st}=1,IF({iscg},"采购 "&INDEX({cg("goods")},{i_c}),IF({isfy},INDEX({fy("subj")},{i_f})&" "&'
                      f'INDEX({fy("memo")},{i_f}),INDEX({zj("memo")},{i_z})&"")),{{foot}})', None),
                'C': (f'IF({st}=1,IF({iscg},INDEX({cg("ord")},{i_c}),IF({isfy},INDEX({fy("ord")},{i_f}),INDEX({zj("ord")},{i_z})))&"","")', None),
                'G': (f'IF({st}=1,IF({iscg},INDEX({cg("doc")},{i_c})&" "&INDEX({cg("vno")},{i_c}),IF({isfy},INDEX({fy("doc")},{i_f})&" "&'
                      f'INDEX({fy("vno")},{i_f}),INDEX({zj("vno")},{i_z})))&"","")', None),
            }
            show_inc, show_dec = f'IF(OR({iscg},{isfy}),{inc},"")', f'IF(OR({iscg},{isfy}),"",{dec})'
        helper(ws, row, 'M', f'=IF({st}=1,{inc},0)', MONEY)
        helper(ws, row, 'N', f'=IF({st}=1,{dec},0)', MONEY)
        foot = (f'IF({st}=2,"本期合计",IF({st}=3,"{who_sign}",IF({st}=4,"对账单位（签章）："&公司名,'
                f'IF({st}=5,"日期：",""))))')
        for c, (f, fm) in fields.items():
            plain(ws, row, c, '=' + f.replace('{foot}', foot), fm).border = Border()
        plain(ws, row, 'D', f'=IF({st}=1,{show_inc},IF({st}=2,ROUND(SUM($M$7:$M${last}),2),""))', MONEY).border = Border()
        plain(ws, row, 'E', f'=IF({st}=1,{show_dec},IF({st}=2,ROUND(SUM($N$7:$N${last}),2),""))', MONEY).border = Border()
        plain(ws, row, 'F', f'=IF({st}=1,ROUND(F{row - 1}+$M{row}-$N{row},2),IF({st}=2,F{row - 1},""))', MONEY).border = Border()
    lined(ws, f'A7:G{last}', 'OR($L7=1,$L7=2)')
    ws.conditional_formatting.add(f'A7:G{last}', FormulaRule(formula=['$L7=2'], font=Font(bold=True), fill=FILL_TOTAL))
    for c in 'JKLMN':
        ws.column_dimensions[c].hidden = True
    c_ = ws.cell(4, 7, f'=IF(COUNT({keyname})>{L.N_ST},"超过 {L.N_ST} 行，只列了前 {L.N_ST} 行","")')
    c_.font = F_WARN
    # the list of names for the B3 dropdown: a local copy (a validation list cannot point at the other book)
    helper(ws, 2, 'P', f'=COUNT({p}_rc)', INT)
    head(ws, 4, 'P', '下拉', helper=True)
    n_ = N_KH if kh else N_GY
    for x in range(1, n_ + 1):
        helper(ws, 4 + x, 'P', f'=IFERROR(INDEX({p}_name,MATCH({x},{p}_rc,0))&"","")', None)
    ws.column_dimensions['P'].hidden = True
    lst = f"OFFSET('{ws.title}'!$P$5,0,0,MAX(1,'{ws.title}'!$P$2),1)"
    name = 'L_对账客户' if kh else 'L_对账供应商'
    nm(name, lst)
    from openpyxl.worksheet.datavalidation import DataValidation
    dvv = DataValidation(type='list', formula1=name, allow_blank=True)
    dvv.showErrorMessage = False
    ws.add_data_validation(dvv)
    dvv.add('B3')
    ws.freeze_panes = 'A6'
    landscape(ws, portrait=True)
    helper(ws, 2, 'O', f'=6+IFERROR(MATCH(5,$L$7:$L${last},0),{L.N_ST + 4})', INT)
    ws.column_dimensions['O'].hidden = True
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!$G$1:$G${last},'{ws.title}'!$O$2)"
    ROWS['stmt_' + kind] = dict(first=7)


# ===================================================================================== 资金汇总
def build_zb(ws, r):
    zj = r.zj
    ws.sheet_view.showGridLines = False
    last_col = 'L'
    title(ws, '资金汇总（每个账户，原币和折人民币；年份、月份在【首页】改）', last_col)
    note(ws, '每个资金账户一行：年初余额、本年收入、本年支出（含账户之间转进转出）、本月收入、本月支出、月末余额（原币），美元账户的月末汇率和折人民币'
             '（月末调过汇的账面数，跟资产负债表一致）。最下面按币种加总。', last_col, height=36)
    period_line(ws, 3, last_col)
    heads(ws, 5, 'A', ['账户', '币种', '科目', '年初余额\n（原币）', '本年收入', '本年支出', '本月收入', '本月支出', '月末余额\n（原币）', '月末汇率',
                       '月末折人民币\n（账面）', '其中本年转进－转出'], height=40)
    widths(ws, {'A': 16, 'B': 7, 'C': 18, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14, 'J': 9, 'K': 15, 'L': 14})
    a0 = 6
    for j in range(1, N_ACC + 1):
        row = a0 + j - 1
        hx = lambda k: f"'{HX}'!{L.HXc[k]}{L.HX_A0 + j - 1}"
        n = f'$A{row}'
        flow = lambda sign, crit: (f'SUMIFS({zj("oa")},{zj("acct_i")},{j},{zj("oa")},"{sign}0"{crit})'
                                   f'+SUMIFS({zj("ob")},{zj("peer_i")},{j},{zj("ob")},"{sign}0"{crit})')
        ytd = f',{zj("ym")},">="&c_y0,{zj("ym")},"<="&c_ym'
        mon = f',{zj("ym")},c_ym'
        plain(ws, row, 'A', f'={hx("name")}')
        plain(ws, row, 'B', f'=IF({n}="","",IF({hx("cur")}=2,"美元","人民币"))')
        plain(ws, row, 'C', f'=IF({n}="","",INDEX({r.km("full")},{hx("s")})&"")')
        plain(ws, row, 'D', f'=IF({n}="","",{hx("b0")})', MONEY)
        plain(ws, row, 'E', f'=IF({n}="","",ROUND({flow(">", ytd)},2))', MONEY)
        plain(ws, row, 'F', f'=IF({n}="","",-ROUND({flow("<", ytd)},2))', MONEY)
        plain(ws, row, 'G', f'=IF({n}="","",ROUND({flow(">", mon)},2))', MONEY)
        plain(ws, row, 'H', f'=IF({n}="","",-ROUND({flow("<", mon)},2))', MONEY)
        plain(ws, row, 'I', f'=IF({n}="","",{hx("bM")})', MONEY)
        plain(ws, row, 'J', f'=IF({n}="","",IF({hx("cur")}=2,{hx("rM")},""))', FXF)
        plain(ws, row, 'K', f'=IF({n}="","",{hx("kM")})', MONEY)
        plain(ws, row, 'L', (f'=IF({n}="","",ROUND(SUMIFS({zj("ob")},{zj("peer_i")},{j}{ytd})+SUMIFS({zj("oa")},{zj("acct_i")},{j},'
                             f'{zj("kind")},1{ytd}),2))'), MONEY)
        for c in 'ABCDEFGHIJKL':
            ws[f'{c}{row}'].border = Border()
    last = a0 + N_ACC - 1
    lined(ws, f'A{a0}:L{last}', f'$A{a0}<>""')
    rows = {}
    for rr, (lab, cur) in enumerate((('人民币账户合计（元）', '人民币'), ('美元账户合计（美元）', '美元')), start=last + 1):
        total(ws, rr, 'A', lab)
        for c_ in 'BCJL':
            total(ws, rr, c_)
        for c_ in 'DEFGHIK':
            total(ws, rr, c_, f'=ROUND(SUMIFS({c_}{a0}:{c_}{last},$B${a0}:$B${last},"{cur}"),2)', MONEY)
        rows[cur] = rr
    rr = last + 3
    total(ws, rr, 'A', '全部账户折人民币（账面）')
    for c_ in 'BCDEFGHIJL':
        total(ws, rr, c_)
    total(ws, rr, 'K', f'=ROUND(SUM(K{a0}:K{last}),2)', MONEY)
    ROWS['zb'] = dict(a0=a0, last=last, cny=rows['人民币'], usd=rows['美元'], all=rr)
    landscape(ws)
    ws.print_area = f'A1:L{rr}'


# ===================================================================================== 汇兑损益
def build_hb(ws, r):
    zj = r.zj
    ws.sheet_view.showGridLines = False
    last_col = 'H'
    title(ws, '汇兑损益（月末调汇和结汇差额；年份、月份在【首页】改）', last_col)
    note(ws, '每个月末，美元账户、美元客户的余额按月末汇率（【月度汇率】）重新折人民币，跟账面的差额记财务费用—汇兑损益（月末调汇凭证，转字号最后一张）；'
             '结汇、购汇（资金台帐的内部转账）实际换到的跟账面的差额也记汇兑损益。下面上半部分是这一年每个月，下半部分是选的月份每一项的调汇。'
             '收益是正数（利润表的财务费用里是负数）。', last_col, height=48)
    period_line(ws, 3, last_col)
    heads(ws, 5, 'A', ['月份', '月末汇率', '月末调汇\n（收益＋）', '结汇购汇差额\n（收益＋）', '其他\n（手工凭证）', '合计收益\n（＋收益－损失）',
                       '利润表财务费用里的\n汇兑损益'], height=44)
    widths(ws, {'A': 14, 'B': 18, 'C': 15, 'D': 15, 'E': 14, 'F': 15, 'G': 18, 'H': 14})
    fxrow = L.yd_row('fx')
    for m in range(1, 13):
        row = 5 + m
        plain(ws, row, 'A', f'=选年&"年{m}月"')
        plain(ws, row, 'B', f'=IF(c_y0+{m - 1}>最后ym,"",INDEX(hx_rate_m,1,{m + 1}))', FXF)
        plain(ws, row, 'C', f"=-hxf_m{m}", MONEY)
        plain(ws, row, 'D', f'=-SUMIFS({zj("v3")},{zj("ym")},c_y0+{m - 1})', MONEY)
        plain(ws, row, 'G', f"='{YD}'!{L.YDc[f'm{m}']}{fxrow}", MONEY)
        plain(ws, row, 'F', f'=ROUND(-G{row},2)', MONEY)
        plain(ws, row, 'E', f'=ROUND(F{row}-C{row}-D{row},2)', MONEY)
    total(ws, 18, 'A', '全年合计')
    total(ws, 18, 'B')
    for c_ in 'CDEFG':
        total(ws, 18, c_, f'=ROUND(SUM({c_}6:{c_}17),2)', MONEY)
    cf_good(ws, 'A6:G17', '$A6=选年&"年"&选月&"月"')
    # ---- the month's items
    top = 21
    section(ws, top - 1, '="选的月份："&期间&"　月末汇率 "&TEXT(INDEX(hx_rate_m,1,选月+1),"0.0000")')
    cols = [('A', '序号', 6, INT, lambda i, x: str(x)), ('B', '项目', 18, None, lambda i, x: f'INDEX(hx_name,{i})'),
            ('C', '类型', 10, None, lambda i, x: f'IF(INDEX(hx_typ,{i})=1,"资金账户","客户（应收）")'),
            ('D', '月末余额（美元）', 15, MONEY, lambda i, x: f'INDEX(hx_bM,{i})'),
            ('E', '调汇前账面\n（人民币）', 15, MONEY, lambda i, x: f'INDEX(hx_kpre,{i})'),
            ('F', '调汇后账面\n（美元×月末汇率）', 15, MONEY, lambda i, x: f'INDEX(hx_kM,{i})'),
            ('G', '本月汇兑损益\n（收益＋）', 15, MONEY, lambda i, x: f'INDEX(hx_adjM,{i})')]
    last = listing(ws, top, N_ACC + N_KH, 'hx_hbrc', cols, 'J', height=40, skip=1)
    widths(ws, {'A': 14, 'B': 18, 'C': 15, 'D': 16, 'E': 16, 'F': 19, 'G': 19})
    total(ws, top + 1, 'A')
    total(ws, top + 1, 'B', '合计')
    total(ws, top + 1, 'C')
    for c_, k in (('D', 'bM'), ('E', 'kpre'), ('F', 'kM'), ('G', 'adjM')):
        total(ws, top + 1, c_, f'=ROUND(SUMIFS(hx_{k},hx_hbrc,">0"),2)', MONEY)
    ROWS['hb'] = dict(m0=6, top=top)
    landscape(ws)
    print_rows(ws, 'K', top + 1, 'hx_hbrc', 'G', last)


# ===================================================================================== 使用说明
def build_sm(ws):
    ws.sheet_view.showGridLines = False
    title(ws, f'{CO} 使用说明', 'A')
    ws.column_dimensions['A'].width = 130
    row = 3
    for sec, lines in guide104.GUIDE:
        section(ws, row, sec)
        row += 1
        for t in lines:
            c = ws.cell(row, 1, t)
            c.font = F_PLAIN
            c.alignment = A_WRAP
            ws.row_dimensions[row].height = max(18, 16 * (len(t) // 62 + 1))
            row += 1
        row += 1
    ws.print_area = f'A1:A{row}'
    landscape(ws, portrait=True)


# ===================================================================================== 首页
ENTRY_TIPS = [('基础资料（资金账户）', JC, ACCc['tip'], ACC0, ACC1), ('科目表', KM, KMc['tip'], KM0, KM1), ('月度汇率', HL, HLc['tip'], HL0, HL1),
              ('客户', KH, KHc['tip'], R0, KH1), ('供应商', GY, GYc['tip'], R0, GY1), ('订单', DD, DDc['tip'], R0, DD1),
              ('采购明细', CG, CGc['tip'], R0, CG1), ('费用登记', FY, FYc['tip'], R0, FY1), ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1),
              ('手工凭证', SG, SGc['tip'], R0, SG1), ('期初余额', QC, QCc['tip'], R0, QC1)]


def build_home(ws, r):
    title(ws, '=公司名&" · 账务首页"', 'H', height=30)
    note(ws, '黄格选年份、月份（空着＝录入本最后一笔记录的那个月），所有报表都跟着变：资产负债表是那个月月末的，利润表是那个月和那一年到那个月的。'
             '天天记的都在录入本：订单、采购明细、费用登记、资金台帐（每一笔钱）、手工凭证。两本放同一个文件夹，先打开录入本，再打开这本、'
             '点「更新链接」（「启用内容」）。点名字可以跳过去。', 'H', height=48)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(开账日期>0,"✔ 录入本已连上（开账日期："&TEXT(开账日期,"yyyy年m月d日")&"）",{no_link}),{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:H3')
    cf_bad(ws, 'A3', 'LEFT($A$3,1)="✘"')
    plain(ws, 4, 'A', '年份（空＝最后一笔记录的年）').font = F_TOTAL
    plain(ws, 4, 'C', '月份（空＝最后一笔的月）').font = F_TOTAL
    ws.merge_cells('E4:H4')
    plain(ws, 4, 'E', '="现在看的是："&期间').font = F_SECTION
    widths(ws, {'A': 30, 'B': 16, 'C': 22, 'D': 14, 'E': 3, 'F': 32, 'G': 16, 'H': 10})
    ws.freeze_panes = 'A5'
    rr = 6
    section(ws, rr, '① 利润（本月、本年累计）')
    heads(ws, rr + 1, 'A', ['项目', '本月', '本年累计'])
    pl = ROWS['pl']
    left = [('营业收入', 1), ('营业成本', 2), ('毛利（收入－成本）', None), ('销售费用', 4), ('管理费用', 5), ('财务费用', 6),
            ('其中：汇兑损益（收益为负）', 7), ('净利润', 13)]
    for i, (label, no) in enumerate(left):
        x = rr + 2 + i
        c_ = plain(ws, x, 'A', f'=HYPERLINK("#\'{PL}\'!A1","{label}")')
        c_.font = F_LINK
        if no is None:
            fb, fd = f"='{PL}'!C{pl[1]}-'{PL}'!C{pl[2]}", f"='{PL}'!D{pl[1]}-'{PL}'!D{pl[2]}"
        else:
            fb, fd = f"='{PL}'!C{pl[no]}", f"='{PL}'!D{pl[no]}"
        plain(ws, x, 'B', fb, MONEY)
        plain(ws, x, 'C', fd, MONEY)
    ROWS['home_pl'] = rr + 2
    section(ws, rr, '② 月末', 'F')
    heads(ws, rr + 1, 'F', ['项目', '金额'])
    bs = ROWS['bs']
    zb = ROWS['zb']
    right = [('货币资金（资产负债表）', f"='{BS}'!C{bs[1]}", BS), ('人民币账户（元）', f"='{ZB}'!I{zb['cny']}", ZB),
             ('美元账户（美元）', f"='{ZB}'!I{zb['usd']}", ZB), ('应收账款（资产负债表）', f"='{BS}'!C{bs[2]}", YS),
             ('预收账款（客户先付的定金）', f"='{BS}'!G{bs[15]}", YS), ('应付账款', f"='{BS}'!G{bs[14]}", YF),
             ('预付账款', f"='{BS}'!C{bs[3]}", YF), ('存货（采购了还没出货的）', f"='{BS}'!C{bs[5]}", OP),
             ('资产负债表核对（应为 0）', f"='{BS}'!C{ROWS['bs_check']}", BS),
             ('科目余额表借贷核对（应为 0）', f"='{KB}'!J{ROWS['kb']['tot'] + 1}", KB),
             ('待查（科目没选对的钱）', f"='{BS}'!C{ROWS['bs_pending']}", BS)]
    for i, (label, f, sh) in enumerate(right):
        x = rr + 2 + i
        c_ = plain(ws, x, 'F', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, x, 'G', f, MONEY)
    for x in (rr + 2 + 8, rr + 2 + 9, rr + 2 + 10):
        cf_bad(ws, f'G{x}', f'ABS(N(G{x}))>=0.01')
    ROWS['home_right'] = rr + 2
    rr = rr + 2 + max(len(left), len(right)) + 1
    section(ws, rr, '③ 订单（到月末）')
    heads(ws, rr + 1, 'A', ['项目', '数'])
    orders = [('今年已出货的订单（个）', '=COUNTIFS(dg_list,1,dg_shipped,1)', INT),
              ('今年出货订单的毛利', '=SUMIFS(dg_gp,dg_list,1,dg_shipped,1)', MONEY),
              ('还没出货的订单（个）', '=COUNTIFS(dg_list,1,dg_shipped,0)', INT),
              ('其中定金还没到的（个）', '=COUNTIFS(dg_list,1,dg_shipped,0,dg_depleft,">0.005")', INT),
              ('已出货、逾期没收清的（个）', '=COUNTIFS(dg_state,"逾期*")', INT),
              ('美元客户逾期没收（美元）', '=SUMIFS(wc_od0,wc_list,1,wc_cur,2)', MONEY),
              ('人民币客户逾期没收（元）', '=SUMIFS(wc_od0,wc_list,1,wc_cur,1)', MONEY),
              ('供应商到期没付（元）', '=SUMIFS(ws_od0,ws_list,1)', MONEY)]
    for k, (lab, f, fm) in enumerate(orders):
        x = rr + 2 + k
        c_ = plain(ws, x, 'A', f'=HYPERLINK("#\'{OP if k < 5 else (YS if k < 7 else YF)}\'!A1","{lab}")')
        c_.font = F_LINK
        plain(ws, x, 'B', f, fm)
    ROWS['home_ord'] = rr + 2
    section(ws, rr, '④ 要处理的问题（红字＝要改，注意＝看一下）', 'F')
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
    rr = max(rr + 2 + len(orders), rr + 2 + len(ENTRY_TIPS)) + 1
    section(ws, rr, '⑤ 资金账户（月末余额）')
    heads(ws, rr + 1, 'A', ['账户', '余额（原币）', '币种', '折人民币'])
    a0 = zb['a0']
    ROWS['home_acc'] = rr + 2
    for j in range(N_ACC):
        x = rr + 2 + j
        plain(ws, x, 'A', f"='{ZB}'!A{a0 + j}&\"\"").border = Border()
        plain(ws, x, 'B', f"=IF(A{x}=\"\",\"\",'{ZB}'!I{a0 + j})", MONEY).border = Border()
        plain(ws, x, 'C', f"=IF(A{x}=\"\",\"\",'{ZB}'!B{a0 + j})").border = Border()
        plain(ws, x, 'D', f"=IF(A{x}=\"\",\"\",'{ZB}'!K{a0 + j})", MONEY).border = Border()
    lined(ws, f'A{rr + 2}:D{rr + 1 + N_ACC}', f'$A{rr + 2}<>""')
    section(ws, rr, '⑥ 报表目录（点名字跳过去）', 'F')
    for i, n in enumerate(VISIBLE[1:]):
        c_ = plain(ws, rr + 1 + i, 'F', f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        c_.font = F_LINK
    end = max(rr + 1 + N_ACC, rr + len(VISIBLE))
    ws.print_area = f'A1:H{end}'
    landscape(ws)
