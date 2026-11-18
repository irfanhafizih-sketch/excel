"""Build 泓溢鞋业-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests). Everything follows the 首页 年份 (B4) and 月份 (D4).
This file: the assembly, 首页, 利润表, 资产负债表, 费用明细, 科目余额表, 资金报表, 报表说明; reporthy2 (报关单利润、单张报关单、应收账款、
报关差异、运杂费分摊、合同清单), stmthy (应付汇总、供应商明细、应付跟踪、发票跟踪、付款计划、供应商对账单、代垫运费汇总、工资汇总、
费用付款明细), vouchhy (记账凭证、明细账)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, Alignment
from openpyxl.workbook.defined_name import DefinedName
from rbasehy import *
from calchy import esc
import ledgerhy as L
import ledgerhy2 as L2
import vouchhy as V
import guidehy

TABS = {HOME: TAB_NAVY, PL: TAB_GREEN, BS: TAB_GREEN, FYM: TAB_GREEN, BGL: TAB_ORANGE, DZB: TAB_ORANGE, YS: TAB_PURPLE, BGC: TAB_ORANGE,
        YSM: TAB_PURPLE, YYM: TAB_PURPLE, YFH: TAB_PURPLE, GYM: TAB_PURPLE, YFG: TAB_PURPLE, FPG: TAB_PURPLE, FKJ: TAB_PURPLE, GDZ: TAB_PURPLE, YZF: TAB_ORANGE,
        DDH: TAB_PURPLE, GZH: TAB_BLUE, ZB: TAB_BLUE, FKM: TAB_BLUE, HTQ: TAB_ORANGE, KB: TAB_GREEN, MXZ: TAB_GREEN, PZ: TAB_GREEN,
        SM: TAB_GRAY}
ITEM = ITEM_I
MONTHS = list(range(1, 13))


def build_report(wb, ext=True):
    import reporthy2 as R2
    import stmthy as ST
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
    L2.build_wd(s[WD], r)
    L2.build_bg(s[BG], r)
    L2.build_pc(s[PC], r)
    L2.build_nx(s[NX], r)
    V.build_pzd(s[PZD], r)
    build_pl(s[PL], r)
    build_bs(s[BS], r)
    build_fy(s[FYM], r)
    build_kb(s[KB], r)
    build_zb(s[ZB], r)
    R2.build_bgl(s[BGL], r)
    R2.build_dzb(s[DZB], r)
    R2.build_ys(s[YS], r)
    R2.build_ysm(s[YSM], r)
    R2.build_bgc(s[BGC], r)
    R2.build_yzf(s[YZF], r)
    R2.build_htq(s[HTQ], r)
    ST.build_dzd(s[DZD], r)
    ST.build_yfh(s[YFH], r)
    ST.build_yym(s[YYM], r)
    ST.build_gym(s[GYM], r)
    ST.build_yfg(s[YFG], r)
    ST.build_fpg(s[FPG], r)
    ST.build_fkj(s[FKJ], r)
    ST.build_gdz(s[GDZ], r)
    ST.build_ddh(s[DDH], r)
    ST.build_gzh(s[GZH], r)
    ST.build_fkm(s[FKM], r)
    V.build_pz(s[PZ], r)
    V.build_mx(s[MXZ], r)
    V.build_mxd(s[MXD], r)
    build_sm(s[SM])
    build_home(s[HOME], r)
    for n in VISIBLE:
        fit_widths(s[n], money=15)      # a bold eight-digit total (35,881,559.55) shows ### in LibreOffice at 14
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    wb.move_sheet(s[HOME], offset=-wb.index(s[HOME]))
    clash = {k.lower() for k in NAMES} & {k.lower() for k in wb.defined_names.keys()}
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
            ('销售费用', 4, ('exp', ['销售费用'])), ('　　出口运杂费小计（运杂费＝是的科目）', 5, ('frt', None)),
            ('管理费用', 6, ('exp', ['管理费用'])), ('财务费用', 7, ('exp', ['财务费用'])),
            ('　其中：汇兑损益（收益以“－”号填列）', 8, ('fx', None)), ('加：其他收益（出口退税）', 9, ('rev', ['其他收益'])),
            ('二、营业利润（亏损以“－”号填列）', 10, '1-2-3-4-6-7+9'),
            ('加：营业外收入', 11, ('rev', ['营业外收入'])), ('减：营业外支出', 12, ('exp', ['营业外支出'])),
            ('三、利润总额（亏损总额以“－”号填列）', 13, '10+11-12'), ('减：所得税费用', 14, ('exp', ['所得税费用'])),
            ('四、净利润（净亏损以“－”号填列）', 15, '13-14')]


# detail rows (one per subject of the 报表项目, in 科目表 order) after these lines; the number of rows = the preset subjects
PL_DET_AFTER = {3: '税金及附加', 4: '销售费用', 6: '管理费用', 8: '财务费用'}


def _n_det(item):
    from presetshy import SUBJECTS
    return sum(1 for t in SUBJECTS if t[3] == item and not (item == '财务费用' and t[6] == 'fx'))


def _expr(spec, c_, rows):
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
    return '=ROUND(' + ''.join(toks) + ',2)'


def build_pl(ws, r):
    ws.sheet_view.showGridLines = False
    title(ws, '利润表（内账；年份、月份在【首页】改）', 'P')
    note(ws, '本月＝首页选的月份，本年累计＝那一年 1 月到选的月份；右边是这一年 1～12 月。数来自记账凭证：报关入账（收入、成本、估算的出口退税）、扣款、'
             '代垫运费、资金台帐（运杂费、费用、税费按归属月份）、工资计提、手工凭证和月末调汇。税金及附加、销售费用、管理费用、财务费用下面按【科目表】的'
             '明细科目一行一行列（跟【费用明细】一样；科目表后来加的科目超过这里的行数，最后一行合成「其他」）。出口运杂费小计＝【科目表】「运杂费」＝是的科目'
             '（海运费、国内运费、订舱费、报关费、港杂费、其他运杂费，减代垫运费收回）。汇兑损益：美元账户、美元应收月末按月末汇率调整的差额和结汇的差额'
             '（收益是负数）。', 'P', height=62)
    c = ws.cell(3, 1, '="编制单位："&公司名&"　　"&期间&"　　单位：元"')
    c.font = F_PLAIN
    heads(ws, 4, 'A', ['项目', '行次', '本月金额', '本年累计金额'])
    for m in MONTHS:
        h = head(ws, 4, 3 + m + 1, m)
        h.number_format = MONTH_HDR
    widths(ws, {'A': 44, 'B': 5, 'C': 15, 'D': 15})
    for m in MONTHS:
        ws.column_dimensions[CL(4 + m)].width = 12
    ws.freeze_panes = 'C5'
    cols = [('C', 'mnet'), ('D', 'ynet')] + [(CL(4 + m), f'm{m}') for m in MONTHS]
    rows = {}
    det = []
    row = 5
    fx_row = L.yd_row('fx')

    def details(row, item, grp_row, l8_row):
        n = _n_det(item)
        g = ITEM[item] * 1000
        first = row
        for k in range(1, n + 1):
            last_ = k == n
            helper(ws, row, 'R', f'=IFERROR(MATCH({g + k},yd_plk,0),0)', INT)
            i = f'$R{row}'
            nm_ = f'IF(INDEX(yd_dname,{i})<>"",INDEX(yd_dname,{i}),INDEX(yd_name,{i}))'
            pre = '　其中：' if k == 1 and l8_row is None else '　　　　'
            lab = f'IF({i}=0,"","{pre}"&{nm_})'
            if last_:
                helper(ws, row, 'S', f'=COUNTIFS(yd_plk,">"&{g},yd_plk,"<"&{g + 1000})', INT)
                lab = f'IF($S{row}>{n},"{pre}其他（"&($S{row}-{n - 1})&"个科目）",{lab})'
            plain(ws, row, 'A', f'={lab}').alignment = Alignment(vertical='center')
            for c_, k_ in cols:
                v = f'ROUND(INDEX(yd_{k_},{i}),2)'
                if c_ not in ('C', 'D'):
                    v = f'IF(c_y0+{int(k_[1:]) - 1}>最后ym,0,{v})'
                f = f'IF({i}=0,"",{v})'
                if last_:
                    rest = f'{c_}{grp_row}' + (f'-SUM({c_}{first}:{c_}{row - 1})' if k > 1 else '') + (f'-{c_}{l8_row}' if l8_row else '')
                    f = f'IF($S{row}>{n},ROUND({rest},2),{f})'
                plain(ws, row, c_, f'={f}', MONEY)
            det.append(dict(item=item, k=k, row=row, n=n, last=last_))
            row += 1
        return row
    for lab, no, spec in PL_LINES:
        is_total = isinstance(spec, str)
        (total if is_total else plain)(ws, row, 'A', lab)
        (total if is_total else auto)(ws, row, 'B', no, INT)
        rows[no] = row
        for c_, k in cols:
            put = total if is_total else auto
            if is_total:
                put(ws, row, c_, _expr(spec, c_, rows), MONEY)
                continue
            kind, items = spec
            if kind == 'fx':
                f = f"'{YD}'!{L.YDc[k]}{fx_row}"
            elif kind == 'frt':
                f = f'SUMIFS(yd_{k},yd_typ,1,yd_frt,1)'
            else:
                f = '+'.join(ydsum(k, it) for it in items)
                if kind == 'rev':
                    f = f'-({f})'
            if c_ not in ('C', 'D'):
                m = int(k[1:])
                f = f'IF(c_y0+{m - 1}>最后ym,0,{f})'
            put(ws, row, c_, f'=ROUND({f},2)', MONEY)
        row += 1
        if no in PL_DET_AFTER:
            item = PL_DET_AFTER[no]
            grp = {3: 3, 4: 4, 6: 6, 8: 7}[no]
            row = details(row, item, rows[grp], rows[8] if no == 8 else None)
    ROWS['pl'] = rows
    ROWS['pl_det'] = det
    for c_ in ('R', 'S'):
        ws.column_dimensions[c_].hidden = True
    landscape(ws)
    ws.print_area = f'A1:P{row - 1}'


# ===================================================================================== 资产负债表
BS_LINES = [('资产', None, None), ('货币资金', 1, 'cash'), ('应收账款', 2, 'ar'), ('预付账款', 3, 'pre'), ('其他应收款', 4, 'oth+'),
            ('存货', 5, ('item', '存货')), ('流动资产合计', 6, 'sum:1-5'), ('固定资产原价', 7, ('item', '固定资产原价')),
            ('减：累计折旧', 8, ('neg', '累计折旧')), ('固定资产账面价值', 9, 'diff:7-8'), ('其他非流动资产', 10, ('item', '其他非流动资产')),
            ('非流动资产合计', 11, 'sum:9,10'), ('资产总计', 12, 'sum:6,11'),
            ('负债和所有者权益', None, None), ('短期借款', 13, ('neg', '短期借款')), ('应付账款', 14, 'ap'), ('预收账款', 15, 'rec'),
            ('应付职工薪酬', 16, ('neg', '应付职工薪酬')), ('应交税费', 17, ('neg', '应交税费')), ('其他应付款', 18, 'oth-'),
            ('流动负债合计', 19, 'sum:13-18'), ('长期借款', 20, ('neg', '长期借款')), ('负债合计', 22, 'sum:19,20'),
            ('实收资本', 23, ('neg', '实收资本')), ('资本公积', 24, ('neg', '资本公积')), ('盈余公积', 25, ('neg', '盈余公积')),
            ('未分配利润', 26, 're'), ('所有者权益合计', 27, 'sum:23-26'), ('负债和所有者权益总计', 28, 'sum:22,27')]


def build_bs(ws, r):
    ws.sheet_view.showGridLines = False
    title(ws, '资产负债表（内账；期末＝首页选的月份的月末，右边是这一年每个月末）', 'P')
    note(ws, '期末余额＝首页选的月份的月末，年初余额＝那一年 1 月 1 日（开账晚于年初的，是开账那天）；右边 1～12 月末（还没记到的月份空着）。'
             '美元账户、美元应收按月末汇率折人民币（月末调汇）。应收账款按每个客户分正负：欠我们的放应收账款、先收的放预收账款；应付账款按每个供应商（多付的放预付账款）；'
             '其他应收、其他应付按每个明细科目分正负（私户按每个账户：正数其他应收、负数其他应付）；未分配利润含本年利润。最下面核对应为 0。', 'P', height=52)
    widths(ws, {'A': 30, 'B': 5, 'C': 15, 'D': 15})
    for m in MONTHS:
        ws.column_dimensions[CL(4 + m)].width = 13
    ws.cell(3, 1, '="编制单位："&公司名&"　　"&TEXT(月末日,"yyyy年m月d日")&"　　单位：元"').font = F_PLAIN
    heads(ws, 4, 'A', ['项目', '行次', '期末余额', '年初余额'] + [f'{m}月末' for m in MONTHS])
    ws.freeze_panes = 'C5'
    pc_r = L.yd_row('private')
    cols = [('C', 'be'), ('D', 'y0')] + [(CL(4 + m), f'e{m}') for m in MONTHS]

    def item(name, b):
        return ydsum(b, name)

    def party(b, typ, op):
        return f'SUMIFS(yd_{b},yd_typ,{typ}' + (f',yd_{b},"{op}0")' if op else ')')

    def pool(b, sign):
        op = '>' if sign > 0 else '<'
        pc = f"'{YD}'!${L.YDc[b]}${pc_r}"
        parts = [ydsum(b, '其他应收款', f',yd_{b},"{op}0"'), ydsum(b, '其他应付款', f',yd_{b},"{op}0"'),
                 f'-{"MAX" if sign > 0 else "MIN"}({pc},0)',
                 f'SUMIFS(yd_{b},yd_typ,2,yd_s,{SYS["private"]},yd_{b},"{op}0")',
                 f'{"MAX" if sign > 0 else "MIN"}({pc}-SUMIFS(yd_{b},yd_typ,2,yd_s,{SYS["private"]}),0)']
        s_ = '+'.join(parts).replace('+-', '-')
        return s_ if sign > 0 else f'-({s_})'

    def body(spec, b):
        if spec == 'cash':
            return item('货币资金', b)
        if spec == 'ar':
            return f'{item("应收账款", b)}-{party(b, 3, None)}+{party(b, 3, ">")}'
        if spec == 'pre':
            return f'{item("预付账款", b)}+{party(b, 4, ">")}'
        if spec == 'oth+':
            return pool(b, 1)
        if spec == 'oth-':
            return pool(b, -1)
        if spec == 'ap':
            return f'-({item("应付账款", b)}-{party(b, 4, None)}+{party(b, 4, "<")})'
        if spec == 'rec':
            return f'-({item("预收账款", b)}+{party(b, 3, "<")})'
        if spec == 're':
            extra = f'+SUMIFS(yd_{b},yd_cls,">=4",yd_typ,1)' if b != 'y0' else ''
            return f'-({item("未分配利润", b)}{extra})'
        kind, name = spec
        return item(name, b) if kind == 'item' else f'-{item(name, b)}'

    Lr = {}
    row = 5
    for lab, no, spec in BS_LINES:
        if no is None:
            plain(ws, row, 'A', lab).font = F_SECTION
            row += 1
            continue
        is_total = isinstance(spec, str) and ':' in spec
        (total if is_total else plain)(ws, row, 'A', ('' if is_total else '　') + lab)
        (total if is_total else auto)(ws, row, 'B', no, INT)
        Lr[no] = row
        for c_, b in cols:
            put = total if is_total else auto
            if is_total:
                kind, sp = spec.split(':')
                if kind == 'sum':
                    refs = []
                    for part in sp.split(','):
                        if '-' in part:
                            a_, b_ = map(int, part.split('-'))
                            refs += [f'{c_}{Lr[x]}' for x in range(a_, b_ + 1) if x in Lr]
                        else:
                            refs.append(f'{c_}{Lr[int(part)]}')
                    f = '=ROUND(' + '+'.join(refs) + ',2)'
                else:
                    a_, b_ = map(int, sp.split('-'))
                    f = f'=ROUND({c_}{Lr[a_]}-{c_}{Lr[b_]},2)'
            else:
                f = f'=ROUND({body(spec, b)},2)'
            if c_ not in ('C', 'D'):
                m = int(b[1:])
                f = f'=IF(c_y0+{m - 1}>最后ym,"",' + f[1:] + ')'
            put(ws, row, c_, f, MONEY)
        row += 1
    last = row + 1
    plain(ws, last, 'A', '核对：资产－负债和权益（应为 0）')
    for c_, b in cols:
        f = f'=ROUND({c_}{Lr[12]}-{c_}{Lr[28]},2)'
        if c_ not in ('C', 'D'):
            f = f'=IF({c_}{Lr[12]}="","",ROUND({c_}{Lr[12]}-{c_}{Lr[28]},2))'
        auto(ws, last, c_, f, MONEY)
    cf_bad(ws, f'C{last}:P{last}', f'AND(ISNUMBER(C{last}),ABS(C{last})>=0.01)')
    plain(ws, last + 1, 'A', '其中：待查（类别、往来单位没选对的钱）')
    pend = L.yd_row('pending')
    for c_, b in cols:
        f = f"='{YD}'!{L.YDc[b]}{pend}"
        if c_ not in ('C', 'D'):
            m = int(b[1:])
            f = f"=IF(c_y0+{m - 1}>最后ym,\"\",'{YD}'!{L.YDc[b]}{pend})"
        auto(ws, last + 1, c_, f, MONEY)
    cf_bad(ws, f'C{last + 1}:P{last + 1}', f'AND(ISNUMBER(C{last + 1}),ABS(C{last + 1})>=0.01)')
    ROWS['bs'] = dict(Lr)
    ROWS['bs_check'] = last
    ROWS['bs_pending'] = last + 1
    landscape(ws)
    ws.print_area = f'A1:P{last + 1}'


# ===================================================================================== 费用明细
FY_ITEMS = ['税金及附加', '销售费用', '管理费用', '财务费用', '营业外支出', '所得税费用']
N_FYL = 80


def build_fy(ws, r):
    ws.sheet_view.showGridLines = False
    title(ws, '费用明细（每个费用科目：本月、本年、1～12 月；年份、月份在【首页】改）', 'Q')
    note(ws, '销售费用、管理费用、财务费用、税金及附加、营业外支出、所得税费用的每个明细科目一行（这一年有数的才列）：费用按归属月份算（月结的运费、'
             '先付后用的房租…），跟利润表一致；下面按大类加总。要看某个科目的每一笔，到【明细账】选那个科目；要看某个月付了哪些费用，看【费用付款明细】。',
         'Q', height=40)
    period_line(ws, 3, 'Q')
    heads(ws, 4, 'A', ['序号', '科目', '大类', '本月', '本年累计'] + [f'{m}月' for m in MONTHS], height=30)
    widths(ws, {'A': 5, 'B': 26, 'C': 10, 'D': 12, 'E': 13})
    for m in MONTHS:
        ws.column_dimensions[CL(5 + m)].width = 11
    ws.freeze_panes = 'C5'
    # flags on the 科目表 rows of the 余额底稿 (local helpers in S:T)
    items = ','.join(str(ITEM[n]) for n in FY_ITEMS)
    first = L.YD_A0
    for i in range(1, N_KMR + 1):
        yr_ = first + i - 1
        y = lambda k: f"'{YD}'!${L.YDc[k]}${yr_}"
        anyv = '+'.join(f'ABS({y(f"m{m}")})' for m in MONTHS)
        it_ = y('item')
        in_items = 'OR(' + ','.join(f'{it_}={x}' for x in items.split(',')) + ')'
        helper(ws, 4 + i, 'S', f'=IF(AND({y("ok")}=1,{in_items},{anyv}>=0.005),1,0)', INT)
        helper(ws, 4 + i, 'T', f'=IF(S{4 + i}=0,0,SUM($S$5:S{4 + i}))', INT)
    ws.column_dimensions['S'].hidden = True
    ws.column_dimensions['T'].hidden = True
    top = 5
    for x in range(1, N_FYL + 1):
        row = top + x - 1
        helper(ws, row, 'R', f'=IFERROR(MATCH({x},$T$5:$T${4 + N_KMR},0),0)', INT)
        i = f'$R{row}'
        y = lambda k: f'INDEX(yd_{k},{i})'
        plain(ws, row, 'A', f'=IF({i}=0,"",{x})', INT).border = Border()
        plain(ws, row, 'B', f'=IF({i}=0,"",{y("name")})').border = Border()
        plain(ws, row, 'C', f'=IF({i}=0,"",INDEX({r.km("item")},{i})&"")').border = Border()
        plain(ws, row, 'D', f'=IF({i}=0,"",{y("mnet")})', MONEY).border = Border()
        plain(ws, row, 'E', f'=IF({i}=0,"",{y("ynet")})', MONEY).border = Border()
        for m in MONTHS:
            plain(ws, row, CL(5 + m), f'=IF(OR({i}=0,c_y0+{m - 1}>最后ym),"",{y(f"m{m}")})', MONEY).border = Border()
    last = top + N_FYL - 1
    ws.column_dimensions['R'].hidden = True
    lined(ws, f'A{top}:Q{last}', f'$R{top}>0')
    t0 = last + 2
    section(ws, t0 - 1, '按大类加总')
    for k, name in enumerate(FY_ITEMS + ['合计']):
        row = t0 + k
        total(ws, row, 'A')
        total(ws, row, 'B', name)
        total(ws, row, 'C')
        cond = f'yd_item,{ITEM[name]},' if name != '合计' else ''
        if name == '合计':
            for col_ in ['D', 'E']:
                total(ws, row, col_, f'=ROUND(SUM({col_}{t0}:{col_}{t0 + len(FY_ITEMS) - 1}),2)', MONEY)
            for m in MONTHS:
                col_ = CL(5 + m)
                total(ws, row, col_, f'=IF(c_y0+{m - 1}>最后ym,"",ROUND(SUM({col_}{t0}:{col_}{t0 + len(FY_ITEMS) - 1}),2))', MONEY)
            continue
        total(ws, row, 'D', f'=ROUND(SUMIFS(yd_mnet,{cond}yd_typ,1),2)', MONEY)
        total(ws, row, 'E', f'=ROUND(SUMIFS(yd_ynet,{cond}yd_typ,1),2)', MONEY)
        for m in MONTHS:
            total(ws, row, CL(5 + m), f'=IF(c_y0+{m - 1}>最后ym,"",ROUND(SUMIFS(yd_m{m},{cond}yd_typ,1),2))', MONEY)
    ROWS['fy'] = dict(top=top, last=last, t0=t0)
    landscape(ws)
    print_rows(ws, 'U', top - 1, f"'{FYM}'!$T$5:$T${4 + N_KMR}", 'Q', last)
    ws.print_area = f'A1:Q{t0 + len(FY_ITEMS)}'


# ===================================================================================== 科目余额表
N_KB = 2 * N_KMR + N_ACCR + 2 * N_WL


def build_kb(ws, r):
    ws.sheet_view.showGridLines = False
    title(ws, '科目余额表（年份、月份在【首页】改）', 'K')
    note(ws, '按科目代码排：每个总账科目一行（粗体），下面缩进的是它的明细科目和辅助核算（每个资金账户、客户、供应商），没有数的不列。期初＝选的月份的月初，'
             '本期＝那个月，本年累计＝1 月到那个月；损益类科目的余额是本年累计。合计只加总账，借方＝贷方才对。要看一个科目的每一笔到【明细账】。', 'K', height=40)
    ws.freeze_panes = 'C8'
    widths(ws, {'A': 9, 'B': 30, 'C': 5, 'D': 16, 'E': 16, 'F': 16, 'G': 16, 'H': 16, 'I': 16, 'J': 16, 'K': 16})   # 本年累计 107,289,089.47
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


# ===================================================================================== 资金报表
def build_zb(ws, r):
    zj = r.zj
    ws.sheet_view.showGridLines = False
    last_col = 'L'
    title(ws, '资金报表（每个账户，原币和折人民币；年份、月份在【首页】改）', last_col)
    note(ws, '每个资金账户一行：年初余额、本年收入、本年支出（含账户之间转进转出）、本月收入、本月支出、月末余额（原币），美元账户的月末汇率和折人民币'
             '（月末调过汇的账面数，跟资产负债表一致）。下面按币种加总，再下面是每个账户每个月末的余额（原币）。私户的余额正数算其他应收、负数算其他应付，'
             '不在资产负债表的货币资金里。', last_col, height=48)
    period_line(ws, 3, last_col)
    heads(ws, 5, 'A', ['账户', '币种', '类型', '年初余额\n（原币）', '本年收入', '本年支出', '本月收入', '本月支出', '月末余额\n（原币）', '月末汇率',
                       '月末折人民币\n（账面）', '其中本年转进－转出'], height=40)
    widths(ws, {'A': 16, 'B': 7, 'C': 7, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14, 'J': 9, 'K': 15, 'L': 14})
    a0 = 6
    for j in range(1, N_ACCR + 1):
        row = a0 + j - 1
        hx = lambda k: f"'{HX}'!{L.HXc[k]}{L.HX_A0 + j - 1}"
        n = f'$A{row}'
        flow = lambda sign, crit: (f'SUMIFS({zj("oa")},{zj("acct_i")},{j},{zj("oa")},"{sign}0"{crit})'
                                   f'+SUMIFS({zj("ob")},{zj("peer_i")},{j},{zj("ob")},"{sign}0"{crit})')
        ytd = f',{zj("ym")},">="&c_y0,{zj("ym")},"<="&c_ym'
        mon = f',{zj("ym")},c_ym'
        plain(ws, row, 'A', f'={hx("name")}')
        plain(ws, row, 'B', f'=IF({n}="","",IF({hx("cur")}=2,"美元","人民币"))')
        plain(ws, row, 'C', f'=IF({n}="","",CHOOSE(MAX(1,N(INDEX({r.acc("type_i")},{j}))),"公户","私户","现金"))')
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
    last = a0 + N_ACCR - 1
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
    # ---- month-end balances of every account (原币)
    m0 = rr + 2
    section(ws, m0, '="每个月末的余额（原币）："&选年&"年"')
    heads(ws, m0 + 1, 'A', ['账户', '币种'] + [f'{m}月末' for m in MONTHS], height=24)
    for j in range(1, N_ACCR + 1):
        row = m0 + 1 + j
        hxr = L.HX_A0 + j - 1
        plain(ws, row, 'A', f'=A{a0 + j - 1}&""').border = Border()
        plain(ws, row, 'B', f'=B{a0 + j - 1}&""').border = Border()
        for m in MONTHS:
            plain(ws, row, CL(2 + m), f"=IF(OR($A{row}=\"\",c_y0+{m - 1}>最后ym),\"\",'{HX}'!{L.HXc[f'B{m}']}{hxr})", MONEY).border = Border()
    lined(ws, f'A{m0 + 2}:N{m0 + 1 + N_ACCR}', f'$A{m0 + 2}<>""')
    ROWS['zb'] = dict(a0=a0, last=last, cny=rows['人民币'], usd=rows['美元'], all=rr, m0=m0)
    landscape(ws)
    ws.print_area = f'A1:N{m0 + 1 + N_ACCR}'


# ===================================================================================== 报表说明
def build_sm(ws):
    ws.sheet_view.showGridLines = False
    title(ws, f'{CO} 报表说明', 'A')
    ws.column_dimensions['A'].width = 130
    row = 3
    for sec, lines in guidehy.REPORT_GUIDE:
        section(ws, row, sec)
        row += 1
        for t in lines:
            c = ws.cell(row, 1, t)
            c.font = F_PLAIN
            c.alignment = A_WRAP
            ws.row_dimensions[row].height = max(18, 16 * (len(t) // 64 + 1))
            row += 1
        row += 1
    ws.print_area = f'A1:A{row}'
    landscape(ws, portrait=True)


# ===================================================================================== 首页
ENTRY_TIPS = [('基础资料（资金账户）', JC, ACCc['tip'], ACC0, ACC1), ('基础资料（收支类别）', JC, CATc['tip'], CAT0, CAT1),
              ('往来单位', WL, WLc['tip'], R0, WL1), ('出口明细', CK, CKc['tip'], R0, CK1), ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1),
              ('按合同分配', FP, FPc['tip'], R0, FP1), ('扣款登记', KK, KKc['tip'], R0, KK1), ('发票登记', FPJ, FJc['tip'], R0, FJ1),
              ('代垫运费', DD, DDc['tip'], R0, DD1), ('员工', YG, YGc['tip'], R0, YG1), ('工资表', GZ, GZc['tip'], R0, GZ1),
              ('手工凭证', SG, SGc['tip'], R0, SG1), ('月度汇率', HL, HLc['tip'], HL0, HL1), ('科目表', KM, KMc['tip'], KM0, KM1),
              ('期初余额', QC, QCc['tip'], R0, QC1)]


def build_home(ws, r):
    title(ws, '=公司名&" · 账务首页"', 'H', height=30)
    note(ws, '黄格选年份、月份（空着＝录入本最后一笔记录的那个月），所有报表都跟着变：资产负债表是那个月月末的，利润表是那个月和那一年到那个月的。'
             '天天记的都在录入本：出口明细（收到报关单就登）、资金台帐（每一笔钱）、按合同分配、扣款、发票、代垫运费、工资表。两本放同一个文件夹，'
             '先打开录入本，再打开这本、点「更新链接」（「启用内容」）。点名字可以跳过去。', 'H', height=48)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(开账日期>0,"✔ 录入本已连上（开账日期："&TEXT(开账日期,"yyyy年m月d日")&"）",{no_link}),{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:H3')
    cf_bad(ws, 'A3', 'LEFT($A$3,1)="✘"')
    plain(ws, 4, 'A', '年份（空＝最后一笔记录的年）').font = F_TOTAL
    plain(ws, 4, 'C', '月份（空＝最后一笔的月）').font = F_TOTAL
    ws.merge_cells('E4:H4')
    plain(ws, 4, 'E', '="现在看的是："&期间').font = F_SECTION
    widths(ws, {'A': 32, 'B': 16, 'C': 22, 'D': 14, 'E': 3, 'F': 34, 'G': 16, 'H': 10})
    ws.freeze_panes = 'A5'
    rr = 6
    section(ws, rr, '① 利润（本月、本年累计）')
    heads(ws, rr + 1, 'A', ['项目', '本月', '本年累计'])
    pl = ROWS['pl']
    left = [('营业收入', 1), ('营业成本', 2), ('毛利（收入－成本）', None), ('其中：出口运杂费', 5), ('管理费用', 6), ('财务费用', 7),
            ('其中：汇兑损益（收益为负）', 8), ('其他收益（出口退税）', 9), ('净利润', 15)]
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
    right = [('货币资金（资产负债表）', f"='{BS}'!C{bs[1]}", BS), ('美元账户（美元）', f"='{ZB}'!I{zb['usd']}", ZB),
             ('应收账款（美元，没收汇的）', '=SUMIFS(wd_bM,wd_lc,1)', YS), ('应收账款（人民币，资产负债表）', f"='{BS}'!C{bs[2]}", YS),
             ('应付账款（人民币）', f"='{BS}'!C{bs[14]}", YFH), ('预付账款', f"='{BS}'!C{bs[3]}", YFH),
             ('应收出口退税（估算还没收到的）', f"='{YD}'!{L.YDc['be']}{L.yd_row('refund')}", BGL),
             ('代垫运费没收回', f"='{YD}'!{L.YDc['be']}{L.yd_row('adv')}", DDH),
             ('资产负债表核对（应为 0）', f"='{BS}'!C{ROWS['bs_check']}", BS),
             ('科目余额表借贷核对（应为 0）', f"='{KB}'!J{ROWS['kb']['tot'] + 1}", KB),
             ('待查（类别、往来单位没选对的钱）', f"='{BS}'!C{ROWS['bs_pending']}", BS)]
    for i, (label, f, sh) in enumerate(right):
        x = rr + 2 + i
        c_ = plain(ws, x, 'F', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, x, 'G', f, MONEY)
    for x in range(rr + 2 + 8, rr + 2 + 11):
        cf_bad(ws, f'G{x}', f'ABS(N(G{x}))>=0.01')
    ROWS['home_right'] = rr + 2
    rr = rr + 2 + max(len(left), len(right)) + 1
    section(ws, rr, '③ 报关单、收汇、付款（到月末）')
    heads(ws, rr + 1, 'A', ['项目', '数'])
    biz = [('今年报关入账的报关单（张）', '=COUNTIFS(bg_yl,1)', INT, BGL),
           ('今年报关单的合同利润（含预计退税）', '=SUMIFS(bg_cp,bg_yl,1)', MONEY, BGL),
           ('还没收清汇的报关单（张）', '=COUNTIFS(bg_al,1,bg_left,">0.005")', INT, YS),
           ('没收汇（美元）', '=SUMIFS(bg_left,bg_al,1)', MONEY, YS),
           ('其中入账超过 90 天的（美元）', '=SUMIFS(wd_a90p,wd_lc,1)', MONEY, YS),
           ('付款批次逾期没付（元）', '=SUMIFS(pc_left1,pc_l1,1,pc_st,"逾期")', MONEY, YFG),
           ('欠供应商发票（元）', '=SUMIFS(pc_owe1,pc_l1,1)', MONEY, FPG),
           ('报关和实际不一样的货（行）', f'=COUNTIFS({r.ck("diff")},1,{r.ck("pst")},1,{r.ck("post_u")},">="&年初日,{r.ck("post_u")},"<="&月末日)', INT, BGC)]
    for k, (lab, f, fm, sh) in enumerate(biz):
        x = rr + 2 + k
        c_ = plain(ws, x, 'A', f'=HYPERLINK("#\'{sh}\'!A1","{lab}")')
        c_.font = F_LINK
        plain(ws, x, 'B', f, fm)
    ROWS['home_biz'] = rr + 2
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
    rr = max(rr + 2 + len(biz), rr + 2 + len(ENTRY_TIPS)) + 1
    section(ws, rr, '⑤ 资金账户（月末余额）')
    heads(ws, rr + 1, 'A', ['账户', '余额（原币）', '币种', '折人民币'])
    a0 = zb['a0']
    ROWS['home_acc'] = rr + 2
    for j in range(N_ACCR):
        x = rr + 2 + j
        plain(ws, x, 'A', f"='{ZB}'!A{a0 + j}&\"\"").border = Border()
        plain(ws, x, 'B', f"=IF(A{x}=\"\",\"\",'{ZB}'!I{a0 + j})", MONEY).border = Border()
        plain(ws, x, 'C', f"=IF(A{x}=\"\",\"\",'{ZB}'!B{a0 + j})").border = Border()
        plain(ws, x, 'D', f"=IF(A{x}=\"\",\"\",'{ZB}'!K{a0 + j})", MONEY).border = Border()
    lined(ws, f'A{rr + 2}:D{rr + 1 + N_ACCR}', f'$A{rr + 2}<>""')
    section(ws, rr, '⑥ 报表目录（点名字跳过去）', 'F')
    for i, n in enumerate(VISIBLE[1:]):
        c_ = plain(ws, rr + 1 + i, 'F', f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        c_.font = F_LINK
    end = max(rr + 1 + N_ACCR, rr + len(VISIBLE))
    ws.print_area = f'A1:H{end}'
    landscape(ws)
