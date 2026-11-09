"""Build A103-2_报表本.xlsx (report book): reads the entry book through an external link ('[1]sheet'!) when ext=True, or local
references when ext=False (merged copy for the LibreOffice check and the tests). Everything follows the 首页 year (B4) and month
(D4): 本月 = that month, 本年 = January .. that month, balances at that month end and at the start of the year."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Alignment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from rbase103 import *
import ledger103
from ledger103 import md, md_m, MDR, md_col
from calc103 import esc
import guide103

TABS = {HOME: TAB_NAVY, SY: TAB_GREEN, ZC: TAB_GREEN, TJ: TAB_ORANGE, LY: TAB_ORANGE, BB: TAB_ORANGE, DB: TAB_ORANGE, CB: TAB_BLUE,
        YSK: TAB_PURPLE, DZD: TAB_PURPLE, YFK: TAB_PURPLE, ZB: TAB_BLUE, SM: TAB_GRAY}
PCTF = '0.0%;[Red]-0.0%;"-"'
NUM1 = '#,##0.0;[Red]-#,##0.0;"-"'
NUM2 = '#,##0.00;[Red]-#,##0.00;"-"'


def build_report(wb, ext=True):
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    MDR.clear()
    assert not set(REPORT_SHEETS) & set(ENTRY_SHEETS), set(REPORT_SHEETS) & set(ENTRY_SHEETS)
    r = R(ext)
    s = {}
    for n in REPORT_SHEETS:
        s[n] = wb.create_sheet(n)
        if n in TABS:
            s[n].sheet_properties.tabColor = TABS[n]
    home_names(s[HOME], r)
    ledger103.build_vd(s[VD], r)
    ledger103.build_md(s[MD], r)
    ledger103.build_ld(s[LD], r)
    ledger103.build_wd(s[WD], r)
    build_dzd(s[DZD], r)
    ledger103.build_dz(s[DZ], r)
    build_sy(s[SY], r)
    build_zc(s[ZC], r)
    build_tj(s[TJ], r)
    build_ly(s[LY], r)
    build_bb(s[BB], r)
    build_db(s[DB], r)
    build_cb(s[CB], r)
    build_ysk(s[YSK], r)
    build_yfk(s[YFK], r)
    build_zb(s[ZB], r)
    guide103.report_guide(s[SM])
    build_home(s[HOME], r)
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    wb.move_sheet(s[HOME], offset=-wb.index(s[HOME]))
    clash = set(NAMES) & set(wb.defined_names.keys())
    assert not clash, clash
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


def nz(e, fmt_blank='""'):
    return f'IF(N({e})=0,{fmt_blank},{e})'


def div(a, b):
    return f'IF(N({b})=0,"",({a})/({b}))'


def period_line(ws, row, last, extra=''):
    ws.merge_cells(f'A{row}:{last}{row}')
    plain(ws, row, 'A', f'="看："&期间&"（在【首页】改年份、月份）{extra}"').font = F_SECTION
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


# ===================================================================================== 损益表
SY_LINES = [  # label, key (月度底稿 row) or ('ratio', a, b), bold
    ('一、营业收入', 'inc', True), ('    运费收入', 'rev', False), ('        其中：燃油车', 'rev1', False), ('                  电动车', 'rev2', False),
    ('                  外协车', 'rev3', False), ('    其他业务收入', 'oinc', False),
    ('二、变动成本', 'var', True), ('    燃油费', 'fuel', False), ('    电费', 'elec', False), ('    过路费', 'toll', False),
    ('    司机提成', 'pay', False), ('    装卸费', 'load', False), ('    信息费及其他', 'info', False), ('    外协运费', 'outs', False),
    ('三、边际贡献（一－二）', 'cm', True), ('    边际贡献率', ('ratio', 'cm', 'inc'), False),
    ('四、车辆固定成本', 'fix', True), ('    折旧', 'dep', False), ('    保险', 'ins', False), ('    融资利息', 'int', False),
    ('    GPS及管理费', 'gps', False), ('    司机底薪', 'base', False), ('    其他固定费用', 'oth', False), ('    维修保养', 'rep', False),
    ('    车辆其他费用', 'vo', False),
    ('五、车辆利润（三－四）', 'vp', True),
    ('六、期间费用', 'per', True), ('    管理费用', 'adm', False), ('    销售费用', 'sell', False), ('    财务费用', 'fin', False),
    ('    税金及附加', 'tax', False),
    ('七、营业利润（五－六）', 'op', True), ('    加：营业外收入', 'nin', False), ('    减：营业外支出', 'nout', False),
    ('    加：卖车损益', 'dg', False),
    ('八、利润总额', 'pbt', True), ('    减：所得税', 'itax', False), ('九、净利润', 'np', True),
    ('（参考）趟数', 'trips', False), ('（参考）吨数', 'tons', False), ('（参考）公里', 'km', False),
    ('（参考）每趟边际贡献', ('ratio', 'cm', 'trips'), False), ('（参考）每趟净利润', ('ratio', 'np', 'trips'), False),
]
MCOL = 'BCDEFGHIJKLM'          # months 1..12 on 损益表


def build_sy(ws, r):
    last_col = 'O'
    title(ws, '="损益表（"&选年&"年，按月）"', last_col)
    note(ws, '收入、变动成本按【运输统计】的日期算（运费收入＝吨数×运价，油费、电费、过路费、提成、装卸费…是那一行的数）；车辆固定成本按【车辆】表每个月算'
             '（折旧、保险、融资利息、GPS及管理费、司机底薪、其他），维修保养、车辆其他费用和期间费用按【资金台帐】【费用登记】的日期和收支类别的损益表项目算。'
             '边际贡献＝营业收入－变动成本；车辆利润＝边际贡献－车辆固定成本。选的月份以后空着，「本年累计」＝1 月到选的月份。', last_col, height=48)
    period_line(ws, 3, last_col)
    heads(ws, 5, 'A', ['项目'] + [f'{m}月' for m in range(1, 13)] + ['本年累计', '占营业收入'], height=24)
    widths(ws, {'A': 24, **{c: 12 for c in MCOL}, 'N': 14, 'O': 9})
    ws.freeze_panes = 'B6'
    rows = {}
    for n_, (label, key, bold) in enumerate(SY_LINES):
        rr = 6 + n_
        rows[label] = rr
        c_ = plain(ws, rr, 'A', label)
        if bold:
            c_.font = F_TOTAL
        for m in range(1, 13):
            col_ = md_col(m)
            if isinstance(key, tuple):
                _, a, b = key
                v = f'IF({m}>选月,"",{div(md(a, col_), md(b, col_))})'
            else:
                v = f'IF({m}>选月,"",{md(key, col_)})'
            cc = plain(ws, rr, MCOL[m - 1], '=' + v, PCTF if isinstance(key, tuple) and key[2] == 'inc' else
                       (INT if key in ('trips',) else (QTY if key in ('tons', 'km') else MONEY)))
            if bold:
                cc.font = F_TOTAL
        if isinstance(key, tuple):
            _, a, b = key
            tot = '=' + div(md(a, 'P'), md(b, 'P'))
            fmt = PCTF if b == 'inc' else MONEY
        else:
            tot = f'={md(key, "P")}'
            fmt = INT if key == 'trips' else (QTY if key in ('tons', 'km') else MONEY)
        cc = plain(ws, rr, 'N', tot, fmt)
        cc.font = F_TOTAL
        if not isinstance(key, tuple) and key not in ('trips', 'tons', 'km'):
            plain(ws, rr, 'O', f'={div("N" + str(rr), md("inc", "P"))}', PCTF)
        else:
            plain(ws, rr, 'O')
        if bold:
            for col_ in 'ABCDEFGHIJKLMNO':
                ws[f'{col_}{rr}'].fill = FILL_TOTAL
    last = 6 + len(SY_LINES) - 1
    cf_bad(ws, f'B6:N{last}', 'AND(ISNUMBER(B6),B6<0)')
    ws.print_area = f'A1:{last_col}{last}'
    landscape(ws)
    ROWS['sy'] = rows


# ===================================================================================== 资产负债表
def build_zc(ws, r):
    title(ws, '="资产负债表（"&选年&"年"&选月&"月末）"', 'G')
    note(ws, '每一行都从录入本算：货币资金＝账户的期初＋资金台帐；应收（预收）按每个客户的正负，应付（预付）按每个供应商的正负（员工工资类＝应付职工薪酬，'
             '融资租赁类＝长期应付款）；油卡、预交的保费是预付账款。固定资产＝【车辆】表的原值和累计折旧（卖了的不算）。未分配利润＝开账倒算的＋开账以后的净利润'
             '－分红。年初＝上年末（开账在今年的＝开账那天）。最后一行核对应该是 0。', 'G', height=48)
    period_line(ws, 3, 'G')
    heads(ws, 5, 'A', ['资产', '月末', '年初', '', '负债和所有者权益', '月末', '年初'], height=24)
    ws['D5'].fill = fill('FFFFFFFF')
    widths(ws, {'A': 30, 'B': 16, 'C': 16, 'D': 2, 'E': 34, 'F': 16, 'G': 16})
    zj = r.zj
    dd = {'B': '本月序', 'C': '年初点'}
    xx = {'B': 'M', 'C': 'A'}

    def z(cls_, d):
        return f'SUMIFS({zj("net")},{zj("cls")},{cls_},{zj("ym")},"<="&{d})'

    def disp(col_):
        d = dd[col_]
        return f'(SUMIFS(vd_dpr,vd_dm,"<="&{d})-{z(10, d)})'

    left = [('货币资金', lambda c_: f'=SUM({r.acc("open")})+SUMIFS({zj("net")},{zj("ym")},"<="&{dd[c_]})-{z(8, dd[c_])}'),
            ('应收账款', lambda c_: f'=SUMIF(kd_bal{xx[c_]},">0")'),
            ('预付账款（油卡、预交保费…）', lambda c_: f'=-SUMIF(gd_bal{xx[c_]},"<0")'),
            ('其他应收款', lambda c_: f'=N({r.open0("o_ar")})+SUMIF(cg_or{xx[c_]},">0")+MAX(0,{disp(c_)})'),
            ('待查款项（支出没分类）', lambda c_: f'=MAX(0,-{z(99, dd[c_])})'),
            ('流动资产合计', None),
            ('固定资产原值（车辆）', lambda c_: f'=SUM(vd_cost{xx[c_]})'),
            ('减：累计折旧', lambda c_: f'=SUM(vd_cum{xx[c_]})'),
            ('固定资产净值', None),
            ('资产总计', None)]
    right = [('借款', lambda c_: f'=N({r.open0("o_loan")})+{z(5, dd[c_])}'),
             ('应付账款', lambda c_: f'=SUMIFS(gd_bal{xx[c_]},gd_kind,1,gd_bal{xx[c_]},">0")'),
             ('预收账款', lambda c_: f'=-SUMIF(kd_bal{xx[c_]},"<0")'),
             ('应付职工薪酬（司机工资等）', lambda c_: f'=SUMIFS(gd_bal{xx[c_]},gd_kind,2,gd_bal{xx[c_]},">0")'),
             ('其他应付款', lambda c_: f'=N({r.open0("o_ap")})-SUMIF(cg_or{xx[c_]},"<0")+MAX(0,-{disp(c_)})'),
             ('待查款项（收入没分类）', lambda c_: f'=MAX(0,{z(99, dd[c_])})'),
             ('长期应付款（融资租赁）', lambda c_: f'=SUMIFS(gd_bal{xx[c_]},gd_kind,3,gd_bal{xx[c_]},">0")'),
             ('负债合计', None),
             ('实收资本', lambda c_: f'=N({r.open0("o_cap")})+{z(6, dd[c_])}'),
             ('未分配利润', lambda c_: (f'=N({r.open0("o_re")})+{md("np", "C")}' + (f'+{md("np", "P")}' if c_ == 'B' else '')
                                      + f'+{z(7, dd[c_])}')),
             ('所有者权益合计', None),
             ('负债和所有者权益总计', None)]
    rows = {}
    for n_, (label, fn) in enumerate(left):
        rr = 6 + n_
        rows[label] = rr
        plain(ws, rr, 'A', label)
        for c_ in 'BC':
            if fn:
                plain(ws, rr, c_, fn(c_), MONEY)
    for n_, (label, fn) in enumerate(right):
        rr = 6 + n_
        rows[label] = rr
        plain(ws, rr, 'E', label)
        for c_, src in (('F', 'B'), ('G', 'C')):
            if fn:
                plain(ws, rr, c_, fn(src), MONEY)
    L = lambda label: rows[label]
    for c_ in 'BC':
        total(ws, L('流动资产合计'), c_, f'=SUM({c_}{L("货币资金")}:{c_}{L("待查款项（支出没分类）")})', MONEY)
        total(ws, L('固定资产净值'), c_, f'={c_}{L("固定资产原值（车辆）")}-{c_}{L("减：累计折旧")}', MONEY)
        total(ws, L('资产总计'), c_, f'={c_}{L("流动资产合计")}+{c_}{L("固定资产净值")}', MONEY)
    for c_ in 'FG':
        total(ws, L('负债合计'), c_, f'=SUM({c_}{L("借款")}:{c_}{L("长期应付款（融资租赁）")})', MONEY)
        total(ws, L('所有者权益合计'), c_, f'={c_}{L("实收资本")}+{c_}{L("未分配利润")}', MONEY)
        total(ws, L('负债和所有者权益总计'), c_, f'={c_}{L("负债合计")}+{c_}{L("所有者权益合计")}', MONEY)
    for label in ('流动资产合计', '固定资产净值', '资产总计'):
        total(ws, L(label), 'A', label)
    for label in ('负债合计', '所有者权益合计', '负债和所有者权益总计'):
        total(ws, L(label), 'E', label)
    chk = 6 + max(len(left), len(right)) + 1
    rows['核对'] = chk
    total(ws, chk, 'A', '核对：资产总计－负债和所有者权益总计（应该是 0）')
    ws.merge_cells(f'A{chk}:E{chk}')
    for c_, a, b in (('F', 'B', 'F'), ('G', 'C', 'G')):
        total(ws, chk, c_, f'=ROUND({a}{L("资产总计")}-{b}{L("负债和所有者权益总计")},2)', MONEY)
    cf_bad(ws, f'F{chk}:G{chk}', f'ABS(F{chk})>0.005')
    ws.print_area = f'A1:G{chk}'
    landscape(ws)
    ROWS['zc'] = rows


# ===================================================================================== 运输统计表
def build_tj(ws, r):
    last_col = 'N'
    title(ws, '="运输统计表（"&选年&"年）"', last_col)
    note(ws, '从【运输统计】汇总：① 每个月；② 按运力（燃油车、电动车、外协车）；③ 按货物；④ 按线路；⑤ 按客户。本月＝首页选的月份，本年＝1 月到选的月份。'
             '平均运价＝运费收入÷吨数，每趟吨数＝吨数÷趟数，每公里油费（电费）＝油费（电费）÷公里。', last_col, height=36)
    period_line(ws, 3, last_col)
    widths(ws, {'A': 16, 'B': 12, 'C': 13, 'D': 13, 'E': 15, 'F': 13, 'G': 13, 'H': 15, 'I': 15, 'J': 15, 'K': 13, 'L': 13, 'M': 12,
                'N': 12})
    ws.freeze_panes = 'B5'
    section(ws, 5, '① 每个月')
    heads(ws, 6, 'A', ['月份', '趟数', '吨数', '公里', '运费收入', '平均运价\n（元/吨）', '每趟吨数', '燃油车趟数', '电动车趟数', '外协车趟数',
                       '油耗（升）', '电耗（度）', '燃油车\n每公里油费', '电动车\n每公里电费'], height=36)
    m0 = 7
    for m in range(1, 14):
        rr = m0 + m - 1
        col_ = md_col(m) if m <= 12 else 'P'
        g = lambda key: md(key, col_)
        blank = f'{m}>选月' if m <= 12 else 'FALSE'
        vals = [g('trips'), g('tons'), g('km'), g('rev'), div(g('rev'), g('tons')), div(g('tons'), g('trips')), g('trips1'),
                g('trips2'), g('trips3'), f'{g("qty1")}+{g("qty3")}', g('qty2'), div(g('ecost1'), g('km1')), div(g('ecost2'), g('km2'))]
        fmts = [INT, QTY, NUM1, MONEY, NUM2, NUM2, INT, INT, INT, NUM1, NUM1, NUM2, NUM2]
        lab = f'="{m}月"' if m <= 12 else '="本年（1～"&选月&"月）"'
        c_ = (total if m == 13 else plain)(ws, rr, 'A', lab)
        for k, (v, fm) in enumerate(zip(vals, fmts)):
            (total if m == 13 else plain)(ws, rr, 'BCDEFGHIJKLMN'[k], f'=IF({blank},"",{v})', fm)
    ROWS['tj_m0'] = m0
    # ② 按运力
    top = m0 + 14
    section(ws, top, '② 按运力')
    heads(ws, top + 1, 'A', ['运力', '本月趟数', '本月吨数', '本月公里', '本月运费收入', '本月平均运价', '本年趟数', '本年吨数', '本年公里',
                              '本年运费收入', '本年平均运价'], height=30)
    v0 = top + 2
    for t in (1, 2, 3, 0):
        rr = v0 + (t - 1 if t else 3)
        key = lambda k: f'{k}{t}' if t else k
        fn = total if t == 0 else plain
        fn(ws, rr, 'A', VTS[t - 1] if t else '合计')
        for k, (w, kk) in enumerate([('M', 'trips'), ('M', 'tons'), ('M', 'km'), ('M', 'rev'), ('M', None), ('Y', 'trips'), ('Y', 'tons'),
                                     ('Y', 'km'), ('Y', 'rev'), ('Y', None)]):
            if kk is None:
                v = div(md_m(key('rev'), w), md_m(key('tons'), w))
                fm = NUM2
            else:
                v = md_m(key(kk), w)
                fm = INT if kk == 'trips' else (QTY if kk in ('tons', 'km') else MONEY)
            fn(ws, rr, 'BCDEFGHIJK'[k], '=' + v, fm)
    ROWS['tj_v0'] = v0
    # ③ 按货物
    top = v0 + 5
    section(ws, top, '③ 按货物')
    heads(ws, top + 1, 'A', ['货物', '本月趟数', '本月吨数', '本月运费收入', '本年趟数', '本年吨数', '本年公里', '本年运费收入', '本年平均运价'],
          height=30)
    g0 = top + 2
    for k in range(1, N_HW + 2):
        rr = g0 + k - 1
        if k <= N_HW:
            name = f'INDEX({r.hw("name")},{k})&""'
            plain(ws, rr, 'A', f'={name}')
            s_ = lambda col_: f'SUMIFS(lr_{col_},lr_cargo_i,{k})'
            vals = [s_('trM'), s_('tnM'), s_('rvM'), s_('trY'), s_('tnY'), s_('kmY'), s_('rvY'), div(s_('rvY'), s_('tnY'))]
            for j, v in enumerate(vals):
                plain(ws, rr, 'BCDEFGHI'[j], f'=IF(A{rr}="","",{v})', [INT, QTY, MONEY, INT, QTY, NUM1, MONEY, NUM2][j])
        else:
            total(ws, rr, 'A', '合计')
            vals = [md_m('trips'), md_m('tons'), md_m('rev'), md_m('trips', 'Y'), md_m('tons', 'Y'), md_m('km', 'Y'), md_m('rev', 'Y'),
                    div(md_m('rev', 'Y'), md_m('tons', 'Y'))]
            for j, v in enumerate(vals):
                total(ws, rr, 'BCDEFGHI'[j], '=' + v, [INT, QTY, MONEY, INT, QTY, NUM1, MONEY, NUM2][j])
    ROWS['tj_g0'] = g0
    # ④ 按线路
    top = g0 + N_HW + 2
    section(ws, top, '④ 按线路（本年有运输的）')
    Lr = lambda key: (lambda i, x: f'INDEX(lr_{key},{i})')
    cols = [('A', '线路', None, None, Lr('name')), ('B', '货物', None, None, Lr('cargo')),
            ('C', '本月趟数', None, INT, Lr('trM')), ('D', '本月吨数', None, QTY, Lr('tnM')), ('E', '本月运费收入', None, MONEY, Lr('rvM')),
            ('F', '本年趟数', None, INT, Lr('trY')), ('G', '本年吨数', None, QTY, Lr('tnY')), ('H', '本年公里', None, NUM1, Lr('kmY')),
            ('I', '本年运费收入', None, MONEY, Lr('rvY')),
            ('J', '本年平均运价', None, NUM2, lambda i, x: div(f'INDEX(lr_rvY,{i})', f'INDEX(lr_tnY,{i})')),
            ('K', '每趟吨数', None, NUM2, lambda i, x: div(f'INDEX(lr_tnY,{i})', f'INDEX(lr_trY,{i})'))]
    r_last = listing(ws, top + 1, N_XL, 'lr_kY', cols, 'P', height=30)
    ROWS['tj_r0'] = top + 2
    # ⑤ 按客户
    top = r_last + 2
    section(ws, top, '⑤ 按客户（本年有运输的）')
    K = lambda key: (lambda i, x: f'INDEX(kd_{key},{i})')
    cols = [('A', '客户', None, None, K('name')), ('B', '本月趟数', None, INT, K('trM')), ('C', '本月吨数', None, QTY, K('tnM')),
            ('D', '本月运费收入', None, MONEY, K('mRev')), ('E', '本年趟数', None, INT, K('trY')), ('F', '本年吨数', None, QTY, K('tnY')),
            ('G', '本年运费收入', None, MONEY, K('yrRev')),
            ('H', '本年平均运价', None, NUM2, lambda i, x: div(f'INDEX(kd_yrRev,{i})', f'INDEX(kd_tnY,{i})'))]
    c_last = listing(ws, top + 1, N_KH + 1, 'kd_k2', cols, 'Q', height=30)
    ROWS['tj_c0'] = top + 2
    landscape(ws)
    helper(ws, 2, 'R', f'={top + 1}+MAX(1,MAX(kd_k2))', INT)
    ws.column_dimensions['R'].hidden = True
    PRINT[TJ] = f"'{TJ}'!$A$1:INDEX('{TJ}'!$N$1:$N${c_last},'{TJ}'!$R$2)"


# ===================================================================================== 路线盈亏
def build_ly(ws, r):
    last_col = 'O'
    title(ws, '="路线盈亏（"&选年&"年"&选月&"月）"', last_col)
    note(ws, '每条线路：运费收入－变动成本（油费、电费、过路费、提成、装卸、信息费、外协运费）＝边际贡献；车辆固定成本（折旧、保险、融资利息、GPS、司机底薪、'
             '维修保养…）按运力（燃油车、电动车、外协车分开）每个月按【基础资料】的分摊依据（公里／趟数／吨数／收入）分到跑了的线路；管理费用、财务费用等'
             '（连同没填车牌、运力的车辆费用）按「管理费用等分摊依据」分。利润＝边际贡献－分摊的车辆固定成本－分摊的管理费用。那个月一趟都没跑的运力，'
             '它的固定成本分不出去，列在下面「没分出去的」。线路利润合计＋其他业务收入－没分出去的＝损益表的营业利润。', last_col, height=60)
    period_line(ws, 3, last_col)
    widths(ws, {'A': 5, 'B': 16, 'C': 8, 'D': 9, 'E': 11, 'F': 13, 'G': 13, 'H': 13, 'I': 9, 'J': 13, 'K': 13, 'L': 12, 'M': 13, 'N': 9,
                'O': 11})
    ws.freeze_panes = 'C5'
    secs = {}
    top = 5
    for which, label, kname in (('M', '① 本月（选的月份）', 'lr_kM'), ('Y', '② 本年（1 月到选的月份）', 'lr_kY')):
        section(ws, top, label)
        mm = (lambda k: f'INDEX(md_{k},选月)') if which == 'M' else (lambda k: md(k, 'P'))
        idle = '+'.join(mm(f'idle{t}') for t in (1, 2, 3))
        recon = [('没分出去的车辆固定成本（那个月没跑车的运力）', idle), ('没分出去的管理费用', mm('idleoh')),
                 ('其他业务收入（不分线路）', mm('oinc'))]
        for j, (lab, v) in enumerate(recon):
            rr = top + 1 + j
            plain(ws, rr, 'B', lab)
            ws.merge_cells(f'B{rr}:H{rr}')
            plain(ws, rr, 'M', '=' + v, MONEY)
        rr = top + 4
        plain(ws, rr, 'B', '营业利润（＝线路利润合计＋其他业务收入－没分出去的，跟损益表一样）').font = F_TOTAL
        ws.merge_cells(f'B{rr}:H{rr}')
        h = top + 5
        tot = h + 1
        plain(ws, rr, 'M', f'=M{tot}+M{top + 3}-M{top + 1}-M{top + 2}', MONEY).font = F_TOTAL
        Lr = lambda key: (lambda i, x: f'INDEX(lr_{key}{which},{i})')
        cm_ = lambda i: f'(INDEX(lr_rv{which},{i})-INDEX(lr_vr{which},{i}))'
        prof = lambda i: f'({cm_(i)}-INDEX(lr_fa{which},{i})-INDEX(lr_oa{which},{i}))'
        cols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '线路', None, None, lambda i, x: 'INDEX(lr_name,' + i + ')'),
                ('C', '货物', None, None, lambda i, x: 'INDEX(lr_cargo,' + i + ')'),
                ('D', '趟数', None, INT, Lr('tr')), ('E', '吨数', None, QTY, Lr('tn')), ('F', '运费收入', None, MONEY, Lr('rv')),
                ('G', '变动成本', None, MONEY, Lr('vr')), ('H', '边际贡献', None, MONEY, lambda i, x: cm_(i)),
                ('I', '边际\n贡献率', None, PCTF, lambda i, x: div(cm_(i), f'INDEX(lr_rv{which},{i})')),
                ('J', '分摊车辆\n固定成本', None, MONEY, Lr('fa')),
                ('K', '车辆利润', None, MONEY, lambda i, x: f'{cm_(i)}-INDEX(lr_fa{which},{i})'),
                ('L', '分摊\n管理费用', None, MONEY, Lr('oa')), ('M', '利润', None, MONEY, lambda i, x: prof(i)),
                ('N', '利润率', None, PCTF, lambda i, x: div(prof(i), f'INDEX(lr_rv{which},{i})')),
                ('O', '每趟利润', None, MONEY, lambda i, x: div(prof(i), f'INDEX(lr_tr{which},{i})'))]
        last = listing(ws, h, N_XL, kname, cols, 'Q' if which == 'M' else 'R', height=36, skip=1)
        total(ws, tot, 'A')
        total(ws, tot, 'B', '合计')
        total(ws, tot, 'C')
        for colx, key in (('D', 'tr'), ('E', 'tn'), ('F', 'rv'), ('G', 'vr'), ('J', 'fa'), ('L', 'oa')):
            total(ws, tot, colx, f'=SUM(lr_{key}{which})', INT if key == 'tr' else (QTY if key == 'tn' else MONEY))
        total(ws, tot, 'H', f'=F{tot}-G{tot}', MONEY)
        total(ws, tot, 'I', '=' + div(f'H{tot}', f'F{tot}'), PCTF)
        total(ws, tot, 'K', f'=H{tot}-J{tot}', MONEY)
        total(ws, tot, 'M', f'=K{tot}-L{tot}', MONEY)
        total(ws, tot, 'N', '=' + div(f'M{tot}', f'F{tot}'), PCTF)
        total(ws, tot, 'O', '=' + div(f'M{tot}', f'D{tot}'), MONEY)
        cf_bad(ws, f'M{tot + 1}:M{last}', f'AND(ISNUMBER(M{tot + 1}),M{tot + 1}<0)')
        secs[which] = dict(top=top, tot=tot, list0=tot + 1, last=last, recon=top + 1, op=top + 4)
        top = last + 2
    # ③ 每月利润
    section(ws, top, '③ 每条线路每个月的利润（选的年份）')
    cols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '线路', None, None, lambda i, x: 'INDEX(lr_name,' + i + ')')]
    for m in range(1, 13):
        cols.append(('CDEFGHIJKLMN'[m - 1], f'{m}月', None, MONEY,
                     (lambda mm: (lambda i, x: f'IF({mm}>选月,"",INDEX(lr_p{mm},{i}))'))(m)))
    cols.append(('O', '本年合计', None, MONEY, lambda i, x: f'INDEX(lr_rvY,{i})-INDEX(lr_vrY,{i})-INDEX(lr_faY,{i})-INDEX(lr_oaY,{i})'))
    h = top + 1
    last = listing(ws, h, N_XL, 'lr_kY', cols, 'S', height=24)
    cf_bad(ws, f'C{h + 1}:O{last}', f'AND(ISNUMBER(C{h + 1}),C{h + 1}<0)')
    secs['P'] = dict(top=top, list0=h + 1, last=last)
    ROWS['ly'] = secs
    landscape(ws)
    helper(ws, 2, 'T', f'={h}+MAX(1,MAX(lr_kY))', INT)
    ws.column_dimensions['T'].hidden = True
    PRINT[LY] = f"'{LY}'!$A$1:INDEX('{LY}'!$O$1:$O${last},'{LY}'!$T$2)"


# ===================================================================================== 损益两平分析
def build_bb(ws, r):
    last_col = 'R'
    title(ws, '="损益两平分析（旺季每趟保本点；"&选年&"年"&选月&"月）"', last_col)
    note(ws, '保本＝收入刚好够付变动成本和固定成本。每趟边际贡献＝每趟收入（吨数×运价）－每趟变动成本（油费或电费、过路费、提成、装卸、信息费…）。'
             '保本趟数（每车每月）＝每车每月固定成本÷每趟边际贡献：一台车一个月要跑这么多趟才不亏。保本运价＝（每趟变动成本＋每趟固定成本）÷每趟吨数；'
             '保本载重＝（每趟变动成本＋每趟固定成本）÷运价。每车每月固定成本＝选的月份每台在用车平均的车辆固定成本（折旧、保险、融资利息、GPS、底薪、维修…）'
             '＋【基础资料】设的每车每月管理费用。① 按【线路】设定的标准（标准载重、每趟公里和费用、旺季每车每月趟数）和月末的运价、油价电价测算，'
             '旺季照这个排车；② 是选的年份旺季月份（【线路】或货物的旺季月份，到选的月份为止）的实际。', last_col, height=78)
    period_line(ws, 3, last_col)
    widths(ws, {'A': 5, 'B': 16, 'C': 8, 'D': 8, 'E': 10, 'F': 10, 'G': 10, 'H': 11, 'I': 11, 'J': 11, 'K': 12, 'L': 10, 'M': 11,
                'N': 11, 'O': 10, 'P': 10, 'Q': 10, 'R': 10})
    ws.freeze_panes = 'C5'
    # ① 车队（本月）
    section(ws, 5, '① 车队（选的月份）：燃油车和电动车')
    heads(ws, 6, 'A', ['', '运力', '在用车数', '本月趟数', '每车每月趟数', '每趟边际贡献', '每车每月固定成本', '保本趟数\n（每车每月）',
                       '每车每月利润'], height=36)
    for t in (1, 2):
        rr = 6 + t
        plain(ws, rr, 'B', VTS[t - 1])
        veh, trips, cm, pool = (f'INDEX(md_{k}{t},选月)' for k in ('veh', 'trips', 'cm', 'pool'))
        plain(ws, rr, 'C', '=' + veh, INT)
        plain(ws, rr, 'D', '=' + trips, INT)
        plain(ws, rr, 'E', '=' + div(trips, veh), NUM1)
        plain(ws, rr, 'F', '=' + div(cm, trips), MONEY)
        plain(ws, rr, 'G', f'=IF(N({veh})=0,"",stdfix{t})', MONEY)
        plain(ws, rr, 'H', f'=IF(OR(N({veh})=0,N({trips})=0),"",IF({cm}/{trips}<=0,"亏（边际贡献≤0）",stdfix{t}/({cm}/{trips})))', NUM1)
        plain(ws, rr, 'I', f'=IF(N({veh})=0,"",({cm}-{pool})/{veh}-每车管理费用)', MONEY)
    ROWS['bb_fleet'] = 7
    # ② 标准测算
    top = 10
    section(ws, top, '② 旺季标准测算（按【线路】的设定、月末的运价和油价电价；每条在用的线路，燃油车、电动车各一行）')
    L_ = lambda key: (lambda i, x: f'INDEX(ld_{key},{i})')
    rname = lambda i, x: f'INDEX(lr_name,INDEX(ld_i,{i}))'
    cols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '线路', None, None, rname),
            ('C', '货物', None, None, lambda i, x: f'INDEX(lr_cargo,INDEX(ld_i,{i}))'),
            ('D', '运力', None, None, lambda i, x: f'CHOOSE(INDEX(ld_t,{i}),"燃油车","电动车","外协车")'),
            ('E', '每趟公里', None, NUM1, L_('kmt')), ('F', '每趟吨数\n（标准载重）', None, NUM1, L_('cap')),
            ('G', '运价\n（元/吨）', None, NUM2, L_('rate')), ('H', '每趟收入', None, MONEY, L_('rtrip')),
            ('I', '每趟\n变动成本', None, MONEY, L_('vtrip')), ('J', '每趟\n边际贡献', None, MONEY, L_('ctrip')),
            ('K', '每车每月\n固定成本', None, MONEY, L_('F')), ('L', '旺季每车\n每月趟数', None, NUM1, L_('n')),
            ('M', '每趟\n固定成本', None, MONEY, L_('ftrip')), ('N', '每趟利润', None, MONEY, L_('ptrip')),
            ('O', '保本趟数\n（每车每月）', None, NUM1, lambda i, x: f'IF(INDEX(ld_ben,{i})<0,"亏",INDEX(ld_ben,{i}))'),
            ('P', '保本运价\n（元/吨）', None, NUM2, L_('ber')), ('Q', '保本载重\n（吨/趟）', None, NUM2, L_('bel')),
            ('R', '运价\n安全边际', None, PCTF, L_('mar'))]
    last = listing(ws, top + 1, ledger103.LD_N, 'ld_kS', cols, 'T', height=44)
    cf_bad(ws, f'N{top + 2}:N{last}', f'AND(ISNUMBER(N{top + 2}),N{top + 2}<0)')
    cf_bad(ws, f'R{top + 2}:R{last}', f'AND(ISNUMBER(R{top + 2}),R{top + 2}<0)')
    cf_remind(ws, f'O{top + 2}:O{last}', f'O{top + 2}="亏"')
    std = dict(list0=top + 2, last=last)
    # ③ 旺季实际
    top = last + 2
    section(ws, top, '③ 旺季实际（选的年份的旺季月份、到选的月份为止）')
    a = lambda k, i: f'INDEX(ld_{k},{i})'
    tr_ = lambda i: a('trP', i)
    ctrip = lambda i: f'(({a("rvP", i)}-{a("vrP", i)})/{tr_(i)})'
    F_ = lambda i: f'IF({a("vmP", i)}>0,{a("poolP", i)}/{a("vmP", i)}+每车管理费用,0)'
    cols = [('A', '序号', None, INT, lambda i, x: str(x)), ('B', '线路', None, None, rname),
            ('C', '运力', None, None, lambda i, x: f'CHOOSE(INDEX(ld_t,{i}),"燃油车","电动车","外协车")'),
            ('D', '旺季月数', None, INT, L_('nP')), ('E', '趟数', None, INT, L_('trP')),
            ('F', '每趟吨数', None, NUM2, lambda i, x: div(a('tnP', i), tr_(i))),
            ('G', '运价\n（元/吨）', None, NUM2, lambda i, x: div(a('rvP', i), a('tnP', i))),
            ('H', '每趟收入', None, MONEY, lambda i, x: div(a('rvP', i), tr_(i))),
            ('I', '每趟\n变动成本', None, MONEY, lambda i, x: div(a('vrP', i), tr_(i))),
            ('J', '每趟\n边际贡献', None, MONEY, lambda i, x: ctrip(i)),
            ('K', '每趟分摊\n车辆固定成本', None, MONEY, lambda i, x: div(a('faP', i), tr_(i))),
            ('L', '每趟分摊\n管理费用', None, MONEY, lambda i, x: div(a('oaP', i), tr_(i))),
            ('M', '每趟利润', None, MONEY, lambda i, x: f'({a("rvP", i)}-{a("vrP", i)}-{a("faP", i)}-{a("oaP", i)})/{tr_(i)}'),
            ('N', '保本运价\n（元/吨）', None, NUM2, lambda i, x: div(f'{a("vrP", i)}+{a("faP", i)}+{a("oaP", i)}', a('tnP', i))),
            ('O', '保本载重\n（吨/趟）', None, NUM2,
             lambda i, x: f'IF({a("rvP", i)}=0,"",({a("vrP", i)}+{a("faP", i)}+{a("oaP", i)})/{tr_(i)}/({a("rvP", i)}/{a("tnP", i)}))'),
            ('P', '每车每月\n固定成本', None, MONEY, lambda i, x: F_(i)),
            ('Q', '保本趟数\n（每车每月）', None, NUM1, lambda i, x: f'IF({ctrip(i)}<=0,"亏",{F_(i)}/{ctrip(i)})'),
            ('R', '实际每车\n每月趟数', None, NUM1, lambda i, x: div(a('trtP', i), a('vmP', i)))]
    last = listing(ws, top + 1, ledger103.LD_N, 'ld_kP', cols, 'U', height=44)
    cf_bad(ws, f'M{top + 2}:M{last}', f'AND(ISNUMBER(M{top + 2}),M{top + 2}<0)')
    cf_remind(ws, f'Q{top + 2}:Q{last}', f'Q{top + 2}="亏"')
    act = dict(list0=top + 2, last=last)
    ROWS['bb'] = dict(std=std, act=act)
    landscape(ws)
    helper(ws, 2, 'V', f'={top + 1}+MAX(1,MAX(ld_kP))', INT)
    ws.column_dimensions['V'].hidden = True
    PRINT[BB] = f"'{BB}'!$A$1:INDEX('{BB}'!$R$1:$R${last},'{BB}'!$V$2)"


# ===================================================================================== 燃油电动对比
DB_ROWS = [  # label, kind, key template or (num, den, mult)
    ('在用车辆（台；本年＝车月数）', 'v', 'veh{t}', INT), ('趟数', 'v', 'trips{t}', INT), ('吨数', 'v', 'tons{t}', QTY),
    ('公里', 'v', 'km{t}', NUM1), ('运费收入', 'v', 'rev{t}', MONEY), ('油耗（升）／电耗（度）', 'v', 'qty{t}', NUM1),
    ('油费／电费', 'v', 'ecost{t}', MONEY), ('过路费', 'v', 'toll{t}', MONEY), ('司机提成', 'v', 'pay{t}', MONEY),
    ('装卸费', 'v', 'load{t}', MONEY), ('信息费及其他', 'v', 'info{t}', MONEY), ('外协运费', 'v', 'outs{t}', MONEY),
    ('变动成本合计', 'v', 'var{t}', MONEY), ('边际贡献', 'v', 'cm{t}', MONEY), ('车辆固定成本', 'v', 'pool{t}', MONEY),
    ('车辆利润（边际贡献－车辆固定成本）', 'd', ('cm{t}', 'pool{t}'), MONEY),
    ('每趟收入', 'r', ('rev{t}', 'trips{t}', 1), MONEY), ('每趟变动成本', 'r', ('var{t}', 'trips{t}', 1), MONEY),
    ('每趟边际贡献', 'r', ('cm{t}', 'trips{t}', 1), MONEY), ('每公里能源费（元）', 'r', ('ecost{t}', 'km{t}', 1), NUM2),
    ('百公里能耗（升／度）', 'r', ('qty{t}', 'km{t}', 100), NUM1), ('每公里变动成本', 'r', ('var{t}', 'km{t}', 1), NUM2),
    ('每吨公里收入', 'r2', ('rev{t}', 'tons{t}', 'km{t}', 'trips{t}'), '0.000'),
    ('每车每月趟数', 'r', ('trips{t}', 'veh{t}', 1), NUM1), ('每车每月公里', 'r', ('km{t}', 'veh{t}', 1), NUM1),
    ('每车每月固定成本', 'r', ('pool{t}', 'veh{t}', 1), MONEY), ('每车每月车辆利润', 'rd', ('cm{t}', 'pool{t}', 'veh{t}'), MONEY),
]


def build_db(ws, r):
    last_col = 'G'
    title(ws, '="燃油车、电动车对比（"&选年&"年"&选月&"月）"', last_col)
    note(ws, '燃油车、电动车（自有和融资租赁的车）和外协车（外协、挂靠）分开比：运输量、收入、变动成本、车辆固定成本、每趟和每公里、每台车每月的数。'
             '在用车辆按【车辆】表的启用、停用日期（挂靠车算外协车）。每吨公里收入＝运费收入÷（吨数×每趟公里），每趟公里按往返算。', last_col, height=36)
    period_line(ws, 3, last_col)
    widths(ws, {'A': 34, 'B': 15, 'C': 15, 'D': 15, 'E': 15, 'F': 15, 'G': 15})
    heads(ws, 5, 'A', ['项目', '燃油车·本月', '电动车·本月', '外协车·本月', '燃油车·本年', '电动车·本年', '外协车·本年'], height=30)
    ws.freeze_panes = 'B6'
    for n_, (label, kind, spec, fm) in enumerate(DB_ROWS):
        rr = 6 + n_
        plain(ws, rr, 'A', label)
        for j, (t, w) in enumerate([(1, 'M'), (2, 'M'), (3, 'M'), (1, 'Y'), (2, 'Y'), (3, 'Y')]):
            g = lambda k: md_m(k.format(t=t), w)
            if kind == 'v':
                v = g(spec)
            elif kind == 'd':
                v = f'{g(spec[0])}-{g(spec[1])}'
            elif kind == 'r':
                v = f'IF(N({g(spec[1])})=0,"",{g(spec[0])}/{g(spec[1])}*{spec[2]})'
            elif kind == 'rd':
                v = f'IF(N({g(spec[2])})=0,"",({g(spec[0])}-{g(spec[1])})/{g(spec[2])})'
            else:   # r2: revenue per ton-km, km of loaded + empty legs: rev / (tons × km/trip)
                v = f'IF(OR(N({g(spec[1])})=0,N({g(spec[2])})=0),"",{g(spec[0])}/({g(spec[1])}*{g(spec[2])}/{g(spec[3])}))'
            plain(ws, rr, 'BCDEFG'[j], '=' + v, fm)
    last = 6 + len(DB_ROWS) - 1
    ROWS['db0'] = 6
    # ② 按月
    top = last + 2
    section(ws, top, '② 每个月（选的年份）')
    heads(ws, top + 1, 'A', ['月份', '燃油车每公里油费', '电动车每公里电费', '燃油车每趟边际贡献', '电动车每趟边际贡献', '燃油车每车每月车辆利润',
                              '电动车每车每月车辆利润'], height=36)
    for m in range(1, 13):
        rr = top + 1 + m
        col_ = md_col(m)
        g = lambda k: md(k, col_)
        plain(ws, rr, 'A', f'{m}月')
        vals = [div(g('ecost1'), g('km1')), div(g('ecost2'), g('km2')), div(g('cm1'), g('trips1')), div(g('cm2'), g('trips2')),
                div(f'{g("cm1")}-{g("pool1")}', g('veh1')), div(f'{g("cm2")}-{g("pool2")}', g('veh2'))]
        for j, v in enumerate(vals):
            plain(ws, rr, 'BCDEFG'[j], f'=IF({m}>选月,"",{v})', NUM2 if j < 2 else MONEY)
    ROWS['db_m0'] = top + 2
    ws.print_area = f'A1:G{top + 13}'
    landscape(ws)


# ===================================================================================== 车辆成本
def build_cb(ws, r):
    last_col = 'N'
    title(ws, '="车辆成本（"&选年&"年"&选月&"月）"', last_col)
    note(ws, '① 车队按运力、归属汇总（月末在账的原值、累计折旧，选的月份的折旧和每月固定费用，车辆费用＝资金台帐、费用登记填了车牌的维修保养和车辆其他费用）。'
             '② 每台车：今年用过的、还在账上的都列出来。固定费用（保险、融资利息、GPS、底薪、其他）从启用那个月算到停用那个月；折旧从购置的下个月起提，'
             '提满为止。', last_col, height=36)
    period_line(ws, 3, last_col)
    widths(ws, {'A': 16, 'B': 10, 'C': 13, 'D': 13, 'E': 13, 'F': 12, 'G': 11, 'H': 11, 'I': 11, 'J': 11, 'K': 11, 'L': 11, 'M': 12,
                'N': 12})
    section(ws, 5, '① 车队汇总')
    heads(ws, 6, 'A', ['运力·归属', '在用（台）', '原值', '累计折旧', '净值', '本月折旧', '本月保险', '本月融资利息', '本月GPS及管理费',
                       '本月司机底薪', '本月其他固定', '本月车辆费用\n（按车牌）', '本月合计'], height=36)
    groups = [('燃油车·自有', 'vd_t,1,vd_o,1'), ('燃油车·融资租赁', 'vd_t,1,vd_o,2'), ('电动车·自有', 'vd_t,2,vd_o,1'),
              ('电动车·融资租赁', 'vd_t,2,vd_o,2'), ('挂靠车（算外协车）', 'vd_o,3,vd_ok,1')]
    for n_, (label, crit) in enumerate(groups + [('合计', 'vd_ok,1')]):
        rr = 7 + n_
        fn = total if label == '合计' else plain
        fn(ws, rr, 'A', label)
        fn(ws, rr, 'B', f'=COUNTIFS({crit},vd_inM,1)', INT)
        fn(ws, rr, 'C', f'=SUMIFS(vd_costM,{crit})', MONEY)
        fn(ws, rr, 'D', f'=SUMIFS(vd_cumM,{crit})', MONEY)
        fn(ws, rr, 'E', f'=C{rr}-D{rr}', MONEY)
        fn(ws, rr, 'F', f'=SUMIFS(vd_depM,{crit})', MONEY)
        for j, k in enumerate(FIX_ITEMS):
            fn(ws, rr, 'GHIJK'[j], f'=SUMIFS(vd_{k},{crit},vd_inM,1)', MONEY)
        fn(ws, rr, 'L', f'=SUMIFS(vd_repM,{crit})', MONEY)
        fn(ws, rr, 'M', f'=SUM(F{rr}:L{rr})', MONEY)
    ROWS['cb0'] = 7
    top = 7 + len(groups) + 2
    section(ws, top, '② 每台车（今年用过的、还在账上的）')
    V = lambda key: (lambda i, x: f'INDEX(vd_{key},{i})')
    cols = [('A', '车牌', None, None, V('plate')),
            ('B', '能源', None, None, lambda i, x: f'IF(INDEX(vd_t,{i})=2,"电动","燃油")'),
            ('C', '归属', None, None, lambda i, x: f'CHOOSE(MAX(1,INDEX(vd_o,{i})),"自有","融资租赁","挂靠")'),
            ('D', '车队', None, None, V('team')), ('E', '购置日期', None, DATE, lambda i, x: f'IF(INDEX(vd_buy,{i})="","",INDEX(vd_buy,{i}))'),
            ('F', '原值', None, MONEY, V('cost')), ('G', '本月折旧', None, MONEY, V('depM')),
            ('H', '累计折旧\n（月末）', None, MONEY, V('cumM')),
            ('I', '净值\n（月末）', None, MONEY, lambda i, x: f'INDEX(vd_costM,{i})-INDEX(vd_cumM,{i})'),
            ('J', '本月固定费用\n（不含折旧）', None, MONEY, V('fixM')),
            ('K', '本年固定成本\n（含折旧）', None, MONEY, lambda i, x: f'INDEX(vd_fixY,{i})+INDEX(vd_depY,{i})'),
            ('L', '本年车辆费用\n（按车牌）', None, MONEY, V('repY')), ('M', '状态\n（月末）', None, None, V('status')),
            ('N', '本年合计', None, MONEY, lambda i, x: f'INDEX(vd_fixY,{i})+INDEX(vd_depY,{i})+INDEX(vd_repY,{i})')]
    last = listing(ws, top + 1, N_CL, 'vd_k', cols, 'P', height=36)
    ROWS['cb_list0'] = top + 2
    ws.freeze_panes = 'B7'
    landscape(ws)
    helper(ws, 2, 'Q', f'={top + 1}+MAX(1,MAX(vd_k))', INT)
    ws.column_dimensions['Q'].hidden = True
    PRINT[CB] = f"'{CB}'!$A$1:INDEX('{CB}'!$N$1:$N${last},'{CB}'!$Q$2)"


# ===================================================================================== 应收账款
def build_ysk(ws, r):
    last_col = 'N'
    title(ws, '="应收账款（按客户；"&选年&"年"&选月&"月末）"', last_col)
    note(ws, '每个有往来的客户一行：年初余额＋本年运费－本年收款＝月末余额（负数＝预收）。运费＝【运输统计】的运费收入（按运输日期），收款＝【资金台帐】收运费。'
             '逾期按客户的账期：运输那天＋账期还没收的；收的钱先冲最早的。「客户没对上」＝运输统计、资金台帐里的客户名称不在【客户】表的（改对就好）。'
             '一家一家的明细看【客户对账单】。', last_col, height=48)
    period_line(ws, 3, last_col)
    K = lambda key: (lambda i, x: f'INDEX(kd_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '客户', 16, None, K('name')), ('C', '年初余额', 13, MONEY, K('balA')),
            ('D', '本年运费', 14, MONEY, K('yrRev')), ('E', '本年收款', 14, MONEY, K('yrRec')), ('F', '月末余额\n（负数＝预收）', 14, MONEY, K('balM')),
            ('G', '本月运费', 13, MONEY, K('mRev')), ('H', '本月收款', 13, MONEY, K('mRec')), ('I', '还没到期', 13, MONEY, K('nd')),
            ('J', '逾期\n1～30 天', 12, MONEY, lambda i, x: f'INDEX(kd_u0,{i})-INDEX(kd_u30,{i})'),
            ('K', '逾期\n31～90 天', 12, MONEY, lambda i, x: f'INDEX(kd_u30,{i})-INDEX(kd_u90,{i})'),
            ('L', '逾期\n91～180 天', 12, MONEY, lambda i, x: f'INDEX(kd_u90,{i})-INDEX(kd_u180,{i})'),
            ('M', '逾期\n180 天以上', 12, MONEY, K('u180')),
            ('N', '最近收款', 12, DATE, lambda i, x: f'IF(INDEX(kd_last,{i})=0,"",INDEX(kd_last,{i}))')]
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', f'="共 "&MAX(kd_k)&" 个客户；月末客户欠我们 "&{money_text("SUMIF(kd_balM,"+chr(34)+">0"+chr(34)+")")}'
                      f'&"，其中逾期 "&{money_text("SUM(kd_u0)")}').font = F_PLAIN
    ws['A4'].border = Border()
    last = listing(ws, 5, N_KH + 1, 'kd_k', cols, 'P', height=44, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for colx, key in (('C', 'balA'), ('D', 'yrRev'), ('E', 'yrRec'), ('F', 'balM'), ('G', 'mRev'), ('H', 'mRec'), ('I', 'nd'), ('M', 'u180')):
        total(ws, 6, colx, f'=SUM(kd_{key})', MONEY)
    total(ws, 6, 'J', '=SUM(kd_u0)-SUM(kd_u30)', MONEY)
    total(ws, 6, 'K', '=SUM(kd_u30)-SUM(kd_u90)', MONEY)
    total(ws, 6, 'L', '=SUM(kd_u90)-SUM(kd_u180)', MONEY)
    total(ws, 6, 'N')
    cf_remind(ws, f'J7:M{last}', 'N(J7)>0.005')
    ws.freeze_panes = 'C7'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, 'Q', 6, 'kd_k', last_col, last)
    ROWS['ysk'] = dict(list0=7, tot=6)


# ===================================================================================== 客户对账单
def build_dzd(ws, r):
    last_col = 'K'
    title(ws, '="客户对账单（"&公司名&"）"', last_col)
    note(ws, '第 3 行黄格选客户、起止日期（客户空着＝应收账款第一个客户；起止空着＝首页选的那个月）。按日期列出这段时间的运输（【运输统计】）和收款（【资金台帐】收运费），'
             '同一天先列运输再列收款，最右边是欠款余额。最多列 300 行，打印前看一下。', last_col, height=36)
    plain(ws, 3, 'A', '客户').font = F_TOTAL
    inp(ws, 3, 'B')
    ws.merge_cells('B3:C3')
    plain(ws, 3, 'D', '起始日期').font = F_TOTAL
    inp(ws, 3, 'E', None, DATE_CN)
    inp(ws, 3, 'F')
    ws.merge_cells('E3:F3')
    plain(ws, 3, 'G', '截止日期').font = F_TOTAL
    inp(ws, 3, 'H', None, DATE_CN)
    inp(ws, 3, 'I')
    ws.merge_cells('H3:I3')
    d = DataValidation(type='list', formula1='=对账客户清单', allow_blank=True)
    d.showErrorMessage = True
    ws.add_data_validation(d)
    d.add('B3')
    items = [('对账客户序', (f"=IF(TRIM('{DZD}'!$B$3&\"\")=\"\",IFERROR(INDEX(kd_j,MATCH(1,kd_k,0)),-1),"
                        f"IFERROR(INDEX(kd_j,MATCH({esc(f"TRIM('{DZD}'!$B$3&" + chr(34) + chr(34) + ")")},kd_name,0)),-1))"), INT),
             ('对账起日', f"=IF(ISNUMBER('{DZD}'!$E$3),INT('{DZD}'!$E$3),月初日)", DATE),
             ('对账止日', f"=IF(ISNUMBER('{DZD}'!$H$3),INT('{DZD}'!$H$3),月末日)", DATE)]
    hidden_names(ws, items, 'Y', 'Z')
    nm('对账客户清单', f"'{WD}'!${ledger103.KDS['name']}${D0 + 1}:${ledger103.KDS['name']}${D0 + N_KH}")
    ys, zj = r.ys, r.zj
    j = '对账客户序'
    before = (f'IF({j}<=0,0,N(INDEX(kd_open,{j}+1)))+SUMIFS({ys("rev")},{ys("cus_i")},{j},{ys("ok")},1,{ys("date_u")},"<"&对账起日)'
              f'-SUMIFS({zj("net")},{zj("cls")},1,{zj("cus_i")},{j},{zj("date_u")},"<"&对账起日)')
    rev = f'SUMIFS({ys("rev")},{ys("cus_i")},{j},{ys("ok")},1,{ys("date_u")},">="&对账起日,{ys("date_u")},"<="&对账止日)'
    rec = f'SUMIFS({zj("net")},{zj("cls")},1,{zj("cus_i")},{j},{zj("date_u")},">="&对账起日,{zj("date_u")},"<="&对账止日)'
    info = [('客户名称', f'=IF({j}<0,"（没有客户）",INDEX(kd_name,{j}+1))', None),
            ('对账期间', '=TEXT(对账起日,"yyyy年m月d日")&" 至 "&TEXT(对账止日,"yyyy年m月d日")', None),
            ('期初欠款', f'=IF({j}<0,0,ROUND({before},2))', MONEY), ('本期运费', f'=IF({j}<0,0,ROUND({rev},2))', MONEY),
            ('本期收款', f'=IF({j}<0,0,ROUND({rec},2))', MONEY), ('期末欠款', '=ROUND(B7+B8-B9,2)', MONEY)]
    for n_, (lab, f, fm) in enumerate(info):
        rr = 5 + n_
        plain(ws, rr, 'A', lab).font = F_TOTAL
        c_ = plain(ws, rr, 'B', f, fm)
        ws.merge_cells(f'B{rr}:D{rr}')
    widths(ws, {'A': 14, 'B': 14, 'C': 18, 'D': 9, 'E': 8, 'F': 11, 'G': 10, 'H': 14, 'I': 14, 'J': 14, 'K': 20})
    h = 12
    heads(ws, h, 'A', ['序号', '日期', '线路／摘要', '运力', '趟数', '吨数', '运价', '运费', '收款', '欠款余额', '备注'], height=24)
    n_lines = 300
    for x in range(1, n_lines + 1):
        rr = h + x
        helper(ws, rr, 'M', f'=IFERROR(SMALL(dz_key,{x}),0)', INT)
        key = f'$M{rr}'
        isz = f'(MOD({key},100000)>=50000)'
        n = f'(MOD({key},100000)-IF({isz},50000,0))'
        g = lambda k: f'INDEX({ys(k)},{n})'
        z = lambda k: f'INDEX({zj(k)},{n})'
        prev = 'B7' if x == 1 else f'J{rr - 1}'
        vals = {'A': (str(x), INT), 'B': (f'INT({key}/100000)', DATE),
                'C': (f'IF({isz},{z("memo")}&"",{g("route")}&"")', None), 'D': (f'IF({isz},"收款",{g("vt")}&"")', None),
                'E': (f'IF({isz},"",N({g("trips")}))', INT), 'F': (f'IF({isz},"",N({g("tons")}))', QTY),
                'G': (f'IF({isz},"",N({g("rate")}))', NUM2), 'H': (f'IF({isz},"",N({g("rev")}))', MONEY),
                'I': (f'IF({isz},N({z("net")}),"")', MONEY), 'J': (f'ROUND({prev}+N(H{rr})-N(I{rr}),2)', MONEY),
                'K': (f'IF({isz},{z("note")}&"",{g("note")}&"")', None)}
        for colx, (v, fm) in vals.items():
            plain(ws, rr, colx, f'=IF({key}=0,"",{v})', fm).border = Border()
    last = h + n_lines
    lined(ws, f'A{h + 1}:K{last}', f'$M{h + 1}>0')
    ws.column_dimensions['M'].hidden = True
    plain(ws, 4, 'H', '="共 "&COUNT(dz_key)&" 行"&IF(COUNT(dz_key)>300,"（超过 300 行，只列了前 300 行，起止日期分开对）","")')
    ws.merge_cells('H4:K4')
    cf_bad(ws, 'H4', 'COUNT(dz_key)>300')
    helper(ws, 2, 'N', f'={h}+MAX(1,MIN(300,COUNT(dz_key)))', INT)
    ws.column_dimensions['N'].hidden = True
    PRINT[DZD] = f"'{DZD}'!$A$1:INDEX('{DZD}'!$K$1:$K${last},'{DZD}'!$N$2)"
    ws.freeze_panes = 'A13'
    landscape(ws)
    ROWS['dzd'] = dict(info=5, list0=h + 1)


# ===================================================================================== 应付账款
def build_yfk(ws, r):
    last_col = 'J'
    title(ws, '="应付账款（按供应商；"&选年&"年"&选月&"月末）"', last_col)
    note(ws, '每个有往来的单位一行：年初余额＋本年应付－本年付款＝月末余额（负数＝预付，例如油卡里的钱、预交的保费）。应付＝自动记的成本（运输统计的油费、电费、'
             '过路费、提成、装卸、信息费、外协运费，车辆表的保险、GPS、底薪、其他、融资利息，开账以后买车的原值）＋【费用登记】；付款＝【资金台帐】付供应商款。'
             '「单位没对上」＝名称不在【供应商】表的（改对就好）。', last_col, height=48)
    period_line(ws, 3, last_col)
    G = lambda key: (lambda i, x: f'INDEX(gd_{key},{i})')
    tname = ','.join(f'"{t}"' for t in GY_TYPES)
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '单位', 16, None, G('name')),
            ('C', '类型', 10, None, lambda i, x: f'IF(INDEX(gd_type_i,{i})=0,"",CHOOSE(INDEX(gd_type_i,{i}),{tname}))'),
            ('D', '年初余额', 14, MONEY, G('balA')), ('E', '本年应付', 14, MONEY, G('yrAcc')), ('F', '本年付款', 14, MONEY, G('yrPay')),
            ('G', '月末余额\n（负数＝预付）', 15, MONEY, G('balM')), ('H', '本月应付', 13, MONEY, G('mAcc')),
            ('I', '本月付款', 13, MONEY, G('mPay')),
            ('J', '最近付款', 12, DATE, lambda i, x: f'IF(INDEX(gd_last,{i})=0,"",INDEX(gd_last,{i}))')]
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', f'="共 "&MAX(gd_k)&" 个单位；月末应付 "&{money_text("SUMIF(gd_balM,"+chr(34)+">0"+chr(34)+")")}'
                      f'&"，预付 "&{money_text("-SUMIF(gd_balM,"+chr(34)+"<0"+chr(34)+")")}').font = F_PLAIN
    ws['A4'].border = Border()
    last = listing(ws, 5, N_GY + 1, 'gd_k', cols, 'L', height=36, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    total(ws, 6, 'C')
    for colx, key in (('D', 'balA'), ('E', 'yrAcc'), ('F', 'yrPay'), ('G', 'balM'), ('H', 'mAcc'), ('I', 'mPay')):
        total(ws, 6, colx, f'=SUM(gd_{key})', MONEY)
    total(ws, 6, 'J')
    ws.freeze_panes = 'C7'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, 'M', 6, 'gd_k', last_col, last)
    ROWS['yfk'] = dict(list0=7, tot=6)


# ===================================================================================== 资金汇总
def build_zb(ws, r):
    last_col = 'J'
    title(ws, '="资金汇总（"&选年&"年"&选月&"月）"', last_col)
    note(ws, '① 每个账户：年初余额＋本年收入－本年支出＋转入－转出＝月末余额（内部转账不算收入支出）。② 按收支类别。③ 每个月所有账户合起来。', last_col,
         height=30)
    period_line(ws, 3, last_col)
    widths(ws, {'A': 16, 'B': 9, 'C': 14, 'D': 14, 'E': 14, 'F': 13, 'G': 13, 'H': 14, 'I': 13, 'J': 13})
    zj = r.zj
    section(ws, 5, '① 账户')
    heads(ws, 6, 'A', ['账户', '类型', '年初余额', '本年收入', '本年支出', '本年转入', '本年转出', '月末余额', '本月收入', '本月支出'], height=30)
    yr = f'{zj("ym")},">="&年初序,{zj("ym")},"<="&本月序'
    mo = f'{zj("ym")},本月序'
    a0 = 7
    for j in range(1, N_ACC + 1):
        rr = a0 + j - 1
        name = f'INDEX({r.acc("name")},{j})&""'
        plain(ws, rr, 'A', f'={name}')
        plain(ws, rr, 'B', f'=IF(A{rr}="","",INDEX({r.acc("type")},{j})&"")')
        bal = lambda d: (f'N(INDEX({r.acc("open")},{j}))+SUMIFS({zj("net")},{zj("acct_i")},{j},{zj("ym")},"<="&{d})'
                         f'-SUMIFS({zj("net")},{zj("peer_i")},{j},{zj("ym")},"<="&{d})')
        io = lambda per, sign: (f'{"" if sign == ">0" else "-"}SUMIFS({zj("net")},{zj("acct_i")},{j},{zj("cls")},"<>8",'
                                f'{zj("net")},"{sign}",{per})')
        tin = (f'SUMIFS({zj("net")},{zj("acct_i")},{j},{zj("cls")},8,{zj("net")},">0",{yr})'
               f'-SUMIFS({zj("net")},{zj("peer_i")},{j},{zj("cls")},8,{zj("net")},"<0",{yr})')
        tout = (f'-SUMIFS({zj("net")},{zj("acct_i")},{j},{zj("cls")},8,{zj("net")},"<0",{yr})'
                f'+SUMIFS({zj("net")},{zj("peer_i")},{j},{zj("cls")},8,{zj("net")},">0",{yr})')
        vals = [('C', bal('年初点')), ('D', io(yr, '>0')), ('E', io(yr, '<0')), ('F', tin), ('G', tout), ('H', bal('本月序')),
                ('I', io(mo, '>0')), ('J', io(mo, '<0'))]
        for colx, v in vals:
            plain(ws, rr, colx, f'=IF(A{rr}="","",ROUND({v},2))', MONEY)
    at = a0 + N_ACC
    total(ws, at, 'A', '合计')
    total(ws, at, 'B')
    for colx in 'CDEFGHIJ':
        total(ws, at, colx, f'=SUM({colx}{a0}:{colx}{at - 1})', MONEY)
    # ② 收支类别
    top = at + 2
    section(ws, top, '② 按收支类别')
    heads(ws, top + 1, 'A', ['收支类别', '类型', '本月收入', '本月支出', '本年收入', '本年支出', '本年净额', '本年笔数'], height=30)
    c0 = top + 2
    for k in range(0, N_CAT + 1):
        rr = c0 + k
        if k == 0:
            plain(ws, rr, 'A', '（没选类别／类别不对）')
        else:
            plain(ws, rr, 'A', f'=INDEX({r.cat("name")},{k})&""')
        plain(ws, rr, 'B', '' if k == 0 else f'=IF(A{rr}="","",INDEX({r.cat("type")},{k})&"")')
        s_ = lambda per, sign: f'SUMIFS({zj("net")},{zj("cat_i")},{k},{zj("net")},"{sign}",{per})'
        vals = [('C', s_(mo, '>0')), ('D', f'-{s_(mo, "<0")}'), ('E', s_(yr, '>0')), ('F', f'-{s_(yr, "<0")}'),
                ('G', f'SUMIFS({zj("net")},{zj("cat_i")},{k},{yr})'), ('H', f'COUNTIFS({zj("cat_i")},{k},{zj("ok")},1,{yr})')]
        for colx, v in vals:
            plain(ws, rr, colx, f'=IF(A{rr}="","",{v})', INT if colx == 'H' else MONEY)
    ct_ = c0 + N_CAT + 1
    total(ws, ct_, 'A', '合计')
    total(ws, ct_, 'B')
    for colx in 'CDEFGH':
        total(ws, ct_, colx, f'=SUM({colx}{c0}:{colx}{ct_ - 1})', INT if colx == 'H' else MONEY)
    # ③ 按月
    top = ct_ + 2
    section(ws, top, '③ 每个月（所有账户，不含内部转账）')
    heads(ws, top + 1, 'A', ['月份', '', '收入', '支出', '净额', '月末余额'], height=24)
    m0 = top + 2
    for m in range(1, 13):
        rr = m0 + m - 1
        x = f'(年初序+{m - 1})'
        plain(ws, rr, 'A', f'{m}月')
        inc = f'SUMIFS({zj("net")},{zj("cls")},"<>8",{zj("net")},">0",{zj("ym")},{x})'
        out = f'-SUMIFS({zj("net")},{zj("cls")},"<>8",{zj("net")},"<0",{zj("ym")},{x})'
        bal = (f'SUM({r.acc("open")})+SUMIFS({zj("net")},{zj("ym")},"<="&{x})-SUMIFS({zj("net")},{zj("cls")},8,{zj("ym")},"<="&{x})')
        for colx, v in (('C', inc), ('D', out), ('E', f'C{rr}-D{rr}'), ('F', bal)):
            plain(ws, rr, colx, f'=IF({m}>选月,"",{v})', MONEY)
    ROWS['zb'] = dict(a0=a0, at=at, c0=c0, ct=ct_, m0=m0)
    ws.freeze_panes = 'B7'
    ws.print_area = f'A1:J{m0 + 11}'
    landscape(ws)


# ===================================================================================== 首页
ENTRY_TIPS = [('基础资料（结算单位）', JC, UNc['tip'], UN0, UN0 + len(UNIT_ITEMS) - 1), ('基础资料（货物）', JC, HWc['tip'], HW0, HW1),
              ('基础资料（账户）', JC, ACCc['tip'], ACC0, ACC1), ('基础资料（能源价格）', JC, EPc['tip'], EP0, EP1),
              ('基础资料（收支类别）', JC, CATc['tip'], CAT0, CAT1), ('线路', XL, XLc['tip'], R0, XL1), ('运价调整', YJ, YJc['tip'], R0, YJ1),
              ('车辆', CL, CLc['tip'], R0, CL1), ('运输统计', YS, YSc['tip'], R0, YS1), ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1),
              ('费用登记', FY, FYc['tip'], R0, FY1), ('客户', KH, KHc['tip'], R0, KH1), ('供应商', GY, GYc['tip'], R0, GY1)]


def build_home(ws, r):
    title(ws, '=公司名&" · 首页"', 'H', height=30)
    note(ws, '黄格选年份、月份（空着＝录入本【基础资料】截止日期那个月，那里也空着＝今天）：本月＝那个月，本年＝1 月到那个月，余额算到那个月底。'
             '天天记的都在录入本：运输统计（一天一条线路一种运力一行）、资金台帐（每一笔钱）、费用登记（欠着的费用），车辆、线路在录入本设好。'
             '两本放同一个文件夹，先打开录入本，再打开这本、点「更新链接」（「启用内容」）。点名字可以跳过去。', 'H', height=48)
    no_link = '"✘ 录入本没连上：两本放同一个文件夹，先打开录入本，再点「更新链接」"'
    c_ = ws.cell(3, 1, f'=IFERROR(IF(开账日期>0,"✔ 录入本已连上（开账日期："&TEXT(开账日期,"yyyy年m月d日")&"）",{no_link}),{no_link})')
    c_.font = F_SECTION
    ws.merge_cells('A3:H3')
    cf_bad(ws, 'A3', 'LEFT($A$3,1)="✘"')
    plain(ws, 4, 'A', '年份（空＝截止日期那年）').font = F_TOTAL
    plain(ws, 4, 'C', '月份（空＝截止日期那月）').font = F_TOTAL
    ws.merge_cells('E4:H4')
    plain(ws, 4, 'E', '="看："&期间').font = F_SECTION
    widths(ws, {'A': 30, 'B': 16, 'C': 30, 'D': 16, 'E': 3, 'F': 30, 'G': 16, 'H': 12})
    ws.freeze_panes = 'A5'
    rr = 6
    section(ws, rr, '① 经营（本月、本年）')
    heads(ws, rr + 1, 'A', ['项目', '本月', '本年'])
    left = [('趟数', 'trips', INT, SY), ('吨数', 'tons', QTY, TJ), ('公里', 'km', NUM1, TJ), ('营业收入', 'inc', MONEY, SY),
            ('变动成本', 'var', MONEY, SY), ('边际贡献', 'cm', MONEY, SY), ('车辆固定成本', 'fix', MONEY, SY), ('期间费用', 'per', MONEY, SY),
            ('净利润', 'np', MONEY, SY), ('每趟边际贡献', ('cm', 'trips'), MONEY, LY), ('每趟净利润', ('np', 'trips'), MONEY, LY),
            ('燃油车每公里油费', ('ecost1', 'km1'), NUM2, DB), ('电动车每公里电费', ('ecost2', 'km2'), NUM2, DB)]
    for i, (label, key, fm, sh) in enumerate(left):
        x = rr + 2 + i
        c_ = plain(ws, x, 'A', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        for colx, w in (('B', 'M'), ('C', 'Y')):
            v = md_m(key, w) if isinstance(key, str) else div(md_m(key[0], w), md_m(key[1], w))
            plain(ws, x, colx, '=' + v, fm)
    ROWS['home_left'] = rr + 2
    section(ws, rr, '② 月末余额', 'F')
    heads(ws, rr + 1, 'F', ['项目', '金额'])
    zc = ROWS['zc']
    right = [('资金余额（所有账户）', f"='{ZC}'!B{zc['货币资金']}", ZB), ('应收账款', f"='{ZC}'!B{zc['应收账款']}", YSK),
             ('其中逾期', '=SUM(kd_u0)', YSK), ('预付账款（油卡、预交保费…）', f"='{ZC}'!B{zc['预付账款（油卡、预交保费…）']}", YFK),
             ('应付账款', f"='{ZC}'!F{zc['应付账款']}", YFK), ('应付职工薪酬', f"='{ZC}'!F{zc['应付职工薪酬（司机工资等）']}", YFK),
             ('借款', f"='{ZC}'!F{zc['借款']}", ZC), ('长期应付款（融资租赁）', f"='{ZC}'!F{zc['长期应付款（融资租赁）']}", ZC),
             ('车辆净值', f"='{ZC}'!B{zc['固定资产净值']}", CB), ('资产负债表核对（应该是 0）', f"='{ZC}'!F{zc['核对']}", ZC)]
    for i, (label, f, sh) in enumerate(right):
        x = rr + 2 + i
        c_ = plain(ws, x, 'F', f'=HYPERLINK("#\'{sh}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, x, 'G', f, MONEY)
    chk = rr + 2 + len(right) - 1
    cf_bad(ws, f'G{chk}', f'ABS(N(G{chk}))>0.005')
    ROWS['home_right'] = rr + 2
    rr = rr + 2 + max(len(left), len(right)) + 1
    section(ws, rr, '③ 线路')
    heads(ws, rr + 1, 'A', ['项目', '本月', '本年'])
    prof = lambda w: f'(lr_rv{w}-lr_vr{w}-lr_fa{w}-lr_oa{w})'
    lines = [('有运输的线路（条）', 'SUM(lr_actM)', 'SUM(lr_actY)', INT),
             ('亏损的线路（条）', f'SUMPRODUCT((lr_actM=1)*({prof("M")}<-0.005))', f'SUMPRODUCT((lr_actY=1)*({prof("Y")}<-0.005))', INT),
             ('亏损线路的利润合计', f'SUMPRODUCT((lr_actM=1)*({prof("M")}<-0.005)*{prof("M")})',
              f'SUMPRODUCT((lr_actY=1)*({prof("Y")}<-0.005)*{prof("Y")})', MONEY),
             ('旺季标准测算每趟亏的（线路×运力）', 'SUMPRODUCT((ld_listS=1)*(ld_ptrip<-0.005))', '""', INT)]
    for i, (label, fm_, fy_, fm) in enumerate(lines):
        x = rr + 2 + i
        c_ = plain(ws, x, 'A', f'=HYPERLINK("#\'{LY if i < 3 else BB}\'!A1","{label}")')
        c_.font = F_LINK
        plain(ws, x, 'B', '=' + fm_, fm)
        plain(ws, x, 'C', '=' + fy_, fm)
    ROWS['home_route'] = rr + 2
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
    rr = max(rr + 2 + len(lines), rr + 2 + len(ENTRY_TIPS)) + 1
    section(ws, rr, '⑤ 资金账户（月末余额）')
    heads(ws, rr + 1, 'A', ['账户', '余额', '类型'])
    a0 = ROWS['zb']['a0']
    ROWS['home_acc'] = rr + 2
    for j in range(N_ACC):
        x = rr + 2 + j
        plain(ws, x, 'A', f"='{ZB}'!A{a0 + j}&\"\"").border = Border()
        plain(ws, x, 'B', f"=IF(A{x}=\"\",\"\",'{ZB}'!H{a0 + j})", MONEY).border = Border()
        plain(ws, x, 'C', f"=IF(A{x}=\"\",\"\",'{ZB}'!B{a0 + j})").border = Border()
    lined(ws, f'A{rr + 2}:C{rr + 1 + N_ACC}', f'$A{rr + 2}<>""')
    section(ws, rr, '⑥ 报表目录（点名字跳过去）', 'F')
    for i, n in enumerate(VISIBLE[1:]):
        c_ = plain(ws, rr + 1 + i, 'F', f'=HYPERLINK("#\'{n}\'!A1","{n}")')
        c_.font = F_LINK
    end = max(rr + 1 + N_ACC, rr + len(VISIBLE))
    ws.print_area = f'A1:H{end}'
    landscape(ws)
