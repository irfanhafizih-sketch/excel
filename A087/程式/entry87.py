"""Build A087-1_录入本.xlsx (entry book) for four trading companies working four business lines (家纺、非主营、家具、窗帘):
使用说明, 基础资料 (settings, 业务线, 公司, 平台, 店铺, 业务类型, 资金账户, 收支类别, 共同费用分摊比例, 客户归并), 往来单位,
订单明细 (the four 业务台账 in one sheet: one product a row, accrued costs on the row), 费用登记 (costs known later / estimates /
staff reimbursements), 资金流水 (every account and business line mixed; real money once), 资金分配 (one money row split over
orders and business lines), 期初余额, 销项发票, 进项发票. The report book (A087-2) adds everything up."""
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout87 import *
from presets87 import *

DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
RATE = '0.00%;[Red]-0.00%;"-"'
TEXT = '@'
FILL_CALC = fill('FFE2EFDA')             # formula by default, can be typed over
FILL_FIXED = fill('FFEDEDED')
K = KIND
OPEN_DATE_DEFAULT = (2026, 11, 1)


def q(sheet):
    return f"'{sheet}'!"


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def nonnum(x):
    return f'AND({x}<>"",NOT(ISNUMBER({x})))'


def inlist(x, items):
    return f'ISNUMBER(MATCH({x},{{{",".join(chr(34) + t + chr(34) for t in items)}}},0))'


def code_of(x, items):
    """1-based position of x in a literal list, 0 when blank or not there"""
    return f'IF({x}="",0,IFERROR(MATCH({x},{{{",".join(chr(34) + t + chr(34) for t in items)}}},0),0))'


def unit_of(li):
    """业务线码 1..5 → 核算单位码 1..4; 0 → 5 (待分配)"""
    return f'IF({li}=0,5,CHOOSE({li},1,1,2,3,4))'


MSGS = ['']          # code 0 = no message; filled while building, written to the hidden 提示文字 sheet
ENTRY_PRINT = {}     # sheet -> print area ending at the last row filled in (a formula; written after saving)


def code(msg):
    if msg not in MSGS:
        MSGS.append(msg)
    return MSGS.index(msg)


def codechain(pairs, empty_if=None):
    """nested IF that returns a message number; the text is looked up in 提示 (keeps the big sheets small)."""
    f = '0'
    for cond, msg in reversed(pairs):
        f = f'IF({cond},{code(msg)},{f})'
    look = f'INDEX(提示,1+{f})&""'
    return f'=IF({empty_if},"",{look})' if empty_if else '=' + look


def tip_rules(ws, colref, r0, r1):
    """red = something to fix; orange = 注意 (look at it); gray text = information (starts with （)."""
    a = f'${colref}{r0}'
    cf_bad(ws, f'{colref}{r0}:{colref}{r1}', f'AND({a}<>"",LEFT({a},2)<>"注意",LEFT({a},1)<>"（")')
    cf_remind(ws, f'{colref}{r0}:{colref}{r1}', f'LEFT({a},2)="注意"')


def err_flag(tipref):
    return f'=IF(AND({tipref}<>"",LEFT({tipref},2)<>"注意",LEFT({tipref},1)<>"（"),1,0)'


DV_MSG = '不在清单里：先到【基础资料】【往来单位】加上，不然报表找不到它'


def dv(ws, formula1, sqref, warn=False, msg=DV_MSG):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = True
    if warn:
        d.errorStyle = 'warning'
        d.error = msg
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def list_sheet(ws, spec, cmap, inputs_, hidden, r1, title_text, note_text, widths_, freeze, tab, note_h=60, hdr_h=40, fmts=None,
               calc=()):
    """title, note, header row 3 (hidden helper headers gray), input cells; returns the last visible column letter"""
    ws.sheet_properties.tabColor = tab
    vis = [k for k, _ in spec if k not in hidden]
    last = cmap[vis[-1]]
    title(ws, title_text, last)
    note(ws, note_text, last, height=note_h)
    ws.freeze_panes = freeze
    for k, h in spec:
        head(ws, 3, cmap[k], h, helper=k in hidden)
    ws.row_dimensions[3].height = hdr_h
    widths(ws, {cmap[k]: w for k, w in widths_.items()})
    fmts = fmts or {}
    for k in inputs_:
        if k in calc:
            continue
        for r in range(R0, r1 + 1):
            inp(ws, r, cmap[k], None, fmts.get(k))
    return last


def calc_cell(ws, r, c, f, fmt=None):
    """a cell that starts with a formula but may be typed over (light green)"""
    cell = ws.cell(r, CI(c), f)
    cell.font, cell.fill, cell.border = F_INPUT, FILL_CALC, BORDER
    if fmt:
        cell.number_format = fmt
    return cell


def put(ws, r, cmap, f, hidden, fmts=None):
    fmts = fmts or {}
    for k, v in f.items():
        if k in hidden:
            helper(ws, r, cmap[k], v, fmts.get(k, INT))
        else:
            auto(ws, r, cmap[k], v, fmts.get(k))


def finish(ws, cmap, hidden, tipcol, r1, last):
    tip_rules(ws, tipcol, R0, r1)
    for k in hidden:
        ws.column_dimensions[cmap[k]].hidden = True
    ws.auto_filter.ref = f'A3:{last}{r1}'


def print_to_last(ws, used, hc, last, r1):
    """print the header and the rows filled in so far (not the thousands of empty input rows); used = columns that mark a row in use"""
    t = ws.title
    filled = '&'.join(f'${c}${R0}:${c}${r1}' for c in used)
    helper(ws, 2, hc, f'=MAX({R0},SUMPRODUCT(MAX((LEN({filled})>0)*ROW(${used[0]}${R0}:${used[0]}${r1}))))', INT)
    ENTRY_PRINT[t] = f"'{t}'!$A$3:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!${hc}$2)"
    ws.print_title_rows = '3:3'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def rng(sh, c, r0, r1):
    return f'{q(sh)}${c}${r0}:${c}${r1}'


def dd(k):
    return rng(DD, DDc[k], R0, DD1)


def fy(k):
    return rng(FY, FYc[k], R0, FY1)


def zj(k):
    return rng(ZJ, ZJc[k], R0, ZJ1)


def fp(k):
    return rng(FP, FPc[k], R0, FP1)


def qc(k):
    return rng(QC, QCc[k], R0, QC1)


def datechecks(d, label, before_msg):
    """date typed (a number), and not before 开账"""
    return [(f'NOT(ISNUMBER({d}))', f'{label}没填或不是日期'),
            (f'INT({d})<开账日', before_msg)]


def order_key(no):
    """first line (1-based) of this 订单号 in 订单明细, 0 when blank or not there"""
    return f'IF({tr(no)}="",0,IFERROR(MATCH({esc(tr(no))},订单号,0),0))'


def line_given(x, n=5):
    """业务线码 typed in a cell (1..4 业务线, 5 共同 when n = 5), 0 when blank or wrong"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({tr(x)},{"业务线5" if n == 5 else "业务线4"},0),0))'


def month_base(m, d):
    """归属月份 (any day of that month; blank = the date d) → the first day of that month, or d"""
    return f'IF(ISNUMBER({m}),DATE(YEAR({m}),MONTH({m}),1),{d})'


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    import guide87
    guide87.entry_guide(s[GD])
    _jc(s[JC])
    _dw(s[DW])
    _dd(s[DD])
    _fy(s[FY])
    _zj(s[ZJ])
    _fp(s[FP])
    _qc(s[QC])
    _inv(s[XP], 'xp')
    _inv(s[JP], 'jp')
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    assert len(MSGS) < 600, len(MSGS)
    j = lambda c, r0, r1: rng(JC, c, r0, r1)
    names = {'提示': f"{q(MSG)}$A$2:$A$600",
             '开账日': f"{q(JC)}${JCh['open']}$5", '税费口径码': f"{q(JC)}${JCh['open']}$6", '逾期天数': f"{q(JC)}${JCh['open']}$7",
             '结账日': f"{q(JC)}${JCh['open']}$8", '最后日': f"{q(JC)}${JCh['open']}$9",
             '业务线4': j(BLc['name'], BL0, BL0 + 3), '业务线5': j(BLc['name'], BL0, BL1), '业务线税率': j(BLc['taxr'], BL0, BL0 + 3),
             '公司': j(CPc['name'], CP0, CP1),
             '平台': j(PFc['name'], PF0, PF1), '平台扣费率': j(PFh['rate_u'], PF0, PF1),
             '店铺': j(SHc['name'], SH0, SH1), '店铺平台序': j(SHh['plat_i'], SH0, SH1), '店铺业务线码': j(SHh['line_i'], SH0, SH1),
             '店铺扣费率': j(SHh['rate_u'], SH0, SH1), '店铺扣点率': j(SHh['ic_u'], SH0, SH1),
             '业务类型': j(BTc['name'], BT0, BT1), '业务类型口径码': j(BTh['mode_i'], BT0, BT1),
             '过单费率': j(BTh['frate_u'], BT0, BT1), '算税费': j(BTh['tax_u'], BT0, BT1),
             '账户': j(ACc['name'], AC0, AC1), '账户期初': j(ACc['open'], AC0, AC1), '账户单位码': j(ACh['unit_i'], AC0, AC1),
             '账户类型码': j(ACh['type_i'], AC0, AC1),
             '类别': j(LBc['name'], LB0, LB1), '类别码': j(LBh['kind'], LB0, LB1), '类别项目码': j(LBh['item_i'], LB0, LB1),
             '客户别名': j(KAc['alias'], KA0, KA1), '客户归并': j(KAc['name'], KA0, KA1),
             '单位': rng(DW, DWc['name'], R0, DW1), '单位类型码': rng(DW, DWc['type_i'], R0, DW1),
             '单位业务线码': rng(DW, DWc['line_i'], R0, DW1),
             '订单号': dd('no'), '订单业务线码': dd('line_i'), '订单确认日': dd('date_u'), '订单单位码': dd('unit_i')}

    def compact(sh, c, kc, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,MAX({q(sh)}${kc}${r0}:${kc}${r1})),1)'

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_业务线4': j(BLc['name'], BL0, BL0 + 3), 'L_业务线5': j(BLc['name'], BL0, BL1),
                  'L_公司': compact(JC, CPh['dd'], CPh['k'], CP0, CP1), 'L_平台': dyn(JC, PFc['name'], PF0, PF1),
                  'L_店铺': compact(JC, SHh['dd'], SHh['k'], SH0, SH1), 'L_业务类型': dyn(JC, BTc['name'], BT0, BT1),
                  'L_账户': compact(JC, ACh['dd'], ACh['k'], AC0, AC1), 'L_类别': compact(JC, LBh['dd'], LBh['k'], LB0, LB1),
                  'L_单位': compact(DW, DWc['dd'], DWc['k'], R0, DW1)})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', JC_LAST)
    note(ws, '淡黄格手填、灰格自动。①先填开账日期（从这一天开始用这套帐），再把每个资金账户开账那天的余额填进⑦「期初余额」，'
             '开账那天各业务线没收的、没付的、往来、借款在【期初余额】填。②业务线固定四条＋共同（办公室），填负责人和订单暂估税费的比例。'
             '④⑤平台、店铺：订单明细的「平台费」「内部扣点」按这里的比例自动带（店铺的「所属业务线」＝这个店是哪条业务线开的，'
             '别的业务线用它卖要给它扣点）。⑥业务类型：收入口径「净额」的（他方过单），收入只算金额－货物成本。'
             '⑦账户的「所属单位」＝这个账户原来记在哪本流水账（家纺非主营、家具、窗帘、办公室）。⑧收支类别给【资金流水】【费用登记】用，'
             '「类型」决定怎么记。⑨办公室的共同费用按这里的比例分给四条业务线（新比例从哪个月起用就加一行）。'
             '⑩同一个客户在订单里有不同写法的，在这里归并成一个名称（客户分析按归并后的算）。', JC_LAST, height=96)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 44, 'B': 22, 'C': 2, 'D': 9, 'E': 11, 'F': 10, 'G': 10, 'H': 30, 'I': 2, 'J': 9, 'K': 26, 'L': 22, 'M': 14,
                'N': 2, 'O': 11, 'P': 9, 'Q': 30, 'R': 18, 'S': 2, 'T': 16, 'U': 10, 'V': 9, 'W': 9, 'X': 9, 'Y': 9, 'Z': 30, 'AA': 18,
                'AB': 2, 'AC': 12, 'AD': 9, 'AE': 8, 'AF': 7, 'AG': 30, 'AH': 18, 'AI': 2, 'AJ': 22, 'AK': 7, 'AL': 11, 'AM': 11,
                'AN': 13, 'AO': 16, 'AP': 18, 'AQ': 14, 'AR': 22, 'AS': 2, 'AT': 16, 'AU': 9, 'AV': 12, 'AW': 30, 'AX': 22, 'AY': 2,
                'AZ': 11, 'BA': 8, 'BB': 8, 'BC': 8, 'BD': 8, 'BE': 8, 'BF': 24, 'BG': 18, 'BH': 2, 'BI': 24, 'BJ': 24, 'BK': 18})
    for c, t in (('A', '① 设置'), (BLc['name'], '② 业务线'), (CPc['name'], '③ 公司'), (PFc['name'], '④ 平台'), (SHc['name'], '⑤ 店铺'),
                 (BTc['name'], '⑥ 业务类型'), (ACc['name'], '⑦ 资金账户'), (LBc['name'], '⑧ 收支类别（资金流水、费用登记用）'),
                 (FTc['month'], '⑨ 共同费用分摊比例'), (KAc['alias'], '⑩ 客户归并')):
        section(ws, 3, t, c)
    # ① 设置
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k in ('open', 'closed'):
            c.number_format = DATE_CN
        elif k == 'overdue':
            c.number_format = '0"天"'
        ws.row_dimensions[row].height = 30
    ws[f'B{SET["name"]}'] = COMPANY
    import datetime as _dt
    ws[f'B{SET["open"]}'] = _dt.date(*OPEN_DATE_DEFAULT)
    dv(ws, ','.join(TAXMODES), f'B{SET["taxmode"]}')
    b = lambda k: f'$B${SET[k]}'
    h = JCh['open']
    helper(ws, 4, h, '开账日/口径/逾期/结账/最后日')
    helper(ws, 5, h, f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE({OPEN_DATE_DEFAULT[0]},{OPEN_DATE_DEFAULT[1]},{OPEN_DATE_DEFAULT[2]}))',
           DATE)
    helper(ws, 6, h, f'=IF({tr(b("taxmode"))}="实缴",2,1)', INT)
    helper(ws, 7, h, f'=IF(ISNUMBER({b("overdue")}),{b("overdue")},90)', INT)
    helper(ws, 8, h, f'=IF(ISNUMBER({b("closed")}),EOMONTH({b("closed")},0),0)', DATE)
    helper(ws, 9, h, f'=MAX({h}5,MAX({dd("date_u")}),MAX({zj("date_u")}),MAX({fy("date_u")}))', DATE)
    ws.column_dimensions[h].hidden = True
    tipc = 'C'
    # ② 业务线 (rows 5..8 + row 9 共同)
    heads(ws, 4, BLc['name'], ['业务线', '核算单位', '负责人', '税费估算率（订单暂估）', '说明'], height=36)
    for i in range(BL0, BL1 + 1):
        if i < BL1:
            name, boss, rate, note_ = LINE_PRESET[i - BL0]
            unit = UNITS[UNIT_OF_LINE[i - BL0 + 1] - 1]
        else:
            name, boss, rate, note_, unit = COMMON, None, None, '办公室的共同费用、共同收入：按⑨的比例分给四条业务线', '办公室'
        for k, v in (('name', name), ('unit', unit)):
            c = ws.cell(i, CI(BLc[k]), v)
            c.font, c.fill, c.border = F_AUTO, FILL_FIXED, BORDER
        inp(ws, i, BLc['boss'], boss)
        if i < BL1:
            inp(ws, i, BLc['taxr'], rate, RATE)
        else:
            auto(ws, i, BLc['taxr'])
        inp(ws, i, BLc['note'], note_).alignment = A_WRAP
    # ③ 公司
    heads(ws, 4, CPc['name'], ['简称', '全称', '经营业务线', '备注'], height=36)
    for i in range(CP0, CP1 + 1):
        pre = COMPANIES[i - CP0] if i - CP0 < len(COMPANIES) else (None,) * 3
        for k, v in zip(['name', 'full', 'lines'], pre):
            inp(ws, i, CPc[k], v)
        inp(ws, i, CPc['note'])
        n = f'{CPc["name"]}{i}'
        prev = lambda kk: '0' if i == CP0 else f'{kk}{i - 1}'
        helper(ws, i, CPh['k'], f'={prev(CPh["k"])}+IF({tr(n)}<>"",1,0)', INT)
        helper(ws, i, CPh['dd'], f'=IFERROR(INDEX(${CPc["name"]}${CP0}:${CPc["name"]}${CP1},MATCH({i - CP0 + 1},${CPh["k"]}${CP0}:${CPh["k"]}${CP1},0))&"","")')
    # ④ 平台
    heads(ws, 4, PFc['name'], ['平台', '回款时扣的比例', '说明', '提示'], height=36)
    for i in range(PF0, PF1 + 1):
        pre = PLATFORMS[i - PF0] if i - PF0 < len(PLATFORMS) else (None,) * 3
        inp(ws, i, PFc['name'], pre[0])
        inp(ws, i, PFc['rate'], pre[1], RATE)
        inp(ws, i, PFc['note'], pre[2]).alignment = A_WRAP
        a = f'{PFc["name"]}{i}'
        helper(ws, i, PFh['rate_u'], f'=N({PFc["rate"]}{i})', RATE)
        auto(ws, i, PFc['tip'], codechain([
            (f'COUNTIF(${PFc["name"]}${PF0}:${PFc["name"]}${PF1},{esc(a)})>1', '平台重复（只认第一个）'),
            (nonnum(f'{PFc["rate"]}{i}'), '比例要填数字（5%）'),
        ], empty_if=f'{tr(a)}=""'))
    tip_rules(ws, PFc['tip'], PF0, PF1)
    # ⑤ 店铺
    heads(ws, 4, SHc['name'], ['店铺', '平台', '开店公司', '所属业务线', '平台扣费率（空＝平台的）', '内部扣点率（别的业务线用这个店）',
                               '备注', '提示'], height=48)
    for i in range(SH0, SH1 + 1):
        pre = SHOPS[i - SH0] if i - SH0 < len(SHOPS) else (None,) * 7
        for k, v in zip(['name', 'plat', 'comp', 'line', 'rate', 'ic', 'note'], pre):
            inp(ws, i, SHc[k], v, RATE if k in ('rate', 'ic') else None)
        ws.cell(i, CI(SHc['note'])).alignment = A_WRAP
        c = lambda k: f'{SHc[k]}{i}'
        a = c('name')
        helper(ws, i, SHh['plat_i'], '=' + idx(c('plat'), '平台'), INT)
        helper(ws, i, SHh['line_i'], '=' + line_given(c('line'), 4), INT)
        helper(ws, i, SHh['rate_u'], f'=IF(ISNUMBER({c("rate")}),{c("rate")},IF({SHh["plat_i"]}{i}>0,INDEX(平台扣费率,{SHh["plat_i"]}{i}),0))',
               RATE)
        helper(ws, i, SHh['ic_u'], f'=N({c("ic")})', RATE)
        prev = lambda kk: '0' if i == SH0 else f'{kk}{i - 1}'
        helper(ws, i, SHh['k'], f'={prev(SHh["k"])}+IF({tr(a)}<>"",1,0)', INT)
        helper(ws, i, SHh['dd'], f'=IFERROR(INDEX(${SHc["name"]}${SH0}:${SHc["name"]}${SH1},MATCH({i - SH0 + 1},${SHh["k"]}${SH0}:${SHh["k"]}${SH1},0))&"","")')
        auto(ws, i, SHc['tip'], codechain([
            (f'COUNTIF(${SHc["name"]}${SH0}:${SHc["name"]}${SH1},{esc(a)})>1', '店铺重复（只认第一个）'),
            (f'AND({tr(c("plat"))}<>"",{SHh["plat_i"]}{i}=0)', '平台不在④平台表'),
            (f'AND({tr(c("line"))}<>"",{SHh["line_i"]}{i}=0)', '所属业务线只能填 家纺、非主营、家具、窗帘'),
            (f'OR({nonnum(c("rate"))},{nonnum(c("ic"))})', '比例要填数字'),
            (f'AND(N({c("ic")})<>0,{SHh["line_i"]}{i}=0)', '有内部扣点率，要填所属业务线（扣点给谁）'),
            (f'{tr(c("plat"))}=""', '注意：没选平台（平台扣费按 0）'),
        ], empty_if=f'{tr(a)}=""'))
    tip_rules(ws, SHc['tip'], SH0, SH1)
    dv(ws, '=L_平台', f'{SHc["plat"]}{SH0}:{SHc["plat"]}{SH1}', warn=True)
    dv(ws, '=L_公司', f'{SHc["comp"]}{SH0}:{SHc["comp"]}{SH1}', warn=True)
    dv(ws, '=L_业务线4', f'{SHc["line"]}{SH0}:{SHc["line"]}{SH1}')
    # ⑥ 业务类型
    heads(ws, 4, BTc['name'], ['业务类型', '收入口径（全额／净额）', '过单费率', '算税费（是／否）', '说明', '提示'], height=48)
    for i in range(BT0, BT1 + 1):
        pre = BTYPES[i - BT0] if i - BT0 < len(BTYPES) else (None,) * 5
        for k, v in zip(['name', 'mode', 'frate', 'tax', 'note'], pre):
            inp(ws, i, BTc[k], v, RATE if k == 'frate' else None)
        ws.cell(i, CI(BTc['note'])).alignment = A_WRAP
        c = lambda k: f'{BTc[k]}{i}'
        a = c('name')
        helper(ws, i, BTh['mode_i'], f'=IF({tr(c("mode"))}="净额",2,1)', INT)
        helper(ws, i, BTh['frate_u'], f'=N({c("frate")})', RATE)
        helper(ws, i, BTh['tax_u'], f'=IF({tr(c("tax"))}="否",0,1)', INT)
        auto(ws, i, BTc['tip'], codechain([
            (f'COUNTIF(${BTc["name"]}${BT0}:${BTc["name"]}${BT1},{esc(a)})>1', '业务类型重复（只认第一个）'),
            (f'AND({tr(c("mode"))}<>"",NOT({inlist(tr(c("mode")), BT_MODES)}))', '收入口径填 全额 或 净额'),
            (nonnum(c('frate')), '过单费率要填数字'),
            (f'AND({tr(c("tax"))}<>"",{tr(c("tax"))}<>"是",{tr(c("tax"))}<>"否")', '算税费填 是 或 否'),
        ], empty_if=f'{tr(a)}=""'))
    tip_rules(ws, BTc['tip'], BT0, BT1)
    dv(ws, ','.join(BT_MODES), f'{BTc["mode"]}{BT0}:{BTc["mode"]}{BT1}')
    dv(ws, '是,否', f'{BTc["tax"]}{BT0}:{BTc["tax"]}{BT1}')
    # ⑦ 资金账户
    heads(ws, 4, ACc['name'], ['账户名称', '类型', '所属公司／持有人', '所属单位（原来记在哪本账）', '期初余额（开账那天）', '账号',
                               '备注', '当前余额（记到最后）', '提示'], height=48)
    for i in range(AC0, AC1 + 1):
        pre = ACCOUNTS[i - AC0] if i - AC0 < len(ACCOUNTS) else (None,) * 7
        for k, v in zip(['name', 'type', 'owner', 'unit', 'open', 'no', 'note'], pre):
            inp(ws, i, ACc[k], v, MONEY if k == 'open' else None)
        ws.cell(i, CI(ACc['note'])).alignment = A_WRAP
        c = lambda k: f'{ACc[k]}{i}'
        a = c('name')
        jn = i - AC0 + 1
        helper(ws, i, ACh['type_i'], '=' + code_of(tr(c('type')), ACC_TYPES), INT)
        helper(ws, i, ACh['unit_i'], '=' + code_of(tr(c('unit')), HOLDERS), INT)
        prev = lambda kk: '0' if i == AC0 else f'{kk}{i - 1}'
        helper(ws, i, ACh['k'], f'={prev(ACh["k"])}+IF({tr(a)}<>"",1,0)', INT)
        helper(ws, i, ACh['dd'], f'=IFERROR(INDEX(${ACc["name"]}${AC0}:${ACc["name"]}${AC1},MATCH({jn},${ACh["k"]}${AC0}:${ACh["k"]}${AC1},0))&"","")')
        auto(ws, i, ACc['bal'], f'=IF({tr(a)}="","",ROUND(N({c("open")})+SUMIFS({zj("gross")},{zj("acct_i")},{jn},{zj("ok")},1)'
                                f'+SUMIFS({zj("xfer")},{zj("peer_i")},{jn}),2))', MONEY)
        auto(ws, i, ACc['tip'], codechain([
            (f'COUNTIF(${ACc["name"]}${AC0}:${ACc["name"]}${AC1},{esc(a)})>1', '账户名称重复（流水只算在第一个）'),
            (f'{tr(c("unit"))}=""', '所属单位要选（家纺非主营、家具、窗帘、办公室）'),
            (f'{ACh["unit_i"]}{i}=0', '所属单位只能选 家纺非主营、家具、窗帘、办公室'),
            (nonnum(c('open')), '期初余额要填数字'),
            (f'AND({tr(c("type"))}<>"",{ACh["type_i"]}{i}=0)', '注意：类型不在清单里'),
            (f'AND(N({c("bal")})<0,{ACh["type_i"]}{i}<>{ACC_TYPES.index("私账") + 1})', '注意：余额是负数（期初没填，或漏记了收入）'),
        ], empty_if=f'{tr(a)}=""'))
    tip_rules(ws, ACc['tip'], AC0, AC1)
    dv(ws, ','.join(ACC_TYPES), f'{ACc["type"]}{AC0}:{ACc["type"]}{AC1}')
    dv(ws, ','.join(HOLDERS), f'{ACc["unit"]}{AC0}:{ACc["unit"]}{AC1}')
    # ⑧ 收支类别
    heads(ws, 4, LBc['name'], ['收支类别', '类型', '利润表项目／成本项目', '说明', '提示'], height=48)
    allowed = {k: [PLI[t] for t in v] for k, v in ITEMS_OF_KIND.items()}
    for i in range(LB0, LB1 + 1):
        pre = CATEGORIES[i - LB0] if i - LB0 < len(CATEGORIES) else (None,) * 4
        for k, v in zip(['name', 'type', 'item', 'note'], pre):
            inp(ws, i, LBc[k], v)
        ws.cell(i, CI(LBc['note'])).alignment = A_WRAP
        c = lambda k: f'{LBc[k]}{i}'
        a = c('name')
        kd = f'{LBh["kind"]}{i}'
        it_typed = code_of(tr(c('item')), PL_ITEMS)
        dflt = f'CHOOSE({kd},0,0,{PLI[ITEM_DEFAULT["订单费用"]]},{PLI[ITEM_DEFAULT["费用"]]},{PLI[ITEM_DEFAULT["其他收入"]]},0,0,0,0,0)'
        helper(ws, i, LBh['kind'], '=' + code_of(tr(c('type')), LB_TYPES), INT)
        ok_item = ','.join(f'AND({kd}={K[t]},{it_typed}>0,ISNUMBER(MATCH({it_typed},{{{",".join(map(str, allowed[t]))}}},0)))' for t in allowed)
        helper(ws, i, LBh['item_i'], f'=IF({kd}=0,0,IF({tr(c("item"))}="",{dflt},IF(OR({ok_item}),{it_typed},{dflt})))', INT)
        prev = lambda kk: '0' if i == LB0 else f'{kk}{i - 1}'
        helper(ws, i, LBh['k'], f'={prev(LBh["k"])}+IF({tr(a)}<>"",1,0)', INT)
        helper(ws, i, LBh['dd'], f'=IFERROR(INDEX(${LBc["name"]}${LB0}:${LBc["name"]}${LB1},MATCH({i - LB0 + 1},${LBh["k"]}${LB0}:${LBh["k"]}${LB1},0))&"","")')
        uses = f'OR({kd}={K["订单费用"]},{kd}={K["费用"]},{kd}={K["其他收入"]})'
        auto(ws, i, LBc['tip'], codechain([
            (f'COUNTIF(${LBc["name"]}${LB0}:${LBc["name"]}${LB1},{esc(a)})>1', '类别重复（只认第一个）'),
            (wild(a), '名称里不能有 * ? ~'),
            (f'{tr(c("type"))}=""', '类型要选（决定这笔钱怎么记）'),
            (f'{kd}=0', '类型不在清单里'),
            (f'AND({uses},{tr(c("item"))}<>"",NOT(OR({ok_item})))',
             '项目跟类型不配：订单费用选成本项目，费用选销售／管理／财务费用、营业外支出，其他收入选其他业务收入、营业外收入、财务费用'),
            (f'AND({uses},{tr(c("item"))}="")', '（项目空着：订单费用算其他直接费用，费用算管理费用，收入算其他业务收入）'),
            (f'AND(NOT({uses}),{tr(c("item"))}<>"")', '注意：这个类型不进利润表，项目不用填'),
        ], empty_if=f'{tr(a)}=""'))
    tip_rules(ws, LBc['tip'], LB0, LB1)
    dv(ws, ','.join(LB_TYPES), f'{LBc["type"]}{LB0}:{LBc["type"]}{LB1}')
    dv(ws, ','.join(PL_ITEMS), f'{LBc["item"]}{LB0}:{LBc["item"]}{LB1}')
    # ⑨ 共同费用分摊比例
    heads(ws, 4, FTc['month'], ['起用月份（空＝从开账起）'] + LINES + ['合计', '依据／审批', '提示'], height=48)
    for i in range(FT0, FT1 + 1):
        pre = ALLOC_PRESET[i - FT0] if i - FT0 < len(ALLOC_PRESET) else (None,) * 6
        inp(ws, i, FTc['month'], pre[0], MONTH_CN)
        for k, v in zip(['l1', 'l2', 'l3', 'l4'], pre[1:5]):
            inp(ws, i, FTc[k], v, '0.0%')
        inp(ws, i, FTc['note'], pre[5]).alignment = A_WRAP
        c = lambda k: f'{FTc[k]}{i}'
        ratios = ','.join(c(k) for k in ('l1', 'l2', 'l3', 'l4'))
        auto(ws, i, FTc['tot'], f'=IF(COUNT({ratios})=0,"",SUM({ratios}))', '0.0%')
        helper(ws, i, FTh['key'], f'=IF(COUNT({ratios})=0,"",IF(ISNUMBER({c("month")}),DATE(YEAR({c("month")}),MONTH({c("month")}),1),1))',
               INT)
        auto(ws, i, FTc['tip'], codechain([
            (nonnum(c('month')), '起用月份要填日期（那个月的任一天）'),
            (f'OR({",".join(nonnum(c(k)) for k in ("l1", "l2", "l3", "l4"))})', '比例要填数字'),
            (f'ABS(SUM({ratios})-1)>0.00001', '四条业务线加起来要等于 100%'),
            (f'COUNTIF(${FTh["key"]}${FT0}:${FTh["key"]}${FT1},{FTh["key"]}{i})>1', '起用月份重复（同一个月只能一行）'),
        ], empty_if=f'AND({c("month")}="",COUNT({ratios})=0)'))
    tip_rules(ws, FTc['tip'], FT0, FT1)
    # ⑩ 客户归并
    heads(ws, 4, KAc['alias'], ['订单里的写法', '归并为（客户分析用这个名称）', '提示'], height=48)
    for i in range(KA0, KA1 + 1):
        inp(ws, i, KAc['alias'])
        inp(ws, i, KAc['name'])
        a = f'{KAc["alias"]}{i}'
        auto(ws, i, KAc['tip'], codechain([
            (f'COUNTIF(${KAc["alias"]}${KA0}:${KAc["alias"]}${KA1},{esc(tr(a))})>1', '同一个写法填了两次（只认第一个）'),
            (f'{tr(KAc["name"] + str(i))}=""', '注意：归并为空着（不归并）'),
        ], empty_if=f'{tr(a)}=""'))
    tip_rules(ws, KAc['tip'], KA0, KA1)
    for k in list(SHh.values()) + list(BTh.values()) + list(ACh.values()) + list(LBh.values()) + list(FTh.values()) + \
            list(PFh.values()) + list(CPh.values()):
        ws.column_dimensions[k].hidden = True
        head(ws, 4, k, k, helper=True)


def wild(x):
    return f'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'


# ===================================================================== 往来单位
def _dw(ws):
    C = DWc
    last = list_sheet(ws, DW_COLS, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} · 往来单位（供应商、合作方、员工、股东、平台、借款方）',
                      '订单的供应商、费用登记的「欠谁」、资金流水的往来单位都填这里的名称（客户直接写在订单明细，不用在这里加）。'
                      '应付余额＝订单明细里这个供应商的货物成本、加工费＋费用登记欠他的＋期初－付给他的（负数＝预付）；其他往来余额＝借给他、'
                      '押金、过账、代收代付这些（正数＝他欠我们）；借款余额＝借他的钱还没还的。开账那天的余额在【期初余额】填。'
                      '同名的只认第一个；名称里不要有 * ? ~。',
                      {'name': 22, 'type': 8, 'line': 8, 'contact': 9, 'phone': 13, 'bank': 22, 'note': 20, 'ap': 14, 'o': 14, 'loan': 12,
                       'tip': 30},
                      'B4', TAB_GRAY, note_h=60, hdr_h=48)
    for r in range(R0, DW1 + 1):
        p = PARTIES[r - R0] if r - R0 < len(PARTIES) else None
        if p:
            for k, v in zip(['name', 'type', 'line'], p):
                if v is not None:
                    ws[f'{C[k]}{r}'] = v
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = tr(c('name'))
        prev = lambda k: '0' if r == R0 else f'{C[k]}{r - 1}'
        rng_ = lambda k: f'${C[k]}${R0}:${C[k]}${DW1}'
        own = lambda kind: f'SUMIFS({zj("own")},{zj("kind")},{K[kind]},{zj("party_i")},{i})+SUMIFS({fp("cash")},{fp("kind")},{K[kind]},{fp("party_i")},{i})'
        f = {
            'type_i': '=' + code_of(tr(c('type')), DW_TYPES),
            'line_i': '=' + line_given(c('line'), 5),
            'one': f'=IF({n}="",0,IF(MATCH({esc(n)},{rng_("name")},0)={i},1,0))',
            'k': f'={prev("k")}+{c("one")}',
            'dd': f'=IFERROR(INDEX({rng_("name")},MATCH({i},{rng_("k")},0))&"","")',
            'ap': (f'=IF({c("one")}=0,"",ROUND(SUMIFS({dd("aps")},{dd("sup_i")},{i})+SUMIFS({fy("apv")},{fy("party_i")},{i})'
                   f'+SUMIFS({qc("ap")},{qc("party_i")},{i})+{own("付应付款")},2))'),
            'o': f'=IF({c("one")}=0,"",ROUND(SUMIFS({qc("o")},{qc("party_i")},{i})-({own("往来")}),2))',
            'loan': f'=IF({c("one")}=0,"",ROUND(SUMIFS({qc("loan")},{qc("party_i")},{i})+{own("借款")},2))',
            'tip': codechain([
                (f'{c("one")}=0', '名称重复（只认第一个）'),
                (wild(n), '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'),
                (f'{tr(c("type"))}=""', '注意：类型没选'),
                (f'{c("type_i")}=0', '注意：类型不在清单里'),
                (f'AND({tr(c("line"))}<>"",ISNA(MATCH({tr(c("line"))},业务线5,0)))', '注意：常用业务线填 家纺、非主营、家具、窗帘、共同'),
            ], empty_if=f'{n}=""'),
        }
        put(ws, r, C, f, DW_HIDDEN, {'ap': MONEY, 'o': MONEY, 'loan': MONEY})
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')
    dv(ws, '=L_业务线5', f'{C["line"]}{R0}:{C["line"]}{DW1}')
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    print_to_last(ws, [C['name']], C['k'], last, DW1)


# ===================================================================== 订单明细（四个业务台账合成一张）
def _dd(ws):
    C = DDc
    last = list_sheet(ws, DD_COLS, C, DD_INPUT, DD_HIDDEN, DD1, f'{CO} · 订单明细（四个业务台账合成一张：一个商品一行）',
                      '跟原来的台账一样：一个商品一行，同一个订单几个商品就几行、订单号填一样（线下订单也要编号，例如 线下2026-001；'
                      '订单号这一栏是文字格式，长单号照贴不会变）。先选业务线（家纺、非主营、家具、窗帘），收入在「收入确认日」（空＝下单日期）算。'
                      '成本照原来的栏位填：货物成本（窗帘的布款）、加工费、人工安装费、物流费、辅料轨道、其他直接费用；淡绿格自动带，不一样就改：'
                      '金额＝数量×单价，平台费＝金额×店铺的平台扣费率（平台回款时扣的），内部扣点＝用别的业务线的店铺时给它的扣点，'
                      '过单费＝金额×业务类型的过单费率，税费＝金额×业务线的税费估算率（暂估）。后来才知道的成本（月底补的进项、后扣的平台费）'
                      '记在【费用登记】填订单号；直接付钱的订单费用在【资金流水】选订单费用类、填订单号。成本都齐了「成本已齐」填 是，'
                      '订单利润就从「暂估」变「已确认」。退款、退货：订单号填原订单，数量或金额填负数。不要在中间插行。',
                      {'line': 7, 'date': 11, 'rdate': 11, 'cus': 22, 'shop': 13, 'no': 22, 'pno': 18, 'item': 28, 'qty': 7, 'price': 9,
                       'amt': 11, 'btype': 9, 'sup': 12, 'c1': 10, 'c2': 9, 'c3': 9, 'c4': 8, 'c5': 8, 'c6': 9, 'c7': 9, 'c8': 9, 'ic': 9,
                       'tax': 9, 'done': 6, 'note': 16, 'ototal': 11, 'gp': 10, 'tip': 36},
                      'G4', TAB_BLUE, note_h=110, hdr_h=56, calc=DD_CALC,
                      fmts={'date': DATE, 'rdate': DATE, 'no': TEXT, 'pno': TEXT, 'c1': MONEY, 'c2': MONEY, 'c3': MONEY, 'c4': MONEY,
                            'c5': MONEY, 'c6': MONEY})
    rr = lambda k: f'${C[k]}${R0}:${C[k]}${DD1}'
    for r in range(R0, DD1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        li, si, bi = c('line_i'), c('shop_i'), c('bt_i')
        amt = c('amt')
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY)
        calc_cell(ws, r, C['c7'], f'=IF(OR({si}=0,NOT(ISNUMBER({amt}))),"",ROUND({amt}*INDEX(店铺扣费率,{si}),2))', MONEY)
        calc_cell(ws, r, C['c8'], f'=IF(OR({bi}=0,NOT(ISNUMBER({amt}))),"",ROUND({amt}*INDEX(过单费率,{bi}),2))', MONEY)
        shl = f'INDEX(店铺业务线码,{si})'
        calc_cell(ws, r, C['ic'], (f'=IF(OR({si}=0,{li}=0,NOT(ISNUMBER({amt}))),"",IF(OR({shl}=0,{shl}={li}),0,'
                                   f'ROUND({amt}*INDEX(店铺扣点率,{si}),2)))'), MONEY)
        calc_cell(ws, r, C['tax'], (f'=IF(OR({li}=0,NOT(ISNUMBER({amt}))),"",IF(AND({bi}>0,N(INDEX(算税费,MAX(1,{bi})))=0),0,'
                                    f'ROUND({amt}*N(INDEX(业务线税率,{li})),2)))'), MONEY)
        ws.cell(r, CI(C['no'])).number_format = TEXT
        costs = '+'.join(f'N({c(k)})' for k in ('c2', 'c3', 'c4', 'c5', 'c6', 'c7', 'c8'))
        alias = f'IFERROR(MATCH({esc(tr(c("cus")))},客户别名,0),0)'
        f = {
            'line_i': '=' + line_given(c('line'), 4),
            'unit_i': f'=IF({li}=0,0,CHOOSE({li},1,1,2,3))',
            'shop_i': '=' + idx(c('shop'), '店铺'),
            'plat_i': f'=IF({si}=0,0,INDEX(店铺平台序,{si}))',
            'bt_i': '=' + idx(c('btype'), '业务类型'),
            'net': f'=IF({bi}=0,0,IF(INDEX(业务类型口径码,{bi})=2,1,0))',
            'date_u': f'=IF(ISNUMBER({c("rdate")}),INT({c("rdate")}),IF(ISNUMBER({c("date")}),INT({c("date")}),0))',
            'ok': (f'=IF(AND({li}>0,{li}={c("oline")},{c("date_u")}>=开账日,{tr(c("no"))}<>"",NOT(ISNUMBER({c("no")})),ISNUMBER({amt}),'
                   f'NOT(OR({",".join(nonnum(c(k)) for k in ("c1", "c2", "c3", "c4", "c5", "c6", "c7", "c8", "ic", "tax"))}))),1,0)'),
            'mi': f'=IF({c("ok")}=0,0,YEAR({c("date_u")})*100+MONTH({c("date_u")}))',
            'cus_u': f'=IF({tr(c("cus"))}="","",IF({alias}=0,{tr(c("cus"))},IF({tr(f"INDEX(客户归并,MAX(1,{alias}))")}="",{tr(c("cus"))},{tr(f"INDEX(客户归并,MAX(1,{alias}))")})))',
            'cus_i': f'=IF(OR({c("ok")}=0,{c("cus_u")}=""),0,MATCH({esc(c("cus_u"))},{rr("cus_u")},0))',
            'pair': f'=IF({c("cus_i")}=0,0,{c("cus_i")}*100+{si})',
            'pfirst': f'=IF({c("pair")}=0,0,IF(MATCH({c("pair")},{rr("pair")},0)={i},1,0))',
            'cfirst': f'=IF({c("cus_i")}=0,0,IF(MATCH({c("cus_i")},{rr("cus_i")},0)={i},1,0))',
            'sup_i': '=' + idx(c('sup'), '单位'),
            'okey': f'=IF(OR({tr(c("no"))}="",ISNUMBER({c("no")})),0,MATCH({esc(tr(c("no")))},{rr("no")},0))',
            'first': f'=IF(AND({c("okey")}>0,{c("okey")}={i}),1,0)',
            'oline': f'=IF({c("okey")}=0,0,INDEX({rr("line_i")},{c("okey")}))',
            'ko': f'={"0" if r == R0 else C["ko"] + str(r - 1)}+{c("first")}',
            'kp': f'={"0" if r == R0 else C["kp"] + str(r - 1)}+{c("pfirst")}',
            'kc': f'={"0" if r == R0 else C["kc"] + str(r - 1)}+{c("cfirst")}',
            'icl': f'=IF(OR({si}=0,N({c("ic")})=0),0,INDEX(店铺业务线码,{si}))',
            'icu': f'=IF({c("icl")}=0,0,CHOOSE({c("icl")},1,1,2,3))',
            'ic_u': f'=IF(AND({c("ok")}=1,{c("icl")}>0,{c("icl")}<>{li}),N({c("ic")}),0)',
            'rev': f'=IF({c("ok")}=0,0,IF({c("net")}=1,{amt}-N({c("c1")}),{amt}))',
            'cost': f'=IF({c("ok")}=0,0,IF({c("net")}=1,0,N({c("c1")}))+{costs}+{c("ic_u")})',
            'tax_u': f'=IF({c("ok")}=0,0,N({c("tax")}))',
            'arx': f'=IF({c("ok")}=0,0,{amt}-N({c("c7")}))',
            'aps': f'=IF(AND({c("ok")}=1,{c("sup_i")}>0),N({c("c1")})+N({c("c2")}),0)',
            'apx': (f'=IF({c("ok")}=0,0,IF({c("sup_i")}>0,0,N({c("c1")})+N({c("c2")}))+N({c("c3")})+N({c("c4")})+N({c("c5")})'
                    f'+N({c("c6")})+N({c("c8")}))'),
            'ototal': f'=IF({c("okey")}=0,"",SUMIFS({rr("amt")},{rr("okey")},{c("okey")}))',
            'gp': f'=IF({c("ok")}=0,"",ROUND({c("rev")}-{c("cost")}-{c("tax_u")},2))',
            'tip': codechain([
                (f'{tr(c("line"))}=""', '没选业务线（家纺、非主营、家具、窗帘）'),
                (f'{li}=0', '业务线只能选 家纺、非主营、家具、窗帘'),
                (f'NOT(ISNUMBER({c("date")}))', '下单日期没填或不是日期'),
                (nonnum(c('rdate')), '收入确认日要填日期'),
                (f'{c("date_u")}<开账日', '（开账以前的订单，不算收入：只用来对回款；开账时没收的在【期初余额】填应收）'),
                (f'{tr(c("no"))}=""', '没填订单号（线下订单也要编号，例如 线下2026-001）'),
                (f'ISNUMBER({c("no")})', '订单号变成数字了：把这一格设成文字再贴（超过 15 位的数字会变）'),
                (f'AND({c("okey")}>0,{li}<>{c("oline")})',
                 '同一个订单号只能一条业务线：这一行跟第一行不一样，不算（不同业务线的商品用不同订单号，例如原单号后面加 -窗帘）'),
                (f'NOT(ISNUMBER({amt}))', '没有金额（填数量、单价，或者直接填金额）'),
                (f'OR({",".join(nonnum(c(k)) for k in ("qty", "price", "c1", "c2", "c3", "c4", "c5", "c6", "c7", "c8", "ic", "tax"))})',
                 '数量、单价、成本要填数字'),
                (f'AND({tr(c("btype"))}<>"",{bi}=0)', '业务类型不在【基础资料】⑥'),
                (f'AND(N({c("ic")})<>0,{c("icl")}=0)', '有内部扣点，但店铺没填所属业务线（扣点没人收，这一格不算）'),
                (f'AND({tr(c("shop"))}<>"",{si}=0)', '注意：下单店铺不在【基础资料】⑤（平台费、扣点没自动算）'),
                (f'{tr(c("shop"))}=""', '注意：没填下单店铺'),
                (f'{tr(c("btype"))}=""', '注意：没填业务类型（按全额、算税费）'),
                (f'AND({tr(c("sup"))}<>"",{c("sup_i")}=0)', '注意：供应商不在【往来单位】（欠他的钱记在「未指定单位」）'),
                (f'AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")}),ABS(N({amt})-ROUND({c("qty")}*{c("price")},2))>0.005)',
                 '注意：金额≠数量×单价（手改过的）'),
                (f'AND({tr(c("done"))}<>"",{tr(c("done"))}<>"是")', '注意：成本已齐填 是，没齐就空着'),
            ], empty_if=(f'AND({tr(c("line"))}="",{c("date")}="",{tr(c("cus"))}="",{tr(c("no"))}="",{tr(c("item"))}="",{c("qty")}="",'
                         f'{c("price")}="",N({amt})=0,N({c("c1")})=0)')),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, DD_HIDDEN, {'date_u': DATE, 'cus_u': None, 'rev': MONEY, 'cost': MONEY, 'tax_u': MONEY, 'arx': MONEY, 'aps': MONEY,
                                     'apx': MONEY, 'ic_u': MONEY, 'ototal': MONEY, 'gp': MONEY})
    finish(ws, C, DD_HIDDEN, C['tip'], DD1, last)
    print_to_last(ws, [C['date'], C['no'], C['item']], C['err'], last, DD1)
    dv(ws, '=L_业务线4', f'{C["line"]}{R0}:{C["line"]}{DD1}')
    dv(ws, '=L_店铺', f'{C["shop"]}{R0}:{C["shop"]}{DD1}', warn=True)
    dv(ws, '=L_业务类型', f'{C["btype"]}{R0}:{C["btype"]}{DD1}', warn=True)
    dv(ws, '=L_单位', f'{C["sup"]}{R0}:{C["sup"]}{DD1}', warn=True)
    dv(ws, '是', f'{C["done"]}{R0}:{C["done"]}{DD1}')


# ===================================================================== 费用登记
def _fy(ws):
    C = FYc
    last = list_sheet(ws, FY_COLS, C, FY_INPUT, FY_HIDDEN, FY1, f'{CO} · 费用登记（发生了还没付、要暂估、员工垫付报销的）',
                      '不是当场付钱的成本、费用记在这里：月底才补来的进项成本、平台后扣的费用、安装尾款、员工先垫付的报销（欠谁填员工，'
                      '给他报销时在【资金流水】选付报销款、往来单位填他）。类别选订单费用类（填订单号就算那个订单的成本，算在订单那个月）、'
                      '费用类（进业务线的费用；可以填订单号＝订单专属费用）或其他收入类。归属月份填费用属于哪个月（空＝登记日期）。'
                      '金额还不确定的先记「暂估」并编个号（例如 Z2026-001）；实际金额出来后再记一行「实际」、暂估编号填一样，'
                      '暂估那行就不再算（两行都留着，看得到差多少）。欠谁空着＝不记在哪个单位（付款时往来单位也空着）。',
                      {'date': 11, 'month': 10, 'line': 7, 'no': 20, 'cat': 13, 'amt': 11, 'party': 12, 'state': 6, 'eno': 11, 'memo': 26,
                       'person': 7, 'note': 16, 'diff': 10, 'rst': 14, 'tip': 36},
                      'D4', TAB_PURPLE, note_h=96, hdr_h=48,
                      fmts={'date': DATE, 'month': MONTH_CN, 'no': TEXT, 'amt': MONEY})
    rr = lambda k: f'${C[k]}${R0}:${C[k]}${FY1}'
    for r in range(R0, FY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        kd, ok = c('kind'), c('ok')
        st = tr(c('state'))
        eno = tr(c('eno'))
        lg = line_given(c('line'), 5)
        pk = f'OR({kd}={K["订单费用"]},{kd}={K["费用"]},{kd}={K["其他收入"]})'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'cat_i': '=' + idx(c('cat'), '类别'),
            'kind': f'=IF({c("cat_i")}=0,0,INDEX(类别码,{c("cat_i")}))',
            'item_i': f'=IF({c("cat_i")}=0,0,INDEX(类别项目码,{c("cat_i")}))',
            'okey': '=' + order_key(c('no')),
            'line_i': (f'=IF(AND({kd}={K["订单费用"]},{c("okey")}>0),INDEX(订单业务线码,{c("okey")}),'
                       f'IF({lg}>0,{lg},IF({c("okey")}>0,INDEX(订单业务线码,{c("okey")}),'
                       f'IF(AND({c("party_i")}>0,{kd}<>{K["订单费用"]}),INDEX(单位业务线码,{c("party_i")}),0))))'),
            'unit_i': '=' + unit_of(c('line_i')),
            'party_i': '=' + idx(c('party'), '单位'),
            'est': f'=IF({st}="暂估",1,0)',
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{pk},ISNUMBER({c("amt")}),{c("line_i")}>0,OR({st}="",{st}="实际",{st}="暂估"),'
                   f'NOT(AND({c("line_i")}=5,{kd}={K["订单费用"]})),OR({c("month")}="",ISNUMBER({c("month")}))),1,0)'),
            'live': (f'=IF({ok}=0,0,IF({c("est")}=0,1,IF({eno}="",1,IF(COUNTIFS({rr("eno")},{esc(eno)},{rr("est")},0,{rr("ok")},1)>0,0,1))))'),
            'rd': (f'=IF({ok}=0,0,MAX(开账日,IF(AND({kd}={K["订单费用"]},{c("okey")}>0),INDEX(订单确认日,{c("okey")}),'
                   f'{month_base(c("month"), c("date_u"))})))'),
            'mi': f'=IF({ok}=0,0,YEAR({c("rd")})*100+MONTH({c("rd")}))',
            'amt_u': f'=IF({c("live")}=1,{c("amt")},0)',
            'apv': f'=IF({kd}={K["其他收入"]},-{c("amt_u")},{c("amt_u")})',
            'diff': (f'=IF(OR({ok}=0,{c("est")}=1,{eno}=""),"",IF(COUNTIFS({rr("eno")},{esc(eno)},{rr("est")},1)=0,"",'
                     f'ROUND({c("amt")}-SUMIFS({rr("amt")},{rr("eno")},{esc(eno)},{rr("est")},1),2)))'),
            'rst': f'=IF(OR({ok}=0,{c("est")}=0),"",IF({c("live")}=1,"暂估（还算）","已由实际冲掉"))',
            'tip': codechain(datechecks(c('date'), '登记日期', '（开账以前的，不算：开账那天欠的钱填在【期初余额】）') + [
                (nonnum(c('month')), '归属月份要填日期（那个月的任一天）'),
                (f'{tr(c("cat"))}=""', '没选费用类别'),
                (f'{c("cat_i")}=0', '费用类别不在【基础资料】⑧'),
                (f'NOT({pk})', '费用登记只能选 订单费用、费用、其他收入 类的类别'),
                (f'NOT(ISNUMBER({c("amt")}))', '金额没填或不是数字'),
                (f'AND({tr(c("line"))}<>"",{lg}=0)', '业务线只能选 家纺、非主营、家具、窗帘、共同'),
                (f'AND({tr(c("no"))}<>"",{c("okey")}=0)', '订单号不在【订单明细】'),
                (f'{c("line_i")}=0', '没填业务线（订单号也空着，欠谁也没设常用业务线）'),
                (f'AND({c("line_i")}=5,{kd}={K["订单费用"]})', '订单费用不能记在共同'),
                (f'AND({st}<>"",{st}<>"实际",{st}<>"暂估")', '状态填 实际 或 暂估'),
                (f'AND({c("est")}=1,{eno}<>"",COUNTIFS({rr("eno")},{esc(eno)},{rr("est")},1)>1)', '暂估编号重复'),
                (f'AND({tr(c("party"))}<>"",{c("party_i")}=0)', '注意：欠谁不在【往来单位】（记在「未指定单位」）'),
                (f'AND({kd}={K["订单费用"]},{c("okey")}=0)', '注意：订单费用没填订单号（算业务线的成本，订单利润里没有这笔）'),
                (f'AND({c("est")}=1,{eno}="")', '注意：暂估没编号（实际来了冲不掉，要自己记一行负数冲回）'),
                (f'AND({c("est")}=0,{eno}<>"",COUNTIFS({rr("eno")},{esc(eno)},{rr("est")},1)=0)', '注意：暂估编号找不到暂估的那一行'),
                (f'AND({c("rd")}>0,{c("rd")}<=结账日,{c("date_u")}>结账日)', '注意：补登到已结账的月份（首页列成结账后调整）'),
            ], empty_if=(f'AND({c("date")}="",{tr(c("cat"))}="",{c("amt")}="",{tr(c("no"))}="",{tr(c("party"))}="",{c("memo")}="")')),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, FY_HIDDEN, {'date_u': DATE, 'rd': DATE, 'amt_u': MONEY, 'apv': MONEY, 'diff': MONEY})
    finish(ws, C, FY_HIDDEN, C['tip'], FY1, last)
    print_to_last(ws, [C['date'], C['cat'], C['memo']], C['err'], last, FY1)
    dv(ws, '=L_业务线5', f'{C["line"]}{R0}:{C["line"]}{FY1}')
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{FY1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{FY1}', warn=True)
    dv(ws, ','.join(FY_STATES), f'{C["state"]}{R0}:{C["state"]}{FY1}')


# ===================================================================== 资金流水
def _zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_COLS, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金流水（所有账户、所有业务线混合登记：真实的钱一笔只记一行）',
                      '每一笔真实收付：日期、账户、收入或支出（一行只填一边），本账户余额自动接着算。收支类别的类型决定怎么记：收货款（客户、平台回款，'
                      '填订单号）、付应付款（付供应商、合作方、员工报销，填往来单位）、订单费用（直接付的订单成本，填订单号）、费用、其他收入（进利润表，'
                      '填业务线或共同）、税费、往来（借支、押金、过账、代收代付，填往来单位）、借款、股东、内部转账（对方账户填转进去的）。'
                      '业务线空着＝按订单的业务线；没有订单就按往来单位的「常用业务线」。钱从哪个账户出、算哪条业务线、对哪个订单是分开的：一笔钱对好几个订单或好几条业务线，'
                      '这里照样只记一行，再到【资金分配】按流水号一行一个订单（业务线）拆金额。原来的收入登记、支出登记、报销、内部转账、'
                      '各板块流水，用标题行筛选（账户、类别、业务线、往来单位、经手人）就看得到。按日期往下记，不要插行、排序。',
                      {'sn': 10, 'date': 11, 'acct': 16, 'inc': 12, 'out': 12, 'bal': 13, 'cat': 12, 'line': 7, 'no': 20, 'party': 12,
                       'peer': 14, 'month': 9, 'memo': 26, 'person': 7, 'voucher': 9, 'note': 14, 'alloc': 10, 'tip': 38},
                      'C4', TAB_ORANGE, note_h=110, hdr_h=56, calc=ZJ_CALC,
                      fmts={'date': DATE, 'inc': MONEY, 'out': MONEY, 'no': TEXT, 'month': MONTH_CN})
    rr = lambda k: f'${C[k]}${R0}:${C[k]}${ZJ1}'
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        kd, ok, ai = c('kind'), c('ok'), c('acct_i')
        calc_cell(ws, r, C['sn'], f'="LS"&TEXT(ROW()-{R0 - 1},"00000")')
        lg = line_given(c('line'), 5)
        pp = f'IF({tr(c("peer"))}="",0,IFERROR(MATCH({esc(tr(c("peer")))},账户,0),0))'
        pnl = f'OR({kd}={K["订单费用"]},{kd}={K["费用"]},{kd}={K["其他收入"]},{kd}={K["税费"]})'
        need_party = f'OR({kd}={K["往来"]},{kd}={K["借款"]})'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acct_i': '=' + idx(c('acct'), '账户'),
            'holder': f'=IF({ai}=0,0,INDEX(账户单位码,{ai}))',
            'cat_i': '=' + idx(c('cat'), '类别'),
            'kind': f'=IF({c("cat_i")}=0,0,INDEX(类别码,{c("cat_i")}))',
            'item_i': f'=IF({c("cat_i")}=0,0,INDEX(类别项目码,{c("cat_i")}))',
            'lgiven': '=' + lg,
            'okey': '=' + order_key(c('no')),
            'party_i': '=' + idx(c('party'), '单位'),
            'peer_i': f'=IF({kd}<>{K["内部转账"]},0,IF({pp}={ai},0,{pp}))',
            'peer_h': f'=IF({c("peer_i")}=0,0,INDEX(账户单位码,{c("peer_i")}))',
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{ai}>0,OR({c("inc")}="",ISNUMBER({c("inc")})),OR({c("out")}="",ISNUMBER({c("out")})),'
                   f'OR(N({c("inc")})<>0,N({c("out")})<>0),OR(N({c("inc")})=0,N({c("out")})=0),{kd}>0,'
                   f'OR({kd}<>{K["内部转账"]},{c("peer_i")}>0),OR({c("month")}="",ISNUMBER({c("month")}))),1,0)'),
            'gross': f'=IF({ok}=1,N({c("inc")})-N({c("out")}),0)',
            'xfer': f'=IF(AND({ok}=1,{kd}={K["内部转账"]}),-{c("gross")},0)',
            'sign': f'=IF(N({c("inc")})>0,1,-1)',
            'alloc_u': f'=IF({ok}=0,0,SUMIFS({fp("amt")},{fp("prow")},{i},{fp("ok")},1))',
            'own': f'=IF(OR({ok}=0,{kd}={K["内部转账"]}),0,{c("gross")}-{c("sign")}*{c("alloc_u")})',
            'own_l': (f'=IF(OR({ok}=0,{kd}={K["内部转账"]}),0,IF(AND(OR({kd}={K["收货款"]},{kd}={K["订单费用"]}),{c("okey")}>0),'
                      f'INDEX(订单业务线码,{c("okey")}),IF({c("lgiven")}>0,{c("lgiven")},IF({c("okey")}>0,INDEX(订单业务线码,{c("okey")}),'
                      f'IF(AND({c("party_i")}>0,{kd}<>{K["收货款"]},{kd}<>{K["订单费用"]}),INDEX(单位业务线码,{c("party_i")}),0)))))'),
            'own_u': f'=IF(OR({ok}=0,{kd}={K["内部转账"]}),0,{unit_of(c("own_l"))})',
            'rd': (f'=IF({ok}=0,0,MAX(开账日,IF(AND({kd}={K["订单费用"]},{c("okey")}>0),INDEX(订单确认日,{c("okey")}),'
                   f'{month_base(c("month"), c("date_u"))})))'),
            'mi': f'=IF({ok}=0,0,YEAR({c("rd")})*100+MONTH({c("rd")}))',
            'alloc': f'=IF({c("alloc_u")}=0,"",{c("alloc_u")})',
            'tip': codechain(datechecks(c('date'), '日期', '（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）') + [
                (f'{tr(c("acct"))}=""', '没选账户'),
                (f'{ai}=0', '账户不在【基础资料】⑦'),
                (f'OR({nonnum(c("inc"))},{nonnum(c("out"))})', '收入、支出要填数字'),
                (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
                (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
                (f'{tr(c("cat"))}=""', '没选收支类别'),
                (f'{c("cat_i")}=0', '收支类别不在【基础资料】⑧'),
                (f'{kd}=0', '这个收支类别在【基础资料】没选类型'),
                (nonnum(c('month')), '归属月份要填日期（那个月的任一天）'),
                (f'AND({kd}={K["内部转账"]},{tr(c("peer"))}="")', '内部转账要填对方账户（转进去的那个）'),
                (f'AND({kd}={K["内部转账"]},{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
                (f'AND({tr(c("line"))}<>"",{lg}=0)', '业务线只能选 家纺、非主营、家具、窗帘、共同'),
                (f'AND({tr(c("no"))}<>"",{c("okey")}=0)', '订单号不在【订单明细】（这笔没对上订单）'),
                (f'AND({lg}=5,OR({kd}={K["收货款"]},{kd}={K["订单费用"]}))', '回款、订单费用不能记在共同'),
                (f'AND({need_party},{tr(c("party"))}="")', '往来、借款要填往来单位'),
                (f'AND({tr(c("party"))}<>"",{c("party_i")}=0)', '往来单位不在【往来单位】表'),
                (f'{c("alloc_u")}>ABS({c("gross")})+0.005', '【资金分配】分的比这笔钱还多'),
                (f'AND({ok}=1,{kd}<>{K["内部转账"]},ABS({c("own")})>0.005,{c("own_l")}=0)',
                 '没写业务线、没对上订单，往来单位也没设常用业务线（这笔算「待分配」：填业务线、订单号，或在【资金分配】拆）'),
                (f'AND(OR({kd}={K["收货款"]},{kd}={K["订单费用"]}),{c("okey")}>0,{c("lgiven")}>0,{c("lgiven")}<>INDEX(订单业务线码,MAX(1,{c("okey")})))',
                 '注意：业务线跟订单的不一样（回款、订单费用按订单的业务线算）'),
                (f'AND({tr(c("peer"))}<>"",{kd}<>{K["内部转账"]})', '注意：只有内部转账才填对方账户'),
                (f'AND({kd}={K["内部转账"]},OR({tr(c("line"))}<>"",{tr(c("no"))}<>"",{tr(c("party"))}<>""))',
                 '注意：内部转账只改变钱在哪个账户，不用填业务线、订单号、往来单位'),
                (f'AND({kd}={K["收货款"]},{c("okey")}=0,{c("alloc_u")}=0)', '注意：回款没填订单号（算业务线「没对上订单的回款」）'),
                (f'AND({kd}={K["订单费用"]},{c("okey")}=0,{c("alloc_u")}=0)', '注意：订单费用没填订单号（订单利润里没有这笔）'),
                (f'AND({kd}={K["付应付款"]},{tr(c("party"))}="")', '（付款没填往来单位：冲「未指定单位」的应付）'),
                (f'AND({c("alloc_u")}>0,ABS({c("alloc_u")}-ABS({c("gross")}))>0.005)',
                 '注意：只分配了一部分（剩下的按本行的业务线、订单）'),
                (f'AND({c("alloc_u")}>0,COUNTIF({rr("sn")},{esc(tr(c("sn")))})>1)', '流水号重复（拆分会找错行）'),
                (f'AND({pnl},{c("rd")}>0,{c("rd")}<=结账日,{c("date_u")}>结账日)', '注意：归属到已结账的月份（首页列成结账后调整）'),
                (f'AND(N({c("bal")})<0,INDEX(账户类型码,{ai})<>{ACC_TYPES.index("私账") + 1})', '注意：余额是负数（期初没填，或漏记了收入）'),
            ], empty_if=(f'AND({c("date")}="",{tr(c("acct"))}="",{tr(c("cat"))}="",N({c("inc")})=0,N({c("out")})=0,{tr(c("no"))}="",'
                         f'{tr(c("party"))}="",{tr(c("peer"))}="",{c("memo")}="")')),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'rd': DATE, 'gross': MONEY, 'xfer': MONEY, 'alloc_u': MONEY, 'own': MONEY,
                                     'alloc': MONEY})
        auto(ws, r, C['bal'], (f'=IF({ok}=0,"",ROUND(N(INDEX(账户期初,{ai}))+SUMIFS(${C["gross"]}${R0}:{C["gross"]}{r},'
                               f'${C["acct_i"]}${R0}:{C["acct_i"]}{r},{ai})+SUMIFS(${C["xfer"]}${R0}:{C["xfer"]}{r},'
                               f'${C["peer_i"]}${R0}:{C["peer_i"]}{r},{ai}),2))'), MONEY)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['acct'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_业务线5', f'{C["line"]}{R0}:{C["line"]}{ZJ1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 资金分配
def _fp(ws):
    C = FPc
    last = list_sheet(ws, FP_COLS, C, FP_INPUT, FP_HIDDEN, FP1, f'{CO} · 资金分配（一笔流水拆到几个订单、几条业务线）',
                      '【资金流水】里一笔钱对好几个订单，或者一个私账替几条业务线付的：在这里一行一个订单（或一条业务线）写分到的金额，'
                      '流水号填那一行的流水号（资金流水第一栏）。例如私账付 60000，家具订单 30000、家纺订单 20000、窗帘订单 10000：'
                      '资金流水只记一行 60000，这里记三行。金额都填正数（跟那笔流水同一个方向）。分配加起来要等于流水金额；'
                      '没分完的剩下的按资金流水那一行自己的业务线、订单号算。业务线空着＝按订单的。灰格是那笔流水的资料，核对用。',
                      {'sn': 11, 'no': 22, 'line': 7, 'amt': 12, 'note': 22, 'p_date': 11, 'p_acct': 16, 'p_cat': 12, 'p_amt': 12, 'tip': 36},
                      'B4', TAB_ORANGE, note_h=72, hdr_h=48, fmts={'no': TEXT, 'amt': MONEY})
    for r in range(R0, FP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        pr, kd, ok = c('prow'), c('kind'), c('ok')
        z = lambda k: f'INDEX({zj(k)},{pr})'
        lg = line_given(c('line'), 5)
        f = {
            'prow': f'=IF({tr(c("sn"))}="",0,IFERROR(MATCH({esc(tr(c("sn")))},{zj("sn")},0),0))',
            'kind': f'=IF({pr}=0,0,{z("kind")})',
            'item_i': f'=IF({pr}=0,0,{z("item_i")})',
            'party_i': f'=IF({pr}=0,0,{z("party_i")})',
            'date_u': f'=IF({pr}=0,0,{z("date_u")})',
            'okey': '=' + order_key(c('no')),
            'l_i': (f'=IF(AND(OR({kd}={K["收货款"]},{kd}={K["订单费用"]}),{c("okey")}>0),INDEX(订单业务线码,{c("okey")}),'
                    f'IF({lg}>0,{lg},IF({c("okey")}>0,INDEX(订单业务线码,{c("okey")}),'
                    f'IF(AND({c("party_i")}>0,{kd}<>{K["收货款"]},{kd}<>{K["订单费用"]}),INDEX(单位业务线码,{c("party_i")}),0))))'),
            'unit_i': '=' + unit_of(c('l_i')),
            'ok': (f'=IF(AND({pr}>0,N({z("ok")})=1,{kd}<>{K["内部转账"]},ISNUMBER({c("amt")}),N({c("amt")})<>0,'
                   f'NOT(AND({c("l_i")}=5,OR({kd}={K["收货款"]},{kd}={K["订单费用"]})))),1,0)'),
            'cash': f'=IF({ok}=0,0,{z("sign")}*{c("amt")})',
            'rd': (f'=IF({ok}=0,0,IF(AND({kd}={K["订单费用"]},{c("okey")}>0),MAX(开账日,INDEX(订单确认日,{c("okey")})),{z("rd")}))'),
            'mi': f'=IF({ok}=0,0,YEAR({c("rd")})*100+MONTH({c("rd")}))',
            'p_date': f'=IF({pr}=0,"",{z("date")})',
            'p_acct': f'=IF({pr}=0,"",{z("acct")}&"")',
            'p_cat': f'=IF({pr}=0,"",{z("cat")}&"")',
            'p_amt': f'=IF({pr}=0,"",ABS({z("gross")}))',
            'tip': codechain([
                (f'{tr(c("sn"))}=""', '没填流水号'),
                (f'{pr}=0', '流水号在【资金流水】找不到'),
                (f'N({z("ok")})=0', '那一行流水有问题（先改好那一行）'),
                (f'{kd}={K["内部转账"]}', '内部转账不用分配'),
                (f'NOT(ISNUMBER({c("amt")}))', '分配金额没填或不是数字'),
                (f'AND({tr(c("line"))}<>"",{lg}=0)', '业务线只能选 家纺、非主营、家具、窗帘、共同'),
                (f'AND({tr(c("no"))}<>"",{c("okey")}=0)', '订单号不在【订单明细】'),
                (f'AND({c("l_i")}=5,OR({kd}={K["收货款"]},{kd}={K["订单费用"]}))', '回款、订单费用不能分到共同'),
                (f'{c("l_i")}=0', '没填业务线也没填订单号（这一行算「待分配」）'),
                (f'N({c("amt")})<0', '注意：分配金额是负数（会反过来算）'),
                (f'AND(OR({kd}={K["收货款"]},{kd}={K["订单费用"]}),{c("okey")}=0)', '注意：没填订单号（只分到业务线，订单对不上）'),
            ], empty_if=f'AND({tr(c("sn"))}="",{tr(c("no"))}="",{tr(c("line"))}="",{c("amt")}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, FP_HIDDEN, {'date_u': DATE, 'rd': DATE, 'cash': MONEY, 'p_date': DATE, 'p_acct': None, 'p_cat': None,
                                     'p_amt': MONEY})
    finish(ws, C, FP_HIDDEN, C['tip'], FP1, last)
    print_to_last(ws, [C['sn'], C['no']], C['err'], last, FP1)
    dv(ws, '=L_业务线5', f'{C["line"]}{R0}:{C["line"]}{FP1}')


# ===================================================================== 期初余额
def _qc(ws):
    C = QCc
    last = list_sheet(ws, QC_COLS, C, QC_INPUT, QC_HIDDEN, QC1, f'{CO} · 期初余额（开账那天还没收、没付、没清的）',
                      '开账那天，每条业务线：应收账款（客户、平台还没回的钱，最好按订单一行、填订单号）、预收账款、应付账款（欠供应商、合作方的，'
                      '填往来单位）、预付账款、其他应收（借支、押金、保证金、过账没回的）、其他应付、借款、应交税费（税费口径＝暂估才用）、'
                      '股东投入（累计投进来还没分回去的）、板块往来（这条业务线的钱放在别的单位的账户里＝正数，别人的钱放在这里＝负数；'
                      '几条加起来要等于 0）。金额都填正数。资金账户开账那天的余额填在【基础资料】⑦。没分清楚的先不填，'
                      '资产负债表的「开账未分配利润」会倒算出来（等于还没分清的差额）。',
                      {'line': 7, 'item': 10, 'party': 14, 'no': 20, 'amt': 13, 'note': 24, 'tip': 36},
                      'A4', TAB_GRAY, note_h=84, hdr_h=48, fmts={'no': TEXT, 'amt': MONEY})
    for r in range(R0, QC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        it, ok = c('item_i'), c('ok')
        a = c('amt')
        v = lambda name, sign='': f'=IF(AND({ok}=1,{it}={QC_ITEMS.index(name) + 1}),{sign}{a},0)'
        f = {
            'line_i': '=' + line_given(c('line'), 5),
            'unit_i': f'=IF({c("line_i")}=0,0,{unit_of(c("line_i"))})',
            'item_i': '=' + code_of(tr(c('item')), QC_ITEMS),
            'party_i': '=' + idx(c('party'), '单位'),
            'okey': '=' + order_key(c('no')),
            'ok': f'=IF(AND({c("line_i")}>0,{it}>0,ISNUMBER({a})),1,0)',
            'ar': (f'=IF({ok}=0,0,IF({it}={QC_ITEMS.index("应收账款") + 1},{a},IF({it}={QC_ITEMS.index("预收账款") + 1},-{a},0)))'),
            'ap': (f'=IF({ok}=0,0,IF({it}={QC_ITEMS.index("应付账款") + 1},{a},IF({it}={QC_ITEMS.index("预付账款") + 1},-{a},0)))'),
            'o': (f'=IF({ok}=0,0,IF({it}={QC_ITEMS.index("其他应收") + 1},{a},IF({it}={QC_ITEMS.index("其他应付") + 1},-{a},0)))'),
            'loan': v('借款'),
            'taxv': v('应交税费'),
            'cap': v('股东投入'),
            'ic': v('板块往来'),
            'tip': codechain([
                (f'{tr(c("line"))}=""', '没选业务线'),
                (f'{c("line_i")}=0', '业务线只能选 家纺、非主营、家具、窗帘、共同'),
                (f'{tr(c("item"))}=""', '没选项目'),
                (f'{it}=0', '项目不在清单里'),
                (f'NOT(ISNUMBER({a}))', '金额没填或不是数字'),
                (f'AND({tr(c("party"))}<>"",{c("party_i")}=0)', '往来单位不在【往来单位】表'),
                (f'AND({tr(c("no"))}<>"",{c("okey")}=0)', '注意：订单号不在【订单明细】（应收只算在业务线合计，按订单列不出来）'),
                (f'AND(OR({it}={QC_ITEMS.index("应付账款") + 1},{it}={QC_ITEMS.index("预付账款") + 1}),{tr(c("party"))}="")',
                 '注意：没填往来单位（记在「未指定单位」）'),
                (f'AND(OR({it}={QC_ITEMS.index("其他应收") + 1},{it}={QC_ITEMS.index("其他应付") + 1},{it}={QC_ITEMS.index("借款") + 1}),'
                 f'{tr(c("party"))}="")', '注意：其他往来、借款最好填往来单位（不然往来单位表列不出来）'),
                (f'AND({it}={QC_ITEMS.index("应交税费") + 1},税费口径码=2)', '注意：税费口径是实缴，期初应交税费不用（交的时候直接算费用）'),
                (f'AND(N({a})<0,{it}<>{QC_ITEMS.index("板块往来") + 1})', '注意：金额填正数（预收、预付、其他应付另选项目）'),
            ], empty_if=f'AND({tr(c("line"))}="",{tr(c("item"))}="",{a}="",{tr(c("party"))}="",{tr(c("no"))}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, QC_HIDDEN, {k: MONEY for k in ('ar', 'ap', 'o', 'loan', 'taxv', 'cap', 'ic')})
    finish(ws, C, QC_HIDDEN, C['tip'], QC1, last)
    print_to_last(ws, [C['line'], C['item'], C['amt']], C['err'], last, QC1)
    dv(ws, '=L_业务线5', f'{C["line"]}{R0}:{C["line"]}{QC1}')
    dv(ws, ','.join(QC_ITEMS), f'{C["item"]}{R0}:{C["item"]}{QC1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{QC1}', warn=True)


# ===================================================================== 销项发票、进项发票
def _inv(ws, kind):
    xp = kind == 'xp'
    C, spec, inputs_, hidden, r1 = (XPc, XP_COLS, XP_INPUT, XP_HIDDEN, XP1) if xp else (JPc, JP_COLS, JP_INPUT, JP_HIDDEN, JP1)
    last = list_sheet(ws, spec, C, inputs_, hidden, r1, f'{CO} · {"销项发票（开给客户的）" if xp else "进项发票（供应商开来的）"}',
                      (('开出去的每张票一行；一张票对好几个订单，就写几行（发票号码一样，订单号、价税合计分开写）。业务线空着＝按订单的。'
                        '税额自动＝价税合计÷(1＋税率)×税率，不一样就改。红冲填负数，作废的状态填作废（不算）。发票只用来跟踪开票，不影响利润和资金。')
                       if xp else
                       ('收到的每张票一行；月底一张票对好几笔采购、好几个订单，就写几行（发票号码一样，订单号、价税合计分开写），'
                        '对不上订单的先只写业务线。销方填【往来单位】的名称（报表按供应商比应到票、已到票）。认证抵扣填已认证／未认证。'
                        '税额自动算，不一样就改。发票只用来跟踪，不会自动算成本，也不会少钱。')),
                      dict({'date': 11, 'comp': 9, 'cus' if xp else 'sup': 16, 'no': 14, 'ono': 20, 'line': 7, 'total': 12, 'rate': 7,
                            'tax': 10, 'kind': 8, 'state': 6, 'note': 16, 'tip': 34}, **({} if xp else {'auth': 8})),
                      'B4', TAB_PURPLE, note_h=60, hdr_h=48, calc=XP_CALC if xp else JP_CALC,
                      fmts={'date': DATE, 'no': TEXT, 'ono': TEXT, 'total': MONEY, 'rate': '0%'})
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ok = c('ok')
        lg = line_given(c('line'), 5)
        calc_cell(ws, r, C['tax'], f'=IF(AND(ISNUMBER({c("total")}),ISNUMBER({c("rate")})),ROUND({c("total")}/(1+{c("rate")})*{c("rate")},2),"")',
                  MONEY)
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'comp_i': '=' + idx(c('comp'), '公司'),
            'okey': '=' + order_key(c('ono')),
            'line_i': f'=IF({lg}>0,{lg},IF({c("okey")}>0,INDEX(订单业务线码,{c("okey")}),0))',
            'ok': f'=IF(AND({c("date_u")}>=开账日,ISNUMBER({c("total")}),{tr(c("state"))}<>"作废"),1,0)',
            'mi': f'=IF({ok}=0,0,YEAR({c("date_u")})*100+MONTH({c("date_u")}))',
            'tax_u': f'=IF({ok}=0,0,N({c("tax")}))',
        }
        checks = datechecks(c('date'), '开票日期', '（开账以前的票，不算）') + [
            (f'NOT(ISNUMBER({c("total")}))', '价税合计没填或不是数字'),
            (f'OR({nonnum(c("rate"))},{nonnum(c("tax"))})', '税率、税额要填数字'),
            (f'AND({tr(c("state"))}<>"",{tr(c("state"))}<>"正常",{tr(c("state"))}<>"作废")', '状态填 正常 或 作废'),
            (f'AND({tr(c("line"))}<>"",{lg}=0)', '业务线只能选 家纺、非主营、家具、窗帘、共同'),
            (f'AND({tr(c("ono"))}<>"",{c("okey")}=0)', '注意：订单号不在【订单明细】'),
            (f'{tr(c("comp"))}=""', '注意：没填' + ('开票公司' if xp else '收票公司')),
            (f'{c("comp_i")}=0', '注意：公司不在【基础资料】③'),
            (f'{tr(c("no"))}=""', '注意：没填发票号码'),
            (f'{c("line_i")}=0', '注意：没填业务线、也没对上订单（发票汇总算在「未分」）'),
        ]
        if not xp:
            f['sup_i'] = '=' + idx(c('sup'), '单位')
            f['auth_u'] = f'=IF(AND({ok}=1,{tr(c("auth"))}="已认证"),{c("tax_u")},0)'
            checks += [(f'AND({tr(c("sup"))}<>"",{c("sup_i")}=0)', '注意：销方不在【往来单位】（按供应商比不到）'),
                       (f'AND({tr(c("auth"))}<>"",{tr(c("auth"))}<>"已认证",{tr(c("auth"))}<>"未认证")', '注意：认证抵扣填 已认证 或 未认证')]
        f['tip'] = codechain(checks, empty_if=f'AND({c("date")}="",{tr(c("no"))}="",{c("total")}="",{tr(c("comp"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, hidden, {'date_u': DATE, 'tax_u': MONEY, 'auth_u': MONEY})
    finish(ws, C, hidden, C['tip'], r1, last)
    print_to_last(ws, [C['date'], C['no']], C['err'], last, r1)
    dv(ws, '=L_公司', f'{C["comp"]}{R0}:{C["comp"]}{r1}', warn=True)
    dv(ws, '=L_业务线5', f'{C["line"]}{R0}:{C["line"]}{r1}')
    dv(ws, ','.join(INV_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{r1}')
    dv(ws, ','.join(INV_STATES), f'{C["state"]}{R0}:{C["state"]}{r1}')
    if not xp:
        dv(ws, '=L_单位', f'{C["sup"]}{R0}:{C["sup"]}{r1}', warn=True)
        dv(ws, ','.join(AUTH), f'{C["auth"]}{R0}:{C["auth"]}{r1}')
