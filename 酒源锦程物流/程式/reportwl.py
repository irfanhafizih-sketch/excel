"""Build the report book (报表本): 首页, 运费结算单 (her format, 150 lines, the totals and signature block follow the last line),
运费结算表 (per customer), 应付对账单 (repair shops and other suppliers), 月度汇总表, 单车月度汇总表 (per truck, the 锦程 trucks
together when 首页 picks 锦程物流), 司机工资汇总 (the selected salary month in the columns of 工资子表, the driver's balance and
warning), 司机工资年度汇总, 月度利润表, 年度利润表.
ext=True reads the entry book through an external link ('[1]表名'!), ext=False reads local sheets (merged copy)."""
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Font, Alignment, Border, Side
from rbasewl import *
from layoutwl import _letters
import ledgerwl
import guidewl

TABS = {HOME: TAB_NAVY, JSD: TAB_PURPLE, JSB: TAB_PURPLE, YFD: TAB_PURPLE, YH: TAB_GREEN, DC: TAB_GREEN, GZH: TAB_GREEN,
        GZN: TAB_GREEN, LR: TAB_BLUE, NR: TAB_BLUE, RSM: TAB_GRAY}
F_SONG = Font(name='宋体', size=11)
F_SONG_B = Font(name='宋体', size=11, bold=True)
F_SONG_T = Font(name='宋体', size=18, bold=True)
N_JSD, N_YFD = 150, 200
N_LIST_C, N_LIST_V, N_LIST_D = 120, 60, 40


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
    ledgerwl.build_td(s[TD], r)
    ledgerwl.build_jd(s[JD], r)
    ledgerwl.build_lb(s[LB], r)
    build_lr(s[LR], r)
    build_jsd(s[JSD], r)
    build_jsb(s[JSB], r)
    build_yfd(s[YFD], r)
    build_yh(s[YH], r)
    build_dc(s[DC], r)
    build_gz(s[GZH], r)
    build_gn(s[GZN], r)
    build_nr(s[NR], r)
    build_home(s[HOME], r)
    guidewl.report_guide(s[RSM])
    for n in HIDDEN:
        s[n].sheet_state = 'hidden'
    clash = set(NAMES) & set(wb.defined_names.keys())
    assert not clash, clash
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def dv(ws, formula1, sqref):
    d = DataValidation(type='list', formula1=formula1.lstrip('='), allow_blank=True)
    d.showErrorMessage = False
    ws.add_data_validation(d)
    d.add(sqref)


def compact(name, cnt):
    """local dropdown list (a data validation list cannot point at another book)"""
    return f'OFFSET(INDEX({name},1),0,0,MAX(1,{cnt}),1)'


def money(ws, x, c, f, fm=NUM2, font=None):
    cell = plain(ws, x, c, f, fm)
    if font:
        cell.font = font
    return cell


def cn_int(n):
    """人民币大写 of the integer n (1 ≤ n < 1E12), without TEXT(…,"[DBNum2][$-804]0"): WPS and Excel write that one digit at a
    time (272788 → 贰柒贰柒捌捌, her 11-11 report book), only LibreOffice adds the units. Every digit gets its unit (a zero is a
    space and loses its unit), TRIM merges the spaces, a space left before 亿／万 goes, the other spaces become 零:
    10100 → 壹万零壹佰, 1000500 → 壹佰万零伍佰, 103600 → 壹拾万叁仟陆佰 (万位是 0、千位不是 0：不写零也可以).
    Plain MID / SUBSTITUTE / TRIM, so Excel, WPS and LibreOffice give the same text."""
    T = '" 壹贰叁肆伍陆柒捌玖"'
    dig = lambda k: f'MID({T},INT(MOD({n},{10 ** (13 - k)})/{10 ** (12 - k)})+1,1)'
    unit = {1: '"仟"', 2: '"佰"', 3: '"拾"', 4: f'IF({n}>=100000000,"亿","")', 5: '"仟"', 6: '"佰"', 7: '"拾"',
            8: f'IF(MOD(INT({n}/10000),10000)>0,"万","")', 9: '"仟"', 10: '"佰"', 11: '"拾"'}
    raw = '&'.join(dig(k) + ('&' + unit[k] if k in unit else '') for k in range(1, 13))
    s1 = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({raw}," 仟"," ")," 佰"," ")," 拾"," ")'
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({s1})," 亿","亿")," 万","万")," ","零")'


def upper(x):
    """人民币大写 of ABS(x): 捌万肆仟壹佰玖拾玖元伍角整 (角、分 are one digit: MID of the digit list)"""
    c = f'ROUND(ABS({x})*100,0)'
    yuan, jiao, fen = f'INT({c}/100)', f'INT(MOD({c},100)/10)', f'MOD({c},10)'
    D = lambda v: f'MID("零壹贰叁肆伍陆柒捌玖",{v}+1,1)'
    return (f'IF({c}=0,"零元整",IF({x}<0,"负","")&IF({yuan}>0,{cn_int(yuan)}&"元","")&IF(MOD({c},100)=0,"整",'
            f'IF({jiao}>0,{D(jiao)}&"角",IF({yuan}>0,"零",""))&IF({fen}>0,{D(fen)}&"分","整")))')


def listing_head(ws, last, title_f, note_text, line3, note_h=40):
    title(ws, title_f, last)
    note(ws, note_text, last, height=note_h)
    c = ws['A3']
    c.value = line3
    c.font = F_SECTION


def list_rows(ws, cols, cum, lb_prefix, list0, nrows, hid, tot_row):
    """k-th listing row shows the 列表 row whose running count `cum` reaches k. cols: (col, header, width, fmt, key|callable, total?)"""
    for k in range(1, nrows + 1):
        x = list0 + k - 1
        helper(ws, x, hid, f'=IFERROR(MATCH({k},{cum},0),0)', INT)
        i = f'${hid}{x}'
        for c, h, w, fm, key, tot in cols:
            if key == 'K':
                v = f'=IF({i}=0,"",{k})'
            elif callable(key):
                v = f'=IF({i}=0,"",{key(i)})'
            else:
                v = f'=IF({i}=0,"",INDEX({lb_prefix}{key},{i}))'
            nob(plain(ws, x, c, v, fm))
    last_c = cols[-1][0]
    lined(ws, f'A{list0}:{last_c}{list0 + nrows - 1}', f'${hid}{list0}>0')
    ws.column_dimensions[hid].hidden = True
    total(ws, tot_row, cols[0][0], '合计')
    for c, h, w, fm, key, tot in cols[1:]:
        if tot:
            total(ws, tot_row, c, f'=SUM({c}{list0}:{c}{list0 + nrows - 1})', fm)
        else:
            total(ws, tot_row, c)
    return list0 + nrows - 1


# ===================================================================================== 月度利润表
LR_ROWS = [  # (label, kind, payload)
    ('一、营业收入', 'sum', [2, 3]), ('　　运费收入', 'line', 1), ('　　其他收入', 'line', 2),
    ('二、营业成本', 'head', None)] + [('　　' + PL[i - 1], 'line', i) for i in PL_COST] + [
    ('　营业成本合计', 'sumlines', PL_COST), ('三、毛利', 'gp', None),
    ('四、期间费用', 'head', None)] + [('　　' + PL[i - 1], 'line', i) for i in PL_ADMIN] + [
    ('　期间费用合计', 'sumlines', PL_ADMIN), ('五、利润总额', 'profit', None), ('六、所得税费用（估算）', 'tax', None),
    ('七、净利润', 'net', None), ('毛利率', 'gpr', None), ('净利率', 'npr', None)]


def pl_value(r, line, lo, hi, cofilter=True):
    """one 利润表 line for the months lo..hi (yyyymm), with the 首页 company filter"""
    ys, fy, zj, gj = r.ys, r.fy, r.zj, r.gj
    cy = (',' + co(ys('co_i'))) if cofilter else ''
    cf = (',' + co(fy('co_i'))) if cofilter else ''
    cz = (',' + co(zj('co_i'))) if cofilter else ''
    ct = (',' + co('td_co')) if cofilter else ''
    yr = lambda rng: f'{rng},">="&{lo},{rng},"<="&{hi}'
    zline = f'SUMIFS({zj("net")},{zj("pl")},{line},{yr(zj("ym"))}{cz})'
    if line == 1:
        return f'SUMIFS({ys("amt")},{yr(ys("ym"))}{cy})'
    if line == 2:
        return zline
    parts = [f'-{zline}']
    if line == 3:
        parts.append(f'SUMIFS(td_hs,{yr("td_ym")}{ct})')
        parts.append(f'IF(公司选=0,SUMIFS({gj("nodrv")},{yr(gj("mk"))}),0)')
    if line == 12:
        parts.append(f'SUMIFS({ys("rb")},{yr(ys("ym"))}{cy})')
    for k, ln in FY_PL.items():
        if ln == line:
            parts.append(f'SUMIFS({fy(k)},{yr(fy("ym"))}{cf})')
    return '+'.join(parts).replace('+-', '-')


def pl_block(ws, x0, colmap, r):
    """writes the 利润表 rows from row x0; colmap: column -> (lo, hi) month keys. Returns {label: row}"""
    rows = {}
    line_row = {}
    for j, (lab, kind, pay) in enumerate(LR_ROWS):
        x = x0 + j
        rows[lab] = x
        if kind == 'line':
            line_row[pay] = x
        c0 = plain(ws, x, 'A', lab)
        if kind in ('sum', 'head', 'gp', 'profit', 'net') or lab.startswith('　营业') or lab.startswith('　期间'):
            c0.font = F_TOTAL
    for j, (lab, kind, pay) in enumerate(LR_ROWS):
        x = x0 + j
        for c, (lo, hi) in colmap.items():
            fm = NUM2
            if kind == 'line':
                f = '=' + pl_value(r, pay, lo, hi)
            elif kind == 'sum':
                f = f'={c}{line_row[1]}+{c}{line_row[2]}'
            elif kind == 'head':
                continue
            elif kind == 'sumlines':
                f = '=' + '+'.join(f'{c}{line_row[i]}' for i in pay)
            elif kind == 'gp':
                f = f'={c}{rows["一、营业收入"]}-{c}{rows["　营业成本合计"]}'
            elif kind == 'profit':
                f = f'={c}{rows["三、毛利"]}-{c}{rows["　期间费用合计"]}'
            elif kind == 'tax':
                f = f'=ROUND(MAX({c}{rows["五、利润总额"]},0)*税率,2)'
            elif kind == 'net':
                f = f'={c}{rows["五、利润总额"]}-{c}{rows["六、所得税费用（估算）"]}'
            elif kind == 'gpr':
                f = f'=IF({c}{rows["一、营业收入"]}=0,"",{c}{rows["三、毛利"]}/{c}{rows["一、营业收入"]})'
                fm = PCT
            else:
                f = f'=IF({c}{rows["一、营业收入"]}=0,"",{c}{rows["七、净利润"]}/{c}{rows["一、营业收入"]})'
                fm = PCT
            cell = plain(ws, x, c, f, fm)
            if kind in ('sum', 'sumlines', 'gp', 'profit', 'net'):
                cell.font = F_TOTAL
    return rows


def build_lr(ws, r):
    last = 'N'
    title(ws, '=公司名&" · 利润表（月度 · "&选年&"年 · "&公司文字&"）"', last)
    note(ws, '收入、成本按发生的月份：运费按运费明细的日期；司机工资按趟（保底的按月）；司机费用、资金台帐的费用按日期。预支款、付欠款、收运费、'
             '备用金拨入都是资金往来，不算利润。所得税按①设置的税率估算（亏损不算）。年份、公司在【首页】改。', last, height=36)
    heads(ws, 4, 'A', ['项目'] + [f'{m}月' for m in range(1, 13)] + ['全年合计'], height=24)
    widths(ws, {'A': 30, **{CL(1 + m): 11 for m in range(1, 13)}, 'N': 13})
    colmap = {CL(1 + m): (f'(选年*100+{m})', f'(选年*100+{m})') for m in range(1, 13)}
    colmap['N'] = ('(选年*100+1)', '(选年*100+12)')
    rows = pl_block(ws, 5, colmap, r)
    lined(ws, f'A5:N{4 + len(LR_ROWS)}', 'TRUE')
    ws.freeze_panes = 'B5'
    landscape(ws)
    ROWS['lr'] = rows


# ===================================================================================== 年度利润表
def build_nr(ws, r):
    hdr = ['年份', '营业收入', '其中：运费收入', '其他收入'] + [PL[i - 1] for i in PL_COST] + ['营业成本合计', '毛利', '毛利率', '期间费用',
                                                                                  '利润总额', '所得税费用（估算）', '净利润', '净利率']
    last = CL(len(hdr))
    title(ws, '=公司名&" · 利润表（年度汇总 · "&公司文字&"）"', last)
    note(ws, '一行一年（开账那年起 10 年），口径跟月度利润表一样；公司在【首页】改。', last, height=24)
    heads(ws, 4, 'A', hdr, height=44)
    widths(ws, {'A': 8, **{CL(i): 11 for i in range(2, len(hdr) + 1)}})
    col = {h: CL(i + 1) for i, h in enumerate(hdr)}
    for j in range(10):
        x = 5 + j
        y = f'(YEAR(开账)+{j})'
        lo, hi = f'({y}*100+1)', f'({y}*100+12)'
        plain(ws, x, 'A', f'={y}', INT)
        v = {1: pl_value(r, 1, lo, hi), 2: pl_value(r, 2, lo, hi)}
        money(ws, x, col['其中：运费收入'], '=' + v[1])
        money(ws, x, col['其他收入'], '=' + v[2])
        money(ws, x, col['营业收入'], f'={col["其中：运费收入"]}{x}+{col["其他收入"]}{x}')
        for i in PL_COST:
            money(ws, x, col[PL[i - 1]], '=' + pl_value(r, i, lo, hi))
        cs = '+'.join(f'{col[PL[i - 1]]}{x}' for i in PL_COST)
        money(ws, x, col['营业成本合计'], f'={cs}', font=F_TOTAL)
        money(ws, x, col['毛利'], f'={col["营业收入"]}{x}-{col["营业成本合计"]}{x}', font=F_TOTAL)
        money(ws, x, col['毛利率'], f'=IF({col["营业收入"]}{x}=0,"",{col["毛利"]}{x}/{col["营业收入"]}{x})', PCT)
        money(ws, x, col['期间费用'], '=' + '+'.join(pl_value(r, i, lo, hi) for i in PL_ADMIN))
        money(ws, x, col['利润总额'], f'={col["毛利"]}{x}-{col["期间费用"]}{x}', font=F_TOTAL)
        money(ws, x, col['所得税费用（估算）'], f'=ROUND(MAX({col["利润总额"]}{x},0)*税率,2)')
        money(ws, x, col['净利润'], f'={col["利润总额"]}{x}-{col["所得税费用（估算）"]}{x}', font=F_TOTAL)
        money(ws, x, col['净利率'], f'=IF({col["营业收入"]}{x}=0,"",{col["净利润"]}{x}/{col["营业收入"]}{x})', PCT)
    ws.freeze_panes = 'B5'
    landscape(ws)
    ROWS['nr'] = dict(row0=5, col=col)


# ===================================================================================== 运费结算单
JSD_COLS = ['日期', '车牌号', '客户', '起运地', '到达地', '货物名称', '发货数量', '收货数量', '运费单价', '运费合计']
JSD_W = dict(zip('ABCDEFGHIJ', [16, 11, 28, 12, 12, 18, 12, 12, 10, 14]))
JSD_AL = dict(zip('ABCDEFGHIJ', ['center'] * 6 + ['right'] * 4))
# her original 运费结算单 (原版 2026-11-04): colours, fonts, borders
J_NAVY, J_BLUE, J_LBL, J_VAL, J_ZEBRA, J_LINE, J_AMT = 'FF1F4E79', 'FF4472C4', 'FFD9E2F3', 'FFFFF2CC', 'FFF2F7FD', 'FFB4C6E7', 'FF417FF9'
J_SIDE = Side(style='thin', color=J_LINE)
J_BOX = Border(left=J_SIDE, right=J_SIDE, top=J_SIDE, bottom=J_SIDE)
JF = Font(name=FONT, size=10)
JF_LBL = Font(name=FONT, size=10, bold=True, color=J_NAVY)
JF_WHITE = Font(name=FONT, size=10, color='FFFFFFFF')
JF_HEAD = Font(name=FONT, size=10, bold=True, color='FFFFFFFF')
J_MONEY = '#,##0.00;-#,##0.00;0.00'
J_QTY = '#,##0.0000;-#,##0.0000;""'
J_PRICE = '#,##0.00;-#,##0.00;""'
PAD = '　'                                    # 全形空格：「日期：」补到跟「托运单位（签章）：」一样长，看起来靠左
SIGN_L, SIGN_R, SIGN_D = '托运单位（签章）：', '承运单位（签章）：', '日期：' + PAD * 6
JSD_IN = dict(plate='Q3', co='Q4', inv0='Q5', inv1='Q6')       # 选填（右边，不印出来）
# the totals block that follows the last line: kind (column K) -> blocks (first col, last col, fill, font)
J_BLOCKS = {
    2: [('A', 'F', J_VAL, None), ('G', 'G', J_VAL, None), ('H', 'H', J_VAL, None), ('I', 'I', J_VAL, None), ('J', 'J', J_VAL, 'black')],
    3: [('A', 'B', J_LBL, 'label'), ('C', 'J', J_VAL, None)],
    4: [('A', 'A', J_LBL, 'label'), ('B', 'C', J_VAL, None), ('D', 'D', J_LBL, 'label'), ('E', 'G', J_VAL, None),
        ('H', 'H', J_LBL, 'label'), ('I', 'J', J_VAL, 'black')],
    6: [('A', 'E', None, 'bold'), ('F', 'J', None, 'bold')],
}
J_BLOCKS[5] = J_BLOCKS[4]
J_BLOCKS[7] = J_BLOCKS[6]


def jsd_cell(ws, ref, value=None, fill_=None, font=None, al='center', fmt=None, border=True):
    c = ws[ref]
    if value is not None:
        c.value = value
    c.font = font or JF
    if fill_:
        c.fill = fill(fill_)
    c.alignment = Alignment(horizontal=al, vertical='center', shrink_to_fit=True)
    if border:
        c.border = J_BOX
    if fmt:
        c.number_format = fmt
    return c


def jsd_merged(ws, rng_, value=None, fill_=None, font=None, al='center', fmt=None):
    """merged cell: every cell of the range gets the border (and fill), the value sits in the first one"""
    ws.merge_cells(rng_)
    first = rng_.split(':')[0]
    for row in ws[rng_]:
        for c in row:
            jsd_cell(ws, c.coordinate, value if c.coordinate == first else None, fill_, font, al, fmt)
    return ws[first]


def jsd_formats(ws, x0, x1):
    """borders and fills of the lines and of the totals block (conditional formatting on the kind in column K): a block of
    several cells only has its outer border, so it looks like one merged cell (the block moves with the last line, so it can't be
    merged). The rules don't overlap (one kind per row), LibreOffice and WPS show them the same way."""
    K = f'$K{x0}'
    rng_ = lambda cols: ' '.join(f'{c}{x0}:{c}{x1}' for c in cols)
    fonts = {None: None, 'label': Font(color=J_NAVY), 'black': Font(color='FF000000'), 'bold': Font(bold=True)}
    cols = 'ABCDEFGHIJ'
    ws.conditional_formatting.add(rng_(cols), FormulaRule(formula=[f'AND({K}=1,MOD(ROW(),2)=0)'], border=J_BOX, fill=fill(J_ZEBRA)))
    ws.conditional_formatting.add(rng_(cols), FormulaRule(formula=[f'AND({K}=1,MOD(ROW(),2)=1)'], border=J_BOX))
    done = set()
    for kind, blocks in J_BLOCKS.items():
        key = id(blocks)
        if key in done:
            continue
        done.add(key)
        kinds = [k for k, b in J_BLOCKS.items() if b is blocks]
        cond = f'{K}={kinds[0]}' if len(kinds) == 1 else 'OR(' + ','.join(f'{K}={k}' for k in kinds) + ')'
        groups = {}
        for c1, c2, fl, fo in blocks:
            for c in cols[cols.index(c1):cols.index(c2) + 1]:
                sides = 'tb' + ('l' if c == c1 else '') + ('r' if c == c2 else '')
                groups.setdefault((sides, fl, fo), []).append(c)
        for (sides, fl, fo), cs in groups.items():
            b = Border(left=J_SIDE if 'l' in sides else None, right=J_SIDE if 'r' in sides else None, top=J_SIDE, bottom=J_SIDE)
            ws.conditional_formatting.add(rng_(cs), FormulaRule(formula=[cond], border=b, fill=fill(fl) if fl else None, font=fonts[fo]))


def build_jsd(ws, r):
    """her original 运费结算单 (screenshot): title, dates and customer, 托运方 (name only), 承运方, the lines, then 合计, 大写,
    欠款, 开票 and 签章 right under the last line. 车牌、公司、开票金额 and the hints are on the right (not printed)."""
    ys, zj = r.ys, r.zj
    ws.sheet_view.showGridLines = False
    widths(ws, JSD_W)
    S = f"'{JSD}'!"
    # ---- header
    jsd_merged(ws, 'A1:J1', '运费结算单', J_NAVY, Font(name=FONT, size=16, bold=True, color='FFFFFFFF'))
    ws.row_dimensions[1].height = 32
    for ref, lab in (('A2', '开始日期'), ('D2', '结束日期'), ('G2', '客户')):
        jsd_cell(ws, ref, lab, J_LBL, JF_LBL)
    jsd_merged(ws, 'B2:C2', None, J_VAL, JF, fmt=YMD)
    jsd_merged(ws, 'E2:F2', None, J_VAL, JF, fmt=YMD)
    jsd_merged(ws, 'H2:J2', None, J_VAL, Font(name=FONT, size=10, bold=True))
    for x, lab in ((4, '托运方'), (5, '承运方')):
        jsd_cell(ws, f'A{x}', lab, J_BLUE, JF_WHITE)
        jsd_merged(ws, f'B{x}:J{x}', None, 'FFFFFFFF', JF, al='left')
    for i, h in enumerate(JSD_COLS):
        jsd_cell(ws, f'{CL(1 + i)}6', h, J_BLUE, JF_HEAD)
    for x, h in ((2, 22), (3, 18), (4, 22), (5, 22), (6, 24)):
        ws.row_dimensions[x].height = h
    # ---- 选填 and hints (right of the hidden helper columns, outside the print area)
    widths(ws, {'P': 14, 'Q': 20, 'R': 44})
    jsd_merged(ws, 'P2:R2', '选填（右边这几格和下面的提示都不印出来）', J_LBL, JF_LBL)
    for ref, lab, note_, fmt in (('3', '车牌号', '空着＝全部车（按车牌选的，期初欠款、本期收款不分车，不算）', None),
                                 ('4', '公司（承运方）', '空着＝全部；锦程两台车合在一起出单就选锦程物流', None),
                                 ('5', '上期开票金额', '印在下面「上期开票金额」', J_MONEY),
                                 ('6', '本期开票金额', '印在下面「本期开票金额」；累计开票＝上期＋本期', J_MONEY)):
        jsd_cell(ws, f'P{ref}', lab, J_LBL, JF_LBL)
        jsd_cell(ws, f'Q{ref}', None, J_VAL, JF, fmt=fmt)
        jsd_cell(ws, f'R{ref}', note_, None, F_NOTE, al='left', border=False)
    IN = lambda k: f'{S}${JSD_IN[k][0]}${JSD_IN[k][1:]}'
    items = [
        ('结算客户', f'=IF(TRIM({S}$H$2&"")="",0,IFERROR(MATCH({esc(tr(S + "$H$2"))},lb_pn,0),-1))', INT),
        ('结算客户lo', '=IF(结算客户=0,0,结算客户)', INT), ('结算客户hi', '=IF(结算客户=0,99999,结算客户)', INT),
        ('结算公司', f'=IF(TRIM({IN("co")}&"")="",0,IFERROR(MATCH({esc(tr(IN("co")))},lb_co,0),-1))', INT),
        ('结算公司lo', '=IF(结算公司=0,0,结算公司)', INT), ('结算公司hi', '=IF(结算公司=0,999,结算公司)', INT),
        ('结算车', f'=IF(TRIM({IN("plate")}&"")="",0,IFERROR(MATCH({esc(tr(IN("plate")))},lb_vn,0),-1))', INT),
        ('结算车lo', '=IF(结算车=0,0,结算车)', INT), ('结算车hi', '=IF(结算车=0,99999,结算车)', INT),
        ('结算起', f'=IF(ISNUMBER({S}$B$2),INT({S}$B$2),月初)', YMD),
        ('结算止', f'=IF(ISNUMBER({S}$E$2),INT({S}$E$2),月末)', YMD),
        ('结算总数', '=COUNT(td_sk)', INT),
        ('结算行数', f'=MIN({N_JSD},结算总数)', INT),
        ('结算没运费', '=SUM(td_miss)', INT),
        ('结算末行', '=6+结算行数+9', INT),
        ('结算上期开票', f'=N({IN("inv0")})', NUM2),
        ('结算本期开票', f'=N({IN("inv1")})', NUM2),
    ]
    hidden_names(ws, items, 'Y', 'Z')
    yc = lambda rng, lo, hi: f'{rng},">="&{lo},{rng},"<="&{hi}'
    filt_y = f'{yc(ys("cus_i"), "结算客户lo", "结算客户hi")},{yc(ys("co_i"), "结算公司lo", "结算公司hi")},{yc(ys("plate_i"), "结算车lo", "结算车hi")}'
    filt_z = f'{yc(zj("cus_i"), "结算客户lo", "结算客户hi")},{yc(zj("co_i"), "结算公司lo", "结算公司hi")}'
    ar0 = f'IF(OR(结算车>0,结算公司>0),0,IF(结算客户>0,N(INDEX({r.dw("ar0")},结算客户)),IF(结算客户=0,SUM({r.dw("ar0")}),0)))'
    more = [
        ('结算期初', (f'={ar0}+SUMIFS({ys("amt")},{ys("ym")},">0",{ys("du")},"<"&结算起,{filt_y})'
                      f'-IF(结算车>0,0,SUMIFS({zj("net")},{zj("typ")},{T_RCV},{zj("ym")},">0",{zj("du")},"<"&结算起,{filt_z}))'), NUM2),
        ('结算本期运费', f'=SUMIFS({ys("amt")},{ys("ym")},">0",{ys("du")},">="&结算起,{ys("du")},"<="&结算止,{filt_y})', NUM2),
        ('结算收款', (f'=IF(结算车>0,0,SUMIFS({zj("net")},{zj("typ")},{T_RCV},{zj("ym")},">0",{zj("du")},">="&结算起,'
                      f'{zj("du")},"<="&结算止,{filt_z}))'), NUM2),
        ('结算欠款', '=结算期初+结算本期运费-结算收款', NUM2),
        # 承运方 = the company of the first listed trip whose company is in ② (td_co 0 would make INDEX return the whole column)
        ('结算承运方', ('=IF(结算公司>0,INDEX(lb_cofull,结算公司),IF(结算行数=0,"",IFERROR(INDEX(lb_cofull,INDEX(td_co,'
                        'MATCH(_xlfn.MINIFS(td_sk,td_co,">0"),td_sk,0))),"")))'), None),
        ('结算大写', '=' + upper(f'SUM($O$7:$O${6 + N_JSD + 11})'), None),
    ]
    hidden_names(ws, more, 'W', 'X')
    ws['B4'] = f'=IF(TRIM({S}$H$2&"")="","全部客户",TRIM({S}$H$2&""))'
    ws['B5'] = '=结算承运方'
    # ---- hints
    jsd_merged(ws, 'P8:R8', '提示（不印出来）', J_LBL, JF_LBL)
    hints = [
        ('="明细共"&结算总数&"条"&IF(结算总数>结算行数,"：只列了前' + str(N_JSD) + '条，请缩短日期范围分批结算","")', F_PLAIN),
        ('=IF(结算没运费>0,"另有"&结算没运费&"趟没有运费单价（没列出来），先在录入本【运费明细】补上","")', F_WARN),
        ('=IF(结算车>0,"按车牌选的：期初累计欠款、本期收款不分车，没算","")', F_WARN),
        ('=IF(结算客户<0,"客户不在录入本【基础资料】⑥往来单位",IF(结算公司<0,"公司不在【基础资料】②公司",'
         'IF(结算车<0,"车牌号不在【基础资料】③车辆","")))', F_WARN),
    ]
    for j, (f, fo) in enumerate(hints):
        jsd_merged(ws, f'P{9 + j}:R{9 + j}', f, None, fo, al='left')
    jsd_merged(ws, 'P14:R17', ('开始、结束日期空着＝首页选的那个月；客户空着＝全部客户。明细最多 ' + str(N_JSD) +
                                   ' 条，合计、大写、欠款、开票和签章跟在最后一条下面；打印范围自动算到「日期」那一行，只印左边 A～J。'
                                   '没有运费单价的车次不列出来（上面会提示几趟）。'), FILL_NOTE.fgColor.rgb, F_NOTE, al='left')
    for row in ws['P14:R17']:
        for cc in row:
            cc.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
    # ---- lines and the totals block (kind in K: 1 line, 2 合计, 3 大写, 4 欠款, 5 开票, 6 签章, 7 日期)
    E = lambda k, t: f'INDEX({ys(k)},MAX(1,{t}))'
    x0, x1 = 7, 6 + N_JSD + 11
    tot_g, tot_h, tot_j = f'SUM($M${x0}:$M${x1})', f'SUM($N${x0}:$N${x1})', f'SUM($O${x0}:$O${x1})'
    fmts = {'A': YMD, 'C': J_MONEY, 'F': J_MONEY, 'G': J_QTY, 'H': J_QTY, 'I': J_PRICE, 'J': J_MONEY}
    for k in range(1, N_JSD + 12):
        x = 6 + k
        K, T = f'$K{x}', f'$L{x}'
        helper(ws, x, 'K', (f'=IF({k}<=结算行数,1,IF({k}=结算行数+1,2,IF({k}=结算行数+3,3,IF({k}=结算行数+5,4,IF({k}=结算行数+6,5,'
                            f'IF({k}=结算行数+8,6,IF({k}=结算行数+9,7,0)))))))'), INT)
        helper(ws, x, 'L', f'=IF({K}=1,MATCH(SMALL(td_sk,{k}),td_sk,0),0)', INT)
        helper(ws, x, 'M', f'=IF({K}=1,N({E("sn", T)}),0)', '0.00')
        helper(ws, x, 'N', f'=IF({K}=1,N({E("rn", T)}),0)', '0.00')
        helper(ws, x, 'O', f'=IF({K}=1,N({E("amt", T)}),0)', '0.00')
        num_ = lambda key: f'IF(ISNUMBER({E(key, T)}),{E(key, T)},"")'
        # a value can't run on into the next cell (it holds a formula), so every label and value sits in a cell wide enough
        ch = lambda *v: f'=CHOOSE({K}+1,"",' + ','.join(v) + ')'
        cells = {
            'A': ch(E('date', T), '""', '"运费合计（大写）"', '"期初累计欠款"', '"上期开票金额"', f'"{SIGN_L}"', f'"{SIGN_D}"'),
            'B': f'=IF({K}=1,{E("plate", T)}&"","")',
            'C': ch(f'{E("cus", T)}&""', '"合计（共"&结算行数&"条）"', '结算大写', '结算期初', '结算上期开票', '""', '""'),
            'D': ch(f'{E("src", T)}&""', '""', '""', '"本期收款金额"', '"本期开票金额"', '""', '""'),
            'E': f'=IF({K}=1,{E("dst", T)}&"","")',
            'F': ch(f'{E("goods", T)}&""', '""', '""', 'IF(结算车>0,"",结算收款)', '结算本期开票', f'"{SIGN_R}"', f'"{SIGN_D}"'),
            'G': ch(num_('sn'), tot_g, '""', '""', '""', '""', '""'),
            'H': ch(num_('rn'), tot_h, '""', '"累计欠款金额"', '"累计开票金额"', '""', '""'),
            'I': f'=IF({K}=1,{num_("price")},"")',
            'J': ch(num_('amt'), tot_j, '""', '结算欠款', '结算上期开票+结算本期开票', '""', '""'),
        }
        for cc, f in cells.items():
            cell = ws[f'{cc}{x}']
            cell.value = f
            cell.font = Font(name=FONT, size=10, color=J_AMT) if cc == 'J' else JF
            cell.alignment = Alignment(horizontal=JSD_AL[cc], vertical='center', shrink_to_fit=True)
            if cc in fmts:
                cell.number_format = fmts[cc]
        ws.row_dimensions[x].height = 20
    jsd_formats(ws, x0, x1)
    for cc in 'KLMNO':
        ws.column_dimensions[cc].hidden = True
    dv(ws, compact('lb_clist', 'MAX(lb_cfc)'), 'H2')
    dv(ws, compact('lb_co', f'COUNTIF(lb_co,"?*")'), JSD_IN['co'])
    dv(ws, compact('lb_vn', f'COUNTIF(lb_vn,"?*")'), JSD_IN['plate'])
    ws.freeze_panes = 'A7'
    landscape(ws)
    ws.print_title_rows = '6:6'
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$J$1:$J${x1 + 1},结算末行)"
    ROWS['jsd'] = dict(line0=7, inputs=JSD_IN)


# ===================================================================================== 运费结算表（每个客户）
def build_jsb(ws, r):
    last = 'M'
    listing_head(ws, last, '=公司名&" · 运费结算表（"&期间&" · "&公司文字&"）"',
                 '每个客户一行：月末未收＝月初未收＋本月运费－本月收款（收款在【资金台帐】记「收运费」）；回扣：运费明细每一趟的回扣，'
                 '付了在【资金台帐】记「支付回扣」。只列这个月或今年有数的客户。要给客户的明细用【运费结算单】。',
                 '="月份："&期间&"（在【首页】改）"')
    cols = [('A', '序号', 5, INT, 'K', False), ('B', '客户', 26, None, 'pn', False), ('C', '月初未收', 12, NUM2, 'm0', True),
            ('D', '本月趟数', 7, INT, 'n', True), ('E', '本月计费吨数', 10, TON, 'qty', True), ('F', '本月运费', 12, NUM2, 'amt', True),
            ('G', '本月收款', 12, NUM2, 'rcv', True), ('H', '月末未收', 12, NUM2, 'm1', True), ('I', '本年运费（到本月）', 12, NUM2, 'yamt', True),
            ('J', '本年收款（到本月）', 12, NUM2, 'yrcv', True), ('K', '本月回扣', 10, NUM2, 'rb', True),
            ('L', '本月已付回扣', 10, NUM2, 'rbpaid', True), ('M', '月末回扣未付', 11, NUM2, 'rbo', True)]
    for c, h, w, fm, key, tot in cols:
        head(ws, 5, c, h)
        ws.column_dimensions[c].width = w
    ws.row_dimensions[5].height = 30
    list_rows(ws, cols, 'lb_jfc', 'lb_', 7, N_LIST_C, 'O', 6)
    ws.freeze_panes = 'C7'
    landscape(ws)
    ROWS['jsb'] = dict(list0=7, tot=6)


# ===================================================================================== 应付对账单
def build_yfd(ws, r):
    fy, zj = r.fy, r.zj
    ws.sheet_view.showGridLines = False
    widths(ws, dict(zip('ABCDEFGH', [14, 30, 11, 9, 14, 12, 14, 13])))
    ws.merge_cells('A1:H1')
    c = ws['A1']
    c.value = '=公司名&" · 应付对账单"'
    c.font, c.alignment = F_SONG_T, A_HEAD
    ws.row_dimensions[1].height = 30
    for cc, t in [('A2', '单位'), ('D2', '开始日期'), ('F2', '结束日期')]:
        ws[cc] = t
        ws[cc].font = F_SONG_B
    ws.merge_cells('B2:C2')
    inp(ws, 2, 'B')
    inp(ws, 2, 'E', None, YMD)
    inp(ws, 2, 'G', None, YMD)
    S = f"'{YFD}'!"
    nms = [
        ('应付单位', f'=IF(TRIM({S}$B$2&"")="",IFERROR(MATCH(INDEX(lb_slist,1),lb_pn,0),0),IFERROR(MATCH({esc(tr(S + "$B$2"))},lb_pn,0),-1))', INT),
        ('应付起', f'=IF(ISNUMBER({S}$E$2),INT({S}$E$2),月初)', YMD),
        ('应付止', f'=IF(ISNUMBER({S}$G$2),INT({S}$G$2),月末)', YMD),
        ('应付行数', f'=MIN({N_YFD},COUNT(jd_k))', INT),
        ('应付总数', '=COUNT(jd_k)', INT),
        ('应付期初', (f'=IF(应付单位<=0,0,N(INDEX({r.dw("ap0")},应付单位))+SUMIFS({fy("unpaid")},{fy("payee_i")},应付单位,{fy("ym")},">0",'
                      f'{fy("du")},"<"&应付起)+SUMIFS({zj("net")},{zj("sup_i")},应付单位,{zj("typ")},{T_PAY},{zj("ym")},">0",{zj("du")},"<"&应付起))'),
         NUM2),
        ('应付末行', '=5+应付行数+6', INT),
        ('应付大写', '=' + upper('应付期初+SUM($M$6:$M$215)-SUM($N$6:$N$215)'), None),
    ]
    hidden_names(ws, nms, 'Y', 'Z')
    ws['A3'] = ('=IF(应付单位<=0,"单位不在【基础资料】⑥往来单位",INDEX(lb_pn,应付单位)&"：从"&TEXT(应付起,"yyyy-mm-dd")&"到"'
                '&TEXT(应付止,"yyyy-mm-dd")&"，挂账（司机费用里没付的）和付款（资金台帐「付欠款」）")')
    ws.merge_cells('A3:H3')
    ws['A3'].font = F_SONG
    for i, h in enumerate(['日期', '摘要', '车牌号', '驾驶员', '挂账（未付）', '付款', '付款账户', '欠他余额']):
        cc = ws.cell(4, 1 + i, h)
        cc.font, cc.alignment, cc.border = F_SONG_B, A_HEAD, BORDER
    for cc, v in [('A5', '期初'), ('B5', '期初未付'), ('H5', '=应付期初')]:
        cell = ws[cc]
        cell.value = v
        cell.font, cell.border = F_SONG_B, BORDER
    ws['H5'].number_format = NUM2
    for cc in 'CDEFG':
        ws[f'{cc}5'].border = BORDER
    FYR = lambda k, t: f'INDEX({fy(k)},MAX(1,MIN({N_FY},{t})))'
    ZJR = lambda k, t: f'INDEX({zj(k)},MAX(1,{t}-{N_FY}))'
    for k in range(1, N_YFD + 9):
        x = 5 + k
        K, T = f'$K{x}', f'$L{x}'
        helper(ws, x, 'K', (f'=IF({k}<=应付行数,1,IF({k}=应付行数+1,2,IF({k}=应付行数+2,3,IF({k}=应付行数+3,4,'
                            f'IF({k}=应付行数+5,5,IF({k}=应付行数+6,6,0))))))'), INT)
        helper(ws, x, 'L', f'=IF({K}=1,MATCH(SMALL(jd_k,{k}),jd_k,0),0)', INT)
        isf = f'{T}<={N_FY}'
        helper(ws, x, 'M', f'=IF({K}<>1,0,IF({isf},N({FYR("unpaid", T)}),0))', '0.00')
        helper(ws, x, 'N', f'=IF({K}<>1,0,IF({isf},0,-N({ZJR("net", T)})))', '0.00')
        helper(ws, x, 'O', f'=IF({K}<>1,0,{"应付期初" if k == 1 else f"O{x - 1}"}+M{x}-N{x})', '0.00')
        sm = (f'IF({isf},TRIM({FYR("summ", T)}&" "&{FYR("desc", T)}&IF({FYR("note", T)}&""="",""," "&{FYR("note", T)})),'
              f'TRIM({ZJR("summ", T)}&IF({ZJR("note", T)}&""="",""," "&{ZJR("note", T)})))')
        cells = {
            'A': f'=CHOOSE({K}+1,"",IF({isf},{FYR("date", T)},{ZJR("date", T)}),"本期合计","期末未付","大写","我方（签章）：","日期：")',
            'B': f'=CHOOSE({K}+1,"",{sm},"","",应付大写,"","")',
            'C': f'=IF({K}=1,IF({isf},{FYR("plate", T)},{ZJR("plate", T)})&"","")',
            'D': f'=IF({K}=1,IF({isf},{FYR("driver", T)},{ZJR("drv", T)})&"","")',
            'E': f'=CHOOSE({K}+1,"",IF($M{x}=0,"",$M{x}),SUM($M$6:$M$215),"","","对方（签章）：","日期：")',
            'F': f'=CHOOSE({K}+1,"",IF($N{x}=0,"",$N{x}),SUM($N$6:$N$215),"","","","")',
            'G': f'=IF({K}=1,IF({isf},"",{ZJR("acct", T)}&""),"")',
            'H': f'=CHOOSE({K}+1,"",$O{x},"",应付期初+SUM($M$6:$M$215)-SUM($N$6:$N$215),"","","")',
        }
        fmts = {'A': YMD, 'E': NUM2, 'F': NUM2, 'H': NUM2}
        for cc, f in cells.items():
            cell = ws[f'{cc}{x}']
            cell.value = f
            cell.font = F_SONG
            cell.alignment = Alignment(vertical='center', shrink_to_fit=True)
            if cc in fmts:
                cell.number_format = fmts[cc]
    rng_ = f'A6:H{5 + N_YFD + 8}'
    ws.conditional_formatting.add(rng_, FormulaRule(formula=['$K6=1'], border=BORDER))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=['OR($K6=2,$K6=3)'], border=BORDER, font=Font(bold=True)))
    for cc in 'KLMNO':
        ws.column_dimensions[cc].hidden = True
    dv(ws, compact('lb_slist', 'MAX(lb_sfc)'), 'B2')
    landscape(ws, portrait=True)
    ws.print_title_rows = '4:4'
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$H$1:$H${5 + N_YFD + 9},应付末行)"
    ROWS['yfd'] = dict(line0=6)


# ===================================================================================== 月度汇总表
def build_yh(ws, r):
    ys, fy, zj = r.ys, r.fy, r.zj
    last = 'Q'
    listing_head(ws, last, '=公司名&" · 月度汇总表（"&选年&"年 · "&公司文字&"）"',
                 '每个月一行（口径跟月度利润表一样）：司机费用＝【司机费用】的单据合计；公司付的车辆费用＝【资金台帐】记的燃油、维修、保险、外协等；'
                 '收款＝资金台帐「收运费」；月末未收＝到那个月底还没收的运费；出车车辆＝那个月有趟次的车；单车平均毛利＝毛利÷出车车辆。',
                 '="年份："&选年&"年（在【首页】改）"')
    hdr = ['月份', '趟数', '计费吨数', '运费收入', '其他收入', '司机工资', '司机费用（单据）', '公司付的车辆费用', '回扣', '营业成本合计', '毛利',
           '期间费用', '利润总额', '收款', '月末未收', '出车车辆', '单车平均毛利']
    heads(ws, 5, 'A', hdr, height=44)
    widths(ws, dict(zip('ABCDEFGHIJKLMNOPQ', [7, 7, 10, 12, 10, 11, 12, 12, 10, 12, 12, 11, 12, 12, 12, 7, 11])))
    lr = ROWS['lr']
    cy, cf, cz = co(ys('co_i')), co(fy('co_i')), co(zj('co_i'))
    for m in range(1, 13):
        x = 5 + m
        ym = f'(选年*100+{m})'
        L = CL(1 + m)
        LRr = lambda lab: f"'{LR}'!{L}{lr[lab]}"
        f = {
            'A': f'{m}月',
            'B': f'=COUNTIFS({ys("ym")},{ym},{cy})', 'C': f'=SUMIFS({ys("qty")},{ys("ym")},{ym},{cy})',
            'D': '=' + LRr('　　运费收入'), 'E': '=' + LRr('　　其他收入'), 'F': '=' + LRr('　　司机工资'),
            'G': f'=SUMIFS({fy("total")},{fy("ym")},{ym},{cf})',
            'H': f'=-SUMIFS({zj("net")},{zj("pl")},">=4",{zj("pl")},"<=14",{zj("ym")},{ym},{cz})+SUMIFS({zj("net")},{zj("pl")},12,{zj("ym")},{ym},{cz})',
            'I': '=' + LRr('　　回扣'), 'J': '=' + LRr('　营业成本合计'), 'K': '=' + LRr('三、毛利'), 'L': '=' + LRr('　期间费用合计'),
            'M': '=' + LRr('五、利润总额'),
            'N': f'=SUMIFS({zj("net")},{zj("typ")},{T_RCV},{zj("ym")},{ym},{cz})',
            'O': (f'=IF(公司选=0,SUM({r.dw("ar0")}),0)+SUMIFS({ys("amt")},{ys("ym")},">0",{ys("ym")},"<="&{ym},{cy})'
                  f'-SUMIFS({zj("net")},{zj("typ")},{T_RCV},{zj("ym")},">0",{zj("ym")},"<="&{ym},{cz})'),
            'P': f'=COUNTIF(lb_vn{m},">0")', 'Q': f'=IF(P{x}=0,"",K{x}/P{x})',
        }
        for c, v in f.items():
            money(ws, x, c, v, INT if c in 'BP' else (TON if c == 'C' else NUM2))
    total(ws, 18, 'A', '全年')
    for c in 'BCDEFGHIJKLMN':
        total(ws, 18, c, f'=SUM({c}6:{c}17)', INT if c == 'B' else (TON if c == 'C' else NUM2))
    total(ws, 18, 'O', '=O17', NUM2)
    total(ws, 18, 'P', '=SUMPRODUCT((' + '+'.join(f'lb_vn{m}' for m in range(1, 13)) + '>0)*1)', INT)
    total(ws, 18, 'Q', '=IF(P18=0,"",K18/P18)', NUM2)
    lined(ws, 'A6:Q17', 'TRUE')
    ws.freeze_panes = 'B6'
    landscape(ws)
    ROWS['yh'] = dict(m0=6, tot=18)


# ===================================================================================== 单车月度汇总表
def build_dc(ws, r):
    ys, fy, zj, gj = r.ys, r.fy, r.zj, r.gj
    last = 'Q'
    listing_head(ws, last, '=公司名&" · 单车月度汇总表（"&期间&" · "&公司文字&"）"',
                 '每辆车一行：司机工资按趟（保底的按那个月的趟数分）；燃油、过磅路桥、维修和其他＝【司机费用】＋【资金台帐】填了车牌的；回扣算在车上。'
                 '没填车牌的费用、没有趟次的工资在「其他」那一行。【首页】公司选锦程物流，就是锦程两台车合在一起、每台车分开看。下面是全年每个月的毛利。',
                 '="月份："&期间&"（在【首页】改）"')
    cols = [('A', '序号', 5, INT, 'K', False), ('B', '车牌号', 12, None, 'vn', False), ('C', '公司', 9, None, 'vco', False),
            ('D', '类型', 8, None, 'vt', False), ('E', '本月司机', 8, None, 'vdrv', False), ('F', '趟数', 6, INT, 'vnn', True),
            ('G', '计费吨数', 9, TON, 'vqty', True), ('H', '运费收入', 11, NUM2, 'vamt', True), ('I', '回扣', 9, NUM2, 'vrb', True),
            ('J', '司机工资', 10, NUM2, 'vwage', True), ('K', '燃油费', 10, NUM2, 'vfuel', True), ('L', '过磅·路桥', 9, NUM2, 'vtoll', True),
            ('M', '维修费', 9, NUM2, 'vrep', True), ('N', '其他费用', 9, NUM2, 'voth', True), ('O', '总支出', 11, NUM2, 'vcost', True),
            ('P', '毛利', 11, NUM2, 'vgp', True),
            ('Q', '毛利率', 8, PCT, lambda i: f'IF(INDEX(lb_vamt,{i})=0,"",INDEX(lb_vgp,{i})/INDEX(lb_vamt,{i}))', False)]
    for c, h, w, fm, key, tot in cols:
        head(ws, 5, c, h)
        ws.column_dimensions[c].width = w
    ws.row_dimensions[5].height = 30
    l0 = 7
    l1 = list_rows(ws, cols, 'lb_vfc', 'lb_', l0, N_LIST_V, 'S', 6)
    # 其他：没填车牌（或车牌不对）的车次和费用、没有趟次的工资
    xo = l1 + 1
    sel = '选月键'
    cy, cf, cz = co(ys('co_i')), co(fy('co_i')), co(zj('co_i'))
    yv = f'{ys("plate_i")},0,{ys("ym")},{sel},{cy}'
    fv = f'{fy("plate_i")},0,{fy("ym")},{sel},{cf}'
    zv = lambda lo, hi: f'{zj("plate_i")},0,{zj("pl")},">={lo}",{zj("pl")},"<={hi}",{zj("ym")},{sel},{cz}'
    other = {
        'B': '其他', 'C': '', 'D': '', 'E': '没填车牌的',
        'F': f'=COUNTIFS({yv})', 'G': f'=SUMIFS({ys("qty")},{yv})', 'H': f'=SUMIFS({ys("amt")},{yv})',
        'I': f'=SUMIFS({ys("rb")},{yv})-SUMIFS({zj("net")},{zv(12, 12)})',
        'J': (f'=SUMIFS(td_hs,td_pl,0,td_ym,{sel},{co("td_co")})+IF(公司选=0,SUMIFS({gj("nodrv")},{gj("mk")},{sel}),0)'
              f'-SUMIFS({zj("net")},{zv(3, 3)})'),
        'K': f'=SUMIFS({fy("fuel")},{fv})-SUMIFS({zj("net")},{zv(4, 4)})',
        'L': f'=SUMIFS({fy("weigh")},{fv})+SUMIFS({fy("toll")},{fv})-SUMIFS({zj("net")},{zv(5, 5)})',
        'M': f'=SUMIFS({fy("repair")},{fv})-SUMIFS({zj("net")},{zv(6, 6)})',
        'N': (f'=SUMIFS({fy("total")},{fv})-SUMIFS({fy("fuel")},{fv})-SUMIFS({fy("weigh")},{fv})-SUMIFS({fy("toll")},{fv})'
              f'-SUMIFS({fy("repair")},{fv})-SUMIFS({zj("net")},{zv(7, 11)})-SUMIFS({zj("net")},{zv(13, 14)})'),
        'O': f'=SUM(I{xo}:N{xo})', 'P': f'=H{xo}-O{xo}', 'Q': f'=IF(H{xo}=0,"",P{xo}/H{xo})',
    }
    for c, v in other.items():
        money(ws, xo, c, v, INT if c == 'F' else (TON if c == 'G' else (PCT if c == 'Q' else NUM2)))
    for c, h, w, fm, key, tot in cols[1:]:
        if tot:
            ws[f'{c}6'] = f'=SUM({c}{l0}:{c}{xo})'
    ws['Q6'] = '=IF(H6=0,"",P6/H6)'
    ws['Q6'].number_format = PCT
    # 全年每个月的毛利
    b0 = xo + 3
    section(ws, b0 - 1, '="全年每个月的毛利（"&选年&"年 · "&公司文字&"；运费收入－回扣－司机工资－车辆费用）"')
    heads(ws, b0, 'A', ['序号', '车牌号'] + [f'{m}月' for m in range(1, 13)] + ['全年'], height=22)
    g0, n12 = b0 + 2, N_LIST_V
    g1 = g0 + n12 - 1
    total(ws, b0 + 1, 'A')
    total(ws, b0 + 1, 'B', '合计（不含其他）')
    for m in range(1, 14):
        c = CL(2 + m)
        total(ws, b0 + 1, c, f'=SUM({c}{g0}:{c}{g1})', NUM2)
    for k in range(1, n12 + 1):
        x = g0 + k - 1
        helper(ws, x, 'S', f'=IFERROR(MATCH({k},lb_vf12c,0),0)', INT)
        i = f'$S{x}'
        nob(plain(ws, x, 'A', f'=IF({i}=0,"",{k})', INT))
        nob(plain(ws, x, 'B', f'=IF({i}=0,"",INDEX(lb_vn,{i}))'))
        for m in range(1, 13):
            nob(plain(ws, x, CL(2 + m), f'=IF({i}=0,"",INDEX(lb_vg{m},{i}))', NUM2))
        nob(plain(ws, x, 'O', f'=IF({i}=0,"",SUM(C{x}:N{x}))', NUM2))
    lined(ws, f'A{g0}:O{g1}', f'$S{g0}>0')
    ws.column_dimensions['S'].hidden = True
    ws.freeze_panes = 'C7'
    landscape(ws)
    ROWS['dc'] = dict(list0=l0, other=xo, grid0=g0, tot=6)


# ===================================================================================== 司机工资汇总
GZ_NOTE = ('跟录入本【工资子表】一样的栏位：填了工资子表的司机照那一行（预支款、费用、预支工资…都是那一行的数）；没填的按④驾驶员算'
           '（按趟＝这个工资月份每一趟的工资；保底+超趟＝保底＋超出趟数×补贴；预支工资含上个月底还没结清的，所以实发工资＝帐上还欠他的）。'
           '剩余款项＝预支款－费用；应发工资＝保底工资＋按趟工资＋补贴工资－剩余款项－预支工资－扣款；实发工资＝应发工资－个税。'
           '月末欠款＝截止日帐上司机欠公司（正）或公司欠司机（负），超过额度红色、接近额度橙色。全年 1～12 月的看【司机工资年度汇总】。')
GZ_COLS_R = [('A', '序号', 5, INT, 'K', False), ('B', '驾驶员', 9, None, 'dname', False), ('C', '计薪方式', 9, None, 'd_label', False),
             ('D', '预支款', 10, NUM2, 'd_s_adv', True), ('E', '费用', 10, NUM2, 'd_s_fee', True), ('F', '剩余款项', 10, NUM2, 'd_s_left', True),
             ('G', '预支工资', 10, NUM2, 'd_s_sadv', True), ('H', '趟数', 6, INT, 'd_s_n', True), ('I', '按趟工资', 10, NUM2, 'd_s_tripw', True),
             ('J', '补贴工资', 10, NUM2, 'd_s_bonus', True), ('K', '扣款', 9, NUM2, 'd_s_ded', True), ('L', '保底工资', 10, NUM2, 'd_s_base', True),
             ('M', '应发工资', 11, NUM2, 'd_s_due', True), ('N', '个税', 8, NUM2, 'd_tax', True), ('O', '实发工资', 11, NUM2, 'd_s_netw', True),
             ('P', '备注', 12, None, 'd_note', False), ('Q', '月末欠款（帐上，正＝欠公司）', 12, NUM2, 'd_b1', True),
             ('R', '欠款额度', 10, NUM2, 'dlim', False), ('S', '预警', 9, None, 'dwarn', False)]


def period_text():
    return ('"工资月份："&期间&"（"&MONTH(工资起)&"月"&DAY(工资起)&"日～"&MONTH(工资止)&"月"&DAY(工资止)&"日"'
            '&IF(YEAR(工资止)<>YEAR(工资起),"（"&YEAR(工资止)&"年）","")&"；在【首页】改）"')


def build_gz(ws, r):
    last = 'S'
    listing_head(ws, last, '=公司名&" · 司机工资汇总（"&期间&"）"', GZ_NOTE, '=' + period_text(), note_h=56)
    for c, h, w, fm, key, tot in GZ_COLS_R:
        head(ws, 5, c, h)
        ws.column_dimensions[c].width = w
    ws.row_dimensions[5].height = 44
    l0 = 7
    l1 = list_rows(ws, GZ_COLS_R, 'lb_dfc', 'lb_', l0, N_LIST_D, 'U', 6)
    ws.conditional_formatting.add(f'S{l0}:S{l1}', FormulaRule(formula=[f'$S{l0}="超过额度"'], fill=BAD_FILL, font=BAD_FONT))
    ws.conditional_formatting.add(f'S{l0}:S{l1}', FormulaRule(formula=[f'$S{l0}="接近额度"'], fill=FILL_REMIND, font=FONT_REMIND))
    for x in range(l0, l1 + 1):
        ws[f'O{x}'].font = F_TOTAL
    ws.freeze_panes = 'C7'
    landscape(ws)
    ROWS['gz'] = dict(list0=l0, tot=6, cols=[(c, key) for c, h, w, fm, key, tot in GZ_COLS_R])


# ===================================================================================== 司机工资年度汇总
GN_ITEMS = [('预支款', 's_adv', NUM2), ('费用', 's_fee', NUM2), ('剩余款项', 's_left', NUM2), ('预支工资', 's_sadv', NUM2),
            ('趟数', 's_n', INT), ('按趟工资', 's_tripw', NUM2), ('补贴工资', 's_bonus', NUM2), ('扣款', 's_ded', NUM2),
            ('保底工资', 's_base', NUM2), ('应发工资', 's_due', NUM2), ('个税', 'tax', NUM2), ('实发工资', 's_netw', NUM2),
            ('月末欠款（正＝欠公司）', 'b1', NUM2)]
GN_BAL = 'b1'          # the balance row: 全年 shows the last month's balance, not a sum
GN_BOLD = ('s_netw', 'b1')
assert [k for _, k, _ in GN_ITEMS] == list(ledgerwl.GN_KEYS)


def build_gn(ws, r):
    """司机工资年度汇总: 选年 1～12 salary months on one page — a 合计 block, then one block per driver (only drivers with numbers this
    year), rows = the columns of 工资子表 and the month-end balance; months before 开账 or after the last record are blank."""
    last = 'O'
    nb = len(GN_ITEMS)
    title(ws, '=公司名&" · 司机工资年度汇总（"&选年&"年）"', last)
    note(ws, '每个司机一块，1～12 月每个工资月份跟【司机工资汇总】一样的栏位：预支款、费用、剩余款项、预支工资、趟数、按趟工资、补贴工资、扣款、'
             '保底工资、应发工资、个税、实发工资（填了录入本【工资子表】的照那一行，没填的按④驾驶员算），和月末欠款（帐上，正数＝司机欠公司，'
             '负数＝公司欠司机）。年份在【首页】改，开账以前、最后记录以后的月份空着；全年＝加起来（月末欠款是最后一个月的）。只列今年有数的司机。',
         last, height=44)
    c = ws['A3']
    c.value = '="年份："&选年&"年（在【首页】改）；列了"&MAX(lb_yfc)&"个司机"'
    c.font = F_SECTION
    heads(ws, 4, 'A', ['驾驶员', '项目'] + [f'{m}月' for m in range(1, 13)] + ['全年'], height=24)
    widths(ws, {'A': 10, 'B': 22, **{CL(2 + m): 10 for m in range(1, 13)}, 'O': 12})
    hidden_names(ws, [('工资首月', '=IF(选年>YEAR(开账),1,IF(选年=YEAR(开账),MONTH(开账),13))', INT),
                      ('工资末月', '=IF(选年<INT(参照工资月/100),12,IF(选年=INT(参照工资月/100),MOD(参照工资月,100),0))', INT),
                      ('工资年块数', '=MAX(lb_yfc)', INT)], 'U', 'V')
    out = lambda m: f'OR({m}<工资首月,{m}>工资末月)'

    def block(x0, label_f):
        ws.merge_cells(f'A{x0}:A{x0 + nb - 1}')
        c = ws[f'A{x0}']
        c.value = label_f
        c.font, c.alignment = F_TOTAL, Alignment(horizontal='center', vertical='center', wrap_text=True)
        for j, (lab, key, fm) in enumerate(GN_ITEMS):
            yield x0 + j, j, lab, key, fm

    x0 = 5
    for x, j, lab, key, fm in block(x0, '合计'):
        total(ws, x, 'B', lab)
        for m in range(1, 13):
            total(ws, x, CL(2 + m), f'=IF({out(m)},"",SUM(lb_y_{key}{m}))', fm)
        if key == GN_BAL:
            total(ws, x, 'O', f'=IF(工资末月<工资首月,"",INDEX(C{x}:N{x},MIN(12,工资末月)))', fm)
        else:
            total(ws, x, 'O', f'=SUM(C{x}:N{x})', fm)
    for x in range(x0, x0 + nb):
        ws[f'A{x}'].fill, ws[f'A{x}'].border = FILL_TOTAL, BORDER
    g0 = x0 + nb
    for k in range(1, N_LIST_D + 1):
        b0 = g0 + (k - 1) * nb
        i = f'$S${b0}'
        helper(ws, b0, 'S', f'=IFERROR(MATCH({k},lb_yfc,0),0)', INT)
        for x, j, lab, key, fm in block(b0, f'=IF({i}=0,"",INDEX(lb_dname,{i}))'):
            helper(ws, x, 'T', k, INT)
            if j:
                helper(ws, x, 'S', f'={i}', INT)
            nob(plain(ws, x, 'B', f'=IF({i}=0,"",{json_str(lab)})'))
            for m in range(1, 13):
                nob(plain(ws, x, CL(2 + m), f'=IF(OR({i}=0,{out(m)}),"",INDEX(lb_y_{key}{m},{i}))', fm))
            if key == GN_BAL:
                f = f'=IF(OR({i}=0,工资末月<工资首月),"",INDEX(C{x}:N{x},MIN(12,工资末月)))'
            else:
                f = f'=IF({i}=0,"",SUM(C{x}:N{x}))'
            nob(plain(ws, x, 'O', f, fm))
            if key in GN_BOLD:
                for cc in ['B'] + [CL(2 + m) for m in range(1, 14)]:
                    ws[f'{cc}{x}'].font = F_TOTAL
        ws[f'A{b0}'].font = F_TOTAL
    x1 = g0 + N_LIST_D * nb - 1
    rng_ = f'A{g0}:O{x1}'
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'AND($S{g0}>0,MOD($T{g0},2)=0)'], border=BORDER, fill=fill('FFF2F7FD')))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'AND($S{g0}>0,MOD($T{g0},2)=1)'], border=BORDER))
    for cc in 'ST':
        ws.column_dimensions[cc].hidden = True
    ws.freeze_panes = 'C5'
    landscape(ws)
    ws.print_title_rows = '4:4'
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$O$1:$O${x1 + 1},{g0 - 1}+工资年块数*{nb})"
    ROWS['gn'] = dict(tot0=x0, grid0=g0, nb=nb, items=[k for _, k, _ in GN_ITEMS])


def json_str(t):
    return '"' + t.replace('"', '""') + '"'


# ===================================================================================== 首页
def build_home(ws, r):
    last = 'H'
    title(ws, '=公司名&" · 首页（"&期间&" · "&公司文字&"）"', last)
    note(ws, '先打开录入本，再打开这本，选「更新链接」就读到录入本的数（两本放在同一个资料夹，录入本的档名别改）。B4 年份、D4 月份空着＝最后记录的那个月；'
             'F4 公司空着＝两家公司合在一起（选锦程物流就是锦程的两台车）。下面是本月概况、往来、资金和要处理的提示。', last, height=40)
    for cc, t in [('A4', '年份'), ('C4', '月份'), ('E4', '公司（空＝全部）')]:
        ws[cc] = t
        ws[cc].font = F_TOTAL
    ws['G4'] = '=期间&" · "&公司文字'
    ws['G4'].font = F_SECTION
    widths(ws, {'A': 26, 'B': 14, 'C': 14, 'D': 12, 'E': 26, 'F': 14, 'G': 14, 'H': 14})
    dv(ws, compact('lb_co', 'COUNTIF(lb_co,"?*")'), 'F4')
    lr = ROWS['lr']
    m_col = lambda lab: f"INDEX('{LR}'!$B${lr[lab]}:$M${lr[lab]},选月)"
    y_col = lambda lab: f"SUM(OFFSET('{LR}'!$B${lr[lab]},0,0,1,选月))"
    yh = ROWS['yh']
    section(ws, 6, '本月概况（跟月度利润表、月度汇总表一样）')
    heads(ws, 7, 'A', ['项目', '本月', '本年（到本月）'], height=22)
    kp = [('趟数', f"INDEX('{YH}'!$B${yh['m0']}:$B${yh['m0'] + 11},选月)", f"SUM(OFFSET('{YH}'!$B${yh['m0']},0,0,选月,1))", INT),
          ('计费吨数', f"INDEX('{YH}'!$C${yh['m0']}:$C${yh['m0'] + 11},选月)", f"SUM(OFFSET('{YH}'!$C${yh['m0']},0,0,选月,1))", TON),
          ('运费收入', m_col('　　运费收入'), y_col('　　运费收入'), NUM2), ('其他收入', m_col('　　其他收入'), y_col('　　其他收入'), NUM2),
          ('司机工资', m_col('　　司机工资'), y_col('　　司机工资'), NUM2), ('回扣', m_col('　　回扣'), y_col('　　回扣'), NUM2),
          ('营业成本合计', m_col('　营业成本合计'), y_col('　营业成本合计'), NUM2), ('毛利', m_col('三、毛利'), y_col('三、毛利'), NUM2),
          ('期间费用', m_col('　期间费用合计'), y_col('　期间费用合计'), NUM2), ('利润总额', m_col('五、利润总额'), y_col('五、利润总额'), NUM2),
          ('净利润（所得税估算后）', m_col('七、净利润'), y_col('七、净利润'), NUM2)]
    for j, (lab, fm_, fy_, fmt) in enumerate(kp):
        x = 8 + j
        plain(ws, x, 'A', lab)
        money(ws, x, 'B', '=' + fm_, fmt)
        money(ws, x, 'C', '=' + fy_, fmt)
    ROWS['home_kpi'] = {lab: 8 + j for j, (lab, *_rest) in enumerate(kp)}
    # 往来（现在，全部公司）
    section(ws, 6, '往来（记到现在，两家公司合计）', 'E')
    heads(ws, 7, 'E', ['项目', '金额'], height=22)
    ar = [('客户欠的运费（应收未收）', f'=SUM({r.dw("ar")})'),
          ('欠的回扣（应付回扣）', f'=SUM({r.dw("rbp")})'),
          ('欠修理厂等（应付）', f'=SUM({r.dw("ap")})'),
          ('其他往来（正＝对方欠我们）', f'=SUM({r.dw("ow")})'),
          ('司机欠公司合计（正数的加起来）', f'=SUMIF({r.dr("owe")},">0")'),
          ('公司欠司机合计（负数的加起来）', f'=-SUMIF({r.dr("owe")},"<0")')]
    for j, (lab, f) in enumerate(ar):
        x = 8 + j
        plain(ws, x, 'E', lab)
        money(ws, x, 'F', f)
    # 资金账户
    a0 = 20
    section(ws, a0, '资金账户余额')
    heads(ws, a0 + 1, 'A', ['账户', '公司', '月末余额', '现在余额'], height=22)
    for k in range(1, N_ZH + 1):
        x = a0 + 1 + k
        helper(ws, x, 'J', f'=IFERROR(MATCH({k},lb_afc,0),0)', INT)
        i = f'$J{x}'
        nob(plain(ws, x, 'A', f'=IF({i}=0,"",INDEX(lb_an,{i}))'))
        nob(plain(ws, x, 'B', f'=IF({i}=0,"",INDEX(lb_aco,{i}))'))
        nob(plain(ws, x, 'C', f'=IF({i}=0,"",INDEX(lb_ab1,{i}))', NUM2))
        nob(plain(ws, x, 'D', f'=IF({i}=0,"",INDEX(lb_anow,{i}))', NUM2))
    lined(ws, f'A{a0 + 2}:D{a0 + 1 + N_ZH}', f'$J{a0 + 2}>0')
    xt = a0 + 2 + N_ZH
    total(ws, xt, 'A', '合计')
    total(ws, xt, 'B')
    total(ws, xt, 'C', f'=SUM(C{a0 + 2}:C{xt - 1})', NUM2)
    total(ws, xt, 'D', f'=SUM(D{a0 + 2}:D{xt - 1})', NUM2)
    # 司机欠款预警（现在）
    section(ws, a0, '司机欠款预警（记到现在；额度在录入本【基础资料】④驾驶员）', 'E')
    heads(ws, a0 + 1, 'E', ['驾驶员', '现在欠公司', '欠款额度', '预警'], height=22)
    for k in range(1, N_DR + 1):
        x = a0 + 1 + k
        helper(ws, x, 'K', f'=IFERROR(MATCH({k},lb_dwfc,0),0)', INT)
        i = f'$K{x}'
        nob(plain(ws, x, 'E', f'=IF({i}=0,IF({k}=1,"（没有）",""),INDEX(lb_dname,{i}))'))
        nob(plain(ws, x, 'F', f'=IF({i}=0,"",INDEX({r.dr("owe")},{i}))', NUM2))
        nob(plain(ws, x, 'G', f'=IF({i}=0,"",INDEX({r.dr("lim")},{i}))', NUM2))
        nob(plain(ws, x, 'H', f'=IF({i}=0,"",INDEX({r.dr("warn")},{i}))'))
    lined(ws, f'E{a0 + 2}:H{a0 + 1 + N_DR}', f'$K{a0 + 2}>0')
    ws.conditional_formatting.add(f'H{a0 + 2}:H{a0 + 1 + N_DR}', FormulaRule(formula=[f'$H{a0 + 2}="超过额度"'], fill=BAD_FILL, font=BAD_FONT))
    ws.conditional_formatting.add(f'H{a0 + 2}:H{a0 + 1 + N_DR}', FormulaRule(formula=[f'$H{a0 + 2}="接近额度"'], fill=FILL_REMIND, font=FONT_REMIND))
    # 要处理的
    c0 = a0 + 4 + N_DR
    section(ws, c0, '要处理的（录入本里红字的行数等）')
    heads(ws, c0 + 1, 'A', ['项目', '个数'], height=22)
    ys, fy, zj = r.ys, r.fy, r.zj
    todo = [('运费明细：红字的行（要改）', f'=SUM({ys("err")})'),
            ('运费明细：没有运费的趟数（单价或运费重量没填）', '=COUNTIFS(td_ym,">0",td_has,0)'),
            ('运费明细：有运费没填客户（或客户不在往来单位）', '=COUNTIFS(td_ym,">0",td_has,1,td_cu,0)'),
            ('司机费用：红字的行', f'=SUM({fy("err")})'),
            ('资金台帐：红字的行（类别没选等算「待查」）', f'=SUM({zj("err")})'),
            ('资金台帐：待查金额（收支类别没选对的）', f'=SUMIFS({zj("net")},{zj("typ")},0,{zj("ym")},">0")'),
            ('工资子表：红字的行', f'=SUM({r.gz("err")})'),
            ('司机超过欠款额度的人数', f'=COUNTIF({r.dr("warn")},"超过额度")'),
            ('司机接近欠款额度的人数', f'=COUNTIF({r.dr("warn")},"接近额度")')]
    for j, (lab, f) in enumerate(todo):
        x = c0 + 2 + j
        plain(ws, x, 'A', lab)
        money(ws, x, 'B', f, NUM2 if '金额' in lab else INT)
    ws.conditional_formatting.add(f'B{c0 + 2}:B{c0 + 1 + len(todo)}', FormulaRule(formula=[f'B{c0 + 2}<>0'], fill=BAD_FILL, font=BAD_FONT))
    ROWS['home'] = dict(acct0=a0 + 2, todo0=c0 + 2, ar0=8)
    for cc in 'JK':
        ws.column_dimensions[cc].hidden = True
    ws.freeze_panes = 'A5'
    landscape(ws, portrait=True)
