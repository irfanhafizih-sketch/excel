"""Build A107-1_录入本.xlsx (entry book) for nine supermarkets on 银豹: one shared input book; every row belongs to a store or to
总部 (head office). 总部's own profit or loss is allocated to the stores every month in the report book (按销售额 or 按比例).
The four 银豹 exports (销售汇总, 支付方式, 分类销售, 进货单) are pasted as they are from A4: every paste's header row is found
by name and its columns by the header names (several candidate names each), so different export layouts can sit one under
the other. Expenses (资金流水 / 费用登记) and payroll (员工 / 工资表) are typed by hand."""
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout107 import *
from presets107 import *

GEN = 'General'
MONEY0 = '#,##0.00;[Red]-#,##0.00;0.00'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over
USE_FMT = '"计入";"计入";"不算"'
MONTH_CN = 'yyyy"年"m"月"'
RATE = '0.0%'
NUM = '#,##0.##;[Red]-#,##0.##;0'


def q(sheet):
    return f"'{sheet}'!"


def arr(items):
    return '{' + ','.join(f'"{x}"' for x in items) + '}'


MSGS = ['']
ENTRY_PRINT = {}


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
    a = f'${colref}{r0}'
    cf_bad(ws, f'{colref}{r0}:{colref}{r1}', f'AND({a}<>"",LEFT({a},2)<>"注意",LEFT({a},1)<>"（")')
    cf_remind(ws, f'{colref}{r0}:{colref}{r1}', f'LEFT({a},2)="注意"')


def tr(x):
    return f'TRIM({x}&"")'


def esc(x):
    """lookup value with Excel wildcards switched off"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def wild(x):
    return f'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'


WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'


def num(x):
    """银豹 exports may keep numbers as text with thousands separators or ¥"""
    return f'IFERROR(--SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x}&"",",",""),"¥",""),"￥",""),0)'


def nonnum(x):
    return f'AND({x}<>"",NOT(ISNUMBER({x})))'


def datev(ref):
    """a date cell, 20260105, or text like 2026-01-05 / 2026/01/05 / 2026年01月05日 (anything before 2000 is not a date)"""
    t = f'{ref}&""'
    return (f'IF(ISNUMBER({ref}),IF({ref}>=100000,IFERROR(DATE(LEFT({t},4),MID({t},5,2),MID({t},7,2)),""),IF({ref}<36526,"",INT({ref}))),'
            f'IFERROR(DATE(LEFT({t},4),MID({t},6,2),MID({t},9,2)),""))')


def ymf(ref):
    return f'IF(ISNUMBER({ref}),YEAR({ref})*100+MONTH({ref}),0)'


def mif(ref):
    return f'IF(ISNUMBER({ref}),YEAR({ref})*12+MONTH({ref})-1,0)'


def unit_of(x, blank):
    """门店名称 or 总部 -> 1..13; blank -> `blank`; not a store -> 0"""
    return f'IF({tr(x)}="",{blank},IFERROR(MATCH({tr(x)},门店位,0),0))'


def store_only(x):
    """a store (not 总部) by our name or the 银豹 name -> 1..12, else 0"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({tr(x)},门店名,0),IFERROR(MATCH({tr(x)},银豹店名,0),0)))'


def dv(ws, formula1, sqref, warn=False, stop=True):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = stop or warn
    if warn:
        d.errorStyle = 'warning'
        d.error = '不在清单里：先到基础资料、往来单位、员工表加上，不然报表找不到它'
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def calc_cell(ws, r, c, f, fmt):
    cell = ws.cell(r, CI(c), f)
    cell.font, cell.fill, cell.border = F_INPUT, FILL_CALC, BORDER
    cell.number_format = fmt
    return cell


def list_sheet(ws, spec, C, inputs_, hidden, r1, title_text, note_text, widths_, freeze, tab, note_h=60, hdr_h=44, fmts=None,
               calc=(), r0=R0, hdr_row=3):
    ws.sheet_properties.tabColor = tab
    vis = [k for k, _ in spec if k not in hidden]
    last = C[vis[-1]]
    title(ws, title_text, last)
    note(ws, note_text, last, height=note_h)
    ws.freeze_panes = freeze
    for k, h in spec:
        head(ws, hdr_row, C[k], h, helper=k in hidden)
    ws.row_dimensions[hdr_row].height = hdr_h
    fmts = fmts or {}
    wd = dict(widths_)
    for k in list(wd):                    # dates and store names: wide enough for 2026-04-05 and 示范西街店
        if fmts.get(k) == DATE or k in ('store', 'out', 'inn'):
            wd[k] = max(wd[k], 12)
    widths(ws, {C[k]: w for k, w in wd.items()})
    for k in inputs_:
        if k in calc:
            continue
        for r in range(r0, r1 + 1):
            inp(ws, r, C[k], None, fmts.get(k))
    return last


def put(ws, r, C, f, hidden, fmts=None):
    fmts = fmts or {}
    for k, v in f.items():
        if k in hidden:
            helper(ws, r, C[k], v, fmts.get(k, INT))
        else:
            auto(ws, r, C[k], v, fmts.get(k))


def finish(ws, C, hidden, tipcol, r1, last, r0=R0, hdr_row=3):
    tip_rules(ws, tipcol, r0, r1)
    for k in hidden:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A{hdr_row}:{last}{r1}'


def print_to_last(ws, used, hc, last, r1, r0=R0):
    """print the header and the rows filled in so far (the last row is worked out in the hidden cell hc2)"""
    t = ws.title
    filled = '&'.join(f'${c}${r0}:${c}${r1}' for c in used)
    helper(ws, 2, hc, f'=MAX({r0},SUMPRODUCT(MAX((LEN({filled})>0)*ROW(${used[0]}${r0}:${used[0]}${r1}))))', INT)
    ENTRY_PRINT[t] = f"'{t}'!$A${r0 - 1}:INDEX('{t}'!${last}$1:${last}${r1},'{t}'!${hc}$2)"
    ws.print_title_rows = f'{r0 - 1}:{r0 - 1}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def rng(sh, c, r0, r1):
    return f'{q(sh)}${c}${r0}:${c}${r1}'


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC]); _hs(s[HS]); _lb(s[LB]); _wl(s[WL]); _qc(s[QC]); _zj(s[ZJ])
    _sk(s[SK]); _zf(s[ZF]); _fl(s[FL]); _jh(s[JH])
    _ly(s[LY]); _dz(s[DZ]); _db(s[DB]); _bs(s[BS]); _kc(s[KC]); _yk(s[YK]); _fy(s[FY]); _yg(s[YG]); _gz(s[GZ]); _gd(s[GD]); _tx(s[TX])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    for k, v in entry_names().items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def entry_names():
    """the defined names of the entry book (also used by the report builder to check that its own names differ)"""
    jc = q(JC)
    names = {'提示': f"{q(MSG)}$A$2:$A$800", '开账日': f'{jc}$B${SET["open"]}', '开账序': f'{jc}$C${SET["open"]}',
             '开账年月': f'{jc}$C${SET["maker"]}', '联营总额': f'{jc}$C${SET["ly"]}', '按销售额': f'{jc}$C${SET["alloc"]}',
             '用银豹成本': f'{jc}$C${SET["poscost"]}', '门店数': f'{jc}${STc["ke"]}${ST1}'}
    S = STc
    for k, c, r1 in (('门店名', 'name', ST1), ('门店位', 'pos', ST1 + 1), ('银豹店名', 'ybkey', ST1), ('银豹店号键', 'nokey', ST1),
                     ('门店毛利率', 'margin', ST1), ('门店库存', 'inv0', ST1), ('门店权重', 'w_u', ST1)):
        names[k] = rng(JC, S[c], ST0, r1)
    for k, c in (('账户', 'name'), ('账户期初', 'open'), ('账户所属序', 'unit_i'), ('账户第一个', 'first'), ('账户类型', 'type')):
        names[k] = rng(JC, ACCc[c], ACC0, ACC1)
    names.update({'渠道': rng(HS, CHc['name'], CH0, CH1), '渠道方式码': rng(HS, CHc['mode_i'], CH0, CH1),
                  '对照名称': rng(HS, MAPc['name'], MAP0, MAP1), '对照渠道序': rng(HS, MAPc['ch_i'], MAP0, MAP1),
                  '扣款方式': rng(HS, DEDc['mode'], DED0, DED1),
                  '类别': rng(LB, LBc['name'], R0, LB1), '类别类型码': rng(LB, LBc['tc'], R0, LB1), '类别行码': rng(LB, LBc['line'], R0, LB1),
                  '往来': rng(WL, WLc['name'], R0, WL1), '往来编码键': rng(WL, WLc['codek'], R0, WL1), '往来扣点率': rng(WL, WLc['rate'], R0, WL1),
                  '往来经营方式': rng(WL, WLc['mode'], R0, WL1), '往来第一个': rng(WL, WLc['first'], R0, WL1),
                  '员工': rng(YG, YGc['name'], R0, YG1), '员工门店': rng(YG, YGc['store'], R0, YG1), '员工店序': rng(YG, YGc['st'], R0, YG1),
                  '员工数': f"{q(YG)}${YGc['ke']}${YG1}"})
    for k, c in (('员工基本', 'base'), ('员工津贴', 'allow'), ('员工个人社保', 'soc_p'), ('员工个人公积金', 'fund_p'),
                 ('员工公司社保', 'soc_c'), ('员工公司公积金', 'fund_c')):
        names[k] = rng(YG, YGc[c], R0, YG1)

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_门店': f'OFFSET({jc}${S["list"]}${ST0},0,0,门店数+1,1)', 'L_店': f'OFFSET({jc}${S["list"]}${ST0},0,0,MAX(1,门店数),1)',
                  'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(LB, LBc['name'], R0, LB1), 'L_往来': dyn(WL, WLc['name'], R0, WL1),
                  'L_员工': f"OFFSET({q(YG)}${YGc['list']}${R0},0,0,MAX(1,员工数),1)", 'L_渠道': rng(HS, CHc['name'], CH0, CH1)})
    return names


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 九家超市 · 基础资料（录入本）', 'R')
    note(ws, '淡黄格手填、灰格自动。开账日期＝开始用这套帐的日子，所有期初（账户余额、往来、库存、资产）都按这一天填。门店：名称要跟银豹导出的一样，'
             '不一样的把银豹里的名称填在「银豹门店名称」（导入时按名称或门店编号认店）；最多 12 家。资金账户：每个账户属于一家店或总部（门店收银的现金、备用金属于门店；'
             '公司的银行卡、微信、支付宝属于总部），资金流水的门店默认就是账户所属。总部的费用每个月分摊到各门店：按销售额（当月各店营业收入的比例），'
             '或按比例（下面的分摊比例表，比例表没填按门店的分摊权重）。', 'R', height=72)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 30, 'B': 13, 'C': 8, 'D': 14, 'E': 13, 'F': 11, 'G': 13, 'H': 14, 'I': 10, 'J': 26, 'K': 24, 'L': 30,
                'M': 9, 'N': 9, 'O': 9, 'P': 9, 'Q': 16, 'R': 30})
    for c, t in (('A', '公司设置'), ('D', '门店（最多 12 家）')):
        section(ws, 3, t, c)
    heads(ws, 4, 'A', ['项目', '内容'])
    head(ws, 4, 'C', '(用)', helper=True)
    defaults = {'open': OPEN_DATE, 'ly': LY_MODES[0], 'alloc': ALLOC_MODES[0], 'poscost': POSCOST_MODES[0]}
    for key, r in SET.items():
        plain(ws, r, 'A', SET_LABELS[key])
        inp(ws, r, 'B', defaults.get(key), DATE if key == 'open' else None)
    o = f'B{SET["open"]}'
    helper(ws, SET['open'], 'C', f'=IF(ISNUMBER({o}),YEAR({o})*12+MONTH({o})-1,0)', INT)
    helper(ws, SET['maker'], 'C', f'=IF(ISNUMBER({o}),YEAR({o})*100+MONTH({o}),0)', INT)
    helper(ws, SET['ly'], 'C', f'=IF(B{SET["ly"]}="{LY_MODES[1]}",0,1)', INT)
    helper(ws, SET['alloc'], 'C', f'=IF(B{SET["alloc"]}="{ALLOC_MODES[1]}",0,1)', INT)
    helper(ws, SET['poscost'], 'C', f'=IF(B{SET["poscost"]}="{POSCOST_MODES[1]}",0,1)', INT)
    dv(ws, ','.join(LY_MODES), f'B{SET["ly"]}')
    dv(ws, ','.join(ALLOC_MODES), f'B{SET["alloc"]}')
    dv(ws, ','.join(POSCOST_MODES), f'B{SET["poscost"]}')
    for i, (t, h) in enumerate([('联营：总额法＝收银全额算营业收入、返还专柜的算成本；净额法＝收入只算扣点和扣费（毛利一样）。', 30),
                                ('总部费用：总部自己的收入、费用、工资、折旧每个月加起来，按销售额或按比例分到各店。', 30),
                                ('银豹成本：销售汇总有成本（或毛利）就用它（只能是自营商品的，联营商品在银豹里成本要是 0）；'
                                 '有月末库存的月份按库存倒算。', 42)]):
        rr = SET['poscost'] + 2 + i
        c = ws.cell(rr, 1, t)
        c.font = F_NOTE
        c.alignment = A_WRAP
        ws.merge_cells(f'A{rr}:B{rr}')
        ws.row_dimensions[rr].height = h
    # -- 门店
    S = STc
    for k, h in ST_SPEC:
        head(ws, 4, S[k], h, helper=k in ST_HIDDEN)
    ws.row_dimensions[4].height = 58
    nm_ = lambda r: tr(f'{S["name"]}{r}')
    for i, r in enumerate(range(ST0, ST1 + 1)):
        st = STORES[i] if i < len(STORES) else (None,) * 8
        for k, v, fmt in zip(ST_INPUT, st, [None, None, '@', MONEY, '0.0%', '0.##', '0.##', None]):
            inp(ws, r, S[k], v, fmt)
        n = nm_(r)
        ws.cell(r, CI(S['tip']), codechain([
            (f'AND({n}="",COUNTA({S["ybname"]}{r}:{S["note"]}{r})>0)', '缺门店名称'),
            (f'OR({n}="{PUB}",{n}="{TOT}")', '门店名称不能叫「总部」「合计」'),
            (f'COUNTIF(${S["name"]}${ST0}:${S["name"]}${ST1},{esc(n)})>1', '门店名称重复了'),
            (wild(n), WILD_MSG),
            (f'AND({S["ybkey"]}{r}<>"",COUNTIF(${S["ybkey"]}${ST0}:${S["ybkey"]}${ST1},{esc(S["ybkey"] + str(r))})>1)', '银豹门店名称重复了'),
            (f'AND({S["nokey"]}{r}<>"",COUNTIF(${S["nokey"]}${ST0}:${S["nokey"]}${ST1},{S["nokey"]}{r})>1)', '银豹门店编号重复了'),
            (nonnum(f'{S["inv0"]}{r}'), '开账库存要填数字'),
            (f'AND({S["margin"]}{r}<>"",OR(NOT(ISNUMBER({S["margin"]}{r})),{S["margin"]}{r}<0,{S["margin"]}{r}>=1))', '预估毛利率填 0～1（25% 填 25%）'),
            (f'AND({S["weight"]}{r}<>"",OR(NOT(ISNUMBER({S["weight"]}{r})),{S["weight"]}{r}<0))', '分摊权重填 0 或正数'),
        ], empty_if=f'AND({n}="",COUNTA({S["ybname"]}{r}:{S["note"]}{r})=0)'))
        auto(ws, r, S['tip'])
        helper(ws, r, S['pos'], f'={n}')
        helper(ws, r, S['ke'], (f'=IF({n}<>"",1,0)' if r == ST0 else f'={S["ke"]}{r - 1}+IF({n}<>"",1,0)'), INT)
        helper(ws, r, S['nokey'], f'=IF({tr(S["ybno"] + str(r))}="","","#"&{tr(S["ybno"] + str(r))})')
        helper(ws, r, S['ybkey'], f'=IF({n}="","",IF({tr(S["ybname"] + str(r))}="",{n},{tr(S["ybname"] + str(r))}))')
        helper(ws, r, S['w_u'], f'=IF({n}="",0,IF(ISNUMBER({S["weight"]}{r}),MAX(0,{S["weight"]}{r}),1))', '0.##')
    helper(ws, ST1 + 1, S['pos'], PUB)
    cnt = f'${S["ke"]}${ST1}'
    for i in range(1, N_ST + 2):
        r = ST0 + i - 1
        helper(ws, r, S['list'], f'=IF({i}<={cnt},INDEX(${S["name"]}${ST0}:${S["name"]}${ST1},MATCH({i},${S["ke"]}${ST0}:${S["ke"]}${ST1},0))&"",'
                                  f'IF({i}={cnt}+1,"{PUB}",""))')
    tip_rules(ws, S['tip'], ST0, ST1)
    for k in ST_HIDDEN:
        ws.column_dimensions[S[k]].hidden = True
    # -- 资金账户
    A = ACCc
    section(ws, ACC0 - 2, '资金账户（最多 30 个）', 'D')
    for k, h in ACC_SPEC:
        head(ws, ACC0 - 1, A[k], h, helper=k in ACC_HIDDEN)
    ws.row_dimensions[ACC0 - 1].height = 44
    zj = q(ZJ)
    Z = lambda c: f'{zj}${ZJc[c]}${R0}:${ZJc[c]}${ZJ1}'
    for i, r in enumerate(range(ACC0, ACC1 + 1)):
        a = ACCOUNTS[i] if i < len(ACCOUNTS) else (None,) * 4
        inp(ws, r, A['name'], a[0]); inp(ws, r, A['type'], a[1]); inp(ws, r, A['unit'], a[2]); inp(ws, r, A['open'], None, MONEY)
        inp(ws, r, A['note'], a[3])
        n = tr(f'{A["name"]}{r}')
        j = i + 1
        auto(ws, r, A['bal'], f'=IF({n}="","",N({A["open"]}{r})+SUMIFS({Z("net")},{Z("acct_i")},{j})'
                               f'-SUMIFS({Z("net")},{Z("peer_i")},{j},{Z("ct")},{TC["内部转账"]}))', MONEY)
        helper(ws, r, A['unit_i'], f'=IF({n}="",0,IF({tr(A["unit"] + str(r))}="",{HQ},IFERROR(MATCH({tr(A["unit"] + str(r))},门店位,0),{HQ})))', INT)
        helper(ws, r, A['first'], f'=IF({n}="",0,IF(COUNTIF(${A["name"]}${ACC0 - 1}:{A["name"]}{r - 1},{esc(n)})=0,1,0))', INT)
        ws.cell(r, CI(A['tip']), codechain([
            (f'AND({n}="",COUNTA({A["type"]}{r}:{A["open"]}{r})>0)', '缺账户名称'),
            (f'{A["first"]}{r}=0', '账户名称重复了（流水只算在第一个）'),
            (wild(n), WILD_MSG),
            (f'AND({tr(A["unit"] + str(r))}<>"",ISNA(MATCH({tr(A["unit"] + str(r))},门店位,0)))', '所属不对（填门店名称或「总部」；先算总部）'),
            (nonnum(f'{A["open"]}{r}'), '期初余额要填数字'),
            (f'ISNA(MATCH({A["type"]}{r},{arr(ACC_TYPES)},0))', '注意：类型没选（个人代付的余额为负＝公司欠他）'),
            (f'AND(N({A["bal"]}{r})<-0.005,{A["type"]}{r}<>"个人代付")', '注意：余额为负：期初没填或漏记收入'),
        ], empty_if=f'AND({n}="",COUNTA({A["type"]}{r}:{A["open"]}{r})=0)'))
        auto(ws, r, A['tip'])
    t = ACC1 + 1
    total(ws, t, A['name'], '合计')
    for c in ('type', 'unit', 'note', 'tip'):
        total(ws, t, A[c])
    for c in ('open', 'bal'):
        total(ws, t, A[c], f'=SUM({A[c]}{ACC0}:{A[c]}{ACC1})', MONEY)
    tip_rules(ws, A['tip'], ACC0, ACC1)
    for k in ACC_HIDDEN:
        ws.column_dimensions[A[k]].hidden = True
    dv(ws, ','.join(ACC_TYPES), f'{A["type"]}{ACC0}:{A["type"]}{ACC1}')
    dv(ws, '=L_门店', f'{A["unit"]}{ACC0}:{A["unit"]}{ACC1}')
    # -- 总部费用分摊比例
    section(ws, RT0 - 2, '总部费用分摊比例（分摊方式选「按比例」时用：从起用月份开始，照这一行的比例分，直到下一行的起用月份；没有就按上面门店的分摊权重）', 'D')
    head(ws, RT0 - 1, RTc['start'], '起用月份')
    for k in range(1, N_ST + 1):
        head(ws, RT0 - 1, rt_col(k), f'=IF({S["name"]}{ST0 + k - 1}="","（空）",{S["name"]}{ST0 + k - 1}&"")')
    head(ws, RT0 - 1, RTc['note'], '备注')
    head(ws, RT0 - 1, RTc['tip'], '提示')
    head(ws, RT0 - 1, RTc['mi'], '月序', helper=True)
    head(ws, RT0 - 1, RTc['sum'], '合计', helper=True)
    ws.row_dimensions[RT0 - 1].height = 30
    E, P_ = rt_col(1), rt_col(N_ST)
    for r in range(RT0, RT1 + 1):
        inp(ws, r, RTc['start'], None, MONTH_CN)
        for k in range(1, N_ST + 1):
            inp(ws, r, rt_col(k), None, '0.##')
        inp(ws, r, RTc['note'])
        d = f'{RTc["start"]}{r}'
        rowr = f'{E}{r}:{P_}{r}'
        helper(ws, r, RTc['sum'], f'=SUM({rowr})', '0.##')
        mi = f'YEAR({d})*12+MONTH({d})-1'
        helper(ws, r, RTc['mi'], f'=IF(OR(NOT(ISNUMBER({d})),{RTc["sum"]}{r}<=0,COUNTIF({rowr},"<0")>0),-1,'
                                 f'IF(COUNTIF(${RTc["mi"]}${RT0 - 1}:{RTc["mi"]}{r - 1},{mi})>0,-1,{mi}))', INT)
        ws.cell(r, CI(RTc['tip']), codechain([
            (f'AND(NOT(ISNUMBER({d})),COUNT({rowr})>0)', '起用月份没填（这行不算）'),
            (f'COUNTIF({rowr},"<0")>0', '比例不能是负数（这行不算）'),
            (f'AND(ISNUMBER({d}),{RTc["sum"]}{r}<=0)', '比例都没填（这行不算）'),
            (f'AND(ISNUMBER({d}),{RTc["mi"]}{r}=-1)', '起用月份跟上面重复了（只算上面那行）'),
            (f'AND(ISNUMBER({d}),{mi}<开账序)', '注意：起用月份在开账以前（开账那个月起照这行算）'),
        ], empty_if=f'AND({d}="",COUNTA({rowr})=0)'))
        auto(ws, r, RTc['tip'])
    tip_rules(ws, RTc['tip'], RT0, RT1)
    for c in (RTc['mi'], RTc['sum']):
        ws.column_dimensions[c].hidden = True


# ===================================================================== 核算设置
def _hs(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 核算设置（收银渠道、银豹支付方式归哪个渠道、供应商扣款怎么记）', 'O')
    note(ws, '收银渠道：处理方式 到账＝钱以后会进账户（资金流水记「收银到账」时选这个渠道，没到的算待到账营业款）；冲预收＝用会员储值、购物卡付的（冲减以前收的钱）；'
             '记费用＝积分、送的券（算销售折扣）；记应收＝赊账。最后一个「未分渠道」固定：营业收入＋会员充值－支付方式合计（没导入支付方式的都在这里，算待到账）。'
             '右边是银豹导出的支付方式名称归到哪个渠道：支付方式表里出现新的名称，加在下面空行；归到「未分渠道」＝不单独算。扣款项目：供应商对账每一栏扣款怎么记。', 'O', height=72)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 11, 'B': 9, 'C': 13, 'D': 8, 'E': 46, 'F': 5, 'G': 2, 'H': 14, 'I': 11, 'J': 30, 'K': 5, 'L': 2, 'M': 14,
                'N': 13, 'O': 46, 'P': 5})
    section(ws, 3, '收银渠道', 'A')
    section(ws, 3, '银豹支付方式 → 渠道', 'H')
    section(ws, 3, '供应商扣款项目', 'M')
    heads(ws, 4, 'A', ['渠道', '处理方式', '通常到账账户', '预计费率', '说明'])
    head(ws, 4, 'F', '方式码', helper=True)
    for i, (name, mode, nt) in enumerate(CHANNELS):
        r = CH0 + i
        last = i == N_CH - 1
        (auto if last else inp)(ws, r, CHc['name'], name)
        (auto if last else inp)(ws, r, CHc['mode'], mode)
        inp(ws, r, CHc['acct'])
        inp(ws, r, CHc['rate'], None, '0.00%')
        c = (auto if last else inp)(ws, r, CHc['note'], nt)
        c.alignment = A_WRAP
        helper(ws, r, CHc['mode_i'], f'=IFERROR(MATCH({CHc["mode"]}{r},{arr(CH_MODES)},0),0)', INT)
    dv(ws, ','.join(CH_MODES), f'B{CH0}:B{CH1 - 1}')
    dv(ws, '=L_账户', f'C{CH0}:C{CH1}')
    cf_bad(ws, f'A{CH0}:A{CH1}', f'OR(A{CH0}="",COUNTIF($A${CH0}:$A${CH1},A{CH0})>1)')
    cf_bad(ws, f'B{CH0}:B{CH1}', f'$F{CH0}=0')
    heads(ws, 4, 'H', ['银豹支付方式', '归到渠道', '提示'])
    head(ws, 4, 'K', '渠道序', helper=True)
    for i, r in enumerate(range(MAP0, MAP1 + 1)):
        mp = METHOD_MAP[i] if i < len(METHOD_MAP) else (None, None)
        inp(ws, r, 'H', mp[0]); inp(ws, r, 'I', mp[1])
        n = tr(f'H{r}')
        helper(ws, r, 'K', f'=IF({n}="",0,IFERROR(MATCH({tr(f"I{r}")},渠道,0),0))', INT)
        ws.cell(r, CI('J'), codechain([
            (f'{n}=""', '缺支付方式名称'),
            (f'COUNTIF($H${MAP0}:$H${MAP1},{esc(n)})>1', '支付方式名称重复了（只认第一个）'),
            (f'K{r}=0', '渠道不对（从下拉选；这个支付方式先不算）'),
        ], empty_if=f'AND({n}="",TRIM(I{r}&"")="")'))
        auto(ws, r, 'J')
    tip_rules(ws, 'J', MAP0, MAP1)
    dv(ws, '=L_渠道', f'I{MAP0}:I{MAP1}')
    heads(ws, 4, 'M', ['扣款项目', '处理方式', '说明'])
    head(ws, 4, 'P', '方式码', helper=True)
    for i, name in enumerate(DED_ITEMS):
        r = DED0 + i
        auto(ws, r, 'M', name)
        inp(ws, r, 'N', DED_MODE[name])
        inp(ws, r, 'O', DED_NOTES.get(name))
        helper(ws, r, 'P', f'=IFERROR(MATCH(N{r},{arr(DED_MODES)},0),0)', INT)
    dv(ws, ','.join(DED_MODES), f'N{DED0}:N{DED1}')
    cf_bad(ws, f'N{DED0}:N{DED1}', f'$P{DED0}=0')
    for c in ('F', 'K', 'P'):
        ws.column_dimensions[c].hidden = True


# ===================================================================== 收支类别
def _lb(ws):
    C = LBc
    last = list_sheet(ws, LB_SPEC, C, ['name', 'type', 'note'], LB_HIDDEN, LB1, f'{CO} 收支类别（资金流水、费用登记选这里；类型决定怎么记）',
                      '类型：收入、费用＝算利润（费用类别前 24 个、收入类别前 6 个在利润表各占一行，再多的并到「其他」）；收银到账＝收银款进账户（要选收银渠道）；'
                      '付款＝付供应商货款、付费用登记里欠的（冲应付）；收款＝收客户欠款（冲应收）；预收款＝收银以外卖的购物卡、充值；资产购置＝买设备、装修；'
                      '资产处置＝卖旧设备的钱；借入、还款；往来＝押金、备用金、借支；股东投入；分红；内部转账＝自己账户互转、门店交款到总部；'
                      '发工资＝发工资表的实发；缴社保个税＝交社保公积金和代扣的个税。新类别往下面空行加，类型一定要选。',
                      {'name': 16, 'type': 11, 'note': 52, 'tip': 34}, 'A4', TAB_GRAY, note_h=72, hdr_h=30)
    for i, r in enumerate(range(R0, LB1 + 1)):
        c = CATEGORIES[i] if i < len(CATEGORIES) else (None,) * 3
        ws[f'{C["name"]}{r}'] = c[0]
        ws[f'{C["type"]}{r}'] = c[1]
        ws[f'{C["note"]}{r}'] = c[2]
    for r in range(R0, LB1 + 1):
        n = tr(f'{C["name"]}{r}')
        tc, rk = f'{C["tc"]}{r}', f'{C["rank"]}{r}'
        first = f'COUNTIF(${C["name"]}$3:{C["name"]}{r - 1},{esc(n)})=0'
        f = {
            'tc': f'=IF({n}="",0,IFERROR(MATCH({C["type"]}{r},{arr(LB_TYPES)},0),{DC}))',
            'rank': f'=IF(AND(OR({tc}=1,{tc}=2),{first}),1+COUNTIFS(${C["tc"]}$3:{C["tc"]}{r - 1},{tc},${C["rank"]}$3:{C["rank"]}{r - 1},">0"),0)',
            'line': f'=IF({rk}=0,0,IF({tc}=2,IF({rk}<={N_EXP},{rk},{N_EXP + 1}),IF({rk}<={N_INC},100+{rk},{100 + N_INC + 1})))',
            'tip': codechain([
                (f'{n}=""', '缺类别名称'),
                (f'NOT({first})', '类别重复了（只认第一个）'),
                (wild(n), WILD_MSG),
                (f'{tc}={DC}', '类型不对（从下拉选；这个类别先算待查）'),
                (f'AND({tc}=2,{rk}>{N_EXP})', f'（费用类别超过 {N_EXP} 个，利润表并到「其他费用类别」）'),
                (f'AND({tc}=1,{rk}>{N_INC})', f'（收入类别超过 {N_INC} 个，利润表并到「其他收入类别」）'),
            ], empty_if=f'AND({n}="",TRIM({C["type"]}{r}&"")="")'),
        }
        put(ws, r, C, f, LB_HIDDEN)
    finish(ws, C, LB_HIDDEN, C['tip'], LB1, last)
    dv(ws, ','.join(LB_TYPES), f'{C["type"]}{R0}:{C["type"]}{LB1}')


# ===================================================================== 往来单位
def _wl(ws):
    C = WLc
    fm = {'code': '@', 'days': INT, 'rate': '0.0%', 'ar0': MONEY, 'ap0': MONEY, 'ot0': MONEY}
    last = list_sheet(ws, WL_SPEC, C, WL_INPUT, WL_HIDDEN, WL1, f'{CO} 往来单位（供应商、客户、员工、个人；期初余额也填在这里）',
                      '一个单位一行，名称不能重复（资金流水、费用登记、对账按名称选；进货单按银豹的供应商名称或编码认）。经营方式：购销＝正常采购（进货算库存、应付）；'
                      '联营、代销＝卖了才结算（不算库存，按联营结算的返还金额算应付），扣点率是联营结算默认的扣点。账期（天）用来算逾期。'
                      '期初＝开账那天的余额（全公司的，不分门店）：期初应收＝对方欠我们的货款；期初应付＝我们欠供应商的货款；期初其他往来：正数＝对方欠我们（押金、借支），'
                      '负数＝我们欠对方（质保金、借款、开账时欠的税）。员工垫付的报销也要把员工加在这里。「收银赊账」是银豹赊账自动记的客户，别删。',
                      {'code': 11, 'name': 28, 'kind': 8, 'mode': 8, 'days': 7, 'rate': 8, 'ar0': 12, 'ap0': 12, 'ot0': 13,
                       'contact': 9, 'phone': 13, 'note': 26, 'tip': 32}, 'C4', TAB_GRAY, note_h=72, hdr_h=44, fmts=fm)
    for i, p in enumerate(PARTIES):
        r = R0 + i
        for k, v in zip(['code', 'name', 'kind', 'mode', 'note'], p):
            if v is not None:
                ws[f'{C[k]}{r}'] = v
    for r in range(R0, WL1 + 1):
        n = tr(f'{C["name"]}{r}')
        cd = tr(f'{C["code"]}{r}')
        g = lambda k: f'{C[k]}{r}'
        f = {
            'first': f'=IF({n}="",0,IF(COUNTIF(${C["name"]}$3:{C["name"]}{r - 1},{esc(n)})=0,1,0))',
            'codek': f'=IF({cd}="","","#"&{cd})',
            'tip': codechain([
                (f'{n}=""', '缺名称（这行不算）'),
                (f'{g("first")}=0', '名称重复了（只认第一个）'),
                (wild(n), WILD_MSG),
                (f'AND({cd}<>"",COUNTIF(${C["codek"]}${R0}:${C["codek"]}${WL1},{g("codek")})>1)', '编码重复了'),
                (f'ISNA(MATCH({g("kind")},{arr(WL_KINDS)},0))', '类型选 供应商／客户／员工／个人／其他'),
                (f'OR({nonnum(g("ar0"))},{nonnum(g("ap0"))},{nonnum(g("ot0"))},{nonnum(g("days"))})', '期初、账期要填数字'),
                (f'AND({g("rate")}<>"",OR(NOT(ISNUMBER({g("rate")})),{g("rate")}<0,{g("rate")}>=1))', '扣点率填 0～1（18% 填 18%）'),
                (f'AND({g("kind")}="供应商",ISNA(MATCH({g("mode")},{arr(SUP_MODES)},0)))', '注意：供应商的经营方式没选（购销／联营／代销）'),
            ], empty_if=f'AND({n}="",{cd}="",COUNTA({g("kind")}:{g("ot0")})=0)'),
        }
        put(ws, r, C, f, WL_HIDDEN, {'codek': None})
    finish(ws, C, WL_HIDDEN, C['tip'], WL1, last)
    dv(ws, ','.join(WL_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{WL1}')
    dv(ws, ','.join(SUP_MODES), f'{C["mode"]}{R0}:{C["mode"]}{WL1}')
    print_to_last(ws, [C['code'], C['name']], 'Z', last, WL1)


# ===================================================================== 期初余额
def _qc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 期初余额（其他项目，按门店、总部；各店、总部的未分配利润自动倒算）', 'Q')
    note(ws, '资金账户（基础资料）、往来单位的期初（往来单位表）、库存（基础资料门店的开账库存）、固定资产、长期待摊的期初在各自的表填，这里不要重复；这里只填其他的：'
             '待到账营业款（开账那天收银了还没到账的，按店填）、会员储值和购物卡券余额（欠顾客的）、借款、欠员工的工资、代扣还没交的社保个税、实收资本。'
             '会员储值、借款、工资、实收资本这些是全公司的，填在「总部」栏就好。下面是开账汇总：未分配利润＝资产－负债－实收资本，自动倒算。', 'Q', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 34, 'B': 5, 'P': 15, 'Q': 22})
    for u in range(1, HQ + 1):
        ws.column_dimensions[qc_col(u)].width = 14 if u == HQ else 13
    heads(ws, 3, 'A', ['项目', '方向'])
    for u in range(1, HQ + 1):
        head(ws, 3, qc_col(u), f"={q(JC)}${STc['name']}${ST0 + u - 1}&\"\"" if u <= N_ST else PUB)
    heads(ws, 3, QC_TOT, ['合计', '备注'])
    for i, (item, side) in enumerate(QC_ITEMS):
        r = QC0 + i
        auto(ws, r, 'A', item); auto(ws, r, 'B', side)
        for u in range(1, HQ + 1):
            inp(ws, r, qc_col(u), None, MONEY)
        auto(ws, r, QC_TOT, f'=SUM({qc_col(1)}{r}:{qc_col(HQ)}{r})', MONEY)
        inp(ws, r, QC_NOTE)
    section(ws, QC_SUM0 - 1, '开账汇总（借方为正；未分配利润＝倒算）')
    jc, gd, tx, wl = q(JC), q(GD), q(TX), q(WL)
    it = lambda name, u: f'N({qc_col(u)}{QC0 + [x[0] for x in QC_ITEMS].index(name)})'
    W = lambda c: f'{wl}${WLc[c]}${R0}:${WLc[c]}${WL1}'
    lines = [
        lambda u: f'=SUMIFS(账户期初,账户所属序,{u},账户第一个,1)',
        lambda u: (f'=N({jc}${STc["inv0"]}${ST0 + u - 1})' if u <= N_ST else '=0'),
        lambda u: f"=SUMIFS({gd}${GDc['onet']}${R0}:${GDc['onet']}${GD1},{gd}${GDc['st']}${R0}:${GDc['st']}${GD1},{u})",
        lambda u: f"=SUMIFS({tx}${TXc['onet']}${R0}:${TXc['onet']}${TX1},{tx}${TXc['st']}${R0}:${TXc['st']}${TX1},{u})",
        lambda u: (f'=SUMIFS({W("ar0")},{W("first")},1)-SUMIFS({W("ap0")},{W("first")},1)+SUMIFS({W("ot0")},{W("first")},1)' if u == HQ else '=0'),
        lambda u: '=' + it('待到账营业款', u) + ''.join('-' + it(x, u) for x in ('会员储值余额', '购物卡券余额', '短期借款', '应付职工薪酬', '代扣社保个税')),
        lambda u: '=-' + it('实收资本', u),
    ]
    for i, (lab, fn) in enumerate(zip(QC_SUM_LINES, lines)):
        r = QC_SUM0 + i
        plain(ws, r, 'A', lab)
        for u in range(1, HQ + 1):
            auto(ws, r, qc_col(u), fn(u), MONEY)
        auto(ws, r, QC_TOT, f'=SUM({qc_col(1)}{r}:{qc_col(HQ)}{r})', MONEY)
    total(ws, QC_RE, 'A', '＝未分配利润（开账时，倒算）')
    total(ws, QC_RE, 'B')
    for u in list(range(1, HQ + 1)):
        total(ws, QC_RE, qc_col(u), f'=SUM({qc_col(u)}{QC_SUM0}:{qc_col(u)}{QC_RE - 1})', MONEY)
    total(ws, QC_RE, QC_TOT, f'=SUM({qc_col(1)}{QC_RE}:{qc_col(HQ)}{QC_RE})', MONEY)


# ===================================================================== 资金流水
def _zj(ws):
    C = ZJc
    fm = {'date': DATE, 'inc': MONEY, 'out': MONEY, 'fee': MONEY}
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} 资金流水（九家店、总部所有账户混合登记，一笔一行）',
                      '一行一笔，收入、支出只填一边，每行自动算这个账户记到这一行的余额。门店（淡绿）自动＝账户所属（门店的现金就是那家店，总部的卡就是总部），'
                      '这笔钱其实是哪家店的就改成那家店。收银款到账（门店现金交款、存银行，微信支付宝银行卡结算到账）类别选「收银到账」并选收银渠道，扣了手续费的，收入填实际到账、'
                      '手续费填扣掉的；一笔到账有好几家店的，门店选总部（按各店还没到账的收银比例分）。付供应商、付费用欠款、收客户欠款、往来要选往来单位。'
                      '自己账户互转、门店现金交到总部选「内部转账」并填对方账户（一行就记两边）。发工资、缴社保个税冲工资表计提的。灰色列自动。',
                      {'date': 11, 'acct': 13, 'store': 11, 'cat': 14, 'party': 18, 'ch': 9, 'memo': 24, 'inc': 13, 'out': 13, 'fee': 10,
                       'peer': 12, 'person': 8, 'doc': 10, 'note': 14, 'bal': 14, 'tip': 32}, 'E4', TAB_BLUE, note_h=84, hdr_h=48,
                      fmts=fm, calc=['store'])
    for r in range(R0, ZJ1 + 1):
        g = lambda k: f'${C[k]}{r}'
        calc_cell(ws, r, C['store'], f'=IF({g("acct_i")}=0,"",INDEX(门店位,INDEX(账户所属序,{g("acct_i")}))&"")', GEN)
        ai, ct = g('acct_i'), g('ct')
        valid = f'AND({ai}>0,ISNUMBER({g("date")}),{g("date")}>=开账日)'
        rawt = f'INDEX(类别类型码,{g("cat_i")})'
        rs = lambda k: f'${C[k]}${R0}:{C[k]}{r}'
        f = {
            'acct_i': '=' + idx(g('acct'), '账户'),
            'st': f'=IF({ai}=0,0,IF({tr(g("store"))}="",INDEX(账户所属序,{ai}),IFERROR(MATCH({tr(g("store"))},门店位,0),{HQ})))',
            'cat_i': '=' + idx(g('cat'), '类别'),
            'ct': f'=IF({ai}=0,0,IF({g("cat_i")}=0,{DC},IF(AND({rawt}={TC["收银到账"]},{g("ch_i")}=0),{DC},{rawt})))',
            'line': f'=IF(OR({ct}=1,{ct}=2),INDEX(类别行码,{g("cat_i")}),0)',
            'party_i': '=' + idx(g('party'), '往来'),
            'ch_i': '=' + idx(g('ch'), '渠道'),
            'peer_i': '=' + idx(g('peer'), '账户'),
            'ym': f'={ymf(g("date"))}',
            'net': f'=IF({valid},N({g("inc")})-N({g("out")}),0)',
            'fee_n': f'=IF(AND({valid},{ct}={TC["收银到账"]}),N({g("fee")}),0)',
            'gr': f'=IF({ct}={TC["收银到账"]},{g("net")}+{g("fee_n")},0)',
            'bal': (f'=IF({ai}=0,"",INDEX(账户期初,{ai})+SUMIFS({rs("net")},{rs("acct_i")},{ai})'
                    f'-SUMIFS({rs("net")},{rs("peer_i")},{ai},{rs("ct")},{TC["内部转账"]}))'),
        }
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({g("date")}))', '日期没填或不是日期（这笔不算）'),
            (f'{g("date")}<开账日', '日期在开账日期以前（开账前的余额填在期初；这笔不算）'),
            (f'{tr(g("acct"))}=""', '缺账户（这笔不算）'),
            (f'{ai}=0', '账户不在基础资料（这笔不算）'),
            (f'OR({nonnum(g("inc"))},{nonnum(g("out"))},{nonnum(g("fee"))})', '金额要填数字'),
            (f'AND(N({g("inc")})<>0,N({g("out")})<>0)', '收入、支出只填一边'),
            (f'N({g("inc")})+N({g("out")})=0', '缺金额'),
            (f'AND({tr(g("store"))}<>"",ISNA(MATCH({tr(g("store"))},门店位,0)))', '门店不对（从下拉选门店或「总部」；先算总部）'),
            (f'{tr(g("cat"))}=""', '缺类别（这笔先算待查）'),
            (f'{g("cat_i")}=0', '类别不在收支类别（这笔先算待查）'),
            (f'AND({rawt}={TC["收银到账"]},{tr(g("ch"))}="")', '收银到账要选收银渠道（这笔先算待查）'),
            (f'AND({tr(g("ch"))}<>"",{g("ch_i")}=0)', '收银渠道不对（从下拉选）'),
            (f'{ct}={DC}', '这个类别的类型不对：到收支类别选类型（这笔先算待查）'),
            (f'AND({ct}={TC["内部转账"]},{tr(g("peer"))}="")', '内部转账要填对方账户（这笔先算待查）'),
            (f'AND({tr(g("peer"))}<>"",{g("peer_i")}=0)', '对方账户不在基础资料（这笔先算待查）'),
            (f'AND({g("peer_i")}>0,{g("peer_i")}={ai})', '对方账户不能是本账户'),
            (f'AND({tr(g("peer"))}<>"",{ct}<>{TC["内部转账"]})', '填了对方账户的话，类别要选内部转账'),
            (f'AND(N({g("fee")})<>0,{ct}<>{TC["收银到账"]})', '手续费只在收银到账填（别的手续费记费用类别）'),
            (f'AND(OR({ct}={TC["付款"]},{ct}={TC["收款"]},{ct}={TC["往来"]}),{tr(g("party"))}="")', '付款、收款、往来要选往来单位（先算待查）'),
            (f'AND({tr(g("party"))}<>"",{g("party_i")}=0)', '往来单位不在往来单位表（付款、收款、往来的先算待查）'),
            (f'AND({tr(g("ch"))}<>"",{ct}<>{TC["收银到账"]})', '注意：填了收银渠道，但类别不是收银到账'),
            (f'AND({ct}=1,N({g("out")})<>0)', '注意：收入类别记在支出（退款可以，其他请看一下）'),
            (f'AND({ct}=2,N({g("inc")})<>0)', '注意：费用类别记在收入（退回可以，其他请看一下）'),
            (f'AND(N({g("bal")})<-0.005,INDEX(账户类型,{ai})<>"个人代付")', '注意：余额为负：期初没填或漏记收入'),
        ], empty_if=f'AND({g("date")}="",{tr(g("acct"))}="",N({g("inc")})=0,N({g("out")})=0,{tr(g("cat"))}="")')
        put(ws, r, C, f, ZJ_HIDDEN, {'bal': MONEY, 'net': MONEY, 'fee_n': MONEY, 'gr': MONEY})
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}'); dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')
    dv(ws, '=L_门店', f'{C["store"]}{R0}:{C["store"]}{ZJ1}')
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}')
    dv(ws, '=L_往来', f'{C["party"]}{R0}:{C["party"]}{ZJ1}', warn=True)
    dv(ws, '=L_渠道', f'{C["ch"]}{R0}:{C["ch"]}{ZJ1}')
    print_to_last(ws, [C['date'], C['acct']], 'AE', last, ZJ1)


# ===================================================================== 银豹导出贴上的表：通用
class Paste:
    """per-row pieces shared by the four paste sheets"""
    def __init__(self, sheet, C, H, last, miss, r1, anchors):
        self.C, self.H, self.last, self.miss, self.r1, self.anchors = C, H, last, miss, r1, anchors
        self.sheet = sheet

    def g(self, k, r):
        return f'${self.C[k]}{r}'

    def row(self, r):
        return f'$A{r}:${self.last}{r}'

    def slot(self, r):
        return f'MAX(1,MIN({self.g("hk", r)},{N_HDR}))'

    def pos(self, key, r):
        h = self.H[key]
        return f'INDEX(${h}${R0}:${h}${R0 + N_HDR - 1},{self.slot(r)})'

    def v(self, key, r):
        return f'INDEX($A{r}:${L(self.miss)}{r},1,{self.pos(key, r)})'

    def has(self, key, r):
        return f'({self.pos(key, r)}<>{self.miss})'

    def chain(self, names, hdr):
        f = str(self.miss)
        for nm_ in reversed(names):
            f = f'IFERROR(MATCH("{nm_}",{hdr},0),{f})'
        return f

    def data0(self, r):
        return f'AND({self.g("is_hdr", r)}=0,{self.g("hk", r)}>0,{self.g("hk", r)}<={N_HDR},{self.g("tot", r)}=0)'

    def common(self, ws, r, amt_keys, store_key='store'):
        """is_hdr, hk, st_c, d_c, nm, no, d_raw, st, ym, tot (1 = 合计 row, 2 = no amount: title / blank), st_name, date"""
        g = lambda k: self.g(k, r)
        a, b = self.anchors
        cnt = lambda names: '+'.join(f'COUNTIF({self.row(r)},"{x}")' for x in names)
        f = {
            'is_hdr': f'=IF(AND(({cnt(a)})>0,({cnt(b)})>0),1,0)',
            'hk': f'={g("is_hdr")}' if r == R0 else f'=${self.C["hk"]}{r - 1}+{g("is_hdr")}',
            'st_c': (f'=IF({tr(g("st_in"))}<>"",{tr(g("st_in"))},"")' if r == R0 else
                     f'=IF({tr(g("st_in"))}<>"",{tr(g("st_in"))},IF({g("is_hdr")}=1,"",${self.C["st_c"]}{r - 1}))'),
            'd_c': (f'=IF(ISNUMBER({g("d_in")}),INT({g("d_in")}),"")' if r == R0 else
                    f'=IF(ISNUMBER({g("d_in")}),INT({g("d_in")}),IF({g("is_hdr")}=1,"",${self.C["d_c"]}{r - 1}))'),
            'tot': (f'=IF((COUNTIF({self.row(r)},"合计")+COUNTIF({self.row(r)},"总计")+COUNTIF({self.row(r)},"小计")+COUNTIF({self.row(r)},"合计:")'
                    f'+COUNTIF({self.row(r)},"合计："))>0,1,IF(AND(' + ','.join(f'{tr(self.v(k, r))}=""' for k in amt_keys) + '),2,0))'),
            'nm': f'=IF({g("hk")}=0,"",IF({tr(self.v(store_key, r))}<>"",{tr(self.v(store_key, r))},{g("st_c")}))',
            'no': f'=IF({g("hk")}=0,"",{tr(self.v("no", r))})',
            'd_raw': f'=IF({g("hk")}=0,"",IF(ISNUMBER({self.v("date", r)}),{self.v("date", r)},{tr(self.v("date", r))}))',
        }
        nm_, no_ = g('nm'), g('no')
        byno = f'IF({no_}="",0,IFERROR(MATCH("#"&{no_},银豹店号键,0),0))'
        f['st'] = (f'=IF(OR({g("is_hdr")}=1,{g("hk")}=0),0,IF({nm_}<>"",IFERROR(MATCH({nm_},门店名,0),IFERROR(MATCH({nm_},银豹店名,0),{byno})),{byno}))')
        f['date'] = (f'=IF(NOT({self.data0(r)}),"",IF({g("d_raw")}<>"",{datev(g("d_raw"))},IF(ISNUMBER({g("d_c")}),{g("d_c")},"")))')
        f['ym'] = f'={ymf(g("date"))}'
        f['st_name'] = f'=IF(NOT({self.data0(r)}),"",IF({g("st")}>0,INDEX(门店名,{g("st")})&"",{nm_}))'
        return f

    def common_tips(self, r, d_ok=True):
        g = lambda k: self.g(k, r)
        out = [
            (f'{g("is_hdr")}=1', '（表头）'),
            (f'{g("hk")}=0', '（表头以前的行：标题等，不算）'),
            (f'{g("hk")}>{N_HDR}', f'贴的次数太多（超过 {N_HDR} 个表头），这行不算：请换一本新的录入本'),
            (f'{g("tot")}=1', '（合计行，不算）'),
            (f'{g("tot")}=2', '（没有金额的行：标题、空行等，不算）'),
        ]
        if d_ok:
            out += [
                (f'AND({g("d_raw")}="",NOT(ISNUMBER({g("d_c")})),NOT({self.has("date", r)}))', '导出没有日期栏：在右边「日期」填这一批的日期（这行不算）'),
                (f'AND({g("d_raw")}<>"",NOT(ISNUMBER({g("date")})),{g("st")}>0)', '日期认不出来（要像 2026-01-05 这样；这行不算）'),
                (f'NOT(ISNUMBER({g("date")}))', '（没有日期的行，不算）'),
            ]
        out += [
            (f'AND({g("st")}=0,{g("nm")}="",{g("no")}="")', '导出没有门店栏：在右边「门店」填这一批是哪家店（这行不算）'),
            (f'{g("st")}=0', '门店认不出来：基础资料填「银豹门店名称」或「银豹门店编号」，或在右边「门店」填（这行不算）'),
            (f'{g("date")}<开账日', '（开账以前的，不算）'),
        ]
        return out

    def empty_if(self, r, extra=()):
        g = lambda k: self.g(k, r)
        parts = [f'COUNTA({self.row(r)})=0', f'{tr(g("st_in"))}=""', f'{g("d_in")}=""'] + list(extra)
        return 'AND(' + ','.join(parts) + ')'

    def header_table(self, ws, fields):
        """slot k (row R0+k-1): the row (counted from A4) of the k-th header, and the column of each field in it"""
        hr = self.H['h_row']
        hk = self.C['hk']
        for k in range(1, N_HDR + 1):
            r = R0 + k - 1
            helper(ws, r, hr, f'=IFERROR(MATCH({k},${hk}${R0}:${hk}${self.r1},0),0)', INT)
            hdr = f'INDEX($A${R0}:${self.last}${self.r1},${hr}{r},0)'
            for key, names in fields.items():
                helper(ws, r, self.H[key], f'=IF(${hr}{r}=0,{self.miss},{self.chain(names, hdr)})', INT)
        for k, _ in self.hspec:
            ws.column_dimensions[self.H[k]].hidden = True


def paste_sheet(ws, sheet, C, H, hspec, last, miss, r1, spec, hidden, title_text, note_text, widths_, tab):
    ws.sheet_properties.tabColor = tab
    vis_last = C['tip']
    title(ws, title_text, vis_last)
    note(ws, note_text, vis_last, height=72)
    ws.freeze_panes = 'A4'
    for c in range(1, col_no(last) + 1):
        ws.column_dimensions[L(c)].width = 11
    ws.column_dimensions[L(miss)].width = 2
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴银豹导出的整张表（A～{last}，连表头一起）；下一次接着往下贴')
    c3.font = F_NOTE
    for k, h in spec:
        head(ws, 3, C[k], h, helper=k in hidden)
    for k, h in hspec:
        head(ws, 3, H[k], h, helper=True)
    ws.row_dimensions[3].height = 58
    widths(ws, {C[k]: w for k, w in widths_.items()})
    for r in range(R0, r1 + 1):
        inp(ws, r, C['st_in'])
        inp(ws, r, C['d_in'], None, DATE)
    P = Paste(sheet, C, H, last, miss, r1, ANCHORS[sheet])
    P.hspec = hspec
    return P


def finish_paste(ws, P, C, hidden, r1, extra_dv=()):
    tip_rules(ws, C['tip'], R0, r1)
    for k in hidden:
        ws.column_dimensions[C[k]].hidden = True
    dv(ws, '=L_店', f'{C["st_in"]}{R0}:{C["st_in"]}{r1}', warn=True)


# ===================================================================== 销售汇总
def _sk(ws):
    C, H = SKc, SKh
    P = paste_sheet(ws, SK, C, H, SK_HSPEC, SK_LAST, SK_MISS, SK1, SK_SPEC, [k for k, _ in SK_SPEC if k in
                    ('is_hdr', 'hk', 'st_c', 'd_c', 'nm', 'no', 'd_raw', 'st', 'ym', 'tot', 'sales', 'disc', 'ret')],
                    f'{CO} 销售汇总（银豹「销售汇总」按门店、按天导出，整张贴在 A4，往下接着贴）',
                    '每个月导出一次（九家店一起、按门店按天；或者一家店一张），从 A4 开始整张贴（标题、表头、合计一起贴也没关系，只算认得出门店和日期的行；同一家店同一天'
                    '贴了两次只算第一次）。右边自动认出：门店（门店栏，或银豹门店名称、编号；导出没有门店栏的在「门店」填）、日期、营业收入（实收金额；没有实收就用'
                    '销售额－优惠－退货）、银豹的销售成本（成本，或销售额－毛利）、单数、会员充值。每一批的表头决定栏位，表头名称不一样的话请联系改。',
                    {'st_in': 12, 'd_in': 12, 'st_name': 12, 'date': 12, 'rev': 12, 'cost': 12, 'cnt': 8, 'topup': 10, 'use': 6, 'tip': 40},
                    TAB_PURPLE)
    P.header_table(ws, {'p_store': HDR['store'], 'p_no': HDR['no'], 'p_date': HDR['date'], 'p_sales': HDR['sales'],
                        'p_disc': HDR['disc'], 'p_ret': HDR['ret'], 'p_rev': HDR['rev'], 'p_cost': HDR['cost'], 'p_gp': HDR['gp'],
                        'p_cnt': HDR['cnt'], 'p_topup': HDR['topup']})
    keymap = {'store': 'p_store', 'no': 'p_no', 'date': 'p_date', 'sales': 'p_sales', 'disc': 'p_disc', 'ret': 'p_ret', 'rev': 'p_rev',
              'cost': 'p_cost', 'gp': 'p_gp', 'cnt': 'p_cnt', 'topup': 'p_topup'}
    P.H = {**H, **{k: H[v] for k, v in keymap.items()}}
    hidden = ['is_hdr', 'hk', 'st_c', 'd_c', 'nm', 'no', 'd_raw', 'st', 'ym', 'tot', 'sales', 'disc', 'ret']
    for r in range(R0, SK1 + 1):
        g = lambda k: P.g(k, r)
        v = lambda k: P.v(k, r)
        d0 = P.data0(r)
        f = P.common(ws, r, ['rev', 'sales'])
        f.update({
            'sales': f'=IF({d0},{num(v("sales"))},"")',
            'disc': f'=IF({d0},ABS({num(v("disc"))}),"")',
            'ret': f'=IF({d0},ABS({num(v("ret"))}),"")',
            'rev': f'=IF({d0},IF({P.has("rev", r)},{num(v("rev"))},N({g("sales")})-N({g("disc")})-N({g("ret")})),"")',
            'cost': f'=IF({d0},IF({P.has("cost", r)},{num(v("cost"))},IF({P.has("gp", r)},N({g("rev")})-{num(v("gp"))},0)),"")',
            'cnt': f'=IF({d0},{num(v("cnt"))},"")',
            'topup': f'=IF({d0},{num(v("topup"))},"")',
            'use': (f'=IF(AND({d0},{g("st")}>0,ISNUMBER({g("date")})),IF(AND({g("date")}>=开账日,'
                    f'COUNTIFS(${C["st"]}$3:{C["st"]}{r - 1},{g("st")},${C["date"]}$3:{C["date"]}{r - 1},{g("date")})=0),1,0),0)'),
        })
        f['tip'] = codechain(P.common_tips(r) + [
            (f'{g("use")}=0', '（同一家店同一天贴过了，这行不算）'),
            (f'N({g("rev")})<0', '注意：营业收入是负数'),
            (f'AND(NOT({P.has("rev", r)}),NOT({P.has("sales", r)}))', '注意：这一批没有实收、销售额栏'),
        ], empty_if=P.empty_if(r))
        put(ws, r, C, f, hidden, {'st_name': None, 'date': DATE, 'rev': MONEY, 'cost': MONEY, 'cnt': NUM, 'topup': MONEY, 'use': USE_FMT,
                                  'sales': MONEY, 'disc': MONEY, 'ret': MONEY, 'st_c': None, 'nm': None, 'no': None, 'd_raw': None, 'd_c': DATE})
    finish_paste(ws, P, C, hidden, SK1)


# ===================================================================== 支付方式
def _zf(ws):
    C, H = ZFc, ZFh
    hidden = ['is_hdr', 'hk', 'st_c', 'd_c', 'nm', 'no', 'd_raw', 'st', 'ym', 'tot', 'ch_i', 'mode', 'key']
    P = paste_sheet(ws, ZF, C, H, ZF_HSPEC, ZF_LAST, ZF_MISS, ZF1, ZF_SPEC, hidden,
                    f'{CO} 支付方式（银豹「支付方式汇总」，一行一种支付方式，整张贴在 A4，往下接着贴）',
                    '每家店每个月导出一次（或按天），从 A4 开始整张贴。导出里没有门店、日期栏的，在右边「门店」「日期」填这一批是哪家店、哪个月（日期填这个月 1 号），'
                    '填在这一批的第一行就好（往下沿用到下一个表头）。支付方式按「核算设置」右边的对照表归到收银渠道（现金、微信、支付宝、银行卡、会员储值……），'
                    '对照表里没有的名称是红字，加上就算。金额＝实收金额（没有实收就用金额－退款）。同一家店同一天同一种支付方式贴了两次只算第一次。',
                    {'st_in': 12, 'd_in': 12, 'st_name': 12, 'date': 12, 'method': 11, 'ch': 9, 'amt': 12, 'use': 6, 'tip': 40}, TAB_PURPLE)
    P.header_table(ws, {'p_method': HDR['method'], 'p_net': HDR['net'], 'p_gross': HDR['gross'], 'p_refund': HDR['refund'],
                        'p_store': HDR['store'], 'p_no': HDR['no'], 'p_date': HDR['date']})
    P.H = {**H, 'method': H['p_method'], 'net': H['p_net'], 'gross': H['p_gross'], 'refund': H['p_refund'], 'store': H['p_store'],
           'no': H['p_no'], 'date': H['p_date']}
    for r in range(R0, ZF1 + 1):
        g = lambda k: P.g(k, r)
        v = lambda k: P.v(k, r)
        d0 = P.data0(r)
        f = P.common(ws, r, ['net', 'gross'])
        m = g('method')
        f.update({
            'method': f'=IF({d0},{tr(v("method"))},"")',
            'ch_i': f'=IF({m}="",0,IFERROR(INDEX(对照渠道序,MATCH({esc(m)},对照名称,0)),0))',
            'ch': f'=IF({g("ch_i")}=0,"",INDEX(渠道,{g("ch_i")})&"")',
            'mode': f'=IF({g("ch_i")}=0,0,INDEX(渠道方式码,{g("ch_i")}))',
            'amt': f'=IF({d0},IF({P.has("net", r)},{num(v("net"))},{num(v("gross"))}-ABS({num(v("refund"))})),"")',
            'key': f'=IF(AND({g("st")}>0,ISNUMBER({g("date")}),{m}<>""),"#"&{g("st")}&"|"&TEXT({g("date")},"0")&"|"&{m},"")',
            'use': (f'=IF(AND({d0},{g("st")}>0,ISNUMBER({g("date")}),{m}<>"",{g("ch_i")}>0),IF(AND({g("date")}>=开账日,'
                    f'COUNTIF(${C["key"]}$3:{C["key"]}{r - 1},{esc(g("key"))})=0),1,0),0)'),
        })
        f['tip'] = codechain(P.common_tips(r) + [
            (f'{m}=""', '（没有支付方式的行，不算）'),
            (f'{g("ch_i")}=0', '这个支付方式在「核算设置」的对照表里没有：加上就算（这行不算）'),
            (f'{g("use")}=0', '（同一家店同一天这个支付方式贴过了，这行不算）'),
            (f'{g("ch_i")}={N_CH}', '（归到未分渠道，不单独算）'),
        ], empty_if=P.empty_if(r))
        put(ws, r, C, f, hidden, {'st_name': None, 'date': DATE, 'method': None, 'ch': None, 'amt': MONEY, 'use': USE_FMT, 'st_c': None,
                                  'nm': None, 'no': None, 'd_raw': None, 'd_c': DATE, 'key': None})
    finish_paste(ws, P, C, hidden, ZF1)


# ===================================================================== 分类销售
def _fl(ws):
    C, H = FLc, FLh
    hidden = ['is_hdr', 'hk', 'st_c', 'd_c', 'nm', 'no', 'd_raw', 'st', 'ym', 'tot', 'cat_i', 'first', 'ck']
    P = paste_sheet(ws, FL, C, H, FL_HSPEC, FL_LAST, FL_MISS, FL1, FL_SPEC, hidden,
                    f'{CO} 分类销售（银豹「商品分类销售汇总」，一行一个分类，整张贴在 A4，往下接着贴）',
                    '每家店每个月导出一次，从 A4 开始整张贴；导出里没有门店、日期栏的，在右边「门店」「日期」填（日期填这个月 1 号）。只用来看各店各分类的销售额、毛利'
                    '（报表本「销售分析」），利润表的营业收入、成本还是按销售汇总、进销存算。同一家店同一天同一个分类贴了两次只算第一次。',
                    {'st_in': 12, 'd_in': 12, 'st_name': 12, 'date': 12, 'cat': 14, 'qty': 9, 'amt': 12, 'cost': 12, 'use': 6, 'tip': 40},
                    TAB_PURPLE)
    P.header_table(ws, {'p_cat': HDR['cat'], 'p_qty': HDR['qty'], 'p_amt': HDR['amt_fl'], 'p_cost': HDR['cost'], 'p_gp': HDR['gp'],
                        'p_store': HDR['store'], 'p_no': HDR['no'], 'p_date': HDR['date']})
    P.H = {**H, 'cat': H['p_cat'], 'qty': H['p_qty'], 'amt': H['p_amt'], 'cost': H['p_cost'], 'gp': H['p_gp'], 'store': H['p_store'],
           'no': H['p_no'], 'date': H['p_date']}
    for r in range(R0, FL1 + 1):
        g = lambda k: P.g(k, r)
        v = lambda k: P.v(k, r)
        d0 = P.data0(r)
        f = P.common(ws, r, ['amt'])
        ct = g('cat')
        f.update({
            'cat': f'=IF({d0},{tr(v("cat"))},"")',
            'qty': f'=IF({d0},{num(v("qty"))},"")',
            'amt': f'=IF({d0},{num(v("amt"))},"")',
            'cost': f'=IF({d0},IF({P.has("cost", r)},{num(v("cost"))},IF({P.has("gp", r)},N({g("amt")})-{num(v("gp"))},0)),"")',
            'use': (f'=IF(AND({d0},{g("st")}>0,ISNUMBER({g("date")}),{ct}<>""),IF(AND({g("date")}>=开账日,'
                    f'COUNTIFS(${C["st"]}$3:{C["st"]}{r - 1},{g("st")},${C["date"]}$3:{C["date"]}{r - 1},{g("date")},'
                    f'${C["cat"]}$3:{C["cat"]}{r - 1},{esc(ct)})=0),1,0),0)'),
            'cat_i': f'=IF({g("use")}=0,0,IFERROR(MATCH({esc(ct)},${C["cat"]}${R0}:${C["cat"]}${FL1},0),0))',
            'first': f'=IF({g("use")}=0,0,IF(COUNTIFS(${C["cat_i"]}$3:{C["cat_i"]}{r - 1},{g("cat_i")},${C["use"]}$3:{C["use"]}{r - 1},1)=0,1,0))',
            'ck': f'={g("first")}' if r == R0 else f'=${C["ck"]}{r - 1}+{g("first")}',
        })
        f['tip'] = codechain(P.common_tips(r) + [
            (f'{ct}=""', '（没有分类的行，不算）'),
            (f'{g("use")}=0', '（同一家店同一天这个分类贴过了，这行不算）'),
            (wild(ct), '注意：分类名称里有 * ? ~'),
        ], empty_if=P.empty_if(r))
        put(ws, r, C, f, hidden, {'st_name': None, 'date': DATE, 'cat': None, 'qty': NUM, 'amt': MONEY, 'cost': MONEY, 'use': USE_FMT,
                                  'st_c': None, 'nm': None, 'no': None, 'd_raw': None, 'd_c': DATE})
    finish_paste(ws, P, C, hidden, FL1)


# ===================================================================== 进货单
def _jh(ws):
    C, H = JHc, JHh
    hidden = ['is_hdr', 'hk', 'st_c', 'd_c', 'nm', 'no', 'd_raw', 'st', 'ym', 'tot', 'party_i', 'key', 'bad']
    P = paste_sheet(ws, JH, C, H, JH_HSPEC, JH_LAST, JH_MISS, JH1, JH_SPEC, hidden,
                    f'{CO} 进货单（银豹「进货单／收货单」导出，一行一张单或一个商品，整张贴在 A4，往下接着贴）',
                    '正常采购（购销）的进货、退货：每个月导出一次（九家店一起、或一家店一张），从 A4 开始整张贴。右边自动认出门店（收货门店栏；没有门店栏的在「门店」填）、'
                    '日期（进货日期、单据日期…）、单号、供应商（按往来单位的编码或名称认；认不出来的在「供应商」手选，或先加进往来单位）、金额（单据类型是退货的记负数）。'
                    '作废、未审核的单不算；同一家店同一张单（明细的话同一个商品、数量、金额）贴了两次只算第一次。进货记门店库存、记应付（全公司）。',
                    {'st_in': 12, 'd_in': 12, 'sup_pick': 16, 'st_name': 12, 'date': 12, 'doc': 15, 'sup': 20, 'amt': 12, 'use': 6, 'tip': 40},
                    TAB_PURPLE)
    for r in range(R0, JH1 + 1):
        inp(ws, r, C['sup_pick'])
    P.header_table(ws, {'p_doc': HDR['doc'], 'p_store': HDR['store_jh'], 'p_no': HDR['no'], 'p_sup': HDR['sup'],
                        'p_supcode': HDR['supcode'], 'p_date': HDR['date_jh'], 'p_amt': HDR['amt_jh'], 'p_type': HDR['type'],
                        'p_status': HDR['status'], 'p_item': HDR['item'], 'p_qty': HDR['qty_jh']})
    P.H = {**H, 'doc': H['p_doc'], 'store': H['p_store'], 'no': H['p_no'], 'sup': H['p_sup'], 'supcode': H['p_supcode'],
           'date': H['p_date'], 'amt': H['p_amt'], 'type': H['p_type'], 'status': H['p_status'], 'item': H['p_item'], 'qty': H['p_qty']}
    for r in range(R0, JH1 + 1):
        g = lambda k: P.g(k, r)
        v = lambda k: P.v(k, r)
        d0 = P.data0(r)
        f = P.common(ws, r, ['amt'])
        sname, scode = tr(v('sup')), tr(v('supcode'))
        byname = f'IF({sname}="",0,IFERROR(MATCH({esc(sname)},往来,0),0))'
        raw = num(v('amt'))
        signed = f'IF(ISNUMBER(FIND("退",{v("type")}&"")),-ABS({raw}),{raw})'
        st_txt = f'{v("status")}&""'
        f.update({
            'doc': f'=IF({d0},{tr(v("doc"))},"")',
            'party_i': (f'=IF(NOT({d0}),0,IF({tr(g("sup_pick"))}<>"",{idx(g("sup_pick"), "往来")},IF({scode}<>"",'
                        f'IFERROR(MATCH("#"&{scode},往来编码键,0),{byname}),{byname})))'),
            'sup': f'=IF(NOT({d0}),"",IF({g("party_i")}>0,INDEX(往来,{g("party_i")})&"",{sname}))',
            'amt': f'=IF({d0},{signed},"")',
            'bad': (f'=IF(NOT({d0}),0,IF(OR(' + ','.join(f'ISNUMBER(FIND("{x}",{st_txt}))' for x in BAD_STATUS) + '),1,0))'),
            'key': (f'=IF(OR(NOT({d0}),{g("st")}=0),"","#"&{g("st")}&"|"&IF({g("doc")}<>"",{g("doc")},TEXT(N({g("date")}),"0")&"|"&{g("party_i")})'
                    f'&"|"&{tr(v("item"))}&"|"&{tr(v("qty"))}&"|"&TEXT(N({g("amt")}),"0.00"))'),
            'use': (f'=IF(AND({d0},{g("st")}>0,ISNUMBER({g("date")}),{g("party_i")}>0,{g("bad")}=0,N({g("amt")})<>0),'
                    f'IF(AND({g("date")}>=开账日,COUNTIF(${C["key"]}$3:{C["key"]}{r - 1},{esc(g("key"))})=0),1,0),0)'),
        })
        f['tip'] = codechain(P.common_tips(r) + [
            (f'{g("bad")}=1', '（作废、未审核的单，不算）'),
            (f'AND({tr(g("sup_pick"))}<>"",{g("party_i")}=0)', '手选的供应商不在往来单位（这行不算）'),
            (f'AND({sname}="",{scode}="")', '没有供应商（在右边「供应商」手选；这行不算）'),
            (f'{g("party_i")}=0', '供应商认不出来：先加进往来单位（名称或编码要一样），或在右边「供应商」手选（这行不算）'),
            (f'N({g("amt")})=0', '（金额是 0，不算）'),
            (f'{g("use")}=0', '（同一家店同一张单贴过了，这行不算）'),
            (f'IFERROR(INDEX(往来经营方式,{g("party_i")}),"")<>"购销"', '注意：这个供应商的经营方式不是购销（联营的请用联营结算）'),
        ], empty_if=P.empty_if(r, [f'{tr(g("sup_pick"))}=""']))
        put(ws, r, C, f, hidden, {'st_name': None, 'date': DATE, 'doc': None, 'sup': None, 'amt': MONEY, 'use': USE_FMT, 'st_c': None,
                                  'nm': None, 'no': None, 'd_raw': None, 'd_c': DATE, 'key': None})
    finish_paste(ws, P, C, hidden, JH1)
    dv(ws, '=L_往来', f'{C["sup_pick"]}{R0}:{C["sup_pick"]}{JH1}', warn=True)


# ===================================================================== 联营结算
def _ly(ws):
    C = LYc
    fm = {'date': DATE, 'd0': DATE, 'd1': DATE, 'sales': MONEY, 'fees': MONEY}
    last = list_sheet(ws, LY_SPEC, C, LY_INPUT, LY_HIDDEN, LY1, f'{CO} 联营结算（联营、代销专柜每次结算一行，手填）',
                      '联营、代销专柜：结算日期、门店、专柜（往来单位里的供应商）、期间、销售额（这段时间专柜卖的，已经在银豹的营业收入里）、扣点率（淡绿＝往来单位填的扣点率）、'
                      '扣点金额（淡绿＝销售额×扣点率，可以直接改）、其他扣费（租金、管理费、刷卡手续费等）；返还金额＝销售额－扣点－其他扣费＝要付给专柜的（记应付）。'
                      '期间止那个月入账（没填按结算日期）。联营商品不算库存。总额法：销售额算收入、返还算成本；净额法：收入只算扣点和扣费。',
                      {'date': 11, 'store': 9, 'party': 20, 'd0': 11, 'd1': 11, 'sales': 12, 'rate': 9, 'comm': 12, 'fees': 12, 'ret': 12,
                       'doc': 12, 'note': 16, 'tip': 34}, 'D4', TAB_BLUE, note_h=72, hdr_h=48, fmts=fm, calc=LY_CALC)
    for r in range(R0, LY1 + 1):
        g = lambda k: f'${C[k]}{r}'
        pi = g('party_i')
        calc_cell(ws, r, C['rate'], f'=IF({pi}=0,"",IF(ISNUMBER(INDEX(往来扣点率,{pi})),INDEX(往来扣点率,{pi}),""))', RATE)
        calc_cell(ws, r, C['comm'], f'=IF(AND(ISNUMBER({g("sales")}),ISNUMBER({g("rate")})),ROUND({g("sales")}*{g("rate")},2),"")', MONEY)
        f = {
            'st': '=' + store_only(g('store')),
            'party_i': '=' + idx(g('party'), '往来'),
            'dd': f'=IF(ISNUMBER({g("d1")}),{g("d1")},IF(ISNUMBER({g("date")}),{g("date")},""))',
            'ym': f'={ymf(g("dd"))}',
            'ret': f'=IF(ISNUMBER({g("sales")}),{g("sales")}-N({g("comm")})-N({g("fees")}),"")',
            'use': (f'=IF(AND(ISNUMBER({g("date")}),{g("date")}>=开账日,{g("st")}>0,{pi}>0,ISNUMBER({g("sales")}),'
                    f'OR({g("comm")}="",ISNUMBER({g("comm")})),OR({g("fees")}="",ISNUMBER({g("fees")}))),1,0)'),
            's_u': f'=IF({g("use")}=1,{g("sales")},0)',
            'c_u': f'=IF({g("use")}=1,N({g("comm")})+N({g("fees")}),0)',
            'r_u': f'=IF({g("use")}=1,{g("ret")},0)',
        }
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({g("date")}))', '结算日期没填或不是日期（这行不算）'),
            (f'{g("date")}<开账日', '结算日期在开账以前（开账时没结的填往来单位期初应付；这行不算）'),
            (f'{g("st")}=0', '门店不对（联营要选一家店；这行不算）'),
            (f'{tr(g("party"))}=""', '缺专柜（往来单位里的供应商；这行不算）'),
            (f'{pi}=0', '专柜不在往来单位（这行不算）'),
            (f'NOT(ISNUMBER({g("sales")}))', '缺销售额（这行不算）'),
            (f'OR({nonnum(g("comm"))},{nonnum(g("fees"))})', '扣点、扣费要填数字（这行不算）'),
            (f'AND({g("rate")}<>"",OR(NOT(ISNUMBER({g("rate")})),{g("rate")}<0,{g("rate")}>=1))', '注意：扣点率填 0～1'),
            (f'{g("comm")}=""', '注意：没有扣点（往来单位没填扣点率，这里也没填）'),
            (f'N({g("ret")})<0', '注意：返还金额是负数'),
            (f'AND(OR({nonnum(g("d0"))},{nonnum(g("d1"))}))', '注意：期间要填日期'),
            (f'IFERROR(INDEX(往来经营方式,{pi}),"")="购销"', '注意：这个供应商的经营方式是购销'),
        ], empty_if=f'AND({g("date")}="",{tr(g("store"))}="",{tr(g("party"))}="",{g("sales")}="")')
        put(ws, r, C, f, LY_HIDDEN, {'ret': MONEY, 's_u': MONEY, 'c_u': MONEY, 'r_u': MONEY, 'dd': DATE})
    finish(ws, C, LY_HIDDEN, C['tip'], LY1, last)
    dv(ws, '=L_店', f'{C["store"]}{R0}:{C["store"]}{LY1}')
    dv(ws, '=L_往来', f'{C["party"]}{R0}:{C["party"]}{LY1}', warn=True)


# ===================================================================== 供应商对账
def _dz(ws):
    C = DZc
    ws.sheet_properties.tabColor = TAB_BLUE
    items = [C[f'd{i + 1}'] for i in range(len(DED_ITEMS))]
    hidden = DZ_HIDDEN
    title(ws, f'{CO} 供应商对账（扣点、返利、费用；手填）', C['tip'])
    note(ws, '对账时一张对账单一行：门店（总部统一对的空着＝总部）、账期、供应商；销售金额、应付金额照对账单填（核对用，应付以导入的进货单、联营结算为准）；'
             '各项扣款填正数，自动冲减应付，按核算设置记到利润（返点、负毛利冲平冲减成本；新品、堆头、节庆等算其他业务收入；水电冲减费用；质保金记其他应付；付款抹零算其他收入）。'
             '实付金额＝应付－扣款，钱在资金流水付（类别「付供应商货款」）。第 3 行是每一栏的处理方式（自动）。', C['tip'], height=60)
    ws.freeze_panes = 'E5'
    widths(ws, {C['date']: 11, C['store']: 9, C['period']: 11, C['party']: 18, C['sales']: 12, C['due']: 12, C['total']: 12, C['pay']: 12,
                C['status']: 12, C['paydate']: 11, C['note']: 20, C['tip']: 30})
    for c in items:
        ws.column_dimensions[c].width = 10
    for k, h in DZ_SPEC:
        head(ws, DZ0 - 1, C[k], h, helper=k in hidden)
    ws.row_dimensions[DZ0 - 1].height = 44
    plain(ws, 3, C['due'], '处理方式 →')
    for i, c in enumerate(items):
        helper(ws, 3, c, f'=INDEX(扣款方式,{i + 1})&""', None)
    mrow = f'${items[0]}$3:${items[-1]}$3'
    for r in range(DZ0, DZ1 + 1):
        g = lambda k: f'${C[k]}{r}'
        inp(ws, r, C['date'], None, DATE); inp(ws, r, C['store']); inp(ws, r, C['period']); inp(ws, r, C['party'])
        inp(ws, r, C['sales'], None, MONEY); inp(ws, r, C['due'], None, MONEY)
        for c in items:
            inp(ws, r, c, None, MONEY)
        inp(ws, r, C['status']); inp(ws, r, C['paydate'], None, DATE); inp(ws, r, C['note'])
        its = f'{items[0]}{r}:{items[-1]}{r}'
        ok = f'AND(ISNUMBER({g("date")}),{g("date")}>=开账日,{g("st")}>0,{g("party_i")}>0)'
        f = {
            'total': f'=SUM({its})',
            'pay': f'=IF(AND(N({g("due")})=0,{g("total")}=0),"",N({g("due")})-{g("total")})',
            'st': '=' + unit_of(g('store'), HQ),
            'party_i': '=' + idx(g('party'), '往来'),
            'ym': f'={ymf(g("date"))}',
        }
        for k, mode in (('cost', '冲减成本'), ('other', '其他业务收入'), ('exp', '冲减费用'), ('oinc', '其他收入'), ('dep', '质保金')):
            f[k] = f'=IF({ok},SUMIF({mrow},"{mode}",{its}),0)'
        f['okt'] = f'={g("cost")}+{g("other")}+{g("exp")}+{g("oinc")}+{g("dep")}'
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({g("date")}))', '对账日期没填或不是日期（这行不算）'),
            (f'{g("date")}<开账日', '对账日期在开账以前（这行不算）'),
            (f'{g("st")}=0', '门店不对（从下拉选门店，总部的空着；这行不算）'),
            (f'{tr(g("party"))}=""', '缺供应商（这行不算）'),
            (f'{g("party_i")}=0', '供应商不在往来单位（这行不算）'),
            (f'COUNTIF({its},"<0")>0', '注意：扣款有负数（退给供应商的？请看一下）'),
            (f'AND({g("due")}<>"",N({g("pay")})<0)', '注意：扣款比应付还多'),
        ], empty_if=f'AND({g("date")}="",{tr(g("store"))}="",{tr(g("party"))}="",SUM({its})=0)')
        put(ws, r, C, f, hidden, {'total': MONEY, 'pay': MONEY, **{k: MONEY for k in ('cost', 'other', 'exp', 'oinc', 'dep', 'okt')}})
    finish(ws, C, hidden, C['tip'], DZ1, C['tip'], r0=DZ0, hdr_row=DZ0 - 1)
    dv(ws, '=L_门店', f'{C["store"]}{DZ0}:{C["store"]}{DZ1}')
    dv(ws, '=L_往来', f'{C["party"]}{DZ0}:{C["party"]}{DZ1}', warn=True)
    dv(ws, ','.join(DZ_STATUS), f'{C["status"]}{DZ0}:{C["status"]}{DZ1}')


# ===================================================================== 店间调拨、商品报损
def _db(ws):
    C = DBc
    last = list_sheet(ws, DB_SPEC, C, ['date', 'doc', 'out', 'inn', 'sku', 'item', 'qty', 'amt', 'note'], DB_HIDDEN, DB1,
                      f'{CO} 店间调拨（一行一个商品或一张单，按成本金额）',
                      '调拨日期、单号、调出门店、调入门店（门店名称或银豹门店名称）、商品、数量、成本金额。调出店库存减少、调入店增加，不算销售；两家店之间的差额在报表本的'
                      '「总部往来」里自动算。银豹的调拨单导出格式还没给，先照这个格式填（或把导出的栏复制到对应的栏）。',
                      {'date': 11, 'doc': 13, 'out': 10, 'inn': 10, 'sku': 12, 'item': 22, 'qty': 8, 'amt': 12, 'note': 16, 'tip': 30},
                      'C4', TAB_ORANGE, note_h=48, hdr_h=30, fmts={'date': DATE, 'qty': NUM, 'amt': MONEY})
    for r in range(R0, DB1 + 1):
        g = lambda k: f'${C[k]}{r}'
        ok = (f'AND(ISNUMBER({g("date")}),{g("date")}>=开账日,{g("out_st")}>0,{g("in_st")}>0,{g("out_st")}<>{g("in_st")},'
              f'ISNUMBER({g("amt")}))')
        f = {
            'out_st': '=' + store_only(g('out')), 'in_st': '=' + store_only(g('inn')), 'ym': f'={ymf(g("date"))}',
            'val': f'=IF({ok},{g("amt")},0)',
            'tip': codechain([
                (f'NOT(ISNUMBER({g("date")}))', '调拨日期没填或不是日期（这行不算）'),
                (f'{g("date")}<开账日', '（开账以前的，不算）'),
                (f'{g("out_st")}=0', '调出门店认不出来（这行不算）'),
                (f'{g("in_st")}=0', '调入门店认不出来（这行不算）'),
                (f'{g("out_st")}={g("in_st")}', '调出、调入是同一家店（这行不算）'),
                (f'NOT(ISNUMBER({g("amt")}))', '缺成本金额（这行不算）'),
                (f'{g("amt")}<0', '注意：成本金额是负数（退回调拨请把调出、调入对调）'),
            ], empty_if=f'AND({g("date")}="",{tr(g("out"))}="",{tr(g("inn"))}="",{g("amt")}="")'),
        }
        put(ws, r, C, f, DB_HIDDEN, {'val': MONEY})
    finish(ws, C, DB_HIDDEN, C['tip'], DB1, last)
    dv(ws, '=L_店', f'{C["out"]}{R0}:{C["inn"]}{DB1}', warn=True)


def _bs(ws):
    C = BSc
    last = list_sheet(ws, BS_SPEC, C, ['date', 'doc', 'store', 'sku', 'item', 'qty', 'amt', 'reason', 'note'], BS_HIDDEN, BS1,
                      f'{CO} 商品报损（一行一个商品或一张单，按成本金额）',
                      '报损日期、单号、门店（门店名称或银豹门店名称）、商品、数量、成本金额、报损原因。报损金额减少门店库存，记到利润表「商品报损」。'
                      '银豹的报损单导出格式还没给，先照这个格式填。',
                      {'date': 11, 'doc': 13, 'store': 10, 'sku': 12, 'item': 22, 'qty': 8, 'amt': 12, 'reason': 14, 'note': 16, 'tip': 30},
                      'C4', TAB_ORANGE, note_h=48, hdr_h=30, fmts={'date': DATE, 'qty': NUM, 'amt': MONEY})
    for r in range(R0, BS1 + 1):
        g = lambda k: f'${C[k]}{r}'
        ok = f'AND(ISNUMBER({g("date")}),{g("date")}>=开账日,{g("st")}>0,ISNUMBER({g("amt")}))'
        f = {
            'st': '=' + store_only(g('store')), 'ym': f'={ymf(g("date"))}', 'val': f'=IF({ok},{g("amt")},0)',
            'tip': codechain([
                (f'NOT(ISNUMBER({g("date")}))', '报损日期没填或不是日期（这行不算）'),
                (f'{g("date")}<开账日', '（开账以前的，不算）'),
                (f'{g("st")}=0', '门店认不出来（这行不算）'),
                (f'NOT(ISNUMBER({g("amt")}))', '缺成本金额（这行不算）'),
                (f'{tr(g("reason"))}=""', '注意：没写报损原因'),
            ], empty_if=f'AND({g("date")}="",{tr(g("store"))}="",{g("amt")}="")'),
        }
        put(ws, r, C, f, BS_HIDDEN, {'val': MONEY})
    finish(ws, C, BS_HIDDEN, C['tip'], BS1, last)
    dv(ws, '=L_店', f'{C["store"]}{R0}:{C["store"]}{BS1}', warn=True)


# ===================================================================== 库存调整、月末库存
def _kc(ws):
    C = KCc
    last = list_sheet(ws, KC_SPEC, C, ['date', 'store', 'kind', 'party', 'amt', 'memo', 'handler'], KC_HIDDEN, KC1,
                      f'{CO} 库存调整（盘盈、盘亏、漏录进货、其他调整；手填）',
                      '盘盈、盘亏：盘点跟账面的差（盘亏算损失、盘盈冲减损失）；漏录进货：银豹里漏录的进货（库存增加，供应商要填，记应付）；'
                      '其他调整：其他库存金额的调整（正数加、负数减）。金额都填正数（其他调整可以填负数）。月末有银豹库存或盘点数的，填在「月末库存」，销售成本按月末库存倒算。',
                      {'date': 11, 'store': 10, 'kind': 10, 'party': 20, 'amt': 12, 'memo': 26, 'handler': 9, 'tip': 30},
                      'C4', TAB_ORANGE, note_h=48, hdr_h=36, fmts={'date': DATE, 'amt': MONEY})
    for r in range(R0, KC1 + 1):
        g = lambda k: f'${C[k]}{r}'
        ok = f'AND(ISNUMBER({g("date")}),{g("date")}>=开账日,{g("st")}>0,ISNUMBER({g("amt")}))'
        k_ = g('kind')
        f = {
            'st': '=' + store_only(g('store')), 'ym': f'={ymf(g("date"))}', 'party_i': '=' + idx(g('party'), '往来'),
            'delta': (f'=IF(NOT({ok}),0,IF({k_}="盘盈",{g("amt")},IF({k_}="盘亏",-{g("amt")},IF({k_}="漏录进货",IF({g("party_i")}>0,{g("amt")},0),'
                      f'IF({k_}="其他调整",{g("amt")},0)))))'),
            'lou': f'=IF(AND({ok},{k_}="漏录进货",{g("party_i")}>0),{g("amt")},0)',
            'tip': codechain([
                (f'NOT(ISNUMBER({g("date")}))', '日期没填或不是日期（这行不算）'),
                (f'{g("date")}<开账日', '日期在开账以前（这行不算）'),
                (f'{g("st")}=0', '门店不对（一家店一行；这行不算）'),
                (f'ISNA(MATCH({k_},{arr(KC_KINDS)},0))', '类型选 盘盈／盘亏／漏录进货／其他调整（这行不算）'),
                (f'NOT(ISNUMBER({g("amt")}))', '缺金额（这行不算）'),
                (f'AND({k_}="漏录进货",{g("party_i")}=0)', '漏录进货要填供应商（往来单位里的；这行不算）'),
                (f'AND({k_}<>"其他调整",{g("amt")}<0)', '金额填正数（盘亏也填正数）'),
            ], empty_if=f'AND({g("date")}="",{tr(g("store"))}="",{g("amt")}="")'),
        }
        put(ws, r, C, f, KC_HIDDEN, {'delta': MONEY, 'lou': MONEY})
    finish(ws, C, KC_HIDDEN, C['tip'], KC1, last)
    dv(ws, '=L_店', f'{C["store"]}{R0}:{C["store"]}{KC1}')
    dv(ws, ','.join(KC_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{KC1}')
    dv(ws, '=L_往来', f'{C["party"]}{R0}:{C["party"]}{KC1}', warn=True)


def _yk(ws):
    C = YKc
    last = list_sheet(ws, YK_SPEC, C, ['store', 'month', 'amt', 'src', 'note'], YK_HIDDEN, YK1,
                      f'{CO} 月末库存（每家店每个月月底的库存成本金额：银豹库存报表或盘点）',
                      '有登记的月份：销售成本＝月初库存＋进货＋调入－调出－报损＋库存调整－月末库存（倒算）。没登记的月份：销售汇总有银豹成本就用银豹成本；'
                      '没有银豹成本、门店填了预估毛利率，就按自营销售×(1－毛利率)；都没有就按进货即成本（库存不变）。一家店一个月一行。',
                      {'store': 10, 'month': 11, 'amt': 14, 'src': 10, 'note': 24, 'tip': 30}, 'C4', TAB_ORANGE, note_h=48, hdr_h=36,
                      fmts={'month': MONTH_CN, 'amt': MONEY})
    for r in range(R0, YK1 + 1):
        g = lambda k: f'${C[k]}{r}'
        okb = f'AND({g("st")}>0,ISNUMBER({g("month")}),ISNUMBER({g("amt")}),{mif(g("month"))}>=开账序)'
        f = {
            'st': '=' + store_only(g('store')), 'ym': f'={ymf(g("month"))}',
            'use': (f'=IF({okb},IF(COUNTIFS(${C["st"]}$3:{C["st"]}{r - 1},{g("st")},${C["ym"]}$3:{C["ym"]}{r - 1},{g("ym")},'
                    f'${C["use"]}$3:{C["use"]}{r - 1},1)=0,1,0),0)'),
            'amt_u': f'=IF({g("use")}=1,{g("amt")},0)',
            'tip': codechain([
                (f'{g("st")}=0', '门店不对（这行不算）'),
                (f'NOT(ISNUMBER({g("month")}))', '月份没填或不是日期（这行不算）'),
                (f'NOT(ISNUMBER({g("amt")}))', '缺库存金额（这行不算）'),
                (f'{mif(g("month"))}<开账序', '月份在开账以前（开账库存填在基础资料；这行不算）'),
                (f'{g("use")}=0', '同一家店同一个月登记了两行（只算第一行）'),
            ], empty_if=f'AND({tr(g("store"))}="",{g("month")}="",{g("amt")}="")'),
        }
        put(ws, r, C, f, YK_HIDDEN, {'amt_u': MONEY})
    finish(ws, C, YK_HIDDEN, C['tip'], YK1, last)
    dv(ws, '=L_店', f'{C["store"]}{R0}:{C["store"]}{YK1}')
    dv(ws, ','.join(YK_SRC), f'{C["src"]}{R0}:{C["src"]}{YK1}')


# ===================================================================== 费用登记
def _fy(ws):
    C = FYc
    fm = {'date': DATE, 'amt': MONEY, 'months': INT, 'start': MONTH_CN}
    last = list_sheet(ws, FY_SPEC, C, FY_INPUT, FY_HIDDEN, FY1, f'{CO} 费用登记（发生了还没付、要分几个月摊的费用；员工垫付的报销）',
                      '当场就付掉的费用只记资金流水（类别选费用类别），这里不要再记。这里记：①发生了还没付的（电费账单、修理费月结、员工自己垫付的报销）：往来单位填欠谁，'
                      '以后付钱在资金流水选「付费用欠款」、同一个往来单位；②一次付了好几个月的（房租、保险、系统年费）：资金流水付款选「付费用欠款」付给房东，'
                      '这里登记总金额和摊销月数，每个月自动摊一份。门店空着＝总部（总部的费用每个月分摊到各店）。收入类别也可以登记（应收的收入，例如场地租金）。',
                      {'date': 11, 'store': 11, 'cat': 13, 'amt': 12, 'months': 9, 'start': 11, 'party': 18, 'handler': 8, 'memo': 24,
                       'doc': 10, 'note': 14, 'mamt': 11, 'tip': 32}, 'D4', TAB_BLUE, note_h=72, hdr_h=48, fmts=fm)
    for r in range(R0, FY1 + 1):
        g = lambda k: f'${C[k]}{r}'
        ct = g('ct')
        nmo = f'IF(ISNUMBER({g("months")}),MAX(1,INT({g("months")})),1)'
        s_ = f'IF(ISNUMBER({g("start")}),{mif(g("start"))},{mif(g("date"))})'
        okm = f'OR({g("months")}="",AND(ISNUMBER({g("months")}),{g("months")}>=1))'
        ok = (f'AND(ISNUMBER({g("date")}),{g("date")}>=开账日,{g("st")}>0,OR({ct}=1,{ct}=2),{g("party_i")}>0,ISNUMBER({g("amt")}),'
              f'{g("amt")}<>0,{okm},OR({g("start")}="",ISNUMBER({g("start")})),{s_}>=开账序)')
        f = {
            'st': '=' + unit_of(g('store'), HQ),
            'cat_i': '=' + idx(g('cat'), '类别'),
            'ct': f'=IF({g("cat_i")}=0,0,INDEX(类别类型码,{g("cat_i")}))',
            'line': f'=IF(OR({ct}=1,{ct}=2),INDEX(类别行码,{g("cat_i")}),0)',
            'party_i': '=' + idx(g('party'), '往来'),
            'dm': f'=IF({ok},{mif(g("date"))},-1)',
            's': f'=IF({ok},{s_},-1)',
            'e': f'=IF({ok},{s_}+{nmo}-1,-1)',
            'mamt': f'=IF(ISNUMBER({g("amt")}),{g("amt")}/{nmo},"")',
            'mamt_u': f'=IF({ok},{g("amt")}/{nmo},0)',
            'amt_u': f'=IF({ok},{g("amt")},0)',
            'ym': f'=IF({ok},{ymf(g("date"))},0)',
        }
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({g("date")}))', '日期没填或不是日期（这行不算）'),
            (f'{g("date")}<开账日', '日期在开账以前（开账时欠的填往来单位期初应付；这行不算）'),
            (f'{g("st")}=0', '门店不对（填门店名称或「总部」，空着＝总部；这行不算）'),
            (f'{tr(g("cat"))}=""', '缺类别（这行不算）'),
            (f'{g("cat_i")}=0', '类别不在收支类别（这行不算）'),
            (f'AND({ct}<>1,{ct}<>2)', '这里只登记费用、收入类别（付款、收款在资金流水记；这行不算）'),
            (f'NOT(ISNUMBER({g("amt")}))', '缺金额（这行不算）'),
            (f'{g("amt")}=0', '缺金额（这行不算）'),
            (f'NOT({okm})', '摊销月数填 1、2、3…（这行不算）'),
            (nonnum(g('start')), '摊销起始月要填日期（这行不算）'),
            (f'{s_}<开账序', '摊销起始月在开账以前（开账前已摊的不用登记；这行不算）'),
            (f'{tr(g("party"))}=""', '要填往来单位：欠谁（员工垫付的填员工）（这行不算）'),
            (f'{g("party_i")}=0', '往来单位不在往来单位表（这行不算）'),
            (f'{tr(g("store"))}=""', '注意：门店没填，算总部（每个月分摊到各店）'),
        ], empty_if=f'AND({g("date")}="",{tr(g("store"))}="",{tr(g("cat"))}="",{g("amt")}="")')
        put(ws, r, C, f, FY_HIDDEN, {'mamt': MONEY, 'mamt_u': MONEY, 'amt_u': MONEY})
    finish(ws, C, FY_HIDDEN, C['tip'], FY1, last)
    dv(ws, '=L_门店', f'{C["store"]}{R0}:{C["store"]}{FY1}')
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{FY1}')
    dv(ws, '=L_往来', f'{C["party"]}{R0}:{C["party"]}{FY1}', warn=True)
    print_to_last(ws, [C['date'], C['cat']], 'AA', last, FY1)


# ===================================================================== 员工、工资表
def _yg(ws):
    C = YGc
    fm = {k: MONEY for k in ('base', 'allow', 'soc_p', 'fund_p', 'soc_c', 'fund_c')}
    fm.update({'start': DATE, 'end': DATE})
    last = list_sheet(ws, YG_SPEC, C, YG_INPUT, YG_HIDDEN, YG1, f'{CO} 员工（每个员工一行；工资表按这里带）',
                      '一个员工一行：门店（门店名称，或「总部」）、岗位、每个月的基本工资、岗位津贴、个人社保、个人公积金、公司社保、公司公积金'
                      '（工资表自动带，哪个月不一样在工资表直接改）。调店的改门店（以后的工资表跟着变，以前的月份在工资表把门店改回来）。离职了改状态、填离职日期，不要删行。'
                      '姓名不能重复（同名的加字区分）。',
                      {'name': 9, 'store': 9, 'post': 10, 'state': 7, 'start': 11, 'end': 11, 'base': 10, 'allow': 10, 'soc_p': 10,
                       'fund_p': 10, 'soc_c': 10, 'fund_c': 10, 'bank': 20, 'note': 18, 'tip': 30}, 'B4', TAB_GREEN, note_h=60, hdr_h=36, fmts=fm)
    for r in range(R0, YG1 + 1):
        g = lambda k: f'${C[k]}{r}'
        n = tr(g('name'))
        i = r - R0 + 1
        rg = lambda k: f'${C[k]}${R0}:${C[k]}${YG1}'
        money = ['base', 'allow', 'soc_p', 'fund_p', 'soc_c', 'fund_c']
        f = {
            'st': f'=IF({n}="",0,{unit_of(g("store"), 0)})',
            'ke': f'=IF({n}<>"",1,0)' if r == R0 else f'=${C["ke"]}{r - 1}+IF({n}<>"",1,0)',
            'list': f'=IFERROR(INDEX({rg("name")},MATCH({i},{rg("ke")},0))&"","")',
            'tip': codechain([
                (f'COUNTIF({rg("name")},{esc(n)})>1', '姓名重复（只认第一个；同名的加字区分）'),
                (wild(n), WILD_MSG),
                (f'{tr(g("store"))}=""', '缺门店（填门店名称或「总部」；工资表先不算）'),
                (f'{g("st")}=0', '门店不对（从下拉选；工资表先不算）'),
                ('OR(' + ','.join(nonnum(g(k)) for k in money) + ')', '金额要填数字'),
                (f'OR({nonnum(g("start"))},{nonnum(g("end"))})', '入职、离职日期要填日期'),
                (f'AND({tr(g("state"))}<>"",{tr(g("state"))}<>"在职",{tr(g("state"))}<>"离职")', '注意：状态填 在职 或 离职'),
                (f'AND(ISNUMBER({g("end")}),{tr(g("state"))}<>"离职")', '注意：填了离职日期，状态还不是离职'),
            ], empty_if=f'{n}=""'),
        }
        put(ws, r, C, f, YG_HIDDEN, {'list': None})
    finish(ws, C, YG_HIDDEN, C['tip'], YG1, last)
    dv(ws, '=L_门店', f'{C["store"]}{R0}:{C["store"]}{YG1}')
    dv(ws, '在职,离职', f'{C["state"]}{R0}:{C["state"]}{YG1}')
    print_to_last(ws, [C['name']], 'Z', last, YG1)


def _gz(ws):
    C = GZc
    fm = {'month': MONTH_CN, 'days': NUM, 'act': NUM, 'ot': MONEY, 'bonus': MONEY, 'other': MONEY, 'ded': MONEY}
    last = list_sheet(ws, GZ_SPEC, C, GZ_INPUT + GZ_CALC, GZ_HIDDEN, GZ1, f'{CO} 工资表（一个人一个月一行）',
                      '每个月每个人一行：工资月份（填那个月哪天都可以）、姓名；门店、基本工资、岗位津贴、个人社保公积金、公司社保公积金（淡绿）自动带员工表的，这个月不一样就直接改。'
                      '缺勤扣款（淡绿）＝基本工资÷应出勤天数×缺勤天数；个税（淡绿）按当月应发－个人社保公积金－5000 估算（不算专项附加扣除），以实际申报的为准直接改。'
                      '应发＝基本＋津贴＋加班＋提成奖金＋其他补贴－缺勤扣款－其他扣款；实发＝应发－个人社保公积金－个税。人工成本（应发＋公司社保公积金）按工资月份记到门店的利润表；'
                      '实发记欠员工的工资（发的时候资金流水选「发工资」），代扣的和公司交的社保公积金、个税记代扣代缴（交的时候选「缴社保公积金个税」）。',
                      {'month': 12, 'emp': 8, 'store': 11, 'days': 7, 'act': 7, 'base': 10, 'allow': 10, 'ot': 10, 'bonus': 10, 'other': 10,
                       'absent': 10, 'ded': 10, 'gross': 11, 'soc_p': 10, 'fund_p': 10, 'tax': 9, 'net': 11, 'soc_c': 10, 'fund_c': 10,
                       'note': 14, 'tip': 32}, 'C4', TAB_GREEN, note_h=84, hdr_h=48, fmts=fm, calc=GZ_CALC)
    brk = '{' + ','.join(str(a) for a, _ in TAX_BRACKETS) + '}'
    qd = '{' + ','.join(str(b) for _, b in TAX_BRACKETS) + '}'
    for r in range(R0, GZ1 + 1):
        g = lambda k: f'${C[k]}{r}'
        ei = g('emp_i')
        dflt = lambda name: f'=IF({ei}=0,"",IF(N(INDEX({name},{ei}))=0,"",INDEX({name},{ei})))'
        calc_cell(ws, r, C['store'], f'=IF({ei}=0,"",INDEX(员工门店,{ei})&"")', GEN)
        for k, name in (('base', '员工基本'), ('allow', '员工津贴'), ('soc_p', '员工个人社保'), ('fund_p', '员工个人公积金'),
                        ('soc_c', '员工公司社保'), ('fund_c', '员工公司公积金')):
            calc_cell(ws, r, C[k], dflt(name), MONEY)
        calc_cell(ws, r, C['absent'], (f'=IF(AND(ISNUMBER({g("days")}),{g("days")}>0,ISNUMBER({g("act")}),{g("act")}<{g("days")}),'
                                       f'ROUND(N({g("base")})/{g("days")}*({g("days")}-{g("act")}),2),"")'), MONEY)
        calc_cell(ws, r, C['tax'], (f'=IF({ei}=0,"",ROUND(MAX(0,MAX((N({g("gross")})-N({g("soc_p")})-N({g("fund_p")})-{TAX_FREE})*{brk}-{qd})),2))'),
                  MONEY)
        money = ['base', 'allow', 'ot', 'bonus', 'other', 'absent', 'ded', 'soc_p', 'fund_p', 'tax', 'soc_c', 'fund_c']
        above = (f'COUNTIFS(${C["emp_i"]}$3:{C["emp_i"]}{r - 1},{ei},${C["ym"]}$3:{C["ym"]}{r - 1},{g("ym")},${C["ok"]}$3:{C["ok"]}{r - 1},1)=0')
        okb = f'AND(ISNUMBER({g("month")}),{g("ym")}>=开账年月,{ei}>0,{g("st")}>0)'
        f = {
            'emp_i': '=' + idx(g('emp'), '员工'),
            'st': f'=IF({ei}=0,0,IF({tr(g("store"))}="",INDEX(员工店序,{ei}),IFERROR(MATCH({tr(g("store"))},门店位,0),0)))',
            'ym': f'={ymf(g("month"))}',
            'gross': (f'=IF({ei}=0,"",ROUND(N({g("base")})+N({g("allow")})+N({g("ot")})+N({g("bonus")})+N({g("other")})-N({g("absent")})'
                      f'-N({g("ded")}),2))'),
            'net': f'=IF({ei}=0,"",ROUND(N({g("gross")})-N({g("soc_p")})-N({g("fund_p")})-N({g("tax")}),2))',
            'ok': f'=IF({okb},IF({above},1,0),0)',
            'cost': f'=IF({g("ok")}=1,ROUND(N({g("gross")})+N({g("soc_c")})+N({g("fund_c")}),2),0)',
            'wh': f'=IF({g("ok")}=1,ROUND(N({g("soc_p")})+N({g("fund_p")})+N({g("tax")})+N({g("soc_c")})+N({g("fund_c")}),2),0)',
            'net_u': f'=IF({g("ok")}=1,N({g("net")}),0)',
        }
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({g("month")}))', '工资月份没填或不是日期（填那个月哪天都可以）'),
            (f'{g("ym")}<开账年月', '（开账以前月份的不算：开账时还欠的工资填在期初余额）'),
            (f'{tr(g("emp"))}=""', '缺姓名'),
            (f'{ei}=0', '姓名不在员工表（这行不算）'),
            (f'{g("st")}=0', '门店不对（从下拉选门店或「总部」；这行不算）'),
            (f'{g("ok")}=0', '这个人这个月上面已经有一行（只算上面那行）'),
            ('OR(' + ','.join(nonnum(g(k)) for k in money) + ')', '金额要填数字'),
            (f'OR({nonnum(g("days"))},{nonnum(g("act"))})', '出勤天数要填数字'),
            (f'N({g("net")})<0', '注意：实发是负数'),
        ], empty_if=f'AND({g("month")}="",{tr(g("emp"))}="")')
        put(ws, r, C, f, GZ_HIDDEN, {'gross': MONEY, 'net': MONEY, 'cost': MONEY, 'wh': MONEY, 'net_u': MONEY})
    finish(ws, C, GZ_HIDDEN, C['tip'], GZ1, last)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{GZ1}', warn=True)
    dv(ws, '=L_门店', f'{C["store"]}{R0}:{C["store"]}{GZ1}')
    print_to_last(ws, [C['month'], C['emp']], 'AE', last, GZ1)


# ===================================================================== 固定资产、长期待摊
def _gd(ws):
    C = GDc
    fm = {'buy': DATE, 'cost': MONEY, 'salv_rate': '0.0%', 'years': '0.#', 'pre': MONEY, 'disp': DATE, 'disp_amt': MONEY}
    last = list_sheet(ws, GD_SPEC, C, GD_INPUT, GD_HIDDEN, GD1, f'{CO} 固定资产（货架、冷柜、收银设备、车辆…；每月自动折旧）',
                      '每项资产一行：门店（总部的或几家店共用的填总部，折旧算总部、再分摊到各店）、购置日期、原值、净残值率、折旧年限。购置的下个月开始提折旧，提满为止；'
                      '开账前已提的不填就自动算。卖掉或报废：填处置日期、处置价款（钱在资金流水记「资产处置收款」），利润表自动算处置损益。开账以后买的：付款在资金流水记'
                      '「购置设备装修」，原值－已付＝应付设备款。',
                      {'no': 8, 'store': 9, 'name': 16, 'kind': 10, 'buy': 11, 'cost': 12, 'salv_rate': 8, 'years': 8, 'pre': 12, 'disp': 11,
                       'disp_amt': 11, 'note': 16, 'mdep': 11, 'tip': 30}, 'D4', TAB_ORANGE, note_h=60, hdr_h=40, fmts=fm)
    for r in range(R0, GD1 + 1):
        g = lambda k: f'{C[k]}{r}'
        cap = f'(N({g("cost")})-{g("salv")})'
        f = {
            'st': '=' + unit_of(g('store'), HQ),
            'salv': f'=ROUND(N({g("cost")})*N({g("salv_rate")}),2)',
            'mdep': f'=IF(OR(N({g("cost")})=0,N({g("years")})<=0),0,ROUND((N({g("cost")})-{g("salv")})/({g("years")}*12),2))',
            's0': f'=IF(ISNUMBER({g("buy")}),YEAR({g("buy")})*12+MONTH({g("buy")}),0)',
            'base': (f'=IF(AND({g("acq")}>0,{g("acq")}>=开账序),0,MIN({cap},IF({g("pre")}<>"",N({g("pre")}),'
                     f'IF(AND({g("s0")}>0,{g("s0")}<开账序),MIN(开账序-{g("s0")},N({g("years")})*12)*{g("mdep")},0))))'),
            's1': f'=IF({g("s0")}=0,0,MAX({g("s0")},开账序))',
            'n': f'=IF({g("mdep")}<=0,0,MAX(0,ROUNDUP(ROUND(({cap}-{g("base")})/{g("mdep")},6)-0.01,0)))',
            'last': f'=IF({g("n")}=0,0,{g("s1")}+{g("n")}-1)',
            'adj': f'=IF({g("n")}=0,0,ROUND({cap}-{g("base")}-{g("mdep")}*{g("n")},2))',
            'di': f'=IF(ISNUMBER({g("disp")}),YEAR({g("disp")})*12+MONTH({g("disp")})-1,{FAR})',
            'end': f'=IF({g("n")}=0,0,MIN({g("last")},{g("di")}))',
            'cum_disp': (f'=IF({g("di")}={FAR},0,{g("base")}+{g("mdep")}*MAX(0,{g("end")}-{g("s1")}+1)*({g("n")}>0)'
                         f'+IF(AND({g("n")}>0,{g("last")}<={g("di")}),{g("adj")},0))'),
            'acq': f'=IF(ISNUMBER({g("buy")}),YEAR({g("buy")})*12+MONTH({g("buy")})-1,0)',
            'open': f'=IF(AND({g("st")}>0,{g("acq")}>0,{g("acq")}<开账序,{g("di")}>=开账序,N({g("cost")})>0,{tr(g("name"))}<>""),1,0)',
            'onet': f'=IF({g("open")}=1,N({g("cost")})-{g("base")},0)',
            'tip': codechain([
                (f'{tr(g("name"))}=""', '缺资产名称（这行不算）'),
                (f'AND({tr(g("no"))}<>"",COUNTIF(${C["no"]}${R0}:${C["no"]}${GD1},{g("no")})>1)', '资产编号重复了'),
                (f'{g("st")}=0', '门店不对（填门店名称或「总部」；这行不算）'),
                (f'NOT(ISNUMBER({g("buy")}))', '缺购置日期（这行不算）'),
                (f'N({g("cost")})<=0', '缺原值（这行不算）'),
                (f'N({g("years")})<=0', '缺折旧年限'),
                (f'OR(N({g("salv_rate")})<0,N({g("salv_rate")})>=1)', '净残值率填 0～1 之间（5% 填 5%）'),
                (f'AND(ISNUMBER({g("disp")}),{g("disp")}<{g("buy")})', '处置日期早于购置日期'),
                (f'AND(N({g("disp_amt")})<>0,NOT(ISNUMBER({g("disp")})))', '填了处置价款，缺处置日期'),
                (f'AND({g("pre")}<>"",{g("acq")}>=开账序)', '开账以后买的，开账前已提折旧不用填'),
                (f'{g("di")}<开账序', '（开账前已处置，不计）'),
            ], empty_if=f'AND({tr(g("no"))}="",{tr(g("name"))}="",N({g("cost")})=0)'),
        }
        put(ws, r, C, f, GD_HIDDEN, {'mdep': MONEY, 'salv': MONEY, 'base': MONEY, 'adj': MONEY, 'cum_disp': MONEY, 'onet': MONEY})
    finish(ws, C, GD_HIDDEN, C['tip'], GD1, last)
    dv(ws, '=L_门店', f'{C["store"]}{R0}:{C["store"]}{GD1}')
    dv(ws, ','.join(GD_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{GD1}')


def _tx(ws):
    C = TXc
    fm = {'cost': MONEY, 'start': MONTH_CN, 'months': INT, 'pre': MONEY}
    last = list_sheet(ws, TX_SPEC, C, TX_INPUT, TX_HIDDEN, TX1, f'{CO} 长期待摊费用（门店装修等分期摊销；每月自动摊）',
                      '每项一行：门店（总部的填总部）、项目、原值、开始摊销的月份、摊销月数。开始的那个月就摊，每月摊销额＝原值÷月数，摊完为止（最后一个月补尾差）；'
                      '开账前已摊的不填就按开始月份到开账的月数自动算。开账以后发生的：付款在资金流水记「购置设备装修」，原值－已付＝应付设备款。',
                      {'no': 8, 'store': 9, 'name': 18, 'cost': 12, 'start': 11, 'months': 8, 'pre': 12, 'note': 18, 'mamt': 11, 'tip': 30},
                      'D4', TAB_ORANGE, note_h=48, hdr_h=40, fmts=fm)
    for r in range(R0, TX1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {
            'st': '=' + unit_of(g('store'), HQ),
            'mamt': f'=IF(OR(N({g("cost")})=0,N({g("months")})<=0),0,ROUND(N({g("cost")})/N({g("months")}),2))',
            's0': f'=IF(ISNUMBER({g("start")}),YEAR({g("start")})*12+MONTH({g("start")})-1,0)',
            'acq': f'={g("s0")}',
            'base': (f'=IF(AND({g("acq")}>0,{g("acq")}>=开账序),0,MIN(N({g("cost")}),IF({g("pre")}<>"",N({g("pre")}),'
                     f'IF(AND({g("s0")}>0,{g("s0")}<开账序),MIN(开账序-{g("s0")},N({g("months")}))*{g("mamt")},0))))'),
            's1': f'=IF({g("s0")}=0,0,MAX({g("s0")},开账序))',
            'n': f'=IF({g("mamt")}<=0,0,MAX(0,ROUNDUP(ROUND((N({g("cost")})-{g("base")})/{g("mamt")},6)-0.01,0)))',
            'last': f'=IF({g("n")}=0,0,{g("s1")}+{g("n")}-1)',
            'adj': f'=IF({g("n")}=0,0,ROUND(N({g("cost")})-{g("base")}-{g("mamt")}*{g("n")},2))',
            'open': f'=IF(AND({g("st")}>0,{g("acq")}>0,{g("acq")}<开账序,N({g("cost")})>0,{tr(g("name"))}<>""),1,0)',
            'onet': f'=IF({g("open")}=1,N({g("cost")})-{g("base")},0)',
            'tip': codechain([
                (f'{tr(g("name"))}=""', '缺项目名称（这行不算）'),
                (f'{g("st")}=0', '门店不对（填门店名称或「总部」；这行不算）'),
                (f'N({g("cost")})<=0', '缺原值（这行不算）'),
                (f'NOT(ISNUMBER({g("start")}))', '缺开始摊销月份（这行不算）'),
                (f'N({g("months")})<=0', '缺摊销月数'),
                (f'AND({g("pre")}<>"",{g("acq")}>=开账序)', '开账以后开始的，开账前已摊不用填'),
            ], empty_if=f'AND({tr(g("no"))}="",{tr(g("name"))}="",N({g("cost")})=0)'),
        }
        put(ws, r, C, f, TX_HIDDEN, {'mamt': MONEY, 'base': MONEY, 'adj': MONEY, 'onet': MONEY})
    finish(ws, C, TX_HIDDEN, C['tip'], TX1, last)
    dv(ws, '=L_门店', f'{C["store"]}{R0}:{C["store"]}{TX1}')
