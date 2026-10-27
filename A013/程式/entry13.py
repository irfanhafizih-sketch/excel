"""Build A013-1_录入本.xlsx (entry book) for an outsourced-feed business: 金鼎 makes the feed by our formulas and ships it straight
to our customers; we buy some raw materials ourselves and send them to the plant.
基础资料 (settings, 资金账户, 收支类别, 原料月末结存), 往来单位 (customers, plants, suppliers, people in one list), 产品,
订货台账 (one line = one product one customer orders: sale at our price, plant charge at the 配方价), 资金台帐 (every account mixed,
running balance), 配方价, 厂商杂项, 原料采购, 客户直付厂家. The report book (A013-2) prints the 结算单 and adds everything up."""
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout13 import *
from presets13 import *

DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
NUM = '#,##0.####;[Red]-#,##0.####;"-"'
FILL_CALC = fill('FFE2EFDA')             # formula by default, can be typed over (单价、金额、生产厂商、配方价)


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


def wild(x):
    return f'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'


WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'


def dv(ws, formula1, sqref, warn=False, prompt=None):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = True
    if warn:
        d.errorStyle = 'warning'
        d.error = '不在清单里：先到【往来单位】【产品】【基础资料】加上，不然报表、结算单找不到它'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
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


def datechecks(d, label, before_msg):
    """date typed (a number), and not before 开账"""
    return [(f'NOT(ISNUMBER({d}))', f'{label}没填或不是日期'),
            (f'INT({d})<开账日', before_msg)]


def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC])
    _dw(s[DW])
    _cp(s[CP])
    _dh(s[DH])
    _zj(s[ZJ])
    _pf(s[PF])
    _zx(s[ZX])
    _cg(s[CG])
    _zf(s[ZF])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    rng = lambda sh, c, r0, r1: f'{q(sh)}${c}${r0}:${c}${r1}'
    names = {'提示': f"{q(MSG)}$A$2:$A$300", '开账日': f"{q(JC)}${HELPc}$5",
             '账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
             '账户类型': rng(JC, ACCc['type'], ACC0, ACC1),
             '类别': rng(JC, LBc['name'], LB0, LB1), '类别码': rng(JC, 'X', LB0, LB1), '类别项目码': rng(JC, 'Y', LB0, LB1),
             '单位': rng(DW, DWc['name'], R0, DW1), '单位类型码': rng(DW, DWc['type_i'], R0, DW1),
             '单位可冲': rng(DW, DWc['credit'], R0, DW1),
             '产品': rng(CP, CPc['name'], R0, CP1), '产品售价': rng(CP, CPc['price'], R0, CP1),
             '产品厂商序': rng(CP, CPc['mfr_i'], R0, CP1), '产品类别码': rng(CP, CPc['cat_i'], R0, CP1),
             '配方键': rng(PF, PFc['key'], R0, PF1), '配方价值': rng(PF, PFc['price'], R0, PF1)}

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'

    def compact(sh, c, kc, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,MAX({q(sh)}${kc}${r0}:${kc}${r1})),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, LBc['name'], LB0, LB1),
                  'L_单位': compact(DW, DWc['al'], DWc['ka'], R0, DW1), 'L_客户': compact(DW, DWc['cl'], DWc['kc'], R0, DW1),
                  'L_厂商': compact(DW, DWc['ml'], DWc['km'], R0, DW1), 'L_产品': compact(CP, CPc['pl'], CPc['kp'], R0, CP1)})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'U')
    note(ws, '淡黄格手填、灰格自动。先填开账日期（从这一天开始用这套帐），再把每个资金账户开账那天的余额填进「期初余额」；'
             '客户、厂商、供应商开账时的欠款在【往来单位】填。私户＝老板个人的卡、微信替公司收付（负数＝他垫的钱）。'
             '收支类别给【资金台帐】用：类型决定怎么记（收付款、往来要选往来单位；成本、费用、收入进利润表的哪一行看「利润表项目」），'
             '可以自己加。原料月末结存：月底放在厂里还没用掉的自购原料、包装袋值多少（盘点或厂里报的），有填的月份按「期初＋采购－月末」'
             '算用掉的，没填的月份就当买了就用掉。', 'U', height=78)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 44, 'B': 30, 'C': 2, 'D': 16, 'E': 7, 'F': 13, 'G': 18, 'H': 24, 'I': 14, 'J': 26, 'K': 2, 'L': 16, 'M': 9,
                'N': 11, 'O': 34, 'P': 24, 'Q': 2, 'R': 11, 'S': 13, 'T': 18, 'U': 22})
    for c, t in (('A', '设置'), ('D', '资金账户'), ('L', '收支类别（资金台帐用）'), ('R', '原料月末结存（放在厂里的自购原料、包装）')):
        section(ws, 3, t, c)
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k == 'open':
            c.number_format = DATE_CN
        elif k in ('cap0', 'stock0'):
            c.number_format = MONEY
        elif k in ('bank', 'stmt_note'):
            c.alignment = A_WRAP
    for k in ('stock0', 'bank', 'stmt_note'):
        ws.row_dimensions[SET[k]].height = 32
    ws[f'B{SET["name"]}'] = COMPANY
    ws[f'B{SET["open"]}'] = OPEN_DATE
    o = f'B{SET["open"]}'
    helper(ws, 4, HELPc, '开账日')
    helper(ws, 5, HELPc, f'=IF(ISNUMBER({o}),INT({o}),DATE(2026,1,1))', DATE)
    # 资金账户
    heads(ws, 4, ACCc['name'], ['账户名称', '类型', '期初余额（开账那天）', '账号／户名', '备注', '当前余额（记到最后）', '提示'], height=36)
    zj = lambda k: f"{q(ZJ)}${ZJc[k]}${R0}:${ZJc[k]}${ZJ1}"
    for i in range(ACC0, ACC1 + 1):
        pre = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None,) * 5
        for k, v in zip(['name', 'type', 'open', 'no', 'note'], pre):
            inp(ws, i, ACCc[k], v, MONEY if k == 'open' else None)
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        auto(ws, i, ACCc['bal'], f'=IF({a}="","",ROUND(N({ACCc["open"]}{i})+SUMIFS({zj("net")},{zj("acct_i")},{j})'
                                f'-SUMIFS({zj("net")},{zj("peer_i")},{j}),2))', MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},{esc(a)})>1', '账户名称重复（台帐只算在第一个）'),
            (f'{ACCc["type"]}{i}=""', '注意：类型没选（按公户算）'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # 收支类别 (hidden X = 类型码, Y = 利润表项目码 used, Z = 利润表项目码 as typed)
    heads(ws, 4, LBc['name'], ['收支类别', '类型', '利润表项目', '说明', '提示'], height=36)
    helper(ws, 4, 'X', '类型码')
    helper(ws, 4, 'Y', '项目码')
    helper(ws, 4, 'Z', '项目(填)')
    kinds = ','.join(f'"{t}"' for t in LB_TYPES)
    pls = ','.join(f'"{t}"' for t in PL_ITEMS)
    allowed = {KIND[k]: [PL[x] for x in v] for k, v in PL_OF_KIND.items()}
    for i in range(LB0, LB1 + 1):
        pre = CATS[i - LB0] if i - LB0 < len(CATS) else (None,) * 4
        for k, v in zip(['name', 'type', 'pl', 'note'], pre):
            inp(ws, i, LBc[k], v)
        ws.cell(i, CI(LBc['note'])).alignment = A_WRAP
        a, t, p = f'{LBc["name"]}{i}', f'{LBc["type"]}{i}', f'{LBc["pl"]}{i}'
        helper(ws, i, 'X', f'=IF({tr(a)}="",0,IFERROR(MATCH({tr(t)},{{{kinds}}},0),0))', INT)
        helper(ws, i, 'Z', f'=IFERROR(MATCH({tr(p)},{{{pls}}},0),0)', INT)
        dflt = (f'IF(X{i}={KIND["成本"]},{PL[PL_DEFAULT["成本"]]},IF(X{i}={KIND["费用"]},{PL[PL_DEFAULT["费用"]]},'
                f'{PL[PL_DEFAULT["收入"]]}))')
        fits = 'OR(' + ','.join(f'AND(X{i}={kd},OR({",".join(f"Z{i}={p_}" for p_ in pl_)}))' for kd, pl_ in allowed.items()) + ')'
        helper(ws, i, 'Y', f'=IF(OR(X{i}={KIND["成本"]},X{i}={KIND["费用"]},X{i}={KIND["收入"]}),IF({fits},Z{i},{dflt}),0)', INT)
        auto(ws, i, LBc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${LBc["name"]}${LB0}:${LBc["name"]}${LB1},{esc(a)})>1', '类别重复（台帐只认第一个）'),
            (f'X{i}=0', '类型没选（资金台帐选了这个类别的算「待查」）'),
            (f'AND(Y{i}>0,{tr(p)}="")', '注意：利润表项目没选（成本按原料商品、费用按管理费用算）'),
            (f'AND(Y{i}>0,Z{i}=0)', '注意：利润表项目不在清单里（按默认的算）'),
            (f'AND(Y{i}>0,Z{i}<>Y{i})', '注意：这个利润表项目跟类型不配（按默认的算）'),
            (f'AND(Y{i}=0,{tr(p)}<>"")', '注意：收付款、往来、股东、内部转账不进利润表（利润表项目不用填）'),
        ], empty_if=f'{tr(a)}=""'))
    dv(ws, ','.join(LB_TYPES), f'{LBc["type"]}{LB0}:{LBc["type"]}{LB1}')
    dv(ws, ','.join(PL_ITEMS), f'{LBc["pl"]}{LB0}:{LBc["pl"]}{LB1}')
    tip_rules(ws, LBc['tip'], LB0, LB1)
    # 原料月末结存 (hidden V = 月底日)
    heads(ws, 4, KCc['month'], ['月份（填那个月任何一天）', '月末结存金额', '备注', '提示'], height=36)
    helper(ws, 4, 'V', '月底')
    for i in range(KC0, KC1 + 1):
        inp(ws, i, KCc['month'], None, MONTH_CN)
        inp(ws, i, KCc['amt'], None, MONEY)
        inp(ws, i, KCc['note'])
        m, a = f'{KCc["month"]}{i}', f'{KCc["amt"]}{i}'
        helper(ws, i, 'V', f'=IF(AND(ISNUMBER({m}),ISNUMBER({a})),IF(EOMONTH({m},0)>=开账日,EOMONTH({m},0),""),"")', DATE)
        auto(ws, i, KCc['tip'], codechain([
            (f'NOT(ISNUMBER({m}))', '月份没填或不是日期'),
            (f'NOT(ISNUMBER({a}))', '结存金额没填（0 也要填 0）'),
            (f'EOMONTH({m},0)<开账日', '（开账以前的不算：开账时的结存填在上面「期初原料结存」）'),
            (f'COUNTIF($V${KC0}:$V{i},V{i})>1', '注意：这个月上面已经填过（只认上面那个）'),
        ], empty_if=f'AND({m}="",{a}="")'))
    tip_rules(ws, KCc['tip'], KC0, KC1)
    for c in (HELPc, 'V', 'X', 'Y', 'Z'):
        ws.column_dimensions[c].hidden = True


# ===================================================================== 往来单位
def _dw(ws):
    C = DWc
    last = list_sheet(ws, DW_COLS, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} · 往来单位（客户、生产厂商、供应商、个人都在这一张）',
                      '一个单位一行，名称用平常记账的简称（订货台账、资金台帐、结算单都用它；全称印在结算单上）。类型：客户＝买我们饲料的；'
                      '生产厂商＝代工的厂（金鼎）；供应商＝卖原料、包装、运费给我们的；个人＝股东、老板（替公司收付、借钱）。'
                      '期初应收／应付＝开账那天的货款欠款；期初其他往来＝借款、代垫（正数＝对方欠我们）。'
                      '右边灰格是记到最后的余额：货款余额正数＝对方欠我们（客户未收、预付厂商），负数＝我们欠对方（欠厂商、供应商，预收客户）。',
                      {'name': 18, 'type': 9, 'full': 28, 'contact': 10, 'phone': 13, 'open_r': 14, 'open_p': 14, 'open_o': 16,
                       'note': 26, 'h_bal': 16, 'o_bal': 14, 'tip': 32},
                      'B4', TAB_GRAY, note_h=64, hdr_h=56, fmts={'open_r': MONEY, 'open_p': MONEY, 'open_o': MONEY})
    for r in range(R0, DW1 + 1):
        p = PARTIES[r - R0] if r - R0 < len(PARTIES) else (None,) * 6
        for k, v in zip(['name', 'type', 'full', 'contact', 'phone', 'note'], p):
            if v is not None:
                ws[f'{C[k]}{r}'] = v
    dh = lambda k: f"{q(DH)}${DHc[k]}${R0}:${DHc[k]}${DH1}"
    zj = lambda k: f"{q(ZJ)}${ZJc[k]}${R0}:${ZJc[k]}${ZJ1}"
    zx = lambda k: f"{q(ZX)}${ZXc[k]}${R0}:${ZXc[k]}${ZX1}"
    cg = lambda k: f"{q(CG)}${CGc[k]}${R0}:${CGc[k]}${CG1}"
    zf = lambda k: f"{q(ZF)}${ZFc[k]}${R0}:${ZFc[k]}${ZF1}"
    types = ','.join(f'"{t}"' for t in DW_TYPES)
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = tr(c('name'))
        prev = lambda k: '0' if r == R0 else f'{C[k]}{r - 1}'
        rng_ = lambda k: f'${C[k]}${R0}:${C[k]}${DW1}'
        h = (f'{c("h0")}+SUMIFS({dh("amt_u")},{dh("cus_i")},{i})-SUMIFS({dh("cost_u")},{dh("mfr_i")},{i})'
             f'-SUMIFS({zx("amt_u")},{zx("mfr_i")},{i})-SUMIFS({cg("amt_u")},{cg("sup_i")},{i})+SUMIFS({zj("h")},{zj("unit_i")},{i})'
             f'-SUMIFS({zf("amt_u")},{zf("cus_i")},{i})+SUMIFS({zf("amt_u")},{zf("mfr_i")},{i})')
        f = {
            'h_bal': f'=IF({n}="","",ROUND({h},2))',
            'o_bal': f'=IF({n}="","",ROUND(N({c("open_o")})+SUMIFS({zj("o")},{zj("unit_i")},{i}),2))',
            'type_i': f'=IF({n}="",0,IFERROR(MATCH({tr(c("type"))},{{{types}}},0),{DWT["其他"]}))',
            'full_u': f'=IF({n}="","",IF({tr(c("full"))}="",{n},{tr(c("full"))}))',
            'h0': f'=IF({n}="",0,N({c("open_r")})-N({c("open_p")}))',
            # money that pays the orders (先欠先还): received + paid straight to the plant − what was owed at 开账
            'credit': f'=IF({n}="",0,-SUMIFS({zj("h")},{zj("unit_i")},{i})+SUMIFS({zf("amt_u")},{zf("cus_i")},{i})-{c("h0")})',
            'kc': f'={prev("kc")}+IF(AND({n}<>"",{c("type_i")}={DWT["客户"]}),1,0)',
            'cl': f'=IFERROR(INDEX({rng_("name")},MATCH({i},{rng_("kc")},0))&"","")',
            'km': f'={prev("km")}+IF(AND({n}<>"",{c("type_i")}={DWT["生产厂商"]}),1,0)',
            'ml': f'=IFERROR(INDEX({rng_("name")},MATCH({i},{rng_("km")},0))&"","")',
            'ka': f'={prev("ka")}+IF({n}<>"",1,0)',
            'al': f'=IFERROR(INDEX({rng_("name")},MATCH({i},{rng_("ka")},0))&"","")',
            'tip': codechain([
                (wild(c('name')), WILD_MSG),
                (f'COUNTIF({rng_("name")},{esc(n)})>1', '名称重复（只认第一个）'),
                (f'{tr(c("type"))}=""', '注意：类型没选（按「其他」算，订货台账的客户、厂商下拉清单里没有它）'),
                (f'ISNA(MATCH({tr(c("type"))},{{{types}}},0))', '注意：类型不在清单里（按「其他」算）'),
                (f'AND(N({c("open_r")})<>0,N({c("open_p")})<>0)', '注意：期初应收、应付都填了（两个相减算）'),
            ], empty_if=f'{n}=""'),
        }
        put(ws, r, C, f, DW_HIDDEN, {'h_bal': MONEY, 'o_bal': MONEY, 'h0': MONEY, 'credit': MONEY})
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    print_to_last(ws, [C['name']], C['ka'], last, DW1)


# ===================================================================== 产品
def _cp(ws):
    C = CPc
    last = list_sheet(ws, CP_COLS, C, CP_INPUT, CP_HIDDEN, CP1, f'{CO} · 产品',
                      '订货台账选的产品。类别：饲料＝厂商（金鼎）按配方生产的，要填生产厂商，厂商按配方价收钱；商品＝自己买来转卖的'
                      '（克酸、胃肠康），成本按【原料采购】算；其他＝运费等另外向客户收的。厂商品名＝厂商账单上的叫法，印在厂商结算单上，'
                      '方便跟厂商的账单对；同一个料厂商分两种价（公司预混料、定制）的就分成两个产品。默认售价＝订货台账单价空着时用的价'
                      '（客户不一样价就在订货台账直接改）。「现在的配方价」是【配方价】表里最近的那个。',
                      {'name': 24, 'mname': 28, 'cat': 7, 'unit': 6, 'price': 12, 'mfr': 12, 'note': 40, 'cprice': 12, 'tip': 30},
                      'B4', TAB_GRAY, note_h=64, hdr_h=44, fmts={'price': MONEY})
    for r in range(R0, CP1 + 1):
        p = PRODUCTS[r - R0] if r - R0 < len(PRODUCTS) else (None,) * 7
        for k, v in zip(['name', 'mname', 'cat', 'unit', 'price', 'mfr', 'note'], p):
            if v is not None:
                ws[f'{C[k]}{r}'] = v
    cats = ','.join(f'"{t}"' for t in CP_CATS)
    pf = lambda k: f"{q(PF)}${PFc[k]}${R0}:${PFc[k]}${PF1}"
    for r in range(R0, CP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = tr(c('name'))
        prev = lambda k: '0' if r == R0 else f'{C[k]}{r - 1}'
        rng_ = lambda k: f'${C[k]}${R0}:${C[k]}${CP1}'
        base = f'({c("mfr_i")}*1000+{i})*{KEY_D}'
        best = f'_xlfn.MAXIFS({pf("key")},{pf("key")},">"&{base},{pf("key")},"<"&({base}+{KEY_D}))'
        f = {
            'cat_i': f'=IF({n}="",0,IFERROR(MATCH({tr(c("cat"))},{{{cats}}},0),0))',
            'mfr_i': '=' + idx(c('mfr'), '单位'),
            'mname_u': f'=IF({n}="","",IF({tr(c("mname"))}="",{n},{tr(c("mname"))}))',
            'kp': f'={prev("kp")}+IF({n}<>"",1,0)',
            'pl': f'=IFERROR(INDEX({rng_("name")},MATCH({i},{rng_("kp")},0))&"","")',
            'cprice': f'=IF(OR({n}="",{c("mfr_i")}=0),"",IFERROR(INDEX({pf("price")},MATCH({best},{pf("key")},0)),""))',
            'tip': codechain([
                (wild(c('name')), WILD_MSG),
                (f'COUNTIF({rng_("name")},{esc(n)})>1', '产品重复（只认第一个）'),
                (f'{c("cat_i")}=0', '类别要选 饲料、商品 或 其他'),
                (f'AND({tr(c("mfr"))}<>"",{c("mfr_i")}=0)', '生产厂商不在【往来单位】'),
                (f'AND({c("mfr_i")}>0,INDEX(单位类型码,MAX(1,{c("mfr_i")}))<>{DWT["生产厂商"]})', '注意：这个往来单位的类型不是生产厂商'),
                (f'AND({c("cat_i")}={CPT["饲料"]},{c("mfr_i")}=0)', '注意：饲料没填生产厂商（订货台账要自己选厂商，不然厂商金额没算）'),
                (f'AND({c("cat_i")}={CPT["饲料"]},{c("mfr_i")}>0,{c("cprice")}="")', '注意：还没有配方价（在【配方价】填）'),
            ], empty_if=f'{n}=""'),
        }
        put(ws, r, C, f, CP_HIDDEN, {'cprice': MONEY})
    dv(ws, ','.join(CP_CATS), f'{C["cat"]}{R0}:{C["cat"]}{CP1}')
    dv(ws, '吨,件,袋,包,箱,次', f'{C["unit"]}{R0}:{C["unit"]}{CP1}')
    dv(ws, '=L_厂商', f'{C["mfr"]}{R0}:{C["mfr"]}{CP1}', warn=True)
    finish(ws, C, CP_HIDDEN, C['tip'], CP1, last)
    print_to_last(ws, [C['name']], C['kp'], last, CP1)


# ===================================================================== 订货台账
def _dh(ws):
    C = DHc
    last = list_sheet(ws, DH_COLS, C, DH_INPUT, DH_HIDDEN, DH1, f'{CO} · 订货台账（客户订货、厂里生产、客户拉货，一个产品一行）',
                      '一行＝一个客户订的一个产品。填订货日期、客户、产品、数量；单价空着＝产品的默认售价，金额＝数量×单价（淡绿格，'
                      '客户价不一样、有优惠就直接改）。拉货日期＝客户实际拉走那天：销售、欠厂商的加工钱都按这一天算（空着按订货日期）。'
                      '生产厂商、配方价（淡绿）自动带【产品】的厂商和【配方价】表里订货日期当时的价，厂商账单上的价不一样就直接改成账单的。'
                      '厂商金额＝数量×配方价，客户结算单、厂商结算单都从这张表出。收款情况：客户付的钱按先欠先还冲到最早的订单。'
                      '送的、换包的没有金额也要记（厂商照样收加工钱）；自购转卖的商品（克酸、胃肠康）不用填厂商。按日期顺序往下记，不要在中间插行。',
                      {'date': 12, 'cus': 15, 'prod': 22, 'qty': 8, 'price': 11, 'amt': 12, 'pick': 12, 'mfr': 10, 'cprice': 11,
                       'note': 22, 'cost': 12, 'gross': 11, 'recv': 22, 'tip': 36},
                      'D4', TAB_BLUE, note_h=84, hdr_h=48, fmts={'date': DATE, 'qty': NUM, 'pick': DATE}, calc=DH_CALC)
    for r in range(R0, DH1 + 1):
        c = lambda k: f'{C[k]}{r}'
        cus, prod, qty, price, amt = c('cus'), c('prod'), c('qty'), c('price'), c('amt')
        pi, mi = c('prod_i'), c('mfr_i')
        base = f'({mi}*1000+{pi})*{KEY_D}'
        best = f'_xlfn.MAXIFS(配方键,配方键,"<="&({base}+INT({c("date")})),配方键,">"&{base})'
        calc_cell(ws, r, C['price'], f'=IF({pi}=0,"",IF(N(INDEX(产品售价,{pi}))=0,"",INDEX(产品售价,{pi})))', MONEY)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({qty}),ISNUMBER({price})),ROUND({qty}*{price},2),"")', MONEY)
        calc_cell(ws, r, C['mfr'], f'=IF({pi}=0,"",IF(INDEX(产品厂商序,{pi})=0,"",INDEX(单位,INDEX(产品厂商序,{pi}))&""))')
        calc_cell(ws, r, C['cprice'], f'=IF(OR({mi}=0,{pi}=0,NOT(ISNUMBER({c("date")}))),"",IFERROR(INDEX(配方价值,MATCH({best},配方键,0)),""))',
                  MONEY)
        prev_amt = f'SUMIFS(${C["amt_u"]}${R0}:{C["amt_u"]}{r - 1},${C["cus_i"]}${R0}:{C["cus_i"]}{r - 1},{c("cus_i")})' if r > R0 else '0'
        f = {
            'date_u': f'=IF(ISNUMBER({c("pick")}),INT({c("pick")}),IF(ISNUMBER({c("date")}),INT({c("date")}),0))',
            'cus_i': '=' + idx(cus, '单位'),
            'prod_i': '=' + idx(prod, '产品'),
            'mfr_i': '=' + idx(c('mfr'), '单位'),
            'cat_i': f'=IF({pi}=0,0,INDEX(产品类别码,{pi}))',
            'qty_u': f'=IF(ISNUMBER({qty}),{qty},0)',
            'ok': (f'=IF(AND(ISNUMBER({c("date")}),{c("date_u")}>=开账日,{c("cus_i")}>0,{pi}>0,OR(ISNUMBER({qty}),ISNUMBER({amt})),'
                   f'OR({qty}="",ISNUMBER({qty}))),1,0)'),
            'amt_u': f'=IF({c("ok")}=1,ROUND(N({amt}),2),0)',
            'cost_ok': f'=IF(AND({c("ok")}=1,{mi}>0,ISNUMBER({c("cprice")})),1,0)',
            'cost_u': f'=IF({c("cost_ok")}=1,ROUND({c("qty_u")}*{c("cprice")},2),0)',
            'cost': f'=IF({c("cost_ok")}=1,{c("cost_u")},"")',
            'gross': f'=IF({c("cost_ok")}=1,ROUND({c("amt_u")}-{c("cost_u")},2),"")',
            'paid': f'=IF(OR({c("ok")}=0,{c("amt_u")}<=0),0,ROUND(MAX(0,MIN({c("amt_u")},INDEX(单位可冲,{c("cus_i")})-{prev_amt})),2))',
            'unpaid': f'=IF({c("amt_u")}<=0,0,ROUND({c("amt_u")}-{c("paid")},2))',
            'recv': (f'=IF(OR({c("ok")}=0,{c("amt_u")}<=0),"",IF({c("unpaid")}<0.005,"已收清",IF({c("paid")}<0.005,"未收",'
                     f'"已收 "&TEXT({c("paid")},"#,##0.00")&"，还欠 "&TEXT({c("unpaid")},"#,##0.00"))))'),
            'tip': codechain(datechecks(c('date'), '订货日期', '（开账以前的，不算：开账时客户欠的钱填在【往来单位】的期初应收）') + [
                (f'AND(ISNUMBER({c("pick")})=FALSE,{c("pick")}<>"")', '拉货日期要填日期'),
                (f'{tr(cus)}=""', '缺客户'),
                (f'{c("cus_i")}=0', '客户不在【往来单位】（先去加上）'),
                (f'{tr(prod)}=""', '缺产品'),
                (f'{pi}=0', '产品不在【产品】表（先去加上）'),
                (f'AND({qty}<>"",NOT(ISNUMBER({qty})))', '数量要填数字（袋、件这些单位在【产品】表选）'),
                (f'AND(NOT(ISNUMBER({qty})),NOT(ISNUMBER({amt})))', '没填数量'),
                (f'AND({amt}<>"",NOT(ISNUMBER({amt})))', '金额要填数字'),
                (f'AND({tr(c("mfr"))}<>"",{mi}=0)', '生产厂商不在【往来单位】（厂商金额没算）'),
                (f'AND({c("cat_i")}={CPT["饲料"]},{mi}=0)', '饲料要有生产厂商（在【产品】表填，或这里选；不然厂商金额没算）'),
                (f'AND({c("cprice")}<>"",NOT(ISNUMBER({c("cprice")})))', '配方价要填数字'),
                (f'AND(ISNUMBER({c("pick")}),{c("pick")}<{c("date")})', '注意：拉货日期比订货日期早'),
                (f'AND({mi}>0,NOT(ISNUMBER({c("cprice")})))', '注意：还没有配方价（厂商金额先算 0；厂商账单来了在【配方价】填，或这里直接填）'),
                (f'NOT(ISNUMBER({amt}))', '注意：没有单价、金额（按 0 算；送的、换包的可以不管）'),
                (f'AND(ISNUMBER({qty}),ISNUMBER({price}),ISNUMBER({amt}),ABS(ROUND({qty}*{price},2)-{amt})>0.005)',
                 '注意：金额跟数量×单价对不上（按金额算）'),
                (f'INDEX(单位类型码,{c("cus_i")})<>{DWT["客户"]}', '注意：这个往来单位的类型不是客户'),
            ], empty_if=f'AND({c("date")}="",{tr(cus)}="",{tr(prod)}="",{qty}="",{c("pick")}="",{c("note")}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, DH_HIDDEN, {'date_u': DATE, 'qty_u': NUM, 'amt_u': MONEY, 'cost_u': MONEY, 'cost': MONEY, 'gross': MONEY,
                                     'paid': MONEY, 'unpaid': MONEY})
    finish(ws, C, DH_HIDDEN, C['tip'], DH1, last)
    print_to_last(ws, [C['date'], C['cus'], C['prod']], C['err'], last, DH1)
    cf_remind(ws, f'{C["recv"]}{R0}:{C["recv"]}{DH1}', f'LEFT(${C["recv"]}{R0},2)="已收"')
    cf_good(ws, f'{C["recv"]}{R0}:{C["recv"]}{DH1}', f'${C["recv"]}{R0}="已收清"')
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{DH1}', warn=True)
    dv(ws, '=L_产品', f'{C["prod"]}{R0}:{C["prod"]}{DH1}', warn=True)
    dv(ws, '=L_厂商', f'{C["mfr"]}{R0}:{C["mfr"]}{DH1}', warn=True)


# ===================================================================== 资金台帐
def _zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_COLS, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行）',
                      '每一笔：日期、账户、收支类别、收入或支出（一行只填一边），本账户余额自动接着算（这个账户记到这一行的余额）。'
                      '收客户的钱选「客户回款」、往来单位选客户（一次收好几笔记一行就行，订货台账按先欠先还冲）；付金鼎选「付厂商货款」、'
                      '付原料供应商选「付供应商款」，往来单位选他；费用、成本、其他收入选对应的类别（进利润表）；借款、代垫选往来类，往来单位必填；'
                      '股东投进来、拿走选股东投入／股东取款。账户之间倒钱：在转出的账户记一行支出，类别选「内部转账」、对方账户选转进去的，'
                      '不用再记一行。类别、往来单位没选对的先算「待查」（报表首页有提示）。按日期顺序往下记，不要在中间插行。',
                      {'date': 12, 'acct': 13, 'cat': 14, 'unit': 15, 'memo': 30, 'inc': 12, 'out': 12, 'bal': 13, 'peer': 13,
                       'note': 18, 'tip': 38},
                      'C4', TAB_BLUE, note_h=84, hdr_h=40, fmts={'date': DATE, 'inc': MONEY, 'out': MONEY})
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        k0 = f'IF({c("cat_i")}=0,0,INDEX(类别码,{c("cat_i")}))'
        pi = f'IF({tr(c("peer"))}="",0,IFERROR(MATCH({esc(tr(c("peer")))},账户,0),0))'
        u, p = tr(c('unit')), tr(c('peer'))
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acct_i': '=' + idx(c('acct'), '账户'),
            'cat_i': '=' + idx(c('cat'), '类别'),
            'unit_i': '=' + idx(c('unit'), '单位'),
            'peer_i': f'=IF({k0}<>{KIND["内部转账"]},0,IF({pi}={c("acct_i")},0,{pi}))',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("acct_i")}>0,OR(N({c("inc")})<>0,N({c("out")})<>0)),1,0)',
            'net': f'=IF({c("ok")}=1,N({c("inc")})-N({c("out")}),0)',
            'kind': (f'=IF({c("ok")}=0,0,IF(OR(AND(OR({k0}={KIND["收付款"]},{k0}={KIND["往来"]}),{c("unit_i")}=0),'
                     f'AND({k0}={KIND["内部转账"]},{c("peer_i")}=0)),0,{k0}))'),
            'pl_i': (f'=IF(OR({c("kind")}={KIND["成本"]},{c("kind")}={KIND["费用"]},{c("kind")}={KIND["收入"]}),'
                     f'INDEX(类别项目码,{c("cat_i")}),0)'),
            'h': f'=IF({c("kind")}={KIND["收付款"]},-{c("net")},0)',
            'o': f'=IF({c("kind")}={KIND["往来"]},-{c("net")},0)',
            'cap': f'=IF({c("kind")}={KIND["股东"]},{c("net")},0)',
            'pl_amt': (f'=IF(OR({c("kind")}={KIND["成本"]},{c("kind")}={KIND["费用"]}),-{c("net")},'
                       f'IF({c("kind")}={KIND["收入"]},{c("net")},0))'),
            'tbd': f'=IF(AND({c("ok")}=1,{c("kind")}=0),-{c("net")},0)',
            'tip': codechain(datechecks(c('date'), '日期', '（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）') + [
                (f'{tr(c("acct"))}=""', '缺账户'),
                (f'{c("acct_i")}=0', '账户不在【基础资料】的账户表'),
                (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
                (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
                (f'{tr(c("cat"))}=""', '缺收支类别（这笔先算「待查」）'),
                (f'{c("cat_i")}=0', '收支类别不在【基础资料】（先算「待查」）'),
                (f'INDEX(类别码,{c("cat_i")})=0', '这个收支类别在【基础资料】没选类型（先算「待查」）'),
                (f'AND(OR({k0}={KIND["收付款"]},{k0}={KIND["往来"]}),{u}="")', '收付款、往来要选往来单位（不然算「待查」）'),
                (f'AND({u}<>"",{c("unit_i")}=0)', '往来单位不在【往来单位】表（收付款、往来先算「待查」）'),
                (f'AND({k0}={KIND["内部转账"]},{p}="")', '内部转账要选对方账户（不然算「待查」）'),
                (f'AND({k0}={KIND["内部转账"]},{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样；先算「待查」）'),
                (f'AND({p}<>"",{k0}<>{KIND["内部转账"]})', '注意：只有内部转账才填对方账户（这一笔没记到对方账户）'),
                (f'AND(N({c("bal")})<0,INDEX(账户类型,{c("acct_i")})<>"私户")', '注意：余额是负数（期初没填，或漏记了收入）'),
            ], empty_if=(f'AND({c("date")}="",{tr(c("acct"))}="",{tr(c("cat"))}="",{u}="",{c("memo")}="",N({c("inc")})=0,'
                         f'N({c("out")})=0,{p}="")')),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'h': MONEY, 'o': MONEY, 'cap': MONEY, 'pl_amt': MONEY,
                                     'tbd': MONEY})
        a = c('acct_i')
        auto(ws, r, C['bal'], (f'=IF({c("ok")}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acct_i"]}${R0}:'
                               f'{C["acct_i"]}{r},{a})-SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["peer_i"]}${R0}:{C["peer_i"]}{r},{a}),2))'), MONEY)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['acct'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_单位', f'{C["unit"]}{R0}:{C["unit"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 配方价
def _pf(ws):
    C = PFc
    last = list_sheet(ws, PF_COLS, C, PF_INPUT, PF_HIDDEN, PF1, f'{CO} · 配方价（厂商账单上每个产品多少钱一吨）',
                      '厂商（金鼎）每个月的账单（应收款明细表）上每个品名的配方价（原料＋加工费，元／吨），一个产品一行：日期＝从哪天起的订货用这个价'
                      '（一般填那批生产的日期或那个月 1 号）。订货台账的配方价自动带「订货日期当时最近的那个」；同一个产品同一个月有两个价'
                      '（不同批次），就各填一行写上那批的日期，或者在订货台账直接改。生产厂商空着＝产品的厂商。',
                      {'date': 12, 'prod': 24, 'price': 14, 'mfr': 12, 'note': 40, 'tip': 36},
                      'C4', TAB_PURPLE, note_h=64, hdr_h=40, fmts={'date': DATE, 'price': MONEY})
    for r in range(R0, PF1 + 1):
        p = FORMULA_PRICES[r - R0] if r - R0 < len(FORMULA_PRICES) else None
        if p:
            for k, v in zip(['date', 'prod', 'price', 'mfr', 'note'], p):
                if v is not None:
                    ws[f'{C[k]}{r}'] = v
        c = lambda k: f'{C[k]}{r}'
        pi = c('prod_i')
        mf = f'IF({tr(c("mfr"))}="",IF({pi}=0,0,INDEX(产品厂商序,{pi})),IFERROR(MATCH({esc(tr(c("mfr")))},单位,0),0))'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'prod_i': '=' + idx(c('prod'), '产品'),
            'mfr_i': f'={mf}',
            'ok': f'=IF(AND({c("date_u")}>0,{pi}>0,{c("mfr_i")}>0,ISNUMBER({c("price")})),1,0)',
            'key': f'=IF({c("ok")}=1,({c("mfr_i")}*1000+{pi})*{KEY_D}+{c("date_u")},"")',
            'tip': codechain([
                (f'NOT(ISNUMBER({c("date")}))', '日期没填或不是日期'),
                (f'{tr(c("prod"))}=""', '缺产品'),
                (f'{pi}=0', '产品不在【产品】表'),
                (f'NOT(ISNUMBER({c("price")}))', '配方价要填数字'),
                (f'AND({tr(c("mfr"))}<>"",{c("mfr_i")}=0)', '生产厂商不在【往来单位】'),
                (f'{c("mfr_i")}=0', '没有生产厂商（【产品】表也没填）'),
                (f'COUNTIF(${C["key"]}${R0}:{C["key"]}{r},{c("key")})>1', '注意：同一个产品同一天上面已经有一个价（只认上面那个）'),
            ], empty_if=f'AND({c("date")}="",{tr(c("prod"))}="",{c("price")}="",{tr(c("mfr"))}="",{c("note")}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, PF_HIDDEN, {'date_u': DATE, 'key': '0'})
    finish(ws, C, PF_HIDDEN, C['tip'], PF1, last)
    print_to_last(ws, [C['date'], C['prod']], C['err'], last, PF1)
    dv(ws, '=L_产品', f'{C["prod"]}{R0}:{C["prod"]}{PF1}', warn=True)
    dv(ws, '=L_厂商', f'{C["mfr"]}{R0}:{C["mfr"]}{PF1}', warn=True)


# ===================================================================== 厂商杂项
def _zx(ws):
    C = ZXc
    last = list_sheet(ws, ZX_COLS, C, ZX_INPUT, ZX_HIDDEN, ZX1, f'{CO} · 厂商杂项（厂商账单上产品以外的钱）',
                      '照厂商账单「杂项」那几行记：标签费、卸车费、翻包、用了厂里的原料（正数，厂商向我们收）；厂里用了我们的原料、'
                      '冲减上月结存（负数，抵给我们）。厂商替我们买原料（例如联合采购 DDGS 厂家付的那部分）也记在这里。'
                      '金额进厂商结算单、欠厂商的钱，也算营业成本。',
                      {'date': 12, 'mfr': 12, 'item': 44, 'amt': 14, 'note': 24, 'tip': 32},
                      'C4', TAB_PURPLE, note_h=56, hdr_h=40, fmts={'date': DATE, 'amt': MONEY})
    for r in range(R0, ZX1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'mfr_i': '=' + idx(c('mfr'), '单位'),
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("mfr_i")}>0,ISNUMBER({c("amt")})),1,0)',
            'amt_u': f'=IF({c("ok")}=1,ROUND({c("amt")},2),0)',
            'tip': codechain(datechecks(c('date'), '日期', '（开账以前的不算：开账时欠厂商的填在【往来单位】的期初应付）') + [
                (f'{tr(c("mfr"))}=""', '缺生产厂商'),
                (f'{c("mfr_i")}=0', '生产厂商不在【往来单位】'),
                (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字（抵扣的填负数）'),
                (f'INDEX(单位类型码,{c("mfr_i")})<>{DWT["生产厂商"]}', '注意：这个往来单位的类型不是生产厂商'),
            ], empty_if=f'AND({c("date")}="",{tr(c("mfr"))}="",{c("item")}="",{c("amt")}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, ZX_HIDDEN, {'date_u': DATE, 'amt_u': MONEY})
    finish(ws, C, ZX_HIDDEN, C['tip'], ZX1, last)
    print_to_last(ws, [C['date'], C['mfr'], C['item']], C['err'], last, ZX1)
    dv(ws, '=L_厂商', f'{C["mfr"]}{R0}:{C["mfr"]}{ZX1}', warn=True)


# ===================================================================== 原料采购
def _cg(ws):
    C = CGc
    last = list_sheet(ws, CG_COLS, C, CG_INPUT, CG_HIDDEN, CG1, f'{CO} · 原料采购（自己买的原料、包装袋、转卖的商品）',
                      '买了就记一行（记欠供应商的钱），付钱时在【资金台帐】选「付供应商款」、往来单位选他；当场付清的小额采购也可以只在'
                      '【资金台帐】选「原料采购（现付）」，不用再记这里。类别：原料（送到厂里用的）、包装标签（袋子、标签）、商品（克酸、'
                      '胃肠康这些转卖的），利润表分开列。月底放在厂里还没用掉的，在【基础资料】填「原料月末结存」。',
                      {'date': 12, 'sup': 15, 'item': 20, 'qty': 8, 'unit': 6, 'price': 10, 'amt': 13, 'cat': 9, 'to': 10,
                       'note': 22, 'tip': 32},
                      'C4', TAB_PURPLE, note_h=60, hdr_h=40, fmts={'date': DATE, 'qty': NUM, 'price': MONEY}, calc=['amt'])
    cats = ','.join(f'"{t}"' for t in CG_CATS)
    pl_of = '{' + ','.join(str(PL[CG_PL[t]]) for t in CG_CATS) + '}'
    for r in range(R0, CG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY)
        ci = f'IF({tr(c("cat"))}="",1,IFERROR(MATCH({tr(c("cat"))},{{{cats}}},0),0))'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'sup_i': '=' + idx(c('sup'), '单位'),
            'cat_i': f'=IF({ci}=0,{PL["原料商品"]},INDEX({pl_of},{ci}))',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("sup_i")}>0,ISNUMBER({c("amt")})),1,0)',
            'amt_u': f'=IF({c("ok")}=1,ROUND({c("amt")},2),0)',
            'tip': codechain(datechecks(c('date'), '日期', '（开账以前的不算：开账时欠供应商的填在【往来单位】的期初应付）') + [
                (f'{tr(c("sup"))}=""', '缺供应商'),
                (f'{c("sup_i")}=0', '供应商不在【往来单位】'),
                (f'AND({c("amt")}<>"",NOT(ISNUMBER({c("amt")})))', '金额要填数字'),
                (f'NOT(ISNUMBER({c("amt")}))', '没有金额（填数量和单价，或直接填金额）'),
                (f'{ci}=0', '注意：类别不在清单里（按原料算）'),
                (f'AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")}),ABS(ROUND({c("qty")}*{c("price")},2)-{c("amt")})>0.005)',
                 '注意：金额跟数量×单价对不上（按金额算）'),
            ], empty_if=f'AND({c("date")}="",{tr(c("sup"))}="",{c("item")}="",{c("qty")}="",{c("price")}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, CG_HIDDEN, {'date_u': DATE, 'amt_u': MONEY})
    finish(ws, C, CG_HIDDEN, C['tip'], CG1, last)
    print_to_last(ws, [C['date'], C['sup'], C['item']], C['err'], last, CG1)
    dv(ws, '=L_单位', f'{C["sup"]}{R0}:{C["sup"]}{CG1}', warn=True)
    dv(ws, ','.join(CG_CATS), f'{C["cat"]}{R0}:{C["cat"]}{CG1}')
    dv(ws, '=L_厂商', f'{C["to"]}{R0}:{C["to"]}{CG1}')
    dv(ws, '吨,公斤,袋,件,条,个,批', f'{C["unit"]}{R0}:{C["unit"]}{CG1}')


# ===================================================================== 客户直付厂家
def _zf(ws):
    C = ZFc
    last = list_sheet(ws, ZF_COLS, C, ZF_INPUT, ZF_HIDDEN, ZF1, f'{CO} · 客户直付厂家（客户把货款直接打给厂商）',
                      '客户的货款直接打到厂商（金鼎）账上的，记在这里（不经过我们的账户，所以不记资金台帐）：冲这个客户欠我们的，'
                      '也冲我们欠厂商的。厂商账单上「某某汇入」那几行就是这种。',
                      {'date': 12, 'cus': 16, 'mfr': 12, 'amt': 13, 'note': 30, 'tip': 32},
                      'C4', TAB_PURPLE, note_h=48, hdr_h=36, fmts={'date': DATE, 'amt': MONEY})
    for r in range(R0, ZF1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'cus_i': '=' + idx(c('cus'), '单位'),
            'mfr_i': '=' + idx(c('mfr'), '单位'),
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("cus_i")}>0,{c("mfr_i")}>0,{c("cus_i")}<>{c("mfr_i")},ISNUMBER({c("amt")})),1,0)',
            'amt_u': f'=IF({c("ok")}=1,ROUND({c("amt")},2),0)',
            'tip': codechain(datechecks(c('date'), '日期', '（开账以前的不算）') + [
                (f'{tr(c("cus"))}=""', '缺客户'),
                (f'{c("cus_i")}=0', '客户不在【往来单位】'),
                (f'{tr(c("mfr"))}=""', '缺生产厂商'),
                (f'{c("mfr_i")}=0', '生产厂商不在【往来单位】'),
                (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字'),
                (f'{c("cus_i")}={c("mfr_i")}', '客户跟厂商是同一个（不算）'),
                (f'INDEX(单位类型码,{c("mfr_i")})<>{DWT["生产厂商"]}', '注意：收钱的这个往来单位类型不是生产厂商'),
                (f'{c("amt")}<0', '注意：金额是负数（厂商退给客户？）'),
            ], empty_if=f'AND({c("date")}="",{tr(c("cus"))}="",{tr(c("mfr"))}="",{c("amt")}="")'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, ZF_HIDDEN, {'date_u': DATE, 'amt_u': MONEY})
    finish(ws, C, ZF_HIDDEN, C['tip'], ZF1, last)
    print_to_last(ws, [C['date'], C['cus'], C['mfr']], C['err'], last, ZF1)
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{ZF1}', warn=True)
    dv(ws, '=L_厂商', f'{C["mfr"]}{R0}:{C["mfr"]}{ZF1}', warn=True)
