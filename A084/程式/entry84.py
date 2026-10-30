"""Build A084-1_录入本.xlsx (entry book) for a small processing shop: 基础资料 (settings, accounts, 费用项目), 客户, 供应商,
销售明细 and 采购明细 (her own formats + 是否需要发票 + 备注), 资金台帐 (every account mixed, running balance), and the two invoice
sheets that take the 电子税务局 export pasted as it is. The report book (A084-2) adds up 应收、应付、发票 and prints the 对账单."""
import datetime as _dt
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout84 import *
from presets84 import *

DATE_CN = 'yyyy"年"m"月"d"日"'
NUM = '#,##0.####;[Red]-#,##0.####;"-"'
GEN = 'General'                          # 数量、单价、长度、平方数：填 0 就显示 0
MONEY0 = '#,##0.00;[Red]-#,##0.00;0.00'  # 销售、采购的金额：填 0 就显示 0.00
FILL_CALC = fill('FFE2EFDA')             # formula by default, can be typed over (平方数、金额)
USE_FMT = '"计入";"计入";"不算"'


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
        d.error = '不在清单里：先到【客户】【供应商】【基础资料】加上，不然汇总表、对账单找不到它'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def list_sheet(ws, spec, cmap, inputs_, hidden, r1, title_text, note_text, widths_, freeze, tab, note_h=60, hdr_h=40, fmts=None):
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
        for r in range(R0, r1 + 1):
            inp(ws, r, cmap[k], None, fmts.get(k))
    return last


def calc_cell(ws, r, c, f, fmt):
    """a cell that starts with a formula but may be typed over (light green)"""
    cell = ws.cell(r, CI(c), f)
    cell.font, cell.fill, cell.border = F_INPUT, FILL_CALC, BORDER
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


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC])
    _pt(s[KH], 'kh')
    _pt(s[GY], 'gy')
    _xs(s[XS])
    _cg(s[CG])
    _zj(s[ZJ])
    _fp(s[XX], '销项')
    _fp(s[JX], '进项')
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    rng = lambda sh, c, r0, r1: f'{q(sh)}${c}${r0}:${c}${r1}'
    names = {'提示': f"{q(MSG)}$A$2:$A$300",
             '开账日': f"{q(JC)}${HELPc}$5", '宽度除数': f"{q(JC)}${HELPc}$6", '公司开票名': f"{q(JC)}$B${SET['inv_name']}",
             '账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
             '项目': rng(JC, ITc['name'], IT0, IT1)}
    for sh, p in ((KH, '客户'), (GY, '供应商')):
        names[p] = rng(sh, PTc['name'], R0, PT1)
        names[p + '开票名'] = rng(sh, PTc['nm_u'], R0, PT1)
        names[p + '要票'] = rng(sh, PTc['need_u'], R0, PT1)

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_项目': dyn(JC, ITc['name'], IT0, IT1),
                  'L_客户': dyn(KH, PTc['name'], R0, PT1), 'L_供应商': dyn(GY, PTc['name'], R0, PT1)})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'N')
    note(ws, '淡黄格手填、灰格自动。先填开账日期（从这一天开始用这套帐），再把每个资金账户开账那天的余额填进「期初余额」；'
             '客户、供应商开账时的欠款在【客户】【供应商】表填。资金台帐「账户」空着＝这里的第一个账户。费用项目只是给资金台帐分类、筛选用的'
             '（不做利润表），可以自己加。宽度按毫米填时，平方数＝长度×宽度÷1000（宽度用厘米就改成 100）。', 'N', height=64)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 40, 'B': 34, 'C': 2, 'D': 14, 'E': 9, 'F': 13, 'G': 18, 'H': 22, 'I': 14, 'J': 26, 'K': 2, 'L': 14, 'M': 26,
                'N': 22, 'O': 2, 'P': 10})
    for c, t in (('A', '设置'), ('D', '资金账户'), ('L', '费用项目（资金台帐分类用）')):
        section(ws, 3, t, c)
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k])
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k == 'open':
            c.number_format = DATE_CN
        elif k == 'wdiv':
            c.number_format = '0'
        elif k in ('bank', 'stmt_note'):
            c.alignment = A_WRAP
    ws.row_dimensions[SET['bank']].height = 32
    ws.row_dimensions[SET['stmt_note']].height = 32
    ws[f'B{SET["name"]}'] = COMPANY or None
    ws[f'B{SET["open"]}'] = _dt.date(2026, 1, 1)
    o = f'B{SET["open"]}'
    helper(ws, 4, HELPc, '开账日/除数')
    helper(ws, 5, HELPc, f'=IF(ISNUMBER({o}),INT({o}),DATE(2026,1,1))', DATE)
    helper(ws, 6, HELPc, f'=IF(N(B{SET["wdiv"]})>0,B{SET["wdiv"]},1000)', INT)
    ws.column_dimensions[HELPc].hidden = True
    # 资金账户
    heads(ws, 4, ACCc['name'], ['账户名称', '类型', '期初余额（开账那天）', '账号', '备注', '当前余额（记到最后）', '提示'], height=36)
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
            (f'{ACCc["type"]}{i}=""', '注意：类型没选'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # 费用项目
    heads(ws, 4, ITc['name'], ['费用项目', '说明', '提示'], height=36)
    for i in range(IT0, IT1 + 1):
        pre = ITEMS[i - IT0] if i - IT0 < len(ITEMS) else (None, None)
        inp(ws, i, ITc['name'], pre[0])
        inp(ws, i, ITc['note'], pre[1])
        a = f'{ITc["name"]}{i}'
        auto(ws, i, ITc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${ITc["name"]}${IT0}:${ITc["name"]}${IT1},{esc(a)})>1', '项目重复'),
        ], empty_if=f'{a}=""'))
    tip_rules(ws, ITc['tip'], IT0, IT1)


# ===================================================================== 客户、供应商
def _pt(ws, kind):
    kh = kind == 'kh'
    C = PTc
    heads_ = KH_HEADS if kh else GY_HEADS
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · {"客户" if kh else "供应商"}（录入本）', C['tip'])
    note(ws, ('一个客户一行，名称用平常记账的简称（销售明细、资金台帐、对账单都用它）。开票名称＝发票上的全称：贴进来的销项发票按「购方名称」'
              '对客户，先对开票名称，再对简称，再看全称里有没有简称；对不上的在【销项发票】手选。'
              '默认要发票：空着＝不要发票，要开票的客户选「是」；销售明细「是否需要发票」空着就按这里（不要票的销售不进发票汇总）。'
              '期初应收、期初未开票＝开账那天他欠的钱、还没开的票。' if kh else
              '一个供应商一行，名称用平常记账的简称（采购明细、资金台帐、对账单都用它）。开票名称＝发票上的全称：贴进来的进项发票按「销方名称」'
              '对供应商，先对开票名称，再对简称，再看全称里有没有简称；对不上的在【进项发票】手选。默认要发票：空着＝不要发票，要票的供应商选「是」；'
              '采购明细「是否需要发票」空着就按这里（不要票的采购不进发票汇总）。期初应付、期初未收票＝开账那天欠他的钱、还没来的票。'),
         C['tip'], height=64)
    ws.freeze_panes = 'B4'
    for k, h in zip(PT_KEYS, heads_):
        head(ws, 3, C[k], h, helper=k in PT_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {'A': 16, 'B': 30, 'C': 11, 'D': 14, 'E': 14, 'F': 10, 'G': 24, 'H': 14, 'I': 14, 'J': 34, 'K': 20, 'L': 6, 'M': 6})
    pre = CUSTOMERS if kh else SUPPLIERS
    for r in range(R0, PT1 + 1):
        p = pre[r - R0] if r - R0 < len(pre) else (None,) * 3
        for k in PT_INPUT:
            v = {'name': p[0], 'inv_name': p[1], 'need': p[2]}.get(k)
            inp(ws, r, C[k], v, MONEY if k in ('open', 'inv0') else None)
    xs = lambda k: f"{q(XS)}${XSc[k]}${R0}:${XSc[k]}${XS1}"
    cg = lambda k: f"{q(CG)}${CGc[k]}${R0}:${CGc[k]}${CG1}"
    zj = lambda k: f"{q(ZJ)}${ZJc[k]}${R0}:${ZJc[k]}${ZJ1}"
    fp = lambda sh, k: f"{q(sh)}${FPc[k]}${R0}:${FPc[k]}${FP1}"
    for r in range(R0, PT1 + 1):
        n, i = f'{C["name"]}{r}', r - R0 + 1
        if kh:
            bal = f'N({C["open"]}{r})+SUMIFS({xs("amt_u")},{xs("cus_i")},{i},{xs("ok")},1)-SUMIFS({zj("recv")},{zj("cus_i")},{i})'
            ninv = (f'N({C["inv0"]}{r})+SUMIFS({xs("amt_u")},{xs("cus_i")},{i},{xs("ok")},1,{xs("inv_u")},1)'
                    f'-SUMIFS({fp(XX, "total")},{fp(XX, "party_i")},{i},{fp(XX, "use")},1)')
        else:
            bal = f'N({C["open"]}{r})+SUMIFS({cg("amt_u")},{cg("sup_i")},{i},{cg("ok")},1)-SUMIFS({zj("paid")},{zj("sup_i")},{i})'
            ninv = (f'N({C["inv0"]}{r})+SUMIFS({cg("amt_u")},{cg("sup_i")},{i},{cg("ok")},1,{cg("inv_u")},1)'
                    f'-SUMIFS({fp(JX, "total")},{fp(JX, "party_i")},{i},{fp(JX, "use")},1)')
        auto(ws, r, C['bal'], f'=IF({n}="","",ROUND({bal},2))', MONEY)
        auto(ws, r, C['ninv'], f'=IF({n}="","",ROUND({ninv},2))', MONEY)
        helper(ws, r, C['nm_u'], f'=IF({n}="","",IF({tr(C["inv_name"] + str(r))}="",{tr(n)},{tr(C["inv_name"] + str(r))}))')
        helper(ws, r, C['need_u'], f'=IF({tr(C["need"] + str(r))}="是",1,0)', INT)
        helper(ws, r, C['len'], f'=LEN({tr(n)})', INT)
        rng_ = lambda c: f'${C[c]}${R0}:${C[c]}${PT1}'
        auto(ws, r, C['tip'], codechain([
            (wild(n), WILD_MSG),
            (f'COUNTIF({rng_("name")},{esc(n)})>1', '名称重复（只认第一个）'),
            (f'AND({C["inv_name"]}{r}<>"",COUNTIF({rng_("nm_u")},{esc(C["nm_u"] + str(r))})>1)', '注意：开票名称跟别的' + ('客户' if kh else '供应商') + '一样（发票只认第一个）'),
            (f'AND({tr(C["need"] + str(r))}<>"",{tr(C["need"] + str(r))}<>"是",{tr(C["need"] + str(r))}<>"否")', '默认要发票填 是 或 否'),
            (f'AND({C["inv_name"]}{r}="",LEN({tr(n)})<2)', '注意：名称只有一个字，发票的全称可能对错（填开票名称就不会）'),
        ], empty_if=f'{n}=""'))
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{PT1}')
    tip_rules(ws, C['tip'], R0, PT1)
    for k in PT_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A3:{C["tip"]}{PT1}'
    print_to_last(ws, [C['name']], C['len'], C['tip'], PT1)


def _datechecks(C, r, before_msg):
    d = f'{C["date"]}{r}'
    return [(f'AND({d}<>"",{C["date_u"]}{r}=0)', '日期不对（要填真的日期）'),
            (f'{d}=""', '没填日期'),
            (f'{C["date_u"]}{r}<开账日', before_msg)]


# ===================================================================== 销售明细
def _xs(ws):
    C = XSc
    last = list_sheet(ws, XS_COLS, C, XS_INPUT, XS_HIDDEN, XS1, f'{CO} · 销售明细（一笔一行，往下接着填）',
                      '照原来的格式：日期、客户、规格、数量、单价，金额（绿格）自动＝数量×单价，也可以直接改填；送的、不收钱的，单价或金额填 0（照样列在对账单上）。'
                      '客户名称要跟【客户】表的一样（新客户先在【客户】表加上；对不上右边提示红字）。'
                      '是否需要发票：这笔要开票选「是」、不要选「否」，空着＝按【客户】的默认；不要票的不进发票汇总。'
                      '收款记在【资金台帐】（客户栏选这个客户），一次收好几笔货款合在一起记一行就行：应收按客户算总数，不用一笔对一笔。'
                      '不要在中间插行（右边藏着公式），在下面空行接着填。', {'date': 15, 'cus': 14, 'spec': 34, 'qty': 9, 'price': 11, 'amt': 13,
                                                                     'inv': 10, 'note': 22, 'tip': 40},
                      'C4', TAB_BLUE, fmts={'date': DATE_CN, 'qty': GEN, 'price': GEN})
    for r in range(R0, XS1 + 1):
        c = lambda k: f'{C[k]}{r}'
        calc_cell(ws, r, C['amt'], f'=IF(OR(NOT(ISNUMBER({c("qty")})),NOT(ISNUMBER({c("price")}))),"",ROUND({c("qty")}*{c("price")},2))', MONEY0)
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'cus_i': '=' + idx(c('cus'), '客户'),
            'amt_u': f'=IF(ISNUMBER({c("amt")}),{c("amt")},0)',
            'inv_u': f'=IF({c("cus_i")}=0,0,IF({tr(c("inv"))}="否",0,IF({tr(c("inv"))}="是",1,INDEX(客户要票,{c("cus_i")}))))',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("cus_i")}>0,ISNUMBER({c("amt")})),1,0)',
            'tip': codechain(_datechecks(C, r, '（开账以前的，不算：开账那天的欠款填在【客户】期初应收）') + [
                (f'{tr(c("cus"))}=""', '没填客户'),
                (f'{c("cus_i")}=0', '客户不在【客户】表（名称要跟【客户】表一样；新客户先加进去，不然应收、对账单都没有它）'),
                (f'NOT(ISNUMBER({c("amt")}))', '没有金额（填数量、单价，或者直接填金额；不收钱的填 0）'),
                (f'AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")}),ABS({c("amt_u")}-ROUND(N({c("qty")})*N({c("price")}),2))>0.005)',
                 '注意：金额≠数量×单价（手改过的）'),
                (f'AND({tr(c("inv"))}<>"",{tr(c("inv"))}<>"是",{tr(c("inv"))}<>"否")', '是否需要发票填 是 或 否'),
            ], empty_if=f'AND({c("date")}="",{tr(c("cus"))}="",{c("spec")}="",{c("qty")}="",{c("price")}="",N({c("amt")})=0)'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, XS_HIDDEN, {'date_u': DATE, 'amt_u': MONEY})
    finish(ws, C, XS_HIDDEN, C['tip'], XS1, last)
    print_to_last(ws, [C['date'], C['cus'], C['spec']], C['err'], last, XS1)
    dv(ws, '是,否', f'{C["inv"]}{R0}:{C["inv"]}{XS1}')


# ===================================================================== 采购明细
def _parse(t):
    """width text like 600*5, 1000+2000, 600*2+300 (two terms at most) -> number"""
    def term(x):
        return f'IF(ISNUMBER(FIND("*",{x})),VALUE(LEFT({x},FIND("*",{x})-1))*VALUE(MID({x},FIND("*",{x})+1,30)),VALUE({x}))'
    a, b = f'LEFT({t},FIND("+",{t})-1)', f'MID({t},FIND("+",{t})+1,30)'
    return f'IF(ISNUMBER(FIND("+",{t})),{term(a)}+{term(b)},{term(t)})'


def _cg(ws):
    C = CGc
    last = list_sheet(ws, CG_COLS, C, CG_INPUT, CG_HIDDEN, CG1, f'{CO} · 采购明细（一笔一行，往下接着填）',
                      '照原来的格式：日期、供应商、长度、宽度、厚度、单价、型号。平方数（绿格）自动＝长度×宽度÷1000（宽度按毫米：600＝0.6 米，'
                      '600*5＝5 条 600 宽，1000+2000＝两种宽度加起来），金额（绿格）自动＝平方数×单价；宽度认不出来，或者实际不一样，就直接在绿格改填。'
                      '送的、不要钱的，单价或金额填 0。供应商名称要跟【供应商】表的一样（新供应商先在【供应商】表加上；对不上右边提示红字）。'
                      '是否需要发票：这笔要票选「是」、不要选「否」，空着＝按【供应商】的默认；不要票的不进发票汇总。付款记在【资金台帐】（供应商栏填这家）。'
                      '不要在中间插行（右边藏着公式），在下面空行接着填。',
                      {'date': 15, 'sup': 12, 'len': 8, 'wid': 13, 'thk': 13, 'sqm': 10, 'price': 9, 'amt': 13, 'model': 14, 'inv': 10,
                       'note': 20, 'tip': 40},
                      'C4', TAB_BLUE, fmts={'date': DATE_CN, 'len': GEN, 'price': GEN})
    for r in range(R0, CG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        w = c('wid')
        t = (f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({w}&""," ",""),"×","*"),"x","*"),"X","*"),'
             f'"＊","*"),"＋","+"),"，",",")')
        calc_cell(ws, r, C['sqm'], f'={c("sqm_c")}', GEN)
        calc_cell(ws, r, C['amt'], f'=IF(OR(NOT(ISNUMBER({c("sqm")})),NOT(ISNUMBER({c("price")}))),"",ROUND({c("sqm")}*{c("price")},2))', MONEY0)
        f = {
            'w_txt': f'=IF(ISNUMBER({w}),"",{t})',
            'w_mm': f'=IF(ISNUMBER({w}),{w},IF({c("w_txt")}="","",IFERROR({_parse(c("w_txt"))},"")))',
            'sqm_c': f'=IF(OR(NOT(ISNUMBER({c("len")})),NOT(ISNUMBER({c("w_mm")}))),"",ROUND({c("len")}*{c("w_mm")}/宽度除数,2))',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'amt_u': f'=IF(ISNUMBER({c("amt")}),{c("amt")},0)',
            'inv_u': f'=IF({c("sup_i")}=0,0,IF({tr(c("inv"))}="否",0,IF({tr(c("inv"))}="是",1,INDEX(供应商要票,{c("sup_i")}))))',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("sup_i")}>0,ISNUMBER({c("amt")})),1,0)',
            'tip': codechain(_datechecks(C, r, '（开账以前的，不算：开账那天欠的钱填在【供应商】期初应付）') + [
                (f'{tr(c("sup"))}=""', '没填供应商'),
                (f'{c("sup_i")}=0', '供应商不在【供应商】表（名称要跟【供应商】表一样；新供应商先加进去，不然应付、对账单都没有它）'),
                (f'AND(NOT(ISNUMBER({c("amt")})),{w}<>"",{c("w_mm")}="",NOT(ISNUMBER({c("sqm")})))',
                 '宽度认不出来（只认 600、600*5、1000+2000 这种写法）：请直接填平方数'),
                (f'NOT(ISNUMBER({c("amt")}))', '没有金额（填长度、宽度、单价，或者直接填平方数、金额；不要钱的填 0）'),
                (f'AND(ISNUMBER({c("sqm")}),ISNUMBER({c("sqm_c")}),ABS(N({c("sqm")})-N({c("sqm_c")}))>0.005)',
                 '注意：平方数跟长度×宽度算的不一样（手改过的）'),
                (f'AND(ISNUMBER({c("sqm")}),ISNUMBER({c("price")}),ABS({c("amt_u")}-ROUND(N({c("sqm")})*N({c("price")}),2))>0.005)',
                 '注意：金额≠平方数×单价（手改过的）'),
                (f'AND(ISNUMBER({c("sqm_c")}),N({c("sqm_c")})<1,ABS(N({c("sqm")})-N({c("sqm_c")}))<0.005)',
                 '注意：平方数不到 1（宽度要按毫米填）'),
                (f'AND({tr(c("inv"))}<>"",{tr(c("inv"))}<>"是",{tr(c("inv"))}<>"否")', '是否需要发票填 是 或 否'),
            ], empty_if=f'AND({c("date")}="",{tr(c("sup"))}="",{c("len")}="",{w}="",{c("price")}="",N({c("amt")})=0,N({c("sqm")})=0)'),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, CG_HIDDEN, {'date_u': DATE, 'amt_u': MONEY, 'w_txt': None, 'w_mm': NUM, 'sqm_c': NUM})
    finish(ws, C, CG_HIDDEN, C['tip'], CG1, last)
    print_to_last(ws, [C['date'], C['sup']], C['err'], last, CG1)
    dv(ws, '是,否', f'{C["inv"]}{R0}:{C["inv"]}{CG1}')


# ===================================================================== 资金台帐
def _zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_COLS, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行）',
                      '每一笔：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行的余额）。'
                      '后面分类：收客户的钱在「客户」栏填客户（一次收好几笔货款记一行就行，冲这个客户的应收），付供应商的钱在「供应商」栏填供应商（冲应付），'
                      '名称要跟【客户】【供应商】表的一样（对不上提示红字）；其他的选「费用项目」（房租、工资、运费……）。'
                      '客户退款记支出、供应商退款记收入，照样填客户、供应商。'
                      '账户之间倒钱（取现、微信提到公户）在转出的账户记一行支出，「对方账户」选转进去的账户，不用再记一行。'
                      '标题行可以筛选（按客户、供应商、费用项目、账户查）。不要在中间插行，在下面空行接着填。',
                      {'date': 15, 'acct': 11, 'memo': 26, 'inc': 13, 'out': 13, 'bal': 14, 'cus': 13, 'sup': 13, 'item': 11, 'peer': 11,
                       'note': 18, 'tip': 40},
                      'C4', TAB_BLUE, note_h=72, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY})
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        pi = f'IF({tr(c("peer"))}="",0,IFERROR(MATCH({esc(tr(c("peer")))},账户,0),0))'
        g, h, i_, j = tr(c('cus')), tr(c('sup')), tr(c('item')), tr(c('peer'))
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acct_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)<>"",1,0),IFERROR(MATCH({esc(tr(c("acct")))},账户,0),0))',
            'cus_i': '=' + idx(c('cus'), '客户'),
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'item_i': '=' + idx(c('item'), '项目'),
            'peer_i': f'=IF({pi}={c("acct_i")},0,{pi})',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("acct_i")}>0,OR(N({c("inc")})<>0,N({c("out")})<>0)),1,0)',
            'net': f'=IF({c("ok")}=1,N({c("inc")})-N({c("out")}),0)',
            'kind': (f'=IF({c("ok")}=0,0,IF({c("peer_i")}>0,3,IF(AND({c("cus_i")}>0,{h}=""),1,IF(AND({c("sup_i")}>0,{g}=""),2,'
                     f'IF({c("item_i")}>0,4,5)))))'),
            'recv': f'=IF({c("kind")}=1,{c("net")},0)',
            'paid': f'=IF({c("kind")}=2,-{c("net")},0)',
            'tip': codechain(_datechecks(C, r, '（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）') + [
                (f'AND({tr(c("acct"))}<>"",{c("acct_i")}=0)', '账户不在【基础资料】的账户表'),
                (f'{c("acct_i")}=0', '【基础资料】还没有账户'),
                (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
                (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
                (f'AND({j}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
                (f'AND({c("peer_i")}>0,OR({g}<>"",{h}<>""))', '内部转账不要填客户、供应商'),
                (f'AND({g}<>"",{h}<>"")', '客户、供应商只填一个'),
                (f'AND({g}<>"",{c("cus_i")}=0)', '客户不在【客户】表（应收没有冲）'),
                (f'AND({h}<>"",{c("sup_i")}=0)', '供应商不在【供应商】表（应付没有冲）'),
                (f'AND({i_}<>"",{c("item_i")}=0)', '注意：费用项目不在【基础资料】（资金汇总分不到）'),
                (f'AND({c("peer_i")}=0,{g}="",{h}="",{i_}="")', '注意：没填客户、供应商或费用项目（以后查不到这笔是什么钱）'),
            ], empty_if=(f'AND({c("date")}="",{tr(c("acct"))}="",{c("memo")}="",N({c("inc")})=0,N({c("out")})=0,{g}="",{h}="",{i_}="",'
                         f'{j}="")')),
            'err': err_flag(c('tip')),
        }
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'recv': MONEY, 'paid': MONEY})
        a = c('acct_i')
        auto(ws, r, C['bal'], (f'=IF({c("ok")}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acct_i"]}${R0}:'
                               f'{C["acct_i"]}{r},{a})-SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["peer_i"]}${R0}:{C["peer_i"]}{r},{a}),2))'), MONEY)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_项目', f'{C["item"]}{R0}:{C["item"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 销项发票、进项发票（电子税务局导出的整张表贴进来）
def num(x):
    return f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE({x}&"",",",""),"¥","")),0))'


def datev(x):
    s = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"年","-"),"月","-"),"日",""),"/","-")'
    return f'IF(ISNUMBER({x}),INT({x}),IFERROR(DATEVALUE(IFERROR(LEFT({s},FIND(" ",{s})-1),{s})),""))'


def _fp(ws, kind):
    xx = kind == '销项'
    C = FPc
    party, plist = ('客户', '客户') if xx else ('供应商', '供应商')
    other, ours = ('buy', 'sell') if xx else ('sell', 'buy')
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} · {kind}发票（电子税务局导出的整张表，从 A4 开始贴）', C['tip'])
    note(ws, f'电子税务局 → 发票业务 → 发票查询统计 → 全量发票查询，选「{"开具" if xx else "取得"}发票」导出，打开导出的表，整张复制（表头一起），'
             '贴到这张表 A4（下一次导出接着往下贴，重复贴的同一张票只算一次；「发票基础信息」「发票明细」两种都可以，同一张票两种都贴了只算基础信息那行）。'
             f'右边自动认出开票日期、价税合计，按{"购方" if xx else "销方"}名称对到{party}（【{party}】表的开票名称、简称）；'
             f'对不上的在「对应{party}」手选。作废的票不算，红字发票（负数）照算。'
             f'发票汇总只比「需要发票」的{"销售" if xx else "采购"}，不要票的{"销售" if xx else "采购"}不进汇总。', C['tip'], height=64)
    ws.freeze_panes = 'A4'
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴导出的整张表（A～{FP_LAST}，带表头）')
    c3.font = F_NOTE
    for c in range(1, CI(FP_LAST) + 1):
        ws.column_dimensions[CL(c)].width = 11
    ws.column_dimensions[CL(CI(FP_LAST) + 1)].width = 2          # gap between the pasted table and the columns worked out
    labels = {'pick': f'对应{party}（手选；空＝自动）', 'party': f'对应{party}', 'date_u': '开票日期（认出来的）', 'total': '价税合计',
              'use': '计入', 'tip': '问题提示'}
    for k, h in FP_COLS:
        head(ws, 3, C[k], labels.get(k, h), helper=k in FP_HIDDEN)
    ws.row_dimensions[3].height = 40
    widths(ws, {C['pick']: 14, C['party']: 13, C['date_u']: 15, C['total']: 13, C['use']: 6, C['tip']: 44})
    for r in range(R0, FP1 + 1):
        inp(ws, r, C['pick'])
    row = lambda r: f'$A{r}:${FP_LAST}{r}'
    lst, nml = plist, plist + '开票名'
    for r in range(R0, FP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {'is_hdr': f'=IF(AND(COUNTIF({row(r)},"开票日期")>0,COUNTIF({row(r)},"金额")+COUNTIF({row(r)},"价税合计")>0),1,0)'}
        for k in ('date', 'no', 'code', 'no2', 'buy', 'sell', 'amt', 'tax', 'total', 'status', 'kind', 'goods'):
            m = '0'
            for nm_ in reversed(FP_NAMES[k]):
                m = f'IFERROR(MATCH("{nm_}",{row(r)},0),{m})'
            prev = str(FP_DEFAULT[k]) if r == R0 else f'{C["p_" + k]}{r - 1}'
            f['p_' + k] = f'=IF({c("is_hdr")}=1,{m},{prev})'
        v = lambda k: f'IF({c("p_" + k)}=0,"",INDEX({row(r)},1,{c("p_" + k)}))'
        f.update({
            'no': f'=IF({c("is_hdr")}=1,"",TRIM(IF({v("no")}&""<>"",{v("no")}&"",{v("code")}&""&{v("no2")}&"")))',
            'other': f'=IF({c("is_hdr")}=1,"",TRIM({v(other)}&""))',
            'ours': f'=IF({c("is_hdr")}=1,"",TRIM({v(ours)}&""))',
            'amt': f'=IF({c("is_hdr")}=1,0,{num(v("amt"))})',
            'tax': f'=IF({c("is_hdr")}=1,0,{num(v("tax"))})',
            'status': f'=IF({c("is_hdr")}=1,"",TRIM({v("status")}&""))',
            'kind': f'=IF({c("is_hdr")}=1,"",TRIM({v("kind")}&""))',
            'goods': f'=IF({c("is_hdr")}=1,"",TRIM({v("goods")}&""))',
            'fmt': f'=IF({c("p_goods")}>0,"明细","基础")',
            'data': (f'=IF({c("is_hdr")}=1,0,IF(AND({c("no")}<>"",OR({c("amt")}<>0,{c("tax")}<>0,N({v("total")})<>0,'
                     f'{num(v("total"))}<>0)),1,0))'),
            'date_u': f'=IF({c("data")}=0,"",{datev(v("date"))})',
            'total': f'=IF({c("data")}=0,"",IF({c("p_total")}>0,{num(v("total"))},{c("amt")}+{c("tax")}))',
            'key': f'=IF({c("data")}=0,"",{c("no")}&"|"&{c("goods")}&"|"&TEXT({c("amt")},"0.00")&"|"&TEXT({c("tax")},"0.00"))',
        })
        dup = f'COUNTIF(${C["key"]}$3:{C["key"]}{r - 1},{esc(c("key"))})>0'
        basic = f'AND({c("fmt")}="明细",COUNTIFS(${C["no"]}${R0}:${C["no"]}${FP1},{esc(c("no"))},${C["fmt"]}${R0}:${C["fmt"]}${FP1},"基础",${C["data"]}${R0}:${C["data"]}${FP1},1)>0)'
        void = f'ISNUMBER(FIND("作废",{c("status")}))'
        f['use'] = (f'=IF({c("data")}=0,0,IF(NOT(ISNUMBER({c("date_u")})),0,IF({c("date_u")}<开账日,0,IF({void},0,IF({dup},0,'
                    f'IF({basic},0,1))))))')
        pk = tr(c('pick'))
        contain = (f'MOD(SUMPRODUCT(MAX(ISNUMBER(SEARCH({lst},{c("other")}))*({lst}<>"")*(LEN({lst})*1000+ROW({lst})-{R0 - 1}))),1000)')
        f['party_i'] = (f'=IF({c("data")}=0,0,IF({pk}<>"",IFERROR(MATCH({esc(pk)},{lst},0),0),IF({c("other")}="",0,'
                        f'IFERROR(MATCH({esc(c("other"))},{nml},0),IFERROR(MATCH({esc(c("other"))},{lst},0),{contain})))))')
        f['party'] = f'=IF({c("party_i")}=0,"",INDEX({lst},{c("party_i")})&"")'
        f['first'] = (f'=IF({c("use")}=0,0,IF(COUNTIFS(${C["no"]}$3:{C["no"]}{r - 1},{esc(c("no"))},${C["use"]}$3:{C["use"]}{r - 1},1)=0,1,0))')
        chain = codechain([
            (f'NOT(ISNUMBER({c("date_u")}))', '开票日期认不出来（这行不算）'),
            (f'{c("date_u")}<开账日', '（开账以前开的票，不算：开账那天还没' + ('开的票填在【客户】期初未开票）' if xx else '来的票填在【供应商】期初未收票）')),
            (void, '（作废的票，不算）'),
            (dup, '（重复贴的，不算）'),
            (basic, '（这张票的基础信息已经贴了，明细不重复算）'),
            (f'AND({pk}<>"",{c("party_i")}=0)', f'手选的{party}不在【{party}】表'),
            (f'{c("party_i")}=0', f'{"购方" if xx else "销方"}名称对不上{party}：在「对应{party}」手选，或者在【{party}】表填开票名称'),
            (f'AND(TRIM(公司开票名&"")<>"",{c("ours")}<>"",{c("ours")}<>TRIM(公司开票名&""))',
             f'注意：{"销方" if xx else "购方"}不是本公司（是不是贴错了？' + ('进项发票要贴到【进项发票】）' if xx else '销项发票要贴到【销项发票】）')),
            (f'ABS({c("amt")}+{c("tax")}-N({c("total")}))>0.05', '注意：金额＋税额≠价税合计'),
        ])[1:]
        f['tip'] = f'=IF({c("is_hdr")}=1,"（表头）",IF({c("data")}=0,"",{chain}))'
        f['err'] = err_flag(c('tip'))
        for k, val in f.items():
            if k in FP_HIDDEN:
                helper(ws, r, C[k], val, None if k in ('no', 'other', 'ours', 'status', 'kind', 'goods', 'fmt', 'key') else
                       (MONEY if k in ('amt', 'tax') else INT))
            else:
                auto(ws, r, C[k], val, {'date_u': DATE_CN, 'total': MONEY, 'use': USE_FMT}.get(k))
    tip_rules(ws, C['tip'], R0, FP1)
    for k in FP_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    dv(ws, f'=L_{party}', f'{C["pick"]}{R0}:{C["pick"]}{FP1}', warn=True)
    ws.auto_filter.ref = f'A3:{C["tip"]}{FP1}'
