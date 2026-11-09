"""Build A102-A公司-1_录入本.xlsx (entry book) for a stone-processing joint venture (A公司 crushes customers' raw stone into
sand and gravel for a processing fee): 基础资料 (settings, 产品规格, 资金账户, 收支类别), 客户, 供应商, 股东, 员工, 加工单价
(customer + 计价对象 + 起用日期), 生产日报 (one row per day per customer: 原石进场, 投料, 产量 by product, hours, kWh, diesel;
the 加工费 is worked out from the price table), 资金台帐 (every account mixed, running balance), 采购费用登记 (bills not paid yet),
收入调整, 工资表, 固定资产 (monthly straight-line depreciation), 利润分配 (dividends by shareholding), 月末库存, and the two
invoice sheets that take the 电子税务局 export pasted as it is. The report book (A102-A公司-2) adds it all up for the month
picked on its 首页."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout102a import *
from presets102a import *
from calc102a import esc, tr, idx, arr, pct, nonnum, rate_of, mi, dep_t, acc_after

DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
GEN = 'General'
MONEY0 = '#,##0.00;[Red]-#,##0.00;0.00'
TON = '#,##0.00;[Red]-#,##0.00;"-"'
RATE = '0%'
PCT1 = '0.0%'
PCT2 = '0.00%'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over
USE_FMT = '"计入";"计入";"不算"'


def q(sheet):
    return f"'{sheet}'!"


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


def err_flag(tipref):
    return f'=IF(AND({tipref}<>"",LEFT({tipref},2)<>"注意",LEFT({tipref},1)<>"（"),1,0)'


def wild(x):
    return f'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'


WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'


def dv(ws, formula1, sqref, warn=False, prompt=None, stop=True, msg=None):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = stop or warn
    if warn:
        d.errorStyle = 'warning'
        d.error = msg or '不在清单里：先到【客户】【供应商】【股东】【员工】【基础资料】加上，不然汇总表找不到它'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def list_sheet(ws, spec, cmap, inputs_, hidden, r1, title_text, note_text, widths_, freeze, tab, note_h=64, hdr_h=44, fmts=None,
               heads_=None):
    ws.sheet_properties.tabColor = tab
    vis = [k for k, _ in spec if k not in hidden]
    last = cmap[vis[-1]]
    title(ws, title_text, last)
    note(ws, note_text, last, height=note_h)
    ws.freeze_panes = freeze
    heads_ = heads_ or {}
    for k, h in spec:
        head(ws, 3, cmap[k], heads_.get(k, h), helper=k in hidden)
    ws.row_dimensions[3].height = hdr_h
    widths(ws, {cmap[k]: w for k, w in widths_.items()})
    fmts = fmts or {}
    for k in inputs_:
        for r in range(R0, r1 + 1):
            inp(ws, r, cmap[k], None, fmts.get(k))
    return last


def calc_cell(ws, r, c, f, fmt):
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
    """print the header and the rows filled in so far; used = columns that mark a row in use; the last row goes in hc2"""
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


def datechk(d, du, missing, before=None):
    """checks of a date cell d (du = its helper: the day, 0 when not a date)"""
    out = [(f'AND({tr(d)}<>"",{du}=0)', '日期不对（要填真的日期，例如 2026-10-8）'),
           (f'{du}=0', missing)]
    if before:
        out.append((f'{du}<开账日', before))
    return out


def optdate(d):
    return f'AND({tr(d)}<>"",NOT(ISNUMBER({d})))'


def pidx(x, name, first_if_blank=False):
    """position in a list; blank → 0 (or 1 when the list has a first entry and first_if_blank)"""
    if first_if_blank:
        return f'IF({tr(x)}="",IF(INDEX({name},1)<>"",1,0),IFERROR(MATCH({esc(tr(x))},{name},0),0))'
    return idx(x, name)


ELEM_A, EXPS_A, INCS_A = arr(ELEM), arr(EXPS), arr(INCS)


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC])
    _kh(s[KH])
    _gy(s[GY])
    _gd(s[GD])
    _yg(s[YG])
    _dj(s[DJ])
    _sc(s[SC])
    _zj(s[ZJ])
    _cg(s[CG])
    _tz(s[TZ])
    _gz(s[GZ])
    _zc(s[ZC])
    _fh(s[FH])
    _kc(s[KC])
    _fp(s[XX], '销项')
    _fp(s[JX], '进项')
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    assert len(MSGS) < 399, len(MSGS)
    names = {'提示': f"{q(MSG)}$A$2:$A$400"}
    for i, nm_ in enumerate(['开账日', '截止', '默认账期', '默认残值率', '默认年限', '开账月序', '截止月序', '全称', '简称', '加工税率']):
        names[nm_] = f"{q(JC)}${HC}${5 + i}"
    names.update({
        '产品': rng(JC, PRc['name'], PR0, PR1), '产品显示': rng(JC, JCH['pk'], PR0, PR1), '计价对象表': rng(JC, JCH['obj'], 5, 4 + SLOTS),
        '账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
        '类别': rng(JC, CATc['name'], CAT0, CAT1), '类别类型码': rng(JC, JCH['ct'], CAT0, CAT1), '类别归属码': rng(JC, JCH['pl'], CAT0, CAT1),
        '默认类别': rng(JC, JCH['dflt'], 5, 4 + len(CAT_TYPES)),
        '客户': rng(KH, KHc['name'], R0, KH1), '客户开票名': rng(KH, KHc['nm_u'], R0, KH1), '客户要票': rng(KH, KHc['need_u'], R0, KH1),
        '客户账期': rng(KH, KHc['term_u'], R0, KH1),
        '供应商': rng(GY, GYc['name'], R0, GY1), '供应商开票名': rng(GY, GYc['nm_u'], R0, GY1), '供应商要票': rng(GY, GYc['need_u'], R0, GY1),
        '供应商账期': rng(GY, GYc['term_u'], R0, GY1), '供应商默认类别': rng(GY, GYc['cat'], R0, GY1),
        '股东': rng(GD, GDc['name'], R0, GD1), '股东比例': rng(GD, GDc['pct_u'], R0, GD1), '股东最后': rng(GD, GDc['last'], R0, GD1),
        '员工': rng(YG, YGc['name'], R0, YG1), '员工计入码': rng(YG, YGc['line_i'], R0, YG1), '员工基本工资': rng(YG, YGc['base'], R0, YG1),
        '员工补贴': rng(YG, YGc['allow'], R0, YG1), '员工个人社保': rng(YG, YGc['soc_p'], R0, YG1),
        '员工公司社保': rng(YG, YGc['soc_c'], R0, YG1), '员工离职': rng(YG, YGc['end'], R0, YG1),
        '单价键': rng(DJ, DJc['key'], R0, DJ1), '单价表价': rng(DJ, DJc['price'], R0, DJ1),
        '单价客户': rng(DJ, DJc['cus_i'], R0, DJ1), '单价日期': rng(DJ, DJc['date_u'], R0, DJ1), '单价有效': rng(DJ, DJc['ok'], R0, DJ1),
    })

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
                  'L_客户': dyn(KH, KHc['name'], R0, KH1), 'L_供应商': dyn(GY, GYc['name'], R0, GY1),
                  'L_股东': dyn(GD, GDc['name'], R0, GD1), 'L_员工': dyn(YG, YGc['name'], R0, YG1),
                  'L_计价': f"OFFSET({q(JC)}${JCH['objl']}$5,0,0,2+{q(JC)}${JCH['pk']}${PR0 + 2 * NP - 1},1)"})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'Q')
    note(ws, '淡黄格手填、灰格自动。先填开账日期（从这一天开始用这套帐）；截止日期空着＝今天（录入本右边的应收、应付、余额都算到这一天）。'
             '产品规格最多 10 个，名字就是【生产日报】产量那几栏的标题（顺序别改，中间可以留空）。资金账户最多 20 个，期初余额＝开账那天的余额；'
             '资金台帐「账户」空着＝第一个账户。收支类别的「类型」决定资金台帐怎么算，「归属」决定进利润表哪一行'
             '（成本选成本要素：人工、电费、柴油、易损件、配件维修、场地租金、环保费、其他制造费用；费用选管理费用、财务费用、税金及附加等；'
             '其他收入选其他业务收入、营业外收入、财务费用（利息收入））。借款、往来款类开账时的余额填在「期初余额」（正＝别人欠我们，负＝我们欠别人）。',
         'Q', height=92)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 46, 'B': 16, 'C': 2, 'D': 16, 'E': 16, 'F': 14, 'G': 22, 'H': 22, 'I': 14, 'J': 30, 'K': 2, 'L': 14,
                'M': 12, 'N': 13, 'O': 13, 'P': 30, 'Q': 34})
    section(ws, 3, '设置', 'A')
    section(ws, 3, '产品规格（最多 10 个）', 'D')
    section(ws, 16, '资金账户（最多 20 个）', 'D')
    section(ws, 3, '收支类别（资金台帐、采购费用登记分类用）', 'L')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k in ('open', 'asof'):
            c.number_format = DATE_CN
        elif k in ('rate', 'salv'):
            c.number_format = PCT1
        elif k in ('wage0', 'wh0'):
            c.number_format = MONEY
        ws.row_dimensions[row].height = 30 if len(SET_LABELS[k]) > 24 else 16
    ws[f'B{SET["name"]}'] = COMPANY or None
    ws[f'B{SET["full"]}'] = FULL
    ws[f'B{SET["open"]}'] = _datetime.date(2026, 1, 1)
    ws[f'B{SET["stmt"]}'].alignment = A_WRAP
    dv(ws, ','.join(TAX_TYPES), f'B{SET["ttype"]}')
    dv(ws, RATE_TXT, f'B{SET["rate"]}', stop=False)
    b = lambda k: f'$B${SET[k]}'
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))', DATE),
               ('截止', f'=IF(ISNUMBER({b("asof")}),INT({b("asof")}),TODAY())', DATE),
               ('默认账期', f'=IF(ISNUMBER({b("term")}),MAX(0,INT({b("term")})),1)', INT),
               ('默认残值率', f'=IF(ISNUMBER({b("salv")}),{pct(b("salv"))},0.05)', PCT1),
               ('默认年限', f'=IF(AND(ISNUMBER({b("life")}),N({b("life")})>0),{b("life")},5)', GEN),
               ('开账月序', f'={mi(HC + "5")}', INT),
               ('截止月序', f'={dep_t(HC + "6")}', INT),
               ('全称', f'={tr(b("full"))}', None),
               ('简称', f'={tr(b("name"))}', None),
               ('加工税率', f'={rate_of(b("rate"))}', PCT1)]
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    # 产品规格
    heads(ws, 4, PRc['name'], ['产品名称', '规格说明', '备注', '提示'], height=30)
    for i in range(PR0, PR1 + 1):
        p = PRODUCTS[i - PR0] if i - PR0 < len(PRODUCTS) else (None, None)
        inp(ws, i, PRc['name'], p[0])
        inp(ws, i, PRc['spec'], p[1])
        inp(ws, i, PRc['note'])
        a = f'{PRc["name"]}{i}'
        auto(ws, i, PRc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${PRc["name"]}${PR0}:${PRc["name"]}${PR1},{esc(tr(a))})>1', '产品名称重复'),
            (f'OR({tr(a)}="{OBJ_FIXED[0]}",{tr(a)}="{OBJ_FIXED[1]}")', '产品名称不能叫「原石投料」「成品（全部规格）」'),
        ], empty_if=f'{tr(a)}=""'))
    tip_rules(ws, PRc['tip'], PR0, PR1)
    # 计价对象 (fixed 12, hidden T), product display names (U: 产品k when blank), running count (V..) and the dropdown list
    helper(ws, 4, JCH['obj'], '计价对象')
    helper(ws, 4, JCH['pk'], '产品显示')
    helper(ws, 4, JCH['objl'], '计价下拉')
    helper(ws, 5, JCH['obj'], OBJ_FIXED[0], None)
    helper(ws, 6, JCH['obj'], OBJ_FIXED[1], None)
    helper(ws, 5, JCH['objl'], OBJ_FIXED[0], None)
    helper(ws, 6, JCH['objl'], OBJ_FIXED[1], None)
    cnt0 = PR0 + NP                                      # running count of named products in pk rows 15..24
    for k in range(1, NP + 1):
        pr = PR0 + k - 1
        nm_ = f'{PRc["name"]}{pr}'
        helper(ws, 6 + k, JCH['obj'], f'=IF({tr(nm_)}="","",{tr(nm_)})', None)
        helper(ws, pr, JCH['pk'], f'=IF({tr(nm_)}="","产品{k}",{tr(nm_)})', None)
        prev = '0' if k == 1 else f'{JCH["pk"]}{cnt0 + k - 2}'
        helper(ws, cnt0 + k - 1, JCH['pk'], f'={prev}+IF({tr(nm_)}<>"",1,0)', INT)
        helper(ws, 6 + k, JCH['objl'], (f'=IFERROR(INDEX(${PRc["name"]}${PR0}:${PRc["name"]}${PR1},MATCH({k},${JCH["pk"]}${cnt0}:'
                                        f'${JCH["pk"]}${cnt0 + NP - 1},0))&"","")'), None)
    # 资金账户
    heads(ws, ACC0 - 1, ACCc['name'], ['账户名称', '类型', '期初余额（开账那天）', '账号', '备注', '当前余额\n（到截止日）', '提示'], height=36)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    helper(ws, ACC0 - 1, JCH['acc_t'], '私户')
    for i in range(ACC0, ACC1 + 1):
        p = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None,) * 5
        for k, v in zip(['name', 'type', 'open', 'no', 'note'], p):
            inp(ws, i, ACCc[k], v, MONEY if k == 'open' else None)
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        auto(ws, i, ACCc['bal'], f'=IF({a}="","",ROUND(N({ACCc["open"]}{i})+SUMIFS({zj("net")},{zj("acct_i")},{j},{zj("date_u")},"<="&截止)'
                                f'-SUMIFS({zj("net")},{zj("peer_i")},{j},{zj("date_u")},"<="&截止),2))', MONEY)
        helper(ws, i, JCH['acc_t'], f'=IF({tr(ACCc["type"] + str(i))}="私户",1,0)', INT)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},{esc(a)})>1', '账户名称重复（台帐只算在第一个）'),
            (nonnum(f'{ACCc["open"]}{i}'), '期初余额要填数字'),
            (f'{tr(ACCc["type"] + str(i))}=""', '注意：类型没选（私户的负数算其他应付，要选对）'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # 收支类别
    heads(ws, 4, CATc['name'], ['收支类别', '类型', '归属\n（成本要素／利润表项目）', '期初余额\n（借款、往来款才填）', '说明', '提示'], height=44)
    helper(ws, 4, JCH['ct'], '类型码')
    helper(ws, 4, JCH['pl'], '归属码')
    helper(ws, 4, JCH['dflt'], '默认类别')
    for i in range(CAT0, CAT1 + 1):
        p = CATS[i - CAT0] if i - CAT0 < len(CATS) else (None,) * 4
        for k, v in zip(['name', 'type', 'pl', 'note'], p):
            c = inp(ws, i, CATc[k], v)
            if k == 'note':
                c.alignment = A_WRAP
        inp(ws, i, CATc['open'], None, MONEY)
        a = f'{CATc["name"]}{i}'
        t_ = tr(f'{CATc["type"]}{i}')
        pl_ = tr(f'{CATc["pl"]}{i}')
        chain = '0'
        for n_, tname in reversed(list(enumerate(CAT_TYPES, 1))):
            chain = f'IF({t_}="{tname}",{n_},{chain})'
        ctc = f'{JCH["ct"]}{i}'
        helper(ws, i, JCH['ct'], f'=IF({a}="",0,{chain})', INT)
        e_ = f'IFERROR(MATCH({pl_},{ELEM_A},0),9)'
        helper(ws, i, JCH['pl'], (f'=IF({ctc}={CT["成本"]},IF({e_}=8,9,{e_}),IF({ctc}={CT["费用"]},10+IFERROR(MATCH({pl_},{EXPS_A},0),1),'
                                  f'IF({ctc}={CT["其他收入"]},20+IFERROR(MATCH({pl_},{INCS_A},0),1),0)))'), INT)
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${CATc["name"]}${CAT0}:${CATc["name"]}${CAT1},{esc(a)})>1', '类别重复（只认第一个）'),
            (f'{ctc}=0', '类型要选（收客户款、付供应商款、成本、费用、其他收入、发工资……从下拉选）'),
            (f'AND({ctc}={CT["成本"]},{pl_}="折旧")', '折旧按【固定资产】自动算，不要选（按其他制造费用算了）'),
            (f'AND({ctc}={CT["成本"]},{pl_}<>"",ISNA(MATCH({pl_},{ELEM_A},0)))',
             '成本的归属选成本要素：人工、电费、柴油、易损件、配件维修、场地租金、环保费、其他制造费用（现在按其他制造费用算）'),
            (f'AND({ctc}={CT["费用"]},{pl_}<>"",ISNA(MATCH({pl_},{EXPS_A},0)))',
             '费用的归属选：管理费用、销售费用、财务费用、税金及附加、营业外支出、所得税（现在按管理费用算）'),
            (f'AND({ctc}={CT["其他收入"]},{pl_}<>"",ISNA(MATCH({pl_},{INCS_A},0)))',
             '其他收入的归属选：其他业务收入、营业外收入、财务费用（利息收入）（现在按其他业务收入算）'),
            (nonnum(f'{CATc["open"]}{i}'), '期初余额要填数字'),
            (f'AND(N({CATc["open"]}{i})<>0,{ctc}<>{CT["借款"]},{ctc}<>{CT["往来款"]})', '只有借款、往来款类才填期初余额（这个不算）'),
            (f'AND(OR({ctc}={CT["成本"]},{ctc}={CT["费用"]},{ctc}={CT["其他收入"]}),{pl_}="")',
             '注意：归属没选（成本按其他制造费用、费用按管理费用、其他收入按其他业务收入算）'),
            (f'AND({ctc}<>{CT["成本"]},{ctc}<>{CT["费用"]},{ctc}<>{CT["其他收入"]},{pl_}<>"")', '注意：这个类型不用填归属（不算）'),
        ], empty_if=f'{a}=""'))
    for t in range(1, len(CAT_TYPES) + 1):
        helper(ws, 4 + t, JCH['dflt'], f'=IFERROR(INDEX(${CATc["name"]}${CAT0}:${CATc["name"]}${CAT1},MATCH({t},${JCH["ct"]}${CAT0}:'
                                       f'${JCH["ct"]}${CAT1},0))&"","")', None)
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(PL_LIST), f'{CATc["pl"]}{CAT0}:{CATc["pl"]}{CAT1}')
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    for c in [HC] + list(JCH.values()):
        ws.column_dimensions[c].hidden = True


# ===================================================================== 客户、供应商
def _party_common(ws, C, r, n, who):
    c = lambda k: f'{C[k]}{r}'
    r1 = KH1 if who == '客户' else GY1
    rr = lambda k: f'${C[k]}${R0}:${C[k]}${r1}'
    return [
        (wild(n), WILD_MSG),
        (f'COUNTIF({rr("name")},{esc(tr(n))})>1', '名称重复（只认第一个）'),
        (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
        (nonnum(c('term')), '账期填月数（例如 1）'),
        (f'OR({nonnum(c("open"))},{nonnum(c("inv0"))})', '期初要填数字'),
    ]


def _kh(ws):
    C = KHc
    last = list_sheet(ws, KH_SPEC, C, KH_INPUT, KH_HIDDEN, KH1, f'{CO} · 客户（来料加工的单位：甲公司……）',
                      '一个客户一行，名称用平常记账的简称（生产日报、加工单价、资金台帐都选它）；【生产日报】客户空着＝这里第一个客户，'
                      '所以最常加工的（甲公司）放第一行。开票名称＝发票上的全称：贴进来的销项发票按购方名称对客户（先对开票名称、再对简称、'
                      '再看全称里有没有简称）。要发票：要的空着或选「是」，不要的选「否」。账期（月）空着＝【基础资料】的默认账期：加工费按月结算，'
                      '1＝每个月的加工费下个月底收齐，过了就算逾期。期初应收、期初未开票、期初原石结存＝开账那天的数。右边灰格算到截止日期（自动）。',
                      {'name': 16, 'inv_name': 28, 'need': 9, 'term': 9, 'open': 14, 'inv0': 14, 'stone0': 16, 'contact': 10,
                       'phone': 13, 'note': 18, 'bal': 14, 'od': 14, 'ninv': 14, 'stone': 14, 'tip': 34},
                      'B4', TAB_GRAY, note_h=64, fmts={'open': MONEY, 'inv0': MONEY, 'stone0': TON, 'term': GEN})
    for i, p in enumerate(CUSTOMERS):
        for k, v in zip(['name', 'inv_name', 'need', 'term'], p):
            if v is not None:
                ws[f'{C[k]}{R0 + i}'] = v
    S = lambda sh, CC, k, R1: rng(sh, CC[k], R0, R1)
    sc = lambda k: S(SC, SCc, k, SC1)
    tz = lambda k: S(TZ, TZc, k, TZ1)
    zj = lambda k: S(ZJ, ZJc, k, ZJ1)
    xx = lambda k: S(XX, FPc, k, XX1)
    for r in range(R0, KH1 + 1):
        n, i = f'{C["name"]}{r}', r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        le = lambda rg: f'{rg},"<="&截止'
        fee = f'SUMIFS({sc("fee_u")},{sc("cus_i")},{i},{le(sc("date_u"))})'
        adj = f'SUMIFS({tz("amt_u")},{tz("cus_i")},{i},{le(tz("date_u"))})'
        adjn = f'SUMIFS({tz("amt_u")},{tz("cus_i")},{i},{tz("bad")},0,{le(tz("date_u"))})'
        got = f'SUMIFS({zj("recv")},{zj("cus_i")},{i},{le(zj("date_u"))})'
        due = (f'IF(EOMONTH(开账日-1,{c("term_u")})<=截止,N({c("open")}),0)+SUMIFS({sc("fee_u")},{sc("cus_i")},{i},{le(sc("due"))})'
               f'+SUMIFS({tz("amt_u")},{tz("cus_i")},{i},{le(tz("due"))})-{got}')
        inv = f'SUMIFS({xx("total")},{xx("party_i")},{i},{xx("use")},1,{le(xx("date_u"))})'
        f = {
            'bal': f'=IF({n}="","",ROUND(N({c("open")})+{fee}+{adj}-{got},2))',
            'od': f'=IF({n}="","",ROUND(MAX(0,{due}),2))',
            'ninv': f'=IF({n}="","",ROUND(N({c("inv0")})+IF({c("need_u")}=1,{fee}+{adjn},0)-{inv},2))',
            'stone': (f'=IF({n}="","",ROUND(N({c("stone0")})+SUMIFS({sc("recv")},{sc("cus_i")},{i},{sc("ok")},1,{le(sc("date_u"))})'
                      f'-SUMIFS({sc("feed")},{sc("cus_i")},{i},{sc("ok")},1,{le(sc("date_u"))}),2))'),
            'nm_u': f'=IF({n}="","",IF({tr(c("inv_name"))}="",{tr(n)},{tr(c("inv_name"))}))',
            'need_u': f'=IF({tr(c("need"))}="否",0,1)',
            'term_u': f'=IF(ISNUMBER({c("term")}),MAX(0,INT({c("term")})),默认账期)',
            'len': f'=LEN({tr(n)})',
        }
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${KH1}'
        f['tip'] = codechain(_party_common(ws, C, r, n, '客户') + [
            (nonnum(c('stone0')), '期初原石结存要填数字（吨）'),
            (f'AND({c("inv_name")}<>"",COUNTIF({rr("nm_u")},{esc(c("nm_u"))})>1)', '注意：开票名称跟别的客户一样（发票只认第一个）'),
            (f'AND({c("inv_name")}="",LEN({tr(n)})<2)', '注意：名称只有一个字，发票的全称可能对错（填开票名称就不会）'),
        ], empty_if=f'{tr(n)}=""')
        put(ws, r, C, f, KH_HIDDEN, {'bal': MONEY, 'od': MONEY, 'ninv': MONEY, 'stone': TON, 'nm_u': None})
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{KH1}')
    finish(ws, C, KH_HIDDEN, C['tip'], KH1, last)
    print_to_last(ws, [C['name']], C['len'], last, KH1)


def _gy(ws):
    C = GYc
    last = list_sheet(ws, GY_SPEC, C, GY_INPUT, GY_HIDDEN, GY1, f'{CO} · 供应商（电、柴油、配件、维修、设备……）',
                      '一个供应商一行，名称用平常记账的简称（采购费用登记、固定资产、资金台帐都选它）。开票名称＝发票上的全称（进项发票按销方名称对）。'
                      '默认收支类别：【采购费用登记】选了这个供应商就自动带（供电公司＝电费、加油站＝柴油……，可以改）。要发票：要的空着或选「是」，'
                      '不要的选「否」。账期（月）空着＝默认账期（1＝下个月底付清）。期初应付、期初未收票＝开账那天的数。右边灰格算到截止日期（自动）。',
                      {'name': 16, 'inv_name': 28, 'need': 9, 'term': 9, 'cat': 13, 'open': 14, 'inv0': 14, 'contact': 10, 'phone': 13,
                       'note': 18, 'bal': 14, 'od': 14, 'ninv': 14, 'tip': 34},
                      'B4', TAB_GRAY, note_h=64, fmts={'open': MONEY, 'inv0': MONEY, 'term': GEN})
    for i, p in enumerate(SUPPLIERS):
        for k, v in zip(['name', 'inv_name', 'need', 'term', 'cat'], p):
            if v is not None:
                ws[f'{C[k]}{R0 + i}'] = v
    S = lambda sh, CC, k, R1: rng(sh, CC[k], R0, R1)
    cg = lambda k: S(CG, CGc, k, CG1)
    zc = lambda k: S(ZC, ZCc, k, ZC1)
    zj = lambda k: S(ZJ, ZJc, k, ZJ1)
    jx = lambda k: S(JX, FPc, k, JX1)
    for r in range(R0, GY1 + 1):
        n, i = f'{C["name"]}{r}', r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        le = lambda rg: f'{rg},"<="&截止'
        buy = f'SUMIFS({cg("amt_u")},{cg("sup_i")},{i},{le(cg("date_u"))})'
        fa = f'SUMIFS({zc("ap_u")},{zc("sup_i")},{i},{le(zc("bdate"))})'
        paid = f'SUMIFS({zj("paid")},{zj("sup_i")},{i},{le(zj("date_u"))})'
        due = (f'IF(EOMONTH(开账日-1,{c("term_u")})<=截止,N({c("open")}),0)+SUMIFS({cg("amt_u")},{cg("sup_i")},{i},{le(cg("due"))})'
               f'+SUMIFS({zc("ap_u")},{zc("sup_i")},{i},{le(zc("due"))})-{paid}')
        inv = f'SUMIFS({jx("total")},{jx("party_i")},{i},{jx("use")},1,{le(jx("date_u"))})'
        f = {
            'bal': f'=IF({n}="","",ROUND(N({c("open")})+{buy}+{fa}-{paid},2))',
            'od': f'=IF({n}="","",ROUND(MAX(0,{due}),2))',
            'ninv': (f'=IF({n}="","",ROUND(N({c("inv0")})+SUMIFS({cg("amt_u")},{cg("sup_i")},{i},{cg("need_u")},1,{le(cg("date_u"))})'
                     f'+IF({c("need_u")}=1,{fa},0)-{inv},2))'),
            'nm_u': f'=IF({n}="","",IF({tr(c("inv_name"))}="",{tr(n)},{tr(c("inv_name"))}))',
            'need_u': f'=IF({tr(c("need"))}="否",0,1)',
            'term_u': f'=IF(ISNUMBER({c("term")}),MAX(0,INT({c("term")})),默认账期)',
            'len': f'=LEN({tr(n)})',
            'cat_i': '=' + idx(c('cat'), '类别'),
        }
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${GY1}'
        ct_ = f'INDEX(类别类型码,MAX(1,{c("cat_i")}))'
        f['tip'] = codechain(_party_common(ws, C, r, n, '供应商') + [
            (f'AND({tr(c("cat"))}<>"",{c("cat_i")}=0)', '默认收支类别不在【基础资料】的收支类别表'),
            (f'AND({c("cat_i")}>0,{ct_}<>{CT["成本"]},{ct_}<>{CT["费用"]})', '默认收支类别要选成本、费用类的'),
            (f'AND({c("inv_name")}<>"",COUNTIF({rr("nm_u")},{esc(c("nm_u"))})>1)', '注意：开票名称跟别的供应商一样（发票只认第一个）'),
            (f'AND({c("inv_name")}="",LEN({tr(n)})<2)', '注意：名称只有一个字，发票的全称可能对错（填开票名称就不会）'),
        ], empty_if=f'{tr(n)}=""')
        put(ws, r, C, f, GY_HIDDEN, {'bal': MONEY, 'od': MONEY, 'ninv': MONEY, 'nm_u': None})
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{GY1}')
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{GY1}', warn=True)
    finish(ws, C, GY_HIDDEN, C['tip'], GY1, last)
    print_to_last(ws, [C['name']], C['len'], last, GY1)


# ===================================================================== 股东（合资各方）
def _gd(ws):
    C = GDc
    last = list_sheet(ws, GD_SPEC, C, GD_INPUT, GD_HIDDEN, GD1, f'{CO} · 股东（合资各方，最多 {NG} 个）',
                      '合资的每一方一行：持股比例（分红、报表本的应享利润按这个分，加起来要 100%）、认缴出资（章程上写的）、期初实缴（开账时已经投进来的）。'
                      '开账以后投进来的钱在【资金台帐】记「股东投入」并填股东；公司借给股东、股东借给公司或替公司垫钱记「股东借款往来」；'
                      '分红先在【利润分配】登记宣告（按持股比例自动分），付的时候资金台帐记「支付分红」。右边灰格算到截止日期（自动）。',
                      {'name': 16, 'pct': 11, 'sub': 14, 'paid0': 14, 'cur0': 16, 'div0': 15, 'contact': 10, 'phone': 13, 'note': 24,
                       'paid': 14, 'unpaid': 14, 'cur': 14, 'divp': 14, 'divd': 14, 'tip': 34},
                      'B4', TAB_GRAY, note_h=56, fmts={'pct': PCT2, 'sub': MONEY, 'paid0': MONEY, 'cur0': MONEY, 'div0': MONEY})
    for i, p in enumerate(PARTNERS):
        for k, v in zip(['name', 'pct', 'sub', 'note'], p):
            if v is not None:
                ws[f'{C[k]}{R0 + i}'] = v
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    fh = lambda k: rng(FH, FHc[k], R0, FH1)
    for r in range(R0, GD1 + 1):
        n, j = f'{C["name"]}{r}', r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        le = f'{zj("date_u")},"<="&截止'
        decl = f'SUMIFS({fh(SK[j - 1])},{fh("ok")},1,{fh("date_u")},"<="&截止)'
        f = {
            'paid': f'=IF({tr(n)}="","",ROUND(N({c("paid0")})+SUMIFS({zj("net")},{zj("ct")},{CT["股东投入"]},{zj("ptn_i")},{j},{le}),2))',
            'unpaid': f'=IF(OR({tr(n)}="",NOT(ISNUMBER({c("sub")}))),"",ROUND({c("sub")}-{c("paid")},2))',
            'cur': f'=IF({tr(n)}="","",ROUND(N({c("cur0")})-SUMIFS({zj("net")},{zj("ct")},{CT["股东往来"]},{zj("ptn_i")},{j},{le}),2))',
            'divp': (f'=IF({tr(n)}="","",ROUND(N({c("div0")})+{decl}+SUMIFS({zj("net")},{zj("ct")},{CT["支付分红"]},{zj("ptn_i")},{j},{le}),2))'),
            'divd': f'=IF({tr(n)}="","",ROUND({decl},2))',
            'pct_u': f'=IF({tr(n)}="",0,{pct(c("pct"))})',
            'last': f'=IF(AND({c("pct_u")}>0,COUNTIF(${C["pct_u"]}{r + 1}:${C["pct_u"]}${GD1 + 1},">0")=0),1,0)',
        }
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${GD1}'
        f['tip'] = codechain([
            (wild(n), WILD_MSG),
            (f'COUNTIF({rr("name")},{esc(tr(n))})>1', '股东名称重复'),
            (nonnum(c('pct')), '持股比例要填数字（40% 这样）'),
            (f'AND(ISNUMBER({c("pct")}),{c("pct")}>1)', '持股比例填 40% 这样（填了 40 先按 40% 算）'),
            (f'OR({nonnum(c("sub"))},{nonnum(c("paid0"))},{nonnum(c("cur0"))},{nonnum(c("div0"))})', '金额要填数字'),
            (f'{c("pct_u")}=0', '注意：持股比例没填（分红、应享利润没法按比例分）'),
            (f'ABS(SUM({rr("pct_u")})-1)>0.00005', '注意：持股比例加起来不是 100%'),
            (f'AND(ISNUMBER({c("sub")}),N({c("paid")})>{c("sub")}+0.005)', '注意：实缴比认缴还多'),
        ], empty_if=f'{tr(n)}=""')
        put(ws, r, C, f, GD_HIDDEN, {'paid': MONEY, 'unpaid': MONEY, 'cur': MONEY, 'divp': MONEY, 'divd': MONEY, 'pct_u': PCT2})
    finish(ws, C, GD_HIDDEN, C['tip'], GD1, last)
    total(ws, GD1 + 1, 'A', '合计')
    total(ws, GD1 + 1, 'B', f'=SUM({C["pct_u"]}{R0}:{C["pct_u"]}{GD1})', PCT2)
    for k in ('sub', 'paid0', 'cur0', 'div0', 'paid', 'unpaid', 'cur', 'divp', 'divd'):
        total(ws, GD1 + 1, C[k], f'=SUM({C[k]}{R0}:{C[k]}{GD1})', MONEY)
    print_to_last(ws, [C['name']], C['last'], last, GD1)


# ===================================================================== 员工
def _yg(ws):
    C = YGc
    last = list_sheet(ws, YG_SPEC, C, YG_INPUT, YG_HIDDEN, YG1, f'{CO} · 员工',
                      '一个员工一行：工资计入（生产＝破碎、筛分、铲车、电工等，算进加工成本；管理＝办公室、财务、管理人员，算管理费用；空着＝生产）、'
                      '月基本工资、每月的补贴、个人社保、公司社保（【工资表】自动带，哪个月不一样就在工资表直接改）。离职了改状态、填离职日期，不要删行。',
                      {'name': 10, 'post': 12, 'line': 11, 'state': 8, 'start': 12, 'end': 12, 'base': 12, 'allow': 11, 'soc_p': 11,
                       'soc_c': 11, 'phone': 13, 'note': 20, 'tip': 32},
                      'B4', TAB_GRAY, note_h=48,
                      fmts={'start': DATE, 'end': DATE, 'base': MONEY, 'allow': MONEY, 'soc_p': MONEY, 'soc_c': MONEY})
    for r in range(R0, YG1 + 1):
        n = f'{C["name"]}{r}'
        c = lambda k: f'{C[k]}{r}'
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${YG1}'
        ln = tr(c('line'))
        f = {
            'line_i': f'=IF({ln}="管理",2,1)',
            'tip': codechain([
                (wild(n), WILD_MSG),
                (f'COUNTIF({rr("name")},{esc(tr(n))})>1', '姓名重复（只认第一个；同名的加字区分）'),
                (f'AND({ln}<>"",{ln}<>"生产",{ln}<>"管理")', '工资计入只填 生产 或 管理'),
                (f'OR({nonnum(c("base"))},{nonnum(c("allow"))},{nonnum(c("soc_p"))},{nonnum(c("soc_c"))})', '金额要填数字'),
                (f'OR({optdate(c("start"))},{optdate(c("end"))})', '入职、离职日期要填日期'),
                (f'AND({tr(c("state"))}<>"",{tr(c("state"))}<>"在职",{tr(c("state"))}<>"离职")', '注意：状态填 在职 或 离职'),
                (f'AND(ISNUMBER({c("end")}),{tr(c("state"))}<>"离职")', '注意：填了离职日期，状态还不是离职'),
            ], empty_if=f'{tr(n)}=""'),
        }
        put(ws, r, C, f, YG_HIDDEN)
    dv(ws, ','.join(LINES), f'{C["line"]}{R0}:{C["line"]}{YG1}')
    dv(ws, '在职,离职', f'{C["state"]}{R0}:{C["state"]}{YG1}')
    finish(ws, C, YG_HIDDEN, C['tip'], YG1, last)
    print_to_last(ws, [C['name']], C['line_i'], last, YG1)


# ===================================================================== 加工单价
def _dj(ws):
    C = DJc
    last = list_sheet(ws, DJ_SPEC, C, DJ_INPUT, DJ_HIDDEN, DJ1, f'{CO} · 加工单价（客户＋计价对象＋起用日期）',
                      '加工费的单价表（元/吨，含税）：一个价一行。计价对象：「原石投料」＝按投料吨数收，「成品（全部规格）」＝按产量合计收（不分规格），'
                      '或者选某个产品＝这个产品按它的产量收（每个规格的价不一样就每个都登）。客户空着＝所有客户都用这个价；某个客户另外谈了价，'
                      '登上这个客户的价，从起用日期起这个客户就只用他自己的价（他要用的计价对象都要登）。改价：新登一行、填新的起用日期，'
                      '起用日期以后的生产日报按新价算，以前的不变。同一个客户只用一种计价方式（投料、成品合计、按产品三选一），不然同一批料会算几次钱。',
                      {'date': 16, 'cus': 16, 'obj': 18, 'price': 14, 'note': 30, 'tip': 40},
                      'A4', TAB_BLUE, note_h=64, fmts={'date': DATE_CN, 'price': '#,##0.00##'})
    for r in range(R0, DJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'cus_i': f'=IF({tr(c("cus"))}="",0,IFERROR(MATCH({esc(tr(c("cus")))},客户,0),-1))',
            'obj_i': f'=IF({tr(c("obj"))}="",0,IFERROR(MATCH({esc(tr(c("obj")))},计价对象表,0),0))',
            'ok': f'=IF(AND({c("date_u")}>0,{c("cus_i")}>=0,{c("obj_i")}>0,ISNUMBER({c("price")}),N({c("price")})>=0),1,0)',
            'key': f'=IF({c("ok")}=1,({c("cus_i")}*100+{c("obj_i")})*100000+{c("date_u")},"")',
            'first': f'=IF({c("key")}="",0,IF(MATCH({c("key")},${C["key"]}${R0}:${C["key"]}${DJ1},0)={i},1,0))',
        }
        ci_, oi_ = c('cus_i'), c('obj_i')
        both = (f'IF({oi_}=2,COUNTIFS(${C["cus_i"]}${R0}:${C["cus_i"]}${DJ1},{ci_},${C["obj_i"]}${R0}:${C["obj_i"]}${DJ1},">=3",'
                f'${C["ok"]}${R0}:${C["ok"]}${DJ1},1)>0,IF({oi_}>=3,COUNTIFS(${C["cus_i"]}${R0}:${C["cus_i"]}${DJ1},{ci_},'
                f'${C["obj_i"]}${R0}:${C["obj_i"]}${DJ1},2,${C["ok"]}${R0}:${C["ok"]}${DJ1},1)>0,FALSE))')
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填起用日期') + [
            (f'{tr(c("obj"))}=""', '计价对象没选（原石投料、成品（全部规格），或者产品名）'),
            (f'{oi_}=0', '计价对象不在清单（产品名要跟【基础资料】的一样）'),
            (f'{ci_}<0', '客户不在【客户】表'),
            (nonnum(c('price')), '单价要填数字'),
            (f'NOT(ISNUMBER({c("price")}))', '没填单价'),
            (f'AND({c("ok")}=1,{c("first")}=0)', '同一个客户、计价对象、起用日期上面已经有了（只认上面那行）'),
            (f'N({c("price")})<0', '单价不能是负数（这一行不算）'),
            (f'AND({c("ok")}=1,{both})', '注意：这个客户「成品（全部规格）」和单个产品都设了单价，产量会算两次钱'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("cus"))}="",{tr(c("obj"))}="",{tr(c("price"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, DJ_HIDDEN, {'date_u': DATE, 'key': '0'})
    finish(ws, C, DJ_HIDDEN, C['tip'], DJ1, last)
    print_to_last(ws, [C['date'], C['obj'], C['price']], C['err'], last, DJ1)
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{DJ1}', warn=True)
    dv(ws, '=L_计价', f'{C["obj"]}{R0}:{C["obj"]}{DJ1}', warn=True, msg='计价对象要选清单里的（产品名在【基础资料】改）')


# ===================================================================== 生产日报（一天一个客户一行）
def price_formula(s, q, ok, ci, du, own):
    """the 单价 of 计价对象 slot s for this row, in force on the row's date: from the customer's own prices when the customer has
    any price of his own in force (own = 1), else from the all-customer prices; -1 = no price (a number, not "": the report book
    reads these through the external link, where LibreOffice takes an empty string for 0 in COUNTIFS / MINIFS criteria)"""
    tc = f'({own}*{ci}*100+{s})*100000'
    m = f'_xlfn.MAXIFS(单价键,单价键,"<="&({tc}+{du}),单价键,">"&{tc})'
    return f'=IF(OR({ok}=0,N({q})=0),-1,IFERROR(INDEX(单价表价,MATCH({m},单价键,0)),-1))'


def _sc(ws):
    C = SCc
    hd = {q: f'=IF({tr(q_(JC) + "$" + PRc["name"] + "$" + str(PR0 + k))}="","产品{k + 1}（没名字）",'
             f'{tr(q_(JC) + "$" + PRc["name"] + "$" + str(PR0 + k))})&CHAR(10)&"（吨）"' for k, q in enumerate(QK)}
    last = list_sheet(ws, SC_SPEC, C, SC_INPUT, SC_HIDDEN, SC1, f'{CO} · 生产日报（一天一个客户一行）',
                      '每天记一行（同一天加工几家的料，每家一行）：日期、客户（空着＝【客户】表第一个）、原石进场（今天客户拉来的原石）、投料（今天上料加工的原石）、'
                      '各个产品的产量（标题是【基础资料】的产品名）、运行小时、停机小时和原因、用电、柴油（电表、油表的数；同一天几行的填在其中一行就行）。'
                      '原石是客户的，不算我们的库存，只记吨数对账（客户表右边有原石结存）。加工费（淡绿）按【加工单价】自动算：投料吨数×原石投料单价＋'
                      '产量合计×成品单价＋各产品产量×各自的单价（客户有自己的价就用他自己的，按日期取当时的价），跟客户对账以后不一样可以直接改填。'
                      '不要在中间插行，在下面空行接着填。',
                      {'date': 16, 'cus': 13, 'recv': 10, 'feed': 10, **{q: 10 for q in QK}, 'qsum': 11, 'yld': 8, 'hours': 7,
                       'down': 7, 'reason': 12, 'kwh': 10, 'oil': 9, 'fee': 13, 'note': 16, 'tip': 40},
                      'C4', TAB_BLUE, note_h=92, hdr_h=64,
                      fmts={'date': DATE_CN, 'recv': TON, 'feed': TON, **{q: TON for q in QK}, 'hours': QTY, 'down': QTY, 'kwh': QTY,
                            'oil': QTY})
    for q, f in hd.items():
        ws[f'{C[q]}3'] = f
    first_q, last_q = C[QK[0]], C[QK[-1]]
    pc = [C[f'p{s}'] for s in range(1, SLOTS + 1)]
    for r in range(R0, SC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        qs = f'{first_q}{r}:{last_q}{r}'
        auto(ws, r, C['qsum'], f'=IF(COUNT({qs})=0,"",SUM({qs}))', TON)
        auto(ws, r, C['yld'], f'=IF(AND(N({c("feed")})>0,N({c("qsum")})>0),{c("qsum")}/{c("feed")},"")', PCT1)
        calc_cell(ws, r, C['fee'], f'=IF(AND(N({c("feed")})=0,N({c("qsum")})=0),"",{c("fee_c")})', MONEY0)
        ok, ci, du = c('ok'), c('cus_i'), c('date_u')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'cus_i': '=' + pidx(c('cus'), '客户', first_if_blank=True),
            'ok': f'=IF(AND({du}>=开账日,{ci}>0),1,0)',
            'own': f'=IF({ok}=0,0,IF(COUNTIFS(单价客户,{ci},单价日期,"<="&{du},单价有效,1)>0,1,0))',
        }
        for s in range(1, SLOTS + 1):
            f[f'p{s}'] = price_formula(s, c(slot_qty(s)), ok, ci, du, c('own'))
        terms = '+'.join(f'N({c(slot_qty(s))})*MAX(0,{c(f"p{s}")})' for s in range(1, SLOTS + 1))
        prod_miss = '+'.join(f'IF(AND(N({c(QK[k])})<>0,{pc[k + 2]}{r}<0),1,0)' for k in range(NP))
        f.update({
            'fee_c': f'=IF({ok}=0,0,{terms})',
            'fee_u': f'=IF({ok}=0,0,IF(ISNUMBER({c("fee")}),{c("fee")},0))',
            'diff': f'=IF({ok}=0,0,{c("fee_u")}-{c("fee_c")})',
            'np': (f'=IF({ok}=0,0,IF(AND(COUNTIF({pc[0]}{r}:{pc[-1]}{r},">=0")=0,N({c("feed")})+N({c("qsum")})<>0),1,'
                   f'IF(OR({pc[0]}{r}>=0,{pc[1]}{r}>=0),0,{prod_miss})))'),
            'due': f'=IF({ok}=0,0,EOMONTH({du},INDEX(客户账期,{ci})))',
            'need_u': f'=IF({ci}=0,0,INDEX(客户要票,{ci}))',
        })
        noname = ','.join(f'AND(N({c(QK[k])})<>0,{tr(q_(JC) + "$" + PRc["name"] + "$" + str(PR0 + k))}="")' for k in range(NP))
        kinds = f'(({pc[0]}{r}>=0)+({pc[1]}{r}>=0)+(COUNTIF({pc[2]}{r}:{pc[-1]}{r},">=0")>0))'
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算：开账时客户欠的加工费填在【客户】的期初应收）') + [
            (f'AND({tr(c("cus"))}<>"",{ci}=0)', '客户不在【客户】表（这一行没算）'),
            (f'{ci}=0', '客户空着要【客户】表第一行有客户'),
            ('OR(' + ','.join(nonnum(c(k)) for k in SC_NUM) + ')', '吨数、小时、用电、柴油要填数字'),
            (nonnum(c('fee')), '加工费要填数字'),
            (f'OR({noname})', '产量填在没有名字的产品栏（先到【基础资料】给这个产品起名字）'),
            (f'{c("np")}>0', '注意：有吨数没有单价（【加工单价】没设，这部分没算加工费）'),
            (f'{kinds}>=2', '注意：投料、成品合计、单个产品的单价设了两种以上（同一批料算了几次钱）'),
            (f'ABS({c("diff")})>0.005', '注意：加工费≠按单价算的（手改过的）'),
            (f'AND(N({c("feed")})>0,N({c("qsum")})>N({c("feed")})+0.005)', '注意：产量合计比投料还多'),
            (f'AND(N({c("qsum")})>0,N({c("feed")})=0)', '注意：有产量没填投料'),
            (f'N({c("hours")})+N({c("down")})>24', '注意：运行小时＋停机小时超过 24'),
        ], empty_if=(f'AND(COUNTA({c("date")}:{c("feed")})=0,COUNTA({qs})=0,COUNTA({c("hours")}:{c("oil")})=0,{tr(c("note"))}="")'))
        f['err'] = err_flag(c('tip'))
        fm = {f'p{s}': '#,##0.00##' for s in range(1, SLOTS + 1)}
        fm.update({'date_u': DATE, 'fee_c': MONEY, 'fee_u': MONEY, 'diff': MONEY, 'due': DATE})
        put(ws, r, C, f, SC_HIDDEN, fm)
    finish(ws, C, SC_HIDDEN, C['tip'], SC1, last)
    print_to_last(ws, [C['date'], C['feed'], first_q], C['err'], last, SC1)
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{SC1}', warn=True)


def q_(sheet):
    return q(sheet)


# ===================================================================== 资金台帐
def _zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。'
                      '收客户的钱填「客户」，付供应商的钱填「供应商」，股东的钱填「股东」；收支类别（淡绿）自动带：填了客户＝收加工费、填了供应商＝付供应商款、'
                      '填了对方账户＝内部转账、股东投进来的＝股东投入，别的（电费、柴油、工资、税费、借款……）从下拉选。'
                      '客户退款记支出、供应商退款记收入，照样填客户、供应商。账户之间倒钱：转出的账户记一行支出，「对方账户」选转进去的账户，不用记两行。'
                      '不要在中间插行，在下面空行接着填。',
                      {'date': 16, 'acct': 13, 'memo': 24, 'inc': 13, 'out': 13, 'bal': 14, 'cus': 13, 'sup': 13, 'ptn': 10, 'cat': 13,
                       'peer': 12, 'note': 16, 'tip': 40},
                      'D4', TAB_BLUE, note_h=92, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY})
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        g, h, p_, j = tr(c('cus')), tr(c('sup')), tr(c('ptn')), tr(c('peer'))
        calc_cell(ws, r, C['cat'], (f'=IF({j}<>"",INDEX(默认类别,{CT["内部转账"]}),IF({g}<>"",INDEX(默认类别,{CT["收客户款"]}),'
                                    f'IF({h}<>"",INDEX(默认类别,{CT["付供应商款"]}),IF(AND({p_}<>"",N({c("inc")})>0),'
                                    f'INDEX(默认类别,{CT["股东投入"]}),""))))'), GEN)
        ct = c('ct')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acct_i': '=' + pidx(c('acct'), '账户', first_if_blank=True),
            'cus_i': '=' + idx(c('cus'), '客户'),
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'ptn_i': '=' + idx(c('ptn'), '股东'),
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'pl': f'=IF({c("cat_i")}=0,0,INDEX(类别归属码,{c("cat_i")}))',
            'pm': '=' + idx(c('peer'), '账户'),
            'peer_i': f'=IF(AND({ct}={CT["内部转账"]},{c("pm")}>0,{c("pm")}<>{c("acct_i")}),{c("pm")},0)',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("acct_i")}>0,OR(N({c("inc")})<>0,N({c("out")})<>0)),1,0)',
            'net': f'=IF({c("ok")}=1,N({c("inc")})-N({c("out")}),0)',
            'recv': f'=IF(AND({ct}={CT["收客户款"]},{c("cus_i")}>0),{c("net")},0)',
            'paid': f'=IF(AND({ct}={CT["付供应商款"]},{c("sup_i")}>0),-{c("net")},0)',
            'tbd': (f'=IF(OR({ct}=0,AND({ct}={CT["收客户款"]},{c("cus_i")}=0),AND({ct}={CT["付供应商款"]},{c("sup_i")}=0),'
                    f'AND(OR({ct}={CT["股东投入"]},{ct}={CT["支付分红"]},{ct}={CT["股东往来"]}),{c("ptn_i")}=0),'
                    f'AND({ct}={CT["内部转账"]},{c("peer_i")}=0)),{c("net")},0)'),
        }
        is_ptn = f'OR({ct}={CT["股东投入"]},{ct}={CT["支付分红"]},{ct}={CT["股东往来"]})'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acct_i")}=0)', '账户不在【基础资料】的账户表'),
            (f'{c("acct_i")}=0', '【基础资料】还没有账户'),
            (f'OR({nonnum(c("inc"))},{nonnum(c("out"))})', '收入、支出要填数字'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({j}<>"",{c("pm")}=0)', '对方账户不在【基础资料】的账户表'),
            (f'AND({j}<>"",{c("pm")}={c("acct_i")})', '对方账户跟本账户一样'),
            (f'{tr(c("cat"))}=""', '收支类别没选（电费、柴油、工资、税费……从下拉选）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】的收支类别表'),
            (f'{ct}=0', '这个收支类别没设类型（到【基础资料】选类型；先算在待查）'),
            (f'AND({ct}={CT["内部转账"]},{j}="")', '内部转账要选对方账户'),
            (f'AND({j}<>"",{ct}<>{CT["内部转账"]})', '填了对方账户的，收支类别要选内部转账'),
            (f'AND({ct}={CT["内部转账"]},OR({g}<>"",{h}<>"",{p_}<>""))', '内部转账不要填客户、供应商、股东'),
            (f'({g}<>"")+({h}<>"")+({p_}<>"")>1', '客户、供应商、股东只填一个'),
            (f'AND({ct}={CT["收客户款"]},{g}="")', '收客户款要填客户'),
            (f'AND({ct}={CT["付供应商款"]},{h}="")', '付供应商款要填供应商'),
            (f'AND({is_ptn},{p_}="")', '股东投入、支付分红、股东往来要填股东'),
            (f'AND({g}<>"",{c("cus_i")}=0)', '客户不在【客户】表（应收没有冲）'),
            (f'AND({h}<>"",{c("sup_i")}=0)', '供应商不在【供应商】表（应付没有冲）'),
            (f'AND({p_}<>"",{c("ptn_i")}=0)', '股东不在【股东】表'),
            (f'AND({g}<>"",{ct}<>{CT["收客户款"]})', '填了客户，收支类别要选收客户款类的（这一行没冲应收）'),
            (f'AND({h}<>"",{ct}<>{CT["付供应商款"]})', '填了供应商，收支类别要选付供应商款类的（这一行没冲应付）'),
            (f'AND({p_}<>"",NOT({is_ptn}))', '填了股东，收支类别要选股东投入、支付分红或股东往来'),
            (f'AND(OR({ct}={CT["成本"]},{ct}={CT["费用"]}),N({c("inc")})>0)', '注意：成本、费用记在收入栏（退回来的，冲减）'),
            (f'AND({ct}={CT["其他收入"]},N({c("out")})>0)', '注意：其他收入记在支出栏（冲减收入）'),
            (f'AND({ct}={CT["股东投入"]},N({c("out")})>0)', '注意：股东投入记在支出栏（减少实缴）'),
            (f'AND({ct}={CT["发工资"]},N({c("inc")})>0)', '注意：发工资记在收入栏'),
        ], empty_if=(f'AND({c("date")}="",{tr(c("acct"))}="",{c("memo")}="",N({c("inc")})=0,N({c("out")})=0,{g}="",{h}="",{p_}="",{j}="",'
                     f'{tr(c("inc"))}="",{tr(c("out"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'recv': MONEY, 'paid': MONEY, 'tbd': MONEY})
        a = c('acct_i')
        auto(ws, r, C['bal'], (f'=IF({c("ok")}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acct_i"]}${R0}:'
                               f'{C["acct_i"]}{r},{a})-SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["peer_i"]}${R0}:{C["peer_i"]}{r},{a}),2))'), MONEY)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{ZJ1}', warn=True)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{ZJ1}', warn=True)
    dv(ws, '=L_股东', f'{C["ptn"]}{R0}:{C["ptn"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 采购费用登记
def _cg(ws):
    C = CGc
    last = list_sheet(ws, CG_SPEC, C, CG_INPUT, CG_HIDDEN, CG1, f'{CO} · 采购费用登记（赊的：电费、柴油、配件、维修……）',
                      '供应商送了货、开了账单、钱还没付的登在这里（记欠供应商的）：日期、供应商、收支类别（淡绿＝供应商的默认类别，可以改）、品名、'
                      '数量、单价、金额（淡绿＝数量×单价，可以直接改填）。付钱的时候在【资金台帐】选「付供应商款」，不要再登一次费用。'
                      '当场付了现金的不用登这里，直接记资金台帐（选电费、柴油……）。退货、折让填负数。'
                      '柴油、配件买了先算成本；月底还有没用完的，在【月末库存】登金额，成本就按用掉的算。买设备登【固定资产】。',
                      {'date': 16, 'sup': 14, 'cat': 12, 'item': 20, 'qty': 9, 'unit': 6, 'price': 9, 'amt': 13, 'need': 8, 'note': 16,
                       'tip': 40},
                      'C4', TAB_BLUE, note_h=64, fmts={'date': DATE_CN, 'qty': GEN, 'price': GEN})
    for r in range(R0, CG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        si = c('sup_i')
        calc_cell(ws, r, C['cat'], f'=IF({si}=0,"",INDEX(供应商默认类别,{si})&"")', GEN)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY0)
        ct = c('ct')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'pl': f'=IF(OR({ct}={CT["成本"]},{ct}={CT["费用"]}),INDEX(类别归属码,{c("cat_i")}),0)',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{si}>0,ISNUMBER({c("amt")})),1,0)',
            'amt_u': f'=IF({c("ok")}=1,{c("amt")},0)',
            'tbd': f'=IF(AND({c("ok")}=1,{c("pl")}=0),{c("amt")},0)',
            'need_u': f'=IF({si}=0,0,IF({tr(c("need"))}="否",0,IF({tr(c("need"))}="是",1,INDEX(供应商要票,{si}))))',
            'due': f'=IF({c("ok")}=0,0,EOMONTH({c("date_u")},INDEX(供应商账期,{si})))',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账时欠的填在【供应商】期初应付）') + [
            (f'{tr(c("sup"))}=""', '没填供应商'),
            (f'{si}=0', '供应商不在【供应商】表（这一行没算）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（电费、柴油、易损件……；先算在待查）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】的收支类别表（先算在待查）'),
            (f'{c("pl")}=0', '这里只登成本、费用类的（买设备登【固定资产】；先算在待查）'),
            (f'OR({nonnum(c("qty"))},{nonnum(c("price"))})', '数量、单价要填数字'),
            (nonnum(c('amt')), '金额要填数字'),
            (f'NOT(ISNUMBER({c("amt")}))', '没有金额（填数量、单价，或者直接填金额）'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
            (f'AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")}),ABS(N({c("amt")})-ROUND({c("qty")}*{c("price")},2))>0.005)',
             '注意：金额≠数量×单价（手改过的）'),
            (f'{tr(c("item"))}=""', '注意：没填品名'),
        ], empty_if=(f'AND({c("date")}="",{tr(c("sup"))}="",{tr(c("item"))}="",{tr(c("qty"))}="",{tr(c("price"))}="",'
                     f'NOT(ISNUMBER({c("amt")})),{tr(c("note"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, CG_HIDDEN, {'date_u': DATE, 'amt_u': MONEY, 'tbd': MONEY, 'due': DATE})
    finish(ws, C, CG_HIDDEN, C['tip'], CG1, last)
    print_to_last(ws, [C['date'], C['sup'], C['item']], C['err'], last, CG1)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{CG1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{CG1}', warn=True)
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{CG1}')


# ===================================================================== 收入调整
def _tz(ws):
    C = TZc
    last = list_sheet(ws, TZ_SPEC, C, TZ_INPUT, TZ_HIDDEN, TZ1, f'{CO} · 收入调整（客户扣款、折让、结算差额、补收、坏账核销）',
                      '跟客户对账以后加工费要多算或少算的、又不是哪一天的生产日报的，在这里登一行：日期、客户、金额（正数＝多收，负数＝少收：'
                      '例如客户扣了 500 填 -500）、类型。扣款、折让、结算差额、补收算进加工收入；坏账核销（收不回来了，填负数）算营业外支出，'
                      '不减要开的发票。',
                      {'date': 16, 'cus': 14, 'amt': 14, 'kind': 10, 'note': 30, 'tip': 40},
                      'C4', TAB_BLUE, note_h=48, fmts={'date': DATE_CN, 'amt': MONEY})
    for r in range(R0, TZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ci = c('cus_i')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'cus_i': '=' + idx(c('cus'), '客户'),
            'ok': f'=IF(AND({c("date_u")}>=开账日,{ci}>0,ISNUMBER({c("amt")})),1,0)',
            'amt_u': f'=IF({c("ok")}=1,{c("amt")},0)',
            'bad': f'=IF({tr(c("kind"))}="坏账核销",1,0)',
            'due': f'=IF({c("ok")}=0,0,EOMONTH({c("date_u")},INDEX(客户账期,{ci})))',
            'need_u': f'=IF({ci}=0,0,INDEX(客户要票,{ci}))',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算）') + [
            (f'{tr(c("cus"))}=""', '没填客户'),
            (f'{ci}=0', '客户不在【客户】表（这一行没算）'),
            (nonnum(c('amt')), '金额要填数字'),
            (f'NOT(ISNUMBER({c("amt")}))', '没填金额'),
            (f'AND({tr(c("kind"))}<>"",ISNA(MATCH({tr(c("kind"))},{arr(ADJ_KINDS)},0)))', '注意：类型不是常用的那几种（按加工收入调整算）'),
            (f'AND({c("bad")}=1,N({c("amt")})>0)', '注意：坏账核销一般填负数（少收）'),
        ], empty_if=f'AND({c("date")}="",{tr(c("cus"))}="",{tr(c("amt"))}="",{tr(c("kind"))}="",{tr(c("note"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, TZ_HIDDEN, {'date_u': DATE, 'amt_u': MONEY, 'due': DATE})
    finish(ws, C, TZ_HIDDEN, C['tip'], TZ1, last)
    print_to_last(ws, [C['date'], C['cus'], C['amt']], C['err'], last, TZ1)
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{TZ1}', warn=True)
    dv(ws, ','.join(ADJ_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{TZ1}', stop=False)


# ===================================================================== 工资表
def _gz(ws):
    C = GZc
    last = list_sheet(ws, GZ_SPEC, C, GZ_INPUT + GZ_CALC, GZ_HIDDEN, GZ1, f'{CO} · 工资表（一个人一个月一行）',
                      '每个月每个人一行：工资月份（填那个月任何一天）、姓名；工资计入、基本工资、补贴、个人社保、公司社保（淡绿）自动带【员工】的，'
                      '这个月不一样就直接改。应发＝基本工资＋计件／加班＋补贴－扣款，实发＝应发－个人社保－个税。月底记欠员工的实发工资'
                      '（发的时候在【资金台帐】选「发工资」），扣下来的社保、个税和公司交的社保记代扣代缴（交的时候选「缴社保个税」）；'
                      '应发＋公司社保按「工资计入」算加工成本（生产）或管理费用（管理）。',
                      {'month': 11, 'emp': 9, 'line': 8, 'days': 7, 'base': 11, 'ot': 11, 'allow': 10, 'ded': 10, 'gross': 12, 'soc_p': 10,
                       'tax': 9, 'net': 12, 'soc_c': 10, 'note': 18, 'tip': 34},
                      'C4', TAB_GREEN, note_h=64, hdr_h=48,
                      fmts={'month': MONTH_CN, 'days': QTY, 'ot': MONEY, 'ded': MONEY, 'tax': MONEY})
    for r in range(R0, GZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        ei = c('emp_i')
        dflt = lambda name: f'=IF({ei}=0,"",IF(N(INDEX({name},{ei}))=0,"",INDEX({name},{ei})))'
        calc_cell(ws, r, C['line'], f'=IF({ei}=0,"",IF(INDEX(员工计入码,{ei})=2,"管理","生产"))', GEN)
        for k, name in (('base', '员工基本工资'), ('allow', '员工补贴'), ('soc_p', '员工个人社保'), ('soc_c', '员工公司社保')):
            calc_cell(ws, r, C[k], dflt(name), MONEY)
        above = (f'COUNTIFS(${C["emp_i"]}${R0}:{C["emp_i"]}{r - 1},{ei},${C["mu"]}${R0}:{C["mu"]}{r - 1},{c("mu")})=0' if r > R0 else 'TRUE')
        money = ['days', 'base', 'ot', 'allow', 'ded', 'soc_p', 'tax', 'soc_c']
        ln = tr(c('line'))
        auto(ws, r, C['gross'], f'=IF({ei}=0,"",ROUND(N({c("base")})+N({c("ot")})+N({c("allow")})-N({c("ded")}),2))', MONEY)
        auto(ws, r, C['net'], f'=IF({ei}=0,"",ROUND(N({c("gross")})-N({c("soc_p")})-N({c("tax")}),2))', MONEY)
        f = {
            'mu': f'=IF(ISNUMBER({c("month")}),EOMONTH({c("month")},0),0)',
            'emp_i': '=' + idx(c('emp'), '员工'),
            'line_i': f'=IF({ln}="管理",2,1)',
            'ok': f'=IF(AND({c("mu")}>=开账日,{ei}>0,{above}),1,0)',
            'cost': f'=IF({c("ok")}=1,ROUND(N({c("gross")})+N({c("soc_c")}),2),0)',
            'wh': f'=IF({c("ok")}=1,ROUND({c("cost")}-N({c("net")}),2),0)',
        }
        leave = f'INDEX(员工离职,MAX(1,{ei}))'
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({c("month")}))', '工资月份没填或不是日期（填那个月任何一天）'),
            (f'{c("mu")}<开账日', '（开账以前月份的不算：开账时还欠的工资填在【基础资料】期初应付职工薪酬）'),
            (f'{tr(c("emp"))}=""', '缺姓名'),
            (f'{ei}=0', '姓名不在【员工】表'),
            (f'NOT({above})', '这个人这个月上面已经有一行（只算上面那行）'),
            ('OR(' + ','.join(nonnum(c(k)) for k in money) + ')', '金额、天数要填数字'),
            (f'AND({ln}<>"",{ln}<>"生产",{ln}<>"管理")', '工资计入只填 生产 或 管理（现在按生产算）'),
            (f'N({c("net")})<0', '注意：实发是负数'),
            (f'AND({ei}>0,ISNUMBER({leave}),{c("mu")}>EOMONTH(N({leave}),0))', '注意：员工表上他已经离职了'),
        ], empty_if=f'AND({c("month")}="",{tr(c("emp"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, GZ_HIDDEN, {'mu': DATE, 'cost': MONEY, 'wh': MONEY})
    finish(ws, C, GZ_HIDDEN, C['tip'], GZ1, last)
    print_to_last(ws, [C['month'], C['emp']], C['err'], last, GZ1)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{GZ1}', warn=True)
    dv(ws, ','.join(LINES), f'{C["line"]}{R0}:{C["line"]}{GZ1}')


# ===================================================================== 固定资产
def fa_acc(c, t):
    return acc_after(t, f'N({c("md")})', c('f'), c('nm'), c('rem'), c('E'))


def _zc(ws):
    C = ZCc
    last = list_sheet(ws, ZC_SPEC, C, ZC_INPUT, ZC_HIDDEN, ZC1, f'{CO} · 固定资产（破碎机、筛分机、装载机、输送机……一台一行）',
                      '一台设备一行：名称、类别、购置日期、原值（含税）、残值率和折旧年限（淡绿＝【基础资料】的默认，可以改）。折旧按月直线法：'
                      '买的下个月开始提，每月＝(原值－残值)÷(年限×12)，提满为止（最后一个月提尾数）；卖掉、报废的那个月照提，下个月起不提。'
                      '折旧计入：生产设备＝加工成本，办公设备、管理用车选管理＝管理费用。开账以前买的照样登：开账前已提折旧不填就按月数自动算。'
                      '开账以后买的、钱还欠着的填供应商（记欠他的，付的时候资金台帐选「付供应商款」）；没填供应商的，付钱时资金台帐选「买卖设备」。'
                      '卖掉、报废：填处置日期、处置价款（收到的钱资金台帐记「买卖设备」），利润表自动算处置损益。',
                      {'no': 9, 'name': 16, 'cat': 10, 'bdate': 16, 'cost': 13, 'salv': 8, 'years': 9, 'line': 9, 'pre': 13, 'sup': 13,
                       'ddate': 16, 'dprice': 12, 'note': 16, 'md': 11, 'acc': 13, 'nbv': 13, 'state': 8, 'tip': 40},
                      'C4', TAB_ORANGE, note_h=92, hdr_h=48,
                      fmts={'bdate': DATE_CN, 'cost': MONEY, 'pre': MONEY, 'ddate': DATE_CN, 'dprice': MONEY, 'no': '@'})
    for r in range(R0, ZC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        nme = tr(c('name'))
        calc_cell(ws, r, C['salv'], f'=IF({nme}="","",默认残值率)', PCT1)
        calc_cell(ws, r, C['years'], f'=IF({nme}="","",默认年限)', GEN)
        ok, b, dd = c('ok'), c('b'), c('dd')
        bd = f'N({c("bdate")})'
        dmi = f'IF({dd}=0,{FAR},YEAR({dd})*12+MONTH({dd}))'
        f = {
            'b': f'=IF(ISNUMBER({c("bdate")}),YEAR({c("bdate")})*12+MONTH({c("bdate")}),0)',
            'dd': f'=IF(ISNUMBER({c("ddate")}),INT({c("ddate")}),0)',
            'ok': (f'=IF(AND({nme}<>"",{b}>0,ISNUMBER({c("cost")}),N({c("cost")})>0,ISNUMBER({c("years")}),N({c("years")})>0,'
                   f'OR({dd}=0,{dd}>=开账日),OR({dd}=0,{dd}>={bd})),1,0)'),
            'capv': f'=IF({ok}=0,0,MAX(0,{c("cost")}-ROUND({c("cost")}*{pct(c("salv"))},2)))',
            'pre_u': (f'=IF(OR({ok}=0,{bd}>=开账日),0,IF(ISNUMBER({c("pre")}),MIN({c("capv")},{c("pre")}),'
                      f'MIN({c("capv")},N({c("md")})*MAX(0,开账月序-({b}+1)))))'),
            'rem': f'=IF({ok}=0,0,MAX(0,{c("capv")}-{c("pre_u")}))',
            'f': f'=IF({ok}=0,0,MAX({b}+1,开账月序))',
            'nm': f'=IF(OR({ok}=0,N({c("md")})<=0),0,MAX(0,ROUNDUP(ROUND({c("rem")}/{c("md")},6),0)))',
            'E': f'=IF({ok}=0,0,MIN({c("f")}+{c("nm")}-1,{dmi}))',
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'line_i': f'=IF({tr(c("line"))}="管理",2,1)',
            'ap_u': f'=IF(AND({ok}=1,{bd}>=开账日,{c("sup_i")}>0),{c("cost")},0)',
            'eq_u': f'=IF(AND({ok}=1,{bd}>=开账日,{c("sup_i")}=0),{c("cost")},0)',
            'dp_u': f'=IF(AND({ok}=1,{dd}>0),N({c("dprice")}),0)',
            'dg': f'=IF(AND({ok}=1,{dd}>0),ROUND(N({c("dprice")})-({c("cost")}-{c("pre_u")}-{fa_acc(c, dmi)}),2),0)',
            'due': f'=IF({c("ap_u")}=0,0,EOMONTH({c("bdate")},INDEX(供应商账期,{c("sup_i")})))',
            'cost_u': f'=IF({ok}=1,{c("cost")},0)',
            'md': f'=IF({ok}=0,"",ROUND({c("capv")}/({c("years")}*12),2))',
            'acc': f'=IF(OR({ok}=0,{bd}>截止),"",ROUND({c("pre_u")}+{fa_acc(c, "截止月序")},2))',
            'nbv': f'=IF({c("acc")}="","",IF(AND({dd}>0,{dd}<=截止),0,ROUND({c("cost")}-{c("acc")},2)))',
            'state': (f'=IF({ok}=0,"",IF({bd}>截止,"还没买",IF(AND({dd}>0,{dd}<=截止),"已处置",IF(N({c("acc")})>={c("capv")}-0.005,'
                      f'"已提足","在用"))))'),
        }
        sv, yr, ln = c('salv'), c('years'), tr(c('line'))
        f['tip'] = codechain([
            (f'{nme}=""', '没填名称'),
            (f'AND({tr(c("bdate"))}<>"",{b}=0)', '购置日期不对（要填真的日期）'),
            (f'{b}=0', '没填购置日期'),
            (nonnum(c('cost')), '原值要填数字'),
            (f'N({c("cost")})<=0', '没填原值'),
            (f'OR({nonnum(sv)},AND(ISNUMBER({sv}),OR({sv}<0,{sv}>=1)))', '残值率填 5% 这样'),
            (f'OR(NOT(ISNUMBER({yr})),N({yr})<=0)', '折旧年限填年数（例如 5）'),
            (nonnum(c('pre')), '开账前已提要填数字'),
            (f'AND(ISNUMBER({c("pre")}),{bd}>=开账日)', '开账以后买的，开账前已提不用填'),
            (f'AND(ISNUMBER({c("pre")}),N({c("pre")})>{c("capv")}+0.005)', '开账前已提比可提的（原值－残值）还多'),
            (f'AND({tr(c("sup"))}<>"",{c("sup_i")}=0)', '供应商不在【供应商】表'),
            (optdate(c('ddate')), '处置日期不对'),
            (f'AND({dd}>0,{dd}<{bd})', '处置日期早于购置日期'),
            (f'AND({tr(c("dprice"))}<>"",{dd}=0)', '填了处置价款，没填处置日期'),
            (nonnum(c('dprice')), '处置价款要填数字'),
            (f'AND({ln}<>"",{ln}<>"生产",{ln}<>"管理")', '折旧计入只填 生产 或 管理（现在按生产算）'),
            (f'AND({dd}>0,{dd}<开账日)', '（开账以前处置的，不算）'),
            (f'AND({tr(c("no"))}<>"",COUNTIF(${C["no"]}${R0}:${C["no"]}${ZC1},{esc(tr(c("no")))})>1)', '注意：编号重复了'),
            (f'AND({tr(c("sup"))}<>"",{bd}<开账日)', '注意：开账以前买的不记应付（开账时还欠的填在【供应商】期初应付）'),
        ], empty_if=f'AND({nme}="",{tr(c("no"))}="",{tr(c("bdate"))}="",{tr(c("cost"))}="")')
        f['err'] = err_flag(c('tip'))
        fm = {k: MONEY for k in ('capv', 'pre_u', 'rem', 'ap_u', 'eq_u', 'dp_u', 'dg', 'cost_u', 'md', 'acc', 'nbv')}
        fm.update({'dd': DATE, 'due': DATE})
        put(ws, r, C, f, ZC_HIDDEN, fm)
    finish(ws, C, ZC_HIDDEN, C['tip'], ZC1, last)
    print_to_last(ws, [C['name'], C['bdate'], C['cost']], C['err'], last, ZC1)
    dv(ws, ','.join(FA_CATS), f'{C["cat"]}{R0}:{C["cat"]}{ZC1}', stop=False)
    dv(ws, ','.join(LINES), f'{C["line"]}{R0}:{C["line"]}{ZC1}')
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{ZC1}', warn=True)


# ===================================================================== 利润分配
def _fh(ws):
    C = FHc
    hd = {s: (f'=IF({tr(q(GD) + "$" + GDc["name"] + "$" + str(R0 + j))}="","股东{j + 1}",{tr(q(GD) + "$" + GDc["name"] + "$" + str(R0 + j))})'
              f'&CHAR(10)&ROUND(INDEX(股东比例,{j + 1})*100,2)&"%"') for j, s in enumerate(SK)}
    last = list_sheet(ws, FH_SPEC, C, FH_INPUT, FH_HIDDEN, FH1, f'{CO} · 利润分配（宣告分红：按持股比例分给每个股东）',
                      '股东会决定分红，登一行：宣告日期、说明、分配总额。分给每个股东的（淡绿）按【股东】表的持股比例自动分（最后一个股东拿尾数），'
                      '实际不是按比例分的直接改填。宣告那天记欠股东的分红（应付股利），未分配利润减少；付钱的时候在【资金台帐】选「支付分红」、填股东。'
                      '标题行的股东名称、比例跟着【股东】表。',
                      {'date': 16, 'memo': 22, 'total': 14, **{s: 13 for s in SK}, 'ssum': 14, 'note': 16, 'tip': 40},
                      'D4', TAB_GREEN, note_h=48, hdr_h=40, fmts={'date': DATE_CN, 'total': MONEY})
    for s, f in hd.items():
        ws[f'{C[s]}3'] = f
    s0, s9 = C[SK[0]], C[SK[-1]]
    for r in range(R0, FH1 + 1):
        c = lambda k: f'{C[k]}{r}'
        for j, s in enumerate(SK, 1):
            before = '+'.join(f'N({c(SK[i])})' for i in range(j - 1)) or '0'
            calc_cell(ws, r, C[s], (f'=IF(OR(NOT(ISNUMBER({c("total")})),INDEX(股东比例,{j})=0),"",IF(INDEX(股东最后,{j})=1,'
                                    f'ROUND({c("total")}-({before}),2),ROUND({c("total")}*INDEX(股东比例,{j}),2)))'), MONEY0)
        auto(ws, r, C['ssum'], f'=IF(COUNT({s0}{r}:{s9}{r})=0,"",ROUND(SUM({s0}{r}:{s9}{r}),2))', MONEY)
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'ok': f'=IF(AND({c("date_u")}>=开账日,N({c("ssum")})<>0),1,0)',
            'amt_u': f'=IF({c("ok")}=1,SUM({s0}{r}:{s9}{r}),0)',
        }
        blank_ptn = ','.join(f'AND(N({c(s)})<>0,{tr(q(GD) + "$" + GDc["name"] + "$" + str(R0 + j))}="")' for j, s in enumerate(SK))
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填宣告日期',
                                     '（开账以前的不算：开账时宣告了没付的填在【股东】期初应付股利）') + [
            (nonnum(c('total')), '分配总额要填数字'),
            (f'AND(NOT(ISNUMBER({c("total")})),N({c("ssum")})=0)', '没填分配总额'),
            ('OR(' + ','.join(nonnum(c(s)) for s in SK) + ')', '分给股东的金额要填数字'),
            (f'OR({blank_ptn})', '有金额的那一栏没有股东（【股东】表那一行是空的）'),
            (f'AND(ISNUMBER({c("total")}),SUM(股东比例)=0)', '注意：【股东】表没填持股比例，各股东分多少要自己填'),
            (f'AND(ISNUMBER({c("total")}),ABS(N({c("ssum")})-{c("total")})>0.005)', '注意：分给各股东的加起来跟分配总额不一样（按各股东的数算）'),
            (f'N({c("ssum")})<0', '注意：分红是负数'),
        ], empty_if=f'AND({c("date")}="",{tr(c("memo"))}="",{tr(c("total"))}="",SUMPRODUCT(LEN({s0}{r}:{s9}{r}))=0)')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, FH_HIDDEN, {'date_u': DATE, 'amt_u': MONEY})
    finish(ws, C, FH_HIDDEN, C['tip'], FH1, last)
    print_to_last(ws, [C['date'], C['memo'], C['total']], C['err'], last, FH1)


# ===================================================================== 月末库存
def _kc(ws):
    C = KCc
    last = list_sheet(ws, KC_SPEC, C, KC_INPUT, KC_HIDDEN, KC1, f'{CO} · 月末库存（柴油、易损件、配件：月底还没用掉的）',
                      '柴油、易损件、配件买回来先算成本；月底盘一下还剩多少，在这里登金额（一个月一项一行）：这个月的成本＝买的－（月末库存－上月末库存），'
                      '资产负债表的存货＝月末库存。哪个月没登，就沿用最近一次登的数（等于这个月买多少用多少）。用完了填 0。'
                      '开账时的库存：登开账前一个月（例如开账 2026-01-01 就登 2025 年 12 月）。可以不用这张表（买了就算用掉）。',
                      {'month': 12, 'elem': 12, 'amt': 14, 'qty': 12, 'note': 24, 'tip': 40},
                      'C4', TAB_ORANGE, note_h=64, fmts={'month': MONTH_CN, 'amt': MONEY, 'qty': QTY})
    for r in range(R0, KC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        ei = c('elem_i')
        f = {
            'mu': f'=IF(ISNUMBER({c("month")}),EOMONTH({c("month")},0),0)',
            'elem_i': f'=IF({tr(c("elem"))}="",0,IFERROR(MATCH({tr(c("elem"))},{ELEM_A},0),0))',
            'ok': f'=IF(AND({c("mu")}>0,{ei}>0,{ei}<>1,{ei}<>8,ISNUMBER({c("amt")})),1,0)',
            'key': f'=IF({c("ok")}=1,{ei}*100000+{c("mu")},-1)',
            'first': f'=IF({c("key")}<0,0,IF(MATCH({c("key")},${C["key"]}${R0}:${C["key"]}${KC1},0)={i},1,0))',
        }
        f['tip'] = codechain([
            (optdate(c('month')), '月份不对（填那个月任何一天）'),
            (f'{c("mu")}=0', '没填月份'),
            (f'{tr(c("elem"))}=""', '成本要素没选（柴油、易损件、配件维修……）'),
            (f'{ei}=0', '成本要素不在清单'),
            (f'OR({ei}=1,{ei}=8)', '人工、折旧不用登库存'),
            (nonnum(c('amt')), '金额要填数字'),
            (f'NOT(ISNUMBER({c("amt")}))', '没填金额（用完了填 0）'),
            (f'AND({c("ok")}=1,{c("first")}=0)', '同一个月这一项上面已经登了（只认上面那行）'),
            (f'AND({c("ok")}=1,{c("mu")}<开账日)', '（开账以前的：最后登的那个月当开账时的库存）'),
            (f'N({c("amt")})<0', '注意：库存是负数'),
        ], empty_if=f'AND({c("month")}="",{tr(c("elem"))}="",{tr(c("amt"))}="",{tr(c("qty"))}="",{tr(c("note"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, KC_HIDDEN, {'mu': DATE, 'key': '0'})
    finish(ws, C, KC_HIDDEN, C['tip'], KC1, last)
    print_to_last(ws, [C['month'], C['elem'], C['amt']], C['err'], last, KC1)
    dv(ws, ','.join(KC_ELEMS), f'{C["elem"]}{R0}:{C["elem"]}{KC1}')


# ===================================================================== 销项发票、进项发票（电子税务局导出的整张表贴进来）
def num(x):
    return f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE({x}&"",",",""),"¥","")),0))'


def datev(x):
    s = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"年","-"),"月","-"),"日",""),"/","-")'
    return f'IF(ISNUMBER({x}),INT({x}),IFERROR(DATEVALUE(IFERROR(LEFT({s},FIND(" ",{s})-1),{s})),""))'


def _fp(ws, kind):
    xx = kind == '销项'
    C = FPc
    r1 = XX1 if xx else JX1
    party = '客户' if xx else '供应商'
    other, ours = ('buy', 'sell') if xx else ('sell', 'buy')
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} · {kind}发票（电子税务局导出的整张表，从 A4 开始贴）', C['tip'])
    note(ws, f'电子税务局 → 发票业务 → 发票查询统计 → 全量发票查询，选「{"开具" if xx else "取得"}发票」导出，打开导出的表整张复制（带表头），'
             '贴到这张表 A4，下一次接着往下贴（重复贴的同一张票只算一次；「发票基础信息」「发票明细」两种都可以，同一张票两种都贴了只算基础信息）。'
             f'右边自动认出开票日期、金额、税额、税率，按{"购方" if xx else "销方"}名称对到{party}（对不上的在「对应{party}」手选）。'
             f'{"销方" if xx else "购方"}名称要是【基础资料】的公司全称，不是的不算（防止贴了甲公司的票）。作废的票不算，红字发票（负数）照算。',
         C['tip'], height=78)
    ws.freeze_panes = 'A4'
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴导出的整张表（A～{FP_LAST}，带表头）')
    c3.font = F_NOTE
    for cc in range(1, CI(FP_LAST) + 1):
        ws.column_dimensions[CL(cc)].width = 11
    ws.column_dimensions[CL(CI(FP_LAST) + 1)].width = 2
    labels = {'pick': f'对应{party}（手选；空＝自动）', 'party': f'对应{party}'}
    for k, h in FP_SPEC:
        head(ws, 3, C[k], labels.get(k, h), helper=k in FP_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {C['pick']: 14, C['party']: 14, C['date_u']: 14, C['amt']: 12, C['tax']: 11, C['total']: 13, C['rate']: 7,
                C['use']: 6, C['tip']: 46})
    for r in range(R0, r1 + 1):
        inp(ws, r, C['pick'])
    row = lambda r: f'$A{r}:${FP_LAST}{r}'
    lst, nml = party, party + '开票名'
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {'is_hdr': f'=IF(AND(COUNTIF({row(r)},"开票日期")>0,COUNTIF({row(r)},"金额")+COUNTIF({row(r)},"价税合计")>0),1,0)'}
        for k in ('date', 'no', 'code', 'no2', 'buy', 'sell', 'amt', 'tax', 'total', 'status', 'goods', 'rate'):
            m = '0'
            for nm_ in reversed(FP_NAMES[k]):
                m = f'IFERROR(MATCH("{nm_}",{row(r)},0),{m})'
            prev = str(FP_DEFAULT[k]) if r == R0 else f'{C["p_" + k]}{r - 1}'
            f['p_' + k] = f'=IF({c("is_hdr")}=1,{m},{prev})'
        v = lambda k: f'IF({c("p_" + k)}=0,"",INDEX({row(r)},1,{c("p_" + k)}))'
        f.update({
            # "#" in front: in Excel / WPS, COUNTIF(S) take a 20-digit 数电发票号码 written as text for a number (15 digits), so
            # two invoices that share their first 15 digits would count as the same one
            'no': (f'=IF({c("is_hdr")}=1,"",IF(TRIM(IF({v("no")}&""<>"",{v("no")}&"",{v("code")}&""&{v("no2")}&""))="","",'
                   f'"#"&TRIM(IF({v("no")}&""<>"",{v("no")}&"",{v("code")}&""&{v("no2")}&""))))'),
            'other': f'=IF({c("is_hdr")}=1,"",TRIM({v(other)}&""))',
            'ours': f'=IF({c("is_hdr")}=1,"",TRIM({v(ours)}&""))',
            'amt': f'=IF({c("data")}=0,"",{num(v("amt"))})',
            'tax': f'=IF({c("data")}=0,"",{num(v("tax"))})',
            'status': f'=IF({c("is_hdr")}=1,"",TRIM({v("status")}&""))',
            'goods': f'=IF({c("is_hdr")}=1,"",TRIM({v("goods")}&""))',
            'rtxt': f'=IF({c("is_hdr")}=1,"",TRIM({v("rate")}&""))',
            'fmt': f'=IF({c("p_goods")}>0,"明细","基础")',
            'data': (f'=IF({c("is_hdr")}=1,0,IF(AND({c("no")}<>"",OR({num(v("amt"))}<>0,{num(v("tax"))}<>0,{num(v("total"))}<>0)),1,0))'),
            'date_u': f'=IF({c("data")}=0,"",{datev(v("date"))})',
            'total': f'=IF({c("data")}=0,"",IF({c("p_total")}>0,{num(v("total"))},{num(v("amt"))}+{num(v("tax"))}))',
            'dkey': (f'=IF({c("data")}=0,"",{c("no")}&"|"&{c("goods")}&"|"&TEXT(N({c("amt")}),"0.00")&"|"&TEXT(N({c("tax")}),"0.00"))'),
            'mine': f'=IF({c("data")}=0,0,IF(OR(全称="",{c("ours")}="",{c("ours")}=全称,{c("ours")}=简称),1,0))',
        })
        dup = f'COUNTIF(${C["dkey"]}$3:{C["dkey"]}{r - 1},{esc(c("dkey"))})>0'
        basic = (f'AND({c("fmt")}="明细",COUNTIFS(${C["no"]}${R0}:${C["no"]}${r1},{esc(c("no"))},${C["fmt"]}${R0}:${C["fmt"]}${r1},"基础",'
                 f'${C["data"]}${R0}:${C["data"]}${r1},1)>0)')
        void = f'ISNUMBER(FIND("作废",{c("status")}))'
        f['use'] = (f'=IF({c("data")}=0,0,IF(NOT(ISNUMBER({c("date_u")})),0,IF({c("date_u")}<开账日,0,IF({c("mine")}=0,0,IF({void},0,'
                    f'IF({dup},0,IF({basic},0,1)))))))')
        pk = tr(c('pick'))
        contain = f'IFERROR(LOOKUP(2,1/(ISNUMBER(SEARCH({lst},{c("other")}))*(LEN({lst})>=2)),ROW({lst})-{R0 - 1}),0)'
        f['party_i'] = (f'=IF({c("data")}=0,0,IF({pk}<>"",IFERROR(MATCH({esc(pk)},{lst},0),0),IF({c("other")}="",0,'
                        f'IFERROR(MATCH({esc(c("other"))},{nml},0),IFERROR(MATCH({esc(c("other"))},{lst},0),{contain})))))')
        f['party'] = f'=IF({c("party_i")}=0,"",INDEX({lst},{c("party_i")})&"")'
        rt = c('rtxt')
        f['rate_u'] = (f'=IF({c("data")}=0,"",IF(ISNUMBER({rate_of(rt)}),{rate_of(rt)},IF(N({c("amt")})=0,"",ROUND(N({c("tax")})/N({c("amt")}),3))))')
        ru = c('rate_u')
        rb = '7'
        for n_, rv in reversed(list(enumerate(RATES, 1))):
            rb = f'IF(ROUND({ru},2)={rv},{n_},{rb})'
        f['rb'] = f'=IF({ru}="",7,{rb})'
        f['rate'] = f'={ru}'
        f['first'] = (f'=IF({c("use")}=0,0,IF(COUNTIFS(${C["no"]}$3:{C["no"]}{r - 1},{esc(c("no"))},${C["use"]}$3:{C["use"]}{r - 1},1)=0,1,0))')
        checks = [
            (f'NOT(ISNUMBER({c("date_u")}))', '开票日期认不出来（这行不算）'),
            (f'{c("date_u")}<开账日', '（开账以前开的票，不算：开账那天还没' + ('开的票填在【客户】期初未开票）' if xx else '来的票填在【供应商】期初未收票）')),
            (f'{c("mine")}=0', f'{"销方" if xx else "购方"}名称不是【基础资料】的公司全称：不是本公司的票，不算（贴错了？）'),
            (void, '（作废的票，不算）'),
            (dup, '（重复贴的，不算）'),
            (basic, '（这张票的基础信息已经贴了，明细不重复算）'),
            (f'AND({pk}<>"",{c("party_i")}=0)', f'手选的{party}不在【{party}】表'),
            (f'{c("party_i")}=0', f'{"购方" if xx else "销方"}名称对不上{party}：在「对应{party}」手选，或者在【{party}】表填开票名称'),
            ('全称=""', '注意：【基础资料】没填公司全称，认不出是不是本公司的票'),
            (f'INDEX({party}要票,MAX(1,{c("party_i")}))=0', f'注意：这家在【{party}】表设的是不要发票'),
            (f'ABS(N({c("amt")})+N({c("tax")})-N({c("total")}))>0.05', '注意：金额＋税额≠价税合计'),
        ]
        if xx:
            checks.append((f'AND(加工税率<>"",{ru}<>"",ABS(N({ru})-N(加工税率))>0.0005)', '注意：税率跟【基础资料】的加工费税率不一样'))
        chain = codechain(checks)[1:]
        f['tip'] = f'=IF({c("is_hdr")}=1,"（表头）",IF({c("data")}=0,"",{chain}))'
        f['err'] = err_flag(c('tip'))
        text_keys = ('no', 'other', 'ours', 'status', 'goods', 'rtxt', 'fmt', 'dkey')
        for k, val in f.items():
            if k in FP_HIDDEN:
                helper(ws, r, C[k], val, None if k in text_keys else (RATE if k == 'rate_u' else INT))
            else:
                auto(ws, r, C[k], val, {'date_u': DATE_CN, 'total': MONEY, 'amt': MONEY, 'tax': MONEY, 'use': USE_FMT, 'rate': RATE}.get(k))
    tip_rules(ws, C['tip'], R0, r1)
    for k in FP_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    dv(ws, f'=L_{party}', f'{C["pick"]}{R0}:{C["pick"]}{r1}', warn=True)
    ws.auto_filter.ref = f'A3:{C["tip"]}{r1}'
