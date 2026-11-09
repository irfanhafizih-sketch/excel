"""Build A104-1_录入本.xlsx (entry book) for a small sourcing agent (帮国外客户在国内采购):
基础资料 (settings, fund accounts in 人民币 / 美元), 科目表 (小企业会计准则), 月度汇率, 客户 (美元或人民币), 供应商 (人民币), 订单
(出货那天确认收入、结转成本), 采购明细, 费用登记, 资金台帐 (all accounts mixed, one row = one 记账凭证), 手工凭证, 期初余额.
Every posting row carries its voucher lines in hidden columns (fixed or chosen subjects, signed amounts: + 借 / − 贷); the report
book (A104-2) adds them up into 科目余额表, 资产负债表, 利润表 and shows the vouchers. The month-end revaluation of the 美元
items (汇兑损益) is worked out in the report book."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout104 import *
from presets104 import *
from calc104 import esc, tr, key_of, idx, pos, rate_of, pct, ym_of

DATE_CN = 'yyyy"年"m"月"d"日"'
MONTH_CN = 'yyyy"年"m"月"'
GEN = 'General'
RATE = '0%'
PCT1 = '0.0%'
FX = '0.0000'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over

MSGS = ['']
ENTRY_PRINT = {}


def q(sheet):
    return f"'{sheet}'!"


def code(msg):
    if msg not in MSGS:
        MSGS.append(msg)
    return MSGS.index(msg)


def codechain(pairs, empty_if=None):
    """nested IF that returns a message number; the text is looked up in 提示文字 (keeps the big sheets small)."""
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


def dv(ws, formula1, sqref, warn=False, prompt=None, stop=True):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = stop or warn
    if warn:
        d.errorStyle = 'warning'
        d.error = '不在清单里：先到【客户】【供应商】【科目表】【基础资料】加上，不然报表找不到它'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def list_sheet(ws, spec, cmap, inputs_, hidden, r1, title_text, note_text, widths_, freeze, tab, note_h=64, hdr_h=44, fmts=None):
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
    out = [(f'AND({tr(d)}<>"",{du}=0)', '日期不对（要填真的日期，例如 2026-10-8）'),
           (f'{du}=0', missing)]
    if before:
        out.append((f'{du}<开账日', before))
    return out


def optdate(d):
    return f'AND({tr(d)}<>"",NOT(ISNUMBER({d})))'


def notnum(x):
    return f'AND({tr(x)}<>"",NOT(ISNUMBER({x})))'


def S(k):
    """科目表 row index of a system subject"""
    return SYS[k]


def pos_sum(vals):
    return '+'.join(f'MAX({v},0)' for v in vals)


# short helpers for the ranges of other sheets
def ZR(k): return rng(ZJ, ZJc[k], R0, ZJ1)
def DR(k): return rng(DD, DDc[k], R0, DD1)
def CR(k): return rng(CG, CGc[k], R0, CG1)
def FR(k): return rng(FY, FYc[k], R0, FY1)
def GR(k): return rng(SG, SGc[k], R0, SG1)


def cnt(sheet_rng, ym, extra=''):
    return f'COUNTIFS({sheet_rng("ym")},{ym},{sheet_rng("ok")},1{extra})'


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC])
    _km(s[KM])
    _hl(s[HL])
    _kh(s[KH])
    _gy(s[GY])
    _dd(s[DD])
    _cg(s[CG])
    _fy(s[FY])
    _zj(s[ZJ])
    _sg(s[SG])
    _qc(s[QC])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    names = {'提示': f"{q(MSG)}$A$2:$A$400"}
    for n_, row in HROW.items():
        names[n_] = f"{q(JC)}${HC}${row}"
    names.update({
        '账户名': rng(JC, ACCc['name'], ACC0, ACC1), '账户币种码': rng(JC, ACCc['cur_i'], ACC0, ACC1),
        '账户科目序': rng(JC, ACCc['s'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
        '科目全称': rng(KM, KMc['full'], KM0, KM1), '科目有效': rng(KM, KMc['ok'], KM0, KM1), '科目用途': rng(KM, KMc['use'], KM0, KM1),
        '科目类': rng(KM, KMc['cls'], KM0, KM1), '科目订单费用': rng(KM, KMc['of'], KM0, KM1),
        '项目名': rng(KM, KMc['it_name'], KM0, KM0 + len(ITEMS) - 1), '项目类': rng(KM, KMc['it_cls'], KM0, KM0 + len(ITEMS) - 1),
        '项目方向': rng(KM, KMc['it_dir'], KM0, KM0 + len(ITEMS) - 1),
        '汇率年月': rng(HL, HLc['ym'], HL0, HL1), '记账汇率用': rng(HL, HLc['rate_u'], HL0, HL1),
        '月末汇率用': rng(HL, HLc['eom_u'], HL0, HL1),
        '客户名': rng(KH, KHc['name'], R0, KH1), '客户币种码': rng(KH, KHc['cur_i'], R0, KH1),
        '客户账期用': rng(KH, KHc['term_u'], R0, KH1), '客户订单数': rng(KH, KHc['nord'], R0, KH1),
        '客户唯一订单': rng(KH, KHc['ord1'], R0, KH1),
        '供应商名': rng(GY, GYc['name'], R0, GY1), '供应商账期用': rng(GY, GYc['term_u'], R0, GY1),
        '订单键': DR('key'), '订单有效': DR('ok'), '订单客户序': DR('cus_i'), '订单方式码': DR('mode_i'), '订单出货': DR('ship_e'),
        '订单退税率': DR('trate_u'), '订单取消': DR('canc'),
    })

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_客户': dyn(KH, KHc['name'], R0, KH1),
                  'L_供应商': dyn(GY, GYc['name'], R0, GY1), 'L_订单': dyn(DD, DDc['no'], R0, DD1),
                  'L_科目': f'OFFSET({q(KM)}${KMc["l1"]}${KM0},0,0,MAX(1,MAX({rng(KM, KMc["c1"], KM0, KM1)})),1)',
                  'L_科目全': f'OFFSET({q(KM)}${KMc["l2"]}${KM0},0,0,MAX(1,MAX({rng(KM, KMc["c2"], KM0, KM1)})),1)',
                  'L_项目': rng(KM, KMc['it_name'], KM0, KM0 + len(ITEMS) - 1)})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'M')
    note(ws, '淡黄格手填、灰格自动。先填开账日期（从这一天开始用这套帐）；截止日期空着＝今天（订单、客户、供应商右边的已收、未收、逾期算到这一天，'
             '要看月底的可以填月底那天，看完清空）。资金账户：人民币、美元两个公户已经列好（名称改成实际的银行），最多 10 个；币种空着＝人民币，'
             '类型空着＝银行。期初余额＝开账那天的余额（原币），美元账户的期初汇率空着＝【月度汇率】开账那个月的记账汇率。'
             '出口退税：要做出口退税（买断的货有增值税专票）才选「是」，采购的专票进项税会自动拆出来、出货时记应收退税。', 'M', height=78)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 46, 'B': 16, 'C': 2, 'D': 14, 'E': 8, 'F': 10, 'G': 15, 'H': 11, 'I': 18, 'J': 26, 'K': 14, 'L': 15, 'M': 34})
    section(ws, 3, '设置', 'A')
    section(ws, 3, '资金账户（最多 10 个）', 'D')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k in ('open', 'asof'):
            c.number_format = DATE_CN
        elif k in ('dep', 'trate'):
            c.number_format = RATE
        ws.row_dimensions[row].height = 30 if len(SET_LABELS[k]) > 24 else 18
    ws[f'B{SET["name"]}'] = COMPANY or None
    ws[f'B{SET["open"]}'] = _datetime.date(2026, 1, 1)
    dv(ws, '否,是', f'B{SET["tax"]}')
    b = lambda k: f'$B${SET[k]}'
    zr = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    helpers = {
        '开账日': (f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))', DATE),
        '截止': (f'=IF(ISNUMBER({b("asof")}),INT({b("asof")}),TODAY())', DATE),
        '客户账期': (f'=IF(ISNUMBER({b("cterm")}),{b("cterm")},30)', INT),
        '供应商账期': (f'=IF(ISNUMBER({b("sterm")}),{b("sterm")},30)', INT),
        '定金比例': (f'={pct(b("dep"))}', PCT1),
        '退税': (f'=IF({tr(b("tax"))}="是",1,0)', INT),
        '退税率': (f'=IF(ISNUMBER({b("trate")}),IF({b("trate")}>=1,{b("trate")}/100,{b("trate")}),0.13)', PCT1),
        '开账年月': (f'={ym_of("$" + HC + "$" + str(HROW["开账日"]))}', INT),
        '最后日期': (f'=MAX(开账日,_xlfn.MAXIFS({zr("date_u")},{zr("ok")},1),_xlfn.MAXIFS({DR("ship_e")},{DR("post")},1),'
                    f'_xlfn.MAXIFS({CR("date_u")},{CR("ok")},1),_xlfn.MAXIFS({FR("date_u")},{FR("ok")},1),'
                    f'_xlfn.MAXIFS({GR("date_u")},{GR("ok")},1))', DATE),
        '最后年月': (f'={ym_of("$" + HC + "$" + str(HROW["最后日期"]))}', INT),
        '有美元': (f'=IF(COUNTIF({rng(JC, ACCc["cur_i"], ACC0, ACC1)},2)+COUNTIF({rng(KH, KHc["cur_i"], R0, KH1)},2)>0,1,0)', INT),
        '开账汇率': (f'=N({q(HL)}${HLc["rate_u"]}${HL0})', FX),
    }
    helper(ws, 4, HC, '自动（别改）')
    for n_, row in HROW.items():
        f, fm = helpers[n_]
        helper(ws, row, HC, f, fm)
        helper(ws, row, 'P', n_)
    # ---- 资金账户
    heads(ws, 4, ACCc['name'], ['账户名称', '币种\n（空＝人民币）', '类型\n（空＝银行）', '期初余额（原币）\n（开账那天）',
                                '期初汇率\n（美元；空＝开账月）', '账号', '备注', '科目', '当前余额（原币）\n（到截止日）', '提示'], height=44)
    for c_, h in (('cur_i', '币种码'), ('s', '科目序'), ('orate_u', '期初汇率(用)'), ('open_c', '期初人民币'), ('first', '首个')):
        head(ws, 4, ACCc[c_], h, helper=True)
    for i in range(ACC0, ACC1 + 1):
        j = i - ACC0 + 1
        p = ACCOUNTS[j - 1] if j - 1 < len(ACCOUNTS) else (None,) * 7
        for k, v in zip(['name', 'cur', 'type', 'open', 'orate', 'no', 'note'], p):
            c = inp(ws, i, ACCc[k], v, MONEY if k == 'open' else (FX if k == 'orate' else None))
            if k == 'note':
                c.alignment = A_WRAP
        A = lambda k: f'{ACCc[k]}{i}'
        a = A('name')
        cur, typ = tr(A('cur')), tr(A('type'))
        helper(ws, i, ACCc['cur_i'], f'=IF({tr(a)}="",0,IF(OR({cur}="",{cur}="人民币"),1,IF({cur}="美元",2,0)))', INT)
        subj = '0'
        for t_ in reversed(ACC_TYPES):
            subj = f'IF({typ}="{t_}",{S(ACC_TYPE_KEY[t_])},{subj})'
        helper(ws, i, ACCc['s'], f'=IF({tr(a)}="",0,IF({typ}="",{S("bank")},{subj}))', INT)
        helper(ws, i, ACCc['orate_u'], f'=IF({A("cur_i")}<>2,1,IF(AND(ISNUMBER({A("orate")}),N({A("orate")})>0),{A("orate")},开账汇率))', FX)
        helper(ws, i, ACCc['open_c'], f'=IF({tr(a)}="",0,ROUND(N({A("open")})*{A("orate_u")},2))', MONEY)
        helper(ws, i, ACCc['first'], f'=IF({tr(a)}="",0,IF(MATCH({esc(tr(a))},账户名,0)={j},1,0))', INT)
        auto(ws, i, ACCc['subj'], f'=IF({A("s")}=0,"",INDEX(科目全称,{A("s")})&"")')
        auto(ws, i, ACCc['bal'], f'=IF({tr(a)}="","",ROUND(N({A("open")})+SUMIFS({zr("oa")},{zr("acct_i")},{j},{zr("date_u")},"<="&截止)'
                                f'+SUMIFS({zr("ob")},{zr("peer_i")},{j},{zr("date_u")},"<="&截止),2))', MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'{A("first")}=0', '账户名称重复（资金台帐只认第一个）'),
            (f'{A("cur_i")}=0', '币种只选 人民币 或 美元'),
            (f'AND({typ}<>"",{A("s")}=0)', '类型只选 银行、现金、微信支付宝、个人卡'),
            (notnum(A('open')), '期初余额要填数字'),
            (notnum(A('orate')), '期初汇率要填数字（1 美元换多少人民币）'),
            (f'AND({A("cur_i")}=2,N({A("open")})<>0,{A("orate_u")}=0)', '美元账户没有期初汇率（这一行填，或者【月度汇率】开账那个月填记账汇率）'),
            (f'AND({A("cur_i")}=1,{tr(A("orate"))}<>"")', '注意：人民币账户不用填汇率'),
            (f'AND({typ}="个人卡")', '（个人卡：余额正数算其他应收款、负数算其他应付款，不算公司的货币资金）'),
        ], empty_if=f'{tr(a)}=""'))
        ws.row_dimensions[i].height = 30
    dv(ws, '人民币,美元', f'{ACCc["cur"]}{ACC0}:{ACCc["cur"]}{ACC1}')
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    for c in ('P', HC, ACCc['cur_i'], ACCc['s'], ACCc['orate_u'], ACCc['open_c'], ACCc['first']):
        ws.column_dimensions[c].hidden = True


# ===================================================================== 科目表
def _km(ws):
    C = KMc
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 科目表（小企业会计准则；资金台帐、费用登记、手工凭证从这里选科目）', C['tip'])
    note(ws, '一行一个科目：代码（总账 4 位、明细 6 位）、总账科目、明细科目、报表项目（资产负债表或利润表放在哪一行）。要加明细（例如 管理费用—社保费）就在下面空行'
             '接着填，代码用 6 位（前 4 位跟总账一样）。「订单费用」＝是：资金台帐、费用登记填了订单号，就算进那个订单的利润。最右边带「系统」的几行是自动凭证要用的'
             '（银行存款、应收账款、应付账款、库存商品、主营业务收入、主营业务成本、汇兑损益、未分配利润、内部转账、待查…）：代码不要改、不要删，名称可以改。'
             '不要在中间插行。', C['tip'], height=64)
    ws.freeze_panes = 'C4'
    heads_ = ['代码★', '总账科目★', '明细科目', '报表项目★', '订单费用\n（是＝算进订单）', '说明', '科目全称', '提示']
    for i, h in enumerate(heads_):
        head(ws, 3, CI(C['code']) + i, h)
    for k in KM_HIDDEN:
        head(ws, 3, C[k], k, helper=True)
    ws.row_dimensions[3].height = 36
    widths(ws, {'A': 9, 'B': 14, 'C': 14, 'D': 13, 'E': 11, 'F': 50, 'G': 22, 'H': 40})
    for i, (nm_, cls_, dir_) in enumerate(ITEMS):
        rr = KM0 + i
        helper(ws, rr, C['it_name'], nm_, None)
        helper(ws, rr, C['it_cls'], cls_, INT)
        helper(ws, rr, C['it_dir'], dir_, None)
    for r in range(KM0, KM1 + 1):
        i = r - KM0 + 1
        p = SUBJECTS[i - 1] if i - 1 < len(SUBJECTS) else (None,) * 7
        codev, gl, det, item, ofee, nt, key = p
        for k, v in zip(['code', 'gl', 'det', 'item', 'ofee', 'note'], [codev, gl, det or None, item or None, ofee, nt]):
            c = inp(ws, r, C[k], v)
            if k == 'note':
                c.alignment = A_WRAP
            if k == 'code':
                c.number_format = '@'
        c = lambda k: f'{C[k]}{r}'
        use_const = SYS_USE.get(key, USE_NORMAL) if key else USE_NORMAL
        auto(ws, r, C['full'], f'=IF({tr(c("gl"))}="","",IF({tr(c("det"))}="",{tr(c("gl"))},{tr(c("gl"))}&"—"&{tr(c("det"))}))')
        f = {
            'seq': i,
            'glc': f'=IF({tr(c("code"))}="",0,IFERROR(VALUE(LEFT({tr(c("code"))},4)),0))',
            'item_i': f'=IF({tr(c("item"))}="",0,IFERROR(MATCH({tr(c("item"))},项目名,0),0))',
            'cls': f'=IF({c("item_i")}=0,0,INDEX(项目类,{c("item_i")}))',
            'exp': codev if key else None,
            'first': f'=IF({c("full")}="",0,IF(MATCH({esc(c("full"))},科目全称,0)={i},1,0))',
            'use': f'=IF({tr(c("gl"))}="",-1,{use_const})',
            'ok': (f'=IF(AND({c("glc")}>=1000,LEN({tr(c("code"))})>=4,{tr(c("gl"))}<>"",OR({c("item_i")}>0,{c("use")}={USE_TR}),'
                   f'{c("first")}=1),1,0)'),
            'of': f'=IF(AND({c("ok")}=1,{tr(c("ofee"))}="是"),1,0)',
            'dirn': f'=IF({c("item_i")}=0,"",INDEX(项目方向,{c("item_i")})&"")',
            'skey': f'=IF({c("ok")}=0,"",{c("glc")}*10000000+IFERROR(VALUE(MID({tr(c("code"))},5,4)),0)*1000+{i})',
            'f1': f'=IF(AND({c("ok")}=1,OR({c("use")}={USE_AR},{c("use")}={USE_AP},{c("use")}={USE_TR},{c("use")}={USE_NORMAL})),1,0)',
            'c1': f'=SUM(${C["f1"]}${KM0}:{C["f1"]}{r})',
            'l1': f'=IFERROR(INDEX(科目全称,MATCH({i},${C["c1"]}${KM0}:${C["c1"]}${KM1},0))&"","")',
            'f2': f'=IF(AND({c("ok")}=1,OR({c("use")}={USE_SYS},{c("use")}={USE_NORMAL})),1,0)',
            'c2': f'=SUM(${C["f2"]}${KM0}:{C["f2"]}{r})',
            'l2': f'=IFERROR(INDEX(科目全称,MATCH({i},${C["c2"]}${KM0}:${C["c2"]}${KM1},0))&"","")',
        }
        rr_ = lambda k: f'${C[k]}${KM0}:${C[k]}${KM1}'
        f['tip'] = codechain([
            (f'AND({c("exp")}<>"",{tr(c("code"))}<>{c("exp")})', '系统科目：代码不要改（自动凭证按这一行记；改回原来的代码）'),
            (f'{tr(c("code"))}=""', '没填代码'),
            (f'OR({c("glc")}<1000,LEN({tr(c("code"))})<4)', '代码要是数字（总账 4 位、明细 6 位，例如 560101）'),
            (f'{tr(c("gl"))}=""', '没填总账科目'),
            (wild(c('full')), WILD_MSG),
            (f'{c("first")}=0', '科目重复（总账＋明细跟上面一行一样，只认第一个）'),
            (f'AND({tr(c("item"))}="",{c("use")}<>{USE_TR})', '报表项目没选（资产负债表、利润表放哪一行）'),
            (f'AND({tr(c("item"))}<>"",{c("item_i")}=0)', '报表项目要从下拉选'),
            (f'AND({tr(c("ofee"))}<>"",{tr(c("ofee"))}<>"是")', '订单费用只填「是」（空着＝不算进订单）'),
            (f'AND({c("ok")}=1,COUNTIF({rr_("code")},{tr(c("code"))})>1)', '注意：代码跟别的行重复'),
            (f'AND({c("ok")}=1,COUNTIFS({rr_("glc")},{c("glc")},{rr_("gl")},"<>"&{tr(c("gl"))})>0)',
             '注意：同一个总账代码，总账科目的名字不一样（科目余额表用第一行的）'),
            (f'AND({c("of")}=1,{c("cls")}<>5)', '注意：订单费用一般是费用、成本类的科目'),
            (f'{c("exp")}<>""', '（系统：自动凭证要用这一行，代码不要改、不要删）'),
        ], empty_if=f'AND({tr(c("code"))}="",{tr(c("gl"))}="",{tr(c("det"))}="",{tr(c("item"))}="")')
        put(ws, r, C, f, KM_HIDDEN, {'exp': None, 'dirn': None, 'l1': None, 'l2': None, 'skey': '0'})
    dv(ws, '=L_项目', f'{C["item"]}{KM0}:{C["item"]}{KM1}')
    dv(ws, '是', f'{C["ofee"]}{KM0}:{C["ofee"]}{KM1}')
    tip_rules(ws, C['tip'], KM0, KM1)
    for k in KM_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A3:{C["tip"]}{KM1}'


# ===================================================================== 月度汇率
def _hl(ws):
    C = HLc
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 月度汇率（1 美元＝多少人民币）', C['tip'])
    note(ws, '每个月填一次「记账汇率」（一般用当月 1 日人民银行的美元中间价）：这个月美元的收付款、出货收入都按它折人民币（资金台帐、订单那一行填了实际汇率的按那一行）。'
             '「月末汇率」用来月末调汇（美元账户、美元客户的余额按月末汇率重新折人民币，差额记财务费用—汇兑损益）：空着＝下个月的记账汇率，'
             '下个月也还没填就用这个月的记账汇率。年月从开账那个月起自动排 60 个月。没填记账汇率的月份按上个月的算（有提示）。', C['tip'], height=64)
    ws.freeze_panes = 'B4'
    heads(ws, 3, 'A', ['年月', '记账汇率\n（当月 1 日中间价）', '月末汇率\n（空＝下月记账汇率）', '记账汇率（用）', '月末汇率（用）', '提示'], height=40)
    head(ws, 3, C['ym'], '年月码', helper=True)
    widths(ws, {'A': 12, 'B': 19, 'C': 21, 'D': 14, 'E': 14, 'F': 56})
    for r in range(HL0, HL1 + 1):
        k = r - HL0
        auto(ws, r, C['month'], f'=DATE(YEAR(开账日),MONTH(开账日)+{k},1)', MONTH_CN)
        inp(ws, r, C['rate'], None, FX)
        inp(ws, r, C['eom'], None, FX)
        c = lambda k_: f'{C[k_]}{r}'
        helper(ws, r, C['ym'], f'={ym_of(c("month"))}', INT)
        good = lambda x: f'AND(ISNUMBER({x}),N({x})>0)'
        prev = '0' if r == HL0 else f'{C["rate_u"]}{r - 1}'
        auto(ws, r, C['rate_u'], f'=IF({good(c("rate"))},{c("rate")},{prev})', FX)
        nxt = f'IF({good(C["rate"] + str(r + 1))},{C["rate"]}{r + 1},{c("rate_u")})' if r < HL1 else c('rate_u')
        auto(ws, r, C['eom_u'], f'=IF({good(c("eom"))},{c("eom")},{nxt})', FX)
        bad = lambda x: f'AND({tr(x)}<>"",OR(NOT(ISNUMBER({x})),N({x})<=0))'
        active = f'AND(有美元=1,{c("ym")}<=最后年月)'
        usd = (f'COUNTIFS({ZR("ym")},{c("ym")},{ZR("ok")},1,{ZR("cur_i")},2)+COUNTIFS({ZR("ym")},{c("ym")},{ZR("ok")},1,{ZR("curb")},2)'
               f'+COUNTIFS({DR("sym")},{c("ym")},{DR("post")},1,{DR("cur_i")},2)')
        auto(ws, r, C['tip'], codechain([
            (bad(c('rate')), '汇率填 1 美元换多少人民币（例如 7.1）'),
            (bad(c('eom')), '汇率填 1 美元换多少人民币（例如 7.1）'),
            (f'AND({c("rate_u")}=0,{usd}>0)', '没有汇率：这个月有美元的收付款或出货，折不了人民币（填这个月的记账汇率）'),
            (f'AND({active},{tr(c("rate"))}="")', '注意：这个月的记账汇率还没填（没填的按上个月的算）'),
            (f'OR(AND(ISNUMBER({c("rate")}),OR(N({c("rate")})<1,N({c("rate")})>20)),AND(ISNUMBER({c("eom")}),OR(N({c("eom")})<1,N({c("eom")})>20)))',
             '注意：汇率看起来不对（1 美元大约换 7 元人民币）'),
        ]))
    tip_rules(ws, C['tip'], HL0, HL1)
    ws.column_dimensions[C['ym']].hidden = True


# ===================================================================== 客户
def _kh(ws):
    C = KHc
    last = list_sheet(ws, KH_SPEC, C, KH_INPUT, KH_HIDDEN, KH1, f'{CO} · 客户（国外客户；一家一行）',
                      '名称用平常记账的简称（订单、资金台帐都用它）。币种空着＝美元（这家的订单、应收都按美元记；人民币结算的客户选「人民币」，'
                      '同一个客户两种币种都有就分成两家，例如「ABC（人民币）」）。账期＝出货以后多少天收齐尾款，空着＝【基础资料】的默认。'
                      '期初应收＝开账那天他欠我们的（原币；先收了定金还没出货的填负数），美元的期初汇率空着＝开账那个月的记账汇率。右边灰格自动。',
                      {'name': 16, 'full': 24, 'country': 10, 'cur': 8, 'term': 9, 'open': 14, 'orate': 11, 'contact': 10, 'phone': 16,
                       'note': 16, 'bal': 15, 'pend': 10, 'tip': 40},
                      'B4', TAB_GRAY, fmts={'open': MONEY, 'orate': FX})
    for r in range(R0, KH1 + 1):
        i = r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        n = c('name')
        cur = tr(c('cur'))
        f = {
            'cur_i': f'=IF({tr(n)}="",0,IF(OR({cur}="",{cur}="美元"),2,IF({cur}="人民币",1,0)))',
            'term_u': f'=IF(ISNUMBER({c("term")}),{c("term")},客户账期)',
            'orate_u': f'=IF({c("cur_i")}<>2,1,IF(AND(ISNUMBER({c("orate")}),N({c("orate")})>0),{c("orate")},开账汇率))',
            'open_c': f'=IF({tr(n)}="",0,ROUND(N({c("open")})*{c("orate_u")},2))',
            'first': f'=IF({tr(n)}="",0,IF(MATCH({esc(tr(n))},客户名,0)={i},1,0))',
            'nord': f'=IF({tr(n)}="",0,COUNTIFS({DR("cus_i")},{i},{DR("ok")},1))',
            'ord1': f'=IF({c("nord")}<>1,"",LOOKUP(2,1/(({DR("cus_i")}={i})*({DR("ok")}=1)),{DR("no")})&"")',
            'bal': (f'=IF({tr(n)}="","",ROUND(N({c("open")})+SUMIFS({DR("base_o")},{DR("cus_i")},{i},{DR("post")},1,{DR("ship_e")},"<="&截止)'
                    f'+SUMIFS({ZR("aro")},{ZR("a2")},{i},{ZR("t2")},2,{ZR("date_u")},"<="&截止),2))'),
            'pend': f'=IF({tr(n)}="","",COUNTIFS({DR("cus_i")},{i},{DR("pend")},1))',
        }
        f['tip'] = codechain([
            (wild(n), WILD_MSG),
            (f'{c("first")}=0', '名称重复（只认第一个）'),
            (f'{c("cur_i")}=0', '币种只选 美元 或 人民币'),
            (notnum(c('term')), '账期填天数（例如 30）'),
            (notnum(c('open')), '期初应收要填数字'),
            (notnum(c('orate')), '期初汇率要填数字（1 美元换多少人民币）'),
            (f'AND({c("cur_i")}=2,N({c("open")})<>0,{c("orate_u")}=0)', '美元客户没有期初汇率（这一行填，或者【月度汇率】开账那个月填记账汇率）'),
            (f'AND({c("cur_i")}=1,{tr(c("orate"))}<>"")', '注意：人民币客户不用填汇率'),
        ], empty_if=f'{tr(n)}=""')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, KH_HIDDEN, {'orate_u': FX, 'open_c': MONEY, 'ord1': None, 'bal': MONEY, 'pend': INT})
    finish(ws, C, KH_HIDDEN, C['tip'], KH1, last)
    print_to_last(ws, [C['name']], C['err'], last, KH1)
    dv(ws, '美元,人民币', f'{C["cur"]}{R0}:{C["cur"]}{KH1}')


# ===================================================================== 供应商
def _gy(ws):
    C = GYc
    last = list_sheet(ws, GY_SPEC, C, GY_INPUT, GY_HIDDEN, GY1, f'{CO} · 供应商（国内工厂、货代、物流；一家一行，都按人民币）',
                      '名称用平常记账的简称（采购明细、费用登记、资金台帐都用它）。账期＝到货以后多少天付款，空着＝【基础资料】的默认。'
                      '期初应付＝开账那天我们欠他的（先付了货款还没到货的填负数）。右边灰格自动。',
                      {'name': 16, 'full': 26, 'contact': 10, 'phone': 16, 'term': 9, 'open': 14, 'note': 20, 'bal': 15, 'tip': 40},
                      'B4', TAB_GRAY, note_h=40, fmts={'open': MONEY})
    for r in range(R0, GY1 + 1):
        i = r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        n = c('name')
        f = {
            'term_u': f'=IF(ISNUMBER({c("term")}),{c("term")},供应商账期)',
            'first': f'=IF({tr(n)}="",0,IF(MATCH({esc(tr(n))},供应商名,0)={i},1,0))',
            'bal': (f'=IF({tr(n)}="","",ROUND(N({c("open")})-SUMIFS({CR("v7")},{CR("sup_i")},{i},{CR("date_u")},"<="&截止)'
                    f'-SUMIFS({FR("v2")},{FR("sup_i")},{i},{FR("date_u")},"<="&截止)'
                    f'-SUMIFS({ZR("v2")},{ZR("a2")},{i},{ZR("t2")},3,{ZR("date_u")},"<="&截止),2))'),
        }
        f['tip'] = codechain([
            (wild(n), WILD_MSG),
            (f'{c("first")}=0', '名称重复（只认第一个）'),
            (notnum(c('term')), '账期填天数（例如 30）'),
            (notnum(c('open')), '期初应付要填数字'),
        ], empty_if=f'{tr(n)}=""')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, GY_HIDDEN, {'bal': MONEY})
    finish(ws, C, GY_HIDDEN, C['tip'], GY1, last)
    print_to_last(ws, [C['name']], C['err'], last, GY1)


# ===================================================================== 订单
def _dd(ws):
    C = DDc
    last = list_sheet(ws, DD_SPEC, C, DD_INPUT, DD_HIDDEN, DD1, f'{CO} · 订单（国外客户的订单，一个订单一行；出货那天确认收入、结转成本）',
                      '下了单就登一行：订单号、客户、下单日期、方式（空着＝买断：我们买了卖给客户、赚差价；代理＝帮客户采购、只收佣金服务费）、品名、'
                      '销售金额（客户的币种）。代理订单填佣金／服务费（收入只算这个）。定金比例（淡绿）按【基础资料】，可以改。'
                      '出货了填出货日期：那天自动记一张转账凭证（应收账款／主营业务收入，主营业务成本／库存商品），收入＝销售金额（代理＝佣金）×出货汇率'
                      '（淡绿＝当月记账汇率，报关单有实际汇率可以改）；成本＝这个订单在【采购明细】里出货以前到的货（不含税）。一个订单分几次出货就拆成几个订单号'
                      '（例如 PO123-1、PO123-2）。开账以前下的单：开账以前收的定金填「开账前已收」、开账以前买的货（开账时还没出）填「开账前采购成本」'
                      '（这两个数已经在客户的期初、库存商品里）。右边灰格自动（算到【基础资料】的截止日期）。不要在中间插行。',
                      {'no': 14, 'cus': 14, 'date': 15, 'mode': 7, 'goods': 18, 'qty': 8, 'amt': 15, 'comm': 14, 'dep': 8, 'ship': 15,
                       'rate': 10, 'trate': 8, 'pre_recv': 13, 'pre_cost': 13, 'status': 8, 'note': 14, 'cur': 6, 'base': 13, 'recv': 13,
                       'left': 13, 'depleft': 11, 'due': 15, 'rev': 13, 'cost': 13, 'exp': 12, 'vout': 11, 'gp': 13, 'gpr': 8,
                       'agent': 12, 'state': 18, 'vno': 9, 'tip': 40},
                      'C4', TAB_BLUE, note_h=104, hdr_h=60, fmts={'date': DATE_CN, 'ship': DATE_CN, 'amt': MONEY, 'comm': MONEY, 'qty': QTY,
                                                         'pre_recv': MONEY, 'pre_cost': MONEY})
    for r in range(R0, DD1 + 1):
        i = r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        mode = tr(c('mode'))
        canc = f'{c("canc")}=1'
        calc_cell(ws, r, C['dep'], f'=IF(AND({tr(c("no"))}<>"",{c("mode_i")}=1),定金比例,"")', RATE)
        calc_cell(ws, r, C['rate'], (f'=IF(OR({c("cur_i")}<>2,{c("ship_u")}=0),"",IFERROR(INDEX(记账汇率用,MATCH({ym_of(c("ship_u"))},'
                                     f'汇率年月,0)),0))'), FX)
        calc_cell(ws, r, C['trate'], f'=IF(AND(退税=1,{tr(c("no"))}<>"",{c("mode_i")}=1),退税率,"")', RATE)
        shipped_asof = f'AND({c("ship_e")}>0,{c("ship_e")}<=截止)'
        cg_ord = f'{CR("ord_i")},{i}'
        f = {
            'key': '=' + key_of(c('no')),
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${DD1},0)={i},1,0))',
            'cus_i': '=' + idx(c('cus'), '客户名'),
            'cur_i': f'=IF({c("cus_i")}=0,0,INDEX(客户币种码,{c("cus_i")}))',
            'mode_i': f'=IF(OR({mode}="",{mode}="买断"),1,IF({mode}="代理",2,0))',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'ok': (f'=IF(AND({c("key")}<>"",{c("first")}=1,{c("cus_i")}>0,{c("date_u")}>0,{c("mode_i")}>0,'
                   f'IF({c("mode_i")}=2,ISNUMBER({c("comm")}),ISNUMBER({c("amt")}))),1,0)'),
            'ship_u': f'=IF(ISNUMBER({c("ship")}),INT({c("ship")}),0)',
            'canc': f'=IF({tr(c("status"))}="取消",1,0)',
            'ship_e': f'=IF(AND({c("ok")}=1,{c("canc")}=0,{c("ship_u")}>0),{c("ship_u")},0)',
            'post': f'=IF(AND({c("ship_e")}>0,{c("ship_e")}>=开账日),1,0)',
            'pend': f'=IF(AND({c("ok")}=1,{c("canc")}=0,OR({c("ship_e")}=0,{c("ship_e")}>截止)),1,0)',
            'sym': f'=IF({c("post")}=1,{ym_of(c("ship_e"))},0)',
            'rate_u': f'=IF({c("cur_i")}=1,1,IF(AND(ISNUMBER({c("rate")}),N({c("rate")})>0),{c("rate")},0))',
            'base_o': f'=IF({c("ok")}=0,0,ROUND(IF({c("mode_i")}=2,N({c("comm")}),N({c("amt")})),2))',
            'rev_c': f'=IF({c("post")}=1,ROUND({c("base_o")}*{c("rate_u")},2),0)',
            'pre_c': (f'=IF(AND({c("ok")}=1,{c("mode_i")}=1,{c("date_u")}<开账日,NOT(AND({c("ship_e")}>0,{c("ship_e")}<开账日))),'
                      f'ROUND(N({c("pre_cost")}),2),0)'),
            'precv_u': f'=IF(AND({c("ok")}=1,{c("date_u")}<开账日),ROUND(N({c("pre_recv")}),2),0)',
            'cost_in': f'=IF(AND({c("post")}=1,{c("mode_i")}=1),SUMIFS({CR("ex")},{cg_ord},{CR("ok")},1,{CR("date_u")},"<="&{c("ship_e")}),0)',
            'ctr': f'=IF(AND({c("post")}=1,{c("mode_i")}=1),ROUND({c("pre_c")}+{c("cost_in")},2),0)',
            'tr': f'=IF(AND({c("post")}=1,{c("mode_i")}=1),ROUND(SUMIFS({CR("tr")},{cg_ord},{CR("ok")},1,{CR("date_u")},"<="&{c("ship_e")}),2),0)',
            'tz': f'=IF(AND({c("post")}=1,{c("mode_i")}=1),ROUND(SUMIFS({CR("tz")},{cg_ord},{CR("ok")},1,{CR("date_u")},"<="&{c("ship_e")}),2),0)',
            'trate_u': f'=IF(OR({c("ok")}=0,{c("mode_i")}<>1,退税=0),0,IF({rate_of(c("trate"))}="",0,{rate_of(c("trate"))}))',
            'dep_u': f'=IF(ISNUMBER({c("dep")}),{pct(c("dep"))},0)',
            'due_u': f'=IF(OR({c("ship_e")}=0,{c("cus_i")}=0),0,{c("ship_e")}+INDEX(客户账期用,{c("cus_i")}))',
            'v1': f'={c("rev_c")}',
            'v2': f'=IF({c("mode_i")}=1,-{c("rev_c")},0)',
            'v3': f'=IF({c("mode_i")}=2,-{c("rev_c")},0)',
            'v4': f'={c("ctr")}',
            'v5': f'=-{c("ctr")}',
            'v6': f'={c("tr")}',
            'v7': f'={c("tz")}',
            'v8': f'=-({c("tr")}+{c("tz")})',
            'vn': (f'=IF({c("post")}=0,0,{cnt(CR, c("sym"))}+{cnt(FR, c("sym"))}+COUNTIFS(${C["sym"]}${R0}:{C["sym"]}{r},{c("sym")},'
                   f'${C["post"]}${R0}:{C["post"]}{r},1))'),
            'vk': f'=IF({c("post")}=0,0,{c("sym")}*10000+{c("vn")})',
            'vtot': '=' + pos_sum([c(v) for v in DD_V]),
            'cur': f'=IF({c("cus_i")}=0,"",IF({c("cur_i")}=2,"美元","人民币"))',
            'base': f'=IF({c("ok")}=0,"",{c("base_o")})',
            'recv': (f'=IF({c("ok")}=0,"",ROUND({c("precv_u")}+SUMIFS({ZR("orecv")},{ZR("ord_i")},{i},{ZR("date_u")},"<="&截止),2))'),
            'left': f'=IF({c("ok")}=0,"",ROUND(IF({canc},0,{c("base_o")})-{c("recv")},2))',
            'depleft': (f'=IF(OR({c("ok")}=0,{canc},{c("mode_i")}=2,{shipped_asof}),"",'
                        f'MAX(0,ROUND({c("base_o")}*{c("dep_u")}-{c("recv")},2)))'),
            'due': f'=IF({c("due_u")}=0,"",{c("due_u")})',
            'rev': f'=IF(AND({c("post")}=1,{c("ship_e")}<=截止),{c("rev_c")},"")',
            'cost': (f'=IF({c("ok")}=0,"",IF({c("mode_i")}=2,0,ROUND({c("pre_c")}+SUMIFS({CR("ex")},{cg_ord},{CR("ok")},1,'
                     f'{CR("date_u")},"<="&截止),2)))'),
            'exp': (f'=IF({c("ok")}=0,"",ROUND(SUMIFS({ZR("oexp")},{ZR("ord_i")},{i},{ZR("date_u")},"<="&截止)'
                    f'+SUMIFS({FR("oexp")},{FR("ord_i")},{i},{FR("date_u")},"<="&截止),2))'),
            'vout': (f'=IF({c("ok")}=0,"",ROUND(IF(AND({c("post")}=1,{c("ship_e")}<=截止),{c("tz")},0)'
                     f'+SUMIFS({CR("v6")},{cg_ord},{CR("date_u")},"<="&截止),2))'),
            'gp': (f'=IF(OR({c("ok")}=0,NOT(AND({c("post")}=1,{c("ship_e")}<=截止))),"",'
                   f'ROUND({c("rev_c")}-N({c("cost")})-N({c("exp")})-N({c("vout")}),2))'),
            'gpr': f'=IF(OR({c("gp")}="",{c("rev_c")}=0),"",{c("gp")}/{c("rev_c")})',
            'agent': (f'=IF(OR({c("ok")}=0,{c("mode_i")}<>2),"",ROUND(-SUMIFS({ZR("oagent")},{ZR("ord_i")},{i},{ZR("date_u")},"<="&截止)'
                      f'-SUMIFS({CR("v3")},{cg_ord},{CR("date_u")},"<="&截止),2))'),
            'vno': f'=IF({c("post")}=0,"","转-"&TEXT({c("vn")},"000"))',
        }
        f['state'] = (f'=IF({c("ok")}=0,"",IF({canc},"取消",IF(NOT({shipped_asof}),IF(N({c("depleft")})>0.005,"未出货，定金未到","未出货"),'
                      f'IF(ABS({c("left")})<=0.005,"已收清",IF({c("left")}<0,"多收了",IF({c("due_u")}<截止,"逾期 "&(截止-{c("due_u")})&" 天",'
                      f'"已出货，未收清"))))))')
        has_cg = f'COUNTIFS({cg_ord},{CR("ok")},1)>0'
        f['tip'] = codechain([
            (f'{tr(c("no"))}=""', '没填订单号'),
            (f'{c("first")}=0', '订单号重复（只算第一个）'),
            (f'{tr(c("cus"))}=""', '没填客户'),
            (f'{c("cus_i")}=0', '客户不在【客户】表（新客户先加进去）'),
            (f'AND({tr(c("date"))}<>"",{c("date_u")}=0)', '下单日期不对（要填真的日期，例如 2026-10-8）'),
            (f'{c("date_u")}=0', '没填下单日期'),
            (f'{c("mode_i")}=0', '方式只选 买断 或 代理（空着＝买断）'),
            (f'AND({c("mode_i")}=1,NOT(ISNUMBER({c("amt")})))', '买断订单要填销售金额（原币）'),
            (f'AND({c("mode_i")}=2,NOT(ISNUMBER({c("comm")})))', '代理订单要填佣金／服务费（原币）'),
            (optdate(c('ship')), '出货日期不对'),
            (f'AND({tr(c("status"))}<>"",{c("canc")}=0)', '状态只填「取消」（空着＝正常）'),
            (notnum(c('rate')), '出货汇率要填数字（1 美元换多少人民币）'),
            (f'AND({c("post")}=1,{c("rate_u")}=0)', '出货那个月没有汇率（【月度汇率】填记账汇率，或者这一行填出货汇率）'),
            (f'AND({tr(c("trate"))}<>"",{rate_of(c("trate"))}="")', '退税率要填 13% 这样'),
            (notnum(c('dep')), '定金比例要填 30% 这样'),
            (f'OR({notnum(c("pre_recv"))},{notnum(c("pre_cost"))})', '开账前已收、开账前采购成本要填数字'),
            (f'AND(OR(N({c("pre_recv")})<>0,N({c("pre_cost")})<>0),{c("date_u")}>=开账日)', '开账以后下的单不用填开账前的数（不算）'),
            (f'AND({c("ship_u")}>0,{c("ship_u")}<{c("date_u")})', '注意：出货日期早于下单日期'),
            (f'AND({c("mode_i")}=1,N({c("comm")})<>0)', '注意：买断订单的佣金不算（收入＝销售金额）'),
            (f'AND({c("mode_i")}=2,{tr(c("trate"))}<>"")', '注意：代理订单不退税（退税率不用填）'),
            (f'AND({c("cur_i")}=1,{tr(c("rate"))}<>"")', '注意：人民币客户不用填出货汇率'),
            (f'AND({c("canc")}=1,OR({c("pre_c")}<>0,{has_cg}))', '注意：取消的订单有采购（货在库存商品，不会结转成本）'),
            (f'AND({c("post")}=1,{c("mode_i")}=1,{c("ctr")}=0)', '注意：已出货，没有采购成本（【采购明细】没登这个订单？）'),
            (f'AND({c("ship_e")}>0,{c("ship_e")}<开账日)', '（开账以前出货的：不再记收入、成本，钱在客户的期初应收里）'),
        ], empty_if=f'AND({tr(c("no"))}="",{tr(c("cus"))}="",{tr(c("date"))}="",{tr(c("amt"))}="",{tr(c("comm"))}="")')
        f['err'] = err_flag(c('tip'))
        fm = {k: MONEY for k in ('base_o', 'rev_c', 'pre_c', 'precv_u', 'cost_in', 'ctr', 'tr', 'tz', 'vtot', 'base', 'recv', 'left',
                                 'depleft', 'rev', 'cost', 'exp', 'vout', 'gp', 'agent') + tuple(DD_V)}
        fm.update({'key': None, 'cur': None, 'state': None, 'vno': None, 'rate_u': FX, 'trate_u': PCT1, 'dep_u': PCT1, 'due': DATE_CN,
                   'gpr': PCT1, 'ship_e': DATE, 'ship_u': DATE, 'date_u': DATE, 'due_u': DATE})
        put(ws, r, C, f, DD_HIDDEN, fm)
    finish(ws, C, DD_HIDDEN, C['tip'], DD1, last)
    print_to_last(ws, [C['no'], C['cus'], C['date']], C['err'], last, DD1)
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{DD1}', warn=True)
    dv(ws, '买断,代理', f'{C["mode"]}{R0}:{C["mode"]}{DD1}')
    dv(ws, '取消', f'{C["status"]}{R0}:{C["status"]}{DD1}')
    cf_remind(ws, f'{C["state"]}{R0}:{C["state"]}{DD1}', f'OR(LEFT(${C["state"]}{R0},2)="逾期",LEFT(${C["state"]}{R0},4)="未出货，")')


# ===================================================================== 采购明细
def _cg(ws):
    C = CGc
    last = list_sheet(ws, CG_SPEC, C, CG_INPUT, CG_HIDDEN, CG1, f'{CO} · 采购明细（给订单买的货：到货或者收到供应商的单子就登一行）',
                      '日期（到货、入账的日期）、供应商、订单号（给哪个订单买的，一定要填）、品名、数量、单价，金额（淡绿＝数量×单价，可以直接改填含税金额）。'
                      '每一行自动记一张转账凭证：买断订单记库存商品／应付账款（出货那天再结转成本），出货以后才到的直接记主营业务成本；代理订单的货'
                      '是替客户买的，记其他应付款—代收代付货款（不算成本）。退货填负数。付款在资金台帐记（填供应商）。'
                      '出口退税＝是的才填专票税率（13%）：金额自动拆成不含税和进项税，出货时进项税按退税率记应收出口退税，不退的部分转成本。',
                      {'date': 15, 'sup': 14, 'ord': 13, 'goods': 18, 'qty': 8, 'price': 10, 'amt': 13, 'vrate': 8, 'doc': 13, 'note': 14,
                       'ex': 13, 'tax': 11, 'to': 18, 'vno': 9, 'tip': 40},
                      'D4', TAB_BLUE, note_h=78, fmts={'date': DATE_CN, 'qty': QTY, 'price': MONEY, 'vrate': RATE})
    for r in range(R0, CG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY)
        vr = rate_of(c('vrate'))
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'ym': f'=IF({c("date_u")}=0,0,{ym_of(c("date_u"))})',
            'sup_i': '=' + idx(c('sup'), '供应商名'),
            'okey': '=' + key_of(c('ord')),
            'ord_i': f'=IF({c("okey")}="",0,IFERROR(IF(INDEX(订单有效,MATCH({esc(c("okey"))},订单键,0))=1,MATCH({esc(c("okey"))},订单键,0),0),0))',
            'mode_i': f'=IF({c("ord_i")}=0,1,INDEX(订单方式码,{c("ord_i")}))',
            'ship': f'=IF({c("ord_i")}=0,0,INDEX(订单出货,{c("ord_i")}))',
            'amt_u': f'=IF(ISNUMBER({c("amt")}),ROUND({c("amt")},2),0)',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("sup_i")}>0,{c("amt_u")}<>0),1,0)',
            'late': f'=IF(AND({c("ok")}=1,{c("mode_i")}=1,{c("ship")}>0,{c("date_u")}>{c("ship")}),1,0)',
            'vr_u': f'=IF({vr}="",0,{vr})',
            'ts': f'=IF(AND({c("ok")}=1,退税=1,{c("mode_i")}=1,{c("vr_u")}>0),1,0)',
            'tro': f'=IF({c("ord_i")}=0,0,INDEX(订单退税率,{c("ord_i")}))',
            'ex': f'=IF({c("ok")}=0,"",IF({c("ts")}=1,ROUND({c("amt_u")}/(1+{c("vr_u")}),2),{c("amt_u")}))',
            'tax': f'=IF({c("ok")}=0,"",ROUND({c("amt_u")}-{c("ex")},2))',
            'tr': f'=IF({c("ts")}=1,ROUND(N({c("ex")})*{c("tro")},2),0)',
            'tz': f'=IF({c("ts")}=1,ROUND(N({c("tax")})-{c("tr")},2),0)',
            'due': f'=IF({c("ok")}=0,0,{c("date_u")}+INDEX(供应商账期用,{c("sup_i")}))',
            'v1': f'=IF(AND({c("ok")}=1,{c("mode_i")}=1,{c("late")}=0),N({c("ex")}),0)',
            'v2': f'=IF({c("late")}=1,N({c("ex")}),0)',
            'v3': f'=IF(AND({c("ok")}=1,{c("mode_i")}=2),{c("amt_u")},0)',
            'v4': f'=IF(AND({c("ok")}=1,{c("mode_i")}=1,{c("late")}=0),N({c("tax")}),0)',
            'v5': f'=IF({c("late")}=1,{c("tr")},0)',
            'v6': f'=IF({c("late")}=1,{c("tz")},0)',
            'v7': f'=IF({c("ok")}=1,-{c("amt_u")},0)',
            'vn': f'=IF({c("ok")}=0,0,COUNTIFS(${C["ym"]}${R0}:{C["ym"]}{r},{c("ym")},${C["ok"]}${R0}:{C["ok"]}{r},1))',
            'vk': f'=IF({c("ok")}=0,0,{c("ym")}*10000+{c("vn")})',
            'vtot': '=' + pos_sum([c(v) for v in CG_V]),
            'to': (f'=IF({c("ok")}=0,"",IF({c("mode_i")}=2,"代收代付（代理订单）",IF({c("late")}=1,"直接计成本（出货以后到的）",'
                   f'"库存商品")))'),
            'vno': f'=IF({c("ok")}=0,"","转-"&TEXT({c("vn")},"000"))',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期',
                                     '（开账以前的不算：开账时欠的填【供应商】期初应付，货填【订单】的开账前采购成本）') + [
            (f'{tr(c("sup"))}=""', '没填供应商'),
            (f'{c("sup_i")}=0', '供应商不在【供应商】表（新供应商先加进去）'),
            (notnum(c('amt')), '金额要填数字'),
            (f'{c("amt_u")}=0', '没填金额（填数量、单价，或者直接填金额）'),
            (f'{c("okey")}=""', '没填订单号（给哪个订单买的；这笔货进了库存商品，不会结转成本）'),
            (f'{c("ord_i")}=0', '订单号在【订单】里找不到（或者那一行有错）：这笔货进了库存商品，不会结转成本'),
            (f'INDEX(订单取消,{c("ord_i")})=1', '订单已经取消：这笔货进了库存商品，不会结转成本'),
            (f'AND({tr(c("vrate"))}<>"",{vr}="")', '专票税率要填 13% 这样'),
            (f'AND({c("mode_i")}=2,{tr(c("vrate"))}<>"")', '注意：代理订单不算进项税（专票税率不用填）'),
            (f'AND(退税=1,{c("mode_i")}=1,{tr(c("vrate"))}="")', '注意：出口退税＝是，这行没填专票税率（没有专票就不能退税）'),
            (f'{c("late")}=1', '（订单出货以后才到的：直接记主营业务成本）'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("sup"))}="",{tr(c("ord"))}="",{tr(c("qty"))}="",{tr(c("price"))}="",{tr(c("amt"))}="")')
        f['err'] = err_flag(c('tip'))
        fm = {k: MONEY for k in ('amt_u', 'tr', 'tz', 'vtot', 'ex', 'tax') + tuple(CG_V)}
        fm.update({'okey': None, 'to': None, 'vno': None, 'vr_u': PCT1, 'tro': PCT1, 'date_u': DATE, 'ship': DATE, 'due': DATE})
        put(ws, r, C, f, CG_HIDDEN, fm)
    finish(ws, C, CG_HIDDEN, C['tip'], CG1, last)
    print_to_last(ws, [C['date'], C['sup'], C['amt']], C['err'], last, CG1)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{CG1}', warn=True)
    dv(ws, '=L_订单', f'{C["ord"]}{R0}:{C["ord"]}{CG1}', stop=False)
    dv(ws, '13%,9%,6%,3%,1%', f'{C["vrate"]}{R0}:{C["vrate"]}{CG1}', stop=False)


# ===================================================================== 费用登记
def _fy(ws):
    C = FYc
    last = list_sheet(ws, FY_SPEC, C, FY_INPUT, FY_HIDDEN, FY1, f'{CO} · 费用登记（发生了还没付的费用：货代、运费月结、报关、验货…）',
                      '收到账单、费用发生了还没付钱的登一行：日期、供应商（欠谁的）、科目（销售费用—海运费货代费这类）、金额（人民币），是哪个订单的就填订单号'
                      '（科目表「订单费用」＝是的科目才算进订单利润）。每一行自动记一张转账凭证（费用／应付账款），付钱的时候在资金台帐填这个供应商（冲应付）。'
                      '当场就付了的费用不用登这里，直接在资金台帐记。',
                      {'date': 15, 'sup': 14, 'subj': 20, 'ord': 13, 'memo': 22, 'amt': 13, 'doc': 12, 'note': 14, 'vno': 9, 'tip': 40},
                      'D4', TAB_BLUE, note_h=52, fmts={'date': DATE_CN, 'amt': MONEY})
    for r in range(R0, FY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'ym': f'=IF({c("date_u")}=0,0,{ym_of(c("date_u"))})',
            'sup_i': '=' + idx(c('sup'), '供应商名'),
            's1': '=' + idx(c('subj'), '科目全称'),
            'use': f'=IF({c("s1")}=0,-1,IF(INDEX(科目有效,{c("s1")})=0,-1,INDEX(科目用途,{c("s1")})))',
            'okey': '=' + key_of(c('ord')),
            'ord_i': f'=IF({c("okey")}="",0,IFERROR(IF(INDEX(订单有效,MATCH({esc(c("okey"))},订单键,0))=1,MATCH({esc(c("okey"))},订单键,0),0),0))',
            'amt_u': f'=IF(ISNUMBER({c("amt")}),ROUND({c("amt")},2),0)',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("sup_i")}>0,{c("use")}={USE_NORMAL},{c("amt_u")}<>0),1,0)',
            'oexp': f'=IF(AND({c("ok")}=1,{c("ord_i")}>0),IF(INDEX(科目订单费用,{c("s1")})=1,{c("amt_u")},0),0)',
            'due': f'=IF({c("ok")}=0,0,{c("date_u")}+INDEX(供应商账期用,{c("sup_i")}))',
            'v1': f'=IF({c("ok")}=1,{c("amt_u")},0)',
            'v2': f'=-{c("v1")}',
            'vn': (f'=IF({c("ok")}=0,0,{cnt(CR, c("ym"))}+COUNTIFS(${C["ym"]}${R0}:{C["ym"]}{r},{c("ym")},'
                   f'${C["ok"]}${R0}:{C["ok"]}{r},1))'),
            'vk': f'=IF({c("ok")}=0,0,{c("ym")}*10000+{c("vn")})',
            'vtot': '=' + pos_sum([c('v1'), c('v2')]),
            'vno': f'=IF({c("ok")}=0,"","转-"&TEXT({c("vn")},"000"))',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的不算：开账时欠的填【供应商】期初应付）') + [
            (f'{tr(c("sup"))}=""', '没填供应商（欠谁的）'),
            (f'{c("sup_i")}=0', '供应商不在【供应商】表（新供应商先加进去）'),
            (f'{tr(c("subj"))}=""', '科目没选'),
            (f'{c("s1")}=0', '科目不在【科目表】'),
            (f'{c("use")}=-1', '【科目表】这个科目那一行有错'),
            (f'{c("use")}<>{USE_NORMAL}', '这个科目不能在这里用（货币资金、应收应付、库存商品、主营业务收入成本、内部转账、待查是自动的）'),
            (notnum(c('amt')), '金额要填数字'),
            (f'{c("amt_u")}=0', '没填金额'),
            (f'AND({c("okey")}<>"",{c("ord_i")}=0)', '注意：订单号在【订单】里找不到（费用照样算，订单上看不到）'),
            (f'AND({c("ord_i")}>0,INDEX(科目订单费用,{c("s1")})=0)', '注意：这个科目不是订单费用（【科目表】订单费用＝是的才算进订单）'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("sup"))}="",{tr(c("subj"))}="",{tr(c("amt"))}="",{tr(c("ord"))}="")')
        f['err'] = err_flag(c('tip'))
        fm = {k: MONEY for k in ('amt_u', 'oexp', 'v1', 'v2', 'vtot')}
        fm.update({'okey': None, 'vno': None, 'date_u': DATE, 'due': DATE})
        put(ws, r, C, f, FY_HIDDEN, fm)
    finish(ws, C, FY_HIDDEN, C['tip'], FY1, last)
    print_to_last(ws, [C['date'], C['sup'], C['amt']], C['err'], last, FY1)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{FY1}', warn=True)
    dv(ws, '=L_科目', f'{C["subj"]}{R0}:{C["subj"]}{FY1}', warn=True)
    dv(ws, '=L_订单', f'{C["ord"]}{R0}:{C["ord"]}{FY1}', stop=False)


# ===================================================================== 资金台帐
def _zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（人民币、美元账户混合登记，一笔一行＝一张记账凭证）',
                      '每一笔钱记一行：日期、账户（空着＝第一个账户）、摘要、收入或支出（账户的币种，一行只填一边），余额自动接着算。美元账户的汇率（淡绿）＝'
                      '【月度汇率】这个月的记账汇率，结汇、收款有实际汇率可以改。收客户的钱填「客户」、付供应商的钱填「供应商」，科目（淡绿）自动带：'
                      '填了客户＝应收账款、填了供应商＝应付账款、填了对方账户＝内部转账；别的（运费、工资、手续费、税费…）从下拉选科目。'
                      '订单号：收的是哪个订单的钱就填（这个客户只有一个订单的自动带），运费、报关费这类订单费用也填订单号（算进订单利润）。'
                      '账户之间倒钱（结汇、购汇、提现）：转出的账户记一行支出，「对方账户」选转进去的，币种不一样要填「对方金额」（对方账户实际收到多少），'
                      '差额自动记汇兑损益。客户退款记支出、供应商退款记收入，照样填客户、供应商。不要在中间插行，在下面空行接着填。',
                      {'date': 15, 'acct': 12, 'memo': 24, 'inc': 13, 'out': 13, 'rate': 11, 'cus': 13, 'sup': 13, 'ord': 12, 'subj': 20,
                       'peer': 12, 'xamt': 13, 'note': 14, 'cny': 13, 'bal': 15, 'vno': 9, 'tip': 40},
                      'D4', TAB_BLUE, note_h=104, hdr_h=56, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY, 'xamt': MONEY})
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        G_, H_, K_ = tr(c('cus')), tr(c('sup')), tr(c('peer'))
        calc_cell(ws, r, C['rate'], f'=IF(AND({c("cur_i")}=2,{c("date_u")}>0),{c("mrate")},"")', FX)
        calc_cell(ws, r, C['subj'], (f'=IF({K_}<>"",INDEX(科目全称,{S("transfer")})&"",IF({G_}<>"",INDEX(科目全称,{S("ar")})&"",'
                                     f'IF({H_}<>"",INDEX(科目全称,{S("ap")})&"","")))'), GEN)
        calc_cell(ws, r, C['ord'], (f'=IF(AND({c("cus_i")}>0,{c("sub_i")}={S("ar")}),IF(INDEX(客户订单数,{c("cus_i")})=1,'
                                    f'INDEX(客户唯一订单,{c("cus_i")}),""),"")'), GEN)
        net = f'(N({c("inc")})-N({c("out")}))'
        pi = f'IF({K_}="",0,IFERROR(MATCH({esc(K_)},账户名,0),0))'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'ym': f'=IF({c("date_u")}=0,0,{ym_of(c("date_u"))})',
            'acct_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户名,1)<>"",1,0),IFERROR(MATCH({esc(tr(c("acct")))},账户名,0),0))',
            'cur_i': f'=IF({c("acct_i")}=0,0,INDEX(账户币种码,{c("acct_i")}))',
            's1': f'=IF({c("acct_i")}=0,0,INDEX(账户科目序,{c("acct_i")}))',
            'cus_i': '=' + idx(c('cus'), '客户名'),
            'sup_i': '=' + idx(c('sup'), '供应商名'),
            'sub_i': '=' + idx(c('subj'), '科目全称'),
            'use': f'=IF({c("sub_i")}=0,-1,IF(INDEX(科目有效,{c("sub_i")})=0,-1,INDEX(科目用途,{c("sub_i")})))',
            'peer_i': f'=IF({pi}={c("acct_i")},0,{pi})',
            'curb': f'=IF({c("peer_i")}=0,0,INDEX(账户币种码,{c("peer_i")}))',
            'mrate': f'=IF({c("date_u")}=0,0,IFERROR(INDEX(记账汇率用,MATCH({c("ym")},汇率年月,0)),0))',
            'rate_u': f'=IF({c("cur_i")}=1,1,IF(AND(ISNUMBER({c("rate")}),N({c("rate")})>0),{c("rate")},0))',
            'rateb': f'=IF({c("peer_i")}=0,0,IF({c("curb")}={c("cur_i")},{c("rate_u")},IF({c("curb")}=1,1,{c("mrate")})))',
            'xb': (f'=IF({c("peer_i")}=0,0,IF(ISNUMBER({c("xamt")}),ABS({c("xamt")}),IF({c("curb")}={c("cur_i")},ABS({net}),0)))'),
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{c("acct_i")}>0,OR(N({c("inc")})<>0,N({c("out")})<>0),'
                   f'NOT(AND(N({c("inc")})<>0,N({c("out")})<>0))),1,0)'),
            'kind': (f'=IF({c("ok")}=0,0,IF({c("use")}={USE_TR},IF(AND({c("peer_i")}>0,{c("xb")}>0),1,9),IF({c("peer_i")}>0,9,'
                     f'IF({c("use")}={USE_AR},IF({c("cus_i")}>0,2,9),IF({c("use")}={USE_AP},IF({c("sup_i")}>0,3,9),'
                     f'IF({c("use")}={USE_NORMAL},4,9))))))'),
            'v1': f'=IF({c("ok")}=1,ROUND({net}*{c("rate_u")},2),0)',
            's2': (f'=IF({c("kind")}=0,0,IF({c("kind")}=1,INDEX(账户科目序,{c("peer_i")}),IF({c("kind")}=9,{S("pending")},'
                   f'{c("sub_i")})))'),
            't2': f'=IF(OR({c("kind")}=1,{c("kind")}=2,{c("kind")}=3),{c("kind")},0)',
            'a2': (f'=IF({c("kind")}=1,{c("peer_i")},IF({c("kind")}=2,{c("cus_i")},IF({c("kind")}=3,{c("sup_i")},0)))'),
            'ob': f'=IF({c("kind")}=1,-SIGN({net})*{c("xb")},0)',
            'v2': f'=IF({c("kind")}=0,0,IF({c("kind")}=1,ROUND({c("ob")}*{c("rateb")},2),-{c("v1")}))',
            'v3': f'=IF({c("kind")}=1,ROUND(-({c("v1")}+{c("v2")}),2),0)',
            'oa': f'=IF({c("ok")}=1,{net},0)',
            'ccur': f'=IF({c("cus_i")}=0,0,INDEX(客户币种码,{c("cus_i")}))',
            'aro': (f'=IF({c("kind")}<>2,0,IF({c("ccur")}={c("cur_i")},-{net},IF({c("ccur")}=1,{c("v2")},'
                    f'IF({c("mrate")}>0,ROUND({c("v2")}/{c("mrate")},2),0))))'),
            'okey': '=' + key_of(c('ord')),
            'ord_i': f'=IF({c("okey")}="",0,IFERROR(IF(INDEX(订单有效,MATCH({esc(c("okey"))},订单键,0))=1,MATCH({esc(c("okey"))},订单键,0),0),0))',
            'ocus': f'=IF({c("ord_i")}=0,0,INDEX(订单客户序,{c("ord_i")}))',
            'orecv': f'=IF(AND({c("kind")}=2,{c("ord_i")}>0,{c("ocus")}={c("cus_i")}),-{c("aro")},0)',
            'oexp': f'=IF(AND({c("kind")}=4,{c("ord_i")}>0),IF(INDEX(科目订单费用,{c("sub_i")})=1,{c("v2")},0),0)',
            'oagent': f'=IF(AND({c("kind")}=4,{c("ord_i")}>0,{c("sub_i")}={S("agent")}),{c("v2")},0)',
            'vn': f'=IF({c("ok")}=0,0,COUNTIFS(${C["ym"]}${R0}:{C["ym"]}{r},{c("ym")},${C["ok"]}${R0}:{C["ok"]}{r},1))',
            'vk': f'=IF({c("ok")}=0,0,{c("ym")}*10000+{c("vn")})',
            'vtot': '=' + pos_sum([c('v1'), c('v2'), c('v3')]),
            'cny': f'=IF({c("ok")}=0,"",{c("v1")})',
            'vno': f'=IF({c("ok")}=0,"","记-"&TEXT({c("vn")},"000"))',
        }
        a = c('acct_i')
        f['bal'] = (f'=IF({c("ok")}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS(${C["oa"]}${R0}:{C["oa"]}{r},${C["acct_i"]}${R0}:'
                    f'{C["acct_i"]}{r},{a})+SUMIFS(${C["ob"]}${R0}:{C["ob"]}{r},${C["peer_i"]}${R0}:{C["peer_i"]}{r},{a}),2))')
        use = c('use')
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期',
                                     '（开账以前的不算：开账那天的余额填在【基础资料】账户的期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acct_i")}=0)', '账户不在【基础资料】的账户表'),
            (f'{c("acct_i")}=0', '【基础资料】还没有账户'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (notnum(c('rate')), '汇率要填数字（1 美元换多少人民币）'),
            (f'AND({c("cur_i")}=2,{c("rate_u")}=0)', '没有汇率（【月度汇率】填这个月的记账汇率，或者这一行填汇率）'),
            (f'AND({K_}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (notnum(c('xamt')), '对方金额要填数字'),
            (f'AND({c("peer_i")}>0,{c("curb")}<>{c("cur_i")},NOT(ISNUMBER({c("xamt")})))',
             '转到别的币种的账户，要填对方金额（对方账户实际收到多少）'),
            (f'AND({c("peer_i")}>0,{c("curb")}=2,{c("mrate")}=0)', '没有汇率（【月度汇率】填这个月的记账汇率）'),
            (f'AND({c("peer_i")}>0,{use}<>{USE_TR})', '填了对方账户，科目要选「内部转账」'),
            (f'{tr(c("subj"))}=""', '科目没选（从下拉选；填了客户、供应商、对方账户会自动带）'),
            (f'{c("sub_i")}=0', '科目不在【科目表】'),
            (f'{use}=-1', '【科目表】这个科目那一行有错'),
            (f'{use}={USE_SYS}', '这个科目是自动记的（库存商品、主营业务收入成本、未分配利润），资金台帐不能选'),
            (f'{use}={USE_ACC}', '银行存款、现金这类科目不能选：账户之间倒钱填「对方账户」'),
            (f'{use}={USE_PEND}', '待查是自动的，不能选'),
            (f'AND({use}={USE_TR},{c("peer_i")}=0)', '内部转账要填对方账户'),
            (f'AND({use}={USE_TR},OR({G_}<>"",{H_}<>""))', '内部转账不要填客户、供应商'),
            (f'AND({G_}<>"",{H_}<>"")', '客户、供应商只填一个'),
            (f'AND({use}={USE_AR},{G_}="")', '应收账款要填客户'),
            (f'AND({use}={USE_AP},{H_}="")', '应付账款要填供应商'),
            (f'AND({G_}<>"",{c("cus_i")}=0)', '客户不在【客户】表（应收没有冲，记到待查）'),
            (f'AND({H_}<>"",{c("sup_i")}=0)', '供应商不在【供应商】表（应付没有冲，记到待查）'),
            (f'AND({c("kind")}=2,{c("ccur")}<>{c("cur_i")},{c("ccur")}=2,{c("mrate")}=0)', '人民币收美元客户的钱：这个月没有汇率，折不成美元'),
            (f'AND({c("kind")}=2,{c("ord_i")}>0,{c("ocus")}<>{c("cus_i")})', '订单号是别的客户的（这笔钱没记在订单上）'),
            (f'AND({c("okey")}<>"",{c("ord_i")}=0)', '注意：订单号在【订单】里找不到（钱照样记，订单上看不到）'),
            (f'AND({c("kind")}=2,{c("ccur")}<>{c("cur_i")})', '注意：账户币种跟客户币种不一样，按当月记账汇率折成客户的币种'),
            (f'AND({c("kind")}=2,{c("okey")}="",INDEX(客户订单数,MAX(1,{c("cus_i")}))>1)',
             '注意：这个客户有几个订单，订单号填了，订单上才看得到这笔钱'),
            (f'AND({c("okey")}<>"",{c("ord_i")}>0,{c("kind")}<>2,{c("oexp")}=0,{c("oagent")}=0)',
             '注意：订单号只对收客户款、订单费用（运费、报关…）、代收代付有用'),
            (f'AND({G_}<>"",{use}<>{USE_AR})', '注意：填了客户，科目不是应收账款（不冲客户的应收）'),
            (f'AND({H_}<>"",{use}<>{USE_AP})', '注意：填了供应商，科目不是应付账款（不冲供应商的应付）'),
            (f'AND({c("cur_i")}=1,{tr(c("rate"))}<>"")', '注意：人民币账户不用填汇率'),
            (f'AND({tr(c("xamt"))}<>"",{c("peer_i")}=0)', '注意：对方金额只在内部转账用'),
            (f'AND({c("kind")}=1,{c("curb")}={c("cur_i")},ABS({c("xb")}-ABS({net}))>=0.005)',
             '注意：同币种转账金额不一样，差额记了汇兑损益（手续费最好另记一行）'),
            (f'AND(N({c("bal")})<-0.005,INDEX(账户科目序,{a})<>{S("pcard")})', '注意：余额是负数（期初没填或者漏记了收入）'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("acct"))}="",{tr(c("memo"))}="",N({c("inc")})=0,N({c("out")})=0,{G_}="",{H_}="",'
                     f'{K_}="",{tr(c("xamt"))}="")'))
        f['err'] = err_flag(c('tip'))
        fm = {k: MONEY for k in ('v1', 'v2', 'v3', 'oa', 'ob', 'aro', 'orecv', 'oexp', 'oagent', 'vtot', 'xb', 'cny', 'bal')}
        fm.update({'okey': None, 'vno': None, 'mrate': FX, 'rate_u': FX, 'rateb': FX, 'date_u': DATE})
        put(ws, r, C, f, ZJ_HIDDEN, fm)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{ZJ1}', warn=True)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{ZJ1}', warn=True)
    dv(ws, '=L_订单', f'{C["ord"]}{R0}:{C["ord"]}{ZJ1}', stop=False)
    dv(ws, '=L_科目', f'{C["subj"]}{R0}:{C["subj"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 手工凭证
def _sg(ws):
    C = SGc
    last = list_sheet(ws, SG_SPEC, C, SG_INPUT, SG_HIDDEN, SG1, f'{CO} · 手工凭证（计提工资、折旧、税费，调账…）',
                      '资金台帐、订单、采购、费用登记以外要记的账在这里记：一张凭证几行，凭证号填一样的（同一个月里同一个号就是同一张），每行一个科目、借方或贷方。'
                      '一张凭证借方合计要等于贷方合计，不平的整张不算（红字）。转字号自动按月编在自动凭证后面。银行存款、现金、应收应付、内部转账不能在这里记'
                      '（收付钱记资金台帐，应收应付记订单、采购、费用登记）。',
                      {'date': 15, 'no': 10, 'memo': 26, 'subj': 22, 'dr': 13, 'cr': 13, 'note': 16, 'vno': 9, 'tip': 40},
                      'D4', TAB_BLUE, note_h=52, fmts={'date': DATE_CN, 'dr': MONEY, 'cr': MONEY})
    for r in range(R0, SG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${SG1}'
        up = lambda k: f'${C[k]}${R0}:{C[k]}{r}'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'ym': f'=IF({c("date_u")}=0,0,{ym_of(c("date_u"))})',
            's1': '=' + idx(c('subj'), '科目全称'),
            'use': f'=IF({c("s1")}=0,-1,IF(INDEX(科目有效,{c("s1")})=0,-1,INDEX(科目用途,{c("s1")})))',
            'v': f'=ROUND(N({c("dr")})-N({c("cr")}),2)',
            'pre': (f'=IF(AND({c("date_u")}>=开账日,{tr(c("no"))}<>"",OR({c("use")}={USE_SYS},{c("use")}={USE_NORMAL}),'
                    f'NOT(AND(N({c("dr")})<>0,N({c("cr")})<>0)),{c("v")}<>0),1,0)'),
            'gk': f'=IF(OR({c("date_u")}=0,{tr(c("no"))}=""),"",{c("ym")}&"|"&{tr(c("no"))})',
            'bal': f'=IF({c("gk")}="",0,ROUND(SUMIFS({rr("v")},{rr("gk")},{c("gk")},{rr("pre")},1),2))',
            'ok': f'=IF(AND({c("pre")}=1,ABS({c("bal")})<0.005),1,0)',
            'gko': f'=IF({c("ok")}=1,{c("gk")},"")',
            'first': f'=IF({c("ok")}=0,0,IF(COUNTIFS({up("gko")},{c("gk")})=1,1,0))',
            'ln': f'=IF({c("ok")}=0,0,COUNTIFS({up("gko")},{c("gk")}))',
            'vn': (f'=IF({c("ok")}=0,0,{cnt(CR, c("ym"))}+{cnt(FR, c("ym"))}+COUNTIFS({DR("sym")},{c("ym")},{DR("post")},1)+{c("k")})'),
            'vk': f'=IF({c("first")}=1,{c("ym")}*10000+{c("vn")},0)',
            'lk': f'=IF({c("ok")}=0,0,({c("ym")}*10000+{c("vn")})*100+{c("ln")})',
            'vtot': f'=IF({c("first")}=1,SUMIFS({rr("v")},{rr("gko")},{c("gk")},{rr("v")},">0"),0)',
            'vno': f'=IF({c("ok")}=0,"","转-"&TEXT({c("vn")},"000"))',
        }
        # the k of a later line is read from the voucher's first line above it (rows above only, so no circular reference)
        if r == R0:
            f['k'] = f'=IF({c("ok")}=0,0,1)'
        else:
            f['k'] = (f'=IF({c("ok")}=0,0,IF({c("first")}=1,COUNTIFS({up("ym")},{c("ym")},{up("first")},1),'
                      f'INDEX(${C["k"]}${R0}:{C["k"]}{r - 1},MATCH({c("gk")},${C["gko"]}${R0}:{C["gko"]}{r - 1},0))))')
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的不算）') + [
            (f'{tr(c("no"))}=""', '没填凭证号（同一张凭证的几行填一样的号）'),
            (f'{tr(c("subj"))}=""', '科目没选'),
            (f'{c("s1")}=0', '科目不在【科目表】'),
            (f'{c("use")}=-1', '【科目表】这个科目那一行有错'),
            (f'OR({c("use")}={USE_ACC},{c("use")}={USE_AR},{c("use")}={USE_AP})',
             '货币资金、应收应付不能在手工凭证记（收付钱记资金台帐，应收应付记订单、采购、费用登记）'),
            (f'OR({c("use")}={USE_TR},{c("use")}={USE_PEND})', '内部转账、待查不能在手工凭证记'),
            (f'AND(N({c("dr")})<>0,N({c("cr")})<>0)', '借方、贷方只填一边'),
            (f'OR({notnum(c("dr"))},{notnum(c("cr"))})', '金额要填数字'),
            (f'{c("v")}=0', '没填金额'),
            (f'AND({c("pre")}=1,ABS({c("bal")})>=0.005)', '这张凭证借贷不平（同一个凭证号的几行借方合计≠贷方合计），整张不算'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("no"))}="",{tr(c("memo"))}="",{tr(c("subj"))}="",N({c("dr")})=0,N({c("cr")})=0)')
        f['err'] = err_flag(c('tip'))
        fm = {k: MONEY for k in ('v', 'bal', 'vtot')}
        fm.update({'gk': None, 'gko': None, 'vno': None, 'date_u': DATE, 'lk': '0', 'vk': '0'})
        put(ws, r, C, f, SG_HIDDEN, fm)
    finish(ws, C, SG_HIDDEN, C['tip'], SG1, last)
    print_to_last(ws, [C['date'], C['no'], C['subj']], C['err'], last, SG1)
    dv(ws, '=L_科目全', f'{C["subj"]}{R0}:{C["subj"]}{SG1}', warn=True)


# ===================================================================== 期初余额
def _qc(ws):
    C = QCc
    last = list_sheet(ws, QC_SPEC, C, QC_INPUT, QC_HIDDEN, QC1, f'{CO} · 期初余额（其他科目开账那天的余额）',
                      '资金账户、客户、供应商的期初在各自的表里填，开账时还没出货的货在【订单】填开账前采购成本；其他科目（固定资产、累计折旧、其他应收应付、'
                      '短期借款、应付职工薪酬、应交税费、实收资本…）开账那天的余额填在这里：一个科目一行，借方余额或贷方余额。未分配利润自动倒算，不用填。',
                      {'subj': 24, 'dr': 15, 'cr': 15, 'note': 24, 'tip': 44},
                      'B4', TAB_GRAY, note_h=52, fmts={'dr': MONEY, 'cr': MONEY})
    for r in range(R0, QC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {
            's': '=' + idx(c('subj'), '科目全称'),
            'use': f'=IF({c("s")}=0,-1,IF(INDEX(科目有效,{c("s")})=0,-1,INDEX(科目用途,{c("s")})))',
            'cls': f'=IF({c("s")}=0,0,INDEX(科目类,{c("s")}))',
            'net': f'=ROUND(N({c("dr")})-N({c("cr")}),2)',
            'ok': (f'=IF(AND({c("use")}={USE_NORMAL},{c("cls")}>=1,{c("cls")}<=3,NOT(AND(N({c("dr")})<>0,N({c("cr")})<>0)),'
                   f'{c("net")}<>0),1,0)'),
        }
        f['tip'] = codechain([
            (f'{tr(c("subj"))}=""', '科目没选'),
            (f'{c("s")}=0', '科目不在【科目表】'),
            (f'{c("use")}=-1', '【科目表】这个科目那一行有错'),
            (f'OR({c("use")}={USE_ACC},{c("use")}={USE_AR},{c("use")}={USE_AP})',
             '资金账户、客户、供应商的期初在【基础资料】【客户】【供应商】填'),
            (f'{c("use")}={USE_SYS}', '库存商品在【订单】填开账前采购成本；未分配利润自动倒算；收入成本没有期初'),
            (f'OR({c("use")}={USE_TR},{c("use")}={USE_PEND})', '内部转账、待查没有期初'),
            (f'OR({c("cls")}=4,{c("cls")}=5)', '损益类科目没有期初（开账以前的利润在未分配利润里）'),
            (f'AND(N({c("dr")})<>0,N({c("cr")})<>0)', '借方、贷方只填一边'),
            (f'OR({notnum(c("dr"))},{notnum(c("cr"))})', '金额要填数字'),
            (f'{c("net")}=0', '没填金额'),
            (f'COUNTIFS(${C["s"]}${R0}:${C["s"]}${QC1},{c("s")},${C["ok"]}${R0}:${C["ok"]}${QC1},1)>1', '注意：这个科目填了好几行（加起来算）'),
        ], empty_if=f'AND({tr(c("subj"))}="",N({c("dr")})=0,N({c("cr")})=0)')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, QC_HIDDEN, {'net': MONEY})
    finish(ws, C, QC_HIDDEN, C['tip'], QC1, last)
    print_to_last(ws, [C['subj']], C['err'], last, QC1)
    dv(ws, '=L_科目全', f'{C["subj"]}{R0}:{C["subj"]}{QC1}', warn=True)
