"""Build A106-1_录入本.xlsx (entry book) for an e-commerce trading group (五、六家公司，每家 2～6 间网店):
基础资料 (settings, ① 公司, ② 仓库, ③ 平台, ④ 资金账户, ⑤ 收支类别, ⑥ 商品类别), 店铺, 往来单位, 销售汇总 (每家店按日或按月一行，
填了商品类别的行同时记出库数量), 平台账单 (结算进钱包、扣费、退款、保证金), 采购入库, 库存调整, 资金台帐 (所有账户混合登记、即时余额),
对账登记 (银行／钱包余额、平台待结算、供应商对账单), 期初余额, 发票登记. The report book (A106-2) adds everything up for the month
picked on its 首页.
Rule of thumb on every list sheet: a row with a red 问题提示 does not count (资金台帐: the money still counts in the account, the
row goes to 待查 until it is fixed)."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout106 import *
from presets106 import *
from calc106 import esc, tr, idx, rate_of, mon, numok
import guide106

DATE_CN = 'yyyy"年"m"月"d"日"'
GEN = 'General'
MONEY0 = '#,##0.00;[Red]-#,##0.00;0.00'
RATE = '0.0%'
FILL_CALC = fill('FFE2EFDA')             # light green: a formula by default, can be typed over


def q(sheet):
    return f"'{sheet}'!"


MSGS = ['']
ENTRY_PRINT = {}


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


def is_red(msg):
    return bool(msg) and not msg.startswith('注意') and not msg.startswith('（')


def tip_rules(ws, colref, r0, r1):
    a = f'${colref}{r0}'
    cf_bad(ws, f'{colref}{r0}:{colref}{r1}', f'AND({a}<>"",LEFT({a},2)<>"注意",LEFT({a},1)<>"（")')
    cf_remind(ws, f'{colref}{r0}:{colref}{r1}', f'LEFT({a},2)="注意"')


def err_flag(tipref):
    return f'=IF(AND({tipref}<>"",LEFT({tipref},2)<>"注意",LEFT({tipref},1)<>"（"),1,0)'


def wild(x):
    return f'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'


WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'
DATE_BAD = '日期不对（要填真的日期，例如 2026-10-8）'
MON60 = '日期超过开账起 60 个月（这套帐算 5 年，要开新账）'


def dv(ws, formula1, sqref, warn=False, prompt=None, stop=True):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = stop or warn
    if warn:
        d.errorStyle = 'warning'
        d.error = '不在清单里：先到【基础资料】【店铺】【往来单位】加上，不然报表找不到它'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def list_sheet(ws, spec, cmap, inputs_, hidden, r1, title_text, note_text, widths_, freeze, tab, note_h=64, hdr_h=58, fmts=None):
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


def datechk(d, du, missing=None, before=None):
    out = [(f'AND({tr(d)}<>"",{du}=0)', DATE_BAD)]
    if missing:
        out.append((f'{du}=0', missing))
    if before:
        out.append((f'{du}<开账日', before))
        out.append((f'{mon(du, "开账日")}>{N_MON}', MON60))
    return out


def optdate(d):
    return f'AND({tr(d)}<>"",NOT(ISNUMBER({d})))'


def sv(s):
    """store valid: found in 店铺 and that row has no red"""
    return f'AND({s}>0,INDEX(店铺有效,MAX(1,{s}))=1)'


def pv(p):
    return f'AND({p}>0,INDEX(单位有效,MAX(1,{p}))=1)'


def xs_(k): return rng(XS, XSc[k], R0, XS1)
def zd_(k): return rng(ZD, ZDc[k], R0, ZD1)
def cg_(k): return rng(CG, CGc[k], R0, CG1)
def kc_(k): return rng(KC, KCc[k], R0, KC1)
def zj_(k): return rng(ZJ, ZJc[k], R0, ZJ1)
def qc_(k): return rng(QC, QCc[k], R0, QC1)
def fp_(k): return rng(FP, FPc[k], R0, FP1)


def acct_bal(a, d=None):
    """balance of account a (index): opening + 资金台帐 + 平台账单 (wallets); up to day d when given"""
    upto = (lambda rr: f',{rr},"<="&{d}') if d else (lambda rr: '')
    return (f'N(INDEX(账户期初,{a}))+SUMIFS({zj_("net")},{zj_("acc_i")},{a},{zj_("mi")},">0"{upto(zj_("date_u"))})'
            f'-SUMIFS({zj_("net")},{zj_("peer_i")},{a},{zj_("eff")},{CT["内部转账"]}{upto(zj_("date_u"))})'
            f'+SUMIFS({zd_("wchg")},{zd_("acc_i")},{a},{zd_("mi")},">0"{upto(zd_("date_u"))})')


def store_unset(s, d=None):
    """未结算 (应收平台款) of store s: 期初 + (净销售额 − 平台扣点) − 平台账单结算净额 − 资金台帐店铺回款"""
    up = (lambda rr: f',{rr},"<="&{d}') if d else (lambda rr: '')
    return (f'N(INDEX(店铺期初未结,{s}))+SUMIFS({xs_("net")},{xs_("s_i")},{s},{xs_("mi")},">0"{up(xs_("date_u"))})'
            f'-SUMIFS({xs_("fee")},{xs_("s_i")},{s},{xs_("mi")},">0"{up(xs_("date_u"))})'
            f'-SUMIFS({zd_("snet")},{zd_("s_i")},{s},{zd_("mi")},">0"{up(zd_("date_u"))})'
            f'-SUMIFS({zj_("net")},{zj_("s_i")},{s},{zj_("eff")},{CT["店铺回款"]}{up(zj_("date_u"))})')


def party_ap(p, co=None, d=None):
    """应付 of 往来单位 p (all companies, or company co): 期初 + 采购 + 资金台帐付货款（付款是负数）"""
    up = (lambda rr: f',{rr},"<="&{d}') if d else (lambda rr: '')
    c1 = f',{qc_("co_i")},{co}' if co else ''
    c2 = f',{cg_("co_i")},{co}' if co else ''
    c3 = f',{zj_("gco_i")},{co}' if co else ''
    return (f'SUMIFS({qc_("amt")},{qc_("it")},1,{qc_("p_i")},{p},{qc_("ok")},1{c1})'
            f'+SUMIFS({cg_("amt")},{cg_("sup_i")},{p},{cg_("mi")},">0"{c2}{up(cg_("date_u"))})'
            f'+SUMIFS({zj_("net")},{zj_("p_i")},{p},{zj_("eff")},{CT["付货款"]}{c3}{up(zj_("date_u"))})')


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _gd(s[GD])
    _jc(s[JC])
    _dp(s[DP])
    _dw(s[DW])
    _xs(s[XS])
    _zd(s[ZD])
    _cg(s[CG])
    _kc(s[KC])
    _zj(s[ZJ])
    _dz(s[DZ])
    _qc(s[QC])
    _fp(s[FP])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    names = {'提示': f"{q(MSG)}$A$2:$A$400"}
    for i, nm_ in enumerate(['开账日', '分摊码', '宽限天', '最后记录日', '最后月序']):
        names[nm_] = f"{q(JC)}${HC}${5 + i}"
    names.update({
        '公司': rng(JC, COc['name'], CO0, CO1), '仓库': rng(JC, WHc['name'], WH0, WH1), '仓库公司序': rng(JC, JCh['whco'], WH0, WH1),
        '平台': rng(JC, PFc['name'], PF0, PF1), '平台扣点': rng(JC, JCh['pfrate'], PF0, PF1), '平台周期': rng(JC, JCh['pfcyc'], PF0, PF1),
        '账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
        '账户公司序': rng(JC, JCh['accco'], ACC0, ACC1), '账户类型码': rng(JC, JCh['acctype'], ACC0, ACC1),
        '账户余额': rng(JC, ACCc['bal'], ACC0, ACC1),
        '类别': rng(JC, CATc['name'], CAT0, CAT1), '类别类型码': rng(JC, JCh['cattype'], CAT0, CAT1),
        '类别项目码': rng(JC, JCh['catitem'], CAT0, CAT1), '商品类别': rng(JC, SKUc['name'], SKU0, SKU1),
        '店铺': rng(DP, DPc['name'], R0, DP1), '单位': rng(DW, DWc['name'], R0, DW1)})
    for k, n_ in (('ok', '有效'), ('co_i', '公司序'), ('pl_i', '平台序'), ('acc_i', '钱包序'), ('wh_i', '仓库序'), ('rate_u', '扣点'),
                  ('r0', '期初未结'), ('d0', '期初保证金'), ('unset', '未结算')):
        names['店铺' + n_] = rng(DP, DPc[k], R0, DP1)
    for k, n_ in (('ok', '有效'), ('type_i', '类型码'), ('dco_i', '默认公司序'), ('need_u', '要票')):
        names['单位' + n_] = rng(DW, DWc[k], R0, DW1)

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_公司': dyn(JC, COc['name'], CO0, CO1), 'L_仓库': dyn(JC, WHc['name'], WH0, WH1),
                  'L_平台': dyn(JC, PFc['name'], PF0, PF1), 'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1),
                  'L_类别': dyn(JC, CATc['name'], CAT0, CAT1), 'L_商品类别': dyn(JC, SKUc['name'], SKU0, SKU1),
                  'L_店铺': dyn(DP, DPc['name'], R0, DP1), 'L_单位': dyn(DW, DWc['name'], R0, DW1)})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 填写说明
def _gd(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 填写说明（录入本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide106.ENTRY_GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            ws.row_dimensions[x].height = max(16, 16 * (1 + len(line) // 70))
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'AB')
    note(ws, '淡黄格手填、灰格自动。先填开账日期（从这一天开始用这套帐）。① 公司：每家记账的公司一行（店铺、仓库、账户都要选它）。② 仓库：库存放在哪、'
             '算哪家公司的（别家公司的店从这个仓库发货，成本自动记两家公司的内部往来）。③ 平台：默认扣点率、结算周期（天）是估计数，改成你们实际的，'
             '店铺没填就按这里。④ 资金账户：银行、平台钱包（支付宝、抖音、拼多多货款账户…）、私户、现金都在这里，期初余额＝开账那天的余额。'
             '⑤ 收支类别的「类型」决定资金台帐怎么记，「费用」要选利润表项目。⑥ 商品类别：进销存按类别汇总（不用到每个 SKU）。', 'AB', height=78)
    ws.freeze_panes = 'A4'
    need = {}

    def want(row, h):
        need[row] = max(need.get(row, 0), h)
    widths(ws, {'A': 44, 'B': 18, 'C': 2, 'D': 14, 'E': 22, 'F': 12, 'G': 26, 'H': 30, 'I': 2, 'J': 16, 'K': 12, 'L': 9, 'M': 13,
                'N': 16, 'O': 22, 'P': 13, 'Q': 30, 'R': 2, 'S': 20, 'T': 13, 'U': 13, 'V': 50, 'W': 28, 'X': 2, 'Y': 14, 'Z': 6,
                'AA': 20, 'AB': 26})
    section(ws, 3, '设置', 'A')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        inp(ws, row, 'B', SET_DEFAULTS.get(k), DATE_CN if k == 'open' else None)
        want(row, 32)
    ws[f'B{SET["name"]}'] = COMPANY or None
    ws[f'B{SET["open"]}'] = _datetime.date(2026, 1, 1)
    dv(ws, ','.join(ALLOC), f'B{SET["alloc"]}')
    b = lambda k: f'$B${SET[k]}'
    last_dates = ','.join(f'_xlfn.MAXIFS({rr("date_u")},{rr("mi")},">0")' for rr in (xs_, zd_, cg_, kc_, zj_))
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))', DATE),
               ('分摊码', f'=IF({tr(b("alloc"))}="按权重",2,1)', INT),
               ('宽限天', f'=IF(ISNUMBER({b("grace")}),MAX(0,INT({b("grace")})),3)', INT),
               ('最后记录日', f'=MAX(${HC}$5,{last_dates})', DATE),
               ('最后月序', f'=MIN({N_MON},MAX(1,{mon(f"${HC}$8", f"${HC}$5")}))', INT)]
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    # ① 公司
    section(ws, 3, '① 公司（最多 8 家）', 'D')
    heads(ws, 4, 'D', ['公司简称★', '全称', '纳税人类型', '备注', '提示'], height=30)
    for i in range(CO0, CO1 + 1):
        for k in ('name', 'full', 'ttype', 'note'):
            inp(ws, i, COc[k])
        a = f'{COc["name"]}{i}'
        auto(ws, i, COc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${COc["name"]}${CO0}:{COc["name"]}{i},{esc(a)})>1', '公司简称重复（只认第一个）'),
            (f'{tr(COc["ttype"] + str(i))}=""', '注意：纳税人类型没选'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(TAX_TYPES), f'{COc["ttype"]}{CO0}:{COc["ttype"]}{CO1}')
    tip_rules(ws, COc['tip'], CO0, CO1)
    # ② 仓库
    section(ws, WH0 - 2, '② 仓库（最多 8 个）', 'D')
    heads(ws, WH0 - 1, 'D', ['仓库名称★', '所属公司★\n（库存算哪家的）', '备注', ''], height=36)
    ws.merge_cells(f'F{WH0 - 1}:G{WH0 - 1}')
    head(ws, WH0 - 1, 'H', '提示')
    for i in range(WH0, WH1 + 1):
        for k in ('name', 'co', 'note'):
            inp(ws, i, WHc[k])
        inp(ws, i, 'G')
        ws.merge_cells(f'F{i}:G{i}')
        a = f'{WHc["name"]}{i}'
        coc = f'{WHc["co"]}{i}'
        helper(ws, i, JCh['whco'], f'=IF({a}="",0,{idx(coc, "公司")})', INT)
        auto(ws, i, WHc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${WHc["name"]}${WH0}:{WHc["name"]}{i},{esc(a)})>1', '仓库名称重复（只认第一个）'),
            (f'{tr(coc)}=""', '所属公司没选（库存算在哪家公司）'),
            (f'{JCh["whco"]}{i}=0', '所属公司不在 ① 公司'),
        ], empty_if=f'{a}=""'))
    dv(ws, '=L_公司', f'{WHc["co"]}{WH0}:{WHc["co"]}{WH1}')
    tip_rules(ws, WHc['tip'], WH0, WH1)
    # ③ 平台
    section(ws, PF0 - 2, '③ 平台（店铺没填扣点率、结算周期就按这里）', 'D')
    heads(ws, PF0 - 1, 'D', ['平台★', '默认扣点率\n（佣金＋技术服务费）', '默认结算周期\n（天）', '说明', '提示'], height=36)
    for i in range(PF0, PF1 + 1):
        p = PLATFORMS[i - PF0] if i - PF0 < len(PLATFORMS) else (None,) * 4
        for k, v in zip(('name', 'rate', 'cyc', 'note'), p):
            c = inp(ws, i, PFc[k], v, RATE if k == 'rate' else None)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{PFc["name"]}{i}'
        rt, cy = f'{PFc["rate"]}{i}', f'{PFc["cyc"]}{i}'
        helper(ws, i, JCh['pfrate'], f'=IF({a}="",0,IF({rate_of(rt)}="",0,{rate_of(rt)}))', '0.0000')
        helper(ws, i, JCh['pfcyc'], f'=IF(ISNUMBER({cy}),MAX(0,{cy}),15)', INT)
        auto(ws, i, PFc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${PFc["name"]}${PF0}:{PFc["name"]}{i},{esc(a)})>1', '平台重复（只认第一个）'),
            (f'AND({tr(rt)}<>"",{rate_of(rt)}="")', '扣点率要填数字（5% 这样）'),
            (f'AND({tr(cy)}<>"",NOT(ISNUMBER({cy})))', '结算周期填天数（例如 15）'),
        ], empty_if=f'{a}=""'))
        want(i, 18 if not p[3] or len(p[3]) <= 13 else 30 if len(p[3]) <= 26 else 44)
    tip_rules(ws, PFc['tip'], PF0, PF1)
    # ④ 资金账户
    section(ws, 3, '④ 资金账户（最多 30 个：银行、平台钱包、私户、现金…）', 'J')
    heads(ws, 4, 'J', ['账户名称★', '所属公司★', '类型', '期初余额\n（开账那天）', '账号', '备注', '当前余额\n（记到最后）', '提示'], height=36)
    for i in range(ACC0, ACC1 + 1):
        for k in ('name', 'co', 'type', 'open', 'no', 'note'):
            inp(ws, i, ACCc[k], None, MONEY if k == 'open' else None)
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        coc, tyc, opc = (f'{ACCc[k]}{i}' for k in ('co', 'type', 'open'))
        helper(ws, i, JCh['accco'], f'=IF({a}="",0,{idx(coc, "公司")})', INT)
        tchain = '0'
        for n_, t in reversed(list(enumerate(ACC_TYPES, 1))):
            tchain = f'IF({tr(tyc)}="{t}",{n_},{tchain})'
        helper(ws, i, JCh['acctype'], f'=IF({a}="",0,{tchain})', INT)
        auto(ws, i, ACCc['bal'], f'=IF({a}="","",ROUND({acct_bal(j)},2))', MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${ACCc["name"]}${ACC0}:{ACCc["name"]}{i},{esc(a)})>1', '账户名称重复（只认第一个）'),
            (f'{tr(coc)}=""', '所属公司没选（钱算哪家公司的）'),
            (f'{JCh["accco"]}{i}=0', '所属公司不在 ① 公司'),
            (f'AND({tr(tyc)}<>"",{JCh["acctype"]}{i}=0)', '类型只选 ' + '、'.join(ACC_TYPES)),
            (f'AND({tr(opc)}<>"",NOT(ISNUMBER({opc})))', '期初余额要填数字'),
            (f'{tr(tyc)}=""', '注意：类型没选'),
        ], empty_if=f'{a}=""'))
    dv(ws, '=L_公司', f'{ACCc["co"]}{ACC0}:{ACCc["co"]}{ACC1}')
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # ⑤ 收支类别
    section(ws, 3, '⑤ 收支类别（资金台帐分类用；类型决定怎么记）', 'S')
    heads(ws, 4, 'S', ['收支类别★', '类型★', '利润表项目\n（费用才选）', '说明', '提示'], height=36)
    for i in range(CAT0, CAT1 + 1):
        p = CATS[i - CAT0] if i - CAT0 < len(CATS) else (None,) * 4
        for k, v in zip(('name', 'type', 'item', 'note'), p):
            c = inp(ws, i, CATc[k], v)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        t_, it_ = tr(f'{CATc["type"]}{i}'), tr(f'{CATc["item"]}{i}')
        chain = '0'
        for n_, tname in reversed(list(enumerate(CAT_TYPES, 1))):
            chain = f'IF({t_}="{tname}",{n_},{chain})'
        helper(ws, i, JCh['cattype'], f'=IF({a}="",0,{chain})', INT)
        ichain = '0'
        for n_, iname in reversed(list(enumerate(PL_ITEMS, 1))):
            ichain = f'IF({it_}="{iname}",{n_},{ichain})'
        helper(ws, i, JCh['catitem'], f'=IF({JCh["cattype"]}{i}={CT["费用"]},{ichain},0)', INT)
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${CATc["name"]}${CAT0}:{CATc["name"]}{i},{esc(a)})>1', '类别重复（只认第一个）'),
            (f'{JCh["cattype"]}{i}=0', '类型要选（' + '、'.join(CAT_TYPES) + '）'),
            (f'AND({JCh["cattype"]}{i}={CT["费用"]},{JCh["catitem"]}{i}=0)', '「费用」要选利润表项目'),
            (f'AND({JCh["cattype"]}{i}<>{CT["费用"]},{it_}<>"")', '注意：只有「费用」才用利润表项目（这个不算）'),
        ], empty_if=f'{a}=""'))
        want(i, 18 if not p[3] or len(p[3]) <= 25 else 30 if len(p[3]) <= 50 else 44)
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(PL_ITEMS), f'{CATc["item"]}{CAT0}:{CATc["item"]}{CAT1}')
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    # ⑥ 商品类别
    section(ws, 3, '⑥ 商品类别（进销存按类别汇总）', 'Y')
    heads(ws, 4, 'Y', ['商品类别★', '单位', '说明', '提示'], height=36)
    for i in range(SKU0, SKU1 + 1):
        for k in ('name', 'unit', 'note'):
            inp(ws, i, SKUc[k])
        a = f'{SKUc["name"]}{i}'
        auto(ws, i, SKUc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${SKUc["name"]}${SKU0}:{SKUc["name"]}{i},{esc(a)})>1', '类别重复（只认第一个）'),
        ], empty_if=f'{a}=""'))
    tip_rules(ws, SKUc['tip'], SKU0, SKU1)
    for row in (4, WH0 - 1, PF0 - 1):                  # header rows of the blocks (the 收支类别 rows go through them)
        want(row, 36)
    for row, h in need.items():
        ws.row_dimensions[row].height = h
    for c in [HC] + list(JCh.values()):
        ws.column_dimensions[c].hidden = True


# ===================================================================== 店铺
def _dp(ws):
    C = DPc
    last = list_sheet(ws, DP_SPEC, C, DP_INPUT, DP_HIDDEN, DP1, f'{CO} · 店铺（一家网店一行，最多 40 家）',
                      '每家网店一行：店铺名称（各表都用它）、所属公司、平台。结算账户＝这家店的货款进哪个钱包（支付宝、抖音、拼多多货款账户…，先在【基础资料】④'
                      '加账户），平台账单记的结算、扣费都进这个账户；空着＝平台直接打到银行（资金台帐记「店铺回款」）。发货仓库＝销售汇总记出库数量默认的仓库。'
                      '扣点率、结算周期空着按【基础资料】③ 平台。分摊权重：公共费用「按权重」分到店铺才用。期初未结算＝开账那天平台还没结给我们的货款，'
                      '期初保证金＝开账那天交在平台的保证金。右边灰格记到最后：未结算（应收平台款）、保证金、结算账户余额。',
                      {'name': 18, 'co': 12, 'plat': 9, 'wallet': 16, 'wh': 12, 'rate': 10, 'cyc': 11, 'weight': 10, 'opend': 14, 'state': 9,
                       'r0': 14, 'd0': 12, 'note': 16, 'unset': 13, 'dep': 12, 'wbal': 13, 'tip': 48},
                      'B4', TAB_GRAY, note_h=78, fmts={'opend': DATE_CN, 'r0': MONEY, 'd0': MONEY, 'rate': RATE, 'weight': GEN, 'cyc': GEN})
    for r in range(R0, DP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = c('name')
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${DP1}'
        f = {
            'co_i': '=' + idx(c('co'), '公司'),
            'pl_i': '=' + idx(c('plat'), '平台'),
            'acc_i': '=' + idx(c('wallet'), '账户'),
            'aco_i': f'=IF({c("acc_i")}=0,0,INDEX(账户公司序,{c("acc_i")}))',
            'wh_i': '=' + idx(c('wh'), '仓库'),
            'rate_u': (f'=IF({tr(c("rate"))}="",IF({c("pl_i")}>0,INDEX(平台扣点,{c("pl_i")}),0),'
                       f'IF({rate_of(c("rate"))}="",0,{rate_of(c("rate"))}))'),
            'cyc_u': f'=IF(ISNUMBER({c("cyc")}),MAX(0,{c("cyc")}),IF({c("pl_i")}>0,INDEX(平台周期,{c("pl_i")}),15))',
            'w_u': f'=IF(ISNUMBER({c("weight")}),MAX(0,{c("weight")}),0)',
            'ok': f'=IF(AND({n}<>"",OR({c("tip")}="",LEFT({c("tip")},2)="注意",LEFT({c("tip")},1)="（")),1,0)',
            'unset': f'=IF({c("ok")}=0,"",ROUND({store_unset(i)},2))',
            'dep': (f'=IF({c("ok")}=0,"",ROUND(N({c("d0")})+SUMIFS({zd_("dep")},{zd_("s_i")},{i},{zd_("mi")},">0")'
                    f'-SUMIFS({zj_("net")},{zj_("s_i")},{i},{zj_("eff")},{CT["保证金"]}),2))'),
            'wbal': f'=IF(OR({c("ok")}=0,{c("acc_i")}=0),"",INDEX(账户余额,{c("acc_i")}))',
        }
        wtype = f'INDEX(账户类型码,MAX(1,{c("acc_i")}))'
        whco = f'INDEX(仓库公司序,MAX(1,{c("wh_i")}))'
        f['tip'] = codechain([
            (wild(n), WILD_MSG),
            (f'COUNTIF(${C["name"]}${R0}:{n},{esc(n)})>1', '店铺名称重复（只认第一个）'),
            (f'{tr(c("co"))}=""', '所属公司没选'),
            (f'{c("co_i")}=0', '所属公司不在【基础资料】① 公司'),
            (f'{tr(c("plat"))}=""', '平台没选'),
            (f'{c("pl_i")}=0', '平台不在【基础资料】③ 平台'),
            (f'AND({tr(c("wallet"))}<>"",{c("acc_i")}=0)', '结算账户不在【基础资料】④ 资金账户'),
            (f'AND({c("acc_i")}>0,{c("aco_i")}=0)', '结算账户在【基础资料】④ 没设所属公司'),
            (f'AND({tr(c("wh"))}<>"",{c("wh_i")}=0)', '发货仓库不在【基础资料】② 仓库'),
            (f'AND({tr(c("rate"))}<>"",{rate_of(c("rate"))}="")', '扣点率要填数字（5% 这样）'),
            (f'AND({tr(c("cyc"))}<>"",NOT(ISNUMBER({c("cyc")})))', '结算周期填天数（例如 15）'),
            (f'AND({tr(c("weight"))}<>"",NOT(ISNUMBER({c("weight")})))', '分摊权重要填数字'),
            (optdate(c('opend')), '开店日期不对'),
            (f'AND({tr(c("state"))}<>"",{tr(c("state"))}<>"停用",{tr(c("state"))}<>"在用")', '状态只填 停用（空着＝在用）'),
            (f'AND({tr(c("r0"))}<>"",NOT(ISNUMBER({c("r0")})))', '期初未结算要填数字'),
            (f'AND({tr(c("d0"))}<>"",NOT(ISNUMBER({c("d0")})))', '期初保证金要填数字'),
            (f'AND({c("acc_i")}>0,{c("aco_i")}<>{c("co_i")})', '注意：结算账户是别家公司的（结算的钱自动记两家公司的内部往来）'),
            (f'AND({c("acc_i")}>0,{wtype}<>3,{wtype}<>4)', '注意：结算账户的类型不是平台钱包或支付宝'),
            (f'AND({c("wh_i")}>0,{whco}<>{c("co_i")})', '注意：发货仓库是别家公司的（成本自动记两家公司的内部往来）'),
            (f'{tr(c("wh"))}=""', '注意：没设发货仓库（销售汇总记出库数量要自己填仓库）'),
            (f'{c("acc_i")}=0', '（没有结算账户：平台直接打到银行，资金台帐记「店铺回款」）'),
        ], empty_if=f'{n}=""')
        put(ws, r, C, f, DP_HIDDEN, {'unset': MONEY, 'dep': MONEY, 'wbal': MONEY, 'rate_u': '0.0000'})
    finish(ws, C, DP_HIDDEN, C['tip'], DP1, last)
    dv(ws, '=L_公司', f'{C["co"]}{R0}:{C["co"]}{DP1}')
    dv(ws, '=L_平台', f'{C["plat"]}{R0}:{C["plat"]}{DP1}')
    dv(ws, '=L_账户', f'{C["wallet"]}{R0}:{C["wallet"]}{DP1}')
    dv(ws, '=L_仓库', f'{C["wh"]}{R0}:{C["wh"]}{DP1}')
    dv(ws, '在用,停用', f'{C["state"]}{R0}:{C["state"]}{DP1}')
    print_to_last(ws, [C['name']], C['w_u'], last, DP1)


# ===================================================================== 往来单位
def _dw(ws):
    C = DWc
    last = list_sheet(ws, DW_SPEC, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} · 往来单位（供应商、快递物流、股东、员工、借款方…）',
                      '一个单位一行，名称用平常记账的简称（采购入库、资金台帐、对账登记都用它）。类型决定资金台帐默认的收支类别：供应商＝付货款，快递物流＝店铺费用结算，'
                      '股东、借款方、员工、其他＝股东、借款、往来。默认公司：这个单位只跟一家公司往来的填上（资金台帐用别家公司的账户付它，自动记内部往来）。'
                      '要发票：要票的空着或选「是」，不要的选「否」（采购入库「要发票」空着就按这里；发票汇总只算要票的）。期初应付、其他往来在【期初余额】填。'
                      '右边灰格记到最后：应付余额、其他往来余额、未收票（自动）。',
                      {'name': 18, 'type': 9, 'dco': 12, 'need': 8, 'contact': 10, 'phone': 13, 'note': 18, 'ap': 14, 'o': 14, 'ninv': 14,
                       'tip': 36},
                      'B4', TAB_GRAY, note_h=64)
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = c('name')
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${DW1}'
        tchain = '0'
        for n_, t in reversed(list(enumerate(DW_TYPES, 1))):
            tchain = f'IF({tr(c("type"))}="{t}",{n_},{tchain})'
        f = {
            'type_i': f'=IF({n}="",0,{tchain})',
            'dco_i': '=' + idx(c('dco'), '公司'),
            'need_u': f'=IF({tr(c("need"))}="否",0,1)',
            'ok': f'=IF(AND({n}<>"",OR({c("tip")}="",LEFT({c("tip")},2)="注意",LEFT({c("tip")},1)="（")),1,0)',
            'ap': f'=IF({c("ok")}=0,"",ROUND({party_ap(i)},2))',
            'o': (f'=IF({c("ok")}=0,"",ROUND(SUMIFS({qc_("amt")},{qc_("it")},2,{qc_("p_i")},{i},{qc_("ok")},1)'
                  f'-SUMIFS({zj_("net")},{zj_("p_i")},{i},{zj_("eff")},{CT["往来"]}),2))'),
            'ninv': (f'=IF({c("ok")}=0,"",IF(AND({c("need_u")}=0,COUNTIFS({fp_("p_i")},{i},{fp_("d_i")},2,{fp_("ok")},1)=0),"不要票",'
                     f'ROUND(SUMIFS({cg_("amt")},{cg_("sup_i")},{i},{cg_("mi")},">0",{cg_("need_u")},1)'
                     f'-SUMIFS({fp_("tot")},{fp_("p_i")},{i},{fp_("d_i")},2,{fp_("ok")},1),2)))'),
        }
        f['tip'] = codechain([
            (wild(n), WILD_MSG),
            (f'COUNTIF(${C["name"]}${R0}:{n},{esc(n)})>1', '名称重复（只认第一个）'),
            (f'{tr(c("type"))}=""', '类型没选'),
            (f'{c("type_i")}=0', '类型只选 ' + '、'.join(DW_TYPES)),
            (f'AND({tr(c("dco"))}<>"",{c("dco_i")}=0)', '默认公司不在【基础资料】① 公司'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
        ], empty_if=f'{n}=""')
        put(ws, r, C, f, DW_HIDDEN, {'ap': MONEY, 'o': MONEY, 'ninv': MONEY})
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')
    dv(ws, '=L_公司', f'{C["dco"]}{R0}:{C["dco"]}{DW1}')
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{DW1}')
    print_to_last(ws, [C['name']], C['need_u'], last, DW1)


# ===================================================================== 销售汇总
def _xs(ws):
    C = XSc
    last = list_sheet(ws, XS_SPEC, C, XS_INPUT, XS_HIDDEN, XS1, f'{CO} · 销售汇总（每家店按日或按月一行；记出库的行填商品类别）',
                      '每家店按日或按月汇总一行（店铺后台、ERP 的报表抄过来），不用一单一行：按月汇总的日期填那个月最后一天。销售额＝成交金额，优惠折扣＝商家自己出的券、'
                      '满减（平台补贴不算），退款＝退货退款、仅退款；净销售额（灰）＝销售额－优惠－退款，就是收入。平台扣点（淡绿）＝净销售额×扣点率，'
                      '平台实际扣的不一样就直接改填。推广费（直通车、千川、多多搜索等消耗）、快递费、其他费用（包材、运费险…）是这家店的费用，付钱时资金台帐记'
                      '「店铺费用结算」（推广充值、快递月结）。出库：同一行或另起一行填商品类别、出库数量、退货入库数量（发货仓库淡绿＝店铺的，可改），'
                      '成本按「仓库×商品类别」每月加权平均自动算。一家店一年按月记只要 12 行；按天记的行数多，最多 6000 行。不要在中间插行。',
                      {'date': 15, 'store': 16, 'orders': 8, 'pcs': 8, 'gmv': 13, 'disc': 11, 'refund': 11, 'net': 13, 'fee': 12, 'ad': 12,
                       'ship': 11, 'oth': 11, 'cat': 12, 'qout': 9, 'qret': 9, 'wh': 10, 'note': 14, 'tip': 40},
                      'C4', TAB_BLUE, note_h=104, hdr_h=60, fmts={'date': DATE_CN, 'orders': GEN, 'pcs': GEN, 'gmv': MONEY, 'disc': MONEY,
                                                        'refund': MONEY, 'ad': MONEY, 'ship': MONEY, 'oth': MONEY, 'qout': GEN, 'qret': GEN})
    for r in range(R0, XS1 + 1):
        c = lambda k: f'{C[k]}{r}'
        s = c('s_i')
        qty_row = f'OR({tr(c("qout"))}<>"",{tr(c("qret"))}<>"",{tr(c("cat"))}<>"")'
        calc_cell(ws, r, C['fee'], f'=IF(OR({c("net")}="",{s}=0),"",ROUND({c("net")}*INDEX(店铺扣点,{s}),2))', MONEY)
        calc_cell(ws, r, C['wh'], (f'=IF(AND({s}>0,{qty_row}),IF(INDEX(店铺仓库序,MAX(1,{s}))>0,INDEX(仓库,INDEX(店铺仓库序,MAX(1,{s})))&"",""),"")'),
                  GEN)
        nums = (c('orders'), c('pcs'), c('gmv'), c('disc'), c('refund'), c('fee'), c('ad'), c('ship'), c('oth'), c('qout'), c('qret'))
        has = 'OR(' + ','.join(f'N({x})<>0' for x in nums[2:]) + ')'
        qty = f'OR(N({c("qout")})<>0,N({c("qret")})<>0)'
        f = {
            'net': (f'=IF(AND({tr(c("gmv"))}="",{tr(c("disc"))}="",{tr(c("refund"))}=""),"",'
                    f'ROUND(N({c("gmv")})-N({c("disc")})-N({c("refund")}),2))'),
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            's_i': '=' + idx(c('store'), '店铺'),
            'co_i': f'=IF({s}=0,0,INDEX(店铺公司序,{s}))',
            'cat_i': '=' + idx(c('cat'), '商品类别'),
            'wh_i': '=' + idx(c('wh'), '仓库'),
            'ok': f'=IF(AND({c("date_u")}>=开账日,{mon(c("date_u"), "开账日")}<={N_MON},{c("err")}=0,{has}),1,0)',
            'mi': f'=IF({c("ok")}=1,{mon(c("date_u"), "开账日")},0)',
            'pc': f'=IF(AND({c("ok")}=1,{c("cat_i")}>0,{c("wh_i")}>0,{qty}),{c("wh_i")}*100+{c("cat_i")},0)',
            'qn': f'=IF({c("pc")}>0,N({c("qout")})-N({c("qret")}),0)',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天平台还没结的填在【店铺】期初未结算）') + [
            (f'{tr(c("store"))}=""', '没填店铺'),
            (f'{s}=0', '店铺不在【店铺】表'),
            (f'INDEX(店铺有效,{s})=0', '【店铺】表这家店那一行有问题（看那边的红字）'),
            (f'NOT({numok(*nums)})', '金额、数量要填数字'),
            (f'NOT({has})', '没有金额也没有数量'),
            (f'AND({qty},{tr(c("cat"))}="")', '有出库数量要选商品类别'),
            (f'AND({tr(c("cat"))}<>"",{c("cat_i")}=0)', '商品类别不在【基础资料】⑥'),
            (f'AND({qty},{tr(c("wh"))}="")', '发货仓库没填（【店铺】也没设）'),
            (f'AND({tr(c("wh"))}<>"",{c("wh_i")}=0)', '发货仓库不在【基础资料】② 仓库'),
            (f'AND({tr(c("cat"))}<>"",NOT({qty}))', '注意：选了商品类别却没填出库数量'),
            (f'N({c("disc")})+N({c("refund")})>N({c("gmv")})', '注意：优惠、退款比销售额还多'),
            (f'AND(N({c("net")})>0,N({c("fee")})>N({c("net")}))', '注意：平台扣点比净销售额还多'),
            (f'{tr("INDEX(" + rng(DP, DPc["state"], R0, DP1) + "," + s + ")")}="停用"', '注意：这家店已经停用'),
            (f'AND(ISNUMBER(INDEX({rng(DP, DPc["opend"], R0, DP1)},{s})),{c("date_u")}<INDEX({rng(DP, DPc["opend"], R0, DP1)},{s}))',
             '注意：日期早于这家店的开店日期'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("store"))}="",' + ','.join(f'{tr(x)}=""' for x in nums if x != c('fee'))
                     + f',{tr(c("cat"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, XS_HIDDEN, {'net': MONEY, 'date_u': DATE, 'qn': GEN})
    finish(ws, C, XS_HIDDEN, C['tip'], XS1, last)
    print_to_last(ws, [C['date'], C['store'], C['gmv']], C['err'], last, XS1)
    dv(ws, '=L_店铺', f'{C["store"]}{R0}:{C["store"]}{XS1}', warn=True)
    dv(ws, '=L_商品类别', f'{C["cat"]}{R0}:{C["cat"]}{XS1}', warn=True)
    dv(ws, '=L_仓库', f'{C["wh"]}{R0}:{C["wh"]}{XS1}')


# ===================================================================== 平台账单
def _zd(ws):
    C = ZDc
    last = list_sheet(ws, ZD_SPEC, C, ZD_INPUT, ZD_HIDDEN, ZD1, f'{CO} · 平台账单（店铺结算账户（钱包）的流水，按日或按月汇总一行）',
                      '照平台的账单／资金流水（支付宝账单、抖店结算账单、拼多多货款账户、京东钱包…）按日或按月汇总一行：结算货款＝订单结算进钱包的（扣费以前），'
                      '平台扣费＝佣金、技术服务费，售后退款＝结算以后又退给买家、从钱包扣回的，推广充值／扣费＝从钱包付的推广费、快递费（销售汇总记了消耗的），'
                      '其他扣款（罚款、违约金、运费险）、其他收入（平台补贴、奖励、赔付）直接算利润，保证金：交进去填正数、退回来填负数。'
                      '钱包变动（灰）自动算，记在这家店的结算账户上。结算净额（结算货款－平台扣费－售后退款）冲应收平台款（未结算）。'
                      '钱包提现到银行在资金台帐记一行内部转账（不要记在这里）。平台只给结算净额的，结算货款填净额、平台扣费填 0，销售汇总的平台扣点照实际扣的填。',
                      {'date': 15, 'store': 16, 'settle': 13, 'pfee': 12, 'refund': 11, 'adpay': 13, 'pen': 12, 'pinc': 12, 'dep': 12,
                       'wchg': 13, 'wallet': 14, 'note': 14, 'tip': 40},
                      'C4', TAB_BLUE, note_h=104, hdr_h=60, fmts=dict({'date': DATE_CN}, **{k: MONEY for k in ZD_MONEY}))
    for r in range(R0, ZD1 + 1):
        c = lambda k: f'{C[k]}{r}'
        s = c('s_i')
        nums = [c(k) for k in ZD_MONEY]
        has = 'OR(' + ','.join(f'N({x})<>0' for x in nums) + ')'
        f = {
            'wchg': (f'=IF(AND({",".join(tr(x) + chr(61) + chr(34) * 2 for x in nums)}),"",ROUND(N({c("settle")})-N({c("pfee")})'
                     f'-N({c("refund")})-N({c("adpay")})-N({c("pen")})+N({c("pinc")})-N({c("dep")}),2))'),
            'wallet': f'=IF({s}=0,"",IF({c("acc_i")}=0,"（没设）",INDEX(账户,{c("acc_i")})&""))',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            's_i': '=' + idx(c('store'), '店铺'),
            'co_i': f'=IF({s}=0,0,INDEX(店铺公司序,{s}))',
            'acc_i': f'=IF({s}=0,0,INDEX(店铺钱包序,{s}))',
            'aco_i': f'=IF({c("acc_i")}=0,0,INDEX(账户公司序,{c("acc_i")}))',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{mon(c("date_u"), "开账日")}<={N_MON},{c("err")}=0,{has}),1,0)',
            'mi': f'=IF({c("ok")}=1,{mon(c("date_u"), "开账日")},0)',
            'snet': f'=IF({c("ok")}=1,ROUND(N({c("settle")})-N({c("pfee")})-N({c("refund")}),2),0)',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的钱包余额填在【基础资料】④ 期初余额）') + [
            (f'{tr(c("store"))}=""', '没填店铺'),
            (f'{s}=0', '店铺不在【店铺】表'),
            (f'INDEX(店铺有效,{s})=0', '【店铺】表这家店那一行有问题（看那边的红字）'),
            (f'{c("acc_i")}=0', '这家店没设结算账户：先到【店铺】填（回款直接进银行的，在资金台帐记「店铺回款」）'),
            (f'{c("aco_i")}=0', '结算账户在【基础资料】④ 没设所属公司'),
            (f'NOT({numok(*nums)})', '金额要填数字'),
            (f'NOT({has})', '没填金额'),
            (f'N({c("refund")})>N({c("settle")})', '注意：售后退款比结算货款还多'),
            (f'N({c("pfee")})>N({c("settle")})', '注意：平台扣费比结算货款还多'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("store"))}="",' + ','.join(f'{tr(x)}=""' for x in nums) + ')')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZD_HIDDEN, {'wchg': MONEY, 'wallet': None, 'date_u': DATE, 'snet': MONEY})
    finish(ws, C, ZD_HIDDEN, C['tip'], ZD1, last)
    print_to_last(ws, [C['date'], C['store'], C['settle']], C['err'], last, ZD1)
    dv(ws, '=L_店铺', f'{C["store"]}{R0}:{C["store"]}{ZD1}', warn=True)


# ===================================================================== 采购入库
def _cg(ws):
    C = CGc
    last = list_sheet(ws, CG_SPEC, C, CG_INPUT, CG_HIDDEN, CG1, f'{CO} · 采购入库（按供应商、商品类别，按日或按月汇总一行）',
                      '进货一行：日期、仓库（空着＝【基础资料】第一个仓库；库存和应付都算仓库所属的公司）、供应商、商品类别、数量、金额（含税）。'
                      '一批货几个类别的分几行；按月汇总的日期填月底。退货给供应商：数量、金额填负数。运费、装卸费要算进成本的，同一类别另起一行只填金额'
                      '（单价会变高）。要发票空着按【往来单位】的设置（发票汇总、往来单位的「未收票」只算要票的）。付款在资金台帐记「付货款」。不要在中间插行。',
                      {'date': 15, 'wh': 10, 'sup': 16, 'cat': 12, 'qty': 9, 'amt': 13, 'price': 10, 'co': 10, 'need': 8, 'note': 16, 'tip': 40},
                      'C4', TAB_BLUE, note_h=64, fmts={'date': DATE_CN, 'qty': GEN, 'amt': MONEY})
    for r in range(R0, CG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        w = c('wh_i')
        f = {
            'price': f'=IF(AND(ISNUMBER({c("qty")}),N({c("qty")})<>0,ISNUMBER({c("amt")})),ROUND({c("amt")}/{c("qty")},4),"")',
            'co': (f'=IF(OR({c("co_i")}=0,AND({tr(c("date"))}="",{tr(c("wh"))}="",{tr(c("sup"))}="",{tr(c("cat"))}="",'
                   f'{tr(c("qty"))}="",{tr(c("amt"))}="")),"",INDEX(公司,{c("co_i")})&"")'),
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'wh_i': f'=IF({tr(c("wh"))}="",IF(INDEX(仓库,1)&""<>"",1,0),{idx(c("wh"), "仓库")})',
            'co_i': f'=IF({w}=0,0,INDEX(仓库公司序,{w}))',
            'sup_i': '=' + idx(c('sup'), '单位'),
            'cat_i': '=' + idx(c('cat'), '商品类别'),
            'need_u': (f'=IF({tr(c("need"))}="是",1,IF({tr(c("need"))}="否",0,IF({c("sup_i")}>0,INDEX(单位要票,{c("sup_i")}),1)))'),
            'ok': f'=IF(AND({c("date_u")}>=开账日,{mon(c("date_u"), "开账日")}<={N_MON},{c("err")}=0,ISNUMBER({c("amt")})),1,0)',
            'mi': f'=IF({c("ok")}=1,{mon(c("date_u"), "开账日")},0)',
            'pc': f'=IF({c("ok")}=1,{w}*100+{c("cat_i")},0)',
        }
        sup_t = f'INDEX(单位类型码,MAX(1,{c("sup_i")}))'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的库存在【库存调整】填期初）') + [
            (f'AND({tr(c("wh"))}<>"",{w}=0)', '仓库不在【基础资料】② 仓库'),
            (f'{w}=0', '【基础资料】还没有仓库'),
            (f'{c("co_i")}=0', '这个仓库没设所属公司（【基础资料】②）'),
            (f'{tr(c("sup"))}=""', '没填供应商'),
            (f'{c("sup_i")}=0', '供应商不在【往来单位】表'),
            (f'INDEX(单位有效,{c("sup_i")})=0', '【往来单位】表这个单位那一行有问题'),
            (f'{tr(c("cat"))}=""', '没填商品类别'),
            (f'{c("cat_i")}=0', '商品类别不在【基础资料】⑥'),
            (f'NOT(ISNUMBER({c("amt")}))', '没填金额（要填数字）'),
            (f'AND({tr(c("qty"))}<>"",NOT(ISNUMBER({c("qty")})))', '数量要填数字'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
            (f'AND({sup_t}<>1,{sup_t}<>2)', '注意：这个单位的类型不是供应商'),
            (f'N({c("qty")})=0', '注意：只有金额没有数量（算进库存金额，这个类别的单价会变）'),
            (f'N({c("qty")})*N({c("amt")})<0', '注意：数量、金额一正一负'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("wh"))}="",{tr(c("sup"))}="",{tr(c("cat"))}="",{tr(c("qty"))}="",'
                     f'{tr(c("amt"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, CG_HIDDEN, {'price': '#,##0.00##', 'co': None, 'date_u': DATE})
    finish(ws, C, CG_HIDDEN, C['tip'], CG1, last)
    print_to_last(ws, [C['date'], C['sup'], C['amt']], C['err'], last, CG1)
    dv(ws, '=L_仓库', f'{C["wh"]}{R0}:{C["wh"]}{CG1}')
    dv(ws, '=L_单位', f'{C["sup"]}{R0}:{C["sup"]}{CG1}', warn=True)
    dv(ws, '=L_商品类别', f'{C["cat"]}{R0}:{C["cat"]}{CG1}', warn=True)
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{CG1}')


# ===================================================================== 库存调整
def _kc(ws):
    C = KCc
    last = list_sheet(ws, KC_SPEC, C, KC_INPUT, KC_HIDDEN, KC1, f'{CO} · 库存调整（开账期初、盘盈、盘亏、报损）',
                      '期初：开账那天每个仓库、每个商品类别的库存一行（数量、金额都要填，日期不用填）。盘点有差、报损：日期、仓库、类别、类型（盘盈／盘亏／报损）、'
                      '数量（填正数，盘亏、报损自动算减少），金额空着＝按那个月的加权平均单价算，也可以自己填。「其他」按填的正负数算。'
                      '盘亏、报损的成本记利润表「存货损失」（盘盈是负数）。仓库空着＝【基础资料】第一个仓库。不要在中间插行。',
                      {'date': 15, 'wh': 10, 'cat': 12, 'type': 8, 'qty': 9, 'amt': 13, 'co': 10, 'note': 18, 'tip': 40},
                      'D4', TAB_BLUE, note_h=64, fmts={'date': DATE_CN, 'qty': GEN, 'amt': MONEY})
    for r in range(R0, KC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        w, t = c('wh_i'), c('typ_i')
        tchain = '0'
        for n_, tn in reversed(list(enumerate(KC_TYPES, 1))):
            tchain = f'IF({tr(c("type"))}="{tn}",{n_},{tchain})'
        isq, isa = f'ISNUMBER({c("qty")})', f'ISNUMBER({c("amt")})'
        content = f'OR({tr(c("qty"))}<>"",{tr(c("amt"))}<>"")'
        f = {
            'co': (f'=IF(OR({c("co_i")}=0,AND({tr(c("date"))}="",{tr(c("wh"))}="",{tr(c("cat"))}="",{tr(c("type"))}="",'
                   f'{tr(c("qty"))}="",{tr(c("amt"))}="")),"",INDEX(公司,{c("co_i")})&"")'),
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'wh_i': f'=IF({tr(c("wh"))}="",IF(INDEX(仓库,1)&""<>"",1,0),{idx(c("wh"), "仓库")})',
            'co_i': f'=IF({w}=0,0,INDEX(仓库公司序,{w}))',
            'cat_i': '=' + idx(c('cat'), '商品类别'),
            'typ_i': f'={tchain}',
            'ok': (f'=IF(AND({c("err")}=0,{content},{t}>0,OR({t}=1,AND({c("date_u")}>=开账日,{mon(c("date_u"), "开账日")}<={N_MON}))),1,0)'),
            'mi': f'=IF(AND({c("ok")}=1,{t}>1),{mon(c("date_u"), "开账日")},0)',
            'pc': f'=IF({c("ok")}=1,{w}*100+{c("cat_i")},0)',
            'sq': f'=IF({c("ok")}=0,0,CHOOSE({t},ABS({c("qty")}),ABS({c("qty")}),-ABS({c("qty")}),-ABS({c("qty")}),{c("qty")}))',
            'sa': (f'=IF(OR({c("ok")}=0,NOT({isa})),0,CHOOSE({t},ABS({c("amt")}),ABS({c("amt")}),-ABS({c("amt")}),-ABS({c("amt")}),'
                   f'{c("amt")}))'),
            'hasamt': f'=IF(AND({c("ok")}=1,{isa}),1,0)',
        }
        f['tip'] = codechain([
            (f'{tr(c("type"))}=""', '类型没选（期初、盘盈、盘亏、报损、其他）'),
            (f'{t}=0', '类型只选 期初、盘盈、盘亏、报损、其他'),
            (f'AND({t}>1,{tr(c("date"))}<>"",{c("date_u")}=0)', DATE_BAD),
            (f'AND({t}>1,{c("date_u")}=0)', '没填日期'),
            (f'AND({t}>1,{c("date_u")}<开账日)', '（开账以前的，不算：开账那天的库存记「期初」）'),
            (f'AND({t}>1,{mon(c("date_u"), "开账日")}>{N_MON})', MON60),
            (f'AND({tr(c("wh"))}<>"",{w}=0)', '仓库不在【基础资料】② 仓库'),
            (f'{w}=0', '【基础资料】还没有仓库'),
            (f'{c("co_i")}=0', '这个仓库没设所属公司（【基础资料】②）'),
            (f'{tr(c("cat"))}=""', '没填商品类别'),
            (f'{c("cat_i")}=0', '商品类别不在【基础资料】⑥'),
            (f'NOT({isq})', '数量要填数字'),
            (f'AND({tr(c("amt"))}<>"",NOT({isa}))', '金额要填数字'),
            (f'AND({t}=1,NOT({isa}))', '期初要填金额'),
            (f'AND({t}=1,{tr(c("date"))}<>"")', '（期初：日期不用填，算在开账那天）'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("wh"))}="",{tr(c("cat"))}="",{tr(c("type"))}="",{tr(c("qty"))}="",'
                     f'{tr(c("amt"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, KC_HIDDEN, {'co': None, 'date_u': DATE, 'sq': GEN, 'sa': MONEY})
    finish(ws, C, KC_HIDDEN, C['tip'], KC1, last)
    print_to_last(ws, [C['cat'], C['type'], C['qty']], C['err'], last, KC1)
    dv(ws, '=L_仓库', f'{C["wh"]}{R0}:{C["wh"]}{KC1}')
    dv(ws, '=L_商品类别', f'{C["cat"]}{R0}:{C["cat"]}{KC1}', warn=True)
    dv(ws, ','.join(KC_TYPES), f'{C["type"]}{R0}:{C["type"]}{KC1}')


# ===================================================================== 资金台帐
def _zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行；平台钱包含'
                      '平台账单记到这一天的）。收支类别（淡绿）自动带：填了对方账户＝内部转账，填了店铺又是收入＝店铺回款，填了往来单位按单位的类型'
                      '（供应商＝付货款、快递物流＝店铺费用结算…），别的（工资、房租、税费…）从下拉选。店铺：店铺的费用、保证金、回款要选；往来单位：付货款、往来、'
                      '借款要选。归属公司（淡绿）＝店铺的公司，没店铺按往来单位的默认公司，再没有＝账户的公司：用别家公司的账户付的，自动记两家公司的内部往来。'
                      '钱包提现到银行：钱包那个账户记一行支出，「对方账户」选银行（不用记两行）。红字的行钱照样算在账户上，分类算「待查」。不要在中间插行。',
                      {'date': 15, 'acct': 14, 'memo': 22, 'inc': 13, 'out': 13, 'bal': 14, 'cat': 14, 'store': 14, 'party': 14, 'gco': 11,
                       'peer': 14, 'note': 14, 'tip': 40},
                      'D4', TAB_BLUE, note_h=104, hdr_h=60, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY})
    first = lambda t: f'IFERROR(INDEX(类别,MATCH({t},类别类型码,0))&"","")'
    lastc = lambda t: f'IFERROR(LOOKUP(2,1/(类别类型码={t}),类别)&"","")'
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        s, p = c('s_i'), c('p_i')
        content = f'OR({tr(c("date"))}<>"",N({c("inc")})<>0,N({c("out")})<>0)'
        out_ = f'N({c("out")})>0'
        ptype = f'INDEX(单位类型码,MAX(1,{p}))'
        bychoice = (f'CHOOSE({ptype}+1,"",{first(2)},{first(5)},IF({out_},{lastc(9)},{first(9)}),{first(7)},'
                    f'IF({out_},{lastc(8)},{first(8)}),{first(7)})')
        calc_cell(ws, r, C['cat'], (f'=IF(NOT({content}),"",IF({tr(c("peer"))}<>"",{first(10)},IF(AND({tr(c("store"))}<>"",N({c("inc")})>0),'
                                    f'{first(1)},IF({p}>0,{bychoice},""))))'), GEN)
        dco = f'INDEX(单位默认公司序,MAX(1,{p}))'
        calc_cell(ws, r, C['gco'], (f'=IF(NOT({content}),"",IF({sv(s)},INDEX(公司,INDEX(店铺公司序,{s}))&"",IF(AND({p}>0,{dco}>0),'
                                    f'INDEX(公司,{dco})&"",IF({c("aco_i")}>0,INDEX(公司,{c("aco_i")})&"",""))))'), GEN)
        pi = idx(c('peer'), '账户')
        gt = idx(c('gco'), '公司')
        ct = c('ct')
        bad_cls = (f'OR(AND({tr(c("store"))}<>"",NOT({sv(s)})),AND({tr(c("party"))}<>"",NOT({pv(p)})),'
                   f'AND(OR({ct}={CT["店铺回款"]},{ct}={CT["保证金"]}),NOT({sv(s)})),AND(OR({ct}={CT["付货款"]},{ct}={CT["往来"]}),NOT({pv(p)})),'
                   f'AND({ct}={CT["费用"]},{c("item")}=0),AND({ct}={CT["内部转账"]},OR({c("peer_i")}=0,{c("pco_i")}=0)),'
                   f'AND({ct}<>{CT["内部转账"]},{tr(c("peer"))}<>""),AND({ct}<>{CT["内部转账"]},{tr(c("gco"))}<>"",{gt}=0))')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acc_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)&""<>"",1,0),{idx(c("acct"), "账户")})',
            'aco_i': f'=IF({c("acc_i")}=0,0,INDEX(账户公司序,{c("acc_i")}))',
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            's_i': '=' + idx(c('store'), '店铺'),
            'p_i': '=' + idx(c('party'), '单位'),
            'peer_i': f'=IF({pi}={c("acc_i")},0,{pi})',
            'pco_i': f'=IF({c("peer_i")}=0,0,INDEX(账户公司序,{c("peer_i")}))',
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{mon(c("date_u"), "开账日")}<={N_MON},{c("acc_i")}>0,{c("aco_i")}>0,'
                   f'{numok(c("inc"), c("out"))},OR(N({c("inc")})<>0,N({c("out")})<>0),OR(N({c("inc")})=0,N({c("out")})=0)),1,0)'),
            'mi': f'=IF({c("ok")}=1,{mon(c("date_u"), "开账日")},0)',
            'net': f'=IF({c("ok")}=1,ROUND(N({c("inc")})-N({c("out")}),2),0)',
            'item': f'=IF(AND({ct}={CT["费用"]},{c("cat_i")}>0),INDEX(类别项目码,{c("cat_i")}),0)',
            'eff': f'=IF(OR({c("ok")}=0,{ct}=0),0,IF({bad_cls},0,{ct}))',
            'gco_i': (f'=IF(OR({c("eff")}=0,{c("eff")}={CT["内部转账"]}),{c("aco_i")},IF({sv(s)},INDEX(店铺公司序,{s}),'
                      f'IF({gt}>0,{gt},{c("aco_i")})))'),
        }
        stco = f'INDEX(店铺公司序,MAX(1,{s}))'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】④ 期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acc_i")}=0)', '账户不在【基础资料】④ 资金账户'),
            (f'{c("acc_i")}=0', '【基础资料】还没有账户'),
            (f'{c("aco_i")}=0', '这个账户没设所属公司（【基础资料】④）'),
            (f'NOT({numok(c("inc"), c("out"))})', '收入、支出要填数字'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({tr(c("peer"))}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（工资、房租、税费…从下拉选）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】⑤'),
            (f'AND({tr(c("store"))}<>"",{s}=0)', '店铺不在【店铺】表'),
            (f'AND({tr(c("store"))}<>"",NOT({sv(s)}))', '【店铺】表这家店那一行有问题'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'AND({ct}={CT["内部转账"]},{c("peer_i")}=0)', '内部转账要选对方账户'),
            (f'AND({ct}<>{CT["内部转账"]},{c("peer_i")}>0)', '填了对方账户的，收支类别要选内部转账'),
            (f'AND({ct}={CT["内部转账"]},{c("pco_i")}=0)', '对方账户没设所属公司（【基础资料】④）'),
            (f'AND(OR({ct}={CT["店铺回款"]},{ct}={CT["保证金"]}),{tr(c("store"))}="")', '店铺回款、保证金要选店铺'),
            (f'AND(OR({ct}={CT["付货款"]},{ct}={CT["往来"]}),{tr(c("party"))}="")', '付货款、往来要选往来单位'),
            (f'AND({ct}={CT["费用"]},{c("item")}=0)', '这个类别是「费用」却没设利润表项目（【基础资料】⑤）'),
            (f'AND({ct}<>{CT["内部转账"]},{tr(c("gco"))}<>"",{gt}=0)', '归属公司不在【基础资料】① 公司'),
            (f'AND({ct}={CT["内部转账"]},OR({tr(c("store"))}<>"",{tr(c("party"))}<>""))', '注意：内部转账不用填店铺、往来单位（不算）'),
            (f'AND({sv(s)},{gt}>0,{gt}<>{stco})', '注意：店铺是别家公司的，归属公司按店铺的公司算'),
            (f'AND({ct}={CT["付货款"]},INDEX(单位类型码,MAX(1,{p}))<>1,INDEX(单位类型码,MAX(1,{p}))<>2)', '注意：付货款的单位不是供应商类型'),
            (f'AND({ct}={CT["店铺回款"]},N({c("out")})>0)', '注意：店铺回款记在支出栏（退回平台的？）'),
            (f'AND({c("eff")}={CT["内部转账"]},{c("pco_i")}<>{c("aco_i")})', '（转到别家公司的账户：自动记两家公司的内部往来）'),
            (f'AND({c("eff")}>0,{c("gco_i")}<>{c("aco_i")})', '（用别家公司的账户收付：自动记两家公司的内部往来）'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("acct"))}="",{tr(c("memo"))}="",N({c("inc")})=0,N({c("out")})=0,'
                     f'{tr(c("store"))}="",{tr(c("party"))}="",{tr(c("peer"))}="")'))
        f['err'] = err_flag(c('tip'))
        a = c('acc_i')
        f['bal'] = (f'=IF({c("ok")}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acc_i"]}${R0}:{C["acc_i"]}{r},{a})'
                    f'-SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["peer_i"]}${R0}:{C["peer_i"]}{r},{a},${C["eff"]}${R0}:{C["eff"]}{r},{CT["内部转账"]})'
                    f'+SUMIFS({zd_("wchg")},{zd_("acc_i")},{a},{zd_("mi")},">0",{zd_("date_u")},"<="&{c("date_u")}),2))')
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'bal': MONEY})
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_店铺', f'{C["store"]}{R0}:{C["store"]}{ZJ1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{ZJ1}', warn=True)
    dv(ws, '=L_公司', f'{C["gco"]}{R0}:{C["gco"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 对账登记
def _dz(ws):
    C = DZc
    last = list_sheet(ws, DZ_SPEC, C, DZ_INPUT, DZ_HIDDEN, DZ1, f'{CO} · 对账登记（银行、钱包余额，平台待结算，供应商对账单）',
                      '拿到对账单、看到平台显示的余额就登一行，跟账上记到那一天的数比：① 账户：银行对账单余额、平台钱包（支付宝、货款账户）显示的余额；'
                      '② 店铺：平台后台显示的「待结算」金额，跟这家店的未结算（应收平台款）比；③ 供应商：供应商对账单上我们欠他的（公司空着＝几家公司合起来）。'
                      '账户、店铺、供应商一行只填一个。差额＝我方－对方，对不上的橙色提示：查漏记、重复记（平台对账、资金汇总、应付供应商表也会列出来）。',
                      {'date': 15, 'acct': 16, 'store': 16, 'party': 14, 'co': 12, 'theirs': 13, 'note': 16, 'obj': 26, 'ours': 13,
                       'diff': 13, 'tip': 44},
                      'B4', TAB_PURPLE, note_h=64, fmts={'date': DATE_CN, 'theirs': MONEY})
    for r in range(R0, DZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        a, s, p, co, d = c('acc_i'), c('s_i'), c('p_i'), c('co_i'), c('date_u')
        n_obj = f'(({tr(c("acct"))}<>"")+({tr(c("store"))}<>"")+({tr(c("party"))}<>""))'
        ap_all = party_ap(p, None, d)
        ap_co = party_ap(p, co, d)
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acc_i': '=' + idx(c('acct'), '账户'),
            's_i': '=' + idx(c('store'), '店铺'),
            'p_i': '=' + idx(c('party'), '单位'),
            'co_i': '=' + idx(c('co'), '公司'),
            'kind': f'=IF({n_obj}<>1,0,IF({tr(c("acct"))}<>"",1,IF({tr(c("store"))}<>"",2,3)))',
            'ok': (f'=IF(AND({d}>0,{d}>=开账日-1,{mon(d, "开账日")}<={N_MON},{c("kind")}>0,IF({c("kind")}=1,{a}>0,IF({c("kind")}=2,{sv(s)},{pv(p)})),'
                   f'ISNUMBER({c("theirs")}),OR({tr(c("co"))}="",{co}>0)),1,0)'),
            'mi': f'=IF(AND({c("ok")}=1,{d}>=开账日),{mon(d, "开账日")},0)',
            'obj': (f'=IF({c("kind")}=1,"账户："&{tr(c("acct"))},IF({c("kind")}=2,"店铺待结算："&{tr(c("store"))},IF({c("kind")}=3,'
                    f'"供应商："&{tr(c("party"))}&IF({tr(c("co"))}<>""," · "&{tr(c("co"))},""),"")))'),
            'ours': (f'=IF({c("ok")}=0,"",ROUND(IF({c("kind")}=1,{acct_bal(f"MAX(1,{a})", d)},IF({c("kind")}=2,{store_unset(f"MAX(1,{s})", d)},'
                     f'IF({co}>0,{ap_co},{ap_all}))),2))'),
            'diff': f'=IF({c("ok")}=0,"",ROUND({c("ours")}-{c("theirs")},2))',
            'bad': f'=IF(AND({c("ok")}=1,ABS(N({c("diff")}))>0.005),1,0)',
        }
        f['tip'] = codechain(datechk(c('date'), d, '没填日期') + [
            (f'{d}<开账日-1', '（开账前一天以前的，不算）'),
            (f'{mon(d, "开账日")}>{N_MON}', MON60),
            (f'{n_obj}=0', '账户、店铺、供应商要填一个'),
            (f'{n_obj}>1', '账户、店铺、供应商只填一个'),
            (f'AND({tr(c("acct"))}<>"",{a}=0)', '账户不在【基础资料】④ 资金账户'),
            (f'AND({tr(c("store"))}<>"",{s}=0)', '店铺不在【店铺】表'),
            (f'AND({tr(c("store"))}<>"",NOT({sv(s)}))', '【店铺】表这家店那一行有问题'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '供应商不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'AND({tr(c("co"))}<>"",{co}=0)', '公司不在【基础资料】① 公司'),
            (f'{tr(c("theirs"))}=""', '没填对方余额'),
            (f'NOT(ISNUMBER({c("theirs")}))', '对方余额要填数字'),
            (f'AND({tr(c("co"))}<>"",{c("kind")}<>3)', '注意：公司只有供应商才用（不算）'),
            (f'ABS(N({c("diff")}))>0.005', '注意：跟对方余额对不上（看差额，查漏记、重复记）'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("acct"))}="",{tr(c("store"))}="",{tr(c("party"))}="",{tr(c("theirs"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, DZ_HIDDEN, {'date_u': DATE, 'obj': None, 'ours': MONEY, 'diff': MONEY})
    finish(ws, C, DZ_HIDDEN, C['tip'], DZ1, last)
    print_to_last(ws, [C['date'], C['theirs']], C['err'], last, DZ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{DZ1}')
    dv(ws, '=L_店铺', f'{C["store"]}{R0}:{C["store"]}{DZ1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{DZ1}', warn=True)
    dv(ws, '=L_公司', f'{C["co"]}{R0}:{C["co"]}{DZ1}')
    cf_remind(ws, f'{C["diff"]}{R0}:{C["diff"]}{DZ1}', f'ABS(N(${C["diff"]}{R0}))>0.005')


# ===================================================================== 期初余额
def _qc(ws):
    C = QCc
    last = list_sheet(ws, QC_SPEC, C, QC_INPUT, QC_HIDDEN, QC1, f'{CO} · 期初余额（开账那天的应付、往来、借款、实收资本）',
                      '开账那天的余额一项一行（账户余额在【基础资料】④，店铺的未结算、保证金在【店铺】，库存在【库存调整】填「期初」）：'
                      '应付账款＝欠供应商的（预付填负数，要选往来单位）；其他往来＝对方欠我们的填正数、我们欠对方的填负数（要选往来单位）；短期借款＝欠的本金；'
                      '店铺费用＝预付的推广费填正数、欠快递公司的填负数；内部往来＝别的公司欠这家的填正数（几家公司加起来要是 0）；实收资本。'
                      '每家公司开账的未分配利润＝资产－负债－实收资本，自动倒算。',
                      {'item': 12, 'co': 12, 'party': 16, 'amt': 14, 'note': 24, 'tip': 40},
                      'B4', TAB_GRAY, note_h=64, fmts={'amt': MONEY})
    for r in range(R0, QC1 + 1):
        c = lambda k: f'{C[k]}{r}'
        it, p = c('it'), c('p_i')
        tchain = '0'
        for n_, tn in reversed(list(enumerate(QC_ITEMS, 1))):
            tchain = f'IF({tr(c("item"))}="{tn}",{n_},{tchain})'
        f = {
            'it': f'={tchain}',
            'co_i': '=' + idx(c('co'), '公司'),
            'p_i': '=' + idx(c('party'), '单位'),
            'ok': f'=IF(AND({c("err")}=0,{tr(c("item"))}<>""),1,0)',
        }
        f['tip'] = codechain([
            (f'{tr(c("item"))}=""', '项目没选'),
            (f'{it}=0', '项目只选 ' + '、'.join(QC_ITEMS)),
            (f'{tr(c("co"))}=""', '公司没选'),
            (f'{c("co_i")}=0', '公司不在【基础资料】① 公司'),
            (f'AND(OR({it}=1,{it}=2),{tr(c("party"))}="")', '应付账款、其他往来要选往来单位'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({tr(c("party"))}<>"",NOT({pv(p)}))', '【往来单位】表这个单位那一行有问题'),
            (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字'),
            (f'AND({it}>2,{tr(c("party"))}<>"")', '（往来单位只是备注：这一项按公司算）'),
        ], empty_if=f'AND({tr(c("item"))}="",{tr(c("co"))}="",{tr(c("party"))}="",{tr(c("amt"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, QC_HIDDEN)
    finish(ws, C, QC_HIDDEN, C['tip'], QC1, last)
    print_to_last(ws, [C['item'], C['amt']], C['err'], last, QC1)
    dv(ws, ','.join(QC_ITEMS), f'{C["item"]}{R0}:{C["item"]}{QC1}')
    dv(ws, '=L_公司', f'{C["co"]}{R0}:{C["co"]}{QC1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{QC1}', warn=True)


# ===================================================================== 发票登记
def _fp(ws):
    C = FPc
    last = list_sheet(ws, FP_SPEC, C, FP_INPUT, FP_HIDDEN, FP1, f'{CO} · 发票登记（一张一行，或者一个月汇总一行）',
                      '开出去的（销项）、收到的（进项）发票登一行，也可以一个月按公司汇总一行（张数、金额、税额填合计）。公司空着＝按店铺（销项）、往来单位的默认公司（进项）。'
                      '进项要填供应商（往来单位）：往来单位的「未收票」＝要票的采购－收到的票。价税合计（淡绿）＝金额＋税额，可以直接改填。'
                      '发票汇总按公司、按月统计，并算出「没开票的收入」（净销售额－销项价税合计，报税时无票收入也要申报）。不要在中间插行。',
                      {'date': 15, 'dir': 7, 'co': 11, 'store': 14, 'party': 14, 'no': 16, 'cnt': 6, 'amt': 13, 'tax': 11, 'total': 13,
                       'note': 14, 'tip': 40},
                      'C4', TAB_PURPLE, note_h=64, fmts={'date': DATE_CN, 'cnt': GEN, 'amt': MONEY, 'tax': MONEY, 'no': '@'})
    for r in range(R0, FP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        s, p, dd = c('s_i'), c('p_i'), c('d_i')
        calc_cell(ws, r, C['total'], f'=IF(AND({tr(c("amt"))}="",{tr(c("tax"))}=""),"",ROUND(N({c("amt")})+N({c("tax")}),2))', MONEY)
        dco = f'INDEX(单位默认公司序,MAX(1,{p}))'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'd_i': f'=IF({tr(c("dir"))}="销项",1,IF({tr(c("dir"))}="进项",2,0))',
            's_i': '=' + idx(c('store'), '店铺'),
            'p_i': '=' + idx(c('party'), '单位'),
            'co_i': (f'=IF({tr(c("co"))}<>"",{idx(c("co"), "公司")},IF({sv(s)},INDEX(店铺公司序,{s}),IF(AND({pv(p)},{dco}>0),{dco},0)))'),
            'ok': (f'=IF(AND({c("err")}=0,{c("date_u")}>=开账日,{mon(c("date_u"), "开账日")}<={N_MON},'
                   f'OR(N({c("amt")})<>0,N({c("tax")})<>0,N({c("total")})<>0)),1,0)'),
            'mi': f'=IF({c("ok")}=1,{mon(c("date_u"), "开账日")},0)',
            'tot': f'=IF({c("ok")}=1,N({c("total")}),0)',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算）') + [
            (f'{tr(c("dir"))}=""', '方向没选（销项、进项）'),
            (f'{dd}=0', '方向只选 销项 或 进项'),
            (f'AND({tr(c("store"))}<>"",{s}=0)', '店铺不在【店铺】表'),
            (f'AND({tr(c("party"))}<>"",{p}=0)', '往来单位不在【往来单位】表'),
            (f'AND({tr(c("co"))}<>"",{c("co_i")}=0)', '公司不在【基础资料】① 公司'),
            (f'{c("co_i")}=0', '公司没选（店铺、往来单位也看不出是哪家公司）'),
            (f'NOT({numok(c("cnt"), c("amt"), c("tax"), c("total"))})', '张数、金额要填数字'),
            (f'AND(N({c("amt")})=0,N({c("tax")})=0,N({c("total")})=0)', '没填金额'),
            (f'AND({dd}=2,{tr(c("party"))}="")', '注意：进项没填供应商（往来单位的未收票算不到）'),
            (f'ABS(N({c("amt")})+N({c("tax")})-N({c("total")}))>0.05', '注意：金额＋税额≠价税合计'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("dir"))}="",{tr(c("co"))}="",{tr(c("store"))}="",{tr(c("party"))}="",'
                     f'{tr(c("amt"))}="",{tr(c("tax"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, FP_HIDDEN, {'date_u': DATE, 'tot': MONEY})
    finish(ws, C, FP_HIDDEN, C['tip'], FP1, last)
    print_to_last(ws, [C['date'], C['amt'], C['total']], C['err'], last, FP1)
    dv(ws, '销项,进项', f'{C["dir"]}{R0}:{C["dir"]}{FP1}')
    dv(ws, '=L_公司', f'{C["co"]}{R0}:{C["co"]}{FP1}')
    dv(ws, '=L_店铺', f'{C["store"]}{R0}:{C["store"]}{FP1}', warn=True)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{FP1}', warn=True)
