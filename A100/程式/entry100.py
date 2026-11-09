"""Build A100-1_录入本.xlsx (entry book) for an elevator company (销售安装、维修保养、配件):
基础资料 (settings, 3 invoicing companies + tax rates, 20 fund accounts, 收支类别), 客户, 供应商, 资金台帐 (every account mixed,
running balance), 销售安装合同 / 维保合同 / 采购合同 (each row follows its own 应收应付, 收付款, 发票, 质保金 as of 截止日期),
电梯台账, 收费单 (维修、配件销售), 配件单 (配件采购，买了就用，不做进销存), 应收应付调整, and the two invoice sheets that take the
电子税务局 export pasted as it is. The report book (A100-2) adds everything up for the dates picked on its 首页."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout100 import *
from presets100 import *
from calc100 import esc, tr, key_of, idx, mod_index, mod_name, rate_of, ms_own, wb_months, wb_cnt, wb_y, wb_n, wb_amt

DATE_CN = 'yyyy"年"m"月"d"日"'
GEN = 'General'
MONEY0 = '#,##0.00;[Red]-#,##0.00;0.00'
RATE = '0%'
PCT1 = '0.0%'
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


def dv(ws, formula1, sqref, warn=False, prompt=None, stop=True):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = stop or warn
    if warn:
        d.errorStyle = 'warning'
        d.error = '不在清单里：先到【客户】【供应商】【基础资料】加上，不然汇总表找不到它'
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


def pct(x):
    return f'IF(ISNUMBER({x}),IF({x}>1,{x}/100,{x}),0)'


def datechk(d, du, missing, before=None):
    """checks of a date cell d (du = its helper: the day, 0 when not a date)"""
    out = [(f'AND({tr(d)}<>"",{du}=0)', '日期不对（要填真的日期，例如 2026-10-8）'),
           (f'{du}=0', missing)]
    if before:
        out.append((f'{du}<开账日', before))
    return out


def optdate(d):
    return f'AND({tr(d)}<>"",NOT(ISNUMBER({d})))'


# ===================================================================== item lookups (合同号／单号 → 账目)
SIDE_SHEETS = {1: [('xa', '销售合同键'), ('wb', '维保合同键'), ('sf', '收费单键')], 2: [('ca', '采购合同键'), ('pj', '配件单键')]}


def pos(key, name):
    return f'IF({key}="",0,IFERROR(MATCH({esc(key)},{name},0),0))'


def item_attr(side, q1, q2, q3, attr):
    """attribute of the 账目 a 关联单号 points at, from the match positions q1..q3 (0 = not found):
    attr in ik (账目键), pi (单位序), mod (模块序), co (公司序), con (1 = it is a contract)"""
    if side == 1:
        t = {'ik': ('销售合同键', '维保合同键', '收费单归属键'), 'pi': ('销售合同客户', '维保合同客户', '收费单客户'),
             'mod': ('1', '2', '收费单模块'), 'co': ('销售合同公司', '维保合同公司', '收费单公司'), 'con': ('1', '1', '收费单挂合同')}[attr]
        a, b, c = t
        g = lambda name, p: name if name.isdigit() else f'INDEX({name},{p})'
        zero = '""' if attr == 'ik' else '0'
        return f'IF({q1}>0,{g(a, q1)},IF({q2}>0,{g(b, q2)},IF({q3}>0,{g(c, q3)},{zero})))'
    t = {'ik': ('采购合同键', '配件单归属键'), 'pi': ('采购合同供应商', '配件单供应商'), 'mod': ('采购合同模块', '配件单模块'),
         'co': ('采购合同公司', '配件单公司'), 'con': ('1', '配件单挂合同')}[attr]
    a, b = t
    g = lambda name, p: name if name.isdigit() else f'INDEX({name},{p})'
    zero = '""' if attr == 'ik' else '0'
    return f'IF({q1}>0,{g(a, q1)},IF({q2}>0,{g(b, q2)},{zero}))'


def positions(side, key):
    """match positions of a key on the sheets of one side: AR 销售合同, 维保合同, 收费单; AP 采购合同, 配件单"""
    names = [n for _, n in SIDE_SHEETS[side]]
    return [pos(key, n) for n in names] + (['0'] if side == 2 else [])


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
    _zj(s[ZJ])
    _xa(s[XA])
    _wb(s[WB])
    _dt(s[DT])
    _ca(s[CA])
    _sf(s[SF])
    _pj(s[PJ])
    _tz(s[TZ])
    _fp(s[XX], '销项')
    _fp(s[JX], '进项')
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    names = {'提示': f"{q(MSG)}$A$2:$A$400"}
    for i, nm_ in enumerate(['开账日', '截止', '默认账期', '默认质保期', '销预付', '销到货', '销验收', '销质保', '采预付', '采到货',
                             '采验收', '采质保', '默认周期', '默认期初', '提醒天数']):
        names[nm_] = f"{q(JC)}${HC}${5 + i}"
    names.update({'公司': rng(JC, COc['name'], CO0, CO1), '公司全称': rng(JC, COc['full'], CO0, CO1),
                  '公司税1': rng(JC, COc['r1'], CO0, CO1), '公司税2': rng(JC, COc['r2'], CO0, CO1), '公司税3': rng(JC, COc['r3'], CO0, CO1),
                  '账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1), '账户公司序': rng(JC, 'T', ACC0, ACC1),
                  '类别': rng(JC, CATc['name'], CAT0, CAT1), '类别类型码': rng(JC, 'U', CAT0, CAT1), '类别模块码': rng(JC, 'V', CAT0, CAT1),
                  '类别模块': rng(JC, CATc['mod'], CAT0, CAT1)})
    for sh, p, r1 in ((KH, '客户', KH1), (GY, '供应商', GY1)):
        names[p] = rng(sh, PTc['name'], R0, r1)
        for k, n_ in (('nm_u', '开票名'), ('need_u', '要票'), ('term_u', '账期'), ('ncon', '合同数'), ('con1', '唯一合同')):
            names[p + n_] = rng(sh, PTc[k], R0, r1)
    for sh, C, r1, p, cols in (
            (XA, XAc, XA1, '销售合同', [('key', '键'), ('cus_i', '客户'), ('co_i', '公司'), ('need_u', '要票'), ('term_u', '账期'), ('ok', '有效'),
                                       ('no', '号'), ('cus', '客户名')]),
            (WB, WBc, WB1, '维保合同', [('key', '键'), ('cus_i', '客户'), ('co_i', '公司'), ('need_u', '要票'), ('term_u', '账期'), ('ok', '有效'),
                                       ('no', '号'), ('cus', '客户名'), ('S', '起'), ('E', '止')]),
            (CA, CAc, CA1, '采购合同', [('key', '键'), ('sup_i', '供应商'), ('co_i', '公司'), ('mod_i', '模块'), ('need_u', '要票'),
                                       ('term_u', '账期'), ('ok', '有效'), ('no', '号')]),
            (SF, SFc, SF1, '收费单', [('key', '键'), ('own', '归属键'), ('cus_i', '客户'), ('mod_i', '模块'), ('co_i', '公司'), ('lt', '挂合同'),
                                     ('need_u', '要票'), ('term_u', '账期')]),
            (PJ, PJc, PJ1, '配件单', [('key', '键'), ('own', '归属键'), ('sup_i', '供应商'), ('mod_i', '模块'), ('co_i', '公司'), ('lt', '挂合同'),
                                     ('need_u', '要票'), ('term_u', '账期')]),
            (DT, DTc, DT1, '电梯', [('no', '编号')])):
        for k, n_ in cols:
            names[p + n_] = rng(sh, C[k], R0, r1)

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
                  'L_公司': dyn(JC, COc['name'], CO0, CO1), 'L_客户': dyn(KH, PTc['name'], R0, KH1),
                  'L_供应商': dyn(GY, PTc['name'], R0, GY1), 'L_所属': f"{q(JC)}$W$5:$W$10"})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'Q')
    note(ws, '淡黄格手填、灰格自动。先填开账日期（从这一天开始用这套帐）；截止日期空着＝今天（合同表右边的应收、已收、逾期、质保金都算到这一天，'
             '要看月底的可以填月底那天，看完清空）。开票公司：三家公司的简称、发票上的全称、纳税人类型和三个模块的默认税率（合同、收费单的税率按这里带出来，'
             '可以改）。资金账户最多 20 个，期初余额＝开账那天的余额；资金台帐「账户」空着＝第一个账户。收支类别的「类型」决定资金台帐怎么算：'
             '收客户款、付供应商款冲应收应付，费用、其他收入按模块统计，内部转账只在账户之间倒，往来款（股东、借款、押金）不算收支。', 'Q', height=78)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 44, 'B': 14, 'C': 2, 'D': 14, 'E': 30, 'F': 12, 'G': 13, 'H': 14, 'I': 13, 'J': 30, 'K': 30, 'L': 2, 'M': 13,
                'N': 11, 'O': 10, 'P': 30, 'Q': 26})
    section(ws, 3, '设置', 'A')
    section(ws, 3, '开票公司（最多 5 家）', 'D')
    section(ws, 11, '资金账户（最多 20 个）', 'D')
    section(ws, 3, '收支类别（资金台帐分类用）', 'M')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k in ('open', 'asof'):
            c.number_format = DATE_CN
        elif k in PCT_KEYS:
            c.number_format = PCT1
        ws.row_dimensions[row].height = 30 if len(SET_LABELS[k]) > 24 else 16
    ws[f'B{SET["name"]}'] = COMPANY or None
    ws[f'B{SET["open"]}'] = _datetime.date(2026, 1, 1)
    dv(ws, ','.join(CYC), f'B{SET["cyc"]}')
    dv(ws, '期初,期末', f'B{SET["tm"]}')
    b = lambda k: f'$B${SET[k]}'
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))', DATE),
               ('截止', f'=IF(ISNUMBER({b("asof")}),INT({b("asof")}),TODAY())', DATE),
               ('默认账期', f'=IF(ISNUMBER({b("term")}),{b("term")},3)', INT),
               ('默认质保期', f'=IF(ISNUMBER({b("wy")}),{b("wy")},12)', INT)]
    for k in PCT_KEYS:
        helpers.append((k, f'={pct(b(k))}', PCT1))
    t = tr(b('cyc'))
    helpers += [('默认周期', f'=IF({t}="月付",1,IF({t}="半年付",6,IF({t}="年付",12,3)))', INT),
                ('默认期初', f'=IF({tr(b("tm"))}="期初",1,0)', INT),
                ('提醒天数', f'=IF(N({b("warn")})>0,{b("warn")},30)', INT)]
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    # 开票公司
    heads(ws, 4, COc['name'], ['简称★', '全称（发票上的名称）', '纳税人类型', '销售安装税率', '维保税率', '配件税率', '备注', '提示'], height=36)
    for i in range(CO0, CO1 + 1):
        p = COMPANIES[i - CO0] if i - CO0 < len(COMPANIES) else (None,) * 7
        for k, v in zip(['name', 'full', 'ttype', 'r1', 'r2', 'r3', 'note'], p):
            c = inp(ws, i, COc[k], v, RATE if k in ('r1', 'r2', 'r3') else None)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{COc["name"]}{i}'
        rates = [f'{COc[k]}{i}' for k in ('r1', 'r2', 'r3')]
        auto(ws, i, COc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${COc["name"]}${CO0}:${COc["name"]}${CO1},{esc(a)})>1', '简称重复'),
            (f'{tr(COc["ttype"] + str(i))}=""', '注意：纳税人类型没选'),
            (f'OR({",".join(f"AND({x}<>{chr(34)}{chr(34)},NOT(ISNUMBER({x})))" for x in rates)})', '税率要填数字（13% 这样）'),
            (f'OR({",".join(f"AND(ISNUMBER({x}),{x}>=1)" for x in rates)})', '税率填 13% 这样（填了 13 会当成 1300%）'),
            (f'AND({tr(COc["ttype"] + str(i))}<>"待确认",OR({",".join(f"{x}={chr(34)}{chr(34)}" for x in rates)}))',
             '注意：有税率没填（合同、收费单要自己填税率）'),
            (f'{tr(COc["full"] + str(i))}=""', '注意：全称没填（贴发票时认不出是哪家公司开的、收的）'),
        ], empty_if=f'{a}=""'))
        ws.row_dimensions[i].height = 30
    dv(ws, ','.join(TAX_TYPES), f'{COc["ttype"]}{CO0}:{COc["ttype"]}{CO1}')
    dv(ws, RATE_TXT, f'{COc["r1"]}{CO0}:{COc["r3"]}{CO1}', stop=False)
    tip_rules(ws, COc['tip'], CO0, CO1)
    # 所属公司 dropdown list (companies + 个人) in hidden W5:W10
    for i in range(CO0, CO1 + 1):
        helper(ws, i, 'W', f'=IF({COc["name"]}{i}="","",{COc["name"]}{i})', None)
    helper(ws, 10, 'W', '个人')
    # 资金账户
    heads(ws, 12, ACCc['name'], ['账户名称', '所属公司\n（开票公司或个人）', '类型', '期初余额（开账那天）', '账号', '备注', '当前余额\n（到截止日）', '提示'],
          height=36)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    for i in range(ACC0, ACC1 + 1):
        p = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None,) * 6
        for k, v in zip(['name', 'co', 'type', 'open', 'no', 'note'], p):
            inp(ws, i, ACCc[k], v, MONEY if k == 'open' else None)
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        auto(ws, i, ACCc['bal'], f'=IF({a}="","",ROUND(N({ACCc["open"]}{i})+SUMIFS({zj("net")},{zj("acct_i")},{j},{zj("date_u")},"<="&截止)'
                                f'-SUMIFS({zj("net")},{zj("peer_i")},{j},{zj("date_u")},"<="&截止),2))', MONEY)
        coc = f'{ACCc["co"]}{i}'
        helper(ws, i, 'T', f'=IF(OR({a}="",{tr(coc)}="个人"),0,IFERROR(MATCH({esc(tr(coc))},公司,0),0))', INT)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},{esc(a)})>1', '账户名称重复（台帐只算在第一个）'),
            (f'{tr(coc)}=""', '注意：所属公司没选（资金汇总分不到公司）'),
            (f'AND({tr(coc)}<>"个人",T{i}=0)', '所属公司不在开票公司表（选开票公司的简称，或者「个人」）'),
            (f'{ACCc["type"]}{i}=""', '注意：类型没选'),
        ], empty_if=f'{a}=""'))
    helper(ws, 12, 'T', '公司序')
    dv(ws, '=L_所属', f'{ACCc["co"]}{ACC0}:{ACCc["co"]}{ACC1}')
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # 收支类别
    heads(ws, 4, CATc['name'], ['收支类别', '类型', '默认业务模块', '说明', '提示'], height=36)
    helper(ws, 4, 'U', '类型码')
    helper(ws, 4, 'V', '模块码')
    for i in range(CAT0, CAT1 + 1):
        p = CATS[i - CAT0] if i - CAT0 < len(CATS) else (None,) * 4
        for k, v in zip(['name', 'type', 'mod', 'note'], p):
            c = inp(ws, i, CATc[k], v)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        t_ = tr(f'{CATc["type"]}{i}')
        chain = '0'
        for n_, tname in reversed(list(enumerate(CAT_TYPES, 1))):
            chain = f'IF({t_}="{tname}",{n_},{chain})'
        helper(ws, i, 'U', f'=IF({a}="",0,{chain})', INT)
        helper(ws, i, 'V', f'={mod_index(CATc["mod"] + str(i))}', INT)
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${CATc["name"]}${CAT0}:${CATc["name"]}${CAT1},{esc(a)})>1', '类别重复（只认第一个）'),
            (f'U{i}=0', '类型要选（收客户款、付供应商款、费用、其他收入、内部转账、往来款）'),
            (f'AND({tr(CATc["mod"] + str(i))}<>"",V{i}=0)', '默认业务模块只选 销售安装、维修保养、配件、公共'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(MODS), f'{CATc["mod"]}{CAT0}:{CATc["mod"]}{CAT1}')
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    for c in (HC, 'T', 'U', 'V', 'W'):
        ws.column_dimensions[c].hidden = True


# ===================================================================== 客户、供应商
def _pt(ws, kind):
    kh = kind == 'kh'
    C = PTc
    r1 = KH1 if kh else GY1
    who = '客户' if kh else '供应商'
    heads_ = dict(PT_SPEC)
    heads_.update({'name': f'{who}名称（简称）★',
                   'open': '期初应收\n（开账时欠我们的）' if kh else '期初应付\n（开账时我们欠他的）',
                   'inv0': '期初未开票\n（开账前的、票还没开）' if kh else '期初未收票\n（开账前的、票还没来）',
                   'bal': '当前应收\n（到截止日）' if kh else '当前应付\n（到截止日）',
                   'od': '其中逾期\n（过了账期没收）' if kh else '其中到期没付\n（过了账期）',
                   'ret': '质保金未收' if kh else '质保金未付',
                   'ninv': '未开票\n（负数＝多开了）' if kh else '未收票\n（负数＝多收了）'})
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · {who}（录入本）', C['tip'])
    note(ws, (f'一个{who}一行，名称用平常记账的简称（合同、收费单、资金台帐都用它）。开票名称＝发票上的全称：贴进来的'
              f'{"销项" if kh else "进项"}发票按{"购方" if kh else "销方"}名称对{who}，先对开票名称、再对简称、再看全称里有没有简称。'
              f'要发票：要{"开票" if kh else "票"}的空着或选「是」，不要的选「否」——合同、{"收费单" if kh else "配件单"}的「要发票」空着就按这里，'
              f'不要发票的不进发票跟踪、发票汇总。账期（月）空着＝【基础资料】的默认账期（3 个月）。'
              f'期初{"应收" if kh else "应付"}、期初{"未开票" if kh else "未收票"}＝开账那天的数。右边灰格是到截止日期的'
              f'{"应收" if kh else "应付"}、逾期、质保金、{"未开票" if kh else "未收票"}（自动）。'), C['tip'], height=64)
    ws.freeze_panes = 'B4'
    for k, h in PT_SPEC:
        head(ws, 3, C[k], heads_[k], helper=k in PT_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {'A': 16, 'B': 30, 'C': 10, 'D': 9, 'E': 14, 'F': 14, 'G': 10, 'H': 13, 'I': 18, 'J': 14, 'K': 14, 'L': 13, 'M': 14,
                'N': 34})
    for r in range(R0, r1 + 1):
        for k in PT_INPUT:
            inp(ws, r, C[k], None, MONEY if k in ('open', 'inv0') else None)
    S = lambda sh, CC, k, R1: rng(sh, CC[k], R0, R1)
    if kh:
        cons = [(XA, XAc, XA1), (WB, WBc, WB1)]
        T, Tc, T1, pk, money = SF, SFc, SF1, 'cus_i', 'recv'
        stand = lambda: f'{S(SF, SFc, "lt", SF1)},0'
        F, Fc, F1 = XX, FPc, XX1
    else:
        cons = [(CA, CAc, CA1)]
        T, Tc, T1, pk, money = PJ, PJc, PJ1, 'sup_i', 'paid'
        stand = lambda: f'{S(PJ, PJc, "lk", PJ1)},""'
        F, Fc, F1 = JX, FPc, JX1
    sd = 1 if kh else 2
    tz = lambda k: S(TZ, TZc, k, TZ1)
    zj = lambda k: S(ZJ, ZJc, k, ZJ1)
    for r in range(R0, r1 + 1):
        n, i = f'{C["name"]}{r}', r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        con_sum = lambda col_, extra='': '+'.join(f'SUMIFS({S(sh, CC, col_, R1)},{S(sh, CC, pk, R1)},{i},{S(sh, CC, "ok", R1)},1{extra})'
                                                  for sh, CC, R1 in cons)
        con_need = lambda col_: '+'.join(f'SUMIFS({S(sh, CC, col_, R1)},{S(sh, CC, pk, R1)},{i},{S(sh, CC, "ok", R1)},1,'
                                         f'{S(sh, CC, "need_u", R1)},1)' for sh, CC, R1 in cons)
        tsum = f'{S(T, Tc, "amt_u", T1)},{S(T, Tc, pk, T1)},{i},{S(T, Tc, "ok", T1)},1'
        tzsum = f'{tz("amt_u")},{tz("pi")},{i},{tz("sd")},{sd},{tz("ok")},1'
        recv = f'SUMIFS({zj(money)},{zj(pk)},{i},{zj("date_u")},"<="&截止)'
        bal = (f'N({c("open")})+{con_sum("billed")}-({con_sum("ocu")})+SUMIFS({tsum},{stand()},{S(T, Tc, "date_u", T1)},"<="&截止)'
               f'+SUMIFS({tzsum},{tz("ink")},0,{tz("date_u")},"<="&截止)-{recv}')
        due = (f'IF(EDATE(开账日-1,{c("term_u")})<=截止,N({c("open")}),0)+{con_sum("ownd")}+SUMIFS({tsum},{S(T, Tc, "due", T1)},"<="&截止)'
               f'+SUMIFS({tzsum},{tz("due")},"<="&截止)-{recv}')
        ninv = (f'N({c("inv0")})+{con_need("billed")}-({con_need("ocu")})+SUMIFS({tsum},{stand()},{S(T, Tc, "need_u", T1)},1,'
                f'{S(T, Tc, "date_u", T1)},"<="&截止)'
                f'+SUMIFS({tzsum},{tz("ink")},0,{tz("need_u")},1,{tz("date_u")},"<="&截止)'
                f'-SUMIFS({S(F, Fc, "total", F1)},{S(F, Fc, "party_i", F1)},{i},{S(F, Fc, "use", F1)},1,{S(F, Fc, "date_u", F1)},"<="&截止)')
        auto(ws, r, C['bal'], f'=IF({n}="","",ROUND({bal},2))', MONEY)
        auto(ws, r, C['od'], f'=IF({n}="","",ROUND(MAX(0,{due}),2))', MONEY)
        sh0, CC0, R10 = cons[0]                    # 质保金 only on 销售安装 / 采购 contracts
        auto(ws, r, C['ret'], f'=IF({n}="","",SUMIFS({S(sh0, CC0, "retl", R10)},{S(sh0, CC0, pk, R10)},{i},{S(sh0, CC0, "ok", R10)},1))', MONEY)
        auto(ws, r, C['ninv'], f'=IF({n}="","",ROUND({ninv},2))', MONEY)
        helper(ws, r, C['nm_u'], f'=IF({n}="","",IF({tr(c("inv_name"))}="",{tr(n)},{tr(c("inv_name"))}))', None)
        helper(ws, r, C['need_u'], f'=IF({tr(c("need"))}="否",0,1)', INT)
        helper(ws, r, C['term_u'], f'=IF(ISNUMBER({c("term")}),{c("term")},默认账期)', INT)
        helper(ws, r, C['len'], f'=LEN({tr(n)})', INT)
        ncon = '+'.join(f'COUNTIFS({S(sh, CC, pk, R1)},{i},{S(sh, CC, "ok", R1)},1)' for sh, CC, R1 in cons)
        helper(ws, r, C['ncon'], f'=IF({n}="",0,{ncon})', INT)
        one = ''
        for sh, CC, R1 in reversed(cons):
            hit = f'LOOKUP(2,1/(({S(sh, CC, pk, R1)}={i})*({S(sh, CC, "ok", R1)}=1)),{S(sh, CC, "no", R1)})'
            one = f'IFERROR({hit}&"",{one or chr(34) + chr(34)})'
        helper(ws, r, C['con1'], f'=IF({c("ncon")}<>1,"",{one})', None)
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${r1}'
        auto(ws, r, C['tip'], codechain([
            (wild(n), WILD_MSG),
            (f'COUNTIF({rr("name")},{esc(n)})>1', '名称重复（只认第一个）'),
            (f'AND({c("inv_name")}<>"",COUNTIF({rr("nm_u")},{esc(c("nm_u"))})>1)', f'注意：开票名称跟别的{who}一样（发票只认第一个）'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
            (f'AND({tr(c("term"))}<>"",NOT(ISNUMBER({c("term")})))', '账期填月数（例如 3）'),
            (f'AND({c("inv_name")}="",LEN({tr(n)})<2)', '注意：名称只有一个字，发票的全称可能对错（填开票名称就不会）'),
            (f'AND(N({c("open")})=0,{con_sum("ocu")}<>0)',
             f'注意：合同填了开账时未{"收" if kh else "付"}，这里的期初{"应收" if kh else "应付"}却是 0（期初要填总数，含合同上的）'),
            (f'ABS({con_sum("ocu")})>ABS(N({c("open")}))+0.005',
             f'注意：合同的开账时未{"收" if kh else "付"}加起来比期初{"应收" if kh else "应付"}还多（期初要填总数，含合同上的）'),
            (f'ABS({con_sum("oiu")})>ABS(N({c("inv0")}))+0.005',
             f'注意：合同的开账时未{"开票" if kh else "收票"}加起来比期初未{"开票" if kh else "收票"}还多'),
        ], empty_if=f'{n}=""'))
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{r1}')
    tip_rules(ws, C['tip'], R0, r1)
    for k in PT_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A3:{C["tip"]}{r1}'
    print_to_last(ws, [C['name']], C['len'], C['tip'], r1)


# ===================================================================== 资金台帐
def _zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。'
                      '收客户的钱填「客户」，付供应商的钱填「供应商」；收支类别（淡绿）自动带：填了客户＝收客户款、填了供应商＝付供应商款、填了对方账户＝'
                      '内部转账，别的（工资、房租、税费…）从下拉选。关联单号填合同号（或收费单号、配件单号）：钱就记在那个合同上（合同表看得到已收、未收）；'
                      '这家只有一个合同的自动带（淡绿，可改）；空着＝只冲这家的总欠款。业务模块（淡绿）按合同、类别自动带，可改。'
                      '客户退款记支出、供应商退款记收入，照样填客户、供应商。账户之间倒钱：转出的账户记一行支出，「对方账户」选转进去的账户，不用记两行。'
                      '不要在中间插行，在下面空行接着填。',
                      {'date': 16, 'acct': 13, 'memo': 24, 'inc': 13, 'out': 13, 'bal': 14, 'cus': 14, 'sup': 14, 'cat': 12, 'ref': 15,
                       'mod': 10, 'peer': 12, 'note': 16, 'tip': 40},
                      'D4', TAB_BLUE, note_h=92, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY})
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        calc_cell(ws, r, C['cat'], f'=IF({tr(c("peer"))}<>"","内部转账",IF({tr(c("cus"))}<>"","收客户款",IF({tr(c("sup"))}<>"","付供应商款","")))',
                  GEN)
        calc_cell(ws, r, C['ref'], (f'=IF(AND({c("ct")}=1,{c("cus_i")}>0),IF(INDEX(客户合同数,{c("cus_i")})=1,INDEX(客户唯一合同,{c("cus_i")}),""),'
                                    f'IF(AND({c("ct")}=2,{c("sup_i")}>0),IF(INDEX(供应商合同数,{c("sup_i")})=1,'
                                    f'INDEX(供应商唯一合同,{c("sup_i")}),""),""))'), GEN)
        calc_cell(ws, r, C['mod'], f'=IF({c("imod")}>0,{mod_name(c("imod"))},IF({c("cat_i")}>0,INDEX(类别模块,{c("cat_i")})&"",""))', GEN)
        pi = f'IF({tr(c("peer"))}="",0,IFERROR(MATCH({esc(tr(c("peer")))},账户,0),0))'
        key = c('key')
        q1 = f'=IF({c("ct")}=1,{pos(key, "销售合同键")},IF({c("ct")}=2,{pos(key, "采购合同键")},0))'
        q2 = f'=IF({c("ct")}=1,{pos(key, "维保合同键")},IF({c("ct")}=2,{pos(key, "配件单键")},0))'
        q3 = f'=IF({c("ct")}=1,{pos(key, "收费单键")},0)'
        qs = (c('q1'), c('q2'), c('q3'))
        att = lambda a: f'IF({c("ct")}=1,{item_attr(1, *qs, a)},IF({c("ct")}=2,{item_attr(2, *qs, a)},{chr(34) * 2 if a == "ik" else 0}))'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acct_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)<>"",1,0),IFERROR(MATCH({esc(tr(c("acct")))},账户,0),0))',
            'aco': f'=IF({c("acct_i")}=0,0,INDEX(账户公司序,{c("acct_i")}))',
            'cus_i': '=' + idx(c('cus'), '客户'),
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'peer_i': f'=IF({pi}={c("acct_i")},0,{pi})',
            'key': '=' + key_of(c('ref')),
            'q1': q1, 'q2': q2, 'q3': q3,
            'ipi': '=' + att('pi'),
            'ik': f'=IF(AND({c("ipi")}>0,{c("ipi")}=IF({c("ct")}=1,{c("cus_i")},{c("sup_i")})),{att("ik")},"")',
            'imod': f'=IF({c("ik")}="",0,{att("mod")})',
            'isd': f'=IF({c("ik")}="",0,{c("ct")})',
            'mod_i': '=' + mod_index(c('mod')),
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("acct_i")}>0,OR(N({c("inc")})<>0,N({c("out")})<>0)),1,0)',
            'net': f'=IF({c("ok")}=1,N({c("inc")})-N({c("out")}),0)',
            'recv': f'=IF(AND({c("ct")}=1,{c("cus_i")}>0),{c("net")},0)',
            'paid': f'=IF(AND({c("ct")}=2,{c("sup_i")}>0),-{c("net")},0)',
            'exp': f'=IF({c("ct")}=3,-{c("net")},0)',
        }
        g, h, j = tr(c('cus')), tr(c('sup')), tr(c('peer'))
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acct_i")}=0)', '账户不在【基础资料】的账户表'),
            (f'{c("acct_i")}=0', '【基础资料】还没有账户'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({j}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（工资、房租、税费…从下拉选）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】的收支类别表'),
            (f'AND({c("ct")}=5,{c("peer_i")}=0)', '内部转账要选对方账户'),
            (f'AND({c("peer_i")}>0,{c("ct")}<>5)', '填了对方账户的，收支类别要选内部转账'),
            (f'AND({c("ct")}=5,OR({g}<>"",{h}<>""))', '内部转账不要填客户、供应商'),
            (f'AND({g}<>"",{h}<>"")', '客户、供应商只填一个'),
            (f'AND({c("ct")}=1,{g}="")', '收客户款要填客户'),
            (f'AND({c("ct")}=2,{h}="")', '付供应商款要填供应商'),
            (f'AND({g}<>"",{c("cus_i")}=0)', '客户不在【客户】表（应收没有冲）'),
            (f'AND({h}<>"",{c("sup_i")}=0)', '供应商不在【供应商】表（应付没有冲）'),
            (f'AND({c("ct")}=1,{h}<>"")', '收客户款填了供应商：类别选错了？'),
            (f'AND({c("ct")}=2,{g}<>"")', '付供应商款填了客户：类别选错了？'),
            (f'AND({c("key")}<>"",{c("ipi")}>0,{c("ik")}="")', '关联单号是别的单位的合同（单）：这笔钱没记在合同上'),
            (f'AND({tr(c("mod"))}<>"",{c("mod_i")}=0)', '业务模块只选 销售安装、维修保养、配件、公共'),
            (f'AND({c("key")}<>"",OR({c("ct")}=1,{c("ct")}=2),{c("ik")}="")', '注意：关联单号找不到（这笔钱只冲这家的总欠款，合同上看不到）'),
            (f'AND({c("key")}<>"",{c("ct")}<>1,{c("ct")}<>2)', '注意：只有收客户款、付供应商款才用关联单号'),
            (f'AND({c("ct")}=1,{c("key")}="",{c("cus_i")}>0,INDEX(客户合同数,MAX(1,{c("cus_i")}))>1)',
             '注意：这个客户有几个合同，关联单号填合同号，合同上才看得到这笔钱'),
            (f'AND({c("ct")}=2,{c("key")}="",{c("sup_i")}>0,INDEX(供应商合同数,MAX(1,{c("sup_i")}))>1)',
             '注意：这个供应商有几个合同，关联单号填合同号，合同上才看得到这笔钱'),
            (f'AND({c("ct")}=3,{c("mod_i")}=0)', '注意：费用没分业务模块（模块汇总算在「没分模块」）'),
        ], empty_if=(f'AND({c("date")}="",{tr(c("acct"))}="",{c("memo")}="",N({c("inc")})=0,N({c("out")})=0,{g}="",{h}="",{j}="",'
                     f'{tr(c("ref"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'recv': MONEY, 'paid': MONEY, 'exp': MONEY, 'key': None, 'ik': None})
        a = c('acct_i')
        auto(ws, r, C['bal'], (f'=IF({c("ok")}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acct_i"]}${R0}:'
                               f'{C["acct_i"]}{r},{a})-SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["peer_i"]}${R0}:{C["peer_i"]}{r},{a}),2))'), MONEY)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{ZJ1}', warn=True)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, ','.join(MODS), f'{C["mod"]}{R0}:{C["mod"]}{ZJ1}')
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 销售安装合同 / 采购合同（四个付款节点）
def _ms_contract(ws, kind):
    xa = kind == 'xa'
    C = XAc if xa else CAc
    spec, inputs, calcs, hidden = (XA_SPEC, XA_INPUT, XA_CALC, XA_HIDDEN) if xa else (CA_SPEC, CA_INPUT, CA_CALC, CA_HIDDEN)
    r1 = XA1 if xa else CA1
    pk, plist, pname = ('cus', '客户', 'cus_i') if xa else ('sup', '供应商', 'sup_i')
    sh_title = f'{CO} · 销售安装合同（一份合同一行）' if xa else f'{CO} · 采购合同（一份合同一行：电梯设备、外包安装、配件框架协议…）'
    note_text = ('签一份电梯销售安装合同登一行：合同号、签订日期、客户、开票公司（空着＝第一家）、合同金额；结算了填结算金额（增减项、扣款按结算算）。'
                 '收款分四个节点：预付款（签订日期）、到货款（到货日期）、验收款（验收日期）、质保金（验收日期＋质保期）；四个比例（淡绿）按【基础资料】'
                 '带出来，可以改，验收款＝结算金额－其他三个。到货、验收了就把日期填上，那个节点的钱就算应收，过了账期（空着按客户，默认 3 个月）没收就算逾期。'
                 '右边自动：应收、已收（资金台帐关联单号填这个合同号的）、未收、逾期、已开票（销项发票对应这个合同号的）、未开票、质保金。'
                 '挂在这个合同上的收费单（增项、维修）、应收应付调整也算进来；给这个项目买设备的采购合同、配件单算「已挂成本」。'
                 '开账以前签的合同照样登：开账以前到的节点不算（已经在客户的期初应收里）。' if xa else
                 '跟供应商签的合同登一行：合同号、签订日期、供应商、签约公司（我们这边哪家公司签的，空着＝第一家）、业务模块（空着＝销售安装）、'
                 '给哪个销售合同买的（关联销售合同号，可空）、合同金额。付款分四个节点：预付款（签订日期）、到货款（到货日期）、验收款（验收日期）、'
                 '质保金（验收＋质保期）；比例（淡绿）按【基础资料】带出来，可以改。到货、验收了填日期，那个节点就算应付，过了账期（空着按供应商）没付'
                 '就算到期没付。配件框架协议（按单结算的）：合同金额填 0、比例清空，每次送货在【配件单】填这个采购合同号。'
                 '右边自动：应付、已付（资金台帐关联单号填这个合同号的）、未付、已收票、未收票、质保金。')
    w = {'no': 14, 'date': 16, pk: 14, 'co': 9, 'amt': 13, 'settle': 13, 'rate': 7, 'need': 7, 'term': 8, 'p1': 7, 'p2': 7, 'p3': 7,
         'p4': 7, 'arr': 16, 'acc': 16, 'wy': 8, 'status': 8, 'note': 16, 'rd': 16, 'billed': 13, 'bal': 13, 'od': 12,
         'inv': 13, 'uninv': 12, 'ret': 11, 'retl': 11, 'left': 13, 'tip': 40, 'oc': 12, 'oi': 12}
    w.update({'proj': 20, 'units': 7, 'recv': 13, 'cost': 13, 'gp': 13} if xa else {'mod': 9, 'xa': 13, 'content': 18, 'paid': 13})
    fm = {'date': DATE_CN, 'amt': MONEY, 'settle': MONEY, 'arr': DATE_CN, 'acc': DATE_CN, 'units': GEN, 'term': GEN, 'wy': GEN,
          'oc': MONEY, 'oi': MONEY}
    last = list_sheet(ws, spec, C, inputs, hidden, r1, sh_title, note_text, w, 'D4', TAB_BLUE, note_h=92, fmts=fm)
    S = lambda sh, CC, k, R1: rng(sh, CC[k], R0, R1)
    T, Tc, T1 = (SF, SFc, SF1) if xa else (PJ, PJc, PJ1)
    F, F1 = (XX, XX1) if xa else (JX, JX1)
    sd = 1 if xa else 2
    money = 'recv' if xa else 'paid'
    pre = ('销预付', '销到货', '销验收', '销质保') if xa else ('采预付', '采到货', '采验收', '采质保')
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        used = f'{tr(c("no"))}<>""'
        if xa:
            calc_cell(ws, r, C['rate'], f'=IF(OR(NOT({used}),{c("co_i")}=0),"",IF(INDEX(公司税1,{c("co_i")})&""="","",INDEX(公司税1,{c("co_i")})))', RATE)
        else:
            calc_cell(ws, r, C['rate'], f'=IF({used},0.13,"")', RATE)
        for j, p in enumerate(('p1', 'p2', 'p3', 'p4')):
            calc_cell(ws, r, C[p], f'=IF({used},{pre[j]},"")', PCT1)
        a = {j: c(f'a{j}') for j in (1, 2, 3, 4)}
        d = {j: c(f'd{j}') for j in (1, 2, 3, 4)}
        due_x = f'EDATE(截止,-{c("term_u")})'
        own = lambda x: f'IF({c("ok")}=0,0,{ms_own(a, d, x, "开账日")})'
        ext = lambda x: (f'IF({c("ok")}=0,0,SUMIFS({S(T, Tc, "amt_u", T1)},{S(T, Tc, "own", T1)},{esc(c("key"))},{S(T, Tc, "ok", T1)},1,'
                         f'{S(T, Tc, "date_u", T1)},"<="&{x})+SUMIFS({rng(TZ, TZc["amt_u"], R0, TZ1)},{rng(TZ, TZc["ik"], R0, TZ1)},'
                         f'{esc(c("key"))},{rng(TZ, TZc["sd"], R0, TZ1)},{sd},{rng(TZ, TZc["date_u"], R0, TZ1)},"<="&{x}))')
        f = {
            'key': '=' + key_of(c('no')),
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${r1},0)={i},1,0))',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            pname: '=' + idx(c(pk), plist),
            'co_i': f'=IF({tr(c("co"))}="",IF(INDEX(公司,1)<>"",1,0),{idx(c("co"), "公司")})',
            'rate_u': '=' + rate_of(c('rate')),
            'need_u': (f'=IF({c(pname)}=0,0,IF({tr(c("need"))}="否",0,IF({tr(c("need"))}="是",1,INDEX({plist}要票,{c(pname)}))))'),
            'term_u': f'=IF(ISNUMBER({c("term")}),{c("term")},IF({c(pname)}=0,默认账期,INDEX({plist}账期,{c(pname)})))',
            'base': f'=IF(ISNUMBER({c("settle")}),{c("settle")},N({c("amt")}))',
            'a1': f'=ROUND(N({c("amt")})*{pct(c("p1"))},2)',
            'a2': f'=ROUND(N({c("amt")})*{pct(c("p2"))},2)',
            'a4': f'=ROUND({c("base")}*{pct(c("p4"))},2)',
            'a3': f'=ROUND({c("base")}-{c("a1")}-{c("a2")}-{c("a4")},2)',
            'd1': f'={c("date_u")}',
            'd2': f'=IF(ISNUMBER({c("arr")}),INT({c("arr")}),0)',
            'd3': f'=IF(ISNUMBER({c("acc")}),INT({c("acc")}),0)',
            'd4': f'=IF(OR({c("d3")}=0,{tr(c("status"))}="终止"),0,EDATE({c("d3")},IF(ISNUMBER({c("wy")}),{c("wy")},默认质保期)))',
            'pre': '=' + '+'.join(f'IF(AND({d[j]}>0,{d[j]}<开账日),{a[j]},0)' for j in (1, 2, 3)),
            'ocu': f'=IF(AND({c("date_u")}>0,{c("date_u")}<开账日),N({c("oc")}),0)',
            'oiu': f'=IF(AND({c("date_u")}>0,{c("date_u")}<开账日),N({c("oi")}),0)',
            'own': f'={own("截止")}',
            'ownd': f'={own(due_x)}',
            'ext': f'={ext("截止")}',
            'extd': f'={ext(due_x)}',
        }
        if xa:
            f['dupx'] = f'=IF({c("key")}="",0,IF(ISNUMBER(MATCH({esc(c("key"))},维保合同键,0)),1,0))'
            f['ok'] = f'=IF(AND({c("key")}<>"",{c("first")}=1,{c("dupx")}=0,{c("date_u")}>0,{c(pname)}>0,ISNUMBER({c("amt")})),1,0)'
        else:
            f['mod_i'] = f'=IF({tr(c("mod"))}="",1,{mod_index(c("mod"))})'
            f['xa_key'] = '=' + key_of(c('xa'))
            f['ok'] = f'=IF(AND({c("key")}<>"",{c("first")}=1,{c("date_u")}>0,{c(pname)}>0,ISNUMBER({c("amt")})),1,0)'
        ok = c('ok')
        recv = f'SUMIFS({rng(ZJ, ZJc[money], R0, ZJ1)},{rng(ZJ, ZJc["ik"], R0, ZJ1)},{esc(c("key"))},{rng(ZJ, ZJc["date_u"], R0, ZJ1)},"<="&截止)'
        inv = (f'SUMIFS({rng(F, FPc["total"], R0, F1)},{rng(F, FPc["ik"], R0, F1)},{esc(c("key"))},{rng(F, FPc["use"], R0, F1)},1,'
               f'{rng(F, FPc["date_u"], R0, F1)},"<="&截止)')
        ret_bad = f'AND({d[4]}>0,{d[4]}<开账日)'
        f.update({
            'rd': f'=IF({c("d4")}=0,"",{c("d4")})',
            'billed': f'=IF({ok}=0,"",ROUND({c("own")}+{c("ext")}+{c("ocu")},2))',
            money: f'=IF({ok}=0,"",{recv})',
            'bal': f'=IF({ok}=0,"",ROUND({c("billed")}-{c(money)},2))',
            'od': (f'=IF({ok}=0,"",ROUND(MAX(0,{c("ownd")}+{c("extd")}+IF(EDATE(开账日-1,{c("term_u")})<=截止,{c("ocu")},0)'
                   f'-{c(money)}),2))'),
            'inv': f'=IF({ok}=0,"",{inv})',
            'uninv': f'=IF({ok}=0,"",IF({c("need_u")}=0,"不要票",ROUND({c("own")}+{c("ext")}+{c("oiu")}-{c("inv")},2)))',
            'ret': f'=IF({ok}=0,"",IF(OR({ret_bad},{tr(c("status"))}="终止"),0,{c("a4")}))',
            'retl': (f'=IF({ok}=0,"",IF(N({c("ret")})=0,0,ROUND({c("a4")}-MIN({c("a4")},MAX(0,{c(money)}-({c("ocu")}+{c("a1")}+{c("a2")}'
                     f'+{c("a3")}-{c("pre")}+{c("ext")}))),2)))'),
            'left': (f'=IF({ok}=0,"",IF({tr(c("status"))}="终止",ROUND({c("billed")}-{c(money)},2),ROUND({c("base")}-{c("pre")}'
                     f'-IF({ret_bad},{c("a4")},0)+{c("ext")}+{c("ocu")}-{c(money)},2)))'),
        })
        if xa:
            f['cost'] = (f'=IF({ok}=0,"",ROUND(SUMIFS({rng(CA, CAc["base"], R0, CA1)},{rng(CA, CAc["xa_key"], R0, CA1)},{esc(c("key"))},'
                         f'{rng(CA, CAc["ok"], R0, CA1)},1)+SUMIFS({rng(PJ, PJc["amt_u"], R0, PJ1)},{rng(PJ, PJc["use_k"], R0, PJ1)},'
                         f'{esc(c("key"))},{rng(PJ, PJc["ok"], R0, PJ1)},1),2))')
            f['gp'] = f'=IF({ok}=0,"",ROUND({c("base")}+{c("ext")}-{c("cost")},2))'
        rr = lambda k: f'{c(k)}'
        psum = '+'.join(pct(c(p)) for p in ('p1', 'p2', 'p3', 'p4'))
        rate_txt = tr(c('rate'))
        checks = [
            (f'{tr(c("no"))}=""', '没填合同号'),
            (f'{c("first")}=0', '合同号重复（只算第一个）'),
        ]
        if xa:
            checks.append((f'{c("dupx")}=1', '合同号跟【维保合同】重复（收款、发票分不清）'))
        checks += datechk(c('date'), c('date_u'), '没填签订日期') + [
            (f'{tr(c(pk))}=""', f'没填{plist}'),
            (f'{c(pname)}=0', f'{plist}不在【{plist}】表（新{plist}先加进去）'),
            (f'AND({tr(c("co"))}<>"",{c("co_i")}=0)', ('开票公司' if xa else '签约公司') + '不在【基础资料】的开票公司表'),
            (f'NOT(ISNUMBER({c("amt")}))', '没填合同金额（框架协议填 0）'),
            (f'AND({tr(c("settle"))}<>"",NOT(ISNUMBER({c("settle")})))', '结算金额要填数字'),
            (f'AND({tr(c("oc"))}<>"",NOT(ISNUMBER({c("oc")})))', '开账时未收（付）要填数字'),
            (f'AND({tr(c("oi"))}<>"",NOT(ISNUMBER({c("oi")})))', '开账时未开票（收票）要填数字'),
            (f'AND(OR(N({c("oc")})<>0,N({c("oi")})<>0),{c("date_u")}>=开账日)', '开账以后签的合同不用填开账时的数（不算）'),
            (optdate(c('arr')), '到货日期不对'),
            (optdate(c('acc')), '验收日期不对'),
            (f'AND({tr(c("wy"))}<>"",NOT(ISNUMBER({c("wy")})))', '质保期填月数（例如 12）'),
            (f'AND({tr(c("term"))}<>"",NOT(ISNUMBER({c("term")})))', '账期填月数（例如 3）'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
            (f'AND({tr(c("status"))}<>"",{tr(c("status"))}<>"完成",{tr(c("status"))}<>"终止")', '状态只填 完成 或 终止（空着＝执行中）'),
            (f'AND({rate_txt}<>"",{c("rate_u")}="")', '税率要填数字（13% 这样）'),
            (f'OR({",".join(f"AND({tr(c(p))}<>{chr(34)}{chr(34)},NOT(ISNUMBER({c(p)})))" for p in ("p1", "p2", "p3", "p4"))})', '比例要填数字（30% 这样）'),
            (f'AND({c("a3")}<0,N({c("amt")})>0)', '预付、到货、质保金比例加起来超过 100%（验收款成了负数）'),
        ]
        if xa:
            checks.append((f'AND({c("co_i")}>0,{rate_txt}="")', '注意：没有税率（【基础资料】这家公司的销售安装税率没填）'))
        else:
            checks.append((f'{rate_txt}=""', '注意：没有税率'))
            checks.append((f'AND({tr(c("mod"))}<>"",{c("mod_i")}=0)', '业务模块只选 销售安装、维修保养、配件'))
            checks.append((f'AND({c("xa_key")}<>"",NOT(ISNUMBER(MATCH({esc(c("xa_key"))},销售合同键,0))))',
                           '注意：关联销售合同号在【销售安装合同】里找不到'))
        checks += [
            (f'AND(N({c("amt")})>0,ABS(({psum})-1)>0.0001)', '注意：四个比例加起来不是 100%（验收款按剩下的算）'),
            (f'AND({c("d2")}>0,{c("d3")}>0,{c("d3")}<{c("d2")})', '注意：验收日期早于到货日期'),
            (f'AND({c("d2")}>0,{c("d2")}<{c("date_u")})', '注意：到货日期早于签订日期'),
            (f'AND({c("ok")}=1,{c("date_u")}<开账日)', '（开账以前签的：开账以前到的节点不算，已经在期初里）'),
        ]
        f['tip'] = codechain(checks, empty_if=(f'AND({tr(c("no"))}="",{tr(c("date"))}="",{tr(c(pk))}="",{tr(c("amt"))}="")'))
        f['err'] = err_flag(c('tip'))
        fm2 = {k: MONEY for k in ('a1', 'a2', 'a3', 'a4', 'base', 'own', 'ownd', 'ext', 'extd', 'pre', 'ocu', 'oiu')}
        fm2.update({k: DATE for k in ('d1', 'd2', 'd3', 'd4', 'date_u')})
        fm2.update({'key': None, 'xa_key': None, 'rate_u': RATE, 'rd': DATE_CN, 'billed': MONEY, money: MONEY, 'bal': MONEY, 'od': MONEY,
                    'inv': MONEY, 'uninv': MONEY, 'ret': MONEY, 'retl': MONEY, 'left': MONEY, 'cost': MONEY, 'gp': MONEY})
        put(ws, r, C, f, hidden, fm2)
    finish(ws, C, hidden, C['tip'], r1, last)
    print_to_last(ws, [C['no'], C['date'], C[pk]], C['err'], last, r1)
    dv(ws, f'=L_{plist}', f'{C[pk]}{R0}:{C[pk]}{r1}', warn=True)
    dv(ws, '=L_公司', f'{C["co"]}{R0}:{C["co"]}{r1}')
    dv(ws, RATE_TXT, f'{C["rate"]}{R0}:{C["rate"]}{r1}', stop=False)
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{r1}')
    dv(ws, STATUS, f'{C["status"]}{R0}:{C["status"]}{r1}')
    if not xa:
        dv(ws, ','.join(MODS[:3]), f'{C["mod"]}{R0}:{C["mod"]}{r1}')
    cf_remind(ws, f'{C["od"]}{R0}:{C["od"]}{r1}', f'N(${C["od"]}{R0})>0')


def _xa(ws):
    _ms_contract(ws, 'xa')


def _ca(ws):
    _ms_contract(ws, 'ca')


# ===================================================================== 维保合同（按收费周期自动算应收）
def _wb(ws):
    C = WBc
    last = list_sheet(ws, WB_SPEC, C, WB_INPUT, WB_HIDDEN, WB1, f'{CO} · 维保合同（一份合同一行，应收按收费周期自动算）',
                      '签一份维保合同登一行：合同号、客户、开票公司（空着＝第一家）、电梯台数、每台月费（月费合计＝台数×每台月费，淡绿，可以直接改填）、'
                      '起始日期、终止日期。收费周期（月付／季付／半年付／年付）、收费时点（期初＝每期一开始就收，期末＝每期结束才收）空着按【基础资料】。'
                      '到了收费日，那一期的钱就算应收，过了账期（空着按客户，默认 3 个月）没收就算逾期。提前不做了填「提前终止日期」，以后的期不再算'
                      '（最后一期按月数算）。续签：新合同另登一行（新的合同号），电梯台账改挂新合同。挂在这个合同上的收费单（维修、换配件）也算进应收。'
                      '右边自动：合同总额、每期金额、已到收费期数、应收、已收、未收、逾期、开票、下次收费日、状态、电梯台账里挂这个合同的台数、用在这些电梯的配件成本。'
                      '开账以前开始的合同照样登：开账以前的收费期不算（已经在客户的期初应收里）。',
                      {'no': 14, 'date': 16, 'cus': 14, 'co': 9, 'proj': 20, 'units': 7, 'ufee': 10, 'fee': 11, 'start': 16, 'end': 16,
                       'cyc': 8, 'tm': 8, 'rate': 7, 'need': 7, 'term': 8, 'stop': 16, 'note': 16, 'months': 7, 'total': 13, 'per': 12,
                       'nb': 8, 'billed': 13, 'recv': 13, 'bal': 13, 'od': 12, 'inv': 13, 'uninv': 12, 'next': 16, 'state': 14, 'cnt': 7,
                       'cost': 12, 'tip': 40, 'oc': 12, 'oi': 12},
                      'D4', TAB_BLUE, note_h=92, fmts={'date': DATE_CN, 'start': DATE_CN, 'end': DATE_CN, 'stop': DATE_CN, 'units': GEN,
                                                       'ufee': MONEY, 'term': GEN, 'oc': MONEY, 'oi': MONEY})
    S = lambda sh, CC, k, R1: rng(sh, CC[k], R0, R1)
    for r in range(R0, WB1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        used = f'{tr(c("no"))}<>""'
        calc_cell(ws, r, C['fee'], f'=IF(AND(ISNUMBER({c("units")}),ISNUMBER({c("ufee")})),ROUND({c("units")}*{c("ufee")},2),"")', MONEY)
        calc_cell(ws, r, C['rate'], f'=IF(OR(NOT({used}),{c("co_i")}=0),"",IF(INDEX(公司税2,{c("co_i")})&""="","",INDEX(公司税2,{c("co_i")})))', RATE)
        S_, E_, k_, tmu, sym, sd, M_, N_, fee = (c(x) for x in ('S', 'E', 'k', 'tmu', 'sym', 'sd', 'M', 'N', 'fee_u'))
        due_x = f'EDATE(截止,-{c("term_u")})'
        cyc = tr(c('cyc'))
        ext = lambda x: (f'IF({c("ok")}=0,0,SUMIFS({S(SF, SFc, "amt_u", SF1)},{S(SF, SFc, "own", SF1)},{esc(c("key"))},{S(SF, SFc, "ok", SF1)},1,'
                         f'{S(SF, SFc, "date_u", SF1)},"<="&{x})+SUMIFS({S(TZ, TZc, "amt_u", TZ1)},{S(TZ, TZc, "ik", TZ1)},{esc(c("key"))},'
                         f'{S(TZ, TZc, "sd", TZ1)},1,{S(TZ, TZc, "date_u", TZ1)},"<="&{x}))')
        n_at = lambda cc, x: wb_n(cc, x, S_, E_, N_, tmu)
        f = {
            'key': '=' + key_of(c('no')),
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${WB1},0)={i},1,0))',
            'dupx': f'=IF({c("key")}="",0,IF(ISNUMBER(MATCH({esc(c("key"))},销售合同键,0)),1,0))',
            'cus_i': '=' + idx(c('cus'), '客户'),
            'co_i': f'=IF({tr(c("co"))}="",IF(INDEX(公司,1)<>"",1,0),{idx(c("co"), "公司")})',
            'rate_u': '=' + rate_of(c('rate')),
            'need_u': f'=IF({c("cus_i")}=0,0,IF({tr(c("need"))}="否",0,IF({tr(c("need"))}="是",1,INDEX(客户要票,{c("cus_i")}))))',
            'term_u': f'=IF(ISNUMBER({c("term")}),{c("term")},IF({c("cus_i")}=0,默认账期,INDEX(客户账期,{c("cus_i")})))',
            'S': f'=IF(ISNUMBER({c("start")}),INT({c("start")}),0)',
            'E': (f'=IF(OR({S_}=0,NOT(ISNUMBER({c("end")}))),0,IF(AND(ISNUMBER({c("stop")}),{c("stop")}<{c("end")}),'
                  f'MAX(INT({c("stop")}),{S_}),INT({c("end")})))'),
            'k': f'=IF({cyc}="",默认周期,IF({cyc}="月付",1,IF({cyc}="季付",3,IF({cyc}="半年付",6,IF({cyc}="年付",12,默认周期)))))',
            'tmu': f'=IF({tr(c("tm"))}="",默认期初,IF({tr(c("tm"))}="期初",1,0))',
            'sym': f'=IF({S_}=0,0,YEAR({S_})*12+MONTH({S_}))',
            'sd': f'=IF({S_}=0,0,DAY({S_}))',
            'M': f'=IF(OR({S_}=0,{E_}<{S_}),0,{wb_months(S_, E_, sym, sd)})',
            'N': f'=IF({M_}=0,0,INT(({M_}+{k_}-1)/{k_}))',
            'fee_u': f'=IF(ISNUMBER({c("fee")}),{c("fee")},0)',
            'cp': f'=IF({S_}=0,0,{wb_cnt(S_, k_, sym, sd, wb_y("(开账日-1)", tmu))})',
            'pre': f'=IF({c("ok")}=0,0,{wb_amt(fee, n_at(c("cp"), "(开账日-1)"), k_, M_)})',
            'ocu': f'=IF(AND({S_}>0,{S_}<开账日),N({c("oc")}),0)',
            'oiu': f'=IF(AND({S_}>0,{S_}<开账日),N({c("oi")}),0)',
            'c0': f'=IF({S_}=0,0,{wb_cnt(S_, k_, sym, sd, wb_y("截止", tmu))})',
            'cd': f'=IF({S_}=0,0,{wb_cnt(S_, k_, sym, sd, wb_y(due_x, tmu))})',
            'own': f'=IF({c("ok")}=0,0,MAX(0,{wb_amt(fee, "N(" + c("nb") + ")", k_, M_)}-{c("pre")}))',
            'ownd': f'=IF({c("ok")}=0,0,MAX(0,{wb_amt(fee, n_at(c("cd"), due_x), k_, M_)}-{c("pre")}))',
            'ext': f'={ext("截止")}',
            'extd': f'={ext(due_x)}',
            'ok': (f'=IF(AND({c("key")}<>"",{c("first")}=1,{c("dupx")}=0,{c("cus_i")}>0,{S_}>0,{E_}>={S_},ISNUMBER({c("fee")})),1,0)'),
        }
        ok = c('ok')
        recv = f'SUMIFS({rng(ZJ, ZJc["recv"], R0, ZJ1)},{rng(ZJ, ZJc["ik"], R0, ZJ1)},{esc(c("key"))},{rng(ZJ, ZJc["date_u"], R0, ZJ1)},"<="&截止)'
        inv = (f'SUMIFS({rng(XX, FPc["total"], R0, XX1)},{rng(XX, FPc["ik"], R0, XX1)},{esc(c("key"))},{rng(XX, FPc["use"], R0, XX1)},1,'
               f'{rng(XX, FPc["date_u"], R0, XX1)},"<="&截止)')
        nb = c('nb')
        stopped = f'AND(ISNUMBER({c("stop")}),INT(N({c("stop")}))<=截止,N({c("stop")})<N({c("end")}))'
        f.update({
            'months': f'=IF({ok}=0,"",{M_})',
            'total': f'=IF({ok}=0,"",ROUND({fee}*{M_},2))',
            'per': f'=IF({ok}=0,"",ROUND({fee}*{k_},2))',
            'nb': f'=IF({ok}=0,"",{n_at(c("c0"), "截止")})',
            'billed': f'=IF({ok}=0,"",ROUND({c("own")}+{c("ext")}+{c("ocu")},2))',
            'recv': f'=IF({ok}=0,"",{recv})',
            'bal': f'=IF({ok}=0,"",ROUND({c("billed")}-{c("recv")},2))',
            'od': (f'=IF({ok}=0,"",ROUND(MAX(0,{c("ownd")}+{c("extd")}+IF(EDATE(开账日-1,{c("term_u")})<=截止,{c("ocu")},0)'
                   f'-{c("recv")}),2))'),
            'inv': f'=IF({ok}=0,"",{inv})',
            'uninv': f'=IF({ok}=0,"",IF({c("need_u")}=0,"不要票",ROUND({c("own")}+{c("ext")}+{c("oiu")}-{c("inv")},2)))',
            'next': (f'=IF({ok}=0,"",IF({nb}>={N_},"",IF({tmu}=1,EDATE({S_},{nb}*{k_}),IF({nb}={N_}-1,{E_},EDATE({S_},({nb}+1)*{k_})-1))))'),
            'state': (f'=IF({ok}=0,"",IF({S_}>截止,"未开始",IF({stopped},"已终止",IF({E_}<截止,"已到期",'
                      f'IF({E_}-截止<=提醒天数,"快到期（"&({E_}-截止)&"天）","执行中")))))'),
            'cnt': f'=IF({ok}=0,"",COUNTIFS({rng(DT, DTc["key"], R0, DT1)},{esc(c("key"))},{rng(DT, DTc["act"], R0, DT1)},1))',
            'cost': (f'=IF({ok}=0,"",SUMIFS({rng(PJ, PJc["amt_u"], R0, PJ1)},{rng(PJ, PJc["use_k"], R0, PJ1)},{esc(c("key"))},'
                     f'{rng(PJ, PJc["ok"], R0, PJ1)},1))'),
        })
        checks = [
            (f'{tr(c("no"))}=""', '没填合同号'),
            (f'{c("first")}=0', '合同号重复（只算第一个）'),
            (f'{c("dupx")}=1', '合同号跟【销售安装合同】重复（收款、发票分不清）'),
            (f'{tr(c("cus"))}=""', '没填客户'),
            (f'{c("cus_i")}=0', '客户不在【客户】表（新客户先加进去）'),
            (f'AND({tr(c("co"))}<>"",{c("co_i")}=0)', '开票公司不在【基础资料】的开票公司表'),
            (optdate(c('date')), '签订日期不对'),
            (f'AND({tr(c("start"))}<>"",NOT(ISNUMBER({c("start")})))', '起始日期不对'),
            (f'{S_}=0', '没填起始日期'),
            (f'AND({tr(c("end"))}<>"",NOT(ISNUMBER({c("end")})))', '终止日期不对'),
            (f'NOT(ISNUMBER({c("end")}))', '没填终止日期'),
            (f'{c("end")}<{S_}', '终止日期早于起始日期'),
            (optdate(c('stop')), '提前终止日期不对'),
            (f'AND({tr(c("oc"))}<>"",NOT(ISNUMBER({c("oc")})))', '开账时未收要填数字'),
            (f'AND({tr(c("oi"))}<>"",NOT(ISNUMBER({c("oi")})))', '开账时未开票要填数字'),
            (f'AND(OR(N({c("oc")})<>0,N({c("oi")})<>0),{S_}>=开账日)', '开账以后开始的合同不用填开账时的数（不算）'),
            (f'NOT(ISNUMBER({c("fee")}))', '没填月费（填每台月费和台数，或者直接填月费合计）'),
            (f'AND({cyc}<>"",{cyc}<>"月付",{cyc}<>"季付",{cyc}<>"半年付",{cyc}<>"年付")', '收费周期只选 月付、季付、半年付、年付'),
            (f'AND({tr(c("tm"))}<>"",{tr(c("tm"))}<>"期初",{tr(c("tm"))}<>"期末")', '收费时点只选 期初 或 期末'),
            (f'AND({tr(c("rate"))}<>"",{c("rate_u")}="")', '税率要填数字（6% 这样）'),
            (f'AND({tr(c("term"))}<>"",NOT(ISNUMBER({c("term")})))', '账期填月数（例如 3）'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
            (f'AND(ISNUMBER({c("stop")}),{c("stop")}<{S_})', '注意：提前终止日期早于起始日期'),
            (f'AND({c("co_i")}>0,{tr(c("rate"))}="")', '注意：没有税率（【基础资料】这家公司的维保税率没填）'),
            (f'AND(ISNUMBER({c("units")}),ISNUMBER({c("ufee")}),ABS(N({c("fee")})-ROUND({c("units")}*{c("ufee")},2))>0.005)',
             '注意：月费合计≠台数×每台月费（手改过的）'),
            (f'AND(ISNUMBER({c("units")}),N({c("cnt")})>0,N({c("cnt")})<>{c("units")})',
             '注意：电梯台账里挂这个合同的台数跟电梯台数不一样'),
            (f'AND({ok}=1,{S_}<开账日)', '（开账以前开始的：开账以前的收费期不算，已经在客户的期初应收里）'),
        ]
        f['tip'] = codechain(checks, empty_if=(f'AND({tr(c("no"))}="",{tr(c("cus"))}="",{tr(c("start"))}="",{tr(c("end"))}="",'
                                               f'{tr(c("ufee"))}="",{tr(c("units"))}="")'))
        f['err'] = err_flag(c('tip'))
        fm2 = {k: MONEY for k in ('fee_u', 'pre', 'own', 'ownd', 'ext', 'extd', 'ocu', 'oiu')}
        fm2.update({'S': DATE, 'E': DATE, 'key': None, 'rate_u': RATE, 'months': GEN, 'total': MONEY, 'per': MONEY, 'nb': GEN,
                    'billed': MONEY, 'recv': MONEY, 'bal': MONEY, 'od': MONEY, 'inv': MONEY, 'uninv': MONEY, 'next': DATE_CN,
                    'state': None, 'cnt': GEN, 'cost': MONEY})
        put(ws, r, C, f, WB_HIDDEN, fm2)
    finish(ws, C, WB_HIDDEN, C['tip'], WB1, last)
    print_to_last(ws, [C['no'], C['cus'], C['start']], C['err'], last, WB1)
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{WB1}', warn=True)
    dv(ws, '=L_公司', f'{C["co"]}{R0}:{C["co"]}{WB1}')
    dv(ws, ','.join(CYC), f'{C["cyc"]}{R0}:{C["cyc"]}{WB1}')
    dv(ws, '期初,期末', f'{C["tm"]}{R0}:{C["tm"]}{WB1}')
    dv(ws, RATE_TXT, f'{C["rate"]}{R0}:{C["rate"]}{WB1}', stop=False)
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{WB1}')
    cf_remind(ws, f'{C["state"]}{R0}:{C["state"]}{WB1}', f'OR(LEFT(${C["state"]}{R0},3)="快到期",${C["state"]}{R0}="已到期")')
    cf_remind(ws, f'{C["od"]}{R0}:{C["od"]}{WB1}', f'N(${C["od"]}{R0})>0')


# ===================================================================== 电梯台账
def _dt(ws):
    C = DTc
    last = list_sheet(ws, DT_SPEC, C, DT_INPUT, DT_HIDDEN, DT1, f'{CO} · 电梯台账（维保的电梯一台一行）',
                      '维保的每一台电梯登一行：电梯编号（注册代码）、使用单位、地址、挂在哪个维保合同（合同号）、品牌型号、下次年检日期。'
                      '客户、合同终止日期按合同自动带。状态空着＝在保，不保了选「停保」。【维保合同】右边的「台账台数」数这里挂那个合同、在保的台数，'
                      '跟合同的电梯台数不一样会提醒。年检快到（【基础资料】提醒天数以内）、维保合同到期了，右边提示橙色。续签换了合同号，这里改成新的合同号。',
                      {'no': 18, 'user': 22, 'addr': 26, 'con': 14, 'brand': 10, 'model': 12, 'floors': 8, 'insp': 16, 'state': 8,
                       'note': 16, 'cus': 14, 'cend': 13, 'tip': 36},
                      'B4', TAB_BLUE, note_h=64, fmts={'insp': DATE_CN, 'no': '@'})
    for r in range(R0, DT1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        w = c('wb_i')
        f = {
            'ok': f'=IF({tr(c("no"))}<>"",1,0)',
            'nk': f'={tr(c("no"))}',
            'key': '=' + key_of(c('con')),
            'wb_i': f'=IF({c("key")}="",0,IFERROR(MATCH({esc(c("key"))},维保合同键,0),0))',
            'first': f'=IF({c("nk")}="",0,IF(MATCH({esc(c("nk"))},${C["nk"]}${R0}:${C["nk"]}${DT1},0)={i},1,0))',
            'act': f'=IF(AND({c("ok")}=1,{tr(c("state"))}<>"停保",{w}>0),IF(INDEX(维保合同有效,MAX(1,{w}))=1,1,0),0)',
            'cus': f'=IF({w}=0,"",INDEX(维保合同客户名,{w})&"")',
            'cend': f'=IF({w}=0,"",IF(INDEX(维保合同止,{w})=0,"",INDEX(维保合同止,{w})))',
        }
        insp = c('insp')
        f['tip'] = codechain([
            (f'{tr(c("no"))}=""', '没填电梯编号'),
            (f'{c("first")}=0', '电梯编号重复'),
            (f'AND({tr(c("state"))}<>"",{tr(c("state"))}<>"停保",{tr(c("state"))}<>"在保")', '状态只填 停保（空着＝在保）'),
            (optdate(insp), '年检日期不对'),
            (f'AND({c("key")}<>"",{w}=0)', '维保合同号在【维保合同】里找不到'),
            (f'AND({w}>0,INDEX(维保合同有效,MAX(1,{w}))=0)', '注意：挂的维保合同那一行有问题（看【维保合同】的提示）'),
            (f'AND({tr(c("state"))}<>"停保",{c("key")}="")', '注意：没挂维保合同'),
            (f'AND({tr(c("state"))}<>"停保",ISNUMBER({insp}),{insp}<截止)', '注意：年检已经过期了'),
            (f'AND({tr(c("state"))}<>"停保",ISNUMBER({insp}),{insp}-截止<=提醒天数)', '注意：年检快到了'),
            (f'AND({tr(c("state"))}<>"停保",{w}>0,N({c("cend")})>0,N({c("cend")})<截止)', '注意：维保合同已经到期（续签了就改挂新合同）'),
        ], empty_if=f'AND({tr(c("no"))}="",{tr(c("user"))}="",{tr(c("con"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, DT_HIDDEN, {'key': None, 'nk': None, 'cend': DATE_CN, 'cus': None})
    finish(ws, C, DT_HIDDEN, C['tip'], DT1, last)
    print_to_last(ws, [C['no'], C['user'], C['con']], C['err'], last, DT1)
    dv(ws, '在保,停保', f'{C["state"]}{R0}:{C["state"]}{DT1}')


# ===================================================================== 收费单 / 配件单（一项一行；同一张单的几行单号一样）
def _slip(ws, kind):
    sf = kind == 'sf'
    C = SFc if sf else PJc
    spec, inputs, hidden, r1 = (SF_SPEC, SF_INPUT, SF_HIDDEN, SF1) if sf else (PJ_SPEC, PJ_INPUT, PJ_HIDDEN, PJ1)
    pk, plist, pname = ('cus', '客户', 'cus_i') if sf else ('sup', '供应商', 'sup_i')
    sh_title = (f'{CO} · 收费单（维修、换配件、卖配件等零星收费；一项一行）' if sf else
                f'{CO} · 配件单（买配件：买了直接用，不做进销存；一项一行）')
    note_text = ('维修、换配件、卖配件这些零星收费，开一张收费单登一张：一项一行，同一张单的几行单号一样（本单合计、已收、未收显示在第一行）。'
                 '金额（淡绿）＝数量×单价，可以直接改填。维保合同、销售安装合同以外另外收钱的，「关联合同号」填那个合同：钱算进那个合同的应收'
                 '（收款、发票看合同那一行）；不填就是单独一张单，资金台帐收这张单的钱「关联单号」填单号。业务模块空着＝按合同（没挂合同＝配件）；'
                 '开票公司、要发票、账期空着按合同或客户；税率（淡绿）按开票公司和模块带出来，维修（修理修配）一般纳税人是 13%，不对就改。'
                 '不要在中间插行，在下面空行接着填。' if sf else
                 '买配件开一张配件单登一张：一项一行，同一张单的几行单号一样（本单合计、已付、未付在第一行）。金额（淡绿）＝数量×单价，可以直接改填。'
                 '买了直接用掉，不做进销存：「用于模块」空着＝维修保养；用在哪个合同（销售安装或维保合同号）、哪台电梯可以填，填了合同就算进那个合同的成本。'
                 '跟供应商签了采购合同、按单结算的，「采购合同号」填那个合同：钱算进那个采购合同的应付（付款、收票看合同那一行）；'
                 '不填就是单独一张单，资金台帐付这张单的钱「关联单号」填单号。签约公司、要发票、账期空着按合同或供应商；税率（淡绿）先带 13%，不对就改。'
                 '不要在中间插行，在下面空行接着填。')
    w = {'no': 13, 'date': 16, pk: 14, 'co': 9, 'item': 18, 'spec': 12, 'qty': 7, 'price': 10, 'amt': 12, 'rate': 7, 'need': 7, 'term': 8,
         'mod': 9, 'elev': 12, 'note': 16, 'stot': 12, 'tip': 40}
    w.update({'con': 14, 'srecv': 12, 'sbal': 12} if sf else {'ca': 14, 'use': 14, 'spaid': 12, 'sbal': 12})
    last = list_sheet(ws, spec, C, inputs, hidden, r1, sh_title, note_text, w, 'D4', TAB_BLUE, note_h=92,
                      fmts={'date': DATE_CN, 'qty': GEN, 'price': GEN, 'term': GEN})
    S = lambda sh, CC, k, R1: rng(sh, CC[k], R0, R1)
    side = 1 if sf else 2
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        used = f'OR({tr(c("no"))}<>"",{tr(c("date"))}<>"",{tr(c(pk))}<>"",{tr(c("item"))}<>"")'
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY0)
        if sf:
            m = c('mod_i')
            v = f'CHOOSE(MIN({m},3),INDEX(公司税1,{c("co_i")}),INDEX(公司税2,{c("co_i")}),INDEX(公司税3,{c("co_i")}))'
            calc_cell(ws, r, C['rate'], f'=IF(OR(NOT({used}),{c("co_i")}=0,{m}=0),"",IF({v}&""="","",{v}))', RATE)
        else:
            calc_cell(ws, r, C['rate'], f'=IF({used},0.13,"")', RATE)
        lp = c('lp')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            pname: '=' + idx(c(pk), plist),
            'key': f'=IF({tr(c("no"))}="","#行"&ROW(),{key_of(c("no"))})',
            'first': f'=IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${r1},0)={i},1,0)',
            'ck': '=' + key_of(c('con' if sf else 'ca')),
            'amt_u': f'=IF(ISNUMBER({c("amt")}),{c("amt")},0)',
            'rate_u': '=' + rate_of(c('rate')),
            'due': f'=IF({c("date_u")}=0,0,EDATE({c("date_u")},{c("term_u")}))',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c(pname)}>0,ISNUMBER({c("amt")})),1,0)',
        }
        ck = c('ck')
        if sf:
            own_c = lambda nm_: f'IFERROR(INDEX({nm_}客户,MATCH({esc(ck)},{nm_}键,0)),-1)'
            f['lt'] = (f'=IF(OR({ck}="",{c(pname)}=0),0,IF({own_c("销售合同")}={c(pname)},1,IF({own_c("维保合同")}={c(pname)},2,0)))')
            f['lp'] = (f'=IF({c("lt")}=1,MATCH({esc(ck)},销售合同键,0),IF({c("lt")}=2,MATCH({esc(ck)},维保合同键,0),0))')
            att = lambda a1, a2, other: f'IF({c("lt")}=1,INDEX(销售合同{a1},{lp}),IF({c("lt")}=2,INDEX(维保合同{a2},{lp}),{other}))'
            f['lk'] = f'=IF({c("lt")}>0,{ck},"")'
            f['co_i'] = f'=IF({tr(c("co"))}<>"",{idx(c("co"), "公司")},{att("公司", "公司", "IF(INDEX(公司,1)<>" + chr(34) * 2 + ",1,0)")})'
            f['mod_i'] = f'=IF({tr(c("mod"))}<>"",{mod_index(c("mod"))},IF({c("lt")}=1,1,IF({c("lt")}=2,2,3)))'
            own_need = (f'IF({c(pname)}=0,0,IF({tr(c("need"))}="否",0,IF({tr(c("need"))}="是",1,INDEX(客户要票,{c(pname)}))))')
            own_term = f'IF(ISNUMBER({c("term")}),{c("term")},IF({c(pname)}=0,默认账期,INDEX(客户账期,{c(pname)})))'
            f['need_u'] = '=' + att('要票', '要票', own_need)
            f['term_u'] = '=' + att('账期', '账期', own_term)
        else:
            f['lt'] = (f'=IF(OR({ck}="",{c(pname)}=0),0,IF(IFERROR(INDEX(采购合同供应商,MATCH({esc(ck)},采购合同键,0)),-1)={c(pname)},1,0))')
            f['lp'] = f'=IF({c("lt")}=1,MATCH({esc(ck)},采购合同键,0),0)'
            att = lambda a1, other: f'IF({c("lt")}=1,INDEX(采购合同{a1},{lp}),{other})'
            f['lk'] = f'=IF({c("lt")}>0,{ck},"")'
            uk = key_of(c('use'))
            f['use_k'] = (f'=IF({uk}="","",IF(OR(ISNUMBER(MATCH({esc(uk)},销售合同键,0)),ISNUMBER(MATCH({esc(uk)},维保合同键,0))),{uk},""))')
            f['co_i'] = f'=IF({tr(c("co"))}<>"",{idx(c("co"), "公司")},{att("公司", "IF(INDEX(公司,1)<>" + chr(34) * 2 + ",1,0)")})'
            f['mod_i'] = (f'=IF({tr(c("mod"))}<>"",{mod_index(c("mod"))},IF({c("use_k")}<>"",IF(ISNUMBER(MATCH({esc(c("use_k"))},销售合同键,0)),1,2),'
                          f'2))')
            own_need = (f'IF({c(pname)}=0,0,IF({tr(c("need"))}="否",0,IF({tr(c("need"))}="是",1,INDEX(供应商要票,{c(pname)}))))')
            own_term = f'IF(ISNUMBER({c("term")}),{c("term")},IF({c(pname)}=0,默认账期,INDEX(供应商账期,{c(pname)})))'
            f['need_u'] = '=' + att('要票', own_need)
            f['term_u'] = '=' + att('账期', own_term)
        f['own'] = f'=IF({c("lk")}<>"",{c("lk")},{c("key")})'
        first, alone = c('first'), f'{c("lt")}=0'
        stot = f'ROUND(SUMIFS(${C["amt_u"]}${R0}:${C["amt_u"]}${r1},${C["key"]}${R0}:${C["key"]}${r1},{esc(c("key"))},${C["ok"]}${R0}:${C["ok"]}${r1},1),2)'
        money = 'recv' if sf else 'paid'
        got = f'SUMIFS({rng(ZJ, ZJc[money], R0, ZJ1)},{rng(ZJ, ZJc["ik"], R0, ZJ1)},{esc(c("key"))},{rng(ZJ, ZJc["date_u"], R0, ZJ1)},"<="&截止)'
        tzk = (f'SUMIFS({rng(TZ, TZc["amt_u"], R0, TZ1)},{rng(TZ, TZc["ik"], R0, TZ1)},{esc(c("key"))},{rng(TZ, TZc["sd"], R0, TZ1)},{side},'
               f'{rng(TZ, TZc["date_u"], R0, TZ1)},"<="&截止)')
        sgot = 'srecv' if sf else 'spaid'
        f.update({
            'stot': f'=IF(AND({first}=1,{used}),{stot},"")',
            sgot: f'=IF(AND({first}=1,{alone},{used}),{got},"")',
            'sbal': f'=IF(AND({first}=1,{alone},{used}),ROUND({c("stot")}+{tzk}-{c(sgot)},2),"")',
        })
        fkey = f'INDEX(${C["key"]}${R0}:${C["key"]}${r1},1)'
        firstp = f'INDEX(${C[pname]}${R0}:${C[pname]}${r1},MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${r1},0))'
        checks = datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的欠款填在' + ('【客户】期初应收）' if sf else '【供应商】期初应付）')) + [
            (f'{tr(c(pk))}=""', f'没填{plist}'),
            (f'{c(pname)}=0', f'{plist}不在【{plist}】表（新{plist}先加进去）'),
            (f'NOT(ISNUMBER({c("amt")}))', '没有金额（填数量、单价，或者直接填金额）'),
            (f'AND({c("first")}=0,{firstp}<>{c(pname)})', f'同一个单号前面那一行的{plist}不一样'),
        ]
        if sf:
            checks += [
                (f'AND({tr(c("no"))}<>"",OR(ISNUMBER(MATCH({esc(c("key"))},销售合同键,0)),ISNUMBER(MATCH({esc(c("key"))},维保合同键,0))))',
                 '单号跟合同号重复（收款、发票分不清）'),
                (f'AND({c("lt")}=0,{c("ck")}<>"",OR(ISNUMBER(MATCH({esc(c("ck"))},销售合同键,0)),ISNUMBER(MATCH({esc(c("ck"))},维保合同键,0))))',
                 '关联合同是别的客户的（按单独一张收费单算）'),
            ]
        else:
            checks += [
                (f'AND({tr(c("no"))}<>"",ISNUMBER(MATCH({esc(c("key"))},采购合同键,0)))', '单号跟采购合同号重复（付款、发票分不清）'),
                (f'AND({c("lt")}=0,{c("ck")}<>"",ISNUMBER(MATCH({esc(c("ck"))},采购合同键,0)))', '采购合同是别的供应商的（按单独一张配件单算）'),
            ]
        checks += [
            (f'AND({tr(c("co"))}<>"",{c("co_i")}=0)', ('开票公司' if sf else '签约公司') + '不在【基础资料】的开票公司表'),
            (f'AND({tr(c("mod"))}<>"",{c("mod_i")}=0)', '业务模块只选 销售安装、维修保养、配件'),
            (f'AND({tr(c("rate"))}<>"",{c("rate_u")}="")', '税率要填数字（13% 这样）'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
            (f'AND({tr(c("term"))}<>"",NOT(ISNUMBER({c("term")})))', '账期填月数（例如 3）'),
            (f'AND({c("ck")}<>"",{c("lt")}=0)', ('注意：关联合同号在【销售安装合同】【维保合同】里找不到（按单独一张收费单算）' if sf else
                                              '注意：采购合同号在【采购合同】里找不到（按单独一张配件单算）')),
        ]
        if not sf:
            checks.append((f'AND({tr(c("use"))}<>"",{c("use_k")}="")', '注意：用在哪个合同：合同号找不到（不算进合同成本）'))
        checks += [
            (f'{tr(c("item"))}=""', '注意：没填' + ('内容' if sf else '配件名称')),
            (f'AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")}),ABS({c("amt_u")}-ROUND(N({c("qty")})*N({c("price")}),2))>0.005)',
             '注意：金额≠数量×单价（手改过的）'),
            (f'AND({tr(c("rate"))}="",{c("ok")}=1)', '注意：没有税率'),
            (f'AND({c("lt")}>0,{c("first")}=1)', '（挂在合同上：收款、发票看合同那一行）' if sf else '（挂在采购合同上：付款、收票看合同那一行）'),
        ]
        f['tip'] = codechain(checks, empty_if=f'NOT({used})')
        f['err'] = err_flag(c('tip'))
        fm2 = {'date_u': DATE, 'key': None, 'ck': None, 'lk': None, 'own': None, 'use_k': None, 'amt_u': MONEY, 'rate_u': RATE,
               'due': DATE, 'stot': MONEY, sgot: MONEY, 'sbal': MONEY}
        put(ws, r, C, f, hidden, fm2)
    finish(ws, C, hidden, C['tip'], r1, last)
    print_to_last(ws, [C['no'], C['date'], C[pk], C['item']], C['err'], last, r1)
    dv(ws, f'=L_{plist}', f'{C[pk]}{R0}:{C[pk]}{r1}', warn=True)
    dv(ws, '=L_公司', f'{C["co"]}{R0}:{C["co"]}{r1}')
    dv(ws, ','.join(MODS[:3]), f'{C["mod"]}{R0}:{C["mod"]}{r1}')
    dv(ws, RATE_TXT, f'{C["rate"]}{R0}:{C["rate"]}{r1}', stop=False)
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{r1}')


def _sf(ws):
    _slip(ws, 'sf')


def _pj(ws):
    _slip(ws, 'pj')


# ===================================================================== 应收应付调整
def _tz(ws):
    C = TZc
    last = list_sheet(ws, TZ_SPEC, C, TZ_INPUT, TZ_HIDDEN, TZ1, f'{CO} · 应收应付调整（扣款、折让、结算差额、坏账核销…）',
                      '应收、应付要多算或少算一笔、又不是合同、收费单、配件单本身的，在这里登一行：应收（客户）或应付（供应商）、单位、金额（正数＝多要／多付，'
                      '负数＝少收／少付：例如客户扣了维保费 500 填 -500）。关联单号填合同号或单号：算进那个合同（单）；空着＝只算这家的总账。'
                      '要发票的合同，调整也跟着改应开票金额。',
                      {'date': 16, 'side': 8, 'party': 16, 'ref': 15, 'amt': 13, 'kind': 10, 'note': 26, 'tip': 40},
                      'C4', TAB_BLUE, note_h=48, fmts={'date': DATE_CN, 'amt': MONEY})
    for r in range(R0, TZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        key, sd = c('key'), c('sd')
        q1 = f'=IF({sd}=1,{pos(key, "销售合同键")},IF({sd}=2,{pos(key, "采购合同键")},0))'
        q2 = f'=IF({sd}=1,{pos(key, "维保合同键")},IF({sd}=2,{pos(key, "配件单键")},0))'
        q3 = f'=IF({sd}=1,{pos(key, "收费单键")},0)'
        qs = (c('q1'), c('q2'), c('q3'))
        att = lambda a: f'IF({sd}=1,{item_attr(1, *qs, a)},IF({sd}=2,{item_attr(2, *qs, a)},{chr(34) * 2 if a == "ik" else 0}))'
        q1_, q2_, q3_ = qs
        need_item = (f'IF({sd}=1,IF({q1_}>0,INDEX(销售合同要票,{q1_}),IF({q2_}>0,INDEX(维保合同要票,{q2_}),IF({q3_}>0,INDEX(收费单要票,{q3_}),-1))),'
                     f'IF({q1_}>0,INDEX(采购合同要票,{q1_}),IF({q2_}>0,INDEX(配件单要票,{q2_}),-1)))')
        term_item = (f'IF({sd}=1,IF({q1_}>0,INDEX(销售合同账期,{q1_}),IF({q2_}>0,INDEX(维保合同账期,{q2_}),IF({q3_}>0,INDEX(收费单账期,{q3_}),-1))),'
                     f'IF({q1_}>0,INDEX(采购合同账期,{q1_}),IF({q2_}>0,INDEX(配件单账期,{q2_}),-1)))')
        party_need = f'IF({c("pi")}=0,0,IF({sd}=1,INDEX(客户要票,{c("pi")}),INDEX(供应商要票,{c("pi")})))'
        party_term = f'IF({c("pi")}=0,默认账期,IF({sd}=1,INDEX(客户账期,{c("pi")}),INDEX(供应商账期,{c("pi")})))'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'sd': f'=IF({tr(c("side"))}="应收",1,IF({tr(c("side"))}="应付",2,0))',
            'pi': f'=IF({sd}=1,{idx(c("party"), "客户")},IF({sd}=2,{idx(c("party"), "供应商")},0))',
            'key': '=' + key_of(c('ref')),
            'q1': q1, 'q2': q2, 'q3': q3,
            'ipi': '=' + att('pi'),
            'ik': f'=IF(AND({c("ipi")}>0,{c("ipi")}={c("pi")}),{att("ik")},"")',
            'ink': f'=IF({c("ik")}="",0,{att("con")})',
            'mod_i': f'=IF({c("ik")}="",0,{att("mod")})',
            'co_i': f'=IF({c("ik")}="",0,{att("co")})',
            'need_u': f'=IF(AND({c("ik")}<>"",{need_item}>=0),{need_item},{party_need})',
            'term_u': f'=IF(AND({c("ik")}<>"",{term_item}>=0),{term_item},{party_term})',
            'due': f'=IF({c("date_u")}=0,0,EDATE({c("date_u")},{c("term_u")}))',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{sd}>0,{c("pi")}>0,ISNUMBER({c("amt")})),1,0)',
            'amt_u': f'=IF({c("ok")}=1,N({c("amt")}),0)',
        }
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算）') + [
            (f'{sd}=0', '应收／应付要选（应收＝客户，应付＝供应商）'),
            (f'{tr(c("party"))}=""', '没填单位'),
            (f'{c("pi")}=0', '单位不在' + '【客户】（应收）或【供应商】（应付）表'),
            (f'NOT(ISNUMBER({c("amt")}))', '没填金额'),
            (f'AND({c("key")}<>"",{c("ipi")}>0,{c("ik")}="")', '关联单号是别的单位的合同（单）：没算进那个合同'),
            (f'AND({c("key")}<>"",{c("ik")}="")', '注意：关联单号找不到（只算这家的总账）'),
            (f'AND({tr(c("kind"))}<>"",ISERROR(FIND({tr(c("kind"))},"{ADJ_KINDS}")))', '注意：类型不是常用的那几种'),
        ], empty_if=f'AND({c("date")}="",{tr(c("side"))}="",{tr(c("party"))}="",{tr(c("ref"))}="",{tr(c("amt"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, TZ_HIDDEN, {'date_u': DATE, 'key': None, 'ik': None, 'due': DATE, 'amt_u': MONEY})
    finish(ws, C, TZ_HIDDEN, C['tip'], TZ1, last)
    print_to_last(ws, [C['date'], C['party'], C['amt']], C['err'], last, TZ1)
    dv(ws, '应收,应付', f'{C["side"]}{R0}:{C["side"]}{TZ1}')
    dv(ws, ADJ_KINDS, f'{C["kind"]}{R0}:{C["kind"]}{TZ1}', stop=False)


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
    side = 1 if xx else 2
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} · {kind}发票（电子税务局导出的整张表，从 A4 开始贴）', C['tip'])
    note(ws, f'三家公司分别在电子税务局 → 发票业务 → 发票查询统计 → 全量发票查询，选「{"开具" if xx else "取得"}发票」导出，打开导出的表整张复制（带表头），'
             '贴到这张表 A4，下一次、下一家公司接着往下贴（重复贴的同一张票只算一次；「发票基础信息」「发票明细」两种都可以，同一张票两种都贴了只算基础信息）。'
             f'右边自动认出开票日期、金额、税额、税率，按{"购方" if xx else "销方"}名称对到{party}、按{"销方" if xx else "购方"}名称对到我们哪家公司；'
             f'对不上的在「对应单位」「开票公司」手选。「对应合同／单号」填这张票是哪个合同（或{"收费单" if xx else "配件单"}）的，'
             f'这家只有一个合同的自动带（淡绿，可改）：合同的已{"开" if xx else "收"}票就算得到。作废的票不算，红字发票（负数）照算。',
         C['tip'], height=78)
    ws.freeze_panes = 'A4'
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴导出的整张表（A～{FP_LAST}，带表头）')
    c3.font = F_NOTE
    for cc in range(1, CI(FP_LAST) + 1):
        ws.column_dimensions[CL(cc)].width = 11
    ws.column_dimensions[CL(CI(FP_LAST) + 1)].width = 2
    labels = {'pick': f'对应{party}（手选；空＝自动）', 'party': f'对应{party}', 'co': '我方公司', 'copick': '开票公司\n（手选；空＝按名称）'}
    for k, h in FP_SPEC:
        head(ws, 3, C[k], labels.get(k, h), helper=k in FP_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {C['pick']: 13, C['ref']: 15, C['copick']: 10, C['party']: 13, C['co']: 9, C['date_u']: 14, C['amt']: 12, C['tax']: 11,
                C['total']: 13, C['rate']: 7, C['mod']: 9, C['use']: 6, C['tip']: 44})
    for r in range(R0, r1 + 1):
        inp(ws, r, C['pick'])
        inp(ws, r, C['copick'])
    row = lambda r: f'$A{r}:${FP_LAST}{r}'
    lst, nml = party, party + '开票名'
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        calc_cell(ws, r, C['ref'], f'=IF({c("party_i")}=0,"",IF(INDEX({party}合同数,{c("party_i")})=1,INDEX({party}唯一合同,{c("party_i")}),""))', GEN)
        f = {'is_hdr': f'=IF(AND(COUNTIF({row(r)},"开票日期")>0,COUNTIF({row(r)},"金额")+COUNTIF({row(r)},"价税合计")>0),1,0)'}
        for k in ('date', 'no', 'code', 'no2', 'buy', 'sell', 'amt', 'tax', 'total', 'status', 'kind', 'goods', 'rate'):
            m = '0'
            for nm_ in reversed(FP_NAMES[k]):
                m = f'IFERROR(MATCH("{nm_}",{row(r)},0),{m})'
            prev = str(FP_DEFAULT[k]) if r == R0 else f'{C["p_" + k]}{r - 1}'
            f['p_' + k] = f'=IF({c("is_hdr")}=1,{m},{prev})'
        v = lambda k: f'IF({c("p_" + k)}=0,"",INDEX({row(r)},1,{c("p_" + k)}))'
        f.update({
            # "#" in front: Excel's COUNTIF/COUNTIFS read a 20-digit 数电发票号码 as a number and compare only 15 digits
            'no': (f'=IF({c("is_hdr")}=1,"",IF(TRIM({v("no")}&""&{v("code")}&""&{v("no2")}&"")="","",'
                   f'"#"&TRIM(IF({v("no")}&""<>"",{v("no")}&"",{v("code")}&""&{v("no2")}&""))))'),
            'other': f'=IF({c("is_hdr")}=1,"",TRIM({v(other)}&""))',
            'ours': f'=IF({c("is_hdr")}=1,"",TRIM({v(ours)}&""))',
            'amt': f'=IF({c("data")}=0,"",{num(v("amt"))})',
            'tax': f'=IF({c("data")}=0,"",{num(v("tax"))})',
            'status': f'=IF({c("is_hdr")}=1,"",TRIM({v("status")}&""))',
            'kind': f'=IF({c("is_hdr")}=1,"",TRIM({v("kind")}&""))',
            'goods': f'=IF({c("is_hdr")}=1,"",TRIM({v("goods")}&""))',
            'rtxt': f'=IF({c("is_hdr")}=1,"",TRIM({v("rate")}&""))',
            'fmt': f'=IF({c("p_goods")}>0,"明细","基础")',
            'data': (f'=IF({c("is_hdr")}=1,0,IF(AND({c("no")}<>"",OR({num(v("amt"))}<>0,{num(v("tax"))}<>0,{num(v("total"))}<>0)),1,0))'),
            'date_u': f'=IF({c("data")}=0,"",{datev(v("date"))})',
            'total': f'=IF({c("data")}=0,"",IF({c("p_total")}>0,{num(v("total"))},{num(v("amt"))}+{num(v("tax"))}))',
            'dkey': (f'=IF({c("data")}=0,"",{c("no")}&"|"&{c("goods")}&"|"&TEXT(N({c("amt")}),"0.00")&"|"&TEXT(N({c("tax")}),"0.00"))'),
        })
        dup = f'COUNTIF(${C["dkey"]}$3:{C["dkey"]}{r - 1},{esc(c("dkey"))})>0'
        basic = (f'AND({c("fmt")}="明细",COUNTIFS(${C["no"]}${R0}:${C["no"]}${r1},{esc(c("no"))},${C["fmt"]}${R0}:${C["fmt"]}${r1},"基础",'
                 f'${C["data"]}${R0}:${C["data"]}${r1},1)>0)')
        void = f'ISNUMBER(FIND("作废",{c("status")}))'
        f['use'] = (f'=IF({c("data")}=0,0,IF(NOT(ISNUMBER({c("date_u")})),0,IF({c("date_u")}<开账日,0,IF({void},0,IF({dup},0,'
                    f'IF({basic},0,1))))))')
        pk = tr(c('pick'))
        contain = f'IFERROR(LOOKUP(2,1/(ISNUMBER(SEARCH({lst},{c("other")}))*(LEN({lst})>=2)),ROW({lst})-{R0 - 1}),0)'
        f['party_i'] = (f'=IF({c("data")}=0,0,IF({pk}<>"",IFERROR(MATCH({esc(pk)},{lst},0),0),IF({c("other")}="",0,'
                        f'IFERROR(MATCH({esc(c("other"))},{nml},0),IFERROR(MATCH({esc(c("other"))},{lst},0),{contain})))))')
        f['party'] = f'=IF({c("party_i")}=0,"",INDEX({lst},{c("party_i")})&"")'
        cp = tr(c('copick'))
        f['co_i'] = (f'=IF({c("data")}=0,0,IF({cp}<>"",IFERROR(MATCH({esc(cp)},公司,0),0),IF({c("ours")}="",0,'
                     f'IFERROR(MATCH({esc(c("ours"))},公司全称,0),IFERROR(MATCH({esc(c("ours"))},公司,0),0)))))')
        f['co'] = f'=IF({c("co_i")}=0,"",INDEX(公司,{c("co_i")})&"")'
        key = c('rkey')
        f['rkey'] = '=' + key_of(c('ref'))
        f['q1'] = f'={pos(key, "销售合同键" if xx else "采购合同键")}'
        f['q2'] = f'={pos(key, "维保合同键" if xx else "配件单键")}'
        f['q3'] = f'={pos(key, "收费单键")}' if xx else '=0'
        qs = (c('q1'), c('q2'), c('q3'))
        f['ipi'] = '=' + item_attr(side, *qs, 'pi')
        f['ik'] = f'=IF(AND({c("ipi")}>0,{c("ipi")}={c("party_i")}),{item_attr(side, *qs, "ik")},"")'
        f['mod_i'] = f'=IF({c("ik")}="",0,{item_attr(side, *qs, "mod")})'
        f['mod'] = f'={mod_name(c("mod_i"))}'
        rt = c('rtxt')
        f['rate_u'] = (f'=IF({c("data")}=0,"",IF(ISNUMBER({rate_of(rt)}),{rate_of(rt)},IF(N({c("amt")})=0,"",ROUND(N({c("tax")})/N({c("amt")}),3))))')
        ru = c('rate_u')
        rb = '7'
        for n_, rv in reversed(list(enumerate(RATES, 1))):
            rb = f'IF(ROUND({ru},2)={rv},{n_},{rb})'
        f['rb'] = f'=IF({ru}="",7,{rb})'
        f['rate'] = f'={ru}'
        f['first'] = (f'=IF({c("use")}=0,0,IF(COUNTIFS(${C["no"]}$3:{C["no"]}{r - 1},{esc(c("no"))},${C["use"]}$3:{C["use"]}{r - 1},1)=0,1,0))')
        chain = codechain([
            (f'NOT(ISNUMBER({c("date_u")}))', '开票日期认不出来（这行不算）'),
            (f'{c("date_u")}<开账日', '（开账以前开的票，不算：开账那天还没' + ('开的票填在【客户】期初未开票）' if xx else '来的票填在【供应商】期初未收票）')),
            (void, '（作废的票，不算）'),
            (dup, '（重复贴的，不算）'),
            (basic, '（这张票的基础信息已经贴了，明细不重复算）'),
            (f'AND({pk}<>"",{c("party_i")}=0)', f'手选的{party}不在【{party}】表'),
            (f'{c("party_i")}=0', f'{"购方" if xx else "销方"}名称对不上{party}：在「对应{party}」手选，或者在【{party}】表填开票名称'),
            (f'AND({cp}<>"",{c("co_i")}=0)', '手选的开票公司不在【基础资料】的开票公司表'),
            (f'{c("co_i")}=0', f'{"销方" if xx else "购方"}名称对不上我们的公司：在「开票公司」手选，或者到【基础资料】填公司全称'),
            (f'AND({c("rkey")}<>"",{c("ipi")}>0,{c("ik")}="")', '对应合同／单号是别的单位的（没算进那个合同）'),
            (f'AND({c("rkey")}<>"",{c("ik")}="")', '注意：对应合同／单号找不到（只算这家的总账）'),
            (f'AND({c("rkey")}="",INDEX({party}合同数,MAX(1,{c("party_i")}))>1)', '注意：这家有几个合同：对应合同／单号填一下，合同的已开票才算得到'),
            (f'INDEX({party}要票,MAX(1,{c("party_i")}))=0', f'注意：这家在【{party}】表设的是不要发票'),
            (f'ABS(N({c("amt")})+N({c("tax")})-N({c("total")}))>0.05', '注意：金额＋税额≠价税合计'),
        ])[1:]
        f['tip'] = f'=IF({c("is_hdr")}=1,"（表头）",IF({c("data")}=0,"",{chain}))'
        f['err'] = err_flag(c('tip'))
        text_keys = ('no', 'other', 'ours', 'status', 'kind', 'goods', 'rtxt', 'fmt', 'dkey', 'rkey', 'ik')
        for k, val in f.items():
            if k in FP_HIDDEN:
                helper(ws, r, C[k], val, None if k in text_keys else (RATE if k == 'rate_u' else INT))
            else:
                auto(ws, r, C[k], val, {'date_u': DATE_CN, 'total': MONEY, 'amt': MONEY, 'tax': MONEY, 'use': USE_FMT, 'rate': RATE}.get(k))
    tip_rules(ws, C['tip'], R0, r1)
    for k in FP_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    dv(ws, f'=L_{party}', f'{C["pick"]}{R0}:{C["pick"]}{r1}', warn=True)
    dv(ws, '=L_公司', f'{C["copick"]}{R0}:{C["copick"]}{r1}')
    ws.auto_filter.ref = f'A3:{C["tip"]}{r1}'
