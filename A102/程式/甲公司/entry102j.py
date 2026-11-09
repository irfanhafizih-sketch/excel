"""Build A102-甲公司-1_录入本.xlsx (entry book) for 甲公司: buys 原石 from mines, has A公司 (and maybe others) crush it into
sand / gravel for a processing fee, sells the sand and gravel. Sheets: 基础资料 (settings, 20 fund accounts, 收支类别), 往来单位
(customers, mines, processors, haulers, others in one list), 品种 (原石 and 成品 specs with the cost-sharing weights) + 期初库存,
加工价格 (processing fee per ton by date: by input or by output spec), 原石采购 (one truck or one day a row, with the freight to the
yard), 委外加工 (one batch a row: one 原石 in, up to 6 specs out), 销售明细 (one truck a row, 自提 or 送到 with freight),
资金台帐 (every account mixed, running balance), 费用登记 (owed, not paid yet), 库存盘点, and the two invoice sheets that take the
电子税务局 export pasted as it is. The report book (A102-甲公司-2) works out the moving-average costs and everything else."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout102j import *
from presets102j import *

DATE_CN = 'yyyy"年"m"月"d"日"'
GEN = 'General'
MONEY0 = '#,##0.00;[Red]-#,##0.00;0.00'
TON = '#,##0.00#;[Red]-#,##0.00#;"-"'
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


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def yard_of(x):
    """加工厂 = a 往来单位 of type 加工厂 (0 when not); blank = the first 加工厂"""
    m = f'MATCH({esc(tr(x))},单位,0)'
    return f'IF({tr(x)}="",首加工厂,IFERROR(IF(INDEX(单位类型码,{m})=3,{m},0),0))'


def rate_of(x):
    """税率 typed as 13% / 0.13 / 13 / "13%" → 0.13 ("" when empty or not a number)"""
    v = f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE({tr(x)},"%",""))/IF(ISNUMBER(FIND("%",{x}&"")),100,1),""))'
    return f'IF({tr(x)}="","",IF(ISNUMBER({v}),IF({v}>=1,{v}/100,{v}),""))'


def kind_of(x, default):
    """票种 text → 1 专票, 2 普票, 3 无票／不开票; blank = default; anything else 0"""
    t = tr(x)
    return f'IF({t}="",{default},IF({t}="专票",1,IF({t}="普票",2,IF(OR({t}="无票",{t}="不开票"),3,0))))'


def kind_txt(c, cus=False):
    return f'CHOOSE({c},"专票","普票","{"不开票" if cus else "无票"}")'


def pct(x):
    return f'IF(ISNUMBER({x}),IF({x}>1,{x}/100,{x}),0)'


def dv(ws, formula1, sqref, warn=False, prompt=None, stop=True):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = stop or warn
    if warn:
        d.errorStyle = 'warning'
        d.error = '不在清单里：先到【往来单位】【品种】【基础资料】加上，不然汇总表找不到它'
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


def datechk(d, du, missing, before=None):
    """checks of a date cell d (du = its helper: the day, 0 when not a date)"""
    out = [(f'AND({tr(d)}<>"",{du}=0)', '日期不对（要填真的日期，例如 2026-10-8）'),
           (f'{du}=0', missing)]
    if before:
        out.append((f'{du}<开账日', before))
    return out


def numchk(x, msg):
    return (f'AND({tr(x)}<>"",NOT(ISNUMBER({x})))', msg)


def lookup_price(y, m, p, d):
    """加工价格 for 加工厂 y, 方式 m (1 按投料, 2 按产出), 品种 p at day d: the latest row with 起用日期 ≤ d for this 品种, else the
    latest one with 品种 empty (all); "" when none"""
    spec_ = f'(({y})*1000+{m}*100+({p}))*{KEY_D}'
    gen = f'(({y})*1000+{m}*100)*{KEY_D}'
    mx = lambda b: f'_xlfn.MAXIFS(价键,价键,">="&{b},价键,"<="&({b}+{d}))'
    return f'IFERROR(INDEX(价格,MATCH(IF({mx(spec_)}>0,{mx(spec_)},{mx(gen)}),价键,0)),"")'


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC])
    _dw(s[DW])
    _pz(s[PZ])
    _jj(s[JJ])
    _cg(s[CG])
    _jg(s[JG])
    _xs(s[XS])
    _zj(s[ZJ])
    _fy(s[FY])
    _pd(s[PD])
    _fp(s[XX], '销项')
    _fp(s[JX], '进项')
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    names = {'提示': f"{q(MSG)}$A$2:$A$400", '本公司全称': f"{q(JC)}$B${SET['full']}"}
    for i, nm_ in enumerate(['开账日', '计税码', '销售税率', '默认账期', '损耗提醒', '可抵扣', '首加工厂', '首原石']):
        names[nm_] = f"{q(JC)}${HC}${5 + i}"
    names.update({'账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
                  '类别': rng(JC, CATc['name'], CAT0, CAT1), '类别类型码': rng(JC, CAT_H['ct'], CAT0, CAT1),
                  '类别项目码': rng(JC, CAT_H['pl_i'], CAT0, CAT1)})
    for k, n_ in (('name', '单位'), ('type_i', '单位类型码'), ('kind_i', '单位票种码'), ('rate_u', '单位税率'), ('term_u', '单位账期'),
                  ('nm_u', '单位开票名'), ('kj', '单位加工厂累计')):
        names[n_] = rng(DW, DWc[k], R0, DW1)
    for k, n_ in (('name', '品种'), ('cat_i', '品种类别码'), ('w_u', '品种系数'), ('price', '品种售价'), ('kr', '品种原石累计')):
        names[n_] = rng(PZ, PZc[k], R0, PZ1)
    names.update({'价键': rng(JJ, JJc['key'], R0, JJ1), '价格': rng(JJ, JJc['price'], R0, JJ1)})

    def dyn(sh, c, k, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,MAX({q(sh)}${k}${r0}:${k}${r1})),1)'
    names.update({'L_账户': f'OFFSET({q(JC)}${ACCc["name"]}${ACC0},0,0,MAX(1,COUNTIF({q(JC)}${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},"?*")),1)',
                  'L_类别': f'OFFSET({q(JC)}${CATc["name"]}${CAT0},0,0,MAX(1,COUNTIF({q(JC)}${CATc["name"]}${CAT0}:${CATc["name"]}${CAT1},"?*")),1)',
                  'L_客户': dyn(DW, DWc['lc'], DWc['kc'], R0, DW1), 'L_供应商': dyn(DW, DWc['ls'], DWc['ks'], R0, DW1),
                  'L_加工厂': dyn(DW, DWc['lj'], DWc['kj'], R0, DW1), 'L_单位': dyn(DW, DWc['la'], DWc['ka'], R0, DW1),
                  'L_原石': dyn(PZ, PZc['lr'], PZc['kr'], R0, PZ1), 'L_成品': dyn(PZ, PZc['lf'], PZc['kf'], R0, PZ1),
                  'L_品种': dyn(PZ, PZc['la'], PZc['ka'], R0, PZ1)})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'P')
    note(ws, '淡黄格手填、灰格自动。先填开账日期（从这一天开始用这套帐）和计税方式：一般计税＝销售 13%，专票的进项税可以抵扣（不算成本）；'
             '简易计税＝砂石按 3% 征收，进项税不能抵扣；小规模＝1%。资金账户最多 20 个，期初余额＝开账那天的余额；资金台帐「账户」空着＝第一个账户。'
             '收支类别的「类型」决定资金台帐、费用登记怎么算：收付款冲往来单位的货款，往来＝借款、押金（其他应收应付），费用、收入按「利润表项目」进利润表，'
             '增值税冲应交税费，股东＝实收资本，内部转账只在账户之间倒。', 'P', height=78)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 46, 'B': 22, 'C': 30, 'D': 14, 'E': 9, 'F': 14, 'G': 18, 'H': 22, 'I': 14, 'J': 28, 'K': 2, 'L': 13, 'M': 10,
                'N': 11, 'O': 34, 'P': 30})
    section(ws, 3, '设置', 'A')
    section(ws, 3, '资金账户（最多 20 个）', 'D')
    section(ws, 3, '收支类别（资金台帐、费用登记分类用）', 'L')
    heads(ws, 4, 'A', ['项目', '内容', '提示'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k == 'open':
            c.number_format = DATE_CN
        elif k in ('srate', 'loss'):
            c.number_format = PCT1
        elif k in ('cap0', 'tax0'):
            c.number_format = MONEY
        elif k in ('bank', 'stmt_note', 'full'):
            c.alignment = A_WRAP
        ws.row_dimensions[row].height = 30 if len(SET_LABELS[k]) > 22 or k in ('bank', 'stmt_note') else 16
    ws[f'B{SET["open"]}'] = _datetime.date(2026, 1, 1)
    dv(ws, ','.join(TAX_MODES), f'B{SET["tax"]}')
    dv(ws, RATE_TXT, f'B{SET["srate"]}', stop=False)
    b = lambda k: f'$B${SET[k]}'
    t_ = tr(b('tax'))
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))', DATE),
               ('计税码', f'=IF({t_}="简易计税",2,IF({t_}="小规模",3,1))', INT),
               ('销售税率', f'=IF(ISNUMBER({rate_of(b("srate"))}),{rate_of(b("srate"))},CHOOSE($T$6,0.13,0.03,0.01))', PCT1),
               ('默认账期', f'=IF(ISNUMBER({b("term")}),{b("term")},1)', INT),
               ('损耗提醒', f'=IF(ISNUMBER({b("loss")}),{pct(b("loss"))},0.05)', PCT1),
               ('可抵扣', '=IF($T$6=1,1,0)', INT),
               ('首加工厂', f'=IFERROR(MATCH(1,{rng(DW, DWc["kj"], R0, DW1)},0),0)', INT),
               ('首原石', f'=IFERROR(MATCH(1,{rng(PZ, PZc["kr"], R0, PZ1)},0),0)', INT)]
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    tips = {
        'open': [(f'NOT(ISNUMBER({b("open")}))', '开账日期要填（先按 2026-01-01 算）')],
        'tax': [(f'AND({t_}<>"",{t_}<>"一般计税",{t_}<>"简易计税",{t_}<>"小规模")', '计税方式只选 一般计税、简易计税、小规模'),
                (f'{t_}=""', '注意：计税方式没选（先按一般计税算）')],
        'srate': [(f'AND({tr(b("srate"))}<>"",NOT(ISNUMBER({rate_of(b("srate"))})))', '税率要填数字（13% 这样）')],
        'term': [numchk(b('term'), '账期填月数（例如 1）')],
        'cap0': [numchk(b('cap0'), '要填数字')],
        'tax0': [numchk(b('tax0'), '要填数字')],
        'loss': [numchk(b('loss'), '要填数字（5% 这样）')],
        'full': [(f'{tr(b("full"))}=""', '注意：全称没填（贴发票时核对不了是不是本公司的票）')],
    }
    for k, pairs in tips.items():
        auto(ws, SET[k], 'C', codechain(pairs))
    tip_rules(ws, 'C', SET['name'], SET['stmt_note'])
    # 资金账户
    heads(ws, 4, ACCc['name'], ['账户名称', '类型', '期初余额（开账那天）', '账号', '备注', '当前余额\n（记到最后）', '提示'], height=36)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    for i in range(ACC0, ACC1 + 1):
        p = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None,) * 5
        for k, v in zip(['name', 'type', 'open', 'no', 'note'], p):
            c = inp(ws, i, ACCc[k], v, MONEY if k == 'open' else None)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        auto(ws, i, ACCc['bal'], f'=IF({a}="","",ROUND(N({ACCc["open"]}{i})+SUMIFS({zj("net")},{zj("acct_i")},{j})'
                                f'-SUMIFS({zj("net")},{zj("peer_u")},{j}),2))', MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},{esc(a)})>1', '账户名称重复（台帐只算在第一个）'),
            (f'{tr(ACCc["type"] + str(i))}=""', '注意：类型没选'),
            numchk(f'{ACCc["open"]}{i}', '期初余额要填数字'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # 收支类别
    heads(ws, 4, CATc['name'], ['收支类别', '类型', '利润表项目\n（费用、收入类）', '说明', '提示'], height=36)
    helper(ws, 4, CAT_H['ct'], '类型码')
    helper(ws, 4, CAT_H['pl_i'], '项目码')
    for i in range(CAT0, CAT1 + 1):
        p = CATS[i - CAT0] if i - CAT0 < len(CATS) else (None,) * 4
        for k, v in zip(['name', 'type', 'pl', 'note'], p):
            c = inp(ws, i, CATc[k], v)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        t_ = tr(f'{CATc["type"]}{i}')
        p_ = tr(f'{CATc["pl"]}{i}')
        chain = '0'
        for n_, tname in reversed(list(enumerate(CAT_TYPES, 1))):
            chain = f'IF({t_}="{tname}",{n_},{chain})'
        helper(ws, i, CAT_H['ct'], f'=IF({a}="",0,{chain})', INT)
        ct = f'{CAT_H["ct"]}{i}'
        pchain = '0'
        for n_, pname in reversed(list(enumerate(PL_ITEMS, 1))):
            pchain = f'IF({p_}="{pname}",{n_},{pchain})'
        exp_ok = f'AND({pchain}>=1,{pchain}<={len(PL_EXP)})'
        inc_ok = f'{pchain}>{len(PL_EXP)}'
        helper(ws, i, CAT_H['pl_i'], (f'=IF({ct}=3,IF({p_}="",{PL["管理费用"]},IF({exp_ok},{pchain},{PL["管理费用"]})),'
                                       f'IF({ct}=4,IF({p_}="",{PL["其他收入"]},IF({inc_ok},{pchain},{PL["其他收入"]})),0))'), INT)
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${CATc["name"]}${CAT0}:${CATc["name"]}${CAT1},{esc(a)})>1', '类别重复（只认第一个）'),
            (f'{ct}=0', '类型要选（收付款、往来、费用、收入、增值税、股东、内部转账）'),
            (f'AND({ct}=3,{p_}<>"",NOT({exp_ok}))', '费用类的利润表项目只选 营业成本、销售费用、管理费用、财务费用、税金及附加、营业外支出、所得税'),
            (f'AND({ct}=4,{p_}<>"",NOT({inc_ok}))', '收入类的利润表项目只选 其他收入、营业外收入'),
            (f'AND({ct}=3,{p_}="")', '注意：利润表项目没选（先算管理费用）'),
            (f'AND({ct}=4,{p_}="")', '注意：利润表项目没选（先算其他收入）'),
            (f'AND({ct}<>3,{ct}<>4,{p_}<>"")', '注意：只有费用、收入类才用利润表项目（这一类不进利润表）'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(PL_ITEMS), f'{CATc["pl"]}{CAT0}:{CATc["pl"]}{CAT1}')
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    for c in (HC, CAT_H['ct'], CAT_H['pl_i']):
        ws.column_dimensions[c].hidden = True
    # row heights: the longest wrapped text of the row (settings label / value, account note, category note)
    per_line = {'A': 22, 'B': 10, ACCc['note']: 10, CATc['note']: 16}
    for row in range(5, CAT1 + 1):
        lines = 1
        for col_, n in per_line.items():
            v = ws[f'{col_}{row}'].value
            if isinstance(v, str) and not v.startswith('='):
                lines = max(lines, -(-len(v) // n))
        ws.row_dimensions[row].height = max(16, min(4, lines) * 14 + 2)
    for col_ in ('B', ACCc['note'], CATc['note']):
        for row in range(5, CAT1 + 1):
            ws[f'{col_}{row}'].alignment = A_WRAP


# ===================================================================== 往来单位
def _dw(ws):
    C = DWc
    last = list_sheet(ws, DW_SPEC, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} · 往来单位（客户、矿场、加工厂、运输、其他供应商、个人，一个一行）',
                      '名称用平常记账的简称（各表都选它）；类型决定它出现在哪个下拉、应收还是应付。开票名称＝发票上的全称：贴进来的发票按名称对单位，'
                      '先对开票名称、再对简称、再看全称里有没有简称。票种：客户要开什么票（专票／普票／不开票），供应商给我们什么票（专票／普票／无票）；'
                      '空着＝专票（个人＝无票）。税率空着按类型：客户＝【基础资料】的销售税率，运输 9%，个人 0，其他 13%；采购、运费、加工费的税率、票种按这里带出来，'
                      '每一行可以改。账期（月）空着＝默认账期，算逾期用。期初应收／应付＝开账那天的货款余额，期初其他往来＝借款、押金（正＝对方欠我们）。'
                      '右边灰格是记到最后的货款余额（正＝对方欠我们：应收、预付；负＝我们欠对方：应付、预收）。加工厂可以有几个（报表分前 5 个）。',
                      {'name': 16, 'type': 10, 'full': 28, 'kind': 11, 'rate': 8, 'term': 9, 'open_r': 13, 'open_p': 13, 'open_o': 13,
                       'inv0': 13, 'contact': 10, 'phone': 13, 'note': 24, 'h_bal': 14, 'o_bal': 13, 'ninv': 14, 'tip': 36},
                      'B4', TAB_GRAY, note_h=92, fmts={'open_r': MONEY, 'open_p': MONEY, 'open_o': MONEY, 'inv0': MONEY, 'rate': RATE,
                                                       'term': GEN, 'phone': '@'})
    for i, p in enumerate(PARTIES):
        for k, v in zip(DW_INPUT, p):
            if v is not None:
                ws[f'{C[k]}{R0 + i}'] = v
    S = lambda sh, CC, k, R1: rng(sh, CC[k], R0, R1)
    cg = lambda k: S(CG, CGc, k, CG1)
    xs = lambda k: S(XS, XSc, k, XS1)
    jg = lambda k: S(JG, JGc, k, JG1)
    fy = lambda k: S(FY, FYc, k, FY1)
    zj = lambda k: S(ZJ, ZJc, k, ZJ1)
    rr = lambda k: f'${C[k]}${R0}:${C[k]}${DW1}'
    type_chain = '0'
    for n_, t in reversed(list(enumerate(DW_TYPES, 1))):
        type_chain = f'IF({tr("{T}")}="{t}",{n_},{type_chain})'
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = c('name')
        ti = c('type_i')
        prev = lambda k: '0' if r == R0 else f'{C[k]}{r - 1}'
        lst = lambda kcol: f'=IFERROR(INDEX({rr("name")},MATCH({i},{rr(kcol)},0))&"","")'
        f = {
            'type_i': f'=IF({n}="",0,{type_chain.replace("{T}", c("type"))})',
            'kind_i': f'=IF({n}="",0,MAX(1,{kind_of(c("kind"), f"IF({ti}=6,3,1)")}))',
            'rate_u': (f'=IF({n}="",0,IF({tr(c("rate"))}<>"",N({rate_of(c("rate"))}),'
                       f'CHOOSE(MAX(1,{ti}),销售税率,0.13,0.13,0.09,0.13,0,0.13)))'),
            'term_u': f'=IF(ISNUMBER({c("term")}),{c("term")},默认账期)',
            'nm_u': f'=IF({n}="","",IF({tr(c("full"))}="",{tr(n)},{tr(c("full"))}))',
            'h0': f'=IF({n}="",0,N({c("open_r")})-N({c("open_p")}))',
            'o0': f'=IF({n}="",0,N({c("open_o")}))',
            'kc': f'={prev("kc")}+IF({ti}=1,1,0)', 'lc': lst('kc'),
            'ks': f'={prev("ks")}+IF({ti}>1,1,0)', 'ls': lst('ks'),
            'kj': f'={prev("kj")}+IF({ti}=3,1,0)', 'lj': lst('kj'),
            'ka': f'={prev("ka")}+IF({n}<>"",1,0)', 'la': lst('ka'),
        }
        hbal = (f'{c("h0")}+SUMIFS({xs("amt_u")},{xs("cus_i")},{i})-SUMIFS({cg("amt_u")},{cg("sup_i")},{i})'
                f'-SUMIFS({cg("famt_u")},{cg("fpay_i")},{i})-SUMIFS({xs("famt_u")},{xs("fpay_i")},{i})-SUMIFS({jg("fee_u")},{jg("yard_i")},{i})'
                f'+SUMIFS({fy("h")},{fy("unit_i")},{i})+SUMIFS({zj("h")},{zj("unit_i")},{i})')
        need = lambda col, k_, crit: f'SUMIFS({col},{crit},{i},{k_},">0",{k_},"<3")'
        ninv_c = (f'N({c("inv0")})+{need(xs("amt_u"), xs("kind_i"), xs("cus_i"))}'
                  f'-SUMIFS({S(XX, FPc, "total", XX1)},{S(XX, FPc, "party_i", XX1)},{i},{S(XX, FPc, "use", XX1)},1)')
        ninv_s = (f'N({c("inv0")})+{need(cg("amt_u"), cg("kind_i"), cg("sup_i"))}+{need(cg("famt_u"), cg("fkind_i"), cg("fpay_i"))}'
                  f'+{need(xs("famt_u"), xs("fkind_i"), xs("fpay_i"))}+{need(jg("fee_u"), jg("kind_i"), jg("yard_i"))}'
                  f'+SUMIFS({fy("amt_u")},{fy("unit_i")},{i},{fy("kind_i")},">0",{fy("kind_i")},"<3",{fy("ct")},3)'
                  f'-SUMIFS({S(JX, FPc, "total", JX1)},{S(JX, FPc, "party_i", JX1)},{i},{S(JX, FPc, "use", JX1)},1)')
        f.update({
            'h_bal': f'=IF({n}="","",ROUND({hbal},2))',
            'o_bal': f'=IF({n}="","",ROUND({c("o0")}+SUMIFS({zj("o")},{zj("unit_i")},{i}),2))',
            'ninv': f'=IF({n}="","",ROUND(IF({ti}=1,{ninv_c},{ninv_s}),2))',
        })
        kd = tr(c('kind'))
        f['tip'] = codechain([
            (wild(n), WILD_MSG),
            (f'COUNTIF({rr("name")},{esc(n)})>1', '名称重复（只认第一个）'),
            (f'{ti}=0', '类型要选（客户、矿场、加工厂、运输、其他供应商、个人、其他）'),
            (f'AND({kd}<>"",{kd}<>"专票",{kd}<>"普票",{kd}<>"无票",{kd}<>"不开票")', '票种只选 专票、普票、无票（客户可以写 不开票）'),
            (f'AND({tr(c("rate"))}<>"",NOT(ISNUMBER({rate_of(c("rate"))})))', '税率要填数字（13% 这样）'),
            numchk(c('term'), '账期填月数（例如 1）'),
            numchk(c('open_r'), '期初应收要填数字'), numchk(c('open_p'), '期初应付要填数字'), numchk(c('open_o'), '期初其他往来要填数字'),
            numchk(c('inv0'), '期初未开票／未收票要填数字'),
            (f'AND({c("full")}<>"",COUNTIF({rr("nm_u")},{esc(c("nm_u"))})>1)', '注意：开票名称跟别的单位一样（发票只认第一个）'),
            (f'AND({tr(c("full"))}="",LEN({tr(n)})<2)', '注意：名称只有一个字，发票的全称可能对错（填开票名称就不会）'),
            (f'AND({ti}=3,{c("kj")}>{N_YD})', f'注意：加工厂超过 {N_YD} 个，报表只分前 {N_YD} 个'),
            (f'AND({ti}=1,N({c("open_p")})<>0)', '（客户的期初应付＝开账时客户先付的钱，算预收）'),
            (f'AND({ti}>1,N({c("open_r")})<>0)', '（供应商的期初应收＝开账时我们先付的钱，算预付）'),
        ], empty_if=f'{n}=""')
        put(ws, r, C, f, DW_HIDDEN, {'rate_u': RATE, 'nm_u': None, 'lc': None, 'ls': None, 'lj': None, 'la': None, 'h0': MONEY,
                                     'o0': MONEY, 'h_bal': MONEY, 'o_bal': MONEY, 'ninv': MONEY})
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    print_to_last(ws, [C['name']], C['ka'], last, DW1)
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')
    dv(ws, '专票,普票,无票,不开票', f'{C["kind"]}{R0}:{C["kind"]}{DW1}')
    dv(ws, RATE_TXT, f'{C["rate"]}{R0}:{C["rate"]}{DW1}', stop=False)
    cf_remind(ws, f'{C["h_bal"]}{R0}:{C["h_bal"]}{DW1}', f'N(${C["h_bal"]}{R0})<-0.005')


# ===================================================================== 品种 + 期初库存
def _pz(ws):
    C, Q = PZc, QKc
    ws.sheet_properties.tabColor = TAB_GRAY
    lastq = Q['tip']
    title(ws, f'{CO} · 品种（原石、成品规格）和期初库存', lastq)
    note(ws, '左边：每个品种一行。类别：原石＝矿场买来、送去加工的；成品＝加工出来（或者外购）卖的砂石规格。分摊系数（成品用，空＝1）：'
             '一批加工的成本（投料的原石成本＋加工费）按「产出吨数×分摊系数」分给各个规格，例如石粉填 0.5 就只分一半。默认售价：销售明细单价空着就用它。'
             '参考成本单价：库存是 0 还在出库（先卖后记加工）时，先按最近一次进价、没有就按这个价算成本。'
             '右边：期初库存＝开账那天在加工厂的原石、成品，数量（吨）和金额（成本；一般计税不含能抵扣的进项税）。', lastq, height=64)
    ws.freeze_panes = 'B4'
    for k, h in PZ_SPEC:
        head(ws, 3, C[k], h, helper=k in PZ_HIDDEN)
    for k, h in QK_SPEC:
        head(ws, 3, Q[k], h, helper=k in QK_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {C['name']: 18, C['cat']: 9, C['w']: 9, C['price']: 11, C['ref']: 12, C['note']: 26, C['tip']: 30,
                Q['yard']: 13, Q['pz']: 16, Q['qty']: 11, Q['amt']: 14, Q['note']: 18, Q['tip']: 30})
    ws.column_dimensions[CL(len(PZ_SPEC) + 1)].width = 2
    for r in range(R0, PZ1 + 1):
        for k in PZ_INPUT:
            inp(ws, r, C[k], None, MONEY if k in ('price', 'ref') else GEN if k == 'w' else None)
    for i, p in enumerate(PZS):
        for k, v in zip(PZ_INPUT, p):
            if v is not None:
                ws[f'{C[k]}{R0 + i}'] = v
    rr = lambda k: f'${C[k]}${R0}:${C[k]}${PZ1}'
    for r in range(R0, PZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = c('name')
        ci_ = c('cat_i')
        prev = lambda k: '0' if r == R0 else f'{C[k]}{r - 1}'
        lst = lambda kcol: f'=IFERROR(INDEX({rr("name")},MATCH({i},{rr(kcol)},0))&"","")'
        f = {
            'cat_i': f'=IF({n}="",0,IF({tr(c("cat"))}="原石",1,IF({tr(c("cat"))}="成品",2,0)))',
            'w_u': f'=IF(AND(ISNUMBER({c("w")}),N({c("w")})>0),{c("w")},1)',
            'kr': f'={prev("kr")}+IF({ci_}=1,1,0)', 'lr': lst('kr'),
            'kf': f'={prev("kf")}+IF({ci_}=2,1,0)', 'lf': lst('kf'),
            'ka': f'={prev("ka")}+IF({n}<>"",1,0)', 'la': lst('ka'),
        }
        f['tip'] = codechain([
            (wild(n), WILD_MSG),
            (f'COUNTIF({rr("name")},{esc(n)})>1', '品种重复（只认第一个）'),
            (f'{ci_}=0', '类别只选 原石 或 成品'),
            (f'AND({tr(c("w"))}<>"",OR(NOT(ISNUMBER({c("w")})),N({c("w")})<=0))', '分摊系数要填大于 0 的数（空＝1）'),
            numchk(c('price'), '默认售价要填数字'),
            numchk(c('ref'), '参考成本单价要填数字'),
            (f'AND({ci_}=1,{tr(c("w"))}<>"")', '注意：分摊系数只对成品有用'),
        ], empty_if=f'{n}=""')
        put(ws, r, C, f, PZ_HIDDEN, {'w_u': GEN, 'lr': None, 'lf': None, 'la': None})
    tip_rules(ws, C['tip'], R0, PZ1)
    dv(ws, ','.join(PZ_CATS), f'{C["cat"]}{R0}:{C["cat"]}{PZ1}')
    # 期初库存
    for r in range(QK0, QK1 + 1):
        for k in QK_INPUT:
            inp(ws, r, Q[k], None, TON if k == 'qty' else MONEY if k == 'amt' else None)
    kk_rng = f'${Q["kk"]}${QK0}:${Q["kk"]}${QK1}'
    for r in range(QK0, QK1 + 1):
        c = lambda k: f'{Q[k]}{r}'
        used = f'OR({tr(c("yard"))}<>"",{tr(c("pz"))}<>"",{tr(c("qty"))}<>"",{tr(c("amt"))}<>"")'
        f = {
            'yard_i': f'={yard_of(c("yard"))}',
            'pz_i': '=' + idx(c('pz'), '品种'),
            'kk': f'=IF(AND({c("yard_i")}>0,{c("pz_i")}>0),{c("yard_i")}*100+{c("pz_i")},0)',
            'ok': f'=IF(AND({c("kk")}>0,OR(N({c("qty")})<>0,N({c("amt")})<>0)),1,0)',
            'qty_u': f'=IF({c("ok")}=1,N({c("qty")}),0)',
            'amt_u': f'=IF({c("ok")}=1,N({c("amt")}),0)',
            'cat': f'=IF({c("pz_i")}=0,0,INDEX(品种类别码,{c("pz_i")}))',
        }
        f['tip'] = codechain([
            (f'{tr(c("pz"))}=""', '没填品种'),
            (f'{c("pz_i")}=0', '品种不在左边的品种表'),
            (f'AND({tr(c("yard"))}<>"",{c("yard_i")}=0)', '加工厂不在【往来单位】，或者类型不是加工厂'),
            (f'{c("yard_i")}=0', '【往来单位】还没有加工厂'),
            numchk(c('qty'), '数量要填数字'), numchk(c('amt'), '金额要填数字'),
            (f'AND({c("kk")}>0,COUNTIF({kk_rng},{c("kk")})>1)', '注意：同一个加工厂、品种登了两行（加在一起算）'),
            (f'AND(N({c("qty")})<>0,N({c("amt")})=0)', '注意：有数量没有金额（成本先算 0）'),
            (f'AND(N({c("qty")})=0,N({c("amt")})<>0)', '注意：有金额没有数量'),
        ], empty_if=f'NOT({used})')
        put(ws, r, Q, f, QK_HIDDEN, {'qty_u': TON, 'amt_u': MONEY})
    tip_rules(ws, Q['tip'], QK0, QK1)
    dv(ws, '=L_加工厂', f'{Q["yard"]}{QK0}:{Q["yard"]}{QK1}')
    dv(ws, '=L_品种', f'{Q["pz"]}{QK0}:{Q["pz"]}{QK1}')
    for k in PZ_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    for k in QK_HIDDEN:
        ws.column_dimensions[Q[k]].hidden = True


# ===================================================================== 加工价格
def _jj(ws):
    C = JJc
    last = list_sheet(ws, JJ_SPEC, C, JJ_INPUT, JJ_HIDDEN, JJ1, f'{CO} · 加工价格（加工费单价：从哪天起、按投料还是按产出）',
                      '加工厂收加工费的单价，一个价一行：起用日期（这一天起的加工单用这个价，直到下一次调价）、加工厂、计费方式、品种、单价（元／吨，含税）。'
                      '按投料＝投进去的原石每吨多少钱（品种填原石；空着＝所有原石）；按产出＝产出的每个规格每吨多少钱（品种填成品规格；空着＝所有规格）。'
                      '两种可以一起用（例如投料每吨 12 元，机制砂另外每吨加 3 元）。同一个品种先找填了品种的价，没有再找品种空着的价。'
                      '【委外加工】的加工费（淡绿）就按这里算，加工厂的账单不一样可以直接改填。',
                      {'date': 16, 'yard': 13, 'mode': 10, 'pz': 18, 'price': 12, 'note': 26, 'tip': 40},
                      'A4', TAB_GRAY, note_h=64, fmts={'date': DATE_CN, 'price': MONEY})
    key_rng = f'${C["key"]}${R0}:${C["key"]}${JJ1}'
    for r in range(R0, JJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        pzm = tr(c('pz'))
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'yard_i': f'={yard_of(c("yard"))}',
            'mode_i': f'=IF({tr(c("mode"))}="按投料",1,IF({tr(c("mode"))}="按产出",2,0))',
            'pz_i': f'=IF({pzm}="",0,IFERROR(MATCH({esc(pzm)},品种,0),-1))',
            'base': f'={c("yard_i")}*1000+{c("mode_i")}*100+MAX(0,{c("pz_i")})',
            'ok': f'=IF(AND({c("date_u")}>0,{c("yard_i")}>0,{c("mode_i")}>0,{c("pz_i")}>=0,ISNUMBER({c("price")})),1,0)',
            'key': f'=IF({c("ok")}=1,{c("base")}*{KEY_D}+{c("date_u")},"")',
        }
        pci = f'INDEX(品种类别码,MAX(1,{c("pz_i")}))'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填起用日期') + [
            (f'AND({tr(c("yard"))}<>"",{c("yard_i")}=0)', '加工厂不在【往来单位】，或者类型不是加工厂'),
            (f'{c("yard_i")}=0', '【往来单位】还没有加工厂'),
            (f'{c("mode_i")}=0', '计费方式只选 按投料 或 按产出'),
            (f'{c("pz_i")}<0', '品种不在【品种】表'),
            (f'NOT(ISNUMBER({c("price")}))', '没填单价（要填数字）'),
            (f'AND({c("mode_i")}=1,{c("pz_i")}>0,{pci}<>1)', '按投料的品种要选原石'),
            (f'AND({c("mode_i")}=2,{c("pz_i")}>0,{pci}<>2)', '按产出的品种要选成品规格'),
            (f'AND({c("ok")}=1,COUNTIF({key_rng},{c("key")})>1)', '注意：同一天、同一个价重复登了（只认上面那一行）'),
            (f'N({c("price")})<0', '注意：单价是负数'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("yard"))}="",{tr(c("mode"))}="",{pzm}="",{tr(c("price"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, JJ_HIDDEN, {'date_u': DATE, 'key': '0'})
    finish(ws, C, JJ_HIDDEN, C['tip'], JJ1, last)
    print_to_last(ws, [C['date'], C['mode'], C['price']], C['err'], last, JJ1)
    dv(ws, '=L_加工厂', f'{C["yard"]}{R0}:{C["yard"]}{JJ1}')
    dv(ws, ','.join(MODES), f'{C["mode"]}{R0}:{C["mode"]}{JJ1}')
    dv(ws, '=L_品种', f'{C["pz"]}{R0}:{C["pz"]}{JJ1}')


# ===================================================================== 原石采购
def _cg(ws):
    C = CGc
    last = list_sheet(ws, CG_SPEC, C, CG_INPUT, CG_HIDDEN, CG1, f'{CO} · 原石采购（一车一行，也可以一天合成一行；外购的成品也记在这里）',
                      '从矿场买原石：日期、矿场、品种（空＝第一个原石）、送到哪个加工厂（空＝第一个）、车号、磅单号、过磅吨数、单价；金额（淡绿）＝吨数×单价，'
                      '可以直接改填（扣款、补差记一行负数金额，吨数空着）。票种、税率（淡绿）按【往来单位】带出来，可以改。运费：送到加工厂的运费，'
                      '「运费付给谁」填车队（空着＝矿场包运、跟矿场一起结）、运费单价或直接填运费。入库成本＝金额＋运费，一般计税时专票的税额可以抵扣，'
                      '不算成本。原石进了加工厂的库存（【报表本】按移动加权平均算成本）；欠矿场、车队的钱在资金台帐付（类别：付供应商货款）。'
                      '外购的成品（例如直接买来的机制砂）品种选成品规格，直接进成品库存。不要在中间插行，在下面空行接着填。',
                      {'date': 16, 'sup': 14, 'pz': 12, 'yard': 12, 'truck': 10, 'no': 11, 'qty': 10, 'price': 9, 'amt': 12, 'kind': 8,
                       'rate': 8, 'fsup': 12, 'fprice': 9, 'famt': 12, 'fkind': 8, 'note': 16, 'cost': 13, 'ucost': 9, 'tip': 40},
                      'C4', TAB_BLUE, note_h=92, fmts={'date': DATE_CN, 'qty': TON, 'price': MONEY, 'fprice': MONEY, 'truck': '@', 'no': '@'})
    gk_rng = f'${C["gkey"]}${R0}:${C["gkey"]}${CG1}'
    for r in range(R0, CG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        used = f'OR({tr(c("date"))}<>"",{tr(c("sup"))}<>"",{tr(c("qty"))}<>"")'
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY0)
        calc_cell(ws, r, C['kind'], f'=IF(AND({used},{c("sup_i")}>0),{kind_txt("INDEX(单位票种码," + c("sup_i") + ")")},"")', GEN)
        calc_cell(ws, r, C['rate'], f'=IF(AND({used},{c("sup_i")}>0),INDEX(单位税率,{c("sup_i")}),"")', RATE)
        calc_cell(ws, r, C['famt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("fprice")})),ROUND({c("qty")}*{c("fprice")},2),"")', MONEY0)
        calc_cell(ws, r, C['fkind'], f'=IF(AND(N({c("famt")})<>0,{c("fpay_i")}>0),{kind_txt("INDEX(单位票种码," + c("fpay_i") + ")")},"")', GEN)
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'sup_i': '=' + idx(c('sup'), '单位'),
            'pz_i': f'=IF({tr(c("pz"))}="",首原石,{idx(c("pz"), "品种")})',
            'yard_i': f'={yard_of(c("yard"))}',
            'kk': f'=IF(AND({c("pz_i")}>0,{c("yard_i")}>0),{c("yard_i")}*100+{c("pz_i")},0)',
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{c("sup_i")}>0,{c("pz_i")}>0,{c("yard_i")}>0,'
                   f'OR(N({c("qty")})<>0,ISNUMBER({c("amt")}))),1,0)'),
            'qty_u': f'=IF({c("ok")}=1,N({c("qty")}),0)',
            'amt_u': f'=IF(AND({c("ok")}=1,ISNUMBER({c("amt")})),{c("amt")},0)',
            'kind_i': f'={kind_of(c("kind"), "IF(" + c("sup_i") + ">0,INDEX(单位票种码," + c("sup_i") + "),3)")}',
            'rate_u': f'=IF({tr(c("rate"))}="",IF({c("sup_i")}>0,INDEX(单位税率,{c("sup_i")}),0),N({rate_of(c("rate"))}))',
            'ded': (f'=IF(AND(可抵扣=1,{c("kind_i")}=1,{c("rate_u")}>0,{c("amt_u")}<>0),'
                    f'ROUND({c("amt_u")}/(1+{c("rate_u")})*{c("rate_u")},2),0)'),
            'fpay_i': f'=IF({tr(c("fsup"))}="",{c("sup_i")},{idx(c("fsup"), "单位")})',
            'famt_u': f'=IF(AND({c("ok")}=1,{c("fpay_i")}>0,ISNUMBER({c("famt")})),{c("famt")},0)',
            'fkind_i': f'={kind_of(c("fkind"), "IF(" + c("fpay_i") + ">0,INDEX(单位票种码," + c("fpay_i") + "),3)")}',
            'frate_u': f'=IF({c("fpay_i")}>0,INDEX(单位税率,{c("fpay_i")}),0)',
            'fded': (f'=IF(AND(可抵扣=1,{c("fkind_i")}=1,{c("frate_u")}>0,{c("famt_u")}<>0),'
                     f'ROUND({c("famt_u")}/(1+{c("frate_u")})*{c("frate_u")},2),0)'),
            'gkey': f'=IF({c("ok")}=1,{c("kk")}*{KEY_D}+{c("date_u")},"")',
            'first': f'=IF({c("ok")}=0,0,IF(MATCH({c("gkey")},{gk_rng},0)={i},1,0))',
            'due': f'=IF(OR({c("date_u")}=0,{c("sup_i")}=0),0,EDATE({c("date_u")},INDEX(单位账期,{c("sup_i")})))',
            'fdue': f'=IF(OR({c("date_u")}=0,{c("fpay_i")}=0),0,EDATE({c("date_u")},INDEX(单位账期,{c("fpay_i")})))',
            'cost': f'=IF({c("ok")}=0,"",ROUND({c("amt_u")}-{c("ded")}+{c("famt_u")}-{c("fded")},2))',
            'ucost': f'=IF(OR({c("ok")}=0,{c("qty_u")}=0),"",{c("cost")}/{c("qty_u")})',
        }
        kd, fk = tr(c('kind')), tr(c('fkind'))
        sup_type = f'INDEX(单位类型码,MAX(1,{c("sup_i")}))'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的库存填在【品种】右边的期初库存）') + [
            (f'{tr(c("sup"))}=""', '没填矿场／供应商'),
            (f'{c("sup_i")}=0', '矿场／供应商不在【往来单位】（新的先加进去）'),
            (f'AND({tr(c("pz"))}="",{c("pz_i")}=0)', '【品种】还没有原石'),
            (f'{c("pz_i")}=0', '品种不在【品种】表'),
            (f'AND({tr(c("yard"))}<>"",{c("yard_i")}=0)', '送到的加工厂不在【往来单位】，或者类型不是加工厂'),
            (f'{c("yard_i")}=0', '【往来单位】还没有加工厂'),
            numchk(c('qty'), '吨数要填数字'), numchk(c('price'), '单价要填数字'), numchk(c('amt'), '金额要填数字'),
            (f'AND(N({c("qty")})=0,NOT(ISNUMBER({c("amt")})))', '没填吨数'),
            (f'AND({tr(c("fsup"))}<>"",{c("fpay_i")}=0)', '运费付给谁不在【往来单位】（这笔运费不算）'),
            numchk(c('fprice'), '运费单价要填数字'), numchk(c('famt'), '运费要填数字'),
            (f'AND({kd}<>"",{c("kind_i")}=0)', '票种只选 专票、普票、无票'),
            (f'AND({fk}<>"",{c("fkind_i")}=0)', '运费票种只选 专票、普票、无票'),
            (f'AND({tr(c("rate"))}<>"",NOT(ISNUMBER({rate_of(c("rate"))})))', '税率要填数字（13% 这样）'),
            (f'AND({c("sup_i")}>0,{sup_type}=1)', '注意：供应商是客户类型的单位（类型选错了？）'),
            (f'AND(N({c("qty")})<>0,NOT(ISNUMBER({c("amt")})))', '注意：没有金额（单价还没定？先算 0，库存成本偏低）'),
            (f'AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")}),ISNUMBER({c("amt")}),ABS(N({c("amt")})-ROUND({c("qty")}*{c("price")},2))>0.005)',
             '注意：金额≠吨数×单价（手改过的）'),
            (f'AND(ISNUMBER({c("qty")}),ISNUMBER({c("fprice")}),ISNUMBER({c("famt")}),ABS(N({c("famt")})-ROUND({c("qty")}*{c("fprice")},2))>0.005)',
             '注意：运费≠吨数×运费单价（手改过的）'),
            (f'AND({tr(c("fsup"))}<>"",N({c("famt")})=0)', '注意：填了运费付给谁，没有运费'),
            (f'AND({c("ok")}=1,INDEX(品种类别码,MAX(1,{c("pz_i")}))=2)', '（外购的成品：直接进成品库存）'),
            (f'AND({c("ok")}=1,N({c("qty")})<0)', '（吨数是负数：退货、扣吨）'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("sup"))}="",{tr(c("pz"))}="",{tr(c("qty"))}="",{tr(c("price"))}="",'
                     f'{tr(c("amt"))}="",{tr(c("fsup"))}="",{tr(c("famt"))}="",{tr(c("truck"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, CG_HIDDEN, {'date_u': DATE, 'qty_u': TON, 'amt_u': MONEY, 'rate_u': RATE, 'ded': MONEY, 'famt_u': MONEY,
                                     'frate_u': RATE, 'fded': MONEY, 'gkey': '0', 'due': DATE, 'fdue': DATE, 'cost': MONEY,
                                     'ucost': MONEY})
    finish(ws, C, CG_HIDDEN, C['tip'], CG1, last)
    print_to_last(ws, [C['date'], C['sup'], C['qty'], C['amt']], C['err'], last, CG1)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{CG1}', warn=True)
    dv(ws, '=L_品种', f'{C["pz"]}{R0}:{C["pz"]}{CG1}')
    dv(ws, '=L_加工厂', f'{C["yard"]}{R0}:{C["yard"]}{CG1}')
    dv(ws, '专票,普票,无票', f'{C["kind"]}{R0}:{C["kind"]}{CG1}')
    dv(ws, RATE_TXT, f'{C["rate"]}{R0}:{C["rate"]}{CG1}', stop=False)
    dv(ws, '=L_供应商', f'{C["fsup"]}{R0}:{C["fsup"]}{CG1}', warn=True)
    dv(ws, '专票,普票,无票', f'{C["fkind"]}{R0}:{C["fkind"]}{CG1}')


# ===================================================================== 委外加工
def _jg(ws):
    C = JGc
    w = {'date': 16, 'yard': 11, 'no': 11, 'raw': 11, 'qin': 10, 'fee': 12, 'kind': 8, 'note': 16, 'qout': 10, 'loss': 10, 'yld': 8,
         'upin': 11, 'tip': 40}
    for j in range(1, NOUT + 1):
        w[f'p{j}'] = 13
        w[f'q{j}'] = 9
    fm = {'date': DATE_CN, 'qin': TON, 'no': '@'}
    for j in range(1, NOUT + 1):
        fm[f'q{j}'] = TON
    last = list_sheet(ws, JG_SPEC, C, JG_INPUT, JG_HIDDEN, JG1, f'{CO} · 委外加工（加工厂一批一行：投料一个原石，产出最多 6 个规格）',
                      '加工厂每加工一批（一天、或者加工厂报一次数）登一行：日期、加工厂（空＝第一个）、加工单号、原石品种（空＝第一个原石）、投料吨数，'
                      '产出①～⑥的规格和吨数（一批超过 6 个规格就分两行登，投料也分开）。损耗＝投料－产出，出成率＝产出÷投料。'
                      '加工费（淡绿）按【加工价格】算：投料吨数×按投料的单价＋每个规格的产出吨数×按产出的单价；加工厂账单不一样直接改填。'
                      '成本：这一批投进去的原石按当时的移动加权平均成本出库，加上加工费（一般计税时专票的税额不算），按「产出吨数×分摊系数」分给各个规格'
                      '（【报表本】库存流水）。最好按天登、而且在卖之前登，不然先卖的那几车会按最近的进价算成本。欠加工厂的加工费在资金台帐付。',
                      w, 'D4', TAB_BLUE, note_h=92, fmts=fm)
    no_rng = f'${C["no"]}${R0}:${C["no"]}${JG1}'
    for r in range(R0, JG1 + 1):
        c = lambda k: f'{C[k]}{r}'
        filled = [f'OR({tr(c(f"p{j}"))}<>"",{tr(c(f"q{j}"))}<>"")' for j in range(1, NOUT + 1)]
        used = f'OR({tr(c("date"))}<>"",{tr(c("qin"))}<>"",{",".join(filled)})'
        prs = [c('pr0')] + [c(f'pr{j}') for j in range(1, NOUT + 1)]
        calc_cell(ws, r, C['fee'], f'=IF(OR({",".join(f"{p}<>{chr(34)}{chr(34)}" for p in prs)}),ROUND({c("fee_c")},2),"")', MONEY0)
        calc_cell(ws, r, C['kind'], f'=IF(AND({used},{c("yard_i")}>0),{kind_txt("INDEX(单位票种码," + c("yard_i") + ")")},"")', GEN)
        raw_m = f'MATCH({esc(tr(c("raw")))},品种,0)'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'yard_i': f'={yard_of(c("yard"))}',
            'raw_i': f'=IF({tr(c("raw"))}="",首原石,IFERROR(IF(INDEX(品种类别码,{raw_m})=1,{raw_m},-2),-1))',
            'qin_u': f'=IF(ISNUMBER({c("qin")}),{c("qin")},0)',
            'kk_in': f'=IF(AND({c("yard_i")}>0,{c("raw_i")}>0),{c("yard_i")}*100+{c("raw_i")},0)',
        }
        for j in range(1, NOUT + 1):
            m = f'MATCH({esc(tr(c(f"p{j}")))},品种,0)'
            f[f'i{j}'] = f'=IF({tr(c(f"p{j}"))}="",0,IFERROR(IF(INDEX(品种类别码,{m})=2,{m},-2),-1))'
            f[f'wq{j}'] = f'=IF(AND({c(f"i{j}")}>0,ISNUMBER({c(f"q{j}")})),N({c(f"q{j}")})*INDEX(品种系数,MAX(1,{c(f"i{j}")})),0)'
        f['wsum'] = '=' + '+'.join(c(f'wq{j}') for j in range(1, NOUT + 1))
        f['qout_u'] = '=' + '+'.join(f'IF({c(f"i{j}")}>0,N({c(f"q{j}")}),0)' for j in range(1, NOUT + 1))
        bad = [f'AND({filled[j - 1]},OR({c(f"i{j}")}<=0,NOT(ISNUMBER({c(f"q{j}")}))))' for j in range(1, NOUT + 1)]
        raw_ok = f'OR({c("qin_u")}=0,{c("raw_i")}>0)'
        f['ok'] = (f'=IF(AND({c("date_u")}>=开账日,{c("yard_i")}>0,NOT(OR({",".join(bad)})),OR({c("qin_u")}<>0,{c("qout_u")}<>0),{raw_ok},'
                   f'OR({tr(c("qin"))}="",ISNUMBER({c("qin")}))),1,0)')
        d = c('date_u')
        f['pr0'] = f'=IF(AND({c("yard_i")}>0,{c("raw_i")}>0),{lookup_price(c("yard_i"), 1, c("raw_i"), d)},"")'
        for j in range(1, NOUT + 1):
            f[f'pr{j}'] = f'=IF(AND({c("yard_i")}>0,{c(f"i{j}")}>0),{lookup_price(c("yard_i"), 2, c(f"i{j}"), d)},"")'
        f['fee_c'] = (f'={c("qin_u")}*N({c("pr0")})+' +
                      '+'.join(f'IF({c(f"i{j}")}>0,N({c(f"q{j}")})*N({c(f"pr{j}")}),0)' for j in range(1, NOUT + 1)))
        f.update({
            'fee_u': f'=IF(AND({c("ok")}=1,ISNUMBER({c("fee")})),{c("fee")},0)',
            'kind_i': f'={kind_of(c("kind"), "IF(" + c("yard_i") + ">0,INDEX(单位票种码," + c("yard_i") + "),3)")}',
            'rate_u': f'=IF({c("yard_i")}>0,INDEX(单位税率,{c("yard_i")}),0)',
            'ded': (f'=IF(AND(可抵扣=1,{c("kind_i")}=1,{c("rate_u")}>0,{c("fee_u")}<>0),'
                    f'ROUND({c("fee_u")}/(1+{c("rate_u")})*{c("rate_u")},2),0)'),
            'fee_net': f'={c("fee_u")}-{c("ded")}',
            'fee_no': f'=IF(AND({c("ok")}=1,{c("wsum")}=0),{c("fee_net")},0)',
            'due': f'=IF(OR({d}=0,{c("yard_i")}=0),0,EDATE({d},INDEX(单位账期,{c("yard_i")})))',
            'qout': f'=IF({c("ok")}=0,"",{c("qout_u")})',
            'loss': f'=IF({c("ok")}=0,"",{c("qin_u")}-{c("qout_u")})',
            'yld': f'=IF(OR({c("ok")}=0,{c("qin_u")}=0),"",{c("qout_u")}/{c("qin_u")})',
            'upin': f'=IF({c("ok")}=0,"",{c("pr0")})',
        })
        lossr = f'({c("qin_u")}-{c("qout_u")})/{c("qin_u")}'
        f['tip'] = codechain(datechk(c('date'), d, '没填日期', '（开账以前的，不算：开账那天的库存填在【品种】右边的期初库存）') + [
            (f'AND({tr(c("yard"))}<>"",{c("yard_i")}=0)', '加工厂不在【往来单位】，或者类型不是加工厂'),
            (f'{c("yard_i")}=0', '【往来单位】还没有加工厂'),
            numchk(c('qin'), '投料吨数要填数字'),
            (f'AND({c("qin_u")}<>0,{c("raw_i")}=-1)', '原石品种不在【品种】表'),
            (f'AND({c("qin_u")}<>0,{c("raw_i")}=-2)', '投料要选原石（类别是原石的品种）'),
            (f'AND({c("qin_u")}<>0,{c("raw_i")}=0)', '【品种】还没有原石'),
            (f'OR({",".join(f"{c(chr(105) + str(j))}=-1" for j in range(1, NOUT + 1))})', '产出的品种不在【品种】表'),
            (f'OR({",".join(f"{c(chr(105) + str(j))}=-2" for j in range(1, NOUT + 1))})', '产出要选成品规格（类别是成品的品种）'),
            (f'OR({",".join(bad)})', '产出填了品种没填吨数（或者填了吨数没填品种）'),
            (f'AND({c("qin_u")}=0,{c("qout_u")}=0)', '没填投料吨数和产出'),
            numchk(c('fee'), '加工费要填数字'),
            (f'AND({c("ok")}=1,{c("wsum")}=0)', '没填产出（投料成本和加工费先算进利润表「加工没填产出」）'),
            (f'AND({c("ok")}=1,{c("qin_u")}=0)', '注意：没填投料（产出的成本只有加工费）'),
            (f'AND({c("ok")}=1,NOT(ISNUMBER({c("fee")})))', '注意：没有加工价格（加工费先算 0：到【加工价格】填单价，或者直接填加工费）'),
            (f'AND({c("ok")}=1,{c("qin_u")}>0,{c("qout_u")}>{c("qin_u")})', '注意：产出比投料还多'),
            (f'AND({c("ok")}=1,{c("qin_u")}>0,{c("qout_u")}>0,{lossr}>损耗提醒)', '注意：损耗率超过【基础资料】的提醒比例'),
            (f'AND({c("ok")}=1,ISNUMBER({c("fee")}),ABS(N({c("fee")})-ROUND({c("fee_c")},2))>0.005,'
             f'OR({",".join(f"{p}<>{chr(34)}{chr(34)}" for p in prs)}))', '注意：加工费跟按加工价格算的不一样（手改过的）'),
            (f'AND({tr(c("no"))}<>"",COUNTIF({no_rng},{esc(tr(c("no")))})>1)', '注意：加工单号重复'),
        ], empty_if=f'NOT({used})')
        f['err'] = err_flag(c('tip'))
        fm2 = {'date_u': DATE, 'qin_u': TON, 'wsum': TON, 'qout_u': TON, 'fee_c': MONEY, 'fee_u': MONEY, 'rate_u': RATE, 'ded': MONEY,
               'fee_net': MONEY, 'fee_no': MONEY, 'due': DATE, 'qout': TON, 'loss': TON, 'yld': PCT1, 'upin': MONEY}
        for j in range(NOUT + 1):
            fm2[f'pr{j}'] = MONEY
        for j in range(1, NOUT + 1):
            fm2[f'wq{j}'] = TON
        put(ws, r, C, f, JG_HIDDEN, fm2)
    finish(ws, C, JG_HIDDEN, C['tip'], JG1, last)
    print_to_last(ws, [C['date'], C['qin'], C['q1']], C['err'], last, JG1)
    dv(ws, '=L_加工厂', f'{C["yard"]}{R0}:{C["yard"]}{JG1}')
    dv(ws, '=L_原石', f'{C["raw"]}{R0}:{C["raw"]}{JG1}')
    for j in range(1, NOUT + 1):
        dv(ws, '=L_成品', f'{C[f"p{j}"]}{R0}:{C[f"p{j}"]}{JG1}')
    dv(ws, '专票,普票,无票', f'{C["kind"]}{R0}:{C["kind"]}{JG1}')
    cf_remind(ws, f'{C["yld"]}{R0}:{C["yld"]}{JG1}', f'AND(ISNUMBER(${C["yld"]}{R0}),1-${C["yld"]}{R0}>损耗提醒)')


# ===================================================================== 销售明细
def _xs(ws):
    C = XSc
    last = list_sheet(ws, XS_SPEC, C, XS_INPUT, XS_HIDDEN, XS1, f'{CO} · 销售明细（卖砂石：一车一行）',
                      '一车一行：日期、客户、品种／规格、从哪个加工厂发货（空＝第一个）、车号、单号、吨数；单价（淡绿）＝【品种】的默认售价，金额（淡绿）＝吨数×单价，'
                      '都可以直接改填（折让、抹零记一行负数金额，吨数空着；退货吨数填负数）。交货方式：自提（空着）或送到；送到的运费是我们付给车队的：'
                      '「运费付给谁」填车队、运费单价（或直接填运费），运费算营业成本、记欠车队。票种（淡绿）按客户、税率（淡绿）按【基础资料】计税方式带出来，'
                      '可以改；不开票的照样要交增值税（销项税额照算）。成本在【报表本】按发货加工厂这个规格的移动加权平均算。收客户的钱在资金台帐记（收客户货款）。'
                      '不要在中间插行，在下面空行接着填。',
                      {'date': 16, 'cus': 14, 'pz': 14, 'yard': 12, 'truck': 10, 'no': 11, 'qty': 10, 'price': 10, 'amt': 12, 'deliv': 8,
                       'fsup': 12, 'fprice': 9, 'famt': 12, 'kind': 8, 'rate': 8, 'note': 16, 'net': 13, 'vat': 11, 'tip': 40},
                      'D4', TAB_BLUE, note_h=92, fmts={'date': DATE_CN, 'qty': TON, 'fprice': MONEY, 'truck': '@', 'no': '@'})
    gk_rng = f'${C["gkey"]}${R0}:${C["gkey"]}${XS1}'
    for r in range(R0, XS1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        used = f'OR({tr(c("date"))}<>"",{tr(c("cus"))}<>"",{tr(c("pz"))}<>"",{tr(c("qty"))}<>"")'
        calc_cell(ws, r, C['price'], f'=IF(AND({used},{c("pz_i")}>0),IF(ISNUMBER(INDEX(品种售价,{c("pz_i")})),INDEX(品种售价,{c("pz_i")}),""),"")',
                  MONEY)
        calc_cell(ws, r, C['amt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")})),ROUND({c("qty")}*{c("price")},2),"")', MONEY0)
        calc_cell(ws, r, C['famt'], f'=IF(AND(ISNUMBER({c("qty")}),ISNUMBER({c("fprice")})),ROUND({c("qty")}*{c("fprice")},2),"")', MONEY0)
        calc_cell(ws, r, C['kind'], f'=IF(AND({used},{c("cus_i")}>0),{kind_txt("INDEX(单位票种码," + c("cus_i") + ")", cus=True)},"")', GEN)
        calc_cell(ws, r, C['rate'], f'=IF({used},销售税率,"")', RATE)
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'cus_i': '=' + idx(c('cus'), '单位'),
            'pz_i': '=' + idx(c('pz'), '品种'),
            'yard_i': f'={yard_of(c("yard"))}',
            'kk': f'=IF(AND({c("pz_i")}>0,{c("yard_i")}>0),{c("yard_i")}*100+{c("pz_i")},0)',
            'ok': (f'=IF(AND({c("date_u")}>=开账日,{c("cus_i")}>0,{c("pz_i")}>0,{c("yard_i")}>0,'
                   f'OR(N({c("qty")})<>0,ISNUMBER({c("amt")}))),1,0)'),
            'qty_u': f'=IF({c("ok")}=1,N({c("qty")}),0)',
            'amt_u': f'=IF(AND({c("ok")}=1,ISNUMBER({c("amt")})),{c("amt")},0)',
            'kind_i': f'={kind_of(c("kind"), "IF(" + c("cus_i") + ">0,INDEX(单位票种码," + c("cus_i") + "),3)")}',
            'rate_u': f'=IF({tr(c("rate"))}="",销售税率,N({rate_of(c("rate"))}))',
            'vat_u': f'=IF(AND({c("ok")}=1,{c("rate_u")}>0),ROUND({c("amt_u")}/(1+{c("rate_u")})*{c("rate_u")},2),0)',
            'fpay_i': '=' + idx(c('fsup'), '单位'),
            'famt_u': f'=IF(AND({c("ok")}=1,{c("fpay_i")}>0,ISNUMBER({c("famt")})),{c("famt")},0)',
            'fkind_i': f'=IF({c("fpay_i")}>0,INDEX(单位票种码,{c("fpay_i")}),3)',
            'frate_u': f'=IF({c("fpay_i")}>0,INDEX(单位税率,{c("fpay_i")}),0)',
            'fded': (f'=IF(AND(可抵扣=1,{c("fkind_i")}=1,{c("frate_u")}>0,{c("famt_u")}<>0),'
                     f'ROUND({c("famt_u")}/(1+{c("frate_u")})*{c("frate_u")},2),0)'),
            'fcost': f'={c("famt_u")}-{c("fded")}',
            'gkey': f'=IF({c("ok")}=1,{c("kk")}*{KEY_D}+{c("date_u")},"")',
            'g1': f'=IF({c("ok")}=0,0,MATCH({c("gkey")},{gk_rng},0))',
            'first': f'=IF(AND({c("ok")}=1,{c("g1")}={i}),1,0)',
            'due': f'=IF(OR({c("date_u")}=0,{c("cus_i")}=0),0,EDATE({c("date_u")},INDEX(单位账期,{c("cus_i")})))',
            'fdue': f'=IF(OR({c("date_u")}=0,{c("fpay_i")}=0),0,EDATE({c("date_u")},INDEX(单位账期,{c("fpay_i")})))',
            'net': f'=IF({c("ok")}=0,"",{c("amt_u")}-{c("vat_u")})',
            'vat': f'=IF({c("ok")}=0,"",{c("vat_u")})',
        }
        kd, dl = tr(c('kind')), tr(c('deliv'))
        cus_type = f'INDEX(单位类型码,MAX(1,{c("cus_i")}))'
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天欠的填在【往来单位】期初应收）') + [
            (f'{tr(c("cus"))}=""', '没填客户'),
            (f'{c("cus_i")}=0', '客户不在【往来单位】（新客户先加进去）'),
            (f'{tr(c("pz"))}=""', '没填品种／规格'),
            (f'{c("pz_i")}=0', '品种不在【品种】表'),
            (f'AND({tr(c("yard"))}<>"",{c("yard_i")}=0)', '发货的加工厂不在【往来单位】，或者类型不是加工厂'),
            (f'{c("yard_i")}=0', '【往来单位】还没有加工厂'),
            numchk(c('qty'), '吨数要填数字'), numchk(c('price'), '单价要填数字'), numchk(c('amt'), '金额要填数字'),
            (f'AND(N({c("qty")})=0,NOT(ISNUMBER({c("amt")})))', '没填吨数'),
            (f'AND({tr(c("fsup"))}<>"",{c("fpay_i")}=0)', '运费付给谁不在【往来单位】（这笔运费不算）'),
            (f'AND(N({c("famt")})<>0,{tr(c("fsup"))}="")', '有运费要填运费付给谁（不然这笔运费不算）'),
            numchk(c('fprice'), '运费单价要填数字'), numchk(c('famt'), '运费要填数字'),
            (f'AND({dl}<>"",{dl}<>"自提",{dl}<>"送到")', '交货方式只选 自提 或 送到'),
            (f'AND({kd}<>"",{c("kind_i")}=0)', '票种只选 专票、普票、不开票'),
            (f'AND({tr(c("rate"))}<>"",NOT(ISNUMBER({rate_of(c("rate"))})))', '税率要填数字（13% 这样）'),
            (f'AND({c("cus_i")}>0,{cus_type}<>1)', '注意：客户在【往来单位】的类型不是客户'),
            (f'AND(N({c("qty")})<>0,NOT(ISNUMBER({c("amt")})))', '注意：没有单价（品种没有默认售价）：金额先算 0'),
            (f'AND(ISNUMBER({c("qty")}),ISNUMBER({c("price")}),ISNUMBER({c("amt")}),ABS(N({c("amt")})-ROUND({c("qty")}*{c("price")},2))>0.005)',
             '注意：金额≠吨数×单价（手改过的）'),
            (f'AND({dl}="送到",N({c("famt")})=0)', '注意：送到的没填运费（运费是客户自己付的就不用填）'),
            (f'AND(ISNUMBER({c("qty")}),ISNUMBER({c("fprice")}),ISNUMBER({c("famt")}),ABS(N({c("famt")})-ROUND({c("qty")}*{c("fprice")},2))>0.005)',
             '注意：运费≠吨数×运费单价（手改过的）'),
            (f'AND({c("ok")}=1,N({c("qty")})<0)', '（吨数是负数：退货，按当时的平均成本退回库存）'),
        ], empty_if=(f'AND({tr(c("date"))}="",{tr(c("cus"))}="",{tr(c("pz"))}="",{tr(c("qty"))}="",{tr(c("amt"))}="",{tr(c("fsup"))}="",'
                     f'{tr(c("famt"))}="",{tr(c("truck"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, XS_HIDDEN, {'date_u': DATE, 'qty_u': TON, 'amt_u': MONEY, 'rate_u': RATE, 'vat_u': MONEY, 'famt_u': MONEY,
                                     'frate_u': RATE, 'fded': MONEY, 'fcost': MONEY, 'gkey': '0', 'due': DATE, 'fdue': DATE,
                                     'net': MONEY, 'vat': MONEY})
    finish(ws, C, XS_HIDDEN, C['tip'], XS1, last)
    print_to_last(ws, [C['date'], C['cus'], C['qty'], C['amt']], C['err'], last, XS1)
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{XS1}', warn=True)
    dv(ws, '=L_品种', f'{C["pz"]}{R0}:{C["pz"]}{XS1}')
    dv(ws, '=L_加工厂', f'{C["yard"]}{R0}:{C["yard"]}{XS1}')
    dv(ws, '自提,送到', f'{C["deliv"]}{R0}:{C["deliv"]}{XS1}')
    dv(ws, '=L_供应商', f'{C["fsup"]}{R0}:{C["fsup"]}{XS1}', warn=True)
    dv(ws, '专票,普票,不开票', f'{C["kind"]}{R0}:{C["kind"]}{XS1}')
    dv(ws, RATE_TXT, f'{C["rate"]}{R0}:{C["rate"]}{XS1}', stop=False)


# ===================================================================== 资金台帐
def _zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。'
                      '收客户的钱、付矿场、加工厂、车队的钱填「往来单位」，收支类别（淡绿）自动带：往来单位是客户＝收客户货款，别的＝付供应商货款，'
                      '填了对方账户＝内部转账；工资、房租、交税、股东投入、借款……从下拉选（借款、押金类要填往来单位）。客户退款记支出、供应商退回记收入，'
                      '照样填往来单位。账户之间倒钱：转出的账户记一行支出，「对方账户」选转进去的账户，不用记两行。欠着没付的费用先记【费用登记】，'
                      '付的时候在这里记「付供应商货款」。不要在中间插行，在下面空行接着填。',
                      {'date': 16, 'acct': 12, 'memo': 26, 'inc': 13, 'out': 13, 'bal': 14, 'unit': 14, 'cat': 13, 'peer': 12, 'note': 16,
                       'tip': 40},
                      'D4', TAB_BLUE, note_h=92, fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY})
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        calc_cell(ws, r, C['cat'], (f'=IF({tr(c("peer"))}<>"","{CAT_PRE["转账"]}",IF({tr(c("unit"))}<>"",'
                                    f'IF({c("utype")}=1,"{CAT_PRE["客户"]}","{CAT_PRE["供应商"]}"),""))'), GEN)
        pi = f'IF({tr(c("peer"))}="",0,IFERROR(MATCH({esc(tr(c("peer")))},账户,0),0))'
        ct, net = c('ct'), c('net')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acct_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)<>"",1,0),IFERROR(MATCH({esc(tr(c("acct")))},账户,0),0))',
            'unit_i': '=' + idx(c('unit'), '单位'),
            'utype': f'=IF({c("unit_i")}=0,0,INDEX(单位类型码,{c("unit_i")}))',
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'pl_i': f'=IF({c("cat_i")}=0,0,INDEX(类别项目码,{c("cat_i")}))',
            'peer_i': f'=IF({pi}={c("acct_i")},0,{pi})',
            'peer_u': f'=IF({ct}=7,{c("peer_i")},0)',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("acct_i")}>0,OR(N({c("inc")})<>0,N({c("out")})<>0)),1,0)',
            'net': f'=IF({c("ok")}=1,N({c("inc")})-N({c("out")}),0)',
            'h': f'=IF(AND({ct}=1,{c("unit_i")}>0),-{net},0)',
            'o': f'=IF(AND({ct}=2,{c("unit_i")}>0),-{net},0)',
            'cap': f'=IF({ct}=6,{net},0)',
            'vat': f'=IF({ct}=5,-{net},0)',
            'pl_amt': f'=IF({ct}=3,-{net},IF({ct}=4,{net},0))',
            'tbd': f'=IF(OR({ct}=0,AND(OR({ct}=1,{ct}=2),{c("unit_i")}=0),AND({ct}=7,{c("peer_i")}=0)),-{net},0)',
        }
        u, j = tr(c('unit')), tr(c('peer'))
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acct_i")}=0)', '账户不在【基础资料】的账户表'),
            (f'{c("acct_i")}=0', '【基础资料】还没有账户'),
            numchk(c('inc'), '收入要填数字'), numchk(c('out'), '支出要填数字'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({j}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（工资、房租、交税…从下拉选）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】的收支类别表'),
            (f'AND({ct}=7,{c("peer_i")}=0)', '内部转账要选对方账户'),
            (f'AND({j}<>"",{ct}<>7)', '填了对方账户的，收支类别要选内部转账'),
            (f'AND({u}<>"",{c("unit_i")}=0)', '往来单位不在【往来单位】表（新的先加进去）'),
            (f'AND({ct}=1,{u}="")', '收付货款要填往来单位'),
            (f'AND({ct}=2,{u}="")', '往来类（借款、押金）要填往来单位'),
            (f'AND({ct}=7,{u}<>"")', '注意：内部转账不用填往来单位'),
            (f'AND(OR({ct}>=3),{ct}<>7,{u}<>"")', '注意：这一类不冲往来单位（欠的费用记【费用登记】，付的时候选付供应商货款）'),
            (f'AND({ct}=3,N({c("inc")})<>0)', '注意：费用类记了收入（冲减费用）'),
            (f'AND({ct}=4,N({c("out")})<>0)', '注意：收入类记了支出（冲减收入）'),
            (f'AND({ct}=1,{c("utype")}=1,N({c("out")})<>0)', '（退给客户的钱）'),
            (f'AND({ct}=1,{c("utype")}>1,N({c("inc")})<>0)', '（供应商退回来的钱）'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("acct"))}="",{tr(c("memo"))}="",{tr(c("inc"))}="",{tr(c("out"))}="",{u}="",{j}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'h': MONEY, 'o': MONEY, 'cap': MONEY, 'vat': MONEY, 'pl_amt': MONEY,
                                     'tbd': MONEY})
        a = c('acct_i')
        auto(ws, r, C['bal'], (f'=IF({c("ok")}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acct_i"]}${R0}:'
                               f'{C["acct_i"]}{r},{a})-SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["peer_u"]}${R0}:{C["peer_u"]}{r},{a}),2))'), MONEY)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_单位', f'{C["unit"]}{R0}:{C["unit"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')


# ===================================================================== 费用登记
def _fy(ws):
    C = FYc
    last = list_sheet(ws, FY_SPEC, C, FY_INPUT, FY_HIDDEN, FY1, f'{CO} · 费用登记（发生了还没付的费用、挂账）',
                      '发生了、还没付钱的费用登一行（加工厂的场地费、装车费、电费，车队的杂费，供应商的账单……）：日期、欠谁、收支类别（费用类，按它的利润表项目算）、'
                      '金额（含税）。这家的应付就多了这笔，付的时候在资金台帐记「付供应商货款」，不要再记一次费用。别人欠我们的其他收入（例如加工厂退回的电费）'
                      '选收入类的类别，记成对方欠我们。票种（淡绿）按单位带出来：一般计税时专票的税额可以抵扣，不算费用。'
                      '当场付了钱的费用直接记资金台帐，不用登这里。',
                      {'date': 16, 'unit': 14, 'cat': 13, 'memo': 26, 'amt': 13, 'kind': 8, 'note': 18, 'pl': 14, 'tip': 40},
                      'C4', TAB_BLUE, note_h=64, fmts={'date': DATE_CN, 'amt': MONEY})
    for r in range(R0, FY1 + 1):
        c = lambda k: f'{C[k]}{r}'
        used = f'OR({tr(c("date"))}<>"",{tr(c("unit"))}<>"",{tr(c("amt"))}<>"")'
        calc_cell(ws, r, C['kind'], f'=IF(AND({used},{c("unit_i")}>0),{kind_txt("INDEX(单位票种码," + c("unit_i") + ")")},"")', GEN)
        ct = c('ct')
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'unit_i': '=' + idx(c('unit'), '单位'),
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'pl_i': f'=IF({c("cat_i")}=0,0,INDEX(类别项目码,{c("cat_i")}))',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("unit_i")}>0,OR({ct}=3,{ct}=4),ISNUMBER({c("amt")})),1,0)',
            'amt_u': f'=IF({c("ok")}=1,{c("amt")},0)',
            'kind_i': f'={kind_of(c("kind"), "IF(" + c("unit_i") + ">0,INDEX(单位票种码," + c("unit_i") + "),3)")}',
            'rate_u': f'=IF({c("unit_i")}>0,INDEX(单位税率,{c("unit_i")}),0)',
            'ded': (f'=IF(AND({ct}=3,可抵扣=1,{c("kind_i")}=1,{c("rate_u")}>0,{c("amt_u")}<>0),'
                    f'ROUND({c("amt_u")}/(1+{c("rate_u")})*{c("rate_u")},2),0)'),
            'h': f'=IF({ct}=3,-{c("amt_u")},{c("amt_u")})',
            'pl_amt': f'={c("amt_u")}-{c("ded")}',
            'due': f'=IF(OR({c("date_u")}=0,{c("unit_i")}=0),0,EDATE({c("date_u")},INDEX(单位账期,{c("unit_i")})))',
            'pl': f'=IF({c("ok")}=0,"",{c("pl_amt")})',
        }
        kd = tr(c('kind'))
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天欠的填在【往来单位】期初应付）') + [
            (f'{tr(c("unit"))}=""', '没填欠谁（往来单位）'),
            (f'{c("unit_i")}=0', '往来单位不在【往来单位】表（新的先加进去）'),
            (f'{tr(c("cat"))}=""', '没选收支类别'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】的收支类别表'),
            (f'AND({ct}<>3,{ct}<>4)', '收支类别要选费用或收入类（付钱、借款在资金台帐记）'),
            numchk(c('amt'), '金额要填数字'),
            (f'NOT(ISNUMBER({c("amt")}))', '没填金额'),
            (f'AND({kd}<>"",{c("kind_i")}=0)', '票种只选 专票、普票、无票'),
            (f'AND({c("ok")}=1,{ct}=4)', '（收入类：记成对方欠我们）'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("unit"))}="",{tr(c("cat"))}="",{tr(c("memo"))}="",{tr(c("amt"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, FY_HIDDEN, {'date_u': DATE, 'amt_u': MONEY, 'rate_u': RATE, 'ded': MONEY, 'h': MONEY, 'pl_amt': MONEY,
                                     'due': DATE, 'pl': MONEY})
    finish(ws, C, FY_HIDDEN, C['tip'], FY1, last)
    print_to_last(ws, [C['date'], C['unit'], C['amt']], C['err'], last, FY1)
    dv(ws, '=L_单位', f'{C["unit"]}{R0}:{C["unit"]}{FY1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{FY1}', warn=True)
    dv(ws, '专票,普票,无票', f'{C["kind"]}{R0}:{C["kind"]}{FY1}')


# ===================================================================== 库存盘点
def _pd(ws):
    C = PDc
    last = list_sheet(ws, PD_SPEC, C, PD_INPUT, PD_HIDDEN, PD1, f'{CO} · 库存盘点（在加工厂量出来、点出来的实际数）',
                      '月底（或者跟加工厂对账时）量了、点了库存就登一行：日期、加工厂（空＝第一个）、品种、实盘数量（吨）。【报表本】库存流水在这一天'
                      '所有进出之后，用实盘数量减掉账面数量＝盘盈（正）或盘亏（负），按当时的平均成本调库存，差额进利润表「存货盘盈盘亏」，以后按实盘的数接着算。',
                      {'date': 16, 'yard': 12, 'pz': 16, 'qty': 12, 'note': 26, 'tip': 40},
                      'A4', TAB_BLUE, note_h=48, fmts={'date': DATE_CN, 'qty': TON})
    for r in range(R0, PD1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'yard_i': f'={yard_of(c("yard"))}',
            'pz_i': '=' + idx(c('pz'), '品种'),
            'kk': f'=IF(AND({c("pz_i")}>0,{c("yard_i")}>0),{c("yard_i")}*100+{c("pz_i")},0)',
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("kk")}>0,ISNUMBER({c("qty")}),N({c("qty")})>=0),1,0)',
        }
        same = (f'COUNTIFS(${C["kk"]}${R0}:${C["kk"]}${PD1},{c("kk")},${C["date_u"]}${R0}:${C["date_u"]}${PD1},{c("date_u")},'
                f'${C["ok"]}${R0}:${C["ok"]}${PD1},1)>1')
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的库存填在【品种】右边的期初库存）') + [
            (f'AND({tr(c("yard"))}<>"",{c("yard_i")}=0)', '加工厂不在【往来单位】，或者类型不是加工厂'),
            (f'{c("yard_i")}=0', '【往来单位】还没有加工厂'),
            (f'{tr(c("pz"))}=""', '没填品种'),
            (f'{c("pz_i")}=0', '品种不在【品种】表'),
            numchk(c('qty'), '实盘数量要填数字'),
            (f'NOT(ISNUMBER({c("qty")}))', '没填实盘数量'),
            (f'N({c("qty")})<0', '实盘数量不能是负数'),
            (f'AND({c("ok")}=1,{same})', '注意：同一天、同一个品种盘了两次（按后面那一行）'),
        ], empty_if=f'AND({tr(c("date"))}="",{tr(c("yard"))}="",{tr(c("pz"))}="",{tr(c("qty"))}="")')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, PD_HIDDEN, {'date_u': DATE})
    finish(ws, C, PD_HIDDEN, C['tip'], PD1, last)
    print_to_last(ws, [C['date'], C['pz'], C['qty']], C['err'], last, PD1)
    dv(ws, '=L_加工厂', f'{C["yard"]}{R0}:{C["yard"]}{PD1}')
    dv(ws, '=L_品种', f'{C["pz"]}{R0}:{C["pz"]}{PD1}')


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
    other, ours = ('buy', 'sell') if xx else ('sell', 'buy')
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} · {kind}发票（电子税务局导出的整张表，从 A4 开始贴）', C['tip'])
    note(ws, f'电子税务局 → 发票业务 → 发票查询统计 → 全量发票查询，选「{"开具" if xx else "取得"}发票」导出，打开导出的表整张复制（带表头），'
             '贴到这张表 A4，下一次接着往下贴（重复贴的同一张票只算一次；「发票基础信息」「发票明细」两种都可以，同一张票两种都贴了只算基础信息）。'
             f'右边自动认出开票日期、金额、税额、税率，按{"购方" if xx else "销方"}名称对到【往来单位】（先对开票名称、再对简称、再看全称里有没有简称）；'
             '对不上的在「对应单位」手选，或者到【往来单位】填开票名称。作废的票不算，红字发票（负数）照算，开账以前的不算。'
             f'【报表本】发票汇总按{"客户" if xx else "供应商"}算未{"开" if xx else "收"}票：{"销售明细票种是专票、普票的金额" if xx else "采购、运费、加工费、费用登记票种是专票、普票的金额"}'
             f'－已{"开" if xx else "收"}的发票。',
         C['tip'], height=78)
    ws.freeze_panes = 'A4'
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴导出的整张表（A～{FP_LAST}，带表头）')
    c3.font = F_NOTE
    for cc in range(1, CI(FP_LAST) + 1):
        ws.column_dimensions[CL(cc)].width = 11
    ws.column_dimensions[CL(CI(FP_LAST) + 1)].width = 2
    labels = {'pick': '对应单位\n（手选；空＝自动）'}
    for k, h in FP_SPEC:
        head(ws, 3, C[k], labels.get(k, h), helper=k in FP_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {C['pick']: 13, C['party']: 14, C['date_u']: 14, C['amt']: 12, C['tax']: 11, C['total']: 13, C['rate']: 7, C['use']: 6,
                C['tip']: 44})
    for r in range(R0, r1 + 1):
        inp(ws, r, C['pick'])
    row = lambda r: f'$A{r}:${FP_LAST}{r}'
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
            # "#" in front: in Excel/WPS COUNTIF(S) treats number-like text as a number (15 digits), so two 20-digit 数电票号码 that share
            # their first 15 digits would count as the same invoice; "#..." always compares as text. Header and empty rows stay "".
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
        })
        dup = f'COUNTIF(${C["dkey"]}$3:{C["dkey"]}{r - 1},{esc(c("dkey"))})>0'
        basic = (f'AND({c("fmt")}="明细",COUNTIFS(${C["no"]}${R0}:${C["no"]}${r1},{esc(c("no"))},${C["fmt"]}${R0}:${C["fmt"]}${r1},"基础",'
                 f'${C["data"]}${R0}:${C["data"]}${r1},1)>0)')
        void = f'ISNUMBER(FIND("作废",{c("status")}))'
        f['use'] = (f'=IF({c("data")}=0,0,IF(NOT(ISNUMBER({c("date_u")})),0,IF({c("date_u")}<开账日,0,IF({void},0,IF({dup},0,'
                    f'IF({basic},0,1))))))')
        pk = tr(c('pick'))
        contain = f'IFERROR(LOOKUP(2,1/(ISNUMBER(SEARCH(单位,{c("other")}))*(LEN(单位)>=2)),ROW(单位)-{R0 - 1}),0)'
        f['party_i'] = (f'=IF({c("data")}=0,0,IF({pk}<>"",IFERROR(MATCH({esc(pk)},单位,0),0),IF({c("other")}="",0,'
                        f'IFERROR(MATCH({esc(c("other"))},单位开票名,0),IFERROR(MATCH({esc(c("other"))},单位,0),{contain})))))')
        f['party'] = f'=IF({c("party_i")}=0,"",INDEX(单位,{c("party_i")})&"")'
        rt = c('rtxt')
        f['rate_u'] = (f'=IF({c("data")}=0,"",IF(ISNUMBER({rate_of(rt)}),{rate_of(rt)},IF(N({c("amt")})=0,"",ROUND(N({c("tax")})/N({c("amt")}),3))))')
        ru = c('rate_u')
        rb = '7'
        for n_, rv in reversed(list(enumerate(RATES, 1))):
            rb = f'IF(ROUND({ru},2)={rv},{n_},{rb})'
        f['rb'] = f'=IF({ru}="",7,{rb})'
        f['rate'] = f'={ru}'
        f['first'] = (f'=IF({c("use")}=0,0,IF(COUNTIFS(${C["no"]}$3:{C["no"]}{r - 1},{esc(c("no"))},${C["use"]}$3:{C["use"]}{r - 1},1)=0,1,0))')
        ptype = f'INDEX(单位类型码,MAX(1,{c("party_i")}))'
        chain = codechain([
            (f'NOT(ISNUMBER({c("date_u")}))', '开票日期认不出来（这行不算）'),
            (f'{c("date_u")}<开账日', '（开账以前开的票，不算：开账那天还没' + ('开的票填在【往来单位】期初未开票）' if xx else '来的票填在【往来单位】期初未收票）')),
            (void, '（作废的票，不算）'),
            (dup, '（重复贴的，不算）'),
            (basic, '（这张票的基础信息已经贴了，明细不重复算）'),
            (f'AND({pk}<>"",{c("party_i")}=0)', '手选的单位不在【往来单位】表'),
            (f'{c("party_i")}=0', f'{"购方" if xx else "销方"}名称对不上往来单位：在「对应单位」手选，或者在【往来单位】填开票名称'),
            (f'AND(本公司全称<>"",{c("ours")}<>"",{c("ours")}<>{tr("本公司全称")})',
             f'注意：{"销方" if xx else "购方"}名称不是【基础资料】的公司全称（是不是别的公司的票？）'),
            ((f'{ptype}<>1' if xx else f'{ptype}=1'), f'注意：对上的单位{"不是客户" if xx else "是客户"}（类型对不对？）'),
            (f'ABS(N({c("amt")})+N({c("tax")})-N({c("total")}))>0.05', '注意：金额＋税额≠价税合计'),
        ])[1:]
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
    dv(ws, '=L_单位', f'{C["pick"]}{R0}:{C["pick"]}{r1}', warn=True)
    ws.auto_filter.ref = f'A3:{C["tip"]}{r1}'
