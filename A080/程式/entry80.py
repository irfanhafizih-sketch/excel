"""Build A080-1_录入本.xlsx (entry book) for the gas station: 加油日报 (one nozzle a day, meter readings), 挂账登记, 油品进货 (调油),
油罐盘点, 商品进出 (non-oil goods), 资金流水 (every account mixed, running balance), 费用登记 (staff advances, unpaid bills), 其他调整,
税费申报. The report book (A080-2) costs every tank by moving weighted average and builds the reports."""
import datetime as _dt
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout80 import *
from presets80 import *


def q(sheet):
    return f"'{sheet}'!"


def arr(items):
    return '{' + ','.join(f'"{x}"' if isinstance(x, str) else str(x) for x in items) + '}'


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({x}="",0,IFERROR(MATCH({esc(x)},{name},0),0))'


MSGS = ['']          # code 0 = no message; filled while building, written to the hidden 提示文字 sheet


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


def wild(x):
    return f'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'


WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'


def ymf(ref):
    """年月 as a number (0 when there is no date)"""
    return f'IF(ISNUMBER({ref}),YEAR({ref})*100+MONTH({ref}),0)'


def mseq(ym):
    """month index (year*12+month-1) of a yyyymm expression"""
    return f'(INT({ym}/100)*12+MOD({ym},100)-1)'


def dv(ws, formula1, sqref, warn=False, prompt=None):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = True
    if warn:
        d.errorStyle = 'warning'
        d.error = '不在清单里：先到往来单位／基础资料加上，不然报表对不上'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def setup_list(ws, freeze, hdr, widths_, height=34):
    ws.freeze_panes = freeze
    heads(ws, 3, 'A', hdr, height=height)
    widths(ws, widths_)


def inputs(ws, r0, r1, cols, fmt_map=None):
    fmt_map = fmt_map or {}
    for c in cols:
        for r in range(r0, r1 + 1):
            inp(ws, r, c, None, fmt_map.get(c))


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
    inputs(ws, R0, r1, [cmap[k] for k in inputs_], {cmap[k]: v for k, v in (fmts or {}).items() if k in inputs_})
    return last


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


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC]); _yg(s[YG]); _spz(s[SPZ]); _wl(s[WL]); _lb(s[LB]); _rb(s[RB]); _ga(s[GA]); _jh(s[JH]); _pd(s[PD]); _spj(s[SPJ])
    _zj(s[ZJ]); _fy(s[FY]); _tz(s[TZ]); _sb(s[SB])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    rng = lambda sh, c, r0, r1: f'{q(sh)}${c}${r0}:${c}${r1}'
    jc = q(JC)
    names = {'提示': f"{q(MSG)}$A$2:$A$800"}
    for k in SET:
        if k not in ('name', 'maker'):
            names['设_' + k] = f'{jc}$B${SET[k]}'
    names['开账序'] = f'{jc}${HELPc}$6'
    names['开账月'] = f'{jc}${HELPc}$7'
    for k, c in (('账户', 'name'), ('账户类型', 'type'), ('账户期初', 'open')):
        names[k] = rng(JC, ACCc[c], ACC0, ACC1)
    for k, c in (('员工', 'name'), ('员工工资', 'wage'), ('员工起序', 's'), ('员工止序', 'e')):
        names[k] = rng(JC, EMPc[c], EMP0, EMP1)
    for k, c in (('油罐', 'name'), ('罐类型', 'kind'), ('罐开账升数', 'q0'), ('罐开账金额', 'v0')):
        names[k] = rng(YG, TKc[c], TK0, TK1)
    for k, c in (('油枪', 'name'), ('枪油罐', 'tank'), ('枪油品', 'prod'), ('枪读数', 'read0')):
        names[k] = rng(YG, NZc[c], NZ0, NZ1)
    for k, c in (('油品', 'name'), ('油品价', 'price'), ('油品类序', 'kind_i')):
        names[k] = rng(YG, PRc[c], PR0, PR1)
    for k, c in (('商品', 'name'), ('商品价', 'price')):
        names[k] = rng(SPZ, SPZc[c], R0, SPZ1)
    for k, c in (('往来', 'name'), ('往来类型', 'kind'), ('往来类型序', 'kind_i')):
        names[k] = rng(WL, WLc[c], R0, WL1)
    for k, c in (('类别', 'name'), ('类别类型', 'typ_u'), ('类别项目', 'item_u'), ('类别税种', 'tax'), ('类别现金流', 'cf_u'),
                 ('类别摊销', 'months')):
        names[k] = rng(LB, LBc[c], R0, LB1)

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_员工': dyn(JC, EMPc['name'], EMP0, EMP1),
                  'L_油罐': dyn(YG, TKc['name'], TK0, TK1), 'L_油枪': dyn(YG, NZc['name'], NZ0, NZ1),
                  'L_油品': dyn(YG, PRc['name'], PR0, PR1), 'L_商品': dyn(SPZ, SPZc['name'], R0, SPZ1),
                  'L_往来': dyn(WL, WLc['name'], R0, WL1), 'L_类别': dyn(LB, LBc['name'], R0, LB1),
                  'L_油品商品': f'OFFSET({q(SPZ)}$M${R0},0,0,MAX(1,COUNTIF({q(SPZ)}$M${R0}:$M${R0 + PR1 - PR0 + SPZ1 - R0 + 1},"?*")),1)'})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 加油站 · 基础资料（录入本）', 'X')
    note(ws, '淡黄格手填、灰格自动。开账日期＝开始用这套帐的那一天：资金账户的期初余额、油罐和商品的开账库存、往来单位的期初欠款、员工开账时欠的工资'
             '都按这一天填。税金口径：实缴＝交了多少税算多少（按资金流水「税费」类的所属月份）；估算＝增值税、附加税按税费测算（销项－进项，留抵延续），'
             '其他税费还是按实缴。资金账户：公户、私户、现金、员工个人微信代收的都列上，每一个账户的钱都在资金流水里记。'
             '员工：月工资每个月自动计提（起薪月份～止薪月份，空着＝一直发），发工资在资金流水选「发工资」、往来单位选这个员工。', 'X', height=78)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 40, 'B': 14, 'C': 12, 'D': 10, 'E': 2, 'F': 15, 'G': 10, 'H': 11, 'I': 13, 'J': 14, 'K': 22, 'L': 13, 'M': 30,
                'N': 2, 'O': 10, 'P': 11, 'Q': 10, 'R': 11, 'S': 11, 'T': 12, 'U': 18, 'V': 28, 'W': 6, 'X': 6, 'Y': 2, 'Z': 8})
    for c, t in (('A', '设置'), ('F', '资金账户'), ('O', '员工（工资每月自动计提）')):
        section(ws, 3, t, c)
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k])
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k in ('vat', 'city', 'edu', 'edu2', 'sur'):
            c.number_format = '0.0%'
        elif k == 'open':
            c.number_format = DATE
        elif k in ('credit0', 'pre_cash', 'tax_open', 'capital', 'diff_tip'):
            c.number_format = MONEY
        elif k in ('l_gas', 'l_die'):
            c.number_format = '0'
    ws[f'B{SET["name"]}'] = STATION
    ws[f'B{SET["open"]}'] = _dt.date(2026, 1, 1)
    dv(ws, '实缴,估算', f'B{SET["taxmode"]}')
    dv(ws, '是,否', f'B{SET["unrep"]}')
    o = f'B{SET["open"]}'
    helper(ws, 5, HELPc, '开账序')
    helper(ws, 6, HELPc, f'=IF(ISNUMBER({o}),YEAR({o})*12+MONTH({o})-1,2026*12)', INT)
    helper(ws, 7, HELPc, f'=IF(ISNUMBER({o}),YEAR({o})*100+MONTH({o}),202601)', INT)
    ws.column_dimensions[HELPc].hidden = True
    # 开账未分配利润（倒算）
    plain(ws, RE_ROW, 'A', '开账时的未分配利润（倒算：开账时的资产－负债－实收资本）').font = F_TOTAL
    wl = lambda c: f"{q(WL)}${WLc[c]}${R0}:${WLc[c]}${WL1}"
    re = (f'=SUM({ACCc["open"]}{ACC0}:{ACCc["open"]}{ACC1})+N(B{SET["pre_cash"]})'
          f'+SUM({q(YG)}${TKc["v0"]}${TK0}:${TKc["v0"]}${TK1})+SUM({q(SPZ)}${SPZc["v0"]}${R0}:${SPZc["v0"]}${SPZ1})'
          f'+SUM(C{DT0}:C{DT1})+SUM({wl("ar0")})-SUM({wl("ap0")})+SUM({wl("oar0")})-SUM({wl("oap0")})'
          f'-SUM({EMPc["owe"]}{EMP0}:{EMPc["owe"]}{EMP1})-N(B{SET["tax_open"]})-N(B{SET["capital"]})')
    total(ws, RE_ROW, 'B', re, MONEY)
    plain(ws, RE_ROW + 1, 'A', '（资金账户期初＋待到账营业款＋油罐、商品开账金额＋期初待摊＋往来期初（应收－应付＋其他应收－其他应付）'
                               '－开账时欠的工资－欠的税费－实收资本）', wrap=True).font = F_HELPER
    ws.row_dimensions[RE_ROW + 1].height = 30
    # 期初待摊
    section(ws, DT0 - 2, '期初待摊（开账前已经付了、还没摊完的：保险、检测费、预交的网费…）', 'A')
    heads(ws, DT0 - 1, 'A', ['名称', '利润表项目', '开账时还没摊的金额', '还要摊几个月（从开账月起）'], height=36)
    for r in range(DT0, DT1 + 1):
        inp(ws, r, 'A')
        inp(ws, r, 'B')
        inp(ws, r, 'C', None, MONEY)
        inp(ws, r, 'D', None, INT)
    dv(ws, ','.join(PL_ITEMS), f'B{DT0}:B{DT1}')
    # 资金账户
    heads(ws, 4, ACCc['name'], ['账户名称', '类型', '开户人／归属', '期初余额', '账号', '备注', '当前余额（记到最后）', '提示'], height=36)
    for i in range(ACC0, ACC1 + 1):
        pre = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None,) * 6
        for k, v in zip(['name', 'type', 'owner', 'open', 'no', 'note'], pre):
            inp(ws, i, ACCc[k], v, MONEY if k == 'open' else None)
        zj = lambda c: f"{q(ZJ)}${ZJc[c]}${R0}:${ZJc[c]}${ZJ1}"
        a = f'{ACCc["name"]}{i}'
        ai = f'ROW()-{ACC0 - 1}'
        auto(ws, i, ACCc['bal'], f'=IF({a}="","",N({ACCc["open"]}{i})+SUMIFS({zj("inc")},{zj("acct_i")},{ai},{zj("ok")},1)'
                                f'-SUMIFS({zj("out")},{zj("acct_i")},{ai},{zj("ok")},1)'
                                f'+SUMIFS({zj("out")},{zj("peer_i")},{ai},{zj("type")},"内部转款",{zj("ok")},1)'
                                f'-SUMIFS({zj("inc")},{zj("peer_i")},{ai},{zj("type")},"内部转款",{zj("ok")},1))', MONEY)
        f = codechain([(wild(a), WILD_MSG),
                       (f'COUNTIF(${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},{a})>1', '账户名称重复（流水只算在第一个）'),
                       (f'{ACCc["type"]}{i}=""', '类型要选')], empty_if=f'{a}=""')
        auto(ws, i, ACCc['tip'], f)
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # 员工
    heads(ws, 4, EMPc['name'], ['姓名', '岗位', '月工资', '起薪月份（空＝开账月）', '止薪月份（空＝一直发）', '开账时欠的工资', '备注', '提示'],
          height=44)
    head(ws, 4, EMPc['s'], '起序', helper=True)
    head(ws, 4, EMPc['e'], '止序', helper=True)
    for i in range(EMP0, EMP1 + 1):
        pre = STAFF[i - EMP0] if i - EMP0 < len(STAFF) else (None,) * 7
        for k, v in zip(['name', 'post', 'wage', 'start', 'end', 'owe', 'note'], pre):
            inp(ws, i, EMPc[k], v, MONEY if k in ('wage', 'owe') else ('yyyy-mm' if k in ('start', 'end') else None))
        n = f'{EMPc["name"]}{i}'
        st, en = f'{EMPc["start"]}{i}', f'{EMPc["end"]}{i}'
        helper(ws, i, EMPc['s'], f'=IF({n}="",0,IF(ISNUMBER({st}),YEAR({st})*12+MONTH({st})-1,开账序))', INT)
        helper(ws, i, EMPc['e'], f'=IF({n}="",0,IF(ISNUMBER({en}),YEAR({en})*12+MONTH({en})-1,99999))', INT)
        f = codechain([(wild(n), WILD_MSG),
                       (f'COUNTIF(${EMPc["name"]}${EMP0}:${EMPc["name"]}${EMP1},{n})>1', '姓名重复'),
                       (f'AND(N({EMPc["wage"]}{i})=0,N({EMPc["owe"]}{i})=0)', '注意：月工资没填（不计提工资）'),
                       (f'AND(ISNUMBER({en}),ISNUMBER({st}),{en}<{st})', '止薪月份比起薪月份早'),
                       (f'COUNTIF(往来,{n})=0', '注意：往来单位表里没有这个人（发工资、垫付要选往来单位）')], empty_if=f'{n}=""')
        auto(ws, i, EMPc['tip'], f)
    tip_rules(ws, EMPc['tip'], EMP0, EMP1)
    ws.column_dimensions[EMPc['s']].hidden = True
    ws.column_dimensions[EMPc['e']].hidden = True


# ===================================================================== 油罐油枪
def _yg(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '油罐、油枪、油品', 'Y')
    note(ws, '油罐：成本按油罐算（每个罐自己的移动加权平均：进油时 罐里的油＋这次的油 一起平均；卖出去按当时的平均成本），开账升数、金额填开账那天罐里的油。'
             '油枪：每把枪属于哪个罐（1号罐的两把枪卖 92号、95号，成本都是 1号罐的）；开账读数＝开账那天这把枪的累计数（加油日报第一天的起码）。'
             '油品：卖的牌号，柴油按季节换（0号、-10号、-20号、-35号）；参考售价是换油品时没填单价用的。', 'Y', height=64)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 10, 'B': 8, 'C': 11, 'D': 12, 'E': 13, 'F': 11, 'G': 26, 'H': 10, 'I': 26, 'J': 2, 'K': 12, 'L': 9, 'M': 9, 'N': 10,
                'O': 13, 'P': 16, 'Q': 26, 'R': 5, 'S': 2, 'T': 10, 'U': 8, 'V': 10, 'W': 18, 'X': 26, 'Y': 5})
    section(ws, 3, '油罐', 'A')
    section(ws, 3, '油枪', 'K')
    section(ws, 3, '油品', 'T')
    heads(ws, 4, 'A', ['油罐', '油类', '容积（升）', '开账升数', '开账金额', '安全库存（升）', '备注', '开账单价', '提示'], height=36)
    for i in range(TK0, TK1 + 1):
        pre = TANKS[i - TK0] if i - TK0 < len(TANKS) else (None,) * 7
        for k, v in zip(['name', 'kind', 'cap', 'q0', 'v0', 'safe', 'note'], pre):
            inp(ws, i, TKc[k], v, MONEY if k == 'v0' else (QTY if k in ('cap', 'q0', 'safe') else None))
        n = f'A{i}'
        auto(ws, i, 'H', f'=IF(N(D{i})>0,E{i}/D{i},"")', '0.0000')
        auto(ws, i, 'I', codechain([(wild(n), WILD_MSG), (f'COUNTIF($A${TK0}:$A${TK1},{n})>1', '油罐名称重复'),
                                    (f'B{i}=""', '油类要选（汽油／柴油）'),
                                    (f'AND(N(E{i})<>0,N(D{i})=0)', '有开账金额就要有开账升数')], empty_if=f'{n}=""'))
    dv(ws, ','.join(OIL_KINDS), f'B{TK0}:B{TK1}')
    tip_rules(ws, 'I', TK0, TK1)
    heads(ws, 4, 'K', ['油枪', '加油机', '油罐', '开账油品', '开账读数（累计数）', '备注', '提示'], height=36)
    head(ws, 4, 'R', '罐序', helper=True)
    for i in range(NZ0, NZ1 + 1):
        pre = NOZZLES[i - NZ0] if i - NZ0 < len(NOZZLES) else (None,) * 6
        for k, v in zip(['name', 'machine', 'tank', 'prod', 'read0', 'note'], pre):
            inp(ws, i, NZc[k], v, '#,##0.00' if k == 'read0' else None)
        n = f'K{i}'
        helper(ws, i, 'R', '=' + idx(f'M{i}', '油罐'), INT)
        auto(ws, i, 'Q', codechain([(wild(n), WILD_MSG), (f'COUNTIF($K${NZ0}:$K${NZ1},{n})>1', '油枪名称重复'),
                                    (f'M{i}=""', '油罐要选'), (f'R{i}=0', '油罐不在油罐表'),
                                    (f'AND(N{i}<>"",COUNTIF($T${PR0}:$T${PR1},N{i})=0)', '开账油品不在油品表'),
                                    (f'N{i}=""', '注意：开账油品没填（加油日报第一行要填油品）')], empty_if=f'{n}=""'))
    dv(ws, f'=L_油罐', f'M{NZ0}:M{NZ1}')
    dv(ws, f'=L_油品', f'N{NZ0}:N{NZ1}')
    tip_rules(ws, 'Q', NZ0, NZ1)
    ws.column_dimensions['R'].hidden = True
    heads(ws, 4, 'T', ['油品', '油类', '参考售价', '备注', '提示'], height=36)
    head(ws, 4, 'Y', '油类序', helper=True)
    for i in range(PR0, PR1 + 1):
        pre = FUELS[i - PR0] if i - PR0 < len(FUELS) else (None,) * 4
        for k, v in zip(['name', 'kind', 'price', 'note'], pre):
            inp(ws, i, PRc[k], v, '0.00' if k == 'price' else None)
        n = f'T{i}'
        helper(ws, i, 'Y', f'=IF(U{i}="汽油",1,IF(U{i}="柴油",2,0))', INT)
        auto(ws, i, 'X', codechain([(wild(n), WILD_MSG), (f'COUNTIF($T${PR0}:$T${PR1},{n})>1', '油品名称重复'),
                                    (f'U{i}=""', '油类要选（汽油／柴油）')], empty_if=f'{n}=""'))
    dv(ws, ','.join(OIL_KINDS), f'U{PR0}:U{PR1}')
    tip_rules(ws, 'X', PR0, PR1)
    ws.column_dimensions['Y'].hidden = True


# ===================================================================== 商品资料
def _spz(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    c = SPZc
    title(ws, '商品资料（非油品：尿素、防冻液、玻璃水、油桶…）', 'K')
    note(ws, '每一种商品一行（名称不要重复：同一种不同规格写成两种，例如 尿素20L、尿素10L）。开账数量、金额＝开账那天的库存；参考售价＝卖的时候没填单价用的。'
             '进货、销售、送客户、报损、盘点都在【商品进出】记，成本按移动加权平均。', 'K', height=44)
    setup_list(ws, 'B4', ['商品名称', '编码', '规格', '单位', '参考售价', '开账数量', '开账金额', '安全库存', '备注', '开账单价', '提示'],
               {'A': 14, 'B': 9, 'C': 9, 'D': 6, 'E': 9, 'F': 9, 'G': 11, 'H': 9, 'I': 18, 'J': 9, 'K': 28, 'L': 2, 'M': 14})
    head(ws, 3, 'M', '油品＋商品（挂账登记下拉用）', helper=True)
    inputs(ws, R0, SPZ1, list('ABCDEFGHI'), {'E': '0.00', 'F': QTY, 'G': MONEY, 'H': QTY})
    for i in range(R0, SPZ1 + 1):
        pre = GOODS[i - R0] if i - R0 < len(GOODS) else None
        if pre:
            for k, v in zip(['name', 'code', 'spec', 'unit', 'price', 'q0', 'v0', 'safe', 'note'], pre):
                ws[f'{c[k]}{i}'] = v
        n = f'A{i}'
        auto(ws, i, 'J', f'=IF(N(F{i})>0,G{i}/F{i},"")', '0.00')
        auto(ws, i, 'K', codechain([(wild(n), WILD_MSG), (f'COUNTIF($A${R0}:$A${SPZ1},{n})>1', '商品名称重复'),
                                    (f'COUNTIF(油品,{n})>0', '跟油品同名（挂账登记分不出来）'),
                                    (f'AND(N(G{i})<>0,N(F{i})=0)', '有开账金额就要有开账数量')], empty_if=f'{n}=""'))
    tip_rules(ws, 'K', R0, SPZ1)
    nf = f'COUNTIF({q(YG)}$T${PR0}:$T${PR1},"?*")'
    for k in range(1, PR1 - PR0 + SPZ1 - R0 + 2 + 1):
        r = R0 + k - 1
        helper(ws, r, 'M', f'=IF({k}<={nf},INDEX(油品,{k})&"",IFERROR(INDEX(商品,{k}-{nf})&"",""))')
    ws.column_dimensions['M'].hidden = True
    ws.auto_filter.ref = f'A3:K{SPZ1}'


# ===================================================================== 往来单位
def _wl(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '往来单位（挂账客户、油厂、运输、员工、投资人…）', 'J')
    note(ws, '类型决定资产负债表放哪里：挂账客户 正数＝应收账款、负数＝预收；供应商、运输 负数＝应付账款、正数＝预付；员工、个人、其他＝其他应收／其他应付；'
             '投资人（法人自用油、投资人的往来）＝所有者权益里的投资人往来；借款＝短期借款；自用＝本站自己业务用油（挂账记费用，不算应收）。'
             '期初：开账那天的欠款（货款、挂账填应收／应付，借来借去的填其他应收／其他应付）。名称不要重复，不能有 * ? ~。', 'J', height=60)
    setup_list(ws, 'B4', ['名称', '类型', '期初应收（对方欠我们的货款、挂账）', '期初应付（我们欠对方的货款）', '期初其他应收', '期初其他应付',
                          '联系人', '电话', '备注', '提示'],
               {'A': 26, 'B': 10, 'C': 14, 'D': 14, 'E': 12, 'F': 12, 'G': 10, 'H': 13, 'I': 30, 'J': 30}, height=48)
    head(ws, 3, 'K', '类型序', helper=True)
    inputs(ws, R0, WL1, list('ABCDEFGHI'), {'C': MONEY, 'D': MONEY, 'E': MONEY, 'F': MONEY})
    for i in range(R0, WL1 + 1):
        pre = PARTIES[i - R0] if i - R0 < len(PARTIES) else None
        if pre:
            for k, v in zip(['name', 'kind', 'ar0', 'ap0', 'oar0', 'oap0', 'note'], pre):
                ws[f'{WLc[k]}{i}'] = v
        n = f'A{i}'
        helper(ws, i, 'K', f'=IF(B{i}="",0,IFERROR(MATCH(B{i},{arr(WL_KINDS)},0),0))', INT)
        auto(ws, i, 'J', codechain([(wild(n), WILD_MSG), (f'COUNTIF($A${R0}:$A${WL1},{n})>1', '名称重复（只算第一个）'),
                                    (f'B{i}=""', '类型要选'), (f'K{i}=0', '类型不在清单里'),
                                    (f'AND(N(C{i})<>0,N(D{i})<>0)', '注意：期初应收、应付都填了（会互相抵掉）')], empty_if=f'{n}=""'))
    dv(ws, ','.join(WL_KINDS), f'B{R0}:B{WL1}')
    tip_rules(ws, 'J', R0, WL1)
    ws.column_dimensions['K'].hidden = True
    ws.auto_filter.ref = f'A3:J{WL1}'


# ===================================================================== 收支类别
def _lb(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    c = LBc
    title(ws, '收支类别（资金流水、费用登记选的；类型决定怎么记）', 'H')
    note(ws, '营业款＝加油、卖商品收到的钱（扫码、刷卡、现金）：跟加油日报的销售核对，不再算一次收入；收款＝挂账客户还钱、预付；付款＝付油厂、运输、商品货款、'
             '员工垫付的报销（冲欠款）；费用＝进利润表（利润表项目选放哪一行；摊销月数＞1 的按月摊，例如保险、检测报告）；其他收入＝利息、补贴；'
             '发工资＝冲应付工资；税费＝选税种；往来＝跟个人、其他单位借来借去（不算利润）；内部转款＝自己的账户之间转钱；新站项目＝新站建设（不算本站成本，'
             '资产负债表单独一行）；资产购置＝设备（按摊销月数提折旧）。现金流量组空着按类型。', 'H', height=72)
    setup_list(ws, 'B4', ['名称', '类型', '利润表项目（费用、收入）', '税种（税费）', '现金流量（空＝按类型）', '默认摊销月数', '说明', '提示'],
               {'A': 14, 'B': 10, 'C': 14, 'D': 16, 'E': 12, 'F': 10, 'G': 50, 'H': 30, 'I': 9, 'J': 10, 'K': 8}, height=44)
    for i, h in enumerate(['类型(用)', '项目(用)', '现金流(用)']):
        head(ws, 3, CL(CI('I') + i), h, helper=True)
    inputs(ws, R0, LB1, list('ABCDEFG'), {'F': INT})
    for i in range(R0, LB1 + 1):
        pre = CATEGORIES[i - R0] if i - R0 < len(CATEGORIES) else None
        if pre:
            for k, v in zip(['name', 'type', 'item', 'tax', 'cf', 'months', 'note'], pre):
                if v not in ('', None):
                    ws[f'{c[k]}{i}'] = v
        n = f'A{i}'
        helper(ws, i, 'I', f'=TRIM(B{i}&"")', None)
        helper(ws, i, 'J', f'=IF(C{i}<>"",C{i}&"",IF(I{i}="费用","其他费用",IF(I{i}="资产购置","折旧摊销",IF(I{i}="其他收入","其他收入",""))))', None)
        dflt = 'IF(I{0}="",""'.format(i)
        for t, g in CF_DEFAULT.items():
            dflt += f',IF(I{i}="{t}","{g}"'
        dflt += ',"其他"' + ')' * (len(CF_DEFAULT) + 1)
        helper(ws, i, 'K', f'=IF(E{i}<>"",E{i}&"",{dflt})', None)
        auto(ws, i, 'H', codechain([(wild(n), WILD_MSG), (f'COUNTIF($A${R0}:$A${LB1},{n})>1', '名称重复（只算第一个）'),
                                    (f'B{i}=""', '类型要选'), (f'COUNTIF({arr(LB_TYPES)},I{i})=0', '类型不在清单里'),
                                    (f'AND(I{i}="税费",D{i}="")', '税费要选税种'),
                                    (f'AND(C{i}<>"",COUNTIF({arr(PL_ITEMS)},C{i})=0)', '利润表项目不在清单里'),
                                    (f'AND(N(F{i})>0,I{i}<>"费用",I{i}<>"资产购置")', '注意：只有费用、资产购置会摊销')], empty_if=f'{n}=""'))
    dv(ws, ','.join(LB_TYPES), f'B{R0}:B{LB1}')
    dv(ws, ','.join(PL_ITEMS), f'C{R0}:C{LB1}')
    dv(ws, ','.join(TAX_KINDS), f'D{R0}:D{LB1}')
    dv(ws, ','.join(CF_GROUPS), f'E{R0}:E{LB1}')
    tip_rules(ws, 'H', R0, LB1)
    for k in 'IJK':
        ws.column_dimensions[k].hidden = True
    ws.auto_filter.ref = f'A3:H{LB1}'


# ===================================================================== 加油日报
def _rb(ws):
    c = RBc
    last = list_sheet(
        ws, RB_COLS, c, RB_INPUT, RB_HIDDEN, RB1, '加油日报（一把油枪一天一行：填止码，起码自动接上次的）',
        '每天每把油枪一行，只要填日期、油枪、止码（下班的累计数）：起码自动＝这把枪上一次的止码，油品、单价自动沿用上一次的，调价或换油品那天才要填。'
        '销售升数＝止码－起码－回罐升数（计量鉴定、测试、加错倒回罐里的油不算卖出），销售金额＝销售升数×单价。调价、进油当天可以拆两行'
        '（调价前一行、调价后一行，时间填读数的时间，进油当天按时间排先后：卸油前的销售按旧成本、卸油后的按新成本；时间空着＝当天营业结束）。'
        '优惠金额＝当场给客户少收的钱。没有逐枪读数的日子（例如只有油管系统的每日汇总），油枪空着、填油罐、油品、销售升数、销售金额。'
        '挂账的加油照样算在读数里，另外在【挂账登记】记谁欠的。',
        {'date': 11, 'time': 8, 'noz': 11, 'end': 12, 'start': 12, 'prod': 8, 'price': 7, 'ret': 9, 'disc': 8, 'staff': 8, 'tank': 8,
         'qty_in': 10, 'amt_in': 11, 'note': 22, 'start_u': 12, 'out': 9, 'qty': 9, 'prod_u': 7, 'price_u': 7, 'amt': 11, 'ret_amt': 9,
         'net': 11, 'tank_u': 7, 'ym': 7, 'tip': 36},
        'D4', TAB_ORANGE, note_h=78, hdr_h=58,
        fmts={'date': DATE, 'time': 'hh:mm', 'end': '#,##0.00', 'start': '#,##0.00', 'price': '0.00', 'ret': QTY, 'disc': MONEY,
              'qty_in': QTY, 'amt_in': MONEY})
    R = lambda k: f'${c[k]}${R0}:${c[k]}${RB1}'
    for r in range(R0, RB1 + 1):
        p = r - R0 + 1
        x = lambda k: f'{c[k]}{r}'
        nz = c['noz']
        if p == 1:
            prev = '0'
        else:
            full = f'LOOKUP(2,1/(${nz}${R0}:${nz}{r - 1}={x("noz")}),ROW(${nz}${R0}:${nz}{r - 1})-{R0 - 1})'
            if p - 1 > RB_WIN:
                win = f'LOOKUP(2,1/(${nz}{r - RB_WIN}:${nz}{r - 1}={x("noz")}),ROW(${nz}{r - RB_WIN}:${nz}{r - 1})-{R0 - 1})'
                prev = f'IFERROR({win},IFERROR({full},0))'
            else:
                prev = f'IFERROR({full},0)'
        f = {
            'noz_i': '=' + idx(x('noz'), '油枪'),
            'prev': f'=IF({x("noz_i")}=0,0,{prev})',
            'start_u': (f'=IF({x("noz_i")}=0,"",IF(ISNUMBER({x("start")}),{x("start")},IF({x("prev")}>0,INDEX({R("end_u")},{x("prev")}),'
                        f'N(INDEX(枪读数,{x("noz_i")})))))'),
            'end_u': (f'=IF({x("noz_i")}=0,"",IF(ISNUMBER({x("end")}),{x("end")},IF(ISNUMBER({x("qty_in")}),'
                      f'{x("start_u")}+{x("qty_in")}+N({x("ret")}),{x("start_u")})))'),
            'out': f'=IF({x("noz_i")}>0,{x("end_u")}-{x("start_u")},IF(ISNUMBER({x("qty_in")}),{x("qty_in")}+N({x("ret")}),0))',
            'qty': f'={x("out")}-N({x("ret")})',
            'prod_u': (f'=IF({x("prod")}<>"",{x("prod")}&"",IF({x("noz_i")}>0,IF({x("prev")}>0,INDEX({R("prod_u")},{x("prev")})&"",'
                       f'INDEX(枪油品,{x("noz_i")})&""),""))'),
            'prod_i': '=' + idx(x('prod_u'), '油品'),
            'pchg': f'=IF(AND({x("noz_i")}>0,{x("prev")}>0),IF(INDEX({R("prod_u")},{x("prev")})={x("prod_u")},0,1),1)',
            'price_u': (f'=IF(ISNUMBER({x("price")}),{x("price")},IF(AND(ISNUMBER({x("amt_in")}),{x("qty")}<>0),ROUND({x("amt_in")}/{x("qty")},4),'
                        f'IF(AND({x("noz_i")}>0,{x("pchg")}=0),INDEX({R("price_u")},{x("prev")}),'
                        f'IF({x("prod_i")}>0,N(INDEX(油品价,{x("prod_i")})),0))))'),
            'amt': f'=IF(ISNUMBER({x("amt_in")}),{x("amt_in")},ROUND({x("qty")}*{x("price_u")},2))',
            'ret_amt': f'=ROUND(N({x("ret")})*{x("price_u")},2)',
            'net': f'={x("amt")}-N({x("disc")})',
            'tank_u': f'=IF({x("noz_i")}>0,INDEX(枪油罐,{x("noz_i")})&"",{x("tank")}&"")',
            'tank_i': '=' + idx(x('tank_u'), '油罐'),
            'kind': f'=IF({x("prod_i")}>0,N(INDEX(油品类序,{x("prod_i")})),0)',
            'ym': '=' + ymf(x('date')),
            'ok': f'=IF(AND(ISNUMBER({x("date")}),{x("ym")}>=开账月,{x("tank_i")}>0,{x("prod_i")}>0),1,0)',
            'key': (f'=IF({x("ok")}=1,(INT({x("date")})-40000)*1E9+IF(ISNUMBER({x("time")}),ROUND(MOD({x("time")},1)*1440,0),1438)*1E5'
                    f'+2E4+{p},"")'),
        }
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({x("date")}))', '日期要填'),
            (f'{x("ym")}<开账月', '日期在开账日前（不算；开账前的放到期初）'),
            (f'AND({x("noz")}="",{x("tank")}="")', '油枪要选（没有读数的汇总行选油罐）'),
            (f'AND({x("noz")}<>"",{x("noz_i")}=0)', '油枪不在油罐油枪表'),
            (f'AND({x("noz")}="",{x("tank_i")}=0)', '油罐不在油罐油枪表'),
            (f'{x("prod_u")}=""', '油品要填'),
            (f'{x("prod_i")}=0', '油品不在油品表'),
            (f'AND({x("noz_i")}>0,NOT(ISNUMBER({x("end")})),NOT(ISNUMBER({x("qty_in")})))', '止码要填'),
            (f'AND({x("noz_i")}>0,{x("out")}<0)', '止码比起码小（读数填错；换了计数器的话起码要填）'),
            (f'AND({x("noz_i")}=0,NOT(ISNUMBER({x("qty_in")})))', '汇总行要填销售升数'),
            (f'N({x("ret")})>{x("out")}+0.005', '回罐升数比出油升数多'),
            (f'AND({x("price_u")}<=0,{x("qty")}<>0)', '单价要填'),
            (f'N({x("disc")})>{x("amt")}', '优惠金额比销售金额大'),
            (f'AND({x("noz_i")}>0,{x("prev")}>0,{x("date")}<INDEX({R("date")},MAX(1,{x("prev")})))', '注意：日期比这把枪的上一行早（请按日期顺序录）'),
            (f'AND({x("noz_i")}>0,ISNUMBER({x("start")}),N({x("start")})=0,{x("prev")}>0,N(INDEX({R("end_u")},MAX(1,{x("prev")})))>0)',
             '注意：起码从 0 开始（换主板、计数器归零的话没问题）'),
            (f'AND({x("noz_i")}>0,ISNUMBER({x("start")}),{x("prev")}>0,ABS(N({x("start")})-N(INDEX({R("end_u")},MAX(1,{x("prev")}))))>0.005)',
             '注意：起码跟这把枪上一次的止码不一样（中间的出油没记到）'),
            (f'AND({x("noz_i")}>0,ISNUMBER({x("end")}),ISNUMBER({x("qty_in")}))', '注意：有止码就按止码算，销售升数不用填'),
            (f'AND({x("noz_i")}>0,{x("prod")}<>"",NOT(ISNUMBER({x("price")})),{x("pchg")}=1)', '注意：换了油品没填单价，用的是油品表的参考售价'),
            (f'AND({x("noz_i")}>0,{x("tank")}<>"")', '（有油枪就用油枪的油罐，油罐不用填）'),
        ], empty_if=f'AND({x("date")}="",{x("noz")}="",{x("end")}="",{x("qty_in")}="")')
        put(ws, r, c, f, RB_HIDDEN, {'start_u': '#,##0.00', 'end_u': '#,##0.00', 'out': QTY, 'qty': QTY, 'price_u': '0.00##', 'amt': MONEY,
                                    'ret_amt': MONEY, 'net': MONEY, 'ym': INT, 'key': '0'})
    dv(ws, '=L_油枪', f'{c["noz"]}{R0}:{c["noz"]}{RB1}')
    dv(ws, '=L_油品', f'{c["prod"]}{R0}:{c["prod"]}{RB1}')
    dv(ws, '=L_油罐', f'{c["tank"]}{R0}:{c["tank"]}{RB1}')
    dv(ws, '=L_员工', f'{c["staff"]}{R0}:{c["staff"]}{RB1}', warn=True)
    finish(ws, c, RB_HIDDEN, c['tip'], RB1, last)


# ===================================================================== 挂账登记
def _ga(ws):
    c = GAc
    last = list_sheet(
        ws, GA_COLS, c, GA_INPUT, GA_HIDDEN, GA1, '挂账登记（加了油先不付钱的：挂账客户、法人自用、本站自用）',
        '挂账的油已经算在加油日报的读数里，这里记谁欠的：客户、油品、数量、原价（空＝加油日报当天的单价），有优惠的填优惠后单价或优惠金额。'
        '应收金额＝金额－优惠，记客户的应收；客户还钱、预付在资金流水选「收回挂账款」「客户预付油款」。'
        '客户类型是投资人的（法人加油记账不付款）记投资人往来；类型是自用的（本站业务用油）记费用「本站自用油」。挂账卖商品（尿素、油桶）也在这里记，'
        '商品的数量在【商品进出】记销售。',
        {'date': 11, 'cus': 18, 'item': 9, 'qty': 9, 'price': 9, 'amt_in': 11, 'dprice': 9, 'disc_in': 10, 'car': 12, 'inv': 8, 'note': 22,
         'price_u': 8, 'amt': 11, 'disc': 10, 'due': 11, 'ym': 7, 'ctype': 9, 'tip': 36},
        'C4', TAB_ORANGE, note_h=64, hdr_h=44,
        fmts={'date': DATE, 'qty': QTY, 'price': '0.00', 'amt_in': MONEY, 'dprice': '0.00', 'disc_in': MONEY})
    rb = lambda k: f"{q(RB)}${RBc[k]}${R0}:${RBc[k]}${RB1}"
    for r in range(R0, GA1 + 1):
        x = lambda k: f'{c[k]}{r}'
        f = {
            'cus_i': '=' + idx(x('cus'), '往来'),
            'prod_i': '=' + idx(x('item'), '油品'),
            'goods_i': '=' + idx(x('item'), '商品'),
            'ckind': f'=IF({x("cus_i")}=0,0,N(INDEX(往来类型序,{x("cus_i")})))',
            'ctype': f'=IF({x("cus_i")}=0,"",INDEX(往来类型,{x("cus_i")})&"")',
            'price_u': (f'=IF(ISNUMBER({x("price")}),{x("price")},IF({x("prod_i")}>0,IFERROR(LOOKUP(2,1/(({rb("prod_u")}={x("item")})*'
                        f'({rb("date")}<={x("date")})*({rb("ok")}=1)),{rb("price_u")}),N(INDEX(油品价,{x("prod_i")}))),'
                        f'IF({x("goods_i")}>0,N(INDEX(商品价,{x("goods_i")})),"")))'),
            'amt': f'=IF(ISNUMBER({x("amt_in")}),{x("amt_in")},ROUND(N({x("qty")})*N({x("price_u")}),2))',
            'disc': (f'=IF(ISNUMBER({x("disc_in")}),{x("disc_in")},IF(ISNUMBER({x("dprice")}),'
                     f'ROUND(N({x("qty")})*(N({x("price_u")})-{x("dprice")}),2),0))'),
            'due': f'={x("amt")}-{x("disc")}',
            'ym': '=' + ymf(x('date')),
            'ok': f'=IF(AND(ISNUMBER({x("date")}),{x("ym")}>=开账月,{x("amt")}<>0),1,0)',
        }
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({x("date")}))', '日期要填'),
            (f'{x("ym")}<开账月', '日期在开账日前（不算；开账前的放到期初）'),
            (f'{x("cus")}=""', '客户要选（不知道是谁的选零散挂账）'),
            (f'{x("cus_i")}=0', '客户不在往来单位表（先算待查）'),
            (f'AND({x("item")}<>"",{x("prod_i")}=0,{x("goods_i")}=0)', '油品／商品不在油品表、商品资料'),
            (f'{x("amt")}=0', '数量、原价要填（或者直接填金额）'),
            (f'{x("disc")}>{x("amt")}', '优惠比金额大'),
            (f'AND(ISNUMBER({x("dprice")}),N({x("price_u")})>0,{x("dprice")}>{x("price_u")})', '注意：优惠后单价比原价高'),
            (f'{x("ctype")}="自用"', '（本站自用：记费用「本站自用油」，不算应收）'),
            (f'{x("ctype")}="投资人"', '（投资人：记投资人往来，在所有者权益里）'),
            (f'AND({x("ctype")}<>"挂账客户",{x("ctype")}<>"个人",{x("ctype")}<>"员工",{x("ctype")}<>"其他")', '注意：这个往来单位的类型不是挂账客户'),
        ], empty_if=f'AND({x("date")}="",{x("cus")}="",{x("qty")}="",{x("amt_in")}="")')
        put(ws, r, c, f, GA_HIDDEN, {'price_u': '0.00', 'amt': MONEY, 'disc': MONEY, 'due': MONEY, 'ym': INT})
    dv(ws, '=L_往来', f'{c["cus"]}{R0}:{c["cus"]}{GA1}', warn=True)
    dv(ws, '=L_油品商品', f'{c["item"]}{R0}:{c["item"]}{GA1}')
    dv(ws, '已开票,未开票,不开票', f'{c["inv"]}{R0}:{c["inv"]}{GA1}')
    finish(ws, c, GA_HIDDEN, c['tip'], GA1, last)


# ===================================================================== 油品进货
def _jh(ws):
    c = JHc
    last = list_sheet(
        ws, JH_COLS, c, JH_INPUT, JH_HIDDEN, JH1, '油品进货（调油：一车一行）',
        '油款＝吨数（出厂吨数，空＝过磅吨数）×单价；进货总额＝油款＋运费＋过磅费＋其他，全部算进这一罐油的成本。实收升数＝卸油后液位－卸油前液位'
        '（按实际密度、实际进罐的升数入库，这就是内账的数量）；标准升数＝吨数×税务换算标准（外账按这个开票入库），升数差＝实收－标准，'
        '密度大的油实收升数少、成本价就高，【进油成本】表有对比。一车油分两个罐的：两行填一样的进货单号，第一行填吨数、金额，第二行只填油罐和实收升数，'
        '成本按升数分。卸油时间填了，当天卸油前卖的油按旧成本、卸油后按新成本；没填就算当天一开门就卸了。'
        '应付：油款、其他费用记供应商；运费、过磅费记「付给」的单位（空＝供应商：运费含在油价里一起付的）。付钱在资金流水选「调油费」「运费」「过磅费」。'
        '有专票的，进项税额空着＝油款÷(1+税率)×税率（税费测算用；成本还是按含税的进货总额）。',
        {'date': 11, 'time': 7, 'no': 10, 'tank': 7, 'prod': 7, 'sup': 14, 'contact': 8, 't_out': 8, 't_wb': 8, 'tprice': 9, 'oil_in': 12,
         'fprice': 8, 'frt_in': 10, 'frt_to': 11, 'wb': 7, 'wb_to': 10, 'other': 8, 'inv': 6, 'vat_in': 10, 'dens_lab': 7, 'dens': 7,
         'v0': 10, 'v1': 10, 'lit_in': 10, 'truck': 14, 'note': 20, 'tons': 8, 'oil': 12, 'frt': 10, 'total': 12, 'lit': 10, 'std': 10,
         'diff': 9, 'cpl': 8, 'vat': 10, 'ym': 7, 'tip': 36},
        'D4', TAB_ORANGE, note_h=96, hdr_h=58,
        fmts={'date': DATE, 'time': 'hh:mm', 't_out': '0.000', 't_wb': '0.000', 'tprice': MONEY, 'oil_in': MONEY, 'fprice': MONEY,
              'frt_in': MONEY, 'wb': MONEY, 'other': MONEY, 'vat_in': MONEY, 'dens_lab': '0.0000', 'dens': '0.0000', 'v0': QTY, 'v1': QTY,
              'lit_in': QTY})
    R = lambda k: f'${c[k]}${R0}:${c[k]}${JH1}'
    for r in range(R0, JH1 + 1):
        p = r - R0 + 1
        x = lambda k: f'{c[k]}{r}'
        f = {
            'tank_i': '=' + idx(x('tank'), '油罐'),
            'prod_i': '=' + idx(x('prod'), '油品'),
            'sup_i': '=' + idx(x('sup'), '往来'),
            'frt_i': f'=IF({x("frt_to")}="",{x("sup_i")},{idx(x("frt_to"), "往来")})',
            'wb_i': f'=IF({x("wb_to")}="",{x("sup_i")},{idx(x("wb_to"), "往来")})',
            'kind': (f'=IF({x("prod_i")}>0,N(INDEX(油品类序,{x("prod_i")})),IF({x("tank_i")}>0,'
                     f'IF(INDEX(罐类型,{x("tank_i")})="汽油",1,IF(INDEX(罐类型,{x("tank_i")})="柴油",2,0)),0))'),
            'tons': f'=IF(ISNUMBER({x("t_out")}),{x("t_out")},N({x("t_wb")}))',
            'oil': f'=IF(ISNUMBER({x("oil_in")}),{x("oil_in")},ROUND({x("tons")}*N({x("tprice")}),2))',
            'frt': f'=IF(ISNUMBER({x("frt_in")}),{x("frt_in")},ROUND({x("tons")}*N({x("fprice")}),2))',
            'total': f'={x("oil")}+{x("frt")}+N({x("wb")})+N({x("other")})',
            'lit': f'=IF(ISNUMBER({x("lit_in")}),{x("lit_in")},IF(AND(ISNUMBER({x("v0")}),ISNUMBER({x("v1")})),{x("v1")}-{x("v0")},0))',
            'std': f'=IF({x("tons")}>0,ROUND({x("tons")}*IF({x("kind")}=1,设_l_gas,设_l_die),2),"")',
            'diff': f'=IF(AND({x("tons")}>0,{x("lit")}>0),{x("lit")}-{x("std")},"")',
            'g_total': f'=IF({x("no")}="",{x("total")},SUMIFS({R("total")},{R("no")},{x("no")}))',
            'g_lit': f'=IF({x("no")}="",{x("lit")},SUMIFS({R("lit")},{R("no")},{x("no")}))',
            'share': f'=IF({x("g_lit")}>0,{x("g_total")}*{x("lit")}/{x("g_lit")},{x("total")})',
            'cpl': f'=IF({x("lit")}>0,{x("share")}/{x("lit")},"")',
            'vat': f'=IF(ISNUMBER({x("vat_in")}),{x("vat_in")},IF({x("inv")}="专票",ROUND({x("oil")}*设_vat/(1+设_vat),2),0))',
            'ym': '=' + ymf(x('date')),
            'ok': f'=IF(AND(ISNUMBER({x("date")}),{x("ym")}>=开账月,{x("tank_i")}>0,{x("lit")}>0),1,0)',
            'key': (f'=IF({x("ok")}=1,(INT({x("date")})-40000)*1E9+IF(ISNUMBER({x("time")}),ROUND(MOD({x("time")},1)*1440,0),1)*1E5'
                    f'+1E4+{p},"")'),
        }
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({x("date")}))', '日期要填'),
            (f'{x("ym")}<开账月', '日期在开账日前（不算；开账前的放到期初）'),
            (f'{x("tank")}=""', '油罐要选'),
            (f'{x("tank_i")}=0', '油罐不在油罐油枪表'),
            (f'{x("lit")}<=0', '实收升数要填（或者卸油前、卸油后液位）'),
            (f'AND({x("total")}<>0,{x("sup")}="")', '供应商要选'),
            (f'AND({x("sup")}<>"",{x("sup_i")}=0)', '供应商不在往来单位表（应付先算待查）'),
            (f'AND({x("frt_to")}<>"",{x("frt_i")}=0)', '运费付给的单位不在往来单位表'),
            (f'AND({x("wb_to")}<>"",{x("wb_i")}=0)', '过磅费付给的单位不在往来单位表'),
            (f'AND({x("prod")}<>"",{x("prod_i")}=0)', '油品不在油品表'),
            (f'AND({x("total")}=0,{x("no")}="")', '吨数、单价（或油款）要填'),
            (f'AND({x("total")}=0,{x("no")}<>"",COUNTIFS({R("no")},{x("no")},{R("total")},"<>0")=0)', '同一个进货单号没有一行填了金额'),
            (f'AND({x("prod_i")}>0,{x("tank_i")}>0,INDEX(罐类型,MAX(1,{x("tank_i")}))<>"",'
             f'{x("kind")}<>IF(INDEX(罐类型,MAX(1,{x("tank_i")}))="汽油",1,2))', '注意：油品跟油罐的油类不一样'),
            (f'AND(ISNUMBER({x("lit_in")}),ISNUMBER({x("v0")}),ISNUMBER({x("v1")}),ABS({x("v1")}-{x("v0")}-{x("lit_in")})>1)',
             '注意：实收升数跟卸油前后液位差不一样（按实收升数算）'),
            (f'IF(AND({x("tons")}>0,{x("lit")}>0),ABS(N({x("diff")}))>N({x("std")})*0.04,FALSE)', '注意：实收升数跟标准升数差超过 4%（密度、液位核对一下）'),
            (f'AND({x("inv")}="",{x("total")}<>0)', '注意：发票没选（专票才有进项税）'),
        ], empty_if=f'AND({x("date")}="",{x("tank")}="",{x("sup")}="",{x("t_out")}="",{x("lit_in")}="")')
        put(ws, r, c, f, JH_HIDDEN, {'tons': '0.000', 'oil': MONEY, 'frt': MONEY, 'total': MONEY, 'lit': QTY, 'std': QTY, 'diff': QTY,
                                    'cpl': '0.0000', 'vat': MONEY, 'ym': INT, 'g_total': MONEY, 'g_lit': QTY, 'share': MONEY, 'key': '0'})
    dv(ws, '=L_油罐', f'{c["tank"]}{R0}:{c["tank"]}{JH1}')
    dv(ws, '=L_油品', f'{c["prod"]}{R0}:{c["prod"]}{JH1}')
    for k in ('sup', 'frt_to', 'wb_to'):
        dv(ws, '=L_往来', f'{c[k]}{R0}:{c[k]}{JH1}', warn=True)
    dv(ws, ','.join(INV_KINDS), f'{c["inv"]}{R0}:{c["inv"]}{JH1}')
    finish(ws, c, JH_HIDDEN, c['tip'], JH1, last)


# ===================================================================== 油罐盘点
def _pd(ws):
    c = PDc
    last = list_sheet(
        ws, PD_COLS, c, PD_INPUT, PD_HIDDEN, PD1, '油罐盘点（月底量油、液位仪读数）',
        '每个月底（或者进油前后）记每个罐实际有多少升。账面升数＝上次盘点的实测＋这中间进的油－卖的油，实测－账面＝损溢（负数＝亏了、正数＝多出来），'
        '按当时的平均成本算金额，记利润表「油品损溢」（亏的算成本），罐里的油从这时候起按实测的升数继续算。时间空着＝当天营业结束后量的；'
        '卸油前量的液位，时间要填得比卸油时间早。',
        {'date': 11, 'time': 8, 'tank': 9, 'qty': 14, 'h': 10, 'temp': 7, 'who': 9, 'note': 26, 'ym': 7, 'tip': 36},
        'D4', TAB_ORANGE, note_h=52, hdr_h=40, fmts={'date': DATE, 'time': 'hh:mm', 'qty': QTY, 'h': '0', 'temp': '0.0'})
    for r in range(R0, PD1 + 1):
        p = r - R0 + 1
        x = lambda k: f'{c[k]}{r}'
        f = {'tank_i': '=' + idx(x('tank'), '油罐'), 'ym': '=' + ymf(x('date')),
             'ok': f'=IF(AND(ISNUMBER({x("date")}),{x("ym")}>=开账月,{x("tank_i")}>0,ISNUMBER({x("qty")})),1,0)',
             'key': (f'=IF({x("ok")}=1,(INT({x("date")})-40000)*1E9+IF(ISNUMBER({x("time")}),ROUND(MOD({x("time")},1)*1440,0),1439)*1E5'
                     f'+3E4+{p},"")')}
        f['tip'] = codechain([(f'NOT(ISNUMBER({x("date")}))', '日期要填'),
            (f'{x("ym")}<开账月', '日期在开账日前（不算；开账前的放到期初）'), (f'{x("tank")}=""', '油罐要选'),
                              (f'{x("tank_i")}=0', '油罐不在油罐油枪表'), (f'NOT(ISNUMBER({x("qty")}))', '实测升数要填')],
                             empty_if=f'AND({x("date")}="",{x("tank")}="",{x("qty")}="")')
        put(ws, r, c, f, PD_HIDDEN, {'ym': INT, 'key': '0'})
    dv(ws, '=L_油罐', f'{c["tank"]}{R0}:{c["tank"]}{PD1}')
    finish(ws, c, PD_HIDDEN, c['tip'], PD1, last)


# ===================================================================== 商品进出
def _spj(ws):
    c = SPJc
    last = list_sheet(
        ws, SPJ_COLS, c, SPJ_INPUT, SPJ_HIDDEN, SPJ1, '商品进出（非油品：进货、销售、送客户、报损、盘点）',
        '进货：数量、单价（或金额）、供应商，记欠供应商的货款（付钱在资金流水选「商品货款」；员工垫付买的，供应商选这个员工，报销时选「报销垫付款」）。'
        '销售：数量，单价空着＝商品资料的参考售价；卖的钱算在当天的营业款里（扫码、现金），挂账的另外在挂账登记记。'
        '赠送领用＝送给客户或自己用掉的（成本记费用「赠品促销」）；报损＝坏了、过期的；盘点＝数量填实际有多少（跟账面的差额算盘盈盘亏）。'
        '成本按每种商品的移动加权平均算。',
        {'date': 11, 'type': 9, 'item': 12, 'qty': 10, 'price': 10, 'amt_in': 11, 'sup': 14, 'inv': 7, 'note': 24, 'amt': 11, 'ym': 7,
         'tip': 36},
        'D4', TAB_ORANGE, note_h=64, hdr_h=40, fmts={'date': DATE, 'qty': QTY, 'price': '0.00', 'amt_in': MONEY})
    for r in range(R0, SPJ1 + 1):
        p = r - R0 + 1
        x = lambda k: f'{c[k]}{r}'
        t = x('type')
        f = {'item_i': '=' + idx(x('item'), '商品'), 'sup_i': '=' + idx(x('sup'), '往来'), 'ym': '=' + ymf(x('date')),
             'amt': (f'=IF(OR({t}="进货",{t}="销售"),IF(ISNUMBER({x("amt_in")}),{x("amt_in")},ROUND(N({x("qty")})*IF(ISNUMBER({x("price")}),'
                     f'{x("price")},IF(AND({t}="销售",{x("item_i")}>0),N(INDEX(商品价,MAX(1,{x("item_i")}))),0)),2)),"")'),
             'ok': (f'=IF(AND(ISNUMBER({x("date")}),{x("ym")}>=开账月,{x("item_i")}>0,COUNTIF({arr(SPJ_TYPES)},{t})>0,ISNUMBER({x("qty")})),1,0)'),
             'key': (f'=IF({x("ok")}=1,(INT({x("date")})-40000)*1E9+IF({t}="进货",1,IF({t}="盘点",1439,700))*1E5+4E4+{p},"")')}
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({x("date")}))', '日期要填'),
            (f'{x("ym")}<开账月', '日期在开账日前（不算；开账前的放到期初）'), (f'{t}=""', '类型要选'),
            (f'COUNTIF({arr(SPJ_TYPES)},{t})=0', '类型不在清单里'), (f'{x("item")}=""', '商品要选'),
            (f'{x("item_i")}=0', '商品不在商品资料'), (f'NOT(ISNUMBER({x("qty")}))', '数量要填'),
            (f'AND({t}="进货",N({x("amt")})=0)', '进货要填单价或金额'),
            (f'AND({t}="进货",{x("sup")}="")', '进货要选供应商（员工垫付买的选这个员工）'),
            (f'AND({x("sup")}<>"",{x("sup_i")}=0)', '供应商不在往来单位表（应付先算待查）'),
            (f'AND({t}="销售",N({x("amt")})=0)', '注意：销售金额是 0（商品资料的参考售价没填）'),
            (f'AND({x("sup")}<>"",{t}<>"进货")', '（供应商只有进货用）'),
        ], empty_if=f'AND({x("date")}="",{t}="",{x("item")}="",{x("qty")}="")')
        put(ws, r, c, f, SPJ_HIDDEN, {'amt': MONEY, 'ym': INT, 'key': '0'})
    dv(ws, ','.join(SPJ_TYPES), f'{c["type"]}{R0}:{c["type"]}{SPJ1}')
    dv(ws, '=L_商品', f'{c["item"]}{R0}:{c["item"]}{SPJ1}')
    dv(ws, '=L_往来', f'{c["sup"]}{R0}:{c["sup"]}{SPJ1}', warn=True)
    dv(ws, ','.join(INV_KINDS), f'{c["inv"]}{R0}:{c["inv"]}{SPJ1}')
    finish(ws, c, SPJ_HIDDEN, c['tip'], SPJ1, last)


# ===================================================================== 资金流水
def _zj(ws):
    c = ZJc
    last = list_sheet(
        ws, ZJ_COLS, c, ZJ_INPUT, ZJ_HIDDEN, ZJ1, '资金流水（所有账户收支混合登记，每一笔即时算这个账户的余额）',
        '每一笔钱一行：账户、收支类别、收入或支出。营业款（扫码、刷卡、现金）：到账的钱填收入，扣掉的手续费填手续费，营业日期填这笔钱是哪一天的营业款'
        '（空＝到账当天），跟加油日报的销售逐日核对（营收表）。收款、付款、往来一定要选往来单位（客户、油厂、员工…），自动冲应收应付；费用进利润表'
        '（摊销月数＞1 的按月摊）；发工资选员工，所属月份填工资月份；税费的所属月份填税款所属的月份（实缴口径按这个月份算）；'
        '内部转款填对方账户（只记一边就好；两边都记的话对方账户空着）。私户、员工个人微信替加油站收付的钱也记在这里，'
        '个人自己的收支选「个人使用」「个人存入」记在这个人的往来上。余额＝这个账户的期初＋到这一行为止的收入－支出。',
        {'date': 11, 'acct': 13, 'cat': 12, 'party': 16, 'memo': 30, 'inc': 12, 'out': 12, 'fee': 9, 'belong': 11, 'peer': 13, 'months': 8,
         'vno': 9, 'note': 18, 'bal': 13, 'type': 8, 'ym': 7, 'bym': 7, 'tip': 36},
        'C4', TAB_BLUE, note_h=78, hdr_h=44,
        fmts={'date': DATE, 'inc': MONEY, 'out': MONEY, 'fee': MONEY, 'belong': DATE, 'months': INT})
    R = lambda k, rr=None: f'${c[k]}${R0}:${c[k]}{rr}' if rr else f'${c[k]}${R0}:${c[k]}${ZJ1}'
    for r in range(R0, ZJ1 + 1):
        x = lambda k: f'{c[k]}{r}'
        t = x('type')
        amt_net = f'(N({x("out")})-N({x("inc")}))'
        f = {
            'acct_i': '=' + idx(x('acct'), '账户'),
            'cat_i': '=' + idx(x('cat'), '类别'),
            'party_i': '=' + idx(x('party'), '往来'),
            'peer_i': '=' + idx(x('peer'), '账户'),
            'type': f'=IF({x("cat_i")}=0,"",INDEX(类别类型,{x("cat_i")})&"")',
            'item': f'=IF({x("cat_i")}=0,"",INDEX(类别项目,{x("cat_i")})&"")',
            'tax': f'=IF({x("cat_i")}=0,"",INDEX(类别税种,{x("cat_i")})&"")',
            'cf': f'=IF({x("cat_i")}=0,"其他",INDEX(类别现金流,{x("cat_i")})&"")',
            'pkind': f'=IF({x("party_i")}=0,0,N(INDEX(往来类型序,{x("party_i")})))',
            'ym': '=' + ymf(x('date')),
            'bym': f'=IF(ISNUMBER({x("belong")}),{ymf(x("belong"))},{x("ym")})',
            'bday': f'=IF(ISNUMBER({x("belong")}),INT({x("belong")}),IF(ISNUMBER({x("date")}),INT({x("date")}),0))',
            'ok': f'=IF(AND(ISNUMBER({x("date")}),{x("ym")}>=开账月,{x("acct_i")}>0,OR(N({x("inc")})<>0,N({x("out")})<>0)),1,0)',
            'am': (f'=IF(AND({x("ok")}=1,OR({t}="费用",{t}="资产购置")),MAX(1,ROUND(IF(ISNUMBER({x("months")}),{x("months")},'
                   f'N(INDEX(类别摊销,{x("cat_i")}))),0)),0)'),
            's': f'=IF({x("am")}>0,MAX(开账序,{mseq(x("bym"))}),0)',
            'e': f'=IF({x("am")}>0,{x("s")}+{x("am")}-1,0)',
            'mon': f'=IF({x("am")}>0,ROUND({amt_net}/{x("am")},2),0)',
            'tail': f'=IF({x("am")}>0,{amt_net}-{x("am")}*{x("mon")},0)',
            'pend': (f'=IF({x("ok")}=0,0,IF(OR({x("cat_i")}=0,{t}="",AND(COUNTIF({arr(NEED_PARTY)},{t})>0,{x("party_i")}=0)),'
                     f'{amt_net},0))'),
            'bal': (f'=IF(OR({x("acct_i")}=0,{x("ok")}=0),"",INDEX(账户期初,{x("acct_i")})'
                    f'+SUMIFS({R("inc", r)},{R("acct_i", r)},{x("acct_i")},{R("ok", r)},1)'
                    f'-SUMIFS({R("out", r)},{R("acct_i", r)},{x("acct_i")},{R("ok", r)},1)'
                    f'+SUMIFS({R("out", r)},{R("peer_i", r)},{x("acct_i")},{R("type", r)},"内部转款",{R("ok", r)},1)'
                    f'-SUMIFS({R("inc", r)},{R("peer_i", r)},{x("acct_i")},{R("type", r)},"内部转款",{R("ok", r)},1))'),
        }
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({x("date")}))', '日期要填'),
            (f'{x("ym")}<开账月', '日期在开账日前（不算；开账前的放到期初）'),
            (f'{x("acct")}=""', '账户要选'),
            (f'{x("acct_i")}=0', '账户不在基础资料的资金账户'),
            (f'AND(N({x("inc")})<>0,N({x("out")})<>0)', '收入、支出只填一边'),
            (f'AND({x("inc")}="",{x("out")}="")', '收入或支出要填'),
            (f'{x("cat")}=""', '收支类别没选（这笔钱先算待查）'),
            (f'{x("cat_i")}=0', '收支类别不在收支类别表（先算待查）'),
            (f'{t}=""', '这个类别的类型没选（先算待查）'),
            (f'AND(COUNTIF({arr(NEED_PARTY)},{t})>0,{x("party")}="")', '往来单位要选（收款、付款、往来；先算待查）'),
            (f'AND(COUNTIF({arr(NEED_PARTY)},{t})>0,{x("party_i")}=0)', '往来单位不在往来单位表（先算待查）'),
            (f'AND({t}="内部转款",{x("peer")}<>"",{x("peer_i")}=0)', '对方账户不在资金账户表'),
            (f'AND({t}="内部转款",{x("peer_i")}>0,{x("peer_i")}={x("acct_i")})', '对方账户跟账户是同一个'),
            (f'AND({x("party")}<>"",{x("party_i")}=0)', '注意：往来单位不在往来单位表'),
            (f'AND(N({x("fee")})<>0,{t}<>"营业款")', '注意：手续费只用在营业款（别的手续费记「银行手续费」）'),
            (f'AND({t}="营业款",N({x("out")})<>0)', '注意：营业款填在支出（退给客户的钱，或者冲掉算了两次的营业款）'),
            (f'AND({t}="发工资",{x("party")}="")', '注意：发工资没选员工（工资汇总分不到人）'),
            (f'AND({t}="发工资",{x("party_i")}>0,{x("pkind")}<>{WL_KINDS.index("员工") + 1})', '注意：发工资的往来单位类型不是员工'),
            (f'AND({x("ok")}=1,INDEX(账户类型,MAX(1,{x("acct_i")}))<>"个人代收",N({x("bal")})<-0.005)', '注意：账户余额是负数（漏记收入，或者账户选错）'),
            (f'AND({t}="费用",{x("bym")}<开账月)', '注意：所属月份在开账前，费用算在开账那个月'),
            (f'AND({t}="税费",{x("bym")}<开账月)', '（所属月份在开账前：冲开账时欠的税费）'),
            (f'AND({t}="内部转款",{x("peer")}="")', '（单边登记：对方账户那一笔也要记）'),
        ], empty_if=f'AND({x("date")}="",{x("acct")}="",{x("inc")}="",{x("out")}="")')
        put(ws, r, c, f, ZJ_HIDDEN, {'bal': MONEY, 'ym': INT, 'bym': INT, 'type': None, 'item': None, 'tax': None, 'cf': None,
                                    'mon': MONEY, 'tail': MONEY, 'pend': MONEY})
    dv(ws, '=L_账户', f'{c["acct"]}{R0}:{c["acct"]}{ZJ1}')
    dv(ws, '=L_类别', f'{c["cat"]}{R0}:{c["cat"]}{ZJ1}')
    dv(ws, '=L_往来', f'{c["party"]}{R0}:{c["party"]}{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'{c["peer"]}{R0}:{c["peer"]}{ZJ1}')
    finish(ws, c, ZJ_HIDDEN, c['tip'], ZJ1, last)


# ===================================================================== 费用登记
def _fy(ws):
    c = FYc
    last = list_sheet(
        ws, FY_COLS, c, FY_INPUT, FY_HIDDEN, FY1, '费用登记（员工垫付的、欠着还没付的费用）',
        '已经从加油站的账户付了钱的费用直接记资金流水；这里记「先由员工垫付、开票后报销」的（出纳垫付的电费、劳保用品、赠品、培训住宿…）'
        '和欠着还没付的费用（例如应急预案的尾款）。往来单位选垫付的员工或欠钱的单位，费用按所属月份进利润表（电费按发票的月份），'
        '记欠这个人（单位）的钱；报销、付钱的时候在资金流水选「报销垫付款」「付欠费」同一个人（单位）冲掉。员工垫付买的商品（尿素、油桶）记在商品进出'
        '（进货，供应商选这个员工），不要记在这里。',
        {'date': 11, 'party': 14, 'cat': 12, 'memo': 30, 'amt': 11, 'belong': 11, 'months': 8, 'inv': 7, 'paid': 11, 'note': 18, 'bym': 7,
         'type': 8, 'tip': 36},
        'C4', TAB_BLUE, note_h=64, hdr_h=40, fmts={'date': DATE, 'amt': MONEY, 'belong': DATE, 'months': INT, 'paid': DATE})
    for r in range(R0, FY1 + 1):
        x = lambda k: f'{c[k]}{r}'
        t = x('type')
        f = {
            'party_i': '=' + idx(x('party'), '往来'),
            'cat_i': '=' + idx(x('cat'), '类别'),
            'type': f'=IF({x("cat_i")}=0,"",INDEX(类别类型,{x("cat_i")})&"")',
            'item': f'=IF({x("cat_i")}=0,"",INDEX(类别项目,{x("cat_i")})&"")',
            'ym': '=' + ymf(x('date')),
            'bym': f'=IF(ISNUMBER({x("belong")}),{ymf(x("belong"))},{x("ym")})',
            'ok': f'=IF(AND(ISNUMBER({x("date")}),{x("ym")}>=开账月,COUNTIF({arr(FY_TYPES)},{t})>0,N({x("amt")})<>0),1,0)',
            'am': (f'=IF(AND({x("ok")}=1,OR({t}="费用",{t}="资产购置")),MAX(1,ROUND(IF(ISNUMBER({x("months")}),{x("months")},'
                   f'N(INDEX(类别摊销,{x("cat_i")}))),0)),0)'),
            's': f'=IF({x("am")}>0,MAX(开账序,{mseq(x("bym"))}),0)',
            'e': f'=IF({x("am")}>0,{x("s")}+{x("am")}-1,0)',
            'mon': f'=IF({x("am")}>0,ROUND(N({x("amt")})/{x("am")},2),0)',
            'tail': f'=IF({x("am")}>0,N({x("amt")})-{x("am")}*{x("mon")},0)',
        }
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({x("date")}))', '日期要填'),
            (f'{x("ym")}<开账月', '日期在开账日前（不算；开账前的放到期初）'),
            (f'{x("cat")}=""', '收支类别要选'), (f'{x("cat_i")}=0', '收支类别不在收支类别表'),
            (f'COUNTIF({arr(FY_TYPES)},{t})=0', '这里只能选类型是 费用／资产购置／新站项目 的类别'),
            (f'N({x("amt")})=0', '金额要填'),
            (f'{x("party")}=""', '往来单位要选（垫付的人或欠谁的；先算待查）'),
            (f'{x("party_i")}=0', '往来单位不在往来单位表（先算待查）'),
            (f'AND({t}="费用",{x("bym")}<开账月)', '注意：所属月份在开账前，费用算在开账那个月'),
        ], empty_if=f'AND({x("date")}="",{x("party")}="",{x("cat")}="",{x("amt")}="")')
        put(ws, r, c, f, FY_HIDDEN, {'bym': INT, 'type': None, 'item': None, 'mon': MONEY, 'tail': MONEY})
    dv(ws, '=L_往来', f'{c["party"]}{R0}:{c["party"]}{FY1}', warn=True)
    dv(ws, '=L_类别', f'{c["cat"]}{R0}:{c["cat"]}{FY1}')
    dv(ws, '有票,无票', f'{c["inv"]}{R0}:{c["inv"]}{FY1}')
    finish(ws, c, FY_HIDDEN, c['tip'], FY1, last)


# ===================================================================== 其他调整
def _tz(ws):
    c = TZc
    last = list_sheet(
        ws, TZ_COLS, c, TZ_INPUT, TZ_HIDDEN, TZ1, '其他调整（营业款长短款、收不回来的挂账、不用付的欠款）',
        '营业款短款＝核对后确定少收了（记营业外支出，冲营收表的待核对营业款）；长款＝多收了（营业外收入）。挂账核销＝客户的挂账确定收不回来；'
        '应付核销＝欠的钱确定不用付了；其他应收／其他应付核销＝个人、其他单位的往来确定不收（不付）了。金额都填正数。',
        {'date': 11, 'type': 18, 'party': 18, 'amt': 12, 'memo': 30, 'note': 20, 'ym': 7, 'tip': 36},
        'C4', TAB_BLUE, note_h=44, hdr_h=36, fmts={'date': DATE, 'amt': MONEY})
    for r in range(R0, TZ1 + 1):
        x = lambda k: f'{c[k]}{r}'
        f = {'party_i': '=' + idx(x('party'), '往来'), 't_i': f'=IF({x("type")}="",0,IFERROR(MATCH({x("type")},{arr(TZ_TYPES)},0),0))',
             'ym': '=' + ymf(x('date')),
             'ok': f'=IF(AND(ISNUMBER({x("date")}),{x("ym")}>=开账月,{x("t_i")}>0,N({x("amt")})<>0,OR({x("t_i")}<=2,{x("party_i")}>0)),1,0)'}
        f['tip'] = codechain([(f'NOT(ISNUMBER({x("date")}))', '日期要填'),
            (f'{x("ym")}<开账月', '日期在开账日前（不算；开账前的放到期初）'), (f'{x("type")}=""', '类型要选'),
                              (f'{x("t_i")}=0', '类型不在清单里'), (f'N({x("amt")})=0', '金额要填'),
                              (f'AND({x("t_i")}>2,{x("party_i")}=0)', '往来单位要选（不在往来单位表的不算）'),
                              (f'N({x("amt")})<0', '注意：金额填正数')],
                             empty_if=f'AND({x("date")}="",{x("type")}="",{x("amt")}="")')
        put(ws, r, c, f, TZ_HIDDEN, {'ym': INT})
    dv(ws, ','.join(TZ_TYPES), f'{c["type"]}{R0}:{c["type"]}{TZ1}')
    dv(ws, '=L_往来', f'{c["party"]}{R0}:{c["party"]}{TZ1}', warn=True)
    finish(ws, c, TZ_HIDDEN, c['tip'], TZ1, last)


# ===================================================================== 税费申报
def _sb(ws):
    c = SBc
    last = list_sheet(
        ws, SB_COLS, c, SB_INPUT, SB_HIDDEN, SB1, '税费申报（每个月报完税填；空着的按估算）',
        '所属月份填那个月的任何一天（例如 2026-09-01）。税费测算：填了的格子用申报数，空着的估算——申报销售额空着：基础资料选「没填申报的月份按全部销售计税」'
        '＝是 的按全部销售（含税÷(1+税率)），否 的算 0；销项税额空着＝申报销售额×税率；进项税额空着＝这个月油品进货的专票进项税；应纳增值税空着＝'
        '销项－进项＋转出－上期留抵（不够抵的留到下个月）；附加税费空着＝应纳增值税×（城建＋教育＋地方教育＋其他附加）。'
        '基础资料的税金口径选「估算」时，利润表的增值税、附加税按这里算。',
        {'month': 11, 'sales': 14, 'out_tax': 12, 'in_tax': 12, 'xfer': 11, 'vat': 12, 'sur': 11, 'note': 24, 'ym': 7, 'tip': 30},
        'B4', TAB_BLUE, note_h=64, hdr_h=36,
        fmts={'month': 'yyyy-mm', 'sales': MONEY, 'out_tax': MONEY, 'in_tax': MONEY, 'xfer': MONEY, 'vat': MONEY, 'sur': MONEY})
    for r in range(R0, SB1 + 1):
        x = lambda k: f'{c[k]}{r}'
        f = {'ym': '=' + ymf(x('month')), 'ok': f'=IF({x("ym")}>0,1,0)'}
        for k, src in (('f_sales', 'sales'), ('f_out', 'out_tax'), ('f_in', 'in_tax'), ('f_vat', 'vat'), ('f_sur', 'sur')):
            f[k] = f'=IF(AND({x("ok")}=1,ISNUMBER({x(src)})),1,0)'
        f['tip'] = codechain([(f'NOT(ISNUMBER({x("month")}))', '所属月份要填'),
                              (f'COUNTIF(${c["ym"]}${R0}:${c["ym"]}${SB1},{x("ym")})>1', '同一个月填了两行（会加在一起）')],
                             empty_if=f'AND({x("month")}="",{x("sales")}="",{x("out_tax")}="",{x("in_tax")}="",{x("vat")}="")')
        put(ws, r, c, f, SB_HIDDEN, {'ym': INT})
    finish(ws, c, SB_HIDDEN, c['tip'], SB1, last)


if __name__ == '__main__':
    import sys
    wb = build_entry()
    wb.save(sys.argv[1] if len(sys.argv) > 1 else '/tmp/a080_entry.xlsx')
    print(len(MSGS), 'messages')
