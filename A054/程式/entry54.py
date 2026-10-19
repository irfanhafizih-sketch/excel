"""Build A054-1_录入本.xlsx (entry book) for 嘉禾矿业、三矿、六矿 (本位币先令 TZS)."""
import datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout54 import *
from presets54 import *


def q(sheet):
    return f"'{sheet}'!"


def arr(items):
    """inline array constant {"a","b"} for MATCH."""
    return '{' + ','.join(f'"{x}"' for x in items) + '}'


def chain(pairs, last='""'):
    """nested IF(cond1,msg1,IF(cond2,msg2,...,last)); a message starting with '=' is an expression, else a literal."""
    f = last
    for cond, msg in reversed(pairs):
        m = msg[1:] if msg.startswith('=') else f'"{msg}"'
        f = f'IF({cond},{m},{f})'
    return f


MSGS = ['']          # code 0 = no message; filled while building, written to the hidden 提示文字 sheet


def code(msg):
    if msg not in MSGS:
        MSGS.append(msg)
    return MSGS.index(msg)


def codechain(pairs, empty_if=None):
    """like chain() but the formula returns a short number and looks the text up in 提示 (keeps big sheets small)."""
    f = '0'
    for cond, msg in reversed(pairs):
        f = f'IF({cond},{code(msg)},{f})'
    look = f'INDEX(提示,1+{f})&""'
    return f'=IF({empty_if},"",{look})' if empty_if else '=' + look


def tip_rules(ws, colref, r0, r1):
    """red = something to fix; orange = 注意／reminders; gray text = informational (starts with （ or 重复)."""
    a = f'${colref}{r0}'
    cf_bad(ws, f'{colref}{r0}:{colref}{r1}',
           f'AND({a}<>"",LEFT({a},2)<>"注意",LEFT({a},1)<>"（",LEFT({a},2)<>"重复",LEFT({a},2)<>"还有")')
    cf_remind(ws, f'{colref}{r0}:{colref}{r1}', f'OR(LEFT({a},2)="注意",LEFT({a},2)="还有")')


WILD = 'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'
WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错）'


def IN_CO(ref):
    return f'ISNUMBER(MATCH({ref},公司,0))'


def RATE(ym, cur):
    """先令 per 1 unit of `cur` in month `ym` from 月度汇率 (0 when missing)."""
    return f'IFERROR(INDEX(汇率表,MATCH({ym},汇率月,0),MATCH({cur},{arr(CURS)},0)),0)'


def CT(x):
    """类型 of category x ("" when not found)."""
    return f'IFERROR(INDEX(类别类型,MATCH({x},类别,0))&"","")'


def MINE_U(mine, co):
    """矿区 used: the one filled in, else the company's only 矿区, else 公共."""
    return f'IF({mine}<>"",{mine},IF(COUNTIF(矿区公司,{co})=1,INDEX(矿区,MATCH({co},矿区公司,0))&"","公共"))'


def MINE_BAD(mine, co):
    return f'AND({mine}<>"",IFERROR(INDEX(矿区公司,MATCH({mine},矿区,0))&"","?")<>{co})'


MINE_MSG = '矿区不对（不在基础资料，或不是这家公司的）'


def YM(d):
    return f'IF(ISNUMBER({d}),YEAR({d})*100+MONTH({d}),"")'


def build_entry():
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC]); _lb(s[LB]); _wl(s[WL]); _qc(s[QC]); _hl(s[HL]); _zj(s[ZJ]); _wz(s[WZ]); _hj(s[HJ])
    _tp(s[TP]); _th(s[TH]); _gz(s[GZ]); _gd(s[GD]); _tz(s[TZ]); _pd(s[PD])
    m = wb.create_sheet(MSG)
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 80
    jc, lb, wl, qc, hl, tp = q(JC), q(LB), q(WL), q(QC), q(HL), q(TP)
    rng = lambda sh, c, r0, r1: f'{sh}${c}${r0}:${c}${r1}'
    names = {'公司': rng(jc, 'A', B0, CO1)}
    for k, c in (('矿区', 'name'), ('矿区公司', 'co'), ('矿区比例', 'ratio')):
        names[k] = rng(jc, MINEc[c], B0, MINE1)
    for k, c in (('账户', 'name'), ('账户币种', 'cur'), ('账户公司', 'owner'), ('账户期初', 'open'), ('账户期初先令', 'open_t')):
        names[k] = rng(jc, ACCc[c], B0, ACC1)
    for k, c in (('单位对照', 'name'), ('单位公司', 'co'), ('单位矿区', 'mine')):
        names[k] = rng(jc, MAPc[c], B0, MAP1)
    for k, c in (('关键词', 'kw'), ('关键词类别', 'cat'), ('关键词统计', 'stat'), ('关键词单位', 'unit'), ('关键词换算', 'factor')):
        names[k] = rng(jc, KWc[c], B0, KW1)
    for k, c in (('类别', 'name'), ('类别类型', 'type'), ('类别人员', 'who'), ('类别归属', 'sec_u')):
        names[k] = rng(lb, LBc[c], R0, LB1)
    for k, c in (('往来', 'name'), ('往来类型', 'kind'), ('往来公司', 'co')):
        names[k] = rng(wl, WLc[c], R0, WL1)
    names['往来对象'] = rng(wl, WLc['pick'], R0, PICK1)
    names['开账日期'] = f"{qc}${QC_DATE[0]}${QC_DATE[1:]}"
    names['发货公司'] = f"{qc}${QC_ISSUER[0]}${QC_ISSUER[1:]}"
    names['汇率月'] = rng(hl, HLc['ym'], H0, H1)
    names['汇率表'] = f"{hl}$B${H0}:${L(1 + len(CURS))}${H1}"
    for k, c in (('批次号', 'id'), ('批次公司', 'co'), ('批次客户', 'cust'), ('批次结算月', 'sym'), ('批次铜价', 'p_cu'),
                 ('批次金价', 'p_au'), ('批次银价', 'p_ag'), ('批次铜系数', 'k_cu'), ('批次金系数', 'k_au'), ('批次银系数', 'k_ag')):
        names[k] = rng(tp, TPc[c], R0, TP1)
    names['提示'] = f"{q(MSG)}$A$2:$A$400"

    def dyn(sh, c, r0, r1):
        return f'OFFSET({sh}${c}${r0},0,0,MAX(1,COUNTIF({sh}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({
        'L_公司': dyn(jc, 'A', B0, CO1),
        'L_矿区': dyn(jc, MINEc['name'], B0, MINE1),
        'L_账户': dyn(jc, ACCc['name'], B0, ACC1),
        'L_类别': dyn(lb, 'A', R0, LB1),
        'L_往来': dyn(wl, 'A', R0, WL1),
        'L_对象': dyn(wl, WLc['pick'], R0, PICK1),
        'L_批次': dyn(tp, 'A', R0, TP1),
    })
    for i, (key, *_r) in enumerate(WZ_POS):
        names['P_WZ_' + key.upper()] = f"{q(WZ)}${L(col(WZ_POS0) + i)}$3"
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 嘉禾矿业 · 三矿 · 六矿 财务内账 · 基础资料（录入本，本位币{BASE}）', JC_LAST)
    note(ws, '淡黄格手填、灰格自动。①公司：三家公司各自独立核算（以后新增公司往下加，中间别空行）。②矿区：每个矿区属于哪家公司；嘉禾的公共费用要按比例分到一、二矿区的，填「公共费用分摊比例」'
             '（报表本「矿区对比」用）。③资金账户：每个现金、银行账户一行；币种 TZS／USD／CNY／EUR／KES；所属公司＝这个账户是哪家公司的钱；期初余额填开账那天的原币余额，'
             '外币按开账那个月的汇率折先令（也可以填期初汇率）。④领用单位对照：进销存出库单的「客户名称／领用单位」对到公司、矿区。⑤物资归类：物资名称包含这几个字，就归到这个收支类别'
             '（例如炸药→爆破材料）；有「重点统计名称」的单独统计数量（炸药、雷管、导爆管、柴油…），换算＝1 个出库单位等于多少统计单位；上面的行优先。名称别随便改，新的往下面空行加。',
         JC_LAST, height=80)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 10, 'B': 30, 'C': 16, 'D': 2, 'E': 9, 'F': 8, 'G': 9, 'H': 22, 'I': 5, 'J': 16, 'K': 6, 'L': 8, 'M': 14,
                'N': 8, 'O': 30, 'P': 15, 'Q': 15, 'R': 15, 'S': 26, 'T': 2, 'U': 12, 'V': 8, 'W': 8, 'X': 18, 'Y': 2, 'Z': 10,
                'AA': 13, 'AB': 10, 'AC': 7, 'AD': 7, 'AE': 40})
    for c, t in (('A', '① 公司'), ('E', '② 矿区'), ('J', '③ 资金账户'), ('U', '④ 领用单位对照（进销存）'), ('Z', '⑤ 物资归类、重点物资')):
        section(ws, 3, t, c)
    # -- companies
    heads(ws, 4, 'A', ['公司', '说明', '问题提示'], height=32)
    for i, r in enumerate(range(B0, CO1 + 1)):
        c_ = COMPANIES[i] if i < len(COMPANIES) else (None, None)
        inp(ws, r, 'A', c_[0]); inp(ws, r, 'B', c_[1])
        auto(ws, r, 'C', '=' + chain([
            (f'A{r}=""', f'=IF(COUNTIF(A{r + 1}:$A${CO1},"?*")>0,"公司中间不要空行","")' if r < CO1 else ''),
            (WILD.format(x=f'A{r}'), WILD_MSG), (f'COUNTIF($A${B0}:$A${CO1},A{r})>1', '名称重复')]))
    tip_rules(ws, 'C', B0, CO1)
    # -- mines
    heads(ws, 4, 'E', ['矿区', '所属公司', '公共费用\n分摊比例', '说明'])
    head(ws, 4, 'I', '键', helper=True)
    for i, r in enumerate(range(B0, MINE1 + 1)):
        m = MINES[i] if i < len(MINES) else (None,) * 4
        inp(ws, r, 'E', m[0]); inp(ws, r, 'F', m[1]); inp(ws, r, 'G', m[2], '0%'); inp(ws, r, 'H', m[3])
        helper(ws, r, 'I', f'=IF(OR(E{r}="",F{r}=""),"",F{r}&"#"&COUNTIF($F${B0}:F{r},F{r}))')
    dv_list(ws, '=L_公司', f'F{B0}:F{MINE1}')
    # -- accounts
    a = ACCc
    heads(ws, 4, a['name'], ['账户名称', '币种', '所属公司', '期初余额\n(原币)', '期初汇率\n(外币可填)', '说明', '期初折先令',
                              '当前余额\n(原币)', '当前余额\n(账面先令)', '问题提示'])
    zj = lambda k: f"{q(ZJ)}${ZJc[k]}${R0}:${ZJc[k]}${ZJ1}"
    open_ym = 'YEAR(开账日期)*100+MONTH(开账日期)'
    for i, r in enumerate(range(B0, ACC1 + 1)):
        ac = ACCOUNTS[i] if i < len(ACCOUNTS) else (None,) * 6
        name, cur, owner, opening, orate, nt = ac
        J, K, Lo, M, N_ = (f'{a[k]}{r}' for k in ('name', 'cur', 'owner', 'open', 'orate'))
        inp(ws, r, a['name'], name); inp(ws, r, a['cur'], cur); inp(ws, r, a['owner'], owner)
        inp(ws, r, a['open'], opening, MONEY); inp(ws, r, a['orate'], orate, '#,##0.0000'); inp(ws, r, a['note'], nt)
        rate = f'IF({K}="TZS",1,IF(N({N_})>0,N({N_}),{RATE(open_ym, K)}))'
        auto(ws, r, a['open_t'], f'=IF({J}="","",ROUND(N({M})*{rate},2))', MONEY)
        auto(ws, r, a['bal'], f'=IF({J}="","",N({M})+SUMIFS({zj("inc")},{zj("acct")},{J})-SUMIFS({zj("out")},{zj("acct")},{J}))', MONEY)
        auto(ws, r, a['bal_t'], f'=IF({J}="","",N({a["open_t"]}{r})+SUMIFS({zj("tzs")},{zj("acct")},{J}))', MONEY)
        auto(ws, r, a['tip'], '=' + chain([
            (f'{J}=""', ''), (WILD.format(x=J), WILD_MSG), (f'COUNTIF(${a["name"]}${B0}:${a["name"]}${ACC1},{J})>1', '账户名称重复'),
            (f'ISNA(MATCH({K},{arr(ALL_CURS)},0))', '币种填 TZS、USD、CNY、EUR、KES'),
            (f'ISNA(MATCH({Lo},往来对象,0))', '所属公司要选公司（个人账户选往来单位里的人）'),
            (f'AND(N({M})<>0,{K}<>"TZS",N({a["open_t"]}{r})=0)', '缺期初汇率（填这一行，或月度汇率表开账那个月）'),
            (f'N({a["bal"]}{r})<0', '注意：余额是负数（期初没填或漏记收入）')]))
    dv_list(ws, ','.join(ALL_CURS), f'{a["cur"]}{B0}:{a["cur"]}{ACC1}')
    dv_list(ws, '=L_对象', f'{a["owner"]}{B0}:{a["owner"]}{ACC1}')
    tip_rules(ws, a['tip'], B0, ACC1)
    # -- 领用单位对照
    heads(ws, 4, 'U', ['进销存领用单位\n(客户名称)', '公司', '矿区\n(不填=公共)', '说明'])
    for i, r in enumerate(range(B0, MAP1 + 1)):
        u = UNIT_MAP[i] if i < len(UNIT_MAP) else (None,) * 4
        for c_, v in zip('UVWX', u):
            inp(ws, r, c_, v)
    dv_list(ws, '=L_公司', f'V{B0}:V{MAP1}'); dv_list(ws, '=L_矿区', f'W{B0}:W{MAP1}')
    # -- 物资归类
    heads(ws, 4, 'Z', ['名称包含', '归到收支类别', '重点统计名称\n(不填=不统计)', '统计单位', '换算\n(不填=1)', '说明'])
    for i, r in enumerate(range(B0, KW1 + 1)):
        k = KEYWORDS[i] if i < len(KEYWORDS) else (None,) * 6
        for c_, v in zip(('Z', 'AA', 'AB', 'AC', 'AD', 'AE'), k):
            inp(ws, r, c_, v)
        ws[f'AD{r}'].number_format = '0.####'
    dv_list(ws, '=L_类别', f'AA{B0}:AA{KW1}')


# ===================================================================== 收支类别
def _lb(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 收支类别（资金流水、调整登记、工资、物资都按这里归类；利润表按「利润表归属」分段）', 'M')
    note(ws, '每个类别一个「类型」，决定这笔钱怎么记（右边有说明）：收入、费用算利润；费用要选「利润表归属」（井下采矿、选厂选矿、人员生活、管理费用、出口销售、财务费用、税费、其他支出），'
             '利润表就按这个分段。「人员」填中国员工或外籍员工的，人员成本表分开统计（工资、伙食、生活费）。说明写「自动」的类别由系统自动算，资金流水一般不用选。'
             '名称别改（改了要连用过的地方一起改）；新类别往下面空行加。', 'M', height=56)
    ws.freeze_panes = 'B4'
    widths(ws, {'A': 16, 'B': 9, 'C': 12, 'D': 9, 'E': 44, 'F': 22, 'G': 10, 'H': 2, 'I': 9, 'J': 58, 'K': 2, 'L': 12, 'M': 58})
    heads(ws, 3, 'A', ['收支类别', '类型', '利润表归属', '人员', '说明', '问题提示'])
    head(ws, 3, 'G', '归属(用)', helper=True)
    secs = arr(SECTIONS)
    for i, r in enumerate(range(R0, LB1 + 1)):
        c_ = CATEGORIES[i] if i < len(CATEGORIES) else (None,) * 5
        for col_, v in zip('ABCDE', c_):
            inp(ws, r, col_, v if v != '' else None)
        helper(ws, r, 'G', f'=IF(A{r}="","",IF(B{r}="收入","收入",IF(B{r}="费用",IF(ISNUMBER(MATCH(C{r},{secs},0)),C{r},"其他支出"),"")))')
        auto(ws, r, 'F', '=' + chain([
            (f'A{r}=""', ''), (WILD.format(x=f'A{r}'), WILD_MSG), (f'COUNTIF($A${R0}:$A${LB1},A{r})>1', '名称重复'),
            (f'ISNA(MATCH(B{r},{arr(TYPE_NAMES)},0))', '类型用下拉选'),
            (f'AND(B{r}="费用",C{r}="")', '费用要选利润表归属（不选算其他支出）'),
            (f'AND(B{r}="费用",ISNA(MATCH(C{r},{secs},0)))', '利润表归属用下拉选'),
            (f'AND(B{r}="发工资",D{r}="")', '发工资要选人员（中国员工／外籍员工）'),
            (f'AND(D{r}<>"",ISNA(MATCH(D{r},{arr(WHO)},0)))', '人员选中国员工或外籍员工'),
            (f'AND(B{r}<>"费用",C{r}<>"")', '注意：只有费用要填利润表归属')]))
    dv_list(ws, ','.join(TYPE_NAMES), f'B{R0}:B{LB1}')
    dv_list(ws, ','.join(SECTIONS), f'C{R0}:C{LB1}')
    dv_list(ws, ','.join(WHO), f'D{R0}:D{LB1}')
    tip_rules(ws, 'F', R0, LB1)
    heads(ws, 3, 'I', ['类型', '怎么记'])
    for i, (n, t) in enumerate(TYPES):
        plain(ws, R0 + i, 'I', n); plain(ws, R0 + i, 'J', t, wrap=True)
    heads(ws, 3, 'L', ['利润表归属', '包括'])
    for i, n in enumerate(SECTIONS):
        plain(ws, R0 + i, 'L', n); plain(ws, R0 + i, 'M', SEC_DESC[n], wrap=True)


# ===================================================================== 往来单位
def _wl(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 往来单位（客户、供应商、股东、员工、其他个人和单位）', 'E')
    note(ws, '资金流水、调整登记、黄金、铜精矿的「往来单位」都从这里选。员工借支、报销的员工也要加在这里（类型选员工）。股东填「所属公司」＝投资哪家公司（几家都有就不填）。'
             '三家公司不用加（下拉里已经有）：公司之间的往来直接选公司名。名称里不要有 * ? ~。', 'E', height=44)
    ws.freeze_panes = 'B4'
    widths(ws, {'A': 22, 'B': 8, 'C': 9, 'D': 50, 'E': 30, 'F': 2, 'G': 16})
    heads(ws, 3, 'A', ['名称', '类型', '所属公司\n(股东填)', '备注', '问题提示'])
    head(ws, 3, WLc['pick'], '下拉用(公司＋往来单位)', helper=True)
    for i, r in enumerate(range(R0, WL1 + 1)):
        p = PARTIES[i] if i < len(PARTIES) else (None,) * 4
        inp(ws, r, 'A', p[0], '@'); inp(ws, r, 'B', p[1]); inp(ws, r, 'C', p[2] or None); inp(ws, r, 'D', p[3])
        auto(ws, r, 'E', codechain([
            (f'A{r}=""', ''), (WILD.format(x=f'A{r}'), WILD_MSG), (f'COUNTIF($A${R0}:$A${WL1},A{r})>1', '名称重复'),
            (f'{IN_CO(f"A{r}")}', '跟公司同名（公司不用加在这里，下拉里已经有）'),
            (f'ISNA(MATCH(B{r},{arr(PARTY_KINDS)},0))', '类型用下拉选'),
            (f'AND(C{r}<>"",NOT({IN_CO(f"C{r}")}))', '所属公司要选公司表里的')]))
    ncos = 'COUNTIF(公司,"?*")'
    for r in range(R0, PICK1 + 1):
        k = r - R0 + 1
        helper(ws, r, WLc['pick'], f'=IF({k}<={ncos},INDEX(公司,{k})&"",IFERROR(INDEX(往来,{k}-{ncos})&"",""))')
    dv_list(ws, ','.join(PARTY_KINDS), f'B{R0}:B{WL1}')
    dv_list(ws, '=L_公司', f'C{R0}:C{WL1}')
    tip_rules(ws, 'E', R0, WL1)
    ws.auto_filter.ref = f'A3:E{WL1}'


# ===================================================================== 期初余额
def _qc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 期初余额和设置（开账那天以前留下来的余额，单位：{BASE}）', 'F')
    note(ws, '开账日期：从这天开始记资金流水、物资出库、销售。发货公司：物资仓库（进销存）是哪家公司的。下面填开账那天的余额（先令）：客户欠的「应收货款」（客户预付的填负数）、'
             '欠供应商的「应付货款」（预付给供应商的填负数）、员工借支和押金「其他应收」、「其他应付」、谁借给公司的「借入款」、股东已经投入的「股东投入」、还没发的工资、'
             '物资库存、没卖掉的铜精矿黄金（未售产品）、在建工程。资金账户的期初在基础资料填，固定资产在固定资产表填。期初未分配利润＝资产－负债－股东投入，自动算。', 'F', height=66)
    widths(ws, {'A': 10, 'B': 18, 'C': 18, 'D': 16, 'E': 40, 'F': 34})
    plain(ws, 3, 'A', '开账日期'); inp(ws, 3, 'C', OPEN_DATE, DATE)
    plain(ws, 3, 'D', '← 开始记账那天')
    plain(ws, 4, 'A', '发货公司'); inp(ws, 4, 'C', ISSUER)
    plain(ws, 4, 'D', '← 物资仓库（进销存）是哪家公司的；物资出库表的出库都算这家公司发出的')
    dv_list(ws, '=L_公司', 'C4')
    heads(ws, 6, 'A', ['公司', '项目', '往来单位', '金额（先令）', '说明', '问题提示'])
    for r in range(Q0, Q1 + 1):
        inp(ws, r, 'A'); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D', None, MONEY); inp(ws, r, 'E')
        auto(ws, r, 'F', codechain([
            (f'AND(A{r}="",B{r}="",C{r}="",N(D{r})=0)', ''), (f'NOT({IN_CO(f"A{r}")})', '公司要选公司表里的'),
            (f'ISNA(MATCH(B{r},{arr(OPEN_ITEMS)},0))', '项目用下拉选'),
            (f'AND(C{r}="",ISNUMBER(MATCH(B{r},{arr(OPEN_PARTY)},0)))', '缺往来单位'),
            (f'AND(C{r}<>"",ISNA(MATCH(C{r},往来对象,0)))', '往来单位不在往来单位表'),
            (f'AND(C{r}<>"",C{r}=A{r})', '往来单位不能是自己公司'),
            (f'N(D{r})=0', '缺金额'),
            (f'COUNTIFS($A${Q0}:$A${Q1},A{r},$B${Q0}:$B${Q1},B{r},$C${Q0}:$C${Q1},C{r})>1', '注意：同一家公司、同一个项目、同一个单位有两行（会加在一起）')]))
    dv_list(ws, '=L_公司', f'A{Q0}:A{Q1}'); dv_list(ws, ','.join(OPEN_ITEMS), f'B{Q0}:B{Q1}')
    dv_list(ws, '=L_对象', f'C{Q0}:C{Q1}')
    tip_rules(ws, 'F', Q0, Q1)
    ws.freeze_panes = 'A7'


# ===================================================================== 月度汇率
def _hl(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 月度汇率（1 单位外币＝多少{BASE}）', 'G')
    note(ws, '每个月填一次（月初或月末的汇率都行，前后一致就好）。外币账户的流水、黄金和铜精矿的美元金额、人民币的国内检测费都按这里折先令；某一笔有实际成交汇率的，在那一行自己填汇率。'
             '没填汇率的月份，那个月的外币金额会提示「缺汇率」。', 'G', height=44)
    heads(ws, 4, 'A', ['月份'] + [f'{c}' for c in CURS] + ['年月', '问题提示'])
    widths(ws, {'A': 10, 'B': 12, 'C': 12, 'D': 12, 'E': 12, 'F': 8, 'G': 20})
    d = datetime.date(OPEN_DATE.year, OPEN_DATE.month, 1)
    for i, r in enumerate(range(H0, H1 + 1)):
        y, m_ = divmod(d.month - 1 + i, 12)
        inp(ws, r, 'A', datetime.date(d.year + y, m_ + 1, 1), 'yyyy-mm')
        for j in range(len(CURS)):
            inp(ws, r, 2 + j, None, '#,##0.0000')
        helper(ws, r, 'F', '=' + YM(f'A{r}'), INT)
        auto(ws, r, 'G', '=' + chain([(f'AND(F{r}<>"",COUNTIF($F${H0}:$F${H1},F{r})>1)', '月份重复')]))
    tip_rules(ws, 'G', H0, H1)
    ws.freeze_panes = 'B5'


# ===================================================================== 资金流水
def journal_formulas(r):
    """formulas of the automatic columns of 资金流水 row r (dict key -> formula)."""
    c = {k: f'{v}{r}' for k, v in ZJc.items()}
    A, B, C, D, E, F, G, H, I = (c[k] for k in ('date', 'acct', 'inc', 'out', 'cat', 'co', 'mine', 'party', 'ref'))
    P, Q, Rr, S, T, U, V, W, AE = (c[k] for k in ('ym', 'cur', 'rate_used', 'tzs', 'cou', 'mineu', 'owner', 'type', 'brow'))
    f = {}
    f['ym'] = '=' + YM(A)
    f['cur'] = f'=IF({B}="","",IFERROR(INDEX(账户币种,MATCH({B},账户,0))&"","?"))'
    f['owner'] = f'=IF({B}="","",IFERROR(INDEX(账户公司,MATCH({B},账户,0))&"","?"))'
    f['rate_used'] = f'=IF({Q}="TZS",1,IF(N({c["rate"]})>0,N({c["rate"]}),{RATE(P, Q)}))'
    f['tzs'] = f'=ROUND((N({C})-N({D}))*{Rr},2)'
    f['type'] = f'=IF({E}="","",IFERROR(INDEX(类别类型,MATCH({E},类别,0))&"","?"))'
    f['cou'] = f'=IF(AND({W}<>"内部转账",{F}<>"",{IN_CO(F)}),{F},IF({V}="?","",{V}))'
    f['mineu'] = f'=IF({T}="","",{MINE_U(G, T)})'
    f['sec'] = f'=IF(OR({W}="收入",{W}="费用"),IFERROR(INDEX(类别归属,MATCH({E},类别,0))&"",""),"")'
    f['brow'] = f'=IF({I}="","",IFERROR(MATCH({I},批次号,0),""))'
    f['rym'] = (f'=IF(OR({P}="",AND({W}<>"收入",{W}<>"费用")),"",IF({AE}="",{P},'
                f'IF(INDEX(批次结算月,{AE})="",{UNSETTLED},MAX({P},INDEX(批次结算月,{AE})))))')
    f['pl'] = f'=IF({W}="收入",{S},IF({W}="费用",-{S},0))'
    f['debtor'] = f'=IF(OR({S}=0,{W}="内部转账",{V}="",{V}="?",{T}="",{V}={T}),"",IF({S}>0,{V},{T}))'
    f['creditor'] = f'=IF({c["debtor"]}="","",IF({S}>0,{T},{V}))'
    f['wamt'] = f'=IF({c["debtor"]}="",0,ABS({S}))'
    f['who'] = f'=IF({E}="","",IFERROR(INDEX(类别人员,MATCH({E},类别,0))&"",""))'
    acc_open = f'N(IFERROR(INDEX(账户期初,MATCH({B},账户,0)),0))'
    f['bal'] = (f'=IF({B}="","",{acc_open}+SUMIFS(${ZJc["inc"]}${R0}:{C},${ZJc["acct"]}${R0}:{B},{B})'
                f'-SUMIFS(${ZJc["out"]}${R0}:{D},${ZJc["acct"]}${R0}:{B},{B}))')
    has = f'OR({A}<>"",{B}<>"",N({C})<>0,N({D})<>0,{E}<>"")'
    rules = [
        (f'NOT(ISNUMBER({A}))', '日期没填或不是日期'),
        (f'{B}=""', '缺账户'), (f'{V}="?"', '账户不在基础资料'),
        (f'AND(N({C})<>0,N({D})<>0)', '收入、支出只填一边'), (f'OR(N({C})<0,N({D})<0)', '金额填正数（退款记在另一边）'),
        (f'N({C})+N({D})=0', '缺金额'),
        (f'{E}=""', '缺收支类别'), (f'{W}="?"', '收支类别不在收支类别表'),
        (f'AND({F}<>"",NOT({IN_CO(F)}))', '所属公司要选公司表里的（现在按账户的公司算）'),
        (f'{T}=""', '缺所属公司（这个账户在基础资料没填所属公司）'),
        (f'NOT({IN_CO(T)})', '个人的账户要填所属公司（替哪家公司收付）'),
        (f'AND({W}="内部转账",{F}<>"",{F}<>{V})', '内部转账只用在同一家公司的账户之间；公司之间转钱请用「公司间往来」'),
        (f'{Rr}=0', '缺汇率：月度汇率表填这个月的汇率（或这一行填汇率）'),
        (MINE_BAD(G, T), MINE_MSG),
        (f'AND({H}="",ISNUMBER(MATCH({W},{arr(PARTY_TYPES_NEEDED)},0)))', '缺往来单位（这个类别要填客户、供应商、股东或人员）'),
        (f'AND({H}<>"",ISNA(MATCH({H},往来对象,0)))', '往来单位不在往来单位表（新的先去往来单位表加）'),
        (f'AND({H}<>"",{H}={T})', '往来单位不能是自己公司'),
        (f'AND(N({C})>0,ISNUMBER(MATCH({W},{arr(ONLY_OUT)},0)))', '这个类别应该记在支出'),
        (f'AND(N({D})>0,ISNUMBER(MATCH({W},{arr(ONLY_IN)},0)))', '这个类别应该记在收入'),
        (f'AND({W}="收货款",{AE}<>"",{H}<>"",IFERROR(INDEX(批次客户,{AE})&"","")<>{H})', '注意：客户跟这个批次的客户不一样'),
        (f'AND({AE}<>"",IFERROR(INDEX(批次公司,{AE})&"","")<>{T})', '注意：这个批次是别的公司的'),
        (f'AND({W}="物资入库",{T}<>发货公司)', '注意：物资采购入库是仓库公司用的；三矿、六矿自己买的物资直接选费用类别'),
        (f'AND({E}="小费（待核查）",OR({c["memo"]}="",{c["note"]}=""))', '注意：小费要写清楚给谁、做什么（摘要），凭证、审批写在备注'),
        (f'AND({W}="费用",N({C})>0)', '注意：费用记在收入那边＝退款冲减费用（对的话不用管）'),
        (f'AND({W}="收入",N({D})>0)', '注意：收入记在支出那边＝退款冲减收入（对的话不用管）'),
        (f'AND({W}="内部转账",{H}<>"")', '注意：内部转账不用填往来单位'),
        (f'AND(OR({W}="收入",{W}="费用"),{AE}<>"",{c["rym"]}={UNSETTLED})', '（批次还没结算：这笔等批次结算那个月才算进利润）'),
        (f'AND({W}="往来",{IN_CO(H)})', '（公司之间的往来：对方公司也要记一行，报表本「往来」会核对两边）'),
        (f'AND({c["debtor"]}<>"",{W}<>"往来")', '（账户是别的公司的：自动记成两家公司之间的往来）'),
    ]
    f['tip'] = codechain(rules, f'NOT({has})')
    return f


ZJ_HEADS = {'date': '日期', 'acct': '资金账户', 'inc': '收入', 'out': '支出', 'cat': '收支类别', 'co': '所属公司\n(不填=账户的)',
            'mine': '矿区\n(不填=公共)', 'party': '往来单位/人员', 'ref': '批次/单号', 'memo': '摘要', 'handler': '经办人/报销人',
            'rate': '汇率\n(外币可填)', 'note': '备注', 'bal': '账户余额\n(原币)', 'tip': '问题提示', 'ym': '年月', 'cur': '币种',
            'rate_used': '汇率(用)', 'tzs': '折先令\n(收+支-)', 'cou': '公司(用)', 'mineu': '矿区(用)', 'owner': '账户公司',
            'type': '类型', 'sec': '利润表归属', 'rym': '计入利润月', 'debtor': '往来:欠钱方', 'creditor': '往来:被欠方',
            'wamt': '往来金额', 'pl': '利润金额', 'who': '人员', 'brow': '批次行'}
ZJ_FMT = {'bal': MONEY, 'ym': INT, 'rate_used': '#,##0.0000', 'tzs': MONEY, 'rym': INT, 'wamt': MONEY, 'pl': MONEY, 'brow': INT}


def _zj(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'{CO} 资金流水（三家公司、所有账户混合录入；本位币{BASE}）', ZJ_LAST)
    ws.merge_cells(f'F2:{ZJ_LAST}2')
    c = ws['F2']
    c.value = ('一行一笔，按日期往下记，收入、支出只填一边。必填：日期、资金账户、金额、收支类别。所属公司不填＝账户的公司；矿区不填＝公共（三矿、六矿只有一个矿区，自动填）。'
               '收支类别决定怎么记账（「收支类别」表右边有说明）：费用、收入算利润；收货款、付货款冲客户、供应商的账；员工借支和还款、押金、公司之间借钱选往来类；股东投资款选股东投入；'
               '借钱选借入款；季度发的工资选发工资（工资先在「工资登记」按月记）。外币账户按「月度汇率」自动折先令（有实际成交汇率的填 L 列）。嘉禾的账户替三矿付钱：账户选嘉禾的、'
               '所属公司选三矿，自动记三矿欠嘉禾。铜精矿每批的预付款、化验费、税费，「批次/单号」填批次号。灰色列自动；用表头筛选可以按公司、矿区、月份、账户、类别、人员查，左边是筛选后的合计。')
    c.font, c.fill, c.alignment = F_NOTE, FILL_NOTE, A_WRAP
    ws.row_dimensions[2].height = 80
    plain(ws, 2, 'A', '筛选后合计'); plain(ws, 2, 'B')
    auto(ws, 2, 'C', f'=SUBTOTAL(9,C{R0}:C{ZJ1})', MONEY)
    auto(ws, 2, 'D', f'=SUBTOTAL(9,D{R0}:D{ZJ1})', MONEY)
    auto(ws, 2, 'E', f'=SUBTOTAL(3,A{R0}:A{ZJ1})&" 笔"')
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 14, 'C': 13, 'D': 13, 'E': 14, 'F': 9, 'G': 8, 'H': 12, 'I': 11, 'J': 30, 'K': 10, 'L': 9,
                'M': 16, 'N': 14, 'O': 30, 'P': 8, 'Q': 6, 'R': 9, 'S': 14, 'T': 7, 'U': 8, 'V': 7, 'W': 8, 'X': 9, 'Y': 9,
                'Z': 8, 'AA': 8, 'AB': 11, 'AC': 12, 'AD': 8, 'AE': 6})
    keys = list(ZJc)
    for k in keys:
        head(ws, 3, ZJc[k], ZJ_HEADS[k])
    ws.row_dimensions[3].height = 40
    inputs = keys[:keys.index('note') + 1]
    for r in range(R0, ZJ1 + 1):
        for k in inputs:
            fmt = DATE if k == 'date' else MONEY if k in ('inc', 'out') else '#,##0.0000' if k == 'rate' else None
            inp(ws, r, ZJc[k], None, fmt)
        for k, f in journal_formulas(r).items():
            auto(ws, r, ZJc[k], f, ZJ_FMT.get(k))
    ws.auto_filter.ref = f'A3:{ZJ_LAST}{ZJ1}'
    for k, dv in (('acct', 'L_账户'), ('cat', 'L_类别'), ('co', 'L_公司'), ('mine', 'L_矿区'), ('party', 'L_对象')):
        dv_list(ws, '=' + dv, f'{ZJc[k]}{R0}:{ZJc[k]}{ZJ1}')
    tip_rules(ws, ZJc['tip'], R0, ZJ1)


# ===================================================================== 物资出库
def _v(key, r):
    return f'INDEX($A{r}:$P{r},P_WZ_{key.upper()})'


def _wz(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    c = WZc
    title(ws, f'{CO} 物资出库（嘉禾仓库发出去的物资：进销存出库单或《3矿物资》《6矿物资》整张粘贴）', 'T')
    note(ws, '把进销存导出的出库明细（或《3矿物资》《6矿物资》）整张复制，粘到下面第一个空行的 A 列：标题、表头、合计行一起粘也没关系，会自动跳过（只算日期是日期的行）。'
             '同一张出库单重复粘贴不会重复算（按日期＋出库凭证号＋编码或名称＋数量＋领用单位判断，第一次粘贴的算）；每次粘贴在 Q 列第一行写个批次（例如 9月）更保险。'
             '领用单位按基础资料「领用单位对照」对到公司、矿区：嘉禾自己领的＝自用（算嘉禾的成本），三矿、六矿领的默认＝销售（嘉禾记物资销售收入和应收，三矿、六矿记成本和应付嘉禾）；'
             '只是暂借、以后还实物的在 R 列选「暂借」，还回来的选「归还」。S 列归类不填就按物资名称自动归类（炸药→爆破材料、柴油→油料…）；T 列成本单价：卖给三矿六矿有加价的填进价，不填＝按出库单价。',
         'T', height=80)
    for i in range(16):
        ws.column_dimensions[L(i + 1)].width = 10
    widths(ws, {'A': 11, 'B': 9, 'C': 10, 'D': 18, 'H': 12})
    for i in range(16):
        h = WZ_HEADERS[i] if i < len(WZ_HEADERS) else None
        inp(ws, 3, i + 1, h)
    ws.row_dimensions[3].height = 36
    head(ws, 3, c['batch'], '批次\n(可不填)')
    head(ws, 3, c['nature'], '性质\n(不填自动)')
    head(ws, 3, c['cat'], '归类\n(不填自动)')
    head(ws, 3, c['cost_price'], '成本单价\n(加价才填)')
    for i, (key, label, alias, default) in enumerate(WZ_POS):
        cc = L(col(WZ_POS0) + i)
        expr = str(default)
        for nm in reversed(alias):
            expr = f'IFERROR(MATCH("{nm}",$A$3:$P$3,0),{expr})'
        head(ws, 2, cc, f'{label}列', helper=True)
        helper(ws, 3, cc, f'={expr}', INT)
        ws.column_dimensions[cc].width = 6
    heads(ws, 3, c['date'], ['日期', '公司', '矿区', '性质(用)', '归类(用)', '金额', '成本', '年月', '计入', '重点物资', '统计数量',
                             '问题提示'], height=36)
    for k, t in (('key', '键'), ('first', '首次行'), ('person', '经手人'), ('block', '块号'), ('qty', '数量'), ('name', '名称'),
                 ('sec', '利润表归属'), ('use_amt', '领用成本'), ('unit', '单位'), ('kwrow', '归类行'), ('cattype', '归类类型'),
                 ('craw', '归类(原)'), ('pseq', '人员序')):
        head(ws, 3, c[k], t, helper=True)
    widths(ws, {c['batch']: 8, c['nature']: 7, c['cat']: 12, c['cost_price']: 9, c['date']: 11, c['co']: 6, c['mine']: 7,
                c['nature_u']: 6, c['cat_u']: 12, c['amount']: 12, c['cost']: 12, c['ym']: 7, c['counted']: 5, c['stat']: 7,
                c['sqty']: 9, c['tip']: 34, c['key']: 12, c['first']: 6, c['person']: 8, c['block']: 5, c['qty']: 8,
                c['name']: 14, c['sec']: 8, c['use_amt']: 11, c['unit']: 5, c['kwrow']: 5, c['cattype']: 6, c['craw']: 10, c['pseq']: 5})
    ws.merge_cells(f'{c["date"]}1:{c["tip"]}1')
    st = ws[f'{c["date"]}1']
    kr, nr, ar = (f'${c[k]}${R0}:${c[k]}${WZ1}' for k in ('key', 'counted', 'amount'))
    st.value = (f'="明细 "&COUNTIF({kr},"?*")&" 行，计入 "&SUM({nr})&" 行，金额 "&TEXT(SUMIFS({ar},{nr},1),"#,##0.00")'
                f'&"；重复不计 "&(COUNTIF({kr},"?*")-SUM({nr}))&" 行"')
    st.font, st.fill, st.alignment = F_TOTAL, FILL_TOTAL, A_VC
    rr = lambda k: f'${c[k]}${R0}:${c[k]}${WZ1}'
    for r in range(R0, WZ1 + 1):
        x = {k: f'{v}{r}' for k, v in c.items()}
        for k in ('batch', 'nature', 'cat'):
            inp(ws, r, c[k])
        inp(ws, r, c['cost_price'], None, MONEY)
        U, V, W, X, Y, AK, AL, AP = (x[k] for k in ('date', 'co', 'mine', 'nature_u', 'cat_u', 'qty', 'name', 'kwrow'))
        unit_to = f'TRIM({_v("unit_to", r)}&"")'
        p = r - 1
        helper(ws, r, c['block'], f'=N({c["block"]}{p})+IF(OR(AND(${c["batch"]}{r}<>"",${c["batch"]}{r}<>${c["batch"]}{p}),'
                                  f'COUNTIF($A{r}:$P{r},"合计")>0,COUNTIF($A{r}:$P{r},"合计?")>0),1,0)')
        auto(ws, r, c['date'], f'=IF(ISNUMBER({_v("date", r)}),INT({_v("date", r)}),"")', DATE)
        helper(ws, r, c['name'], f'=IF({U}="","",TRIM({_v("name", r)}&""))')
        helper(ws, r, c['qty'], f'=IF({U}="",0,N({_v("qty", r)}))', QTY)
        helper(ws, r, c['unit'], f'=IF({U}="","",TRIM({_v("unit", r)}&""))')
        helper(ws, r, c['person'], f'=IF({U}="","",TRIM({_v("person", r)}&""))')
        auto(ws, r, c['co'], f'=IF({U}="","",IFERROR(INDEX(单位公司,MATCH({unit_to},单位对照,0))&"","?"))')
        m0 = f'IFERROR(INDEX(单位矿区,MATCH({unit_to},单位对照,0))&"","")'
        auto(ws, r, c['mine'], f'=IF(OR({U}="",{V}="?"),"",{MINE_U(m0, V)})')
        auto(ws, r, c['amount'], f'=IF({U}="",0,IF(N({_v("amount", r)})<>0,N({_v("amount", r)}),ROUND({AK}*N({_v("price", r)}),2)))', MONEY)
        auto(ws, r, c['cost'], f'=IF({U}="",0,IF(N({x["cost_price"]})>0,ROUND({AK}*N({x["cost_price"]}),2),{x["amount"]}))', MONEY)
        auto(ws, r, c['nature_u'], f'=IF(OR({U}="",{V}="?",{V}=""),"",IF({V}=发货公司,"自用",IF(OR({x["nature"]}="暂借",{x["nature"]}="归还"),{x["nature"]},"销售")))')
        helper(ws, r, c['kwrow'], f'=IF({AL}="",0,1000-{B0 - 1}-SUMPRODUCT(MAX(ISNUMBER(SEARCH(关键词,{AL}))*(关键词<>"")*(1000-ROW(关键词)))))', INT)
        # kwrow = 1000-(B0-1) when nothing matched -> treat values above the table as 0
        helper(ws, r, c['craw'], f'=IF({U}="","",IF(ISNUMBER(MATCH({x["cat"]},类别,0)),{x["cat"]},'
                                 f'IF(AND({AP}>=1,{AP}<={KW1 - B0 + 1}),INDEX(关键词类别,{AP})&"","")))')
        cr = x['craw']
        auto(ws, r, c['cat_u'], f'=IF({U}="","",IF(OR({CT(cr)}="费用",{CT(cr)}="资产"),{cr},"{CAT_DEFAULT_MAT}"))')
        helper(ws, r, c['cattype'], f'=IF({Y}="","",{CT(Y)})')
        helper(ws, r, c['sec'], f'=IF({Y}="","",IFERROR(INDEX(类别归属,MATCH({Y},类别,0))&"",""))')
        auto(ws, r, c['stat'], f'=IF(OR({U}="",{AP}<1,{AP}>{KW1 - B0 + 1}),"",INDEX(关键词统计,{AP})&"")')
        fac = f'N(INDEX(关键词换算,{AP}))'
        u = x['unit']
        lead = '1'
        for n in (1, 2, 3, 4):          # 出库单位 like 200升 / 25公斤: the leading number is how many 统计单位 one 出库单位 holds
            lead = f'IF(ISNUMBER(-LEFT({u},{n})),-(-LEFT({u},{n})),{lead})'
        auto(ws, r, c['sqty'], f'=IF({x["stat"]}="",0,{AK}*IF({fac}=0,1,{fac})*{lead})', QTY)
        auto(ws, r, c['ym'], f'=IF({U}="","",YEAR({U})*100+MONTH({U}))', INT)
        code_ = f'TRIM({_v("code", r)}&"")'
        helper(ws, r, c['key'], f'=IF({U}="","",{U}&"|"&TRIM({_v("voucher", r)}&"")&"|"&IF({code_}<>"",{code_},{AL})&"|"&{AK}&"|"&{unit_to})')
        helper(ws, r, c['first'], f'=IF({x["key"]}="","",MATCH({x["key"]},{rr("key")},0))', INT)
        auto(ws, r, c['counted'], f'=IF(OR({x["key"]}="",{V}="?",{V}=""),0,IF(INDEX({rr("block")},{x["first"]})={x["block"]},1,0))', INT)
        helper(ws, r, c['use_amt'], f'=IF({x["counted"]}=0,0,IF({X}="自用",{x["cost"]},IF({X}="销售",{x["amount"]},0)))', MONEY)
        pc, sc = c['person'], c['stat']
        helper(ws, r, c['pseq'], f'=IF({x["stat"]}="","",IF({x["person"]}="","",IF(COUNTIFS(${pc}${R0}:{pc}{r},{pc}{r},${sc}${R0}:{sc}{r},"?*")=1,'
                                 f'MAX(${c["pseq"]}${R0 - 1}:{c["pseq"]}{r - 1})+1,"")))', INT)
        nat = x['nature']
        auto(ws, r, c['tip'], codechain([
            (f'{V}="?"', '领用单位对不上公司：在基础资料「领用单位对照」加一行'),
            (f'{x["counted"]}=0', '重复：前面已经导入过同一张出库单的这一行，不重复算'),
            (f'{AK}=0', '数量是 0 或不是数字'), (f'{x["amount"]}=0', '金额是 0（没有单价也没有金额）'),
            (f'AND({nat}<>"",ISNA(MATCH({nat},{arr(WZ_NATURES)},0)))', '性质用下拉选'),
            (f'AND({x["cat"]}<>"",ISNA(MATCH({x["cat"]},类别,0)))', '归类不在收支类别表（现在按自动归类算）'),
            (f'AND({x["cat"]}<>"",{CT(x["cat"])}<>"费用",{CT(x["cat"])}<>"资产")', '归类要选费用类或在建工程（现在按自动归类算）'),
            (f'AND({V}=发货公司,{nat}<>"",{nat}<>"自用")', '仓库公司自己领的只能是自用（销售、暂借是给别的公司的）'),
            (f'AND({V}<>发货公司,{nat}="自用")', '别的公司领的不能选自用（现在按销售算）')],
            f'{U}=""'))
    for k, dv in (('nature', ','.join(WZ_NATURES)), ('cat', '=L_类别')):
        dv_list(ws, dv, f'{c[k]}{R0}:{c[k]}{WZ1}')
    tip_rules(ws, c['tip'], R0, WZ1)
    ws.freeze_panes = 'A4'
    ws.auto_filter.ref = f'A3:{c["pseq"]}{WZ1}'


# ===================================================================== 黄金销售
def _hj(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    c = HJc
    title(ws, f'{CO} 黄金销售登记（卖出就算收入）', c['fees'])
    note(ws, '一次销售一行：重量按克，单价是每克的价格（币种不填＝美元），金额不填＝重量×单价，自动按当月汇率折先令。单号一定要填，收款时在资金流水选「收货款」、往来单位选客户、'
             '「批次/单号」填这个单号，这里就自动算已收、未收。钱收齐了填「结清日期」，外币汇率差自动算汇兑损益。相关费用（运输、手续费）在资金流水记「黄金销售费用」、单号填一样的，就会算到这一笔。',
         c['fees'], height=56)
    ws.freeze_panes = 'B4'
    heads(ws, 3, 'A', ['日期', '公司', '矿区', '客户', '重量(克)', '成色(%)', '单价\n(每克)', '币种\n(不填=USD)', '金额\n(不填=重量×单价)',
                       '汇率\n(不填=当月)', '单号', '结清日期', '备注', '问题提示', '年月', '金额(用)', '汇率(用)', '折先令', '已收(先令)',
                       '未收(先令)', '结清年月', '结清汇率差', '矿区(用)', '相关费用'], height=42)
    widths(ws, {'A': 11, 'B': 7, 'C': 8, 'D': 12, 'E': 10, 'F': 8, 'G': 10, 'H': 7, 'I': 13, 'J': 10, 'K': 11, 'L': 11, 'M': 18,
                'N': 30, 'O': 8, 'P': 13, 'Q': 10, 'R': 15, 'S': 15, 'T': 15, 'U': 8, 'V': 12, 'W': 8, 'X': 12})
    zj = lambda k: f"{q(ZJ)}${ZJc[k]}${R0}:${ZJc[k]}${ZJ1}"
    tz = lambda k: f"{q(TZ)}${TZc[k]}${R0}:${TZc[k]}${TZ1}"
    for r in range(R0, HJ1 + 1):
        x = {k: f'{v}{r}' for k, v in c.items()}
        inp(ws, r, 'A', None, DATE); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D'); inp(ws, r, 'E', None, '#,##0.00')
        inp(ws, r, 'F', None, '0.00'); inp(ws, r, 'G', None, '#,##0.000'); inp(ws, r, 'H'); inp(ws, r, 'I', None, MONEY)
        inp(ws, r, 'J', None, '#,##0.0000'); inp(ws, r, 'K', None, '@'); inp(ws, r, 'L', None, DATE); inp(ws, r, 'M')
        cur = f'IF({x["cur"]}="","USD",{x["cur"]})'
        auto(ws, r, c['ym'], '=' + YM(x['date']), INT)
        auto(ws, r, c['amount_u'], f'=IF(N({x["amount"]})<>0,N({x["amount"]}),ROUND(N({x["weight"]})*N({x["price"]}),2))', MONEY)
        auto(ws, r, c['rate_used'], f'=IF({cur}="TZS",1,IF(N({x["rate"]})>0,N({x["rate"]}),{RATE(x["ym"], cur)}))', '#,##0.0000')
        auto(ws, r, c['tzs'], f'=ROUND({x["amount_u"]}*{x["rate_used"]},2)', MONEY)
        auto(ws, r, c['recv'], f'=IF({x["ref"]}="",0,SUMIFS({zj("tzs")},{zj("ref")},{x["ref"]},{zj("type")},"收货款"))', MONEY)
        auto(ws, r, c['left'], f'={x["tzs"]}-{x["recv"]}', MONEY)
        auto(ws, r, c['cym'], '=' + YM(x['cleared']), INT)
        auto(ws, r, c['resid'], f'=IF({x["cym"]}="",0,{x["tzs"]}-{x["recv"]})', MONEY)
        auto(ws, r, c['mine_u'], f'=IF({x["co"]}="","",{MINE_U(x["mine"], x["co"])})')
        auto(ws, r, c['fees'], f'=IF({x["ref"]}="",0,SUMIFS({zj("pl")},{zj("ref")},{x["ref"]},{zj("type")},"费用")'
                               f'+SUMIFS({tz("pl")},{tz("ref")},{x["ref"]},{tz("type")},"费用"))', MONEY)
        auto(ws, r, c['tip'], codechain([
            (f'NOT(ISNUMBER({x["date"]}))', '日期没填或不是日期'), (f'NOT({IN_CO(x["co"])})', '公司要选公司表里的'),
            (f'{x["cust"]}=""', '缺客户'), (f'ISNA(MATCH({x["cust"]},往来对象,0))', '客户不在往来单位表'),
            (f'{x["amount_u"]}=0', '缺金额（重量×单价）'),
            (f'AND({x["cur"]}<>"",ISNA(MATCH({x["cur"]},{arr(ALL_CURS)},0)))', '币种填 TZS、USD、CNY、EUR、KES'),
            (f'{x["rate_used"]}=0', '缺汇率：月度汇率表填这个月的汇率（或这一行填）'),
            (MINE_BAD(x['mine'], x['co']), MINE_MSG),
            (f'AND({x["ref"]}<>"",COUNTIF($K${R0}:$K${HJ1},{x["ref"]})>1)', '单号重复'),
            (f'AND(ISNUMBER({x["cleared"]}),{x["cleared"]}<{x["date"]})', '结清日期比销售日期早'),
            (f'{x["ref"]}=""', '注意：单号最好填（收款时资金流水「批次/单号」填一样的，就能算已收、未收）'),
            (f'AND({x["cym"]}<>"",ABS({x["resid"]})>MAX(1,{x["tzs"]}*0.05))', '注意：结清时还差很多（收款有没有填单号？）'),
            (f'AND({x["cym"]}="",{x["recv"]}<>0,ABS({x["left"]})<=MAX(1,{x["tzs"]}*0.02))', '注意：钱已经收齐了，请填结清日期（汇率差自动算汇兑损益）')],
            f'AND({x["date"]}="",{x["co"]}="",{x["cust"]}="",N({x["weight"]})=0,N({x["amount"]})=0)'))
    dv_list(ws, '=L_公司', f'B{R0}:B{HJ1}'); dv_list(ws, '=L_矿区', f'C{R0}:C{HJ1}'); dv_list(ws, '=L_往来', f'D{R0}:D{HJ1}')
    dv_list(ws, ','.join(ALL_CURS), f'H{R0}:H{HJ1}')
    tip_rules(ws, c['tip'], R0, HJ1)
    ws.auto_filter.ref = f'A3:{c["fees"]}{HJ1}'


# ===================================================================== 铜精矿批次
TP_HEADS = {'id': '批次号', 'co': '公司', 'mine': '矿区', 'cust': '客户', 'load': '开始装车\n日期', 'export': '出口日期', 'trucks': '车数',
            'wet': '出口湿重\n(吨)', 'taxval': '当地计税货值\n(先令)', 'est': '预计货款\n(美元，不填\n按当地化验算)', 'adv_pct': '预付比例\n(不填85%)',
            'arrive': '国内到港\n日期', 'test': '国内检测\n日期', 'final': '最终结算金额\n(美元)', 'settle': '结算日期', 'srate': '结算汇率\n(不填=当月)',
            'fee_cny': '国内检测费\n(人民币，\n不填60000)', 'done': '完成日期\n(钱收齐/退完)', 'p_cu': '铜价\n(美元/吨)', 'p_au': '金价\n(美元/盎司)',
            'p_ag': '银价\n(美元/盎司)', 'k_cu': '铜计价\n系数', 'k_au': '金计价\n系数', 'k_ag': '银计价\n系数', 'note': '备注',
            'tip': '问题提示', 'status': '进度', 'est_u': '预计货款\n(美元,用)', 'adv_due': '应收预付款\n(美元)', 'recv_usd': '已收\n(美元)',
            'recv_t': '已收\n(先令)', 'rev_t': '确认收入\n(先令)', 'fee_u': '检测费\n(人民币,用)', 'fee_t': '检测费\n(先令)',
            'left_usd': '还要收(美元)\n结算前=预付款还差', 'sym': '结算年月', 'dym': '完成年月', 'resid': '完成时汇率差\n(先令)', 'eym': '出口年月',
            'dry': '干重(吨)\n(当地化验)', 'gap': '距上一批\n出口(天)', 'd_load': '装车→出口\n(天)', 'd_arrive': '出口→到港\n(天)',
            'd_test': '出口→检测\n(天)', 'd_settle': '出口→结算\n(天)', 'cost_t': '直接费用\n(先令)', 'mine_u': '矿区(用)', 'srate_u': '结算汇率(用)',
            'est_assay': '当地化验\n预估货值(美元)', 'final_assay': '国内化验\n测算货值(美元)'}


def _tp(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    c = TPc
    title(ws, f'{CO} 铜精矿出口批次（预计货款 → 85%预付款 → 国内检测 → 最终结算 → 多退少补）', c['final_assay'])
    note(ws, '一批一行，按进度往右填日期。①出口前：两处当地化验填在「铜精矿化验」表（当地1、当地2），批次表填铜价、金价、银价和计价系数，就自动算预计货款（也可以直接填 J 列）；'
             '当地计税货值填出口申报的先令金额（交税的依据，跟卖给客户的结算分开）。②客户付 85% 预付款：资金流水选「收货款」、往来单位选客户、「批次/单号」填批次号——这是预收款，不算收入。'
             '③国内到港检测：国内化验也填在化验表（地点选国内）。④最终结算：填最终结算金额（美元）和结算日期，这时才算铜精矿收入（按结算汇率折先令），国内检测费（人民币）客户从货款扣，自动算费用。'
             '⑤多退少补：补收的尾款同样记「收货款」；退给客户的记在支出、类别也选「收货款」。钱收齐或退完填完成日期，汇率差自动算汇兑损益。这一批的化验费、税费、运输、清关等在资金流水「批次/单号」填批次号，'
             '会等到结算那个月才算进利润（不会让出口那个月亏一大笔）。', c['final_assay'], height=92)
    ws.freeze_panes = 'B4'
    keys = list(c)
    for k in keys:
        head(ws, 3, c[k], TP_HEADS[k])
    ws.row_dimensions[3].height = 54
    for k in keys:
        ws.column_dimensions[c[k]].width = 10
    widths(ws, {c['id']: 10, c['cust']: 10, c['taxval']: 15, c['est']: 13, c['final']: 13, c['note']: 30, c['tip']: 34,
                c['status']: 9, c['est_u']: 12, c['adv_due']: 12, c['recv_usd']: 12, c['recv_t']: 15, c['rev_t']: 15,
                c['fee_t']: 12, c['left_usd']: 13, c['resid']: 12, c['cost_t']: 15, c['est_assay']: 13, c['final_assay']: 13})
    zj = lambda k: f"{q(ZJ)}${ZJc[k]}${R0}:${ZJc[k]}${ZJ1}"
    tz = lambda k: f"{q(TZ)}${TZc[k]}${R0}:${TZc[k]}${TZ1}"
    th = lambda k: f"{q(TH)}${THc[k]}${R0}:${THc[k]}${TH1}"
    fmts = {'load': DATE, 'export': DATE, 'arrive': DATE, 'test': DATE, 'settle': DATE, 'done': DATE, 'trucks': INT,
            'wet': '#,##0.000', 'taxval': MONEY, 'est': MONEY, 'adv_pct': '0%', 'final': MONEY, 'srate': '#,##0.0000',
            'fee_cny': MONEY, 'p_cu': '#,##0.00', 'p_au': '#,##0.00', 'p_ag': '#,##0.00', 'k_cu': '0.000', 'k_au': '0.000',
            'k_ag': '0.000'}
    E = lambda k, r: f'{c[k]}{r}'
    F_ = c['export']
    for r in range(R0, TP1 + 1):
        x = {k: f'{v}{r}' for k, v in c.items()}
        for k in keys[:keys.index('note') + 1]:
            inp(ws, r, c[k], None, fmts.get(k))
        A = x['id']
        auto(ws, r, c['est_assay'], f'=IF({A}="",0,SUMIFS({th("v_sum")},{th("batch")},{A},{th("use_u")},"预估"))', MONEY)
        auto(ws, r, c['final_assay'], f'=IF({A}="",0,SUMIFS({th("v_sum")},{th("batch")},{A},{th("use_u")},"结算"))', MONEY)
        auto(ws, r, c['est_u'], f'=IF(N({x["est"]})<>0,N({x["est"]}),{x["est_assay"]})', MONEY)
        auto(ws, r, c['adv_due'], f'=ROUND({x["est_u"]}*IF({x["adv_pct"]}="",{DEFAULT_ADV},N({x["adv_pct"]})),2)', MONEY)
        auto(ws, r, c['recv_usd'], f'=IF({A}="",0,SUMIFS({zj("inc")},{zj("ref")},{A},{zj("type")},"收货款",{zj("cur")},"USD")'
                                   f'-SUMIFS({zj("out")},{zj("ref")},{A},{zj("type")},"收货款",{zj("cur")},"USD"))', MONEY)
        auto(ws, r, c['recv_t'], f'=IF({A}="",0,SUMIFS({zj("tzs")},{zj("ref")},{A},{zj("type")},"收货款"))', MONEY)
        auto(ws, r, c['sym'], f'=IF(AND(ISNUMBER({x["settle"]}),N({x["final"]})<>0),YEAR({x["settle"]})*100+MONTH({x["settle"]}),"")', INT)
        auto(ws, r, c['srate_u'], f'=IF({x["sym"]}="",0,IF(N({x["srate"]})>0,N({x["srate"]}),{RATE(x["sym"], chr(34) + "USD" + chr(34))}))',
             '#,##0.0000')
        auto(ws, r, c['rev_t'], f'=IF({x["sym"]}="",0,ROUND(N({x["final"]})*{x["srate_u"]},2))', MONEY)
        auto(ws, r, c['fee_u'], f'=IF({x["fee_cny"]}="",{DEFAULT_FEE_CNY},N({x["fee_cny"]}))', MONEY)
        cny = RATE(x['sym'], '"CNY"')
        auto(ws, r, c['fee_t'], f'=IF({x["sym"]}="",0,ROUND({x["fee_u"]}*{cny},2))', MONEY)
        fee_usd = f'IF({x["srate_u"]}>0,{x["fee_t"]}/{x["srate_u"]},0)'
        auto(ws, r, c['left_usd'], f'=IF({A}="",0,IF({x["sym"]}="",{x["adv_due"]}-{x["recv_usd"]},ROUND(N({x["final"]})-{fee_usd}-{x["recv_usd"]},2)))', MONEY)
        auto(ws, r, c['dym'], f'=IF(AND({x["sym"]}<>"",ISNUMBER({x["done"]})),YEAR({x["done"]})*100+MONTH({x["done"]}),"")', INT)
        auto(ws, r, c['resid'], f'=IF({x["dym"]}="",0,{x["rev_t"]}-{x["fee_t"]}-{x["recv_t"]})', MONEY)
        auto(ws, r, c['eym'], '=' + YM(x['export']), INT)
        auto(ws, r, c['dry'], f'=IF({A}="",0,SUMIFS({th("dry")},{th("batch")},{A},{th("use_u")},"预估"))', '#,##0.000')
        prev = f'SUMPRODUCT(MAX((${F_}${R0}:${F_}${TP1}<{x["export"]})*${F_}${R0}:${F_}${TP1}))'
        auto(ws, r, c['gap'], f'=IF(NOT(ISNUMBER({x["export"]})),"",IF({prev}=0,"",{x["export"]}-{prev}))', INT)
        for k, a_, b_ in (('d_load', 'load', 'export'), ('d_arrive', 'export', 'arrive'), ('d_test', 'export', 'test'),
                          ('d_settle', 'export', 'settle')):
            auto(ws, r, c[k], f'=IF(AND(ISNUMBER({x[a_]}),ISNUMBER({x[b_]})),{x[b_]}-{x[a_]},"")', INT)
        auto(ws, r, c['cost_t'], f'=IF({A}="",0,SUMIFS({zj("pl")},{zj("ref")},{A},{zj("type")},"费用")'
                                 f'+SUMIFS({tz("pl")},{tz("ref")},{A},{tz("type")},"费用")+{x["fee_t"]})', MONEY)
        auto(ws, r, c['mine_u'], f'=IF({x["co"]}="","",{MINE_U(x["mine"], x["co"])})')
        auto(ws, r, c['status'], f'=IF({A}="","",IF({x["dym"]}<>"","已完成",IF({x["sym"]}<>"","已结算",IF(ISNUMBER({x["test"]}),"国内已检测",'
                                 f'IF(ISNUMBER({x["arrive"]}),"已到港",IF(ISNUMBER({x["export"]}),"已出口",IF(ISNUMBER({x["load"]}),"装车中","准备中")))))))')
        auto(ws, r, c['tip'], codechain([
            (f'{A}=""', '缺批次号'), (f'COUNTIF(${c["id"]}${R0}:${c["id"]}${TP1},{A})>1', '批次号重复'),
            (f'NOT({IN_CO(x["co"])})', '公司要选公司表里的'), (f'{x["cust"]}=""', '缺客户'),
            (f'ISNA(MATCH({x["cust"]},往来对象,0))', '客户不在往来单位表'), (MINE_BAD(x['mine'], x['co']), MINE_MSG),
            (f'AND(ISNUMBER({x["load"]}),ISNUMBER({x["export"]}),{x["export"]}<{x["load"]})', '出口日期比开始装车早'),
            (f'AND(ISNUMBER({x["settle"]}),N({x["final"]})=0)', '有结算日期，要填最终结算金额'),
            (f'AND({x["sym"]}<>"",{x["srate_u"]}=0)', '缺结算汇率（月度汇率表结算那个月的美元，或这一行填）'),
            (f'AND({x["sym"]}<>"",{x["fee_t"]}=0,{x["fee_u"]}<>0)', '缺人民币汇率（国内检测费要折先令）'),
            (f'AND(ISNUMBER({x["done"]}),{x["sym"]}="")', '完成日期要在结算以后（先填最终结算金额、结算日期）'),
            (f'AND(N({x["final"]})<>0,NOT(ISNUMBER({x["settle"]})))', '注意：填了最终结算金额，还要填结算日期才算收入'),
            (f'AND(ISNUMBER({x["export"]}),{x["est_u"]}=0)', '注意：缺预计货款（填 J 列，或在化验表填当地化验并选「预估」）'),
            (f'AND({x["dym"]}<>"",ABS({x["resid"]})>MAX(1,{x["rev_t"]}*0.03))', '注意：完成时收款跟结算差很多（收款有没有填批次号？）'),
            (f'AND({x["sym"]}<>"",{x["dym"]}="",ABS({x["left_usd"]})<1)', '注意：钱已经收齐了，请填完成日期（汇率差自动算）'),
            (f'AND({x["sym"]}="",ISNUMBER({x["export"]}),OR(N({x["p_cu"]})=0,N({x["k_cu"]})=0))', '注意：铜价、计价系数还没填，化验表算不出货值')],
            f'AND({A}="",{x["co"]}="",N({x["wet"]})=0,NOT(ISNUMBER({x["export"]})))'))
    dv_list(ws, '=L_公司', f'B{R0}:B{TP1}'); dv_list(ws, '=L_矿区', f'C{R0}:C{TP1}'); dv_list(ws, '=L_往来', f'D{R0}:D{TP1}')
    tip_rules(ws, c['tip'], R0, TP1)


# ===================================================================== 铜精矿化验
def _th(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    c = THc
    title(ws, f'{CO} 铜精矿化验（出口前两处当地化验＋国内到港检测，一个样品一行）', c['brow'])
    note(ws, '一个样品（一车或一个集装箱）一行。化验地点：当地1、当地2（出口前两处），国内（到港检测）。水分、铜品位填百分数（7.59 表示 7.59%），金、银填克/吨。'
             '「用于」不填：当地1＝预估（算预计货款），当地2＝参考，国内＝结算（测算最终货值）；当地计税用的选「计税」。货值＝干重×品位×价格×计价系数，价格和系数在批次表填，'
             '个别样品系数不一样的（例如品位低一档）在这一行填。化验费在资金流水记「出口化验费」，批次号填一样的。', c['brow'], height=56)
    ws.freeze_panes = 'C4'
    heads(ws, 3, 'A', ['批次号', '化验地点', '化验机构', '化验日期', '样品编号', '车号/箱号', '湿重(吨)', '水分(%)', '铜(%)', '金(克/吨)',
                       '银(克/吨)', '其他元素', '报告编号', '用于\n(不填自动)', '铜系数\n(不同才填)', '金系数\n(不同才填)', '银系数\n(不同才填)',
                       '备注', '问题提示', '用于(用)', '干重(吨)', '铜金属(吨)', '金(盎司)', '银(盎司)', '铜货值(美元)', '金货值(美元)',
                       '银货值(美元)', '合计货值(美元)'], height=42)
    head(ws, 3, c['brow'], '批次行', helper=True)
    widths(ws, {'A': 10, 'B': 7, 'C': 12, 'D': 11, 'E': 16, 'F': 10, 'G': 9, 'H': 8, 'I': 8, 'J': 9, 'K': 9, 'L': 14, 'M': 12,
                'N': 7, 'O': 7, 'P': 7, 'Q': 7, 'R': 16, 'S': 30, 'T': 7, 'U': 10, 'V': 10, 'W': 9, 'X': 9, 'Y': 13, 'Z': 13,
                'AA': 12, 'AB': 13, 'AC': 5})
    for r in range(R0, TH1 + 1):
        x = {k: f'{v}{r}' for k, v in c.items()}
        inp(ws, r, 'A'); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D', None, DATE); inp(ws, r, 'E', None, '@'); inp(ws, r, 'F', None, '@')
        inp(ws, r, 'G', None, '#,##0.000'); inp(ws, r, 'H', None, '0.00')
        for k in ('cu', 'au', 'ag'):
            inp(ws, r, c[k], None, '0.000')
        inp(ws, r, 'L'); inp(ws, r, 'M', None, '@'); inp(ws, r, 'N')
        for k in ('k_cu', 'k_au', 'k_ag'):
            inp(ws, r, c[k], None, '0.000')
        inp(ws, r, 'R')
        B = x['brow']
        helper(ws, r, c['brow'], f'=IF({x["batch"]}="","",IFERROR(MATCH({x["batch"]},批次号,0),""))', INT)
        auto(ws, r, c['use_u'], f'=IF({x["use"]}<>"",{x["use"]},IF({x["place"]}="国内","结算",IF({x["place"]}="当地1","预估","参考")))')
        auto(ws, r, c['dry'], f'=ROUND(N({x["wet"]})*(1-N({x["water"]})/100),6)', '#,##0.000')
        auto(ws, r, c['cu_t'], f'={x["dry"]}*N({x["cu"]})/100', '#,##0.0000')
        auto(ws, r, c['au_oz'], f'={x["dry"]}*N({x["au"]})/{OZ}', '#,##0.0000')
        auto(ws, r, c['ag_oz'], f'={x["dry"]}*N({x["ag"]})/{OZ}', '#,##0.0000')
        for v, qty, pr, kk, own in (('v_cu', 'cu_t', '批次铜价', '批次铜系数', 'k_cu'), ('v_au', 'au_oz', '批次金价', '批次金系数', 'k_au'),
                                    ('v_ag', 'ag_oz', '批次银价', '批次银系数', 'k_ag')):
            auto(ws, r, c[v], f'=IF({B}="",0,{x[qty]}*N(INDEX({pr},{B}))*IF({x[own]}<>"",N({x[own]}),N(INDEX({kk},{B}))))', MONEY)
        auto(ws, r, c['v_sum'], f'={x["v_cu"]}+{x["v_au"]}+{x["v_ag"]}', MONEY)
        auto(ws, r, c['tip'], codechain([
            (f'{x["batch"]}=""', '缺批次号'), (f'{B}=""', '批次号不在铜精矿批次表'),
            (f'ISNA(MATCH({x["place"]},{arr(PLACES)},0))', '化验地点用下拉选（当地1、当地2、国内）'),
            (f'N({x["wet"]})=0', '缺湿重'),
            (f'AND({x["use"]}<>"",ISNA(MATCH({x["use"]},{arr(TH_USES)},0)))', '用于用下拉选'),
            (f'AND(N({x["cu"]})>0,N({x["cu"]})<1)', '注意：品位填百分数，例如 16.16 表示 16.16%'),
            (f'AND(N({x["water"]})>0,N({x["water"]})<1)', '注意：水分填百分数，例如 7.59 表示 7.59%'),
            (f'AND({x["use_u"]}<>"参考",{x["v_sum"]}=0)', '注意：批次表还没填价格或计价系数，算不出货值')],
            f'AND({x["batch"]}="",N({x["wet"]})=0,{x["place"]}="")'))
    dv_list(ws, '=L_批次', f'A{R0}:A{TH1}'); dv_list(ws, ','.join(PLACES), f'B{R0}:B{TH1}')
    dv_list(ws, ','.join(TH_USES), f'N{R0}:N{TH1}')
    tip_rules(ws, c['tip'], R0, TH1)
    ws.auto_filter.ref = f'A3:{c["v_sum"]}{TH1}'


# ===================================================================== 工资登记
def _gz(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    c = GZc
    title(ws, f'{CO} 工资登记（按工资所属月份记成本；发的时候在资金流水记「发工资」）', c['sec'])
    note(ws, '每个月、每家公司、每类人员一行（也可以按部门分开）：工资月份填工资属于哪个月（例如 1 月的工资 4 月才发，也填 1 月），工资类别选中国员工工资、外籍员工工资、选厂…、管理人员…（决定算在利润表哪一段）。'
             '这里记了，成本就算在工资月份；真正发钱时在资金流水选「发工资-中国员工／外籍员工」，报表本自动算已发、未发。现发现付、不用挂账的小额工资（例如驻警换防工资）可以直接在资金流水选工资类别，不用在这里记。',
         c['sec'], height=56)
    ws.freeze_panes = 'B4'
    heads(ws, 3, 'A', ['工资月份', '公司', '矿区', '工资类别', '人数', '应发工资', '币种\n(不填=TZS)', '汇率\n(不填=当月)', '备注',
                       '问题提示', '年月', '汇率(用)', '折先令', '矿区(用)', '人员', '类别类型', '利润表归属'], height=40)
    widths(ws, {'A': 10, 'B': 7, 'C': 8, 'D': 16, 'E': 6, 'F': 14, 'G': 8, 'H': 10, 'I': 24, 'J': 30, 'K': 8, 'L': 10, 'M': 14,
                'N': 8, 'O': 8, 'P': 7, 'Q': 9})
    for r in range(R0, GZ1 + 1):
        x = {k: f'{v}{r}' for k, v in c.items()}
        inp(ws, r, 'A', None, 'yyyy-mm'); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D'); inp(ws, r, 'E', None, INT)
        inp(ws, r, 'F', None, MONEY); inp(ws, r, 'G'); inp(ws, r, 'H', None, '#,##0.0000'); inp(ws, r, 'I')
        cur = f'IF({x["cur"]}="","TZS",{x["cur"]})'
        auto(ws, r, c['ym'], '=' + YM(x['month']), INT)
        auto(ws, r, c['rate_used'], f'=IF({cur}="TZS",1,IF(N({x["rate"]})>0,N({x["rate"]}),{RATE(x["ym"], cur)}))', '#,##0.0000')
        auto(ws, r, c['cattype'], f'=IF({x["cat"]}="","",IFERROR(INDEX(类别类型,MATCH({x["cat"]},类别,0))&"","?"))')
        auto(ws, r, c['tzs'], f'=IF(OR({x["cattype"]}="费用",{x["cattype"]}="资产"),ROUND(N({x["amt"]})*{x["rate_used"]},2),0)', MONEY)
        auto(ws, r, c['mine_u'], f'=IF({x["co"]}="","",{MINE_U(x["mine"], x["co"])})')
        auto(ws, r, c['who'], f'=IF({x["cat"]}="","",IFERROR(INDEX(类别人员,MATCH({x["cat"]},类别,0))&"",""))')
        auto(ws, r, c['sec'], f'=IF({x["cattype"]}<>"费用","",IFERROR(INDEX(类别归属,MATCH({x["cat"]},类别,0))&"",""))')
        auto(ws, r, c['tip'], codechain([
            (f'NOT(ISNUMBER({x["month"]}))', '工资月份没填或不是日期'), (f'NOT({IN_CO(x["co"])})', '公司要选公司表里的'),
            (f'{x["cat"]}=""', '缺工资类别'), (f'{x["cattype"]}="?"', '工资类别不在收支类别表'),
            (f'AND({x["cattype"]}<>"费用",{x["cattype"]}<>"资产")', '工资类别要选费用类（例如中国员工工资）'),
            (f'N({x["amt"]})=0', '缺应发工资'), (f'{x["rate_used"]}=0', '缺汇率：月度汇率表填这个月的汇率'),
            (MINE_BAD(x['mine'], x['co']), MINE_MSG),
            (f'{x["who"]}=""', '注意：这个类别没设「人员」（中国员工／外籍员工），人员成本表分不出来'),
            (f'COUNTIFS($K${R0}:$K${GZ1},{x["ym"]},$B${R0}:$B${GZ1},{x["co"]},$C${R0}:$C${GZ1},{x["mine"]}&"",$D${R0}:$D${GZ1},{x["cat"]})>1',
             '注意：同一个月、同一个类别有两行（会加在一起）')],
            f'AND(NOT(ISNUMBER({x["month"]})),{x["co"]}="",{x["cat"]}="",N({x["amt"]})=0)'))
    dv_list(ws, '=L_公司', f'B{R0}:B{GZ1}'); dv_list(ws, '=L_矿区', f'C{R0}:C{GZ1}'); dv_list(ws, '=L_类别', f'D{R0}:D{GZ1}')
    dv_list(ws, ','.join(ALL_CURS), f'G{R0}:G{GZ1}')
    tip_rules(ws, c['tip'], R0, GZ1)
    ws.auto_filter.ref = f'A3:{c["sec"]}{GZ1}'


# ===================================================================== 固定资产
def _gd(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    c = GDc
    title(ws, f'{CO} 固定资产（矿井设备、选矿设备、车辆、房屋：每月自动提折旧）', c['months_u'])
    note(ws, '一件（或一批）资产一行。折旧归类选井下设备折旧、选厂设备折旧、管理资产折旧（决定算在利润表哪一段）。折旧按月平均：不填默认 60 个月、残值 5%，买的下个月开始提。'
             '开账以前买的：开账前已提折旧不填就按购入日期自动算。开账以后买的：付钱在资金流水记「设备车辆」，这里登记原值（报表本自动对：没付完的算应付设备款）；在建工程完工转成资产的，来源选「在建工程转入」。'
             '卖掉或报废填处置日期，剩下的净值算资产处置损失（卖的钱在资金流水记其他收入）。', c['months_u'], height=56)
    ws.freeze_panes = 'B4'
    heads(ws, 3, 'A', ['资产名称', '公司', '矿区', '折旧归类', '资产类别', '购入日期', '原值(先令)', '折旧月数\n(不填60)', '残值率\n(不填5%)',
                       '开账前已提折旧\n(不填自动)', '来源\n(不填=购买)', '处置日期', '备注', '问题提示', '月折旧', '起提年月', '提完年月',
                       '处置年月', '开账前已提(用)', '矿区(用)', '开账后买', '购入年月', '折旧月数(用)'], height=42)
    widths(ws, {'A': 18, 'B': 7, 'C': 8, 'D': 13, 'E': 9, 'F': 11, 'G': 14, 'H': 8, 'I': 7, 'J': 13, 'K': 10, 'L': 11, 'M': 18,
                'N': 30, 'O': 12, 'P': 8, 'Q': 8, 'R': 8, 'S': 13, 'T': 8, 'U': 6, 'V': 8, 'W': 7})
    for r in range(R0, GD1 + 1):
        x = {k: f'{v}{r}' for k, v in c.items()}
        inp(ws, r, 'A'); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D'); inp(ws, r, 'E'); inp(ws, r, 'F', None, DATE)
        inp(ws, r, 'G', None, MONEY); inp(ws, r, 'H', None, INT); inp(ws, r, 'I', None, '0%'); inp(ws, r, 'J', None, MONEY)
        inp(ws, r, 'K'); inp(ws, r, 'L', None, DATE); inp(ws, r, 'M')
        Fb = x['buy']
        auto(ws, r, c['months_u'], f'=IF(N({x["months"]})=0,{DEFAULT_MONTHS},N({x["months"]}))', INT)
        W = x['months_u']
        auto(ws, r, c['mdep'], f'=IF(OR({x["name"]}="",N({x["cost"]})=0),0,ROUND(N({x["cost"]})*(1-IF({x["resid"]}="",{DEFAULT_RESID},N({x["resid"]})))/{W},2))', MONEY)
        auto(ws, r, c['buyym'], '=' + YM(Fb), INT)
        auto(ws, r, c['start'], f'=IF(ISNUMBER({Fb}),YEAR(EDATE({Fb},1))*100+MONTH(EDATE({Fb},1)),"")', INT)
        auto(ws, r, c['end'], f'=IF(ISNUMBER({Fb}),YEAR(EDATE({Fb},{W}))*100+MONTH(EDATE({Fb},{W})),"")', INT)
        auto(ws, r, c['dispym'], f'=IF(ISNUMBER({x["disposed"]}),YEAR({x["disposed"]})*100+MONTH({x["disposed"]}),{UNSETTLED})', INT)
        auto(ws, r, c['post'], f'=IF(AND(ISNUMBER({Fb}),{Fb}>=开账日期),1,0)', INT)
        auto(ws, r, c['acc0u'], f'=IF({x["acc0"]}<>"",N({x["acc0"]}),IF(OR(NOT(ISNUMBER({Fb})),{x["post"]}=1),0,{x["mdep"]}*MAX(0,MIN({W},'
                                f'(YEAR(开账日期)-YEAR({Fb}))*12+MONTH(开账日期)-MONTH({Fb})-1))))', MONEY)
        auto(ws, r, c['mine_u'], f'=IF({x["co"]}="","",{MINE_U(x["mine"], x["co"])})')
        ct = CT(x['cat'])
        auto(ws, r, c['tip'], codechain([
            (f'{x["name"]}=""', '缺资产名称'), (f'NOT({IN_CO(x["co"])})', '公司要选公司表里的'),
            (f'{x["cat"]}=""', '缺折旧归类（例如井下设备折旧）'), (f'{ct}<>"费用"', '折旧归类要选费用类的类别'),
            (f'NOT(ISNUMBER({Fb}))', '缺购入日期'), (f'N({x["cost"]})=0', '缺原值'),
            (f'AND({x["src"]}<>"",ISNA(MATCH({x["src"]},{arr(GD_SRCS)},0)))', '来源用下拉选'),
            (f'AND({x["src"]}="在建工程转入",{x["post"]}=0)', '开账以前的资产不用选在建工程转入'),
            (f'AND(ISNUMBER({x["disposed"]}),{x["disposed"]}<{Fb})', '处置日期比购入日期早'),
            (f'AND(ISNUMBER({x["disposed"]}),{x["disposed"]}<开账日期)', '开账以前就处置的不用登记'),
            (f'AND({x["acc0"]}<>"",{x["post"]}=1)', '开账以后买的不用填开账前已提折旧'),
            (MINE_BAD(x['mine'], x['co']), MINE_MSG)],
            f'AND({x["name"]}="",N({x["cost"]})=0)'))
    dv_list(ws, '=L_公司', f'B{R0}:B{GD1}'); dv_list(ws, '=L_矿区', f'C{R0}:C{GD1}'); dv_list(ws, '=L_类别', f'D{R0}:D{GD1}')
    dv_list(ws, ','.join(GD_KINDS), f'E{R0}:E{GD1}'); dv_list(ws, ','.join(GD_SRCS), f'K{R0}:K{GD1}')
    tip_rules(ws, c['tip'], R0, GD1)
    ws.auto_filter.ref = f'A3:{c["months_u"]}{GD1}'


# ===================================================================== 调整登记
def _tz(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    c = TZc
    title(ws, f'{CO} 调整登记（不经过资金账户的业务：报销冲借支、个人代付、挂账）', c['brow'])
    note(ws, '三种类型：①个人报销/代付：员工用借支报销的费用（冲他的借支）、股东或个人自己掏钱替公司付的费用或工资 —— 费用照记，公司欠他（往来单位填这个人）。'
             '②供应商挂账：先拿货、先收发票后付钱的 —— 记费用（或物资采购入库、在建工程），欠供应商；以后付钱在资金流水记「付货款」，预付过的会自动冲掉。'
             '③客户挂账：先卖后收的其他收入（金额负数＝核销坏账，类别可选费用类）。金额填先令（外币请按当月汇率折）。铜精矿批次的费用「批次/单号」填批次号。小费要写清楚给谁、做什么、凭证审批。',
         c['brow'], height=56)
    ws.freeze_panes = 'C4'
    heads(ws, 3, 'A', ['日期', '类型', '公司', '矿区', '收支类别', '往来单位/人员', '金额(先令)', '批次/单号', '摘要', '凭证/审批', '备注',
                       '问题提示', '年月', '类别类型', '利润表归属', '计入利润月', '利润金额', '矿区(用)', '效果额', '人员'], height=36)
    head(ws, 3, c['brow'], '批次行', helper=True)
    widths(ws, {'A': 11, 'B': 12, 'C': 7, 'D': 8, 'E': 14, 'F': 12, 'G': 14, 'H': 11, 'I': 30, 'J': 14, 'K': 16, 'L': 30,
                'M': 8, 'N': 8, 'O': 9, 'P': 9, 'Q': 12, 'R': 8, 'S': 12, 'T': 8, 'U': 5})
    allowed = {'个人报销/代付': ('费用', '资产', '物资入库', '发工资'), '供应商挂账': ('费用', '资产', '物资入库'), '客户挂账': ('收入', '费用')}
    for r in range(R0, TZ1 + 1):
        x = {k: f'{v}{r}' for k, v in c.items()}
        inp(ws, r, 'A', None, DATE)
        for k in 'BCDEF':
            inp(ws, r, k)
        inp(ws, r, 'G', None, MONEY); inp(ws, r, 'H'); inp(ws, r, 'I'); inp(ws, r, 'J'); inp(ws, r, 'K')
        N_, U = x['type'], x['brow']
        auto(ws, r, c['ym'], '=' + YM(x['date']), INT)
        auto(ws, r, c['type'], f'=IF({x["cat"]}="","",IFERROR(INDEX(类别类型,MATCH({x["cat"]},类别,0))&"","?"))')
        auto(ws, r, c['sec'], f'=IF(OR({N_}="收入",{N_}="费用"),IFERROR(INDEX(类别归属,MATCH({x["cat"]},类别,0))&"",""),"")')
        ok = 'OR(' + ','.join(f'AND({x["kind"]}="{k}",ISNUMBER(MATCH({N_},{arr(t)},0)))' for k, t in allowed.items()) + ')'
        # rows whose type does not fit the kind (or a company not in the list) change nothing until they are fixed
        auto(ws, r, c['eff'], f'=IF(AND({IN_CO(x["co"])},{ok}),IF({x["kind"]}="客户挂账",1,-1)*N({x["amt"]}),0)', MONEY)
        auto(ws, r, c['pl'], f'=IF({N_}="收入",{x["eff"]},IF({N_}="费用",-{x["eff"]},0))', MONEY)
        helper(ws, r, c['brow'], f'=IF({x["ref"]}="","",IFERROR(MATCH({x["ref"]},批次号,0),""))', INT)
        auto(ws, r, c['rym'], f'=IF(OR({x["ym"]}="",AND({N_}<>"收入",{N_}<>"费用")),"",IF({U}="",{x["ym"]},'
                              f'IF(INDEX(批次结算月,{U})="",{UNSETTLED},MAX({x["ym"]},INDEX(批次结算月,{U})))))', INT)
        auto(ws, r, c['mine_u'], f'=IF({x["co"]}="","",{MINE_U(x["mine"], x["co"])})')
        auto(ws, r, c['who'], f'=IF({x["cat"]}="","",IFERROR(INDEX(类别人员,MATCH({x["cat"]},类别,0))&"",""))')
        rules = [(f'NOT(ISNUMBER({x["date"]}))', '日期没填或不是日期'),
                 (f'ISNA(MATCH({x["kind"]},{arr(TZ_KINDS)},0))', '类型用下拉选'),
                 (f'NOT({IN_CO(x["co"])})', '公司要选公司表里的'),
                 (f'{x["cat"]}=""', '缺收支类别'), (f'{N_}="?"', '收支类别不在收支类别表'),
                 (f'{x["party"]}=""', '缺往来单位／人员'), (f'ISNA(MATCH({x["party"]},往来对象,0))', '往来单位不在往来单位表'),
                 (f'{x["party"]}={x["co"]}', '往来单位不能是自己公司'), (f'N({x["amt"]})=0', '缺金额')]
        for kind, types in allowed.items():
            msg = {'个人报销/代付': '个人报销/代付要选费用类、资产、物资采购入库或发工资的类别',
                   '供应商挂账': '供应商挂账要选费用类、资产或物资采购入库',
                   '客户挂账': '客户挂账要选收入类（核销坏账可选费用类、金额填负数）'}[kind]
            rules.append((f'AND({x["kind"]}="{kind}",ISNA(MATCH({N_},{arr(types)},0)))', msg))
        rules += [(f'AND({x["kind"]}="个人报销/代付",{IN_CO(x["party"])})', '公司之间代付请在资金流水记（账户选付钱公司的、所属公司选费用的公司）'),
                  (MINE_BAD(x['mine'], x['co']), MINE_MSG),
                  (f'AND({U}<>"",IFERROR(INDEX(批次公司,{U})&"","")<>{x["co"]})', '注意：这个批次是别的公司的'),
                  (f'AND({x["cat"]}="小费（待核查）",OR({x["memo"]}="",{x["proof"]}=""))', '注意：小费要写清楚给谁、做什么，凭证审批写在「凭证/审批」'),
                  (f'{IN_CO(x["party"])}', '（公司之间挂账：对方公司也要记一行，报表本「往来」会核对两边）'),
                  (f'AND(OR({N_}="收入",{N_}="费用"),{U}<>"",{x["rym"]}={UNSETTLED})', '（批次还没结算：等批次结算那个月才算进利润）')]
        auto(ws, r, c['tip'], codechain(rules, f'AND({x["date"]}="",{x["kind"]}="",{x["co"]}="",N({x["amt"]})=0)'))
    dv_list(ws, ','.join(TZ_KINDS), f'B{R0}:B{TZ1}'); dv_list(ws, '=L_公司', f'C{R0}:C{TZ1}'); dv_list(ws, '=L_矿区', f'D{R0}:D{TZ1}')
    dv_list(ws, '=L_类别', f'E{R0}:E{TZ1}'); dv_list(ws, '=L_对象', f'F{R0}:F{TZ1}')
    tip_rules(ws, c['tip'], R0, TZ1)
    ws.auto_filter.ref = f'A3:{c["who"]}{TZ1}'


# ===================================================================== 月末盘点
def _pd(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    c = PDc
    title(ws, f'{CO} 月末盘点（还没卖掉的铜精矿、黄金；仓库物资库存）', c['ym'])
    note(ws, '月底有没卖掉的产品就填一行（按成本估的金额，先令）：这部分成本先转成存货，利润表的成本相应减少，卖掉的那个月再算回来（利润表「未售产品调整」）。没有变化的月份可以不填（沿用上一次的数）；'
             '全部卖完了要填一行金额 0。「物资库存」填进销存月底的库存金额（仓库公司），跟账面库存（采购入库－出库）不一样的差额自动算物资盘点差异。', c['ym'], height=56)
    ws.freeze_panes = 'A4'
    heads(ws, 3, 'A', ['月份', '公司', '项目', '数量', '单位', '金额(先令)', '说明', '问题提示', '年月'], height=32)
    widths(ws, {'A': 10, 'B': 7, 'C': 12, 'D': 10, 'E': 6, 'F': 15, 'G': 30, 'H': 30, 'I': 8})
    for r in range(R0, PD1 + 1):
        inp(ws, r, 'A', None, 'yyyy-mm'); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D', None, QTY); inp(ws, r, 'E')
        inp(ws, r, 'F', None, MONEY); inp(ws, r, 'G')
        auto(ws, r, 'I', f'=IF(ISNUMBER(A{r}),YEAR(A{r})*100+MONTH(A{r}),0)', INT)
        auto(ws, r, 'H', codechain([
            (f'NOT(ISNUMBER(A{r}))', '月份没填或不是日期'), (f'NOT({IN_CO(f"B{r}")})', '公司要选公司表里的'),
            (f'ISNA(MATCH(C{r},{arr(PD_ITEMS)},0))', '项目用下拉选'),
            (f'COUNTIFS($I${R0}:$I${PD1},I{r},$B${R0}:$B${PD1},B{r},$C${R0}:$C${PD1},C{r})>1', '同一个月、同一个项目有两行'),
            (f'AND(F{r}="",D{r}<>"")', '缺金额（按成本估）')],
            f'AND(NOT(ISNUMBER(A{r})),B{r}="",C{r}="")'))
    dv_list(ws, '=L_公司', f'B{R0}:B{PD1}'); dv_list(ws, ','.join(PD_ITEMS), f'C{R0}:C{PD1}')
    tip_rules(ws, 'H', R0, PD1)
