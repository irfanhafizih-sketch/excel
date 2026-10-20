"""Build A082-1_录入本.xlsx (entry book) for the 塔吊、施工升降机租赁 company."""
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout82 import *
from presets82 import *


def q(sheet):
    return f"'{sheet}'!"


def arr(items):
    return '{' + ','.join(f'"{x}"' for x in items) + '}'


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


WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错）'


def ym(ref):
    return f'IF(ISNUMBER({ref}),YEAR({ref})*100+MONTH({ref}),"")'


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC]); _lb(s[LB]); _wl(s[WL]); _sb(s[SB]); _ht(s[HT]); _tz(s[TZ]); _zj(s[ZJ]); _fy(s[FY]); _jk(s[JK]); _qc(s[QC])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 80
    rng = lambda sh, c, r0, r1: f'{q(sh)}${c}${r0}:${c}${r1}'
    jc = q(JC)
    names = {'公司名': f'{jc}$B${SET["name"]}', '开账日期': f'{jc}$B${SET["open"]}', '开账序': f'{jc}$C${SET["open"]}',
             '租金口径': f'{jc}$B${SET["basis"]}', '默认主体': f'{jc}${ENTc["kind"]}${ENT_DEFAULT_ROW}',
             '提示': f"{q(MSG)}$A$2:$A$400"}
    for k, c in (('账户', 'name'), ('账户类型', 'type'), ('账户公私', 'pub'), ('账户期初', 'open')):
        names[k] = rng(JC, ACCc[c], ACC0, ACC1)
    names['设备类型表'] = rng(JC, TYPc['name'], TYP0, TYP1)
    for k, c in (('主体', 'name'), ('主体类型', 'kind'), ('主体税率', 'vat_u'), ('主体分成', 'share_u'), ('主体税点', 'pt_u')):
        names[k] = rng(JC, ENTc[c], ENT0, ENT1)
    names['类别'] = rng(LB, 'A', R0, LB1)
    names['类别类型'] = rng(LB, LBc['typ_u'], R0, LB1)
    names['往来'] = rng(WL, 'A', R0, WL1)
    names['往来类型'] = rng(WL, 'B', R0, WL1)
    for k, c in (('设备', 'no'), ('设备类型列', 'type'), ('设备处置序', 'disp_i')):
        names[k] = rng(SB, SBc[c], R0, SB1)
    for k, c in (('合同', 'no'), ('合同设备', 'eq'), ('合同设备类型', 'type'), ('合同主体用', 'ent_u'), ('合同应收对象', 'payer'),
                 ('合同税率', 'vat'), ('合同分成', 'share'), ('合同税点', 'pt')):
        names[k] = rng(HT, HTc[c], R0, HT1)
    names['借款'] = rng(JK, 'A', R0, JK1)
    names['借款类型'] = rng(JK, 'C', R0, JK1)

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_设备类型': dyn(JC, TYPc['name'], TYP0, TYP1),
                  'L_主体': dyn(JC, ENTc['name'], ENT0, ENT1), 'L_类别': dyn(LB, 'A', R0, LB1), 'L_往来': dyn(WL, 'A', R0, WL1),
                  'L_设备': dyn(SB, 'A', R0, SB1), 'L_合同': dyn(HT, 'A', R0, HT1), 'L_借款': dyn(JK, 'A', R0, JK1)})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 塔吊、升降机租赁 · 基础资料（录入本）', 'X')
    note(ws, '淡黄格手填、灰格自动。左边公司设置：开账日期＝开始用这套帐的日子，所有期初（账户余额、应收应付、设备已提折旧、借款）都按这一天填；不足一个月的租金默认按「月租÷30×天数」。'
             '资金账户：公/私（私帐＝私人卡替公司收付）；个人代付＝有人先垫钱，余额为负＝公司欠他。设备类型：收入汇总按这里分块。'
             '合同主体＝合同上签约的单位：本公司签的，产值全部是我方收入；合作方签的，按右边的参数算我方收入：不含税产值＝(租金＋进出场费)÷(1＋增值税率)，'
             '我方收入＝进出场费(不含税)＋维保＋附墙＋剩余租金(不含税)×我方分成＋其他，应付税点＝(租金＋进出场费)×(基础税点＋多扣点数)。合作方没填参数时按增值税率 9%、分成 3/4、多扣 2 个点算。', 'X', height=84)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 16, 'B': 14, 'C': 7, 'D': 13, 'E': 9, 'F': 7, 'G': 13, 'H': 13, 'I': 22, 'J': 2, 'K': 17, 'L': 14, 'M': 2,
                'N': 18, 'O': 9, 'P': 9, 'Q': 9, 'R': 9, 'S': 9, 'T': 24, 'U': 8, 'V': 8, 'W': 8, 'X': 30})
    for c, t in (('A', '公司设置'), ('D', '资金账户'), ('K', '设备类型'), ('N', '合同主体（签约单位）')):
        section(ws, 3, t, c)
    heads(ws, 4, 'A', ['项目', '内容'])
    for key, lab, val, fmt in (('name', '公司名称', None, None), ('open', '开账日期', OPEN_DATE, DATE),
                               ('basis', '不足一个月的租金', BASIS[0], None), ('maker', '制表人', None, None)):
        r = SET[key]
        plain(ws, r, 'A', lab)
        inp(ws, r, 'B', val, fmt)
    helper(ws, SET['open'], 'C', f'=IF(ISNUMBER(B{SET["open"]}),YEAR(B{SET["open"]})*12+MONTH(B{SET["open"]})-1,0)', INT)
    dv_list(ws, ','.join(BASIS), f'B{SET["basis"]}')
    for i, t in enumerate(['开账日期：期初都按这一天填（月初）。', '不足一个月的租金：按30天＝月租÷30×在场天数；', '按当月天数＝月租÷当月天数×在场天数。',
                           '整月在场都按月租。']):
        c = ws.cell(SET['maker'] + 2 + i, 1, t)
        c.font = F_NOTE
    # -- 资金账户
    heads(ws, 4, 'D', ['账户名称', '类型', '公/私', '期初余额', '当前余额', '备注'])
    zj = q(ZJ)
    Z = lambda c: f'{zj}${ZJc[c]}${R0}:${ZJc[c]}${ZJ1}'
    A = ACCc
    for i, r in enumerate(range(ACC0, ACC1 + 1)):
        a = ACCOUNTS[i] if i < len(ACCOUNTS) else (None,) * 4
        inp(ws, r, A['name'], a[0]); inp(ws, r, A['type'], a[1]); inp(ws, r, A['pub'], a[2]); inp(ws, r, A['open'], None, MONEY)
        inp(ws, r, A['note'], a[3])
        n = f'{A["name"]}{r}'
        tr = f'{Z("type")},"内部转账"'
        auto(ws, r, A['bal'], f'=IF({n}="","",N({A["open"]}{r})+SUMIFS({Z("inc")},{Z("acct")},{n})-SUMIFS({Z("out")},{Z("acct")},{n})'
                              f'+SUMIFS({Z("out")},{Z("peer")},{n},{tr})-SUMIFS({Z("inc")},{Z("peer")},{n},{tr}))', MONEY)
    total(ws, ACC_TOTAL, A['name'], '合计')
    for c in (A['type'], A['pub'], A['note']):
        total(ws, ACC_TOTAL, c)
    total(ws, ACC_TOTAL, A['open'], f'=SUM({A["open"]}{ACC0}:{A["open"]}{ACC1})', MONEY)
    total(ws, ACC_TOTAL, A['bal'], f'=SUM({A["bal"]}{ACC0}:{A["bal"]}{ACC1})', MONEY)
    dv_list(ws, ','.join(ACC_TYPES), f'{A["type"]}{ACC0}:{A["type"]}{ACC1}')
    dv_list(ws, ','.join(PUB), f'{A["pub"]}{ACC0}:{A["pub"]}{ACC1}')
    # -- 设备类型
    heads(ws, 4, 'K', ['设备类型', '说明'])
    for i, r in enumerate(range(TYP0, TYP1 + 1)):
        t = EQ_TYPES[i] if i < len(EQ_TYPES) else (None, None)
        inp(ws, r, 'K', t[0]); inp(ws, r, 'L', t[1])
    # -- 合同主体
    E = ENTc
    heads(ws, 4, 'N', ['名称', '类型', '增值税率', '我方分成', '基础税点', '多扣点数', '备注'])
    for c, t in (('vat_u', '税率(用)'), ('share_u', '分成(用)'), ('pt_u', '税点(用)')):
        head(ws, 4, E[c], t, helper=True)
    head(ws, 4, E['tip'], '问题提示')
    for i, r in enumerate(range(ENT0, ENT1 + 1)):
        e = ENTITIES[i] if i < len(ENTITIES) else (None,) * 7
        inp(ws, r, E['name'], e[0]); inp(ws, r, E['kind'], e[1])
        for c, v in zip(('vat', 'share', 'base', 'extra'), e[2:6]):
            inp(ws, r, E[c], v, '0.0%')
        inp(ws, r, E['note'], e[6])
        n, k = f'{E["name"]}{r}', f'{E["kind"]}{r}'
        partner = f'{k}="合作方"'
        helper(ws, r, E['vat_u'], f'=IF({n}="","",IF({partner},IF({E["vat"]}{r}="",{DEF_PARTNER["vat"]},N({E["vat"]}{r})),N({E["vat"]}{r})))', '0.0%')
        helper(ws, r, E['share_u'], f'=IF({n}="","",IF({E["share"]}{r}="",IF({partner},{DEF_PARTNER["share"]},1),N({E["share"]}{r})))', '0.0%')
        helper(ws, r, E['pt_u'], f'=IF({n}="","",N({E["base"]}{r})+IF({E["extra"]}{r}="",IF({partner},{DEF_PARTNER["extra"]},0),N({E["extra"]}{r})))', '0.0%')
        auto(ws, r, E['tip'], codechain([
            (f'{n}=""', '缺名称'),
            (f'COUNTIF(${E["name"]}${ENT0}:${E["name"]}${ENT1},{n})>1', '名称重复了'),
            (wild(n), WILD_MSG),
            (f'AND({k}<>"本公司",{k}<>"合作方")', '类型选 本公司 或 合作方'),
            (f'AND({partner},ISNA(MATCH({n},往来,0)))', '合作方也要加到往来单位（收款按往来单位对）'),
            (f'AND({partner},{E["base"]}{r}="")', '注意：基础税点没填（现在只扣多扣的点数）'),
        ], empty_if=f'AND({n}="",{k}="")'))
    tip_rules(ws, E['tip'], ENT0, ENT1)
    dv_list(ws, ','.join(ENT_KINDS), f'{E["kind"]}{ENT0}:{E["kind"]}{ENT1}')
    plain(ws, ENT_DEFAULT_ROW, E['name'], '没填主体的合同按')
    auto(ws, ENT_DEFAULT_ROW, E['kind'], f'=IFERROR(INDEX(${E["name"]}${ENT0}:${E["name"]}${ENT1},MATCH("本公司",${E["kind"]}${ENT0}:${E["kind"]}${ENT1},0))&"","本公司")')


# ===================================================================== 收支类别
def _lb(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 收支类别（资金流水、费用登记选这里；类型决定怎么记）', 'D')
    note(ws, '类型：成本、费用＝算利润（成本按截图的月度成本汇总分类；设备折旧按设备台账自动算，不用登记）；收入＝合同以外的其他收入；收款＝收客户或合作方的钱（冲应收）；'
             '付款＝付费用登记里没付的（冲应付）；购置设备＝买设备付款；处置收款＝卖旧设备收的钱；借入、还款＝借款本金（利息记资金利息）；股东投入、分红；往来＝押金、借支等；内部转账＝自己账户互转。'
             '新类别往下面空行加，类型一定要选。', 'D', height=60)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 16, 'B': 10, 'C': 60, 'D': 30, 'E': 8, 'F': 8})
    heads(ws, 3, 'A', ['类别', '类型', '说明', '问题提示'])
    for i, r in enumerate(range(R0, LB1 + 1)):
        c = CATEGORIES[i] if i < len(CATEGORIES) else (None,) * 3
        inp(ws, r, 'A', c[0]); inp(ws, r, 'B', c[1]); inp(ws, r, 'C', c[2])
        auto(ws, r, 'D', codechain([
            (f'A{r}=""', '缺类别名称'),
            (f'COUNTIF($A${R0}:$A${LB1},A{r})>1', '类别重复了'),
            (wild(f'A{r}'), WILD_MSG),
            (f'A{r}="设备折旧"', '设备折旧按设备台账自动算，不要加这个类别'),
            (f'ISNA(MATCH(B{r},{arr(LB_TYPES)},0))', '类型不对（从下拉选）'),
        ], empty_if=f'AND(A{r}="",B{r}="")'))
    head(ws, 3, 'E', '类型(用)', helper=True)
    head(ws, 3, 'F', '类型键', helper=True)
    for r in range(R0, LB1 + 1):
        # 类型没选或不对的类别按「待查」记（资产负债表算在其他应收／应付，首页有提示）
        helper(ws, r, 'E', f'=IF(A{r}="","",IF(ISNUMBER(MATCH(B{r},{arr(LB_TYPES)},0)),B{r}&"","待查"))')
        helper(ws, r, 'F', f'=IF(OR(E{r}="",E{r}="待查"),"",E{r}&"#"&COUNTIFS($E${R0}:E{r},E{r}))')
    tip_rules(ws, 'D', R0, LB1)
    dv_list(ws, ','.join(LB_TYPES), f'B{R0}:B{LB1}')


# ===================================================================== 往来单位
def _wl(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 往来单位（客户、合作方、供应商、员工、个人）', 'I')
    note(ws, '客户＝施工单位（承租方）；合作方＝替我们签合同的单位（合同主体，也要加在这里）；供应商＝维修、配件、检测、运输等；员工、个人＝借支、代付。'
             '期初应收＝开账那天对方还欠我们的租金等；期初应付＝我们还欠对方的；期初其他往来：正数＝对方欠我们（押金、借支），负数＝我们欠对方。名称不能重复。', 'I', height=48)
    ws.freeze_panes = 'B4'
    widths(ws, {'A': 20, 'B': 8, 'C': 10, 'D': 14, 'E': 13, 'F': 13, 'G': 14, 'H': 24, 'I': 26})
    heads(ws, 3, 'A', ['名称', '类型', '联系人', '电话', '期初应收', '期初应付', '期初其他往来\n(+应收 −应付)', '备注', '问题提示'], height=36)
    for r in range(R0, WL1 + 1):
        for c in 'ABCD':
            inp(ws, r, c)
        for c in 'EFG':
            inp(ws, r, c, None, MONEY)
        inp(ws, r, 'H')
        auto(ws, r, 'I', codechain([
            (f'A{r}=""', '缺名称'),
            (f'COUNTIF($A${R0}:$A${WL1},A{r})>1', '名称重复了'),
            (wild(f'A{r}'), WILD_MSG),
            (f'ISNA(MATCH(B{r},{arr(WL_KINDS)},0))', '类型选 客户／合作方／供应商／员工／个人／其他'),
        ], empty_if=f'AND(A{r}="",B{r}="",N(E{r})=0,N(F{r})=0,N(G{r})=0)'))
    tip_rules(ws, 'I', R0, WL1)
    dv_list(ws, ','.join(WL_KINDS), f'B{R0}:B{WL1}')
    total(ws, WL1 + 1, 'A', '合计')
    for c in 'BCDH':
        total(ws, WL1 + 1, c)
    for c in 'EFG':
        total(ws, WL1 + 1, c, f'=SUM({c}{R0}:{c}{WL1})', MONEY)


# ===================================================================== 设备台账
def _sb(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 设备台账（每台塔吊、升降机一行；每月自动折旧）', 'AD')
    note(ws, '跟原来的设备台账一样：原值、净残值率、折旧年限，月折旧额＝(原值－净残值)÷(年限×12)，投入使用的下个月开始提，提满为止。'
             '开账前已提折旧不填就按投入使用到开账的月数自动算。使用中／闲置、在哪个项目按租赁合同自动算（报表本「设备台账」），这里的手工状态只在维修、停用、报废时填。'
             '卖掉或报废：填处置日期、处置价款（收到的钱在资金流水记「收设备处置款」），利润表自动算处置损益。开账以后买的设备：购置日期、原值填好，付款在资金流水记「购置设备」。', 'AD', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 9, 'B': 12, 'C': 15, 'D': 14, 'E': 10, 'F': 11, 'G': 13, 'H': 8, 'I': 8, 'J': 11, 'K': 13, 'L': 8,
                'M': 11, 'N': 12, 'O': 26, 'P': 11, 'Q': 11, 'R': 12, 'S': 7, 'T': 12, 'U': 7, 'V': 6, 'W': 7, 'X': 8,
                'Y': 7, 'Z': 7, 'AA': 12, 'AB': 7, 'AC': 5, 'AD': 30})
    heads(ws, 3, 'A', ['设备编号', '设备名称', '设备类型', '型号规格', '出厂编号', '购置日期', '原值(元)', '净残值率', '折旧年限\n(年)',
                       '投入使用日期', '开账前已提\n(空＝自动)', '手工状态', '处置日期', '处置价款', '备注',
                       '净残值(元)', '月折旧额(元)', '年折旧额(元)', '起提月序', '开账时已提', '开账后起提', '要提月数', '末月序',
                       '末月差额', '止提月序', '处置月序', '处置时累计', '购置月序', '开账前有', '问题提示'], height=36)
    S = SBc
    for i, r in enumerate(range(R0, SB1 + 1)):
        e = EQUIPMENT[i] if i < len(EQUIPMENT) else (None,) * 11
        inp(ws, r, 'A', e[0]); inp(ws, r, 'B', e[1]); inp(ws, r, 'C', e[2]); inp(ws, r, 'D', e[3]); inp(ws, r, 'E', e[4])
        inp(ws, r, 'F', e[5], DATE); inp(ws, r, 'G', e[6], MONEY); inp(ws, r, 'H', e[7], '0.0%'); inp(ws, r, 'I', e[8], '0.#')
        inp(ws, r, 'J', e[9], DATE); inp(ws, r, 'K', None, MONEY); inp(ws, r, 'L'); inp(ws, r, 'M', None, DATE)
        inp(ws, r, 'N', None, MONEY); inp(ws, r, 'O', e[10])
        auto(ws, r, 'P', f'=ROUND(N(G{r})*N(H{r}),2)', MONEY)
        auto(ws, r, 'Q', f'=IF(OR(N(G{r})=0,N(I{r})<=0),0,ROUND((N(G{r})-P{r})/(I{r}*12),2))', MONEY)
        auto(ws, r, 'R', f'=ROUND(Q{r}*12,2)', MONEY)
        auto(ws, r, 'S', f'=IF(ISNUMBER(J{r}),YEAR(J{r})*12+MONTH(J{r}),IF(ISNUMBER(F{r}),YEAR(F{r})*12+MONTH(F{r}),0))', INT)
        cap = f'(N(G{r})-P{r})'
        auto(ws, r, 'T', f'=IF(AND(AB{r}>0,AB{r}>=开账序),0,MIN({cap},IF(K{r}<>"",N(K{r}),IF(AND(S{r}>0,S{r}<开账序),MIN(开账序-S{r},N(I{r})*12)*Q{r},0))))', MONEY)
        auto(ws, r, 'U', f'=IF(S{r}=0,0,MAX(S{r},开账序))', INT)
        auto(ws, r, 'V', f'=IF(Q{r}<=0,0,MAX(0,ROUNDUP(ROUND(({cap}-T{r})/Q{r},6)-0.01,0)))', INT)
        auto(ws, r, 'W', f'=IF(V{r}=0,0,U{r}+V{r}-1)', INT)
        auto(ws, r, 'X', f'=IF(V{r}=0,0,ROUND({cap}-T{r}-Q{r}*V{r},2))', MONEY)
        auto(ws, r, 'Z', f'=IF(ISNUMBER(M{r}),YEAR(M{r})*12+MONTH(M{r})-1,{FAR})', INT)
        auto(ws, r, 'Y', f'=IF(V{r}=0,0,MIN(W{r},Z{r}))', INT)
        auto(ws, r, 'AA', f'=IF(Z{r}={FAR},0,T{r}+Q{r}*MAX(0,Y{r}-U{r}+1)*(V{r}>0)+IF(AND(V{r}>0,W{r}<=Z{r}),X{r},0))', MONEY)
        auto(ws, r, 'AB', f'=IF(ISNUMBER(F{r}),YEAR(F{r})*12+MONTH(F{r})-1,0)', INT)
        auto(ws, r, 'AC', f'=IF(AND(AB{r}>0,AB{r}<开账序,Z{r}>=开账序),1,0)', INT)
        auto(ws, r, 'AD', codechain([
            (f'A{r}=""', '缺设备编号'),
            (f'COUNTIF($A${R0}:$A${SB1},A{r})>1', '设备编号重复了'),
            (wild(f'A{r}'), WILD_MSG),
            (f'ISNA(MATCH(C{r},设备类型表,0))', '设备类型不在基础资料（从下拉选）'),
            (f'NOT(ISNUMBER(F{r}))', '缺购置日期'),
            (f'N(G{r})<=0', '缺原值'),
            (f'N(I{r})<=0', '缺折旧年限'),
            (f'OR(N(H{r})<0,N(H{r})>=1)', '净残值率填 0～1 之间（5% 填 0.05）'),
            (f'AND(ISNUMBER(M{r}),M{r}<F{r})', '处置日期早于购置日期'),
            (f'AND(N(N{r})<>0,NOT(ISNUMBER(M{r})))', '填了处置价款，缺处置日期'),
            (f'AND(K{r}<>"",AB{r}>=开账序)', '开账以后买的，开账前已提折旧不用填'),
            (f'AND(L{r}<>"",ISNA(MATCH(L{r},{arr(MANUAL_STATUS)},0)))', '手工状态只填 维修／停用／报废（使用中、闲置自动算）'),
            (f'Z{r}<开账序', '（开账前已处置，不计）'),
            (f'AND(ISNUMBER(J{r}),J{r}<F{r})', '注意：投入使用日期早于购置日期'),
        ], empty_if=f'AND(A{r}="",B{r}="",N(G{r})=0)'))
    tip_rules(ws, 'AD', R0, SB1)
    dv_list(ws, '=L_设备类型', f'C{R0}:C{SB1}')
    dv_list(ws, ','.join(MANUAL_STATUS), f'L{R0}:L{SB1}')
    total(ws, SB1 + 1, 'A', '合计')
    for c in 'BCDEF':
        total(ws, SB1 + 1, c)
    for c in 'GPQR':
        total(ws, SB1 + 1, c, f'=SUM({c}{R0}:{c}{SB1})', MONEY)


# ===================================================================== 租赁合同
def _ht(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'{CO} 租赁合同（一台设备在一个项目一行；产值每月自动算）', 'W')
    note(ws, '每台设备进一个项目记一行：合同主体（签约单位：本公司或合作方）、客户（承租方，施工单位）、项目、设备编号、起租日期（进场）、停租日期（退场，还在租就空着）。'
             '月租金：整月按月租，不足一个月按基础资料的口径（默认月租÷30×天数）；进场费在起租那个月算，出场费在停租那个月算，附墙费在起租那个月算，维保费每月跟租金一样算。'
             '中途改价就停租这行、另起一行；停机扣租、加节、增加附墙、另收的费用记在「产值调整」。开账以前就在租的，开账日以前的产值算在往来单位的期初应收里。', 'W', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 10, 'B': 16, 'C': 16, 'D': 16, 'E': 9, 'F': 11, 'G': 11, 'H': 11, 'I': 10, 'J': 10, 'K': 10, 'L': 10,
                'M': 22, 'N': 14, 'O': 14, 'P': 16, 'Q': 7, 'R': 7, 'S': 7, 'T': 11, 'U': 30, 'V': 7, 'W': 7})
    heads(ws, 3, 'A', ['合同编号', '合同主体\n(空＝本公司)', '客户（承租方）', '项目名称', '设备编号', '起租日期\n(进场)', '停租日期\n(退场)',
                       '月租金', '进场费', '出场费', '附墙费', '维保费\n(每月)', '备注',
                       '设备类型', '合同主体(用)', '应收对象', '增值税率', '我方分成', '应付税点', '开账后起算', '问题提示', '起租序', '停租序'], height=36)
    H = HTc
    for r in range(R0, HT1 + 1):
        for c in 'ABCDE':
            inp(ws, r, c)
        inp(ws, r, 'F', None, DATE); inp(ws, r, 'G', None, DATE)
        for c in 'HIJKL':
            inp(ws, r, c, None, MONEY)
        inp(ws, r, 'M')
        auto(ws, r, 'N', f'=IF(E{r}="","",IFERROR(INDEX(设备类型列,MATCH(E{r},设备,0))&"",""))')
        auto(ws, r, 'O', f'=IF(A{r}="","",IF(ISNUMBER(MATCH(B{r},主体,0)),B{r}&"",默认主体))')
        auto(ws, r, 'P', f'=IF(A{r}="","",IF(IFERROR(INDEX(主体类型,MATCH(O{r},主体,0)),"本公司")="合作方",O{r},C{r}&""))')
        auto(ws, r, 'Q', f'=IF(A{r}="",0,IFERROR(N(INDEX(主体税率,MATCH(O{r},主体,0))),0))', '0.0%')
        auto(ws, r, 'R', f'=IF(A{r}="",0,IFERROR(N(INDEX(主体分成,MATCH(O{r},主体,0))),1))', '0.0%')
        auto(ws, r, 'S', f'=IF(A{r}="",0,IFERROR(N(INDEX(主体税点,MATCH(O{r},主体,0))),0))', '0.0%')
        auto(ws, r, 'T', f'=IF(NOT(ISNUMBER(F{r})),"",MAX(F{r},开账日期))', DATE)
        auto(ws, r, 'V', f'=IF(ISNUMBER(F{r}),F{r},0)', INT)
        auto(ws, r, 'W', f'=IF(ISNUMBER(G{r}),G{r},{FAR})', INT)
        auto(ws, r, 'U', codechain([
            (f'A{r}=""', '缺合同编号'),
            (f'COUNTIF($A${R0}:$A${HT1},A{r})>1', '合同编号重复了（一台设备一行，编号可以加 -1、-2）'),
            (wild(f'A{r}'), WILD_MSG),
            (f'E{r}=""', '缺设备编号'),
            (f'ISNA(MATCH(E{r},设备,0))', '设备编号不在设备台账'),
            (f'NOT(ISNUMBER(F{r}))', '缺起租日期'),
            (f'AND(ISNUMBER(G{r}),G{r}<F{r})', '停租日期早于起租日期'),
            (f'C{r}=""', '缺客户（承租方）'),
            (f'ISNA(MATCH(C{r},往来,0))', '客户不在往来单位'),
            (f'AND(B{r}<>"",ISNA(MATCH(B{r},主体,0)))', '合同主体不在基础资料（现在按本公司算）'),
            (f'AND(P{r}<>C{r},ISNA(MATCH(P{r},往来,0)))', '合作方不在往来单位（收款对不上）'),
            (f'COUNTIFS($E${R0}:$E${HT1},E{r},$V${R0}:$V${HT1},"<="&W{r},$W${R0}:$W${HT1},">="&V{r})>1', '同一台设备的合同时间重叠了'),
            (f'IFERROR(INDEX(设备处置序,MATCH(E{r},设备,0)),{FAR})<IF(ISNUMBER(G{r}),YEAR(G{r})*12+MONTH(G{r})-1,{FAR})', '设备已经处置了，停租日期要在处置以前'),
            (f'N(H{r})=0', '注意：月租金没填'),
            (f'AND(ISNUMBER(G{r}),G{r}<开账日期)', '（开账以前已退场，不计）'),
        ], empty_if=f'AND(A{r}="",E{r}="",NOT(ISNUMBER(F{r})))'))
    tip_rules(ws, 'U', R0, HT1)
    dv_list(ws, '=L_主体', f'B{R0}:B{HT1}')
    dv_list(ws, '=L_往来', f'C{R0}:C{HT1}')
    dv_list(ws, '=L_设备', f'E{R0}:E{HT1}')
    ws.auto_filter.ref = f'A3:W{HT1}'


# ===================================================================== 产值调整
def _tz(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'{CO} 产值调整（停机扣租、加节、增加附墙、另收的费用）', 'S')
    note(ws, '合同以外要加或要减的产值记这里：日期（算在哪个月）、合同编号、项目（租金／进出场费／维保／附墙／其他）、金额（加为正、扣为负）、说明。'
             '例如：停机 5 天扣租金 －5,000；加节费记「其他」；后来增加的附墙记「附墙」。我方收入、应付税点按合同主体的参数自动算（租金、进出场费才扣税点、算分成）。', 'S', height=48)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 10, 'C': 9, 'D': 12, 'E': 26, 'F': 7, 'G': 8, 'H': 14, 'I': 14, 'J': 14, 'K': 7, 'L': 7, 'M': 7,
                'N': 12, 'O': 11, 'P': 12, 'Q': 30, 'R': 12, 'S': 12})
    heads(ws, 3, 'A', ['日期', '合同编号', '项目', '金额\n(扣为负)', '说明', '年月', '设备编号', '设备类型', '合同主体', '应收对象',
                       '增值税率', '我方分成', '税点', '我方收入', '应付税点', '扣税点后', '问题提示', '不含税金额', '其他额外收入'], height=36)
    for r in range(R0, TZ1 + 1):
        inp(ws, r, 'A', None, DATE); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D', None, MONEY); inp(ws, r, 'E')
        pos = f'MATCH($B{r},合同,0)'
        g = f'$B{r}=""'
        auto(ws, r, 'F', '=' + ym(f'$A{r}'), INT)
        for c, nm_ in (('G', '合同设备'), ('H', '合同设备类型'), ('I', '合同主体用'), ('J', '合同应收对象')):
            auto(ws, r, c, f'=IF({g},"",IFERROR(INDEX({nm_},{pos})&"",""))')
        for c, nm_, dflt in (('K', '合同税率', 0), ('L', '合同分成', 1), ('M', '合同税点', 0)):
            auto(ws, r, c, f'=IF({g},{dflt},IFERROR(N(INDEX({nm_},{pos})),{dflt}))', '0.0%')
        d = f'N($D{r})'
        auto(ws, r, 'N', f'=IF($C{r}="租金",{d}/(1+K{r})*L{r},IF($C{r}="进出场费",{d}/(1+K{r}),{d}))', MONEY)
        auto(ws, r, 'O', f'=IF(OR($C{r}="租金",$C{r}="进出场费"),{d}*M{r},0)', MONEY)
        auto(ws, r, 'P', f'=N{r}-O{r}', MONEY)
        auto(ws, r, 'R', f'=IF(OR($C{r}="租金",$C{r}="进出场费"),{d}/(1+K{r}),0)', MONEY)
        auto(ws, r, 'S', f'=IF(OR($C{r}="租金",$C{r}="进出场费",$C{r}="维保",$C{r}="附墙"),0,N{r})', MONEY)
        auto(ws, r, 'Q', codechain([
            (f'NOT(ISNUMBER($A{r}))', '缺日期'),
            (f'$B{r}=""', '缺合同编号'),
            (f'ISNA({pos})', '合同编号不在租赁合同'),
            (f'ISNA(MATCH($C{r},{arr(TZ_ITEMS)},0))', '项目选 租金／进出场费／维保／附墙／其他'),
            (f'N($D{r})=0', '缺金额'),
            (f'$A{r}<开账日期', '日期在开账日期以前'),
        ], empty_if=f'AND($A{r}="",$B{r}="",N($D{r})=0)'))
    tip_rules(ws, 'Q', R0, TZ1)
    dv_list(ws, '=L_合同', f'B{R0}:B{TZ1}')
    dv_list(ws, ','.join(TZ_ITEMS), f'C{R0}:C{TZ1}')
    ws.auto_filter.ref = f'A3:S{TZ1}'


# ===================================================================== 资金流水
def _zj(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'{CO} 资金流水（所有银行、现金、微信、个人卡混合登记）', 'Y')
    note(ws, '一行一笔，按日期往下记，收入、支出只填一边；每行自动算这个账户记完这笔的余额。类别从收支类别选（类型决定怎么记）：收客户或合作方的钱选「收租金/收款」、往来单位要选；'
             '付成本费用直接选类别（维修保养、燃油电力…），设备编号、合同编号能填就填（设备收益表按这个分）；付「费用登记」里欠的钱选「付供应商款」。'
             '买设备「购置设备」；借款「借入款／归还借款」（借款编号要填），利息「资金利息」；自己账户互转「内部转账」，对方账户要填。灰色列自动。', 'Y', height=60)
    ws.freeze_panes = 'D4'
    widths(ws, {'A': 11, 'B': 11, 'C': 13, 'D': 16, 'E': 9, 'F': 10, 'G': 26, 'H': 12, 'I': 12, 'J': 11, 'K': 8, 'L': 8,
                'M': 10, 'N': 14, 'O': 13, 'P': 30, 'Q': 8, 'R': 7, 'S': 7, 'T': 6, 'U': 13, 'V': 12, 'W': 8, 'X': 5, 'Y': 9})
    heads(ws, 3, 'A', ['日期', '账户', '类别', '往来单位', '设备编号', '合同编号', '摘要', '收入', '支出', '对方账户\n(内部转账)',
                       '借款编号', '经办人', '凭证号', '备注', '本账户余额', '问题提示', '类型', '年月', '账户类型', '公/私',
                       '设备类型', '净额', '借款类型', '对方账户有效', '设备(用)'], height=36)
    for r in range(R0, ZJ1 + 1):
        inp(ws, r, 'A', None, DATE)
        for c in 'BCDEFG':
            inp(ws, r, c)
        inp(ws, r, 'H', None, MONEY); inp(ws, r, 'I', None, MONEY)
        for c in 'JKLMN':
            inp(ws, r, c)
        tr = f'$Q$4:$Q{r},"内部转账"'
        bal = (f'INDEX(账户期初,MATCH($B{r},账户,0))+SUMIFS($H$4:$H{r},$B$4:$B{r},$B{r})-SUMIFS($I$4:$I{r},$B$4:$B{r},$B{r})'
               f'+SUMIFS($I$4:$I{r},$J$4:$J{r},$B{r},{tr})-SUMIFS($H$4:$H{r},$J$4:$J{r},$B{r},{tr})')
        auto(ws, r, 'O', f'=IF($B{r}="","",IFERROR({bal},""))', MONEY)
        auto(ws, r, 'Q', f'=IF($S{r}="","",IF($C{r}="","待查",IFERROR(INDEX(类别类型,MATCH($C{r},类别,0))&"","待查")))')
        auto(ws, r, 'R', '=' + ym(f'$A{r}'), INT)
        auto(ws, r, 'S', f'=IF($B{r}="","",IFERROR(INDEX(账户类型,MATCH($B{r},账户,0))&"",""))')
        auto(ws, r, 'T', f'=IF($B{r}="","",IFERROR(INDEX(账户公私,MATCH($B{r},账户,0))&"",""))')
        auto(ws, r, 'Y', f'=IF($E{r}<>"",$E{r}&"",IF($F{r}<>"",IFERROR(INDEX(合同设备,MATCH($F{r},合同,0))&"",""),""))')
        auto(ws, r, 'U', f'=IF($Y{r}="","",IFERROR(INDEX(设备类型列,MATCH($Y{r},设备,0))&"",""))')
        auto(ws, r, 'V', f'=N($H{r})-N($I{r})', MONEY)
        auto(ws, r, 'W', f'=IF($K{r}="","",IFERROR(INDEX(借款类型,MATCH($K{r},借款,0))&"",""))')
        auto(ws, r, 'X', f'=IF($J{r}="",0,IF(ISNUMBER(MATCH($J{r},账户,0)),1,0))', INT)
        t = f'$Q{r}'
        auto(ws, r, 'P', codechain([
            (f'NOT(ISNUMBER($A{r}))', '日期没填或不是日期'),
            (f'$A{r}<开账日期', '日期在开账日期以前（开账前的余额填在期初）'),
            (f'$B{r}=""', '缺账户'),
            (f'$S{r}=""', '账户不在基础资料'),
            (f'$C{r}=""', '缺类别（这笔先算待查）'),
            (f'ISNA(MATCH($C{r},类别,0))', '类别不在收支类别（这笔先算待查）'),
            (f'AND(N($H{r})<>0,N($I{r})<>0)', '收入、支出只填一边'),
            (f'N($H{r})+N($I{r})=0', '缺金额'),
            (f'AND({t}="内部转账",$J{r}="")', '内部转账要填对方账户'),
            (f'AND($J{r}<>"",$J{r}=$B{r})', '对方账户不能是本账户'),
            (f'AND($J{r}<>"",ISNA(MATCH($J{r},账户,0)))', '对方账户不在基础资料'),
            (f'AND($J{r}<>"",{t}<>"内部转账")', '填了对方账户的话，类别要选内部转账'),
            (f'AND(OR({t}="收款",{t}="付款",{t}="往来"),$D{r}="")', '收款、付款、往来要选往来单位'),
            (f'AND($D{r}<>"",ISNA(MATCH($D{r},往来,0)))', '往来单位不在往来单位表'),
            (f'AND(OR({t}="借入",{t}="还款"),$K{r}="")', '借款要填借款编号（先在借款表登记）'),
            (f'AND($K{r}<>"",ISNA(MATCH($K{r},借款,0)))', '借款编号不在借款表'),
            (f'AND($E{r}<>"",ISNA(MATCH($E{r},设备,0)))', '设备编号不在设备台账'),
            (f'AND($F{r}<>"",ISNA(MATCH($F{r},合同,0)))', '合同编号不在租赁合同'),
            (f'AND({t}="收入",N($I{r})<>0)', '注意：收入类别记在支出（退款可以，其他请看一下）'),
            (f'AND(OR({t}="成本",{t}="费用"),N($H{r})<>0)', '注意：成本费用记在收入（退回可以，其他请看一下）'),
            (f'AND(N($O{r})<0,$S{r}<>"个人代付")', '注意：余额为负：期初没填或漏记收入'),
        ], empty_if=f'AND($A{r}="",$B{r}="",N($H{r})=0,N($I{r})=0)'))
    tip_rules(ws, 'P', R0, ZJ1)
    ws.auto_filter.ref = f'A3:Y{ZJ1}'
    dv_list(ws, '=L_账户', f'B{R0}:B{ZJ1}'); dv_list(ws, '=L_账户', f'J{R0}:J{ZJ1}')
    dv_list(ws, '=L_类别', f'C{R0}:C{ZJ1}')
    dv_list(ws, '=L_往来', f'D{R0}:D{ZJ1}')
    dv_list(ws, '=L_设备', f'E{R0}:E{ZJ1}')
    dv_list(ws, '=L_合同', f'F{R0}:F{ZJ1}')
    dv_list(ws, '=L_借款', f'K{R0}:K{ZJ1}')


# ===================================================================== 费用登记
def _fy(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'{CO} 费用登记（发生了还没付的成本费用：记应付）', 'N')
    note(ws, '跟原来的成本明细一样：日期、费用类别、设备、项目、摘要、金额、凭证号。这里登记的是「发生了、还没付钱」的（例如配件供应商月结、检测费挂账、工资月底计提），会记应付给「应付给」那一栏的单位；'
             '以后付钱在资金流水记「付供应商款」。当场就付掉的费用只在资金流水记，这里不要再记，免得重复。设备折旧自动算，不用登记。', 'N', height=48)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 13, 'C': 9, 'D': 10, 'E': 16, 'F': 26, 'G': 12, 'H': 11, 'I': 16, 'J': 7, 'K': 7, 'L': 13, 'M': 30, 'N': 9})
    heads(ws, 3, 'A', ['日期', '费用类别', '设备编号', '合同编号', '应付给\n(往来单位)', '摘要', '金额(元)', '凭证号', '备注',
                       '年月', '类型', '设备类型', '问题提示', '设备(用)'], height=36)
    for r in range(R0, FY1 + 1):
        inp(ws, r, 'A', None, DATE)
        for c in 'BCDEF':
            inp(ws, r, c)
        inp(ws, r, 'G', None, MONEY); inp(ws, r, 'H'); inp(ws, r, 'I')
        auto(ws, r, 'J', '=' + ym(f'$A{r}'), INT)
        auto(ws, r, 'K', f'=IF($B{r}="","",IFERROR(INDEX(类别类型,MATCH($B{r},类别,0))&"","?"))')
        auto(ws, r, 'N', f'=IF($C{r}<>"",$C{r}&"",IF($D{r}<>"",IFERROR(INDEX(合同设备,MATCH($D{r},合同,0))&"",""),""))')
        auto(ws, r, 'L', f'=IF($N{r}="","",IFERROR(INDEX(设备类型列,MATCH($N{r},设备,0))&"",""))')
        auto(ws, r, 'M', codechain([
            (f'NOT(ISNUMBER($A{r}))', '日期没填或不是日期'),
            (f'$A{r}<开账日期', '日期在开账日期以前（开账前欠的填往来单位期初应付）'),
            (f'$B{r}="设备折旧"', '设备折旧按设备台账自动算，不用登记'),
            (f'$B{r}=""', '缺费用类别'),
            (f'$K{r}="?"', '费用类别不在收支类别'),
            (f'AND($K{r}<>"成本",$K{r}<>"费用")', '这里只登记成本、费用（收付款在资金流水记）'),
            (f'N($G{r})=0', '缺金额'),
            (f'$E{r}=""', '要填应付给谁（没付的钱欠谁）'),
            (f'ISNA(MATCH($E{r},往来,0))', '应付给的单位不在往来单位'),
            (f'AND($C{r}<>"",ISNA(MATCH($C{r},设备,0)))', '设备编号不在设备台账'),
            (f'AND($D{r}<>"",ISNA(MATCH($D{r},合同,0)))', '合同编号不在租赁合同'),
        ], empty_if=f'AND($A{r}="",$B{r}="",N($G{r})=0)'))
    tip_rules(ws, 'M', R0, FY1)
    ws.auto_filter.ref = f'A3:N{FY1}'
    dv_list(ws, '=L_类别', f'B{R0}:B{FY1}')
    dv_list(ws, '=L_设备', f'C{R0}:C{FY1}')
    dv_list(ws, '=L_合同', f'D{R0}:D{FY1}')
    dv_list(ws, '=L_往来', f'E{R0}:E{FY1}')


# ===================================================================== 借款
def _jk(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 借款（银行贷款、融资、个人借款）', 'N')
    note(ws, '每笔借款一行，借款编号自己编（例如 J01）。借入、还本金在资金流水记「借入款／归还借款」，借款编号填这里的编号；利息在资金流水记「资金利息」。'
             '开账以前借的，「开账时余额」填开账那天还欠的本金。开账以后分期买设备没付完的钱不用在这里记，资产负债表自动算应付设备款；'
             '开账以前买的设备还欠的钱，在往来单位填期初应付，付的时候记「付供应商款」。', 'N', height=48)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 9, 'B': 16, 'C': 10, 'D': 11, 'E': 11, 'F': 13, 'G': 8, 'H': 13, 'I': 20, 'J': 13, 'K': 13, 'L': 13, 'M': 8, 'N': 30})
    heads(ws, 3, 'A', ['借款编号', '贷款方', '类型', '借入日期', '到期日期', '本金', '年利率', '开账时余额', '备注', '借入\n(资金流水)',
                       '已还本金', '当前余额', '状态', '问题提示'], height=36)
    zj = q(ZJ)
    Z = lambda c: f'{zj}${ZJc[c]}${R0}:${ZJc[c]}${ZJ1}'
    for r in range(R0, JK1 + 1):
        inp(ws, r, 'A'); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D', None, DATE); inp(ws, r, 'E', None, DATE)
        inp(ws, r, 'F', None, MONEY); inp(ws, r, 'G', None, '0.00%'); inp(ws, r, 'H', None, MONEY); inp(ws, r, 'I')
        g = f'A{r}=""'
        auto(ws, r, 'J', f'=IF({g},0,SUMIFS({Z("inc")},{Z("loan")},A{r},{Z("type")},"借入")-SUMIFS({Z("out")},{Z("loan")},A{r},{Z("type")},"借入"))', MONEY)
        auto(ws, r, 'K', f'=IF({g},0,SUMIFS({Z("out")},{Z("loan")},A{r},{Z("type")},"还款")-SUMIFS({Z("inc")},{Z("loan")},A{r},{Z("type")},"还款"))', MONEY)
        auto(ws, r, 'L', f'=IF({g},0,N(H{r})+J{r}-K{r})', MONEY)
        auto(ws, r, 'M', f'=IF({g},"",IF(ABS(L{r})<0.005,IF(J{r}+N(H{r})>0,"已还清","未借入"),"未还清"))')
        auto(ws, r, 'N', codechain([
            (f'A{r}=""', '缺借款编号'),
            (f'COUNTIF($A${R0}:$A${JK1},A{r})>1', '借款编号重复了'),
            (f'ISNA(MATCH(C{r},{arr(LOAN_KINDS)},0))', '类型选 短期借款 或 长期借款'),
            (f'NOT(ISNUMBER(D{r}))', '缺借入日期'),
            (f'AND(N(H{r})<>0,D{r}>=开账日期)', '开账以后借的，开账时余额不用填（借入记资金流水）'),
            (f'L{r}<-0.005', '还的本金比借的多'),
            (f'AND(D{r}<开账日期,N(H{r})=0,J{r}=0)', '注意：开账前借的，开账时余额要填'),
        ], empty_if=f'AND(A{r}="",B{r}="",N(F{r})=0,N(H{r})=0)'))
    tip_rules(ws, 'N', R0, JK1)
    dv_list(ws, ','.join(LOAN_KINDS), f'C{R0}:C{JK1}')
    total(ws, JK1 + 1, 'A', '合计')
    for c in 'BCDEGIM':
        total(ws, JK1 + 1, c)
    for c in 'FHJKL':
        total(ws, JK1 + 1, c, f'=SUM({c}{R0}:{c}{JK1})', MONEY)


# ===================================================================== 期初余额
def _qc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 期初余额（开账那天其他项目的余额；未分配利润自动倒算）', 'K')
    note(ws, '资金账户（基础资料）、应收应付和其他往来（往来单位）、设备（设备台账，开账前已提折旧自动算）、借款（借款表）的期初在各自的表填，这里不要重复；'
             '这里只填其他的：例如实收资本、应交税费、应付职工薪酬（这里的数一直不变）。以后要在资金流水付掉的期初欠款（税、工资），请在往来单位加一个单位（例如 税务局、员工工资）填期初应付，付的时候记「付供应商款」。'
             '借方、贷方填一边。右边是开账汇总，未分配利润＝资产－负债－实收资本，自动倒算。', 'K', height=60)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 14, 'B': 18, 'C': 13, 'D': 13, 'E': 20, 'F': 28, 'G': 2, 'H': 30, 'I': 15})
    heads(ws, 3, 'A', ['项目', '单位／说明', '借方余额', '贷方余额', '备注', '问题提示'])
    for r in range(R0, QC1 + 1):
        inp(ws, r, 'A'); inp(ws, r, 'B'); inp(ws, r, 'C', None, MONEY); inp(ws, r, 'D', None, MONEY); inp(ws, r, 'E')
        auto(ws, r, 'F', codechain([
            (f'A{r}=""', '缺项目'),
            (f'ISNA(MATCH(A{r},{arr(QC_ITEMS)},0))', '项目从下拉选'),
            (f'AND(N(C{r})<>0,N(D{r})<>0)', '借方、贷方只填一边'),
            (f'N(C{r})+N(D{r})=0', '缺金额'),
        ], empty_if=f'AND(A{r}="",N(C{r})=0,N(D{r})=0)'))
    tip_rules(ws, 'F', R0, QC1)
    dv_list(ws, ','.join(QC_ITEMS), f'A{R0}:A{QC1}')
    total(ws, QC1 + 1, 'A', '合计'); total(ws, QC1 + 1, 'B'); total(ws, QC1 + 1, 'E'); total(ws, QC1 + 1, 'F')
    total(ws, QC1 + 1, 'C', f'=SUM(C{R0}:C{QC1})', MONEY); total(ws, QC1 + 1, 'D', f'=SUM(D{R0}:D{QC1})', MONEY)
    section(ws, 3, '开账汇总（借方为正）', 'H')
    jc, wl, sb, jk = q(JC), q(WL), q(SB), q(JK)
    S = lambda c: f'{sb}${SBc[c]}${R0}:${SBc[c]}${SB1}'
    lines = [
        ('资金账户期初（个人代付为负）', f'=SUM({jc}${ACCc["open"]}${ACC0}:${ACCc["open"]}${ACC1})'),
        ('往来单位期初应收', f'=SUM({wl}$E${R0}:$E${WL1})'),
        ('往来单位期初应付（减）', f'=-SUM({wl}$F${R0}:$F${WL1})'),
        ('往来单位期初其他往来', f'=SUM({wl}$G${R0}:$G${WL1})'),
        ('设备开账净值（原值－已提折旧）', f'=SUMPRODUCT({S("open")},{S("cost")}-{S("base")})'),
        ('借款开账余额（减）', f'=-SUM({jk}$H${R0}:$H${JK1})'),
        ('本表借方－贷方', f'=SUM(C{R0}:C{QC1})-SUM(D{R0}:D{QC1})'),
    ]
    for i, (lab, f) in enumerate(lines):
        plain(ws, 4 + i, 'H', lab); auto(ws, 4 + i, 'I', f, MONEY)
    last = 4 + len(lines)
    assert last == QC_RE
    total(ws, last, 'H', '＝未分配利润（倒算，贷方）'); total(ws, last, 'I', f'=SUM(I4:I{last - 1})', MONEY)
