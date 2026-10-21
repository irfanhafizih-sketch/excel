"""Build A083-1_录入本.xlsx (entry book) for the 4S stores (广汽传祺、广汽埃安、红旗): one shared input book, every row belongs to a
store (or 公共 = split by weights); vehicles are tracked one by one (车架号) from 入库 to 销售, 配套, 返利, 收款 and 融资还款."""
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout83 import *
from presets83 import *


def q(sheet):
    return f"'{sheet}'!"


def arr(items):
    return '{' + ','.join(f'"{x}"' if isinstance(x, str) else str(x) for x in items) + '}'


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


def ymf(ref):
    """年月 as a number (0 when there is no date, so SUMPRODUCT in the report never meets text)"""
    return f'IF(ISNUMBER({ref}),YEAR({ref})*100+MONTH({ref}),0)'


def share(store_ref, k, w=None):
    """份额 of store k (1..3) for a row whose 门店 cell is store_ref: the store itself, or 公共 / blank → weights"""
    w = w or f'默认权重{k}'
    return f'IF(ISNUMBER(MATCH({store_ref},门店,0)),IF({store_ref}=INDEX(门店,{k}),1,0),{w})'


def party_ok(x):
    return f'ISNUMBER(MATCH({x},往来,0))'


def store_ok(x):
    return f'ISNUMBER(MATCH({x},门店,0))'


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC]); _cx(s[CX]); _lb(s[LB]); _wl(s[WL]); _qw(s[QW]); _qc(s[QC]); _zj(s[ZJ]); _vh(s[VH]); _xs(s[XS]); _pt(s[PT])
    _sh(s[SH]); _pj(s[PJ]); _pd(s[PD]); _fl(s[FL]); _fy(s[FY]); _gd(s[GD]); _tx(s[TX])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 80
    rng = lambda sh, c, r0, r1: f'{q(sh)}${c}${r0}:${c}${r1}'
    jc = q(JC)
    names = {'公司名': f'{jc}$B${SET["name"]}', '开账日期': f'{jc}$B${SET["open"]}', '开账序': f'{jc}$C${SET["open"]}',
             '试驾月数': f'{jc}$B${SET["demo_m"]}', '试驾残值率': f'{jc}$B${SET["demo_r"]}', '提示': f"{q(MSG)}$A$2:$A$600"}
    st1 = ST0 + N_ST - 1
    names['门店'] = rng(JC, STc['name'], ST0, st1)
    for i in range(N_ST):
        names[f'默认权重{i + 1}'] = f'{jc}${ST_W}${ST0 + i}'
    for k, c in (('账户', 'name'), ('账户类型', 'type'), ('账户期初', 'open')):
        names[k] = rng(JC, ACCc[c], ACC0, ACC1)
    names['车型'] = rng(CX, CXc['model'], R0, CX1)
    names['车型品牌'] = rng(CX, CXc['brand'], R0, CX1)
    names['品牌'] = rng(CX, BRc['name'], BR0, BR1)
    names['品牌厂家'] = rng(CX, BRc['maker'], BR0, BR1)
    names['类别'] = rng(LB, LBc['name'], R0, LB1)
    names['类别类型'] = rng(LB, LBc['typ_u'], R0, LB1)
    names['类别现金流'] = rng(LB, LBc['cf_u'], R0, LB1)
    for i in range(N_ST):
        names[f'类别权重{i + 1}'] = rng(LB, LBc[f'w{i + 1}'], R0, LB1)
    names['往来'] = rng(WL, WLc['name'], R0, WL1)
    names['往来类型'] = rng(WL, WLc['kind'], R0, WL1)
    for k, c in (('车架号', 'vin'), ('车辆门店', 'store'), ('车辆有效', 'ok'), ('车辆入库日期', 'date'), ('车辆试驾日期', 'demo_date'),
                 ('车辆成本', 'cost'), ('车辆品牌', 'brand'), ('车辆车型', 'model'), ('车辆单车返利', 'fl_amt'), ('车辆配套收入', 'pt_rev'),
                 ('车辆配套成本', 'pt_cost'), ('车辆配套返佣', 'pt_reb')):
        names[k] = rng(VH, VHc[c], R0, VH1)
    for k, c in (('销售车架号', 'vin'), ('销售有效车架号', 'vin_ok'), ('销售日期', 'date'), ('销售付款单位', 'payer_u'), ('销售成交价', 'price')):
        names[k] = rng(XS, XSc[c], R0, XS1)
    for k, c in (('流水车架号', 'vin'), ('流水类型', 'type'), ('流水净额', 'net')):
        names[k] = rng(ZJ, ZJc[c], R0, ZJ1)
    for k, c in (('配套车架号', 'vin'), ('配套收入', 'rev'), ('配套成本', 'cost'), ('配套返佣', 'reb'), ('配套有效', 'ok')):
        names[k] = rng(PT, PTc[c], R0, PT1)
    for k, c in (('返利车架号', 'vin'), ('返利金额', 'amt'), ('返利有效', 'ok')):
        names[k] = rng(FL, FLc[c], R0, FL1)

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_门店': f"{jc}${ST_LIST}${ST0}:${ST_LIST}${ST0 + N_ST}", 'L_店': f"{jc}${ST_LIST}${ST0}:${ST_LIST}${ST0 + N_ST - 1}",
                  'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(LB, LBc['name'], R0, LB1), 'L_往来': dyn(WL, WLc['name'], R0, WL1),
                  'L_车型': dyn(CX, CXc['model'], R0, CX1), 'L_品牌': dyn(CX, BRc['name'], BR0, BR1)})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 4S 店 · 基础资料（录入本）', 'T')
    note(ws, '淡黄格手填、灰格自动。开账日期＝开始用这套帐的日子，所有期初（账户、往来、库存车、配件库存、资产）都按这一天填。门店：几家店（品牌）分开核算，'
             '店名可以改；分摊权重＝门店填「公共」的费用按这个比例分（例如按面积或人数）。资金账户：同一个账户几家店共用的，期初按店分开填（合计＝账上的钱）。'
             '库龄、融资到期的提醒天数，试驾车折旧月数和残值率，公共费用分给销售部的比例（门店经营分析、保本测算用）都在左边设。', 'T', height=72)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 26, 'B': 13, 'C': 7, 'D': 12, 'E': 6, 'F': 12, 'G': 14, 'H': 9, 'I': 24, 'J': 2, 'K': 9, 'L': 7,
                'M': 14, 'N': 9, 'O': 13, 'P': 13, 'Q': 13, 'R': 13, 'S': 13, 'T': 26})
    for c, t in (('A', '公司设置'), ('D', '门店'), ('M', '资金账户')):
        section(ws, 3, t, c)
    heads(ws, 4, 'A', ['项目', '内容'])
    vals = {'open': (OPEN_DATE, DATE), 'age1': (90, INT), 'age2': (180, INT), 'due': (7, INT), 'demo_m': (48, INT), 'demo_r': (0.05, '0%'),
            'sales_r': (0.6, '0%')}
    for key, r in SET.items():
        plain(ws, r, 'A', SET_LABELS[key])
        v, fmt = vals.get(key, (None, None))
        inp(ws, r, 'B', v, fmt)
    helper(ws, SET['open'], 'C', f'=IF(ISNUMBER(B{SET["open"]}),YEAR(B{SET["open"]})*12+MONTH(B{SET["open"]})-1,0)', INT)
    c = ws.cell(SET['sales_r'] + 2, 1, '试驾车：车辆台账填了转试驾车日期，就从库存车转成固定资产，下个月开始按上面的月数、残值率提折旧，卖掉时算资产处置。')
    c.font = F_NOTE
    c = ws.cell(SET['sales_r'] + 3, 1, '公共费用分给销售部的比例：其余的分给售后部（门店经营分析、单车分摊费用用；不影响利润表）。')
    c.font = F_NOTE
    # -- 门店
    S = STc
    heads(ws, 4, 'D', ['门店名称', '代号', '主营品牌', '配件精品\n开账库存', '分摊权重', '备注'], height=36)
    head(ws, 4, ST_W, '权重(用)', helper=True)
    head(ws, 4, ST_LIST, '门店下拉', helper=True)
    st1 = ST0 + N_ST - 1
    for i, r in enumerate(range(ST0, st1 + 1)):
        st = STORES[i]
        inp(ws, r, S['name'], st[0])
        auto(ws, r, S['code'], st[1])
        inp(ws, r, S['brand'], st[2])
        inp(ws, r, S['inv0'], st[3], MONEY)
        inp(ws, r, S['ratio'], st[4], '0.##')
        inp(ws, r, S['note'], st[5])
        helper(ws, r, ST_W, f'=IF(SUM(${S["ratio"]}${ST0}:${S["ratio"]}${st1})>0,N({S["ratio"]}{r})/SUM(${S["ratio"]}${ST0}:${S["ratio"]}${st1}),1/{N_ST})', '0.0%')
        helper(ws, r, ST_LIST, f'={S["name"]}{r}&""')
    helper(ws, st1 + 1, ST_LIST, PUB)
    dv_list(ws, '=L_品牌', f'{S["brand"]}{ST0}:{S["brand"]}{st1}')
    cf_bad(ws, f'{S["name"]}{ST0}:{S["name"]}{st1}',
           f'OR({S["name"]}{ST0}="",{S["name"]}{ST0}="{PUB}",COUNTIF(${S["name"]}${ST0}:${S["name"]}${st1},{S["name"]}{ST0})>1)')
    c = ws.cell(st1 + 1, col(S['name']), '门店名称不能空、不能重复、不能叫「公共」；配件精品开账库存＝开账那天配件、精品、油品的库存成本。')
    c.font = F_NOTE
    # -- 资金账户
    A = ACCc
    heads(ws, 4, 'M', ['账户名称', '类型'])
    for i, c_ in enumerate(('o1', 'o2', 'o3')):
        head(ws, 4, A[c_], f'={S["name"]}{ST0 + i}&"期初"')
    heads(ws, 4, A['open'], ['期初合计', '当前余额', '备注'])
    zj = q(ZJ)
    Z = lambda c_: f'{zj}${ZJc[c_]}${R0}:${ZJc[c_]}${ZJ1}'
    for i, r in enumerate(range(ACC0, ACC1 + 1)):
        a = ACCOUNTS[i] if i < len(ACCOUNTS) else (None,) * 3
        inp(ws, r, A['name'], a[0]); inp(ws, r, A['type'], a[1])
        for c_ in ('o1', 'o2', 'o3'):
            inp(ws, r, A[c_], None, MONEY)
        inp(ws, r, A['note'], a[2])
        n = f'{A["name"]}{r}'
        auto(ws, r, A['open'], f'=N({A["o1"]}{r})+N({A["o2"]}{r})+N({A["o3"]}{r})', MONEY)
        tr = f'{Z("type")},"内部转账"'
        auto(ws, r, A['bal'], f'=IF({n}="","",{A["open"]}{r}+SUMIFS({Z("inc")},{Z("acct")},{n})-SUMIFS({Z("out")},{Z("acct")},{n})'
                              f'+SUMIFS({Z("out")},{Z("peer")},{n},{tr})-SUMIFS({Z("inc")},{Z("peer")},{n},{tr}))', MONEY)
    total(ws, ACC_TOTAL, A['name'], '合计')
    total(ws, ACC_TOTAL, A['type'])
    total(ws, ACC_TOTAL, A['note'])
    for c_ in ('o1', 'o2', 'o3', 'open', 'bal'):
        total(ws, ACC_TOTAL, A[c_], f'=SUM({A[c_]}{ACC0}:{A[c_]}{ACC1})', MONEY)
    dv_list(ws, ','.join(ACC_TYPES), f'{A["type"]}{ACC0}:{A["type"]}{ACC1}')
    cf_bad(ws, f'{A["name"]}{ACC0}:{A["name"]}{ACC1}', f'AND({A["name"]}{ACC0}<>"",COUNTIF(${A["name"]}${ACC0}:${A["name"]}${ACC1},{A["name"]}{ACC0})>1)')


# ===================================================================== 车型品牌
def _cx(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 车型、品牌（车辆台账按车型认品牌，品牌对到厂家）', 'K')
    note(ws, '左边车型表：一个车型一行（同一车型不同配置、颜色在车辆台账填）；已经放了广汽传祺、广汽埃安、红旗的常见车型，没有的往下加，名称要跟车辆台账一样。'
             '右边品牌表：每个品牌的厂家（提车、付车款、返利的往来单位），厂家名称要跟往来单位一样。', 'K', height=48)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 11, 'B': 16, 'C': 8, 'D': 12, 'E': 20, 'F': 26, 'G': 2, 'H': 11, 'I': 20, 'J': 24, 'K': 26})
    C = CXc
    heads(ws, 3, 'A', ['品牌', '车型', '能源类型', '指导价', '备注', '问题提示'])
    for i, r in enumerate(range(R0, CX1 + 1)):
        m = MODELS[i] if i < len(MODELS) else (None,) * 3
        inp(ws, r, C['brand'], m[0]); inp(ws, r, C['model'], m[1]); inp(ws, r, C['energy'], m[2]); inp(ws, r, C['price'], None, MONEY)
        inp(ws, r, C['note'])
        auto(ws, r, C['tip'], codechain([
            (f'B{r}=""', '缺车型'),
            (f'COUNTIF($B${R0}:$B${CX1},B{r})>1', '车型重复了'),
            (wild(f'B{r}'), WILD_MSG),
            (f'A{r}=""', '缺品牌'),
            (f'ISNA(MATCH(A{r},品牌,0))', '品牌不在右边的品牌表'),
        ], empty_if=f'AND(A{r}="",B{r}="")'))
    tip_rules(ws, C['tip'], R0, CX1)
    dv_list(ws, '=L_品牌', f'A{R0}:A{CX1}')
    dv_list(ws, ','.join(ENERGY), f'C{R0}:C{CX1}')
    B = BRc
    heads(ws, 3, B['name'], ['品牌', '厂家（往来单位）', '备注', '问题提示'])
    for i, r in enumerate(range(BR0, BR1 + 1)):
        b = BRANDS[i] if i < len(BRANDS) else (None,) * 3
        inp(ws, r, B['name'], b[0]); inp(ws, r, B['maker'], b[1]); inp(ws, r, B['note'], b[2])
        n, mk = f'{B["name"]}{r}', f'{B["maker"]}{r}'
        auto(ws, r, B['tip'], codechain([
            (f'{n}=""', '缺品牌'),
            (f'COUNTIF(${B["name"]}${BR0}:${B["name"]}${BR1},{n})>1', '品牌重复了'),
            (f'{mk}=""', '缺厂家'),
            (f'ISNA(MATCH({mk},往来,0))', '厂家不在往来单位（先加进往来单位，类型选厂家）'),
        ], empty_if=f'AND({n}="",{mk}="")'))
    tip_rules(ws, B['tip'], BR0, BR1)
    dv_list(ws, '=L_往来', f'{B["maker"]}{BR0}:{B["maker"]}{BR1}')


# ===================================================================== 收支类别
def _lb(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 收支类别（资金台帐、运营费用选这里；类型决定怎么记）', 'J')
    note(ws, '类型：收入、费用＝算利润（费用按「利润表归属」放到销售费用、管理费用、财务费用、税金及附加；「部门」给门店经营分析用：销售部、售后部，公共的按基础资料的比例分）；'
             '收款＝收客户、金融机构、保险公司的钱（冲应收）；付款＝付厂家车款、供应商、服务方的钱（冲应付）；收返利返佣＝厂家返利、保险金融返佣到账；往来＝押金、保证金、借支；'
             '借入、还款＝借款和库存融资；资产购置、资产处置、股东投入、分红、内部转账。现金流量项目空着＝按类型自动；工资、税费要选对应的项目。新类别往下面空行加，类型一定要选。', 'J', height=72)
    ws.freeze_panes = 'B4'
    widths(ws, {'A': 14, 'B': 10, 'C': 10, 'D': 6, 'E': 26, 'F': 7, 'G': 7, 'H': 7, 'I': 34, 'J': 30, 'K': 8, 'L': 11, 'M': 9, 'N': 6, 'O': 6,
                'P': 7, 'Q': 7, 'R': 7})
    heads(ws, 3, 'A', ['类别', '类型', '利润表归属', '部门', '现金流量项目\n(空＝按类型)'], height=36)
    for i in range(N_ST):
        head(ws, 3, LBc[f'p{i + 1}'], f"={q(JC)}${STc['name']}${ST0 + i}&\"权重\"")
    heads(ws, 3, LBc['note'], ['说明', '问题提示'])
    for c, t in (('typ_u', '类型(用)'), ('key', '利润表行'), ('grp_u', '归属(用)'), ('dept_u', '部门(用)'), ('cf_u', '现金流(用)'),
                 ('w1', '份额1'), ('w2', '份额2'), ('w3', '份额3')):
        head(ws, 3, LBc[c], t, helper=True)
    cf_names = [x[1] for x in CF_ITEMS]
    by_type = arr([CF_BY_TYPE.get(t, 0) for t in LB_TYPES])
    for i, r in enumerate(range(R0, LB1 + 1)):
        c = CATEGORIES[i] if i < len(CATEGORIES) else (None,) * 6
        inp(ws, r, 'A', c[0]); inp(ws, r, 'B', c[1]); inp(ws, r, 'C', c[2]); inp(ws, r, 'D', c[3]); inp(ws, r, 'E', c[4])
        for k in ('F', 'G', 'H'):
            inp(ws, r, k, None, '0.##')
        inp(ws, r, 'I', c[5])
        auto(ws, r, 'J', codechain([
            (f'A{r}=""', '缺类别名称'),
            (f'COUNTIF($A${R0}:$A${LB1},A{r})>1', '类别重复了'),
            (wild(f'A{r}'), WILD_MSG),
            (f'ISNA(MATCH(B{r},{arr(LB_TYPES)},0))', '类型不对（从下拉选；这个类别先算待查）'),
            (f'AND(E{r}<>"",ISNA(MATCH(E{r},{arr(cf_names)},0)))', '现金流量项目不对（从下拉选）'),
            (f'OR(N(F{r})<0,N(G{r})<0,N(H{r})<0)', '分摊权重不能是负数'),
            (f'AND(B{r}="费用",ISNA(MATCH(C{r},{arr(EXP_GROUPS)},0)))', '注意：费用没选利润表归属，先算管理费用'),
        ], empty_if=f'AND(A{r}="",B{r}="")'))
        helper(ws, r, 'K', f'=IF(A{r}="","",IF(ISNUMBER(MATCH(B{r},{arr(LB_TYPES)},0)),B{r}&"","待查"))')
        helper(ws, r, 'M', f'=IF(K{r}="费用",IF(ISNUMBER(MATCH(C{r},{arr(EXP_GROUPS)},0)),C{r}&"","管理费用"),IF(K{r}="收入","收入",""))')
        helper(ws, r, 'L', f'=IF(M{r}="","",M{r}&"#"&COUNTIFS($M${R0}:M{r},M{r}))')
        helper(ws, r, 'N', f'=IF(OR(K{r}="费用",K{r}="收入"),IF(ISNUMBER(MATCH(D{r},{arr(DEPTS)},0)),D{r}&"","公共"),"")')
        helper(ws, r, 'O', f'=IF(OR(K{r}="",K{r}="待查"),0,IFERROR(MATCH(E{r},{arr(cf_names)},0),INDEX({by_type},MATCH(K{r},{arr(LB_TYPES)},0))))', INT)
        tot = f'(N(F{r})+N(G{r})+N(H{r}))'
        for k, (src, dst) in enumerate(zip('FGH', 'PQR'), 1):
            helper(ws, r, dst, f'=IF({tot}>0,N({src}{r})/{tot},默认权重{k})', '0.0%')
    tip_rules(ws, 'J', R0, LB1)
    dv_list(ws, ','.join(LB_TYPES), f'B{R0}:B{LB1}')
    dv_list(ws, ','.join(EXP_GROUPS), f'C{R0}:C{LB1}')
    dv_list(ws, ','.join(DEPTS), f'D{R0}:D{LB1}')
    dv_list(ws, ','.join(cf_names), f'E{R0}:E{LB1}')


# ===================================================================== 往来单位
def _wl(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 往来单位（厂家、客户、金融机构、保险公司、供应商、服务方、员工）', 'H')
    note(ws, '类型决定资产负债表放哪：客户、二级网点、金融机构、保险公司的货款余额为正＝应收账款，为负＝预收账款（定金）；厂家、供应商、服务方为负＝应付账款，为正＝预付账款；'
             '员工为负＝应付职工薪酬。新车零售客户不用一个个建：销售出库付款单位空着就记在「零售客户」（按车架号对账）；售后的散客记在「售后散客」，这两个别删。'
             '厂家要在品牌一栏选品牌（厂家往来表按这个汇总）。名称不能重复，不能有 * ? ~。', 'H', height=60)
    ws.freeze_panes = 'B4'
    widths(ws, {'A': 26, 'B': 9, 'C': 10, 'D': 10, 'E': 13, 'F': 8, 'G': 30, 'H': 30})
    heads(ws, 3, 'A', ['名称', '类型', '品牌\n(厂家填)', '联系人', '电话', '账期(天)', '备注', '问题提示'], height=36)
    for i, r in enumerate(range(R0, WL1 + 1)):
        p = PARTIES[i] if i < len(PARTIES) else (None,) * 4
        inp(ws, r, 'A', p[0]); inp(ws, r, 'B', p[1]); inp(ws, r, 'C', p[2]); inp(ws, r, 'D'); inp(ws, r, 'E'); inp(ws, r, 'F', None, INT)
        inp(ws, r, 'G', p[3])
        auto(ws, r, 'H', codechain([
            (f'A{r}=""', '缺名称'),
            (f'COUNTIF($A${R0}:$A${WL1},A{r})>1', '名称重复了'),
            (wild(f'A{r}'), WILD_MSG),
            (f'ISNA(MATCH(B{r},{arr(WL_KINDS)},0))', '类型从下拉选（厂家／客户／二级网点／金融机构／保险公司／供应商／服务方／员工／个人／其他）'),
            (f'AND(B{r}="厂家",ISNA(MATCH(C{r},品牌,0)))', '注意：厂家没选品牌（厂家往来表按品牌汇总）'),
        ], empty_if=f'AND(A{r}="",B{r}="")'))
    tip_rules(ws, 'H', R0, WL1)
    dv_list(ws, ','.join(WL_KINDS), f'B{R0}:B{WL1}')
    dv_list(ws, '=L_品牌', f'C{R0}:C{WL1}')
    ws.auto_filter.ref = f'A3:H{WL1}'


# ===================================================================== 期初往来
def _qw(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 期初往来（开账那天每家店跟每个单位的余额）', 'H')
    note(ws, '一个门店、一个单位一行。货款余额：正数＝对方欠我们（客户没付的车款、售后款，或预付给厂家的车款），负数＝我们欠对方（欠厂家、供应商的，或客户交的定金）；'
             '返利返佣未收＝厂家返利、保险金融返佣还没到账的；其他往来：正数＝对方欠我们（押金、保证金、借支），负数＝我们欠对方；融资借款余额＝欠银行、金融公司的库存融资、承兑、借款（正数）。'
             '开账前提的车如果有融资，融资余额填在这里（车辆台账的融资只记开账以后的）。', 'H', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 10, 'B': 26, 'C': 14, 'D': 13, 'E': 14, 'F': 14, 'G': 22, 'H': 30})
    heads(ws, 3, 'A', ['门店', '往来单位', '货款余额\n(+对方欠 −欠对方)', '返利返佣\n未收', '其他往来\n(+对方欠 −欠对方)', '融资借款余额\n(欠对方)', '备注', '问题提示'],
          height=40)
    for r in range(R0, QW1 + 1):
        inp(ws, r, 'A'); inp(ws, r, 'B')
        for c in 'CDEF':
            inp(ws, r, c, None, MONEY)
        inp(ws, r, 'G')
        auto(ws, r, 'H', codechain([
            (f'A{r}=""', '缺门店'),
            (f'NOT({store_ok(f"A{r}")})', '门店不对（要选一家店，不能填公共）'),
            (f'B{r}=""', '缺往来单位'),
            (f'NOT({party_ok(f"B{r}")})', '往来单位不在往来单位表'),
            (f'COUNTIFS($A${R0}:$A${QW1},A{r},$B${R0}:$B${QW1},B{r})>1', '同一个门店、单位填了两行'),
        ], empty_if=f'AND(A{r}="",B{r}="",N(C{r})=0,N(D{r})=0,N(E{r})=0,N(F{r})=0)'))
    tip_rules(ws, 'H', R0, QW1)
    dv_list(ws, '=L_店', f'A{R0}:A{QW1}')
    dv_list(ws, '=L_往来', f'B{R0}:B{QW1}')
    total(ws, QW1 + 1, 'A', '合计'); total(ws, QW1 + 1, 'B'); total(ws, QW1 + 1, 'G'); total(ws, QW1 + 1, 'H')
    for c in 'CDEF':
        total(ws, QW1 + 1, c, f'=SUM({c}{R0}:{c}{QW1})', MONEY)


# ===================================================================== 期初余额
def _qc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 期初余额（其他项目，按店；各店未分配利润自动倒算）', 'M')
    note(ws, '资金账户（基础资料）、往来（期初往来）、库存车（车辆台账里开账前入库、开账时还没卖的）、试驾车、配件精品库存（基础资料门店）、固定资产、长期待摊的期初在各自的表填，这里不要重复；'
             '这里只填其他的：其他应收、应付工资、应交税费、其他应付、实收资本，按店填。右边是各店开账汇总，未分配利润＝资产－负债－实收资本，自动倒算。', 'M', height=48)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 16, 'B': 5, 'C': 13, 'D': 13, 'E': 13, 'F': 13, 'G': 20, 'H': 2, 'I': 34, 'J': 14, 'K': 14, 'L': 14, 'M': 14})
    heads(ws, 3, 'A', ['项目', '方向'])
    for i, c in enumerate('CDE'):
        head(ws, 3, c, f"={q(JC)}${STc['name']}${ST0 + i}&\"\"")
    heads(ws, 3, 'F', ['合计', '备注'])
    for i, (item, side) in enumerate(QC_ITEMS):
        r = QC0 + i
        auto(ws, r, 'A', item); auto(ws, r, 'B', side)
        for c in 'CDE':
            inp(ws, r, c, None, MONEY)
        auto(ws, r, 'F', f'=N(C{r})+N(D{r})+N(E{r})', MONEY)
        inp(ws, r, 'G')
    head(ws, 3, 'I', '开账汇总（借方为正）')
    for i, c in enumerate('JKL'):
        head(ws, 3, c, f"={q(JC)}${STc['name']}${ST0 + i}&\"\"")
    head(ws, 3, 'M', '合计')
    jc, qw, gd, tx, vh = q(JC), q(QW), q(GD), q(TX), q(VH)
    QWr = lambda c: f'{qw}${QWc[c]}${R0}:${QWc[c]}${QW1}'
    G = lambda c: f'{gd}${GDc[c]}${R0}:${GDc[c]}${GD1}'
    T = lambda c: f'{tx}${TXc[c]}${R0}:${TXc[c]}${TX1}'
    V = lambda c: f'{vh}${VHc[c]}${R0}:${VHc[c]}${VH1}'
    stn = lambda k: f'{jc}${STc["name"]}${ST0 + k - 1}'
    demo_before = f'(ISNUMBER({V("demo_date")})*({V("demo_mi")}<开账序)*({V("demo_mi")}>0))'
    lines = [
        ('资金账户期初（个人代付为负）', lambda k: f'=SUM({jc}${ACCc["o" + str(k)]}${ACC0}:${ACCc["o" + str(k)]}${ACC1})'),
        ('期初往来（货款＋返利返佣＋其他－融资借款）', lambda k: f'=SUMIFS({QWr("h")},{QWr("store")},{stn(k)})+SUMIFS({QWr("r")},{QWr("store")},{stn(k)})'
                                                   f'+SUMIFS({QWr("o")},{QWr("store")},{stn(k)})-SUMIFS({QWr("l")},{QWr("store")},{stn(k)})'),
        ('整车库存（开账前入库、开账时还在）', lambda k: f'=SUMPRODUCT({V("open")},({V("st_i")}={k})*(1-{demo_before}),{V("cost")})'),
        ('试驾车净值（开账时）', lambda k: f'=SUMPRODUCT({V("open")},({V("st_i")}={k})*{demo_before},{V("cost")}-{V("dbase")})'),
        ('配件精品库存（开账）', lambda k: f'=N({jc}${STc["inv0"]}${ST0 + k - 1})'),
        ('固定资产净值（开账时）', lambda k: f'=SUMPRODUCT({G("open")},{G("p" + str(k))},{G("cost")}-{G("base")})'),
        ('长期待摊未摊（开账时）', lambda k: f'=SUMPRODUCT({T("open")},{T("p" + str(k))},{T("cost")}-{T("base")})'),
        ('本表借方－贷方', lambda k: f'=SUMIFS({"CDE"[k - 1]}${QC0}:{"CDE"[k - 1]}${QC1},$B${QC0}:$B${QC1},"借")'
                                f'-SUMIFS({"CDE"[k - 1]}${QC0}:{"CDE"[k - 1]}${QC1},$B${QC0}:$B${QC1},"贷")'),
    ]
    for i, (lab, f) in enumerate(lines):
        r = QC_SUM0 + i
        plain(ws, r, 'I', lab)
        for k, c in enumerate('JKL', 1):
            auto(ws, r, c, f(k), MONEY)
        auto(ws, r, 'M', f'=SUM(J{r}:L{r})', MONEY)
    last = QC_SUM0 + len(lines)
    assert last == QC_RE, last
    total(ws, last, 'I', '＝未分配利润（倒算，贷方）')
    for c in 'JKLM':
        total(ws, last, c, f'=SUM({c}{QC_SUM0}:{c}{last - 1})', MONEY)


# ===================================================================== 资金台帐
def _zj(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'{CO} 资金台帐（所有账户收支混合登记，每一行即时算这个账户的余额）', 'AC')
    note(ws, '一行一笔，收入、支出只填一边，填完右边马上算出这个账户的余额。门店：这笔钱是哪家店的；几家店一起的填「公共」（按分摊权重分）；空着又填了车架号的，按这台车的门店。'
             '类别决定怎么记：收客户款、付厂家车款、付供应商款、收返利返佣、往来、借入、还款要选往来单位；车款、按揭放款、这台车的融资还款请填车架号（单车核算按车架号算已收、融资已还）。'
             '自己账户互转（存现、POS 结算到银行、转保证金）选「内部转账」填对方账户；店和店之间结算再填对方门店。灰色列自动。', 'AC', height=72)
    ws.freeze_panes = 'E4'
    widths(ws, {'A': 11, 'B': 9, 'C': 12, 'D': 13, 'E': 18, 'F': 19, 'G': 8, 'H': 24, 'I': 13, 'J': 13, 'K': 12, 'L': 9, 'M': 10, 'N': 14,
                'O': 14, 'P': 30, 'Q': 9, 'R': 7, 'S': 12, 'T': 6, 'U': 6, 'V': 6, 'W': 12, 'X': 12, 'Y': 12, 'Z': 5, 'AA': 5, 'AB': 5, 'AC': 8})
    heads(ws, 3, 'A', ['日期', '门店\n(公共＝分摊)', '账户', '类别', '往来单位', '车架号', '经办人', '摘要', '收入', '支出', '对方账户\n(内部转账)',
                       '对方门店\n(店间结算)', '单据号', '备注', '本账户余额', '问题提示', '类型', '年月', '净额', '份额1', '份额2', '份额3',
                       '店1金额', '店2金额', '店3金额', '对方有效', '对方店序', '现金流', '门店(用)'], height=40)
    for i, c in enumerate(('T', 'U', 'V')):
        head(ws, 3, c, f"={q(JC)}${STc['name']}${ST0 + i}&\"份额\"")
    for i, c in enumerate(('W', 'X', 'Y')):
        head(ws, 3, c, f"={q(JC)}${STc['name']}${ST0 + i}&\"金额\"")
    for c in ('Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC'):
        ws[f'{c}3'].font, ws[f'{c}3'].fill = F_HELPER, FILL_HELPER
    for r in range(R0, ZJ1 + 1):
        inp(ws, r, 'A', None, DATE)
        for c in 'BCDEFGH':
            inp(ws, r, c)
        inp(ws, r, 'I', None, MONEY); inp(ws, r, 'J', None, MONEY)
        for c in 'KLMN':
            inp(ws, r, c)
        tr = f'$Q$4:$Q{r},"内部转账"'
        bal = (f'INDEX(账户期初,MATCH($C{r},账户,0))+SUMIFS($I$4:$I{r},$C$4:$C{r},$C{r})-SUMIFS($J$4:$J{r},$C$4:$C{r},$C{r})'
               f'+SUMIFS($J$4:$J{r},$K$4:$K{r},$C{r},{tr})-SUMIFS($I$4:$I{r},$K$4:$K{r},$C{r},{tr})')
        auto(ws, r, 'O', f'=IF($C{r}="","",IFERROR({bal},""))', MONEY)
        rawt = f'INDEX(类别类型,MATCH($D{r},类别,0))'
        helper(ws, r, 'Q', f'=IF($C{r}="","",IF(ISNA(MATCH($C{r},账户,0)),"",IF($D{r}="","待查",IFERROR({rawt}&"","待查"))))')
        helper(ws, r, 'R', '=' + ymf(f'$A{r}'), INT)
        helper(ws, r, 'S', f'=IF($Q{r}="",0,N($I{r})-N($J{r}))', MONEY)
        helper(ws, r, 'AC', f'=IF($B{r}<>"",$B{r}&"",IF($F{r}<>"",IFERROR(INDEX(车辆门店,MATCH($F{r},车架号,0))&"",""),""))')
        for k, c in enumerate(('T', 'U', 'V'), 1):
            w = f'IFERROR(INDEX(类别权重{k},MATCH($D{r},类别,0)),默认权重{k})'
            helper(ws, r, c, f'=IF($Q{r}="",0,{share(f"$AC{r}", k, w)})', '0.0%')
        for c, sc in (('W', 'T'), ('X', 'U'), ('Y', 'V')):
            helper(ws, r, c, f'=$S{r}*{sc}{r}', MONEY)
        helper(ws, r, 'Z', f'=IF($K{r}="",0,IF(ISNUMBER(MATCH($K{r},账户,0)),1,0))', INT)
        helper(ws, r, 'AA', f'=IF($L{r}="",0,IFERROR(MATCH($L{r},门店,0),0))', INT)
        sign = f'IF($S{r}>=0,3,7)'
        helper(ws, r, 'AB', f'=IF(OR($Q{r}="",$Q{r}="内部转账"),0,IF($Q{r}="待查",{sign},IFERROR(IF(INDEX(类别现金流,MATCH($D{r},类别,0))=0,{sign},'
                            f'INDEX(类别现金流,MATCH($D{r},类别,0))),{sign})))', INT)
        t = f'$Q{r}'
        auto(ws, r, 'P', codechain([
            (f'NOT(ISNUMBER($A{r}))', '日期没填或不是日期'),
            (f'$A{r}<开账日期', '日期在开账日期以前（开账前的余额填在期初）'),
            (f'$C{r}=""', '缺账户'),
            (f'ISNA(MATCH($C{r},账户,0))', '账户不在基础资料（这笔不算）'),
            (f'$D{r}=""', '缺类别（这笔先算待查）'),
            (f'ISNA(MATCH($D{r},类别,0))', '类别不在收支类别（这笔先算待查）'),
            (f'AND(N($I{r})<>0,N($J{r})<>0)', '收入、支出只填一边'),
            (f'N($I{r})+N($J{r})=0', '缺金额'),
            (f'AND($B{r}<>"",$B{r}<>"{PUB}",ISNA(MATCH($B{r},门店,0)))', '门店不对（从下拉选，几家店一起的填「公共」）'),
            (f'AND({t}="内部转账",$K{r}="")', '内部转账要填对方账户'),
            (f'AND($K{r}<>"",ISNA(MATCH($K{r},账户,0)))', '对方账户不在基础资料'),
            (f'AND($K{r}<>"",$K{r}=$C{r},$L{r}="")', '对方账户不能是本账户（店间结算才填同一个账户＋对方门店）'),
            (f'AND($K{r}<>"",{t}<>"内部转账")', '填了对方账户的话，类别要选内部转账'),
            (f'AND($L{r}<>"",ISNA(MATCH($L{r},门店,0)))', '对方门店不对'),
            (f'AND($L{r}<>"",{t}<>"内部转账")', '对方门店只在内部转账（店间结算）填'),
            (f'AND(OR({t}="收款",{t}="付款",{t}="收返利返佣",{t}="往来",{t}="借入",{t}="还款"),$E{r}="")', '收款、付款、返利返佣、往来、借款要选往来单位'),
            (f'AND($E{r}<>"",ISNA(MATCH($E{r},往来,0)))', '往来单位不在往来单位表'),
            (f'AND($F{r}<>"",ISNA(MATCH($F{r},车架号,0)))', '车架号不在车辆台账'),
            (f'AND($AC{r}="",{t}<>"内部转账")', '注意：门店没选，按公共比例分到各店'),
            (f'AND({t}="收入",N($J{r})<>0)', '注意：收入类别记在支出（退款可以，其他请看一下）'),
            (f'AND({t}="费用",N($I{r})<>0)', '注意：费用类别记在收入（退回可以，其他请看一下）'),
            (f'AND(N($O{r})<0,IFERROR(INDEX(账户类型,MATCH($C{r},账户,0)),"")<>"个人代付")', '注意：余额为负：期初没填或漏记收入'),
        ], empty_if=f'AND($A{r}="",$C{r}="",N($I{r})=0,N($J{r})=0)'))
    tip_rules(ws, 'P', R0, ZJ1)
    ws.auto_filter.ref = f'A3:AC{ZJ1}'
    dv_list(ws, '=L_门店', f'B{R0}:B{ZJ1}'); dv_list(ws, '=L_店', f'L{R0}:L{ZJ1}')
    dv_list(ws, '=L_账户', f'C{R0}:C{ZJ1}'); dv_list(ws, '=L_账户', f'K{R0}:K{ZJ1}')
    dv_list(ws, '=L_类别', f'D{R0}:D{ZJ1}')
    dv_list(ws, '=L_往来', f'E{R0}:E{ZJ1}')


# ===================================================================== 车辆台账
def _vh(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 车辆台账（一台车一行：采购入库、融资、转试驾车；卖掉在销售出库登记）', 'Y')
    note(ws, '提车入库就登记：入库日期、门店、车型（品牌自动）、配置颜色、车架号、采购价（含税）；厂家空着＝品牌表里的厂家（记应付厂家车款）；附加成本（运费、加装）算进这台车的成本，付给谁空着＝厂家。'
             '库存融资（厂家金融、银行承兑、银行融资）：填融资机构、金额、到期日、年利率，融资日期空着＝入库日期：厂家的车款由机构代付，变成欠机构的借款；卖车后还融资在资金台帐记「归还借款」并填车架号。'
             '展车、试驾车：填转试驾车日期，从库存转成固定资产按月折旧，卖掉时按资产处置算。开账前就有的车也登记（开账时还在的算期初库存），它们的应付、融资余额填在期初往来。', 'Y', height=72)
    ws.freeze_panes = 'F4'
    V = VHc
    widths(ws, {'A': 11, 'B': 9, 'C': 13, 'D': 16, 'E': 19, 'F': 14, 'G': 16, 'H': 13, 'I': 10, 'J': 12, 'K': 9, 'L': 14, 'M': 13, 'N': 11, 'O': 11,
                'P': 7, 'Q': 11, 'R': 16, 'S': 10, 'T': 13, 'U': 11, 'V': 10, 'W': 12, 'X': 12, 'Y': 30})
    heads(ws, 3, 'A', ['入库日期', '门店', '车型', '配置、颜色', '车架号(VIN)', '发动机号／合格证', '厂家\n(空＝品牌的厂家)', '采购价\n(含税)', '附加成本',
                       '附加成本付给\n(空＝厂家)', '资金方式', '融资机构', '融资金额', '融资日期\n(空＝入库)', '融资到期日', '年利率', '转试驾车\n日期', '备注',
                       '品牌', '采购成本', '销售日期', '状态', '融资已还', '融资未还', '问题提示'], height=40)
    for k, t in (('ok', '有效'), ('ym', '入库年月'), ('maker_u', '厂家(用)'), ('extra_u', '附加付给'), ('srow', '销售行'), ('sym', '销售年月'),
                 ('fin_ym', '融资年月'), ('demo_ym', '试驾年月'), ('open', '开账时在'), ('pt_rev', '配套收入'), ('pt_cost', '配套成本'),
                 ('pt_reb', '配套返佣'), ('fl_amt', '单车返利'), ('recv', '已收(车架号)'), ('st_i', '店序'), ('demo_mi', '试驾月序'),
                 ('fin_d', '融资日期'), ('dmdep', '试驾月折旧'), ('dbase', '开账前试驾折旧'), ('sale_mi', '销售月序'), ('dm_s0', '试驾起提'),
                 ('dm_n', '试驾要提月数'), ('dm_last', '试驾末月'), ('dm_adj', '试驾末月差额'), ('dm_end', '试驾止提'), ('demo_pl', '试驾车处置损益'),
                 ('sprice', '成交价'), ('is_demo', '是试驾车'), ('post', '入库记账'), ('fpost', '融资记账')):
        head(ws, 3, V[k], t, helper=True)
        ws.column_dimensions[V[k]].width = 9
    zj = lambda k: f"{q(ZJ)}${ZJc[k]}${R0}:${ZJc[k]}${ZJ1}"
    for r in range(R0, VH1 + 1):
        c = lambda k: f'${V[k]}{r}'
        inp(ws, r, 'A', None, DATE)
        for k in 'BCDEFG':
            inp(ws, r, k)
        inp(ws, r, 'H', None, MONEY); inp(ws, r, 'I', None, MONEY); inp(ws, r, 'J'); inp(ws, r, 'K'); inp(ws, r, 'L')
        inp(ws, r, 'M', None, MONEY); inp(ws, r, 'N', None, DATE); inp(ws, r, 'O', None, DATE); inp(ws, r, 'P', None, '0.00%')
        inp(ws, r, 'Q', None, DATE); inp(ws, r, 'R')
        vin = c('vin')
        auto(ws, r, V['brand'], f'=IF($C{r}="","",IFERROR(INDEX(车型品牌,MATCH($C{r},车型,0))&"",""))')
        auto(ws, r, V['cost'], f'=IF({vin}="",0,N($H{r})+N($I{r}))', MONEY)
        helper(ws, r, V['maker_u'], f'=IF($G{r}<>"",$G{r}&"",IFERROR(INDEX(品牌厂家,MATCH({c("brand")},品牌,0))&"",""))')
        helper(ws, r, V['extra_u'], f'=IF($J{r}<>"",$J{r}&"",{c("maker_u")})')
        helper(ws, r, V['st_i'], f'=IFERROR(MATCH($B{r},门店,0),0)', INT)
        ok = (f'AND(ISNUMBER($A{r}),{c("st_i")}>0,{vin}<>"",COUNTIF($E$3:E{r - 1},{vin})=0,{c("brand")}<>"",N($H{r})>0,'
              f'{party_ok(c("maker_u"))},OR(N($I{r})=0,{party_ok(c("extra_u"))}),OR(N($M{r})=0,{party_ok(f"$L{r}")}),'
              f'OR(NOT(ISNUMBER($Q{r})),$Q{r}>=$A{r}))')
        helper(ws, r, V['ok'], f'=IF({ok},1,0)', INT)
        helper(ws, r, V['ym'], '=' + ymf(f'$A{r}'), INT)
        helper(ws, r, V['srow'], f'=IF({vin}="",0,IFERROR(MATCH({vin},销售有效车架号,0),0))', INT)
        auto(ws, r, V['sale_date'], f'=IF({c("srow")}=0,"",INDEX(销售日期,{c("srow")}))', DATE)
        helper(ws, r, V['sym'], '=' + ymf(c('sale_date')), INT)
        helper(ws, r, V['fin_d'], f'=IF(N($M{r})=0,"",IF(ISNUMBER($N{r}),$N{r},$A{r}))', DATE)
        helper(ws, r, V['fin_ym'], '=' + ymf(c('fin_d')), INT)
        helper(ws, r, V['demo_ym'], '=' + ymf(f'$Q{r}'), INT)
        helper(ws, r, V['demo_mi'], f'=IF(ISNUMBER($Q{r}),YEAR($Q{r})*12+MONTH($Q{r})-1,0)', INT)
        helper(ws, r, V['open'], f'=IF(AND({c("ok")}=1,$A{r}<开账日期,OR({c("sale_date")}="",{c("sale_date")}>=开账日期)),1,0)', INT)
        helper(ws, r, V['dmdep'], f'=IF(OR({c("demo_mi")}=0,N(试驾月数)<=0),0,ROUND({c("cost")}*(1-N(试驾残值率))/试驾月数,2))', MONEY)
        helper(ws, r, V['dbase'], f'=IF(OR({c("demo_mi")}=0,{c("demo_mi")}>=开账序),0,MIN({c("cost")}*(1-N(试驾残值率)),'
                                  f'{c("dmdep")}*MAX(0,开账序-{c("demo_mi")}-1)))', MONEY)
        auto(ws, r, V['status'], f'=IF({c("ok")}=0,"",IF({c("sale_date")}<>"",IF(AND(ISNUMBER($Q{r}),$Q{r}<{c("sale_date")}),"试驾车已售","已售"),'
                                 f'IF(ISNUMBER($Q{r}),"试驾车","在库")))')
        auto(ws, r, V['fin_paid'], f'=IF({vin}="",0,-SUMIFS(流水净额,流水车架号,{vin},流水类型,"还款"))', MONEY)
        auto(ws, r, V['fin_left'], f'=IF(N($M{r})=0,0,N($M{r})-{c("fin_paid")})', MONEY)
        for k, src in (('pt_rev', '配套收入'), ('pt_cost', '配套成本'), ('pt_reb', '配套返佣')):
            helper(ws, r, V[k], f'=IF({vin}="",0,SUMIFS({src},配套车架号,{vin},配套有效,1))', MONEY)
        helper(ws, r, V['fl_amt'], f'=IF({vin}="",0,SUMIFS(返利金额,返利车架号,{vin},返利有效,1))', MONEY)
        helper(ws, r, V['recv'], f'=IF({vin}="",0,SUMIFS(流水净额,流水车架号,{vin},流水类型,"收款"))', MONEY)
        # 入账、融资、试驾车（折旧同固定资产：转试驾车的下个月起提，提满或卖掉为止，卖掉那个月照提）
        helper(ws, r, V['post'], f'=IF(AND({c("ok")}=1,$A{r}>=开账日期),1,0)', INT)
        helper(ws, r, V['fpost'], f'=IF(AND({c("ok")}=1,N($M{r})<>0,ISNUMBER({c("fin_d")})),IF({c("fin_d")}>=开账日期,1,0),0)', INT)
        helper(ws, r, V['sale_mi'], f'=IF(ISNUMBER({c("sale_date")}),YEAR({c("sale_date")})*12+MONTH({c("sale_date")})-1,{FAR})', INT)
        helper(ws, r, V['sprice'], f'=IF({c("srow")}=0,0,N(INDEX(销售成交价,{c("srow")})))', MONEY)
        helper(ws, r, V['is_demo'], f'=IF(AND({c("ok")}=1,{c("demo_mi")}>0,OR({c("sale_date")}="",IF(ISNUMBER($Q{r}),$Q{r}<{c("sale_date")},FALSE))),1,0)', INT)
        cap = f'({c("cost")}*(1-N(试驾残值率)))'
        helper(ws, r, V['dm_s0'], f'=IF({c("is_demo")}=0,0,MAX({c("demo_mi")}+1,开账序))', INT)
        helper(ws, r, V['dm_n'], f'=IF(OR({c("is_demo")}=0,{c("dmdep")}<=0),0,MAX(0,ROUNDUP(ROUND(({cap}-{c("dbase")})/{c("dmdep")},6)-0.01,0)))', INT)
        helper(ws, r, V['dm_last'], f'=IF({c("dm_n")}=0,0,{c("dm_s0")}+{c("dm_n")}-1)', INT)
        helper(ws, r, V['dm_adj'], f'=IF({c("dm_n")}=0,0,ROUND({cap}-{c("dbase")}-{c("dmdep")}*{c("dm_n")},2))', MONEY)
        helper(ws, r, V['dm_end'], f'=IF({c("dm_n")}=0,0,MIN({c("dm_last")},{c("sale_mi")}))', INT)
        acc_sale = (f'({c("dbase")}+{c("dmdep")}*MAX(0,{c("dm_end")}-{c("dm_s0")}+1)*({c("dm_n")}>0)'
                    f'+IF(AND({c("dm_n")}>0,{c("dm_last")}<={c("sale_mi")}),{c("dm_adj")},0))')
        helper(ws, r, V['demo_pl'], f'=IF(AND({c("is_demo")}=1,{c("srow")}>0),{c("sprice")}-({c("cost")}-{acc_sale}),0)', MONEY)
        auto(ws, r, V['tip'], codechain([
            (f'NOT(ISNUMBER($A{r}))', '入库日期没填或不是日期'),
            (f'{c("st_i")}=0', '门店不对（选一家店，不能填公共）'),
            (f'{vin}=""', '缺车架号'),
            (f'COUNTIF($E$3:E{r - 1},{vin})>0', '车架号重复了（这行不算）'),
            (f'$C{r}=""', '缺车型'),
            (f'{c("brand")}=""', '车型不在车型品牌表（品牌认不出来）'),
            (f'N($H{r})<=0', '缺采购价'),
            (f'{c("maker_u")}=""', '这个品牌在品牌表没填厂家'),
            (f'NOT({party_ok(c("maker_u"))})', '厂家不在往来单位'),
            (f'AND(N($I{r})<>0,NOT({party_ok(c("extra_u"))}))', '附加成本付给的单位不在往来单位'),
            (f'AND(N($M{r})<>0,$L{r}="")', '有融资金额要填融资机构'),
            (f'AND(N($M{r})<>0,NOT({party_ok(f"$L{r}")}))', '融资机构不在往来单位'),
            (f'AND(ISNUMBER($Q{r}),$Q{r}<$A{r})', '转试驾车日期早于入库日期'),
            (f'AND(OR($K{r}="厂家金融",$K{r}="银行承兑",$K{r}="银行融资"),N($M{r})=0)', '注意：资金方式是融资，没填融资金额'),
            (f'N($M{r})>N($H{r})+N($I{r})', '注意：融资金额比车价还多'),
            (f'AND(N($M{r})<>0,NOT(ISNUMBER($O{r})))', '注意：融资没填到期日（库存表不能提醒到期）'),
            (f'AND({c("sale_date")}<>"",{c("sale_date")}<开账日期)', '（开账以前已经卖掉的，不算）'),
            (f'AND(N($M{r})<>0,{c("fin_d")}<开账日期)', '（开账以前的融资：余额请填在期初往来的融资借款）'),
        ], empty_if=f'AND($A{r}="",$C{r}="",{vin}="",N($H{r})=0)'))
    tip_rules(ws, V['tip'], R0, VH1)
    dv_list(ws, '=L_店', f'B{R0}:B{VH1}')
    dv_list(ws, '=L_车型', f'C{R0}:C{VH1}')
    dv_list(ws, '=L_往来', f'G{R0}:G{VH1}'); dv_list(ws, '=L_往来', f'J{R0}:J{VH1}'); dv_list(ws, '=L_往来', f'L{R0}:L{VH1}')
    dv_list(ws, ','.join(FUNDS), f'K{R0}:K{VH1}')
    ws.auto_filter.ref = f'A3:{V["tip"]}{VH1}'


# ===================================================================== 销售出库
def _xs(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 销售出库（交车开票一台一行；门店、车型、成本按车架号从车辆台账带过来）', 'Q')
    note(ws, '销售日期＝交车（开票）日期，那天算新车收入、成本，记应收。付款单位空着＝「零售客户」（客户姓名写在客户栏，按车架号对账）；卖给二级网点、大客户的选那个往来单位。'
             '按揭的：贷款金额、贷款机构填了，这部分车款记机构应收（放款时资金台帐记收客户款，往来单位选机构，填车架号）。精品、保险、上牌、金融服务费等在配套业务登记。'
             '定金、首付、尾款都在资金台帐记「收客户款」（填车架号），单车核算自动算已收、未收。试驾车卖掉也在这登记，按资产处置算。', 'Q', height=60)
    ws.freeze_panes = 'C4'
    X = XSc
    widths(ws, {'A': 11, 'B': 19, 'C': 10, 'D': 16, 'E': 8, 'F': 9, 'G': 13, 'H': 12, 'I': 16, 'J': 16, 'K': 9, 'L': 10, 'M': 12, 'N': 13,
                'O': 12, 'P': 6, 'Q': 30})
    heads(ws, 3, 'A', ['销售日期', '车架号(VIN)', '客户姓名', '付款单位\n(空＝零售客户)', '销售类型', '销售顾问', '成交价\n(含税)', '其中贷款', '贷款机构',
                       '备注', '门店', '品牌', '车型', '采购成本', '前端毛利', '试驾车', '问题提示'], height=40)
    for k, t in (('ok', '有效'), ('ym', '年月'), ('vrow', '车辆行'), ('payer_u', '付款单位(用)'), ('vin_ok', '有效车架号'), ('fl', '单车返利'),
                 ('ptgp', '配套毛利'), ('comp', '综合毛利'), ('newsale', '新车销售')):
        head(ws, 3, X[k], t, helper=True)
    for r in range(R0, XS1 + 1):
        c = lambda k: f'${X[k]}{r}'
        inp(ws, r, 'A', None, DATE)
        for k in 'BCDEF':
            inp(ws, r, k)
        inp(ws, r, 'G', None, MONEY); inp(ws, r, 'H', None, MONEY); inp(ws, r, 'I'); inp(ws, r, 'J')
        helper(ws, r, X['vrow'], f'=IF($B{r}="",0,IFERROR(MATCH($B{r},车架号,0),0))', INT)
        v = lambda name: f'INDEX({name},{c("vrow")})'
        auto(ws, r, X['store'], f'=IF({c("vrow")}=0,"",{v("车辆门店")}&"")')
        auto(ws, r, X['brand'], f'=IF({c("vrow")}=0,"",{v("车辆品牌")}&"")')
        auto(ws, r, X['model'], f'=IF({c("vrow")}=0,"",{v("车辆车型")}&"")')
        auto(ws, r, X['cost'], f'=IF({c("vrow")}=0,0,N({v("车辆成本")}))', MONEY)
        auto(ws, r, X['demo'], f'=IF({c("vrow")}=0,0,IF(AND(ISNUMBER({v("车辆试驾日期")}),ISNUMBER($A{r})),IF({v("车辆试驾日期")}<$A{r},1,0),0))', INT)
        helper(ws, r, X['payer_u'], f'=IF($D{r}<>"",$D{r}&"","{RETAIL}")')
        ok = (f'AND(ISNUMBER($A{r}),$A{r}>=开账日期,{c("vrow")}>0,COUNTIF($B$3:B{r - 1},$B{r})=0,N($G{r})>0,{party_ok(c("payer_u"))},'
              f'N($H{r})<=N($G{r}),OR(N($H{r})=0,{party_ok(f"$I{r}")}))')
        helper(ws, r, X['ok'], f'=IF({c("vrow")}=0,0,IF(AND({ok},{v("车辆有效")}=1,$A{r}>={v("车辆入库日期")}),1,0))', INT)
        helper(ws, r, X['ym'], '=' + ymf(f'$A{r}'), INT)
        helper(ws, r, X['vin_ok'], f'=IF({c("ok")}=1,$B{r}&"","")')
        auto(ws, r, X['gp'], f'=IF(AND({c("ok")}=1,{c("demo")}=0),N($G{r})-{c("cost")},0)', MONEY)
        helper(ws, r, X['newsale'], f'=IF(AND({c("ok")}=1,{c("demo")}=0),1,0)', INT)
        helper(ws, r, X['fl'], f'=IF({c("newsale")}=0,0,N({v("车辆单车返利")}))', MONEY)
        helper(ws, r, X['ptgp'], f'=IF({c("newsale")}=0,0,N({v("车辆配套收入")})+N({v("车辆配套返佣")})-N({v("车辆配套成本")}))', MONEY)
        helper(ws, r, X['comp'], f'={c("gp")}+{c("fl")}+{c("ptgp")}', MONEY)
        auto(ws, r, X['tip'], codechain([
            (f'NOT(ISNUMBER($A{r}))', '销售日期没填或不是日期'),
            (f'$A{r}<开账日期', '销售日期在开账以前（开账前卖的不用记）'),
            (f'$B{r}=""', '缺车架号'),
            (f'{c("vrow")}=0', '车架号不在车辆台账（先在车辆台账登记这台车）'),
            (f'{v("车辆有效")}<>1', '这台车在车辆台账那行有问题（看那边的问题提示）'),
            (f'$A{r}<{v("车辆入库日期")}', '销售日期早于入库日期'),
            (f'COUNTIF($B$3:B{r - 1},$B{r})>0', '同一台车卖了两次（这行不算）'),
            (f'N($G{r})<=0', '缺成交价'),
            (f'NOT({party_ok(c("payer_u"))})', '付款单位不在往来单位'),
            (f'N($H{r})>N($G{r})', '贷款金额比成交价还多'),
            (f'AND(N($H{r})<>0,$I{r}="")', '有贷款要填贷款机构'),
            (f'AND(N($H{r})<>0,NOT({party_ok(f"$I{r}")}))', '贷款机构不在往来单位'),
            (f'{c("demo")}=1', '注意：这台是试驾车（转试驾车以后卖的），按资产处置算'),
            (f'AND($E{r}<>"",ISNA(MATCH($E{r},{arr(XS_KINDS)},0)))', '注意：销售类型不在下拉里'),
        ], empty_if=f'AND($A{r}="",$B{r}="",N($G{r})=0)'))
    tip_rules(ws, X['tip'], R0, XS1)
    dv_list(ws, '=L_往来', f'D{R0}:D{XS1}'); dv_list(ws, '=L_往来', f'I{R0}:I{XS1}')
    dv_list(ws, ','.join(XS_KINDS), f'E{R0}:E{XS1}')
    ws.auto_filter.ref = f'A3:{X["tip"]}{XS1}'


# ===================================================================== 配套业务
def _pt(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 配套业务（精品、装潢、保险、上牌、金融服务、延保、二手车）', 'P')
    note(ws, '一个项目一行：收入＝向客户收的（向谁收空着＝这台车的付款单位，没卖的＝零售客户）；成本＝付给服务方的（成本来源选「库存」＝用店里的精品配件，减配件精品库存）；'
             '返佣＝保险公司、金融公司给我们的佣金（记其他应收，到账时资金台帐记「收保险金融返佣」）。代收代付（例如代收购置税、上牌规费）收入、成本填一样，不算利润。'
             '有车架号的填车架号（门店空着按这台车，单车核算按车算配套毛利）。', 'P', height=60)
    ws.freeze_panes = 'D4'
    P = PTc
    widths(ws, {'A': 11, 'B': 9, 'C': 19, 'D': 10, 'E': 14, 'F': 9, 'G': 18, 'H': 12, 'I': 12, 'J': 8, 'K': 14, 'L': 11, 'M': 13, 'N': 14,
                'O': 9, 'P': 30})
    heads(ws, 3, 'A', ['日期', '门店\n(空＝车的)', '车架号', '客户姓名', '向谁收\n(空＝车的付款单位)', '项目', '内容', '收入\n(向客户收)', '成本',
                       '成本来源', '服务方\n(成本付给)', '返佣', '返佣单位', '备注', '门店(用)', '问题提示'], height=40)
    for k, t in (('ok', '有效'), ('ym', '年月'), ('vrow', '车辆行'), ('payer_u', '向谁收(用)'), ('stock', '用库存')):
        head(ws, 3, P[k], t, helper=True)
    for r in range(R0, PT1 + 1):
        c = lambda k: f'${P[k]}{r}'
        inp(ws, r, 'A', None, DATE)
        for k in 'BCDEFG':
            inp(ws, r, k)
        inp(ws, r, 'H', None, MONEY); inp(ws, r, 'I', None, MONEY); inp(ws, r, 'J'); inp(ws, r, 'K'); inp(ws, r, 'L', None, MONEY)
        inp(ws, r, 'M'); inp(ws, r, 'N')
        helper(ws, r, P['vrow'], f'=IF($C{r}="",0,IFERROR(MATCH($C{r},车架号,0),0))', INT)
        auto(ws, r, P['store_u'], f'=IF($B{r}<>"",$B{r}&"",IF({c("vrow")}>0,INDEX(车辆门店,{c("vrow")})&"",""))')
        helper(ws, r, P['payer_u'], f'=IF($E{r}<>"",$E{r}&"",IF($C{r}="","{RETAIL}",IFERROR(INDEX(销售付款单位,MATCH($C{r},销售有效车架号,0))&"","{RETAIL}")))')
        helper(ws, r, P['stock'], f'=IF($J{r}="库存",1,0)', INT)
        ok = (f'AND(ISNUMBER($A{r}),$A{r}>=开账日期,{store_ok(c("store_u"))},ISNUMBER(MATCH($F{r},{arr(PT_ITEMS)},0)),'
              f'N($H{r})+N($I{r})+N($L{r})<>0,OR(N($H{r})=0,{party_ok(c("payer_u"))}),OR(N($I{r})=0,{c("stock")}=1,{party_ok(f"$K{r}")}),'
              f'OR(N($L{r})=0,{party_ok(f"$M{r}")}),OR($C{r}="",{c("vrow")}>0))')
        helper(ws, r, P['ok'], f'=IF({ok},1,0)', INT)
        helper(ws, r, P['ym'], '=' + ymf(f'$A{r}'), INT)
        auto(ws, r, P['tip'], codechain([
            (f'NOT(ISNUMBER($A{r}))', '日期没填或不是日期'),
            (f'$A{r}<开账日期', '日期在开账以前（这行不算）'),
            (f'AND($C{r}<>"",{c("vrow")}=0)', '车架号不在车辆台账'),
            (f'{c("store_u")}=""', '缺门店（没车架号的要选门店）'),
            (f'NOT({store_ok(c("store_u"))})', '门店不对（选一家店）'),
            (f'ISNA(MATCH($F{r},{arr(PT_ITEMS)},0))', '项目从下拉选（精品／装潢／保险／上牌／金融服务／延保／二手车／其他）'),
            (f'N($H{r})+N($I{r})+N($L{r})=0', '缺金额（收入、成本、返佣至少填一个）'),
            (f'AND(N($H{r})<>0,NOT({party_ok(c("payer_u"))}))', '向谁收的单位不在往来单位'),
            (f'AND(N($I{r})<>0,{c("stock")}=0,$K{r}="")', '有成本要填服务方（用店里库存的，成本来源选「库存」）'),
            (f'AND(N($I{r})<>0,{c("stock")}=0,NOT({party_ok(f"$K{r}")}))', '服务方不在往来单位'),
            (f'AND(N($L{r})<>0,$M{r}="")', '有返佣要填返佣单位'),
            (f'AND(N($L{r})<>0,NOT({party_ok(f"$M{r}")}))', '返佣单位不在往来单位'),
            (f'AND($J{r}<>"",ISNA(MATCH($J{r},{arr(PT_SRC)},0)))', '注意：成本来源从下拉选（服务方／库存）'),
        ], empty_if=f'AND($A{r}="",$C{r}="",$F{r}="",N($H{r})=0,N($I{r})=0,N($L{r})=0)'))
    tip_rules(ws, P['tip'], R0, PT1)
    dv_list(ws, '=L_店', f'B{R0}:B{PT1}')
    dv_list(ws, '=L_往来', f'E{R0}:E{PT1}'); dv_list(ws, '=L_往来', f'K{R0}:K{PT1}'); dv_list(ws, '=L_往来', f'M{R0}:M{PT1}')
    dv_list(ws, ','.join(PT_ITEMS), f'F{R0}:F{PT1}')
    dv_list(ws, ','.join(PT_SRC), f'J{R0}:J{PT1}')
    ws.auto_filter.ref = f'A3:{P["tip"]}{PT1}'


# ===================================================================== 售后结算
def _sh(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 售后结算（维修、保养、钣喷、索赔、理赔；一张结算单一行，或按天按类型汇总一行）', 'T')
    note(ws, '结算的那天算售后收入：应收合计＝工时费＋配件费＋其他收费－优惠，记付费单位的应收（空着＝售后散客；保险理赔选保险公司，保修索赔选厂家）；当场收的钱在资金台帐记「收客户款」。'
             '配件成本＝这张单领用的配件成本（减配件精品库存，系统结算单上有），外协成本＝外加工、外包的（记应付外协单位）。维修类型选「内部」＝新车整备、PDI、试驾车保养等，'
             '不算收入，配件和外协成本记销售费用。台次空着＝1（按天汇总的填台次）。', 'T', height=60)
    ws.freeze_panes = 'D4'
    H = SHc
    widths(ws, {'A': 11, 'B': 9, 'C': 12, 'D': 10, 'E': 19, 'F': 10, 'G': 14, 'H': 9, 'I': 6, 'J': 11, 'K': 11, 'L': 10, 'M': 10, 'N': 12,
                'O': 11, 'P': 11, 'Q': 13, 'R': 9, 'S': 14, 'T': 30})
    heads(ws, 3, 'A', ['结算日期', '门店', '工单号', '车牌', '车架号', '客户', '付费单位\n(空＝售后散客)', '维修类型', '台次', '工时费', '配件费', '其他收费',
                       '优惠', '应收合计', '配件成本', '外协成本', '外协单位', '服务顾问', '备注', '问题提示'], height=40)
    for k, t in (('ok', '有效'), ('ym', '年月'), ('payer_u', '付费(用)'), ('inner', '内部'), ('cnt_u', '台次(用)')):
        head(ws, 3, H[k], t, helper=True)
    for r in range(R0, SH1 + 1):
        c = lambda k: f'${H[k]}{r}'
        inp(ws, r, 'A', None, DATE)
        for k in 'BCDEFGH':
            inp(ws, r, k)
        inp(ws, r, 'I', None, INT)
        for k in 'JKLM':
            inp(ws, r, k, None, MONEY)
        auto(ws, r, 'N', f'=N($J{r})+N($K{r})+N($L{r})-N($M{r})', MONEY)
        inp(ws, r, 'O', None, MONEY); inp(ws, r, 'P', None, MONEY); inp(ws, r, 'Q'); inp(ws, r, 'R'); inp(ws, r, 'S')
        helper(ws, r, H['payer_u'], f'=IF($G{r}<>"",$G{r}&"","{AFTER}")')
        helper(ws, r, H['inner'], f'=IF($H{r}="内部",1,0)', INT)
        helper(ws, r, H['cnt_u'], f'=IF($I{r}="",1,N($I{r}))', INT)
        ok = (f'AND(ISNUMBER($A{r}),$A{r}>=开账日期,{store_ok(f"$B{r}")},ISNUMBER(MATCH($H{r},{arr(SH_KINDS)},0)),'
              f'OR(N($N{r})<>0,N($O{r})<>0,N($P{r})<>0),OR({c("inner")}=1,{party_ok(c("payer_u"))}),OR(N($P{r})=0,{party_ok(f"$Q{r}")}))')
        helper(ws, r, H['ok'], f'=IF({ok},1,0)', INT)
        helper(ws, r, H['ym'], '=' + ymf(f'$A{r}'), INT)
        auto(ws, r, H['tip'], codechain([
            (f'NOT(ISNUMBER($A{r}))', '结算日期没填或不是日期'),
            (f'$A{r}<开账日期', '结算日期在开账以前（这行不算）'),
            (f'NOT({store_ok(f"$B{r}")})', '门店不对（选一家店）'),
            (f'ISNA(MATCH($H{r},{arr(SH_KINDS)},0))', '维修类型从下拉选'),
            (f'AND(N($N{r})=0,N($O{r})=0,N($P{r})=0)', '缺金额'),
            (f'AND({c("inner")}=0,NOT({party_ok(c("payer_u"))}))', '付费单位不在往来单位'),
            (f'AND(N($P{r})<>0,$Q{r}="")', '有外协成本要填外协单位'),
            (f'AND(N($P{r})<>0,NOT({party_ok(f"$Q{r}")}))', '外协单位不在往来单位'),
            (f'AND({c("inner")}=1,N($N{r})<>0)', '注意：内部的不算收入（应收合计不会记）'),
            (f'N($N{r})<0', '注意：应收合计是负数（优惠比收费还多）'),
        ], empty_if=f'AND($A{r}="",$B{r}="",$H{r}="",N($N{r})=0,N($O{r})=0,N($P{r})=0)'))
    tip_rules(ws, H['tip'], R0, SH1)
    dv_list(ws, '=L_店', f'B{R0}:B{SH1}')
    dv_list(ws, '=L_往来', f'G{R0}:G{SH1}'); dv_list(ws, '=L_往来', f'Q{R0}:Q{SH1}')
    dv_list(ws, ','.join(SH_KINDS), f'H{R0}:H{SH1}')
    ws.auto_filter.ref = f'A3:{H["tip"]}{SH1}'


# ===================================================================== 配件入库、配件盘点
def _pj(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 配件入库（配件、精品、油品采购；可以从系统导出整理后贴）', 'H')
    note(ws, '一张入库单一行（或按天汇总）：日期、门店、供应商（原厂件选厂家）、单号、类别、金额（含税）。记配件精品库存增加、应付供应商；付款在资金台帐记「付供应商款」。'
             '同一个供应商、同一个单号、同样金额的贴了两次，后面那行不算。', 'H', height=48)
    ws.freeze_panes = 'C4'
    J = PJc
    widths(ws, {'A': 11, 'B': 9, 'C': 18, 'D': 13, 'E': 8, 'F': 13, 'G': 18, 'H': 30})
    heads(ws, 3, 'A', ['日期', '门店', '供应商', '单号', '类别', '金额\n(含税)', '备注', '问题提示'], height=36)
    for k, t in (('ok', '有效'), ('ym', '年月')):
        head(ws, 3, J[k], t, helper=True)
    for r in range(R0, PJ1 + 1):
        inp(ws, r, 'A', None, DATE); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D'); inp(ws, r, 'E'); inp(ws, r, 'F', None, MONEY); inp(ws, r, 'G')
        dup = f'AND($D{r}<>"",COUNTIFS($C$3:C{r - 1},$C{r},$D$3:D{r - 1},$D{r},$F$3:F{r - 1},$F{r})>0)'
        helper(ws, r, J['ok'], f'=IF(AND(ISNUMBER($A{r}),$A{r}>=开账日期,{store_ok(f"$B{r}")},{party_ok(f"$C{r}")},N($F{r})<>0,NOT({dup})),1,0)', INT)
        helper(ws, r, J['ym'], '=' + ymf(f'$A{r}'), INT)
        auto(ws, r, J['tip'], codechain([
            (f'NOT(ISNUMBER($A{r}))', '日期没填或不是日期'),
            (f'$A{r}<开账日期', '日期在开账以前（开账时的库存填在基础资料门店）'),
            (f'NOT({store_ok(f"$B{r}")})', '门店不对（选一家店）'),
            (f'NOT({party_ok(f"$C{r}")})', '供应商不在往来单位'),
            (f'N($F{r})=0', '缺金额'),
            (dup, '（同一个供应商、单号、金额贴过了，这行不算）'),
            (f'AND($E{r}<>"",ISNA(MATCH($E{r},{arr(PJ_KINDS)},0)))', '注意：类别不在下拉里'),
        ], empty_if=f'AND($A{r}="",$B{r}="",$C{r}="",N($F{r})=0)'))
    tip_rules(ws, J['tip'], R0, PJ1)
    dv_list(ws, '=L_店', f'B{R0}:B{PJ1}')
    dv_list(ws, '=L_往来', f'C{R0}:C{PJ1}')
    dv_list(ws, ','.join(PJ_KINDS), f'E{R0}:E{PJ1}')


def _pd(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 配件盘点（每家店月底配件精品库存的成本金额：系统库存或盘点）', 'F')
    note(ws, '有登记的月份：月末库存按登记的，跟账面（月初＋入库－售后领用－配套领用）的差额算「配件盘点差异」（售后成本）。没登记的月份按账面算。'
             '一家店一个月一行，建议每月登记系统库存，至少季度末盘点登记一次。', 'F', height=48)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 10, 'B': 11, 'C': 14, 'D': 10, 'E': 24, 'F': 30})
    heads(ws, 3, 'A', ['门店', '月份\n(填哪天都可以)', '库存金额\n(成本)', '来源', '备注', '问题提示'], height=36)
    head(ws, 3, PDc['ym'], '年月', helper=True); head(ws, 3, PDc['dup'], '重复', helper=True)
    for r in range(R0, PD1 + 1):
        inp(ws, r, 'A'); inp(ws, r, 'B', None, 'yyyy-mm'); inp(ws, r, 'C', None, MONEY); inp(ws, r, 'D'); inp(ws, r, 'E')
        ok = f'AND(ISNUMBER($B{r}),{store_ok(f"$A{r}")},$C{r}<>"",ISNUMBER(N($C{r})))'
        helper(ws, r, PDc['ym'], f'=IF({ok},YEAR($B{r})*100+MONTH($B{r}),0)', INT)
        helper(ws, r, PDc['dup'], f'=IF($G{r}=0,0,COUNTIFS($A$3:$A{r - 1},$A{r},$G$3:$G{r - 1},$G{r}))', INT)
        auto(ws, r, 'F', codechain([
            (f'NOT({store_ok(f"$A{r}")})', '门店不对'),
            (f'NOT(ISNUMBER($B{r}))', '月份没填或不是日期'),
            (f'$C{r}=""', '缺库存金额'),
            (f'$H{r}>0', '同一家店同一个月登记了两行（只算第一行）'),
            (f'YEAR($B{r})*12+MONTH($B{r})-1<开账序', '月份在开账以前（不算）'),
        ], empty_if=f'AND($A{r}="",$B{r}="",$C{r}="")'))
    tip_rules(ws, 'F', R0, PD1)
    dv_list(ws, '=L_店', f'A{R0}:A{PD1}')
    dv_list(ws, ','.join(PD_SRC), f'D{R0}:D{PD1}')


# ===================================================================== 返利登记
def _fl(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 返利登记（厂家返利：计提、抵货款；现金到账在资金台帐记）', 'K')
    note(ws, '厂家返利按政策算出来就登记（登记日期算到利润：冲减新车成本，同时记厂家欠我们的返利）：单车返利填车架号（单车核算按车算），季度、年度、市场支持等不用填。'
             '门店空着＝车架号的门店，都没有＝公共按比例分。兑现：抵货款的填兑现日期、抵货款金额（冲减欠厂家的车款）；现金到账的在资金台帐记「收厂家返利」，这里不用填。'
             '预估的返利跟最后确认的不一样，差额另起一行（负数＝调减）。', 'K', height=60)
    ws.freeze_panes = 'D4'
    F_ = FLc
    widths(ws, {'A': 11, 'B': 9, 'C': 16, 'D': 10, 'E': 19, 'F': 12, 'G': 9, 'H': 11, 'I': 12, 'J': 18, 'K': 30})
    heads(ws, 3, 'A', ['登记日期', '门店\n(空＝车的)', '厂家', '返利项目', '车架号\n(单车返利填)', '返利金额', '兑现方式', '兑现日期', '抵货款金额', '备注',
                       '问题提示'], height=40)
    for k, t in (('ok', '有效'), ('ym', '年月'), ('cym', '兑现年月'), ('vrow', '车辆行'), ('store_u', '门店(用)'), ('s1', '份额1'), ('s2', '份额2'),
                 ('s3', '份额3'), ('cok', '抵货款有效'), ('a1', '店1返利'), ('a2', '店2返利'), ('a3', '店3返利'), ('c1', '店1抵货款'),
                 ('c2', '店2抵货款'), ('c3', '店3抵货款')):
        head(ws, 3, F_[k], t, helper=True)
    for r in range(R0, FL1 + 1):
        c = lambda k: f'${F_[k]}{r}'
        inp(ws, r, 'A', None, DATE)
        for k in 'BCDE':
            inp(ws, r, k)
        inp(ws, r, 'F', None, MONEY); inp(ws, r, 'G'); inp(ws, r, 'H', None, DATE); inp(ws, r, 'I', None, MONEY); inp(ws, r, 'J')
        helper(ws, r, F_['vrow'], f'=IF($E{r}="",0,IFERROR(MATCH($E{r},车架号,0),0))', INT)
        helper(ws, r, F_['store_u'], f'=IF($B{r}<>"",$B{r}&"",IF({c("vrow")}>0,INDEX(车辆门店,{c("vrow")})&"",""))')
        for k in range(1, N_ST + 1):
            helper(ws, r, F_[f's{k}'], f'={share(c("store_u"), k)}', '0.0%')
        ok = (f'AND(ISNUMBER($A{r}),$A{r}>=开账日期,{party_ok(f"$C{r}")},ISNUMBER(MATCH($D{r},{arr(FL_ITEMS)},0)),N($F{r})<>0,'
              f'OR($E{r}="",{c("vrow")}>0),OR({c("store_u")}="",{c("store_u")}="{PUB}",{store_ok(c("store_u"))}))')
        helper(ws, r, F_['ok'], f'=IF({ok},1,0)', INT)
        helper(ws, r, F_['ym'], '=' + ymf(f'$A{r}'), INT)
        helper(ws, r, F_['cok'], f'=IF(AND({c("ok")}=1,$G{r}="抵货款",ISNUMBER($H{r}),N($I{r})<>0),IF($H{r}>=开账日期,1,0),0)', INT)
        helper(ws, r, F_['cym'], f'=IF({c("cok")}=1,{ymf(f"$H{r}")},0)', INT)
        for k in range(1, N_ST + 1):
            helper(ws, r, F_[f'a{k}'], f'=IF({c("ok")}=1,N($F{r})*{c(f"s{k}")},0)', MONEY)
            helper(ws, r, F_[f'c{k}'], f'=IF({c("cok")}=1,N($I{r})*{c(f"s{k}")},0)', MONEY)
        auto(ws, r, F_['tip'], codechain([
            (f'NOT(ISNUMBER($A{r}))', '登记日期没填或不是日期'),
            (f'$A{r}<开账日期', '登记日期在开账以前（开账时没兑现的返利填在期初往来）'),
            (f'$C{r}=""', '缺厂家'),
            (f'NOT({party_ok(f"$C{r}")})', '厂家不在往来单位'),
            (f'ISNA(MATCH($D{r},{arr(FL_ITEMS)},0))', '返利项目从下拉选'),
            (f'N($F{r})=0', '缺返利金额'),
            (f'AND($E{r}<>"",{c("vrow")}=0)', '车架号不在车辆台账'),
            (f'AND({c("store_u")}<>"",{c("store_u")}<>"{PUB}",NOT({store_ok(c("store_u"))}))', '门店不对'),
            (f'AND($G{r}="抵货款",OR(NOT(ISNUMBER($H{r})),N($I{r})=0))', '抵货款的要填兑现日期和抵货款金额'),
            (f'AND($G{r}<>"抵货款",N($I{r})<>0)', '现金到账的在资金台帐记「收厂家返利」，这里不用填抵货款金额'),
            (f'AND(ISNUMBER($H{r}),$H{r}<$A{r})', '兑现日期早于登记日期'),
            (f'AND({c("cok")}=0,$G{r}="抵货款",ISNUMBER($H{r}),$H{r}<开账日期)', '兑现日期在开账以前'),
            (f'IFERROR(INDEX(往来类型,MATCH($C{r},往来,0)),"")<>"厂家"', '注意：这个单位的类型不是厂家'),
            (f'ABS(N($I{r}))>ABS(N($F{r}))+0.005', '注意：抵货款金额比返利金额还多'),
            (f'AND({c("store_u")}="",$B{r}="")', '注意：门店没选，按公共比例分到各店'),
        ], empty_if=f'AND($A{r}="",$C{r}="",N($F{r})=0,N($I{r})=0)'))
    tip_rules(ws, F_['tip'], R0, FL1)
    dv_list(ws, '=L_门店', f'B{R0}:B{FL1}')
    dv_list(ws, '=L_往来', f'C{R0}:C{FL1}')
    dv_list(ws, ','.join(FL_ITEMS), f'D{R0}:D{FL1}')
    dv_list(ws, ','.join(FL_WAYS), f'G{R0}:G{FL1}')
    ws.auto_filter.ref = f'A3:{F_["tip"]}{FL1}'


# ===================================================================== 运营费用
def _fy(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'{CO} 运营费用（发生了还没付的：计提工资、房租、广告、金融手续费…）', 'O')
    note(ws, '发生了还没付钱的费用（或还没收钱的收入）在这登记：日期、门店（几家店一起的填公共）、类别（收支类别里的费用或收入）、往来单位（钱欠谁：员工工资、房东、广告公司…）、经办人、摘要、金额。'
             '费用类别＝记费用、记应付；收入类别＝记收入、记应收。以后付钱在资金台帐记「付供应商款」（发工资记「发工资」），往来单位选同一个。当场就付掉的只记资金台帐，这里不要再记。', 'O', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 10, 'C': 12, 'D': 16, 'E': 9, 'F': 30, 'G': 12, 'H': 10, 'I': 16, 'J': 6, 'K': 7, 'L': 12, 'M': 12, 'N': 12, 'O': 30})
    heads(ws, 3, 'A', ['日期', '门店\n(公共＝分摊)', '类别', '往来单位\n(欠谁／谁欠)', '经办人', '摘要', '金额', '单据号', '备注'], height=36)
    for c, t in (('J', '类型'), ('K', '年月')):
        head(ws, 3, c, t, helper=True)
    for i, c in enumerate('LMN'):
        head(ws, 3, c, f"={q(JC)}${STc['name']}${ST0 + i}&\"金额\"", helper=True)
    head(ws, 3, 'O', '问题提示')
    for r in range(R0, FY1 + 1):
        inp(ws, r, 'A', None, DATE)
        for c in 'BCDEF':
            inp(ws, r, c)
        inp(ws, r, 'G', None, MONEY); inp(ws, r, 'H'); inp(ws, r, 'I')
        helper(ws, r, 'J', f'=IF($C{r}="","",IFERROR(INDEX(类别类型,MATCH($C{r},类别,0))&"","?"))')
        helper(ws, r, 'K', '=' + ymf(f'$A{r}'), INT)
        ok = f'AND(ISNUMBER($A{r}),$A{r}>=开账日期,OR($J{r}="费用",$J{r}="收入"),{party_ok(f"$D{r}")})'
        for k, c in enumerate('LMN', 1):
            w = f'IFERROR(INDEX(类别权重{k},MATCH($C{r},类别,0)),默认权重{k})'
            helper(ws, r, c, f'=IF({ok},N($G{r})*{share(f"$B{r}", k, w)},0)', MONEY)
        auto(ws, r, 'O', codechain([
            (f'NOT(ISNUMBER($A{r}))', '日期没填或不是日期（这行不算）'),
            (f'$A{r}<开账日期', '日期在开账以前（开账前欠的填期初往来，这行不算）'),
            (f'$C{r}=""', '缺类别'),
            (f'$J{r}="?"', '类别不在收支类别'),
            (f'AND($J{r}<>"费用",$J{r}<>"收入")', '这里只登记费用、收入（收付款在资金台帐记，这行不算）'),
            (f'N($G{r})=0', '缺金额'),
            (f'$D{r}=""', '要填往来单位（钱欠谁或谁欠我们）'),
            (f'NOT({party_ok(f"$D{r}")})', '往来单位不在往来单位表（这行不算）'),
            (f'AND($B{r}<>"",$B{r}<>"{PUB}",ISNA(MATCH($B{r},门店,0)))', '门店不对（从下拉选，几家店一起的填「公共」）'),
            (f'$B{r}=""', '注意：门店没选，按公共比例分到各店'),
        ], empty_if=f'AND($A{r}="",$C{r}="",N($G{r})=0)'))
    tip_rules(ws, 'O', R0, FY1)
    dv_list(ws, '=L_门店', f'B{R0}:B{FY1}')
    dv_list(ws, '=L_类别', f'C{R0}:C{FY1}')
    dv_list(ws, '=L_往来', f'D{R0}:D{FY1}')
    ws.auto_filter.ref = f'A3:O{FY1}'


# ===================================================================== 固定资产、长期待摊（同 A079）
def _gd(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 固定资产（展厅设备、维修设备、办公设备、车辆…；每月自动折旧）', 'AC')
    note(ws, '每项资产一行：门店（几家店共用的填公共，按分摊权重分）、购置日期、原值、净残值率、折旧年限。购置的下个月开始提折旧，提满为止；开账前已提的不填就自动算。'
             '卖掉或报废：填处置日期、处置价款（钱在资金台帐记「资产处置收款」），利润表自动算处置损益。开账以后买的：付款在资金台帐记「购置资产」，原值－已付＝应付设备款。'
             '试驾车、展车不在这里登记（车辆台账填转试驾车日期）。', 'AC', height=60)
    ws.freeze_panes = 'D4'
    widths(ws, {'A': 8, 'B': 10, 'C': 16, 'D': 10, 'E': 11, 'F': 12, 'G': 8, 'H': 8, 'I': 12, 'J': 11, 'K': 11, 'L': 18,
                'M': 10, 'N': 10, 'O': 7, 'P': 11, 'Q': 7, 'R': 6, 'S': 7, 'T': 8, 'U': 7, 'V': 7, 'W': 11, 'X': 7, 'Y': 5,
                'Z': 6, 'AA': 6, 'AB': 6, 'AC': 30})
    heads(ws, 3, 'A', ['资产编号', '门店\n(公共＝分摊)', '资产名称', '类别', '购置日期', '原值', '净残值率', '折旧年限\n(年)', '开账前已提\n(空＝自动)',
                       '处置日期', '处置价款', '备注', '净残值', '月折旧额', '起提序', '开账时已提', '开账后起提', '要提月数', '末月序', '末月差额',
                       '止提序', '处置序', '处置时累计', '购置序', '开账前有', '份额1', '份额2', '份额3', '问题提示'], height=40)
    for r in range(R0, GD1 + 1):
        inp(ws, r, 'A'); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D'); inp(ws, r, 'E', None, DATE); inp(ws, r, 'F', None, MONEY)
        inp(ws, r, 'G', None, '0.0%'); inp(ws, r, 'H', None, '0.#'); inp(ws, r, 'I', None, MONEY); inp(ws, r, 'J', None, DATE)
        inp(ws, r, 'K', None, MONEY); inp(ws, r, 'L')
        cap = f'(N(F{r})-M{r})'
        auto(ws, r, 'M', f'=ROUND(N(F{r})*N(G{r}),2)', MONEY)
        auto(ws, r, 'N', f'=IF(OR(N(F{r})=0,N(H{r})<=0),0,ROUND((N(F{r})-M{r})/(H{r}*12),2))', MONEY)
        auto(ws, r, 'O', f'=IF(ISNUMBER(E{r}),YEAR(E{r})*12+MONTH(E{r}),0)', INT)
        auto(ws, r, 'P', f'=IF(AND(X{r}>0,X{r}>=开账序),0,MIN({cap},IF(I{r}<>"",N(I{r}),IF(AND(O{r}>0,O{r}<开账序),MIN(开账序-O{r},N(H{r})*12)*N{r},0))))', MONEY)
        auto(ws, r, 'Q', f'=IF(O{r}=0,0,MAX(O{r},开账序))', INT)
        auto(ws, r, 'R', f'=IF(N{r}<=0,0,MAX(0,ROUNDUP(ROUND(({cap}-P{r})/N{r},6)-0.01,0)))', INT)
        auto(ws, r, 'S', f'=IF(R{r}=0,0,Q{r}+R{r}-1)', INT)
        auto(ws, r, 'T', f'=IF(R{r}=0,0,ROUND({cap}-P{r}-N{r}*R{r},2))', MONEY)
        auto(ws, r, 'V', f'=IF(ISNUMBER(J{r}),YEAR(J{r})*12+MONTH(J{r})-1,{FAR})', INT)
        auto(ws, r, 'U', f'=IF(R{r}=0,0,MIN(S{r},V{r}))', INT)
        auto(ws, r, 'W', f'=IF(V{r}={FAR},0,P{r}+N{r}*MAX(0,U{r}-Q{r}+1)*(R{r}>0)+IF(AND(R{r}>0,S{r}<=V{r}),T{r},0))', MONEY)
        auto(ws, r, 'X', f'=IF(ISNUMBER(E{r}),YEAR(E{r})*12+MONTH(E{r})-1,0)', INT)
        auto(ws, r, 'Y', f'=IF(AND(X{r}>0,X{r}<开账序,V{r}>=开账序,N(F{r})>0),1,0)', INT)
        for k, c in enumerate(('Z', 'AA', 'AB'), 1):
            auto(ws, r, c, f'={share(f"$B{r}", k)}', '0%')
        auto(ws, r, 'AC', codechain([
            (f'C{r}=""', '缺资产名称'),
            (f'AND(A{r}<>"",COUNTIF($A${R0}:$A${GD1},A{r})>1)', '资产编号重复了'),
            (f'AND(B{r}<>"{PUB}",ISNA(MATCH(B{r},门店,0)))', '门店不对（选一家店或「公共」）'),
            (f'NOT(ISNUMBER(E{r}))', '缺购置日期'),
            (f'N(F{r})<=0', '缺原值'),
            (f'N(H{r})<=0', '缺折旧年限'),
            (f'OR(N(G{r})<0,N(G{r})>=1)', '净残值率填 0～1 之间（5% 填 0.05）'),
            (f'AND(ISNUMBER(J{r}),J{r}<E{r})', '处置日期早于购置日期'),
            (f'AND(N(K{r})<>0,NOT(ISNUMBER(J{r})))', '填了处置价款，缺处置日期'),
            (f'AND(I{r}<>"",X{r}>=开账序)', '开账以后买的，开账前已提折旧不用填'),
            (f'V{r}<开账序', '（开账前已处置，不计）'),
        ], empty_if=f'AND(A{r}="",C{r}="",N(F{r})=0)'))
    tip_rules(ws, 'AC', R0, GD1)
    dv_list(ws, '=L_门店', f'B{R0}:B{GD1}')
    dv_list(ws, ','.join(GD_KINDS), f'D{R0}:D{GD1}')
    total(ws, GD1 + 1, 'A', '合计')
    for c in 'BCDE':
        total(ws, GD1 + 1, c)
    for c in 'FMN':
        total(ws, GD1 + 1, c, f'=SUM({c}{R0}:{c}{GD1})', MONEY)


def _tx(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 长期待摊费用（展厅装修等分期摊销；每月自动摊）', 'U')
    note(ws, '每项一行：门店（几家店共用的填公共）、项目、原值、开始摊销的月份、摊销月数。开始的那个月就摊，每月摊销额＝原值÷月数，摊完为止（最后一个月补尾差）；'
             '开账前已摊的不填就按开始月份到开账的月数自动算。开账以后发生的：付款在资金台帐记「购置资产」，原值－已付＝应付设备款。', 'U', height=48)
    ws.freeze_panes = 'D4'
    widths(ws, {'A': 8, 'B': 10, 'C': 18, 'D': 12, 'E': 11, 'F': 8, 'G': 12, 'H': 18, 'I': 10, 'J': 7, 'K': 11, 'L': 7, 'M': 6, 'N': 7,
                'O': 8, 'P': 7, 'Q': 5, 'R': 6, 'S': 6, 'T': 6, 'U': 30})
    heads(ws, 3, 'A', ['编号', '门店\n(公共＝分摊)', '项目名称', '原值', '开始摊销\n月份', '摊销月数', '开账前已摊\n(空＝自动)', '备注',
                       '月摊销额', '起摊序', '开账时已摊', '开账后起摊', '要摊月数', '末月序', '末月差额', '发生序', '开账前有', '份额1', '份额2', '份额3', '问题提示'],
          height=40)
    for r in range(R0, TX1 + 1):
        inp(ws, r, 'A'); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D', None, MONEY); inp(ws, r, 'E', None, 'yyyy-mm'); inp(ws, r, 'F', None, INT)
        inp(ws, r, 'G', None, MONEY); inp(ws, r, 'H')
        auto(ws, r, 'I', f'=IF(OR(N(D{r})=0,N(F{r})<=0),0,ROUND(N(D{r})/N(F{r}),2))', MONEY)
        auto(ws, r, 'J', f'=IF(ISNUMBER(E{r}),YEAR(E{r})*12+MONTH(E{r})-1,0)', INT)
        auto(ws, r, 'P', f'=J{r}', INT)
        auto(ws, r, 'K', f'=IF(AND(P{r}>0,P{r}>=开账序),0,MIN(N(D{r}),IF(G{r}<>"",N(G{r}),IF(AND(J{r}>0,J{r}<开账序),MIN(开账序-J{r},N(F{r}))*I{r},0))))', MONEY)
        auto(ws, r, 'L', f'=IF(J{r}=0,0,MAX(J{r},开账序))', INT)
        auto(ws, r, 'M', f'=IF(I{r}<=0,0,MAX(0,ROUNDUP(ROUND((N(D{r})-K{r})/I{r},6)-0.01,0)))', INT)
        auto(ws, r, 'N', f'=IF(M{r}=0,0,L{r}+M{r}-1)', INT)
        auto(ws, r, 'O', f'=IF(M{r}=0,0,ROUND(N(D{r})-K{r}-I{r}*M{r},2))', MONEY)
        auto(ws, r, 'Q', f'=IF(AND(P{r}>0,P{r}<开账序,N(D{r})>0),1,0)', INT)
        for k, c in enumerate(('R', 'S', 'T'), 1):
            auto(ws, r, c, f'={share(f"$B{r}", k)}', '0%')
        auto(ws, r, 'U', codechain([
            (f'C{r}=""', '缺项目名称'),
            (f'AND(B{r}<>"{PUB}",ISNA(MATCH(B{r},门店,0)))', '门店不对（选一家店或「公共」）'),
            (f'N(D{r})<=0', '缺原值'),
            (f'NOT(ISNUMBER(E{r}))', '缺开始摊销月份'),
            (f'N(F{r})<=0', '缺摊销月数'),
            (f'AND(G{r}<>"",P{r}>=开账序)', '开账以后开始的，开账前已摊不用填'),
        ], empty_if=f'AND(A{r}="",C{r}="",N(D{r})=0)'))
    tip_rules(ws, 'U', R0, TX1)
    dv_list(ws, '=L_门店', f'B{R0}:B{TX1}')
    total(ws, TX1 + 1, 'A', '合计')
    for c in 'BC':
        total(ws, TX1 + 1, c)
    for c in 'DI':
        total(ws, TX1 + 1, c, f'=SUM({c}{R0}:{c}{TX1})', MONEY)
