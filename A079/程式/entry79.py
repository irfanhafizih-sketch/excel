"""Build A079-1_录入本.xlsx (entry book) for the three supermarkets: one shared input book, every row belongs to a store
(or 公共 = split by weights), system exports are pasted as they are and picked apart by the formulas on the right."""
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout79 import *
from presets79 import *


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


def ymf(ref):
    """年月 as a number (0 when there is no date, so SUMPRODUCT in the report never meets text)"""
    return f'IF(ISNUMBER({ref}),YEAR({ref})*100+MONTH({ref}),0)'


def share(store_ref, k, w=None):
    """份额 of store k (1..3) for a row whose 门店 cell is store_ref: the store itself, or 公共 / blank → weights"""
    w = w or f'默认权重{k}'
    return f'IF(ISNUMBER(MATCH({store_ref},门店,0)),IF({store_ref}=INDEX(门店,{k}),1,0),{w})'


def num(x):
    """system exports keep numbers as text with thousands separators ("16,961.70")"""
    return f'IFERROR(--SUBSTITUTE({x},",",""),0)'


def datev(x):
    """a date cell or text like 2025-03-01"""
    return f'IF(ISNUMBER({x}),{x},IFERROR(DATE(LEFT({x}&"",4),MID({x}&"",6,2),MID({x}&"",9,2)),""))'


def store_of(no, nm):
    """门店 from the system 店号 / 店名 (店号 first)"""
    byname = f'IF({nm}="","",IFERROR(INDEX(门店,MATCH({nm},门店系统名,0))&"",""))'
    return f'IF({no}<>"",IFERROR(INDEX(门店,MATCH({no},门店号,0))&"",{byname}),{byname})'


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC]); _hs(s[HS]); _lb(s[LB]); _wl(s[WL]); _qw(s[QW]); _qc(s[QC]); _zj(s[ZJ]); _sk(s[SK]); _jh(s[JH]); _ly(s[LY])
    _dz(s[DZ]); _db(s[DB]); _py(s[PY]); _bs(s[BS]); _kc(s[KC]); _lq(s[LQ]); _yk(s[YK]); _gz(s[GZ]); _gd(s[GD]); _tx(s[TX])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 80
    rng = lambda sh, c, r0, r1: f'{q(sh)}${c}${r0}:${c}${r1}'
    jc = q(JC)
    names = {'公司名': f'{jc}$B${SET["name"]}', '开账日期': f'{jc}$B${SET["open"]}', '开账序': f'{jc}$C${SET["open"]}',
             '联营法': f'{jc}$B${SET["ly"]}', '提示': f"{q(MSG)}$A$2:$A$400"}
    st1 = ST0 + N_ST - 1
    for k, c in (('门店', 'name'), ('门店号', 'sysno'), ('门店系统名', 'sysname')):
        names[k] = rng(JC, STc[c], ST0, st1)
    for i in range(N_ST):
        names[f'默认权重{i + 1}'] = f'{jc}$L${ST0 + i}'
    for k, c in (('账户', 'name'), ('账户类型', 'type'), ('账户期初', 'open')):
        names[k] = rng(JC, ACCc[c], ACC0, ACC1)
    ch1 = CH0 + N_CH - 1
    names['渠道'] = rng(HS, CHc['name'], CH0, ch1)
    names['渠道方式'] = rng(HS, CHc['mode'], CH0, ch1)
    names['扣款方式'] = rng(HS, DEDc['mode'], DED0, DED0 + len(DED_ITEMS) - 1)
    names['调整类型'] = rng(HS, KTc['name'], KT0, KT1)
    names['调整方向'] = rng(HS, KTc['dir'], KT0, KT1)
    names['类别'] = rng(LB, 'A', R0, LB1)
    names['类别类型'] = rng(LB, LBc['typ_u'], R0, LB1)
    for i in range(N_ST):
        names[f'类别权重{i + 1}'] = rng(LB, LBc[f'w{i + 1}'], R0, LB1)
    names['往来'] = rng(WL, WLc['name'], R0, WL1)
    names['往来编码'] = rng(WL, WLc['code'], R0, WL1)
    names['往来类型'] = rng(WL, WLc['kind'], R0, WL1)
    names['经营方式'] = rng(WL, WLc['mode'], R0, WL1)
    names['收银门店'] = rng(SK, SKc['store'], R0, SK1)
    names['收银日期'] = rng(SK, SKc['date'], R0, SK1)
    g0 = CI(SKc['g0'])
    names['收银渠道额'] = f"{q(SK)}${SKc['g0']}${R0}:${CL(g0 + N_CH - 1)}${SK1}"

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_门店': f"{q(HS)}${STLc}${STL0}:${STLc}${STL0 + N_ST}", 'L_店': f"{q(HS)}${STLc}${STL0}:${STLc}${STL0 + N_ST - 1}",
                  'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(LB, 'A', R0, LB1), 'L_往来': dyn(WL, WLc['name'], R0, WL1),
                  'L_渠道': rng(HS, CHc['name'], CH0, ch1)})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 三家超市 · 基础资料（录入本）', 'T')
    note(ws, '淡黄格手填、灰格自动。开账日期＝开始用这套帐的日子，所有期初（账户余额、往来、库存、资产）都按这一天填。联营收入：总额法＝收银全额算收入、返还给专柜的算成本；'
             '净额法＝只把扣点（收银－返还）算收入，利润一样。门店：系统店号、店名要跟收银系统导出的一样（导入时按这个认店）；分摊权重＝门店填「公共」的费用按这个比例分（例如按面积 3:2:1）。'
             '资金账户：同一张卡几家店共用的，期初余额按店分开填（合计＝卡上的钱）。', 'T', height=72)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 16, 'B': 14, 'C': 7, 'D': 12, 'E': 6, 'F': 9, 'G': 12, 'H': 13, 'I': 10, 'J': 9, 'K': 26, 'L': 6,
                'M': 14, 'N': 9, 'O': 13, 'P': 13, 'Q': 13, 'R': 13, 'S': 13, 'T': 24})
    for c, t in (('A', '公司设置'), ('D', '门店'), ('M', '资金账户')):
        section(ws, 3, t, c)
    heads(ws, 4, 'A', ['项目', '内容'])
    for key, lab, val, fmt in (('name', '公司名称', None, None), ('open', '开账日期', OPEN_DATE, DATE), ('ly', '联营收入确认', LY_MODES[0], None),
                               ('maker', '制表人', None, None)):
        r = SET[key]
        plain(ws, r, 'A', lab)
        inp(ws, r, 'B', val, fmt)
    helper(ws, SET['open'], 'C', f'=IF(ISNUMBER(B{SET["open"]}),YEAR(B{SET["open"]})*12+MONTH(B{SET["open"]})-1,0)', INT)
    dv_list(ws, ','.join(LY_MODES), f'B{SET["ly"]}')
    for i, t in enumerate(['总额法：收银的钱全部是营业收入，联营返还算成本；', '净额法：营业收入只算联营的扣点（毛利一样）。',
                           '先按总额法，跟合同、税务口径不一样再改。']):
        c = ws.cell(SET['maker'] + 2 + i, 1, t)
        c.font = F_NOTE
    # -- 门店
    S = STc
    heads(ws, 4, 'D', ['门店名称', '代号', '系统店号', '系统店名', '开账库存\n(成本)', '预估毛利率', '分摊权重', '备注'], height=36)
    head(ws, 4, 'L', '权重(用)', helper=True)
    st1 = ST0 + N_ST - 1
    for i, r in enumerate(range(ST0, st1 + 1)):
        st = STORES[i]
        inp(ws, r, S['name'], st[0])
        auto(ws, r, S['code'], st[1])
        inp(ws, r, S['sysno'], st[2], '@')
        inp(ws, r, S['sysname'], st[3])
        inp(ws, r, S['inv0'], st[4], MONEY)
        inp(ws, r, S['margin'], st[5], '0.0%')
        inp(ws, r, S['ratio'], st[6], '0.##')
        inp(ws, r, S['note'], st[7])
        helper(ws, r, 'L', f'=IF(SUM(${S["ratio"]}${ST0}:${S["ratio"]}${st1})>0,N({S["ratio"]}{r})/SUM(${S["ratio"]}${ST0}:${S["ratio"]}${st1}),1/{N_ST})', '0.0%')
    cf_bad(ws, f'{S["name"]}{ST0}:{S["name"]}{st1}',
           f'OR({S["name"]}{ST0}="",{S["name"]}{ST0}="{PUB}",COUNTIF(${S["name"]}${ST0}:${S["name"]}${st1},{S["name"]}{ST0})>1)')
    c = ws.cell(st1 + 1, col(S['name']), '门店名称不能空、不能重复、不能叫「公共」；没有毛利率的月份，没登记月末库存时按「进货即成本」算。')
    c.font = F_NOTE
    # -- 资金账户
    A = ACCc
    heads(ws, 4, 'M', ['账户名称', '类型'])
    for i, c in enumerate(('o1', 'o2', 'o3')):
        head(ws, 4, A[c], f'={S["name"]}{ST0 + i}&"期初"')
    heads(ws, 4, A['open'], ['期初合计', '当前余额', '备注'])
    zj = q(ZJ)
    Z = lambda c: f'{zj}${ZJc[c]}${R0}:${ZJc[c]}${ZJ1}'
    for i, r in enumerate(range(ACC0, ACC1 + 1)):
        a = ACCOUNTS[i] if i < len(ACCOUNTS) else (None,) * 3
        inp(ws, r, A['name'], a[0]); inp(ws, r, A['type'], a[1])
        for c in ('o1', 'o2', 'o3'):
            inp(ws, r, A[c], None, MONEY)
        inp(ws, r, A['note'], a[2])
        n = f'{A["name"]}{r}'
        auto(ws, r, A['open'], f'=N({A["o1"]}{r})+N({A["o2"]}{r})+N({A["o3"]}{r})', MONEY)
        tr = f'{Z("type")},"内部转账"'
        auto(ws, r, A['bal'], f'=IF({n}="","",{A["open"]}{r}+SUMIFS({Z("inc")},{Z("acct")},{n})-SUMIFS({Z("out")},{Z("acct")},{n})'
                              f'+SUMIFS({Z("out")},{Z("peer")},{n},{tr})-SUMIFS({Z("inc")},{Z("peer")},{n},{tr}))', MONEY)
    total(ws, ACC_TOTAL, A['name'], '合计')
    total(ws, ACC_TOTAL, A['type'])
    total(ws, ACC_TOTAL, A['note'])
    for c in ('o1', 'o2', 'o3', 'open', 'bal'):
        total(ws, ACC_TOTAL, A[c], f'=SUM({A[c]}{ACC0}:{A[c]}{ACC1})', MONEY)
    dv_list(ws, ','.join(ACC_TYPES), f'{A["type"]}{ACC0}:{A["type"]}{ACC1}')
    cf_bad(ws, f'{A["name"]}{ACC0}:{A["name"]}{ACC1}', f'AND({A["name"]}{ACC0}<>"",COUNTIF(${A["name"]}${ACC0}:${A["name"]}${ACC1},{A["name"]}{ACC0})>1)')


# ===================================================================== 核算设置
def _hs(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 核算设置（收银渠道怎么记、供应商扣款怎么记、库存调整类型怎么记）', 'P')
    note(ws, '结算渠道：收银汇总里的付款方式归到 13 个渠道（右边灰字是包含的栏）。处理方式：到账＝钱以后会进账户（资金流水记「收银到账」时选这个渠道，没到的算待到账营业款）；'
             '冲预收＝用储值卡、零钱包、购物券付的（冲减以前收的钱）；记费用＝积分抵扣；记应收＝赊账。'
             '扣款项目：供应商对账表每一栏扣款怎么记：冲减成本（返利、负毛利冲平）、其他业务收入（新品、堆头、节庆等费用）、冲减费用（联营承担的水电）、其他收入、质保金（以后要退，记其他应付）。'
             '库存调整类型：系统导出的库存调整「类型」怎么记：增加＝库存加（不管导出的金额正负）、减少＝库存减、按正负＝照导出的金额（正数加、负数减）；表里没有的类型按正负算。''「漏录进货」是特别的：库存增加、应付增加（库存调整右边要填供应商）。', 'P', height=84)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 11, 'B': 9, 'C': 14, 'D': 8, 'E': 44, 'F': 40, 'G': 2, 'H': 14, 'I': 13, 'J': 36, 'K': 2, 'L': 12, 'M': 2,
                KTc['name']: 18, KTc['dir']: 9, KTc['note']: 48})
    section(ws, 3, '结算渠道', 'A')
    section(ws, 3, '供应商扣款项目', 'H')
    heads(ws, 4, 'A', ['渠道', '处理方式', '通常到账账户', '费率', '包含收银汇总的栏', '说明'])
    for i, (name, mode, cols) in enumerate(CHANNELS):
        r = CH0 + i
        auto(ws, r, 'A', name)
        inp(ws, r, 'B', mode)
        inp(ws, r, 'C')
        inp(ws, r, 'D', None, '0.00%')
        c = auto(ws, r, 'E', '、'.join(cols))
        c.alignment = A_WRAP
        inp(ws, r, 'F', CH_NOTES.get(name))
    dv_list(ws, ','.join(CH_MODES), f'B{CH0}:B{CH0 + N_CH - 1}')
    dv_list(ws, '=L_账户', f'C{CH0}:C{CH0 + N_CH - 1}')
    heads(ws, 4, 'H', ['扣款项目', '处理方式', '说明'])
    for i, name in enumerate(DED_ITEMS):
        r = DED0 + i
        auto(ws, r, 'H', name)
        inp(ws, r, 'I', DED_MODE[name])
        inp(ws, r, 'J', DED_NOTES.get(name))
    dv_list(ws, ','.join(DED_MODES), f'I{DED0}:I{DED0 + len(DED_ITEMS) - 1}')
    section(ws, 3, '库存调整类型', KTc['name'])
    heads(ws, 4, KTc['name'], ['类型（导出写的）', '怎么记', '说明'])
    for i in range(KT1 - KT0 + 1):
        r = KT0 + i
        t = KT_PRESET[i] if i < len(KT_PRESET) else (None, None, None)
        inp(ws, r, KTc['name'], t[0])
        inp(ws, r, KTc['dir'], t[1])
        inp(ws, r, KTc['note'], t[2])
    dv_list(ws, ','.join(KT_DIRS), f"{KTc['dir']}{KT0}:{KTc['dir']}{KT1}")
    head(ws, 4, STLc, '门店下拉', helper=True)
    ws.column_dimensions[STLc].hidden = True
    for i in range(N_ST):
        helper(ws, STL0 + i, STLc, f"={q(JC)}${STc['name']}${ST0 + i}&\"\"")
    helper(ws, STL0 + N_ST, STLc, PUB)


# ===================================================================== 收支类别
def _lb(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 收支类别（资金流水、挂账登记选这里；类型决定怎么记）', 'G')
    note(ws, '类型：收入、费用＝算利润；收银到账＝收银款进账户（要选收银渠道）；付款＝付供应商货款、付挂账（冲应付）；收款＝收客户欠款（冲应收）；预收款＝收银以外卖的储值卡、购物券；'
             '资产购置＝买设备、装修；资产处置＝卖旧设备的钱；借入、还款；往来＝押金、备用金、借支、退质保金；股东投入；分红；内部转账＝自己账户互转。'
             '分摊权重：门店填「公共」时这个类别按这里的比例分到各店（不填就按基础资料的分摊权重）。新类别往下面空行加，类型一定要选。', 'G', height=60)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 14, 'B': 9, 'C': 8, 'D': 8, 'E': 8, 'F': 40, 'G': 30, 'H': 8, 'I': 9, 'J': 7, 'K': 7, 'L': 7})
    heads(ws, 3, 'A', ['类别', '类型'])
    for i in range(N_ST):
        head(ws, 3, LBc[f'p{i + 1}'], f"={q(JC)}${STc['name']}${ST0 + i}&\"权重\"")
    heads(ws, 3, 'F', ['说明', '问题提示'])
    for c, t in (('H', '类型(用)'), ('I', '类型键'), ('J', '份额1'), ('K', '份额2'), ('L', '份额3')):
        head(ws, 3, c, t, helper=True)
    ws.row_dimensions[3].height = 30
    for i, r in enumerate(range(R0, LB1 + 1)):
        c = CATEGORIES[i] if i < len(CATEGORIES) else (None,) * 3
        inp(ws, r, 'A', c[0]); inp(ws, r, 'B', c[1])
        for k in ('C', 'D', 'E'):
            inp(ws, r, k, None, '0.##')
        inp(ws, r, 'F', c[2])
        auto(ws, r, 'G', codechain([
            (f'A{r}=""', '缺类别名称'),
            (f'COUNTIF($A${R0}:$A${LB1},A{r})>1', '类别重复了'),
            (wild(f'A{r}'), WILD_MSG),
            (f'ISNA(MATCH(B{r},{arr(LB_TYPES)},0))', '类型不对（从下拉选；这个类别先算待查）'),
            (f'OR(N(C{r})<0,N(D{r})<0,N(E{r})<0)', '分摊权重不能是负数'),
        ], empty_if=f'AND(A{r}="",B{r}="")'))
        helper(ws, r, 'H', f'=IF(A{r}="","",IF(ISNUMBER(MATCH(B{r},{arr(LB_TYPES)},0)),B{r}&"","待查"))')
        helper(ws, r, 'I', f'=IF(OR(H{r}="",H{r}="待查"),"",H{r}&"#"&COUNTIFS($H${R0}:H{r},H{r}))')
        tot = f'(N(C{r})+N(D{r})+N(E{r}))'
        for k, (src, dst) in enumerate(zip('CDE', 'JKL'), 1):
            helper(ws, r, dst, f'=IF({tot}>0,N({src}{r})/{tot},默认权重{k})', '0.0%')
    tip_rules(ws, 'G', R0, LB1)
    dv_list(ws, ','.join(LB_TYPES), f'B{R0}:B{LB1}')


# ===================================================================== 往来单位
def _wl(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 往来单位（供应商、客户、员工、个人）', 'J')
    note(ws, '供应商编码要跟收银系统一样（前面的 0 不能掉；导入的进货、联营结算按编码认供应商），资金流水、挂账登记按名称选。已经放了上传档案里的 286 个供应商（编码、名称、经营方式）。'
             '经营方式：购销＝正常采购（进货算库存、应付）；联营、代销＝卖了才结算（不算库存，按联营结算的返还金额算应付）。账期（天）用来算逾期；约定扣点率在供应商对账表做参考。'
             '「收银赊账」是收银系统赊账自动记的客户，别删。员工（报销人员）也加在这里。名称不能重复。', 'J', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 10, 'B': 30, 'C': 8, 'D': 8, 'E': 8, 'F': 9, 'G': 10, 'H': 13, 'I': 24, 'J': 28})
    heads(ws, 3, 'A', ['编码', '名称', '类型', '经营方式', '账期(天)', '约定扣点率', '联系人', '电话', '备注', '问题提示'])
    rows = [(s[0], s[1], '供应商', s[2], s[3]) for s in SUPPLIER_ROWS] + [(p[0], p[1], p[2], p[3], p[4]) for p in EXTRA_PARTIES]
    for i, r in enumerate(range(R0, WL1 + 1)):
        p = rows[i] if i < len(rows) else (None,) * 5
        inp(ws, r, 'A', p[0], '@'); inp(ws, r, 'B', p[1]); inp(ws, r, 'C', p[2]); inp(ws, r, 'D', p[3])
        inp(ws, r, 'E', None, INT); inp(ws, r, 'F', None, '0.0%'); inp(ws, r, 'G'); inp(ws, r, 'H'); inp(ws, r, 'I', p[4])
        auto(ws, r, 'J', codechain([
            (f'B{r}=""', '缺名称'),
            (f'COUNTIF($B${R0}:$B${WL1},B{r})>1', '名称重复了'),
            (wild(f'B{r}'), WILD_MSG),
            (f'AND(A{r}<>"",COUNTIF($A${R0}:$A${WL1},A{r})>1)', '编码重复了'),
            (f'ISNA(MATCH(C{r},{arr(WL_KINDS)},0))', '类型选 供应商／客户／员工／个人／其他'),
            (f'AND(C{r}="供应商",ISNA(MATCH(D{r},{arr(SUP_MODES)},0)))', '注意：供应商的经营方式没选（购销／联营／代销）'),
        ], empty_if=f'AND(A{r}="",B{r}="")'))
    tip_rules(ws, 'J', R0, WL1)
    dv_list(ws, ','.join(WL_KINDS), f'C{R0}:C{WL1}')
    dv_list(ws, ','.join(SUP_MODES), f'D{R0}:D{WL1}')
    ws.auto_filter.ref = f'A3:J{WL1}'


# ===================================================================== 期初往来
def _qw(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 期初往来（开账那天每家店跟每个单位的余额）', 'G')
    note(ws, '一个门店、一个单位一行：期初应收＝对方欠我们的货款；期初应付＝我们欠供应商的货款（含联营没结的）；期初其他往来：正数＝对方欠我们（押金、借支），负数＝我们欠对方（质保金、借款）。'
             '几家店一起欠的，按店分开填。', 'G', height=48)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 28, 'C': 13, 'D': 13, 'E': 14, 'F': 24, 'G': 28})
    heads(ws, 3, 'A', ['门店', '往来单位', '期初应收', '期初应付', '期初其他往来\n(+对方欠 −欠对方)', '备注', '问题提示'], height=36)
    for r in range(R0, QW1 + 1):
        inp(ws, r, 'A'); inp(ws, r, 'B')
        for c in 'CDE':
            inp(ws, r, c, None, MONEY)
        inp(ws, r, 'F')
        auto(ws, r, 'G', codechain([
            (f'A{r}=""', '缺门店'),
            (f'ISNA(MATCH(A{r},门店,0))', '门店不对（要选一家店，不能填公共）'),
            (f'B{r}=""', '缺往来单位'),
            (f'ISNA(MATCH(B{r},往来,0))', '往来单位不在往来单位表'),
            (f'COUNTIFS($A${R0}:$A${QW1},A{r},$B${R0}:$B${QW1},B{r})>1', '同一个门店、单位填了两行'),
        ], empty_if=f'AND(A{r}="",B{r}="",N(C{r})=0,N(D{r})=0,N(E{r})=0)'))
    tip_rules(ws, 'G', R0, QW1)
    dv_list(ws, '=L_店', f'A{R0}:A{QW1}')
    dv_list(ws, '=L_往来', f'B{R0}:B{QW1}')
    total(ws, QW1 + 1, 'A', '合计'); total(ws, QW1 + 1, 'B'); total(ws, QW1 + 1, 'F'); total(ws, QW1 + 1, 'G')
    for c in 'CDE':
        total(ws, QW1 + 1, c, f'=SUM({c}{R0}:{c}{QW1})', MONEY)


# ===================================================================== 期初余额
def _qc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 期初余额（其他项目，按店；各店未分配利润自动倒算）', 'M')
    note(ws, '资金账户（基础资料）、往来（期初往来）、库存（基础资料门店的开账库存）、固定资产、长期待摊的期初在各自的表填，这里不要重复；这里只填其他的：'
             '待到账营业款（开账那天收银了还没到账的）、储值卡／零钱包／购物券余额（欠顾客的）、借款、实收资本等，按店填。右边是各店开账汇总，未分配利润＝资产－负债－实收资本，自动倒算。', 'M', height=48)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 16, 'B': 5, 'C': 13, 'D': 13, 'E': 13, 'F': 13, 'G': 20, 'H': 2, 'I': 30, 'J': 14, 'K': 14, 'L': 14, 'M': 14})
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
    jc, qw, gd, tx = q(JC), q(QW), q(GD), q(TX)
    QWr = lambda c: f'{qw}${QWc[c]}${R0}:${QWc[c]}${QW1}'
    G = lambda c: f'{gd}${GDc[c]}${R0}:${GDc[c]}${GD1}'
    T = lambda c: f'{tx}${TXc[c]}${R0}:${TXc[c]}${TX1}'
    lines = [
        ('资金账户期初（个人代付为负）', lambda k: f'=SUM({jc}${ACCc["o" + str(k)]}${ACC0}:${ACCc["o" + str(k)]}${ACC1})'),
        ('期初往来（应收－应付＋其他）', lambda k: f'=SUMIFS({QWr("ar")},{QWr("store")},{jc}${STc["name"]}${ST0 + k - 1})'
                                         f'-SUMIFS({QWr("ap")},{QWr("store")},{jc}${STc["name"]}${ST0 + k - 1})'
                                         f'+SUMIFS({QWr("ot")},{QWr("store")},{jc}${STc["name"]}${ST0 + k - 1})'),
        ('库存商品（开账库存）', lambda k: f'=N({jc}${STc["inv0"]}${ST0 + k - 1})'),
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
    assert last == QC_RE
    total(ws, last, 'I', '＝未分配利润（倒算，贷方）')
    for c in 'JKLM':
        total(ws, last, c, f'=SUM({c}{QC_SUM0}:{c}{last - 1})', MONEY)


# ===================================================================== 资金流水
def _zj(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'{CO} 资金流水（三家店、所有账户混合登记）', 'AF')
    note(ws, '一行一笔，收入、支出只填一边，每行自动算这个账户的余额。门店：这笔钱是哪家店的；几家店一起的填「公共」（按分摊权重分）。'
             '收银款到账（存现金、银行卡结算、聚合支付到账）类别选「收银到账」并选收银渠道：一笔到账含几家店的，门店空着，填营业日期（这笔是哪几天的营业款），自动按那几天各店的收银金额分；'
             '扣了手续费的，收入填实际到账，手续费填扣掉的。付供应商、付挂账、收客户欠款、往来要选往来单位。自己账户互转选「内部转账」填对方账户；店和店之间结算再填对方门店。灰色列自动。', 'AF', height=72)
    ws.freeze_panes = 'E4'
    widths(ws, {'A': 11, 'B': 10, 'C': 12, 'D': 12, 'E': 16, 'F': 9, 'G': 11, 'H': 11, 'I': 9, 'J': 8, 'K': 22, 'L': 12, 'M': 12,
                'N': 9, 'O': 12, 'P': 10, 'Q': 10, 'R': 14, 'S': 13, 'T': 30, 'U': 8, 'V': 7, 'W': 12, 'X': 7, 'Y': 7, 'Z': 7,
                'AA': 12, 'AB': 12, 'AC': 12, 'AD': 5, 'AE': 9, 'AF': 5})
    heads(ws, 3, 'A', ['日期', '门店\n(公共＝分摊)', '账户', '类别', '往来单位', '收银渠道', '营业日期起', '营业日期止', '报销人员', '经办人', '摘要',
                       '收入', '支出', '手续费\n(收银到账)', '对方账户\n(内部转账)', '对方门店\n(店间结算)', '单据号', '备注',
                       '本账户余额', '问题提示', '类型', '年月', '净额', '份额1', '份额2', '份额3', '店1金额', '店2金额', '店3金额', '对方有效',
                       '手续费(数)', '对方店序'], height=40)
    for i, c in enumerate(('X', 'Y', 'Z')):
        head(ws, 3, c, f"={q(JC)}${STc['name']}${ST0 + i}&\"份额\"")
    for i, c in enumerate(('AA', 'AB', 'AC')):
        head(ws, 3, c, f"={q(JC)}${STc['name']}${ST0 + i}&\"金额\"")
    Z = ZJc
    for r in range(R0, ZJ1 + 1):
        inp(ws, r, 'A', None, DATE)
        for c in 'BCDEF':
            inp(ws, r, c)
        inp(ws, r, 'G', None, DATE); inp(ws, r, 'H', None, DATE)
        for c in 'IJK':
            inp(ws, r, c)
        for c in 'LMN':
            inp(ws, r, c, None, MONEY)
        for c in 'OPQR':
            inp(ws, r, c)
        tr = f'$U$4:$U{r},"内部转账"'
        bal = (f'INDEX(账户期初,MATCH($C{r},账户,0))+SUMIFS($L$4:$L{r},$C$4:$C{r},$C{r})-SUMIFS($M$4:$M{r},$C$4:$C{r},$C{r})'
               f'+SUMIFS($M$4:$M{r},$O$4:$O{r},$C{r},{tr})-SUMIFS($L$4:$L{r},$O$4:$O{r},$C{r},{tr})')
        auto(ws, r, 'S', f'=IF($C{r}="","",IFERROR({bal},""))', MONEY)
        rawt = f'INDEX(类别类型,MATCH($D{r},类别,0))'
        auto(ws, r, 'U', f'=IF($C{r}="","",IF(ISNA(MATCH($C{r},账户,0)),"",IF($D{r}="","待查",IFERROR(IF(AND({rawt}="收银到账",ISNA(MATCH($F{r},渠道,0))),'
                         f'"待查",{rawt}&""),"待查"))))')
        auto(ws, r, 'V', '=' + ymf(f'$A{r}'), INT)
        auto(ws, r, 'W', f'=IF($U{r}="",0,N($L{r})-N($M{r}))', MONEY)
        d0 = f'IF(ISNUMBER($G{r}),$G{r},DATE(YEAR($A{r}),MONTH($A{r}),1))'
        d1 = f'IF(ISNUMBER($H{r}),$H{r},IF(ISNUMBER($G{r}),$G{r},EOMONTH($A{r},0)))'
        chcol = f'INDEX(收银渠道额,0,MATCH($F{r},渠道,0))'
        for k, c in enumerate(('X', 'Y', 'Z'), 1):
            w = f'IFERROR(INDEX(类别权重{k},MATCH($D{r},类别,0)),默认权重{k})'
            pos = (f'IFERROR(SUMIFS({chcol},收银门店,INDEX(门店,{k}),收银日期,">="&{d0},收银日期,"<="&{d1})'
                   f'/SUMIFS({chcol},收银日期,">="&{d0},收银日期,"<="&{d1}),{w})')
            auto(ws, r, c, f'=IF($U{r}="",0,IF(ISNUMBER(MATCH($B{r},门店,0)),IF($B{r}=INDEX(门店,{k}),1,0),'
                           f'IF(AND($U{r}="收银到账",$B{r}<>"{PUB}",ISNUMBER(MATCH($F{r},渠道,0)),ISNUMBER($A{r})),{pos},{w})))', '0.0%')
        for c, sc in (('AA', 'X'), ('AB', 'Y'), ('AC', 'Z')):
            auto(ws, r, c, f'=$W{r}*{sc}{r}', MONEY)
        auto(ws, r, 'AD', f'=IF($O{r}="",0,IF(ISNUMBER(MATCH($O{r},账户,0)),1,0))', INT)
        auto(ws, r, 'AE', f'=IF($U{r}="",0,N($N{r}))', MONEY)
        auto(ws, r, 'AF', f'=IF($P{r}="",0,IFERROR(MATCH($P{r},门店,0),0))', INT)
        t = f'$U{r}'
        auto(ws, r, 'T', codechain([
            (f'NOT(ISNUMBER($A{r}))', '日期没填或不是日期'),
            (f'$A{r}<开账日期', '日期在开账日期以前（开账前的余额填在期初）'),
            (f'$C{r}=""', '缺账户'),
            (f'ISNA(MATCH($C{r},账户,0))', '账户不在基础资料（这笔不算）'),
            (f'$D{r}=""', '缺类别（这笔先算待查）'),
            (f'ISNA(MATCH($D{r},类别,0))', '类别不在收支类别（这笔先算待查）'),
            (f'AND(N($L{r})<>0,N($M{r})<>0)', '收入、支出只填一边'),
            (f'N($L{r})+N($M{r})=0', '缺金额'),
            (f'AND($B{r}<>"",$B{r}<>"{PUB}",ISNA(MATCH($B{r},门店,0)))', '门店不对（从下拉选，几家店一起的填「公共」）'),
            (f'AND({t}="内部转账",$O{r}="")', '内部转账要填对方账户'),
            (f'AND($O{r}<>"",ISNA(MATCH($O{r},账户,0)))', '对方账户不在基础资料'),
            (f'AND($O{r}<>"",$O{r}=$C{r},$P{r}="")', '对方账户不能是本账户（店间结算才填同一个账户＋对方门店）'),
            (f'AND($O{r}<>"",{t}<>"内部转账")', '填了对方账户的话，类别要选内部转账'),
            (f'AND($P{r}<>"",ISNA(MATCH($P{r},门店,0)))', '对方门店不对'),
            (f'AND($P{r}<>"",{t}<>"内部转账")', '对方门店只在内部转账（店间结算）填'),
            (f'AND(IFERROR({rawt},"")="收银到账",$F{r}="")', '收银到账要选收银渠道（这笔先算待查）'),
            (f'AND($F{r}<>"",ISNA(MATCH($F{r},渠道,0)))', '收银渠道不对（从下拉选；收银到账的这笔先算待查）'),
            (f'AND(N($N{r})<>0,{t}<>"收银到账")', '手续费只在收银到账填'),
            (f'AND($N{r}<>"",NOT(ISNUMBER($N{r})))', '手续费要填数字'),
            (f'AND(OR({t}="付款",{t}="收款",{t}="往来",{t}="借入",{t}="还款"),$E{r}="")', '付款、收款、往来、借款要选往来单位'),
            (f'AND($E{r}<>"",ISNA(MATCH($E{r},往来,0)))', '往来单位不在往来单位表'),
            (f'AND(ISNUMBER($H{r}),ISNUMBER($G{r}),$H{r}<$G{r})', '营业日期止早于起'),
            (f'AND($F{r}<>"",{t}<>"收银到账")', '注意：填了收银渠道，但类别不是收银到账'),
            (f'AND($B{r}="",{t}<>"收银到账",{t}<>"内部转账")', '注意：门店没选，按公共比例分到各店'),
            (f'AND({t}="收银到账",$B{r}="",IFERROR(SUMIFS({chcol},收银日期,">="&{d0},收银日期,"<="&{d1}),0)=0)',
             '注意：营业日期里没有这个渠道的收银，按公共比例分'),
            (f'AND({t}="收入",N($M{r})<>0)', '注意：收入类别记在支出（退款可以，其他请看一下）'),
            (f'AND({t}="费用",N($L{r})<>0)', '注意：费用类别记在收入（退回可以，其他请看一下）'),
            (f'AND(N($S{r})<0,IFERROR(INDEX(账户类型,MATCH($C{r},账户,0)),"")<>"个人代付")', '注意：余额为负：期初没填或漏记收入'),
        ], empty_if=f'AND($A{r}="",$C{r}="",N($L{r})=0,N($M{r})=0)'))
    tip_rules(ws, 'T', R0, ZJ1)
    ws.auto_filter.ref = f'A3:AF{ZJ1}'
    dv_list(ws, '=L_门店', f'B{R0}:B{ZJ1}'); dv_list(ws, '=L_店', f'P{R0}:P{ZJ1}')
    dv_list(ws, '=L_账户', f'C{R0}:C{ZJ1}'); dv_list(ws, '=L_账户', f'O{R0}:O{ZJ1}')
    dv_list(ws, '=L_类别', f'D{R0}:D{ZJ1}')
    dv_list(ws, '=L_往来', f'E{R0}:E{ZJ1}'); dv_list(ws, '=L_往来', f'I{R0}:I{ZJ1}')
    dv_list(ws, '=L_渠道', f'F{R0}:F{ZJ1}')


# ===================================================================== 系统导出贴上的表：通用
def positions(ws, fields, pos0, hdr_col, r0, r1, last_paste, empty_col):
    """row 2 from pos0: column number of each field in the first header row (empty_col when missing); row 1 = labels"""
    p0 = CI(pos0)
    first = CL(p0 - 1)
    helper(ws, 1, first, '表头行')
    helper(ws, 2, first, f'=IFERROR(MATCH(1,${hdr_col}${r0}:${hdr_col}${r1},0),0)', INT)
    pos = {}
    for i, f in enumerate(fields):
        c = CL(p0 + i)
        helper(ws, 1, c, f)
        helper(ws, 2, c, f'=IF(${first}$2=0,{empty_col},IFERROR(MATCH("{f}",INDEX($A${r0}:${last_paste}${r1},${first}$2,0),0),{empty_col}))', INT)
        pos[f] = f'${c}$2'
    return pos


# ===================================================================== 收银汇总
def _sk(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 收银汇总（系统《收银汇总报表(按日期)》整张贴，A4 开始，往下接着贴）', 'BE')
    note(ws, '每个月每家店导出一次，从 A4 开始整张贴（标题、表头、小计、合计一起贴也没关系，只算有日期、认得出门店的行）；同一家店同一天贴了两次，后面那行不算。'
             '右边灰色自动算：营业收入＝各付款方式合计－零钱包存入（＝实际销售金额－抹零）；各付款方式按「核算设置」归到 13 个结算渠道，到账的渠道变成待到账营业款，'
             '资金流水记了「收银到账」就冲掉；储值卡、零钱包、购物券冲减预收；储值卡充值、零钱包存入是预收。门店按系统店号（或店名）对基础资料。', 'BE', height=60)
    ws.freeze_panes = 'A4'
    for c in range(1, CI('BE') + 1):
        ws.column_dimensions[CL(c)].width = 9
    ws.column_dimensions['BF'].width = 2
    c = ws.cell(3, 1, '↓ 从这一格开始贴系统导出的整张表（A～BE）；第一次贴的表头决定各栏的位置')
    c.font = F_NOTE
    g0 = CI(SKc['g0'])
    hdrs = [('BG', '是表头'), ('BH', '门店'), ('BI', '销售日期'), ('BJ', '年月'), ('BK', '计入')] + \
           [(CL(g0 + i), CHANNELS[i][0]) for i in range(N_CH)] + \
           [(SK_AFTER['wallet_in'], '零钱包存入'), (SK_AFTER['topup'], '储值卡充值'), (SK_AFTER['rev'], '营业收入'), (SK_AFTER['chk'], '付款合计差'),
            (SK_AFTER['tip'], '问题提示')]
    for c, t in hdrs:
        head(ws, 3, c, t, helper=(c != SK_AFTER['tip']))
    ws.row_dimensions[3].height = 30
    fields = SK_FIELDS + [x for ch in CHANNELS for x in ch[2]] + SK_INFO
    pos = positions(ws, fields, SK_POS0, 'BG', R0, SK1, SK_LAST_PASTE, SK_EMPTY_COL)
    widths(ws, {'BG': 5, 'BH': 9, 'BI': 11, 'BJ': 7, 'BK': 5, 'BY': 10, 'BZ': 10, 'CA': 12, 'CB': 9, 'CC': 34})
    for i in range(N_CH):
        ws.column_dimensions[CL(g0 + i)].width = 11
    for r in range(R0, SK1 + 1):
        row = f'$A{r}:$BF{r}'
        v = lambda f: f'INDEX({row},1,{pos[f]})'
        n = lambda f: num(v(f))
        helper(ws, r, 'BG', f'=IF(AND(COUNTIF($A{r}:$BE{r},"收银合计")>0,COUNTIF($A{r}:$BE{r},"销售日期")>0),1,0)', INT)
        no, nm = f'TRIM({v("店号")}&"")', f'TRIM({v("店名")}&"")'
        helper(ws, r, 'BH', f'=IF($BG{r}=1,"",{store_of(no, nm)})')
        helper(ws, r, 'BI', f'=IF($BG{r}=1,"",{datev(v("销售日期"))})', DATE)
        helper(ws, r, 'BJ', '=' + ymf(f'$BI{r}'), INT)
        prev = f'COUNTIFS($BH$3:$BH{r - 1},$BH{r},$BI$3:$BI{r - 1},$BI{r})'
        helper(ws, r, 'BK', f'=IF(AND($BH{r}<>"",ISNUMBER($BI{r})),IF(AND($BI{r}>=开账日期,{prev}=0),1,0),0)', INT)
        for i, (name, mode, cols) in enumerate(CHANNELS):
            helper(ws, r, CL(g0 + i), f'=IF($BK{r}=0,0,' + '+'.join(n(c) for c in cols) + ')', MONEY)
        A = SK_AFTER
        helper(ws, r, A['wallet_in'], f'=IF($BK{r}=0,0,{n("零钱包存入")})', MONEY)
        helper(ws, r, A['topup'], f'=IF($BK{r}=0,0,' + '+'.join(n(c) for c in TOPUP_COLS) + ')', MONEY)
        g = f'{CL(g0)}{r}:{CL(g0 + N_CH - 1)}{r}'
        helper(ws, r, A['rev'], f'=SUM({g})-{A["wallet_in"]}{r}-{A["topup"]}{r}', MONEY)
        helper(ws, r, A['chk'], f'=IF($BK{r}=0,0,ROUND(SUM({g})-{A["topup"]}{r}-{n("收银合计")},2))', MONEY)
        info = '+'.join(f'ABS({n(c)})' for c in SK_INFO)
        auto(ws, r, A['tip'], codechain([
            (f'AND(ISNUMBER($BI{r}),$BH{r}="")', '店号、店名对不上基础资料的门店（这行不算）'),
            (f'AND($BH{r}<>"",NOT(ISNUMBER($BI{r})))', '销售日期不对（这行不算）'),
            (f'$BI{r}<开账日期', '（开账以前的，不算）'),
            (f'$BK{r}=0', '（同一家店同一天贴过了，这行不算）'),
            (f'ABS($CB{r})>=0.01', '付款方式合计≠收银合计（请看导出的栏有没有变）'),
            (f'ABS({A["rev"]}{r}-({n("实际销售金额")}-{n("抹零")}))>=0.01', '注意：收银合计－零钱包存入≠实际销售金额－抹零'),
            (f'({info})>=0.01', '注意：有预定、收支现金、赠送、计次卡等金额，没有单独处理'),
        ], empty_if=f'AND($BH{r}="",NOT(ISNUMBER($BI{r})))'))
    tip_rules(ws, SK_AFTER['tip'], R0, SK1)
    head(ws, 1, 'BG', '第一个表头在第几行（相对 A4）', helper=True)


# ===================================================================== 购销进货
def _jh(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 购销进货（系统《供应商应付款明细报表》整张贴，A4 开始，往下接着贴）', 'AF')
    note(ws, '正常采购（购销）的进货、退货：按门店每月导出一次，从 A4 开始整张贴（标题、统计时间、表头、小计、合计一起贴）。每一批的「统计时间」那一行，N 列选门店（一批是一家店的；'
             '系统不能按店导出就选「公共」按比例分）。有单号的明细行就算明细，没有明细只有供应商小计就算小计；入账日期＝应付款日期，没有就用统计时间的结束日；O 列可以手填改。'
             '同一家店同一张单（或同一期同一个供应商的小计）贴了两次，后面的不算。供应商按 [编码] 对往来单位。', 'AF', height=60)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 5, 'B': 7, 'C': 13, 'D': 34, 'E': 14, 'F': 12, 'G': 12, 'H': 12, 'I': 6, 'J': 7, 'K': 11, 'L': 14, 'M': 2,
                'N': 10, 'O': 11, 'P': 5, 'Q': 5, 'R': 11, 'S': 10, 'T': 6, 'U': 5, 'V': 9, 'W': 20, 'X': 12, 'Y': 11, 'Z': 7,
                'AA': 10, 'AB': 11, 'AC': 11, 'AD': 11, 'AE': 11, 'AF': 32})
    c = ws.cell(3, 1, '↓ 从这一格开始贴（A～L）')
    c.font = F_NOTE
    J = JHc
    head(ws, 3, J['store_in'], '门店\n(每批填一次)')
    head(ws, 3, J['date_in'], '入账日期\n(空＝自动)')
    for k, t in (('batch', '批次'), ('pend', '统计止'), ('store', '门店'), ('kind', '行类'), ('use', '计入'), ('code', '供应商编码'), ('sup', '供应商'),
                 ('amt', '金额'), ('d', '入账日期'), ('ym', '年月'), ('key', '查重键'), ('paid', '系统已付')):
        head(ws, 3, J[k], t, helper=True)
    for i, k in enumerate(('a1', 'a2', 'a3')):
        head(ws, 3, J[k], f"={q(JC)}${STc['name']}${ST0 + i}&\"金额\"", helper=True)
    head(ws, 3, J['tip'], '问题提示')
    ws.row_dimensions[3].height = 36
    head(ws, 3, J['is_hdr'], '是表头', helper=True)
    pos = positions(ws, JH_FIELDS, JH_POS0, J['is_hdr'], R0, JH1, JH_LAST_PASTE, JH_EMPTY_COL)
    for r in range(R0, JH1 + 1):
        inp(ws, r, J['store_in']); inp(ws, r, J['date_in'], None, DATE)
        row = f'$A{r}:$M{r}'
        v = lambda f: f'INDEX({row},1,{pos[f]})'
        stat = f'COUNTIF($A{r}:$L{r},"统计时间*")>0'
        helper(ws, r, J['is_hdr'], f'=IF(COUNTIF($A{r}:$L{r},"单据金额")>0,1,0)', INT)
        helper(ws, r, J['batch'], f'=N({J["batch"]}{r - 1})+IF({stat},1,0)', INT)
        stxt = f'INDEX($A{r}:$L{r},MATCH("统计时间*",$A{r}:$L{r},0))'
        dt = f'TRIM(MID({stxt},FIND("到",{stxt})+1,11))'
        helper(ws, r, J['pend'], f'=IF({stat},IFERROR(DATE(LEFT({dt},4),MID({dt},6,2),MID({dt},9,2)),""),IF(N({J["batch"]}{r})=0,"",{J["pend"]}{r - 1}))', DATE)
        helper(ws, r, J['store'], f'=IF(${J["store_in"]}{r}<>"",${J["store_in"]}{r}&"",IF({stat},"",{J["store"]}{r - 1}&""))')
        kind = (f'=IF({stat},"统计",IF(${J["is_hdr"]}{r}=1,"表头",IF(COUNTIF($A{r}:$L{r},"供应商小计*")>0,"小计",'
                f'IF(COUNTIF($A{r}:$L{r},"合计*")>0,"合计",IF(AND(ISNUMBER(--({v("行号")}&"")),{v("单号")}&""<>""),"明细",'
                f'IF(COUNTA($A{r}:$L{r})=0,"","其他"))))))')
        helper(ws, r, J['kind'], kind)
        nm = f'{v("供应商名称")}&""'
        helper(ws, r, J['code'], f'=IF(${J["kind"]}{r}="明细",TRIM({v("供应商")}&""),IF(${J["kind"]}{r}="小计",'
                                 f'IFERROR(MID({nm},FIND("[",{nm})+1,FIND("]",{nm})-FIND("[",{nm})-1),""),""))')
        helper(ws, r, J['sup'], f'=IF(${J["code"]}{r}="","",IFERROR(INDEX(往来,MATCH(${J["code"]}{r},往来编码,0))&"",""))')
        helper(ws, r, J['amt'], f'=IF(OR(${J["kind"]}{r}="明细",${J["kind"]}{r}="小计"),{num(v("单据金额"))},0)', MONEY)
        dd = datev(v('应付款日期'))
        helper(ws, r, J['d'], f'=IF(ISNUMBER(${J["date_in"]}{r}),${J["date_in"]}{r},IF(AND(${J["kind"]}{r}="明细",ISNUMBER({dd})),{dd},${J["pend"]}{r}))', DATE)
        helper(ws, r, J['ym'], '=' + ymf(f'${J["d"]}{r}'), INT)
        helper(ws, r, J['key'], f'=IF(${J["kind"]}{r}="明细",${J["store"]}{r}&"|"&{v("单号")},IF(${J["kind"]}{r}="小计",'
                                f'${J["store"]}{r}&"|"&${J["ym"]}{r}&"|"&${J["code"]}{r},""))')
        level = (f'OR(${J["kind"]}{r}="明细",AND(${J["kind"]}{r}="小计",'
                 f'COUNTIFS(${J["batch"]}${R0}:${J["batch"]}${JH1},${J["batch"]}{r},${J["kind"]}${R0}:${J["kind"]}${JH1},"明细")=0))')
        ok_store = f'OR(ISNUMBER(MATCH(${J["store"]}{r},门店,0)),${J["store"]}{r}="{PUB}")'
        helper(ws, r, J['use'], f'=IF(AND({level},{ok_store},${J["sup"]}{r}<>"",ISNUMBER(${J["d"]}{r})),'
                                f'IF(AND(${J["d"]}{r}>=开账日期,COUNTIF(${J["key"]}$3:${J["key"]}{r - 1},${J["key"]}{r})=0),1,0),0)', INT)
        for k, c in enumerate(('a1', 'a2', 'a3'), 1):
            helper(ws, r, J[c], f'=IF(${J["use"]}{r}=0,0,${J["amt"]}{r}*{share(f"${J["store"]}{r}", k)})', MONEY)
        helper(ws, r, J['paid'], f'=IF(${J["use"]}{r}=0,0,{num(v("已付金额"))})', MONEY)
        dup = f'COUNTIF(${J["key"]}$3:${J["key"]}{r - 1},${J["key"]}{r})>0'
        auto(ws, r, J['tip'], codechain([
            (f'N(${J["batch"]}{r})=0', '上面没有「统计时间」那一行（整张贴，包括标题）'),
            (f'${J["store"]}{r}=""', '这一批没选门店（在统计时间那一行的 N 列选）'),
            (f'NOT({ok_store})', '门店不对（选一家店或「公共」）'),
            (f'${J["code"]}{r}=""', '认不出供应商编码'),
            (f'${J["sup"]}{r}=""', '供应商编码不在往来单位（先加进往来单位）'),
            (f'NOT(ISNUMBER(${J["d"]}{r}))', '没有入账日期（统计时间认不出来，O 列手填）'),
            (f'${J["d"]}{r}<开账日期', '（开账以前的，不算）'),
            (f'{dup}', '（贴过了，不算）'),
            (f'AND(${J["kind"]}{r}="小计",${J["use"]}{r}=0)', '（这一批有明细，小计不算）'),
            (f'IFERROR(INDEX(经营方式,MATCH(${J["code"]}{r},往来编码,0)),"")<>"购销"', '注意：这个供应商的经营方式不是购销（联营的请用联营结算）'),
        ], empty_if=f'AND(${J["kind"]}{r}<>"明细",${J["kind"]}{r}<>"小计")'))
    tip_rules(ws, J['tip'], R0, JH1)
    dv_list(ws, '=L_门店', f'{J["store_in"]}{R0}:{J["store_in"]}{JH1}')


# ===================================================================== 联营结算
def _ly(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 联营结算（系统《供应商结算》整张贴，A4 开始，往下接着贴）', 'BJ')
    note(ws, '联营、代销专柜的结算：每次结算导出后从 A4 开始整张贴（标题、表头、合计一起贴）。按分店编号（或分店名称）认门店，按专柜编码认供应商；结束日期那个月入账。'
             '销售额＝正常销售＋特价销售（已经在收银里算过营业收入）；返还金额＝要付给专柜的（联营成本、应付账款）；结算金额（扣点）＝超市赚的。应付款号一样的贴两次，后面的不算。'
             '联营商品不算库存。', 'BJ', height=48)
    ws.freeze_panes = 'A4'
    for c in range(1, CI('AR') + 1):
        ws.column_dimensions[CL(c)].width = 9
    ws.column_dimensions['AS'].width = 2
    c = ws.cell(3, 1, '↓ 从这一格开始贴（A～AR）')
    c.font = F_NOTE
    Y = LYc
    for k, t in (('is_hdr', '是表头'), ('store', '门店'), ('d0', '开始日期'), ('d1', '结束日期'), ('ym', '年月'), ('key', '查重键'), ('use', '计入'),
                 ('code', '编码'), ('sup', '供应商'), ('sales', '销售额'), ('comm', '扣点(结算金额)'), ('rent', '固定租金'), ('fees', '手续费'),
                 ('ret', '返还金额'), ('diff', '核对差')):
        head(ws, 3, Y[k], t, helper=True)
    head(ws, 3, Y['tip'], '问题提示')
    ws.row_dimensions[3].height = 30
    widths(ws, {Y['store']: 9, Y['d0']: 11, Y['d1']: 11, Y['sup']: 18, Y['sales']: 12, Y['comm']: 11, Y['ret']: 12, Y['tip']: 32})
    pos = positions(ws, LY_FIELDS, LY_POS0, Y['is_hdr'], R0, LY1, LY_LAST_PASTE, LY_EMPTY_COL)
    fees = ['银行卡手续费', '储值卡手续费', '购物券手续费', '其它付款方式手续费', '泰格pay手续费', '微信手续费', '支付宝手续费', '信用卡手续费']
    for r in range(R0, LY1 + 1):
        row = f'$A{r}:$AS{r}'
        v = lambda f: f'INDEX({row},1,{pos[f]})'
        n = lambda f: num(v(f))
        c = lambda k: f'${Y[k]}{r}'
        helper(ws, r, Y['is_hdr'], f'=IF(AND(COUNTIF($A{r}:$AR{r},"返还金额")>0,COUNTIF($A{r}:$AR{r},"专柜编码")>0),1,0)', INT)
        sno, snm = 'TRIM(' + v('分店编号') + '&"")', 'TRIM(' + v('分店名称') + '&"")'
        helper(ws, r, Y['store'], f'=IF({c("is_hdr")}=1,"",{store_of(sno, snm)})')
        helper(ws, r, Y['d0'], f'=IF({c("is_hdr")}=1,"",{datev(v("开始日期"))})', DATE)
        helper(ws, r, Y['d1'], f'=IF({c("is_hdr")}=1,"",{datev(v("结束日期"))})', DATE)
        helper(ws, r, Y['ym'], '=' + ymf(c('d1')), INT)
        helper(ws, r, Y['code'], f'=IF({c("is_hdr")}=1,"",TRIM({v("专柜编码")}&""))')
        helper(ws, r, Y['sup'], f'=IF({c("code")}="","",IFERROR(INDEX(往来,MATCH({c("code")},往来编码,0))&"",""))')
        doc = f'TRIM({v("应付款号")}&"")'
        helper(ws, r, Y['key'], f'=IF(OR({c("store")}="",NOT(ISNUMBER({c("d1")}))),"",IF({doc}<>"",{doc},{c("store")}&"|"&{c("code")}&"|"&TEXT({c("d0")},"yyyymmdd")&"|"&TEXT({c("d1")},"yyyymmdd")))')
        helper(ws, r, Y['use'], f'=IF(AND({c("key")}<>"",{c("sup")}<>""),IF(AND({c("d1")}>=开账日期,COUNTIF(${Y["key"]}$3:${Y["key"]}{r - 1},{c("key")})=0),1,0),0)', INT)
        g = lambda body: f'=IF({c("use")}=0,0,{body})'
        helper(ws, r, Y['sales'], g(f'{n("正常销售金额")}+{n("特价销售金额")}'), MONEY)
        helper(ws, r, Y['comm'], g(n('结算金额')), MONEY)
        helper(ws, r, Y['rent'], g(n('固定租金')), MONEY)
        helper(ws, r, Y['fees'], g('+'.join(n(f) for f in fees)), MONEY)
        helper(ws, r, Y['ret'], g(n('返还金额')), MONEY)
        helper(ws, r, Y['diff'], f'=ROUND({c("sales")}-{c("comm")}-{c("rent")}-{c("fees")}-{c("ret")},2)', MONEY)
        auto(ws, r, Y['tip'], codechain([
            (f'{c("store")}=""', '分店编号、分店名称对不上基础资料的门店（这行不算）'),
            (f'NOT(ISNUMBER({c("d1")}))', '结束日期不对（这行不算）'),
            (f'{c("sup")}=""', '专柜编码不在往来单位（先加进往来单位，这行先不算）'),
            (f'{c("d1")}<开账日期', '（开账以前的，不算）'),
            (f'{c("use")}=0', '（贴过了，不算）'),
            (f'ABS({c("diff")})>=0.05', '注意：返还金额≠销售额－扣点－租金－手续费'),
            (f'IFERROR(INDEX(经营方式,MATCH({c("code")},往来编码,0)),"")="购销"', '注意：这个供应商的经营方式是购销'),
        ], empty_if=f'AND({c("store")}="",NOT(ISNUMBER({c("d1")})),{c("code")}="")'))
    tip_rules(ws, Y['tip'], R0, LY1)


# ===================================================================== 供应商对账
def _dz(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'{CO} 供应商对账（扣点、返利、费用；跟原来的《供应商对账应付表》一样，手填）', 'AI')
    note(ws, '对账时一张对账单一行（按门店分开）：门店、账期、供应商编码；销售金额、应付金额照对账单填（核对用，应付以导入的进货、联营结算为准）；'
             '各项扣款填正数，自动冲减应付，按核算设置记到利润（返点、负毛利冲平冲减成本；新品、堆头、节庆等算其他业务收入；水电冲减费用；质保金记其他应付；付款抹零算其他收入）。'
             '实付金额＝应付－扣款，钱在资金流水付（类别「付供应商货款」）。第 3 行是每一栏的处理方式（自动）。', 'AI', height=60)
    ws.freeze_panes = 'E5'
    D = DZc
    A = DZ_AFTER
    i0 = CI(D['d0'])
    icols = [CL(i0 + i) for i in range(len(DED_ITEMS))]
    widths(ws, {'A': 11, 'B': 10, 'C': 11, 'D': 9, 'E': 12, 'F': 12, A['total']: 12, A['pay']: 12, A['status']: 12, A['paydate']: 11,
                A['note']: 26, A['sup']: 20, A['mode']: 7, A['ym']: 7, A['cost']: 11, A['other']: 11, A['exp']: 11, A['oinc']: 11, A['dep']: 11,
                A['tip']: 30})
    for c in icols:
        ws.column_dimensions[c].width = 10
    heads(ws, 4, 'A', ['对账日期', '门店', '账期', '供应商编码', '销售金额\n(联营)', '应付金额'] + DED_ITEMS + ['扣款合计', '实付金额', '账单状态', '付款日期', '备注'],
          height=36)
    for k, t in (('sup', '供应商'), ('mode', '经营方式'), ('ym', '年月'), ('cost', '冲减成本'), ('other', '其他业务收入'), ('exp', '冲减费用'),
                 ('oinc', '其他收入'), ('dep', '质保金'), ('okt', '冲应付合计')):
        head(ws, 4, A[k], t, helper=True)
    head(ws, 4, A['tip'], '问题提示')
    plain(ws, 3, 'F', '处理方式 →')
    for i, c in enumerate(icols):
        helper(ws, 3, c, f'=INDEX(扣款方式,{i + 1})&""')
    mrow = f'${icols[0]}$3:${icols[-1]}$3'
    for r in range(DZ0, DZ1 + 1):
        inp(ws, r, 'A', None, DATE); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D', None, '@')
        inp(ws, r, 'E', None, MONEY); inp(ws, r, 'F', None, MONEY)
        for c in icols:
            inp(ws, r, c, None, MONEY)
        items = f'{icols[0]}{r}:{icols[-1]}{r}'
        auto(ws, r, A['total'], f'=SUM({items})', MONEY)
        auto(ws, r, A['pay'], f'=IF(AND(N(F{r})=0,{A["total"]}{r}=0),"",N(F{r})-{A["total"]}{r})', MONEY)
        inp(ws, r, A['status']); inp(ws, r, A['paydate'], None, DATE); inp(ws, r, A['note'])
        helper(ws, r, A['sup'], f'=IF($D{r}="","",IFERROR(INDEX(往来,MATCH($D{r}&"",往来编码,0))&"",""))')
        helper(ws, r, A['mode'], f'=IF($D{r}="","",IFERROR(INDEX(经营方式,MATCH($D{r}&"",往来编码,0))&"",""))')
        helper(ws, r, A['ym'], '=' + ymf(f'$A{r}'), INT)
        ok = f'AND({A["sup"]}{r}<>"",ISNUMBER(MATCH($B{r},门店,0)),ISNUMBER($A{r}))'
        for k, mode in (('cost', '冲减成本'), ('other', '其他业务收入'), ('exp', '冲减费用'), ('oinc', '其他收入'), ('dep', '质保金')):
            helper(ws, r, A[k], f'=IF({ok},SUMIF({mrow},"{mode}",{items}),0)', MONEY)
        helper(ws, r, A['okt'], f'=SUM({A["cost"]}{r}:{A["dep"]}{r})', MONEY)
        auto(ws, r, A['tip'], codechain([
            (f'NOT(ISNUMBER($A{r}))', '对账日期没填或不是日期（这行不算）'),
            (f'$A{r}<开账日期', '对账日期在开账以前'),
            (f'ISNA(MATCH($B{r},门店,0))', '门店不对（一家店一行，不能填公共）'),
            (f'$D{r}=""', '缺供应商编码'),
            (f'{A["sup"]}{r}=""', '供应商编码不在往来单位'),
            (f'COUNTIF({items},"<0")>0', '注意：扣款有负数（退给供应商的？请看一下）'),
            (f'AND($F{r}<>"",{A["pay"]}{r}<0)', '注意：扣款比应付还多'),
        ], empty_if=f'AND($A{r}="",$B{r}="",$D{r}="",SUM({items})=0)'))
    tip_rules(ws, A['tip'], DZ0, DZ1)
    dv_list(ws, '=L_店', f'B{DZ0}:B{DZ1}')
    dv_list(ws, ','.join(DZ_STATUS), f'{A["status"]}{DZ0}:{A["status"]}{DZ1}')
    ws.auto_filter.ref = f'A4:{A["tip"]}{DZ1}'


# ===================================================================== 系统导出贴上的表：店间调拨、盘盈盘亏、商品损耗、库存调整、商品领用
MISS_L = CL(PASTE_MISS)


def store_name(x):
    """门店 from what an export writes: 门店名称, 系统店名 or 系统店号 ("" when none fits)"""
    return (f'IF({x}="","",IF(ISNUMBER(MATCH({x},门店,0)),{x},IFERROR(INDEX(门店,MATCH({x},门店系统名,0))&"",'
            f'IFERROR(INDEX(门店,MATCH({x},门店号,0))&"",""))))')


def dval(x):
    """a date cell (time of day cut off) or text like 2026-10-31 / 2026/10/31"""
    return f'IF(ISNUMBER({x}),INT({x}),IFERROR(DATE(LEFT({x}&"",4),MID({x}&"",6,2),MID({x}&"",9,2)),""))'


class Paste:
    """a system export pasted at A4 (A..T), batch after batch; every row is read with the header row of its batch
    (header table on the right, hidden: the row of the k-th header and the column of every field in it)"""
    def __init__(self, ws, C, H, fields, anchors, r1):
        self.ws, self.C, self.H, self.fields, self.anchors, self.r1 = ws, C, H, fields, anchors, r1

    def g(self, k, r):
        return f'${self.C[k]}{r}'

    def row(self, r):
        return f'$A{r}:${PASTE_LAST}{r}'

    def pos(self, key, r):
        h = self.H[key]
        return f'INDEX(${h}${R0}:${h}${R0 + N_HDR - 1},MAX(1,MIN({self.g("hk", r)},{N_HDR})))'

    def v(self, key, r):
        return f'INDEX($A{r}:${MISS_L}{r},1,{self.pos(key, r)})'

    def t(self, key, r):
        return f'TRIM({self.v(key, r)}&"")'

    def n(self, key, r):
        return num(self.v(key, r))

    def has(self, key, r):
        """the header of this batch has the field"""
        return f'({self.pos(key, r)}<>{PASTE_MISS})'

    def base(self, r):
        a, b = self.anchors
        cnt = lambda words: '+'.join(f'COUNTIF({self.row(r)},"{w}")' for w in words)
        g = lambda k: self.g(k, r)
        return {'is_hdr': f'=IF(AND(({cnt(a)})>0,({cnt(b)})>0),1,0)',
                'hk': f'={g("is_hdr")}' if r == R0 else f'=${self.C["hk"]}{r - 1}+{g("is_hdr")}',
                'tot': f'=IF(OR({g("is_hdr")}=1,{g("hk")}=0),0,IF(({cnt(TOT_WORDS)})>0,1,0))'}

    def data(self, r):
        g = lambda k: self.g(k, r)
        return f'AND({g("is_hdr")}=0,{g("hk")}>0,{g("hk")}<={N_HDR},{g("tot")}=0)'

    def first(self, r):
        """the first row with this key is in this row's batch: an export (or a 单号) pasted again is left out; no key = always"""
        C, g = self.C, lambda k: self.g(k, r)
        return (f'IF({g("key")}="",TRUE,INDEX(${C["hk"]}${R0}:${C["hk"]}${self.r1},'
                f'MATCH({g("key")},${C["key"]}${R0}:${C["key"]}${self.r1},0))={g("hk")})')

    def head_tips(self, r):
        g = lambda k: self.g(k, r)
        return [(f'{g("is_hdr")}=1', '（表头）'),
                (f'{g("hk")}=0', '（表头以前的行：标题等，不算）'),
                (f'{g("hk")}>{N_HDR}', f'贴了超过 {N_HDR} 次，这行不算：请换一本新的录入本'),
                (f'{g("tot")}=1', '（合计、小计行，不算）')]

    def header_table(self):
        ws, H, C = self.ws, self.H, self.C
        head(ws, 3, H['h_row'], '表头在第几行', helper=True)
        for f in self.fields:
            head(ws, 3, H[f], self.fields[f][0], helper=True)
        for k in range(1, N_HDR + 1):
            r = R0 + k - 1
            hr = f'${H["h_row"]}{r}'
            helper(ws, r, H['h_row'], f'=IFERROR(MATCH({k},${C["hk"]}${R0}:${C["hk"]}${self.r1},0),0)', INT)
            hdr = f'INDEX($A${R0}:${PASTE_LAST}${self.r1},{hr},0)'
            for f, names in self.fields.items():
                chain = str(PASTE_MISS)
                for nm_ in reversed(names):
                    chain = f'IFERROR(MATCH("{nm_}",{hdr},0),{chain})'
                helper(ws, r, H[f], f'=IF({hr}=0,{PASTE_MISS},{chain})', INT)
        for k in H:
            ws.column_dimensions[H[k]].hidden = True


def paste_sheet(ws, C, H, fields, anchors, r1, show, title_text, note_text, heads_, prefill=None, inputs=()):
    """common layout of the five paste sheets; heads_ = {key: header text} of the columns right of the paste area"""
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, title_text, C['tip'])
    note(ws, note_text, C['tip'], height=72)
    ws.freeze_panes = 'A4'
    for c in range(1, PASTE_MISS):
        ws.column_dimensions[CL(c)].width = 11
    ws.column_dimensions[MISS_L].width = 2
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴系统导出的整张表（A～{PASTE_LAST}，连表头一起；标题、合计一起贴也可以），下一次接着往下贴')
    c3.font = F_NOTE
    for k, h in heads_.items():
        head(ws, 3, C[k], h, helper=(k not in show and k not in inputs))
    ws.row_dimensions[3].height = 30
    for k in C:
        if k not in show and k not in inputs:
            ws.column_dimensions[C[k]].hidden = True
    widths(ws, {C[k]: (68 if k == 'tip' else 20 if k in inputs else 11) for k in list(show) + list(inputs)})
    if prefill:
        for i, h in enumerate(prefill):
            head(ws, R0, CL(1 + i), h)
    P = Paste(ws, C, H, fields, anchors, r1)
    P.header_table()
    return P


def write_row(ws, r, C, f, fmts):
    for k, v in f.items():
        helper(ws, r, C[k], v, fmts.get(k, INT))


def tip_cell(ws, r, C, chain, empty_if):
    auto(ws, r, C['tip'], codechain(chain, empty_if=empty_if))


MONEY_Z = '#,##0.00;[Red]-#,##0.00;;@'      # 0 shows nothing (the empty rows under a paste)
SHOW_FMT = {'d': DATE, 'date': DATE, 'val': MONEY_Z, 'delta': MONEY_Z}


def show_cells(ws, r, C, show):
    """visible auto columns: gray auto style instead of the helper style"""
    for k in show:
        if k != 'tip':
            c = ws[f'{C[k]}{r}']
            v, fm = c.value, c.number_format
            auto(ws, r, C[k], v, fm)


def _db(ws):
    C, H = DBc, DBh
    P = paste_sheet(ws, C, H, DB_FIELDS, DB_ANCHORS, DB1, DB_SHOW,
                    f'{CO} 店间调拨（系统导出整张贴在 A4，往下接着贴；也可以在第 4 行的表头下面手填）',
                    '一行一笔（或一个商品）：调拨日期、单号、调出门店、调入门店、数量、成本金额。每一批照它自己的表头认栏位，栏位顺序不一样也可以；门店按基础资料的门店名称、'
                    '系统店名或系统店号认。调出店库存减少、调入店库存增加（按成本金额，不算销售），两家店之间记内部往来（调入店欠调出店），以后结算在资金流水记内部转账并填对方门店。'
                    '同一天、同一张单号上面贴过的，后面再贴不算；标题、合计行不算。右边灰色是自动认出来的（门店、日期、金额、问题提示）。',
                    {'is_hdr': '是表头', 'hk': '第几批', 'tot': '合计行', 'nm_out': '调出(导出写的)', 'nm_in': '调入(导出写的)', 'out_u': '调出门店',
                     'in_u': '调入门店', 'd': '日期', 'ym': '年月', 'key': '查重键', 'use': '计入', 'val': '成本金额', 'tip': '问题提示'},
                    prefill=DB_HDR)
    for r in range(R0, DB1 + 1):
        g = lambda k: P.g(k, r)
        f = P.base(r)
        f['nm_out'] = f'=IF(NOT({P.data(r)}),"",{P.t("out", r)})'
        f['nm_in'] = f'=IF(NOT({P.data(r)}),"",{P.t("inn", r)})'
        f['out_u'] = '=' + store_name(g('nm_out'))
        f['in_u'] = '=' + store_name(g('nm_in'))
        f['d'] = f'=IF(NOT({P.data(r)}),"",{dval(P.v("date", r))})'
        f['ym'] = '=' + ymf(g('d'))
        no = P.t('no', r)
        f['key'] = f'=IF(OR({g("out_u")}="",{g("in_u")}="",NOT(ISNUMBER({g("d")})),{no}=""),"",TEXT({g("d")},"yyyymmdd")&"|#"&{no})'
        ok = f'AND({P.data(r)},{g("out_u")}<>"",{g("in_u")}<>"",{g("out_u")}<>{g("in_u")},ISNUMBER({g("d")}),{P.has("amt", r)})'
        f['use'] = f'=IF({ok},IF(AND({g("d")}>=开账日期,{P.first(r)}),1,0),0)'
        f['val'] = f'=IF({g("use")}=1,{P.n("amt", r)},0)'
        write_row(ws, r, C, f, SHOW_FMT)
        show_cells(ws, r, C, DB_SHOW)
        tip_cell(ws, r, C, P.head_tips(r) + [
            (f'AND({g("nm_out")}="",{g("nm_in")}="",{P.t("date", r)}="")', '（没有门店、日期的行：合计等，不算）'),
            (f'NOT(ISNUMBER({g("d")}))', '调拨日期认不出来（要像 2026-10-13 这样；这行不算）'),
            (f'{g("out_u")}=""', '调出门店认不出来（跟基础资料的门店、系统店名、店号都对不上；这行不算）'),
            (f'{g("in_u")}=""', '调入门店认不出来（跟基础资料的门店、系统店名、店号都对不上；这行不算）'),
            (f'{g("out_u")}={g("in_u")}', '调出、调入是同一家店（这行不算）'),
            (f'NOT({P.has("amt", r)})', '这一批的表头没有「成本金额」（这行不算）'),
            (f'{g("d")}<开账日期', '（开账以前的，不算）'),
            (f'{g("use")}=0', '（同一天同一张单号上面贴过了，这行不算）'),
            (f'N({g("val")})=0', '注意：成本金额是 0'),
        ], f'COUNTA({P.row(r)})=0')
    tip_rules(ws, C['tip'], R0, DB1)


def _store_sheet(ws, C, H, fields, anchors, r1, show, title_text, note_text, prefill, what, date_name, amt_name, key_of, dup_msg, zero_msg):
    """盘盈盘亏、商品损耗、商品领用: one store per row (仓库名称), a date, an amount"""
    P = paste_sheet(ws, C, H, fields, anchors, r1, show, title_text, note_text,
                    {'is_hdr': '是表头', 'hk': '第几批', 'tot': '合计行', 'nm': '门店(导出写的)', 'st_u': '门店', 'd': '日期', 'ym': '年月',
                     'key': '查重键', 'use': '计入', 'val': what, 'tip': '问题提示'}, prefill)
    for r in range(R0, r1 + 1):
        g = lambda k: P.g(k, r)
        f = P.base(r)
        f['nm'] = f'=IF(NOT({P.data(r)}),"",{P.t("store", r)})'
        f['st_u'] = '=' + store_name(g('nm'))
        f['d'] = f'=IF(NOT({P.data(r)}),"",{dval(P.v("date", r))})'
        f['ym'] = '=' + ymf(g('d'))
        f['key'] = key_of(P, r)
        ok = f'AND({P.data(r)},{g("st_u")}<>"",ISNUMBER({g("d")}),{P.has("amt", r)})'
        f['use'] = f'=IF({ok},IF(AND({g("d")}>=开账日期,{P.first(r)}),1,0),0)'
        f['val'] = f'=IF({g("use")}=1,{P.n("amt", r)},0)'
        write_row(ws, r, C, f, SHOW_FMT)
        show_cells(ws, r, C, show)
        chain = P.head_tips(r) + [
            (f'AND({g("nm")}="",{P.t("date", r)}="")', '（没有门店、日期的行：合计等，不算）'),
            (f'{g("st_u")}=""', '仓库名称认不出来（跟基础资料的门店、系统店名、店号都对不上；这行不算）'),
            (f'NOT(ISNUMBER({g("d")}))', f'{date_name}认不出来（要像 2026-10-31 这样；这行不算）'),
            (f'NOT({P.has("amt", r)})', f'这一批的表头没有「{amt_name}」（这行不算）'),
            (f'{g("d")}<开账日期', '（开账以前的，不算）'),
            (f'{g("use")}=0', dup_msg)]
        if zero_msg:
            chain.append((f'N({g("val")})=0', zero_msg))
        tip_cell(ws, r, C, chain, f'COUNTA({P.row(r)})=0')
    tip_rules(ws, C['tip'], R0, r1)


def _py(ws):
    def key_of(P, r):
        g = lambda k: P.g(k, r)
        return (f'=IF(OR({g("st_u")}="",NOT(ISNUMBER({g("d")}))),"",{g("st_u")}&"|"&TEXT({g("d")},"yyyymmdd")&"|"&{P.t("batch", r)})')
    _store_sheet(ws, PYc, PYh, PY_FIELDS, PY_ANCHORS, PY1, PY_SHOW,
                 f'{CO} 盘盈盘亏（系统《盘盈盘亏明细报表》整张贴在 A4，往下接着贴）',
                 '每次盘点导出一次《盘盈盘亏明细报表》，从 A4 开始整张贴（标题、表头、仓库小计、合计一起贴也没关系；盈亏数量是 0 的行可以先筛掉再贴，省位置）。'
                 '按「仓库名称」认门店、「盘点日期」入账，金额用「成本价盈亏金额」：正数＝盘盈（库存增加）、负数＝盘亏（库存减少），记到利润表「盘亏（盘盈为负）及库存调整」。'
                 '同一家店、同一天、同一个盘点批号上面贴过的，后面再贴不算。',
                 None, '成本价盈亏', '盘点日期', '成本价盈亏金额', key_of, '（这一批盘点上面贴过了，这行不算）', None)


def day_key(P, r):
    """同一家店、同一天、同一张单号 = the same document (a doc number repeated on another day counts again)"""
    g = lambda k: P.g(k, r)
    no = P.t('no', r)
    return f'=IF(OR({g("st_u")}="",NOT(ISNUMBER({g("d")})),{no}=""),"",{g("st_u")}&"|"&TEXT({g("d")},"yyyymmdd")&"|#"&{no})'


def _bs(ws):
    def key_of(P, r):
        return day_key(P, r)
    _store_sheet(ws, BSc, BSh, BS_FIELDS, BS_ANCHORS, BS1, BS_SHOW,
                 f'{CO} 商品损耗（系统《商品损耗报表》整张贴在 A4，往下接着贴）',
                 '商品报损（过期、破损、变质…）：每个月（或一段时间）导出一次《商品损耗报表》，从 A4 开始整张贴（表头、合计一起贴也没关系）。按「仓库名称」认门店、'
                 '「操作日期」入账，金额用「金额」（成本）：门店库存减少，记到利润表「商品报损」。同一家店、同一天、同一张单号上面贴过的（导出的日期重叠了也一样），后面再贴不算。',
                 None, '成本金额', '操作日期', '金额', key_of, '（同一天同一张单号上面贴过了，这行不算）', '注意：金额是 0（系统没有成本价？这行不影响库存）')


def _lq(ws):
    def key_of(P, r):
        return day_key(P, r)
    _store_sheet(ws, LQc, LQh, LQ_FIELDS, LQ_ANCHORS, LQ1, LQ_SHOW,
                 f'{CO} 商品领用（系统《商品领用报表》整张贴在 A4，往下接着贴）',
                 '门店自己用的商品（办公、清洁、赠送、员工用…）：导出《商品领用报表》，从 A4 开始整张贴（表头、合计一起贴也没关系）。按「仓库名称」认门店、「领用日期」入账，'
                 '金额用「实际金额」（成本）：门店库存减少，领用成本记到那家店利润表的费用「商品领用」。同一家店、同一天、同一张单据编号上面贴过的，后面再贴不算。',
                 None, '领用成本', '领用日期', '实际金额', key_of, '（同一天同一张单据编号上面贴过了，这行不算）', '注意：实际金额是 0')


def _kc(ws):
    C, H = KCc, KCh
    P = paste_sheet(ws, C, H, KC_FIELDS, KC_ANCHORS, KC1, KC_SHOW,
                    f'{CO} 库存调整（系统导出整张贴在 A4，往下接着贴；也可以在第 4 行的表头下面手填）',
                    '日期、单号、门店、类型、数量、成本金额、说明、经办人。门店库存按「类型」在「核算设置」的库存调整类型加或减（增加、减少、按正负；不在表里的按金额正负算），'
                    '记到利润表「盘亏（盘盈为负）及库存调整」。类型「漏录进货」＝系统漏录的进货：库存增加、应付增加，要在右边「供应商」填往来单位里的名称。'
                    '同一家店、同一天、同一张单号上面贴过的，后面再贴不算；没有单号的每一行都算。',
                    {'party_in': '供应商\n(漏录进货才填)', 'is_hdr': '是表头', 'hk': '第几批', 'tot': '合计行', 'nm': '门店(导出写的)', 'store': '门店',
                     'date': '日期', 'ym': '年月', 'kind': '类型', 'dir': '方向', 'key': '查重键', 'party': '供应商(用)', 'use': '计入',
                     'delta': '库存增减', 'tip': '问题提示'}, prefill=KC_HDR, inputs=('party_in',))
    for r in range(R0, KC1 + 1):
        g = lambda k: P.g(k, r)
        inp(ws, r, C['party_in'])
        f = P.base(r)
        f['nm'] = f'=IF(NOT({P.data(r)}),"",{P.t("store", r)})'
        f['store'] = '=' + store_name(g('nm'))
        f['date'] = f'=IF(NOT({P.data(r)}),"",{dval(P.v("date", r))})'
        f['ym'] = '=' + ymf(g('date'))
        f['kind'] = f'=IF(NOT({P.data(r)}),"",{P.t("kind", r)})'
        f['dir'] = (f'=IF({g("kind")}="",3,IFERROR(MATCH(INDEX(调整方向,MATCH({g("kind")},调整类型,0))&"",{arr(KT_DIRS)},0),3))')
        no = P.t('no', r)
        f['key'] = f'=IF(OR({g("store")}="",NOT(ISNUMBER({g("date")})),{no}=""),"",{g("store")}&"|"&TEXT({g("date")},"yyyymmdd")&"|#"&{no})'
        pin = f'TRIM({g("party_in")}&"")'
        f['party'] = f'=IF({g("kind")}="{KT_MISSED}",IF(ISNUMBER(MATCH({pin},往来,0)),{pin},""),"")'
        ok = (f'AND({P.data(r)},{g("store")}<>"",ISNUMBER({g("date")}),{P.has("amt", r)},'
              f'OR({g("kind")}<>"{KT_MISSED}",{g("party")}<>""))')
        f['use'] = f'=IF({ok},IF(AND({g("date")}>=开账日期,{P.first(r)}),1,0),0)'
        a_ = P.n('amt', r)
        f['delta'] = f'=IF({g("use")}=0,0,CHOOSE({g("dir")},ABS({a_}),-ABS({a_}),{a_}))'
        write_row(ws, r, C, f, SHOW_FMT)
        show_cells(ws, r, C, KC_SHOW)
        tip_cell(ws, r, C, P.head_tips(r) + [
            (f'AND({g("nm")}="",{P.t("date", r)}="")', '（没有门店、日期的行：合计等，不算）'),
            (f'{g("store")}=""', '门店认不出来（跟基础资料的门店、系统店名、店号都对不上；这行不算）'),
            (f'NOT(ISNUMBER({g("date")}))', '日期认不出来（要像 2026-10-13 这样；这行不算）'),
            (f'NOT({P.has("amt", r)})', '这一批的表头没有「成本金额」（这行不算）'),
            (f'AND({g("kind")}="{KT_MISSED}",{g("party")}="")', '漏录进货要在右边「供应商」填往来单位里的名称（这行先不算）'),
            (f'{g("date")}<开账日期', '（开账以前的，不算）'),
            (f'{g("use")}=0', '（同一天同一张单号上面贴过了，这行不算）'),
            (f'N({a_})=0', '注意：成本金额是 0'),
            (f'{g("kind")}=""', '注意：没有类型，按金额正负算（正数加库存、负数减）'),
            (f'ISNA(MATCH({g("kind")},调整类型,0))', '注意：类型不在「核算设置」的库存调整类型里，按金额正负算'),
        ], f'AND(COUNTA({P.row(r)})=0,{g("party_in")}="")')
    tip_rules(ws, C['tip'], R0, KC1)
    dv_list(ws, '=L_往来', f'{C["party_in"]}{R0}:{C["party_in"]}{KC1}')


def _yk(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'{CO} 月末库存（每家店每月月底的库存成本金额：系统库存报表或盘点）', 'H')
    note(ws, '有登记的月份：自营商品销售成本＝月初库存＋本月进货（含漏录）＋调入－调出－报损＋盘盈－盘亏＋其他调整－月末库存（倒算）。'
             '没登记的月份：门店填了预估毛利率就按收银销售（不含联营）×(1－毛利率)算成本；没填就按进货即成本（库存不变）。一家店一个月一行。', 'H', height=48)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 10, 'B': 11, 'C': 14, 'D': 10, 'E': 24, 'F': 8, 'G': 5, 'H': 30})
    heads(ws, 3, 'A', ['门店', '月份\n(填哪天都可以)', '库存金额\n(成本)', '来源', '备注'], height=36)
    head(ws, 3, 'F', '年月', helper=True); head(ws, 3, 'G', '重复', helper=True); head(ws, 3, 'H', '问题提示')
    for r in range(R0, YK1 + 1):
        inp(ws, r, 'A'); inp(ws, r, 'B', None, 'yyyy-mm'); inp(ws, r, 'C', None, MONEY); inp(ws, r, 'D'); inp(ws, r, 'E')
        ok = f'AND(ISNUMBER($B{r}),ISNUMBER(MATCH($A{r},门店,0)),$C{r}<>"",ISNUMBER(N($C{r})))'
        helper(ws, r, 'F', f'=IF({ok},YEAR($B{r})*100+MONTH($B{r}),0)', INT)
        helper(ws, r, 'G', f'=IF($F{r}=0,0,COUNTIFS($A$3:$A{r - 1},$A{r},$F$3:$F{r - 1},$F{r}))', INT)
        auto(ws, r, 'H', codechain([
            (f'ISNA(MATCH($A{r},门店,0))', '门店不对'),
            (f'NOT(ISNUMBER($B{r}))', '月份没填或不是日期'),
            (f'$C{r}=""', '缺库存金额'),
            (f'$G{r}>0', '同一家店同一个月登记了两行（只算第一行）'),
            (f'YEAR($B{r})*12+MONTH($B{r})-1<开账序', '月份在开账以前（不算）'),
        ], empty_if=f'AND($A{r}="",$B{r}="",$C{r}="")'))
    tip_rules(ws, 'H', R0, YK1)
    dv_list(ws, '=L_店', f'A{R0}:A{YK1}')
    dv_list(ws, ','.join(YK_SRC), f'D{R0}:D{YK1}')


# ===================================================================== 挂账登记
def _gz(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'{CO} 挂账登记（费用发生了还没付、收入还没收；报销了还没给钱的也记这里）', 'O')
    note(ws, '跟原来的《报销费用明细表》一样：日期、门店（几家店一起的填公共）、类别（收支类别里的费用或收入）、往来单位（钱欠谁：报销人、供应商；或谁欠我们）、报销人员、摘要、金额。'
             '费用类别＝记费用、记应付；收入类别＝记收入、记应收。以后付钱、收钱在资金流水记（类别「付挂账款」「收客户欠款」，往来单位选同一个）。当场就付掉的只记资金流水，这里不要再记。', 'O', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 10, 'C': 12, 'D': 16, 'E': 9, 'F': 30, 'G': 12, 'H': 10, 'I': 16, 'J': 6, 'K': 7, 'L': 12, 'M': 12, 'N': 12, 'O': 30})
    heads(ws, 3, 'A', ['日期', '门店\n(公共＝分摊)', '类别', '往来单位\n(欠谁／谁欠)', '报销人员', '摘要', '金额', '单据号', '备注'], height=36)
    for c, t in (('J', '类型'), ('K', '年月')):
        head(ws, 3, c, t, helper=True)
    for i, c in enumerate('LMN'):
        head(ws, 3, c, f"={q(JC)}${STc['name']}${ST0 + i}&\"金额\"", helper=True)
    head(ws, 3, 'O', '问题提示')
    for r in range(R0, GZ1 + 1):
        inp(ws, r, 'A', None, DATE)
        for c in 'BCDEF':
            inp(ws, r, c)
        inp(ws, r, 'G', None, MONEY); inp(ws, r, 'H'); inp(ws, r, 'I')
        helper(ws, r, 'J', f'=IF($C{r}="","",IFERROR(INDEX(类别类型,MATCH($C{r},类别,0))&"","?"))')
        helper(ws, r, 'K', '=' + ymf(f'$A{r}'), INT)
        ok = f'AND(ISNUMBER($A{r}),OR($J{r}="费用",$J{r}="收入"),ISNUMBER(MATCH($D{r},往来,0)))'
        for k, c in enumerate('LMN', 1):
            w = f'IFERROR(INDEX(类别权重{k},MATCH($C{r},类别,0)),默认权重{k})'
            helper(ws, r, c, f'=IF({ok},N($G{r})*{share(f"$B{r}", k, w)},0)', MONEY)
        auto(ws, r, 'O', codechain([
            (f'NOT(ISNUMBER($A{r}))', '日期没填或不是日期（这行不算）'),
            (f'$A{r}<开账日期', '日期在开账以前（开账前欠的填期初往来）'),
            (f'$C{r}=""', '缺类别'),
            (f'$J{r}="?"', '类别不在收支类别'),
            (f'AND($J{r}<>"费用",$J{r}<>"收入")', '这里只登记费用、收入（收付款在资金流水记，这行不算）'),
            (f'N($G{r})=0', '缺金额'),
            (f'$D{r}=""', '要填往来单位（钱欠谁或谁欠我们）'),
            (f'ISNA(MATCH($D{r},往来,0))', '往来单位不在往来单位表（这行不算）'),
            (f'AND($B{r}<>"",$B{r}<>"{PUB}",ISNA(MATCH($B{r},门店,0)))', '门店不对（从下拉选，几家店一起的填「公共」）'),
            (f'$B{r}=""', '注意：门店没选，按公共比例分到各店'),
        ], empty_if=f'AND($A{r}="",$C{r}="",N($G{r})=0)'))
    tip_rules(ws, 'O', R0, GZ1)
    dv_list(ws, '=L_门店', f'B{R0}:B{GZ1}')
    dv_list(ws, '=L_类别', f'C{R0}:C{GZ1}')
    dv_list(ws, '=L_往来', f'D{R0}:D{GZ1}'); dv_list(ws, '=L_往来', f'E{R0}:E{GZ1}')
    ws.auto_filter.ref = f'A3:O{GZ1}'


# ===================================================================== 固定资产、长期待摊
def _gd(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 固定资产（货架、冷柜、收银设备、车辆…；每月自动折旧）', 'AC')
    note(ws, '每项资产一行：门店（几家店共用的填公共，按分摊权重分）、购置日期、原值、净残值率、折旧年限。购置的下个月开始提折旧，提满为止；开账前已提的不填就自动算。'
             '卖掉或报废：填处置日期、处置价款（钱在资金流水记「资产处置收款」），利润表自动算处置损益。开账以后买的：付款在资金流水记「购置设备装修」，原值－已付＝应付设备款。', 'AC', height=60)
    ws.freeze_panes = 'D4'
    G = GDc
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
    title(ws, f'{CO} 长期待摊费用（装修等分期摊销；每月自动摊）', 'U')
    note(ws, '每项一行：门店（几家店共用的填公共）、项目、原值、开始摊销的月份、摊销月数。开始的那个月就摊，每月摊销额＝原值÷月数，摊完为止（最后一个月补尾差）；'
             '开账前已摊的不填就按开始月份到开账的月数自动算。开账以后发生的：付款在资金流水记「购置设备装修」，原值－已付＝应付设备款。', 'U', height=48)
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
