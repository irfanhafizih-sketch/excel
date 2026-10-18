"""Build A078-1_录入本.xlsx (entry book) for the three companies 汽修／物业／租车."""
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout78 import *
from presets78 import *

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
    """red = something to fix; orange = 注意／reminders; gray text = informational."""
    a = f'${colref}{r0}'
    cf_bad(ws, f'{colref}{r0}:{colref}{r1}',
           f'AND({a}<>"",LEFT({a},2)<>"注意",LEFT({a},1)<>"（",LEFT({a},2)<>"重复",LEFT({a},2)<>"还有",LEFT({a},3)<>"已到期")')
    cf_remind(ws, f'{colref}{r0}:{colref}{r1}', f'OR(LEFT({a},2)="注意",LEFT({a},2)="还有",LEFT({a},3)="已到期")')


CO_TYPE = lambda ref: f'IFERROR(INDEX(主体类型,MATCH({ref},主体,0)),"")'
WILD = 'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'


def build_entry():
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC]); _lb(s[LB]); _wl(s[WL]); _qc(s[QC]); _zj(s[ZJ]); _ys(s[YS])
    _xs(s[XS]); _cg(s[CG]); _ll(s[LL]); _bl(s[BL]); _ht(s[HT]); _sf(s[SF]); _cl(s[CL]); _dk(s[DK]); _nb(s[NB])
    m = wb.create_sheet(MSG)
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 80
    jc, lb, wl, ht, cl, dk, qc = q(JC), q(LB), q(WL), q(HT), q(CL), q(DK), q(QC)
    rng = lambda sh, c, r0, r1: f'{sh}${c}${r0}:${c}${r1}'
    names = {}
    for k, c in (('主体', 'A'), ('主体类型', 'B')):
        names[k] = rng(jc, c, B0, ENT1)
    for k, c in (('账户', 'F'), ('账户类型', 'G'), ('账户归属', 'H'), ('账户期初', 'I'), ('账单日', 'L'), ('还款日', 'M'), ('信用额度', 'N')):
        names[k] = rng(jc, c, B0, ACC1)
    for k, c in (('部门', 'V'), ('部门公共', 'W'), ('部门比例', 'X')):
        names[k] = rng(jc, c, B0, DEP1)
    names['修理组'], names['修理组部门'] = rng(jc, 'AA', B0, GRP1), rng(jc, 'AB', B0, GRP1)
    names['物业单元'], names['单元公司'] = rng(jc, 'AD', B0, UNIT1), rng(jc, 'AE', B0, UNIT1)
    names['月结车牌'], names['月结客户'] = rng(jc, 'AM', B0, MAP1), rng(jc, 'AN', B0, MAP1)
    for k, c in (('仓库', 'AQ'), ('仓库处理', 'AR'), ('仓库部门', 'AS')):
        names[k] = rng(jc, c, B0, WH1)
    for k, c in (('类别', 'A'), ('类别属性', 'B'), ('类别公司', 'C')):
        names[k] = rng(lb, c, R0, LB1)
    names['性质'] = rng(lb, NATc['name'], R0, R0 + len(NATURES) - 1)
    for k, c in (('性质要类别', 'needcat'), ('性质要往来', 'needparty'), ('性质可转账', 'peer'), ('性质方向', 'sign')):
        names[k] = rng(lb, NATc[c], R0, R0 + len(NATURES) - 1)
    names['提示'] = f"{q(MSG)}$A$2:$A$400"
    for k, c in (('单位', 'A'), ('单位类型', 'B'), ('单位公司', 'C'), ('单位结算', 'D'), ('单位账期', 'E'), ('单位主体', 'H')):
        names[k] = rng(wl, c, R0, WL1)
    names['往来对象'] = rng(wl, WLc['pick'], R0, PICK1)
    for k, c in (('合同号', 'A'), ('合同公司', 'B'), ('合同方向', 'C'), ('合同对象', 'D'), ('合同单位', 'E'), ('合同开始', 'F'),
                 ('合同结束', 'G'), ('合同租金', 'H'), ('合同类别', 'R')):
        names[k] = rng(ht, c, R0, HT1)
    names['车牌'], names['车辆公司'] = rng(cl, 'A', R0, CL1), rng(cl, 'C', R0, CL1)
    for k, c in (('贷款号', 'A'), ('贷款公司', 'B'), ('贷款本金', 'E'), ('贷款利率', 'F'), ('贷款期数', 'G'), ('贷款方式', 'I'),
                 ('贷款期初已还', 'M')):
        names[k] = rng(dk, c, R0, DK1)
    names['开账日期'] = f"{qc}${QC_DATE[0]}${QC_DATE[1:]}"
    names['汽修公司'] = f"{qc}${QC_QX[0]}${QC_QX[1:]}"
    names['内部修车类别'] = f"{qc}${QC_INREP[0]}${QC_INREP[1:]}"

    def dyn(sh, c, r0, r1):
        return f'OFFSET({sh}${c}${r0},0,0,MAX(1,COUNTIF({sh}${c}${r0}:${c}${r1},"?*")),1)'
    ncos = f'MAX({jc}$E${B0}:$E${ENT1})'
    names.update({
        'L_主体': dyn(jc, 'A', B0, ENT1),
        'L_公司': f'OFFSET({jc}${COLc}${B0},0,0,MAX(1,{ncos}),1)',
        'L_公司通用': f'OFFSET({jc}${COLc}${B0},0,0,MAX(1,{ncos}+1),1)',
        'L_账户': dyn(jc, 'F', B0, ACC1),
        'L_部门': dyn(jc, 'V', B0, DEP1),
        'L_单元': dyn(jc, 'AD', B0, UNIT1),
        'L_项目': dyn(jc, PROJc, B0, PROJ1),
        'L_类别': dyn(lb, 'A', R0, LB1),
        'L_性质': names['性质'],
        'L_单位': dyn(wl, 'A', R0, WL1),
        'L_对象': dyn(wl, WLc['pick'], R0, PICK1),
        'L_合同': dyn(ht, 'A', R0, HT1),
        'L_车牌': dyn(cl, 'A', R0, CL1),
        'L_贷款': dyn(dk, 'A', R0, DK1),
    })
    for sheet, pos, c0 in ((XS, XS_POS, XS_POS0), (CG, CG_POS, CG_POS0), (LL, LL_POS, LL_POS0)):
        for i, (key, *_r) in enumerate(pos):
            names[posname(sheet, key)] = f"{q(sheet)}${L(col(c0) + i)}$3"
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def posname(sheet, key):
    return {XS: 'P_XS_', CG: 'P_CG_', LL: 'P_LL_'}[sheet] + key.upper()


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 三家公司财务内账 · 基础资料（录入本）', 'AT')
    note(ws, '淡黄格手填、灰格自动。①主体：三家公司和老板、股东、持卡人（个人）都在这里，往来按主体记。②资金账户：对公银行、现金、微信、支付宝、个人卡、信用卡都开一个，'
             '「归属人」填这个账户是谁的（公司或个人）：个人的账户替公司收付款，资金流水会自动记成公司欠他／他欠公司。期初余额填开账那天的余额，信用卡填欠款用负数（例如 -3000）。'
             '③部门（汽修用）：公共＝是的费用会按各部门收入比例分摊（分摊比例手填就按手填）。④修理组→部门：汽修系统导出的修理组、领料部门对到部门。'
             '⑤物业单元。⑥月结车辆：维修单没有挂账单位时，按车牌对到月结客户。⑦仓库：汽修入库的仓库，不走维修领料的仓库改成「直接进成本」。名称别随便改，新的往下面空行加。', 'AT', height=78)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 10, 'B': 6, 'C': 20, 'D': 22, 'E': 4, 'F': 16, 'G': 7, 'H': 9, 'I': 12, 'J': 10, 'K': 7, 'L': 6, 'M': 6, 'N': 10,
                'O': 30, 'P': 12, 'Q': 7, 'R': 11, 'S': 11, 'T': 22, 'U': 2, 'V': 11, 'W': 5, 'X': 7, 'Y': 20, 'Z': 2, 'AA': 10,
                'AB': 11, 'AC': 2, 'AD': 9, 'AE': 7, 'AF': 7, 'AG': 18, 'AH': 2, 'AI': 8, 'AJ': 2, 'AK': 10, 'AL': 2, 'AM': 11,
                'AN': 12, 'AO': 16, 'AP': 2, 'AQ': 18, 'AR': 10, 'AS': 9, 'AT': 36})
    for c, t in (('A', '① 主体（公司、老板、股东）'), ('F', '② 资金账户'), ('V', '③ 部门（汽修）'), ('AA', '④ 修理组→部门'),
                 ('AD', '⑤ 物业单元'), ('AM', '⑥ 月结车辆（车牌→客户）'), ('AQ', '⑦ 汽修仓库')):
        section(ws, 3, t, c)
    heads(ws, 4, 'A', ['主体名称', '类型', '全称', '备注'])
    head(ws, 4, 'E', '公司序', helper=True)
    for i, r in enumerate(range(B0, ENT1 + 1)):
        e = ENTITIES[i] if i < len(ENTITIES) else (None,) * 4
        for c, v in zip('ABCD', e):
            inp(ws, r, c, v)
        helper(ws, r, 'E', f'=IF(AND(A{r}<>"",B{r}="公司"),MAX($E$4:E{r - 1})+1,"")')
    dv_list(ws, ','.join(ENTITY_TYPES), f'B{B0}:B{ENT1}')
    # -- accounts
    heads(ws, 4, 'F', ['账户名称', '类型', '归属人', '期初余额', '开户行／发卡行', '卡号后四位', '账单日', '还款日', '信用额度', '备注',
                       '当前余额', '归属人类型', '信用卡欠款', '可用额度', '问题提示'])
    zj = lambda k: f"{q(ZJ)}${ZJc[k]}${R0}:${ZJc[k]}${ZJ1}"
    for i, r in enumerate(range(B0, ACC1 + 1)):
        a = ACCOUNTS[i] if i < len(ACCOUNTS) else (None,) * 10
        name, typ, owner, opening, bank, tail, bill, due, limit, nt = a
        inp(ws, r, 'F', name); inp(ws, r, 'G', typ); inp(ws, r, 'H', owner); inp(ws, r, 'I', opening, MONEY)
        inp(ws, r, 'J', bank); inp(ws, r, 'K', tail, '@'); inp(ws, r, 'L', bill, INT); inp(ws, r, 'M', due, INT)
        inp(ws, r, 'N', limit, MONEY); inp(ws, r, 'O', nt)
        auto(ws, r, 'P', f'=IF(F{r}="","",N(I{r})+SUMIFS({zj("amt")},{zj("to")},F{r})-SUMIFS({zj("amt")},{zj("frm")},F{r}))', MONEY)
        auto(ws, r, 'Q', f'=IF(H{r}="","",IFERROR(INDEX(主体类型,MATCH(H{r},主体,0))&"","?"))')
        auto(ws, r, 'R', f'=IF(G{r}<>"信用卡","",MAX(0,-N(P{r})))', MONEY)
        auto(ws, r, 'S', f'=IF(OR(G{r}<>"信用卡",N(N{r})=0),"",N(N{r})-N(R{r}))', MONEY)
        auto(ws, r, 'T', '=' + chain([
            (f'F{r}=""', ''), (WILD.format(x=f'F{r}'), '名称里不能有 * ? ~（Excel 当通配符，会算错）'),
            (f'COUNTIF($F${B0}:$F${ACC1},F{r})>1', '账户名称重复'), (f'G{r}=""', '缺类型'),
            (f'H{r}=""', '缺归属人（公司或个人）'), (f'Q{r}="?"', '归属人不在左边主体表'),
            (f'AND(G{r}="信用卡",OR(L{r}="",M{r}=""))', '注意：信用卡请填账单日、还款日、额度'),
            (f'AND(G{r}="信用卡",N(I{r})>0)', '信用卡期初欠款请填负数'),
            (f'AND(G{r}<>"信用卡",N(P{r})<0,Q{r}="公司")', '注意：余额为负（期初没填或漏记收入）')]))
    dv_list(ws, ','.join(ACC_TYPES), f'G{B0}:G{ACC1}')
    dv_list(ws, '=L_主体', f'H{B0}:H{ACC1}')
    tip_rules(ws, 'T', B0, ACC1)
    # -- departments / groups / units
    heads(ws, 4, 'V', ['部门', '公共', '分摊比例', '备注'])
    for i, r in enumerate(range(B0, DEP1 + 1)):
        d = DEPARTMENTS[i] if i < len(DEPARTMENTS) else (None,) * 4
        inp(ws, r, 'V', d[0]); inp(ws, r, 'W', d[1]); inp(ws, r, 'X', d[2], '0%'); inp(ws, r, 'Y', d[3])
    dv_list(ws, '是,否', f'W{B0}:W{DEP1}')
    heads(ws, 4, 'AA', ['修理组／领料部门', '对应部门'])
    for i, r in enumerate(range(B0, GRP1 + 1)):
        g = GROUPS[i] if i < len(GROUPS) else (None, None)
        inp(ws, r, 'AA', g[0]); inp(ws, r, 'AB', g[1])
    dv_list(ws, '=L_部门', f'AB{B0}:AB{GRP1}')
    heads(ws, 4, 'AD', ['单元', '所属公司', '类型', '备注'])
    for i, r in enumerate(range(B0, UNIT1 + 1)):
        u = UNITS[i] if i < len(UNITS) else (None,) * 4
        for c, v in zip(('AD', 'AE', 'AF', 'AG'), u):
            inp(ws, r, c, v)
    dv_list(ws, '=L_公司', f'AE{B0}:AE{UNIT1}')
    dv_list(ws, '商铺,厂房,仓库,办公,宿舍,停车位,其他', f'AF{B0}:AF{UNIT1}')
    # -- compact lists for dropdowns
    head(ws, 4, COLc, '公司列表', helper=True)
    head(ws, 4, PROJc, '项目列表', helper=True)
    for r in range(B0, COL1 + 1):
        k = r - B0 + 1
        helper(ws, r, COLc, f'=IFERROR(INDEX($A${B0}:$A${ENT1},MATCH({k},$E${B0}:$E${ENT1},0))&"",IF({k}=MAX($E${B0}:$E${ENT1})+1,"通用",""))')
    nu = f'COUNTIF($AD${B0}:$AD${UNIT1},"?*")'
    nv = 'COUNTIF(车牌,"?*")'
    for r in range(B0, PROJ1 + 1):
        k = r - B0 + 1
        helper(ws, r, PROJc, f'=IF({k}<={nu},INDEX($AD${B0}:$AD${UNIT1},{k})&"",IF({k}<={nu}+{nv},INDEX(车牌,{k}-{nu})&"",'
                             f'IFERROR(INDEX(贷款号,{k}-{nu}-{nv})&"","")))')
    # -- 月结车辆 / 仓库
    heads(ws, 4, 'AM', ['车牌', '月结客户', '备注'])
    for r in range(B0, MAP1 + 1):
        inp(ws, r, 'AM', None, '@'); inp(ws, r, 'AN'); inp(ws, r, 'AO')
    dv_list(ws, '=L_单位', f'AN{B0}:AN{MAP1}')
    heads(ws, 4, 'AQ', ['仓库（入库明细的仓库名）', '处理', '部门（直接进成本时）', '备注'])
    for i, r in enumerate(range(B0, WH1 + 1)):
        w = WAREHOUSES[i] if i < len(WAREHOUSES) else (None,) * 4
        for c, v in zip(('AQ', 'AR', 'AS', 'AT'), w):
            inp(ws, r, c, v)
    dv_list(ws, ','.join(WH_MODES), f'AR{B0}:AR{WH1}')
    dv_list(ws, '=L_部门', f'AS{B0}:AS{WH1}')


# ===================================================================== 收支类别
def _lb(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 收支类别（利润表按这里归类）＋ 业务性质说明', 'J')
    note(ws, '每个类别一个属性：主营收入、其他收入＝收入；营业成本、期间费用、财务费用、税费、其他支出＝成本费用。利润表、费用分析、部门利润都按类别和属性汇总。'
             '「适用公司」填通用或某一家公司（选错公司时资金流水会提醒）。来源是「自动」的类别由系统自动算（汽修导入、折旧、贷款利息、优惠），资金流水一般不用选。'
             '名称别改（改了要连资金流水里用过的一起改）；新类别往下面空行加。右边是资金流水「业务性质」的说明。', 'J', height=60)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 14, 'B': 9, 'C': 8, 'D': 8, 'E': 46, 'F': 18, 'G': 2, 'H': 11, 'I': 6, 'J': 70})
    heads(ws, 3, 'A', ['收支类别', '属性', '适用公司', '来源', '说明', '问题提示'])
    for i, r in enumerate(range(R0, LB1 + 1)):
        c = CATEGORIES[i] if i < len(CATEGORIES) else (None,) * 5
        for col_, v in zip('ABCDE', c):
            inp(ws, r, col_, v)
        auto(ws, r, 'F', '=' + chain([
            (f'A{r}=""', ''), (WILD.format(x=f'A{r}'), '名称里不能有 * ? ~（Excel 当通配符，会算错）'),
            (f'COUNTIF($A${R0}:$A${LB1},A{r})>1', '名称重复'),
            (f'ISNA(MATCH(B{r},{arr(ATTRS)},0))', '属性用下拉选'),
            (f'AND(C{r}<>"",C{r}<>"通用",{CO_TYPE(f"C{r}")}<>"公司")', '适用公司选公司或通用')]))
    dv_list(ws, ','.join(ATTRS), f'B{R0}:B{LB1}')
    dv_list(ws, '=L_公司通用', f'C{R0}:C{LB1}')
    dv_list(ws, '手工,系统导入,收费账单,自动', f'D{R0}:D{LB1}')
    tip_rules(ws, 'F', R0, LB1)
    heads(ws, 3, 'H', ['业务性质', '方向', '怎么用'])
    for c, t in (('K', '要类别'), ('L', '要往来单位'), ('M', '可填对方账户'), ('N', '方向码')):
        head(ws, 3, c, t, helper=True)
    for i, (n, d, t) in enumerate(NATURES):
        r = R0 + i
        plain(ws, r, 'H', n); plain(ws, r, 'I', d); plain(ws, r, 'J', t, wrap=True)
        helper(ws, r, 'K', 1 if n in PL_NATURES else 0); helper(ws, r, 'L', 1 if n in PARTY_NATURES else 0)
        helper(ws, r, 'M', 1 if n in TRANSFER_OK else 0)
        helper(ws, r, 'N', 1 if n in ONLY_IN else -1 if n in ONLY_OUT else 0)
    for c in 'KLMN':
        ws.column_dimensions[c].width = 6


# ===================================================================== 往来单位
def _wl(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 往来单位（客户、供应商、租户、房东、租车客户、贷款机构…）', 'J')
    note(ws, '名称要跟汽修系统导出的一样（挂账单位、供应商）。「所属公司」填主要跟哪家公司来往（几家都有就填通用）。结算方式：月结的填账期天数（月底后几天付），'
             '现结的不用填；应收应付的到期日、逾期按这里算。「对应主体」：这个单位其实就是本集团的公司（例如汽修系统里的「月租车」就是自己的租车公司），选上以后修车款自动记成两家公司的往来。'
             '老板、股东、三家公司不用加在这里（在基础资料「主体」）。最右边灰色列是下拉用的列表（主体＋往来单位）。', 'J', height=60)
    ws.freeze_panes = 'B4'
    widths(ws, {'A': 26, 'B': 9, 'C': 8, 'D': 7, 'E': 7, 'F': 24, 'G': 16, 'H': 8, 'I': 40, 'J': 22, 'K': 2, 'L': 16})
    heads(ws, 3, 'A', ['名称', '类型', '所属公司', '结算方式', '账期天数', '全称', '联系人／电话', '对应主体', '备注', '问题提示'])
    head(ws, 3, WLc['pick'], '往来对象（下拉用）', helper=True)
    for i, r in enumerate(range(R0, WL1 + 1)):
        p = PARTIES[i] if i < len(PARTIES) else (None,) * 7
        name, typ, co, settle, days, ent, nt = p
        inp(ws, r, 'A', name, '@'); inp(ws, r, 'B', typ); inp(ws, r, 'C', co); inp(ws, r, 'D', settle)
        inp(ws, r, 'E', days, INT); inp(ws, r, 'F'); inp(ws, r, 'G'); inp(ws, r, 'H', ent); inp(ws, r, 'I', nt)
        auto(ws, r, 'J', codechain([
            (f'A{r}=""', ''), (WILD.format(x=f'A{r}'), '名称里不能有 * ? ~（Excel 当通配符，会把别的单位也算进来）：例如 ***公司 改成 某公司'),
            (f'COUNTIF($A${R0}:$A${WL1},A{r})>1', '名称重复'),
            (f'ISNUMBER(MATCH(A{r},主体,0))', '跟主体同名（主体不用再加在这里）'), (f'B{r}=""', '缺类型'),
            (f'AND(H{r}<>"",{CO_TYPE(f"H{r}")}<>"公司")', '对应主体要选本集团的公司'),
            (f'AND(D{r}="月结",N(E{r})=0)', '注意：月结的最好填账期天数')]))
    nent = 'COUNTIF(主体,"?*")'
    for r in range(R0, PICK1 + 1):
        k = r - R0 + 1
        helper(ws, r, WLc['pick'], f'=IF({k}<={nent},INDEX(主体,{k})&"",IFERROR(INDEX(单位,{k}-{nent})&"",""))')
    dv_list(ws, ','.join(PARTY_TYPES), f'B{R0}:B{WL1}')
    dv_list(ws, '=L_公司通用', f'C{R0}:C{WL1}')
    dv_list(ws, ','.join(SETTLE), f'D{R0}:D{WL1}')
    dv_list(ws, '=L_公司', f'H{R0}:H{WL1}')
    tip_rules(ws, 'J', R0, WL1)
    ws.auto_filter.ref = f'A3:J{WL1}'


# ===================================================================== 期初余额
def _qc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 期初余额和设置（开账那天以前的余额）', 'S')
    note(ws, '开账日期：从这天开始记资金流水、导入汽修单据（建议每年 1 月 1 日开一本新的）。资金账户的期初在基础资料填；这里填：①各公司对客户、供应商的期初应收、应付（原始日期填欠款最早那天，账龄用）；'
             '②公司之间、公司跟老板之间的期初往来（谁欠谁）；③其他期初：汽修期初库存、车辆以外的固定资产净值、押金、没有贷款台账的借款、实收资本等。车辆和贷款的期初在车辆台账、贷款台账填。'
             '期初未分配利润＝资产－负债－实收资本，自动算。', 'S', height=60)
    widths(ws, {'A': 9, 'B': 20, 'C': 12, 'D': 12, 'E': 11, 'F': 16, 'G': 18, 'H': 2, 'I': 10, 'J': 10, 'K': 12, 'L': 18, 'M': 16,
                'N': 2, 'O': 9, 'P': 14, 'Q': 12, 'R': 18, 'S': 16})
    plain(ws, 3, 'A', '开账日期'); inp(ws, 3, 'C', datetime_default(), DATE)
    plain(ws, 3, 'D', '← 请改成开始记账那天')
    plain(ws, 4, 'A', '汽修导入归属公司'); inp(ws, 4, 'C', '汽修')
    plain(ws, 4, 'D', '← 汽修系统导入的单据算哪家公司的')
    plain(ws, 5, 'A', '本集团修车记的类别'); inp(ws, 5, 'C', '车辆维修保养')
    plain(ws, 5, 'D', '← 汽修给本集团公司修车（往来单位「对应主体」有填的），对方公司记这个费用类别')
    dv_list(ws, '=L_公司', 'C4'); dv_list(ws, '=L_类别', 'C5')
    heads(ws, 6, 'A', ['公司', '往来单位', '期初应收', '期初应付', '原始日期\n(账龄用)', '备注', '问题提示'], height=32)
    heads(ws, 6, 'I', ['欠钱的一方', '被欠的一方', '金额', '备注', '问题提示'])
    heads(ws, 6, 'O', ['公司', '项目', '金额', '备注', '问题提示'])
    for r in range(Q0, QA1 + 1):
        inp(ws, r, 'A'); inp(ws, r, 'B'); inp(ws, r, 'C', None, MONEY); inp(ws, r, 'D', None, MONEY); inp(ws, r, 'E', None, DATE); inp(ws, r, 'F')
        auto(ws, r, 'G', codechain([
            (f'AND(A{r}="",B{r}="",N(C{r})+N(D{r})=0)', ''), (f'{CO_TYPE(f"A{r}")}<>"公司"', '公司要选主体里的公司'),
            (f'B{r}=""', '缺往来单位'), (f'ISNA(MATCH(B{r},单位,0))', '往来单位不在往来单位表'),
            (f'N(C{r})+N(D{r})=0', '缺金额'), (f'COUNTIFS($A${Q0}:$A${QA1},A{r},$B${Q0}:$B${QA1},B{r})>1', '同一家公司、同一个单位有两行')]))
    for r in range(Q0, QB1 + 1):
        inp(ws, r, 'I'); inp(ws, r, 'J'); inp(ws, r, 'K', None, MONEY); inp(ws, r, 'L')
        auto(ws, r, 'M', codechain([
            (f'AND(I{r}="",J{r}="",N(K{r})=0)', ''), (f'OR(I{r}="",J{r}="")', '欠方、被欠方都要填'),
            (f'I{r}=J{r}', '两边不能一样'), (f'OR(ISNA(MATCH(I{r},往来对象,0)),ISNA(MATCH(J{r},往来对象,0)))', '要选主体或往来单位'),
            (f'N(K{r})=0', '缺金额')]))
    for r in range(Q0, QO1 + 1):
        inp(ws, r, 'O'); inp(ws, r, 'P'); inp(ws, r, 'Q', None, MONEY); inp(ws, r, 'R')
        auto(ws, r, 'S', codechain([
            (f'AND(O{r}="",P{r}="",N(Q{r})=0)', ''), (f'{CO_TYPE(f"O{r}")}<>"公司"', '公司要选主体里的公司'),
            (f'ISNA(MATCH(P{r},{arr(OPEN_ITEMS)},0))', '项目用下拉选'), (f'N(Q{r})=0', '缺金额')]))
    dv_list(ws, '=L_公司', f'A{Q0}:A{QA1}'); dv_list(ws, '=L_单位', f'B{Q0}:B{QA1}')
    dv_list(ws, '=L_对象', f'I{Q0}:J{QB1}')
    dv_list(ws, '=L_公司', f'O{Q0}:O{QO1}'); dv_list(ws, ','.join(OPEN_ITEMS), f'P{Q0}:P{QO1}')
    for c, r1 in (('G', QA1), ('M', QB1), ('S', QO1)):
        tip_rules(ws, c, Q0, r1)
    ws.freeze_panes = 'A7'


def datetime_default():
    import datetime
    return datetime.date(2026, 11, 1)


# ===================================================================== 资金流水
def journal_formulas(r):
    """formulas of the automatic columns of 资金流水 row r (dict column -> formula)."""
    c = {k: f'{v}{r}' for k, v in ZJc.items()}
    D, E = f'N({c["inc"]})', f'N({c["out"]})'
    A, C, F, G, H, I, K, Lp = c['date'], c['acct'], c['nature'], c['co'], c['cat'], c['party'], c['proj'], c['peer']
    U, V, W, X, AD, NI, LR = c['owner'], c['atype'], c['cou'], c['powner'], c['attr'], c['nidx'], c['lrow']
    amt, to, frm = ZJc['amt'], ZJc['to'], ZJc['frm']
    f = {}
    f['amt'] = f'={D}+{E}'
    f['to'] = f'=IF({c["amt"]}=0,"",IF({Lp}="",IF({D}>0,{C},""),IF({E}>0,{Lp},{C})))'
    f['frm'] = f'=IF({c["amt"]}=0,"",IF({Lp}="",IF({E}>0,{C},""),IF({E}>0,{C},{Lp})))'
    f['bal'] = (f'=IF({C}="","",N(IFERROR(INDEX(账户期初,MATCH({C},账户,0)),0))'
                f'+SUMIFS(${amt}${R0}:${amt}{r},${to}${R0}:${to}{r},{C})-SUMIFS(${amt}${R0}:${amt}{r},${frm}${R0}:${frm}{r},{C}))')
    f['ym'] = f'=IF(ISNUMBER({A}),YEAR({A})*100+MONTH({A}),"")'
    f['nidx'] = f'=IF({F}="",0,IFERROR(MATCH({F},性质,0),0))'
    f['owner'] = f'=IF({C}="","",IFERROR(INDEX(账户归属,MATCH({C},账户,0))&"","?"))'
    f['atype'] = f'=IF({C}="","",IFERROR(INDEX(账户类型,MATCH({C},账户,0))&"",""))'
    f['cou'] = f'=IF({G}<>"",{G},IF(OR({U}="",{U}="?"),"",IF({CO_TYPE(U)}="公司",{U},"")))'
    f['powner'] = f'=IF({Lp}="","",IFERROR(INDEX(账户归属,MATCH({Lp},账户,0))&"","?"))'
    f['debtor'] = (f'=IF({c["amt"]}=0,"",IF({Lp}<>"",IF(OR({F}="股东投资",{F}="利润分配",{U}={X},{X}="?",{U}="?"),"",IF({E}>0,{X},{U})),'
                   f'IF({F}="往来款",IF(OR({W}="",{I}="",{I}={W}),"",IF({D}>0,{W},{I})),'
                   f'IF(OR({U}="",{U}="?",{W}="",{U}={W}),"",IF({D}>0,{U},{W})))))')
    f['creditor'] = (f'=IF({c["debtor"]}="","",IF({Lp}<>"",IF({E}>0,{U},{X}),IF({F}="往来款",IF({D}>0,{I},{W}),IF({D}>0,{W},{U}))))')
    f['wamt'] = f'=IF({c["debtor"]}="",0,{c["amt"]})'
    f['lrow'] = f'=IF({F}<>"还贷款","",IFERROR(MATCH({K},贷款号,0),""))'
    P = f'INDEX(贷款本金,{LR})'
    rt = f'N(INDEX(贷款利率,{LR}))/12'
    n = f'INDEX(贷款期数,{LR})'
    k = f'(N(INDEX(贷款期初已还,{LR}))+COUNTIFS(${ZJc["nature"]}${R0}:${ZJc["nature"]}{r},"还贷款",${ZJc["proj"]}${R0}:${ZJc["proj"]}{r},{K}))'
    f['int_used'] = (f'=IF({LR}="",0,IF({c["interest"]}<>"",N({c["interest"]}),IFERROR(MIN({c["amt"]},MAX(0,ROUND(CHOOSE('
                     f'MATCH(INDEX(贷款方式,{LR}),{arr(LOAN_METHODS)},0),IF({rt}=0,0,IPMT({rt},{k},{n},-{P})),{P}*{rt}*(1-({k}-1)/{n}),{P}*{rt}),2))),0)))')
    bd = f'N(INDEX(账单日,MATCH({C},账户,0)))'
    f['cardp'] = (f'=IF(AND({V}="信用卡",{F}<>"信用卡还款",ISNUMBER({A})),IF({bd}=0,{c["ym"]},IF(DAY({A})<={bd},{c["ym"]},'
                  f'YEAR(EDATE({A},1))*100+MONTH(EDATE({A},1)))),"")')
    f['attr'] = f'=IF({H}="","",IFERROR(INDEX(类别属性,MATCH({H},类别,0))&"","?"))'
    f['pl'] = f'=IF({NI}=0,0,IF(INDEX(性质要类别,{NI})=1,IF(OR({AD}="主营收入",{AD}="其他收入"),{D}-{E},{E}-{D}),0))'
    has = f'OR({A}<>"",{C}<>"",{c["amt"]}<>0,{F}<>"")'
    cat_co = f'IFERROR(INDEX(类别公司,MATCH({H},类别,0))&"","通用")'
    nat = lambda nm: f'INDEX({nm},{NI})'
    rules = [
        (f'NOT(ISNUMBER({A}))', '日期没填或不是日期'),
        (f'{C}=""', '缺账户'), (f'{U}="?"', '账户不在基础资料'), (f'{U}=""', '这个账户在基础资料没填归属人'),
        (f'AND({D}<>0,{E}<>0)', '收入、支出只填一边'), (f'OR({D}<0,{E}<0)', '金额填正数（退款记另一边）'),
        (f'{c["amt"]}=0', '缺金额'), (f'{F}=""', '缺业务性质'), (f'{NI}=0', '业务性质不对（用下拉选）'),
        (f'AND({Lp}<>"",{nat("性质可转账")}=0)', '对方账户只有账户互转、信用卡还款、股东投资、利润分配才填'),
        (f'AND({F}="账户互转",{Lp}="")', '账户互转要填对方账户'),
        (f'AND({Lp}<>"",{Lp}={C})', '对方账户不能跟账户一样'), (f'{X}="?"', '对方账户不在基础资料'),
        (f'AND({F}="信用卡还款",{V}<>"信用卡",IFERROR(INDEX(账户类型,MATCH({Lp},账户,0)),"")<>"信用卡")', '信用卡还款：账户或对方账户要有一个是信用卡'),
        (f'AND({F}="信用卡还款",{Lp}="",{E}>0)', '信用卡还款记在信用卡那行的「收入」'),
        (f'AND({F}="信用卡还款",{Lp}="",OR({G}<>"",{CO_TYPE(U)}="公司"))', '公司的钱还卡要填对方账户（从哪个账户还的）'),
        (f'AND({W}="",{F}<>"账户互转",{F}<>"信用卡还款")', '缺所属公司（个人账户替公司收付要选公司）'),
        (f'AND({G}<>"",{CO_TYPE(G)}<>"公司")', '所属公司要选主体里类型是「公司」的'),
        (f'AND({H}="",{nat("性质要类别")}=1)', '缺收支类别'),
        (f'{AD}="?"', '收支类别不在收支类别表'),
        (f'AND({H}<>"",{nat("性质要类别")}=0)', '这个业务性质不用填收支类别（不算利润）；要算利润请选营业收入／其他收入／费用支出'),
        (f'AND({nat("性质要类别")}=1,{F}<>"费用支出",{AD}<>"主营收入",{AD}<>"其他收入")', '营业收入、其他收入要选收入类的类别'),
        (f'AND({F}="费用支出",OR({AD}="主营收入",{AD}="其他收入"))', '费用支出要选成本费用类的类别'),
        (f'AND({I}="",{nat("性质要往来")}=1)', '缺往来单位'),
        (f'AND({I}<>"",ISNA(MATCH({I},往来对象,0)))', '往来单位不在往来单位表（也不是主体）'),
        (f'AND(OR({F}="收回应收",{F}="支付应付"),ISNUMBER(MATCH({I},主体,0)))', '收回应收、支付应付的往来单位要选客户、供应商（本集团公司、老板之间用往来款或账户互转）'),
        (f'AND({F}="往来款",{U}<>{W})', '往来款要用公司自己的账户（个人账户替公司收付，选对应的业务性质就会自动记往来）'),
        (f'AND({F}="往来款",{I}={W})', '往来单位不能是自己公司'),
        (f'AND({F}="往来款",{CO_TYPE(I)}="公司")', '本集团公司之间转钱请用账户互转（对方公司的账户→本公司的账户），不然对方公司的账不平'),
        (f'AND({F}="借款收到",{K}="",{I}="")', '借款收到：项目填贷款号，或往来单位填出借人'),
        (f'AND({F}="还贷款",{LR}="")', '还贷款：项目要填贷款台账里的贷款号'),
        (f'AND(N({c["disc"]})<>0,{F}<>"收回应收",{F}<>"支付应付")', '优惠/折让只用在收回应收、支付应付'),
        (f'AND(N({c["interest"]})<>0,{F}<>"还贷款")', '其中利息只用在还贷款'),
        (f'AND({Lp}="",OR(AND({D}>0,{nat("性质方向")}=-1),AND({E}>0,{nat("性质方向")}=1)))', '方向不对：这个业务性质应该记在另一边（收入／支出）'),
        (f'AND({F}="资产购置",{K}="")', '注意：买车的话项目填车牌（车辆台账）'),
        (f'AND({W}<>"",{W}=汽修公司,{c["dept"]}="",OR({AD}="营业成本",{AD}="期间费用"))', '注意：汽修的成本费用最好选部门（不选算公共费用分摊）'),
        (f'AND({H}<>"",{cat_co}<>"通用",{cat_co}<>"",{cat_co}<>{W})', '注意：这个类别是别的公司用的（看收支类别表「适用公司」）'),
        (f'AND(N({c["bal"]})<0,{V}<>"信用卡",{CO_TYPE(U)}="公司")', '注意：余额为负（期初没填或漏记收入）'),
    ]
    f['tip'] = codechain(rules, f'NOT({has})')
    return f


ZJ_HEADS = {'date': '日期', 'voucher': '凭证号', 'acct': '账户', 'inc': '收入', 'out': '支出', 'nature': '业务性质',
            'co': '所属公司', 'cat': '收支类别', 'party': '往来单位', 'dept': '部门', 'proj': '项目\n(单元/车牌/贷款号)',
            'peer': '对方账户\n(转账才填)', 'memo': '摘要', 'handler': '经办人', 'interest': '其中利息\n(还贷款)',
            'disc': '优惠/折让\n(收付款时)', 'note': '备注', 'bal': '本账户余额', 'tip': '问题提示', 'ym': '年月',
            'owner': '账户归属人', 'atype': '账户类型', 'cou': '公司(用)', 'powner': '对方账户归属', 'debtor': '往来：欠钱方',
            'creditor': '往来：被欠方', 'wamt': '往来金额', 'int_used': '利息(用)', 'cardp': '信用卡账单期', 'attr': '类别属性',
            'pl': '损益金额', 'to': '转入账户', 'frm': '转出账户', 'amt': '金额', 'nidx': '性质序号', 'lrow': '贷款行'}
ZJ_FMT = {'bal': MONEY, 'ym': INT, 'wamt': MONEY, 'int_used': MONEY, 'cardp': INT, 'pl': MONEY, 'amt': MONEY}


def _zj(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'{CO} 资金流水（三家公司、所有账户混合录入）', ZJ_LAST)
    ws.merge_cells(f'F2:{ZJ_LAST}2')
    c = ws['F2']
    c.value = ('一行一笔，按日期往下记，收入、支出只填一边。业务性质决定怎么记账（右边「收支类别」表有说明）：收客户欠款选收回应收、付供应商选支付应付，现收现付的收入费用选营业收入／费用支出并选收支类别。'
               '所属公司填这笔钱是哪家公司的；账户填实际收付的账户。老板个人微信、个人卡、信用卡替公司付钱：账户选那个个人账户、所属公司选公司，自动记成公司欠他；汽修替物业付钱：账户选汽修的、公司选物业，自动记两家往来。'
               '账户之间转钱（含还信用卡）一行就够：账户填转出方、支出填金额、对方账户填转入方。灰色列自动；用表头筛选就能按公司、月份、客户、供应商、部门、类别、账户查，左边是筛选后的合计。')
    c.font, c.fill, c.alignment = F_NOTE, FILL_NOTE, A_WRAP
    ws.row_dimensions[2].height = 66
    plain(ws, 2, 'A', '筛选后合计'); plain(ws, 2, 'B')
    auto(ws, 2, 'C', f'=SUBTOTAL(3,A{R0}:A{ZJ1})&" 笔"')
    auto(ws, 2, 'D', f'=SUBTOTAL(9,D{R0}:D{ZJ1})', MONEY)
    auto(ws, 2, 'E', f'=SUBTOTAL(9,E{R0}:E{ZJ1})', MONEY)
    ws.freeze_panes = 'D4'
    widths(ws, {'A': 11, 'B': 7, 'C': 15, 'D': 11, 'E': 11, 'F': 10, 'G': 7, 'H': 12, 'I': 16, 'J': 9, 'K': 12, 'L': 13,
                'M': 26, 'N': 7, 'O': 9, 'P': 9, 'Q': 12, 'R': 12, 'S': 30, 'T': 8, 'U': 9, 'V': 7, 'W': 7, 'X': 9, 'Y': 9,
                'Z': 9, 'AA': 10, 'AB': 9, 'AC': 9, 'AD': 8, 'AE': 10, 'AF': 13, 'AG': 13, 'AH': 10, 'AI': 6, 'AJ': 6})
    keys = list(ZJc)
    for k in keys:
        head(ws, 3, ZJc[k], ZJ_HEADS[k])
    ws.row_dimensions[3].height = 40
    inputs = keys[:keys.index('note') + 1]
    for r in range(R0, ZJ1 + 1):
        for k in inputs:
            fmt = DATE if k == 'date' else MONEY if k in ('inc', 'out', 'interest', 'disc') else None
            inp(ws, r, ZJc[k], None, fmt)
        for k, f in journal_formulas(r).items():
            auto(ws, r, ZJc[k], f, ZJ_FMT.get(k))
    ws.auto_filter.ref = f'A3:{ZJ_LAST}{ZJ1}'
    for k, dv in (('acct', 'L_账户'), ('peer', 'L_账户'), ('nature', 'L_性质'), ('co', 'L_公司'), ('cat', 'L_类别'),
                  ('party', 'L_对象'), ('dept', 'L_部门'), ('proj', 'L_项目')):
        dv_list(ws, '=' + dv, f'{ZJc[k]}{R0}:{ZJc[k]}{ZJ1}')
    tip_rules(ws, ZJc['tip'], R0, ZJ1)


# ===================================================================== 应收应付登记
def _ys(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 应收应付登记（不是汽修系统导入、也不是收费账单的应收应付）', 'Q')
    note(ws, '先挂账、以后才收付的都记在这里：例如物业、租车的其他应收，供应商月底对账单、发票后付款的费用（应付）。收支类别决定算哪个收入或费用（利润表按日期算进那个月）。'
             '金额填负数＝冲减：给客户的折让、核销坏账（类别选坏账损失）、供应商退货等。到期日不填就按往来单位的结算方式、账期天数算。收款、付款在资金流水记（收回应收／支付应付）。'
             '本集团公司之间、跟老板之间的，记在「内部交易」，不要记这里。', 'Q', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 7, 'C': 6, 'D': 20, 'E': 12, 'F': 13, 'G': 9, 'H': 10, 'I': 12, 'J': 11, 'K': 22, 'L': 12,
                'M': 30, 'N': 8, 'O': 11, 'P': 8, 'Q': 11})
    heads(ws, 3, 'A', ['日期', '所属公司', '类型', '往来单位', '单号', '收支类别', '部门', '项目', '金额', '到期日\n(不填自动)', '摘要', '备注',
                       '问题提示', '年月', '到期日(用)', '类别属性', '损益金额'], height=36)
    for r in range(R0, YS1 + 1):
        inp(ws, r, 'A', None, DATE)
        for c in 'BCDEFGH':
            inp(ws, r, c)
        inp(ws, r, 'I', None, MONEY); inp(ws, r, 'J', None, DATE); inp(ws, r, 'K'); inp(ws, r, 'L')
        settle = f'IFERROR(INDEX(单位结算,MATCH(D{r},单位,0)),"")'
        days = f'N(IFERROR(INDEX(单位账期,MATCH(D{r},单位,0)),0))'
        auto(ws, r, 'N', f'=IF(ISNUMBER(A{r}),YEAR(A{r})*100+MONTH(A{r}),"")', INT)
        auto(ws, r, 'O', f'=IF(NOT(ISNUMBER(A{r})),"",IF(ISNUMBER(J{r}),J{r},IF({settle}="月结",EOMONTH(A{r},0),A{r})+{days}))', DATE)
        auto(ws, r, 'P', f'=IF(F{r}="","",IFERROR(INDEX(类别属性,MATCH(F{r},类别,0))&"","?"))')
        auto(ws, r, 'Q', f'=IF(OR(C{r}="",N(I{r})=0),0,IF(C{r}="应收",1,-1)*N(I{r})*IF(OR(P{r}="主营收入",P{r}="其他收入"),1,-1))', MONEY)
        auto(ws, r, 'M', codechain([
            (f'AND(A{r}="",B{r}="",D{r}="",N(I{r})=0)', ''), (f'NOT(ISNUMBER(A{r}))', '日期没填或不是日期'),
            (f'{CO_TYPE(f"B{r}")}<>"公司"', '所属公司要选主体里的公司'), (f'AND(C{r}<>"应收",C{r}<>"应付")', '类型选应收或应付'),
            (f'D{r}=""', '缺往来单位'),
            (f'AND(ISNA(MATCH(D{r},单位,0)),ISNUMBER(MATCH(D{r},主体,0)))', '本集团公司、老板之间的请记在内部交易或期初往来'),
            (f'ISNA(MATCH(D{r},单位,0))', '往来单位不在往来单位表'), (f'F{r}=""', '缺收支类别'), (f'P{r}="?"', '收支类别不在收支类别表'),
            (f'N(I{r})=0', '缺金额'),
            (f'AND(C{r}="应收",N(I{r})>0,P{r}<>"主营收入",P{r}<>"其他收入")', '注意：应收一般选收入类的类别（负数＝核销、坏账才选费用类）'),
            (f'AND(C{r}="应付",N(I{r})>0,OR(P{r}="主营收入",P{r}="其他收入"))', '注意：应付一般选成本费用类的类别'),
            (f'AND(B{r}=汽修公司,G{r}="",OR(P{r}="营业成本",P{r}="期间费用"))', '注意：汽修的成本费用最好选部门')]))
    ws.auto_filter.ref = f'A3:Q{YS1}'
    dv_list(ws, '=L_公司', f'B{R0}:B{YS1}'); dv_list(ws, ','.join(YS_KINDS), f'C{R0}:C{YS1}')
    dv_list(ws, '=L_单位', f'D{R0}:D{YS1}'); dv_list(ws, '=L_类别', f'F{R0}:F{YS1}')
    dv_list(ws, '=L_部门', f'G{R0}:G{YS1}'); dv_list(ws, '=L_项目', f'H{R0}:H{YS1}')
    tip_rules(ws, 'M', R0, YS1)


# ===================================================================== 汽修 imports (shared parts)
def _paste_area(ws, headers, pos, pos0, last_auto, sheet, r1):
    """row 3: export headers (A..Z, pasted over by mom if the layout changes), 批次 in AA, header positions from pos0."""
    for i in range(26):
        ws.column_dimensions[L(i + 1)].width = 10
    for i in range(26):
        h = headers[i] if i < len(headers) else None
        inp(ws, 3, i + 1, h)
    ws.row_dimensions[3].height = 30
    head(ws, 3, 'AA', '批次\n(可不填)')
    for i, (key, label, alias, default) in enumerate(pos):
        c = L(col(pos0) + i)
        expr = str(default)
        for nm in reversed(alias):
            expr = f'IFERROR(MATCH("{nm}",$A$3:$Z$3,0),{expr})'
        head(ws, 2, c, f'{label}列', helper=True)
        helper(ws, 3, c, f'={expr}', INT)
        ws.column_dimensions[c].width = 6
    ws.freeze_panes = 'A4'


def _v(sheet, key, r, optional=False):
    nm = posname(sheet, key)
    v = f'INDEX(A{r}:Z{r},{nm})'
    return f'IF({nm}=0,"",{v})' if optional else v


def _import_note(ws, what, last):
    note(ws, f'把汽修系统导出的「{what}」整张复制（全选），粘到下面第一个空行的 A 列（标题、表头、最后的「合计」行一起粘也没关系，会自动跳过）。'
             '每次粘贴要连最后的「合计」行一起粘，或在 AA 列第一行写个批次（例如 10月上），这样重复导入的单据会自动不算（按单号判断，第一次导入的算）。'
             '原始数据别改；漏录的、盘点差异记在「汽修_补录调整」。A～Z 是导出原样，灰色列自动；导出格式变了的话把新的表头粘到第 3 行。', last, height=60)


def _stats(ws, last_col, key_col, counted_col, amt_col, r1):
    ws.merge_cells(f'AB1:{last_col}1')
    c = ws['AB1']
    k, n, a = (f'${key_col}${R0}:${key_col}${r1}', f'${counted_col}${R0}:${counted_col}${r1}', f'${amt_col}${R0}:${amt_col}${r1}')
    c.value = (f'="明细 "&COUNTIF({k},"?*")&" 行，计入 "&SUM({n})&" 行，金额 "&TEXT(SUMIFS({a},{n},1),"#,##0.00")'
               f'&"；重复不计 "&(COUNTIF({k},"?*")-SUM({n}))&" 行"')
    c.font, c.fill, c.alignment = F_TOTAL, FILL_TOTAL, A_VC


def _block(ws, r, bcol):
    """block number: +1 at every 合计 row (a cell that is exactly 合计 / 合计: / 合计：, not a header like 合计金额)
    and whenever the 批次 label changes."""
    p = r - 1
    return f'=N({bcol}{p})+IF(OR(AND($AA{r}<>"",$AA{r}<>$AA{p}),COUNTIF($A{r}:$Z{r},"合计")>0,COUNTIF($A{r}:$Z{r},"合计?")>0),1,0)'


# ===================================================================== 汽修_销售导入
def _xs(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    c = XSc
    title(ws, f'{CO} 汽修_销售导入（维修清单汇总表 → 应收、维修收入）', 'Z')
    _import_note(ws, '维修清单汇总表', 'AS')
    _paste_area(ws, XS_HEADERS, XS_POS, XS_POS0, 'AS', XS, XS1)
    heads(ws, 3, 'AB', ['单号', '日期', '客户', '部门', '工时', '配件', '其他', '合计', '年月', '计入', '单据末行', '单据金额', '车牌',
                        '本集团公司', '问题提示'], height=30)
    for col_, t in ((c['block'], '块号'), (c['first'], '首次行'), (c['run'], '连续累计'), (c['gzraw'], '挂账单位'), (c['grp'], '修理组'),
                    (c['grpf'], '本单修理组↓'), (c['grpb'], '本单修理组')):
        head(ws, 3, col_, t, helper=True)
    widths(ws, {'AA': 9, 'AB': 13, 'AC': 11, 'AD': 14, 'AE': 9, 'AF': 10, 'AG': 10, 'AH': 9, 'AI': 11, 'AJ': 8, 'AK': 5, 'AL': 5,
                'AM': 11, 'AN': 10, 'AO': 8, 'AP': 34, 'AQ': 5, 'AR': 6, 'AS': 9, 'AT': 10, 'AU': 8, 'AV': 8, 'AW': 8, 'AX': 2})
    _stats(ws, 'AP', c['doc'], c['counted'], c['total'], XS1)
    rng = lambda k: f'${c[k]}${R0}:${c[k]}${XS1}'
    v = lambda k, r, opt=False: _v(XS, k, r, opt)
    for r in range(R0, XS1 + 1):
        p, nx = r - 1, r + 1
        doc = f'${c["doc"]}{r}'
        gz = f'{c["gzraw"]}{r}'
        grp = f'{c["grpb"]}{r}'
        own = f'TRIM({v("owner", r)}&"")'
        helper(ws, r, c['block'], _block(ws, r, c['block']))
        auto(ws, r, c['doc'], f'=IF(AND(ISNUMBER({v("date", r)}),{v("doc", r)}&""<>""),TRIM({v("doc", r)}&""),"")')
        helper(ws, r, c['first'], f'=IF({doc}="","",MATCH({doc},{rng("doc")},0))')
        auto(ws, r, c['counted'], f'=IF({doc}="",0,IF(INDEX({rng("block")},${c["first"]}{r})=${c["block"]}{r},1,0))', INT)
        auto(ws, r, c['date'], f'=IF({doc}="","",INT({v("date", r)}))', DATE)
        auto(ws, r, c['plate'], f'=IF({doc}="","",TRIM({v("plate", r)}&""))')
        helper(ws, r, c['gzraw'], f'=IF({doc}="","",TRIM({v("gz", r, True)}&""))')
        helper(ws, r, c['grp'], f'=IF({doc}="","",TRIM({v("group", r)}&""))')
        helper(ws, r, c['grpf'], f'=IF({doc}="","",IF({c["grp"]}{r}<>"",{c["grp"]}{r},IF({c["doc"]}{r - 1}={doc},{c["grpf"]}{r - 1}&"","")))')
        helper(ws, r, c['grpb'], f'=IF({doc}="","",IF({c["grpf"]}{r}<>"",{c["grpf"]}{r},IF({c["doc"]}{r + 1}={doc},{c["grpb"]}{r + 1}&"","")))')
        auto(ws, r, c['cust'], f'=IF({doc}="","",IF({gz}<>"",{gz},IFERROR(INDEX(月结客户,MATCH(${c["plate"]}{r},月结车牌,0))&"",'
                               f'IF(ISNUMBER(MATCH({own},单位,0)),{own},"散客"))))')
        auto(ws, r, c['inner'], f'=IF(${c["cust"]}{r}="","",IF(IFERROR(INDEX(单位主体,MATCH(${c["cust"]}{r},单位,0))&"","")="","-",'
                                f'INDEX(单位主体,MATCH(${c["cust"]}{r},单位,0))&""))')
        auto(ws, r, c['dept'], f'=IF({doc}="","",IF({grp}="","未分部门",IFERROR(INDEX(修理组部门,MATCH({grp},修理组,0))&"",'
                               f'IF(ISNUMBER(MATCH({grp},部门,0)),{grp},"未分部门"))))')
        auto(ws, r, c['labor'], f'=IF({doc}="",0,N({v("labor", r)}))', MONEY)
        auto(ws, r, c['parts'], f'=IF({doc}="",0,N({v("parts", r)}))', MONEY)
        auto(ws, r, c['total'], f'=IF({doc}="",0,N({v("total", r)}))', MONEY)
        auto(ws, r, c['other'], f'=IF({doc}="",0,${c["total"]}{r}-${c["labor"]}{r}-${c["parts"]}{r})', MONEY)
        auto(ws, r, c['ym'], f'=IF({doc}="","",YEAR(${c["date"]}{r})*100+MONTH(${c["date"]}{r}))', INT)
        helper(ws, r, c['run'], f'=IF(${c["counted"]}{r}=1,IF(AND(${c["doc"]}{p}={doc},N(${c["counted"]}{p})=1),N(${c["run"]}{p})+${c["total"]}{r},${c["total"]}{r}),0)', MONEY)
        auto(ws, r, c['last'], f'=IF(AND(${c["counted"]}{r}=1,OR(${c["doc"]}{nx}<>{doc},N(${c["counted"]}{nx})<>1)),1,0)', INT)
        auto(ws, r, c['docamt'], f'=IF(${c["last"]}{r}=1,${c["run"]}{r},"")', MONEY)
        same_block = f'SUMIFS({rng("total")},{rng("doc")},{doc},{rng("block")},${c["block"]}{r})'
        counted_amt = f'SUMIFS({rng("total")},{rng("doc")},{doc},{rng("counted")},1)'
        hdr = f'{v("doc", r)}&""=INDEX($A$3:$Z$3,{posname(XS, "doc")})&""'
        auto(ws, r, c['tip'], codechain([
            (f'COUNTA($A{r}:$AA{r})=0', ''),
            (f'AND({doc}="",OR(COUNTIF($A{r}:$Z{r},"合计*")>0,{v("doc", r)}&""="",{hdr}))', '（不是明细行，不计）'),
            (f'AND({doc}="",{v("date", r)}&""="")', '注意：没有完工日期（还没完工？）先不算，完工后再导入会自动算进去'),
            (f'{doc}=""', '日期不对（不是日期），这行没算进去'),
            (f'AND(${c["counted"]}{r}=0,{same_block}<>{counted_amt})', '重复（前面批次导入过，不计）；金额跟前面的不一样：单据改过的话把前面那批的这张单删掉'),
            (f'${c["counted"]}{r}=0', '重复（前面批次导入过，不计）'),
            (f'AND({gz}<>"",ISNA(MATCH({gz},单位,0)))', '挂账单位不在往来单位表（先加上）'),
            (f'AND(${c["dept"]}{r}="未分部门",{c["grpb"]}{r}="")', '注意：这张单没有修理组，算「未分部门」'),
            (f'${c["dept"]}{r}="未分部门"', '修理组没对上部门（基础资料修理组表加上）'),
            (f'${c["date"]}{r}<开账日期', '注意：日期在开账日期之前（期初应收已经包括的话会重复）'),
            (f'${c["total"]}{r}=0', '注意：合计金额是 0')]))
    ws.auto_filter.ref = f'A3:{c["grpb"]}{XS1}'
    tip_rules(ws, c['tip'], R0, XS1)


# ===================================================================== 汽修_采购导入
def _cg(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    c = CGc
    title(ws, f'{CO} 汽修_采购导入（入库明细表 → 库存、应付）', 'Z')
    _import_note(ws, '入库明细表', 'AO')
    _paste_area(ws, CG_HEADERS, CG_POS, CG_POS0, 'AO', CG, CG1)
    heads(ws, 3, 'AB', ['单号', '日期', '供应商', '商品', '仓库', '数量', '金额\n(含税＋运费)', '年月', '计入', '处理', '部门', '问题提示'], height=30)
    for col_, t in ((c['block'], '块号'), (c['first'], '首次行')):
        head(ws, 3, col_, t, helper=True)
    widths(ws, {'AA': 9, 'AB': 14, 'AC': 11, 'AD': 20, 'AE': 16, 'AF': 12, 'AG': 7, 'AH': 11, 'AI': 8, 'AJ': 5, 'AK': 9, 'AL': 8,
                'AM': 32, 'AN': 5, 'AO': 6, 'AP': 2})
    _stats(ws, 'AM', c['doc'], c['counted'], c['amt'], CG1)
    rng = lambda k: f'${c[k]}${R0}:${c[k]}${CG1}'
    v = lambda k, r: _v(CG, k, r)
    for r in range(R0, CG1 + 1):
        doc = f'${c["doc"]}{r}'
        helper(ws, r, c['block'], _block(ws, r, c['block']))
        auto(ws, r, c['doc'], f'=IF(AND(ISNUMBER({v("date", r)}),{v("doc", r)}&""<>""),TRIM({v("doc", r)}&""),"")')
        helper(ws, r, c['first'], f'=IF({doc}="","",MATCH({doc},{rng("doc")},0))')
        auto(ws, r, c['counted'], f'=IF({doc}="",0,IF(INDEX({rng("block")},${c["first"]}{r})=${c["block"]}{r},1,0))', INT)
        auto(ws, r, c['date'], f'=IF({doc}="","",INT({v("date", r)}))', DATE)
        auto(ws, r, c['sup'], f'=IF({doc}="","",TRIM({v("sup", r)}&""))')
        auto(ws, r, c['item'], f'=IF({doc}="","",{v("item", r)}&"")')
        auto(ws, r, c['wh'], f'=IF({doc}="","",TRIM({v("wh", r)}&""))')
        auto(ws, r, c['qty'], f'=IF({doc}="",0,N({v("qty", r)}))', QTY)
        auto(ws, r, c['amt'], f'=IF({doc}="",0,N({v("amt", r)})+N({v("freight", r)}))', MONEY)
        auto(ws, r, c['ym'], f'=IF({doc}="","",YEAR(${c["date"]}{r})*100+MONTH(${c["date"]}{r}))', INT)
        auto(ws, r, c['mode'], f'=IF({doc}="","",IFERROR(INDEX(仓库处理,MATCH(${c["wh"]}{r},仓库,0))&"","入库存"))')
        auto(ws, r, c['dept'], f'=IF(${c["mode"]}{r}<>"直接进成本","",IFERROR(INDEX(仓库部门,MATCH(${c["wh"]}{r},仓库,0))&"",""))')
        hdr = f'{v("doc", r)}&""=INDEX($A$3:$Z$3,{posname(CG, "doc")})&""'
        auto(ws, r, c['tip'], codechain([
            (f'COUNTA($A{r}:$AA{r})=0', ''),
            (f'AND({doc}="",OR(COUNTIF($A{r}:$Z{r},"合计*")>0,{v("doc", r)}&""="",{hdr}))', '（不是明细行，不计）'),
            (f'{doc}=""', '日期不对，这行没算进去'),
            (f'${c["counted"]}{r}=0', '重复（前面批次导入过，不计）'),
            (f'${c["sup"]}{r}=""', '缺供应商'),
            (f'ISNA(MATCH(${c["sup"]}{r},单位,0))', '供应商不在往来单位表（先加上，类型选供应商）'),
            (f'AND(${c["mode"]}{r}="直接进成本",${c["dept"]}{r}="")', '注意：直接进成本的仓库最好在基础资料选部门'),
            (f'${c["date"]}{r}<开账日期', '注意：日期在开账日期之前（期初应付已经包括的话会重复）'),
            (f'${c["amt"]}{r}=0', '注意：金额是 0')]))
    ws.auto_filter.ref = f'A3:{c["first"]}{CG1}'
    tip_rules(ws, c['tip'], R0, CG1)


# ===================================================================== 汽修_领料导入
def _ll(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    c = LLc
    title(ws, f'{CO} 汽修_领料导入（维修领料统计表 → 配件材料成本、按部门）', 'Z')
    _import_note(ws, '维修领料统计表', 'AO')
    _paste_area(ws, LL_HEADERS, LL_POS, LL_POS0, 'AO', LL, LL1)
    heads(ws, 3, 'AB', ['日期', '车牌', '配件', '数量', '成本', '销售金额', '部门', '年月', '去重键', '计入', '问题提示'], height=30)
    for col_, t in ((c['block'], '块号'), (c['first'], '首次行'), (c['group'], '修理组')):
        head(ws, 3, col_, t, helper=True)
    widths(ws, {'AA': 9, 'AB': 11, 'AC': 11, 'AD': 20, 'AE': 6, 'AF': 10, 'AG': 10, 'AH': 9, 'AI': 8, 'AJ': 18, 'AK': 5, 'AL': 32,
                'AM': 5, 'AN': 6, 'AO': 9, 'AP': 2})
    _stats(ws, 'AL', c['key'], c['counted'], c['cost'], LL1)
    rng = lambda k: f'${c[k]}${R0}:${c[k]}${LL1}'
    v = lambda k, r: _v(LL, k, r)
    for r in range(R0, LL1 + 1):
        d = f'${c["date"]}{r}'
        helper(ws, r, c['block'], _block(ws, r, c['block']))
        auto(ws, r, c['date'], f'=IF(AND(ISNUMBER({v("date", r)}),OR({v("item", r)}&""<>"",N({v("cost", r)})<>0,N({v("sales", r)})<>0)),INT({v("date", r)}),"")', DATE)
        auto(ws, r, c['plate'], f'=IF({d}="","",TRIM({v("plate", r)}&""))')
        auto(ws, r, c['item'], f'=IF({d}="","",{v("item", r)}&"")')
        auto(ws, r, c['qty'], f'=IF({d}="",0,N({v("qty", r)}))', QTY)
        auto(ws, r, c['cost'], f'=IF({d}="",0,N({v("cost", r)}))', MONEY)
        auto(ws, r, c['sales'], f'=IF({d}="",0,N({v("sales", r)}))', MONEY)
        helper(ws, r, c['group'], f'=IF({d}="","",TRIM({v("group", r)}&""))')
        g = f'${c["group"]}{r}'
        auto(ws, r, c['dept'], f'=IF({d}="","",IF({g}="","未分部门",IFERROR(INDEX(修理组部门,MATCH({g},修理组,0))&"",'
                               f'IF(ISNUMBER(MATCH({g},部门,0)),{g},"未分部门"))))')
        auto(ws, r, c['ym'], f'=IF({d}="","",YEAR({d})*100+MONTH({d}))', INT)
        auto(ws, r, c['key'], f'=IF({d}="","",LEFT({d}&"|"&${c["plate"]}{r}&"|"&{v("code", r)}&"|"&${c["item"]}{r}&"|"&${c["qty"]}{r}&"|"&${c["cost"]}{r},250))')
        k = f'${c["key"]}{r}'
        helper(ws, r, c['first'], f'=IF({k}="","",MATCH({k},{rng("key")},0))')
        auto(ws, r, c['counted'], f'=IF({k}="",0,IF(INDEX({rng("block")},${c["first"]}{r})=${c["block"]}{r},1,0))', INT)
        hdr = f'{v("date", r)}&""=INDEX($A$3:$Z$3,{posname(LL, "date")})&""'
        auto(ws, r, c['tip'], codechain([
            (f'COUNTA($A{r}:$AA{r})=0', ''),
            (f'AND({d}="",OR(COUNTIF($A{r}:$Z{r},"合计*")>0,{hdr},NOT(ISNUMBER({v("qty", r)}))))', '（不是明细行，不计）'),
            (f'{d}=""', '日期不对，这行没算进去'),
            (f'${c["counted"]}{r}=0', '重复（前面批次导入过，不计）'),
            (f'${c["dept"]}{r}="未分部门"', '领料部门没对上部门（基础资料修理组表加上）'),
            (f'AND(${c["cost"]}{r}=0,${c["sales"]}{r}<>0)', '注意：成本是 0（系统没有成本价），这笔毛利会偏高'),
            (f'{d}<开账日期', '注意：日期在开账日期之前')]))
    ws.auto_filter.ref = f'A3:{c["group"]}{LL1}'
    tip_rules(ws, c['tip'], R0, LL1)


# ===================================================================== 汽修_补录调整
def _bl(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 汽修_补录调整（漏录的采购、直接领用、盘点差异 → 库存、成本、应付）', 'O')
    note(ws, '系统里的原始导入不要改，差异都记在这里（有日期、原因、责任部门，可以追溯）。补录入库：漏录的采购（填供应商，记应付、加库存）。'
             '补录直接领用：没走入库、直接给部门用的耗材，有供应商的记应付；供应商不填＝从库存直接拿、系统没记领料（减库存）。都算进那个部门的成本。'
             '盘盈、盘亏：盘点跟账上的库存差多少（金额填正数），盘亏加成本、盘盈减成本。其他调整：金额正数＝加库存减成本，负数＝减库存加成本。', 'O', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 12, 'C': 18, 'D': 20, 'E': 7, 'F': 11, 'G': 9, 'H': 22, 'I': 12, 'J': 14, 'K': 30, 'L': 8, 'M': 11,
                'N': 11, 'O': 11})
    heads(ws, 3, 'A', ['日期', '类型', '供应商', '品名', '数量', '金额', '部门\n(责任部门)', '原因', '单号／盘点表号', '备注', '问题提示',
                       '年月', '库存增减', '成本增减', '应付增加'], height=36)
    for r in range(R0, BL1 + 1):
        inp(ws, r, 'A', None, DATE)
        for c in 'BCD':
            inp(ws, r, c)
        inp(ws, r, 'E', None, QTY); inp(ws, r, 'F', None, MONEY)
        for c in 'GHIJ':
            inp(ws, r, c)
        F = f'N(F{r})'
        auto(ws, r, 'L', f'=IF(ISNUMBER(A{r}),YEAR(A{r})*100+MONTH(A{r}),"")', INT)
        auto(ws, r, 'M', f'=IF(B{r}="补录入库",{F},IF(B{r}="补录直接领用",IF(C{r}="",-{F},0),IF(B{r}="盘盈",{F},IF(B{r}="盘亏",-{F},IF(B{r}="其他调整",{F},0)))))', MONEY)
        auto(ws, r, 'N', f'=IF(B{r}="补录直接领用",{F},IF(B{r}="盘盈",-{F},IF(B{r}="盘亏",{F},IF(B{r}="其他调整",-{F},0))))', MONEY)
        auto(ws, r, 'O', f'=IF(AND(C{r}<>"",OR(B{r}="补录入库",B{r}="补录直接领用")),{F},0)', MONEY)
        auto(ws, r, 'K', codechain([
            (f'AND(A{r}="",B{r}="",N(F{r})=0)', ''), (f'NOT(ISNUMBER(A{r}))', '日期没填或不是日期'),
            (f'ISNA(MATCH(B{r},{arr(BL_KINDS)},0))', '类型用下拉选'), (f'{F}=0', '缺金额'),
            (f'AND({F}<0,B{r}<>"其他调整")', '金额填正数（盘盈、盘亏已经分开了）'),
            (f'AND(B{r}="补录入库",C{r}="")', '补录入库要填供应商（记应付）'),
            (f'AND(C{r}<>"",ISNA(MATCH(C{r},单位,0)))', '供应商不在往来单位表'),
            (f'AND(OR(B{r}="盘盈",B{r}="盘亏",B{r}="其他调整"),H{r}="")', '盘点调整要写原因'),
            (f'AND(G{r}<>"",ISNA(MATCH(G{r},部门,0)))', '部门不在基础资料'),
            (f'AND(B{r}<>"补录入库",G{r}="")', '注意：最好选部门（责任部门）'),
            (f'A{r}<开账日期', '注意：日期在开账日期之前')]))
    ws.auto_filter.ref = f'A3:O{BL1}'
    dv_list(ws, ','.join(BL_KINDS), f'B{R0}:B{BL1}'); dv_list(ws, '=L_单位', f'C{R0}:C{BL1}')
    dv_list(ws, '=L_部门', f'G{R0}:G{BL1}')
    tip_rules(ws, 'K', R0, BL1)


# ===================================================================== 合同
def _ht(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 合同（物业出租／承租、车辆出租；到期提醒）', 'S')
    note(ws, '一份合同一行。方向：出租＝我们租给别人（收租，记应收和收入）；承租＝我们向房东租（付租，记应付和成本）。对象填物业单元或车牌。'
             '月租金填每个月的租金，收费账单不填租金就用这里的。收支类别不填自动（承租→承租租金、车辆→租车收入、其他→租金收入）。'
             '到期前（默认 30 天，可改）问题提示会提醒；续签的话新增一行新合同，旧的状态改「已续签」。押金收付在资金流水记（收押金／退押金）。', 'S', height=60)
    ws.freeze_panes = 'B4'
    widths(ws, {'A': 12, 'B': 7, 'C': 6, 'D': 10, 'E': 18, 'F': 11, 'G': 11, 'H': 11, 'I': 7, 'J': 10, 'K': 12, 'L': 7, 'M': 8, 'N': 20,
                'O': 34, 'P': 7, 'Q': 8, 'R': 11, 'S': 8})
    heads(ws, 3, 'A', ['合同号', '所属公司', '方向', '对象\n(单元/车牌)', '往来单位\n(租户/房东/客户)', '开始日期', '结束日期', '月租金',
                       '付款周期', '押金', '收支类别\n(不填自动)', '提前提醒\n天数', '状态', '备注', '问题提示／提醒', '合同月数', '剩余天数',
                       '类别(用)', '对象类型'], height=42)
    for r in range(R0, HT1 + 1):
        for c in 'ABCDE':
            inp(ws, r, c)
        inp(ws, r, 'F', None, DATE); inp(ws, r, 'G', None, DATE); inp(ws, r, 'H', None, MONEY); inp(ws, r, 'I')
        inp(ws, r, 'J', None, MONEY); inp(ws, r, 'K'); inp(ws, r, 'L', None, INT); inp(ws, r, 'M'); inp(ws, r, 'N')
        auto(ws, r, 'S', f'=IF(D{r}="","",IF(ISNUMBER(MATCH(D{r},车牌,0)),"车辆",IF(ISNUMBER(MATCH(D{r},物业单元,0)),"物业单元","其他")))')
        auto(ws, r, 'R', f'=IF(A{r}="","",IF(K{r}<>"",K{r},IF(C{r}="承租","承租租金",IF(S{r}="车辆","租车收入","租金收入"))))')
        auto(ws, r, 'P', f'=IF(AND(ISNUMBER(F{r}),ISNUMBER(G{r})),(YEAR(G{r})-YEAR(F{r}))*12+MONTH(G{r})-MONTH(F{r})+1,"")', INT)
        auto(ws, r, 'Q', f'=IF(OR(A{r}="",NOT(ISNUMBER(G{r}))),"",G{r}-TODAY())', INT)
        auto(ws, r, 'O', '=' + chain([
            (f'A{r}=""', ''), (f'COUNTIF($A${R0}:$A${HT1},A{r})>1', '合同号重复'),
            (f'{CO_TYPE(f"B{r}")}<>"公司"', '所属公司要选主体里的公司'), (f'AND(C{r}<>"出租",C{r}<>"承租")', '方向选出租或承租'),
            (f'E{r}=""', '缺往来单位（租户／房东／租车客户）'), (f'ISNA(MATCH(E{r},单位,0))', '往来单位不在往来单位表'),
            (f'OR(NOT(ISNUMBER(F{r})),NOT(ISNUMBER(G{r})))', '缺开始或结束日期'), (f'G{r}<F{r}', '结束日期早于开始日期'),
            (f'ISNA(MATCH(R{r},类别,0))', '收支类别不在收支类别表'),
            (f'OR(M{r}="已续签",M{r}="已退租",M{r}="已终止")', ''),
            (f'Q{r}<0', f'="已到期 "&-Q{r}&" 天：续签请新增一行合同（这行状态改已续签），退租改已退租"'),
            (f'Q{r}<=IF(L{r}="",30,N(L{r}))', f'="还有 "&Q{r}&" 天到期"'),
            (f'N(H{r})=0', '注意：月租金没填（收费账单要手填租金）')]))
    ws.auto_filter.ref = f'A3:S{HT1}'
    dv_list(ws, '=L_公司', f'B{R0}:B{HT1}'); dv_list(ws, ','.join(HT_DIRS), f'C{R0}:C{HT1}')
    dv_list(ws, '=L_项目', f'D{R0}:D{HT1}'); dv_list(ws, '=L_单位', f'E{R0}:E{HT1}')
    dv_list(ws, ','.join(CYCLES), f'I{R0}:I{HT1}'); dv_list(ws, '=L_类别', f'K{R0}:K{HT1}')
    dv_list(ws, ','.join(HT_STATUS), f'M{R0}:M{HT1}')
    tip_rules(ws, 'O', R0, HT1)


# ===================================================================== 收费账单
def _sf(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 收费账单（物业、租车每月应收／应付：租金、水电、管理费…）', 'W')
    note(ws, '每个合同每个月一行（像原来的房屋租金月度表）：月份填那个月任意一天，合同号选合同。租金不填就用合同的月租金（这个月不收租就填 0），水费、电费等有就填。'
             '出租的合同记应收、算收入；承租的（我们付给房东的）记应付、算成本。到期日不填＝那个月 1 号加往来单位的账期天数。收款、付款在资金流水记（收回应收／支付应付，往来单位选租户或房东）。'
             '空置的单元不用记。下个月可以把上个月那几行复制下来改月份和水电。', 'W', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 10, 'B': 12, 'C': 10, 'D': 9, 'E': 9, 'F': 9, 'G': 10, 'H': 9, 'I': 9, 'J': 9, 'K': 18, 'L': 11, 'M': 28,
                'N': 7, 'O': 6, 'P': 9, 'Q': 16, 'R': 10, 'S': 11, 'T': 8, 'U': 11, 'V': 11, 'W': 8})
    heads(ws, 3, 'A', ['月份', '合同号', '租金\n(不填＝合同)', '水费', '电费', '电损费', '管理卫生费', '停车费', '租赁税', '其他', '摘要',
                       '到期日\n(不填自动)', '问题提示', '所属公司', '方向', '对象', '往来单位', '租金(用)', '合计', '年月', '到期日(用)',
                       '租金类别'], height=42)
    for r in range(R0, SF1 + 1):
        inp(ws, r, 'A', None, 'yyyy-mm'); inp(ws, r, 'B')
        for c in 'CDEFGHIJ':
            inp(ws, r, c, None, MONEY)
        inp(ws, r, 'K'); inp(ws, r, 'L', None, DATE)
        m = f'MATCH(B{r},合同号,0)'
        auto(ws, r, 'N', f'=IF(B{r}="","",IFERROR(INDEX(合同公司,{m})&"","?"))')
        for c, nm in (('O', '合同方向'), ('P', '合同对象'), ('Q', '合同单位'), ('V', '合同类别')):
            auto(ws, r, c, f'=IF(B{r}="","",IFERROR(INDEX({nm},{m})&"",""))')
        auto(ws, r, 'R', f'=IF(B{r}="",0,IF(C{r}<>"",N(C{r}),N(IFERROR(INDEX(合同租金,{m}),0))))', MONEY)
        auto(ws, r, 'S', f'=R{r}+SUM(D{r}:J{r})', MONEY)
        auto(ws, r, 'W', f'=IF(V{r}="","",IFERROR(INDEX(类别属性,MATCH(V{r},类别,0))&"","?"))')
        auto(ws, r, 'T', f'=IF(ISNUMBER(A{r}),YEAR(A{r})*100+MONTH(A{r}),"")', INT)
        auto(ws, r, 'U', f'=IF(NOT(ISNUMBER(A{r})),"",IF(ISNUMBER(L{r}),L{r},DATE(YEAR(A{r}),MONTH(A{r}),1)+N(IFERROR(INDEX(单位账期,MATCH(Q{r},单位,0)),0))))', DATE)
        auto(ws, r, 'M', codechain([
            (f'AND(A{r}="",B{r}="")', ''), (f'NOT(ISNUMBER(A{r}))', '月份没填（填那个月任意一天）'),
            (f'B{r}=""', '缺合同号'), (f'N{r}="?"', '合同号不在合同表'),
            (f'COUNTIFS($B${R0}:$B${SF1},B{r},$T${R0}:$T${SF1},T{r})>1', '注意：这个合同这个月有两行（重复？）'),
            (f'OR(DATE(YEAR(A{r}),MONTH(A{r}),1)>INDEX(合同结束,{m}),EOMONTH(A{r},0)<INDEX(合同开始,{m}))', '注意：这个月不在合同期内'),
            (f'S{r}=0', '注意：合计是 0')]))
    ws.auto_filter.ref = f'A3:W{SF1}'
    dv_list(ws, '=L_合同', f'B{R0}:B{SF1}')
    tip_rules(ws, 'M', R0, SF1)


# ===================================================================== 车辆台账
def _cl(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 车辆台账（固定资产、折旧、保险年检提醒）', 'T')
    note(ws, '一辆车一行。购置原值＝车价（含购置税等）；折旧按月平均（不填默认 48 个月、残值 5%），买的下个月开始提，处置那个月提完就停。'
             '开账前已提折旧不填就按购买日期自动算。买车付的钱在资金流水记「资产购置」（项目填车牌）；贷款买车的在贷款台账登记（放款方式「直付卖家」＝贷款直接付给卖家）。'
             '保险、年检到期前 30 天提醒。每辆车的收入、费用、折旧、贷款利息汇总在报表本「租车」。', 'T', height=60)
    ws.freeze_panes = 'B4'
    widths(ws, {'A': 11, 'B': 12, 'C': 7, 'D': 11, 'E': 12, 'F': 8, 'G': 7, 'H': 11, 'I': 11, 'J': 11, 'K': 11, 'L': 7, 'M': 11,
                'N': 18, 'O': 24, 'P': 10, 'Q': 8, 'R': 8, 'S': 8, 'T': 11})
    heads(ws, 3, 'A', ['车牌', '车型', '所属公司', '购买日期', '购置原值', '折旧月数\n(默认48)', '残值率\n(默认5%)', '开账前已提折旧\n(不填自动)',
                       '贷款号', '保险到期', '年检到期', '状态', '处置日期', '备注', '问题提示／提醒', '月折旧', '起始年月', '结束年月',
                       '处置年月', '开账前已提(用)'], height=42)
    for r in range(R0, CL1 + 1):
        inp(ws, r, 'A', None, '@'); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D', None, DATE); inp(ws, r, 'E', None, MONEY)
        inp(ws, r, 'F', None, INT); inp(ws, r, 'G', None, '0%'); inp(ws, r, 'H', None, MONEY); inp(ws, r, 'I')
        inp(ws, r, 'J', None, DATE); inp(ws, r, 'K', None, DATE); inp(ws, r, 'L'); inp(ws, r, 'M', None, DATE); inp(ws, r, 'N')
        nm = f'IF(N(F{r})=0,48,N(F{r}))'
        auto(ws, r, 'P', f'=IF(OR(A{r}="",N(E{r})=0),0,ROUND(N(E{r})*(1-IF(G{r}="",0.05,N(G{r})))/{nm},2))', MONEY)
        auto(ws, r, 'Q', f'=IF(NOT(ISNUMBER(D{r})),"",YEAR(EDATE(D{r},1))*100+MONTH(EDATE(D{r},1)))', INT)
        auto(ws, r, 'R', f'=IF(NOT(ISNUMBER(D{r})),"",YEAR(EDATE(D{r},{nm}))*100+MONTH(EDATE(D{r},{nm})))', INT)
        auto(ws, r, 'S', f'=IF(ISNUMBER(M{r}),YEAR(M{r})*100+MONTH(M{r}),999912)', INT)
        auto(ws, r, 'T', f'=IF(H{r}<>"",N(H{r}),IF(OR(NOT(ISNUMBER(D{r})),D{r}>=开账日期),0,P{r}*MAX(0,MIN({nm},'
                         f'(YEAR(开账日期)-YEAR(D{r}))*12+MONTH(开账日期)-MONTH(D{r})-1))))', MONEY)
        live = f'AND(L{r}<>"处置",L{r}<>"已处置",NOT(ISNUMBER(M{r})))'
        auto(ws, r, 'O', '=' + chain([
            (f'A{r}=""', ''), (f'COUNTIF($A${R0}:$A${CL1},A{r})>1', '车牌重复'),
            (f'{CO_TYPE(f"C{r}")}<>"公司"', '所属公司要选主体里的公司'), (f'NOT(ISNUMBER(D{r}))', '缺购买日期'),
            (f'N(E{r})=0', '缺购置原值'),
            (f'AND({live},ISNUMBER(J{r}),J{r}-TODAY()<=30)', f'=IF(J{r}<TODAY(),"已到期：保险过期了","还有 "&(J{r}-TODAY())&" 天保险到期")'),
            (f'AND({live},ISNUMBER(K{r}),K{r}-TODAY()<=30)', f'=IF(K{r}<TODAY(),"已到期：年检过期了","还有 "&(K{r}-TODAY())&" 天年检到期")')]))
    dv_list(ws, '=L_公司', f'C{R0}:C{CL1}'); dv_list(ws, '=L_贷款', f'I{R0}:I{CL1}')
    dv_list(ws, '在用,出租中,维修中,已处置', f'L{R0}:L{CL1}')
    tip_rules(ws, 'O', R0, CL1)


# ===================================================================== 贷款台账
def _dk(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 贷款台账（车贷等：本金、利息、分期、剩余本金）', 'Q')
    note(ws, '一笔贷款一行。资金流水还款选「还贷款」、项目填贷款号，系统按这里自动拆本金和利息（第几期按开账前已还期数＋已记的还款笔数算；提前还款等特殊的在资金流水「其中利息」手填）。'
             '放款方式：现金到账＝钱进了我们账户（资金流水记「借款收到」、项目填贷款号）；直付卖家＝贷款直接付给车行（不用记借款收到）；期初已有＝开账前就有的贷款（填开账前已还期数）。'
             '本金归还不算费用，利息算财务费用。剩余本金、下次还款日在报表本「租车」。', 'Q', height=60)
    ws.freeze_panes = 'B4'
    widths(ws, {'A': 12, 'B': 7, 'C': 16, 'D': 11, 'E': 12, 'F': 8, 'G': 6, 'H': 11, 'I': 9, 'J': 11, 'K': 9, 'L': 11, 'M': 9, 'N': 18,
                'O': 30, 'P': 11, 'Q': 12})
    heads(ws, 3, 'A', ['贷款号', '所属公司', '贷款机构', '车牌／用途', '本金', '年利率', '期数', '首期还款日', '还款方式',
                       '每期还款额\n(不填自动)', '放款方式', '放款日期', '开账前\n已还期数', '备注', '问题提示', '每期还款额(用)',
                       '开账时剩余本金'], height=42)
    for r in range(R0, DK1 + 1):
        for c in 'ABCD':
            inp(ws, r, c)
        inp(ws, r, 'E', None, MONEY); inp(ws, r, 'F', None, '0.00%'); inp(ws, r, 'G', None, INT); inp(ws, r, 'H', None, DATE)
        inp(ws, r, 'I'); inp(ws, r, 'J', None, MONEY); inp(ws, r, 'K'); inp(ws, r, 'L', None, DATE); inp(ws, r, 'M', None, INT)
        inp(ws, r, 'N')
        meth = f'MATCH(I{r},{arr(LOAN_METHODS)},0)'
        rt = f'N(F{r})/12'
        auto(ws, r, 'P', f'=IF(A{r}="","",IF(N(J{r})<>0,N(J{r}),IFERROR(ROUND(CHOOSE({meth},IF({rt}=0,E{r}/G{r},PMT({rt},G{r},-E{r})),'
                         f'E{r}/G{r}+E{r}*{rt},E{r}*{rt}),2),"")))', MONEY)
        auto(ws, r, 'Q', f'=IF(A{r}="","",IF(N(M{r})=0,N(E{r}),MAX(0,N(E{r})-IFERROR(CHOOSE({meth},IF({rt}=0,E{r}/G{r}*M{r},'
                         f'-CUMPRINC({rt},G{r},E{r},1,M{r},0)),E{r}/G{r}*M{r},IF(M{r}>=G{r},E{r},0)),0))))', MONEY)
        auto(ws, r, 'O', '=' + chain([
            (f'A{r}=""', ''), (f'COUNTIF($A${R0}:$A${DK1},A{r})>1', '贷款号重复'),
            (f'{CO_TYPE(f"B{r}")}<>"公司"', '所属公司要选主体里的公司'), (f'N(E{r})<=0', '缺本金'), (f'N(G{r})<=0', '缺期数'),
            (f'ISNA({meth})', '还款方式用下拉选'), (f'ISNA(MATCH(K{r},{arr(LOAN_MODES)},0))', '放款方式用下拉选'),
            (f'AND(K{r}="期初已有",M{r}="")', '期初已有的贷款要填开账前已还期数'),
            (f'F{r}=""', '注意：年利率没填（当 0 算，没有利息）')]))
    dv_list(ws, '=L_公司', f'B{R0}:B{DK1}'); dv_list(ws, '=L_单位', f'C{R0}:C{DK1}'); dv_list(ws, '=L_项目', f'D{R0}:D{DK1}')
    dv_list(ws, ','.join(LOAN_METHODS), f'I{R0}:I{DK1}'); dv_list(ws, ','.join(LOAN_MODES), f'K{R0}:K{DK1}')
    tip_rules(ws, 'O', R0, DK1)


# ===================================================================== 内部交易
def _nb(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 内部交易（本集团公司之间不收付现金的结算）', 'O')
    note(ws, '公司间服务：A 公司给 B 公司提供服务（例如物业把场地租给汽修、租车把车借给物业用），A 记收入、B 记费用、B 欠 A。'
             '费用分摊：A 公司付的费用有一部分是 B 的（例如共用的水电、工资），A 冲减费用、B 记费用、B 欠 A（B 方类别不填＝跟 A 一样）。'
             '真的有付钱的（汽修替物业付电费），直接在资金流水记：账户选汽修的、所属公司选物业，就自动记往来，不用记这里。往来余额在报表本「往来核对」。', 'O', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 10, 'C': 9, 'D': 9, 'E': 13, 'F': 13, 'G': 11, 'H': 9, 'I': 10, 'J': 24, 'K': 30, 'L': 8, 'M': 12,
                'N': 8, 'O': 8})
    heads(ws, 3, 'A', ['日期', '类型', 'A方\n(提供／垫付)', 'B方\n(接受／承担)', 'A方类别', 'B方类别\n(费用分摊可不填)', '金额', '部门\n(汽修那边)',
                       '项目', '摘要', '问题提示', '年月', 'B方类别(用)', 'A方属性', 'B方属性'], height=42)
    for r in range(R0, NB1 + 1):
        inp(ws, r, 'A', None, DATE)
        for c in 'BCDEF':
            inp(ws, r, c)
        inp(ws, r, 'G', None, MONEY); inp(ws, r, 'H'); inp(ws, r, 'I'); inp(ws, r, 'J')
        auto(ws, r, 'L', f'=IF(ISNUMBER(A{r}),YEAR(A{r})*100+MONTH(A{r}),"")', INT)
        auto(ws, r, 'M', f'=IF(F{r}<>"",F{r},IF(B{r}="费用分摊",E{r},""))')
        auto(ws, r, 'N', f'=IF(E{r}="","",IFERROR(INDEX(类别属性,MATCH(E{r},类别,0))&"","?"))')
        auto(ws, r, 'O', f'=IF(M{r}="","",IFERROR(INDEX(类别属性,MATCH(M{r},类别,0))&"","?"))')
        aa = f'IFERROR(INDEX(类别属性,MATCH(E{r},类别,0)),"")'
        ab = f'IFERROR(INDEX(类别属性,MATCH(M{r},类别,0)),"")'
        auto(ws, r, 'K', '=' + chain([
            (f'AND(A{r}="",B{r}="",N(G{r})=0)', ''), (f'NOT(ISNUMBER(A{r}))', '日期没填或不是日期'),
            (f'ISNA(MATCH(B{r},{arr(NB_KINDS)},0))', '类型用下拉选'),
            (f'OR({CO_TYPE(f"C{r}")}<>"公司",{CO_TYPE(f"D{r}")}<>"公司")', 'A方、B方都要选本集团的公司'),
            (f'C{r}=D{r}', 'A方、B方不能一样'), (f'E{r}=""', '缺A方类别'), (f'ISNA(MATCH(E{r},类别,0))', 'A方类别不在收支类别表'),
            (f'ISNA(MATCH(M{r},类别,0))', '缺B方类别或不在收支类别表'), (f'N(G{r})=0', '缺金额'),
            (f'AND(B{r}="公司间服务",{aa}<>"主营收入",{aa}<>"其他收入")', '公司间服务：A方类别选收入类'),
            (f'OR({ab}="主营收入",{ab}="其他收入")', 'B方类别要选成本费用类'),
            (f'AND(B{r}="费用分摊",OR({aa}="主营收入",{aa}="其他收入"))', '费用分摊：A方类别选它原来记的费用类别')]))
    ws.auto_filter.ref = f'A3:O{NB1}'
    dv_list(ws, ','.join(NB_KINDS), f'B{R0}:B{NB1}'); dv_list(ws, '=L_公司', f'C{R0}:D{NB1}')
    dv_list(ws, '=L_类别', f'E{R0}:F{NB1}'); dv_list(ws, '=L_部门', f'H{R0}:H{NB1}'); dv_list(ws, '=L_项目', f'I{R0}:I{NB1}')
    tip_rules(ws, 'K', R0, NB1)


if __name__ == '__main__':
    import sys
    import time
    t = time.time()
    wb = build_entry()
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False
    wb.save(sys.argv[1])
    print('saved', round(time.time() - t), 's')
