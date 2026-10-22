"""Build A081-1_录入本.xlsx (entry book) for the coal trading + processing group (母公司、子公司、合作人).
One trip log (日报明细: 采购、销售、直发、调拨、内倒、调价), 加工单, 盘点损耗, 资金台帐, 费用登记, 工资表 (个税累计预扣), 合同, 发票, 固定资产,
合作项目; every row carries its company. The report book (A081-2) costs the stock by moving weighted average and builds the reports."""
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from common import *
from layout81 import *
from presets81 import *


def q(sheet):
    return f"'{sheet}'!"


def arr(items):
    return '{' + ','.join(f'"{x}"' if isinstance(x, str) else str(x) for x in items) + '}'


def esc(x):
    """lookup value with Excel wildcards switched off (煤种、单位名称 may contain * ? ~)"""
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


def dv(ws, formula1, sqref, warn=False, prompt=None):
    if not formula1.startswith('='):
        formula1 = '"' + formula1 + '"'
    else:
        formula1 = formula1[1:]
    d = DataValidation(type='list', formula1=formula1, allow_blank=True)
    d.showErrorMessage = True
    if warn:
        d.errorStyle = 'warning'
        d.error = '不在清单里：先到基础资料／往来单位加上，不然报表对不上'
    if prompt:
        d.showInputMessage = True
        d.prompt = prompt
    ws.add_data_validation(d)
    d.add(sqref)
    return d


def setup_list(ws, last_col, freeze, hdr, widths_, height=34):
    ws.freeze_panes = freeze
    heads(ws, 3, 'A', hdr, height=height)
    widths(ws, widths_)


def autos(ws, r0, r1, cols, fmt_map=None):
    """gray auto cells for the formula columns of a list sheet"""
    fmt_map = fmt_map or {}
    for c in cols:
        for r in range(r0, r1 + 1):
            auto(ws, r, c, None, fmt_map.get(c))


def inputs(ws, r0, r1, cols, fmt_map=None):
    fmt_map = fmt_map or {}
    for c in cols:
        for r in range(r0, r1 + 1):
            inp(ws, r, c, None, fmt_map.get(c))


def helpers_hidden(ws, cols, hdr_row=3, titles=None):
    for i, c in enumerate(cols):
        if titles:
            head(ws, hdr_row, c, titles[i], helper=True)
        ws.column_dimensions[c].hidden = True


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC]); _mz(s[MZ]); _wl(s[WL]); _lb(s[LB]); _qc(s[QC]); _rb(s[RB]); _jg(s[JG]); _pd(s[PD]); _zj(s[ZJ]); _fy(s[FY])
    _gz(s[GZ]); _ht(s[HT]); _fp(s[JX], '进项'); _fp(s[XX], '销项'); _gd(s[GD]); _hz(s[HZ])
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
    names['开账序'] = f'{jc}$C${SET["open"]}'
    co1 = CO0 + N_CO - 1
    for k, c in (('公司', 'name'), ('公司全称', 'full'), ('公司往来名', 'party'), ('公司类型', 'kind'), ('公司城建', 'city'),
                 ('公司减半', 'half')):
        names[k] = rng(JC, COc[c], CO0, co1)
    names['默认公司'] = f'{jc}${COc["name"]}${CO0}'
    for k, c in (('账户', 'name'), ('账户公司', 'co_u'), ('账户期初', 'open'), ('账户类型', 'type')):
        names[k] = rng(JC, ACCc[c], ACC0, ACC1)
    for k, c in (('员工', 'name'), ('员工公司', 'co_u'), ('员工岗位', 'post'), ('员工专项附加', 'sad')):
        names[k] = rng(JC, EMPc[c], EMP0, EMP1)
    names['煤种'] = rng(MZ, MZc['name'], R0, MZ1)
    names['煤种参考价'] = rng(MZ, MZc['price'], R0, MZ1)
    for k, c in (('配方产品', 'prod'), ('配方1', 'm1'), ('配方份1', 'p1'), ('配方2', 'm2'), ('配方份2', 'p2'), ('配方3', 'm3'),
                 ('配方份3', 'p3'), ('配方损耗', 'loss')):
        names[k] = rng(MZ, PFc[c], PF0, PF1)
    for k, c in (('往来', 'name'), ('往来类型', 'kind'), ('往来税点', 'pt_u'), ('往来票率', 'fv_u'), ('往来额度', 'credit_u')):
        names[k] = rng(WL, WLc[c], R0, WL1)
    for k, c in (('类别', 'name'), ('类别类型', 'typ_u'), ('类别归属', 'grp_u'), ('类别税种', 'tax')):
        names[k] = rng(LB, LBc[c], R0, LB1)
    names['合作'] = rng(HZ, HZc['name'], R0, HZ1)
    for k in range(N_CO):
        names[f'开账未分配{k + 1}'] = f"{q(QC)}${CL(CI('Z') + k)}${QO_RE}"

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_公司': f'OFFSET({jc}${COc["name"]}${CO0},0,0,MAX(1,COUNTIF({jc}${COc["name"]}${CO0}:${COc["name"]}${co1},"?*")),1)',
                  'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_员工': dyn(JC, EMPc['name'], EMP0, EMP1),
                  'L_煤种': dyn(MZ, MZc['name'], R0, MZ1), 'L_往来': dyn(WL, WLc['name'], R0, WL1), 'L_类别': dyn(LB, LBc['name'], R0, LB1),
                  'L_合作': dyn(HZ, HZc['name'], R0, HZ1)})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 煤炭 · 基础资料（录入本）', 'Z')
    note(ws, '淡黄格手填、灰格自动。开账日期＝开始用这套帐的日子，期初（库存、往来、账户余额）都按这一天填（期初数据表）。'
             '公司：母公司和子公司最多 4 家，每一张录入表的「公司」空着＝第一家（母公司）；「往来单位名称」＝别的公司跟它做生意时用的名字'
             '（往来单位表里同名、类型选内部公司）：卖给它的煤自动记它的入库。税率、小微企业条件按实际改；城建税率市区 7%、县城 5%、其他 1%。'
             '资金账户：每个账户属于哪家公司；员工：工资表按这里的公司、岗位记成本（岗位＝加工的工资进加工成本）。', 'Z', height=78)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 34, 'B': 13, 'C': 7, 'D': 2, 'E': 16, 'F': 24, 'G': 9, 'H': 24, 'I': 12, 'J': 9, 'K': 9, 'L': 9, 'M': 14, 'N': 22,
                'O': 30, 'P': 2, 'Q': 10, 'R': 12, 'S': 8, 'T': 18, 'U': 11, 'V': 11, 'W': 10, 'X': 16, 'Y': 12, 'Z': 28})
    for c, t in (('A', '公司设置'), ('E', '公司（母公司、子公司）'), ('Q', '员工（工资表、个税用）')):
        section(ws, 3, t, c)
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k])
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k in ('vat', 'frt_vat', 'frt_pt', 'edu', 'edu2', 'micro_rate', 'cit'):
            c.number_format = '0.0%'
        elif k == 'stamp':
            c.number_format = '0.000%'
        elif k in ('stamp_buy', 'stamp_sale'):
            c.number_format = '0%'
        elif k == 'open':
            c.number_format = DATE
        elif k in ('micro_inc', 'micro_asset', 'credit', 'iit_base'):
            c.number_format = MONEY
    ws[f'B{SET["name"]}'] = '新疆金兆'
    import datetime as _dt
    ws[f'B{SET["open"]}'] = _dt.date(2026, 1, 1)
    helper(ws, SET['open'], 'C', f'=IF(ISNUMBER(B{SET["open"]}),YEAR(B{SET["open"]})*12+MONTH(B{SET["open"]})-1,2026*12)', INT)
    dv(ws, '是,否', f'B{SET["unbilled"]}')
    # 公司
    heads(ws, 4, 'E', ['简称（每张表选这个）', '全称（发票上的名字）', '类型', '往来单位名称（别的公司跟它做生意用的名字）', '纳税人', '城建税率',
                       '六税两费减半', '从业人数', '资产总额', '备注'], height=44)
    co1 = CO0 + N_CO - 1
    for i in range(N_CO):
        r = CO0 + i
        pre = COMPANIES[i] if i < len(COMPANIES) else (None,) * 10
        for c, v in zip(['name', 'full', 'kind', 'party', 'vat_kind', 'city', 'half', 'emp', 'asset', 'note'], pre):
            cell = inp(ws, r, COc[c], v)
            if c == 'city':
                cell.number_format = '0%'
            elif c == 'asset':
                cell.number_format = MONEY
    dv(ws, ','.join(CO_KINDS), f'G{CO0}:G{co1}')
    dv(ws, '一般纳税人,小规模纳税人', f'I{CO0}:I{co1}')
    dv(ws, '是,否', f'K{CO0}:K{co1}')
    dv(ws, '0.07,0.05,0.01', f'J{CO0}:J{co1}')
    head(ws, 4, 'O', '提示')
    for i in range(N_CO):
        r = CO0 + i
        f = codechain([(wild(f'E{r}'), WILD_MSG),
                       (f'COUNTIF($E${CO0}:$E${co1},E{r})>1', '公司简称重复'),
                       (f'AND(E{r}<>"",H{r}="")', '注意：往来单位名称空着（别的公司卖煤给它时，日报的客户填这个名字才认得出是集团内的）'),
                       (f'AND(H{r}<>"",COUNTIF(往来,H{r})=0)', '注意：往来单位表里还没有这个名字（加一行，类型选内部公司）'),
                       (f'AND(E{r}<>"",F{r}="")', '注意：全称空着（进项、销项发票按全称认是哪家公司）')],
                      empty_if=f'E{r}=""')
        auto(ws, r, 'O', f)
    # 资金账户
    section(ws, ACC0 - 2, '资金账户（所有银行、现金、微信、承兑、个人代付）', 'E')
    heads(ws, ACC0 - 1, 'E', ['账户名称', '所属公司', '类型', '开账余额', '账号', '备注', '现在余额', '公司(用)', '提示'])
    for i in range(ACC1 - ACC0 + 1):
        r = ACC0 + i
        pre = ACCOUNTS[i] if i < len(ACCOUNTS) else (None,) * 6
        for c, v in zip(['name', 'co', 'type', 'open', 'no', 'note'], pre):
            inp(ws, r, ACCc[c], v, MONEY if c == 'open' else None)
        zj = lambda k: f"{q(ZJ)}${ZJc[k]}${R0}:${ZJc[k]}${ZJ1}"
        auto(ws, r, ACCc['bal'],
             f'=IF(E{r}="","",N(H{r})+SUMIFS({zj("inc")},{zj("acct_i")},{i + 1})-SUMIFS({zj("out")},{zj("acct_i")},{i + 1})'
             f'+SUMIFS({zj("out")},{zj("peer_i")},{i + 1},{zj("type")},"内部转账")'
             f'-SUMIFS({zj("inc")},{zj("peer_i")},{i + 1},{zj("type")},"内部转账"))', MONEY)
        auto(ws, r, ACCc['co_u'], f'=IF(E{r}="","",IF(F{r}="",默认公司,F{r}))')
        auto(ws, r, ACCc['tip'], codechain(
            [(wild(f'E{r}'), WILD_MSG), (f'COUNTIF($E${ACC0}:$E${ACC1},E{r})>1', '账户名称重复'),
             (f'COUNTIF(公司,L{r})=0', '所属公司不在上面的公司表'), (f'G{r}=""', '类型没选')], empty_if=f'E{r}=""'))
    dv(ws, '=L_公司', f'F{ACC0}:F{ACC1}')
    dv(ws, ','.join(ACC_TYPES), f'G{ACC0}:G{ACC1}')
    tip_rules(ws, 'M', ACC0, ACC1)
    tip_rules(ws, 'O', CO0, co1)
    # 员工
    heads(ws, 4, 'Q', ['姓名', '公司', '岗位类型', '身份证号', '入职日期', '离职日期', '每月专项附加扣除', '备注', '公司(用)', '提示'], height=44)
    for i in range(EMP1 - EMP0 + 1):
        r = EMP0 + i
        pre = EMPLOYEES[i] if i < len(EMPLOYEES) else (None,) * 8
        for c, v in zip(['name', 'co', 'post', 'idno', 'start', 'end', 'sad', 'note'], pre):
            inp(ws, r, EMPc[c], v, DATE if c in ('start', 'end') else (MONEY if c == 'sad' else None))
        auto(ws, r, EMPc['co_u'], f'=IF(Q{r}="","",IF(R{r}="",默认公司,R{r}))')
        auto(ws, r, EMPc['tip'], codechain(
            [(f'COUNTIF($Q${EMP0}:$Q${EMP1},Q{r})>1', '姓名重复（同名的加个区分，例如 张三（司机））'),
             (f'COUNTIF(公司,Y{r})=0', '公司不在公司表'), (f'COUNTIF({arr(POSTS)},S{r})=0', '岗位类型没选（加工／管理／销售）')],
            empty_if=f'Q{r}=""'))
    dv(ws, '=L_公司', f'R{EMP0}:R{EMP1}')
    dv(ws, ','.join(POSTS), f'S{EMP0}:S{EMP1}')
    tip_rules(ws, 'Z', EMP0, EMP1)


# ===================================================================== 煤种配方
def _mz(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '煤种（商品档案）和配方（配比）', 'W')
    note(ws, '左边：每个煤种一行，日报、加工单、盘点都从这里选；大卡、灰分、水分、硫分照化验单填（看板和报表会显示）。参考单价：库存是 0 '
             '还在出库（负库存）时用来估成本，可以不填。右边配方：配煤产品由哪几种煤按什么比例配（份数，例如原煤 1 份、沫煤 5 份），'
             '加工单的投料没填时按配方自动算投料；损耗率＝加工时损失的比例（投料＝产出÷(1-损耗率)）。配比还不知道的先不填，'
             '每月盘点后到报表本【加工成本】看「实际配比」再回来改。', 'W', height=64)
    setup_list(ws, 'W', 'B4', ['煤种名称', '类别', '发热量（大卡）', '灰分 %', '水分 %', '硫分 %', '挥发分 %', '粒度', '参考单价（元/吨）',
                               '备注', '提示'],
               {'A': 22, 'B': 9, 'C': 9, 'D': 7, 'E': 7, 'F': 7, 'G': 8, 'H': 9, 'I': 10, 'J': 26, 'K': 28, 'L': 2, 'M': 20, 'N': 16, 'O': 6,
                'P': 16, 'Q': 6, 'R': 16, 'S': 6, 'T': 8, 'U': 10, 'V': 18, 'W': 26})
    for i in range(MZ1 - R0 + 1):
        r = R0 + i
        pre = COALS[i] if i < len(COALS) else (None,) * 10
        for c, v in zip(['name', 'kind', 'kcal', 'ash', 'water', 'sulfur', 'vol', 'size', 'price', 'note'], pre):
            inp(ws, r, MZc[c], v, MONEY if c == 'price' else None)
        auto(ws, r, 'K', codechain([(wild(f'A{r}'), WILD_MSG), (f'COUNTIF($A${R0}:$A${MZ1},{esc(f"A{r}")})>1', '煤种名称重复'),
                                    (f'COUNTIF({arr(COAL_KINDS)},B{r})=0', '注意：类别没选')], empty_if=f'A{r}=""'))
    dv(ws, ','.join(COAL_KINDS), f'B{R0}:B{MZ1}')
    tip_rules(ws, 'K', R0, MZ1)
    heads(ws, 3, 'M', ['配煤产品', '原料 1', '份数', '原料 2', '份数', '原料 3', '份数', '损耗率', '加工费（元/吨，参考）', '备注', '提示'], height=34)
    for i in range(PF1 - PF0 + 1):
        r = PF0 + i
        pre = RECIPES[i] if i < len(RECIPES) else (None,) * 10
        for c, v in zip(['prod', 'm1', 'p1', 'm2', 'p2', 'm3', 'p3', 'loss', 'fee', 'note'], pre):
            inp(ws, r, PFc[c], v, '0.0%' if c == 'loss' else (MONEY if c == 'fee' else None))
        ok = lambda x: f'OR({x}="",COUNTIF(煤种,{esc(x)})>0)'
        auto(ws, r, 'W', codechain(
            [(f'COUNTIF(煤种,{esc(f"M{r}")})=0', '配煤产品不在左边的煤种表'),
             (f'NOT(AND({ok(f"N{r}")},{ok(f"P{r}")},{ok(f"R{r}")}))', '原料不在煤种表'),
             (f'N(O{r})+N(Q{r})+N(S{r})<=0', '份数没填'),
             (f'OR(N{r}=M{r},P{r}=M{r},R{r}=M{r})', '原料不能是产品自己'),
             (f'COUNTIF($M${PF0}:$M${PF1},{esc(f"M{r}")})>1', '同一个产品有两个配方（只用第一个）'),
             (f'OR(N(T{r})<0,N(T{r})>=1)', '损耗率要在 0～100% 之间')], empty_if=f'M{r}=""'))
    for c in ('M', 'N', 'P', 'R'):
        dv(ws, '=L_煤种', f'{c}{PF0}:{c}{PF1}')
    tip_rules(ws, 'W', PF0, PF1)


# ===================================================================== 往来单位
def _wl(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '往来单位（客户、供应商、承运商、合作人、集团内的公司）', 'P')
    note(ws, '一个单位一行，用全称（跟合同、发票上的名字一样）。类型：内部公司＝集团里的公司（名字要跟基础资料公司表的「往来单位名称」一样），'
             '卖给它的煤自动记它的入库、它欠的货款；承运商：网络货运平台填税点（运费÷(1-税点)＝价税合计）和运费发票税率（一般 9%），'
             '直接付给司机的填 0；客户的信用额度空着＝基础资料的默认额度（应收超过就报警）。', 'P', height=58)
    setup_list(ws, 'P', 'B4', ['单位名称（全称）', '类型', '简称', '税号', '开户行及账号', '联系人', '电话', '信用额度', '运费税点', '运费发票税率',
                               '备注', '提示', '内部公司序', '税点(用)', '票率(用)', '额度(用)'],
               {'A': 32, 'B': 9, 'C': 10, 'D': 20, 'E': 22, 'F': 8, 'G': 13, 'H': 13, 'I': 8, 'J': 9, 'K': 30, 'L': 30, 'M': 6, 'N': 7, 'O': 7,
                'P': 12})
    for i in range(WL1 - R0 + 1):
        r = R0 + i
        pre = PARTIES[i] if i < len(PARTIES) else (None,) * 4
        name, kind, short, nt = pre
        inp(ws, r, 'A', name)
        inp(ws, r, 'B', kind)
        inp(ws, r, 'C', short or None)
        for c in ('D', 'E', 'F', 'G'):
            inp(ws, r, c)
        inp(ws, r, 'H', None, MONEY)
        pt, fv = PARTY_PT.get(name, (None, None)) if name else (None, None)
        inp(ws, r, 'I', pt, '0.0%')
        inp(ws, r, 'J', fv, '0%')
        inp(ws, r, 'K', nt or None)
        auto(ws, r, 'M', f'=IF(A{r}="",0,IFERROR(MATCH({esc(f"A{r}")},公司往来名,0),0))', INT)
        auto(ws, r, 'N', f'=IF(B{r}<>"承运商",0,IF(ISNUMBER(I{r}),I{r},设_frt_pt))', '0.0%')
        auto(ws, r, 'O', f'=IF(B{r}<>"承运商",0,IF(ISNUMBER(J{r}),J{r},设_frt_vat))', '0%')
        auto(ws, r, 'P', f'=IF(B{r}<>"客户",0,IF(ISNUMBER(H{r}),H{r},设_credit))', MONEY)
        auto(ws, r, 'L', codechain(
            [(wild(f'A{r}'), WILD_MSG), (f'COUNTIF($A${R0}:$A${WL1},{esc(f"A{r}")})>1', '单位名称重复'),
             (f'COUNTIF({arr(WL_KINDS)},B{r})=0', '类型没选'),
             (f'AND(B{r}="内部公司",M{r}=0)', '内部公司的名字要跟基础资料公司表的「往来单位名称」一样'),
             (f'AND(B{r}<>"内部公司",M{r}>0)', '注意：这是集团内的公司，类型应该选内部公司'),
             (f'A{r}<>TRIM(A{r})', '注意：名字前后有空格（跟日报里的名字会对不上）')], empty_if=f'A{r}=""'))
    dv(ws, ','.join(WL_KINDS), f'B{R0}:B{WL1}')
    tip_rules(ws, 'L', R0, WL1)
    for c in ('M', 'N', 'O', 'P'):
        ws.column_dimensions[c].hidden = True


# ===================================================================== 收支类别
def _lb(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '收支类别（资金台帐、费用登记选这个；类型决定怎么记）', 'H')
    note(ws, '类型：收款＝收客户的货款（冲应收）；付款＝付供应商煤款、运费（冲应付，先付的是预付）；费用、收入按「利润表归属」进利润表；'
             '进货费用＝装卸车、倒短、化验这些，按当月采购吨数分摊进煤的成本；加工费用＝加工的人工、耗材、电费、铲车，按当月加工产出吨数分摊进加工后的煤；'
             '税费（选税种）冲应交税费；发工资冲工资表的实发；往来＝押金、借支、往来款（其他应收应付）；借入、还款＝借款；合作人投入、合作人退回＝合作人的钱；'
             '内部转账＝自己账户之间（两家公司的账户互转自动记两家的往来）。', 'H', height=78)
    setup_list(ws, 'H', 'B4', ['类别名称', '类型', '利润表归属（费用、收入）', '税种（税费）', '备注', '提示', '类型(用)', '归属(用)'],
               {'A': 18, 'B': 11, 'C': 16, 'D': 12, 'E': 52, 'F': 32, 'G': 8, 'H': 8})
    for i in range(LB1 - R0 + 1):
        r = R0 + i
        pre = CATEGORIES[i] if i < len(CATEGORIES) else (None,) * 5
        for c, v in zip(['name', 'type', 'grp', 'tax', 'note'], pre):
            inp(ws, r, LBc[c], v)
        auto(ws, r, 'G', f'=IF(COUNTIF({arr(LB_TYPES)},B{r})>0,B{r},"")')
        auto(ws, r, 'H', f'=IF(B{r}="费用",IF(COUNTIF({arr(EXP_GROUPS)},C{r})>0,C{r},"管理费用"),IF(B{r}="收入",'
                         f'IF(COUNTIF({arr(INC_GROUPS)},C{r})>0,C{r},"营业外收入"),""))')
        auto(ws, r, 'F', codechain(
            [(wild(f'A{r}'), WILD_MSG), (f'COUNTIF($A${R0}:$A${LB1},{esc(f"A{r}")})>1', '类别名称重复'), (f'G{r}=""', '类型没选'),
             (f'AND(B{r}="费用",COUNTIF({arr(EXP_GROUPS)},C{r})=0)', '注意：利润表归属没选，先算管理费用'),
             (f'AND(B{r}="收入",COUNTIF({arr(INC_GROUPS)},C{r})=0)', '注意：利润表归属没选，先算营业外收入'),
             (f'AND(B{r}="税费",COUNTIF({arr(TAX_KINDS)},D{r})=0)', '税种没选')], empty_if=f'A{r}=""'))
    dv(ws, ','.join(LB_TYPES), f'B{R0}:B{LB1}')
    dv(ws, ','.join(EXP_GROUPS + INC_GROUPS), f'C{R0}:C{LB1}')
    dv(ws, ','.join(TAX_KINDS), f'D{R0}:D{LB1}')
    tip_rules(ws, 'F', R0, LB1)
    for c in ('G', 'H'):
        ws.column_dimensions[c].hidden = True


# ===================================================================== 期初数据
def _qc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '期初数据（开账那天的库存、往来、其他余额；可以从 Excel 直接贴）', 'AD')
    note(ws, '左：期初库存（每家公司每个煤种一行：吨数、金额；单价自动）。中：期初往来（每家公司跟每个单位的余额：应收／预付＝对方欠我们，'
             '应付／预收＝我们欠对方；押金、借支这些放其他应收／其他应付）。右：其他期初余额（按公司），开账未分配利润自动倒算'
             '（账户余额＋库存＋往来＋固定资产－负债－实收资本）。银行、现金的期初余额填在基础资料的资金账户，固定资产在固定资产表。', 'AD', height=62)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 12, 'B': 20, 'C': 11, 'D': 14, 'E': 18, 'F': 10, 'G': 9, 'H': 26, 'I': 4, 'J': 4, 'K': 2,
                'L': 12, 'M': 28, 'N': 13, 'O': 13, 'P': 13, 'Q': 13, 'R': 18, 'S': 9, 'T': 26, 'U': 4, 'V': 4, 'W': 2,
                'X': 22, 'Y': 5, 'Z': 13, 'AA': 13, 'AB': 13, 'AC': 13, 'AD': 18})
    heads(ws, 3, 'A', ['公司', '煤种', '数量（吨）', '金额（不含税）', '备注', '单价', '公司(用)', '提示', '公司序', '煤种序'], height=34)
    for i in range(QK1 - R0 + 1):
        r = R0 + i
        for c in ('A', 'B', 'E'):
            inp(ws, r, c)
        inp(ws, r, 'C', None, QTY)
        inp(ws, r, 'D', None, MONEY)
        auto(ws, r, 'F', f'=IF(N(C{r})=0,"",D{r}/C{r})', MONEY)
        auto(ws, r, 'G', f'=IF(B{r}="","",IF(A{r}="",默认公司,A{r}))')
        helper(ws, r, 'I', f'=IF(B{r}="",0,IFERROR(MATCH(G{r},公司,0),0))', INT)
        helper(ws, r, 'J', '=' + idx(f'B{r}', '煤种'), INT)
        auto(ws, r, 'H', codechain([(f'I{r}=0', '公司不在公司表'), (f'J{r}=0', '煤种不在煤种表'),
                                    (f'COUNTIFS($I${R0}:$I${QK1},I{r},$J${R0}:$J${QK1},J{r})>1', '同一家公司同一个煤种填了两行（会加在一起）'),
                                    (f'AND(N(C{r})>0,N(D{r})=0)', '注意：有吨数没金额（成本按 0 算）')], empty_if=f'B{r}=""'))
    dv(ws, '=L_公司', f'A{R0}:A{QK1}')
    dv(ws, '=L_煤种', f'B{R0}:B{QK1}')
    tip_rules(ws, 'H', R0, QK1)
    helpers_hidden(ws, ['I', 'J'])
    heads(ws, 3, 'L', ['公司', '往来单位', '应收／预付（对方欠我们）', '应付／预收（我们欠对方）', '其他应收（押金、借支）', '其他应付', '备注',
                       '公司(用)', '提示', '公司序', '单位序'], height=44)
    for i in range(QW1 - R0 + 1):
        r = R0 + i
        for c in ('L', 'M', 'R'):
            inp(ws, r, c)
        for c in ('N', 'O', 'P', 'Q'):
            inp(ws, r, c, None, MONEY)
        auto(ws, r, 'S', f'=IF(M{r}="","",IF(L{r}="",默认公司,L{r}))')
        helper(ws, r, 'U', f'=IF(M{r}="",0,IFERROR(MATCH(S{r},公司,0),0))', INT)
        helper(ws, r, 'V', '=' + idx(f'M{r}', '往来'), INT)
        auto(ws, r, 'T', codechain([(f'U{r}=0', '公司不在公司表'), (f'V{r}=0', '单位不在往来单位表'),
                                    (f'COUNTIFS($U${R0}:$U${QW1},U{r},$V${R0}:$V${QW1},V{r})>1', '注意：同一家公司同一个单位有两行（会加在一起）')],
                                   empty_if=f'M{r}=""'))
    dv(ws, '=L_公司', f'L{R0}:L{QW1}')
    dv(ws, '=L_往来', f'M{R0}:M{QW1}', warn=True)
    tip_rules(ws, 'T', R0, QW1)
    helpers_hidden(ws, ['U', 'V'])
    heads(ws, 3, 'X', ['项目', '方向'] + [f'=IF(INDEX(公司,{k + 1})="","公司 {k + 1}",INDEX(公司,{k + 1}))' for k in range(N_CO)] + ['备注'],
          height=34)
    for i, (item, side) in enumerate(QC_ITEMS):
        r = QO0 + i
        plain(ws, r, 'X', item)
        plain(ws, r, 'Y', side)
        for k in range(N_CO):
            inp(ws, r, CL(CI('Z') + k), None, MONEY)
        inp(ws, r, 'AD')
    plain(ws, QO_RE, 'X', '开账未分配利润（自动倒算）').font = F_TOTAL
    gd, jc = q(GD), q(JC)
    g = lambda k: f'{gd}${GDc[k]}${R0}:${GDc[k]}${GD1}'
    for k in range(N_CO):
        col_ = CL(CI('Z') + k)
        co_ = f'INDEX(公司,{k + 1})'
        liab = '-'.join(f'N({col_}{QO0 + i})' for i in range(len(QC_ITEMS)))
        total(ws, QO_RE, col_,
              f'=IF({co_}="",0,SUMIFS(账户期初,账户公司,{co_})+SUMIFS($D${R0}:$D${QK1},$G${R0}:$G${QK1},{co_})'
              f'+SUMIFS($N${R0}:$N${QW1},$S${R0}:$S${QW1},{co_})-SUMIFS($O${R0}:$O${QW1},$S${R0}:$S${QW1},{co_})'
              f'+SUMIFS($P${R0}:$P${QW1},$S${R0}:$S${QW1},{co_})-SUMIFS($Q${R0}:$Q${QW1},$S${R0}:$S${QW1},{co_})'
              f'+SUMIFS({g("cost")},{g("co_u")},{co_},{g("acq")},"<"&开账序,{g("ok")},1)'
              f'-SUMIFS({g("base")},{g("co_u")},{co_},{g("acq")},"<"&开账序,{g("ok")},1)-{liab})', MONEY)
    plain(ws, QO_RE + 1, 'X', '（报表本的资产负债表开账那天的未分配利润就是这一行：账户、库存、往来、固定资产减负债、实收资本）', wrap=True).font = F_HELPER
    ws.row_dimensions[QO_RE + 1].height = 40


# ===================================================================== 日报明细
def _rb(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    c = RBc
    last = c['tip']
    title(ws, '日报明细（一车一行：采购、销售、直发、调拨、内倒、调价）', last)
    note(ws, '业务类型：采购＝买煤进自己的煤场（入库）；销售＝从煤场卖出去（出库，成本按移动加权平均自动算）；直发＝同一车从矿上买、直接送给客户'
             '（一行同时填供应商和客户，不进库存，这一车的进价＋运费就是成本，不用再记两行）；调拨＝集团内两家公司之间按成本倒库（客户栏填收货公司）；'
             '内倒＝同一家公司煤场之间倒运，只记倒短运费（加到这个煤种的库存成本）；采购调价、销售调价＝化验、结算后补的差价（调价金额，多收／多付为正）。'
             '卖给集团内的公司（客户是内部公司），自动记它的入库和应付。重量：毛重、皮重填了，净重可以空着；结算数量空着＝采购按原发净重、销售按到场净重。'
             '运费：填了运费单价才算，亏吨超过允许亏吨的按煤价扣司机运费（合同扣法不一样的，直接填亏吨扣款）；网络货运平台按税点算价税合计。装卸车费、倒短费这些按月在资金台帐（或费用登记）'
             '记「进货费用」，自动按吨数分摊进煤的成本。灰格自动，最右边提示红字要改。', last, height=92)
    setup_list(ws, last, 'F4', [h for k, h in RB_COLS if k not in RB_HIDDEN], {}, height=58)
    w = {'A': 11, 'B': 13, 'C': 8, 'D': 10, 'E': 14, 'F': 20, 'G': 20, 'H': 11, 'I': 11, 'J': 10, 'K': 11, 'L': 11}
    for k in ('g1', 't1', 'n1', 'g2', 't2', 'n2'):
        w[c[k]] = 8
    w.update({c['bq']: 10, c['bp']: 8, c['btax']: 7, c['sq']: 10, c['sp']: 8, c['stax']: 7, c['adj']: 11, c['car']: 16, c['driver']: 8,
              c['fp']: 7, c['fq']: 9, c['fbonus']: 7, c['finfo']: 7, c['fload']: 7, c['fother']: 8, c['fdin']: 8, c['fround']: 6,
              c['proj']: 12, c['att']: 16, c['note']: 16, c['co_u']: 10, c['ym']: 7, c['tip']: 40, c['to_co']: 10})
    for k in ('bq_u', 'b_net', 'b_tax', 'b_gross', 'sq_u', 's_net', 's_tax', 's_gross', 'fq_u', 'short', 'fded', 'f_drv', 'f_gross',
              'f_vat', 'f_cost', 'in_q', 'out_q'):
        w[c[k]] = 11
    widths(ws, w)
    for k, h in RB_COLS:
        if k in RB_HIDDEN:
            head(ws, 3, c[k], h, helper=True)
    money_in = {c[k]: MONEY for k in ('bp', 'sp', 'adj', 'fp', 'fbonus', 'finfo', 'fload', 'fother', 'fdin')}
    qty_in = {c[k]: QTY for k in ('g1', 't1', 'n1', 'g2', 't2', 'n2', 'bq', 'sq', 'fq')}
    fmt = dict(money_in, **qty_in, **{c['date']: DATE})
    inputs(ws, R0, RB1, [c[k] for k in RB_INPUT], fmt)
    for r in range(R0, RB1 + 1):
        x = lambda k: f'{c[k]}{r}'
        t = x('type')
        is_b = f'OR({t}="采购",{t}="直发")'
        is_s = f'OR({t}="销售",{t}="直发")'
        f = {}
        f['ok'] = f'=IF(AND(ISNUMBER({x("date")}),COUNTIF({arr(RB_TYPES)},{t})>0),1,0)'
        f['co_u'] = f'=IF({t}="","",IF({x("co")}="",默认公司,{x("co")}))'
        f['co_i'] = f'=IF({t}="",0,IFERROR(MATCH({x("co_u")},公司,0),0))'
        f['ym'] = '=' + ymf(x('date'))
        f['coal_i'] = '=' + idx(x('coal'), '煤种')
        f['sup_i'] = '=' + idx(x('sup'), '往来')
        f['cus_i'] = '=' + idx(x('cus'), '往来')
        f['car_i'] = '=' + idx(x('car'), '往来')
        f['proj_i'] = '=' + idx(x('proj'), '合作')
        f['n1_u'] = f'=IF(ISNUMBER({x("n1")}),{x("n1")},IF(AND(ISNUMBER({x("g1")}),ISNUMBER({x("t1")})),ROUND({x("g1")}-{x("t1")},3),0))'
        f['n2_u'] = f'=IF(ISNUMBER({x("n2")}),{x("n2")},IF(AND(ISNUMBER({x("g2")}),ISNUMBER({x("t2")})),ROUND({x("g2")}-{x("t2")},3),0))'
        f['to_i'] = (f'=IF({t}="调拨",IFERROR(MATCH({x("cus")},公司,0),0),IF(OR({is_s},{t}="销售调价"),IF({x("cus")}="",0,'
                     f'IFERROR(MATCH({esc(x("cus"))},公司往来名,0),0)),0))')
        f['to_co'] = f'=IF({x("to_i")}>0,INDEX(公司,{x("to_i")}),"")'
        f['bq_u'] = f'=IF({is_b},IF(ISNUMBER({x("bq")}),{x("bq")},{x("n1_u")}),0)'
        f['b_gross'] = f'=IF({is_b},ROUND({x("bq_u")}*N({x("bp")}),2),IF({t}="采购调价",N({x("adj")}),0))'
        f['b_net'] = f'=IF({x("btax")}="不含税",{x("b_gross")},ROUND({x("b_gross")}/(1+设_vat),2))'
        f['b_tax'] = f'={x("b_gross")}-{x("b_net")}'
        f['sq_u'] = f'=IF({is_s},IF(ISNUMBER({x("sq")}),{x("sq")},IF({x("n2_u")}>0,{x("n2_u")},{x("n1_u")})),0)'
        f['s_gross'] = f'=IF({is_s},ROUND({x("sq_u")}*N({x("sp")}),2),IF({t}="销售调价",N({x("adj")}),0))'
        f['s_net'] = f'=IF({x("stax")}="不含税",{x("s_gross")},ROUND({x("s_gross")}/(1+设_vat),2))'
        f['s_tax'] = f'={x("s_gross")}-{x("s_net")}'
        n1, n2 = x('n1_u'), x('n2_u')
        f['fq_u'] = (f'=IF(N({x("fp")})=0,0,IF(ISNUMBER({x("fq")}),{x("fq")},IF(AND({n1}>0,{n2}>0),MIN({n1},{n2}),MAX({n1},{n2}))))')
        f['short'] = f'=IF(AND({n1}>0,{n2}>0),ROUND({n1}-{n2},3),0)'
        f['fded'] = (f'=IF(ISNUMBER({x("fdin")}),{x("fdin")},IF(AND(N({x("fp")})>0,{x("short")}>设_loss),'
                     f'ROUND(({x("short")}-设_loss)*IF(N({x("bp")})>0,{x("bp")},N({x("sp")})),2),0))')
        base = (f'ROUND({x("fp")}*{x("fq_u")},2)+N({x("fbonus")})-N({x("finfo")})-N({x("fload")})+N({x("fother")})-{x("fded")}')
        f['f_drv'] = (f'=IF(N({x("fp")})=0,0,IF({x("fround")}="是",TRUNC(ROUND({base},2),-1),IF({x("fround")}="元",TRUNC(ROUND({base},2),0),'
                      f'ROUND({base},2))))')
        pt = f'IF({x("car_i")}>0,INDEX(往来税点,{x("car_i")}),0)'
        fv = f'IF({x("car_i")}>0,INDEX(往来票率,{x("car_i")}),0)'
        f['f_gross'] = f'=IF({x("f_drv")}=0,0,ROUND({x("f_drv")}/(1-{pt}),2))'
        f['f_vat'] = f'=IF({x("f_gross")}=0,0,ROUND({x("f_gross")}/(1+{fv})*{fv},2))'
        f['f_cost'] = f'={x("f_gross")}-{x("f_vat")}'
        f['in_q'] = f'=IF({t}="采购",IF({n2}>0,{n2},{x("bq_u")}),0)'
        f['out_q'] = f'=IF({t}="销售",IF({n1}>0,{n1},{x("sq_u")}),IF({t}="调拨",IF({n1}>0,{n1},{n2}),0))'
        f['in2_q'] = (f'=IF({x("to_i")}=0,0,IF({t}="调拨",IF({n2}>0,{n2},{n1}),IF({is_s},IF({n2}>0,{n2},{x("sq_u")}),0)))')
        f['dup'] = (f'=IF({x("no")}="",0,IF(COUNTIF(${c["no"]}${R0}:${c["no"]}${RB1},{x("no")})>1,1,0))')
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({x("date")}))', '日期要填（年-月-日）'),
            (f'COUNTIF({arr(RB_TYPES)},{t})=0', '业务类型要选：采购／销售／直发／调拨／内倒／采购调价／销售调价'),
            (f'{x("co_i")}=0', '公司不在基础资料的公司表'),
            (f'AND({x("coal")}="",{t}<>"采购调价",{t}<>"销售调价")', '煤种要选'),
            (f'AND({x("coal")}<>"",{x("coal_i")}=0)', '煤种不在煤种表（先到煤种配方加上）'),
            (f'AND(OR({is_b},{t}="采购调价"),{x("sup")}="")', '供应商要填'),
            (f'AND({x("sup")}<>"",{x("sup_i")}=0)', '供应商不在往来单位表（先加上）'),
            (f'AND(OR({is_s},{t}="销售调价"),{x("cus")}="")', '客户要填'),
            (f'AND({t}<>"调拨",{x("cus")}<>"",{x("cus_i")}=0)', '客户不在往来单位表（先加上）'),
            (f'AND({t}="调拨",{x("to_i")}=0)', '调拨的客户栏要填收货公司（基础资料公司表的简称）'),
            (f'AND({t}="调拨",{x("to_i")}={x("co_i")},{x("to_i")}>0)', '调拨的收货公司跟发货公司是同一家（同一家公司煤场之间倒运记内倒）'),
            (f'AND({x("to_i")}>0,{x("to_i")}={x("co_i")},{t}<>"调拨")', '客户是自己公司（不能卖给自己）'),
            (f'AND({is_b},{x("bq_u")}<=0)', '采购数量是 0（原发净重或采购结算数量要填）'),
            (f'AND({is_b},NOT(ISNUMBER({x("bp")})))', '采购单价要填'),
            (f'AND({is_s},{x("sq_u")}<=0)', '销售数量是 0（到场净重或销售结算数量要填）'),
            (f'AND({is_s},NOT(ISNUMBER({x("sp")})))', '销售单价要填'),
            (f'AND({t}="调拨",{x("out_q")}<=0)', '调拨数量是 0（原发净重要填）'),
            (f'AND({t}="内倒",N({x("fp")})=0)', '内倒只记倒短运费：运费单价要填'),
            (f'AND(OR({t}="采购调价",{t}="销售调价"),N({x("adj")})=0)', '调价金额要填'),
            (f'AND({x("btax")}<>"",COUNTIF({arr(TAX_FLAGS)},{x("btax")})=0)', '采购含税只能填 含税 或 不含税'),
            (f'AND({x("stax")}<>"",COUNTIF({arr(TAX_FLAGS)},{x("stax")})=0)', '销售含税只能填 含税 或 不含税'),
            (f'AND(N({x("fp")})>0,{x("car")}="")', '有运费：承运商要填（网络货运平台或个人司机）'),
            (f'AND({x("car")}<>"",{x("car_i")}=0)', '承运商不在往来单位表'),
            (f'AND({x("proj")}<>"",{x("proj_i")}=0)', '合作项目不在合作项目表'),
            (f'AND({x("fround")}<>"",{x("fround")}<>"是",{x("fround")}<>"元",{x("fround")}<>"否")', '抹零只能填 是、元 或 否'),
            (f'AND(ISNUMBER({x("n1")}),ISNUMBER({x("g1")}),ISNUMBER({x("t1")}),ABS({x("g1")}-{x("t1")}-{x("n1")})>0.005)',
             '注意：原发净重跟毛重－皮重对不上'),
            (f'AND(ISNUMBER({x("n2")}),ISNUMBER({x("g2")}),ISNUMBER({x("t2")}),ABS({x("g2")}-{x("t2")}-{x("n2")})>0.005)',
             '注意：到场净重跟毛重－皮重对不上'),
            (f'{x("dup")}=1', '注意：单号重复'),
            (f'AND({x("fded")}>0,NOT(ISNUMBER({x("fdin")})))', '注意：亏吨超过允许亏吨，已按煤价扣司机运费'),
            (f'AND({x("to_i")}>0,{t}<>"调拨")', '（卖给集团内的公司：同时记它的入库和应付）'),
        ], empty_if=f'AND({t}="",{x("date")}="")')
        for k, v in f.items():
            if k in RB_HIDDEN:
                helper(ws, r, c[k], v, QTY if k in ('n1_u', 'n2_u', 'in2_q') else INT)
            else:
                fm = INT if k == 'ym' else (QTY if k in ('bq_u', 'sq_u', 'fq_u', 'short', 'in_q', 'out_q') else MONEY)
                if k in ('co_u', 'to_co', 'tip'):
                    fm = None
                auto(ws, r, c[k], v, fm)
    dv(ws, ','.join(RB_TYPES), f'C{R0}:C{RB1}')
    dv(ws, '=L_公司', f'D{R0}:D{RB1}')
    dv(ws, '=L_煤种', f'E{R0}:E{RB1}')
    dv(ws, '=L_往来', f'F{R0}:G{RB1}', warn=True)
    dv(ws, '=L_往来', f'{c["car"]}{R0}:{c["car"]}{RB1}', warn=True)
    dv(ws, '含税,不含税', f'{c["btax"]}{R0}:{c["btax"]}{RB1}')
    dv(ws, '含税,不含税', f'{c["stax"]}{R0}:{c["stax"]}{RB1}')
    dv(ws, '是,元,否', f'{c["fround"]}{R0}:{c["fround"]}{RB1}')
    dv(ws, '=L_合作', f'{c["proj"]}{R0}:{c["proj"]}{RB1}')
    tip_rules(ws, c['tip'], R0, RB1)
    for k in RB_HIDDEN:
        ws.column_dimensions[c[k]].hidden = True
    ws.auto_filter.ref = f'A3:{c["tip"]}{RB1}'


# ===================================================================== 加工单
def _jg(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    c = JGc
    title(ws, '加工单（破碎、筛分、配煤、烘干：投了什么煤、出了什么煤）', c['tip'])
    note(ws, '一次加工一行（可以一天一行、也可以一批一行）：产出填加工后的煤种和吨数（筛分出两种的填产出 2）；投料填用掉的原煤和吨数，'
             '投料空着＝按煤种配方表的配方自动算。成本：投料按当时的移动加权平均价出库，加上当月的加工费用（资金台帐、费用登记里类型＝加工费用的，'
             '工资表岗位＝加工的工资，用途＝加工的设备折旧），按当月这家公司所有加工单的产出吨数分摊，就是加工后的煤的成本。两种产出按吨数分成本；'
             '产出 2 比较值钱的填分摊系数（例如块煤 1.5＝每吨分到的成本是产出 1 的 1.5 倍）。投料比产出多的差额＝加工损耗（算在产出的成本里）。', c['tip'],
         height=78)
    hdr = ['日期', '加工单号', '公司', '加工类型', '产出 1 煤种', '产出 1 吨数', '产出 2 煤种', '产出 2 吨数', '投料 1 煤种', '投料 1 吨数',
           '投料 2 煤种', '投料 2 吨数', '投料 3 煤种', '投料 3 吨数', '产出 2 分摊系数（空＝1）', '合作项目', '备注',
           '公司(用)', '年月', '投料来源', '投料1(用)', '吨数1(用)', '投料2(用)', '吨数2(用)', '投料3(用)', '吨数3(用)', '投料合计', '产出合计',
           '损耗（投料-产出）', '提示']
    wd = dict(zip(JG_KEYS, [11, 11, 10, 8, 15, 9, 15, 9, 15, 9, 15, 9, 15, 9, 9, 12, 16, 10, 7, 8, 13, 9, 13, 9, 13, 9, 9, 9, 9, 40]))
    setup_list(ws, c['tip'], 'C4', hdr, {c[k]: v for k, v in wd.items()}, height=46)
    hidden = ['ok', 'co_i', 'o1_i', 'o2_i', 'i1_i', 'i2_i', 'i3_i', 'w2_u', 'pf_row']
    for k, h in zip(hidden, ['有效', '公司序', '产出1序', '产出2序', '投料1序', '投料2序', '投料3序', '系数(用)', '配方行']):
        head(ws, 3, c[k], h, helper=True)
    inputs(ws, R0, JG1, [c[k] for k in ('date', 'no', 'co', 'kind', 'o1', 'q1', 'o2', 'q2', 'i1', 'iq1', 'i2', 'iq2', 'i3', 'iq3', 'w2',
                                       'proj', 'note')],
           {c['date']: DATE, c['q1']: QTY, c['q2']: QTY, c['iq1']: QTY, c['iq2']: QTY, c['iq3']: QTY})
    for r in range(R0, JG1 + 1):
        x = lambda k: f'{c[k]}{r}'
        manual = f'OR(N({x("iq1")})>0,N({x("iq2")})>0,N({x("iq3")})>0)'
        pf = x('pf_row')
        f = {
            'ok': f'=IF(AND(ISNUMBER({x("date")}),{x("co_i")}>0,{x("o1_i")}>0,N({x("q1")})>0,{x("in_q")}>0),1,0)',
            'co_u': f'=IF({x("o1")}="","",IF({x("co")}="",默认公司,{x("co")}))',
            'co_i': f'=IF({x("o1")}="",0,IFERROR(MATCH({x("co_u")},公司,0),0))',
            'ym': '=' + ymf(x('date')),
            'o1_i': '=' + idx(x('o1'), '煤种'), 'o2_i': '=' + idx(x('o2'), '煤种'),
            'pf_row': f'=IF({x("o1")}="",0,IFERROR(MATCH({esc(x("o1"))},配方产品,0),0))',
            'src': f'=IF({x("o1")}="","",IF({manual},"手填",IF({pf}>0,"按配方","没有")))',
            'out_q': f'=N({x("q1")})+N({x("q2")})',
            'w2_u': f'=IF(ISNUMBER({x("w2")}),{x("w2")},1)',
        }
        tot = f'(N(INDEX(配方份1,{pf}))+N(INDEX(配方份2,{pf}))+N(INDEX(配方份3,{pf})))'
        for k in (1, 2, 3):
            f[f'i{k}_u'] = f'=IF({manual},{x("i" + str(k))}&"",IF({pf}>0,INDEX(配方{k},{pf})&"",""))'
            f[f'iq{k}_u'] = (f'=IF({manual},N({x("iq" + str(k))}),IF({pf}>0,IF({tot}>0,ROUND({x("out_q")}*N(INDEX(配方份{k},{pf}))/{tot}'
                             f'/(1-N(INDEX(配方损耗,{pf}))),3),0),0))')
            f[f'i{k}_i'] = '=' + idx(x(f'i{k}_u'), '煤种')
        f['in_q'] = f'={x("iq1_u")}+{x("iq2_u")}+{x("iq3_u")}'
        f['loss_q'] = f'=ROUND({x("in_q")}-{x("out_q")},3)'
        okc = lambda k: f'OR({x("i" + str(k) + "_u")}="",{x("i" + str(k) + "_i")}>0)'
        f['tip'] = codechain([
            (f'NOT(ISNUMBER({x("date")}))', '日期要填'),
            (f'{x("co_i")}=0', '公司不在公司表'),
            (f'{x("o1_i")}=0', '产出 1 煤种不在煤种表'),
            (f'N({x("q1")})<=0', '产出 1 吨数要填'),
            (f'AND({x("o2")}<>"",{x("o2_i")}=0)', '产出 2 煤种不在煤种表'),
            (f'AND({x("o2")}<>"",N({x("q2")})<=0)', '产出 2 吨数要填'),
            (f'{x("src")}="没有"', '投料没填，这个产品也没有配方（到煤种配方表加配方，或者在这里填投料）'),
            (f'NOT(AND({okc(1)},{okc(2)},{okc(3)}))', '投料的煤种不在煤种表'),
            (f'AND({manual},OR(AND(N({x("iq1")})>0,{x("i1")}=""),AND(N({x("iq2")})>0,{x("i2")}=""),AND(N({x("iq3")})>0,{x("i3")}="")))',
             '投料有吨数没有煤种'),
            (f'OR({x("i1_u")}={x("o1")},AND({x("i2_u")}<>"",{x("i2_u")}={x("o1")}),AND({x("i3_u")}<>"",{x("i3_u")}={x("o1")}))',
             '投料跟产出是同一个煤种'),
            (f'{x("loss_q")}<0', '注意：产出比投料多（检查吨数）'),
            (f'AND({x("in_q")}>0,{x("loss_q")}/{x("in_q")}>0.1)', '注意：损耗超过 10%'),
            (f'AND({x("proj")}<>"",COUNTIF(合作,{esc(x("proj"))})=0)', '合作项目不在合作项目表'),
            (f'{x("src")}="按配方"', '（投料按配方自动算）'),
        ], empty_if=f'AND({x("o1")}="",{x("date")}="")')
        for k, v in f.items():
            if k in hidden:
                helper(ws, r, c[k], v, INT if k != 'w2_u' else None)
            else:
                fm = None if k in ('co_u', 'src', 'tip', 'i1_u', 'i2_u', 'i3_u') else (INT if k == 'ym' else QTY)
                auto(ws, r, c[k], v, fm)
    dv(ws, '=L_公司', f'{c["co"]}{R0}:{c["co"]}{JG1}')
    dv(ws, ','.join(JG_KINDS), f'{c["kind"]}{R0}:{c["kind"]}{JG1}')
    for k in ('o1', 'o2', 'i1', 'i2', 'i3'):
        dv(ws, '=L_煤种', f'{c[k]}{R0}:{c[k]}{JG1}')
    dv(ws, '=L_合作', f'{c["proj"]}{R0}:{c["proj"]}{JG1}')
    tip_rules(ws, c['tip'], R0, JG1)
    for k in hidden:
        ws.column_dimensions[c[k]].hidden = True
    ws.auto_filter.ref = f'A3:{c["tip"]}{JG1}'


# ===================================================================== 盘点损耗
def _pd(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    c = PDc
    title(ws, '盘点损耗（月底盘点填实盘数量；运输、风吹雨淋的损耗另外记）', 'J')
    note(ws, '盘点：每家公司每个煤种一行，日期填盘点那天，数量填实际过磅或测量出来的吨数；账面数量、盘盈盘亏（实盘－账面）和金额在报表本【盘点表】'
             '自动算（按盘点那天的移动加权平均价），并且自动调整库存。没库存的煤种不用填。损耗：知道原因的损耗（风耗、雨耗、途耗）记一行，数量填损耗的吨数，'
             '按当时的平均价减库存，利润表单独一行「损耗」。盘点那天的盘点是在当天所有进出之后算的。', 'J', height=62)
    setup_list(ws, 'J', 'A4', ['日期', '公司', '煤种', '类型', '数量（盘点＝实盘吨数，损耗＝损耗吨数）', '方式／原因', '备注', '公司(用)', '年月', '提示'],
               {'A': 11, 'B': 12, 'C': 18, 'D': 7, 'E': 14, 'F': 18, 'G': 22, 'H': 10, 'I': 7, 'J': 36}, height=46)
    for i, h in enumerate(['有效', '公司序', '煤种序', '序']):
        head(ws, 3, CL(CI('K') + i), h, helper=True)
    inputs(ws, R0, PD1, ['A', 'B', 'C', 'D', 'E', 'F', 'G'], {'A': DATE, 'E': QTY})
    for r in range(R0, PD1 + 1):
        f = {'H': f'=IF(C{r}="","",IF(B{r}="",默认公司,B{r}))', 'I': '=' + ymf(f'A{r}'),
             'L': f'=IF(C{r}="",0,IFERROR(MATCH(H{r},公司,0),0))', 'M': '=' + idx(f'C{r}', '煤种'),
             'K': f'=IF(AND(ISNUMBER(A{r}),L{r}>0,M{r}>0,OR(D{r}="盘点",D{r}="损耗"),ISNUMBER(E{r})),1,0)',
             'N': f'=IF(K{r}=0,0,COUNTIFS($L${R0}:L{r},L{r},$M${R0}:M{r},M{r},$A${R0}:A{r},A{r},$D${R0}:D{r},"盘点"))',
             'J': codechain([(f'NOT(ISNUMBER(A{r}))', '日期要填'), (f'L{r}=0', '公司不在公司表'), (f'M{r}=0', '煤种不在煤种表'),
                             (f'AND(D{r}<>"盘点",D{r}<>"损耗")', '类型要选：盘点 或 损耗'), (f'NOT(ISNUMBER(E{r}))', '数量要填'),
                             (f'AND(D{r}="损耗",E{r}<=0)', '损耗吨数要大于 0'),
                             (f'AND(D{r}="盘点",N{r}>1)', '同一天同一个煤种盘了两次（后面那行按前一行盘完之后再盘）')],
                            empty_if=f'AND(C{r}="",A{r}="")')}
        for k, v in f.items():
            if k in ('K', 'L', 'M', 'N'):
                helper(ws, r, k, v, INT)
            else:
                auto(ws, r, k, v, INT if k == 'I' else None)
    dv(ws, '=L_公司', f'B{R0}:B{PD1}')
    dv(ws, '=L_煤种', f'C{R0}:C{PD1}')
    dv(ws, '盘点,损耗', f'D{R0}:D{PD1}')
    tip_rules(ws, 'J', R0, PD1)
    for k in ('K', 'L', 'M', 'N'):
        ws.column_dimensions[k].hidden = True
    ws.auto_filter.ref = f'A3:J{PD1}'


# ===================================================================== 资金台帐
def _zj(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    c = ZJc
    title(ws, '资金台帐（所有账户收支混合登记，每一笔即时算余额）', 'R')
    note(ws, '每一笔钱一行：账户、收支类别、往来单位（收款、付款、往来、合作人一定要填）、收入或支出。收款自动冲客户应收，付款自动冲供应商、承运商的应付；'
             '费用、收入进利润表；进货费用、加工费用分摊进煤的成本；内部转账填对方账户（两家公司的账户互转，自动记两家的往来）。'
             '关联单号填日报单号、合同号或加工单号，【业务查询】输入单号就能一起查到；凭证／附件填付款凭证的存放位置（文件夹、网盘链接）。'
             '余额＝这个账户开账余额＋到这一行为止的收入－支出。', 'R', height=64)
    hdr = ['日期', '账户', '收支类别', '往来单位', '摘要', '收入', '支出', '对方账户（内部转账）', '关联单号／合同号', '合作项目', '凭证／附件位置',
           '备注', '账户余额', '公司', '类型', '年月', '净额', '提示']
    setup_list(ws, 'R', 'C4', hdr, {'A': 11, 'B': 14, 'C': 13, 'D': 24, 'E': 24, 'F': 12, 'G': 12, 'H': 14, 'I': 14, 'J': 12, 'K': 18,
                                    'L': 14, 'M': 13, 'N': 10, 'O': 9, 'P': 7, 'Q': 11, 'R': 36}, height=40)
    for i, h in enumerate(['有效', '公司序', '对方公司序', '账户序', '利润表归属', '税种', '单位序', '类别序', '对方账户序', '合作序', '待查']):
        head(ws, 3, CL(CI('S') + i), h, helper=True)
    inputs(ws, R0, ZJ1, ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L'], {'A': DATE, 'F': MONEY, 'G': MONEY})
    need_party = arr(['收款', '付款', '往来', '合作人投入', '合作人退回'])
    for r in range(R0, ZJ1 + 1):
        f = {
            'V': f'=IF(B{r}="",0,IFERROR(MATCH({esc(f"B{r}")},账户,0),0))',
            'Z': f'=IF(C{r}="",0,IFERROR(MATCH({esc(f"C{r}")},类别,0),0))',
            'Y': '=' + idx(f'D{r}', '往来'),
            'AA': '=' + idx(f'H{r}', '账户'),
            'AB': '=' + idx(f'J{r}', '合作'),
            'N': f'=IF(V{r}=0,"",INDEX(账户公司,V{r}))',
            'T': f'=IF(V{r}=0,0,IFERROR(MATCH(N{r},公司,0),0))',
            'U': f'=IF(AA{r}=0,0,IFERROR(MATCH(INDEX(账户公司,AA{r}),公司,0),0))',
            'O': f'=IF(Z{r}=0,"",INDEX(类别类型,Z{r})&"")',
            'W': f'=IF(Z{r}=0,"",INDEX(类别归属,Z{r})&"")',
            'X': f'=IF(Z{r}=0,"",INDEX(类别税种,Z{r})&"")',
            'P': '=' + ymf(f'A{r}'),
            'Q': f'=N(F{r})-N(G{r})',
            'S': f'=IF(AND(ISNUMBER(A{r}),V{r}>0,OR(N(F{r})<>0,N(G{r})<>0)),1,0)',
            'M': (f'=IF(OR(B{r}="",AND(F{r}="",G{r}="")),"",IF(V{r}=0,"",INDEX(账户期初,V{r})'
                  f'+SUMIFS($F${R0}:F{r},$V${R0}:V{r},V{r})-SUMIFS($G${R0}:G{r},$V${R0}:V{r},V{r})'
                  f'+SUMIFS($G${R0}:G{r},$AA${R0}:AA{r},V{r},$O${R0}:O{r},"内部转账")'
                  f'-SUMIFS($F${R0}:F{r},$AA${R0}:AA{r},V{r},$O${R0}:O{r},"内部转账")))'),
            'AC': (f'=IF(S{r}=0,0,IF(OR(O{r}="",AND(COUNTIF({need_party},O{r})>0,Y{r}=0),AND(D{r}<>"",Y{r}=0),'
                   f'AND(O{r}="内部转账",OR(AA{r}=0,AA{r}=V{r}))),1,0))'),
        }
        f['R'] = codechain([
            (f'NOT(ISNUMBER(A{r}))', '日期要填'),
            (f'V{r}=0', '账户不在基础资料的资金账户'),
            (f'AND(N(F{r})<>0,N(G{r})<>0)', '收入、支出只填一边'),
            (f'C{r}=""', '收支类别没选（这笔钱先算待查）'),
            (f'Z{r}=0', '收支类别不在收支类别表（先算待查）'),
            (f'O{r}=""', '这个类别的类型没选（先算待查）'),
            (f'AND(COUNTIF({need_party},O{r})>0,D{r}="")', '往来单位要填（收款、付款、往来、合作人）'),
            (f'AND(D{r}<>"",Y{r}=0)', '往来单位不在往来单位表（先算待查）'),
            (f'AND(O{r}="内部转账",AA{r}=0)', '内部转账要填对方账户（先算待查）'),
            (f'AND(O{r}="内部转账",AA{r}=V{r})', '对方账户跟账户是同一个'),
            (f'AND(OR(O{r}="合作人投入",O{r}="合作人退回"),J{r}="")', '注意：合作项目没填（合作项目表的余额对不上）'),
            (f'AND(J{r}<>"",AB{r}=0)', '合作项目不在合作项目表'),
            (f'AND(N(M{r})<0,INDEX(账户类型,MAX(1,V{r}))<>"个人代付")', '注意：账户余额是负数（漏记收入，或者账户选错）'),
        ], empty_if=f'AND(A{r}="",B{r}="",F{r}="",G{r}="")')
        for k, v in f.items():
            if k in ('S', 'T', 'U', 'V', 'Y', 'Z', 'AA', 'AB', 'W', 'X', 'AC'):
                helper(ws, r, k, v, INT if k not in ('W', 'X') else None)
            else:
                auto(ws, r, k, v, MONEY if k in ('M', 'Q') else (INT if k == 'P' else None))
    dv(ws, '=L_账户', f'B{R0}:B{ZJ1}')
    dv(ws, '=L_类别', f'C{R0}:C{ZJ1}')
    dv(ws, '=L_往来', f'D{R0}:D{ZJ1}', warn=True)
    dv(ws, '=L_账户', f'H{R0}:H{ZJ1}')
    dv(ws, '=L_合作', f'J{R0}:J{ZJ1}')
    tip_rules(ws, 'R', R0, ZJ1)
    for k in ('S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC'):
        ws.column_dimensions[k].hidden = True
    ws.auto_filter.ref = f'A3:R{ZJ1}'


# ===================================================================== 费用登记
def _fy(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    c = FYc
    last = c['tip']
    title(ws, '费用登记（发生了还没付的费用、还没收到的收入）', last)
    note(ws, '已经付了钱的费用直接记资金台帐，这里只记「欠着的」：例如铲车司机装卸车月底才结、煤棚租金挂账、给子公司破碎的加工费还没收。'
             '费用类（费用、进货费用、加工费用）记应付给往来单位，收入类记往来单位欠我们的；付钱、收钱的时候在资金台帐选「付款」「收款」同一个单位冲掉。'
             '金额填不含税的；有专票的税额填在税额（费用的是进项税、收入的是销项税，同时在进项／销项发票登记这张票），欠的钱＝价税合计。', last, height=50)
    setup_list(ws, last, 'C4', [h for k, h in FY_COLS if k not in FY_HIDDEN],
               dict(zip([c[k] for k, _ in FY_COLS if k not in FY_HIDDEN], [11, 12, 13, 24, 26, 12, 11, 13, 12, 16, 10, 9, 7, 13, 36])), height=40)
    for k, h in FY_COLS:
        if k in FY_HIDDEN:
            head(ws, 3, c[k], h, helper=True)
    inputs(ws, R0, FY1, [c[k] for k in FY_INPUT], {c['date']: DATE, c['amt']: MONEY, c['tax']: MONEY})
    for r in range(R0, FY1 + 1):
        x = lambda k: f'{c[k]}{r}'
        f = {'co_u': f'=IF({x("cat")}="","",IF({x("co")}="",默认公司,{x("co")}))',
             'co_i': f'=IF({x("co_u")}="",0,IFERROR(MATCH({x("co_u")},公司,0),0))',
             'cat_i': f'=IF({x("cat")}="",0,IFERROR(MATCH({esc(x("cat"))},类别,0),0))',
             'type': f'=IF({x("cat_i")}=0,"",INDEX(类别类型,{x("cat_i")})&"")',
             'grp': f'=IF({x("cat_i")}=0,"",INDEX(类别归属,{x("cat_i")})&"")', 'party_i': '=' + idx(x('party'), '往来'),
             'proj_i': '=' + idx(x('proj'), '合作'), 'ym': '=' + ymf(x('date')),
             'total': f'=IF(AND({x("amt")}="",{x("tax")}=""),"",N({x("amt")})+N({x("tax")}))',
             'ok': (f'=IF(AND(ISNUMBER({x("date")}),{x("co_i")}>0,COUNTIF({arr(ACCR_TYPES)},{x("type")})>0,{x("party_i")}>0,'
                    f'N({x("amt")})<>0),1,0)')}
        f['tip'] = codechain([(f'NOT(ISNUMBER({x("date")}))', '日期要填'), (f'{x("co_i")}=0', '公司不在公司表'),
                              (f'{x("cat_i")}=0', '收支类别不在收支类别表'),
                              (f'COUNTIF({arr(ACCR_TYPES)},{x("type")})=0', '这里只能选类型是 费用／收入／进货费用／加工费用 的类别'),
                              (f'{x("party")}=""', '往来单位要填（欠谁或谁欠）'), (f'{x("party_i")}=0', '往来单位不在往来单位表'),
                              (f'N({x("amt")})=0', '金额要填'), (f'AND({x("proj")}<>"",{x("proj_i")}=0)', '合作项目不在合作项目表'),
                              (f'AND(N({x("tax")})<>0,ABS(N({x("tax")}))>ABS(N({x("amt")}))*0.2)', '注意：税额超过金额的 20%（金额要填不含税的）')],
                             empty_if=f'AND({x("date")}="",{x("cat")}="",{x("amt")}="")')
        for k, v in f.items():
            if k in FY_HIDDEN:
                helper(ws, r, c[k], v, INT if k != 'grp' else None)
            else:
                auto(ws, r, c[k], v, INT if k == 'ym' else (MONEY if k == 'total' else None))
    dv(ws, '=L_公司', f'{c["co"]}{R0}:{c["co"]}{FY1}')
    dv(ws, '=L_类别', f'{c["cat"]}{R0}:{c["cat"]}{FY1}')
    dv(ws, '=L_往来', f'{c["party"]}{R0}:{c["party"]}{FY1}', warn=True)
    dv(ws, '=L_合作', f'{c["proj"]}{R0}:{c["proj"]}{FY1}')
    tip_rules(ws, last, R0, FY1)
    for k in FY_HIDDEN:
        ws.column_dimensions[c[k]].hidden = True
    ws.auto_filter.ref = f'A3:{last}{FY1}'


# ===================================================================== 工资表
TAX_R = '{0.03,0.1,0.2,0.25,0.3,0.35,0.45}'
TAX_Q = '{0,2520,16920,31920,52920,85920,181920}'


def _gz(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    c = GZc
    title(ws, '工资表（一人一个月一行；个税按累计预扣法自动算）', 'AC')
    note(ws, '年月填那个月（例如 2026-03 或 202603），姓名从基础资料的员工选（公司、岗位跟着带出来）。应发＝基本＋绩效提成＋补贴＋其他；'
             '个税＝今年在这家公司到这个月的累计收入－累计减除费用（每月 5000）－累计社保公积金－累计专项附加扣除－其他扣除，按综合所得税率表算累计税额，'
             '减掉前面几个月已经扣的。实发＝应发－社保－公积金－个税。成本：岗位＝加工的进加工成本，管理的进管理费用，销售的进销售费用；'
             '公司交的社保公积金也算成本。发工资在资金台帐记「发工资」，交个税记「缴个税」，交社保记「缴社保公积金」。', 'AC', height=64)
    hdr = ['年月', '姓名', '基本工资', '绩效提成', '补贴', '其他应发', '社保（个人）', '公积金（个人）', '专项附加扣除（空＝员工表）', '其他扣除',
           '免税收入', '公司社保公积金', '备注', '公司', '岗位', '应发合计', '本年第几个月', '累计收入', '累计减除费用', '累计社保公积金',
           '累计专项附加', '累计其他扣除', '累计免税', '累计应纳税所得额', '累计应纳税额', '前面已扣', '本月个税', '实发工资', '提示']
    setup_list(ws, 'AC', 'C4', hdr, {'A': 9, 'B': 9, 'C': 10, 'D': 10, 'E': 9, 'F': 9, 'G': 10, 'H': 10, 'I': 11, 'J': 9, 'K': 9, 'L': 11,
                                     'M': 12, 'N': 10, 'O': 6, 'P': 11, 'Q': 6, 'R': 12, 'S': 11, 'T': 11, 'U': 11, 'V': 10, 'W': 10, 'X': 12,
                                     'Y': 11, 'Z': 10, 'AA': 10, 'AB': 11, 'AC': 34}, height=46)
    for i, h in enumerate(['有效', '年月(用)', '公司序', '专项附加(用)', '年', '员工序']):
        head(ws, 3, CL(CI('AD') + i), h, helper=True)
    inputs(ws, R0, GZ1, [c[k] for k in ('ym', 'name', 'base', 'perf', 'allow', 'other', 'si', 'hf', 'sad', 'ded', 'free', 'co_si', 'note')],
           {c[k]: MONEY for k in ('base', 'perf', 'allow', 'other', 'si', 'hf', 'sad', 'ded', 'free', 'co_si')})
    rng = lambda k: f'${c[k]}${R0}:${c[k]}${GZ1}'
    for r in range(R0, GZ1 + 1):
        x = lambda k: f'{c[k]}{r}'
        crit = f'{rng("name")},{x("name")},{rng("co_i")},{x("co_i")},{rng("year")},{x("year")},{rng("ym_u")},"<="&{x("ym_u")}'
        cs = lambda k: f'SUMIFS({rng(k)},{crit})'
        f = {
            'emp_i': '=' + idx(x('name'), '员工'),
            'ym_u': (f'=IF(NOT(ISNUMBER({x("ym")})),0,IF(AND({x("ym")}>190000,{x("ym")}<300000),{x("ym")},'
                     f'YEAR({x("ym")})*100+MONTH({x("ym")})))'),
            'year': f'=INT({x("ym_u")}/100)',
            'co': f'=IF({x("emp_i")}=0,"",INDEX(员工公司,{x("emp_i")})&"")',
            'co_i': f'=IF({x("co")}="",0,IFERROR(MATCH({x("co")},公司,0),0))',
            'post': f'=IF({x("emp_i")}=0,"",INDEX(员工岗位,{x("emp_i")})&"")',
            'gross': f'=N({x("base")})+N({x("perf")})+N({x("allow")})+N({x("other")})',
            'sad_u': f'=IF(ISNUMBER({x("sad")}),{x("sad")},IF({x("emp_i")}=0,0,N(INDEX(员工专项附加,{x("emp_i")}))))',
            'ok': f'=IF(AND({x("ym_u")}>0,{x("co_i")}>0),1,0)',
        }
        f['months'] = f'=IF({x("ok")}=0,0,COUNTIFS({crit}))'
        f['c_inc'] = f'=IF({x("ok")}=0,0,{cs("gross")})'
        f['c_base'] = f'=IF({x("ok")}=0,0,{x("months")}*设_iit_base)'
        f['c_si'] = f'=IF({x("ok")}=0,0,{cs("si")}+{cs("hf")})'
        f['c_sad'] = f'=IF({x("ok")}=0,0,{cs("sad_u")})'
        f['c_ded'] = f'=IF({x("ok")}=0,0,{cs("ded")})'
        f['c_free'] = f'=IF({x("ok")}=0,0,{cs("free")})'
        f['c_taxable'] = (f'=IF({x("ok")}=0,0,MAX(0,ROUND({x("c_inc")}-{x("c_base")}-{x("c_si")}-{x("c_sad")}-{x("c_ded")}-{x("c_free")},2)))')
        f['c_tax'] = f'=IF({x("ok")}=0,0,ROUND(MAX({x("c_taxable")}*{TAX_R}-{TAX_Q}),2))'
        f['prev_max'] = (f'=IF({x("ok")}=0,0,MAX(0,_xlfn.MAXIFS({rng("c_tax")},{rng("name")},{x("name")},{rng("co_i")},{x("co_i")},'
                         f'{rng("year")},{x("year")},{rng("ym_u")},"<"&{x("ym_u")})))')
        f['tax'] = f'=IF({x("ok")}=0,0,MAX(0,ROUND({x("c_tax")}-{x("prev_max")},2)))'
        f['net'] = f'=IF({x("ok")}=0,0,{x("gross")}-N({x("si")})-N({x("hf")})-{x("tax")})'
        f['tip'] = codechain([
            (f'{x("ym_u")}=0', '年月要填（例如 2026-03）'), (f'{x("emp_i")}=0', '姓名不在基础资料的员工表'),
            (f'{x("co_i")}=0', '员工的公司不在公司表'),
            (f'COUNTIFS({rng("name")},{x("name")},{rng("co_i")},{x("co_i")},{rng("ym_u")},{x("ym_u")})>1', '同一个人同一个月有两行（个税会算错）'),
            (f'AND({x("gross")}=0,N({x("si")})=0)', '注意：应发是 0'),
        ], empty_if=f'AND({x("ym")}="",{x("name")}="")')
        for k, v in f.items():
            if k in ('ok', 'ym_u', 'co_i', 'sad_u', 'year', 'emp_i'):
                helper(ws, r, c[k], v, INT if k != 'sad_u' else MONEY)
            else:
                auto(ws, r, c[k], v, None if k in ('co', 'post', 'tip') else (INT if k == 'months' else MONEY))
    dv(ws, '=L_员工', f'B{R0}:B{GZ1}')
    tip_rules(ws, 'AC', R0, GZ1)
    for k in ('ok', 'ym_u', 'co_i', 'sad_u', 'year', 'emp_i'):
        ws.column_dimensions[c[k]].hidden = True
    ws.auto_filter.ref = f'A3:AC{GZ1}'


# ===================================================================== 合同登记
def _ht(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, '合同登记（采购、销售、运输、加工合同）', 'S')
    note(ws, '一份合同一行。日报明细、资金台帐、发票的「合同号」填这里的合同编号，报表本【合同执行】自动统计已经执行了多少吨、多少钱、开了多少票、'
             '收付了多少；【业务查询】输入合同号能一起查到这份合同的车次、发票、收付款和附件。附件位置填合同扫描件放在哪（文件夹路径或网盘链接）。', 'S',
         height=50)
    setup_list(ws, 'S', 'B4', ['合同编号', '公司', '类型', '对方单位', '煤种', '签订日期', '开始日期', '结束日期', '数量（吨）', '单价', '金额（空＝数量×单价）',
                               '含税', '质量要求（大卡、灰分、硫分…）', '结算方式（到厂／坑口、付款方式）', '附件位置', '备注', '金额(用)', '公司(用)', '提示'],
               {'A': 14, 'B': 11, 'C': 7, 'D': 26, 'E': 14, 'F': 11, 'G': 11, 'H': 11, 'I': 10, 'J': 9, 'K': 13, 'L': 7, 'M': 22, 'N': 22,
                'O': 22, 'P': 16, 'Q': 13, 'R': 10, 'S': 32}, height=46)
    for i, h in enumerate(['有效', '公司序', '单位序', '重复']):
        head(ws, 3, CL(CI('T') + i), h, helper=True)
    inputs(ws, R0, HT1, [chr(65 + i) for i in range(16)], {'F': DATE, 'G': DATE, 'H': DATE, 'I': QTY, 'J': MONEY, 'K': MONEY})
    for r in range(R0, HT1 + 1):
        f = {'Q': f'=IF(ISNUMBER(K{r}),K{r},ROUND(N(I{r})*N(J{r}),2))', 'R': f'=IF(A{r}="","",IF(B{r}="",默认公司,B{r}))',
             'U': f'=IF(A{r}="",0,IFERROR(MATCH(R{r},公司,0),0))', 'V': '=' + idx(f'D{r}', '往来'),
             'W': f'=IF(A{r}="",0,IF(COUNTIF($A${R0}:$A${HT1},A{r})>1,1,0))',
             'T': f'=IF(AND(A{r}<>"",U{r}>0),1,0)'}
        f['S'] = codechain([(f'W{r}=1', '合同编号重复'), (f'U{r}=0', '公司不在公司表'),
                            (f'COUNTIF({arr(HT_KINDS)},C{r})=0', '类型没选'), (f'D{r}=""', '对方单位要填'),
                            (f'V{r}=0', '注意：对方单位不在往来单位表'),
                            (f'AND(E{r}<>"",COUNTIF(煤种,{esc(f"E{r}")})=0)', '注意：煤种不在煤种表')], empty_if=f'A{r}=""')
        for k, v in f.items():
            if k in ('T', 'U', 'V', 'W'):
                helper(ws, r, k, v, INT)
            else:
                auto(ws, r, k, v, MONEY if k == 'Q' else None)
    dv(ws, '=L_公司', f'B{R0}:B{HT1}')
    dv(ws, ','.join(HT_KINDS), f'C{R0}:C{HT1}')
    dv(ws, '=L_往来', f'D{R0}:D{HT1}', warn=True)
    dv(ws, '=L_煤种', f'E{R0}:E{HT1}')
    dv(ws, '含税,不含税', f'L{R0}:L{HT1}')
    tip_rules(ws, 'S', R0, HT1)
    for k in ('T', 'U', 'V', 'W'):
        ws.column_dimensions[k].hidden = True


# ===================================================================== 进项发票、销项发票
def _fp(ws, kind):
    ws.sheet_properties.tabColor = TAB_PURPLE
    ours, other = ('D', 'C') if kind == '进项' else ('C', 'D')
    title(ws, f'{kind}发票（照税务系统导出的格式，A～N 可以整张贴）', 'W')
    note(ws, f'从电子税务局导出的{kind}发票明细，A～N 列照原样贴（数电发票号码、开票日期、销方、购方、货物、数量、金额、税率、税额、价税合计、票种）。'
             + ('购方名称＝我们哪家公司（跟基础资料公司表的全称一样）；抵扣月份＝勾选认证的月份（空着＝开票月份），增值税试算按这个月份算进项。'
                if kind == '进项' else '销方名称＝我们哪家公司（跟基础资料公司表的全称一样），增值税试算按开票月份算销项。')
             + '合同号、关联单号（日报单号）填了，对账、业务查询能查到；附件位置填发票文件放在哪。', 'W', height=50)
    hdr = ['数电发票号码', '开票日期', '销方名称', '购方名称', '货物或应税劳务名称', '规格型号', '单位', '数量', '单价', '金额', '税率', '税额',
           '价税合计', '发票票种', '抵扣月份（空＝开票月）' if kind == '进项' else '（不用填）', '合同号', '关联单号', '附件位置', '备注',
           '公司', '往来单位', '申报年月', '提示']
    setup_list(ws, 'W', 'C4', hdr, {'A': 22, 'B': 11, 'C': 26, 'D': 26, 'E': 18, 'F': 8, 'G': 5, 'H': 9, 'I': 9, 'J': 12, 'K': 6, 'L': 11,
                                    'M': 12, 'N': 10, 'O': 10, 'P': 12, 'Q': 12, 'R': 16, 'S': 12, 'T': 10, 'U': 22, 'V': 8, 'W': 34},
               height=40)
    for i, h in enumerate(['有效', '公司序', '单位序', '日期(用)']):
        head(ws, 3, CL(CI('X') + i), h, helper=True)
    inputs(ws, R0, FP1, [chr(65 + i) for i in range(19)], {'B': DATE, 'H': QTY, 'I': MONEY, 'J': MONEY, 'K': '0%', 'L': MONEY, 'M': MONEY})
    for r in range(R0, FP1 + 1):
        f = {
            'AA': f'=IF(ISNUMBER(B{r}),INT(B{r}),IFERROR(DATEVALUE(LEFT(B{r},10)),0))',
            'Y': (f'=IF({ours}{r}="",0,IFERROR(MATCH({esc(ours + str(r))},公司全称,0),IFERROR(MATCH({esc(ours + str(r))},公司往来名,0),'
                  f'IFERROR(MATCH({ours}{r},公司,0),0))))'),
            'Z': '=' + idx(f'{other}{r}', '往来'),
            'T': f'=IF(Y{r}=0,"",INDEX(公司,Y{r}))',
            'U': f'=IF({other}{r}="","",{other}{r})',
        }
        if kind == '进项':
            f['V'] = (f'=IF(ISNUMBER(O{r}),IF(O{r}>190000,O{r},YEAR(O{r})*100+MONTH(O{r})),IF(AA{r}>0,YEAR(AA{r})*100+MONTH(AA{r}),0))')
        else:
            f['V'] = f'=IF(AA{r}>0,YEAR(AA{r})*100+MONTH(AA{r}),0)'
        f['X'] = f'=IF(AND(Y{r}>0,V{r}>0,OR(N(J{r})<>0,N(L{r})<>0)),1,0)'
        f['W'] = codechain([
            (f'AA{r}=0', '开票日期认不出来'),
            (f'Y{r}=0', ('购方' if kind == '进项' else '销方') + '名称跟基础资料公司表的全称对不上（增值税试算算不到）'),
            (f'AND(NOT(ISNUMBER(J{r})),J{r}<>"")', '金额是文字（贴的时候带了逗号？改成数字）'),
            (f'ABS(N(J{r})+N(L{r})-N(M{r}))>0.05', '注意：金额＋税额跟价税合计对不上'),
            (f'Z{r}=0', '注意：' + ('销方' if kind == '进项' else '购方') + '不在往来单位表（对账、未开票统计对不上）'),
        ], empty_if=f'AND(A{r}="",J{r}="",M{r}="")')
        for k, v in f.items():
            if k in ('X', 'Y', 'Z', 'AA'):
                helper(ws, r, k, v, INT if k != 'AA' else DATE)
            else:
                auto(ws, r, k, v, INT if k == 'V' else None)
    tip_rules(ws, 'W', R0, FP1)
    for k in ('X', 'Y', 'Z', 'AA'):
        ws.column_dimensions[k].hidden = True
    ws.auto_filter.ref = f'A3:W{FP1}'


# ===================================================================== 固定资产
def _gd(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    c = GDc
    last = c['tip']
    title(ws, '固定资产（粉碎机、装载机、车辆…）', last)
    note(ws, '一台设备一行：原值填不含税的买价，有专票能抵扣的进项税填在进项税额（同时在进项发票登记这张票）；没有专票的，原值填含税的总价、进项税额空着。'
             '次月起按月折旧（原值×(1-残值率)÷折旧月数，提满为止，尾差放最后一个月）。开账前买的填开账前已提的折旧。用途＝加工的设备折旧进加工成本，'
             '管理、销售的进管理费用、销售费用。买设备付钱在资金台帐记「设备购置」（往来单位填供应商），原值＋进项税没付完的就是欠供应商的设备款；'
             '卖掉填处置日期和处置价款（收钱记「设备处置」），净值和价款的差进营业外收支。', last, height=64)
    setup_list(ws, last, 'C4', [h for k, h in GD_COLS if k not in GD_HIDDEN],
               dict(zip([c[k] for k, _ in GD_COLS if k not in GD_HIDDEN],
                        [8, 11, 16, 10, 7, 11, 12, 11, 7, 8, 11, 22, 11, 11, 14, 10, 13, 10, 8, 8, 8, 9, 8, 10, 11, 8, 32])), height=40)
    for k, h in GD_COLS:
        if k in GD_HIDDEN:
            head(ws, 3, c[k], h, helper=True)
    inputs(ws, R0, GD1, [c[k] for k in GD_INPUT], {c['buy']: DATE, c['cost']: MONEY, c['vat']: MONEY, c['salv']: '0%', c['months']: INT,
                                                     c['pre']: MONEY, c['disp']: DATE, c['disp_amt']: MONEY})
    for r in range(R0, GD1 + 1):
        x = lambda k: f'{c[k]}{r}'
        tot = f'ROUND(N({x("cost")})*(1-N({x("salv")})),2)'
        f = {
            'co_u': f'=IF({x("name")}="","",IF({x("co")}="",默认公司,{x("co")}))',
            'co_i': f'=IF({x("name")}="",0,IFERROR(MATCH({x("co_u")},公司,0),0))',
            'vendor_i': '=' + idx(x('vendor'), '往来'),
            'pay': f'=IF({x("name")}="","",N({x("cost")})+N({x("vat")}))',
            'acq': f'=IF(ISNUMBER({x("buy")}),YEAR({x("buy")})*12+MONTH({x("buy")})-1,0)',
            'mdep': f'=IF(N({x("months")})<=0,0,ROUND({tot}/{x("months")},2))',
            'base': f'=IF(AND({x("acq")}>0,{x("acq")}<开账序),MIN(N({x("pre")}),{tot}),0)',
            's0': f'=MAX({x("acq")}+1,开账序)',
            'n': f'=IF({x("mdep")}<=0,0,ROUNDUP(ROUND(({tot}-{x("base")})/{x("mdep")},6),0))',
            'last': f'={x("s0")}+{x("n")}-1',
            'last_adj': f'=ROUND({tot}-{x("base")}-{x("mdep")}*{x("n")},2)',
            'di': f'=IF(ISNUMBER({x("disp")}),YEAR({x("disp")})*12+MONTH({x("disp")})-1,{FAR})',
            'end': f'=MIN({x("last")},{x("di")})',
        }
        f['cum_disp'] = (f'=IF({x("di")}>={FAR},0,{x("base")}+{x("mdep")}*MAX(0,{x("end")}-{x("s0")}+1)*({x("n")}>0)'
                         f'+IF(AND({x("n")}>0,{x("last")}<={x("di")}),{x("last_adj")},0))')
        f['ok'] = f'=IF(AND({x("co_i")}>0,N({x("cost")})>0,{x("acq")}>0),1,0)'
        f['tip'] = codechain([
            (f'{x("co_i")}=0', '公司不在公司表'), (f'N({x("cost")})<=0', '原值要填'), (f'{x("acq")}=0', '购入日期要填'),
            (f'N({x("months")})<=0', '折旧月数要填'), (f'COUNTIF({arr(GD_USES)},{x("use")})=0', '注意：用途没选（先算管理）'),
            (f'AND({x("vendor")}<>"",{x("vendor_i")}=0)', '供应商不在往来单位表'),
            (f'AND({x("acq")}<开账序,N({x("pre")})=0,{x("mdep")}>0,开账序-{x("acq")}>1)', '注意：开账前买的，开账前已提空着（按 0 算）'),
            (f'{x("di")}<{x("acq")}', '处置日期早于购入日期'),
            (f'AND(N({x("vat")})<>0,{x("acq")}<开账序)', '注意：开账前买的，进项税额不用填（不算）'),
        ], empty_if=f'{x("name")}=""')
        for k, v in f.items():
            if k in GD_HIDDEN:
                helper(ws, r, c[k], v, INT)
            else:
                auto(ws, r, c[k], v, None if k in ('co_u', 'tip') else (MONEY if k in ('mdep', 'last_adj', 'base', 'cum_disp', 'pay') else INT))
    dv(ws, '=L_公司', f'{c["co"]}{R0}:{c["co"]}{GD1}')
    dv(ws, ','.join(GD_KINDS), f'{c["kind"]}{R0}:{c["kind"]}{GD1}')
    dv(ws, ','.join(GD_USES), f'{c["use"]}{R0}:{c["use"]}{GD1}')
    dv(ws, '=L_往来', f'{c["vendor"]}{R0}:{c["vendor"]}{GD1}', warn=True)
    tip_rules(ws, last, R0, GD1)
    for k in GD_HIDDEN:
        ws.column_dimensions[c[k]].hidden = True


# ===================================================================== 合作项目
def _hz(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    c = HZc
    title(ws, '合作项目（公司和合作人一起出钱做的业务）', 'M')
    note(ws, '一个合作项目一行（例如「张总合作-2026」）。日报明细、加工单、资金台帐、费用登记的「合作项目」填这个名字，报表本【合作项目汇总】自动算这个项目的'
             '采购、运费、卖给子公司（母公司段）、子公司加工和卖给终端客户（全链条）的成本和利润，合作人按「合作人分利比例」应分多少、'
             '他投了多少钱（资金台帐「合作人投入」）、退了多少（「合作人退回」），还欠他多少。核算范围：母公司段＝只算母公司买进卖出的利润；'
             '全链条＝母公司＋子公司加工后卖给终端客户的整体利润（内部买卖抵掉）。合作人的分成记在核算公司的利润表「合作分成」。', 'M', height=64)
    setup_list(ws, 'M', 'B4', ['项目名称', '合作人（往来单位）', '核算公司', '合作人出资比例', '合作人分利比例', '核算范围', '开始日期', '结束日期', '状态',
                               '约定说明（分利方式、结算周期）', '备注', '公司(用)', '提示'],
               {'A': 18, 'B': 24, 'C': 11, 'D': 10, 'E': 10, 'F': 10, 'G': 11, 'H': 11, 'I': 8, 'J': 34, 'K': 16, 'L': 10, 'M': 32}, height=46)
    for i, h in enumerate(['有效', '公司序', '合作人序']):
        head(ws, 3, CL(CI('N') + i), h, helper=True)
    inputs(ws, R0, HZ1, [chr(65 + i) for i in range(11)], {'D': '0%', 'E': '0%', 'G': DATE, 'H': DATE})
    for r in range(R0, HZ1 + 1):
        f = {'L': f'=IF(A{r}="","",IF(C{r}="",默认公司,C{r}))', 'O': f'=IF(A{r}="",0,IFERROR(MATCH(L{r},公司,0),0))',
             'P': '=' + idx(f'B{r}', '往来'),
             'N': f'=IF(AND(A{r}<>"",O{r}>0,P{r}>0),1,0)'}
        f['M'] = codechain([(wild(f'A{r}'), WILD_MSG), (f'COUNTIF($A${R0}:$A${HZ1},{esc(f"A{r}")})>1', '项目名称重复'),
                            (f'B{r}=""', '合作人要填'), (f'P{r}=0', '合作人不在往来单位表（类型选合作人）'), (f'O{r}=0', '核算公司不在公司表'),
                            (f'OR(N(E{r})<0,N(E{r})>1)', '分利比例要在 0～100% 之间'),
                            (f'COUNTIF({arr(HZ_SCOPES)},F{r})=0', '注意：核算范围没选（先按母公司段算）')], empty_if=f'A{r}=""')
        for k, v in f.items():
            if k in ('N', 'O', 'P'):
                helper(ws, r, k, v, INT)
            else:
                auto(ws, r, k, v)
    dv(ws, '=L_往来', f'B{R0}:B{HZ1}', warn=True)
    dv(ws, '=L_公司', f'C{R0}:C{HZ1}')
    dv(ws, ','.join(HZ_SCOPES), f'F{R0}:F{HZ1}')
    dv(ws, '进行中,已结束', f'I{R0}:I{HZ1}')
    tip_rules(ws, 'M', R0, HZ1)
    for k in ('N', 'O', 'P'):
        ws.column_dimensions[k].hidden = True
