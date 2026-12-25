"""Build the new 录入本 (entry book) from the original one's data."""
import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout import *

STORE0 = '店铺01'          # placeholder name for the store whose data already exists
OFFLINE = '线下'
WH_MAIN = '数码港1210'      # the warehouse already used in 管家婆
WH_2 = '仓库2'


def q(sheet):
    return f"'{sheet}'!"


# ----------------------------------------------------------------------------- extraction
def extract(path):
    wb = load_workbook(path)  # inputs have no formulas, so formula mode is fine
    d = {}
    ws = wb['基础资料']
    d['acc'] = [(ws.cell(r, 1).value, ws.cell(r, 2).value, ws.cell(r, 3).value, ws.cell(r, 5).value)
                for r in range(5, 11) if ws.cell(r, 1).value not in (None, '')]
    d['cat'] = [tuple(ws.cell(r, c).value for c in (1, 2, 3)) for r in range(14, 44) if ws.cell(r, 1).value not in (None, '')]
    d['map'] = [tuple(ws.cell(r, c).value for c in (1, 2, 3)) for r in range(47, 62) if ws.cell(r, 1).value not in (None, '')]
    d['exp'] = [ws.cell(r, 7).value for r in range(5, 55) if ws.cell(r, 7).value not in (None, '')]
    d['pty'] = [tuple(ws.cell(r, c).value for c in range(9, 15)) for r in range(5, 405) if ws.cell(r, 9).value not in (None, '')]
    d['prd'] = [tuple(ws.cell(r, c).value for c in range(16, 21)) for r in range(5, 305) if ws.cell(r, 16).value not in (None, '')]

    def block(name, ncols, r1):
        s = wb[name]
        rows = []
        last = 3
        for r in range(4, r1 + 1):
            vals = [s.cell(r, c).value for c in range(1, ncols + 1)]
            rows.append(vals)
            if any(v not in (None, '') for v in vals):
                last = r
        return rows[:last - 3]

    d['zj'] = block('资金台帐', 10, 3003)
    d['cg'] = block('采购入库', 18, 2003)
    d['xs'] = block('销售出库', 14, 2003)
    d['zw'] = block('粘贴_账务明细', 7, 3003)
    d['yx'] = block('粘贴_营销活动', 12, 3003)
    d['fh'] = block('粘贴_服务费返还', 12, 3003)
    # number formats of pasted / typed columns on row 4 (to keep how mom's values display)
    d['fmt'] = {name: [wb[name].cell(4, c).number_format for c in range(1, n + 1)]
                for name, n in [('资金台帐', 10), ('采购入库', 18), ('销售出库', 14), ('粘贴_账务明细', 7),
                                ('粘贴_营销活动', 12), ('粘贴_服务费返还', 12)]}
    d['heads'] = {name: [wb[name].cell(3, c).value for c in range(1, n + 1)]
                  for name, n in [('采购入库', 18), ('销售出库', 13), ('粘贴_账务明细', 7),
                                  ('粘贴_营销活动', 12), ('粘贴_服务费返还', 12)]}
    d['widths'] = {name: {k: v.width for k, v in wb[name].column_dimensions.items() if v.width}
                   for name in wb.sheetnames}
    return d


def migrate(d):
    """Apply the multi-store renames to the extracted data (in place)."""
    old_pdd = '拼多多店铺余额'
    acc = []
    for name, typ, opening, memo in d['acc']:
        if name == old_pdd:
            name = STORE0
            memo = '原「拼多多店铺余额」；店铺01 是暂定名，改成实际店名（店铺仓库表一起改）。期初填 9/1 店铺余额'
        acc.append((name, typ, opening, memo))
    d['acc'] = acc
    for row in d['zj']:
        for i in (1, 8):  # 账户, 对方账户
            if row[i] == old_pdd:
                row[i] = STORE0
    pty = []
    for name, typ, chan, ap, ar, memo in d['pty']:
        if chan == '线上':
            chan = STORE0 if ('拼多多' in str(name) and name != '拼多多买家') else None
        pty.append((name, typ, chan, ap, ar, memo))
    d['pty'] = pty
    # rows of the marketing / rebate statements that cannot be matched to a store through 账务明细
    # (their orders and batches are in months not pasted yet) belong to the same single store for now
    zw_orders = {str(r[0]).strip() for r in d['zw'] if r[0] not in (None, '')}
    zw_batches = set()
    for r in d['zw']:
        f = str(r[5] or '')
        if 'BO' in f:
            i = f.index('BO')
            zw_batches.add(f[i:i + 17])

    def unmatched(order, batch):
        o = str(order or '').strip()
        if '-t' in o:
            o = o[:o.index('-t')]
        return bool(order) and o not in zw_orders and str(batch or '') not in zw_batches
    d['yx_store'] = [STORE0 if unmatched(r[0], r[8]) else None for r in d['yx']]
    d['fh_store'] = [STORE0 if unmatched(r[0], r[8]) else None for r in d['fh']]
    d['cat'] = d['cat'] + [('店铺保证金', '保证金', '交给平台的店铺保证金：交的记支出、退回记收入，F 列选店铺'),
                           ('活动保证金', '保证金', '活动保证金：同上；平台扣的记在保证金台账')]
    return d


# ----------------------------------------------------------------------------- builder
def build_entry(d):
    wb = Workbook()
    wb.remove(wb.active)
    sheets = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(sheets[JC], d)
    _dp(sheets[DP])
    _zj(sheets[ZJ], d)
    _bz(sheets[BZ])
    _cg(sheets[CG], d)
    _xs(sheets[XS], d)
    _db(sheets[DB])
    _zw(sheets[ZW], d)
    _yx(sheets[YX], d)
    _fh(sheets[FH], d)
    names = {
        'L_账户': f"OFFSET({q(JC)}$A${ACC0},0,0,MAX(1,COUNTA({q(JC)}$A${ACC0}:$A${ACC1})),1)",
        'L_类别': f"OFFSET({q(JC)}$A${CAT0},0,0,MAX(1,COUNTA({q(JC)}$A${CAT0}:$A${CAT1})),1)",
        'L_费用': f"OFFSET({q(JC)}$G${EXP0},0,0,MAX(1,COUNTA({q(JC)}$G${EXP0}:$G${EXP1})),1)",
        'L_往来': f"OFFSET({q(JC)}$I${PTY0},0,0,MAX(1,COUNTA({q(JC)}$I${PTY0}:$I${PTY1})),1)",
        'L_商品': f"OFFSET({q(JC)}$P${PRD0},0,0,MAX(1,COUNTA({q(JC)}$P${PRD0}:$P${PRD1})),1)",
        'L_店铺': f"OFFSET({q(DP)}$A${ST0},0,0,MAX(1,COUNTA({q(DP)}$A${ST0}:$A${ST1})),1)",
        'L_仓库': f"OFFSET({q(DP)}$M${WH0},0,0,MAX(1,COUNTA({q(DP)}$M${WH0}:$M${WH1})),1)",
    }
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    wb.calculation.fullCalcOnLoad = True
    return wb


def _fill_rows(ws, r0, r1, input_cols, fmts=None):
    fmts = fmts or {}
    for r in range(r0, r1 + 1):
        for c in input_cols:
            inp(ws, r, c, fmt=fmts.get(c))


# ---------------------------------------------------------------- 基础资料
def _jc(ws, d):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, 'A076 拼多多电脑电商 · 基础资料（录入本）', 'AB')
    note(ws, '淡黄格手填、灰格自动。资金账户：每个拼多多店铺都要有一个跟店名一模一样的账户（类型选「平台余额」，期初填 9/1 店铺余额），'
             '账务明细粘进来按店铺自动算余额；提现到招行在资金台帐记内部转账。店铺、仓库在「店铺仓库」表设。'
             '商品期初＝上传的管家婆库存表（你说不太准），按仓库分开填（T～W 列，列名带仓库名），盘点后直接改；右边灰格是加权单价（销售成本用）。'
             '往来单位：供应商、客户都在这一张表（类型区分）；「所属店铺/渠道」：拼多多店铺对应的客户选那个店铺，线下客户选「线下」。'
             '拼多多账务类型对照按「业务描述」前 7 位代码归类，名称别改（报表按名称取数），新类型往下面空行加；'
             '从店铺余额交保证金的那种账务类型，利润表归类选「保证金」。', 'AB', height=72)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 16, 'B': 12, 'C': 14, 'D': 15, 'E': 30, 'F': 2, 'G': 16, 'H': 2, 'I': 30, 'J': 12, 'K': 14,
                'L': 12, 'M': 12, 'N': 12, 'O': 2, 'P': 44, 'Q': 8, 'R': 14, 'S': 12, 'T': 12, 'U': 12, 'V': 12,
                'W': 12, 'X': 12, 'Y': 14, 'Z': 11, 'AA': 14, 'AB': 12})
    # -- 资金账户
    heads(ws, 4, 'A', ['账户名称', '类型', '期初余额', '当前余额', '备注'])
    zj, zw, dp = q(ZJ), q(ZW), q(DP)
    for i, r in enumerate(range(ACC0, ACC1 + 1)):
        row = d['acc'][i] if i < len(d['acc']) else (None, None, None, None)
        inp(ws, r, 'A', row[0]); inp(ws, r, 'B', row[1]); inp(ws, r, 'C', row[2], MONEY); inp(ws, r, 'E', row[3])
        bal = (f"N(C{r})+SUMIFS({zj}${ZJc['inc']}$4:${ZJc['inc']}${ZJ1},{zj}${ZJc['acct']}$4:${ZJc['acct']}${ZJ1},A{r})"
               f"-SUMIFS({zj}${ZJc['out']}$4:${ZJc['out']}${ZJ1},{zj}${ZJc['acct']}$4:${ZJc['acct']}${ZJ1},A{r})"
               f"+SUMIFS({zj}${ZJc['out']}$4:${ZJc['out']}${ZJ1},{zj}${ZJc['peer']}$4:${ZJc['peer']}${ZJ1},A{r})"
               f"-SUMIFS({zj}${ZJc['inc']}$4:${ZJc['inc']}${ZJ1},{zj}${ZJc['peer']}$4:${ZJc['peer']}${ZJ1},A{r})"
               f"+IF(B{r}=\"平台余额\",SUMIFS({zw}${ZWc['net']}$4:${ZWc['net']}${ZW1},{zw}${ZWc['store']}$4:${ZWc['store']}${ZW1},A{r},"
               f"{zw}${ZWc['pl']}$4:${ZWc['pl']}${ZW1},\"<>提现\",{zw}${ZWc['pl']}$4:${ZWc['pl']}${ZW1},\"<>保证金\"),0)")
        auto(ws, r, 'D', f'=IF(A{r}="","",IF(AND(B{r}="平台余额",ISNA(MATCH(A{r},{dp}$A${ST0}:$A${ST1},0))),'
                         f'"名称要跟店铺仓库表的店名一样",{bal}))', MONEY)
    total(ws, ACC_TOTAL, 'A', '合计')
    total(ws, ACC_TOTAL, 'C', f'=SUM(C{ACC0}:C{ACC1})', MONEY)
    total(ws, ACC_TOTAL, 'D', f'=SUM(D{ACC0}:D{ACC1})', MONEY)
    dv_list(ws, '银行,第三方支付,现金,平台余额,其他', f'B{ACC0}:B{ACC1}')
    # -- 收支类别
    section(ws, CAT_TITLE, '收支类别（属性：收入／支出／内部转账／往来／保证金）')
    heads(ws, CAT_HEAD, 'A', ['收支类别', '属性', '说明'])
    for i, r in enumerate(range(CAT0, CAT1 + 1)):
        row = d['cat'][i] if i < len(d['cat']) else (None, None, None)
        for j, c in enumerate('ABC'):
            inp(ws, r, c, row[j])
    dv_list(ws, '收入,支出,内部转账,往来,保证金', f'B{CAT0}:B{CAT1}')
    # -- 拼多多账务类型对照
    section(ws, MAP_TITLE, '拼多多账务类型对照（账务明细「业务描述」前 7 位代码）')
    heads(ws, MAP_HEAD, 'A', ['业务描述代码', '归到', '利润表归类'])
    for i, r in enumerate(range(MAP0, MAP1 + 1)):
        row = d['map'][i] if i < len(d['map']) else (None, None, None)
        inp(ws, r, 'A', row[0], '@'); inp(ws, r, 'B', row[1]); inp(ws, r, 'C', row[2])
    dv_list(ws, '店铺回款,技术服务费,平台补贴,体验计划,售后补偿,其他收入,其他费用,提现,保证金', f'C{MAP0}:C{MAP1}')
    # -- 费用项目
    head(ws, 4, 'G', '费用项目')
    for i, r in enumerate(range(EXP0, EXP1 + 1)):
        inp(ws, r, 'G', d['exp'][i] if i < len(d['exp']) else None)
    # -- 往来单位
    heads(ws, 4, 'I', ['往来单位名称', '类型', '所属店铺/渠道', '期初应付', '期初应收', '备注'])
    for i, r in enumerate(range(PTY0, PTY1 + 1)):
        row = d['pty'][i] if i < len(d['pty']) else (None,) * 6
        inp(ws, r, 'I', row[0]); inp(ws, r, 'J', row[1]); inp(ws, r, 'K', row[2])
        inp(ws, r, 'L', row[3], MONEY); inp(ws, r, 'M', row[4], MONEY); inp(ws, r, 'N', row[5])
    dv_list(ws, '供应商,客户,供应商+客户,其他', f'J{PTY0}:J{PTY1}')
    dv_list(ws, '=L_店铺', f'K{PTY0}:K{PTY1}')
    # -- 商品
    heads(ws, 4, 'P', ['商品名称', '品牌', '型号', '期初单价'])
    for k, c in enumerate(PRD_WH_COLS):
        head(ws, 4, c, f'="期初数量"&CHAR(10)&IF({dp}$M${WH0 + k}="","（仓库{k + 1}）",{dp}$M${WH0 + k})')
    heads(ws, 4, 'X', ['期初数量合计', '期初金额', '采购数量', '采购金额', '加权单价'])
    cg = q(CG)
    for i, r in enumerate(range(PRD0, PRD1 + 1)):
        row = d['prd'][i] if i < len(d['prd']) else (None,) * 5
        name, brand, model, qty, price = row
        inp(ws, r, 'P', name); inp(ws, r, 'Q', brand); inp(ws, r, 'R', model)
        inp(ws, r, 'S', price, MONEY)
        inp(ws, r, 'T', qty, QTY)
        for c in PRD_WH_COLS[1:]:
            inp(ws, r, c, None, QTY)
        auto(ws, r, 'X', f'=IF(P{r}="","",N(T{r})+N(U{r})+N(V{r})+N(W{r}))', QTY)
        auto(ws, r, 'Y', f'=IF(P{r}="","",ROUND(N(X{r})*N(S{r}),2))', MONEY)
        auto(ws, r, 'Z', f'=IF(P{r}="","",SUMIFS({cg}${CGc["qty"]}$4:${CGc["qty"]}${CG1},{cg}${CGc["name"]}$4:${CGc["name"]}${CG1},P{r}))', QTY)
        auto(ws, r, 'AA', f'=IF(P{r}="","",SUMIFS({cg}${CGc["amt"]}$4:${CGc["amt"]}${CG1},{cg}${CGc["name"]}$4:${CGc["name"]}${CG1},P{r}))', MONEY)
        auto(ws, r, 'AB', f'=IF(P{r}="","",IF(N(X{r})+N(Z{r})>0,ROUND((N(Y{r})+N(AA{r}))/(N(X{r})+N(Z{r})),4),0))', MONEY)
    ws.row_dimensions[4].height = 30


# ---------------------------------------------------------------- 店铺仓库
def _dp(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, 'A076 店铺／渠道 · 仓库设置（录入本）', 'O')
    note(ws, '淡黄格手填、灰格自动。一行一个店铺：拼多多每个店铺一行，线下业务也占一行（名称就叫「线下」，平台选「线下」）。'
             '店铺名称就是各表下拉菜单里的名字，定了别改；真要改，用「查找替换」把整本里的旧名字一起换掉。'
             '新开拼多多店铺：这里加一行，再到「基础资料」资金账户加一个同名账户（类型选平台余额）。关店改状态为「已关店」，别删（以前的数还要用）。'
             '右边仓库名称要跟管家婆里的仓库名一模一样（采购、销售导出带仓库名）；仓库顺序别调（基础资料商品期初按这个顺序分仓）。', 'O', height=72)
    ws.freeze_panes = 'B5'
    widths(ws, {'A': 18, 'B': 10, 'C': 14, 'D': 9, 'E': 11, 'F': 11, 'G': 30, 'H': 22, 'I': 14, 'J': 14, 'K': 14,
                'L': 2, 'M': 16, 'N': 34, 'O': 12})
    heads(ws, 4, 'A', ['店铺／渠道名称', '平台', '发货仓库', '状态', '开店日期', '关店日期', '备注',
                       '余额账户', '当前店铺余额', '店铺保证金余额', '活动保证金余额'])
    heads(ws, 4, 'M', ['仓库名称\n（跟管家婆一样）', '说明', '营业中店铺数'])
    preset = {ST0: (STORE0, '拼多多', WH_MAIN, '营业中', '暂定名：改成实际店名；原来粘的拼多多数据都先算在这个店'),
              ST0 + 1: (OFFLINE, '线下', WH_MAIN, '营业中', '线下业务（管家婆里非拼多多客户的销售）')}
    jc, zj, bz = q(JC), q(ZJ), q(BZ)
    for r in range(ST0, ST1 + 1):
        p = preset.get(r, (None,) * 5)
        inp(ws, r, 'A', p[0]); inp(ws, r, 'B', p[1]); inp(ws, r, 'C', p[2]); inp(ws, r, 'D', p[3])
        inp(ws, r, 'E', None, DATE); inp(ws, r, 'F', None, DATE); inp(ws, r, 'G', p[4])
        auto(ws, r, 'H', f'=IF(A{r}="","",IF(B{r}="线下","（线下不用）",IF(ISNA(MATCH(A{r},{jc}$A${ACC0}:$A${ACC1},0)),'
                         f'"缺：去基础资料加同名账户",IF(INDEX({jc}$B${ACC0}:$B${ACC1},MATCH(A{r},{jc}$A${ACC0}:$A${ACC1},0))<>"平台余额",'
                         f'"有，类型要选平台余额","有"))))')
        auto(ws, r, 'I', f'=IF(OR(A{r}="",B{r}="线下"),"",IFERROR(INDEX({jc}$D${ACC0}:$D${ACC1},MATCH(A{r},{jc}$A${ACC0}:$A${ACC1},0)),""))', MONEY)
        for c, kind in (('J', '店铺保证金'), ('K', '活动保证金')):
            auto(ws, r, c, f'=IF(A{r}="","",{deposit_balance(f"$A{r}", kind, jc_ref="", bz_ref=bz, zj_ref=zj)})', MONEY)
    dv_list(ws, '拼多多,线下,其他平台', f'B{ST0}:B{ST1}')
    dv_list(ws, '=L_仓库', f'C{ST0}:C{ST1}')
    dv_list(ws, '营业中,已关店', f'D{ST0}:D{ST1}')
    whp = {WH0: (WH_MAIN, '其余店铺＋线下共用（管家婆里现在用的仓）'), WH0 + 1: (WH_2, '4 家店共用的仓：改成管家婆里的仓库名')}
    for r in range(WH0, WH1 + 1):
        p = whp.get(r, (None, None))
        inp(ws, r, 'M', p[0]); inp(ws, r, 'N', p[1])
        auto(ws, r, 'O', f'=IF(M{r}="","",COUNTIFS($C${ST0}:$C${ST1},M{r},$D${ST0}:$D${ST1},"<>已关店"))', INT)
    cf_bad(ws, f'H{ST0}:H{ST1}', f'LEFT(H{ST0},1)="缺"')
    cf_bad(ws, f'H{ST0}:H{ST1}', f'LEFT(H{ST0},2)="有，"')


def deposit_balance(store, kind, jc_ref, bz_ref, zj_ref, ym=None):
    """Formula text (no '=') for a store's deposit balance of one kind; optional month filter on both ledgers."""
    def bzs(biz):
        extra = f',{bz_ref}${BZc["ym"]}$4:${BZc["ym"]}${BZ1},{ym}' if ym else ''
        return (f'SUMIFS({bz_ref}${BZc["amt"]}$4:${BZc["amt"]}${BZ1},{bz_ref}${BZc["store"]}$4:${BZc["store"]}${BZ1},{store},'
                f'{bz_ref}${BZc["kind"]}$4:${BZc["kind"]}${BZ1},"{kind}",{bz_ref}${BZc["biz"]}$4:${BZc["biz"]}${BZ1},"{biz}"{extra})')

    def zjs(colkey):
        extra = f',{zj_ref}${ZJc["ym"]}$4:${ZJc["ym"]}${ZJ1},{ym}' if ym else ''
        return (f'SUMIFS({zj_ref}${ZJc[colkey]}$4:${ZJc[colkey]}${ZJ1},{zj_ref}${ZJc["cat"]}$4:${ZJc["cat"]}${ZJ1},"{kind}",'
                f'{zj_ref}${ZJc["store"]}$4:${ZJc["store"]}${ZJ1},{store}{extra})')
    return f'{bzs("期初")}+{zjs("out")}+{bzs("其他增加")}-{zjs("inc")}-{bzs("其他减少")}-{bzs("扣款")}'


# ---------------------------------------------------------------- 资金台帐
def _zj(ws, d):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, 'A076 资金台帐（银行／微信／支付宝／各拼多多店铺余额 混合录入）', 'Q')
    note(ws, '一行一笔，按日期先后往下记（余额按行顺序累计）。收入、支出只填一边。内部转账（店铺提现到招行、微信转招行等）：账户填转出方、支出填金额、对方账户填转入方，一行就够。'
             '往来款选往来单位，费用支出选费用项目；费用是哪个店铺的就在 F 列选店铺（公共的不填）。'
             '交／退保证金：收支类别选「店铺保证金」或「活动保证金」，F 列一定要选店铺（交的记支出、退回的记收入）；平台从保证金里扣的不动钱，记在「保证金台账」。'
             '灰色列自动算。店铺余额账户的余额＝期初＋台帐＋该店账务明细（不含提现、保证金）到当天。', 'Q', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 14, 'C': 11, 'D': 20, 'E': 11, 'F': 12, 'G': 26, 'H': 13, 'I': 13, 'J': 14, 'K': 20,
                'L': 14, 'M': 24, 'N': 8, 'O': 8, 'P': 10, 'Q': 10})
    heads(ws, 3, 'A', ['日期', '账户', '收支类别', '往来单位', '费用项目', '店铺/渠道\n(可不填)', '摘要', '收入', '支出',
                       '对方账户\n(内部转账填)', '备注', '本账户余额', '问题提示', '属性', '年月', '账户类型', '对方账户类型'])
    jc, zw, dp = q(JC), q(ZW), q(DP)
    # map old columns A..J -> new
    newpos = ['A', 'B', 'C', 'D', 'E', 'G', 'H', 'I', 'J', 'K']
    fmts = {'A': DATE, 'H': MONEY, 'I': MONEY}
    acc_rng = f'{jc}$A${ACC0}:$A${ACC1}'
    for idx, r in enumerate(range(R0, ZJ1 + 1)):
        src = d['zj'][idx] if idx < len(d['zj']) else None
        for c in 'ABCDEFGHIJK':
            inp(ws, r, c, None, fmts.get(c))
        if src:
            for j, v in enumerate(src):
                if v not in (None, ''):
                    ws[f'{newpos[j]}{r}'].value = v
        bal = (f'INDEX({jc}$C${ACC0}:$C${ACC1},MATCH($B{r},{acc_rng},0))'
               f'+SUMIFS($H$4:$H{r},$B$4:$B{r},$B{r})-SUMIFS($I$4:$I{r},$B$4:$B{r},$B{r})'
               f'+SUMIFS($I$4:$I{r},$J$4:$J{r},$B{r})-SUMIFS($H$4:$H{r},$J$4:$J{r},$B{r})'
               f'+IF($P{r}="平台余额",SUMIFS({zw}${ZWc["net"]}$4:${ZWc["net"]}${ZW1},{zw}${ZWc["store"]}$4:${ZWc["store"]}${ZW1},$B{r},'
               f'{zw}${ZWc["pl"]}$4:${ZWc["pl"]}${ZW1},"<>提现",{zw}${ZWc["pl"]}$4:${ZWc["pl"]}${ZW1},"<>保证金",'
               f'{zw}${ZWc["time"]}$4:${ZWc["time"]}${ZW1},"<"&(INT(N($A{r}))+1)),0)')
        auto(ws, r, 'L', f'=IF($B{r}="","",IFERROR({bal},""))', MONEY)
        tip = (f'=IF(AND($A{r}="",$B{r}="",N($H{r})=0,N($I{r})=0),"",IF(NOT(ISNUMBER($A{r})),"日期没填或不是日期",'
               f'IF($B{r}="","缺账户",IF(ISNA(MATCH($B{r},{acc_rng},0)),"账户不在基础资料",IF($C{r}="","缺收支类别",'
               f'IF($N{r}="?","类别不在基础资料",IF(AND(N($H{r})<>0,N($I{r})<>0),"收入、支出只填一边",'
               f'IF(N($H{r})+N($I{r})=0,"缺金额",IF(AND($N{r}="内部转账",$J{r}=""),"内部转账要填对方账户",'
               f'IF(AND($J{r}<>"",$J{r}=$B{r}),"对方账户不能是本账户",IF(AND($J{r}<>"",ISNA(MATCH($J{r},{acc_rng},0))),"对方账户不在基础资料",'
               f'IF(AND($N{r}="往来",$D{r}=""),"往来款要选往来单位",IF(AND($N{r}="保证金",$F{r}=""),"保证金要在 F 列选店铺",'
               f'IF(AND($F{r}<>"",ISNA(MATCH($F{r},{dp}$A${ST0}:$A${ST1},0))),"店铺不在店铺仓库表",'
               f'IF(AND($N{r}="支出",$E{r}=""),"支出最好选费用项目",IF(N($L{r})<0,"余额为负：期初没填或漏记收入",""))))))))))))))))')
        auto(ws, r, 'M', tip)
        auto(ws, r, 'N', f'=IF($C{r}="","",IFERROR(INDEX({jc}$B${CAT0}:$B${CAT1},MATCH($C{r},{jc}$A${CAT0}:$A${CAT1},0)),"?"))')
        auto(ws, r, 'O', f'=IF(ISNUMBER($A{r}),YEAR($A{r})*100+MONTH($A{r}),"")', INT)
        auto(ws, r, 'P', f'=IF($B{r}="","",IFERROR(INDEX({jc}$B${ACC0}:$B${ACC1},MATCH($B{r},{acc_rng},0)),""))')
        auto(ws, r, 'Q', f'=IF($J{r}="","",IFERROR(INDEX({jc}$B${ACC0}:$B${ACC1},MATCH($J{r},{acc_rng},0)),""))')
    ws.auto_filter.ref = f'A3:Q{ZJ1}'
    dv_list(ws, '=L_账户', f'B{R0}:B{ZJ1}')
    dv_list(ws, '=L_账户', f'J{R0}:J{ZJ1}')
    dv_list(ws, '=L_类别', f'C{R0}:C{ZJ1}')
    dv_list(ws, '=L_往来', f'D{R0}:D{ZJ1}')
    dv_list(ws, '=L_费用', f'E{R0}:E{ZJ1}')
    dv_list(ws, '=L_店铺', f'F{R0}:F{ZJ1}')
    cf_bad(ws, f'M{R0}:M{ZJ1}', f'AND($M{R0}<>"",LEFT($M{R0},2)<>"支出")')


# ---------------------------------------------------------------- 保证金台账
def _bz(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, 'A076 保证金台账（店铺保证金／活动保证金：期初、扣款、调整）', 'K')
    note(ws, '交保证金、退保证金是钱的进出，记在「资金台帐」（收支类别选店铺保证金／活动保证金，F 列选店铺），这里不用再记。'
             '这里只记不动钱的：① 9/1 记账以前已经交的，用「期初」记一笔余额（日期填 9/1）；② 平台从保证金里扣的（违规罚款、消费者赔付），用「扣款」记；'
             '③ 其他调整（例如股东个人代交、两种保证金互转）用「其他增加／其他减少」。'
             '右边余额＝期初＋缴纳－退还－扣款（含资金台帐里的缴纳、退还，到当天）。各店余额在「店铺仓库」表和报表本「保证金」看。', 'K', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 16, 'C': 12, 'D': 10, 'E': 13, 'F': 12, 'G': 30, 'H': 20, 'I': 26, 'J': 8, 'K': 14})
    heads(ws, 3, 'A', ['日期', '店铺', '保证金类型', '业务', '金额', '扣款原因', '摘要', '备注', '问题提示', '年月', '本店本类余额'])
    dp, zj = q(DP), q(ZJ)
    for r in range(R0, BZ1 + 1):
        inp(ws, r, 'A', None, DATE)
        for c in 'BCD':
            inp(ws, r, c)
        inp(ws, r, 'E', None, MONEY)
        for c in 'FGH':
            inp(ws, r, c)
        auto(ws, r, 'I', f'=IF(AND($A{r}="",$B{r}="",N($E{r})=0),"",IF(NOT(ISNUMBER($A{r})),"日期没填或不是日期",IF($B{r}="","缺店铺",'
                         f'IF(ISNA(MATCH($B{r},{dp}$A${ST0}:$A${ST1},0)),"店铺不在店铺仓库表",IF($C{r}="","缺保证金类型",'
                         f'IF($D{r}="","缺业务（期初/扣款/其他增加/其他减少）",IF(N($E{r})<=0,"金额填正数",'
                         f'IF(AND($D{r}="扣款",$F{r}=""),"扣款最好选扣款原因",IF(N($K{r})<0,"余额为负：期初没填或扣款记错","")))))))))')
        auto(ws, r, 'J', f'=IF(ISNUMBER($A{r}),YEAR($A{r})*100+MONTH($A{r}),"")', INT)

        def own(biz):
            return f'SUMIFS($E$4:$E{r},$B$4:$B{r},$B{r},$C$4:$C{r},$C{r},$D$4:$D{r},"{biz}")'
        cut = f'"<"&(INT(N($A{r}))+1)'
        zjs = (f'SUMIFS({zj}${ZJc["out"]}$4:${ZJc["out"]}${ZJ1},{zj}${ZJc["cat"]}$4:${ZJc["cat"]}${ZJ1},$C{r},{zj}${ZJc["store"]}$4:${ZJc["store"]}${ZJ1},$B{r},{zj}${ZJc["date"]}$4:${ZJc["date"]}${ZJ1},{cut})'
               f'-SUMIFS({zj}${ZJc["inc"]}$4:${ZJc["inc"]}${ZJ1},{zj}${ZJc["cat"]}$4:${ZJc["cat"]}${ZJ1},$C{r},{zj}${ZJc["store"]}$4:${ZJc["store"]}${ZJ1},$B{r},{zj}${ZJc["date"]}$4:${ZJc["date"]}${ZJ1},{cut})')
        auto(ws, r, 'K', f'=IF(OR($B{r}="",$C{r}=""),"",{own("期初")}+{own("其他增加")}-{own("扣款")}-{own("其他减少")}+{zjs})', MONEY)
    ws.auto_filter.ref = f'A3:K{BZ1}'
    dv_list(ws, '=L_店铺', f'B{R0}:B{BZ1}')
    dv_list(ws, '店铺保证金,活动保证金', f'C{R0}:C{BZ1}')
    dv_list(ws, '期初,扣款,其他增加,其他减少', f'D{R0}:D{BZ1}')
    dv_list(ws, '违规罚款,消费者赔付,其他', f'F{R0}:F{BZ1}')
    cf_bad(ws, f'I{R0}:I{BZ1}', f'AND($I{R0}<>"",LEFT($I{R0},2)<>"扣款")')


# ---------------------------------------------------------------- 采购入库
def _cg(ws, d):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, 'A076 采购入库（直接粘管家婆「商品采购明细查询」）', 'W')
    note(ws, '管家婆导出后，从明细第 1 行（表头下一行）复制到最后一行明细（合计行可以不要），粘到 A4（接着上次的往下粘）。A～R 列跟管家婆导出一模一样；'
             'S 列起是灰色自动列，别粘过去。采购退货在管家婆导出里是负数，原样粘。新商品要先在基础资料加上，库存表才算得到。'
             '仓库（E 列）就是入哪个仓，名字要跟「店铺仓库」表里的一样，库存按仓库分开算。', 'W')
    ws.freeze_panes = 'C4'
    w = dict(d['widths']['采购入库'])
    w.update({'W': 22})
    widths(ws, w)
    heads(ws, 3, 'A', d['heads']['采购入库'] + ['日期', '年月', '数量(数)', '金额(数)', '问题提示'])
    jc, dp = q(JC), q(DP)
    fm = d['fmt']['采购入库']
    for idx, r in enumerate(range(R0, CG1 + 1)):
        src = d['cg'][idx] if idx < len(d['cg']) else None
        for j in range(18):
            c = inp(ws, r, j + 1, fmt=fm[j] if fm[j] != 'General' else None)
            if src and src[j] not in (None, ''):
                c.value = src[j]
        auto(ws, r, 'S', f'=IF(B{r}="","",IFERROR(INT(--B{r}),IFERROR(DATE(LEFT(B{r},4),MID(B{r},6,2),MID(B{r},9,2)),"")))', DATE)
        auto(ws, r, 'T', f'=IF(S{r}="","",YEAR(S{r})*100+MONTH(S{r}))', INT)
        auto(ws, r, 'U', f'=IF(S{r}="",0,IFERROR(--N{r},0))', QTY)
        auto(ws, r, 'V', f'=IF(S{r}="",0,IFERROR(--Q{r},0))', MONEY)
        auto(ws, r, 'W', f'=IF(S{r}="","",IF(I{r}="","缺商品名称",IF(ISNA(MATCH(I{r},{jc}$P${PRD0}:$P${PRD1},0)),"商品不在基础资料",'
                         f'IF(ISNA(MATCH(D{r},{jc}$I${PTY0}:$I${PTY1},0)),"供应商不在基础资料",'
                         f'IF(ISNA(MATCH(E{r},{dp}$M${WH0}:$M${WH1},0)),"仓库不在店铺仓库表",'
                         f'IF(ABS(U{r}*IFERROR(--P{r},0)-V{r})>1,"数量×单价≠金额",""))))))')
    ws.auto_filter.ref = f'A3:W{CG1}'
    cf_bad(ws, f'W{R0}:W{CG1}', f'$W{R0}<>""')


# ---------------------------------------------------------------- 销售出库
def _xs(ws, d):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, 'A076 销售出库（直接粘管家婆「销售明细查询-按商品统计」）', 'X')
    note(ws, '管家婆导出后，从明细第 1 行复制到最后一行明细，粘到 A4（接着上次的往下粘；A～M 跟导出一样；导出里第 14 列是空的，粘过来落在 N 列也没关系）。'
             'N 列「店铺/渠道」可以不填：按基础资料往来单位的「所属店铺/渠道」自动分；拼多多的单分不出店铺，问题提示会提醒，就在 N 列选。'
             '仓库（G 列）是从哪个仓发的货。O 列起灰色自动（含销售成本＝数量×加权单价）。', 'X')
    ws.freeze_panes = 'C4'
    w = dict(d['widths']['销售出库'])
    w.update({'N': 12, 'O': 12, 'P': 8, 'Q': 12, 'R': 11, 'S': 8, 'T': 11, 'U': 13, 'V': 12, 'W': 13, 'X': 30})
    widths(ws, w)
    heads(ws, 3, 'A', d['heads']['销售出库'] + ['店铺/渠道\n(可不填)', '店铺/渠道', '渠道', '仓库', '日期', '年月',
                                              '数量(数)', '金额(数)', '成本单价', '销售成本', '问题提示'])
    jc, dp = q(JC), q(DP)
    fm = d['fmt']['销售出库']
    pty = f'{jc}$I${PTY0}:$I${PTY1}'
    ptyk = f'{jc}$K${PTY0}:$K${PTY1}'
    stn = f'{dp}$A${ST0}:$A${ST1}'
    for idx, r in enumerate(range(R0, XS1 + 1)):
        src = d['xs'][idx] if idx < len(d['xs']) else None
        for j in range(14):
            c = inp(ws, r, j + 1, fmt=fm[j] if fm[j] != 'General' else None)
            if src and src[j] not in (None, ''):
                c.value = src[j]
        k_of = f'INDEX({ptyk},MATCH($B{r},{pty},0))'
        auto(ws, r, 'O', f'=IF(R{r}="","",IF($N{r}<>"",$N{r},IF(IFERROR({k_of},"")<>"",{k_of},IF(ISNUMBER(FIND("拼多多",$B{r})),"","{OFFLINE}"))))')
        auto(ws, r, 'P', f'=IF(R{r}="","",IF(O{r}="","拼多多",IFERROR(INDEX({dp}$B${ST0}:$B${ST1},MATCH(O{r},{stn},0)),"?")))')
        auto(ws, r, 'Q', f'=IF(R{r}="","",IF($G{r}<>"",$G{r},IFERROR(INDEX({dp}$C${ST0}:$C${ST1},MATCH(O{r},{stn},0)),"")))')
        auto(ws, r, 'R', f'=IF(C{r}="","",IFERROR(INT(--C{r}),IFERROR(DATE(LEFT(C{r},4),MID(C{r},6,2),MID(C{r},9,2)),"")))', DATE)
        auto(ws, r, 'S', f'=IF(R{r}="","",YEAR(R{r})*100+MONTH(R{r}))', INT)
        auto(ws, r, 'T', f'=IF(R{r}="",0,IFERROR(--J{r},0))', QTY)
        auto(ws, r, 'U', f'=IF(R{r}="",0,IFERROR(--M{r},0))', MONEY)
        auto(ws, r, 'V', f'=IF(R{r}="","",IFERROR(INDEX({jc}$AB${PRD0}:$AB${PRD1},MATCH($H{r},{jc}$P${PRD0}:$P${PRD1},0)),0))', MONEY)
        auto(ws, r, 'W', f'=IF(R{r}="",0,N(T{r})*N(V{r}))', MONEY)
        auto(ws, r, 'X', f'=IF(R{r}="","",IF(H{r}="","缺商品名称",IF(ISNA(MATCH(H{r},{jc}$P${PRD0}:$P${PRD1},0)),"商品不在基础资料",'
                         f'IF(ISNA(MATCH(B{r},{pty},0)),"客户不在基础资料",IF(O{r}="","拼多多的单要分店铺：N 列选，或在往来单位填所属店铺",'
                         f'IF(P{r}="?","店铺不在店铺仓库表",IF(ISNA(MATCH(Q{r},{dp}$M${WH0}:$M${WH1},0)),"仓库不在店铺仓库表",'
                         f'IF(Q{r}<>IFERROR(INDEX({dp}$C${ST0}:$C${ST1},MATCH(O{r},{stn},0)),Q{r}),"提醒：发货仓库跟店铺设的不一样",""))))))))')
    ws.auto_filter.ref = f'A3:X{XS1}'
    dv_list(ws, '=L_店铺', f'N{R0}:N{XS1}')
    cf_bad(ws, f'X{R0}:X{XS1}', f'AND($X{R0}<>"",LEFT($X{R0},2)<>"提醒")')


# ---------------------------------------------------------------- 仓库调拨
def _db(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, 'A076 仓库调拨（两个仓之间调货）', 'I')
    note(ws, '从一个仓调货到另一个仓时记一行（照管家婆调拨单填）：日期、商品、数量、调出仓库、调入仓库。只影响分仓库存，不影响成本和利润。'
             '商品名称要跟基础资料一样（可以下拉选）。', 'I', height=36)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 18, 'C': 44, 'D': 10, 'E': 14, 'F': 14, 'G': 24, 'H': 8, 'I': 26})
    heads(ws, 3, 'A', ['日期', '单据编号', '商品名称', '数量', '调出仓库', '调入仓库', '备注', '年月', '问题提示'])
    jc, dp = q(JC), q(DP)
    whr = f'{dp}$M${WH0}:$M${WH1}'
    for r in range(R0, DB1 + 1):
        inp(ws, r, 'A', None, DATE)
        for c in 'BC':
            inp(ws, r, c)
        inp(ws, r, 'D', None, QTY)
        for c in 'EFG':
            inp(ws, r, c)
        auto(ws, r, 'H', f'=IF(ISNUMBER($A{r}),YEAR($A{r})*100+MONTH($A{r}),"")', INT)
        auto(ws, r, 'I', f'=IF(AND($A{r}="",$C{r}="",N($D{r})=0),"",IF(NOT(ISNUMBER($A{r})),"日期没填或不是日期",IF($C{r}="","缺商品名称",'
                         f'IF(ISNA(MATCH($C{r},{jc}$P${PRD0}:$P${PRD1},0)),"商品不在基础资料",IF(N($D{r})<=0,"数量填正数",'
                         f'IF(OR($E{r}="",$F{r}=""),"调出、调入仓库都要选",IF($E{r}=$F{r},"调出、调入不能是同一个仓",'
                         f'IF(OR(ISNA(MATCH($E{r},{whr},0)),ISNA(MATCH($F{r},{whr},0))),"仓库不在店铺仓库表",""))))))))')
    ws.auto_filter.ref = f'A3:I{DB1}'
    dv_list(ws, '=L_商品', f'C{R0}:C{DB1}')
    dv_list(ws, '=L_仓库', f'E{R0}:F{DB1}')
    cf_bad(ws, f'I{R0}:I{DB1}', f'$I{R0}<>""')


# ---------------------------------------------------------------- 粘贴_账务明细
def _zw(ws, d):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, 'A076 拼多多店铺账务明细（直接粘拼多多导出，各店铺都粘这一张）', 'X')
    note(ws, '各店铺拼多多后台「账务明细」导出后，从「商户订单号」表头下一行复制到最后（#支出合计、#收入合计、#总计 那几行一起粘，用来核对），接着上次的往下粘到 A 列。'
             '每粘一批（一个店铺一次导出），在这批第一行的 H 列选店铺，下面同一批自动跟着（到「#总计」那行为止，下一批要重新选）。'
             '逐单核对技术服务费要跨月，所以最近几个月都留着。I 列起灰色自动，别粘过去；问题提示有字就是那行要处理。', 'X', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 24, 'B': 17, 'C': 12, 'D': 12, 'E': 11, 'F': 40, 'G': 30, 'H': 13, 'I': 12, 'J': 16, 'K': 8,
                'L': 12, 'M': 12, 'N': 14, 'O': 11, 'P': 19, 'Q': 10, 'R': 10, 'S': 9, 'T': 18, 'U': 7,
                'V': 18, 'W': 7, 'X': 30})
    heads(ws, 3, 'A', d['heads']['粘贴_账务明细'] + ['店铺\n(每批第一行选)', '店铺', '时间', '年月', '#总计', '净额', '归到',
                                                  '利润表归类', '批次号', '百亿·实扣', '百亿·已返还', '百亿·扣回', '百亿·状态',
                                                  '百亿问题序号', '批次结论', '批次问题序号', '问题提示'])
    jc, dp, yx, fh = q(JC), q(DP), q(YX), q(FH)
    fm = d['fmt']['粘贴_账务明细']
    mp = lambda col: f'{jc}${col}${MAP0}:${col}${MAP1}'
    fh_amt = f'{fh}${FHc["amt"]}$4:${FHc["amt"]}${FH1}'
    fh_orig = f'{fh}${FHc["orig"]}$4:${FHc["orig"]}${FH1}'
    fh_kind = f'{fh}${FHc["kind"]}$4:${FHc["kind"]}${FH1}'
    fh_b = f'{fh}${FHc["batch"]}$4:${FHc["batch"]}${FH1}'
    yx_b = f'{yx}${YXc["batch"]}$4:${YXc["batch"]}${YX1}'
    yx_s = f'{yx}${YXc["settle"]}$4:${YXc["settle"]}${YX1}'
    for idx, r in enumerate(range(R0, ZW1 + 1)):
        src = d['zw'][idx] if idx < len(d['zw']) else None
        for j in range(7):
            cc = inp(ws, r, j + 1, fmt=fm[j] if fm[j] != 'General' else None)
            if src and src[j] not in (None, ''):
                cc.value = src[j]
        inp(ws, r, 'H', STORE0 if (r == R0 and d['zw']) else None)
        p = r - 1
        if r == R0:
            auto(ws, r, 'I', f'=IF($H{r}<>"",$H{r},"")')
        else:
            auto(ws, r, 'I', f'=IF($H{r}<>"",$H{r},IF(LEFT($A{p},3)="#总计","",$I{p}))')
        auto(ws, r, 'J', f'=IF(ISNUMBER(B{r}),B{r},IF(B{r}="","",IFERROR(--B{r},"")))', DATETIME_M)
        auto(ws, r, 'K', f'=IF(J{r}<>"",YEAR(J{r})*100+MONTH(J{r}),N(K{p}))', INT)
        auto(ws, r, 'L', f'=IF(LEFT(A{r},3)="#总计",IFERROR(--SUBSTITUTE(MID(A{r},5,99),"元",""),""),"")', MONEY)
        auto(ws, r, 'M', f'=IF(J{r}="",0,IFERROR(--C{r},0)+IFERROR(--D{r},0))', MONEY)
        auto(ws, r, 'N', f'=IF(J{r}="","",IFERROR(INDEX({mp("B")},MATCH(LEFT(G{r},7),{mp("A")},0)),"其他未归类"))')
        auto(ws, r, 'O', f'=IF(J{r}="","",IFERROR(INDEX({mp("C")},MATCH(LEFT(G{r},7),{mp("A")},0)),"其他费用"))')
        auto(ws, r, 'P', f'=IF(J{r}="","",IFERROR(MID(F{r},FIND("BO",F{r}),17),""))')
        auto(ws, r, 'Q', f'=IF(AND(N{r}="百亿补贴技术服务费",M{r}<0),-SUMIFS($M$4:$M${ZW1},$A$4:$A${ZW1},$A{r},$N$4:$N${ZW1},"百亿补贴技术服务费"),"")', MONEY)
        auto(ws, r, 'R', f'=IF(Q{r}="","",SUMIFS({fh_amt},{fh_orig},$A{r},{fh_kind},"返还"))', MONEY)
        auto(ws, r, 'S', f'=IF(Q{r}="","",SUMIFS({fh_amt},{fh_orig},$A{r},{fh_kind},"扣回"))', MONEY)
        auto(ws, r, 'T', f'=IF(Q{r}="","",IF(Q{r}<0.005,"订单已退款，百亿费已原路退回，不用返",IF(R{r}+S{r}>=Q{r}-0.01,"已返还",'
                         f'IF(S{r}<0,"返了又扣回(-t01)，问客服",IF(R{r}>0,"少返 "&TEXT(Q{r}-R{r}-S{r},"0.00"),"扣了还没返")))))')
        auto(ws, r, 'U', f'=N(U{p})+AND(T{r}<>"",OR(T{r}="扣了还没返",LEFT(T{r},2)="少返",LEFT(T{r},2)="返了"))', INT)
        auto(ws, r, 'V', f'=IF(P{r}="","",IF(COUNTIFS({yx_b},P{r})+COUNTIFS({fh_b},P{r})=0,"对账单里没有这批明细",'
                         f'IF(ABS(M{r}-SUMIFS({yx_s},{yx_b},P{r})-SUMIFS({fh_amt},{fh_b},P{r}))<0.01,"对上","金额对不上")))')
        auto(ws, r, 'W', f'=N(W{p})+AND(V{r}<>"",V{r}<>"对上")', INT)
        auto(ws, r, 'X', f'=IF(J{r}="","",IF(I{r}="","这批没选店铺：在这批第一行 H 列选",'
                         f'IF(ISNA(MATCH(I{r},{dp}$A${ST0}:$A${ST1},0)),"店铺不在店铺仓库表",'
                         f'IF(N{r}="其他未归类","新账务类型：去基础资料对照表加上",""))))')
    ws.auto_filter.ref = f'A3:X{ZW1}'
    dv_list(ws, '=L_店铺', f'H{R0}:H{ZW1}')
    cf_bad(ws, f'X{R0}:X{ZW1}', f'$X{R0}<>""')
    cf_bad(ws, f'T{R0}:T{ZW1}', f'OR(T{R0}="扣了还没返",LEFT(T{R0},2)="少返",LEFT(T{R0},2)="返了")')
    cf_bad(ws, f'V{R0}:V{ZW1}', f'AND(V{R0}<>"",V{R0}<>"对上")')


# ---------------------------------------------------------------- 粘贴_营销活动
def _yx(ws, d):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, 'A076 拼多多营销活动结算对账单（直接粘，各店铺都粘这一张）', 'X')
    note(ws, '拼多多后台导出的「营销活动结算」对账单，从表头下一行起粘到 A 列，多次导出接着往下粘（同一单别重复粘）。'
             '店铺自动从账务明细按订单号／批次号对出来；对不出来（那个月账务明细还没粘）才在 M 列手选。'
             '公式：应结＝成本金额（报名价）－商品售价（活动价）＋备注里的「补贴优惠券X元」，跟「结算总金额」比；'
             '每批合计跟账务明细里的补贴汇入比（批次结论，只写在每批第一行）。', 'X')
    ws.freeze_panes = 'B4'
    w = dict(d['widths']['粘贴_营销活动'])
    w.update({'M': 12, 'N': 12, 'O': 11, 'P': 9, 'Q': 11, 'R': 10, 'S': 8, 'T': 7, 'U': 7, 'V': 12, 'W': 24, 'X': 7})
    widths(ws, w)
    heads(ws, 3, 'A', d['heads']['粘贴_营销活动'] + ['店铺\n(对不出来才选)', '店铺', '结算额(数)', '补贴券', '应结', '差额', '结论',
                                                  '批次序号', '不一致序号', '批次合计', '批次结论', '批次问题序号'])
    zw, fh = q(ZW), q(FH)
    fm = d['fmt']['粘贴_营销活动']
    zw_store = f'{zw}${ZWc["store"]}$4:${ZWc["store"]}${ZW1}'
    zw_order = f'{zw}${ZWc["order"]}$4:${ZWc["order"]}${ZW1}'
    zw_batch = f'{zw}${ZWc["batch"]}$4:${ZWc["batch"]}${ZW1}'
    zw_net = f'{zw}${ZWc["net"]}$4:${ZWc["net"]}${ZW1}'
    fh_amt = f'{fh}${FHc["amt"]}$4:${FHc["amt"]}${FH1}'
    fh_b = f'{fh}${FHc["batch"]}$4:${FHc["batch"]}${FH1}'
    for idx, r in enumerate(range(R0, YX1 + 1)):
        src = d['yx'][idx] if idx < len(d['yx']) else None
        for j in range(12):
            cc = inp(ws, r, j + 1, fmt=fm[j] if fm[j] != 'General' else None)
            if src and src[j] not in (None, ''):
                cc.value = src[j]
        inp(ws, r, 'M', d['yx_store'][idx] if idx < len(d['yx_store']) else None)
        p = r - 1
        auto(ws, r, 'N', f'=IF(A{r}="","",IF($M{r}<>"",$M{r},IFERROR(INDEX({zw_store},MATCH($A{r},{zw_order},0)),'
                         f'IFERROR(INDEX({zw_store},MATCH($I{r},{zw_batch},0)),""))))')
        auto(ws, r, 'O', f'=IF(A{r}="","",IFERROR(--H{r},0))', MONEY)
        auto(ws, r, 'P', f'=IF(A{r}="","",IFERROR(--MID(L{r},FIND("补贴优惠券",L{r})+5,FIND("元",L{r},FIND("补贴优惠券",L{r}))-FIND("补贴优惠券",L{r})-5),0))', MONEY)
        auto(ws, r, 'Q', f'=IF(A{r}="","",IFERROR(--G{r},0)-IFERROR(--F{r},0)+P{r})', MONEY)
        auto(ws, r, 'R', f'=IF(A{r}="","",ROUND(O{r}-Q{r},2))', MONEY)
        auto(ws, r, 'S', f'=IF(A{r}="","",IF(ABS(R{r})<0.005,"对","不一致"))')
        auto(ws, r, 'T', f'=N(T{p})+IF(I{r}="",0,IF(MATCH(I{r},$I$4:$I${YX1},0)=ROW()-3,1,0))', INT)
        auto(ws, r, 'U', f'=N(U{p})+(S{r}="不一致")', INT)
        auto(ws, r, 'V', f'=IF(OR(I{r}="",T{r}=N(T{p})),"",SUMIFS($O$4:$O${YX1},$I$4:$I${YX1},I{r})+SUMIFS({fh_amt},{fh_b},I{r}))', MONEY)
        auto(ws, r, 'W', f'=IF(V{r}="","",IF(COUNTIFS({zw_batch},I{r})=0,"账务明细里还没到账（看结算时间，粘那个月的账务明细）",'
                         f'IF(ABS(SUMIFS({zw_net},{zw_batch},I{r})-V{r})<0.01,"对上","金额对不上")))')
        auto(ws, r, 'X', f'=N(X{p})+AND(W{r}<>"",W{r}<>"对上")', INT)
    ws.auto_filter.ref = f'A3:X{YX1}'
    dv_list(ws, '=L_店铺', f'M{R0}:M{YX1}')
    cf_bad(ws, f'S{R0}:S{YX1}', f'S{R0}="不一致"')
    cf_bad(ws, f'W{R0}:W{YX1}', f'AND(W{R0}<>"",W{R0}<>"对上")')


# ---------------------------------------------------------------- 粘贴_服务费返还
def _fh(ws, d):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, 'A076 拼多多技术服务费返还账单（直接粘，各店铺都粘这一张）', 'X')
    note(ws, '拼多多后台导出的「服务费结算／技术服务费返还」账单，从表头下一行起粘到 A 列，多批接着往下粘。'
             '店铺自动从账务明细按订单号／批次号对出来，对不出来才在 M 列手选。订单号带「-t01」的是返了又扣回（负数）。'
             '每单应返＝百亿补贴技术服务费（订单价×1.4%）；逐单跟账务明细里扣的费对，在报表本「技术服务费核对」看。', 'X')
    ws.freeze_panes = 'B4'
    w = dict(d['widths']['粘贴_服务费返还'])
    w.update({'M': 12, 'N': 12, 'O': 10, 'P': 24, 'Q': 9, 'R': 9, 'S': 11, 'T': 7, 'U': 7, 'V': 12, 'W': 24, 'X': 7})
    widths(ws, w)
    heads(ws, 3, 'A', d['heads']['粘贴_服务费返还'] + ['店铺\n(对不出来才选)', '店铺', '金额(数)', '原订单号', '返还/扣回',
                                                    '账务明细里有这单', '返还÷1.4%\n=订单价', '批次序号', '扣回序号',
                                                    '批次合计', '批次结论', '批次问题序号'])
    zw, yx = q(ZW), q(YX)
    fm = d['fmt']['粘贴_服务费返还']
    zw_store = f'{zw}${ZWc["store"]}$4:${ZWc["store"]}${ZW1}'
    zw_order = f'{zw}${ZWc["order"]}$4:${ZWc["order"]}${ZW1}'
    zw_batch = f'{zw}${ZWc["batch"]}$4:${ZWc["batch"]}${ZW1}'
    zw_net = f'{zw}${ZWc["net"]}$4:${ZWc["net"]}${ZW1}'
    yx_s = f'{yx}${YXc["settle"]}$4:${YXc["settle"]}${YX1}'
    yx_b = f'{yx}${YXc["batch"]}$4:${YXc["batch"]}${YX1}'
    for idx, r in enumerate(range(R0, FH1 + 1)):
        src = d['fh'][idx] if idx < len(d['fh']) else None
        for j in range(12):
            cc = inp(ws, r, j + 1, fmt=fm[j] if fm[j] != 'General' else None)
            if src and src[j] not in (None, ''):
                cc.value = src[j]
        inp(ws, r, 'M', d['fh_store'][idx] if idx < len(d['fh_store']) else None)
        p = r - 1
        auto(ws, r, 'N', f'=IF(A{r}="","",IF($M{r}<>"",$M{r},IFERROR(INDEX({zw_store},MATCH($P{r},{zw_order},0)),'
                         f'IFERROR(INDEX({zw_store},MATCH($I{r},{zw_batch},0)),""))))')
        auto(ws, r, 'O', f'=IF(A{r}="","",IFERROR(--H{r},0))', MONEY)
        auto(ws, r, 'P', f'=IF(A{r}="","",IF(ISNUMBER(FIND("-t",A{r})),LEFT(A{r},FIND("-t",A{r})-1),TRIM(A{r})))')
        auto(ws, r, 'Q', f'=IF(A{r}="","",IF(OR(P{r}<>TRIM(A{r}),N(O{r})<0),"扣回","返还"))')
        auto(ws, r, 'R', f'=IF(A{r}="","",IF(ISNUMBER(MATCH(P{r},{zw_order},0)),"有","没有"))')
        auto(ws, r, 'S', f'=IF(A{r}="","",ROUND(ABS(N(O{r}))/0.014,0))', INT)
        auto(ws, r, 'T', f'=N(T{p})+IF(I{r}="",0,IF(MATCH(I{r},$I$4:$I${FH1},0)=ROW()-3,1,0))', INT)
        auto(ws, r, 'U', f'=N(U{p})+(Q{r}="扣回")', INT)
        auto(ws, r, 'V', f'=IF(OR(I{r}="",T{r}=N(T{p})),"",SUMIFS($O$4:$O${FH1},$I$4:$I${FH1},I{r})+SUMIFS({yx_s},{yx_b},I{r}))', MONEY)
        auto(ws, r, 'W', f'=IF(V{r}="","",IF(COUNTIFS({zw_batch},I{r})=0,"账务明细里还没到账（看结算时间，粘那个月的账务明细）",'
                         f'IF(ABS(SUMIFS({zw_net},{zw_batch},I{r})-V{r})<0.01,"对上","金额对不上")))')
        auto(ws, r, 'X', f'=N(X{p})+AND(W{r}<>"",W{r}<>"对上")', INT)
    ws.auto_filter.ref = f'A3:X{FH1}'
    dv_list(ws, '=L_店铺', f'M{R0}:M{FH1}')
    cf_bad(ws, f'Q{R0}:Q{FH1}', f'Q{R0}="扣回"')
    cf_bad(ws, f'W{R0}:W{FH1}', f'AND(W{R0}<>"",W{R0}<>"对上")')
