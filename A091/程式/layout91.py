"""A091 煤炭贸易（横山县凯瑞物流运销：向煤矿、煤场买煤，汽车拉到唯一的铁路发运站台「杨虎台」，在站台配煤，火车发到电厂）—
sheet names, capacities and columns of the three linked books:
  A091-1_进销存.xlsx   入库明细（一车一行，照她「2026-11月份」的栏位）、出库（照她「出库」的格式，加收货单位）、销售管理（一列火车一行）、
                       基础资料、供应商（煤源，也就是库存品种）、往来单位、期初库存、供应商发货；看的表：进销存汇总表（她的格式，含税）、
                       库存日报（给老板）、供应商对账（按到场日期、按发货日期、一天的明细）、损耗表、问题清单。
  A091-2_资金台帐.xlsx 资金台帐（所有账户收支混合登记）、账户和类别、期初往来、往来调整、进项发票、销项发票（电子税务局导出整张贴）、
                       账户余额；往来单位镜像（从进销存读，下拉清单用）。
  A091-3_报表本.xlsx   [1]＝进销存、[2]＝资金台帐：利润表、资产负债表、客户利润（按收货单位按月）、应收／应付账款、客户／供应商对账单、
                       运费跟踪（平台运费和运费发票）、发票跟踪、资金报表、费用明细、数据检查、结转、首页。

Her wish: 录入的表尽量不要公式（不卡）. The input sheets (入库明细、供应商发货、资金台帐、往来调整、期初…) hold typed values only;
出库 and 销售管理 carry a few grey reference columns (单价、金额、运费、成本、毛利 — read off the hidden 出库计算／批次计算 row by row).
Everything else is worked out on hidden sheets of the same book (入库计算 one row per 入库明细 row, 出库计算, 库存计算 one row per
供应商, 批次计算 one row per 列次) and the report book.

Core rules (the books do them; tmodel91 / tview91 work them out independently):
- 开账日期 (基础资料): 期初库存 / 期初往来 / 账户期初 are the state of that day. 入库明细 rows before 开账 only count in 供应商对账
  (statistics); 出库 rows before 开账 are not counted (红字).
- 供应商 (煤源) = 库存品种: the name typed in 入库明细 B and 出库 C (e.g. 赵石畔华恒). 结算单位 (空＝同名) is the 往来单位 that gets
  paid / sends the invoice. Inventory, cost, 进销存汇总表, 库存日报 are per 供应商.
- 入库明细 one truck: 到场日期＝J (空＝过毛时间那天); 库存数量＝站收净重 (G); 含税煤款＝结算金额 (P) or 结算单价×结算数量
  (结算数量空＝供应商的「结算数量按」: 矿发／站收／较小, 默认矿发), ×(1＋增值税率) when 结算单价类别 is 不含税/不含税到场;
  含税总运费 (S, what the platform charges, 含服务费) or, when S is blank and 运费单价>0, an estimate 运费单价×MIN(矿发,站收)×(1＋服务费率)
  (服务费率: the row's V, else the platform's, else 基础资料 默认); 运费付给 the platform's 结算单位. 运单编号 already above = 重复 (不算).
- 成本: 移动加权平均 per 供应商, coal (含税煤款) and freight (含税运费) kept apart. 出库 rows are taken in 出库日期 order (same day: row
  order); each one costs 数量×(库存金额÷库存数量) just before it (库存＝期初＋到这天为止的入库－前面的出库); taking exactly what is left takes
  all of the remaining value; with no stock left it uses the average of everything that came in (库存不够, orange).
- 出库 blocks (her merged 出库日期/发运日期/备注 cells): a row with 到站／列次 (F) filled, or with 出库日期 (A) filled and different from
  the row above, starts a new 列次 (批次); rows below with A and F blank belong to it. 发运日期 B, 收货单位 E, 销售合同单价 R and
  出库类型 S are read from the first row of the 列次. 出库类型: 销售 (空) / 调出 (按成本记给收货单位) / 损耗 (成本记库存损耗).
- 销售管理 one row per 列次 (批次 picked from the list «出库日期 列次»): 轨道衡 (客户实收)、起票吨位、结算单价／结算金额、火车运费、
  站台服务费 (空＝起票吨位 (没填＝出库吨位)×站台服务费单价). 收入: 结算金额, else 结算数量×结算单价 (结算数量空＝轨道衡, 起票吨位, 出库吨位) → 已结算;
  else 结算数量×合同单价 (销售管理的, else 出库的) → 暂估; else 未定价 (no revenue: the 列次's cost waits in 发出商品).
  确认日＝发运日期 (空＝出库日期). 毛利＝收入－煤炭成本－汽运运费－火车运费－站台服务费. 损耗＝出库吨位－轨道衡.
- 资金台帐 收支类别 types: 收款 / 付款 (往来单位的货款余额), 费用 / 其他收入 (利润表项目), 往来款 (其他应收应付), 借款, 股东投入,
  股东取款, 内部转账 (对方账户). Anything that cannot be classified is 待查.
- 往来: every 往来单位 has a 货款余额 h (正＝他欠我们): ＋收入 (客户)、＋调出成本、－煤款 (结算单位)、－运费 (平台)、－火车运费 (铁路)、
  －站台服务费、－收款、＋付款、±往来调整; 其他往来 o (往来款, 正＝他欠我们) and 借款 l (我们借的).
- 资产负债表: 货币资金、应收／预收 (客户 by sign)、预付／应付 (others by sign)、其他应收／应付、存货 (煤)、发出商品 (未定价的列次)、
  待查、短期借款、实收资本、未分配利润 (开账倒算＋开账以来利润－股东取款); last line check 0.
A091_SMALL=1 gives small capacities (quick development runs only, never for the books that are delivered)."""
import os

SMALL = os.environ.get('A091_SMALL') == '1'
CO = 'A091'
JXC_FILE = f'{CO}-1_进销存.xlsx'
ZJB_FILE = f'{CO}-2_资金台帐.xlsx'
REPORT_FILE = f'{CO}-3_报表本.xlsx'


def cap(full, small):
    return small if SMALL else full


def _letters(n, start=1):
    out = []
    for i in range(start, start + n):
        s_, k = '', i
        while k:
            k, rem = divmod(k - 1, 26)
            s_ = chr(65 + rem) + s_
        out.append(s_)
    return out


def cols_of(spec, start=1):
    """(key, header) list -> {key: column letter}, in order from column `start`"""
    return dict(zip([k for k, _ in spec], _letters(len(spec), start)))


R0 = 4                                     # list sheets: title 1, note 2, header 3, data from 4
JR0 = 5                                    # block sheets (基础资料、账户和类别): header 4, data from 5
D0 = 8                                     # hidden calculation tables: header 7, data from 8
BIG = '9E+9'                               # dates of rows that do not count (SUMIFS on 日期<=… leaves them out)

# ===================================================================== book 1: 进销存
GD, JC, GY, WL, QK, RK, FH, CK, XG = '使用说明', '基础资料', '供应商', '往来单位', '期初库存', '入库明细', '供应商发货', '出库', '销售管理'
HZ, RB, DZ, SH, WT = '进销存汇总表', '库存日报', '供应商对账', '损耗表', '问题清单'
LB, RKJ, CKJ, KCJ, PCJ, XGJ = '列表', '入库计算', '出库计算', '库存计算', '批次计算', '销售计算'
JXC_INPUT = [GD, JC, GY, WL, QK, RK, FH, CK, XG]
JXC_VIEW = [HZ, RB, DZ, SH, WT]
JXC_HIDDEN = [LB, RKJ, CKJ, KCJ, PCJ, XGJ]
JXC_SHEETS = JXC_INPUT + JXC_VIEW + JXC_HIDDEN
JXC_ORDER = [GD, RB, HZ, RK, CK, XG, DZ, SH, FH, QK, GY, WL, JC, WT] + JXC_HIDDEN   # tab order

# ---- 基础资料 (block sheet)
SET_KEYS = ['name', 'station', 'open', 'vat', 'stfee', 'rate', 'railto', 'stto', 'lossw']
SET = {k: JR0 + i for i, k in enumerate(SET_KEYS)}
SET_LABELS = {
    'name': '公司名称（报表、对账单抬头）',
    'station': '发站（站台名称）',
    'open': '开账日期（从这一天开始记；期初库存、期初往来、账户期初是这一天的）',
    'vat': '增值税率（结算单价类别是「不含税」的，按这个换成含税）',
    'stfee': '站台服务费单价（元/吨，含税，按起票吨位，没填起票吨位按出库吨位；销售管理没填站台服务费就按这个）',
    'rate': '运输平台服务费率（平台没填就用这个；估算含税总运费用）',
    'railto': '火车运费付给（往来单位）',
    'stto': '站台服务费付给（往来单位）',
    'lossw': '发运损耗提醒（损耗率超过这个，损耗表标橙色）',
}
SET_FMT = {'open': 'date', 'vat': 'pct', 'rate': 'pct', 'lossw': 'pct', 'stfee': 'money'}
N_MZ = cap(30, 10)                          # 煤种
MZ1 = JR0 + N_MZ - 1
MZc = dict(name='D', note='E')
N_PT = cap(10, 5)                           # 运输平台
PT1 = JR0 + N_PT - 1
PTc = dict(name='G', rate='H', party='I', note='J')
CT_TYPES = ['含税', '含税到场', '不含税', '不含税到场']          # 结算单价类别
CT_EXCL = [3, 4]                                               # ×(1＋增值税率)
CT_ARRIVED = [2, 4]                                            # 到场价（含运费）: 还有运费 → 注意
CTc = dict(name='L', tax='M', frt='N')
QTY_RULES = ['矿发', '站收', '较小']                            # 结算数量按
CK_TYPES = ['销售', '调出', '损耗']
WL_TYPES = ['客户', '供应商', '运输平台', '铁路', '站台', '其他']
WT_CUS = 1

# ---- 供应商 (煤源 = 库存品种)
N_GY = cap(200, 30)
GY1 = R0 + N_GY - 1
GY_SPEC = [('name', '供应商★\n（入库明细、出库都填这个名字）'), ('kind', '煤种'), ('party', '结算单位\n（往来单位；空＝同名）'),
           ('place', '装货地／矿点'), ('ct', '结算单价类别\n（空＝含税）'), ('rule', '结算数量按\n（矿发／站收／较小；空＝矿发）'),
           ('heat', '热卡'), ('s', '硫'), ('ash', '灰'), ('state', '状态\n（空＝在用）'), ('note', '备注')]
GYc = cols_of(GY_SPEC)

# ---- 往来单位
N_WL = cap(300, 40)
WL1 = R0 + N_WL - 1
WL_SPEC = [('name', '名称★\n（各表都填这个）'), ('wtype', '类型★\n（客户／供应商／运输平台／铁路／站台／其他）'),
           ('inv', '开票名称\n（发票上的全称，认发票用）'), ('days', '账期天数\n（空＝30）'), ('contact', '联系人／电话'), ('note', '备注')]
WLc = cols_of(WL_SPEC)

# ---- 期初库存
N_QK = cap(200, 30)
QK1 = R0 + N_QK - 1
QK_SPEC = [('name', '供应商★'), ('qty', '数量（吨）★'), ('price', '含税单价'), ('amt', '含税金额\n（空＝数量×单价）'),
           ('fprice', '运费单价\n（含税，元/吨）'), ('famt', '运费金额\n（空＝数量×运费单价）'), ('heat', '热卡'), ('s', '硫'),
           ('ash', '灰'), ('note', '备注')]
QKc = cols_of(QK_SPEC)

# ---- 入库明细 (her 2026-11月份 layout A..T, then the new columns)
N_RK = cap(24000, 600)
RK1 = R0 + N_RK - 1
RK_SPEC = [('no', '运单编号'), ('sup', '供应商★'), ('recv', '收货方'), ('kind', '产品\n（空＝供应商的煤种）'), ('plate', '车牌号'),
           ('fw', '矿发净重★'), ('gw', '站收净重★'), ('diff', '亏/涨吨'), ('time', '过毛时间★'), ('date', '到场日期\n（空＝过毛时间那天）'),
           ('s', '硫'), ('heat', '发热量'), ('ct', '结算单价类别\n（空＝供应商的）'), ('price', '结算单价'),
           ('sq', '结算数量\n（空＝按供应商：矿发）'), ('amt', '结算金额\n（空＝单价×数量）'), ('fprice', '运费单价'), ('plat', '运输平台'),
           ('frt', '含税总运费\n（空＝按运费单价估）'), ('note', '备注'), ('ash', '灰分'), ('rate', '服务费率\n（空＝平台的）'),
           ('fstate', '运费状态\n（平台记录，例：已支付11.2）'), ('fdate', '发货日期\n（空＝运单编号里的日期）'), ('place', '装货地')]
RKc = cols_of(RK_SPEC)
assert RKc['frt'] == 'S' and RKc['note'] == 'T' and RKc['place'] == 'Y'

# ---- 供应商发货 (供应商报的每天发了多少，跟到场核对)
N_FH = cap(2000, 60)
FH1 = R0 + N_FH - 1
FH_SPEC = [('date', '发货日期★'), ('sup', '供应商★'), ('cars', '车数'), ('tons', '矿发吨数'), ('note', '备注')]
FHc = cols_of(FH_SPEC)

# ---- 出库 (her 出库 layout: A 出库日期, B 发运日期, C 供应商, D 煤种, ... ; grey = worked out)
N_CK = cap(3000, 150)
CK1 = R0 + N_CK - 1
CK_SPEC = [('date', '出库日期（铺煤）★\n（一列火车填第一行）'), ('ship', '发运日期\n（第一行）'), ('sup', '供应商★'),
           ('kind', '煤种\n（空＝供应商的）'), ('cus', '收货单位\n（第一行）'), ('lie', '到站／列次\n（第一行，例：闸河第二列）'),
           ('qty', '数量（吨）★'), ('price', '单价\n（含税，自动）'), ('amt', '金额\n（自动）'), ('fprice', '运费单价\n（含税，自动）'),
           ('famt', '运费总价\n（自动）'), ('heat', '热卡'), ('s', '硫'), ('ash', '灰'), ('ucost', '单位成本\n（含税含运费，自动）'),
           ('cost', '成本合计\n（自动）'), ('note', '备注'), ('ctr', '销售合同单价\n（含税，第一行）'),
           ('typ', '出库类型\n（空＝销售；调出／损耗）'), ('batch', '批次\n（自动）'), ('tip', '问题提示')]
CKc = cols_of(CK_SPEC)
CK_AUTO = ['price', 'amt', 'fprice', 'famt', 'ucost', 'cost', 'batch', 'tip']
CK_HEAD = ['ship', 'cus', 'lie', 'ctr', 'typ']            # read from the first row of the 列次

# ---- 销售管理 (her 销售管理 layout, one row per 列次)
N_XG = cap(800, 40)
XG1 = R0 + N_XG - 1
XG_SPEC = [('batch', '批次★\n（下拉选：出库日期 列次）'), ('ship', '发运日期\n（自动）'), ('station', '发站\n（自动）'),
           ('lie', '到站（列次）\n（自动）'), ('cus', '收货单位\n（空＝出库的）'), ('cars', '车数'), ('oqty', '出库吨位\n（自动）'),
           ('rail_w', '轨道衡\n（客户实收）'), ('ticket', '起票吨位\n（铁路大票）'), ('ctr', '合同单价\n（含税；空＝出库的）'),
           ('price', '结算单价\n（含税）'), ('samt', '结算金额\n（空＝结算数量×单价）'), ('rail', '火车运费金额\n（含税）'),
           ('stn', '站台服务费\n（空＝起票吨位×单价）'), ('ucost', '煤炭单位采购成本\n（含税含汽运，自动）'),
           ('ccost', '煤炭采购成本金额\n（自动）'), ('tcost', '成本合计\n（自动）'), ('gp', '毛利润\n（自动）'),
           ('sqty', '结算数量\n（空＝轨道衡）'), ('sdate', '结算日期'), ('status', '状态\n（自动）'), ('gpt', '单吨毛利\n（自动）'),
           ('note', '备注'), ('tip', '问题提示')]
XGc = cols_of(XG_SPEC)
XG_AUTO = ['ship', 'station', 'lie', 'oqty', 'ucost', 'ccost', 'tcost', 'gp', 'status', 'gpt', 'tip']
STATUS = ['已结算', '暂估', '未定价']
N_PC = cap(800, 60)                        # 列次 (批次)

# ---- views
N_DAYS = 62                                # 供应商对账: days listed
N_TRUCK = cap(300, 60)                     # 供应商对账: trucks of one day
N_RBL = cap(200, 30)                       # 库存日报 ② rows
N_RBT = 30                                 # 库存日报 ③ 今日发运
N_SHB = cap(300, 40)                       # 损耗表 ① 列次 rows

# ---- problem codes (入库明细): >0 red (row not counted), 50+ orange (counted), -1 开账以前 (statistics only)
RK_CODES = {1: '没有供应商', 2: '供应商不在【供应商】表里', 3: '过毛时间／到场日期认不出来', 4: '没有站收净重（这一车不算）',
            5: '运单编号上面已经有了（重复，这一车不算）', 6: '结算单价类别不认得（含税／含税到场／不含税／不含税到场）',
            7: '没有矿发净重', 51: '注意：没有结算单价（煤款是 0）', 52: '注意：没填含税总运费，按运费单价估算',
            53: '注意：有运费没填运输平台', 54: '注意：运输平台不在基础资料', 55: '注意：到场价（含运费）还填了运费',
            -1: '开账以前（只算供应商对账）'}
CK_CODES = {1: '第一行要填出库日期', 2: '供应商不在【供应商】表里', 3: '没有数量', 4: '出库日期不是日期', 5: '开账以前的出库（不算）',
            6: '出库类型不认得（销售／调出／损耗）', 7: '收货单位不在【往来单位】表里', 51: '注意：库存不够（出库后是负数）',
            52: '注意：收货单位、列次、发运日期、合同单价、类型只看这一列的第一行', 53: '注意：销售没填收货单位'}
XG_CODES = {1: '批次不在【出库】里（重新选）', 2: '这个批次上面已经填了（只算第一行）', 3: '收货单位不在【往来单位】表里',
            51: '注意：没有单价（未定价，成本先挂发出商品）', 52: '暂估（只有合同单价）'}

# ===================================================================== book 2: 资金台帐
ZSM, ZZH, QW, ZJ, TZ, JX, XX, ZYE = '资金说明', '账户和类别', '期初往来', '资金台帐', '往来调整', '进项发票', '销项发票', '账户余额'
WLM, ZLB = '往来单位镜像', '资金列表'
ZJB_SHEETS = [ZSM, ZZH, QW, ZJ, TZ, JX, XX, ZYE, WLM, ZLB]
ZJB_ORDER = [ZSM, ZJ, ZYE, JX, XX, TZ, QW, ZZH, WLM, ZLB]
ZJB_HIDDEN = [WLM, ZLB]

N_ACC = cap(20, 8)
ACC1 = JR0 + N_ACC - 1
ACCc = dict(name='A', type='B', open='C', note='D')
ACC_TYPES = ['银行公户', '银行私户', '微信', '支付宝', '现金', '其他']
N_CAT = cap(60, 40)
CAT1 = JR0 + N_CAT - 1
CATc = dict(name='F', type='G', item='H', note='I')
CAT_TYPES = ['收款', '付款', '费用', '其他收入', '往来款', '借款', '股东投入', '股东取款', '内部转账']
CT = {n: i + 1 for i, n in enumerate(CAT_TYPES)}
CT_PARTY = [CT['收款'], CT['付款'], CT['往来款'], CT['借款']]     # need a 往来单位 (else 待查)
PL_ITEMS = ['销售费用', '管理费用', '财务费用', '税金及附加', '其他收益', '营业外收入', '营业外支出', '所得税费用']
PLI = {n: i + 1 for i, n in enumerate(PL_ITEMS)}
PL_INCOME = [PLI['其他收益'], PLI['营业外收入']]                   # 其他收入 items; an expense item there = 冲减那项费用
PL_DEF = {CT['费用']: PLI['管理费用'], CT['其他收入']: PLI['营业外收入']}

N_QW = cap(300, 40)
QW1 = R0 + N_QW - 1
QW_SPEC = [('party', '往来单位\n（实收资本不用填）'), ('item', '项目★'), ('amt', '金额★\n（开账那天的余额）'), ('note', '说明')]
QWc = cols_of(QW_SPEC)
QW_ITEMS = ['应收账款', '预收账款', '应付账款', '预付账款', '其他应收', '其他应付', '借款', '未收票（进项）', '未开票（销项）', '实收资本']
QI = {n: i + 1 for i, n in enumerate(QW_ITEMS)}

N_ZJ = cap(6000, 200)
ZJ1 = R0 + N_ZJ - 1
ZJ_SPEC = [('date', '日期★'), ('acct', '账户★'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'), ('cat', '收支类别★'),
           ('party', '往来单位'), ('peer', '对方账户\n（内部转账才填）'), ('ref', '关联\n（批次、运单、发票号）'), ('note', '备注')]
ZJc = cols_of(ZJ_SPEC)

N_TZ = cap(500, 30)
TZ1 = R0 + N_TZ - 1
TZ_SPEC = [('date', '日期★'), ('party', '往来单位★'), ('ttype', '类型★'), ('amt', '金额★'), ('memo', '摘要')]
TZc = cols_of(TZ_SPEC)
TZ_TYPES = ['收入调整（客户）', '成本调整（供应商、平台）', '坏账核销', '其他往来核销']
TT = {n: i + 1 for i, n in enumerate(TZ_TYPES)}

N_JX = cap(3000, 80)
N_XX = cap(1000, 40)
FP_LAST = 'AA'                            # paste area A..AA (发票明细 27 columns; 发票基础信息 19)
FP_COLS = [('pick', '手选'), ('party', '对应'), ('date_u', '开票日期'), ('total', '价税合计'), ('use', '计入'), ('tip', '问题提示'),
           ('is_hdr', '是表头'), ('p_date', '位·开票日期'), ('p_no', '位·数电发票号码'), ('p_code', '位·发票代码'),
           ('p_no2', '位·发票号码'), ('p_buy', '位·购方名称'), ('p_sell', '位·销方名称'), ('p_amt', '位·金额'), ('p_tax', '位·税额'),
           ('p_total', '位·价税合计'), ('p_status', '位·发票状态'), ('p_kind', '位·发票票种'), ('p_goods', '位·货物名称'),
           ('no', '发票号码(用)'), ('other', '对方名称'), ('ours', '我方名称'), ('amt', '金额'), ('tax', '税额'), ('status', '发票状态'),
           ('kind', '票种'), ('goods', '货物名称'), ('fmt', '格式'), ('data', '是数据'), ('key', '查重键'), ('party_i', '单位序'),
           ('err', '错')]
FPc = cols_of(FP_COLS, start=29)           # AC .. (AB is a narrow gap)
FP_HIDDEN = [k for k, _ in FP_COLS[FP_COLS.index(('is_hdr', '是表头')):]]
FP_DEFAULT = {'date': 9, 'no': 4, 'code': 2, 'no2': 3, 'buy': 8, 'sell': 6, 'amt': 10, 'tax': 11, 'total': 12, 'status': 15,
              'kind': 14, 'goods': 0}
FP_NAMES = {'date': ['开票日期'], 'no': ['数电发票号码', '数电票号码', '全电发票号码'], 'code': ['发票代码'], 'no2': ['发票号码'],
            'buy': ['购方名称', '购买方名称', '购货方名称', '受票方名称'], 'sell': ['销方名称', '销售方名称', '销货方名称', '开票方名称'],
            'amt': ['金额', '合计金额', '不含税金额'], 'tax': ['税额', '合计税额'], 'total': ['价税合计', '价税合计（元）', '价税合计(元)'],
            'status': ['发票状态'], 'kind': ['发票票种', '票种', '发票类型'],
            'goods': ['货物或应税劳务名称', '货物或应税劳务、服务名称', '项目名称', '商品名称']}
JX1 = R0 + N_JX - 1
XX1 = R0 + N_XX - 1

# ===================================================================== book 3: 报表本
HOME, PLS, BSS, KHL, YSZ, KDZ, YFZ, GDZ, YFG, FPG, ZJR, FYM, SJJ, JZ, BSM = (
    '首页', '利润表', '资产负债表', '客户利润', '应收账款', '客户对账单', '应付账款', '供应商对账单', '运费跟踪', '发票跟踪', '资金报表',
    '费用明细', '数据检查', '结转', '报表说明')
RLB, BD, ZD, QD, TD, FD, WD, MD, DD = ('报表列表', '批次底稿', '资金底稿', '期初底稿', '调整底稿', '发票底稿', '往来底稿', '月度底稿',
                                       '对账底稿')
REPORT_VISIBLE = [HOME, PLS, BSS, KHL, YSZ, KDZ, YFZ, GDZ, YFG, FPG, ZJR, FYM, SJJ, JZ, BSM]
REPORT_HIDDEN = [RLB, WD, MD]
REPORT_SHEETS = REPORT_VISIBLE + REPORT_HIDDEN
NM = cap(60, 15)                           # months from the 开账 month
N_STMT = cap(400, 80)                      # lines of a 对账单

ALL = JXC_SHEETS + ZJB_SHEETS + REPORT_SHEETS
assert len(ALL) == len(set(ALL)), 'sheet names must differ over the three books (the merged check copy holds all of them)'
