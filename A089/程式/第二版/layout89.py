"""A089 药品代理商（天津江明生物：向厂家进货，找过票商业开单、开票、配送，业务员按底价结算、底价以上是业务员的高开）—
sheet names, capacities and column letters of the entry book (录入本).

The entry book has NO formulas (her wish: 录入表尽量减少函数公式，避免录入时卡顿): only typed values, drop-down lists and
fills. Everything is worked out in the report book (报表本), which reads every entry row over the external link into its hidden
底稿 sheets (one 底稿 row per entry row, absolute references) and does the lookups against local copies of the lists.

Every list sheet: title row 1, note row 2, header row 3, data from row 4 (R0). Columns are (key, header) lists; the letters are
given out in order. 基础资料 is a block sheet (header row 4, data from row 5).
A089_SMALL=1 gives small capacities (quick development runs only, never for the books that are delivered).

Core rules (the report book does them; tmodel89 / tview89 work them out independently):
- 开账日期: balances start that day (期初应收／期初库存／期初余额 are the state of that day). Rows before 开账 in 购进 and
  资金台帐 only count in the statistics (供应商进货、资金收支统计), never in balances or the 利润表; 销售 rows before 开账 are not
  counted at all (红字). Months before 开账 come from 历史数据 (月度汇总、利润表开账前本年累计、客户月度销售).
- 商品: one row per item (简称 is the key typed everywhere). Prices 进货价／底价／供货价 can change: 价格调整 rows (起用日期 ≤ the
  day, the latest filled one) win over the 商品 row.
- 销售 one line = one item of one 随货同行单: 商业 (who ships and bills), 客户, 业务员 (空＝客户的业务员), 数量 (退货填负数),
  单价 (空＝供货价), 金额 (空＝数量×单价), 开票 (空＝是), 结算, 快递费, 底价 (空＝价格表), 类型 (销售/赠送/样品/内购/活动/调拨).
  底价金额＝数量×底价 (业务员类型＝公司 的：底价金额＝金额，没有高开); 高开＝金额－底价金额 (业务员的).
  业务员承担＝底价金额×底价过票费率＋MAX(0,高开)×(开票 ? 高开扣点率(开票) : 高开扣点率(不开票))＋快递分担 (all per 商业);
  快递分担: 一个单据 (日期＋商业＋客户) 的底价金额 ≥ 公司承担起点 → 0, ≥ 各半起点 → 各半比例, 否则 100% of 这一行的快递费.
  结算 (空＝业务员是底价结算的 → 业务员结算；否则客户的默认结算；再空＝客户付款):
    客户付款  → 应收记客户 (金额); 业务员的高开净额 (高开－业务员承担) 按回款 (先欠先还) 发：回了多少发多少;
    代收货款  → 应收记商业 (金额; 商业代收后打回来); 高开净额当月就发;
    业务员结算 → 应收记业务员 (底价金额＋业务员承担; 钱业务员收), 不发高开.
  厂家直发 的商业 (类型＝厂家直发): 不进库存，应收记这个商业 (金额－成本＝厂家打回来的返利), 高开按它打回来发.
  调拨: 从商业调到调入商业 (只动数量); 赠送／样品: 金额 0, 成本照算; 活动、调拨、赠送、样品、公司的不算提成.
  提成＝底价金额×提成比例 (人员的，空＝事业部的).
- 库存: 每个商业 (过票商业、自营) 每个商品的数量; 成本按商品每月一次加权平均 (所有商业一起):
  单价＝(月初金额＋本月购进金额)÷(月初数量＋本月购进数量), ≤0 时按本月购进单价，再没有沿用上月，再没有用进货价;
  每一行成本＝ROUND(数量×单价, 2); 资金状况的库存＝期初＋购进－每一行成本 (到分，跟利润表的物料成本一样；按商业列的是数量×单价，
  差的几分钱在“尾差、负库存的差额”那一行)。红字的销售行 (这一行不算) 金额、底价金额、承担、成本都是 0。
- 商业费用 (过票费) 每个商业每月: 过票费率×基数 (出库金额/开票金额/进货成本)＋票面费率×开票金额＋高开费 (基数＝开票金额－
  进货成本 或 开票金额－底价金额; 阈值以内费率1，超出费率2)＋否开费率×不开票金额＋纸张费×单据数; 商业费用 有登记那个月按登记.
  每个商业每个月的费用四舍五入到分 (利润表按月、应付按累计，加起来一样)。
  每一行分摊＝这一行的测算费用×(登记合计÷测算合计)。利润表配送成本＝商业费用＋配送类费用－业务员承担。
- 往来: 每个单位分几种余额：货款 (正＝欠我们)、商业费用、高开提成、后勤工资、返利红包 (正＝我们欠)、上游保证金 (我们交的)、
  下游保证金 (收他的)、其他往来 (正＝欠我们)、借款 (我们借的)。资金台帐的收支类别 类型 决定记到哪一种。
- 资金状况＝资金 (账户、应收保证金、其他应收、应收账款按商业、库存按商业) － 负债; 核对：净资产变动＝利润＋股东投入－股东提款。"""
import os

SMALL = os.environ.get('A089_SMALL') == '1'

CO = 'A089'
ENTRY_FILE = f'{CO}-1_录入本.xlsx'
REPORT_FILE = f'{CO}-2_报表本.xlsx'

GD = '使用说明'
JC = '基础资料'
SY = '商业'
SP = '商品'
JG = '价格调整'
KH = '客户'
RY = '人员'
WL = '往来单位'
QA = '期初应收'
QK = '期初库存'
QY = '期初余额'
GJ = '购进'
XS = '销售'
ZJ = '资金台帐'
JX = '进项发票'
XX = '销项发票'
GZ = '后勤工资'
HB = '返利红包'
TZ = '往来调整'
FY = '商业费用'
PD = '库存盘点'
RW = '任务目标'
LS = '历史数据'
ENTRY_SHEETS = [GD, JC, SY, SP, JG, KH, RY, WL, QA, QK, QY, GJ, XS, ZJ, JX, XX, GZ, HB, TZ, FY, PD, RW, LS]

R0 = 4
NM = 12 if SMALL else 24                      # months tracked from the 开账 month (库存、商业费用、月度)

# ---------------------------------------------------------------- code lists (the text in the cell; codes 1..n)
ACC_TYPES = ['银行公户', '银行私户', '微信', '支付宝', '现金', '其他']
SY_TYPES = ['过票商业', '厂家直发', '自营']
ST = {n: i + 1 for i, n in enumerate(SY_TYPES)}
B1_BASES = ['出库金额', '开票金额', '进货成本']               # 过票费基数
B3_BASES = ['开票金额减进货成本', '开票金额减底价']             # 高开费基数
EXP_RULES = ['按底价金额', '业务员承担', '公司承担']            # 快递分担
SP_CATS = ['药品', '非药', '其他']
RY_TYPES = ['业务员', '后勤', '公司']
RT = {n: i + 1 for i, n in enumerate(RY_TYPES)}
SP_MODES = ['高开返点', '底价结算']
SETTLES = ['客户付款', '代收货款', '业务员结算']
SE = {n: i + 1 for i, n in enumerate(SETTLES)}
XS_TYPES = ['销售', '赠送', '样品', '内购', '活动', '调拨']
XT = {n: i + 1 for i, n in enumerate(XS_TYPES)}
XT_FREE = [XT['赠送'], XT['样品']]                           # 金额 0
XT_NOTC = [XT['赠送'], XT['样品'], XT['活动'], XT['调拨']]     # 不算提成
WL_TYPES = ['厂家', '代理', '个人', '借款方', '股东', '其他']
KH_TYPES = ['连锁', '单体药店', '诊所卫生室', '医药公司', '代理', '内购', '其他']
YESNO = ['是', '否']
OBJ_TYPES = ['客户', '商业', '人员', '往来单位']               # pid = 类型码×100000＋序号
OT = {n: i + 1 for i, n in enumerate(OBJ_TYPES)}
PIDM = 100000

# 收支类别的类型 (资金台帐一行记到哪里; every type nets 收入 against 支出: a refund goes in the same category, the other column)
CAT_TYPES = ['收货款', '付货款', '付商业费用', '发高开提成', '发工资', '付返利红包', '费用', '其他收入', '上游保证金', '下游保证金',
             '借款', '往来款', '股东往来', '内部转账']
CT = {n: i + 1 for i, n in enumerate(CAT_TYPES)}
# which 对象 types a category type takes (empty list = no 对象 needed; else the 对象 must be one of them or the row is 待查)
CT_OBJ = {CT['收货款']: [1, 2, 3, 4], CT['付货款']: [4, 2], CT['付商业费用']: [2], CT['发高开提成']: [3], CT['发工资']: [3],
          CT['付返利红包']: [1], CT['上游保证金']: [4, 2], CT['下游保证金']: [4, 1, 2], CT['借款']: [4], CT['往来款']: [1, 2, 3, 4],
          CT['股东往来']: [4]}
CT_NEEDOBJ = [CT['收货款'], CT['付货款'], CT['付商业费用'], CT['发高开提成'], CT['发工资'], CT['上游保证金'], CT['下游保证金'],
              CT['借款'], CT['往来款'], CT['股东往来']]

# 利润表 (her 营业利润表 lines). 费用 categories pick a 营业费用 line or 配送成本／返点成本; 其他收入 categories pick 营业返利／其他收入
PL_EXP_ITEMS = ['薪酬', '保险', '车辆费用', '房租', '通讯费', '招待费', '办公用品', '交通及运输费', '销售奖励金', '服务费', '贷款利息',
                '交易手续费', '税金', '坏账损失', '其他费用']
PL_COST_ITEMS = ['配送成本', '返点成本']
PL_INC_ITEMS = ['营业返利', '其他收入']
PL_ITEMS = PL_INC_ITEMS + PL_COST_ITEMS + PL_EXP_ITEMS
PLI = {n: i + 1 for i, n in enumerate(PL_ITEMS)}
PL_DEF = {CT['费用']: PLI['其他费用'], CT['其他收入']: PLI['其他收入']}
# 往来调整 types: (name, dimension, sign on the 对象's balance, 利润表 line it goes to, sign there)
TZ_TYPES = ['客户折让', '坏账核销', '业务员扣款', '业务员补发', '商业费用调整', '厂家返利']
TT = {n: i + 1 for i, n in enumerate(TZ_TYPES)}
TZ_OBJ = {TT['客户折让']: [1, 2, 3], TT['坏账核销']: [1, 2, 3], TT['业务员扣款']: [3], TT['业务员补发']: [3],
          TT['商业费用调整']: [2], TT['厂家返利']: [4, 2]}
# 期初余额 items: (name, dimension, sign of the typed amount on that balance)
QY_ITEMS = ['预付货款', '应付货款', '应收保证金', '应付保证金', '其他应收', '其他应付', '借款', '应付商业费用', '应付高开提成',
            '应付工资', '应返红包', '库存商品（无数量）']
QI = {n: i + 1 for i, n in enumerate(QY_ITEMS)}
QY_OBJ = {QI['预付货款']: [4, 2], QI['应付货款']: [4, 2], QI['应收保证金']: [4, 2], QI['应付保证金']: [4, 1, 2],
          QI['其他应收']: [1, 2, 3, 4], QI['其他应付']: [1, 2, 3, 4], QI['借款']: [4], QI['应付商业费用']: [2],
          QI['应付高开提成']: [3], QI['应付工资']: [3], QI['应返红包']: [1], QI['库存商品（无数量）']: [2]}
RW_OTYPES = ['公司', '厂家', '事业部', '业务员', '客户', '区域', '商品']
RW_METRICS = ['销售额', '销售数量', '进货额', '进货数量', '毛利', '费用', '利润']
RM = {n: i + 1 for i, n in enumerate(RW_METRICS)}
SKM = 100000                                   # list keys: 日期×1E5＋偏移＋行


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


def cap(full, small):
    return small if SMALL else full


# ---------------------------------------------------------------- 基础资料 (blocks; header row 4, data from row 5)
JR0 = 5
SET_KEYS = ['name', 'open', 'asof', 'days', 'safe']
SET = {k: JR0 + i for i, k in enumerate(SET_KEYS)}
SET_LABELS = {
    'name': '公司名称（报表抬头）',
    'open': '开账日期（从这一天开始用这套帐；期初应收、期初库存、期初余额是这一天的）',
    'asof': '截止日期（空＝最后一笔记录的日期）',
    'days': '默认账期天数（客户没填就用这个，算超期）',
    'safe': '默认安全库存（商品没填就用这个）',
}
SET_DEFAULTS = {'days': 30, 'safe': 50}
N_ACC = cap(20, 8)
ACC1 = JR0 + N_ACC - 1
ACCc = dict(name='D', type='E', open='F', note='G')
N_CAT = cap(80, 40)
CAT1 = JR0 + N_CAT - 1
CATc = dict(name='I', type='J', item='K', note='L')
N_DEPT = cap(20, 8)
DEPT1 = JR0 + N_DEPT - 1
DEPTc = dict(name='N', tc='O', note='P')
N_REG = cap(60, 15)
REG1 = JR0 + N_REG - 1
REGc = dict(name='R', note='S')

# ---------------------------------------------------------------- 商业 (过票商业、厂家直发、自营)
N_SY = cap(20, 8)
SY1 = R0 + N_SY - 1
SY_SPEC = [('name', '商业名称★\n（简称，各表都填这个）'), ('full', '全称'), ('type', '类型★\n（过票商业／厂家直发／自营）'),
           ('sup', '直发厂家\n（厂家直发才填，往来单位里的）'), ('region', '区域\n（购进的区域空着用这个）'),
           ('r1', '过票费率'), ('b1', '过票费基数\n（出库金额／开票金额／进货成本）'), ('r2', '票面费率\n（开票金额）'),
           ('b3', '高开费基数\n（开票金额减进货成本／开票金额减底价）'), ('r3a', '高开费率1\n（阈值以内）'), ('t3', '高开阈值\n（每月）'),
           ('r3b', '高开费率2\n（超出部分）'), ('r4', '否开费率\n（不开票金额）'), ('paper', '纸张费\n（每张单据）'),
           ('s_dj', '业务员：底价过票费率'), ('s_inv', '业务员：高开扣点率\n（开票）'), ('s_noinv', '业务员：高开扣点率\n（不开票）'),
           ('s_exp', '快递分担\n（按底价金额／业务员承担／公司承担）'), ('e_hi', '单据底价≥这个数\n快递公司承担'),
           ('e_mid', '单据底价≥这个数\n快递各担一部分'), ('e_half', '各担时\n业务员承担比例'), ('note', '备注')]
SYc = cols_of(SY_SPEC)

# ---------------------------------------------------------------- 商品
N_SP = cap(200, 30)
SP1 = R0 + N_SP - 1
SP_SPEC = [('code', '编码'), ('name', '商品简称★\n（唯一，各表都填这个）'), ('gname', '通用名称'), ('spec', '规格'), ('unit', '单位'),
           ('pack', '件装量'), ('maker', '生产企业'), ('sup', '供应商（厂家）\n（往来单位里的）'), ('cat', '类别\n（药品／非药）'),
           ('cost', '进货价'), ('dj', '底价\n（给业务员的结算价）'), ('gh', '供货价\n（给客户的）'), ('retail', '零售价'),
           ('tc', '算提成\n（空＝是）'), ('safe', '安全库存\n（空＝默认）'), ('state', '状态\n（空＝在售）'), ('note', '备注')]
SPc = cols_of(SP_SPEC)

# ---------------------------------------------------------------- 价格调整
N_JG = cap(500, 20)
JG1 = R0 + N_JG - 1
JG_SPEC = [('date', '起用日期★'), ('prod', '商品★'), ('cost', '进货价\n（空＝不变）'), ('dj', '底价\n（空＝不变）'),
           ('gh', '供货价\n（空＝不变）'), ('note', '备注')]
JGc = cols_of(JG_SPEC)

# ---------------------------------------------------------------- 客户（开户）
N_KH = cap(3000, 60)
KH1 = R0 + N_KH - 1
KH_SPEC = [('name', '客户名称★'), ('region', '区域'), ('sp', '业务员\n（销售的业务员空着用这个）'), ('biz', '默认商业'),
           ('settle', '默认结算\n（客户付款／代收货款）'), ('ktype', '客户类型'), ('terms', '结算方式\n（预付款／账期／压批…）'),
           ('days', '账期天数\n（空＝默认）'), ('odate', '开户日期'), ('contact', '联系人／电话'), ('addr', '地址'), ('note', '备注')]
KHc = cols_of(KH_SPEC)

# ---------------------------------------------------------------- 人员（业务员、后勤、公司直营）
N_RY = cap(100, 20)
RY1 = R0 + N_RY - 1
RY_SPEC = [('code', '编号'), ('name', '姓名★'), ('dept', '事业部'), ('rtype', '类型★\n（业务员／后勤／公司）'),
           ('mode', '结算方式\n（高开返点／底价结算）'), ('tc', '提成比例\n（空＝事业部的）'), ('state', '状态\n（空＝在职）'), ('post', '岗位'),
           ('base', '基本工资'), ('sen', '工龄工资'), ('ins1', '养老'), ('ins2', '医疗'), ('ins3', '失业'), ('ins4', '大额医疗'),
           ('phone', '电话'), ('note', '备注')]
RYc = cols_of(RY_SPEC)

# ---------------------------------------------------------------- 往来单位（厂家、代理、个人、借款方、股东…）
N_WL = cap(300, 30)
WL1 = R0 + N_WL - 1
WL_SPEC = [('name', '名称★'), ('wtype', '类型\n（厂家／代理／个人／借款方／股东／其他）'), ('full', '全称'), ('contact', '联系人／电话'),
           ('note', '备注')]
WLc = cols_of(WL_SPEC)

# ---------------------------------------------------------------- 期初应收（开账那天还没回款的，一笔一行）
N_QA = cap(1000, 40)
QA1 = R0 + N_QA - 1
QA_SPEC = [('date', '日期★\n（开单日期）'), ('doc', '单据号'), ('biz', '商业'), ('obj', '欠款对象★\n（客户；商业、业务员也可以）'),
           ('sp', '业务员'), ('prod', '商品'), ('qty', '数量'), ('price', '单价'), ('amt', '金额★\n（空＝数量×单价）'),
           ('inv', '开票\n（空＝是）'), ('settle', '结算'), ('dj', '底价\n（空＝价格表）'), ('note', '备注')]
QAc = cols_of(QA_SPEC)

# ---------------------------------------------------------------- 期初库存（开账那天每个商业每个商品的数量）
N_QK = cap(800, 40)
QK1 = R0 + N_QK - 1
QK_SPEC = [('biz', '商业★'), ('prod', '商品★'), ('qty', '数量★'), ('price', '单价\n（空＝进货价）'), ('amt', '金额\n（空＝数量×单价）'),
           ('note', '备注')]
QKc = cols_of(QK_SPEC)

# ---------------------------------------------------------------- 期初余额（应收账款、库存以外的）
N_QY = cap(200, 30)
QY1 = R0 + N_QY - 1
QY_SPEC = [('item', '项目★'), ('obj', '对象\n（往来单位、商业、人员、客户）'), ('amt', '金额★\n（开账那天的余额）'), ('note', '说明')]
QYc = cols_of(QY_SPEC)

# ---------------------------------------------------------------- 购进
N_GJ = cap(3000, 80)
GJ1 = R0 + N_GJ - 1
GJ_SPEC = [('date', '日期★\n（到货入库那天）'), ('doc', '单号'), ('sup', '供应商★\n（厂家）'), ('prod', '商品★'),
           ('qty', '数量★\n（退货填负数）'), ('price', '进货价\n（空＝价格表）'), ('amt', '金额\n（自动＝数量×进货价）'),
           ('biz', '入库商业★'), ('region', '区域\n（空＝商业的）'), ('terms', '结款方式'), ('inv', '发票\n（已开／未开）'),
           ('note', '备注')]
GJc = cols_of(GJ_SPEC)

# ---------------------------------------------------------------- 销售（随货同行单一行一个商品）
N_XS = cap(12000, 200)
XS1 = R0 + N_XS - 1
XS_SPEC = [('date', '日期★'), ('doc', '单据号'), ('biz', '商业★\n（出库开票的）'), ('cus', '客户★'), ('sp', '业务员\n（空＝客户的）'),
           ('prod', '商品★'), ('qty', '数量★\n（退货填负数）'), ('price', '单价\n（空＝供货价）'), ('amt', '金额\n（自动＝数量×单价）'),
           ('inv', '开票\n（空＝是）'), ('settle', '结算\n（空＝自动）'), ('exp', '快递费'), ('dj', '底价\n（空＝价格表）'),
           ('xtype', '类型\n（空＝销售）'), ('tobiz', '调入商业\n（调拨才填）'), ('note', '备注')]
XSc = cols_of(XS_SPEC)

# ---------------------------------------------------------------- 资金台帐（所有账户收支混合登记，一笔一行）
N_ZJ = cap(6000, 160)
ZJ1 = R0 + N_ZJ - 1
ZJ_SPEC = [('date', '日期★'), ('acct', '账户★'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'), ('cat', '收支类别★'),
           ('obj', '对象\n（客户、商业、人员、往来单位）'), ('dept', '事业部'), ('peer', '对方账户\n（内部转账才填）'), ('note', '备注')]
ZJc = cols_of(ZJ_SPEC)
# 余额 (shown) and the hidden helpers of the running balance, right of the inputs:
#   key = 账户 of a row that counts (开账以后、没有红字), pkey = 对方账户 of a 内部转账 that counts, prow/pprow = the row of the last
#   earlier row with that account (as 账户 or 对方账户), pbal = 对方账户's balance after this row. The last earlier row is looked for in
#   the ZJ_WIN rows above first (typing a row then costs a few hundred comparisons, not the whole table), then in all of them.
ZJB = dict(bal='K', key='L', pkey='M', prow='N', pprow='O', pbal='P')
ZJ_WIN = cap(300, 8)

# ---------------------------------------------------------------- 进项发票、销项发票（按商业登记）
N_JX = cap(1500, 40)
JX1 = R0 + N_JX - 1
JX_SPEC = [('biz', '商业★\n（收票的）'), ('date', '日期★'), ('party', '销方名称'), ('no', '发票号码'), ('amt', '金额★'), ('tax', '税额'),
           ('note', '备注')]
JXc = cols_of(JX_SPEC)
N_XX = cap(4000, 80)
XX1 = R0 + N_XX - 1
XX_SPEC = [('biz', '商业★\n（开票的）'), ('date', '日期★'), ('party', '购方名称'), ('no', '发票号码'), ('amt', '金额★'), ('tax', '税额'),
           ('note', '备注')]
XXc = cols_of(XX_SPEC)

# ---------------------------------------------------------------- 后勤工资（一人一月一行）
N_GZ = cap(600, 30)
GZ1 = R0 + N_GZ - 1
GZ_SPEC = [('month', '月份★\n（例如 2026-11）'), ('name', '姓名★'), ('days', '出勤天数'), ('base', '基本工资\n（空＝人员的）'),
           ('sen', '工龄工资\n（空＝人员的）'), ('bonus', '奖金／效益业绩'), ('travel', '出差补贴'), ('oadd', '其他应发'),
           ('ins1', '养老\n（空＝人员的）'), ('ins2', '医疗\n（空＝人员的）'), ('ins3', '失业\n（空＝人员的）'),
           ('ins4', '大额医疗\n（空＝人员的）'), ('adv', '扣预支\n（冲他的借支）'), ('oded', '其他扣款'), ('note', '备注')]
GZc = cols_of(GZ_SPEC)

# ---------------------------------------------------------------- 返利红包（每月每个连锁应返的）
N_HB = cap(1000, 40)
HB1 = R0 + N_HB - 1
HB_SPEC = [('month', '月份★'), ('cus', '客户★\n（连锁）'), ('prod', '商品'), ('qty', '销售数量'), ('unit', '红包单价'),
           ('amt', '金额\n（空＝数量×单价）'), ('who', '领用人'), ('policy', '活动政策'), ('note', '备注')]
HBc = cols_of(HB_SPEC)

# ---------------------------------------------------------------- 往来调整（不经过账户的）
N_TZ = cap(1000, 40)
TZ1 = R0 + N_TZ - 1
TZ_SPEC = [('date', '日期★'), ('obj', '对象★'), ('atype', '类型★'), ('amt', '金额★'), ('memo', '摘要')]
TZc = cols_of(TZ_SPEC)

# ---------------------------------------------------------------- 商业费用（商业每月的费用单；空着的月份按测算）
N_FY = cap(300, 20)
FY1 = R0 + N_FY - 1
FY_SPEC = [('month', '月份★'), ('biz', '商业★'), ('f1', '过票费\n（仓库管理费）'), ('f2', '票面费'), ('f3', '高开费'), ('f4', '否开费'),
           ('f5', '快递费'), ('f6', '纸张费'), ('f7', '其他'), ('note', '备注')]
FYc = cols_of(FY_SPEC)
FY_FEES = ['f1', 'f2', 'f3', 'f4', 'f5', 'f6', 'f7']

# ---------------------------------------------------------------- 库存盘点（跟商业要的库存）
N_PD = cap(3000, 60)
PD1 = R0 + N_PD - 1
PD_SPEC = [('date', '日期★\n（盘点到哪天）'), ('biz', '商业★'), ('prod', '商品★'), ('qty', '实存数量★'), ('note', '备注')]
PDc = cols_of(PD_SPEC)

# ---------------------------------------------------------------- 任务目标
N_RW = cap(200, 20)
RW1 = R0 + N_RW - 1
RW_SPEC = [('year', '年份★'), ('otype', '对象类型★'), ('obj', '对象\n（公司不用填）'), ('region', '区域\n（空＝全部）'),
           ('prod', '商品\n（空＝全部）'), ('metric', '指标★'), ('target', '目标值★'), ('pre', '开账前已达成'),
           ('policy', '政策／奖励'), ('note', '备注')]
RWc = cols_of(RW_SPEC)

# ---------------------------------------------------------------- 历史数据（开账以前的月份）
LS_M0 = 5                                      # ① 月度汇总 rows (header row 4)
N_LSM = 24
LS_M1 = LS_M0 + N_LSM - 1
LSMc = dict(ym='A', sales='B', gp='C', exp='D', profit='E', note='F')
LS_P0 = 5                                      # ② 利润表开账前本年累计 (H label, I amount)
LSPc = dict(label='H', amt='I')
N_LSK = cap(2000, 40)                          # ③ 客户月度销售
LS_K0 = 5
LS_K1 = LS_K0 + N_LSK - 1
LSKc = dict(cus='K', ym='L', amt='M', note='N')
