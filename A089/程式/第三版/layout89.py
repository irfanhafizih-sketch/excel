"""A089 药品代理商 第三版（2026-12-01）: the entry book (录入本) is HER layout — the 17 sheets of the book she sent on 12-01, her
sheet names, header rows and columns — and this file gives their places: sheet names, header row / first data row of every sheet,
the column letters of every field (key → letter, in her order), capacities, and the hidden helper columns the formulas use.

What changed from the 11-23 book (第二版, programs in 程式/第二版/): she renamed the sheets (商业登记、客户登记、人员登记、商品登记、
任务登记、资金录入、采购录入、销售录入、直营红包费用、后勤工资费用), took out 使用说明、往来单位、期初应收、期初库存、进项发票、销项发票、
库存盘点、历史数据, added 保证金登记 and 实时自动库存, and changed the columns of most sheets. Her rules (2026-12-01 requirement):
- 采购录入: every purchase has an invoice, dated the 发货日期. 销售录入: 是否开票 是／否; 是 = invoiced on the sale's date.
- 客户登记: the 结算方式 table (代收货款、业务结算、预付款、货到付款、业务帐期、直营帐期; more can be added at the bottom).
- 采购录入／销售录入: everything that can be looked up is a light-green default formula (单价 from the price list, 结算方式、帐期天数
  from the customer, 业务员、出库商业 from the customer, 底价, 发票金额…); typing over it is fine.
- dashboards above the headers of 采购录入、销售录入 (总金额／已付／未付, by 单位 and dates) and 资金录入 (收入／支出／结余 by account);
  实时自动库存 works out 入库、销售、库存 and flags 低于安全库存 in red.
- the report book gets 客户利润分析表; the 业务员提成 follows 商业登记 (高开减底价的扣点、快递分担), 人员登记 (类型), 商品登记 (底价).

Money a sale is owed by (应收记谁) comes from the 结算方式 table: 客户 / 商业 (代收货款) / 业务员 (业务结算: 底价＋扣点 is owed by him).
The entry book works out 已付／未付 per row first-come-first-served by row order (录入的先后) from the 资金录入 receipts; the report
book does the same by date (排序底稿), as before.
A089_SMALL=1 gives small capacities (quick development runs only, never for the books that are delivered)."""
import os

SMALL = os.environ.get('A089_SMALL') == '1'

CO = 'A089'
ENTRY_FILE = f'{CO}-1_录入本.xlsx'
REPORT_FILE = f'{CO}-2_报表本.xlsx'

JC, SY, KH, RY, SP, RW, JG, QY, BZ, ZJ, GJ, XS, KC, HB, FY, GZ, TZ = (
    '基础资料', '商业登记', '客户登记', '人员登记', '商品登记', '任务登记', '价格调整', '期初余额', '保证金登记', '资金录入', '采购录入',
    '销售录入', '实时自动库存', '直营红包费用', '商业费用', '后勤工资费用', '往来调整')
ENTRY_SHEETS = [JC, SY, KH, RY, SP, RW, JG, QY, BZ, ZJ, GJ, XS, KC, HB, FY, GZ, TZ]

NM = 12 if SMALL else 24                      # months tracked from the 开账 month (库存、商业费用、月度)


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


def letter(i):
    return _letters(1, i)[0]


def cols_of(spec, start=1):
    """(key, header) list -> {key: column letter}, in order from column `start`"""
    return dict(zip([k for k, _ in spec], _letters(len(spec), start)))


# ---------------------------------------------------------------- code lists (the text in the cell; codes 1..n)
SY_TYPES = ['过票商业', '厂家直发', '自营']
ST = {n: i + 1 for i, n in enumerate(SY_TYPES)}
B3_BASES = ['开票减进货价', '开票减底价']                 # 高开费基数 (her new column T of 商业登记; blank = 开票减进货价)
RY_TYPES = ['业务员', '后勤', '公司']
RT = {n: i + 1 for i, n in enumerate(RY_TYPES)}
WHO = ['客户', '商业', '业务员']                           # 结算方式: whose account a sale is owed on
GKR = ['按回款', '当月发', '不发']                          # 结算方式: when the 业务员's 高开返点 is paid
YESNO = ['是', '否']
KH_TYPES = ['连锁', '单体药店', '诊所卫生室', '医药公司', '代理', '内购', '其他', '医院']
GJ_TERMS = ['预付款', '帐期', '货到付款', '现款']
OBJ_TYPES = ['客户', '商业', '人员', '往来单位']               # pid = 类型码×100000＋序号
OT = {n: i + 1 for i, n in enumerate(OBJ_TYPES)}
PIDM = 100000
ST_NAMES = ['已付清', '部分清', '未付清']                    # 核销状态 (her words)

# 收支类别的类型 (资金录入 a row is booked by its category's type; every type nets 收入 against 支出: a refund is the other column)
CAT_TYPES = ['收货款', '付货款', '付商业费用', '发高开提成', '发工资', '付返利红包', '费用', '其他收入', '上游保证金', '下游保证金',
             '借款', '往来款', '股东往来', '内部转账']
CT = {n: i + 1 for i, n in enumerate(CAT_TYPES)}
CT_ARR = '{' + ','.join(f'"{n}"' for n in CAT_TYPES) + '}'      # array constant for MATCH
# which 对象 types a category type takes (the 对象 must be one of them or the row is 待查); 收货款 only from 客户、商业、人员
CT_OBJ = {CT['收货款']: [1, 2, 3], CT['付货款']: [4, 2], CT['付商业费用']: [2], CT['发高开提成']: [3], CT['发工资']: [3],
          CT['付返利红包']: [1], CT['上游保证金']: [4, 2], CT['下游保证金']: [4, 1, 2, 3], CT['借款']: [4], CT['往来款']: [1, 2, 3, 4],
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
# 往来调整 types
TZ_TYPES = ['客户折让', '坏账核销', '业务员扣款', '业务员补发', '商业费用调整', '厂家返利']
TT = {n: i + 1 for i, n in enumerate(TZ_TYPES)}
TZ_OBJ = {TT['客户折让']: [1, 2, 3], TT['坏账核销']: [1, 2, 3], TT['业务员扣款']: [3], TT['业务员补发']: [3],
          TT['商业费用调整']: [2], TT['厂家返利']: [4, 2]}
# 期初余额 items (her 12-01 wish: 应收账款 is registered here too; everything but the stock, which is in 实时自动库存)
QY_ITEMS = ['应收账款', '预付货款', '应付货款', '应收保证金', '应付保证金', '其他应收', '其他应付', '借款', '应付商业费用',
            '应付高开提成', '应付工资', '应返红包', '库存商品（无数量）']
QI = {n: i + 1 for i, n in enumerate(QY_ITEMS)}
QY_OBJ = {QI['应收账款']: [1, 2, 3], QI['预付货款']: [4, 2], QI['应付货款']: [4, 2], QI['应收保证金']: [4, 2],
          QI['应付保证金']: [4, 1, 2, 3], QI['其他应收']: [1, 2, 3, 4], QI['其他应付']: [1, 2, 3, 4], QI['借款']: [4],
          QI['应付商业费用']: [2], QI['应付高开提成']: [3], QI['应付工资']: [3], QI['应返红包']: [1], QI['库存商品（无数量）']: [2]}
RW_METRICS = ['销售额', '销售数量', '进货额', '进货数量', '毛利', '费用', '利润']
RM = {n: i + 1 for i, n in enumerate(RW_METRICS)}
SKM = 100000                                   # list keys: 日期×1E5＋偏移＋行

# ---------------------------------------------------------------- 基础资料 (blocks; title row 1, block titles row 2, header row 3)
JC_HR = 3
JR0 = 4
SET_KEYS = ['name', 'open', 'asof']
SET = {k: JR0 + i for i, k in enumerate(SET_KEYS)}
SET_LABELS = {
    'name': '公司名称（报表抬头）',
    'open': '开账日期（从这一天开始用这套帐；期初余额、实时自动库存的期初数量是这一天的）',
    'asof': '截止日期（空＝最后一笔记录的日期；逾期天数按这一天算）',
}
N_ACC = cap(20, 8)
ACC1 = JR0 + N_ACC - 1
ACCc = dict(name='D', open='E')
N_CAT = cap(80, 40)
CAT1 = JR0 + N_CAT - 1
CATc = dict(name='G', type='H', item='I', note='J')
# hidden helper cells of the entry book (column L label, M value): 录_* names
JC_HL, JC_HV = 'L', 'M'

# ---------------------------------------------------------------- 商业登记 (title row 1, header row 2, data from row 3)
SY_HR, SY_R0 = 2, 3
N_SY = cap(20, 8)
SY1 = SY_R0 + N_SY - 1
SY_SPEC = [('code', '编码'), ('name', '商业名称★\n（简称，各表都填这个）'), ('full', '全称'), ('type', '类型★\n（过票商业／厂家直发／自营）'),
           ('region', '区域'), ('r1', '管理费:(票面金额/进货金额/提款金额）'), ('b1', '管理费基数:(按票面金额/进货金额/提款金额）'),
           ('r2', '开发票金额'), ('r3a', '高开费率1\n（阈值部分）'), ('t3', '高开阈值\n（每月）'), ('r3b', '高开费率2\n（超出部分）'),
           ('paper', '资质纸张费'), ('s_noinv', '（不开发票）业务员:高开减底价'), ('s_inv', '（开发票)业务员:高开减底价'),
           ('e_hi', '单据底价≥这个数\n快递公司承担'), ('e_mid', '单据底价≥这个数\n公司和业务各承担50%'), ('e_lo', '单据底价<这个数\n业务员承担'),
           ('e_half', '各担时\n业务员承担比例'), ('note', '备注'), ('b3', '高开费基数\n（开票减进货价／开票减底价；空＝开票减进货价）')]
SYc = cols_of(SY_SPEC)
# hidden: the money other people / customers owe through this 商业 (代收货款), for the 已付／未付 of 销售录入
POOL_KEYS = ['rcv', 'adj', 'ret', 'open', 'pool']
SYH = cols_of([(k, k) for k in POOL_KEYS], 22)            # V..Z

# ---------------------------------------------------------------- 客户登记 (title row 1, header row 2, data from row 3) + 结算方式 table
KH_HR, KH_R0 = 2, 3
N_KH = cap(3000, 60)
KH1 = KH_R0 + N_KH - 1
KH_SPEC = [('code', '编号'), ('name', '客户名称★'), ('region', '区域'), ('sp', '业务员/代理/直营'), ('biz', '商业'), ('ktype', '客户类型'),
           ('settle', '结算方式'), ('days', '帐期天数'), ('note', '备注')]
KHc = cols_of(KH_SPEC)
JS_R0 = 3
N_JS = cap(20, 10)
JS1 = JS_R0 + N_JS - 1
JS_SPEC = [('name', '结算方式★'), ('who', '应收记谁\n（客户／商业／业务员）'), ('gkr', '高开返点怎么发\n（按回款／当月发／不发）'),
           ('days', '默认帐期天数'), ('note', '说明')]
JSc = cols_of(JS_SPEC, 11)                                  # K..O
JSH = dict(who='P', gkr='Q')                               # hidden codes
KHH = cols_of([(k, k) for k in POOL_KEYS], 19)            # S..W

# ---------------------------------------------------------------- 人员登记
RY_HR, RY_R0 = 2, 3
N_RY = cap(100, 20)
RY1 = RY_R0 + N_RY - 1
RY_SPEC = [('code', '编号'), ('name', '姓名★'), ('dept', '事业部'), ('rtype', '类型'), ('rule', '结算方式')]
RYc = cols_of(RY_SPEC)
RYH = cols_of([('rt', 'rt')] + [(k, k) for k in POOL_KEYS], 7)   # G..L

# ---------------------------------------------------------------- 商品登记
SP_HR, SP_R0 = 2, 3
N_SP = cap(200, 30)
SP1 = SP_R0 + N_SP - 1
SP_SPEC = [('code', '编码'), ('name', '商品简称★\n（唯一，各表都填这个）'), ('spec', '规格'), ('unit', '单位'), ('pack', '件装量'),
           ('sup', '供应商'), ('maker', '生产企业'), ('cost', '进货价'), ('dj', '底价\n（业务员结算价）'), ('gh', '供货价'),
           ('retail', '零售价'), ('note', '备注')]
SPc = cols_of(SP_SPEC)

# ---------------------------------------------------------------- 任务登记 (two tables side by side)
RW_HR, RW_R0 = 2, 3
N_RW = cap(200, 20)
RW1 = RW_R0 + N_RW - 1
RWL_SPEC = [('ym', '日期★'), ('sp', '业务员'), ('target', '目标值★'), ('done', '已完成（底价）'), ('rate', '销售进度')]
RWLc = cols_of(RWL_SPEC)                                    # A..E
RWR_SPEC = [('y', '日期★'), ('obj', '供应商/客户/业务'), ('prod', '商品'), ('metric', '指标★'), ('target', '目标值★'), ('done', '已完成'),
            ('rate', '销售进度'), ('award', '奖励'), ('pre', '开账前已完成\n（开账以前的，手填）')]
RWRc = cols_of(RWR_SPEC, 7)                                 # G..O
RWH = dict(llo='Q', lhi='R', rlo='S', rhi='T', rmt='U')     # hidden period bounds, metric code

# ---------------------------------------------------------------- 价格调整 (note row 2, header row 3)
JG_HR, JG_R0 = 3, 4
N_JG = cap(500, 20)
JG1 = JG_R0 + N_JG - 1
JG_SPEC = [('date', '起用日期★'), ('prod', '商品★'), ('cost', '进货价\n（空＝不变）'), ('dj', '底价\n（空＝不变）'),
           ('gh', '供货价\n（空＝不变）'), ('note', '备注')]
JGc = cols_of(JG_SPEC)

# ---------------------------------------------------------------- 期初余额 (note row 2, header row 3)
QY_HR, QY_R0 = 3, 4
N_QY = cap(200, 30)
QY1 = QY_R0 + N_QY - 1
QY_SPEC = [('item', '项目★'), ('obj', '对象\n（客户、商业、人员、往来单位）'), ('amt', '金额★\n（开账那天的余额）'), ('note', '说明')]
QYc = cols_of(QY_SPEC)
QYH = dict(nk='F')                                          # hidden: 对象 with （）→()

# ---------------------------------------------------------------- 保证金登记 (a register; nothing is worked out from it)
BZ_HR, BZ_R0 = 2, 3
N_BZ = 20
BZ1 = BZ_R0 + N_BZ - 1
BZL_SPEC = [('no', '序号'), ('fac', '厂家'), ('amt', '保证金'), ('rcpt', '收据'), ('note', '备注')]
BZLc = cols_of(BZL_SPEC)                                    # A..E
BZR_SPEC = [('no', '序号'), ('agent', '代理'), ('amt', '保证金'), ('prod', '产品名称'), ('contact', '代理'), ('rcpt', '收据'),
            ('note', '备注')]
BZRc = cols_of(BZR_SPEC, 7)                                 # G..M

# ---------------------------------------------------------------- 资金录入 (title row 1, dashboard rows 2..9, header row 10)
ZJ_HR, ZJ_R0 = 10, 11
N_ZJ = cap(6000, 160)
ZJ1 = ZJ_R0 + N_ZJ - 1
ZJ_SPEC = [('date', '日期★'), ('acct', '账户★'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'), ('bal', '余额\n（这个账户记到这一行）'),
           ('cat', '收支类别'), ('peer', '对方账户\n（内部转账才填）'), ('obj', '对象\n（客户、商业、人员、往来单位）'), ('note', '备注')]
ZJc = cols_of(ZJ_SPEC)                                      # A..J
ZJH = cols_of([(k, k) for k in ('key', 'pkey', 'prow', 'pprow', 'pbal', 'ct', 'ot', 'pk', 'net', 'spk')], 12)   # L..U
ZJ_WIN = cap(300, 8)
ZJ_DASH = dict(start='C2', end='C3', inc='C4', out='C5', net='C6', bal='C7', acc0=3, acc1=9)

# ---------------------------------------------------------------- 采购录入 (title row 1, dashboard rows 2..7, header row 8)
GJ_HR, GJ_R0 = 8, 9
N_GJ = cap(3000, 80)
GJ1 = GJ_R0 + N_GJ - 1
GJ_SPEC = [('date', '发货日期★'), ('idate', '入库日期★'), ('biz', '入库商业★'), ('sup', '供应商★'), ('prod', '商品★'), ('qty', '数量★'),
           ('price', '进货价\n（空＝价格表）'), ('amt', '金额\n（自动＝数量×进货价）'), ('disc', '折算'), ('terms', '结算方式'),
           ('invno', '发票号码'), ('invamt', '发票金额'), ('invst', '发票情况'), ('st', '核销状态（已付清/部分清/未付清）')]
GJc = cols_of(GJ_SPEC)                                      # A..N
GJH = cols_of([(k, k) for k in ('ok', 'skey', 'grp', 'net', 'cum', 'pool', 'paid', 'gnet', 'gpaid', 'shown')], 16)   # P..Y

# ---------------------------------------------------------------- 销售录入 (title row 1, dashboard rows 2..7, header row 8)
XS_HR, XS_R0 = 8, 9
N_XS = cap(12000, 200)
XS1 = XS_R0 + N_XS - 1
XS_SPEC = [('date', '日期★'), ('biz', '出库商业★'), ('cus', '客户名称★'), ('sp', '业务员/代理/直营'), ('prod', '商品名称★'),
           ('qty', '数量★\n（退货填负数）'), ('price', '单价\n（空＝供货价）'), ('amt', '金额\n（自动＝数量×单价）'), ('settle', '结款方式'),
           ('days', '帐期天数'), ('inv', '是否开票'), ('invno', '发票号码'), ('invamt', '发票金额'), ('exp', '运费'), ('dj', '底价'),
           ('djamt', '底价结算'), ('st', '核销状态（已付清/部分清/未付清）'), ('od', '逾期天数')]
XSc = cols_of(XS_SPEC)                                      # A..R
XSH = cols_of([(k, k) for k in ('krow', 'js', 'who', 'prw', 'rt', 'brow', 'kd', 'ok', 'ar', 'pkey', 'prow', 'cum', 'pool', 'paid',
                                'shown', 'pname', 'exs', 'gkr', 'ng', 'lr', 'lk', 'la')], 20)
# T..AO (shown = 已付 as the 核销状态 says: a typed 已付清／未付清 wins; exs = 他承担的运费; gkr = 高开返点怎么发;
# ng = 退货行数，到这一行累计; lr/lk/la in the first N_RET rows = 退货小清单: the k-th 退货 row, its 欠款对象, its 应收额 —
# the pools add up the 退货 from this short list, not from all 12 000 rows, so typing a row does not make every pool add up again)
N_RET = cap(500, 40)
XS_WIN = cap(300, 8)

# ---------------------------------------------------------------- 实时自动库存 (blocks side by side; header row 2, data from row 3)
KC_HR, KC_R0 = 2, 3
N_KC = cap(98, 30)
KC1 = KC_R0 + N_KC - 1
KC_SPEC = [('no', '序号'), ('biz', '商业'), ('prod', '产品名称'), ('q0', '期初数量'), ('qin', '入库数量(采购、退货)'), ('qout', '销售数量'),
           ('qc', '库存数量'), ('safe', '安全库存'), ('remind', '库存提醒'), ('count', '盘点情况')]
N_KCB = 4                                                   # her three 过票商业 + the 自营 one (天津市裕景康)
KC_STEP = len(KC_SPEC) + 1


def kc_cols(b):
    """columns of block b (1-based)"""
    return cols_of(KC_SPEC, 1 + (b - 1) * KC_STEP)


# ---------------------------------------------------------------- 直营红包费用
HB_HR, HB_R0 = 2, 3
N_HB = cap(1000, 40)
HB1 = HB_R0 + N_HB - 1
HB_SPEC = [('month', '日期★'), ('cus', '客户★\n（连锁）'), ('prod', '商品'), ('qty', '销售数量'), ('unit', '红包单价'), ('amt', '金额'),
           ('blank', ''), ('policy', '活动政策'), ('note', '备注')]
HBc = cols_of(HB_SPEC)                                      # A..I
HBH = dict(lo='K', hi='L')

# ---------------------------------------------------------------- 商业费用 (商业每月的费用单)
FY_HR, FY_R0 = 2, 3
N_FY = cap(300, 20)
FY1 = FY_R0 + N_FY - 1
FY_SPEC = [('month', '日期★'), ('biz', '商业★'), ('f1', '管理费（2%/3%）'), ('f2', '发票费1%'), ('f3a', '高开费9%'), ('f3b', '高开费13%'),
           ('f5', '快递费'), ('f6', '纸张费'), ('tot', '合计金额'), ('note', '备注')]
FYc = cols_of(FY_SPEC)
FY_FEES = ['f1', 'f2', 'f3a', 'f3b', 'f5', 'f6']

# ---------------------------------------------------------------- 后勤工资费用 (一人一月一行)
GZ_HR, GZ_R0 = 2, 3
N_GZ = cap(600, 30)
GZ1 = GZ_R0 + N_GZ - 1
GZ_SPEC = [('month', '日期★'), ('name', '姓名★'), ('post', '岗位'), ('base', '基本工资'), ('sen', '工龄工资'), ('bonus', '效益业绩/奖金'),
           ('travel', '出差补贴'), ('ins1', '养老(个人）'), ('ins2', '医疗(个人）'), ('ins3', '失业险（个人）'), ('ins4', '大额医疗（个人）'),
           ('oded', '其他扣款'), ('pay', '实发工资')]
GZc = cols_of(GZ_SPEC)
GZ_CARRY = ['post', 'base', 'sen', 'ins1', 'ins2', 'ins3', 'ins4']   # default = the same person's last row above

# ---------------------------------------------------------------- 往来调整 (note row 2, header row 3)
TZ_HR, TZ_R0 = 3, 4
N_TZ = cap(1000, 40)
TZ1 = TZ_R0 + N_TZ - 1
TZ_SPEC = [('date', '日期★'), ('obj', '对象★'), ('atype', '类型★'), ('amt', '金额★'), ('memo', '摘要')]
TZc = cols_of(TZ_SPEC)
TZH = dict(nk='G')

# ---------------------------------------------------------------- the report book's own list of other parties (往来单位)
N_WL = cap(300, 30)          # suppliers and other 对象 that are not 客户／商业／人员 (built from the names in the entry book)

# first data row / header row of every list sheet
ROW0 = {JC: JR0, SY: SY_R0, KH: KH_R0, RY: RY_R0, SP: SP_R0, RW: RW_R0, JG: JG_R0, QY: QY_R0, BZ: BZ_R0, ZJ: ZJ_R0, GJ: GJ_R0,
        XS: XS_R0, KC: KC_R0, HB: HB_R0, FY: FY_R0, GZ: GZ_R0, TZ: TZ_R0}
HROW = {JC: JC_HR, SY: SY_HR, KH: KH_HR, RY: RY_HR, SP: SP_HR, RW: RW_HR, JG: JG_HR, QY: QY_HR, BZ: BZ_HR, ZJ: ZJ_HR, GJ: GJ_HR,
        XS: XS_HR, KC: KC_HR, HB: HB_HR, FY: FY_HR, GZ: GZ_HR, TZ: TZ_HR}
