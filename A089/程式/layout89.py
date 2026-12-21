"""A089 药品代理商 第四版（2026-12-20）: the entry book is HER layout (the 17 sheets of the book she sent on 12-20, her sheet names,
header rows and columns) with the 12-20 changes: 采购录入 without 发票号码; 销售录入 without 发票号码 and 逾期天数, with 3.5点（不开票）
and 16.5点（开票）; 人员登记 F 高开返点（发／不发）; 商品登记 M 大类, N 赠品计入; 客户登记 结算方式 P 快递代收; 期初余额 E 核销状态.

第四版 rules (12-20 requirement, see A089/原版/2026-12-20/README.md and the design notes in CLAUDE.md):
- 已付／未付 by the 核销状态 she types (已付清／部分清／未付清; blank = 未付清): no 先欠先还 any more. Money in 资金录入 does not
  need an 对象 for 货款; the report book compares the money with the rows marked 已付清 (货款核对, 待查).
- light entry sheets: formulas only on the rows in use plus a reserve of about two months (RESERVE); every row has the same
  formulas (its own row, ranges from the header row down to it, the whole column), so a copied row works anywhere.
- the report book reads every entry row by position (INDEX(src_…, ROW()+offset)); CAP = how many rows of each sheet it reads.
A089_SMALL=1 gives small capacities (quick development runs only, never for the books that are delivered)."""
import os

SMALL = os.environ.get('A089_SMALL') == '1'

CO = 'A089'
ENTRY_FILE = f'{CO}-1_录入本.xlsx'
REPORT_FILE = f'{CO}-2_报表本.xlsx'

SM, JC, SY, KH, RY, SP, RW, JG, QY, BZ, ZJ, GJ, XS, KC, HB, FY, GZ, TZ = (
    '使用说明', '基础资料', '商业登记', '客户登记', '人员登记', '商品登记', '任务登记', '价格调整', '期初余额', '保证金登记', '资金录入',
    '采购录入', '销售录入', '实时自动库存', '直营红包费用', '商业费用', '后勤工资费用', '往来调整')
ENTRY_SHEETS = [SM, JC, SY, KH, RY, SP, RW, JG, QY, BZ, ZJ, GJ, XS, KC, HB, FY, GZ, TZ]
MSG = '提示文字'                  # hidden: the problem texts (销售录入／采购录入／资金录入 问题提示 show a number's text)

NM = 60 if not SMALL else 18     # months tracked from the 开账 month (库存、商业费用、月度): 5 years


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


# ---------------------------------------------------------------- code lists
SY_TYPES = ['过票商业', '厂家直发', '自营']
ST = {n: i + 1 for i, n in enumerate(SY_TYPES)}
B1_BASES = ['出库金额', '进货金额', '提款金额', '高开金额']   # 管理费基数 (her G column; 12-20 she added 高开金额)
B3_BASES = ['开票减进货价', '开票减底价']                 # 高开费基数 (商业登记 T; blank = 开票减进货价)
RY_TYPES = ['业务员', '后勤', '公司']
RT = {n: i + 1 for i, n in enumerate(RY_TYPES)}
FA = ['发', '不发']                                          # 人员登记 F: 不发 = 底价结算 (高开留在他手上)
WHO = ['客户', '商业', '业务员']                           # 结算方式: whose account the money is owed on (for the 资产负债表 grouping)
YESNO = ['是', '否']
KH_TYPES = ['连锁', '单体药店', '诊所卫生室', '医药公司', '代理', '内购', '其他', '医院']
GJ_TERMS = ['预付款', '帐期', '货到付款', '现款']
ST_NAMES = ['已付清', '部分清', '未付清']                    # 核销状态 (her words; blank and 部分清 count as 未付清)

# 收支类别的类型 (资金录入 a row is booked by its category's type; every type nets 收入 against 支出: a refund is the other column).
# 12-20: 发高开提成 → 高开返点; new 收费用 (fees paid back to us: 业务员交的税点、快递费…; booked on the category's 利润表项目).
CAT_TYPES = ['收货款', '付货款', '付商业费用', '高开返点', '发工资', '付返利红包', '费用', '收费用', '其他收入', '上游保证金',
             '下游保证金', '借款', '往来款', '股东往来', '内部转账']
CT = {n: i + 1 for i, n in enumerate(CAT_TYPES)}
# old type names in her books → the new ones (发高开提成 was “发给业务员的高开返点、提成”; she typed 发高开返点 and 发提成 too)
OLD_TYPES = {'发高开提成': '高开返点', '发高开返点': '高开返点', '发提成': '高开返点'}
CAT_FAST = '快递代收回款'          # the 收货款 category of the courier's (京东…) 代收货款 transfers (货款核对 keeps them apart)

# 利润表 (her 营业利润表 lines). 费用／收费用 categories pick a 营业费用 line or 配送成本／返点成本; 其他收入 categories pick 营业返利／其他收入
PL_EXP_ITEMS = ['薪酬', '保险', '车辆费用', '房租', '通讯费', '招待费', '办公用品', '交通及运输费', '销售奖励金', '服务费', '贷款利息',
                '交易手续费', '税金', '坏账损失', '其他费用']
PL_COST_ITEMS = ['配送成本', '返点成本']
PL_INC_ITEMS = ['营业返利', '其他收入']
PL_ITEMS = PL_INC_ITEMS + PL_COST_ITEMS + PL_EXP_ITEMS
PLI = {n: i + 1 for i, n in enumerate(PL_ITEMS)}
PL_DEF = {CT['费用']: PLI['其他费用'], CT['收费用']: PLI['其他收入'], CT['其他收入']: PLI['其他收入']}
# 往来调整 types
TZ_TYPES = ['客户折让', '坏账核销', '业务员扣款', '业务员补发', '商业费用调整', '厂家返利']
TT = {n: i + 1 for i, n in enumerate(TZ_TYPES)}
# 期初余额 items (12-20: 核销状态 in E for 应收账款／预付货款／应付货款)
QY_ITEMS = ['应收账款', '预付货款', '应付货款', '应收保证金', '应付保证金', '其他应收', '其他应付', '借款', '应付商业费用',
            '应付高开返点', '应付工资', '应返红包', '库存商品（无数量）']
QI = {n: i + 1 for i, n in enumerate(QY_ITEMS)}
QY_STATUS_ITEMS = ['应收账款', '预付货款', '应付货款']
RW_METRICS = ['销售额', '销售数量', '进货额', '进货数量', '毛利', '费用', '利润']
RM = {n: i + 1 for i, n in enumerate(RW_METRICS)}

# ---------------------------------------------------------------- the light sheets: reserve (entry) and capacity (report)
# reserve = about two months at her pace (12-20: 销售 ≈ 700 rows a month, 资金 ≈ 150, 采购 ≈ 50)
RESERVE = {ZJ: cap(300, 12), GJ: cap(120, 10), XS: cap(1400, 20), HB: cap(60, 6), GZ: cap(30, 6), TZ: cap(50, 6)}
# rows the report book reads (at least a year; more = insert rows above the mirror's ▲ row, see 使用说明)
CAP = {ZJ: cap(3000, 200), GJ: cap(1500, 120), XS: cap(10000, 320), HB: cap(1000, 40), GZ: cap(400, 30), TZ: cap(600, 30)}
MONTHLY = {ZJ: 150, GJ: 50, XS: 700, HB: 20, GZ: 6, TZ: 10}
BASIS = {ZJ: '她 12-20 的资金录入 11 月约 150 笔（收货款、付款、费用、转账）',
         GJ: '她 12-20 的采购录入 11 月约 50 行（每张发票几行）',
         XS: '她 12-20 的销售录入 11 月约 700 行（一个商品一行）',
         HB: '直营连锁每个月的红包，约 20 行',
         GZ: '后勤每人每月一行，按 6 人', TZ: '折让、坏账、扣款补发，约 10 行'}
SRC_N = 30000                    # the report book's src_ names read rows 1..SRC_N of a light entry sheet (more than any CAP)

# ---------------------------------------------------------------- 使用说明 (first sheet: text only)

# ---------------------------------------------------------------- 基础资料 (blocks; title row 1, block titles row 2, header row 3)
JC_HR = 3
JR0 = 4
SET_KEYS = ['name', 'open', 'asof', 'scope', 'sign', 'kdpre', 'kdkw']
SET = {k: JR0 + i for i, k in enumerate(SET_KEYS)}
SET_LABELS = {
    'name': '公司名称（报表抬头）',
    'open': '开账日期（从这一天开始用这套帐；期初余额、实时自动库存的期初数量是这一天的）',
    'asof': '今日（销售看板的本年、本月、今日按这一天算；空＝电脑今天的日期）',
    'scope': '算 3.5点、16.5点和快递分担的出库商业（几个用、隔开；空＝沧县医药药材）',
    'sign': '实发高开＝高开返点 扣／加 3.5点、16.5点和业务员承担的快递费（扣或加；空＝扣）',
    'kdpre': '开账前快递待转款（开账那天快递公司还没转回的代收货款；没有填 0）',
    'kdkw': '快递转回的摘要关键词（收货款的摘要里有这几个字也算快递转回；空＝京东代收）',
}
SCOPE_DEFAULT = '沧县医药药材'
KDKW_DEFAULT = '京东代收'
SIGNS = ['扣', '加']
N_ACC = cap(20, 8)
ACC1 = JR0 + N_ACC - 1
ACCc = dict(name='D', open='E')
N_CAT = cap(80, 40)
CAT1 = JR0 + N_CAT - 1
CATc = dict(name='G', type='H', item='I', note='J')
JC_HL, JC_HV = 'L', 'M'          # hidden helper cells of the entry book (column L label, M value): 录_* names
# their order (row JR0 + position): the report book reads 录_n客户、录_n人员、录_n商品 (how long the lists are) by position
HV_KEYS = (['录_开账日', '录_最后日', '录_今日', '录_范围', '录_符号', '录_快递词']
           + ['录_n' + k for k in ('账户', '类别', '商业', '客户', '人员', '商品', '结算')])

# ---------------------------------------------------------------- 商业登记 (title row 1, header row 2, data from row 3)
SY_HR, SY_R0 = 2, 3
N_SY = cap(20, 8)
SY1 = SY_R0 + N_SY - 1
SY_SPEC = [('code', '编码'), ('name', '商业名称★\n（简称，各表都填这个）'), ('full', '全称'), ('type', '类型★\n（过票商业／厂家直发／自营）'),
           ('region', '区域'), ('r1', '管理费:(票面金额/进货金额/提款金额）'),
           ('b1', '管理费基数:(按票面金额/进货金额/提款金额、   /高开金额）'),
           ('r2', '开发票金额'), ('r3a', '高开费率1\n（阈值部分）'), ('t3', '高开阈值\n（每月）'), ('r3b', '高开费率2\n（超出部分）'),
           ('paper', '资质纸张费'), ('s_noinv', '（不开发票）业务员:高开减底价'), ('s_inv', '（开发票)业务员:高开减底价'),
           ('e_hi', '单据底价≥这个数\n快递公司承担'), ('e_mid', '单据底价≥这个数\n公司和业务各承担50%'), ('e_lo', '单据底价<这个数\n业务员承担'),
           ('e_half', '各担时\n业务员承担比例'), ('note', '备注'), ('b3', '高开费基数\n（开票减进货价／开票减底价；空＝开票减进货价）')]
SYc = cols_of(SY_SPEC)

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
           ('days', '默认帐期天数'), ('note', '说明'), ('fast', '回款走快递代收\n（是／否）')]
JSc = cols_of(JS_SPEC, 11)                                  # K..P
JSH = dict(who='R', gkr='S', fast='T')                      # hidden codes of the 结算方式 table

# ---------------------------------------------------------------- 人员登记
RY_HR, RY_R0 = 2, 3
N_RY = cap(100, 20)
RY1 = RY_R0 + N_RY - 1
RY_SPEC = [('code', '编号'), ('name', '姓名★'), ('dept', '事业部'), ('rtype', '类型'), ('rule', '结算方式'),
           ('fa', '高开返点\n（发／不发：底价结算的填不发）')]
RYc = cols_of(RY_SPEC)
RYH = dict(rt='H', fa='I', first='J')                       # hidden: 类型码, 发=1／不发=2, first row of this name (1／0)
SYH = dict(st='V', insc='W', first='X')                     # 商业登记 hidden: 类型码, in the 3.5/16.5 scope (1/0), first row of the name

# ---------------------------------------------------------------- 商品登记
SP_HR, SP_R0 = 2, 3
N_SP = cap(200, 30)
SP1 = SP_R0 + N_SP - 1
SP_SPEC = [('code', '编码'), ('name', '商品简称★\n（唯一，各表都填这个）'), ('spec', '规格'), ('unit', '单位'), ('pack', '件装量'),
           ('sup', '供应商'), ('maker', '生产企业'), ('cost', '进货价'), ('dj', '底价\n（业务员结算价）'), ('gh', '供货价'),
           ('retail', '零售价'), ('note', '备注'), ('cat', '大类\n（产品利润分析合在一起看）'),
           ('gift', '赠品计入\n（随哪个大类送的；成本算杯子）')]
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
QY_SPEC = [('item', '项目★'), ('obj', '对象\n（客户、商业、人员、往来单位）'), ('amt', '金额★\n（开账那天的余额）'), ('note', '说明'),
           ('st', '核销状态\n（应收、应付、预付：已付清／未付清）')]
QYc = cols_of(QY_SPEC)
QYH = dict(nk='G')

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
ZJ_SPEC = [('date', '日期★'), ('acct', '账户★'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'), ('bal', '余额\n（这个账户记到这一行）'),
           ('cat', '收支类别'), ('peer', '对方账户\n（内部转账才填）'), ('obj', '对象（货款可空）\n其他按原规则填写'), ('note', '备注')]
ZJc = cols_of(ZJ_SPEC)                                      # A..J
ZJH_KEYS = ['has', 'du', 'acc', 'cat', 'ct', 'peer', 'pe', 'ok', 'net']
ZJH = cols_of([(k, k) for k in ZJH_KEYS], 12)               # L..T
ZJ_DASH = dict(start='C2', end='C3', inc='C4', out='C5', net='C6', bal='C7', acc0=3, acc1=9)

# ---------------------------------------------------------------- 采购录入 (title row 1, dashboard rows 2..7, header row 8)
GJ_HR, GJ_R0 = 8, 9
GJ_SPEC = [('date', '发货日期★'), ('idate', '入库日期★'), ('biz', '入库商业★'), ('sup', '供应商★'), ('prod', '商品★'), ('qty', '数量★'),
           ('price', '进货价\n（空＝价格表）'), ('amt', '金额\n（自动＝数量×进货价）'), ('disc', '折算\n（写在这张票的第一行）'),
           ('terms', '结算方式'), ('invamt', '发票金额\n（写在这张票的第一行）'), ('invst', '发票情况'),
           ('st', '核销状态（已付清/部分清/未付清）')]
GJc = cols_of(GJ_SPEC)                                      # A..M
GJH_KEYS = ['has', 'du', 'idu', 'brow', 'prow', 'ok', 'ibpk']
GJH = cols_of([(k, k) for k in GJH_KEYS], 15)               # O..U

# ---------------------------------------------------------------- 销售录入 (title row 1, dashboard rows 2..7, header row 8)
XS_HR, XS_R0 = 8, 9
XS_SPEC = [('date', '日期★'), ('biz', '出库商业★'), ('cus', '客户名称★'), ('sp', '业务员/代理/直营'), ('prod', '商品名称★'),
           ('qty', '数量★\n（退货填负数）'), ('price', '单价\n（空＝供货价）'), ('amt', '金额\n（自动＝数量×单价）'), ('settle', '结款方式'),
           ('days', '帐期天数'), ('inv', '发票情况'), ('invamt', '发票金额'), ('exp', '运费'), ('dj', '底价'), ('djamt', '底价结算'),
           ('p35', '3.5点\n（不开票：高开×3.5%）'), ('p165', '16.5点\n（开票：高开×16.5%）'),
           ('st', '核销状态（已付清/部分清/未付清）')]
XSc = cols_of(XS_SPEC)                                      # A..R
XSH_KEYS = ['has', 'du', 'krow', 'prow', 'prw', 'rt', 'fa', 'brow', 'bt', 'insc', 'ok', 'bpk', 'fast', 'pk1', 'pk2']
XSH = cols_of([(k, k) for k in XSH_KEYS], 20)               # T..AH (pk1, pk2: the row's small codes packed, one lookup each for the report)
# pk1 = krow + 4096×(prow+1) + 1048576×prw + 134217728×du (日期, 0 或 36526～73050);  pk2 = rt + 4×fa + 16×(brow+1) + 512×bt + 2048×insc + 4096×ok + 8192×fast
#       + 16384×核销状态码 (0 空, 1 已付清, 2 部分清, 3 未付清, 4 别的字) + 131072×发票情况码 (0 空, 1 是, 2 否, 3 别的字)
#       + 524288×结款方式码 (0 空, 1..20 结算方式表第几行, 31 不在表里)
PK = dict(k1=4096, k2=1048576, du=2 ** 27, st=16384, inv=131072, settle=524288, settle_bad=31)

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


# ---------------------------------------------------------------- 直营红包费用 (light)
HB_HR, HB_R0 = 2, 3
HB_SPEC = [('month', '日期★'), ('cus', '客户★\n（连锁）'), ('prod', '商品'), ('qty', '销售数量'), ('unit', '红包单价'), ('amt', '金额'),
           ('blank', ''), ('policy', '活动政策'), ('note', '备注')]
HBc = cols_of(HB_SPEC)                                      # A..I
HBH = dict(has='K', lo='L', hi='M')

# ---------------------------------------------------------------- 商业费用 (商业每月的费用单)
FY_HR, FY_R0 = 2, 3
N_FY = cap(300, 20)
FY1 = FY_R0 + N_FY - 1
FY_SPEC = [('month', '日期★'), ('biz', '商业★'), ('f1', '管理费（2%/3%）'), ('f2', '发票费1%'), ('f3a', '高开费9%'), ('f3b', '高开费13%'),
           ('f5', '快递费'), ('f6', '纸张费'), ('tot', '合计金额'), ('note', '备注')]
FYc = cols_of(FY_SPEC)
FY_FEES = ['f1', 'f2', 'f3a', 'f3b', 'f5', 'f6']

# ---------------------------------------------------------------- 后勤工资费用 (一人一月一行; light)
GZ_HR, GZ_R0 = 2, 3
GZ_SPEC = [('month', '日期★'), ('name', '姓名★'), ('post', '岗位'), ('base', '基本工资'), ('sen', '工龄工资'), ('bonus', '效益业绩/奖金'),
           ('travel', '出差补贴'), ('ins1', '养老(个人）'), ('ins2', '医疗(个人）'), ('ins3', '失业险（个人）'), ('ins4', '大额医疗（个人）'),
           ('oded', '其他扣款'), ('pay', '实发工资')]
GZc = cols_of(GZ_SPEC)
GZ_CARRY = ['post', 'base', 'sen', 'ins1', 'ins2', 'ins3', 'ins4']   # default = the same person's last row above
GZH = dict(has='O')

# ---------------------------------------------------------------- 往来调整 (note row 2, header row 3; light)
TZ_HR, TZ_R0 = 3, 4
TZ_SPEC = [('date', '日期★'), ('obj', '对象★'), ('atype', '类型★'), ('amt', '金额★'), ('memo', '摘要')]
TZc = cols_of(TZ_SPEC)
TZH = dict(has='G', nk='H')

# first data row / header row of every list sheet
ROW0 = {JC: JR0, SY: SY_R0, KH: KH_R0, RY: RY_R0, SP: SP_R0, RW: RW_R0, JG: JG_R0, QY: QY_R0, BZ: BZ_R0, ZJ: ZJ_R0, GJ: GJ_R0,
        XS: XS_R0, KC: KC_R0, HB: HB_R0, FY: FY_R0, GZ: GZ_R0, TZ: TZ_R0}
HROW = {JC: JC_HR, SY: SY_HR, KH: KH_HR, RY: RY_HR, SP: SP_HR, RW: RW_HR, JG: JG_HR, QY: QY_HR, BZ: BZ_HR, ZJ: ZJ_HR, GJ: GJ_HR,
        XS: XS_HR, KC: KC_HR, HB: HB_HR, FY: FY_HR, GZ: GZ_HR, TZ: TZ_HR}
LIGHT = [ZJ, GJ, XS, HB, GZ, TZ]
LIGHT_SPEC = {ZJ: (ZJ_SPEC, ZJc, ZJH), GJ: (GJ_SPEC, GJc, GJH), XS: (XS_SPEC, XSc, XSH), HB: (HB_SPEC, HBc, HBH),
              GZ: (GZ_SPEC, GZc, GZH), TZ: (TZ_SPEC, TZc, TZH)}
# the columns whose content makes a light row "used" (有内容)
HAS_KEYS = {ZJ: ['date', 'acct', 'memo', 'inc', 'out', 'cat', 'peer', 'obj'],
            GJ: ['date', 'idate', 'biz', 'sup', 'prod', 'qty', 'disc'],
            XS: ['date', 'biz', 'cus', 'sp', 'prod', 'qty'],
            HB: ['month', 'cus', 'prod', 'unit'], GZ: ['month', 'name'], TZ: ['date', 'obj', 'atype', 'amt']}
SHEET_NO = {s: i + 1 for i, s in enumerate(ENTRY_SHEETS)}
# how far the report book's src_ names read: a light sheet down to SRC_N (its mirror can be made longer); a register (fixed rows)
# only down to its last row and a margin (a lookup in another file copies the whole range in LibreOffice)
SRC_LAST = {JC: max(CAT1, ACC1, JR0 + len(SET_KEYS)) + 20, SY: SY1 + 20, KH: max(KH1, JS1) + 20, RY: RY1 + 20, SP: SP1 + 20,
            RW: RW1 + 20, JG: JG1 + 20, QY: QY1 + 20, BZ: BZ1 + 20, KC: KC1 + 20, FY: FY1 + 20}
# the light sheets' rows end at PHYS[sheet] (set by build_entry: rows in use + RESERVE); the last row of their whole-column ranges
COLMAX = {ZJ: ZJ_R0 + CAP[ZJ] + 2000, GJ: GJ_R0 + CAP[GJ] + 1000, XS: XS_R0 + CAP[XS] + 4000, HB: HB_R0 + CAP[HB] + 500,
          GZ: GZ_R0 + CAP[GZ] + 300, TZ: TZ_R0 + CAP[TZ] + 400}
