"""A094 茗博家具 — 家具店进销存：录入本的表名、容量、栏位。每张清单：第 1 列标题、第 2 列说明、第 3 列表头、资料从第 4 列（R0）。
栏位是 (key, 表头) 清单，字母按顺序给；隐藏的辅助栏在看得见的栏后面（空一栏）。

口径：
- 【销货登记】【进货登记】一行一个商品（照销售单的表头：日期、单据编号、往来单位、地址、电话，下面品名、规格、单位、数量、单价、金额、件数、
  备注）。同一张单第二行起，日期、客户（供应商）可以空着＝跟上一行一样；单据编号（淡绿）＝前缀-日期-当天第几张单（日期或客户换了就是新的一张）。
- 类型决定正负（数量、金额、已收都填正数）：销货 销售/换货发出/补差价＋，退货/换货退回/退款－；进货 进货/换货收货/补差价＋，
  退货/换货退回/退款－。补差价、退款只算钱（数量不算）；没有产品编码的行（送货费、安装费…）只算钱、不算库存。
- 成本按移动加权平均（报表本算）：每个商品按日期排（同一天先进货、再销货、最后库存调整），每次进货重新算平均价，出库按当时的平均价；
  客户退货按当时的平均价退回，退给供应商按退货金额冲；卖光那一笔用剩下的金额（不留尾差）；没有库存还出库按最近的平均价（再没有按参考进价）。
- 应收＝期初应收＋销货金额－销货时已收－预订定金－收款登记；应付＝期初应付＋进货金额－进货时已付－付款登记。
- 预订：客户预订（预订登记）→ 向厂家订货 → 来货（进货登记，「预订客户」填是谁的，跟返货单一样；只有一个客户预订的产品不填也行）
  → 销货给这个客户（同一个产品）就核销；先到先核（按预订日期）。
A094_SMALL=1：开发用的小容量（跑得快，不能交付）。"""
import os

SMALL = os.environ.get('A094_SMALL') == '1'

CO = 'A094'
ENTRY_FILE = f'{CO}-1_录入本.xlsx'
REPORT_FILE = f'{CO}-2_报表本.xlsx'

GD = '填写说明'
XS = '销货登记'
XD = '销售单'
JH = '进货登记'
SK = '收款登记'
FK = '付款登记'
TZ = '库存调整'
YD = '预订登记'
SP = '商品资料'
KH = '客户'
GY = '供应商'
JC = '基础资料'
MSG = '提示文字'
ENTRY_SHEETS = [GD, XS, XD, JH, SK, FK, TZ, YD, SP, KH, GY, JC, MSG]

R0 = 4
N_XS = 300 if SMALL else 10000      # 销货登记（一天 10 行，大约两年半）
N_JH = 150 if SMALL else 5000       # 进货登记
N_TZ = 40 if SMALL else 1000        # 库存调整（盘盈、盘亏、报损）
N_SK = 60 if SMALL else 3000        # 收款登记
N_FK = 40 if SMALL else 2000        # 付款登记
N_YD = 60 if SMALL else 2000        # 预订登记
N_SP = 60 if SMALL else 2000        # 商品资料
N_KH = 40 if SMALL else 1000        # 客户
N_GY = 20 if SMALL else 300         # 供应商
XS1, JH1, TZ1, SK1, FK1, YD1 = (R0 + n - 1 for n in (N_XS, N_JH, N_TZ, N_SK, N_FK, N_YD))
SP1, KH1, GY1 = (R0 + n - 1 for n in (N_SP, N_KH, N_GY))
N_WAY, N_UNIT, N_CAT = 20, 40, 40   # 基础资料：结算方式、单位、商品分类

D_MIN, D_MAX = 36526, 73415         # 2000-01-01 ～ 2100-12-31（这之外的日期算填错）
D_BASE = 36000                      # 键里的日期＝日期－36000（1998 年以后，2000 年以后的日期都是正的）

# 动账（报表本的移动加权平均）：一个进出一个位置（进货、销货、库存调整的每一行），键＝商品序×1E11＋(日期－36000)×1E6＋来源×1E5＋位置
#   来源：1 进货、2 销货、3 库存调整（同一天先进货、再销货、最后调整）
N_DY = N_JH + N_XS + N_TZ
DY_JH, DY_XS, DY_TZ = 0, N_JH, N_JH + N_XS          # 位置＝偏移＋第几行
KEY_P, KEY_D, KEY_S = 10 ** 11, 10 ** 6, 10 ** 5
assert N_DY < KEY_S and N_SP * KEY_P < 9 * 10 ** 15
# LibreOffice 比较数字时相对误差 2^-48（MATCH 二分查找也一样）：最大的键乘这个要小于 1（相邻的键差 1）
assert (max(N_SP, N_YD) + 1) * KEY_P * 2 ** -48 < 0.9

# 核销（预订）：预订、来货、销货每一行一个位置，键＝组×1E11＋(日期－36000)×1E6＋先后×1E5＋位置（组＝那个客户那个产品第一行预订的行）
N_HX = N_YD + N_JH + N_XS
HX_YD, HX_JH, HX_XS = 0, N_YD, N_YD + N_JH
assert N_HX < KEY_S

XS_TYPES = ['销售', '退货', '换货退回', '换货发出', '补差价', '退款']
XS_SIGN = [1, -1, -1, 1, 1, -1]
JH_TYPES = ['进货', '退货', '换货退回', '换货收货', '补差价', '退款']
JH_SIGN = [1, -1, -1, 1, 1, -1]
QTY_TYPES = 4                       # 类型 1～4 动库存（有数量），5、6 只算钱
TZ_TYPES = ['盘盈', '盘亏', '报损']
TZ_SIGN = [1, -1, -1]
VOID = '作废'

SLIP_K = 6                          # 销售单每页几行（三等分针式打印纸一页放得下）
SLIP_P = 4 if SMALL else 20         # 最多几页
SLIP_ROWS = 14                      # 一页几列：标题、日期、购货单位、表头、6 行、合计、结算、地址、电话


def _letters(n, start=1):
    out = []
    for i in range(start, start + n):
        s_, k = '', i
        while k:
            k, rem = divmod(k - 1, 26)
            s_ = chr(65 + rem) + s_
        out.append(s_)
    return out


def col_no(letter):
    n = 0
    for ch in letter:
        n = n * 26 + ord(ch) - 64
    return n


def cols_of(spec, start=1, gap_before=None):
    """(key, header) list -> {key: column letter}; gap_before = the first hidden key (one empty column is left before it)"""
    out, c = {}, start
    for k, _ in spec:
        if k == gap_before:
            c += 1
        out[k] = _letters(1, c)[0]
        c += 1
    return out


def hidden_after(spec, first):
    keys = [k for k, _ in spec]
    return keys[keys.index(first):]


# ---------------------------------------------------------------- 基础资料（① 设置 A:B，② 结算方式 D，③ 单位 F，④ 商品分类 H）
SET_KEYS = ['shop', 'company', 'title', 'addr', 'tel', 'bank', 'open', 'pre_xs', 'pre_jh', 'pre_yd', 'copies', 'maker']
SET = {k: 5 + i for i, k in enumerate(SET_KEYS)}
SET_LABELS = {'shop': '店名', 'company': '公司名称（对账单、报表的抬头）', 'title': '销售单标题',
              'addr': '店铺地址（印在销售单下面）', 'tel': '电话／微信（印在销售单下面）',
              'bank': '收款账户（印在销售单下面，例如 建行：卡号 户名）', 'open': '开账日期（这天以前的单据不算；期初＝这天开始时的数）',
              'pre_xs': '销售单号前缀', 'pre_jh': '进货单号前缀', 'pre_yd': '预订单号前缀',
              'copies': '销售单右边的联次（竖着印）', 'maker': '制单人（对账单下面）'}
WAY0 = UNIT0 = CAT0 = 5
WAY1, UNIT1, CAT1 = WAY0 + N_WAY - 1, UNIT0 + N_UNIT - 1, CAT0 + N_CAT - 1
HC_LABEL, HC = 'K', 'L'             # 隐藏的辅助格（报表本读这些）：标签、值（第 5 列起）
HC_ITEMS = ['最后记录日', '最早记录日', '销货红字', '销货注意', '进货红字', '进货注意', '收款红字', '付款红字', '调整红字',
            '预订红字', '预订注意', '商品红字', '客户红字', '供应商红字', '商品个数', '客户个数', '供应商个数']
TYPES_COL = {'xs': 'N', 'jh': 'O', 'tz': 'P'}   # 隐藏的类型清单（下拉用）

# ---------------------------------------------------------------- 商品资料
SP_SPEC = [('seq', '序号'), ('code', '产品编码★\n（不能重复）'), ('name', '品名★'), ('spec', '规格型号'), ('unit', '单位'),
           ('ppu', '每单位件数\n（件数＝数量×这个，\n空着不算件数）'), ('cat', '分类'), ('sup', '默认供应商\n（预订登记带出来）'),
           ('cost', '参考进价\n（进货单价默认；\n没有库存时的成本）'), ('price', '参考售价\n（销货单价默认）'),
           ('warn', '预警值\n（结存≤这个就提醒）'), ('q0', '期初数量\n（开账那天）'), ('c0', '期初单价\n（淡绿＝参考进价）'),
           ('v0', '期初金额\n（淡绿＝数量×单价）'), ('stop', '停用'), ('note', '备注'), ('tip', '这一行的问题'),
           ('key', '编码(用)'), ('first', '第一个'), ('ok', '有效'), ('q0v', '期初数量(用)'), ('v0v', '期初金额(用)')]
SPc = cols_of(SP_SPEC, gap_before='key')
SP_HIDDEN = hidden_after(SP_SPEC, 'key')
SP_INPUT = ['code', 'name', 'spec', 'unit', 'ppu', 'cat', 'sup', 'cost', 'price', 'warn', 'q0', 'stop', 'note']
SP_CALC = ['c0', 'v0']

# ---------------------------------------------------------------- 客户、供应商
KH_SPEC = [('seq', '序号'), ('name', '客户名称★\n（不能重复）'), ('addr', '地址'), ('phone', '电话'), ('contact', '联系人'),
           ('open', '期初应收\n（开账那天：正＝欠我们，\n负＝预收）'), ('note', '备注'), ('tip', '这一行的问题'),
           ('key', '名称(用)'), ('first', '第一个'), ('ok', '有效')]
KHc = cols_of(KH_SPEC, gap_before='key')
KH_HIDDEN = hidden_after(KH_SPEC, 'key')
KH_INPUT = ['name', 'addr', 'phone', 'contact', 'open', 'note']
GY_SPEC = [('seq', '序号'), ('name', '供应商名称★\n（不能重复）'), ('contact', '联系人'), ('phone', '电话'), ('addr', '地址'),
           ('open', '期初应付\n（开账那天：正＝我们欠他，\n负＝预付）'), ('note', '备注'), ('tip', '这一行的问题'),
           ('key', '名称(用)'), ('first', '第一个'), ('ok', '有效')]
GYc = cols_of(GY_SPEC, gap_before='key')
GY_HIDDEN = hidden_after(GY_SPEC, 'key')
GY_INPUT = ['name', 'contact', 'phone', 'addr', 'open', 'note']

# ---------------------------------------------------------------- 销货登记
XS_SPEC = [('date', '日期★\n（同一张单\n下面可空着）'), ('no', '单据编号\n（淡绿＝自动编）'), ('cust', '客户（购货单位）★\n（同一张单下面\n可以空着）'),
           ('addr', '地址\n（淡绿＝客户表的）'), ('phone', '电话\n（淡绿＝客户表的）'),
           ('type', '类型\n（空着＝销售）'), ('code', '产品编码'), ('name', '品名\n（淡绿＝商品资料的）'), ('spec', '规格'), ('unit', '单位'),
           ('qty', '数量\n（正数）'), ('price', '单价\n（淡绿＝预订价或\n参考售价）'), ('amt', '金额★\n（淡绿＝数量×单价）'),
           ('pcs', '件数'), ('rcv', '已收\n（当时收的钱）'), ('unpaid', '未收'), ('way', '结算方式'), ('note', '备注'),
           ('tip', '这一行的问题'),
           ('du', '日期(用)'), ('cu', '客户(用)'), ('ctt', '有内容'), ('nw', '新单'), ('sq', '当天第几单'), ('bn', '单号(用)'),
           ('ci', '客户序'), ('tc', '类型码'), ('sg', '正负'), ('pi', '商品序'), ('q', '数量(用)'), ('a', '金额(用)'),
           ('rv', '已收(用)'), ('ok', '算不算'), ('err', '红字'), ('mf', '印'), ('mc', '印累计')]
XSc = cols_of(XS_SPEC, gap_before='du')
XS_HIDDEN = hidden_after(XS_SPEC, 'du')
XS_INPUT = ['date', 'cust', 'type', 'code', 'qty', 'rcv', 'way', 'note']
XS_CALC = ['no', 'addr', 'phone', 'name', 'spec', 'unit', 'price', 'amt', 'pcs']

# ---------------------------------------------------------------- 进货登记
JH_SPEC = [('date', '日期★\n（同一张单\n下面可空着）'), ('no', '单据编号\n（淡绿＝自动编）'), ('sup', '供应商★\n（同一张单下面\n可以空着）'),
           ('type', '类型\n（空着＝进货）'), ('code', '产品编码'), ('name', '品名\n（淡绿＝商品资料的）'), ('spec', '规格'), ('unit', '单位'),
           ('qty', '数量\n（正数）'), ('price', '单价\n（淡绿＝参考进价）'), ('amt', '金额★\n（淡绿＝数量×单价）'), ('pcs', '件数'),
           ('paid', '已付\n（当时付的钱）'), ('unpaid', '未付'), ('way', '付款方式'),
           ('tag', '预订客户\n（来货是哪个客户\n预订的；跟返货单一样）'), ('note', '备注'), ('tip', '这一行的问题'),
           ('du', '日期(用)'), ('su', '供应商(用)'), ('ctt', '有内容'), ('nw', '新单'), ('sq', '当天第几单'), ('bn', '单号(用)'),
           ('si', '供应商序'), ('tc', '类型码'), ('sg', '正负'), ('pi', '商品序'), ('q', '数量(用)'), ('a', '金额(用)'),
           ('pd', '已付(用)'), ('tg', '预订客户(用)'), ('ok', '算不算'), ('err', '红字')]
JHc = cols_of(JH_SPEC, gap_before='du')
JH_HIDDEN = hidden_after(JH_SPEC, 'du')
JH_INPUT = ['date', 'sup', 'type', 'code', 'qty', 'paid', 'way', 'tag', 'note']
JH_CALC = ['no', 'name', 'spec', 'unit', 'price', 'amt', 'pcs']

# ---------------------------------------------------------------- 收款登记、付款登记
SK_SPEC = [('date', '日期★'), ('cust', '客户★'), ('amt', '金额★\n（负数＝退钱给客户）'), ('way', '收款方式'), ('ref', '关联单号'),
           ('note', '备注'), ('tip', '这一行的问题'), ('du', '日期(用)'), ('cu', '客户(用)'), ('ci', '客户序'), ('ok', '算不算'), ('err', '红字')]
SKc = cols_of(SK_SPEC, gap_before='du')
SK_HIDDEN = hidden_after(SK_SPEC, 'du')
SK_INPUT = ['date', 'cust', 'amt', 'way', 'ref', 'note']
FK_SPEC = [('date', '日期★'), ('sup', '供应商★'), ('amt', '金额★\n（负数＝供应商退钱）'), ('way', '付款方式'), ('ref', '关联单号'),
           ('note', '备注'), ('tip', '这一行的问题'), ('du', '日期(用)'), ('su', '供应商(用)'), ('si', '供应商序'), ('ok', '算不算'),
           ('err', '红字')]
FKc = cols_of(FK_SPEC, gap_before='du')
FK_HIDDEN = hidden_after(FK_SPEC, 'du')
FK_INPUT = ['date', 'sup', 'amt', 'way', 'ref', 'note']

# ---------------------------------------------------------------- 库存调整
TZ_SPEC = [('date', '日期★'), ('type', '类型★\n（盘盈、盘亏、\n报损）'), ('code', '产品编码★'), ('name', '品名'), ('spec', '规格'),
           ('unit', '单位'), ('qty', '数量★\n（正数：\n差多少）'), ('amt', '金额\n（只有盘盈可填；\n空着＝平均成本）'),
           ('note', '备注（原因）'), ('tip', '这一行的问题'),
           ('du', '日期(用)'), ('tc', '类型码'), ('sg', '正负'), ('pi', '商品序'), ('q', '数量(用)'), ('av', '金额(用)'), ('ok', '算不算'),
           ('err', '红字')]
TZc = cols_of(TZ_SPEC, gap_before='du')
TZ_HIDDEN = hidden_after(TZ_SPEC, 'du')
TZ_INPUT = ['date', 'type', 'code', 'qty', 'amt', 'note']
TZ_CALC = ['name', 'spec', 'unit']

# ---------------------------------------------------------------- 预订登记
YD_SPEC = [('date', '预订日期★\n（同一张单\n下面可空着）'), ('no', '预订单号\n（淡绿＝自动编）'),
           ('cust', '客户名称★\n（同一张单下面\n可以空着）'), ('phone', '电话\n（淡绿＝客户表的）'), ('code', '产品编码★'),
           ('name', '产品名称'), ('spec', '规格型号'), ('unit', '单位'), ('qty', '预订数量★'), ('price', '单价\n（淡绿＝参考售价）'),
           ('amt', '金额\n（淡绿＝数量×单价）'), ('dep', '定金\n（收的钱；算收款）'), ('sup', '供应商\n（淡绿＝默认供应商）'),
           ('odate', '向厂家订货日期'), ('ddate', '约定交货日期'), ('void', '作废\n（客户\n不要了\n选作废）'), ('note', '备注'),
           ('tip', '这一行的问题'),
           ('du', '日期(用)'), ('cu', '客户(用)'), ('ctt', '有内容'), ('nw', '新单'), ('sq', '当天第几单'), ('bn', '单号(用)'),
           ('ci', '客户序'), ('pi', '商品序'), ('gk', '客户产品'), ('ok', '算不算'), ('dp', '定金(用)'), ('err', '红字'),
           ('od', '订货日(用)'), ('dd', '交货日(用)'), ('vd', '作废(用)')]
YDc = cols_of(YD_SPEC, gap_before='du')
YD_HIDDEN = hidden_after(YD_SPEC, 'du')
YD_INPUT = ['date', 'cust', 'code', 'qty', 'dep', 'odate', 'ddate', 'void', 'note']
YD_CALC = ['no', 'phone', 'name', 'spec', 'unit', 'price', 'amt', 'sup']
