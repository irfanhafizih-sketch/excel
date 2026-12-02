"""A098 家电零售（一个门店、一个仓库，零售为主、少数批发客户） — 录入本的表名、容量、栏位。
每张清单：第 1 列标题、第 2 列说明、第 3 列表头、资料从第 4 列（R0）。栏位是 (key, 表头) 清单，字母按顺序给；隐藏的辅助栏在看得见的栏后面（空一栏）。

口径：
- 钱都记在【资金台帐】（所有账户混合登记，每一行即时算这个账户记到这一行的余额）；【销货登记】【进货登记】只记货和金额（应收、应付），
  收客户的钱、付供应商的钱在资金台帐记「收货款」「付货款」（填客户、供应商），冲应收应付。零售当场收的钱也记在资金台帐（可以一天一个账户记一行）。
- 国补（以旧换新）：销货一行的金额＝售价全额（收入）；国补「是」的，国补补贴（淡绿＝金额×国补比例，单件上限）记在「国补往来单位」
  （基础资料设的客户，预设「国补补贴」）的应收，其余（客户实付 85%）记在这一行的客户；政府的钱到了在资金台帐「国补政府补贴15%」账户记
  「收国补补贴」（客户填国补补贴），顾客付的在「国补个人实付85%」账户记「收货款」。
- 成本按移动加权平均（报表本算）：每个商品所有位置（门店、仓库）一起算平均价，位置只管数量；同一天先进货、再销货、最后库存调整；
  客户退货按当时的平均价退回，退给供应商按退货金额冲；卖光那一笔用剩下的金额（不留尾差）；没有库存还出库按最近的平均价（再没有按参考进价）。
  调拨只挪位置，不影响成本。
- 应收＝期初应收＋销货（客户的部分）－收款±往来调整；应付＝期初应付＋进货－付款－返利价保。往来款（员工借支、押金、老板往来）按收支类别
  各算一个余额（正＝其他应收，负＝其他应付）；借款、股东投入也按类别。分不了类的钱照样算账户余额，资产负债表列「待查」。
A098_SMALL=1：开发用的小容量（跑得快，不能交付）。"""
import os

SMALL = os.environ.get('A098_SMALL') == '1'

CO = 'A098'
ENTRY_FILE = f'{CO}-1_录入本.xlsx'
REPORT_FILE = f'{CO}-2_报表本.xlsx'

GD = '填写说明'
XS = '销货登记'
JH = '进货登记'
ZJ = '资金台帐'
TZ = '库存调整'
WT = '往来调整'
SP = '商品资料'
KH = '客户'
GY = '供应商'
FA = '固定资产'
JC = '基础资料'
MSG = '提示文字'
ENTRY_SHEETS = [GD, XS, JH, ZJ, TZ, WT, SP, KH, GY, FA, JC, MSG]

R0 = 4
N_XS = 300 if SMALL else 10000      # 销货登记（一天 25 行，大约一年多）
N_JH = 150 if SMALL else 4000       # 进货登记
N_ZJ = 200 if SMALL else 6000       # 资金台帐
N_TZ = 60 if SMALL else 1000        # 库存调整
N_WT = 30 if SMALL else 500         # 往来调整
N_SP = 60 if SMALL else 1000        # 商品资料（型号）
N_KH = 40 if SMALL else 500         # 客户
N_GY = 20 if SMALL else 200         # 供应商
N_FA = 20 if SMALL else 100         # 固定资产
XS1, JH1, ZJ1, TZ1, WT1 = (R0 + n - 1 for n in (N_XS, N_JH, N_ZJ, N_TZ, N_WT))
SP1, KH1, GY1, FA1 = (R0 + n - 1 for n in (N_SP, N_KH, N_GY, N_FA))
ZJ_WIN = 300                        # 资金台帐：往上找同一个账户的上一笔，先找这么多行

D_MIN, D_MAX = 36526, 73415         # 2000-01-01 ～ 2100-12-31（这之外的日期算填错）
D_BASE = 36000                      # 键里的日期＝日期－36000

# 动账（报表本的移动加权平均）：进货、销货、库存调整（不含调拨）每一行一个位置；键＝商品序×1E11＋(日期－36000)×1E6＋来源×1E5＋位置
#   来源：1 进货、2 销货、3 库存调整（同一天先进货、再销货、最后调整）
N_DY = N_JH + N_XS + N_TZ
DY_JH, DY_XS, DY_TZ = 0, N_JH, N_JH + N_XS
KEY_P, KEY_D, KEY_S = 10 ** 11, 10 ** 6, 10 ** 5
assert N_DY < KEY_S and N_SP * KEY_P < 9 * 10 ** 15
assert (N_SP + 1) * KEY_P * 2 ** -48 < 0.9       # LibreOffice 比较数字的相对误差 2^-48：相邻的键差 1 要分得开

XS_TYPES = ['销售', '退货', '补差价', '退款']
XS_SIGN = [1, -1, 1, -1]
JH_TYPES = ['进货', '退货', '补差价', '退款']
JH_SIGN = [1, -1, 1, -1]
QTY_TYPES = 2                       # 类型 1、2 动库存（有数量），3、4 只算钱
TZ_TYPES = ['调拨', '盘盈', '盘亏', '报损']
TZ_SIGN = [0, 1, -1, -1]
WT_TYPES = ['返利抵货款', '价保补差', '销售折让', '坏账核销']   # 1、2 供应商（冲应付、冲减成本）；3 客户（冲应收、冲减收入）；4 客户（冲应收、营业外支出）
WT_PARTY = [2, 2, 1, 1]             # 1 客户、2 供应商
YES = '是'

# 收支类别的类型（决定怎么记）和利润表项目
CAT_TYPES = ['收货款', '付货款', '费用', '其他收入', '往来款', '借款', '股东投入', '股东取款', '购置资产', '内部转账']
CT = {t: i + 1 for i, t in enumerate(CAT_TYPES)}
ITEMS = ['销售费用', '管理费用', '财务费用', '税金及附加', '营业外支出', '所得税费用',      # 费用 1..6
         '其他业务收入', '营业外收入', '冲减营业成本', '冲减财务费用']                     # 其他收入 7..10
IT = {t: i + 1 for i, t in enumerate(ITEMS)}
ITEM_OK = {CT['费用']: (1, 2, 3, 4, 5, 6), CT['其他收入']: (7, 8, 9, 10)}
ITEM_DEFAULT = {CT['费用']: 2, CT['其他收入']: 8}
ACC_TYPES = ['现金', '银行', '微信', '支付宝', '国补', '个人卡', '其他']
CUS_KINDS = ['零售', '批发', '国补', '其他']

# ---------------------------------------------------------------- 基础资料
# A:B ① 设置 rows 5..；D:I ② 资金账户；K:P ③ 收支类别；R:S ④ 位置；U ⑤ 品类；W ⑥ 品牌；Y ⑦ 单位；AA.. 隐藏
SET_KEYS = ['shop', 'open', 'gb_party', 'gb_rate', 'gb_cap', 'loc_jh', 'loc_xs', 'pre_xs', 'pre_jh', 'life', 'salv', 'term',
            'maker']
SET = {k: 5 + i for i, k in enumerate(SET_KEYS)}
SET_LABELS = {'shop': '店名（报表、对账单的抬头）', 'open': '开账日期（这天以前的单据不算；期初＝这天开始时的数）',
              'gb_party': '国补往来单位（国补补贴记在这个客户的应收；要在【客户】表里）',
              'gb_rate': '国补默认比例（商品没填国补比例就按这个）', 'gb_cap': '国补单件上限（元，空着＝不封顶）',
              'loc_jh': '进货默认位置（进货登记位置空着＝这个）', 'loc_xs': '销货默认位置（销货登记位置空着＝这个）',
              'pre_xs': '销货单号前缀', 'pre_jh': '进货单号前缀', 'life': '固定资产默认折旧月数', 'salv': '固定资产默认残值率',
              'term': '账龄提醒天数（客户欠款超过这么多天算逾期）', 'maker': '制单人（对账单下面）'}
PCT_KEYS = ('gb_rate', 'salv')
ACC0, N_ACC = 5, 30
ACC1 = ACC0 + N_ACC - 1
ACCc = dict(name='D', type='E', open='F', no='G', note='H', tip='I')
CAT0, N_CAT = 5, 60
CAT1 = CAT0 + N_CAT - 1
CATc = dict(name='K', type='L', item='M', open='N', note='O', tip='P')
LOC0, N_LOC = 5, 4
LOC1 = LOC0 + N_LOC - 1
LOCc = dict(name='R', note='S')
PC0, N_PC = 5, 40                   # 品类
PC1 = PC0 + N_PC - 1
PCc = 'U'
BR0, N_BR = 5, 40                   # 品牌
BR1 = BR0 + N_BR - 1
BRc = 'W'
UN0, N_UN = 5, 20                   # 单位
UN1 = UN0 + N_UN - 1
UNc = 'Y'
# 隐藏：AA 账户类型码、AB 账户有效、AC 类别类型码、AD 类别项目码、AE 类别有效、AF 位置有效；AH:AI 报表本要读的格子；AK.. 下拉的类型清单
JCH = dict(acc_t='AA', acc_ok='AB', cat_t='AC', cat_i='AD', cat_ok='AE', loc_ok='AF')
HC_LABEL, HC = 'AH', 'AI'
HC_ITEMS = ['开账日', '零售客户序', '国补单位序', '国补比例', '国补上限', '进货位置序', '销货位置序', '默认月数', '默认残值率', '账龄天数',
            '最后记录日', '最早记录日', '销货红字', '销货注意', '进货红字', '进货注意', '资金红字', '资金注意', '调整红字', '往来调整红字',
            '商品红字', '商品注意', '客户红字', '供应商红字', '资产红字', '基础资料红字', '商品个数', '客户个数', '供应商个数']
TYPES_COL = {'xs': 'AK', 'jh': 'AL', 'tz': 'AM', 'wt': 'AN', 'ct': 'AO', 'it': 'AP', 'at': 'AQ', 'ck': 'AR', 'yes': 'AS'}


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


# ---------------------------------------------------------------- 商品资料（一个型号一行）
SP_SPEC = [('seq', '序号'), ('code', '型号★\n（不能重复；进货、销货\n都用型号找商品）'), ('name', '品名\n（例如 对开门冰箱）'),
           ('cat', '品类'), ('brand', '品牌'), ('unit', '单位'), ('cost', '参考进价\n（进货单价默认；\n没有库存时的成本）'),
           ('price', '参考售价\n（销货单价默认）'), ('gb', '国补比例\n（空＝默认）'), ('warn', '预警值\n（结存≤这个就提醒）'),
           ('q1', '期初数量\n位置1'), ('q2', '期初数量\n位置2'), ('q3', '期初数量\n位置3'), ('q4', '期初数量\n位置4'),
           ('c0', '期初单价\n（淡绿＝参考进价）'), ('v0', '期初金额\n（淡绿＝数量×单价）'), ('stop', '停用'), ('note', '备注'),
           ('tip', '这一行的问题'),
           ('key', '型号(用)'), ('first', '第一个'), ('ok', '有效'), ('q0', '期初数量合计'), ('v0v', '期初金额(用)'), ('pci', '品类序'),
           ('bri', '品牌序'), ('gbr', '国补比例(用)')]
SPc = cols_of(SP_SPEC, gap_before='key')
SP_HIDDEN = hidden_after(SP_SPEC, 'key')
SP_INPUT = ['code', 'name', 'cat', 'brand', 'unit', 'cost', 'price', 'gb', 'warn', 'q1', 'q2', 'q3', 'q4', 'stop', 'note']
SP_CALC = ['c0', 'v0']
SP_Q = ['q1', 'q2', 'q3', 'q4']

# ---------------------------------------------------------------- 客户、供应商
KH_SPEC = [('seq', '序号'), ('name', '客户名称★\n（不能重复）'), ('kind', '类型\n（零售、批发、国补、其他）'), ('phone', '电话'),
           ('addr', '地址'), ('open', '期初应收\n（开账那天：正＝欠我们，\n负＝预收）'), ('note', '备注'), ('tip', '这一行的问题'),
           ('key', '名称(用)'), ('first', '第一个'), ('ok', '有效'), ('kc', '类型码')]
KHc = cols_of(KH_SPEC, gap_before='key')
KH_HIDDEN = hidden_after(KH_SPEC, 'key')
KH_INPUT = ['name', 'kind', 'phone', 'addr', 'open', 'note']
GY_SPEC = [('seq', '序号'), ('name', '供应商名称★\n（不能重复）'), ('contact', '联系人'), ('phone', '电话'),
           ('open', '期初应付\n（开账那天：正＝我们欠他，\n负＝预付）'), ('note', '备注'), ('tip', '这一行的问题'),
           ('key', '名称(用)'), ('first', '第一个'), ('ok', '有效')]
GYc = cols_of(GY_SPEC, gap_before='key')
GY_HIDDEN = hidden_after(GY_SPEC, 'key')
GY_INPUT = ['name', 'contact', 'phone', 'open', 'note']

# ---------------------------------------------------------------- 销货登记（一行一个型号）
XS_SPEC = [('date', '日期★\n（空着＝跟上一行一样）'), ('no', '单据编号\n（淡绿＝自动编）'),
           ('cust', '客户\n（空着＝零售客户；\n批发客户要填）'), ('type', '类型\n（空着＝销售）'), ('code', '型号'),
           ('name', '品名\n（淡绿＝商品资料的）'), ('cat', '品类'), ('brand', '品牌'), ('loc', '出库位置\n（空＝默认位置）'),
           ('qty', '数量\n（正数）'), ('price', '单价\n（淡绿＝参考售价）'), ('amt', '金额★\n（淡绿＝数量×单价）'),
           ('gb', '国补\n（是＝以旧换新补贴）'), ('sub', '国补补贴\n（淡绿＝金额×比例，\n单件封顶）'), ('pay', '客户实付\n（金额－补贴）'),
           ('note', '备注（送货地址、安装…）'), ('tip', '这一行的问题'),
           ('du', '日期(用)'), ('cu', '客户(用)'), ('ctt', '有内容'), ('nw', '新单'), ('sq', '当天第几单'), ('bn', '单号(用)'),
           ('ci', '客户序'), ('tc', '类型码'), ('sg', '正负'), ('pi', '商品序'), ('li', '位置序'), ('q', '数量(用)'), ('a', '金额(用)'),
           ('sb', '补贴(用)'), ('ok', '算不算'), ('err', '红字')]
XSc = cols_of(XS_SPEC, gap_before='du')
XS_HIDDEN = hidden_after(XS_SPEC, 'du')
XS_INPUT = ['date', 'cust', 'type', 'code', 'loc', 'qty', 'gb', 'note']
XS_CALC = ['no', 'name', 'cat', 'brand', 'price', 'amt', 'sub']

# ---------------------------------------------------------------- 进货登记
JH_SPEC = [('date', '日期★\n（空着＝跟上一行一样）'), ('no', '单据编号\n（淡绿＝自动编）'),
           ('sup', '供应商★\n（同一张单下面\n可以空着）'), ('type', '类型\n（空着＝进货）'), ('code', '型号'),
           ('name', '品名\n（淡绿＝商品资料的）'), ('cat', '品类'), ('brand', '品牌'), ('loc', '入库位置\n（空＝默认位置）'),
           ('qty', '数量\n（正数）'), ('price', '单价\n（淡绿＝参考进价）'), ('amt', '金额★\n（淡绿＝数量×单价）'),
           ('note', '备注'), ('tip', '这一行的问题'),
           ('du', '日期(用)'), ('su', '供应商(用)'), ('ctt', '有内容'), ('nw', '新单'), ('sq', '当天第几单'), ('bn', '单号(用)'),
           ('si', '供应商序'), ('tc', '类型码'), ('sg', '正负'), ('pi', '商品序'), ('li', '位置序'), ('q', '数量(用)'), ('a', '金额(用)'),
           ('ok', '算不算'), ('err', '红字')]
JHc = cols_of(JH_SPEC, gap_before='du')
JH_HIDDEN = hidden_after(JH_SPEC, 'du')
JH_INPUT = ['date', 'sup', 'type', 'code', 'loc', 'qty', 'note']
JH_CALC = ['no', 'name', 'cat', 'brand', 'price', 'amt']

# ---------------------------------------------------------------- 库存调整（调拨、盘盈、盘亏、报损）
TZ_SPEC = [('date', '日期★'), ('type', '类型★\n（调拨、盘盈、盘亏、报损）'), ('code', '型号★'), ('name', '品名'),
           ('loc', '位置\n（空＝默认位置；\n调拨＝调出）'), ('loc2', '调入位置\n（调拨才填）'), ('qty', '数量★\n（正数）'),
           ('amt', '金额\n（盘盈才填；空＝\n按当时平均成本）'), ('note', '原因／备注'), ('tip', '这一行的问题'),
           ('du', '日期(用)'), ('tc', '类型码'), ('sg', '正负'), ('pi', '商品序'), ('li', '位置序'), ('l2', '调入位置序'), ('q', '数量(用)'),
           ('av', '盘盈金额'), ('ok', '算不算'), ('err', '红字')]
TZc = cols_of(TZ_SPEC, gap_before='du')
TZ_HIDDEN = hidden_after(TZ_SPEC, 'du')
TZ_INPUT = ['date', 'type', 'code', 'loc', 'loc2', 'qty', 'amt', 'note']

# ---------------------------------------------------------------- 往来调整（不经过账户的冲帐）
WT_SPEC = [('date', '日期★'), ('type', '类型★'), ('cust', '客户\n（销售折让、坏账核销）'), ('sup', '供应商\n（返利抵货款、价保补差）'),
           ('amt', '金额★\n（正数）'), ('note', '说明'), ('tip', '这一行的问题'),
           ('du', '日期(用)'), ('tc', '类型码'), ('ci', '客户序'), ('si', '供应商序'), ('a', '金额(用)'), ('ok', '算不算'), ('err', '红字')]
WTc = cols_of(WT_SPEC, gap_before='du')
WT_HIDDEN = hidden_after(WT_SPEC, 'du')
WT_INPUT = ['date', 'type', 'cust', 'sup', 'amt', 'note']

# ---------------------------------------------------------------- 资金台帐（所有账户混合登记，一笔一行）
ZJ_SPEC = [('date', '日期★'), ('acct', '账户★\n（空＝第一个账户）'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'),
           ('bal', '余额\n（这个账户\n记到这一行）'), ('cus', '客户\n（收货款、退款）'), ('sup', '供应商\n（付货款、退款）'),
           ('cat', '收支类别\n（淡绿＝自动，可改）'), ('peer', '对方账户\n（内部转账才填）'), ('obj', '往来对象\n（员工、押金…）'),
           ('note', '备注'), ('tip', '这一行的问题'),
           ('key', '账户(用)'), ('pkey', '对方账户(用)'), ('prow', '上一笔'), ('pprow', '对方上一笔'), ('pbal', '对方余额'),
           ('du', '日期(用)'), ('ai', '账户序'), ('pi', '对方账户序'), ('ci', '客户序'), ('si', '供应商序'), ('cti', '类别序'),
           ('ct', '类型码'), ('it', '项目码'), ('net', '净额'), ('cls', '归类'), ('ok', '算不算'), ('err', '红字')]
ZJc = cols_of(ZJ_SPEC, gap_before='key')
ZJ_HIDDEN = hidden_after(ZJ_SPEC, 'key')
ZJ_INPUT = ['date', 'acct', 'memo', 'inc', 'out', 'cus', 'sup', 'peer', 'obj', 'note']
ZJ_CALC = ['cat']

# ---------------------------------------------------------------- 固定资产
FA_SPEC = [('seq', '序号'), ('name', '资产名称★'), ('kind', '类别'), ('date', '购入日期★'), ('cost', '原值★'),
           ('life', '折旧月数\n（空＝默认）'), ('salv', '残值率\n（空＝默认）'), ('pre', '开账前已提折旧\n（开账前买的；\n空＝自动算）'),
           ('dd', '处置日期\n（卖掉、报废）'), ('note', '备注'), ('mdep', '月折旧额'), ('tip', '这一行的问题'),
           ('ok', '有效'), ('du', '购入日(用)'), ('ms', '购入月序'), ('n', '月数(用)'), ('sv', '残值率(用)'), ('cap', '可提总额'),
           ('p0', '开账前已提(用)'), ('bm', '起算月序'), ('dd_u', '处置日(用)'), ('md', '处置月序'), ('err', '红字')]
FAc = cols_of(FA_SPEC, gap_before='ok')
FA_HIDDEN = hidden_after(FA_SPEC, 'ok')
FA_INPUT = ['name', 'kind', 'date', 'cost', 'life', 'salv', 'pre', 'dd', 'note']
FA_KINDS = '车辆,电子设备,办公家具,门店装修设备,其他'
