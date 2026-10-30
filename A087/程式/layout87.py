"""A087 (四家公司商贸：家纺、非主营、家具、窗帘四条业务线；国铁商城等平台接单，采购后销售，基本不压库存) — sheet names,
capacities and column letters of the entry book. Every column list is (key, header); the letters are worked out in order.

核算：业务线 4 条（家纺、非主营、家具、窗帘）＋共同（办公室）；核算单位＝家纺非主营（家纺＋非主营）、家具、窗帘、办公室，
另有「待分配」（流水没写业务线、也对不到订单的）。公司只是开店、开票、账户的主体，不单独核算利润。"""

ENTRY_FILE = 'A087-1_录入本.xlsx'
REPORT_FILE = 'A087-2_报表本.xlsx'
CO = 'A087'

GD = '使用说明'
JC = '基础资料'
DW = '往来单位'
DD = '订单明细'
FY = '费用登记'
ZJ = '资金流水'
FP = '资金分配'
QC = '期初余额'
XP = '销项发票'
JP = '进项发票'
MSG = '提示文字'
ENTRY_SHEETS = [GD, JC, DW, DD, FY, ZJ, FP, QC, XP, JP, MSG]

R0 = 4                   # first data row of the list sheets (header on row 3)

LINES = ['家纺', '非主营', '家具', '窗帘']           # 业务线 1..4
COMMON = '共同'                                      # 业务线 5 (办公室共同费用、共同收入：按月分摊给四条业务线)
LINE_CHOICES = LINES + [COMMON]
UNITS = ['家纺非主营', '家具', '窗帘', '办公室', '待分配']   # 核算单位 1..5
UNIT_OF_LINE = {1: 1, 2: 1, 3: 2, 4: 3, 5: 4}       # 业务线码 → 单位码 (0 → 5 待分配)
HOLDERS = UNITS[:4]                                  # 账户所属单位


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


def CI_(c):
    n = 0
    for ch in c:
        n = n * 26 + ord(ch) - 64
    return n


# ============================================================================ 基础资料（一张表分好几块，表头在第 4 行，资料从第 5 行）
B0 = 5
SET = dict(name=5, open=6, closed=7, taxmode=8, overdue=9, note=10)
SET_LABELS = {'name': '集团／账套名称（报表抬头）', 'open': '开账日期（从这一天开始用这套帐）',
              'closed': '已结账到（这个月末以前的月份算已结账；之后补登到这些月份的，首页列成「结账后调整」）',
              'taxmode': '税费口径（暂估＝按订单的暂估税费算利润；实缴＝按实际交的税算）',
              'overdue': '应收超过几天算逾期（从收入确认日算）', 'note': '备注'}
SET_DEFAULTS = {'taxmode': '暂估', 'overdue': 90}
TAXMODES = ['暂估', '实缴']

# ② 业务线（4 行固定）
BL0, BL1 = 5, 9           # rows 5..8 四条业务线，row 9 共同（办公室）
BLc = dict(name='D', unit='E', boss='F', taxr='G', note='H')
# ③ 公司
CP0, CP1 = 5, 14
CPc = dict(name='J', full='K', lines='L', note='M')
# ④ 平台
PF0, PF1 = 5, 34
PFc = dict(name='O', rate='P', note='Q', tip='R')
# ⑤ 店铺
SH0, SH1 = 5, 84
SHc = dict(name='T', plat='U', comp='V', line='W', rate='X', ic='Y', note='Z', tip='AA')
# ⑥ 业务类型
BT0, BT1 = 5, 54
BTc = dict(name='AC', mode='AD', frate='AE', tax='AF', note='AG', tip='AH')
BT_MODES = ['全额', '净额']
# ⑦ 资金账户
AC0, AC1 = 5, 64
ACc = dict(name='AJ', type='AK', owner='AL', unit='AM', open='AN', no='AO', note='AP', bal='AQ', tip='AR')
ACC_TYPES = ['公账', '私账', '微信', '支付宝', '现金', '其他']
# ⑧ 收支类别
LB0, LB1 = 5, 124
LBc = dict(name='AT', type='AU', item='AV', note='AW', tip='AX')
LB_TYPES = ['收货款', '付应付款', '订单费用', '费用', '其他收入', '税费', '往来', '借款', '股东', '内部转账']
KIND = {t: i + 1 for i, t in enumerate(LB_TYPES)}        # 0 = 没选对
COST_ITEMS = ['货物成本', '加工费', '人工安装费', '物流费', '辅料轨道', '其他直接费用', '平台费', '过单费']      # 成本项目 1..8
EXP_ITEMS = ['销售费用', '管理费用', '财务费用', '营业外支出']                                             # 9..12
INC_ITEMS = ['其他业务收入', '营业外收入']                                                                # 13..14
PL_ITEMS = COST_ITEMS + EXP_ITEMS + INC_ITEMS
PLI = {t: i + 1 for i, t in enumerate(PL_ITEMS)}
ITEMS_OF_KIND = {'订单费用': COST_ITEMS, '费用': EXP_ITEMS, '其他收入': INC_ITEMS + ['财务费用']}
ITEM_DEFAULT = {'订单费用': '其他直接费用', '费用': '管理费用', '其他收入': '其他业务收入'}
# ⑨ 共同费用分摊比例（按月生效：起用月份 ≤ 那个月、最近的一行）
FT0, FT1 = 5, 64
FTc = dict(month='AZ', l1='BA', l2='BB', l3='BC', l4='BD', tot='BE', note='BF', tip='BG')
# ⑩ 客户归并（订单里同一个客户的不同写法）
KA0, KA1 = 5, 304
KAc = dict(alias='BI', name='BJ', tip='BK')
JC_LAST = 'BK'
JCh = dict(open='BM', taxmode='BN', overdue='BO', closed='BP')     # hidden helpers (rows 5..)
JC_HID_FIRST = 'BM'
# hidden code columns next to the blocks
SHh = dict(plat_i='BR', line_i='BS', rate_u='BT', ic_u='BU', k='BV', dd='BW')
BTh = dict(mode_i='BY', frate_u='BZ', tax_u='CA')
ACh = dict(type_i='CC', unit_i='CD', k='CE', dd='CF')
LBh = dict(kind='CH', item_i='CI', k='CJ', dd='CK')
FTh = dict(key='CM')
PFh = dict(rate_u='CO')
CPh = dict(k='CQ', dd='CR')

# ============================================================================ 往来单位（供应商、合作方、员工、股东、平台、借款方…；客户在订单里直接写）
DW1 = 403                # rows 4..403
DW_COLS = [('name', '名称（各表填这个）'), ('type', '类型'), ('line', '常用业务线'), ('contact', '联系人'), ('phone', '电话'),
           ('bank', '收款账户'), ('note', '备注'),
           ('ap', '应付余额（记到最后；正＝我们欠他，负＝预付）'), ('o', '其他往来余额（正＝他欠我们）'), ('loan', '借款余额（我们欠他）'),
           ('tip', '提示'),
           ('type_i', '类型码'), ('k', '累计'), ('dd', '名称清单'), ('one', '第一个'), ('line_i', '业务线码')]
DWc = cols_of(DW_COLS)
DW_INPUT = ['name', 'type', 'line', 'contact', 'phone', 'bank', 'note']
DW_HIDDEN = ['type_i', 'k', 'dd', 'one', 'line_i']
DW_TYPES = ['供应商', '合作方', '平台', '员工', '股东', '借款方', '公司', '其他']

# ============================================================================ 订单明细（四个业务台账合成一张：一个商品一行，同一个订单号几行）
DD1 = 5003
DD_COLS = [('line', '业务线'), ('date', '下单日期'), ('rdate', '收入确认日（空＝下单日期）'), ('cus', '采购单位（客户）'),
           ('shop', '下单店铺'), ('no', '订单号'), ('pno', '平台单号／国铁采购单号'), ('item', '商品名称'), ('qty', '数量'),
           ('price', '单价'), ('amt', '金额（＝数量×单价，可以改）'), ('btype', '业务类型'), ('sup', '供应商（货物、加工付给谁）'),
           ('c1', '货物成本（布款）'), ('c2', '加工费'), ('c3', '人工安装费'), ('c4', '物流费'), ('c5', '辅料轨道'), ('c6', '其他直接费用'),
           ('c7', '平台费（平台回款时扣的）'), ('c8', '过单费（给合作方的）'), ('ic', '内部扣点（给店铺所属的业务线）'),
           ('tax', '税费（暂估）'), ('done', '成本已齐（是／空）'), ('note', '备注'),
           ('ototal', '订单总额（同订单号各行合计）'), ('gp', '这一行毛利'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '确认日'), ('mi', '月份码'), ('line_i', '业务线码'), ('unit_i', '单位码'), ('shop_i', '店铺序'),
           ('plat_i', '平台序'), ('bt_i', '业务类型序'), ('net', '净额口径'), ('cus_u', '客户(用)'), ('cus_i', '客户序'), ('pair', '客户店铺键'),
           ('pfirst', '客户店铺首行'), ('cfirst', '客户首行'), ('sup_i', '供应商序'), ('okey', '订单键'), ('first', '订单首行'),
           ('oline', '订单业务线'), ('ko', '累计·订单'), ('kp', '累计·客户店铺'), ('kc', '累计·客户'), ('rev', '收入'), ('cost', '直接成本'),
           ('arx', '应收(扣平台费)'), ('aps', '应付·有单位'), ('apx', '应付·未指定'), ('icl', '扣点给业务线'), ('icu', '扣点给单位'),
           ('ic_u', '扣点(用)'), ('tax_u', '税费(用)'), ('err', '错')]
DDc = cols_of(DD_COLS)
DD_INPUT = ['line', 'date', 'rdate', 'cus', 'shop', 'no', 'pno', 'item', 'qty', 'price', 'amt', 'btype', 'sup', 'c1', 'c2', 'c3', 'c4', 'c5',
            'c6', 'c7', 'c8', 'ic', 'tax', 'done', 'note']
DD_CALC = ['amt', 'c7', 'c8', 'ic', 'tax']
DD_HIDDEN = [k for k, _ in DD_COLS[DD_COLS.index(('ok', '有效')):]]
DD_COSTS = ['c1', 'c2', 'c3', 'c4', 'c5', 'c6', 'c7', 'c8']

# ============================================================================ 费用登记（发生了、还没付或者要暂估的：月底补的发票成本、平台后扣的费用、员工垫付报销…）
FY1 = 3003
FY_COLS = [('date', '登记日期'), ('month', '归属月份（空＝登记日期；填那个月的任一天）'), ('line', '业务线（空＝订单的）'),
           ('no', '订单号（可以空）'), ('cat', '费用类别'), ('amt', '金额（冲减填负数）'), ('party', '欠谁（往来单位；员工垫付填员工）'),
           ('state', '状态（暂估／实际）'), ('eno', '暂估编号（实际冲暂估：两行填一样）'), ('memo', '摘要'), ('person', '经手人'),
           ('note', '备注'), ('diff', '实际－暂估'), ('rst', '暂估情况'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '登记日(用)'), ('rd', '入账日'), ('mi', '月份码'), ('line_i', '业务线码'), ('unit_i', '单位码'),
           ('cat_i', '类别序'), ('kind', '类型码'), ('item_i', '项目码'), ('okey', '订单键'), ('party_i', '单位序'), ('est', '暂估行'),
           ('live', '算不算'), ('amt_u', '金额(用)'), ('apv', '应付'), ('err', '错')]
FYc = cols_of(FY_COLS)
FY_INPUT = ['date', 'month', 'line', 'no', 'cat', 'amt', 'party', 'state', 'eno', 'memo', 'person', 'note']
FY_HIDDEN = [k for k, _ in FY_COLS[FY_COLS.index(('ok', '有效')):]]
FY_STATES = ['实际', '暂估']

# ============================================================================ 资金流水（所有账户、所有业务线混合登记：真实的钱一笔只记一行）
ZJ1 = 8003
ZJ_COLS = [('sn', '流水号（拆分用；自动编号，可以改）'), ('date', '日期'), ('acct', '账户'), ('inc', '收入'), ('out', '支出'),
           ('bal', '本账户余额'), ('cat', '收支类别'), ('line', '业务线（空＝订单的；拆分记在【资金分配】）'),
           ('no', '订单号（一个；好几个用【资金分配】）'), ('party', '往来单位'), ('peer', '对方账户（内部转账才填）'),
           ('month', '归属月份（费用、收入；空＝日期）'), ('memo', '摘要'), ('person', '经手人'), ('voucher', '凭证号'), ('note', '备注'),
           ('alloc', '已分配'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('rd', '入账日'), ('mi', '月份码'), ('acct_i', '账户序'), ('holder', '账户单位'),
           ('cat_i', '类别序'), ('kind', '类型码'), ('item_i', '项目码'), ('lgiven', '业务线码(填)'), ('okey', '订单键'), ('party_i', '单位序'),
           ('peer_i', '对方账户序'), ('peer_h', '对方账户单位'), ('gross', '收－支'), ('xfer', '转入对方'), ('alloc_u', '分配合计'),
           ('own', '自己这部分'),
           ('own_l', '归属业务线'), ('own_u', '归属单位'), ('sign', '方向'), ('err', '错')]
ZJc = cols_of(ZJ_COLS)
ZJ_INPUT = ['sn', 'date', 'acct', 'inc', 'out', 'cat', 'line', 'no', 'party', 'peer', 'month', 'memo', 'person', 'voucher', 'note']
ZJ_CALC = ['sn']
ZJ_HIDDEN = [k for k, _ in ZJ_COLS[ZJ_COLS.index(('ok', '有效')):]]

# ============================================================================ 资金分配（一笔流水拆到几个订单、几条业务线）
FP1 = 4003
FP_COLS = [('sn', '流水号'), ('no', '订单号（可以空）'), ('line', '业务线（空＝订单的）'), ('amt', '分配金额（正数）'), ('note', '备注'),
           ('p_date', '流水日期'), ('p_acct', '账户'), ('p_cat', '收支类别'), ('p_amt', '流水金额'), ('tip', '问题提示'),
           ('ok', '有效'), ('prow', '流水行'), ('date_u', '日期(用)'), ('rd', '入账日'), ('mi', '月份码'), ('kind', '类型码'),
           ('item_i', '项目码'), ('party_i', '单位序'), ('okey', '订单键'), ('l_i', '业务线码'), ('unit_i', '单位码'), ('cash', '收－支'),
           ('err', '错')]
FPc = cols_of(FP_COLS)
FP_INPUT = ['sn', 'no', 'line', 'amt', 'note']
FP_HIDDEN = [k for k, _ in FP_COLS[FP_COLS.index(('ok', '有效')):]]

# ============================================================================ 期初余额（开账那天各业务线的应收、应付、往来…；资金账户的期初在【基础资料】）
QC1 = 503
QC_ITEMS = ['应收账款', '预收账款', '应付账款', '预付账款', '其他应收', '其他应付', '借款', '应交税费', '股东投入', '板块往来']
QC_COLS = [('line', '业务线'), ('item', '项目'), ('party', '往来单位（应付、预付、其他、借款）'), ('no', '订单号（应收、预收）'),
           ('amt', '金额（正数）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('line_i', '业务线码'), ('unit_i', '单位码'), ('item_i', '项目码'), ('party_i', '单位序'), ('okey', '订单键'),
           ('ar', '应收'), ('ap', '应付'), ('o', '其他往来'), ('loan', '借款'), ('taxv', '应交税费'), ('cap', '股东'), ('ic', '板块往来'),
           ('err', '错')]
QCc = cols_of(QC_COLS)
QC_INPUT = ['line', 'item', 'party', 'no', 'amt', 'note']
QC_HIDDEN = [k for k, _ in QC_COLS[QC_COLS.index(('ok', '有效')):]]

# ============================================================================ 销项发票、进项发票（手填登记；一张票对几个订单就写几行，发票号码一样）
XP1 = 2003
XP_COLS = [('date', '开票日期'), ('comp', '开票公司'), ('cus', '购方（客户）'), ('no', '发票号码'), ('ono', '订单号（可以空）'),
           ('line', '业务线（空＝订单的）'), ('total', '价税合计（红冲填负数）'), ('rate', '税率'), ('tax', '税额'), ('kind', '发票类型'),
           ('state', '状态（正常／作废）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月份码'), ('comp_i', '公司序'), ('okey', '订单键'), ('line_i', '业务线码'),
           ('tax_u', '税额(用)'), ('err', '错')]
XPc = cols_of(XP_COLS)
XP_INPUT = ['date', 'comp', 'cus', 'no', 'ono', 'line', 'total', 'rate', 'kind', 'state', 'note']
XP_CALC = ['tax']
XP_HIDDEN = [k for k, _ in XP_COLS[XP_COLS.index(('ok', '有效')):]]
JP1 = 2003
JP_COLS = [('date', '开票日期'), ('comp', '收票公司'), ('sup', '销方（往来单位）'), ('no', '发票号码'), ('ono', '订单号（可以空）'),
           ('line', '业务线（空＝订单的）'), ('total', '价税合计（红冲填负数）'), ('rate', '税率'), ('tax', '税额'), ('kind', '发票类型'),
           ('auth', '认证抵扣（已认证／未认证）'), ('state', '状态（正常／作废）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月份码'), ('comp_i', '公司序'), ('sup_i', '单位序'), ('okey', '订单键'),
           ('line_i', '业务线码'), ('tax_u', '税额(用)'), ('auth_u', '已认证税额'), ('err', '错')]
JPc = cols_of(JP_COLS)
JP_INPUT = ['date', 'comp', 'sup', 'no', 'ono', 'line', 'total', 'rate', 'kind', 'auth', 'state', 'note']
JP_CALC = ['tax']
JP_HIDDEN = [k for k, _ in JP_COLS[JP_COLS.index(('ok', '有效')):]]
INV_KINDS = ['专票', '普票', '电子专票', '电子普票']
INV_STATES = ['正常', '作废']
AUTH = ['已认证', '未认证']
