"""A101 (米粮、食用油等农产品贸易：批发、零售，有库存) — sheet names, capacities and column letters of the entry book.
Every list sheet: title row 1, note row 2, header row 3, data from row 4 (R0). Columns are (key, header) lists; the letters are
given out in order, the hidden helper columns come after the visible ones."""

ENTRY_FILE = 'A101-1_录入本.xlsx'
REPORT_FILE = 'A101-2_报表本.xlsx'
CO = 'A101'

JC = '基础资料'
SP = '商品'
KH = '客户'
GY = '供应商'
CG = '采购入库'
XS = '销售出库'
TZ = '库存调整'
ZJ = '资金台帐'
GD = '固定资产'
XX = '销项发票'
JX = '进项发票'
MSG = '提示文字'
ENTRY_SHEETS = [JC, SP, KH, GY, CG, XS, TZ, ZJ, GD, XX, JX, MSG]

R0 = 4

KINDS = ['专票', '农产品收购发票', '普票', '无票']                 # 采购发票类型 code 1..4
KIND_TXT = ','.join(KINDS)
CAT_TYPES = ['收客户款', '付供应商款', '费用', '其他收入', '缴增值税', '内部转账', '往来款', '购置资产']   # code 1..8
CT = {t: i + 1 for i, t in enumerate(CAT_TYPES)}
ITEMS = {'销售费用': 1, '管理费用': 2, '财务费用': 3, '税金及附加': 4, '其他收入': 5, '营业外收入': 6, '营业外支出': 7, '所得税费用': 8,
         '其他应收款': 11, '其他应付款': 12, '借款': 13, '实收资本': 14}
ITEM_OK = {3: (1, 2, 3, 4, 7, 8), 4: (3, 5, 6), 7: (11, 12, 13, 14)}      # 类型 → 能选的报表项目
ITEM_DEFAULT = {3: 2, 4: 5, 7: 12}                                       # 没选（或选错）按这个
TZ_TYPES = ['盘点', '损耗', '调拨', '其他入库', '其他出库']               # code 1..5
TZ_ORDER = {1: 5, 2: 4, 3: 2, 4: 2, 5: 4}                                # 同一天的先后：采购 1、其他入库和调拨 2、销售 3、损耗和其他出库 4、盘点 5
ACC_TYPES = ['公户', '私户', '现金', '微信', '支付宝', '其他']
TAX_TYPES = ['一般纳税人', '小规模纳税人']
UNITS = '斤,公斤,吨,袋,桶,箱,瓶,件,包,升'
PROD_CATS = '大米,面粉,食用油,杂粮,原粮,其他'
CUS_KINDS = '批发商,超市,食堂,零售,其他'
SUP_KINDS = '农户,合作社,米面厂,油厂,物流,其他'
KEYMUL, ORDMUL = 1000000, 100000                                         # 排序键＝日期×1E6＋先后×1E5＋行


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


# ---------------------------------------------------------------- 基础资料
# A:B 设置 rows 5..20;  D:F 仓库 rows 5..14;  D:J 资金账户 rows 18..37;  L:P 收支类别 rows 5..64;  S..W hidden helpers
SET = dict(name=5, open=6, asof=7, ttype=8, rate=9, zsl=10, kcl=11, term_c=12, term_s=13, life=14, salv=15, tax0=16, orec0=17,
           opay0=18, loan0=19, cap0=20)
SET_LABELS = {'name': '公司名称（报表抬头）', 'open': '开账日期（从这一天开始用这套帐）',
              'asof': '截止日期（空＝今天；当前库存、欠款、逾期都算到这一天）', 'ttype': '纳税人类型（一般纳税人／小规模纳税人）',
              'rate': '默认销售税率（一般纳税人：粮食、食用植物油 9%）', 'zsl': '小规模纳税人征收率（现在 1%）',
              'kcl': '农产品收购发票扣除率（买价×9% 抵扣进项）', 'term_c': '客户默认账期（天；客户没填就按这个）',
              'term_s': '供应商默认账期（天）', 'life': '固定资产默认折旧月数', 'salv': '固定资产默认残值率',
              'tax0': '开账时应交税费（欠税务局的；负数＝留抵）', 'orec0': '开账时其他应收款（押金、借支等）',
              'opay0': '开账时其他应付款', 'loan0': '开账时借款余额', 'cap0': '开账时实收资本（股东投入）'}
SET_DEFAULTS = {'ttype': '一般纳税人', 'rate': 0.09, 'zsl': 0.01, 'kcl': 0.09, 'term_c': 30, 'term_s': 30, 'life': 60, 'salv': 0.05}
PCT_KEYS = ('rate', 'zsl', 'kcl', 'salv')
MONEY_KEYS = ('tax0', 'orec0', 'opay0', 'loan0', 'cap0')
HC = 'S'                 # hidden helpers S5..S19
HELPERS = ['开账日', '截止', '一般纳税人', '默认税率', '征收率', '扣除率', '客户默认账期', '供应商默认账期', '默认月数', '默认残值率',
           '期初应交税费', '期初其他应收', '期初其他应付', '期初借款', '期初实收资本']
HROW = {n: 5 + i for i, n in enumerate(HELPERS)}
WH0, WH1 = 5, 14         # 仓库 (10)
WHc = dict(name='D', note='E', tip='F')
ACC0, ACC1 = 18, 37      # 资金账户 (20)
ACCc = dict(name='D', type='E', open='F', no='G', note='H', bal='I', tip='J')
CAT0, CAT1 = 5, 64       # 收支类别 (60)
CATc = dict(name='L', type='M', item='N', note='O', tip='P')

# ---------------------------------------------------------------- 商品（一个商品一行）
SP1 = 203                # 200 products
SP_SPEC = [('code', '编码'), ('name', '商品名称★'), ('cat', '类别'), ('spec', '规格'), ('unit', '基本单位★\n（库存按这个算）'),
           ('u2', '单位2'), ('f2', '1 单位2＝\n几个基本单位'), ('u3', '单位3'), ('f3', '1 单位3＝\n几个基本单位'),
           ('rate', '销售税率\n（空＝默认）'), ('price', '参考售价\n（每基本单位，含税）'), ('cost', '参考成本\n（每基本单位）'),
           ('wh0', '期初仓库\n（空＝第一个）'), ('q0', '期初数量\n（基本单位）'), ('v0', '期初金额\n（成本）'), ('note', '备注'),
           ('stock', '当前库存\n（基本单位，到截止日）'), ('lastp', '最近进价\n（含税，每基本单位）'), ('tip', '提示'),
           ('len', '名称长度'), ('rate_u', '税率(用)'), ('kgb', '每基本单位公斤'), ('wh0_i', '期初仓库序'), ('f2u', '换算2'),
           ('f3u', '换算3'), ('pr_u', '参考售价(用)')]
SPc = cols_of(SP_SPEC)
SP_INPUT = ['code', 'name', 'cat', 'spec', 'unit', 'u2', 'f2', 'u3', 'f3', 'rate', 'price', 'cost', 'wh0', 'q0', 'v0', 'note']
SP_HIDDEN = ['len', 'rate_u', 'kgb', 'wh0_i', 'f2u', 'f3u', 'pr_u']

# ---------------------------------------------------------------- 客户、供应商
PT_SPEC = [('name', '名称（简称）★'), ('kind', '类型'), ('inv_name', '开票名称（发票上的全称；空＝跟简称一样）'), ('need', '要发票'),
           ('term', '账期（天）\n（空＝默认）'), ('open', '期初'), ('inv0', '期初未开票'), ('contact', '联系人'), ('phone', '电话'),
           ('note', '备注'), ('bal', '当前'), ('od', '其中逾期'), ('ninv', '未开票'), ('tip', '提示'),
           ('nm_u', '开票名(用)'), ('need_u', '要票'), ('term_u', '账期(用)'), ('len', '名称长度')]
PTc = cols_of(PT_SPEC)
PT_INPUT = ['name', 'kind', 'inv_name', 'need', 'term', 'open', 'inv0', 'contact', 'phone', 'note']
PT_HIDDEN = ['nm_u', 'need_u', 'term_u', 'len']
KH1, GY1 = 503, 503      # 500 customers, 500 suppliers

# ---------------------------------------------------------------- 采购入库（一个商品一行）
CG1 = 3003
CG_SPEC = [('date', '日期★'), ('no', '单号'), ('sup', '供应商★'), ('wh', '仓库\n（空＝第一个）'),
           ('prod', '商品\n（空＝只记金额：折让、扣款）'), ('wq', '称重数量\n（净重）'), ('dw', '扣水%'), ('di', '扣杂%'),
           ('qty', '结算数量\n（淡绿＝称重扣水扣杂后）'), ('unit', '单位\n（空＝基本单位）'), ('price', '单价'),
           ('amt', '金额\n（淡绿＝数量×单价）'), ('kind', '发票类型\n（淡绿＝按供应商）'), ('rate', '税率\n（淡绿＝按发票类型）'),
           ('fee', '运杂费\n（计入成本）'), ('fee_to', '运杂费付给\n（空＝这个供应商）'), ('note', '备注'),
           ('bq', '入库数量\n（基本单位）'), ('cost', '入库成本\n（不含税＋运杂费）'), ('tax', '进项税额'), ('uc', '成本单价\n（每基本单位）'),
           ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('sup_i', '供应商序'), ('wh_i', '仓库序'), ('prod_i', '商品序'), ('fac', '换算'),
           ('amt_u', '金额(用)'), ('kc', '票种码'), ('rate_u', '税率(用)'), ('net', '不含税'), ('fpi', '运杂费单位序'), ('fpu', '运杂费给'),
           ('fee_u', '运杂费(用)'), ('own', '欠供应商'), ('oth', '欠运杂费单位'), ('mv', '动库存'), ('key', '排序键'), ('need', '要票'),
           ('err', '错')]
CGc = cols_of(CG_SPEC)
CG_INPUT = ['date', 'no', 'sup', 'wh', 'prod', 'wq', 'dw', 'di', 'unit', 'price', 'fee', 'fee_to', 'note']
CG_CALC = ['qty', 'amt', 'kind', 'rate']
CG_HIDDEN = [k for k, _ in CG_SPEC[CG_SPEC.index(('ok', '有效')):]]

# ---------------------------------------------------------------- 销售出库（一个商品一行）
XS1 = 4003
XS_SPEC = [('date', '日期★'), ('no', '单号'), ('cus', '客户★'), ('wh', '仓库\n（空＝第一个）'),
           ('prod', '商品\n（空＝只记金额：折让、运费等）'), ('qty', '数量\n（负数＝退货）'), ('unit', '单位\n（空＝基本单位）'),
           ('price', '单价\n（淡绿＝参考售价）'), ('amt', '金额\n（淡绿＝数量×单价）'), ('rate', '税率\n（淡绿＝商品税率）'),
           ('need', '要发票\n（空＝按客户）'), ('note', '备注'),
           ('bq', '出库数量\n（基本单位）'), ('net', '不含税收入'), ('tax', '销项税额'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('cus_i', '客户序'), ('wh_i', '仓库序'), ('prod_i', '商品序'), ('fac', '换算'),
           ('amt_u', '金额(用)'), ('rate_u', '税率(用)'), ('need_u', '要票'), ('mv', '动库存'), ('key', '排序键'), ('err', '错')]
XSc = cols_of(XS_SPEC)
XS_INPUT = ['date', 'no', 'cus', 'wh', 'prod', 'qty', 'unit', 'need', 'note']
XS_CALC = ['price', 'amt', 'rate']
XS_HIDDEN = [k for k, _ in XS_SPEC[XS_SPEC.index(('ok', '有效')):]]

# ---------------------------------------------------------------- 库存调整（盘点、损耗、调拨、其他入库、其他出库）
TZ1 = 803
TZ_SPEC = [('date', '日期★'), ('typ', '类型★'), ('wh', '仓库\n（空＝第一个；调拨＝调出）'), ('prod', '商品★'),
           ('qty', '数量★\n（盘点＝实盘数量）'), ('unit', '单位\n（空＝基本单位）'), ('amt', '金额\n（其他入库才填；空＝按平均成本）'),
           ('wh2', '调入仓库\n（调拨才填）'), ('note', '原因／备注'),
           ('bq', '数量\n（基本单位）'), ('book', '账面数量\n（盘点：这个仓库当时的）'), ('diff', '盘盈（＋）盘亏（－）\n（基本单位）'),
           ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('tc', '类型码'), ('wh_i', '仓库序'), ('wh2_i', '调入仓库序'), ('prod_i', '商品序'),
           ('fac', '换算'), ('dqn', '本仓变动'), ('q2', '调入变动'), ('cq', '实盘(用)'), ('isck', '是盘点'), ('key', '排序键'),
           ('kp', '上次盘点键'), ('dqw', '本仓变动含盘点'), ('dq', '成本变动'), ('amt_u', '金额(用)'), ('err', '错')]
TZc = cols_of(TZ_SPEC)
TZ_INPUT = ['date', 'typ', 'wh', 'prod', 'qty', 'unit', 'amt', 'wh2', 'note']
TZ_HIDDEN = [k for k, _ in TZ_SPEC[TZ_SPEC.index(('ok', '有效')):]]

# ---------------------------------------------------------------- 资金台帐（所有账户混合登记，一笔一行）
ZJ1 = 5003
ZJ_SPEC = [('date', '日期★'), ('acct', '账户\n（空＝第一个账户）'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'),
           ('bal', '余额\n（这个账户记到这一行）'), ('cus', '客户'), ('sup', '供应商'), ('cat', '收支类别\n（淡绿＝自动，可改）'),
           ('peer', '对方账户\n（内部转账才填）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('acct_i', '账户序'), ('cus_i', '客户序'), ('sup_i', '供应商序'), ('cat_i', '类别序'),
           ('ct', '类型'), ('item', '报表项目码'), ('peer_i', '对方账户序'), ('net', '净额'), ('cls', '归类'), ('recv', '收客户款'),
           ('paid', '付供应商款'), ('plc', '利润表项'), ('plv', '利润表金额'), ('err', '错')]
ZJc = cols_of(ZJ_SPEC)
ZJ_INPUT = ['date', 'acct', 'memo', 'inc', 'out', 'cus', 'sup', 'peer', 'note']
ZJ_CALC = ['cat']
ZJ_HIDDEN = [k for k, _ in ZJ_SPEC[ZJ_SPEC.index(('ok', '有效')):]]

# ---------------------------------------------------------------- 固定资产
GD1 = 103
GD_SPEC = [('name', '资产名称★'), ('kind', '类别'), ('date', '购入日期★'), ('cost', '原值★'), ('life', '折旧月数\n（空＝默认）'),
           ('salv', '残值率\n（空＝默认）'), ('pre', '开账前已提折旧\n（开账前买的；空＝自动算）'), ('dd', '处置日期'), ('note', '备注'),
           ('mdep', '月折旧额'), ('acc', '已提折旧\n（到截止日）'), ('nbv', '净值\n（到截止日）'), ('state', '状态'), ('tip', '问题提示'),
           ('ok', '有效'), ('s_u', '购入日(用)'), ('ms', '购入月序'), ('n_u', '月数(用)'), ('salv_u', '残值率(用)'), ('cap', '可提总额'),
           ('p0', '开账前已提(用)'), ('bm', '起算月序'), ('d_u', '处置日(用)'), ('md', '处置月序'), ('err', '错')]
GDc = cols_of(GD_SPEC)
GD_INPUT = ['name', 'kind', 'date', 'cost', 'life', 'salv', 'pre', 'dd', 'note']
GD_HIDDEN = [k for k, _ in GD_SPEC[GD_SPEC.index(('ok', '有效')):]]
GD_KINDS = '房屋,车辆,机器设备,办公设备,其他'

# ---------------------------------------------------------------- 销项发票、进项发票：电子税务局导出的整张表从 A4 开始贴（A..AA）
XX1, JX1 = 2003, 1503
FP_LAST = 'AA'
FP_SPEC = [('pick', '对应单位（手选；空＝自动）'), ('dkp', '抵扣方式\n（手选；空＝自动）'), ('party', '对应单位'), ('date_u', '开票日期'),
           ('amt', '金额'), ('tax', '税额'), ('total', '价税合计'), ('rate', '税率'), ('dk', '抵扣方式'), ('ded', '可抵扣进项税'),
           ('use', '计入'), ('tip', '问题提示'),
           ('is_hdr', '是表头'), ('p_date', '位·开票日期'), ('p_no', '位·数电发票号码'), ('p_code', '位·发票代码'),
           ('p_no2', '位·发票号码'), ('p_buy', '位·购方名称'), ('p_sell', '位·销方名称'), ('p_amt', '位·金额'), ('p_tax', '位·税额'),
           ('p_total', '位·价税合计'), ('p_status', '位·发票状态'), ('p_kind', '位·发票票种'), ('p_goods', '位·货物名称'),
           ('p_rate', '位·税率'), ('no', '发票号码(用)'), ('other', '对方名称'), ('status', '发票状态'), ('kind', '票种'),
           ('goods', '货物名称'), ('rtxt', '税率原文'), ('fmt', '格式'), ('data', '是数据'), ('dkey', '查重键'), ('party_i', '单位序'),
           ('rate_u', '税率(用)'), ('dkc', '抵扣码'), ('first', '首行'), ('err', '错')]
FPc = cols_of(FP_SPEC, start=29)          # AC .. (AB is a narrow gap after the pasted table)
FP_HIDDEN = [k for k, _ in FP_SPEC[FP_SPEC.index(('is_hdr', '是表头')):]]
FP_DEFAULT = {'date': 9, 'no': 4, 'code': 2, 'no2': 3, 'buy': 8, 'sell': 6, 'amt': 10, 'tax': 11, 'total': 12, 'status': 15, 'kind': 14,
              'goods': 0, 'rate': 0}
FP_NAMES = {'date': ['开票日期'], 'no': ['数电发票号码', '数电票号码', '全电发票号码'], 'code': ['发票代码'], 'no2': ['发票号码'],
            'buy': ['购方名称', '购买方名称', '购货方名称', '受票方名称'], 'sell': ['销方名称', '销售方名称', '销货方名称', '开票方名称'],
            'amt': ['金额', '合计金额', '不含税金额'], 'tax': ['税额', '合计税额'], 'total': ['价税合计', '价税合计（元）', '价税合计(元)'],
            'status': ['发票状态'], 'kind': ['发票票种', '票种', '发票类型'],
            'goods': ['货物或应税劳务名称', '货物或应税劳务、服务名称', '项目名称', '商品名称'], 'rate': ['税率', '税率/征收率', '征收率']}
DK_TYPES = ['专票抵扣', '农产品计算抵扣', '不抵扣']          # 进项抵扣方式 code 1..3
RATES = [0.13, 0.09, 0.06, 0.03, 0.01, 0.0]               # 发票汇总的税率档；别的算「其他」
RATE_LABELS = ['13%', '9%', '6%', '3%', '1%', '0%（免税）', '其他']
