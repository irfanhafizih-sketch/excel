"""A108 (电脑零组件批发：实体通路，自营买卖＋替客户代购) — sheet names, capacities and column letters of the entry book.
Every list sheet: title row 1, note row 2, header row 3, data from row 4 (R0). Columns are (key, header) lists; the letters are
given out in order, the hidden helper columns come after the visible ones."""

ENTRY_FILE = 'A108-1_录入本.xlsx'
REPORT_FILE = 'A108-2_报表本.xlsx'
CO = 'A108'

JC = '基础资料'
SP = '商品'
KH = '客户'
GY = '供应商'
CG = '采购'
XS = '销售'
DG = '代购单'
TZ = '库存调整'
ZJ = '资金台帐'
WT = '往来调整'
XX = '销项发票'
JX = '进项发票'
MSG = '提示文字'
ENTRY_SHEETS = [JC, SP, KH, GY, CG, XS, DG, TZ, ZJ, WT, XX, JX, MSG]

R0 = 4

KINDS = ['专票', '普票', '无票']                                 # 采购发票 code 1..3
KIND_TXT = ','.join(KINDS)
CAT_TYPES = ['收货款', '付货款', '代购款', '往来款', '借款', '股东投入', '费用', '其他收入', '缴增值税', '内部转账']   # code 1..10
CT = {t: i + 1 for i, t in enumerate(CAT_TYPES)}
ITEMS = {'销售费用': 1, '管理费用': 2, '财务费用': 3, '税金及附加': 4, '其他收益': 5, '营业外收入': 6, '营业外支出': 7, '所得税费用': 8}
ITEM_OK = {7: (1, 2, 3, 4, 7, 8), 8: (3, 5, 6)}            # 类型码 → 能选的报表项目
ITEM_DEFAULT = {7: 2, 8: 5}                                # 没选（或选错）按这个
TZ_TYPES = ['盘点', '损坏报废', '其他入库', '其他出库']        # code 1..4
TZ_ORDER = {1: 5, 2: 4, 3: 2, 4: 4}                        # 同一天的先后：采购 1、其他入库 2、销售 3、损坏和其他出库 4、盘点 5
WT_TYPES = ['代购余款抵货款', '货款转代购款', '往来款抵货款', '坏账核销', '往来款核销']    # code 1..5
DG_MODES = ['服务费', '差价']                               # 代购计费方式 code 1..2
ACC_TYPES = ['公户', '私户', '现金', '微信', '支付宝', '其他']
OT_KINDS = '老板,股东,员工,个人,其他公司,其他'
TAX_TYPES = ['一般纳税人', '小规模纳税人']
UNITS = '个,条,块,片,台,套,根,盒,箱,件'
PROD_CATS = 'CPU,内存,固态硬盘,机械硬盘,主板,显卡,电源,机箱,散热器,显示器,键鼠外设,网络设备,整机,其他'
KEYMUL, ORDMUL = 1000000, 100000                           # 库存排序键＝日期×1E6＋先后×1E5＋行
SKM = 100000                                               # 对账键＝日期×1E5＋来源偏移＋行
OFF_ORDER, OFF_ADJ, OFF_CASH = 30000, 40000, 50000         # 来源偏移：销售／采购行 0，代购单收益 3 万，往来调整 4 万，资金台帐 5 万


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


def hidden_from(spec, first):
    return [k for k, _ in spec[[k for k, _ in spec].index(first):]]


# ---------------------------------------------------------------- 基础资料
# A:B 设置 rows 5..18;  D:J 资金账户 rows 5..24;  D:J 其他往来单位 rows 29..78;  L:P 收支类别 rows 5..64;  S..V hidden helpers
SET = dict(name=5, open=6, asof=7, ttype=8, rate=9, zsl=10, term_c=11, term_s=12, dg_mode=13, dg_fee=14, dg_rate=15, tax0=16,
           loan0=17, cap0=18)
SET_LABELS = {'name': '公司名称（报表抬头）', 'open': '开账日期（从这一天开始用这套帐）',
              'asof': '截止日期（空＝今天；当前库存、欠款、代购余款都算到这一天）', 'ttype': '纳税人类型（一般纳税人／小规模纳税人）',
              'rate': '默认销售税率（一般纳税人：电脑配件 13%）', 'zsl': '小规模纳税人征收率（现在 1%）',
              'term_c': '客户默认账期（天；客户没填就按这个）', 'term_s': '供应商默认账期（天）',
              'dg_mode': '代购默认计费方式（服务费／差价）', 'dg_fee': '代购默认服务费率（按代购采购金额）',
              'dg_rate': '代购服务费税率（一般纳税人；差价按销售税率）',
              'tax0': '开账时应交税费（欠税务局的；负数＝留抵）', 'loan0': '开账时短期借款余额', 'cap0': '开账时实收资本（股东投入）'}
SET_DEFAULTS = {'ttype': '一般纳税人', 'rate': 0.13, 'zsl': 0.01, 'term_c': 30, 'term_s': 30, 'dg_mode': '服务费', 'dg_fee': 0.03,
                'dg_rate': 0.06}
PCT_KEYS = ('rate', 'zsl', 'dg_fee', 'dg_rate')
MONEY_KEYS = ('tax0', 'loan0', 'cap0')
HC = 'S'                 # hidden helpers S5..S17
HELPERS = ['开账日', '截止', '一般纳税人', '默认税率', '征收率', '客户默认账期', '供应商默认账期', '代购方式', '代购费率', '代购服务税率',
           '期初应交税费', '期初借款', '期初实收资本']
HROW = {n: 5 + i for i, n in enumerate(HELPERS)}
ACC0, ACC1 = 5, 24       # 资金账户 (20)
ACCc = dict(name='D', type='E', open='F', no='G', note='H', bal='I', tip='J')
OT0, OT1 = 29, 78        # 其他往来单位 (50)
OTc = dict(name='D', kind='E', open='F', contact='G', note='H', bal='I', tip='J')
CAT0, CAT1 = 5, 64       # 收支类别 (60)
CATc = dict(name='L', type='M', item='N', note='O', tip='P')

# ---------------------------------------------------------------- 商品（一个型号一行）
SP1 = 603                # 600 products
SP_SPEC = [('model', '型号／料号★'), ('name', '品名'), ('cat', '类别'), ('brand', '品牌'), ('unit', '单位'),
           ('price', '参考售价\n（含税）'), ('cost', '参考成本\n（库存是 0 还卖时用）'), ('q0', '期初数量'), ('v0', '期初金额\n（成本）'),
           ('note', '备注'), ('stock', '当前库存\n（到截止日）'), ('lastp', '最近进价\n（含税）'), ('tip', '提示'),
           ('key', '型号键'), ('len', '长度'), ('pr_u', '参考售价(用)')]
SPc = cols_of(SP_SPEC)
SP_INPUT = ['model', 'name', 'cat', 'brand', 'unit', 'price', 'cost', 'q0', 'v0', 'note']
SP_HIDDEN = ['key', 'len', 'pr_u']

# ---------------------------------------------------------------- 客户
KH1 = 303                # 300 customers
KH_SPEC = [('name', '客户名称（简称）★'), ('inv_name', '开票名称\n（发票上的全称；空＝跟简称一样）'), ('need', '要发票\n（否＝不要；空＝要）'),
           ('term', '账期（天）\n（空＝默认）'), ('open', '期初应收货款\n（预收填负数）'), ('dg0', '期初代购余款\n（替客户保管的；客户欠的填负数）'),
           ('wl0', '期初往来款\n（对方欠我们为正）'), ('inv0', '期初未开票'), ('contact', '联系人'), ('phone', '电话'), ('note', '备注'),
           ('bal', '应收货款\n（到截止日；负数＝预收）'), ('od', '其中逾期'), ('dg', '代购余款\n（负数＝客户要补）'),
           ('wl', '往来款\n（正＝对方欠我们）'), ('ninv', '未开票\n（负数＝多开了）'), ('tip', '提示'),
           ('nm_u', '开票名(用)'), ('need_u', '要票'), ('term_u', '账期(用)'), ('len', '名称长度'), ('pool', '代购可扣')]
KHc = cols_of(KH_SPEC)
KH_INPUT = ['name', 'inv_name', 'need', 'term', 'open', 'dg0', 'wl0', 'inv0', 'contact', 'phone', 'note']
KH_HIDDEN = ['nm_u', 'need_u', 'term_u', 'len', 'pool']

# ---------------------------------------------------------------- 供应商
GY1 = 203                # 200 suppliers
GY_SPEC = [('name', '供应商名称（简称）★'), ('inv_name', '开票名称\n（发票上的全称；空＝跟简称一样）'),
           ('need', '默认发票\n（专票／普票／无票；空＝专票）'), ('term', '账期（天）\n（空＝默认）'), ('open', '期初应付货款\n（预付填负数）'),
           ('wl0', '期初往来款\n（对方欠我们为正）'), ('inv0', '期初未收票'), ('contact', '联系人'), ('phone', '电话'), ('note', '备注'),
           ('bal', '应付货款\n（到截止日；负数＝预付）'), ('od', '其中到期没付'), ('wl', '往来款\n（正＝对方欠我们）'),
           ('ninv', '未收票\n（负数＝多收了）'), ('tip', '提示'),
           ('nm_u', '开票名(用)'), ('need_u', '默认票种'), ('term_u', '账期(用)'), ('len', '名称长度')]
GYc = cols_of(GY_SPEC)
GY_INPUT = ['name', 'inv_name', 'need', 'term', 'open', 'wl0', 'inv0', 'contact', 'phone', 'note']
GY_HIDDEN = ['nm_u', 'need_u', 'term_u', 'len']

# ---------------------------------------------------------------- 采购（自营进货和代购采购，一个型号一行）
CG1 = 2503
CG_SPEC = [('date', '日期★'), ('no', '单号'), ('sup', '供应商★'), ('model', '型号\n（自营的从下拉选）'), ('name', '品名\n（淡绿＝按型号）'),
           ('qty', '数量\n（负数＝退货）'), ('price', '单价\n（含税）'), ('amt', '金额\n（淡绿＝数量×单价）'), ('kind', '发票\n（淡绿＝按供应商）'),
           ('rate', '税率\n（淡绿）'), ('dg', '代购单号\n（替客户代购的才填）'), ('note', '备注'),
           ('cost', '成本\n（自营：入库成本不含税；代购：全额）'), ('tax', '进项税额'), ('uc', '成本单价'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('sup_i', '供应商序'), ('prod_i', '商品序'), ('dg_i', '代购单序'), ('dcus', '代购客户序'),
           ('amt_u', '金额(用)'), ('kc', '票种码'), ('rate_u', '税率(用)'), ('net', '成本(用)'), ('own', '自营'), ('mv', '动库存'),
           ('key', '排序键'), ('need', '要票'), ('dneed', '代购要票'), ('skey', '对账键'), ('dkey', '代购对账键'), ('err', '错')]
CGc = cols_of(CG_SPEC)
CG_INPUT = ['date', 'no', 'sup', 'model', 'qty', 'price', 'dg', 'note']
CG_CALC = ['name', 'amt', 'kind', 'rate']
CG_HIDDEN = hidden_from(CG_SPEC, 'ok')

# ---------------------------------------------------------------- 销售（一个型号一行）
XS1 = 3503
XS_SPEC = [('date', '日期★'), ('no', '单号'), ('cus', '客户★'), ('model', '型号\n（空＝只记金额：折让、运费）'), ('name', '品名\n（淡绿＝按型号）'),
           ('qty', '数量\n（负数＝退货）'), ('price', '单价\n（淡绿＝参考售价）'), ('amt', '金额\n（淡绿＝数量×单价）'), ('rate', '税率\n（淡绿）'),
           ('need', '要发票\n（空＝按客户）'), ('note', '备注'), ('net', '不含税收入'), ('tax', '销项税额'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('cus_i', '客户序'), ('prod_i', '商品序'), ('amt_u', '金额(用)'), ('rate_u', '税率(用)'),
           ('need_u', '要票'), ('mv', '动库存'), ('key', '排序键'), ('skey', '对账键'), ('err', '错')]
XSc = cols_of(XS_SPEC)
XS_INPUT = ['date', 'no', 'cus', 'model', 'qty', 'need', 'note']
XS_CALC = ['name', 'price', 'amt', 'rate']
XS_HIDDEN = hidden_from(XS_SPEC, 'ok')

# ---------------------------------------------------------------- 代购单（一张代购单一行）
DG1 = 303
DG_SPEC = [('no', '代购单号★'), ('date', '下单日期★'), ('cus', '客户★'), ('content', '代购内容'), ('mode', '计费方式\n（淡绿＝默认）'),
           ('frate', '服务费率\n（淡绿＝默认）'), ('fee', '服务费金额\n（填了就不按费率）'), ('price', '约定售价合计\n（差价方式填）'),
           ('rate', '收益税率\n（淡绿）'), ('dd', '交付日期\n（交货了才填）'), ('status', '状态\n（空＝正常）'), ('need', '要发票\n（空＝按客户）'),
           ('note', '备注'), ('cost', '已采购\n（到截止日）'), ('inc', '代购收益\n（交付以后算）'), ('chg', '应扣客户款\n（采购＋收益）'),
           ('paid', '已用预付款扣'), ('due', '待客户补'), ('state', '进度'), ('tip', '问题提示'),
           ('ok', '有效'), ('key', '单号键'), ('first', '首个'), ('date_u', '日期(用)'), ('cus_i', '客户序'), ('bv', '可用'), ('mc', '方式码'),
           ('fr_u', '费率(用)'), ('rate_u', '税率(用)'), ('need_u', '要票'), ('d_u', '交付日(用)'), ('tc', '全部采购'), ('incf', '收益'),
           ('incn', '收益不含税'), ('inct', '收益税额'), ('i_as', '截止收益'), ('prev', '前面的应扣'), ('ikey', '对账键'), ('err', '错')]
DGc = cols_of(DG_SPEC)
DG_INPUT = ['no', 'date', 'cus', 'content', 'fee', 'price', 'dd', 'status', 'need', 'note']
DG_CALC = ['mode', 'frate', 'rate']
DG_HIDDEN = hidden_from(DG_SPEC, 'ok')

# ---------------------------------------------------------------- 库存调整（盘点、损坏报废、其他入库、其他出库）
TZ1 = 303
TZ_SPEC = [('date', '日期★'), ('typ', '类型★'), ('model', '型号★'), ('name', '品名'), ('qty', '数量★\n（盘点＝实盘数量）'),
           ('amt', '金额\n（其他入库才填；空＝按平均成本）'), ('note', '原因／备注'), ('book', '账面数量\n（盘点时）'),
           ('diff', '盘盈（＋）盘亏（－）'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('tc', '类型码'), ('prod_i', '商品序'), ('cq', '实盘(用)'), ('isck', '是盘点'),
           ('key', '排序键'), ('kp', '上次盘点键'), ('dqn', '非盘点变动'), ('dq', '成本变动'), ('amt_u', '金额(用)'), ('err', '错')]
TZc = cols_of(TZ_SPEC)
TZ_INPUT = ['date', 'typ', 'model', 'qty', 'amt', 'note']
TZ_HIDDEN = hidden_from(TZ_SPEC, 'ok')

# ---------------------------------------------------------------- 资金台帐（所有账户混合登记，一笔一行）
ZJ1 = 4003
ZJ_SPEC = [('date', '日期★'), ('acct', '账户\n（空＝第一个账户）'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'),
           ('bal', '余额\n（这个账户记到这一行）'), ('cus', '客户'), ('sup', '供应商'), ('oth', '其他单位\n（个人、股东等）'),
           ('cat', '收支类别\n（淡绿＝自动，可改）'), ('peer', '对方账户\n（内部转账才填）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('acct_i', '账户序'), ('cus_i', '客户序'), ('sup_i', '供应商序'), ('oth_i', '其他单位序'),
           ('np', '单位数'), ('cat_i', '类别序'), ('ct', '类型'), ('item', '报表项目码'), ('peer_i', '对方账户序'), ('net', '净额'),
           ('cls', '归类'), ('recv', '收货款'), ('paid', '付货款'), ('dgk', '代购款'), ('pt', '单位类'), ('pi', '单位序'),
           ('wl', '往来（对方欠我们）'), ('plc', '利润表项'), ('plv', '利润表金额'), ('zs', '对账流'), ('zkey', '对账键'), ('err', '错')]
ZJc = cols_of(ZJ_SPEC)
ZJ_INPUT = ['date', 'acct', 'memo', 'inc', 'out', 'cus', 'sup', 'oth', 'peer', 'note']
ZJ_CALC = ['cat']
ZJ_HIDDEN = hidden_from(ZJ_SPEC, 'ok')

# ---------------------------------------------------------------- 往来调整（不动钱的转账、抵账、核销）
WT1 = 303
WT_SPEC = [('date', '日期★'), ('cus', '客户'), ('sup', '供应商'), ('oth', '其他单位'), ('typ', '调整类型★'), ('amt', '金额★'),
           ('note', '说明'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('tc', '类型码'), ('cus_i', '客户序'), ('sup_i', '供应商序'), ('oth_i', '其他单位序'),
           ('np', '单位数'), ('pt', '单位类'), ('pi', '单位序'), ('amt_u', '金额(用)'), ('d_ar', '应收货款变动'), ('d_dg', '代购余款变动'),
           ('d_ap', '应付货款变动'), ('d_wl', '往来款变动'), ('d_pl', '营业外支出'), ('f_ar', '动应收'), ('f_dg', '动代购'),
           ('f_ap', '动应付'), ('f_wl', '动往来'), ('wkey', '对账键'), ('err', '错')]
WTc = cols_of(WT_SPEC)
WT_INPUT = ['date', 'cus', 'sup', 'oth', 'typ', 'amt', 'note']
WT_HIDDEN = hidden_from(WT_SPEC, 'ok')

# ---------------------------------------------------------------- 销项发票、进项发票：电子税务局导出的整张表从 A4 开始贴（A..AA）
XX1, JX1 = 1503, 1503
FP_LAST = 'AA'
FP_SPEC = [('pick', '对应单位（手选；空＝自动）'), ('party', '对应单位'), ('date_u', '开票日期'), ('amt', '金额'), ('tax', '税额'),
           ('total', '价税合计'), ('rate', '税率'), ('use', '计入'), ('tip', '问题提示'),
           ('is_hdr', '是表头'), ('p_date', '位·开票日期'), ('p_no', '位·数电发票号码'), ('p_code', '位·发票代码'),
           ('p_no2', '位·发票号码'), ('p_buy', '位·购方名称'), ('p_sell', '位·销方名称'), ('p_amt', '位·金额'), ('p_tax', '位·税额'),
           ('p_total', '位·价税合计'), ('p_status', '位·发票状态'), ('p_goods', '位·货物名称'), ('p_rate', '位·税率'),
           ('no', '发票号码键'), ('other', '对方名称'), ('status', '发票状态'), ('goods', '货物名称'), ('rtxt', '税率原文'), ('fmt', '格式'),
           ('data', '是数据'), ('dkey', '查重键'), ('party_i', '单位序'), ('rate_u', '税率(用)'), ('rb', '税率档'), ('first', '首行'),
           ('err', '错')]
FPc = cols_of(FP_SPEC, start=29)          # AC .. (AB is a narrow gap after the pasted table)
FP_HIDDEN = hidden_from(FP_SPEC, 'is_hdr')
FP_DEFAULT = {'date': 9, 'no': 4, 'code': 2, 'no2': 3, 'buy': 8, 'sell': 6, 'amt': 10, 'tax': 11, 'total': 12, 'status': 15,
              'goods': 0, 'rate': 0}
FP_NAMES = {'date': ['开票日期'], 'no': ['数电发票号码', '数电票号码', '全电发票号码'], 'code': ['发票代码'], 'no2': ['发票号码'],
            'buy': ['购方名称', '购买方名称', '购货方名称', '受票方名称'], 'sell': ['销方名称', '销售方名称', '销货方名称', '开票方名称'],
            'amt': ['金额', '合计金额', '不含税金额'], 'tax': ['税额', '合计税额'], 'total': ['价税合计', '价税合计（元）', '价税合计(元)'],
            'status': ['发票状态'], 'goods': ['货物或应税劳务名称', '货物或应税劳务、服务名称', '项目名称', '商品名称'],
            'rate': ['税率', '税率/征收率', '征收率']}
RATES = [0.13, 0.09, 0.06, 0.03, 0.01, 0.0]               # 发票汇总的税率档；别的算「其他」
RATE_LABELS = ['13%', '9%', '6%', '3%', '1%', '0%（免税）', '其他']
