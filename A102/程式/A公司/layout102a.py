"""A102 A公司 (砂石加工合资公司：给甲公司等客户加工原石，收加工费) — sheet names, capacities and column letters of the entry book.
Every list sheet: title row 1, note row 2, header row 3, data from row 4 (R0). Columns are (key, header) lists; the letters are
given out in order, the hidden helper columns come after the visible ones."""

ENTRY_FILE = 'A102-A公司-1_录入本.xlsx'
REPORT_FILE = 'A102-A公司-2_报表本.xlsx'
CO = 'A102-A公司'

JC = '基础资料'
KH = '客户'
GY = '供应商'
GD = '股东'
YG = '员工'
DJ = '加工单价'
SC = '生产日报'
ZJ = '资金台帐'
CG = '采购费用登记'
TZ = '收入调整'
GZ = '工资表'
ZC = '固定资产'
FH = '利润分配'
KC = '月末库存'
XX = '销项发票'
JX = '进项发票'
MSG = '提示文字'
ENTRY_SHEETS = [JC, KH, GY, GD, YG, DJ, SC, ZJ, CG, TZ, GZ, ZC, FH, KC, XX, JX, MSG]

R0 = 4

# ---------------------------------------------------------------- codes
NP = 10                                                   # product slots (产品1..10)
SLOTS = 2 + NP                                            # 计价对象: 1 原石投料, 2 成品（全部规格）, 3..12 产品1..10
OBJ_FIXED = ['原石投料', '成品（全部规格）']
ELEM = ['人工', '电费', '柴油', '易损件', '配件维修', '场地租金', '环保费', '折旧', '其他制造费用']          # 成本要素 code 1..9
EXPS = ['管理费用', '销售费用', '财务费用', '税金及附加', '营业外支出', '所得税']                            # 费用 code 11..16
INCS = ['其他业务收入', '营业外收入', '财务费用']                                                   # 其他收入 code 21..23（财务费用＝利息收入，冲减）
PL_LIST = [e for e in ELEM if e != '折旧'] + EXPS + INCS[:2]
CAT_TYPES = ['收客户款', '付供应商款', '成本', '费用', '其他收入', '发工资', '缴社保个税', '股东投入', '支付分红', '股东往来', '借款',
             '往来款', '资产购置处置', '内部转账']                                                  # code 1..14
CT = {t: i + 1 for i, t in enumerate(CAT_TYPES)}
PTN_TYPES = (CT['股东投入'], CT['支付分红'], CT['股东往来'])
BAL_TYPES = (CT['借款'], CT['往来款'])                                                             # categories with a running balance
ACC_TYPES = ['公户', '私户', '现金', '微信', '支付宝', '其他']
TAX_TYPES = ['一般纳税人', '小规模纳税人']
LINES = ['生产', '管理']                                  # 工资、折旧计入：生产＝营业成本，管理＝管理费用
FA_CATS = ['破碎机', '制砂机', '筛分机', '给料机', '输送机', '装载机', '挖掘机', '车辆', '电力设备', '厂房设施', '办公设备', '其他']
ADJ_KINDS = ['扣款', '折让', '结算差额', '补收', '坏账核销', '其他']
RATES = [0.13, 0.09, 0.06, 0.03, 0.01, 0.0]
RATE_TXT = '13%,9%,6%,3%,1%,0%'
FAR = 99999              # "not disposed" month number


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


def hidden_after(spec, first):
    return [k for k, _ in spec[[k for k, _ in spec].index(first):]]


# ---------------------------------------------------------------- 基础资料
# A:B 设置 rows 5..;  D:G 产品规格 rows 5..14;  D:J 资金账户 rows 18..37;  L:Q 收支类别 rows 5..64;  S.. hidden helpers
SET = dict(name=5, full=6, ttype=7, rate=8, open=9, asof=10, term=11, salv=12, life=13, wage0=14, wh0=15, contact=16, phone=17,
           bank=18, stmt=19)
SET_LABELS = {'name': '公司简称（报表抬头）', 'full': '公司全称（发票上的名称；贴发票时用来认是不是本公司的票）',
              'ttype': '纳税人类型', 'rate': '加工费税率（开给客户的发票）',
              'open': '开账日期（从这一天开始用这套帐）', 'asof': '截止日期（空＝今天；录入本右边的余额、欠款都算到这一天）',
              'term': '默认账期（月；加工费按月结算：0＝当月底收齐，1＝下个月底收齐）',
              'salv': '固定资产默认残值率', 'life': '固定资产默认折旧年限（年）',
              'wage0': '期初应付职工薪酬（开账时还欠员工的工资）', 'wh0': '期初代扣代缴（开账时还没交的社保、个税）',
              'contact': '联系人（结算单上印）', 'phone': '联系电话（结算单上印）', 'bank': '收款账户（结算单上印：户名、开户行、账号）',
              'stmt': '结算单下面的说明'}
SET_DEFAULTS = {'ttype': '一般纳税人', 'rate': 0.13, 'term': 1, 'salv': 0.05, 'life': 5,
                'stmt': '以上加工数量、单价、金额经双方核对无误，请签字盖章确认。'}
HC = 'S'                 # hidden helpers: S5 开账日, S6 截止, S7 默认账期, S8 默认残值率, S9 默认年限, S10 开账月序, S11 截止折旧月序
PR0, PR1 = 5, 14         # 产品规格 (10)
PRc = dict(name='D', spec='E', note='F', tip='G')
ACC0, ACC1 = 18, 37      # 资金账户 (20)
ACCc = dict(name='D', type='E', open='F', no='G', note='H', bal='I', tip='J')
CAT0, CAT1 = 5, 64       # 收支类别 (60)
CATc = dict(name='L', type='M', pl='N', open='O', note='P', tip='Q')
JCH = dict(obj='T', pk='U', objl='V', ct='W', pl='X', acc_t='Y', dflt='Z')     # hidden helper columns (see entry102a._jc)

# ---------------------------------------------------------------- 客户
KH_SPEC = [('name', '客户名称（简称）★'), ('inv_name', '开票名称（发票上的全称；空＝跟简称一样）'), ('need', '要发票\n（是／否；空＝是）'),
           ('term', '账期（月）\n（空＝默认）'), ('open', '期初应收\n（开账时欠我们的）'), ('inv0', '期初未开票\n（开账前的、票还没开）'),
           ('stone0', '期初原石结存（吨）\n（开账时堆在厂里的他的原石）'), ('contact', '联系人'), ('phone', '电话'), ('note', '备注'),
           ('bal', '当前应收\n（到截止日；负数＝预收）'), ('od', '其中逾期\n（过了账期没收）'), ('ninv', '未开票\n（负数＝多开了）'),
           ('stone', '原石结存（吨）\n（到截止日）'), ('tip', '提示'),
           ('nm_u', '开票名(用)'), ('need_u', '要票'), ('term_u', '账期(用)'), ('len', '名称长度')]
KHc = cols_of(KH_SPEC)
KH_INPUT = ['name', 'inv_name', 'need', 'term', 'open', 'inv0', 'stone0', 'contact', 'phone', 'note']
KH_HIDDEN = hidden_after(KH_SPEC, 'nm_u')
KH1 = 203                # 200 customers

# ---------------------------------------------------------------- 供应商
GY_SPEC = [('name', '供应商名称（简称）★'), ('inv_name', '开票名称（发票上的全称；空＝跟简称一样）'), ('need', '要发票\n（是／否；空＝是）'),
           ('term', '账期（月）\n（空＝默认）'), ('cat', '默认收支类别\n（采购费用登记自动带）'), ('open', '期初应付\n（开账时我们欠他的）'),
           ('inv0', '期初未收票\n（开账前的、票还没来）'), ('contact', '联系人'), ('phone', '电话'), ('note', '备注'),
           ('bal', '当前应付\n（到截止日；负数＝预付）'), ('od', '其中到期没付'), ('ninv', '未收票\n（负数＝多收了）'), ('tip', '提示'),
           ('nm_u', '开票名(用)'), ('need_u', '要票'), ('term_u', '账期(用)'), ('len', '名称长度'), ('cat_i', '类别序')]
GYc = cols_of(GY_SPEC)
GY_INPUT = ['name', 'inv_name', 'need', 'term', 'cat', 'open', 'inv0', 'contact', 'phone', 'note']
GY_HIDDEN = hidden_after(GY_SPEC, 'nm_u')
GY1 = 303                # 300 suppliers

# ---------------------------------------------------------------- 股东（合资各方）
NG = 10
GD_SPEC = [('name', '股东名称★'), ('pct', '持股比例★\n（分红按这个分）'), ('sub', '认缴出资'), ('paid0', '期初实缴\n（开账时已经投进来的）'),
           ('cur0', '期初往来\n（正＝他欠公司，负＝公司欠他）'), ('div0', '期初应付股利\n（开账时宣告了还没付的）'), ('contact', '联系人'),
           ('phone', '电话'), ('note', '备注'),
           ('paid', '实缴出资\n（到截止日）'), ('unpaid', '未实缴\n（认缴－实缴）'), ('cur', '往来余额\n（正＝他欠公司）'),
           ('divp', '应付股利\n（宣告了还没付的）'), ('divd', '开账以后宣告的分红'), ('tip', '提示'),
           ('pct_u', '比例(用)'), ('last', '最后一个有比例的')]
GDc = cols_of(GD_SPEC)
GD_INPUT = ['name', 'pct', 'sub', 'paid0', 'cur0', 'div0', 'contact', 'phone', 'note']
GD_HIDDEN = hidden_after(GD_SPEC, 'pct_u')
GD1 = R0 + NG - 1        # rows 4..13

# ---------------------------------------------------------------- 员工
YG_SPEC = [('name', '姓名★'), ('post', '岗位'), ('line', '工资计入\n（生产／管理；空＝生产）'), ('state', '状态\n（在职／离职）'),
           ('start', '入职日期'), ('end', '离职日期'), ('base', '月基本工资'), ('allow', '补贴（每月）'), ('soc_p', '个人社保（每月）'),
           ('soc_c', '公司社保（每月）'), ('phone', '电话'), ('note', '备注'), ('tip', '提示'),
           ('line_i', '计入码')]
YGc = cols_of(YG_SPEC)
YG_INPUT = ['name', 'post', 'line', 'state', 'start', 'end', 'base', 'allow', 'soc_p', 'soc_c', 'phone', 'note']
YG_HIDDEN = ['line_i']
YG1 = 103                # 100 employees

# ---------------------------------------------------------------- 加工单价（客户＋计价对象＋起用日期）
DJ_SPEC = [('date', '起用日期★'), ('cus', '客户\n（空＝所有客户）'), ('obj', '计价对象★\n（原石投料／成品／某个产品）'),
           ('price', '单价★\n（元/吨，含税）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('cus_i', '客户序'), ('obj_i', '对象序'), ('key', '单价键'), ('first', '首个'), ('err', '错')]
DJc = cols_of(DJ_SPEC)
DJ_INPUT = ['date', 'cus', 'obj', 'price', 'note']
DJ_HIDDEN = hidden_after(DJ_SPEC, 'ok')
DJ1 = 503

# ---------------------------------------------------------------- 生产日报（一天一个客户一行）
QK = [f'q{k}' for k in range(1, NP + 1)]
SC_SPEC = ([('date', '日期★'), ('cus', '客户\n（谁的原石；空＝第一个客户）'), ('recv', '原石进场\n（吨）'), ('feed', '投料\n（吨）')]
           + [(q, f'产品{k}') for k, q in enumerate(QK, 1)]
           + [('qsum', '产量合计\n（吨）'), ('yld', '成品率'), ('hours', '运行\n小时'), ('down', '停机\n小时'), ('reason', '停机原因'),
              ('kwh', '用电\n（度）'), ('oil', '柴油\n（升）'), ('fee', '加工费\n（淡绿＝按【加工单价】算，可改）'), ('note', '备注'),
              ('tip', '问题提示'),
              ('ok', '有效'), ('date_u', '日期(用)'), ('cus_i', '客户序'), ('own', '用客户价')]
           + [(f'p{s}', f'单价{s}') for s in range(1, SLOTS + 1)]
           + [('fee_c', '按单价算'), ('fee_u', '加工费(用)'), ('diff', '手改差额'), ('np', '没单价数'), ('due', '到期日'),
              ('need_u', '要票'), ('err', '错')])
SCc = cols_of(SC_SPEC)
SC_INPUT = ['date', 'cus', 'recv', 'feed'] + QK + ['hours', 'down', 'reason', 'kwh', 'oil', 'note']
SC_NUM = ['recv', 'feed'] + QK + ['hours', 'down', 'kwh', 'oil']
SC_HIDDEN = hidden_after(SC_SPEC, 'ok')
SC1 = 3003


def slot_qty(s):
    """the 生产日报 column holding the tons of 计价对象 slot s"""
    return 'feed' if s == 1 else 'qsum' if s == 2 else QK[s - 3]


# ---------------------------------------------------------------- 资金台帐（所有账户收支混合登记，一笔一行）
ZJ_SPEC = [('date', '日期★'), ('acct', '账户\n（空＝第一个账户）'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'),
           ('bal', '余额\n（这个账户记到这一行）'), ('cus', '客户'), ('sup', '供应商'), ('ptn', '股东'),
           ('cat', '收支类别\n（淡绿＝自动，可改）'), ('peer', '对方账户\n（内部转账才填）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('acct_i', '账户序'), ('cus_i', '客户序'), ('sup_i', '供应商序'), ('ptn_i', '股东序'),
           ('cat_i', '类别序'), ('ct', '类型'), ('pl', '归属码'), ('pm', '对方匹配'), ('peer_i', '对方账户序'), ('net', '净额'),
           ('recv', '收客户款'), ('paid', '付供应商款'), ('tbd', '待查'), ('err', '错')]
ZJc = cols_of(ZJ_SPEC)
ZJ_INPUT = ['date', 'acct', 'memo', 'inc', 'out', 'cus', 'sup', 'ptn', 'peer', 'note']
ZJ_CALC = ['cat']
ZJ_HIDDEN = hidden_after(ZJ_SPEC, 'ok')
ZJ1 = 5003

# ---------------------------------------------------------------- 采购费用登记（赊购：电费、柴油、配件……，发生了还没付的）
CG_SPEC = [('date', '日期★'), ('sup', '供应商★'), ('cat', '收支类别\n（淡绿＝供应商默认）'), ('item', '品名／摘要'), ('qty', '数量'),
           ('unit', '单位'), ('price', '单价'), ('amt', '金额★\n（淡绿＝数量×单价）'), ('need', '要发票\n（空＝按供应商）'), ('note', '备注'),
           ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('sup_i', '供应商序'), ('cat_i', '类别序'), ('ct', '类型'), ('pl', '归属码'),
           ('amt_u', '金额(用)'), ('tbd', '待查'), ('need_u', '要票'), ('due', '到期日'), ('err', '错')]
CGc = cols_of(CG_SPEC)
CG_INPUT = ['date', 'sup', 'item', 'qty', 'unit', 'price', 'need', 'note']
CG_CALC = ['cat', 'amt']
CG_HIDDEN = hidden_after(CG_SPEC, 'ok')
CG1 = 3003

# ---------------------------------------------------------------- 收入调整（客户扣款、折让、结算差额、补收、坏账核销）
TZ_SPEC = [('date', '日期★'), ('cus', '客户★'), ('amt', '金额★\n（正数＝多收，负数＝少收）'), ('kind', '类型'), ('note', '说明'),
           ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('cus_i', '客户序'), ('amt_u', '金额(用)'), ('bad', '坏账'), ('due', '到期日'),
           ('need_u', '要票'), ('err', '错')]
TZc = cols_of(TZ_SPEC)
TZ_INPUT = ['date', 'cus', 'amt', 'kind', 'note']
TZ_HIDDEN = hidden_after(TZ_SPEC, 'ok')
TZ1 = 503

# ---------------------------------------------------------------- 工资表（一个人一个月一行）
GZ_SPEC = [('month', '工资月份★\n（填那个月任何一天）'), ('emp', '姓名★'), ('line', '工资计入\n（淡绿＝员工表的）'), ('days', '出勤天数'),
           ('base', '基本工资\n（淡绿）'), ('ot', '计件／加班'), ('allow', '补贴\n（淡绿）'), ('ded', '扣款'), ('gross', '应发工资'),
           ('soc_p', '个人社保\n（淡绿）'), ('tax', '个税'), ('net', '实发工资'), ('soc_c', '公司社保\n（淡绿）'), ('note', '备注'),
           ('tip', '问题提示'),
           ('ok', '有效'), ('mu', '月末'), ('emp_i', '员工序'), ('line_i', '计入码'), ('cost', '工资费用'), ('wh', '代扣代缴'), ('err', '错')]
GZc = cols_of(GZ_SPEC)
GZ_INPUT = ['month', 'emp', 'days', 'ot', 'ded', 'tax', 'note']
GZ_CALC = ['line', 'base', 'allow', 'soc_p', 'soc_c']
GZ_HIDDEN = hidden_after(GZ_SPEC, 'ok')
GZ1 = 2403

# ---------------------------------------------------------------- 固定资产（一台一行；次月起按月直线折旧，提满为止）
ZC_SPEC = [('no', '编号'), ('name', '名称★'), ('cat', '类别'), ('bdate', '购置日期★'), ('cost', '原值★\n（含税）'),
           ('salv', '残值率\n（淡绿＝默认）'), ('years', '折旧年限（年）\n（淡绿＝默认）'), ('line', '折旧计入\n（生产／管理；空＝生产）'),
           ('pre', '开账前已提折旧\n（开账前买的；空＝自动）'), ('sup', '供应商\n（开账后买的、记应付才填）'), ('ddate', '处置日期\n（卖掉、报废）'),
           ('dprice', '处置价款'), ('note', '备注'),
           ('md', '月折旧额'), ('acc', '累计折旧\n（到截止日）'), ('nbv', '净值\n（到截止日）'), ('state', '状态'), ('tip', '问题提示'),
           ('ok', '有效'), ('b', '购置月序'), ('capv', '可提总额'), ('pre_u', '开账前已提(用)'), ('rem', '开账后要提'), ('f', '起提月序'),
           ('nm', '要提月数'), ('E', '止提月序'), ('dd', '处置日(用)'), ('sup_i', '供应商序'), ('line_i', '计入码'), ('ap_u', '记应付'),
           ('eq_u', '记设备款'), ('dp_u', '处置价款(用)'), ('dg', '处置损益'), ('due', '到期日'), ('cost_u', '原值(用)'), ('err', '错')]
ZCc = cols_of(ZC_SPEC)
ZC_INPUT = ['no', 'name', 'cat', 'bdate', 'cost', 'line', 'pre', 'sup', 'ddate', 'dprice', 'note']
ZC_CALC = ['salv', 'years']
ZC_HIDDEN = hidden_after(ZC_SPEC, 'ok')
ZC1 = 303

# ---------------------------------------------------------------- 利润分配（一次分红一行，按持股比例分给每个股东）
SK = [f's{j}' for j in range(1, NG + 1)]
FH_SPEC = ([('date', '宣告日期★'), ('memo', '说明'), ('total', '分配总额★')]
           + [(s, f'股东{j}') for j, s in enumerate(SK, 1)]
           + [('ssum', '分给股东合计'), ('note', '备注'), ('tip', '问题提示'),
              ('ok', '有效'), ('date_u', '日期(用)'), ('amt_u', '金额(用)'), ('err', '错')])
FHc = cols_of(FH_SPEC)
FH_INPUT = ['date', 'memo', 'total', 'note']
FH_HIDDEN = hidden_after(FH_SPEC, 'ok')
FH1 = 203

# ---------------------------------------------------------------- 月末库存（柴油、易损件、配件：月底还没用掉的）
KC_SPEC = [('month', '月份★\n（填那个月任何一天）'), ('elem', '成本要素★'), ('amt', '月末库存金额★'), ('qty', '数量（参考）'), ('note', '备注'),
           ('tip', '问题提示'),
           ('ok', '有效'), ('mu', '月末'), ('elem_i', '要素序'), ('key', '库存键'), ('first', '首个'), ('err', '错')]
KCc = cols_of(KC_SPEC)
KC_INPUT = ['month', 'elem', 'amt', 'qty', 'note']
KC_HIDDEN = hidden_after(KC_SPEC, 'ok')
KC1 = 503
KC_ELEMS = [e for e in ELEM if e not in ('人工', '折旧')]

# ---------------------------------------------------------------- 销项发票、进项发票：电子税务局导出的整张表从 A4 开始贴（A..AA）
XX1, JX1 = 1003, 2003
FP_LAST = 'AA'
FP_SPEC = [('pick', '对应单位（手选；空＝自动）'), ('party', '对应单位'), ('date_u', '开票日期'), ('amt', '金额'), ('tax', '税额'),
           ('total', '价税合计'), ('rate', '税率'), ('use', '计入'), ('tip', '问题提示'),
           ('is_hdr', '是表头'), ('p_date', '位·开票日期'), ('p_no', '位·数电发票号码'), ('p_code', '位·发票代码'),
           ('p_no2', '位·发票号码'), ('p_buy', '位·购方名称'), ('p_sell', '位·销方名称'), ('p_amt', '位·金额'), ('p_tax', '位·税额'),
           ('p_total', '位·价税合计'), ('p_status', '位·发票状态'), ('p_goods', '位·货物名称'), ('p_rate', '位·税率'),
           ('no', '发票号码(用)'), ('other', '对方名称'), ('ours', '我方名称'), ('status', '发票状态'), ('goods', '货物名称'),
           ('rtxt', '税率原文'), ('fmt', '格式'), ('data', '是数据'), ('dkey', '查重键'), ('party_i', '单位序'), ('mine', '本公司的'),
           ('rate_u', '税率(用)'), ('rb', '税率档'), ('first', '首行'), ('err', '错')]
FPc = cols_of(FP_SPEC, start=29)          # AC .. (AB is a narrow gap after the pasted table)
FP_HIDDEN = hidden_after(FP_SPEC, 'is_hdr')
FP_DEFAULT = {'date': 9, 'no': 4, 'code': 2, 'no2': 3, 'buy': 8, 'sell': 6, 'amt': 10, 'tax': 11, 'total': 12, 'status': 15,
              'goods': 0, 'rate': 0}
FP_NAMES = {'date': ['开票日期'], 'no': ['数电发票号码', '数电票号码', '全电发票号码'], 'code': ['发票代码'], 'no2': ['发票号码'],
            'buy': ['购方名称', '购买方名称', '购货方名称', '受票方名称'], 'sell': ['销方名称', '销售方名称', '销货方名称', '开票方名称'],
            'amt': ['金额', '合计金额', '不含税金额'], 'tax': ['税额', '合计税额'], 'total': ['价税合计', '价税合计（元）', '价税合计(元)'],
            'status': ['发票状态'], 'goods': ['货物或应税劳务名称', '货物或应税劳务、服务名称', '项目名称', '商品名称'],
            'rate': ['税率', '税率/征收率', '征收率']}
