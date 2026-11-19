"""A013 门窗业（铝合金门窗加工安装，转卖木门、防盗门；以前只有管钱人手写的流水账）— sheet names, capacities and column letters of
the entry book (录入本).
Every list sheet: title row 1, note row 2, header row 3, data from row 4 (R0). Columns are (key, header) lists; the letters are
given out in order, the hidden helper columns come after the visible ones.
MC_SMALL=1 in the environment gives small capacities (quick development runs only, never for the books that are delivered)."""
import os

SMALL = os.environ.get('MC_SMALL') == '1'

CO = 'A013门窗'
ENTRY_FILE = f'{CO}-1_录入本.xlsx'
REPORT_FILE = f'{CO}-2_报表本.xlsx'

GD = '使用说明'
JC = '基础资料'
WL = '往来单位'
TZ = '投资登记'
XS = '销售登记'
JH = '进货登记'
ZJ = '资金台帐'
GZ = '固定资产'
KC = '月末库存'
QC = '期初余额'
MSG = '提示文字'
ENTRY_SHEETS = [GD, JC, WL, TZ, XS, JH, ZJ, GZ, KC, QC, MSG]

R0 = 4

# ---------------------------------------------------------------- code lists
ACC_TYPES = ['公司账户', '个人保管', '个人垫付', '现金', '微信支付宝']       # 账户类型码 1..5
AT = {n: i + 1 for i, n in enumerate(ACC_TYPES)}
PARTY_TYPES = ['客户', '供应商', '个人', '员工', '其他']                    # 往来单位类型码 1..5
PT = {n: i + 1 for i, n in enumerate(PARTY_TYPES)}
ROLES = ['出资人', '管钱人', '代垫报销人', '员工', '安装工', '其他']
# 收支类别的类型 (资金台帐一行怎么记); every type nets 收入 against 支出 (a refund goes in the same category, the other column)
CAT_TYPES = ['收客户款', '现款销售', '退客户款', '其他收入', '付供应商款', '现付进货', '费用', '购置资产', '股东投入', '股东取款',
             '借入', '归还', '往来款', '内部转账']
CT = {n: i + 1 for i, n in enumerate(CAT_TYPES)}
CT_PARTY = [CT[n] for n in ('收客户款', '退客户款', '付供应商款', '借入', '归还', '往来款')]   # 往来单位 must be filled (else 待查)
PEND = 99                                                                      # cls of a row that goes to 待查

# 利润表项目 (费用、其他收入 categories pick one; the 利润表 adds them up line by line)
PL_ITEMS = [('人工（工资）', '营业成本'), ('安装外包', '营业成本'), ('其他成本', '营业成本'),
            ('运费物流', '销售费用'), ('销售返利', '销售费用'), ('广告宣传', '销售费用'),
            ('伙食生活', '管理费用'), ('房租', '管理费用'), ('水电', '管理费用'), ('通讯网费', '管理费用'), ('办公', '管理费用'),
            ('招待', '管理费用'), ('差旅交通', '管理费用'), ('维修', '管理费用'), ('证照税费', '管理费用'), ('其他管理费用', '管理费用'),
            ('财务费用', '财务费用'),
            ('卖废料', '营业外收入'), ('其他收入', '营业外收入'),
            ('营业外支出', '营业外支出'), ('所得税费用', '所得税费用')]
PLI = {n: i + 1 for i, (n, _g) in enumerate(PL_ITEMS)}
PL_EXP = [i + 1 for i, (_n, g) in enumerate(PL_ITEMS) if g not in ('营业外收入',)]        # 费用 can pick these
PL_INC = [PLI['财务费用'], PLI['卖废料'], PLI['其他收入']]                                 # 其他收入 can pick these
PL_DEF = {CT['费用']: PLI['其他管理费用'], CT['其他收入']: PLI['其他收入']}

# 收支对比归类
DB_KINDS = ['进货', '支出', '设备', '其他收入', '不计入']                      # 归类码 1..5
DB = {n: i + 1 for i, n in enumerate(DB_KINDS)}
DB_DEF = {CT['其他收入']: DB['其他收入'], CT['现付进货']: DB['进货'], CT['费用']: DB['支出'], CT['购置资产']: DB['设备'],
          CT['往来款']: DB['不计入']}
DB_FREE = [CT['其他收入'], CT['现付进货'], CT['费用'], CT['购置资产'], CT['往来款']]   # only these types can change 归类
WAYS = '现金,转账,微信,支付宝,刷卡,其他'
GD_SRC = ['期初', '购置', '实物出资']                                            # 固定资产来源码 1..3
INV_WAYS = ['现金', '实物', '无']                                              # 投资登记方式码 1..3
QC_ITEMS = ['其他应收款', '其他应付款', '借款']                                  # 期初余额项目码 1..3
SKM = 100000                                                                   # 对账键＝日期×1E5＋来源偏移＋行
OFF_CASH = 50000                                                               # 资金台帐的行在销售／进货登记的行后面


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
# A:B 设置 rows 5..;  D:J 资金账户 rows 5..24;  L:Q 收支类别 rows 5..104;  S:W 人员 rows 5..34;  Y:AA 项目 rows 5..304;
# hidden helpers from AC
SET_KEYS = ['name', 'open', 'asof', 'dep_m', 'dep_r', 'stock0', 'follow', 'cmp_fa', 'cmp_oi']
SET = {k: 5 + i for i, k in enumerate(SET_KEYS)}
SET_LABELS = {
    'name': '公司名称（报表抬头）',
    'open': '开账日期（从这一天开始用这套帐）',
    'asof': '截止日期（空＝今天；往来单位、账户、固定资产右边的当前数算到这一天）',
    'dep_m': '默认折旧月数（固定资产没填就用这个）',
    'dep_r': '默认残值率（固定资产没填就用这个）',
    'stock0': '开账时的材料库存金额（没有就空着）',
    'follow': '跟进天数（应收款最早那笔超过几天没收清＝要跟进）',
    'cmp_fa': '收支对比：购置设备按 付款／原值 算',
    'cmp_oi': '收支对比：其他收入（卖废料等）单独列／算进收入',
}
SET_DEFAULTS = {'dep_m': 60, 'dep_r': 0.05, 'follow': 30, 'cmp_fa': '付款', 'cmp_oi': '单独列'}
HC = 'AD'                     # hidden helper values (named), labels in AC
HELPERS = ['开账日', '截止', '默认折旧月数', '默认残值率', '期初库存', '跟进天数', '设备按原值', '其他收入算进', '开账月序',
           '最后日期', '最后年月', '开账倒算', '开账资产', '开账负债', '开账实收资本', '未指定往来期初', '未指定借款期初']
HROW = {n: 5 + i for i, n in enumerate(HELPERS)}

N_ACC = 8 if SMALL else 20
ACC0, ACC1 = 5, 5 + N_ACC - 1
ACCc = dict(name='D', type='E', holder='F', open='G', note='H', bal='I', tip='J')
ACC_H = dict(type_i='AF', first='AG', open_u='AH', err='AI')
N_CAT = 50 if SMALL else 100                  # 2026-11-19: 60 → 100
CAT0, CAT1 = 5, 5 + N_CAT - 1
CATc = dict(name='L', type='M', item='N', db='O', note='P', tip='Q')
CAT_H = dict(type_i='AK', item_i='AL', db_i='AM', first='AN', err='AO')
N_RY = 15 if SMALL else 30
RY0, RY1 = 5, 5 + N_RY - 1
RYc = dict(name='S', role='T', phone='U', note='V', tip='W')
N_XM = 15 if SMALL else 300                   # 2026-11-19: 50 → 300
XM0, XM1 = 5, 5 + N_XM - 1
XMc = dict(name='Y', note='Z', tip='AA')
RY_H = dict(first='AQ', err='AR')
XM_H = dict(first='AT', seq='AU', err='AV')

# ---------------------------------------------------------------- 往来单位
N_WL = 30 if SMALL else 500                   # 2026-11-19: 300 → 500
WL1 = R0 + N_WL - 1
WL_SPEC = [('name', '名称（简称）★'), ('type', '类型★\n（客户、供应商…）'), ('proj', '项目／地址\n（销售登记的项目空着用这个）'),
           ('contact', '联系人／电话'), ('o_ar', '期初应收\n（开账时他欠我们的货款）'), ('o_ap', '期初应付\n（开账时我们欠他的货款）'),
           ('o_dep', '期初预收订金\n（开账时收了他的订金）'), ('o_pre', '期初预付\n（开账时我们预付给他的）'), ('note', '备注'),
           ('h', '货款余额（到截止日）\n正＝他欠我们，负＝我们欠他'), ('o', '往来款余额\n（正＝他欠我们）'), ('ln', '借款余额\n（我们借他的）'),
           ('status', '状态'), ('tip', '问题提示'),
           # hidden
           ('type_i', '类型码'), ('first', '首个'), ('h0', '期初货款'), ('o0', '期初往来'), ('l0', '期初借款'), ('spos', '销售(正)到截止'),
           ('ppos', '进货(正)到截止'), ('spool', '销售可冲'), ('ppool', '进货可冲'), ('act', '有往来'), ('old', '最早没收清'), ('len', '名称长度'), ('lk', '名称累计'),
           ('all', '单位和出资人清单'), ('err', '错')]
WLc = cols_of(WL_SPEC)
WL_INPUT = ['name', 'type', 'proj', 'contact', 'o_ar', 'o_ap', 'o_dep', 'o_pre', 'note']
WL_HIDDEN = hidden_from(WL_SPEC, 'type_i')

# ---------------------------------------------------------------- 投资登记（上面出资人，下面一笔一行）
N_INV = 10
INV_H = 4                      # header row of the 出资人 block
INV0, INV1 = INV_H + 1, INV_H + N_INV
INV_SPEC = [('name', '出资人★'), ('w', '持股权重\n（例如 60、25）'), ('state', '状态\n（在册／已退出）'), ('note', '备注'),
            ('doc', '资料金额\n（投资登记）'), ('paid', '实缴\n（投资登记）'), ('zin', '开账以后投入\n（资金台帐）'),
            ('zout', '开账以后取款\n（资金台帐）'), ('cap', '实收资本\n（到截止日）'), ('ratio', '持股比例'), ('tip', '提示')]
INVc = cols_of(INV_SPEC)
INV_X = dict(first='S', len='T', lk='U')           # hidden helpers of the block
TZ_H = INV1 + 4                # header row of the register
TZ0 = TZ_H + 1
N_TZ = 20 if SMALL else 50
TZ1 = TZ0 + N_TZ - 1
TZ_SPEC = [('no', '编号'), ('inv', '出资人★'), ('stage', '阶段'), ('doc', '资料金额\n（原稿写的）'), ('paid', '实缴金额★\n（算进实收资本的）'),
           ('way', '方式\n（现金／实物／无）'), ('to', '记入\n（账户或固定资产编号）'), ('date', '日期\n（空＝开账前）'), ('state', '状态'),
           ('src', '来源'), ('note', '说明'), ('tip', '问题提示'),
           ('ok', '有效'), ('inv_i', '出资人序'), ('way_i', '方式码'), ('date_u', '日期(用)'), ('paid_u', '实缴(用)'), ('doc_u', '资料(用)'),
           ('gd_i', '资产序'), ('err', '错')]
TZc = cols_of(TZ_SPEC)
TZ_INPUT = ['no', 'inv', 'stage', 'doc', 'paid', 'way', 'to', 'date', 'state', 'src', 'note']
TZ_HIDDEN = hidden_from(TZ_SPEC, 'ok')

# ---------------------------------------------------------------- 销售登记（赊的：先做货后收钱、收了订金后交货的）
N_XS = 60 if SMALL else 2000
XS1 = R0 + N_XS - 1
XS_SPEC = [('date', '日期★\n（交货、算收入那天）'), ('cus', '客户★'), ('proj', '项目／楼栋\n（淡绿＝客户的）'), ('item', '内容\n（铝合金门窗、防盗门…）'),
           ('amt', '金额★\n（退货填负数）'), ('note', '备注'),
           ('pname', '归到项目'), ('paid', '已收\n（到截止日）'), ('left', '未收'), ('state', '状态'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('cus_i', '客户序'), ('proj_i', '项目序'), ('amt_u', '金额(用)'), ('pos', '正数'),
           ('neg', '负数'), ('key', '先后键'), ('ear', '前面的'), ('ym', '年月'), ('skey', '对账键'), ('err', '错')]
XSc = cols_of(XS_SPEC)
XS_INPUT = ['date', 'cus', 'item', 'amt', 'note']
XS_CALC = ['proj']
XS_HIDDEN = hidden_from(XS_SPEC, 'ok')

# ---------------------------------------------------------------- 进货登记（赊的：先拿货后付钱的）
N_JH = 60 if SMALL else 2000
JH1 = R0 + N_JH - 1
JH_SPEC = [('date', '日期★\n（到货那天）'), ('sup', '供应商★'), ('item', '材料\n（铝材、玻璃、五金…）'), ('amt', '金额★\n（退货填负数）'),
           ('note', '备注'),
           ('paid', '已付\n（到截止日）'), ('left', '未付'), ('state', '状态'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('sup_i', '供应商序'), ('amt_u', '金额(用)'), ('pos', '正数'), ('key', '先后键'),
           ('ear', '前面的'), ('ym', '年月'), ('skey', '对账键'), ('err', '错')]
JHc = cols_of(JH_SPEC)
JH_INPUT = ['date', 'sup', 'item', 'amt', 'note']
JH_HIDDEN = hidden_from(JH_SPEC, 'ok')

# ---------------------------------------------------------------- 资金台帐（所有账户收支混合登记，一笔一行）
N_ZJ = 160 if SMALL else 5000
ZJ1 = R0 + N_ZJ - 1
ZJ_SPEC = [('date', '日期★'), ('acct', '账户\n（空＝第一个）'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'),
           ('bal', '余额\n（这个账户记到这一行）'), ('way', '方式\n（现金／转账）'), ('cat', '收支类别\n（淡绿＝自动，可改）'),
           ('party', '往来单位\n（客户、供应商、出资人…）'), ('proj', '项目'), ('peer', '对方账户\n（内部转账才填）'),
           ('asset', '固定资产编号\n（购置设备才填）'), ('who', '经手人'), ('note', '备注'), ('tip', '问题提示'),
           # hidden
           ('ok', '有效'), ('date_u', '日期(用)'), ('ym', '年月'), ('acct_i', '账户序'), ('party_i', '单位序'), ('inv_i', '出资人序'),
           ('ptype', '单位类型'), ('cat_i', '类别序'), ('ct', '类型'), ('pli', '报表项目'), ('dbk', '对比归类'), ('peer_i', '对方账户序'),
           ('asset_i', '资产序'), ('proj_i', '项目序'), ('way_i', '方式码'), ('net', '净额'), ('cls', '归类'), ('peer_t', '转入账户'),
           ('pid', '记到单位'), ('hf', '货款变动'), ('of', '往来变动'), ('lf', '借款变动'), ('cap', '实收资本'), ('af', '设备付款'),
           ('rev', '现款销售'), ('revg', '现款销售收'), ('refd', '现款销售退'), ('buy', '现付进货'), ('plv', '费用金额'), ('cmp', '对比金额'),
           ('pend', '待查'), ('crc', '客户来钱'), ('sts', '对账单'), ('skey', '对账键'), ('err', '错')]
ZJc = cols_of(ZJ_SPEC)
ZJ_INPUT = ['date', 'acct', 'memo', 'inc', 'out', 'way', 'party', 'proj', 'peer', 'asset', 'who', 'note']
ZJ_CALC = ['cat']
ZJ_HIDDEN = hidden_from(ZJ_SPEC, 'ok')

# ---------------------------------------------------------------- 固定资产
N_GD = 30 if SMALL else 100
GZ1 = R0 + N_GD - 1
GD_SPEC = [('no', '编号★'), ('name', '名称'), ('cat', '类别'), ('date', '购置日期'), ('cost', '原值★'), ('rate', '残值率\n（淡绿＝默认）'),
           ('months', '折旧月数\n（淡绿＝默认）'), ('pre', '开账前已提\n（淡绿＝按月算）'), ('ddate', '处置日期'), ('dval', '处置价款'),
           ('src', '来源\n（淡绿：期初／购置／实物出资）'), ('owe0', '开账时还欠的\n设备款'), ('note', '备注'),
           ('md', '月折旧额'), ('acc', '累计折旧\n（到截止日）'), ('nbv', '净值\n（到截止日）'), ('paid', '已付款\n（资金台帐）'),
           ('owe', '还欠设备款\n（负数＝预付或价款没收）'), ('state', '状态'), ('tip', '问题提示'),
           ('ok', '有效'), ('first', '首个'), ('key', '编号键'), ('src_i', '来源码'), ('date_u', '购置日(用)'), ('dd_u', '处置日(用)'), ('cost_u', '原值(用)'),
           ('base', '可提总额'), ('D', '月额'), ('L', '月数'), ('s0', '起提月'), ('pu', '开账前(用)'), ('R', '剩几个月'), ('last', '最后一个月'),
           ('adj', '尾差'), ('dm', '处置月'), ('rd', '收到日'), ('accd', '处置时累计'), ('gain', '处置损益'), ('cnew', '新买的原值'),
           ('due0', '开账时还欠'), ('t', '到截止的月'), ('len', '编号长度'), ('lk', '编号累计'), ('err', '错')]
GDc = cols_of(GD_SPEC)
GD_INPUT = ['no', 'name', 'cat', 'date', 'cost', 'ddate', 'dval', 'owe0', 'note']
GD_CALC = ['rate', 'months', 'pre', 'src']
GD_HIDDEN = hidden_from(GD_SPEC, 'ok')

# ---------------------------------------------------------------- 月末库存（盘点了才填）
N_KC = 40 if SMALL else 120
KC1 = R0 + N_KC - 1
KC_SPEC = [('month', '月份★\n（例如 2026-03）'), ('amt', '月末库存金额★'), ('how', '怎么盘的'), ('note', '备注'),
           ('m_u', '月份'), ('buy', '这个月进货'), ('cost', '这个月材料成本\n（上次库存＋进货－这次库存）'), ('tip', '问题提示'),
           ('ok', '有效'), ('ym', '年月'), ('key', '库存键'), ('eom', '月底'), ('prev', '上次库存'), ('err', '错')]
KCc = cols_of(KC_SPEC)
KC_INPUT = ['month', 'amt', 'how', 'note']
KC_HIDDEN = hidden_from(KC_SPEC, 'ok')

# ---------------------------------------------------------------- 期初余额（往来单位、账户、固定资产以外的）
N_QC = 20 if SMALL else 50
QC1 = R0 + N_QC - 1
QC_SPEC = [('item', '项目★\n（其他应收款／其他应付款／借款）'), ('party', '往来单位\n（空＝不分单位）'), ('amt', '金额★\n（开账那天的余额）'),
           ('note', '说明'), ('tip', '问题提示'),
           ('ok', '有效'), ('item_i', '项目码'), ('party_i', '单位序'), ('amt_u', '金额(用)'), ('o', '往来'), ('l', '借款'), ('err', '错')]
QCc = cols_of(QC_SPEC)
QC_INPUT = ['item', 'party', 'amt', 'note']
QC_HIDDEN = hidden_from(QC_SPEC, 'ok')
