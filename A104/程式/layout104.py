"""A104 (小型外贸：帮国外客户在国内采购) — sheet names, capacities and column letters of the entry book.
Every list sheet: title row 1, note row 2, header row 3, data from row 4 (R0). Columns are (key, header) lists; the letters are
given out in order, the hidden helper columns come after the visible ones.
A104_SMALL=1 in the environment gives small capacities (quick development runs only)."""
import os

SMALL = os.environ.get('A104_SMALL') == '1'

ENTRY_FILE = 'A104-1_录入本.xlsx'
REPORT_FILE = 'A104-2_报表本.xlsx'
CO = 'A104'

JC = '基础资料'
KM = '科目表'
HL = '月度汇率'
KH = '客户'
GY = '供应商'
DD = '订单'
CG = '采购明细'
FY = '费用登记'
ZJ = '资金台帐'
SG = '手工凭证'
QC = '期初余额'
MSG = '提示文字'
ENTRY_SHEETS = [JC, KM, HL, KH, GY, DD, CG, FY, ZJ, SG, QC, MSG]

R0 = 4
CURS = ['人民币', '美元']                      # 币种码 1, 2
ACC_TYPES = ['银行', '现金', '微信支付宝', '个人卡']
ACC_TYPE_KEY = {'银行': 'bank', '现金': 'cash', '微信支付宝': 'omf', '个人卡': 'pcard'}
MODES = ['买断', '代理']                       # 方式码 1, 2

# 报表项目: (名称, 类 1 资产 2 负债 3 权益 4 收入 5 费用, 余额方向)
ITEMS = [('货币资金', 1, '借'), ('应收账款', 1, '借'), ('预付账款', 1, '借'), ('其他应收款', 1, '借'), ('存货', 1, '借'),
         ('固定资产原价', 1, '借'), ('累计折旧', 1, '贷'), ('其他非流动资产', 1, '借'),
         ('短期借款', 2, '贷'), ('应付账款', 2, '贷'), ('预收账款', 2, '贷'), ('应付职工薪酬', 2, '贷'), ('应交税费', 2, '贷'),
         ('其他应付款', 2, '贷'), ('长期借款', 2, '贷'),
         ('实收资本', 3, '贷'), ('资本公积', 3, '贷'), ('盈余公积', 3, '贷'), ('未分配利润', 3, '贷'),
         ('营业收入', 4, '贷'), ('营业外收入', 4, '贷'),
         ('营业成本', 5, '借'), ('税金及附加', 5, '借'), ('销售费用', 5, '借'), ('管理费用', 5, '借'), ('财务费用', 5, '借'),
         ('营业外支出', 5, '借'), ('所得税费用', 5, '借')]
ITEM_I = {n: i + 1 for i, (n, _c, _d) in enumerate(ITEMS)}
# 科目用途码 (科目表 hidden column): 0 自动记的（不能在资金台帐、费用登记选）, 1 资金账户的科目（用对方账户）, 2 应收账款（要客户）,
# 3 应付账款（要供应商）, 4 内部转账, 5 一般科目, 6 待查（自动）
USE_SYS, USE_ACC, USE_AR, USE_AP, USE_TR, USE_NORMAL, USE_PEND = 0, 1, 2, 3, 4, 5, 6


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
# A:B 设置 rows 5..14;  D:M 资金账户 rows 5..14 (header row 4);  Q hidden helpers;  R..V hidden account helpers
SET = dict(name=5, open=6, asof=7, cterm=8, sterm=9, dep=10, tax=11, trate=12, maker=13, checker=14)
SET_LABELS = {'name': '公司名称（报表抬头）', 'open': '开账日期（从这一天开始用这套帐）',
              'asof': '截止日期（空＝今天；订单、客户、供应商右边的已收、未收、逾期算到这一天）',
              'cterm': '客户默认账期（天；出货以后多少天收齐尾款）', 'sterm': '供应商默认账期（天；到货以后多少天付款）',
              'dep': '默认定金比例（下单收的定金占销售金额）', 'tax': '出口退税（否／是；空＝否）',
              'trate': '默认退税率（出口退税＝是才用）', 'maker': '制单人（记账凭证上的）', 'checker': '审核人'}
SET_DEFAULTS = {'cterm': 30, 'sterm': 30, 'dep': 0.3, 'tax': '否', 'trate': 0.13}
HC = 'Q'
HELPERS = ['开账日', '截止', '客户账期', '供应商账期', '定金比例', '退税', '退税率', '开账年月', '最后日期', '最后年月', '有美元',
           '开账汇率']
HROW = {n: 5 + i for i, n in enumerate(HELPERS)}
ACC0, ACC1 = 5, 14
ACCc = dict(name='D', cur='E', type='F', open='G', orate='H', no='I', note='J', subj='K', bal='L', tip='M',
            cur_i='R', s='S', orate_u='T', open_c='U', first='V')

# ---------------------------------------------------------------- 科目表 (rows 4..103)
KM0, KM1 = 4, 103
KMc = dict(code='A', gl='B', det='C', item='D', ofee='E', note='F', full='G', tip='H',
           seq='I', ok='J', glc='K', skey='L', item_i='M', cls='N', exp='O', first='P', of='Q', use='R', dirn='S',
           f1='T', c1='U', l1='V', f2='W', c2='X', l2='Y', it_name='AA', it_cls='AB', it_dir='AC')
KM_HIDDEN = ['seq', 'ok', 'glc', 'skey', 'item_i', 'cls', 'exp', 'first', 'of', 'use', 'dirn', 'f1', 'c1', 'l1', 'f2', 'c2', 'l2',
             'it_name', 'it_cls', 'it_dir']

# ---------------------------------------------------------------- 月度汇率 (60 months from the 开账 month)
HL0, N_HL = 4, 60
HL1 = HL0 + N_HL - 1
HLc = dict(month='A', rate='B', eom='C', rate_u='D', eom_u='E', tip='F', ym='G')

# ---------------------------------------------------------------- 客户、供应商
N_KH, N_GY = (12, 12) if SMALL else (200, 300)
KH1, GY1 = R0 + N_KH - 1, R0 + N_GY - 1
KH_SPEC = [('name', '客户名称（简称）★'), ('full', '全称／英文名'), ('country', '国家／地区'), ('cur', '币种\n（空＝美元）'),
           ('term', '账期（天）\n（空＝默认）'), ('open', '期初应收（原币）\n（负数＝预收）'), ('orate', '期初汇率\n（美元；空＝开账月）'),
           ('contact', '联系人'), ('phone', '电话／邮箱'), ('note', '备注'),
           ('bal', '当前应收（原币）\n（到截止日；负数＝预收）'), ('pend', '还没出货的\n订单'), ('tip', '问题提示'),
           ('cur_i', '币种码'), ('term_u', '账期(用)'), ('orate_u', '期初汇率(用)'), ('open_c', '期初人民币'), ('nord', '订单数'),
           ('ord1', '唯一订单'), ('first', '首个'), ('err', '错')]
KHc = cols_of(KH_SPEC)
KH_INPUT = ['name', 'full', 'country', 'cur', 'term', 'open', 'orate', 'contact', 'phone', 'note']
KH_HIDDEN = hidden_after(KH_SPEC, 'cur_i')
GY_SPEC = [('name', '供应商名称（简称）★'), ('full', '全称'), ('contact', '联系人'), ('phone', '电话'),
           ('term', '账期（天）\n（空＝默认）'), ('open', '期初应付\n（负数＝预付）'), ('note', '备注'),
           ('bal', '当前应付\n（到截止日；负数＝预付）'), ('tip', '问题提示'),
           ('term_u', '账期(用)'), ('first', '首个'), ('err', '错')]
GYc = cols_of(GY_SPEC)
GY_INPUT = ['name', 'full', 'contact', 'phone', 'term', 'open', 'note']
GY_HIDDEN = hidden_after(GY_SPEC, 'term_u')

# ---------------------------------------------------------------- 订单（一个订单一行；出货那天确认收入、结转成本）
N_DD = 40 if SMALL else 1500
DD1 = R0 + N_DD - 1
DD_SPEC = [('no', '订单号★'), ('cus', '客户★'), ('date', '下单日期★'), ('mode', '方式\n（空＝买断）'), ('goods', '品名／规格'),
           ('qty', '数量'), ('amt', '销售金额（原币）\n（买断＝货款；代理＝货值）'), ('comm', '佣金／服务费（原币）\n（代理订单填）'),
           ('dep', '定金比例\n（淡绿，可改）'), ('ship', '出货日期\n（出货就确认收入）'), ('rate', '出货汇率\n（淡绿＝当月记账汇率）'),
           ('trate', '退税率\n（淡绿；出口退税才用）'), ('pre_recv', '开账前已收（原币）\n（开账以前下的单）'),
           ('pre_cost', '开账前采购成本\n（开账时货还没出）'), ('status', '状态\n（空＝正常；取消）'), ('note', '备注'),
           ('cur', '币种'), ('base', '应收总额（原币）'), ('recv', '已收（原币）'), ('left', '未收（原币）\n（负数＝多收了）'),
           ('depleft', '定金未到\n（原币）'), ('due', '尾款到期日'), ('rev', '收入（人民币）'), ('cost', '采购成本\n（不含税）'),
           ('exp', '订单费用\n（运费、报关…）'), ('vout', '进项税转出\n（不退的部分）'), ('gp', '毛利（人民币）'), ('gpr', '毛利率'),
           ('agent', '代收代付余额\n（代理订单）'), ('state', '订单状态'), ('vno', '出货凭证'), ('tip', '问题提示'),
           ('ok', '有效'), ('key', '订单键'), ('first', '首个'), ('cus_i', '客户序'), ('cur_i', '币种码'), ('mode_i', '方式码'),
           ('date_u', '下单日(用)'), ('ship_u', '出货日(用)'), ('canc', '取消'), ('ship_e', '出货(有效)'), ('post', '记账'),
           ('pend', '未出货'), ('sym', '出货年月'), ('rate_u', '汇率(用)'), ('base_o', '收入原币'), ('rev_c', '收入人民币'),
           ('pre_c', '开账前成本(用)'), ('precv_u', '开账前已收(用)'), ('cost_in', '出货前采购'), ('ctr', '结转成本'),
           ('tr', '退税'), ('tz', '转出'), ('trate_u', '退税率(用)'), ('dep_u', '定金比例(用)'), ('due_u', '到期日(用)'),
           ('v1', '应收'), ('v2', '收入货物'), ('v3', '收入佣金'), ('v4', '成本'), ('v5', '库存'), ('v6', '应收退税'),
           ('v7', '进项转出'), ('v8', '进项税'), ('vn', '凭证序'), ('vk', '凭证键'), ('vtot', '借方合计'), ('err', '错')]
DDc = cols_of(DD_SPEC)
DD_INPUT = ['no', 'cus', 'date', 'mode', 'goods', 'qty', 'amt', 'comm', 'ship', 'pre_recv', 'pre_cost', 'status', 'note']
DD_CALC = ['dep', 'rate', 'trate']
DD_HIDDEN = hidden_after(DD_SPEC, 'ok')
DD_V = ['v1', 'v2', 'v3', 'v4', 'v5', 'v6', 'v7', 'v8']
DD_SUBJ = ['ar', 'rev_goods', 'rev_comm', 'cogs', 'inv', 'refund', 'vat_out', 'vat_in']

# ---------------------------------------------------------------- 采购明细（买的货，一张单或一项一行）
N_CG = 80 if SMALL else 3000
CG1 = R0 + N_CG - 1
CG_SPEC = [('date', '日期★\n（到货／入账）'), ('sup', '供应商★'), ('ord', '订单号★'), ('goods', '品名／规格'), ('qty', '数量'),
           ('price', '单价'), ('amt', '金额（含税）\n（淡绿＝数量×单价）'), ('vrate', '专票税率\n（出口退税才填）'), ('doc', '单据号／发票号'),
           ('note', '备注'),
           ('ex', '不含税金额'), ('tax', '进项税'), ('to', '记到'), ('vno', '凭证号'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('ym', '年月'), ('sup_i', '供应商序'), ('okey', '订单键'), ('ord_i', '订单行'),
           ('mode_i', '方式'), ('ship', '订单出货'), ('late', '出货后'), ('ts', '拆税'), ('vr_u', '税率(用)'), ('tro', '退税率'),
           ('amt_u', '金额(用)'), ('tr', '退税'), ('tz', '转出'), ('due', '到期日'),
           ('v1', '库存'), ('v2', '成本'), ('v3', '代收代付'), ('v4', '进项税'), ('v5', '应收退税'), ('v6', '进项转出'), ('v7', '应付'),
           ('vn', '凭证序'), ('vk', '凭证键'), ('vtot', '借方合计'), ('err', '错')]
CGc = cols_of(CG_SPEC)
CG_INPUT = ['date', 'sup', 'ord', 'goods', 'qty', 'price', 'vrate', 'doc', 'note']
CG_CALC = ['amt']
CG_HIDDEN = hidden_after(CG_SPEC, 'ok')
CG_V = ['v1', 'v2', 'v3', 'v4', 'v5', 'v6', 'v7']
CG_SUBJ = ['inv', 'cogs', 'agent', 'vat_in', 'refund', 'vat_out', 'ap']

# ---------------------------------------------------------------- 费用登记（发生了还没付的：货代、运费月结…）
N_FY = 30 if SMALL else 1000
FY1 = R0 + N_FY - 1
FY_SPEC = [('date', '日期★'), ('sup', '供应商（欠谁）★'), ('subj', '科目★'), ('ord', '订单号\n（订单费用才填）'), ('memo', '摘要'),
           ('amt', '金额（人民币）★'), ('doc', '单据号'), ('note', '备注'),
           ('vno', '凭证号'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('ym', '年月'), ('sup_i', '供应商序'), ('s1', '科目序'), ('use', '科目用途'),
           ('okey', '订单键'), ('ord_i', '订单行'), ('amt_u', '金额(用)'), ('oexp', '订单费用'), ('due', '到期日'),
           ('v1', '费用'), ('v2', '应付'), ('vn', '凭证序'), ('vk', '凭证键'), ('vtot', '借方合计'), ('err', '错')]
FYc = cols_of(FY_SPEC)
FY_INPUT = ['date', 'sup', 'subj', 'ord', 'memo', 'amt', 'doc', 'note']
FY_HIDDEN = hidden_after(FY_SPEC, 'ok')

# ---------------------------------------------------------------- 资金台帐（所有账户混合登记，一笔一行＝一张记账凭证）
N_ZJ = 150 if SMALL else 4000
ZJ1 = R0 + N_ZJ - 1
ZJ_SPEC = [('date', '日期★'), ('acct', '账户\n（空＝第一个）'), ('memo', '摘要'), ('inc', '收入（原币）'), ('out', '支出（原币）'),
           ('rate', '汇率\n（淡绿＝当月记账汇率）'), ('cus', '客户'), ('sup', '供应商'), ('ord', '订单号\n（淡绿，可改）'),
           ('subj', '科目\n（淡绿＝自动，可改）'), ('peer', '对方账户\n（内部转账才填）'), ('xamt', '对方金额\n（转到别的币种才填）'),
           ('note', '备注'),
           ('cny', '折人民币'), ('bal', '余额（原币）\n（这个账户记到这一行）'), ('vno', '凭证号'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('ym', '年月'), ('acct_i', '账户序'), ('cur_i', '币种码'), ('s1', '账户科目'),
           ('cus_i', '客户序'), ('sup_i', '供应商序'), ('sub_i', '科目序'), ('use', '科目用途'), ('peer_i', '对方账户序'),
           ('curb', '对方币种'), ('mrate', '当月汇率'), ('rate_u', '汇率(用)'), ('rateb', '对方汇率'), ('xb', '对方原币'),
           ('kind', '类型'), ('v1', '分录1'), ('s2', '分录2科目'), ('t2', '辅助类'), ('a2', '辅助序'), ('v2', '分录2'), ('v3', '汇兑'),
           ('oa', '本账户原币'), ('ob', '对方账户原币'), ('ccur', '客户币种'), ('aro', '应收原币'), ('okey', '订单键'),
           ('ord_i', '订单行'), ('ocus', '订单客户'), ('orecv', '订单收款'), ('oexp', '订单费用'), ('oagent', '代收代付'),
           ('vn', '凭证序'), ('vk', '凭证键'), ('vtot', '借方合计'), ('err', '错')]
ZJc = cols_of(ZJ_SPEC)
ZJ_INPUT = ['date', 'acct', 'memo', 'inc', 'out', 'cus', 'sup', 'peer', 'xamt', 'note']
ZJ_CALC = ['rate', 'ord', 'subj']
ZJ_HIDDEN = hidden_after(ZJ_SPEC, 'ok')
# kind: 1 内部转账, 2 收付客户（应收）, 3 收付供应商（应付）, 4 一般科目, 9 待查

# ---------------------------------------------------------------- 手工凭证（计提工资、折旧、税费、调账…）
N_SG = 30 if SMALL else 500
SG1 = R0 + N_SG - 1
SG_SPEC = [('date', '日期★'), ('no', '凭证号★\n（同一张填一样的）'), ('memo', '摘要'), ('subj', '科目★'), ('dr', '借方'), ('cr', '贷方'),
           ('note', '备注'),
           ('vno', '转字号'), ('tip', '问题提示'),
           ('pre', '行有效'), ('date_u', '日期(用)'), ('ym', '年月'), ('s1', '科目序'), ('use', '科目用途'), ('v', '金额'),
           ('gk', '凭证组'), ('bal', '凭证差额'), ('ok', '有效'), ('gko', '有效组'), ('first', '首行'), ('k', '月内第几张'),
           ('ln', '第几行'), ('vn', '凭证序'), ('vk', '凭证键'), ('lk', '行键'), ('vtot', '借方合计'), ('err', '错')]
SGc = cols_of(SG_SPEC)
SG_INPUT = ['date', 'no', 'memo', 'subj', 'dr', 'cr', 'note']
SG_HIDDEN = hidden_after(SG_SPEC, 'pre')

# ---------------------------------------------------------------- 期初余额（其他科目开账那天的余额）
N_QC = 20 if SMALL else 100
QC1 = R0 + N_QC - 1
QC_SPEC = [('subj', '科目★'), ('dr', '借方余额'), ('cr', '贷方余额'), ('note', '备注'), ('tip', '问题提示'),
           ('s', '科目序'), ('use', '科目用途'), ('cls', '科目类'), ('net', '净额'), ('ok', '有效'), ('err', '错')]
QCc = cols_of(QC_SPEC)
QC_INPUT = ['subj', 'dr', 'cr', 'note']
QC_HIDDEN = hidden_after(QC_SPEC, 's')
