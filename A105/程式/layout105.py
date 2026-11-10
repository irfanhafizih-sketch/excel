"""A105 (医药 CSO：合同销售组织，给药企做产品推广服务) — sheet names, capacities and column letters of the entry book.
Every list sheet: title row 1, note row 2, header row 3, data from row 4 (R0). Columns are (key, header) lists; the letters are
given out in order, the hidden helper columns come after the visible ones.
Month index ("月序") everywhere = YEAR*12 + MONTH (2026-01 → 24313).
A105_SMALL=1 in the environment gives small capacities (quick development runs only)."""
import os

ENTRY_FILE = 'A105-1_录入本.xlsx'
REPORT_FILE = 'A105-2_报表本.xlsx'
CO = 'A105'
SMALL = os.environ.get('A105_SMALL') == '1'

JC = '基础资料'
KH = '委托方'
GY = '供应商'
YG = '员工'
CP = '产品'
HT = '服务合同'
FL = '费率表'
LX = '流向明细'
JS = '服务费结算'
HD = '推广活动'
CB = '成本登记'
ZJ = '资金台帐'
TC = '佣金提成'
GZ = '工资表'
XX = '销项发票'
JX = '进项发票'
MSG = '提示文字'
ENTRY_SHEETS = [JC, KH, GY, YG, CP, HT, FL, LX, JS, HD, CB, ZJ, TC, GZ, XX, JX, MSG]

R0 = 4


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


def cols_of(spec, start=1):
    """(key, header) list -> {key: column letter}, in order from column `start`"""
    return dict(zip([k for k, _ in spec], _letters(len(spec), start)))


def hidden_after(spec, first):
    return [k for k, _ in spec[[k for k, _ in spec].index(first):]]


# ---------------------------------------------------------------- codes
CAT_TYPES = ['收委托方款', '付供应商款', '成本', '费用', '其他收入', '发工资', '缴社保个税', '税费', '往来', '内部转账']   # 1..10
CT = {t: i + 1 for i, t in enumerate(CAT_TYPES)}
ITEMS = ['推广服务费', '活动会议费', '其他直接成本', '销售费用', '管理费用', '财务费用', '税金及附加', '营业外支出', '所得税',
         '其他收益', '营业外收入', '其他应收款', '其他应付款', '短期借款', '实收资本']                                  # 1..15
IT = {t: i + 1 for i, t in enumerate(ITEMS)}
ITEMS_OF = {CT['成本']: [1, 2, 3], CT['费用']: [4, 5, 6, 7, 8, 9], CT['其他收入']: [6, 10, 11], CT['往来']: [12, 13, 14, 15]}
ITEM_DEFAULT = {CT['成本']: 3, CT['费用']: 5, CT['其他收入']: 10}          # 往来 has no default (not chosen = 待查)
ACC_TYPES = ['公户', '私户', '现金', '微信', '支付宝', '其他']            # 私户 (code 2): 老板个人卡替公司收付
TAX_TYPES = ['一般纳税人', '小规模纳税人']
WAGE_LINES = ['营业成本', '销售费用', '管理费用']                        # 1..3 (工资计入；空＝管理费用)
FEE_MODES = ['按数量', '按金额比例', '固定月费', '按活动']                 # 1..4
ST_NAMES = ['待确认', '已确认', '有异议', '作废']                          # settlement status 1..4 (空＝待确认)
TERM_TYPES = ['医院', '基层医疗', '药店', '诊所', '商业公司', '其他']
GY_TYPES = ['推广服务商', '个体户', '灵活用工平台', '会务酒店', '差旅', '其他']
EVID = ['签到表', '照片', '纪要／报告', '费用发票']
YES = ('有', '是', '✓', '√', 'Y', 'y')

# ---------------------------------------------------------------- 基础资料
# A:B 设置 (rows 5..);  D:J 资金账户 rows 5..24;  L:P 收支类别 rows 5..64;  R:X 活动类型 rows 5..16;  Z:AA 区域 rows 5..54;
# hidden: AB settings helpers, AC 账户类型码, AD/AE/AF 类别类型码/项目码(用)/项目码(填), AG 活动类型要几样
SET = dict(name=5, open=6, asof=7, ttype=8, rate=9, sur=10, term=11, warn=12, cap0=13, wage0=14, wh0=15, tax0=16, or0=17, op0=18,
           loan0=19, contact=20, bank=21, stmt=22)
SET_LABELS = {
    'name': '公司名称（报表、对账单抬头）', 'open': '开账日期（从这一天开始用这套帐）',
    'asof': '截止日期（空＝今天；录入本右边的未收、逾期、未开票算到这一天）',
    'ttype': '纳税人类型（一般纳税人／小规模纳税人）',
    'rate': '服务费税率（空＝一般纳税人 6%、小规模纳税人 1%；合同没填税率就按这个）',
    'sur': '附加税费率（城建税、教育费附加、地方教育附加占增值税的比例；空＝一般纳税人 12%、小规模减半 6%）',
    'term': '默认账期（月；委托方、供应商没填就按这个）', 'warn': '提醒天数（合同快到期多少天以内提醒）',
    'cap0': '期初实收资本（开账时股东已经投进来的）', 'wage0': '期初应付职工薪酬（开账时还欠员工的工资、提成）',
    'wh0': '期初代扣代缴（开账时还没交的社保、公积金、个税）', 'tax0': '期初应交税费（开账时还没交的增值税、附加）',
    'or0': '期初其他应收款（押金、保证金、员工借支）', 'op0': '期初其他应付款（借入款、股东借款）', 'loan0': '期初短期借款',
    'contact': '联系人、电话（对账单上印）', 'bank': '收款账户（对账单上印：户名、开户行、账号）', 'stmt': '对账单下面的说明'}
SET_DEFAULTS = {'ttype': '小规模纳税人', 'term': 3, 'warn': 30,
                'stmt': '以上往来明细请核对，如有不符请在收到对账单 7 日内联系我们；核对无误请签章回传。'}
MONEY_SET = ('cap0', 'wage0', 'wh0', 'tax0', 'or0', 'op0', 'loan0')
HC = 'AB'                # AB5 开账日, AB6 截止, AB7 一般纳税人(1/0), AB8 默认税率, AB9 附加税率, AB10 默认账期, AB11 提醒天数
HELPERS = ['开账日', '截止', '一般纳税人', '默认税率', '附加税率', '默认账期', '提醒天数']
ACC0, ACC1 = 5, 24       # 资金账户 (20)
ACCc = dict(name='D', type='E', open='F', no='G', note='H', bal='I', tip='J')
CAT0, CAT1 = 5, 64       # 收支类别 (60)
CATc = dict(name='L', type='M', item='N', note='O', tip='P')
AT0, AT1 = 5, 16         # 活动类型 (12)
ATc = dict(name='R', e1='S', e2='T', e3='U', e4='V', note='W', tip='X')
RG0, RG1 = 5, 54         # 区域 (50)
RGc = dict(name='Z', note='AA')

# ---------------------------------------------------------------- 委托方（药企）
KH1 = R0 + cap(100, 15) - 1
KH_SPEC = [('name', '委托方名称（简称）★'), ('inv_name', '开票名称\n（发票上的全称；空＝跟简称一样）'), ('need', '要发票\n（是／否；\n空＝是）'),
           ('term', '账期（月）\n（空＝默认）'), ('open', '期初应收\n（开账时欠我们的）'), ('inv0', '期初未开票\n（开账前的、票还没开）'),
           ('contact', '联系人'), ('phone', '电话'), ('note', '备注'),
           ('bal', '当前应收\n（到截止日）'), ('od', '其中逾期\n（过了账期没收）'), ('pend', '其中待确认\n（结算还没确认）'),
           ('ninv', '未开票\n（负数＝多开了）'), ('tip', '提示'),
           ('nm_u', '开票名(用)'), ('need_u', '要票'), ('term_u', '账期(用)'), ('ncon', '合同数'), ('con1', '唯一合同')]
KHc = cols_of(KH_SPEC)
KH_INPUT = ['name', 'inv_name', 'need', 'term', 'open', 'inv0', 'contact', 'phone', 'note']
KH_HIDDEN = hidden_after(KH_SPEC, 'nm_u')

# ---------------------------------------------------------------- 供应商（推广服务商、个体户、灵活用工平台、会务酒店……）
GY1 = R0 + cap(300, 25) - 1
GY_SPEC = [('name', '供应商名称（简称）★'), ('inv_name', '开票名称\n（发票上的全称；空＝跟简称一样）'), ('type', '类型'),
           ('need', '要发票\n（是／否；\n空＝是）'), ('term', '账期（月）\n（空＝默认）'), ('open', '期初应付\n（开账时我们欠他的）'),
           ('inv0', '期初未收票\n（开账前的、票还没来）'), ('contact', '联系人'), ('phone', '电话'), ('note', '备注'),
           ('bal', '当前应付\n（到截止日）'), ('od', '其中到期没付'), ('ninv', '未收票\n（负数＝多收了）'), ('tip', '提示'),
           ('nm_u', '开票名(用)'), ('need_u', '要票'), ('term_u', '账期(用)')]
GYc = cols_of(GY_SPEC)
GY_INPUT = ['name', 'inv_name', 'type', 'need', 'term', 'open', 'inv0', 'contact', 'phone', 'note']
GY_HIDDEN = hidden_after(GY_SPEC, 'nm_u')

# ---------------------------------------------------------------- 员工
YG1 = R0 + cap(100, 15) - 1
YG_SPEC = [('name', '姓名★'), ('dept', '部门／岗位'), ('line', '工资计入\n（营业成本／销售费用／管理费用）'), ('state', '状态\n（空＝在职）'),
           ('start', '入职日期'), ('end', '离职日期'), ('base', '基本工资\n（工资表默认带）'), ('tel', '电话'), ('note', '备注'),
           ('tip', '提示'), ('line_i', '计入码')]
YGc = cols_of(YG_SPEC)
YG_INPUT = ['name', 'dept', 'line', 'state', 'start', 'end', 'base', 'tel', 'note']
YG_HIDDEN = ['line_i']

# ---------------------------------------------------------------- 产品
CP1 = R0 + cap(200, 20) - 1
CP_SPEC = [('name', '产品名称★'), ('spec', '规格'), ('unit', '单位'), ('cus', '委托方（生产企业）'), ('note', '备注'), ('tip', '提示'),
           ('cus_i', '委托方序')]
CPc = cols_of(CP_SPEC)
CP_INPUT = ['name', 'spec', 'unit', 'cus', 'note']
CP_HIDDEN = ['cus_i']

# ---------------------------------------------------------------- 服务合同（一份合同一行）
HT1 = R0 + cap(200, 20) - 1
HT_SPEC = [('no', '合同号★'), ('cus', '委托方★'), ('date', '签订日期'), ('start', '服务起始日★'), ('end', '服务终止日★'),
           ('region', '服务区域'), ('prods', '产品范围'), ('owner', '负责人'), ('rate', '税率\n（淡绿＝\n默认）'),
           ('need', '要发票\n（空＝按\n委托方）'), ('term', '账期（月）\n（空＝按\n委托方）'), ('oc', '开账时未收\n（开账前的合同才填）'),
           ('oi', '开账时未开票\n（开账前的合同才填）'), ('note', '备注'),
           ('settled', '已结算\n（含税，到截止日）'), ('pend', '其中待确认'), ('recv', '已收'), ('bal', '未收\n（负数＝预收）'),
           ('od', '其中逾期'), ('inv', '已开票'), ('uninv', '未开票'), ('nact', '活动次数'), ('rev', '收入\n（不含税）'),
           ('cost', '直接成本\n（挂这个合同的）'), ('comm', '提成佣金'), ('gp', '毛利\n（参考）'), ('state', '状态'), ('tip', '问题提示'),
           ('ok', '有效'), ('key', '合同键'), ('first', '首个'), ('cus_i', '委托方序'), ('S', '起'), ('E', '止'), ('rate_u', '税率(用)'),
           ('need_u', '要票'), ('term_u', '账期(用)'), ('ocu', '开账未收(用)'), ('oiu', '开账未开票(用)'), ('err', '错')]
HTc = cols_of(HT_SPEC)
HT_INPUT = ['no', 'cus', 'date', 'start', 'end', 'region', 'prods', 'owner', 'need', 'term', 'oc', 'oi', 'note']
HT_CALC = ['rate']
HT_HIDDEN = hidden_after(HT_SPEC, 'ok')

# ---------------------------------------------------------------- 费率表（合同 × 产品 × 区域 × 生效日期）
FL1 = R0 + cap(600, 50) - 1
FL_SPEC = [('con', '合同号★'), ('prod', '产品\n（空＝合同的\n所有产品）'), ('region', '区域\n（空＝所有\n区域）'), ('mode', '计费方式★'),
           ('atype', '活动类型\n（按活动\n才填）'), ('price', '单价／比例★\n（按金额比例\n填 15% 这样）'), ('eff', '生效日期\n（空＝合同\n起始日）'),
           ('note', '备注'), ('cus', '委托方'), ('until', '适用到'), ('tip', '问题提示'),
           ('ok', '有效'), ('key', '合同键'), ('ck', '合同序'), ('pi', '产品序'), ('ri', '区域序'), ('mode_i', '方式码'), ('ai', '活动类型序'),
           ('eff_u', '生效日(用)'), ('slot', '槽'), ('pre', '前缀'), ('raw', '键(原)'), ('first', '首个'), ('code', '键'), ('nxt', '下一个'),
           ('price_u', '单价(用)'), ('err', '错')]
FLc = cols_of(FL_SPEC)
FL_INPUT = ['con', 'prod', 'region', 'mode', 'atype', 'price', 'eff', 'note']
FL_HIDDEN = hidden_after(FL_SPEC, 'ok')
SLOT_FIX, SLOT_ACT = 300, 900        # 固定月费 code slot = 300 + 产品序, 按活动 slot = 900 + 活动类型序 (按数量/按金额 = 产品序, 0 = all)

# ---------------------------------------------------------------- 流向明细（药企给的流向／销售数据，一行一条）
LX1 = R0 + cap(5000, 160) - 1
LX_SPEC = [('date', '日期★\n（流向那个月的任何一天）'), ('cus', '委托方'), ('con', '合同号\n（淡绿：这家这天只有一个合同就自动带）'),
           ('prod', '产品★'), ('spec', '规格'), ('region', '区域'), ('tname', '终端名称'), ('ttype', '终端类型'), ('qty', '数量'),
           ('amt', '销售金额'), ('rep', '负责人／代表'), ('note', '备注'),
           ('mode', '计费方式'), ('price', '单价／比例'), ('fee', '服务费\n（淡绿＝自动算，可改）'), ('sett', '结算'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('cus_i', '委托方序'), ('ncov', '这天的合同数'), ('cov1', '唯一合同'),
           ('key', '合同键'), ('ckr', '合同行'), ('ck', '合同序'), ('pi', '产品序'), ('ri', '区域序'), ('b11', '键11'), ('b10', '键10'),
           ('b01', '键01'), ('b00', '键00'), ('best', '费率键'), ('frow', '费率行'), ('mode_i', '方式码'), ('fc', '算出的服务费'),
           ('fee_u', '服务费(用)'), ('err', '错')]
LXc = cols_of(LX_SPEC)
LX_INPUT = ['date', 'cus', 'prod', 'spec', 'region', 'tname', 'ttype', 'qty', 'amt', 'rep', 'note']
LX_CALC = ['con', 'fee']
LX_HIDDEN = hidden_after(LX_SPEC, 'ok')

# ---------------------------------------------------------------- 服务费结算（一个合同一个月一行）
JS1 = R0 + cap(1000, 60) - 1
JS_SPEC = [('con', '合同号★'), ('month', '服务月份★\n（那个月的任何一天）'), ('no', '结算单号\n（淡绿＝\n合同号-年月）'), ('cus', '委托方'),
           ('f_flow', '流向服务费'), ('f_act', '活动服务费'), ('f_fix', '固定月费'), ('calc', '计算金额'), ('adj', '调整\n（扣减填\n负数）'),
           ('amt', '确认金额\n（含税；淡绿＝\n计算＋调整）'), ('status', '状态\n（空＝待\n确认）'), ('cdate', '确认日期'), ('note', '备注'),
           ('rate', '税率'), ('net', '不含税收入'), ('tax', '税额'), ('inv', '已开票\n（先开先冲）'), ('recv', '已收\n（先收先冲）'),
           ('bal', '未收'), ('nact', '这个月的\n活动次数'), ('tip', '问题提示'),
           ('ok', '有效'), ('key', '单号键'), ('kfirst', '单号首个'), ('ckey', '合同键'), ('ckr', '合同行'), ('ck', '合同序'),
           ('cus_i', '委托方序'), ('mi', '月序'), ('rd', '入账日'), ('st', '状态码'), ('first', '首个'), ('amt_u', '金额(用)'),
           ('rate_u', '税率(用)'), ('net_u', '不含税(用)'), ('tax_u', '税额(用)'), ('need_u', '要票'), ('term_u', '账期'), ('due', '到期日'),
           ('sk', '排序键'), ('cb', '前面的合计'), ('pend_u', '待确认金额'), ('conf_u', '已确认不含税'), ('noact', '没活动'), ('err', '错')]
JSc = cols_of(JS_SPEC)
JS_INPUT = ['con', 'month', 'adj', 'status', 'cdate', 'note']
JS_CALC = ['no', 'amt']
JS_HIDDEN = hidden_after(JS_SPEC, 'ok')

# ---------------------------------------------------------------- 推广活动（合规台账）
HD1 = R0 + cap(3000, 120) - 1
HD_SPEC = [('no', '活动编号\n（成本、资金台帐挂费用用）'), ('date', '日期★'), ('con', '合同号★'), ('cus', '委托方'), ('prod', '产品'),
           ('region', '区域'), ('atype', '活动类型★'), ('topic', '主题／内容'), ('place', '地点／医院科室'), ('people', '参加人数'),
           ('owner', '负责人'), ('e1', '签到表'), ('e2', '照片'), ('e3', '纪要／报告'), ('e4', '费用发票'), ('note', '备注'),
           ('cost', '活动费用\n（挂了这个编号的）'), ('fee', '按活动服务费'), ('miss', '缺的资料'), ('tip', '问题提示'),
           ('ok', '有效'), ('key', '活动键'), ('first', '首个'), ('date_u', '日期(用)'), ('mi', '月序'), ('ckey', '合同键'),
           ('ckr', '合同行'), ('ck', '合同序'), ('cus_i', '委托方序'), ('pi', '产品序'), ('ri', '区域序'), ('ai', '类型序'), ('b1', '键1'),
           ('b0', '键0'), ('frow', '费率行'), ('fee_u', '服务费(用)'), ('nmiss', '缺几样'), ('err', '错')]
HDc = cols_of(HD_SPEC)
HD_INPUT = ['no', 'date', 'con', 'prod', 'region', 'atype', 'topic', 'place', 'people', 'owner', 'e1', 'e2', 'e3', 'e4', 'note']
HD_HIDDEN = hidden_after(HD_SPEC, 'ok')

# ---------------------------------------------------------------- 成本登记（发生了、欠供应商的：推广服务费、会议费……）
CB1 = R0 + cap(3000, 120) - 1
CB_SPEC = [('date', '日期★'), ('sup', '供应商（收款方）★'), ('cat', '成本类别★'), ('con', '合同号\n（空＝公共；淡绿：按活动带）'),
           ('act', '活动编号'), ('memo', '摘要'), ('amt', '金额★（含税）'), ('need', '要发票\n（空＝按供应商）'), ('note', '备注'),
           ('cus', '委托方'), ('item', '计入'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('sup_i', '供应商序'), ('cat_i', '类别序'), ('ct', '类型'), ('item_i', '项目码'),
           ('akey', '活动键'), ('act_i', '活动行'), ('key', '合同键'), ('ckr', '合同行'), ('ck', '合同序'), ('amt_u', '金额(用)'),
           ('need_u', '要票'), ('due', '到期日'), ('err', '错')]
CBc = cols_of(CB_SPEC)
CB_INPUT = ['date', 'sup', 'cat', 'act', 'memo', 'amt', 'need', 'note']
CB_CALC = ['con']
CB_HIDDEN = hidden_after(CB_SPEC, 'ok')

# ---------------------------------------------------------------- 资金台帐（所有账户收支混合登记，一笔一行）
ZJ1 = R0 + cap(5000, 200) - 1
ZJ_SPEC = [('date', '日期★'), ('acct', '账户\n（空＝第一个账户）'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'),
           ('bal', '余额\n（这个账户记到这一行）'), ('cus', '委托方'), ('sup', '供应商'), ('cat', '收支类别\n（淡绿＝自动，可改）'),
           ('con', '合同号／结算单号\n（淡绿＝自动，可改）'), ('act', '活动编号'), ('peer', '对方账户\n（内部转账才填）'), ('note', '备注'),
           ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('acct_i', '账户序'), ('atype', '账户类型码'), ('cus_i', '委托方序'), ('sup_i', '供应商序'),
           ('cat_i', '类别序'), ('ct', '类型'), ('item_i', '项目码'), ('peer_i', '对方账户序'), ('peer_u', '转入账户'), ('akey', '活动键'),
           ('act_i', '活动行'), ('key', '单号键'), ('ckr', '合同行'), ('ck', '合同序'), ('net', '净额'), ('recv', '收委托方款'),
           ('paid', '付供应商款'), ('pl', '损益'), ('wage', '发工资'), ('whp', '缴社保个税'), ('taxp', '缴税'), ('wl', '往来'),
           ('tbd', '待查'), ('dneed', '直接付要票'), ('err', '错')]
ZJc = cols_of(ZJ_SPEC)
ZJ_INPUT = ['date', 'acct', 'memo', 'inc', 'out', 'cus', 'sup', 'act', 'peer', 'note']
ZJ_CALC = ['cat', 'con']
ZJ_HIDDEN = hidden_after(ZJ_SPEC, 'ok')

# ---------------------------------------------------------------- 佣金提成（员工的提成；填合同号的算那个合同的成本）
TC1 = R0 + cap(1000, 50) - 1
TC_SPEC = [('month', '月份★\n（跟哪个月的工资发）'), ('emp', '员工★'), ('con', '合同号'),
           ('base', '计提基数\n（淡绿＝这个合同这个月的确认金额）'), ('rate', '比例'), ('amt', '金额\n（淡绿＝基数×比例）'), ('note', '备注'),
           ('cus', '委托方'), ('tip', '问题提示'),
           ('ok', '有效'), ('mu', '月末'), ('mi', '月序'), ('emp_i', '员工序'), ('key', '合同键'), ('ckr', '合同行'), ('ck', '合同序'),
           ('amt_u', '金额(用)'), ('inpay', '进了工资表'), ('err', '错')]
TCc = cols_of(TC_SPEC)
TC_INPUT = ['month', 'emp', 'con', 'rate', 'note']
TC_CALC = ['base', 'amt']
TC_HIDDEN = hidden_after(TC_SPEC, 'ok')

# ---------------------------------------------------------------- 工资表（一个人一个月一行）
GZ1 = R0 + cap(1200, 60) - 1
GZ_SPEC = [('month', '工资月份★'), ('emp', '姓名★'), ('dept', '部门／岗位'), ('base', '基本工资\n（淡绿＝员工表）'), ('perf', '绩效奖金'),
           ('allow', '补贴'), ('comm', '提成佣金\n（【佣金提成】自动带）'), ('gross', '应发工资'), ('soc_p', '个人社保公积金'), ('tax', '个税'),
           ('net', '实发工资'), ('soc_c', '公司社保公积金'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('mu', '月末'), ('mi', '月序'), ('emp_i', '员工序'), ('line_i', '计入码'), ('cost', '工资费用'), ('wh', '代扣代缴'),
           ('err', '错')]
GZc = cols_of(GZ_SPEC)
GZ_INPUT = ['month', 'emp', 'perf', 'allow', 'soc_p', 'tax', 'soc_c', 'note']
GZ_CALC = ['base']
GZ_HIDDEN = hidden_after(GZ_SPEC, 'ok')

# ---------------------------------------------------------------- 销项发票、进项发票：电子税务局导出的整张表从 A4 开始贴（A..AA）
XX1, JX1 = R0 + cap(1000, 40) - 1, R0 + cap(2000, 50) - 1
FP_LAST = 'AA'
FP_COMMON_HIDDEN = [('is_hdr', '是表头'), ('p_date', '位·开票日期'), ('p_no', '位·数电发票号码'), ('p_code', '位·发票代码'),
                    ('p_no2', '位·发票号码'), ('p_buy', '位·购方名称'), ('p_sell', '位·销方名称'), ('p_amt', '位·金额'), ('p_tax', '位·税额'),
                    ('p_total', '位·价税合计'), ('p_status', '位·发票状态'), ('p_kind', '位·发票票种'), ('p_goods', '位·货物名称'),
                    ('p_rate', '位·税率'), ('no', '发票号码(用)'), ('other', '对方名称'), ('status', '发票状态'), ('kind', '票种'),
                    ('goods', '货物名称'), ('rtxt', '税率原文'), ('fmt', '格式'), ('data', '是数据'), ('dkey', '查重键'),
                    ('party_i', '单位序'), ('rate_u', '税率(用)'), ('first', '首行')]
XX_SPEC = ([('pick', '对应委托方（手选；空＝自动）'), ('ref', '对应合同号／结算单号\n（淡绿：这家只有一个合同就自动）'), ('party', '对应委托方'),
            ('date_u', '开票日期'), ('amt', '金额'), ('tax', '税额'), ('total', '价税合计'), ('rate', '税率'), ('use', '计入'),
            ('tip', '问题提示')] + FP_COMMON_HIDDEN + [('rkey', '单号键'), ('ckr', '合同行'), ('ck', '合同序'), ('err', '错')])
JX_SPEC = ([('pick', '对应供应商（手选；空＝自动）'), ('ded', '可抵扣\n（淡绿：一般纳税人的专票＝是）'), ('party', '对应供应商'),
            ('date_u', '开票日期'), ('amt', '金额'), ('tax', '税额'), ('total', '价税合计'), ('rate', '税率'), ('use', '计入'),
            ('dtax', '可抵扣税额'), ('tip', '问题提示')] + FP_COMMON_HIDDEN + [('ded_u', '抵扣(用)'), ('err', '错')])
XXc = cols_of(XX_SPEC, start=29)          # AC .. (AB is a narrow gap after the pasted table)
JXc = cols_of(JX_SPEC, start=29)
XX_HIDDEN = hidden_after(XX_SPEC, 'is_hdr')
JX_HIDDEN = hidden_after(JX_SPEC, 'is_hdr')
FP_DEFAULT = {'date': 9, 'no': 4, 'code': 2, 'no2': 3, 'buy': 8, 'sell': 6, 'amt': 10, 'tax': 11, 'total': 12, 'status': 15, 'kind': 14,
              'goods': 0, 'rate': 0}
FP_NAMES = {'date': ['开票日期'], 'no': ['数电发票号码', '数电票号码', '全电发票号码'], 'code': ['发票代码'], 'no2': ['发票号码'],
            'buy': ['购方名称', '购买方名称', '购货方名称', '受票方名称'], 'sell': ['销方名称', '销售方名称', '销货方名称', '开票方名称'],
            'amt': ['金额', '合计金额', '不含税金额'], 'tax': ['税额', '合计税额'], 'total': ['价税合计', '价税合计（元）', '价税合计(元)'],
            'status': ['发票状态'], 'kind': ['发票票种', '票种', '发票类型'],
            'goods': ['货物或应税劳务名称', '货物或应税劳务、服务名称', '项目名称', '商品名称'], 'rate': ['税率', '税率/征收率', '征收率']}
