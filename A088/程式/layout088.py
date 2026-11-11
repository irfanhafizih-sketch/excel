"""A088 (建筑业：挂靠别的公司承接工程) — sheet names, capacities and column letters of the entry book.
Every list sheet: title row 1, note row 2, header row 3, data from row 4 (R0). Columns are (key, header) lists; the letters are
given out in order, the hidden helper columns come after the visible ones.
Account numbers: the own accounts of 基础资料 are 1..NA, the 挂靠单位 are NA+1..NA+NH (a 挂靠单位 is a virtual account: the money it
holds for us)."""

ENTRY_FILE = 'A088-1_录入本.xlsx'
REPORT_FILE = 'A088-2_报表本.xlsx'
CO = 'A088'

SM_E = '填写说明'
JC = '基础资料'
GK = '挂靠单位'
GD = '工地'
HT = '合同台账'
DW = '往来单位'
ZJ = '资金台帐'
YF = '应付登记'
CZ = '产值确认'
WT = '往来调整'
JK = '借款'
XX = '销项发票'
JX = '进项发票'
MSG = '提示文字'
ENTRY_SHEETS = [SM_E, JC, GK, GD, HT, DW, ZJ, YF, CZ, WT, JK, XX, JX, MSG]

R0 = 4
NA, NH, NS, NC, NU, NJ = 20, 30, 50, 300, 400, 100
NCAT, NK = 50, 40
HOFF = NA                         # 挂靠单位 h is account NA + h

GK1 = R0 + NH - 1
GD1 = R0 + NS - 1
HT1 = R0 + NC - 1
DW1 = R0 + NU - 1
JK1 = R0 + NJ - 1
ZJ1 = R0 + 8000 - 1
YF1 = R0 + 4000 - 1
CZ1 = R0 + 1500 - 1
WT1 = R0 + 500 - 1
XX1 = R0 + 1000 - 1
JX1 = R0 + 2000 - 1

# ---- code lists (code = position, 1-based)
CAT_TYPES = ['收工程款', '付供应商款', '工地费用', '公司费用', '挂靠费税（实扣）', '内部转账', '借出款', '收回借款', '借入款', '归还借款',
             '往来款', '其他收入', '股东投入', '股东取用']
CT = {t: i + 1 for i, t in enumerate(CAT_TYPES)}
UNIT_TYPES = ['业主', '供应商', '班组', '个人', '其他']
COST_KINDS = ['工地成本', '税费', '公司费用']
WT_TYPES = ['业主代付', '挂靠费税调整', '借款抵扣', '往来抵账', '坏账核销（工程款）', '坏账核销（借款）', '保证金释放']
FX = [('vat', '增值税'), ('fj', '附加税'), ('yh', '印花税'), ('qs', '应交企业所得税'), ('yj', '预缴企业所得税'), ('sl', '水利基金'),
      ('gl', '管理费'), ('qt', '其他费用')]
FX_KEYS = [k for k, _ in FX]
FX_NAMES = [n for _, n in FX]
TAX_FX = FX_KEYS[:6]              # 应交税金 (二)
FEE_FX = FX_KEYS[6:]              # 管理费 (三)
LOAN_TYPES = ['借出', '借入']
SITE_STATES = ['在建', '完工', '停工']
VMODES = ['按发票税额', '按税率', '不扣']
BASES = ['含税', '不含税']
ACC_TYPES = ['公司户', '个人户', '微信', '支付宝', '现金', '其他']
YESNO = '是,否'
NEEDS = '要,不要'

SKM = 100000                      # 对账键＝日期×1E5＋来源偏移＋行
OFF_YF, OFF_ZJ, OFF_WT, OFF_XX, OFF_CZ = 0, 10000, 20000, 30000, 40000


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
# A:B 设置 rows 5..21; D:J 资金账户 rows 5..24; L:P 收支类别 rows 5..54; L:P 成本分类 rows 60..99; hidden helpers from W on
SET = dict(name=5, open=6, asof=7, term=8, need=9, remind=10, cap0=11, vat=12, vmode=13, fj=14, yh=15, qs=16, yj=17, sl=18, gl=19, qt=20,
           base=21)
SET_LABELS = {'name': '公司名称（报表抬头）', 'open': '开账日期（从这一天开始用这套帐）',
              'asof': '截止日期（空＝今天；录入本右边的余额、欠款都算到这一天）', 'term': '供应商、班组默认账期（天）',
              'need': '往来单位默认要发票（要／不要）', 'remind': '合同截止日期提前几天提醒', 'cap0': '开账时实收资本（老板投入的，没有就空着）',
              'vat': '挂靠单位默认：增值税率', 'vmode': '挂靠单位默认：增值税怎么扣（按发票税额／按税率／不扣）',
              'fj': '挂靠单位默认：附加税率（按增值税算）', 'yh': '挂靠单位默认：印花税率（按开票额）', 'qs': '挂靠单位默认：应交企业所得税率（按开票额）',
              'yj': '挂靠单位默认：预缴企业所得税率（按开票额）', 'sl': '挂靠单位默认：水利基金率（按开票额）', 'gl': '挂靠单位默认：管理费率（按开票额）',
              'qt': '挂靠单位默认：其他费用率（按开票额）', 'base': '挂靠单位默认：开票额按含税还是不含税算'}
SET_DEFAULTS = {'term': 30, 'need': '要', 'remind': 30, 'vat': 0.09, 'vmode': '按发票税额', 'fj': 0.12, 'yh': 0.0003, 'qs': 0, 'yj': 0,
                'sl': 0, 'gl': 0, 'qt': 0, 'base': '含税'}
RATE_KEYS = ('vat', 'fj', 'yh', 'qs', 'yj', 'sl', 'gl', 'qt')
HC = 'W'                       # hidden helpers W5..
HELPERS = ['开账日', '截止', '默认账期', '默认要票', '提醒天数', '期初实收资本', '最后记录日']
HROW = {n: 5 + i for i, n in enumerate(HELPERS)}
ACC0, ACC1 = 5, 24
ACCc = dict(name='D', type='E', owner='F', open='G', note='H', bal='I', tip='J')
CAT0, CAT1 = 5, 54
CATc = dict(name='L', type='M', cost='N', note='O', tip='P')
KC0, KC1 = 60, 99
KCc = dict(name='L', type='M', note='N', tip='P')       # 说明 N:O merged
HX = dict(cat_t='X', cat_k='Y', kc_t='Z', all_name='AA', all_open='AB', comp='AC', cum='AD', first_cat='AE')

# ---------------------------------------------------------------- 挂靠单位（一家一行；它也是资金台帐的一个「账户」）
GK_SPEC = [('name', '挂靠单位名称（简称）★'), ('inv_name', '开票名称\n（发票上的全称；空＝跟简称一样）'),
           ('vat', '增值税率'), ('vmode', '增值税怎么扣\n（按发票税额／\n按税率／不扣）'), ('fj', '附加税率\n（按增值税）'), ('yh', '印花税率'),
           ('qs', '应交企业\n所得税率'), ('yj', '预缴企业\n所得税率'), ('sl', '水利基金率'), ('gl', '管理费率'), ('qt', '其他费用率'),
           ('base', '开票额按\n（含税／不含税）'), ('open', '期初余额\n（开账时它账上替我们存着的；我们欠它填负数）'), ('contact', '联系人'),
           ('note', '备注'),
           ('bal', '账上余额\n（资金台帐，到截止日）'), ('due', '应扣管理费税费\n（开账以来）'), ('ded', '已扣'), ('undue', '应扣未扣'),
           ('net', '挂靠单位还欠我们\n（负数＝我们欠它）'), ('nct', '合同数'), ('tip', '提示'),
           ('nm_u', '开票名(用)'), ('len', '名称长度'), ('vat_u', '增值税率(用)'), ('vmc', '扣法码'), ('fj_u', '附加(用)'), ('yh_u', '印花(用)'),
           ('qs_u', '所得税(用)'), ('yj_u', '预缴(用)'), ('sl_u', '水利(用)'), ('gl_u', '管理费(用)'), ('qt_u', '其他(用)'), ('bc', '基数码'),
           ('s1', '第一个工地'), ('su', '唯一工地序')]
GKc = cols_of(GK_SPEC)
GK_INPUT = ['name', 'inv_name', 'open', 'contact', 'note']
GK_CALC = ['vat', 'vmode', 'fj', 'yh', 'qs', 'yj', 'sl', 'gl', 'qt', 'base']
GK_HIDDEN = hidden_from(GK_SPEC, 'nm_u')

# ---------------------------------------------------------------- 工地
GD_SPEC = [('name', '工地名称（简称）★\n（各表都选它）'), ('full', '项目全称'), ('owner', '甲方（业主）\n（合同的业主默认是它）'),
           ('start', '开工日期'), ('status', '状态\n（空＝在建）'), ('cost0', '开账前累计成本\n（开账前开工的才填）'), ('note', '备注'),
           ('nct', '合同数'), ('camt', '合同金额合计'), ('inv', '已开票\n（含开账前）'), ('rcv', '已收款\n（含开账前、业主代付）'),
           ('cost', '成本费用\n（开账以来，含管理费税费）'), ('gp', '毛利\n（开账以来：开票－成本）'), ('tip', '提示'),
           ('own_i', '甲方序'), ('len', '名称长度')]
GDc = cols_of(GD_SPEC)
GD_INPUT = ['name', 'full', 'owner', 'start', 'status', 'cost0', 'note']
GD_HIDDEN = hidden_from(GD_SPEC, 'own_i')

# ---------------------------------------------------------------- 合同台账（一份合同一行）
HT_SPEC = [('site', '工地★'), ('no', '合同编号'), ('name', '合同简称★\n（各表都选它，不能重复）'), ('cname', '合同名称／内容'),
           ('owner', '业主（对方单位）\n（淡绿＝工地的甲方）'), ('host', '挂靠单位\n（签约单位）★'), ('sdate', '签订日期'),
           ('amt', '合同金额\n（含税）'), ('samt', '结算金额\n（含税；结算了才填）'), ('vat', '增值税率\n（淡绿＝挂靠单位的）'),
           ('gl', '管理费率\n（淡绿＝挂靠单位的）'), ('r1', '暂扣安全\n环保保证金%'), ('r2', '暂扣\n保留金%'), ('r3', '暂扣质量\n保证金%'),
           ('r4', '暂扣农民工\n资保证金%'), ('wm', '质保期\n（月）'), ('due', '截止日期\n（合同到期或约定付款日）'), ('acc', '竣工验收日期'),
           ('accb', '竣工验收表\n领回了吗'), ('setb', '结算书\n领回了吗'), ('q0', '开账时\n累计确认产值'), ('t0', '开账时\n暂扣保证金'),
           ('i0', '开账时\n已开票'), ('rc0', '开账时\n已收'), ('note', '备注'),
           ('qv', '累计确认产值'), ('ret', '暂扣保证金\n（还没退的）'), ('arp', '应收进度款\n（产值－扣款－暂扣）'), ('inv', '已开票'),
           ('rcv', '已收\n（含业主代付）'), ('owe_p', '欠款\n（按进度）'), ('owe_i', '欠款\n（按开票）'), ('rni', '已收未开票'),
           ('ratio', '回款比例'), ('remind', '提醒'), ('state', '状态'), ('tip', '提示'),
           ('key', '简称键'), ('first', '首个'), ('site_i', '工地序'), ('own_i', '业主序'), ('host_i', '挂靠序'), ('vat_u', '税率(用)'),
           ('gl_u', '管理费率(用)'), ('rp1', '安全(用)'), ('rp2', '保留(用)'), ('rp3', '质量(用)'), ('rp4', '农民工(用)'), ('rel', '保证金到期'),
           ('oh', '业主挂靠键'), ('ohn', '同业主挂靠'), ('on', '同业主'), ('xq', '扣除合计'), ('wo', '核销合计'), ('len', '名称长度'),
           ('samt_u', '结算(用)'), ('acc_u', '竣工日(用)'), ('due_u', '截止日(用)'), ('accb_u', '验收表(用)'), ('setb_u', '结算书(用)')]
HTc = cols_of(HT_SPEC)
HT_INPUT = ['site', 'no', 'name', 'cname', 'host', 'sdate', 'amt', 'samt', 'r1', 'r2', 'r3', 'r4', 'wm', 'due', 'acc', 'accb', 'setb',
            'q0', 't0', 'i0', 'rc0', 'note']
HT_CALC = ['owner', 'vat', 'gl']
HT_HIDDEN = hidden_from(HT_SPEC, 'key')

# ---------------------------------------------------------------- 往来单位
DW_SPEC = [('name', '单位名称（简称）★'), ('typ', '类型★\n（业主／供应商／班组／个人／其他）'), ('inv_name', '开票名称\n（发票上的全称；空＝跟简称一样）'),
           ('site', '默认工地'), ('cost', '默认成本分类'), ('need', '要发票\n（要／不要；空＝默认）'), ('term', '账期（天）\n（空＝默认）'),
           ('ap0', '期初应付\n（欠他的；预付填负数）'), ('wl0', '期初往来款\n（押金等；对方欠我们为正）'),
           ('ln0', '期初借款\n（借给他的为正；他借给我们的填负数）'), ('inv0', '期初未收票'), ('contact', '联系人'), ('phone', '电话'),
           ('note', '备注'),
           ('ap', '应付\n（到截止日；负数＝预付）'), ('od', '其中到期没付'), ('wl', '往来款\n（正＝对方欠我们）'), ('ln', '借款\n（正＝借给他的）'),
           ('ninv', '未收票\n（要票的应付－已收票）'), ('pni', '已付未收票'), ('tip', '提示'),
           ('nm_u', '开票名(用)'), ('tc', '类型码'), ('site_i', '默认工地序'), ('cost_i', '默认成本分类序'), ('need_u', '要票'), ('term_u', '账期(用)'),
           ('len', '名称长度')]
DWc = cols_of(DW_SPEC)
DW_INPUT = ['name', 'typ', 'inv_name', 'site', 'cost', 'need', 'term', 'ap0', 'wl0', 'ln0', 'inv0', 'contact', 'phone', 'note']
DW_HIDDEN = hidden_from(DW_SPEC, 'nm_u')

# ---------------------------------------------------------------- 借款（一笔借款一行，可以不登；登了到期会提醒）
JK_SPEC = [('no', '借款编号★'), ('who', '对方（往来单位）★'), ('typ', '类型★\n（借出／借入）'), ('date', '借款日期'), ('amt', '约定金额'),
           ('rate', '年利率\n（参考）'), ('due', '约定还款日'), ('note', '备注'),
           ('lent', '已借出／借入\n（资金台帐）'), ('back', '已还'), ('off', '抵扣、核销'), ('bal', '没还的'), ('state', '状态'), ('tip', '提示'),
           ('key', '编号键'), ('first', '首个'), ('u_i', '单位序'), ('tc', '类型码'), ('due_u', '还款日(用)'), ('date_u', '借款日(用)')]
JKc = cols_of(JK_SPEC)
JK_INPUT = ['no', 'who', 'typ', 'date', 'amt', 'rate', 'due', 'note']
JK_HIDDEN = hidden_from(JK_SPEC, 'key')

# ---------------------------------------------------------------- 资金台帐（所有账户收支混合登记，一笔一行）
ZJ_SPEC = [('date', '日期★'), ('no', '编号'), ('acct', '账户★\n（自己的账户或挂靠单位）'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'),
           ('bal', '余额\n（这个账户记到这一行）'), ('unit', '往来单位\n（业主、供应商、班组、个人）'), ('site', '工地\n（淡绿＝自动）'),
           ('ht', '合同\n（淡绿＝自动）'), ('peer', '对方账户\n（内部转账才填）'), ('cat', '收支类别\n（淡绿＝自动，可改）'),
           ('cost', '成本分类\n（淡绿＝自动）'), ('loan', '借款编号'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('acct_i', '账户序'), ('peer_i', '对方账户序'), ('u_i', '单位序'), ('ut', '单位类型'),
           ('s_i', '工地序'), ('c_i', '合同序'), ('ch', '合同的挂靠'), ('cat_i', '类别序'), ('ct', '类型'), ('k_i', '成本分类序'),
           ('kk', '成本类型'), ('l_i', '借款序'), ('net', '净额'), ('cls', '归类'), ('gh', '实扣的挂靠'), ('dz', '代垫'), ('hx', '挂靠转账'),
           ('hh', '转账的挂靠'), ('zkey', '对账键'), ('err', '错')]
ZJc = cols_of(ZJ_SPEC)
ZJ_INPUT = ['date', 'no', 'acct', 'memo', 'inc', 'out', 'unit', 'peer', 'loan', 'note']
ZJ_CALC = ['site', 'ht', 'cat', 'cost']
ZJ_HIDDEN = hidden_from(ZJ_SPEC, 'ok')

# ---------------------------------------------------------------- 应付登记（供应商、班组请款、对账单，一笔一行）
YF_SPEC = [('date', '日期★'), ('unit', '往来单位★\n（供应商、班组）'), ('site', '工地\n（淡绿＝单位的默认工地）'), ('ht', '合同'),
           ('cost', '成本分类\n（淡绿＝单位的默认）'), ('content', '内容'), ('qty', '数量'), ('price', '单价'), ('amt', '金额\n（淡绿＝数量×单价）'),
           ('need', '要发票\n（淡绿＝单位的）'), ('dzno', '对账单号'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('u_i', '单位序'), ('s_i', '工地序'), ('c_i', '合同序'), ('k_i', '成本分类序'),
           ('kk', '成本类型'), ('amt_u', '金额(用)'), ('need_u', '要票'), ('ykey', '对账键'), ('err', '错')]
YFc = cols_of(YF_SPEC)
YF_INPUT = ['date', 'unit', 'ht', 'content', 'qty', 'price', 'dzno', 'note']
YF_CALC = ['site', 'cost', 'amt', 'need']
YF_HIDDEN = hidden_from(YF_SPEC, 'ok')

# ---------------------------------------------------------------- 产值确认（业主的计量、进度确认，一期一行）
CZ_SPEC = [('date', '日期★'), ('ht', '合同★'), ('site', '工地'), ('period', '期次'), ('qv', '本期确认产值\n（含税）★'), ('ded', '扣除费用'),
           ('t1', '暂扣安全环保\n保证金（淡绿＝\n产值×合同的%）'), ('t2', '暂扣保留金'), ('t3', '暂扣质量\n保证金'), ('t4', '暂扣农民工\n资保证金'),
           ('arp', '本期应收\n进度款'), ('wage', '其中\n农民工资'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('c_i', '合同序'), ('s_i', '工地序'), ('h_i', '挂靠序'), ('q_u', '产值(用)'), ('x_u', '扣除(用)'),
           ('t_u', '暂扣(用)'), ('w_u', '农民工资(用)'), ('ckey', '对账键'), ('err', '错')]
CZc = cols_of(CZ_SPEC)
CZ_INPUT = ['date', 'ht', 'period', 'qv', 'ded', 'wage', 'note']
CZ_CALC = ['t1', 't2', 't3', 't4']
CZ_HIDDEN = hidden_from(CZ_SPEC, 'ok')

# ---------------------------------------------------------------- 往来调整（不动钱的：业主代付、抵账、核销、费税调整、保证金释放）
WT_SPEC = [('date', '日期★'), ('typ', '调整类型★'), ('ht', '合同'), ('unit', '往来单位'), ('site', '工地\n（淡绿＝自动）'), ('cost', '成本分类'),
           ('fx', '费税项目\n（挂靠费税调整才填）'), ('loan', '借款编号'), ('amt', '金额★'), ('note', '说明'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('tc', '类型码'), ('c_i', '合同序'), ('ch', '合同的挂靠'), ('u_i', '单位序'), ('ut', '单位类型'),
           ('s_i', '工地序'), ('k_i', '成本分类序'), ('kk', '成本类型'), ('fxc', '费税码'), ('l_i', '借款序'), ('X', '金额(用)'),
           ('e_rcv', '合同已收'), ('e_ap', '应付变动'), ('e_cost', '成本'), ('e_fee', '费税'), ('e_ln', '借款变动'), ('e_wl', '往来变动'),
           ('e_wo', '工程款核销'), ('e_rel', '保证金释放'), ('e_bad', '坏账损失'), ('wkey', '对账键'), ('err', '错')]
WTc = cols_of(WT_SPEC)
WT_INPUT = ['date', 'typ', 'ht', 'unit', 'cost', 'fx', 'loan', 'amt', 'note']
WT_CALC = ['site']
WT_HIDDEN = hidden_from(WT_SPEC, 'ok')

# ---------------------------------------------------------------- 销项发票、进项发票：电子税务局导出的整张表从 A4 开始贴（A..AA）
FP_LAST = 'AA'
FP_POS = ['date', 'no', 'code', 'no2', 'buy', 'sell', 'amt', 'tax', 'total', 'status', 'goods', 'rate']
FP_DEFAULT = {'date': 9, 'no': 4, 'code': 2, 'no2': 3, 'buy': 8, 'sell': 6, 'amt': 10, 'tax': 11, 'total': 12, 'status': 15,
              'goods': 0, 'rate': 0}
FP_NAMES = {'date': ['开票日期'], 'no': ['数电发票号码', '数电票号码', '全电发票号码'], 'code': ['发票代码'], 'no2': ['发票号码'],
            'buy': ['购方名称', '购买方名称', '购货方名称', '受票方名称'], 'sell': ['销方名称', '销售方名称', '销货方名称', '开票方名称'],
            'amt': ['金额', '合计金额', '不含税金额'], 'tax': ['税额', '合计税额'], 'total': ['价税合计', '价税合计（元）', '价税合计(元)'],
            'status': ['发票状态'], 'goods': ['货物或应税劳务名称', '货物或应税劳务、服务名称', '项目名称', '商品名称'],
            'rate': ['税率', '税率/征收率', '征收率']}
_P = [('p_' + k, '位·' + FP_NAMES[k][0]) for k in FP_POS]
_FP_COMMON = [('is_hdr', '是表头')] + _P + [('no', '发票号码键'), ('sell', '销方名称'), ('buy', '购方名称'), ('status', '发票状态'),
                                         ('goods', '货物名称'), ('rtxt', '税率原文'), ('fmt', '格式'), ('data', '是数据'), ('dkey', '查重键'),
                                         ('first', '首行')]
XX_SPEC = ([('pick', '对应合同（手选；空＝自动）'), ('ht', '对应合同'), ('host', '挂靠单位\n（销方）'), ('owner', '业主\n（购方）'),
            ('date_u', '开票日期'), ('amt', '金额'), ('tax', '税额'), ('total', '价税合计'), ('rate', '税率'), ('fee', '应扣管理费税费\n（按这张票算）'),
            ('use', '计入'), ('tip', '问题提示')]
           + _FP_COMMON + [('h_i', '挂靠序'), ('o_i', '业主序'), ('c_i', '合同序'), ('s_i', '工地序'), ('ch', '合同的挂靠'), ('base', '计费基数')]
           + FX + [('xkey', '对账键'), ('err', '错')])
XXc = cols_of(XX_SPEC, start=29)          # AC .. (AB is a narrow gap after the pasted table)
XX_HIDDEN = hidden_from(XX_SPEC, 'is_hdr')
JX_SPEC = ([('pick', '对应单位（手选；空＝自动）'), ('spick', '对应工地（手选；空＝单位的默认工地）'), ('unit', '对应单位'), ('site', '工地'),
            ('buyer', '购方（挂靠单位或我们公司）'), ('date_u', '开票日期'), ('amt', '金额'), ('tax', '税额'), ('total', '价税合计'), ('rate', '税率'),
            ('use', '计入'), ('tip', '问题提示')]
           + _FP_COMMON + [('u_i', '单位序'), ('s_i', '工地序'), ('err', '错')])
JXc = cols_of(JX_SPEC, start=29)
JX_HIDDEN = hidden_from(JX_SPEC, 'is_hdr')
