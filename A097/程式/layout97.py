"""A097 建筑业多公司（材料销售、安装、深化设计；现在 6 家公司，预留到 16 家，160 个资金账户，流水不超过 2 万行）—
sheet names, capacities and columns of the three linked books (they sit in one folder):
  A097-1_资金台帐.xlsx  所有公司、所有账户的收支混合登记（她「凭证录入」的栏位：日期、对方名称、账户名称、项目名称、明细科目、摘要、收入、支出、
                        有无发票、备注、申请人），每一行即时结出这个账户的余额；账户和收支类别。只有简单公式（余额、账户→公司、几个对照序号）。
                        [1]＝工程合同（公司、项目、往来单位、合同的清单从那里读，下拉用）。
  A097-2_工程合同.xlsx  公司、往来单位、项目档案、合同台账、产值确认、成本登记（发生了没付的）、往来调整、期初往来、期初余额，
                        电子税务局导出的销项／进项发票整张贴。
  A097-3_报表本.xlsx    [1]＝资金台帐、[2]＝工程合同：首页（选年、月、公司）、利润表、资产负债表、现金流量表（选的公司，空＝全部公司合计）、
                        公司汇总（每家公司一栏＋合计）、工程利润（按公司／按项目）、应收账款（按合同）、应付账款、往来余额、资金汇总、
                        税费计算、税负分析、发票汇总、使用说明。

Core rules (the books do them; tmodel97 / tview97 work them out independently):
- 开账日期 (工程合同【公司设置】): 账户期初、合同的开账前累计、期初往来、期初余额 are the state of that day. 资金台帐 rows dated
  before 开账 do not count (grey). 月序 = (年－开账年)×12＋月.
- Every 资金账户 belongs to one 公司 (账户的所属公司); a 资金台帐 row belongs to its account's company. Account types: 银行存款、现金、
  其他货币资金、个人卡 are cash (个人卡 below 0 = the owner paid for the company: 其他应付); 票据 (承兑汇票、支票)、保理 hold paper
  (应收票据及应收款项融资; below 0 = 应付票据) and are left out of the cash flow.
- 收支类别 (明细科目) types decide where the other side of a row goes:
  1 收工程款 (销售商品收入): the 合同 = same company + 项目 + 对方名称 (合同方), else the 项目's only contract of that company →
    that contract's 应收 (收款口径 contracts: also its 收入); no contract → 待查.
  2 成本: 营业成本 by the category's 成本分类; with 项目 it is that project's cost (项目空＝公司共同成本).
  3 付供应商款: the 对方名称's 应付 (成本登记 is what was owed).
  4 利润表: the category's 利润表项目 (管理费用-职工薪酬 / 管理费用-其他 / 销售费用 / 财务费用 / 营业外收入 / 营业外支出).
  5 往来: the 对方名称's 其他往来 (正＝他欠我们). A 往来单位 whose 对应公司 is this company = 内部转账 between own accounts
    (her 公司往来 with 安徽语荟; the two legs are two rows); 对应公司 another company = 内部往来 (公司间，合计 cancels).
  6 借款-短期 / 7 借款-长期 (收入＝借入、支出＝归还), 8 实收资本 (投资款、投资款退还), 9 内部转账 (一行一边), 10 固定资产,
  11 税费 (税种: 增值税及附加 / 企业所得税 / 其他税费).
  A row whose category is missing or wrong, or a type that needs a 项目 / 往来单位 without it, goes to 待查.
- 收入 by contract, 口径 per contract (空＝【公司设置】默认): 产值 (产值确认 by month) / 开票 (销项发票 by 开票日期) / 收款 (资金台帐
  收工程款＋往来调整的收款). 应收 (正＝应收账款、负＝预收账款) = 累计确认收入 － 累计收款, both including the contract's 开账前累计.
- 成本: 资金台帐 成本 rows (paid) ＋ 成本登记 (owed, 应付 that supplier) ＋ 往来调整 (代付劳务、往来转成本). No WIP: cost when it
  happens. 项目利润 = 累计收入 － 累计成本 (开账前累计成本 included).
- 往来调整 types: 代付劳务 (客户直接付了我们的劳务：冲合同应收、记那个项目的劳务成本)、其他方式收款 (冲合同应收、挂待查)、
  往来转费用 / 往来转收入 (往来单位的余额转到利润表，例如保理、贴现扣的费用)、抵账 (冲合同应收、冲那个供应商的应付).
- 税金口径 (【公司设置】): 实缴 (默认): 资金台帐 税费 rows are the 税金 (增值税及附加、其他税费) and 所得税 of the month; 估算:
  增值税 = 销项－进项 (留抵 carried on), 附加 = 增值税×附加税率, 印花 = (销项金额＋进项金额)×印花税率, 所得税 = 本年累计利润×所得税率
  (本年累计－已算的), 应交税费 = 期初＋估算－实缴. Amounts are 含税 (内帐口径: 收入、成本都含税，税金另列).
- 预计税费 (her formula, per project): 产值/(1+13%)×13%×20%＋增值税×10%×50%＋产值/(1+13%)×0.06%×90%＋产值×0.03%×50%
  ＋产值/(1+13%)×10%×5% (the rates are parameters in 【公司设置】).
- 资产负债表 per company: 货币资金、应收票据及应收款项融资、应收账款、预付账款、其他应收款 (往来＋待查＋个人卡多付)、内部往来、
  内部转账未达、固定资产 / 短期借款、长期借款、应付票据、应付账款、预收账款、其他应付款、应交税费 / 实收资本、
  未分配利润 = 开账倒算＋开账以来净利润; last line check 0. 合计 = all companies (内部往来 cancels when both sides are in).
A097_SMALL=1 gives small capacities (quick development runs only, never for the books that are delivered)."""
import os

SMALL = os.environ.get('A097_SMALL') == '1'
CO = 'A097'
FUND_FILE = f'{CO}-1_资金台帐.xlsx'
CON_FILE = f'{CO}-2_工程合同.xlsx'
REPORT_FILE = f'{CO}-3_报表本.xlsx'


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


def L_(i):
    return _letters(1, i)[0]


def CIx(letter):
    n = 0
    for ch in letter:
        n = n * 26 + ord(ch) - 64
    return n


def cols_of(spec, start=1):
    """(key, header) list -> {key: column letter}, in order from column `start`"""
    return dict(zip([k for k, _ in spec], _letters(len(spec), start)))


R0 = 4                                     # list sheets: title 1, note 2, header 3, data from 4
JR0 = 5                                    # block sheets (账户设置、公司设置): header 4, data from 5
D0 = 8                                     # hidden calculation tables: header 7, data from 8

# capacities
N_CO = 16                                  # companies
N_ACC = cap(160, 40)                       # 资金账户
N_CAT = 80                                 # 收支类别
N_CC = 12                                  # 成本分类
N_PJ = cap(300, 40)                        # 项目
N_UN = cap(500, 120)                       # 往来单位
N_HT = cap(500, 60)                        # 合同
N_FJ = cap(20000, 900)                     # 资金台帐 rows
N_CZ = cap(3000, 150)                      # 产值确认
N_CB = cap(5000, 200)                      # 成本登记
N_TZ = cap(1000, 60)                       # 往来调整
N_QW = cap(500, 80)                        # 期初往来
N_QY = cap(100, 40)                        # 期初余额
N_XX = cap(3000, 120)                      # 销项发票
N_JX = cap(5000, 160)                      # 进项发票
BAL_B = 300                                # 资金台帐 余额: blocks of 300 rows; 清单 holds every account's balance at the end of each block
N_BLK = -(-N_FJ // BAL_B)                  # blocks of 资金台帐
CP_C0, CP_R0 = 26, 4                       # 清单: the block-end balances from column Z, row 4 (one row per account)
N_RET_DUMMY = 0

# ===================================================================== book 1: 资金台帐
FG, FS, FJ, FL = '台帐说明', '账户设置', '资金台帐', '清单'
FUND_ORDER = [FG, FS, FJ, FL]
FUND_SHEETS = list(FUND_ORDER)
FUND_HIDDEN = [FL]

# 账户设置: ① 账户 (B..), ② 收支类别 (to the right)
ACC_SPEC = [('name', '账户名称'), ('co', '所属公司'), ('type', '账户类型'), ('open', '开账日余额'), ('bank', '开户行／账号'),
            ('state', '状态'), ('note', '备注'), ('ci', '公司序'), ('tc', '类型码'), ('tip', '这一行的问题')]
ACCc = cols_of(ACC_SPEC, start=1)          # A..J
ACC_TYPES = ['银行存款', '现金', '其他货币资金', '个人卡', '票据', '保理']
ACC_CASH = {1, 2, 3, 4}                    # type codes counted as cash (现金流量表)
ACC0, ACC1 = JR0, JR0 + N_ACC - 1

CAT_SPEC = [('name', '收支类别（明细科目）'), ('type', '类型'), ('line', '利润表项目／成本分类／税种'), ('cf', '现金流量项目\n（空＝按类型）'),
            ('note', '说明'), ('tc', '类型码'), ('lc', '项目码'), ('cfc', '现金流量码'), ('tip', '这一行的问题')]
CATc = cols_of(CAT_SPEC, start=12)         # L..T
CAT0, CAT1 = JR0, JR0 + N_CAT - 1
CAT_TYPES = ['收工程款', '成本', '付供应商款', '利润表', '往来', '借款-短期', '借款-长期', '实收资本', '内部转账', '固定资产', '税费']
T_REC, T_COST, T_PAY, T_PL, T_WL, T_LOAN_S, T_LOAN_L, T_CAP, T_TRF, T_FA, T_TAX = range(1, 12)
PL_ITEMS = ['管理费用-职工薪酬', '管理费用-其他', '销售费用', '财务费用', '营业外收入', '营业外支出']
TAX_KINDS = ['增值税及附加', '企业所得税', '其他税费']
CF_ITEMS = ['销售商品、提供劳务收到的现金', '收到其他与经营活动有关的现金', '购买商品、接受劳务支付的现金',
            '支付给职工以及为职工支付的现金', '支付的各项税费', '支付其他与经营活动有关的现金', '处置固定资产收回的现金',
            '购建固定资产支付的现金', '吸收投资收到的现金', '取得借款收到的现金', '偿还债务支付的现金', '支付其他与筹资活动有关的现金',
            '集团内公司往来收到的现金', '集团内公司往来支付的现金', '待查（类别没选对）', '内部转账（自己账户之间）']
CF_PICK = CF_ITEMS[:14]                    # what a 收支类别 may name as its 现金流量项目
N_CF = len(CF_ITEMS)
COST_CLASSES = ['原材料', '辅料', '代加工', '劳务分包', '临时用工', '项目经理人工', '设计费', '运输费', '房租', '设备', '业务费', '其他杂费']
assert len(COST_CLASSES) == N_CC

# 资金台帐: visible A..N, helpers after a narrow gap (O)
FJ_SPEC = [('date', '日期'), ('party', '对方名称'), ('acc', '账户名称'), ('pj', '项目名称'), ('cat', '明细科目'), ('memo', '摘要'),
           ('inc', '收入'), ('exp', '支出'), ('bal', '余额\n（这个账户记到这一行）'), ('inv', '有无发票'), ('note', '备注'),
           ('app', '申请人'), ('co', '公司\n（按账户）'), ('tip', '这一行的问题')]
FJc = cols_of(FJ_SPEC, start=1)            # A..N
FJ_INPUT = ['date', 'party', 'acc', 'pj', 'cat', 'memo', 'inc', 'exp', 'inv', 'note', 'app']
FJH_SPEC = [('ai', '账户序'), ('ci', '公司序'), ('ki', '类别序'), ('ty', '类型'), ('pi', '项目序'), ('ui', '往来序'),
            ('hi', '合同序'), ('amt', '净额'), ('mo', '月序'), ('ok', '算'), ('ak', '余额账户'), ('ka', '账户键'), ('kc', '对方键'),
            ('kp', '项目成本键'), ('kf', '现金流量键'), ('kr', '收入键'), ('code', '问题码')]
FJh = cols_of(FJH_SPEC, start=16)          # P..AF
FJ0, FJ1 = R0, R0 + N_FJ - 1

# 清单 (hidden, book 1): mirrors of book 2 lists ([1]) + local drop-down lists
FL_MIR = [('co', '公司'), ('pj', '项目'), ('pjc', '项目公司序'), ('un', '往来单位'), ('uco', '往来对应公司序'),
          ('hk', '合同键'), ('hb', '合同口径'), ('hco', '合同公司序'), ('cc', '成本分类'), ('ov', '开账日'), ('cfg', '默认口径')]

# ===================================================================== book 2: 工程合同
CG, CS, UN, PJ, HT, CZ, CB, TZ, QW, QY, XX, JX, CLS, CT = ('合同说明', '公司设置', '往来单位', '项目档案', '合同台账', '产值确认',
                                                          '成本登记', '往来调整', '期初往来', '期初余额', '销项发票', '进项发票',
                                                          '合同列表', '提示文字')
CON_ORDER = [CG, CS, UN, PJ, HT, CZ, CB, TZ, QW, QY, XX, JX, CLS, CT]
CON_SHEETS = list(CON_ORDER)
CON_HIDDEN = [CLS, CT]

# 公司设置: ① settings B5.., ② companies, ③ 成本分类
SET_ROWS = [('open', '开账日期', '2026-01-01'), ('basis', '收入确认口径（默认）', '产值'), ('taxmode', '税金口径', '实缴'),
            ('title', '帐套名称', ''), ('vr', '预计税费：增值部分比例', 0.2), ('vt', '预计税费：增值税率', 0.13),
            ('fj', '预计税费：附加税率', 0.1), ('fjh', '预计税费：附加减征比例', 0.5), ('sl', '预计税费：水利基金率', 0.0006),
            ('slh', '预计税费：水利基金计征比例', 0.9), ('yh', '预计税费：印花税率', 0.0003), ('yhh', '预计税费：印花减征比例', 0.5),
            ('lr', '预计税费：估算利润率', 0.1), ('sd', '预计税费：所得税率', 0.05)]
SET0 = JR0
SETr = {k: SET0 + i for i, (k, _l, _v) in enumerate(SET_ROWS)}
SET_V = 'B'                                # value column of ① (A = label, C = 说明)
BASES = ['产值', '开票', '收款']
TAXMODES = ['实缴', '估算']
CO_SPEC = [('short', '公司简称'), ('full', '公司全称（发票上的名称）'), ('payer', '纳税人类型'), ('rate', '合同默认税率'),
           ('fj', '附加税率'), ('yh', '印花税率'), ('yhh', '印花减征比例'), ('sd', '所得税率'), ('note', '备注'), ('tip', '这一行的问题')]
COc = cols_of(CO_SPEC, start=5)            # E..N
CO0, CO1 = JR0, JR0 + N_CO - 1
CC_SPEC = [('name', '成本分类'), ('note', '说明')]
CCc = cols_of(CC_SPEC, start=16)           # P..Q
CC0, CC1 = JR0, JR0 + N_CC - 1

UN_SPEC = [('name', '往来单位名称'), ('full', '开票名称（全称；空＝跟名称一样）'), ('type', '类型'), ('own', '对应公司\n（是我们自己的公司才选）'),
           ('dpj', '默认项目'), ('note', '备注'), ('oi', '对应公司序'), ('first', '首个'), ('tip', '这一行的问题')]
UNc = cols_of(UN_SPEC)
UN_TYPES = ['客户', '供应商', '劳务分包', '个人', '关联公司', '银行', '税务', '其他']
UN0, UN1 = R0, R0 + N_UN - 1

PJ_SPEC = [('name', '项目名称'), ('co', '所属公司'), ('mgr', '负责人'), ('addr', '项目地址'), ('start', '开工日期'),
           ('done', '竣工日期'), ('state', '状态'), ('note', '备注'), ('ci', '公司序'), ('nh', '合同数'),
           ('first', '首个'), ('tip', '这一行的问题')]
PJc = cols_of(PJ_SPEC)
PJ_STATES = ['在建', '已竣工', '已结算', '质保中', '已关闭']
PJ0, PJ1 = R0, R0 + N_PJ - 1

HT_SPEC = [('no', '合同编号'), ('pj', '项目名称'), ('party', '合同方（客户）'), ('co', '签约公司\n（淡绿＝项目的公司）'),
           ('kind', '合同类型'), ('sign', '签订日期'), ('amt', '合同金额\n（含税）'), ('rate', '税率\n（淡绿＝公司的）'),
           ('basis', '收入口径\n（淡绿＝默认）'), ('settle', '结算金额'), ('sdate', '结算日期'), ('qr', '质保金比例'),
           ('qamt', '质保金额\n（淡绿＝结算或合同×比例）'), ('qdue', '质保到期日'), ('terms', '付款条件'),
           ('ov', '开账前\n累计产值'), ('oi', '开账前\n累计开票'), ('orc', '开账前\n累计收款'), ('oc', '开账前\n累计成本'),
           ('state', '状态'), ('note', '备注'),
           ('pi', '项目序'), ('ui', '往来序'), ('ci', '公司序'), ('ok', '有效'), ('key', '合同键'), ('pk', '项目单位键'),
           ('pv', '有效项目序'), ('cu', '公司单位键'), ('fb', '兜底键'), ('bc', '口径码'), ('code', '问题码'),
           ('tip', '这一行的问题')]
HTc = cols_of(HT_SPEC)
HT_KINDS = ['材料', '安装', '材料加安装', '深化设计', '劳务', '其他']
HT_STATES = ['执行中', '已完工', '已结算', '质保中', '已关闭']
HT0, HT1 = R0, R0 + N_HT - 1
HT_INPUT = ['no', 'pj', 'party', 'co', 'kind', 'sign', 'amt', 'rate', 'basis', 'settle', 'sdate', 'qr', 'qamt', 'qdue', 'terms',
            'ov', 'oi', 'orc', 'oc', 'state', 'note']

CZ_SPEC = [('date', '日期（产值所属月份的月末）'), ('pj', '项目名称'), ('party', '合同方\n（空＝项目只有一个合同）'),
           ('no', '合同编号\n（空＝按项目、合同方）'), ('amt', '本期产值\n（含税）'), ('note', '备注'),
           ('pi', '项目序'), ('ui', '往来序'), ('hi', '合同序'), ('mo', '月序'), ('ci', '公司序'), ('ok', '算'), ('kv', '合同产值键'),
           ('rk', '收入键'), ('code', '问题码'), ('tip', '这一行的问题')]
CZc = cols_of(CZ_SPEC)
CZ0, CZ1 = R0, R0 + N_CZ - 1

CB_SPEC = [('date', '日期'), ('pj', '项目名称\n（空＝公司共同成本）'), ('party', '供应商／分包'), ('co', '公司\n（淡绿＝项目的公司）'),
           ('cc', '成本分类'), ('amt', '金额（含税）'), ('inv', '有无发票'), ('memo', '摘要'),
           ('ci', '公司序'), ('pi', '项目序'), ('ui', '往来序'), ('cci', '成本分类序'), ('mo', '月序'), ('ok', '算'),
           ('kp', '项目成本键'), ('kd', '借方键'), ('kcr', '贷方键'), ('code', '问题码'), ('tip', '这一行的问题')]
CBc = cols_of(CB_SPEC)
CB0, CB1 = R0, R0 + N_CB - 1

TZ_SPEC = [('date', '日期'), ('kind', '调整类型'), ('pj', '项目名称'), ('party', '合同方\n（空＝项目只有一个合同）'),
           ('no', '合同编号\n（空＝按项目、合同方）'), ('unit', '往来单位'),
           ('co', '公司\n（淡绿：合同或项目的公司）'), ('to', '计入\n（成本分类或利润表项目）'), ('amt', '金额'), ('memo', '摘要'),
           ('ki', '类型码'), ('ci', '公司序'), ('hi', '合同序'), ('pi', '项目序'), ('ui', '往来序'), ('ti', '计入码'), ('mo', '月序'),
           ('ok', '算'), ('kd', '借方键'), ('kcr', '贷方键'), ('kp', '项目成本键'), ('rk', '收入键'), ('code', '问题码'),
           ('tip', '这一行的问题')]
TZc = cols_of(TZ_SPEC)
TZ_KINDS = ['代付劳务', '其他方式收款', '往来转费用', '往来转收入', '抵账']
TZ0, TZ1 = R0, R0 + N_TZ - 1

QW_SPEC = [('co', '公司'), ('unit', '往来单位'), ('ap', '期初应付账款\n（正＝我们欠他，负＝预付）'),
           ('ow', '期初其他往来\n（正＝他欠我们，负＝我们欠他）'), ('note', '备注'), ('ci', '公司序'), ('ui', '往来序'), ('ok', '算'),
           ('tip', '这一行的问题')]
QWc = cols_of(QW_SPEC)
QW0, QW1 = R0, R0 + N_QW - 1

QY_ITEMS = ['固定资产', '短期借款', '长期借款', '应交税费', '实收资本', '其他资产', '其他负债']
QY_SPEC = [('co', '公司'), ('item', '项目'), ('amt', '金额'), ('note', '备注'), ('ci', '公司序'), ('ii', '项目码'), ('ok', '算'),
           ('tip', '这一行的问题')]
QYc = cols_of(QY_SPEC)
QY0, QY1 = R0, R0 + N_QY - 1

# 销项发票、进项发票: 电子税务局导出的整张表从 A4 开始贴（A..AA），自动栏从 AC 起（AB 是窄的空栏）
FP_LAST = 'AA'
FP_SPEC = [('pick', '对应单位\n（手选；空＝自动）'), ('copick', '我方公司\n（手选；空＝按名称）'), ('pjpick', '项目\n（手选；空＝自动）'),
           ('party', '对应单位'), ('co', '我方公司'), ('pj', '项目'), ('date_u', '开票日期'), ('amt', '金额'), ('tax', '税额'),
           ('total', '价税合计'), ('use', '计入'), ('tip', '问题提示'),
           ('is_hdr', '是表头'), ('p_date', '位·开票日期'), ('p_no', '位·数电发票号码'), ('p_code', '位·发票代码'),
           ('p_no2', '位·发票号码'), ('p_buy', '位·购方名称'), ('p_sell', '位·销方名称'), ('p_amt', '位·金额'), ('p_tax', '位·税额'),
           ('p_total', '位·价税合计'), ('p_status', '位·发票状态'), ('p_kind', '位·发票票种'), ('p_goods', '位·货物名称'),
           ('no', '发票号码(用)'), ('other', '对方名称'), ('ours', '我方名称'), ('status', '发票状态'), ('kind', '票种'),
           ('goods', '货物名称'), ('fmt', '格式'), ('data', '是数据'), ('dkey', '查重键'),
           ('ui', '单位序'), ('ci', '公司序'), ('pi', '项目序'), ('hi', '合同序'), ('mo', '月序'), ('ded', '可抵扣'),
           ('kt', '税费键'), ('kh', '合同开票键'), ('kpj', '项目发票键'), ('rk', '收入键'), ('err', '错')]
FPc = cols_of(FP_SPEC, start=29)          # AC ..
FP_HIDDEN = [k for k, _ in FP_SPEC[FP_SPEC.index(('is_hdr', '是表头')):]]
FP_DEFAULT = {'date': 9, 'no': 4, 'code': 2, 'no2': 3, 'buy': 8, 'sell': 6, 'amt': 10, 'tax': 11, 'total': 12, 'status': 15, 'kind': 14,
              'goods': 0}
FP_NAMES = {'date': ['开票日期'], 'no': ['数电发票号码', '数电票号码', '全电发票号码'], 'code': ['发票代码'], 'no2': ['发票号码'],
            'buy': ['购方名称', '购买方名称', '购货方名称', '受票方名称'], 'sell': ['销方名称', '销售方名称', '销货方名称', '开票方名称'],
            'amt': ['金额', '合计金额', '不含税金额'], 'tax': ['税额', '合计税额'], 'total': ['价税合计', '价税合计（元）', '价税合计(元)'],
            'status': ['发票状态'], 'kind': ['发票票种', '票种', '发票类型'],
            'goods': ['货物或应税劳务名称', '货物或应税劳务、服务名称', '项目名称', '商品名称']}
XX0, XX1 = R0, R0 + N_XX - 1
JX0, JX1 = R0, R0 + N_JX - 1

# ===================================================================== book 3: 报表本
HOME, PL, BS, CFS, COS, GCL, XMM, ARP, APP, WLR, ZJH, TAXC, TAXA, FPH, RG = (
    '首页', '利润表', '资产负债表', '现金流量表', '公司汇总', '工程利润', '项目明细', '应收账款', '应付账款', '往来余额', '资金汇总',
    '税费计算', '税负分析', '发票汇总', '使用说明')
MF, MS, MC, LB, YD, HD, WD, ZD, XD, SD, BD = ('资金镜像', '对方流水', '合同镜像', '列表', '月度底稿', '合同底稿', '往来底稿',
                                              '账户底稿', '项目底稿', '税费底稿', '资产负债底稿')
REPORT_ORDER = [HOME, PL, BS, CFS, COS, GCL, XMM, ARP, APP, WLR, ZJH, TAXC, TAXA, FPH, RG, MF, MS, MC, LB, YD, HD, WD, ZD, XD, SD, BD]
REPORT_HIDDEN = [MF, MS, MC, LB, YD, HD, WD, ZD, XD, SD, BD]
REPORT_SHEETS = list(REPORT_ORDER)
for _a, _b in ((FUND_SHEETS, CON_SHEETS), (FUND_SHEETS, REPORT_SHEETS), (CON_SHEETS, REPORT_SHEETS)):
    assert not set(_a) & set(_b), set(_a) & set(_b)

# key arithmetic (all keys are whole numbers well below 2^53; LibreOffice compares with a relative error 2^-48)
KM = 1000                                  # month slot: key = something*1000 + 月序
K_KIND = 100000                            # 对方键 = (kind*100000 + 公司序*1000 + entity)*1000 + 月序
KIND_PL, KIND_AR, KIND_WL, KIND_AP, KIND_BS, KIND_TAX = 1, 2, 3, 4, 5, 6
BS_LOAN_S, BS_LOAN_L, BS_CAP, BS_FA, BS_TRF, BS_DQ, BS_DQ_WL, BS_DQ_AP, BS_DQ_AR = range(1, 10)
PL_COST0 = 0                               # 利润表 entity: 成本分类 1..12, then PL_ITEMS as 21..26
PL_ITEM0 = 20
MAXMO = 240                                # 月序 up to 20 years

assert (9 * K_KIND + N_CO * 1000 + 999) * KM + MAXMO < 2 ** 48

TAXM = 60                                  # 税费底稿: months from 开账 (5 years)
BS_TAXP, BS_OA, BS_OL = 10, 11, 12         # 期初余额: 应交税费, 其他资产, 其他负债 (entities of kind 5)
QY_ENT = {'固定资产': (BS_FA, 1), '短期借款': (BS_LOAN_S, -1), '长期借款': (BS_LOAN_L, -1), '应交税费': (BS_TAXP, -1),
          '实收资本': (BS_CAP, -1), '其他资产': (BS_OA, 1), '其他负债': (BS_OL, -1)}
