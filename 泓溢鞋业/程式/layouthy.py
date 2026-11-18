"""泓溢鞋业 (惠州市泓溢鞋业有限公司：女鞋出口，向国内工厂采购、报关出口给国外客户，美元收汇，出口退税企业) — sheet names, capacities
and column letters of the entry book (录入本).
Every list sheet: title row 1, note row 2, header row 3, data from row 4 (R0). Columns are (key, header) lists; the letters are
given out in order, the hidden helper columns come after the visible ones.
HY_SMALL=1 in the environment gives small capacities (quick development runs only, never for the books that are delivered)."""
import os

SMALL = os.environ.get('HY_SMALL') == '1'

CO = '泓溢鞋业'
ENTRY_FILE = f'{CO}-1_录入本.xlsx'
REPORT_FILE = f'{CO}-2_报表本.xlsx'

GD = '使用说明'
JC = '基础资料'
WL = '往来单位'
CK = '出口明细'
ZJ = '资金台帐'
FP = '按合同分配'
KK = '扣款登记'
FPJ = '发票登记'
DD = '代垫运费'
YG = '员工'
GZ = '工资表'
SG = '手工凭证'
HL = '月度汇率'
KM = '科目表'
QC = '期初余额'
MSG = '提示文字'
ENTRY_SHEETS = [GD, JC, WL, CK, ZJ, FP, KK, FPJ, DD, YG, GZ, SG, HL, KM, QC, MSG]

R0 = 4
CURS = ['人民币', '美元']                       # 币种码 1, 2
ACC_TYPES = ['公户', '私户', '现金']               # 账户类型码 1, 2, 3
ACC_TYPE_KEY = {'公户': 'bank', '私户': 'private', '现金': 'cash'}
PARTY_KINDS = ['客户', '工厂', '货代', '房东', '员工', '个人', '其他']   # 往来单位类型码 1..7
PK = {n: i + 1 for i, n in enumerate(PARTY_KINDS)}

# 收支类别的类型 (资金台帐一行怎么记)
CAT_TYPES = ['收货款', '付货款', '运杂费', '费用', '收入', '税费', '发工资', '社保个税', '借款', '往来', '收回代垫运费',
             '收回供应商退款', '收出口退税', '退税差额', '内部转账', '股东']
CT = {n: i + 1 for i, n in enumerate(CAT_TYPES)}
CT_SUBJ = [CT[n] for n in ('运杂费', '费用', '收入', '税费', '社保个税', '借款', '往来', '股东')]   # 科目 comes from the category row
CT_PARTY = [CT[n] for n in ('收货款', '付货款', '借款', '往来', '收回代垫运费', '收回供应商退款')]       # 往来单位 must be filled
CT_EXP = [CT['运杂费'], CT['费用'], CT['税费']]       # recognised in the 归属月份 (预付／预提 when paid in another month)

# 扣款登记的类型
KK_TYPES = ['质量扣款', '返工扣款', '延期扣款', '退货', '折扣', '补柜费用', '其他扣款', '客户机票等费用', '多开票差额']
KK_FEE = KK_TYPES.index('客户机票等费用') + 1      # 客户扣的这一类记销售费用—客户费用，别的冲减主营业务收入
KK_XINV = KK_TYPES.index('多开票差额') + 1         # 供应商按报关（开票）数量开票、公账多付，差额退回私账：空着的处理方式＝退私账
KK_MODES = ['抵货款', '退私账', '现金退回']           # 处理方式码 1..3 (空＝抵货款；多开票差额空着＝退私账)
# 抵货款＝扣款后开票（发票、预计退税按扣款后的金额）；退私账、现金退回＝按原价开票、公账付全额，钱另外退回（退税不变）
ALLOC_BASIS = ['货值', '数量', '平均']               # 分摊依据码 1..3
REBATE_MODES = ['估算', '实收']                      # 出口退税确认方式 1..2
REBATE_TO = ['其他收益', '营业外收入']               # 退税记入 1..2

# 报表项目: (名称, 类 1 资产 2 负债 3 权益 4 收入 5 费用, 余额方向)
ITEMS = [('货币资金', 1, '借'), ('应收账款', 1, '借'), ('预付账款', 1, '借'), ('其他应收款', 1, '借'), ('存货', 1, '借'),
         ('固定资产原价', 1, '借'), ('累计折旧', 1, '贷'), ('其他非流动资产', 1, '借'),
         ('短期借款', 2, '贷'), ('应付账款', 2, '贷'), ('预收账款', 2, '贷'), ('应付职工薪酬', 2, '贷'), ('应交税费', 2, '贷'),
         ('其他应付款', 2, '贷'), ('长期借款', 2, '贷'),
         ('实收资本', 3, '贷'), ('资本公积', 3, '贷'), ('盈余公积', 3, '贷'), ('未分配利润', 3, '贷'),
         ('营业收入', 4, '贷'), ('其他收益', 4, '贷'), ('营业外收入', 4, '贷'),
         ('营业成本', 5, '借'), ('税金及附加', 5, '借'), ('销售费用', 5, '借'), ('管理费用', 5, '借'), ('财务费用', 5, '借'),
         ('营业外支出', 5, '借'), ('所得税费用', 5, '借')]
ITEM_I = {n: i + 1 for i, (n, _c, _d) in enumerate(ITEMS)}
# 科目用途码 (科目表 hidden column): 0 自动记的（不能在资金台帐、手工凭证选）, 1 资金账户的科目, 2 应收账款, 3 应付账款,
# 4 内部转账, 5 一般科目, 6 待查（自动）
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
# A:B 设置 (rows 5..);  D:L 资金账户 (header row 4, rows 5..24);  N:R 收支类别 (header row 4, rows 5..64);  hidden helpers from Y
SET_KEYS = ['name', 'open', 'asof', 'prefix', 'cdays', 'sdays', 'vat', 'trate', 'rmode', 'rto', 'basis', 'cus', 'rule1', 'rule2',
            'grace']
SET = {k: 5 + i for i, k in enumerate(SET_KEYS)}
SET_LABELS = {
    'name': '公司名称（报表抬头）',
    'open': '开账日期（从这一天开始用这套帐）',
    'asof': '截止日期（空＝今天；往来单位、员工右边的当前数算到这一天）',
    'prefix': '合同号前缀（出口合同号、内销合同号的开头）',
    'cdays': '出口合同签订日期＝装柜日期往前几天',
    'sdays': '内销合同签订日期＝出口合同签订日期往后几天',
    'vat': '增值税率（供应商专票；算预计退税用）',
    'trate': '默认退税率（出口明细的退税率空着用这个）',
    'rmode': '出口退税确认方式（估算＝报关入账就记应收退税；实收＝收到才记）',
    'rto': '出口退税记入（其他收益／营业外收入）',
    'basis': '月结运杂费分摊依据（货值＝实际金额美元；数量；平均）',
    'cus': '默认客户（出口明细的客户空着用这个；空＝往来单位第一个客户）',
    'rule1': '付款规则：每月 1～15 日装柜的货',
    'rule2': '付款规则：每月 16 日～月底装柜的货',
    'grace': '付款跟踪「待付」：到期日在几天以内',
}
SET_DEFAULTS = {'prefix': 'HY', 'cdays': 85, 'sdays': 5, 'vat': 0.13, 'trate': 0.13, 'rmode': '估算', 'rto': '其他收益',
                'basis': '货值', 'rule1': '次月月底付款（先收到发票）', 'rule2': '次次月 15 日付款（先收到发票）', 'grace': 15}
HC = 'Z'                                     # hidden helper values (named), labels in Y
HELPERS = ['开账日', '截止', '前缀', '合同提前', '内销晚', '增值税率', '默认退税率', '退税估算', '退税记入', '分摊依据', '默认客户',
           '开账年月', '最后日期', '最后年月', '开账汇率', '待付天数']
HROW = {n: 5 + i for i, n in enumerate(HELPERS)}
N_ACC = 6 if SMALL else 20
ACC0, ACC1 = 5, 5 + N_ACC - 1
ACCc = dict(name='D', cur='E', type='F', open='G', orate='H', no='I', note='J', bal='K', tip='L',
            cur_i='AB', type_i='AC', s='AD', orate_u='AE', open_c='AF', first='AG', err='AH')
ACC_HIDDEN = ['cur_i', 'type_i', 's', 'orate_u', 'open_c', 'first', 'err']
N_CAT = 40 if SMALL else 60
CAT0, CAT1 = 5, 5 + N_CAT - 1
CATc = dict(name='N', type='O', subj='P', note='Q', tip='R',
            type_i='AJ', s='AK', use='AL', first='AM', err='AN', fr='AO')
CAT_HIDDEN = ['type_i', 's', 'use', 'first', 'err', 'fr']

# ---------------------------------------------------------------- 科目表 (rows 4..103)
N_KM = 100
KM0, KM1 = 4, 4 + N_KM - 1
KMc = dict(code='A', gl='B', det='C', item='D', frt='E', note='F', full='G', tip='H',
           seq='I', ok='J', glc='K', skey='L', item_i='M', cls='N', exp='O', first='P', fr='Q', use='R', dirn='S',
           f1='T', c1='U', l1='V', f2='W', c2='X', l2='Y', aux='Z', it_name='AB', it_cls='AC', it_dir='AD')
KM_HIDDEN = ['seq', 'ok', 'glc', 'skey', 'item_i', 'cls', 'exp', 'first', 'fr', 'use', 'dirn', 'f1', 'c1', 'l1', 'f2', 'c2', 'l2',
             'aux', 'it_name', 'it_cls', 'it_dir']

# ---------------------------------------------------------------- 月度汇率 (60 months from the 开账 month)
HL0, N_HL = 4, 60
HL1 = HL0 + N_HL - 1
HLc = dict(month='A', rate='B', eom='C', rate_u='D', eom_u='E', note='F', tip='G', ym='H')

# ---------------------------------------------------------------- 往来单位
N_WL = 30 if SMALL else 300
WL1 = R0 + N_WL - 1
WL_SPEC = [('name', '名称（简称）★'), ('kind', '类型★\n（客户、工厂、货代…）'), ('full', '全称／开票名称'), ('cat', '默认收支类别\n（资金台帐自动带）'),
           ('frt', '运费方式'), ('cbm', '每方代垫运费\n单价（元）'), ('open_ap', '期初应付\n（人民币；负数＝预付）'),
           ('open_ni', '期初未开票\n（人民币）'), ('open_adv', '期初代垫运费\n（人民币，他欠我们）'),
           ('open_ar', '期初应收\n（美元；负数＝预收）'), ('open_rate', '期初汇率\n（空＝开账月）'), ('note', '备注'),
           ('ap', '当前应付\n（人民币，到截止日）'), ('adv', '代垫运费结欠\n（到截止日）'), ('tip', '问题提示'),
           ('kind_i', '类型码'), ('first', '首个'), ('cat_i', '默认类别序'), ('rate_u', '期初汇率(用)'), ('open_arc', '期初应收人民币'),
           ('lc', '客户累计'), ('lcn', '客户清单'), ('ls', '工厂累计'), ('lsn', '工厂清单'), ('err', '错')]
WLc = cols_of(WL_SPEC)
WL_INPUT = ['name', 'kind', 'full', 'cat', 'frt', 'cbm', 'open_ap', 'open_ni', 'open_adv', 'open_ar', 'open_rate', 'note']
WL_HIDDEN = hidden_after(WL_SPEC, 'kind_i')

# ---------------------------------------------------------------- 出口明细（一行一个货号；一张报关单几行，报关单级的格只在第一行填）
N_CK = 120 if SMALL else 3000
CK1 = R0 + N_CK - 1
CK_SPEC = [('load', '装柜日期\n（报关单第一行填）'), ('dno', '报关单号\n（第一行填）'), ('cdate', '出口合同\n签订日期'), ('cno', '出口合同\n协议号'),
           ('sdate', '供应商\n签订日期'), ('sno', '供应商\n合同号'), ('ord', '供应商订单号'), ('item', '货号'), ('prod', '产品名称'),
           ('spec', '规格型号'), ('qty', '数量（双）'), ('price', '单价\n（美元）'), ('amt', '金额\n（美元）'), ('note', '备注'),
           ('sup', '供应商★'), ('cus', '客户'), ('post', '入账日期\n（淡绿＝装柜日期）'), ('rate', '汇率\n（淡绿＝当月）'),
           ('box', '柜号'), ('aqty', '实际数量\n（空＝报关数量）'), ('aprice', '实际单价\n（空＝报关单价）'),
           ('aamt', '实际金额\n（美元）'), ('acny', '实际金额\n（人民币）'), ('iqty', '开票数量\n（空＝实际数量）'),
           ('bprice', '采购单价\n（人民币含税）'), ('bamt', '采购金额\n（人民币，开票）'),
           ('trate', '退税率'),
           ('batch', '付款批次\n（淡绿＝按装柜日期）'), ('due', '付款到期日'), ('rebate', '预计退税\n（人民币）'), ('vno', '凭证号'), ('tip', '问题提示'),
           # hidden
           ('ok', '有效'), ('e_dno', '报关单号(用)'), ('e_load', '装柜日(用)'), ('dline', '报关单首行'), ('did', '报关单行'),
           ('dseq', '报关单序'), ('yy', '装柜年'), ('dkey1', '首行合同键'), ('dok', '报关单有效'), ('dp', '报关单记账'),
           ('sup_i', '供应商序'), ('cus_i', '客户序'), ('gs', '供应商组首'), ('cg', '内销合同首'), ('gn', '组序'), ('gid', '组号'),
           ('gnz', '组有采购'), ('gr', '组排'), ('gkey', '组键'), ('cgv', '内销合同有效'), ('gseq', '内销合同序'), ('skey1', '内销合同键'),
           ('sdate_u', '内销日(用)'), ('post_u', '入账日(用)'), ('ym', '入账年月'), ('pst', '记账'), ('rate_u', '汇率(用)'),
           ('mrate', '当月汇率'), ('e_box', '柜号键'), ('boxid', '柜号序'), ('aqty_u', '实际数量(用)'), ('aamt_u', '实际金额(用)'),
           ('bamt_u', '采购(用)'), ('reb_u', '退税(用)'), ('trate_u', '退税率(用)'), ('diff', '报关差异'), ('bcode', '批次码'),
           ('bkey', '批次键'), ('bfirst', '批次首'), ('bseq', '批次序'), ('due_u', '到期日(用)'), ('adv', '代垫运费收回'),
           ('dqty', '本单数量'), ('dusd', '本单美元'), ('dcost', '本单采购'), ('dreb', '本单退税'), ('drev', '本单收入'),
           ('dw', '分摊权重'), ('ngrp', '内销合同数'), ('gcost', '组采购'),
           ('iqty_u', '开票数量(用)'), ('xinv', '多开票差额'), ('xsum', '本单这家多开票'), ('xrec', '本单这家已登记多开票'),
           ('v1', '应收'), ('v2', '收入'), ('v3', '成本'), ('v4', '应收退税'), ('v5', '退税收入'), ('v6', '应付'),
           ('r1', '排1'), ('r2', '排2'), ('r3', '排3'), ('r4', '排4'), ('nl', '分录行数'),
           ('vn', '凭证序'), ('vkey', '凭证键'), ('lno', '单内行号'),
           ('h_cdate', '接着用：合同日'), ('h_cno', '接着用：合同号'), ('h_sdate', '接着用：内销日'), ('h_sno', '接着用：内销号'),
           ('h_sup', '接着用：供应商'), ('h_cus', '接着用：客户'), ('h_post', '接着用：入账日'), ('h_rate', '接着用：汇率'), ('err', '错')]
CKc = cols_of(CK_SPEC)
CK_INPUT = ['load', 'dno', 'ord', 'item', 'prod', 'spec', 'qty', 'price', 'note', 'box', 'aqty', 'aprice', 'iqty', 'bprice']
CK_CALC = ['cdate', 'cno', 'sdate', 'sno', 'amt', 'sup', 'cus', 'post', 'rate', 'aamt', 'bamt', 'trate', 'batch']
CK_HIDDEN = hidden_after(CK_SPEC, 'ok')
CK_V = ['v1', 'v2', 'v3', 'v4', 'v5', 'v6']

# ---------------------------------------------------------------- 资金台帐（所有账户混合登记，一笔一行＝一张记账凭证）
N_ZJ = 160 if SMALL else 4000
ZJ1 = R0 + N_ZJ - 1
ZJ_SPEC = [('date', '日期★'), ('acct', '账户\n（空＝第一个）'), ('memo', '摘要'), ('inc', '收入\n（原币）'), ('out', '支出\n（原币）'),
           ('fee', '手续费\n（收款时扣的）'), ('bal', '余额（原币）\n（这个账户记到这一行）'), ('rate', '汇率\n（美元；淡绿＝当月）'),
           ('cat', '收支类别\n（淡绿＝自动，可改）'), ('party', '往来单位'), ('cno', '出口合同号'), ('ref', '单号\n（按合同分配用）'),
           ('batch', '付款批次\n（例：2026-05上）'), ('box', '柜号'), ('load', '装柜日期'), ('bm', '所属月份\n（月结账单）'),
           ('am', '归属月份\n（淡绿，费用算在这个月）'), ('peer', '对方账户\n（内部转账、结汇）'), ('xamt', '对方金额\n（结汇：收到的人民币）'),
           ('note', '备注'),
           ('cny', '折人民币'), ('vno', '凭证号'), ('tip', '问题提示'),
           # hidden
           ('ok', '有效'), ('date_u', '日期(用)'), ('ym', '年月'), ('acct_i', '账户序'), ('cur_i', '币种码'), ('atype', '账户类型'),
           ('s1', '账户科目'), ('party_i', '单位序'), ('pkind', '单位类型'), ('cat_i', '类别序'), ('ctype', '类别类型'), ('csub', '类别科目'),
           ('peer_i', '对方账户序'), ('curb', '对方币种'), ('mrate', '当月汇率'), ('rate_u', '汇率(用)'), ('rateb', '对方汇率'),
           ('xb', '对方原币'), ('net', '净额原币'), ('gross', '含手续费'), ('did', '合同行'), ('dcus', '合同客户'), ('kind', '记法'),
           ('am_u', '归属日'), ('aym', '归属年月'), ('acr', '预提预付'),
           ('s2', '对方科目'), ('a2', '对方辅助'), ('v1', '账户分录'), ('v2', '对方分录'), ('v3', '手续费'), ('v4', '汇兑'),
           ('oa', '本账户原币'), ('ob', '对方账户原币'), ('as1', '计提科目'), ('a1v', '计提费用'), ('a2v', '计提对方'), ('as2', '计提对方科目'),
           ('amtc', '对方金额(正)'), ('alloc', '已分配'), ('rem', '未分配'), ('rusd', '收汇美元'), ('rspec', '指定合同收汇'),
           ('frt', '运杂费未分配'), ('fmode', '分摊方式'), ('boxid', '柜号序'), ('load_u', '装柜日(用)'), ('fym', '分摊月'),
           ('fbase', '分摊基数'), ('frate', '分摊率'), ('bcode', '批次码'), ('bkey', '批次键'), ('pay', '付货款'), ('ref_k', '单号键'),
           ('ref1', '单号首个'), ('r1', '排1'), ('r2', '排2'), ('r3', '排3'), ('nl', '分录行数'), ('vn', '凭证序'), ('vkey', '凭证键'),
           ('avn', '计提凭证序'), ('avkey', '计提凭证键'), ('err', '错')]
ZJc = cols_of(ZJ_SPEC)
ZJ_INPUT = ['date', 'acct', 'memo', 'inc', 'out', 'fee', 'party', 'cno', 'ref', 'batch', 'box', 'load', 'bm', 'peer', 'xamt', 'note']
ZJ_CALC = ['rate', 'cat', 'am']
ZJ_HIDDEN = hidden_after(ZJ_SPEC, 'ok')
# kind (记法): 1 内部转账, 2 一般（对方科目 s2）, 9 待查

# ---------------------------------------------------------------- 按合同分配（一笔钱分到几张报关单）
N_FP = 60 if SMALL else 1500
FP1 = R0 + N_FP - 1
FP_SPEC = [('ref', '单号★\n（资金台帐那一行的单号）'), ('cno', '出口合同号★'), ('amt', '金额★\n（那一行的币种）'), ('note', '备注'),
           ('date', '日期'), ('acct', '账户'), ('cat', '收支类别'), ('party', '往来单位'), ('tip', '问题提示'),
           ('zrow', '资金行'), ('ok', '有效'), ('did', '合同行'), ('ctype', '类别类型'), ('date_u', '日期(用)'), ('amt_u', '金额(用)'),
           ('usd', '收汇美元'), ('cny', '运杂费人民币'), ('cus', '客户序'), ('err', '错')]
FPc = cols_of(FP_SPEC)
FP_INPUT = ['ref', 'cno', 'amt', 'note']
FP_HIDDEN = hidden_after(FP_SPEC, 'zrow')

# ---------------------------------------------------------------- 扣款登记（客户扣我们、我们扣供应商）
N_KK = 40 if SMALL else 500
KK1 = R0 + N_KK - 1
KK_SPEC = [('date', '日期★'), ('type', '类型★'), ('cno', '出口合同号'), ('cus', '客户\n（淡绿＝合同的）'), ('cusd', '客户扣款\n（美元）'),
           ('rate', '汇率\n（淡绿＝当月）'), ('sup', '供应商'), ('scny', '供应商扣款、多开票\n（人民币）'), ('mode', '处理方式\n（空＝抵货款）'),
           ('note', '备注'),
           ('batch', '付款批次'), ('vno', '凭证号'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('ym', '年月'), ('type_i', '类型码'), ('did', '合同行'), ('cus_i', '客户序'),
           ('sup_i', '供应商序'), ('mode_i', '处理方式码'), ('rate_u', '汇率(用)'), ('cusd_u', '客户美元'), ('scny_u', '供应商人民币'),
           ('s1', '客户方科目'), ('s3', '供应商方科目'), ('v1', '客户方'), ('v2', '应收'), ('v3', '供应商方'), ('v4', '成本'),
           ('bkey', '批次键'), ('rr', '冲减退税'), ('v5', '退税收入'), ('v6', '应收退税'),
           ('r1', '排1'), ('r2', '排2'), ('r3', '排3'), ('r4', '排4'), ('r5', '排5'), ('nl', '分录行数'), ('vn', '凭证序'), ('vkey', '凭证键'),
           ('err', '错')]
KKc = cols_of(KK_SPEC)
KK_INPUT = ['date', 'type', 'cno', 'cusd', 'sup', 'scny', 'mode', 'note']
KK_CALC = ['cus', 'rate']
KK_HIDDEN = hidden_after(KK_SPEC, 'ok')

# ---------------------------------------------------------------- 发票登记（供应商开来的发票）
N_FJ = 60 if SMALL else 2000
FJ1 = R0 + N_FJ - 1
FJ_SPEC = [('date', '收票日期★'), ('sup', '供应商★'), ('batch', '付款批次\n（空＝按先后）'), ('sno', '内销合同号'), ('ino', '发票号'),
           ('amt', '金额★\n（价税合计）'), ('note', '备注'),
           ('to', '归到批次'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('sup_i', '供应商序'), ('bcode', '批次码'), ('gb', '合同的批次'), ('bkey', '批次键'),
           ('amt_u', '金额(用)'), ('date_e', '排序日'), ('err', '错')]
FJc = cols_of(FJ_SPEC)
FJ_INPUT = ['date', 'sup', 'batch', 'sno', 'ino', 'amt', 'note']
FJ_HIDDEN = hidden_after(FJ_SPEC, 'ok')

# ---------------------------------------------------------------- 代垫运费（替供应商垫的柜运费，向供应商收回，一般私账收）
N_DD = 40 if SMALL else 1000
DD1 = R0 + N_DD - 1
DD_SPEC = [('date', '出货日期★'), ('sup', '供应商★'), ('cno', '出口合同号'), ('cbm', '方数'), ('price', '单价\n（淡绿＝往来单位的）'),
           ('amt', '金额\n（淡绿＝方数×单价）'), ('note', '备注'),
           ('vno', '凭证号'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('ym', '年月'), ('sup_i', '供应商序'), ('did', '合同行'), ('amt_u', '金额(用)'),
           ('mode', '对到报关单'), ('base', '基数'), ('rate', '比例'), ('v1', '其他应收'), ('v2', '冲运杂费'), ('vn', '凭证序'),
           ('vkey', '凭证键'), ('err', '错')]
DDc = cols_of(DD_SPEC)
DD_INPUT = ['date', 'sup', 'cno', 'cbm', 'note']
DD_CALC = ['price', 'amt']
DD_HIDDEN = hidden_after(DD_SPEC, 'ok')

# ---------------------------------------------------------------- 员工
N_YG = 20 if SMALL else 100
YG1 = R0 + N_YG - 1
YG_SPEC = [('name', '姓名★'), ('pos', '职位'), ('idno', '身份证号码'), ('phone', '手机号码'), ('bank', '银行卡号'), ('join', '入职日期'),
           ('leave', '离职日期'), ('base', '基本工资'), ('note', '备注'), ('tip', '问题提示'),
           ('first', '首个'), ('err', '错')]
YGc = cols_of(YG_SPEC)
YG_INPUT = ['name', 'pos', 'idno', 'phone', 'bank', 'join', 'leave', 'base', 'note']
YG_HIDDEN = hidden_after(YG_SPEC, 'first')

# ---------------------------------------------------------------- 工资表（一人一月一行）
N_GZ = 60 if SMALL else 1200
GZ1 = R0 + N_GZ - 1
GZ_SPEC = [('month', '月份★'), ('name', '姓名★'), ('base', '基本工资\n（淡绿＝员工的）'), ('due', '应勤（天）'), ('att', '出勤（天）'),
           ('other', '其他\n（加减）'), ('gross', '应发工资\n（淡绿）'), ('social', '社保'), ('iit', '个税'), ('oded', '其他扣款'),
           ('net', '实发工资'), ('note', '备注'),
           ('vno', '凭证号'), ('tip', '问题提示'),
           ('ok', '有效'), ('ym', '年月'), ('emp_i', '员工序'), ('mfirst', '月首行'), ('dup', '重复'), ('g_u', '应发(用)'),
           ('d_u', '扣款(用)'), ('n_u', '实发(用)'), ('v1', '工资费用'), ('v2', '应付工资'), ('v3', '代扣'), ('vn', '凭证序'),
           ('vkey', '凭证键'), ('err', '错')]
GZc = cols_of(GZ_SPEC)
GZ_INPUT = ['month', 'name', 'due', 'att', 'other', 'social', 'iit', 'oded', 'note']
GZ_CALC = ['base', 'gross']
GZ_HIDDEN = hidden_after(GZ_SPEC, 'ok')

# ---------------------------------------------------------------- 手工凭证
N_SG = 30 if SMALL else 500
SG1 = R0 + N_SG - 1
SG_SPEC = [('date', '日期★'), ('no', '凭证号★\n（同一张填一样的）'), ('memo', '摘要'), ('subj', '科目★'), ('party', '往来单位／账户'),
           ('cno', '出口合同号'), ('dr', '借方'), ('cr', '贷方'), ('note', '备注'),
           ('vno', '转字号'), ('tip', '问题提示'),
           ('pre', '行有效'), ('date_u', '日期(用)'), ('ym', '年月'), ('s1', '科目序'), ('use', '科目用途'), ('aux', '辅助'), ('did', '合同行'),
           ('v', '金额'), ('gk', '凭证组'), ('bal', '凭证差额'), ('ok', '有效'), ('gko', '有效组'), ('first', '首行'), ('k', '月内第几张'),
           ('ln', '第几行'), ('vn', '凭证序'), ('vkey', '凭证键'), ('lk', '行键'), ('nl', '分录行数'), ('pl', '合同损益'), ('err', '错')]
SGc = cols_of(SG_SPEC)
SG_INPUT = ['date', 'no', 'memo', 'subj', 'party', 'cno', 'dr', 'cr', 'note']
SG_HIDDEN = hidden_after(SG_SPEC, 'pre')

# ---------------------------------------------------------------- 期初余额（其他科目开账那天的余额）
N_QC = 20 if SMALL else 100
QC1 = R0 + N_QC - 1
QC_SPEC = [('subj', '科目★'), ('party', '往来单位'), ('dr', '借方余额'), ('cr', '贷方余额'), ('note', '备注'), ('tip', '问题提示'),
           ('s', '科目序'), ('use', '科目用途'), ('cls', '科目类'), ('net', '净额'), ('aux', '辅助'), ('ok', '有效'), ('err', '错')]
QCc = cols_of(QC_SPEC)
QC_INPUT = ['subj', 'party', 'dr', 'cr', 'note']
QC_HIDDEN = hidden_after(QC_SPEC, 's')

# voucher type within a month: 转 vouchers numbered in this source order, then 记 (资金台帐)
VT_ZHUAN, VT_JI = 1, 2
ZSRC = ['ck', 'kk', 'dd', 'gz', 'ac', 'sg', 'fx']      # 出口入账, 扣款, 代垫运费, 工资, 计提（资金台帐的预提预付）, 手工, 月末调汇
