"""A106 (电商贸易：五、六家公司，每家 2～6 间网店，天猫、京东、抖音、拼多多、闲鱼…) — sheet names, capacities and column letters of
the entry book. Every list sheet: title row 1, note row 2, header row 3, data from row 4 (R0). Columns are (key, header) lists; the
letters are given out in order, the hidden helper columns come after the visible ones.

核算口径（内帐、含税）：店铺按日或按月汇总登记销售（净销售额＝收入，平台扣点、推广费、快递费、其他费用＝店铺费用），出库数量按商品类别登记，
成本按「仓库×商品类别」每月一次加权平均；平台账单（结算进钱包、扣费、退款、保证金）登记后算应收平台款（未结算）和钱包余额；
资金台帐所有账户混合登记。公司是记账主体：店铺、仓库、账户都属于一家公司，跨公司的（别家仓库发货、别家账户付钱）自动记内部往来。"""

ENTRY_FILE = 'A106-1_录入本.xlsx'
REPORT_FILE = 'A106-2_报表本.xlsx'
CO = 'A106'

JC = '基础资料'
DP = '店铺'
DW = '往来单位'
XS = '销售汇总'
ZD = '平台账单'
CG = '采购入库'
KC = '库存调整'
ZJ = '资金台帐'
DZ = '对账登记'
QC = '期初余额'
FP = '发票登记'
MSG = '提示文字'
ENTRY_SHEETS = [JC, DP, DW, XS, ZD, CG, KC, ZJ, DZ, QC, FP, MSG]

R0 = 4
N_MON = 60                      # 开账起 60 个月（5 年）：库存按月加权平均算到这里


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


# ---------------------------------------------------------------- 基础资料（一张表分几块，表头第 4 行，资料从第 5 行）
SET = dict(name=5, open=6, alloc=7, grace=8)
SET_LABELS = {'name': '账套名称（报表抬头）', 'open': '开账日期（从这一天开始用这套帐）',
              'alloc': '公共费用分到店铺：按销售额／按权重（权重在【店铺】表填）',
              'grace': '超期宽限天数（过了店铺的结算周期再等几天还没结算，才算超期）'}
SET_DEFAULTS = {'alloc': '按销售额', 'grace': 3}
ALLOC = ['按销售额', '按权重']
HC = 'AD'                # hidden helpers: AD5 开账日, AD6 分摊码, AD7 宽限天, AD8 最后记录日, AD9 最后月序
CO0, CO1 = 5, 12         # ① 公司（8 家）
COc = dict(name='D', full='E', ttype='F', note='G', tip='H')
WH0, WH1 = 16, 23        # ② 仓库（8 个）
WHc = dict(name='D', co='E', note='F', tip='H')
PF0, PF1 = 27, 36        # ③ 平台（10 个）
PFc = dict(name='D', rate='E', cyc='F', note='G', tip='H')
ACC0, ACC1 = 5, 34       # ④ 资金账户（30 个）
ACCc = dict(name='J', co='K', type='L', open='M', no='N', note='O', bal='P', tip='Q')
CAT0, CAT1 = 5, 64       # ⑤ 收支类别（60 个）
CATc = dict(name='S', type='T', item='U', note='V', tip='W')
SKU0, SKU1 = 5, 84       # ⑥ 商品类别（80 个）
SKUc = dict(name='Y', unit='Z', note='AA', tip='AB')
JCh = dict(whco='AE', accco='AF', acctype='AG', cattype='AH', catitem='AI', pfrate='AJ', pfcyc='AK')
TAX_TYPES = ['一般纳税人', '小规模纳税人', '个体户', '待确认']
ACC_TYPES = ['公户', '私户', '平台钱包', '支付宝', '微信', '现金', '其他']      # 私户余额是负数＝欠个人（其他应付）
CAT_TYPES = ['店铺回款', '付货款', '费用', '其他收入', '店铺费用结算', '保证金', '往来', '借款', '股东', '内部转账']   # code 1..10
CT = {t: i + 1 for i, t in enumerate(CAT_TYPES)}
# 利润表项目（收支类别「费用」用）：code 1..11 → 利润表的行
PL_ITEMS = ['平台费用', '推广费', '快递物流费', '其他店铺费用', '工资社保', '房租水电', '办公及其他费用', '税金', '财务费用', '营业外支出', '所得税']
ITEM_LINE = {1: 'fee', 2: 'ad', 3: 'ship', 4: 'sfee', 5: 'wage', 6: 'rent', 7: 'office', 8: 'tax', 9: 'fin', 10: 'oexp', 11: 'it'}

# ---------------------------------------------------------------- 店铺（一家店一行，最多 40 家）
DP1 = 43
DP_SPEC = [('name', '店铺名称★'), ('co', '所属公司★'), ('plat', '平台★'), ('wallet', '结算账户\n（平台钱包；空＝回款直接进银行）'),
           ('wh', '发货仓库'), ('rate', '扣点率\n（空＝平台默认）'), ('cyc', '结算周期（天）\n（空＝平台默认）'), ('weight', '分摊权重\n（按权重分摊才用）'),
           ('opend', '开店日期'), ('state', '状态\n（空＝在用）'), ('r0', '期初未结算\n（开账时平台还没结的）'), ('d0', '期初保证金'),
           ('note', '备注'), ('unset', '当前未结算\n（记到最后）'), ('dep', '当前保证金'), ('wbal', '结算账户余额\n（记到最后）'),
           ('tip', '提示'),
           ('ok', '有效'), ('co_i', '公司序'), ('pl_i', '平台序'), ('acc_i', '钱包序'), ('aco_i', '钱包公司'), ('wh_i', '仓库序'),
           ('rate_u', '扣点(用)'), ('cyc_u', '周期(用)'), ('w_u', '权重(用)')]
DPc = cols_of(DP_SPEC)
DP_INPUT = ['name', 'co', 'plat', 'wallet', 'wh', 'rate', 'cyc', 'weight', 'opend', 'state', 'r0', 'd0', 'note']
DP_HIDDEN = hidden_after(DP_SPEC, 'ok')
N_DP = DP1 - R0 + 1

# ---------------------------------------------------------------- 往来单位（供应商、快递物流、股东、员工、借款方…）
DW1 = 303
DW_SPEC = [('name', '名称★'), ('type', '类型★'), ('dco', '默认公司\n（空＝按账户）'), ('need', '要发票\n（是／否；空＝是）'),
           ('contact', '联系人'), ('phone', '电话'), ('note', '备注'),
           ('ap', '应付余额\n（记到最后；负数＝预付）'), ('o', '其他往来余额\n（正＝对方欠我们）'), ('ninv', '未收票\n（要票的采购－收到的票）'),
           ('tip', '提示'),
           ('ok', '有效'), ('type_i', '类型码'), ('dco_i', '默认公司序'), ('need_u', '要票')]
DWc = cols_of(DW_SPEC)
DW_INPUT = ['name', 'type', 'dco', 'need', 'contact', 'phone', 'note']
DW_HIDDEN = hidden_after(DW_SPEC, 'ok')
DW_TYPES = ['供应商', '快递物流', '股东', '员工', '借款方', '其他']
N_DW = DW1 - R0 + 1
DEFAULT_CAT_OF_PARTY = {1: 2, 2: 5, 3: 9, 4: 7, 5: 8, 6: 7}      # 单位类型 → 默认收支类别的类型（第一个这种类型的类别）

# ---------------------------------------------------------------- 销售汇总（每家店按日或按月一行；填了商品类别的行同时记出库数量）
XS1 = 6003
XS_SPEC = [('date', '日期★\n（按月汇总填月底）'), ('store', '店铺★'), ('orders', '订单数'), ('pcs', '销售件数'),
           ('gmv', '销售额★\n（成交金额）'), ('disc', '优惠折扣\n（商家出的券、满减）'), ('refund', '退款'), ('net', '净销售额'),
           ('fee', '平台扣点\n（淡绿＝净销售额×扣点率）'), ('ad', '推广费\n（直通车、千川、多多搜索…）'), ('ship', '快递费'),
           ('oth', '其他费用\n（包材、运费险…）'), ('cat', '商品类别\n（记出库才填）'), ('qout', '出库数量'), ('qret', '退货入库数量'),
           ('wh', '发货仓库\n（淡绿＝店铺的）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('s_i', '店铺序'), ('co_i', '公司序'), ('cat_i', '类别序'),
           ('wh_i', '仓库序'), ('pc', '库存键'), ('qn', '净出库'), ('err', '错')]
XSc = cols_of(XS_SPEC)
XS_INPUT = ['date', 'store', 'orders', 'pcs', 'gmv', 'disc', 'refund', 'ad', 'ship', 'oth', 'cat', 'qout', 'qret', 'note']
XS_CALC = ['fee', 'wh']
XS_HIDDEN = hidden_after(XS_SPEC, 'ok')
N_XS = XS1 - R0 + 1

# ---------------------------------------------------------------- 平台账单（店铺结算账户（钱包）的流水，按日或按月汇总一行）
ZD1 = 3003
ZD_SPEC = [('date', '日期★'), ('store', '店铺★'), ('settle', '结算货款\n（订单结算进钱包，扣费以前）'), ('pfee', '平台扣费\n（佣金、技术服务费）'),
           ('refund', '售后退款\n（结算以后退的）'), ('adpay', '推广充值／扣费\n（从钱包付推广、快递）'), ('pen', '其他扣款\n（罚款、违约金、运费险）'),
           ('pinc', '其他收入\n（补贴、奖励、赔付）'), ('dep', '保证金\n（交＝正数，退＝负数）'), ('wchg', '钱包变动'), ('wallet', '结算账户'),
           ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('s_i', '店铺序'), ('co_i', '公司序'), ('acc_i', '钱包序'),
           ('aco_i', '钱包公司'), ('snet', '结算净额'), ('err', '错')]
ZDc = cols_of(ZD_SPEC)
ZD_INPUT = ['date', 'store', 'settle', 'pfee', 'refund', 'adpay', 'pen', 'pinc', 'dep', 'note']
ZD_MONEY = ['settle', 'pfee', 'refund', 'adpay', 'pen', 'pinc', 'dep']
ZD_HIDDEN = hidden_after(ZD_SPEC, 'ok')
N_ZD = ZD1 - R0 + 1

# ---------------------------------------------------------------- 采购入库（按供应商、商品类别，按日或按月一行）
CG1 = 3003
CG_SPEC = [('date', '日期★'), ('wh', '仓库\n（空＝第一个仓库）'), ('sup', '供应商★'), ('cat', '商品类别★'), ('qty', '数量'),
           ('amt', '金额★\n（含税；退货填负数）'), ('price', '单价'), ('co', '公司\n（按仓库）'), ('need', '要发票\n（空＝按供应商）'),
           ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('wh_i', '仓库序'), ('co_i', '公司序'), ('sup_i', '供应商序'),
           ('cat_i', '类别序'), ('pc', '库存键'), ('need_u', '要票'), ('err', '错')]
CGc = cols_of(CG_SPEC)
CG_INPUT = ['date', 'wh', 'sup', 'cat', 'qty', 'amt', 'need', 'note']
CG_HIDDEN = hidden_after(CG_SPEC, 'ok')
N_CG = CG1 - R0 + 1

# ---------------------------------------------------------------- 库存调整（期初、盘盈、盘亏、报损…）
KC1 = 1003
KC_SPEC = [('date', '日期\n（期初不用填）'), ('wh', '仓库\n（空＝第一个仓库）'), ('cat', '商品类别★'), ('type', '类型★'), ('qty', '数量★'),
           ('amt', '金额\n（期初必填；空＝按当月平均单价）'), ('co', '公司\n（按仓库）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('wh_i', '仓库序'), ('co_i', '公司序'), ('cat_i', '类别序'),
           ('pc', '库存键'), ('typ_i', '类型码'), ('sq', '数量(正负)'), ('sa', '金额(正负)'), ('hasamt', '有金额'), ('err', '错')]
KCc = cols_of(KC_SPEC)
KC_INPUT = ['date', 'wh', 'cat', 'type', 'qty', 'amt', 'note']
KC_HIDDEN = hidden_after(KC_SPEC, 'ok')
KC_TYPES = ['期初', '盘盈', '盘亏', '报损', '其他']
N_KC = KC1 - R0 + 1

# ---------------------------------------------------------------- 资金台帐（所有账户混合登记，一笔一行）
ZJ1 = 5003
ZJ_SPEC = [('date', '日期★'), ('acct', '账户\n（空＝第一个账户）'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'),
           ('bal', '余额\n（这个账户记到这一行）'), ('cat', '收支类别\n（淡绿＝自动，可改）'), ('store', '店铺'), ('party', '往来单位'),
           ('gco', '归属公司\n（淡绿＝按店铺、单位、账户）'), ('peer', '对方账户\n（内部转账才填）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('acc_i', '账户序'), ('aco_i', '账户公司'), ('cat_i', '类别序'),
           ('ct', '类型'), ('s_i', '店铺序'), ('p_i', '单位序'), ('peer_i', '对方账户序'), ('pco_i', '对方公司'), ('gco_i', '归属公司序'),
           ('eff', '记账类型'), ('net', '净额'), ('item', '利润表项目'), ('err', '错')]
ZJc = cols_of(ZJ_SPEC)
ZJ_INPUT = ['date', 'acct', 'memo', 'inc', 'out', 'store', 'party', 'peer', 'note']
ZJ_CALC = ['cat', 'gco']
ZJ_HIDDEN = hidden_after(ZJ_SPEC, 'ok')
N_ZJ = ZJ1 - R0 + 1

# ---------------------------------------------------------------- 对账登记（银行、钱包余额，平台待结算，供应商对账单）
DZ1 = 1003
DZ_SPEC = [('date', '日期★'), ('acct', '账户\n（银行、钱包余额核对）'), ('store', '店铺\n（平台待结算核对）'), ('party', '供应商\n（应付核对）'),
           ('co', '公司\n（供应商才用；空＝全部）'), ('theirs', '对方余额★\n（对账单、平台显示的）'), ('note', '备注'),
           ('obj', '对账对象'), ('ours', '我方余额\n（记到这一天）'), ('diff', '差额\n（我方－对方）'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('acc_i', '账户序'), ('s_i', '店铺序'), ('p_i', '单位序'),
           ('co_i', '公司序'), ('kind', '对象类'), ('bad', '有差额'), ('err', '错')]
DZc = cols_of(DZ_SPEC)
DZ_INPUT = ['date', 'acct', 'store', 'party', 'co', 'theirs', 'note']
DZ_HIDDEN = hidden_after(DZ_SPEC, 'ok')
N_DZ = DZ1 - R0 + 1

# ---------------------------------------------------------------- 期初余额（开账那天：应付、其他往来、借款、店铺费用、内部往来、实收资本）
QC1 = 303
QC_SPEC = [('item', '项目★'), ('co', '公司★'), ('party', '往来单位'), ('amt', '金额★'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('it', '项目码'), ('co_i', '公司序'), ('p_i', '单位序'), ('err', '错')]
QCc = cols_of(QC_SPEC)
QC_INPUT = ['item', 'co', 'party', 'amt', 'note']
QC_HIDDEN = hidden_after(QC_SPEC, 'ok')
QC_ITEMS = ['应付账款', '其他往来', '短期借款', '店铺费用', '内部往来', '实收资本']     # code 1..6
N_QC = QC1 - R0 + 1

# ---------------------------------------------------------------- 发票登记（一张一行，或者一个月汇总一行）
FP1 = 2003
FP_SPEC = [('date', '日期★'), ('dir', '方向★'), ('co', '公司\n（空＝按店铺、单位）'), ('store', '店铺\n（销项可填）'),
           ('party', '往来单位\n（进项填供应商）'), ('no', '发票号码'), ('cnt', '张数'), ('amt', '金额\n（不含税）'), ('tax', '税额'),
           ('total', '价税合计\n（淡绿＝金额＋税额）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('d_i', '方向码'), ('co_i', '公司序'), ('s_i', '店铺序'),
           ('p_i', '单位序'), ('tot', '价税合计(用)'), ('err', '错')]
FPc = cols_of(FP_SPEC)
FP_INPUT = ['date', 'dir', 'co', 'store', 'party', 'no', 'cnt', 'amt', 'tax', 'note']
FP_CALC = ['total']
FP_HIDDEN = hidden_after(FP_SPEC, 'ok')
N_FP = FP1 - R0 + 1

N_CO, N_WH, N_PF = CO1 - CO0 + 1, WH1 - WH0 + 1, PF1 - PF0 + 1
N_ACC, N_CAT, N_SKU = ACC1 - ACC0 + 1, CAT1 - CAT0 + 1, SKU1 - SKU0 + 1
