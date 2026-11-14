"""A109 (电商：5 个主体、18 家店铺，3C 产品及配件约 100 个 SKU；国内抖音、京东、淘宝、拼多多、视频号，跨境 TikTok Shop、Shopee、速卖通)
— sheet names, capacities and column letters of the entry book. Every list sheet: title row 1, note row 2, header row 3, data from
row 4 (R0). Columns are (key, header) lists; the letters are given out in order, the hidden helper columns come after the visible ones.

核算口径（内帐、含税，报表都是人民币）：店铺按日或按月汇总登记销售（原币），【销售出库】按 SKU 记出库数量（可以整张贴 ERP 导出），
成本按「每个 SKU 每月一次加权平均（所有仓库一起算，仓库只管数量）」；平台账单手填或【账单导入】贴平台的资金流水（按关键词分类），
算应收平台款（未结算）和钱包余额；资金台帐所有账户混合登记（外币账户记原币）；外币货币项目月末按月末汇率重估。
主体是记账单位：店铺、仓库、账户都属于一个主体，跨主体的（别的主体仓库发货、别的主体账户付钱、调拨）自动记内部往来。
A109_SMALL=1：开发用的小容量（跑得快，不能交付）。"""
import os

SMALL = os.environ.get('A109_SMALL') == '1'

ENTRY_FILE = 'A109-1_录入本.xlsx'
REPORT_FILE = 'A109-2_报表本.xlsx'
CO = 'A109'

GD = '填写说明'
JC = '基础资料'
HL = '月度汇率'
SP = '商品'
DP = '店铺'
DW = '往来单位'
XS = '销售汇总'
CK = '销售出库'
ZD = '平台账单'
DR = '账单导入'
CG = '采购入库'
KC = '库存调整'
ZJ = '资金台帐'
DZ = '对账登记'
QC = '期初余额'
FP = '发票登记'
FL = '账单分类'
MSG = '提示文字'
ENTRY_SHEETS = [GD, JC, HL, SP, DP, DW, XS, CK, ZD, DR, CG, KC, ZJ, DZ, QC, FP, FL, MSG]

R0 = 4
N_MON = 12 if SMALL else 36          # 开账起几个月（月度汇率、库存底稿都算到这里）
MON_MSG = f'日期超过开账起 {N_MON} 个月（这套帐算 {N_MON // 12} 年，要开新账）'


def _letters(n, start=1):
    out = []
    for i in range(start, start + n):
        s_, k = '', i
        while k:
            k, rem = divmod(k - 1, 26)
            s_ = chr(65 + rem) + s_
        out.append(s_)
    return out


def col_no(letter):
    n = 0
    for ch in letter:
        n = n * 26 + ord(ch) - 64
    return n


def cols_of(spec, start=1):
    """(key, header) list -> {key: column letter}, in order from column `start`"""
    return dict(zip([k for k, _ in spec], _letters(len(spec), start)))


def hidden_after(spec, first):
    return [k for k, _ in spec[[k for k, _ in spec].index(first):]]


# ---------------------------------------------------------------- 基础资料（一张表分几块，表头第 4 行，资料从第 5 行）
SET = dict(name=5, open=6, alloc=7, grace=8, tight=9, slow=10)
SET_LABELS = {'name': '账套名称（报表抬头）', 'open': '开账日期（从这一天开始用这套帐）',
              'alloc': '公共费用分到店铺：按销售额／按权重（权重在【店铺】填）',
              'grace': '超期宽限天数（过了结算周期再等几天才算超期）',
              'tight': '库存紧张天数（可卖天数低于这个提醒）', 'slow': '滞销月数（几个月没出库、还有库存算滞销）'}
SET_DEFAULTS = {'alloc': '按销售额', 'grace': 3, 'tight': 15, 'slow': 3}
ALLOC = ['按销售额', '按权重']
HC = 'AI'                # hidden helpers: AI5 开账日, AI6 分摊码, AI7 宽限天, AI8 最后记录日, AI9 最后月序, AI10 紧张天数, AI11 滞销月数
CO0, CO1 = 5, 12         # ② 主体（8 个）
COc = dict(name='D', full='E', ttype='F', note='G', tip='H')
WH0, WH1 = 16, 25        # ③ 仓库（10 个）
WHc = dict(name='D', co='E', type='F', note='G', tip='H')
CUR0, CUR1 = 29, 38      # ⑤ 币种（10 个；第一个固定 CNY）
CURc = dict(code='D', name='E', note='F', tip='H')        # F:G merged
PF0, PF1 = 5, 16         # ④ 平台（12 个）
PFc = dict(name='J', region='K', cur='L', rate='M', cyc='N', note='O', tip='P')
SC0, SC1 = 20, 59        # ⑧ 商品类别（40 个）
SCc = dict(name='J', note='K', tip='P')                  # K:O merged
ACC0, ACC1 = 5, 34       # ⑥ 资金账户（30 个）
ACCc = dict(name='R', co='S', type='T', cur='U', open='V', orate='W', no='X', note='Y', bal='Z', tip='AA')
CAT0, CAT1 = 5, 64       # ⑦ 收支类别（60 个）
CATc = dict(name='AC', type='AD', item='AE', note='AF', tip='AG')
JCh = dict(whco='AJ', whtype='AK', accco='AL', acctype='AM', acccur='AN', accrate='AO', cattype='AP', catitem='AQ', pfrate='AR',
           pfcyc='AS', pfcur='AT', pfreg='AU', curused='AV', accok='AW')
TAX_TYPES = ['一般纳税人', '小规模纳税人', '个体户', '境外公司', '待确认']
WH_TYPES = ['国内仓', '海外仓']
REGIONS = ['国内', '跨境']
ACC_TYPES = ['公户', '私户', '平台钱包', '收款工具', '支付宝', '微信', '现金', '其他']   # 私户余额是负数＝欠个人（其他应付）
WALLET_TYPES = (3, 4, 5)                     # 平台钱包、收款工具、支付宝
CAT_TYPES = ['店铺回款', '付货款', '费用', '其他收入', '店铺费用结算', '保证金', '往来', '借款', '股东', '内部转账']   # code 1..10
CT = {t: i + 1 for i, t in enumerate(CAT_TYPES)}
# 利润表项目（收支类别「费用」用）：code 1..11 → 利润表的行
PL_ITEMS = ['平台费用', '推广费', '快递物流费', '其他店铺费用', '工资社保', '房租水电', '办公及其他费用', '税金', '财务费用', '营业外支出', '所得税']
ITEM_LINE = {1: 'fee', 2: 'ad', 3: 'ship', 4: 'sfee', 5: 'wage', 6: 'rent', 7: 'office', 8: 'tax', 9: 'fin', 10: 'oexp', 11: 'it'}
N_CO, N_WH, N_PF, N_CUR = CO1 - CO0 + 1, WH1 - WH0 + 1, PF1 - PF0 + 1, CUR1 - CUR0 + 1
N_ACC, N_CAT, N_SC = ACC1 - ACC0 + 1, CAT1 - CAT0 + 1, SC1 - SC0 + 1

# ---------------------------------------------------------------- 月度汇率（一行一个月，从开账那个月起 N_MON 个月）
HL1 = R0 + N_MON - 1
HL_IN = {k: (_letters(1, 2 + 2 * (k - 2))[0], _letters(1, 3 + 2 * (k - 2))[0]) for k in range(2, N_CUR + 1)}   # k → (记账, 月末)
HL_TIP = _letters(1, 2 + 2 * (N_CUR - 1))[0]                       # T
HL_BU = {k: _letters(1, col_no(HL_TIP) + k)[0] for k in range(1, N_CUR + 1)}           # 记账汇率(用) U..AD
HL_EU = {k: _letters(1, col_no(HL_TIP) + N_CUR + k)[0] for k in range(1, N_CUR + 1)}   # 月末汇率(用) AE..AN
HL_ERR = _letters(1, col_no(HL_TIP) + 2 * N_CUR + 1)[0]           # AO 错

# ---------------------------------------------------------------- 商品（一个 SKU 一行）
N_SKU = 40 if SMALL else 200
SP1 = R0 + N_SKU - 1
SP_SPEC = [('code', 'SKU编码★\n（我们自己的编码）'), ('name', '商品名称★'), ('cat', '商品类别'), ('spec', '规格型号'), ('unit', '单位\n（空＝件）'),
           ('a1', '别名编码1\n（平台、ERP 用的）'), ('a2', '别名编码2'), ('a3', '别名编码3'), ('ref', '参考成本\n（没有进价时用）'),
           ('price', '参考售价'), ('state', '状态\n（空＝在售）'), ('note', '备注'), ('qty', '当前库存数量\n（所有仓库，记到最后）'),
           ('yout', '本年出库数量'), ('lastp', '最近进货单价'), ('tip', '问题提示'),
           ('ok', '有效'), ('key', '编码键'), ('k1', '别名键1'), ('k2', '别名键2'), ('k3', '别名键3'), ('nk', '名称键'), ('cat_i', '类别序'),
           ('bad', '基本错'), ('ref_u', '参考成本(用)')]
SPc = cols_of(SP_SPEC)
SP_INPUT = ['code', 'name', 'cat', 'spec', 'unit', 'a1', 'a2', 'a3', 'ref', 'price', 'state', 'note']
SP_HIDDEN = hidden_after(SP_SPEC, 'ok')

# ---------------------------------------------------------------- 店铺（一家网店一行）
N_DP = 24 if SMALL else 40
DP1 = R0 + N_DP - 1
DP_SPEC = [('name', '店铺名称★'), ('co', '所属主体★'), ('plat', '平台★'), ('cur', '币种\n（淡绿＝平台默认）'), ('site', '站点\n（马来西亚、美国…）'),
           ('region', '区域'), ('wallet', '结算账户\n（平台钱包；空＝回款直接进银行）'), ('wh', '发货仓库'), ('rate', '扣点率\n（空＝平台默认）'),
           ('cyc', '结算周期（天）\n（空＝平台默认）'), ('weight', '分摊权重\n（按权重分摊才用）'), ('opend', '开店日期'), ('state', '状态\n（空＝在用）'),
           ('r0', '期初未结算\n（原币）'), ('d0', '期初保证金\n（原币）'), ('note', '备注'), ('unset', '当前未结算\n（原币，记到最后）'),
           ('dep', '当前保证金\n（原币）'), ('wbal', '结算账户余额\n（原币，记到最后）'), ('curx', '币种'), ('tip', '提示'),
           ('ok', '有效'), ('co_i', '主体序'), ('pl_i', '平台序'), ('cur_i', '币种序'), ('reg', '区域码'), ('acc_i', '钱包序'),
           ('aco_i', '钱包主体'), ('acur_i', '钱包币种'), ('wh_i', '仓库序'), ('rate_u', '扣点(用)'), ('cyc_u', '周期(用)'), ('w_u', '权重(用)'),
           ('orate', '开账汇率'), ('nocur', '没币种')]
DPc = cols_of(DP_SPEC)
DP_INPUT = ['name', 'co', 'plat', 'site', 'wallet', 'wh', 'rate', 'cyc', 'weight', 'opend', 'state', 'r0', 'd0', 'note']
DP_CALC = ['cur']
DP_HIDDEN = hidden_after(DP_SPEC, 'ok')

# ---------------------------------------------------------------- 往来单位（供应商、快递物流（含货代）、股东、员工、借款方…）
N_DW = 40 if SMALL else 300
DW1 = R0 + N_DW - 1
DW_SPEC = [('name', '名称★'), ('type', '类型★'), ('dco', '默认主体\n（空＝按账户）'), ('need', '要发票\n（是／否；空＝是）'),
           ('contact', '联系人'), ('phone', '电话'), ('note', '备注'),
           ('ap', '应付余额\n（记到最后；负数＝预付）'), ('o', '其他往来余额\n（正＝对方欠我们）'), ('ninv', '未收票\n（要票的采购－收到的票）'),
           ('tip', '提示'),
           ('ok', '有效'), ('type_i', '类型码'), ('dco_i', '默认主体序'), ('need_u', '要票')]
DWc = cols_of(DW_SPEC)
DW_INPUT = ['name', 'type', 'dco', 'need', 'contact', 'phone', 'note']
DW_HIDDEN = hidden_after(DW_SPEC, 'ok')
DW_TYPES = ['供应商', '快递物流', '股东', '员工', '借款方', '其他']
DEFAULT_CAT_OF_PARTY = {1: 2, 2: 5, 3: 9, 4: 7, 5: 8, 6: 7}      # 单位类型 → 默认收支类别的类型（第一个这种类型的类别）

# ---------------------------------------------------------------- 销售汇总（每家店按日、按周或按月一行；金额是店铺币种的原币）
N_XS = 400 if SMALL else 6000
XS1 = R0 + N_XS - 1
XS_SPEC = [('date', '日期★\n（按月记填月底）'), ('store', '店铺★'), ('orders', '订单数'), ('pcs', '销售件数'),
           ('gmv', '销售额★\n（成交金额，原币）'), ('disc', '优惠折扣\n（商家出的）'), ('refund', '退款'), ('net', '净销售额'),
           ('fee', '平台扣点\n（淡绿＝自动）'), ('ad', '推广费\n（直通车、千川…）'), ('ship', '快递物流费'), ('oth', '其他费用\n（包材、运费险）'),
           ('cur', '币种'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('mr', '月序(原)'), ('s_i', '店铺序'), ('co_i', '主体序'), ('smk', '店月键'),
           ('cur_i', '币种序'), ('rate', '汇率'), ('c_net', '净销售额(人民币)'), ('c_fee', '扣点(人民币)'), ('c_ad', '推广(人民币)'),
           ('c_ship', '快递(人民币)'), ('c_oth', '其他(人民币)'), ('due', '应结(原币)'), ('c_due', '应结(人民币)'),
           ('c_pl', '店铺利润(人民币)'), ('c_sf', '推广快递其他(人民币)'), ('err', '错')]
XSc = cols_of(XS_SPEC)
XS_INPUT = ['date', 'store', 'orders', 'pcs', 'gmv', 'disc', 'refund', 'ad', 'ship', 'oth', 'note']
XS_CALC = ['fee']
XS_HIDDEN = hidden_after(XS_SPEC, 'ok')

# ---------------------------------------------------------------- 贴上的表（销售出库、账单导入）：通用
TOT_WORDS = ['合计', '小计', '总计', '合计:', '合计：', '总计：', 'Total', 'Subtotal', 'Grand total']


def paste_layout(last_paste, spec, hspec):
    """paste area A..last_paste, one empty column (the 'missing' position), then the sheet's own columns, an empty column,
    then the header table (one row per header found)"""
    miss = col_no(last_paste) + 1
    c = cols_of(spec, miss + 1)
    h = cols_of(hspec, miss + 1 + len(spec) + 1)
    return miss, c, h


# ---- 销售出库（ERP、平台的商品销售／出库导出整张贴；或者手填：第 4 行是我们自己的表头）
N_CK = 600 if SMALL else 12000
CK1 = R0 + N_CK - 1
N_HDR_CK = 30 if SMALL else 200
CK_LAST = 'P'
CK_SPEC = [('st_in', '店铺\n（导出没有\n店铺栏才填）'), ('d_in', '日期\n（导出没有\n日期栏才填）'), ('w_in', '仓库\n（空＝店铺的\n发货仓库）'),
           ('code_x', 'SKU（认出的）'), ('name_x', '商品名称'), ('st_x', '店铺（认出的）'), ('date', '日期（认出的）'), ('wh_x', '仓库（认出的）'),
           ('qn', '净出库\n（出库－退货）'), ('use', '计入'), ('tip', '问题提示'),
           ('is_hdr', '是表头'), ('hk', '第几个表头'), ('tot', '合计行'), ('st_c', '店铺(沿用)'), ('d_c', '日期(沿用)'), ('w_c', '仓库(沿用)'),
           ('code', '编码(原)'), ('pname', '名称(原)'), ('q', '出库数'), ('r', '退货数'), ('nok', '数字对'), ('stn', '店铺名(原)'),
           ('d_raw', '日期(原)'), ('st', '店铺序'), ('sku', 'SKU序'), ('wtx', '仓库名(原)'), ('wh', '仓库序'), ('co_i', '店铺主体'),
           ('wco_i', '仓库主体'), ('mi', '月序'), ('key', '查重键'), ('pk', '库存键'), ('wk', '仓库键'), ('smk', '店月键')]
CK_HSPEC = [('h_row', '表头行'), ('p_date', '日期栏'), ('p_store', '店铺栏'), ('p_sku', 'SKU栏'), ('p_name', '名称栏'), ('p_qty', '数量栏'),
            ('p_ret', '退货栏'), ('p_wh', '仓库栏'), ('p_note', '备注栏')]
CK_MISS, CKc, CKh = paste_layout(CK_LAST, CK_SPEC, CK_HSPEC)
CK_SHOW = ['code_x', 'name_x', 'st_x', 'date', 'wh_x', 'qn', 'use', 'tip']
CK_INPUT = ['st_in', 'd_in', 'w_in']
CK_HIDDEN = hidden_after(CK_SPEC, 'is_hdr')
CK_PREFILL = ['日期', '店铺', 'SKU编码', '商品名称', '出库数量', '退货入库数量', '仓库', '备注']
CK_HDR = {
    'date': ['日期', '出库日期', '发货日期', '发货时间', '统计日期', '付款时间', '下单时间', '订单日期', 'Date', 'Order date', 'Ship date'],
    'store': ['店铺', '店铺名称', '店铺名', '来源店铺', '平台店铺', 'Shop', 'Store', 'Shop name'],
    'sku': ['SKU编码', '商家编码', '商品编码', '规格编码', '货品编码', '货号', '商家SKU', '外部编码', '平台SKU', 'Seller SKU', 'SKU ID', 'SKU',
            'Merchant SKU'],
    'name': ['商品名称', '货品名称', '商品标题', '品名', '商品名', 'Product name', 'Item name'],
    'qty': ['出库数量', '发货数量', '销售数量', '销量', '数量', '件数', '商品数量', 'Quantity', 'Qty', 'Sold quantity'],
    'ret': ['退货入库数量', '退货数量', '退回数量', '退款数量', 'Return quantity', 'Returned quantity'],
    'wh': ['仓库', '发货仓库', '仓库名称', 'Warehouse'],
    'note': ['备注', 'Remark'],
}
CK_ANCHORS = (['SKU编码', '商家编码', '商品编码', '规格编码', '货品编码', '货号', '商家SKU', '外部编码', 'Seller SKU', 'SKU ID', 'SKU'],
              ['出库数量', '发货数量', '销售数量', '销量', '数量', '件数', '商品数量', 'Quantity', 'Qty'])

# ---------------------------------------------------------------- 平台账单（店铺结算账户（钱包）的流水，手填，按日或按月汇总一行；原币）
N_ZD = 200 if SMALL else 3000
ZD1 = R0 + N_ZD - 1
ZD_SPEC = [('date', '日期★'), ('store', '店铺★'), ('settle', '结算货款\n（订单结算进钱包，扣费以前）'), ('pfee', '平台扣费\n（佣金、技术服务费）'),
           ('refund', '售后退款\n（结算以后退的）'), ('adpay', '推广充值／扣费\n（从钱包付推广、快递）'), ('pen', '其他扣款\n（罚款、违约金、运费险）'),
           ('pinc', '其他收入\n（补贴、奖励、赔付）'), ('dep', '保证金\n（交＝正数，退＝负数）'), ('wchg', '钱包变动'), ('wallet', '结算账户'),
           ('cur', '币种'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('mr', '月序(原)'), ('s_i', '店铺序'), ('co_i', '主体序'), ('acc_i', '钱包序'),
           ('aco_i', '钱包主体'), ('smk', '店月键'), ('cur_i', '币种序'), ('rate', '汇率'), ('snet', '结算净额'), ('wv', '钱包变动(用)'),
           ('c_settle', '结算(人民币)'), ('c_pfee', '扣费(人民币)'), ('c_refund', '退款(人民币)'), ('c_adpay', '推广(人民币)'),
           ('c_pen', '扣款(人民币)'), ('c_pinc', '收入(人民币)'), ('c_dep', '保证金(人民币)'), ('c_snet', '结算净额(人民币)'),
           ('c_wchg', '钱包变动(人民币)'), ('c_pl', '收入－扣款(人民币)'), ('err', '错')]
ZDc = cols_of(ZD_SPEC)
ZD_INPUT = ['date', 'store', 'settle', 'pfee', 'refund', 'adpay', 'pen', 'pinc', 'dep', 'note']
ZD_MONEY = ['settle', 'pfee', 'refund', 'adpay', 'pen', 'pinc', 'dep']
ZD_HIDDEN = hidden_after(ZD_SPEC, 'ok')

# ---------------------------------------------------------------- 账单导入（平台的资金流水／账务明细整张贴：一行一笔钱）
N_DR = 600 if SMALL else 10000
DR1 = R0 + N_DR - 1
N_HDR_DR = 30 if SMALL else 200
DR_LAST = 'T'
DR_SPEC = [('st_in', '店铺\n（导出没有\n店铺栏才填）'), ('pj_in', '项目\n（手选；空＝\n按关键词）'), ('st_x', '店铺（认出的）'), ('date', '日期（认出的）'),
           ('txt', '类型／摘要'), ('amt', '金额（原币）\n进钱包为正'), ('bal', '余额\n（平台显示的）'), ('pj_x', '项目'), ('use', '计入'),
           ('tip', '问题提示'),
           ('is_hdr', '是表头'), ('hk', '第几个表头'), ('tot', '合计行'), ('st_c', '店铺(沿用)'), ('stn', '店铺名(原)'), ('d_raw', '日期(原)'),
           ('dt', '日期时间'), ('st', '店铺序'), ('co_i', '店铺主体'), ('pl_i', '平台序'), ('cur_i', '币种序'), ('acc_i', '钱包序'),
           ('aco_i', '钱包主体'), ('aok', '金额对'), ('xcur', '币种(导出)'), ('txid', '流水号'), ('key', '查重键'), ('pj', '项目码'),
           ('mi', '月序'), ('mr', '月序(原)'), ('smk', '店月键'), ('rate', '汇率'), ('camt', '人民币'), ('sk', '排序键'), ('wchg', '钱包变动'),
           ('cwchg', '钱包变动(人民币)'), ('cwk', '分了类的(人民币)'), ('sn', '结算净额(原币)'), ('csn', '结算净额(人民币)'),
           ('dp', '保证金(原币)'), ('cpl', '扣款收入(人民币)'), ('hasbal', '有余额'), ('bv', '余额(数)')]
DR_HSPEC = [('h_row', '表头行'), ('p_date', '日期栏'), ('p_type', '类型栏'), ('p_amt', '金额栏'), ('p_inc', '收入栏'), ('p_out', '支出栏'),
            ('p_dir', '方向栏'), ('p_bal', '余额栏'), ('p_txid', '流水号栏'), ('p_order', '订单号栏'), ('p_note', '备注栏'), ('p_store', '店铺栏'),
            ('p_cur', '币种栏')]
DR_MISS, DRc, DRh = paste_layout(DR_LAST, DR_SPEC, DR_HSPEC)
DR_SHOW = ['st_x', 'date', 'txt', 'amt', 'bal', 'pj_x', 'use', 'tip']
DR_INPUT = ['st_in', 'pj_in']
DR_HIDDEN = hidden_after(DR_SPEC, 'is_hdr')
DR_HDR = {
    'date': ['入账时间', '动账时间', '发生时间', '交易时间', '结算时间', '账单时间', '记账时间', '时间', '日期', 'Transaction time',
             'Settlement time', 'Payout date', 'Date', 'Time', 'Created time'],
    'type': ['业务类型', '账务类型', '动账场景', '收支类型', '交易类型', '费用类型', '费用项', '资金类型', '类型', 'Transaction type', 'Fee type',
             'Type', 'Description'],
    'amt': ['动账金额', '变动金额', '发生金额', '交易金额', '收支金额', '金额', 'Amount', 'Transaction amount'],
    'inc': ['收入金额', '收入', '入账金额', 'Income', 'Credit', 'Money in'],
    'out': ['支出金额', '支出', '出账金额', 'Expense', 'Debit', 'Money out'],
    'dir': ['动账方向', '收支方向', '资金方向', '方向', '收/支', 'Direction', 'In/Out'],
    'bal': ['账户余额', '可用余额', '余额', 'Balance', 'Available balance'],
    'txid': ['动账流水号', '账务流水号', '交易流水号', '业务流水号', '流水号', 'Transaction ID', 'Reference ID', 'Reference'],
    'order': ['子订单号', '订单号', '商户订单号', 'Order ID', 'Order number'],
    'note': ['备注', '说明', '摘要', '业务描述', 'Remark', 'Note', 'Details'],
    'store': ['店铺', '店铺名称', 'Shop', 'Store'],
    'cur': ['币种', '币别', 'Currency'],
}
DR_ANCHORS = (['入账时间', '动账时间', '发生时间', '交易时间', '结算时间', '账单时间', '记账时间', '时间', '日期', 'Transaction time',
               'Settlement time', 'Payout date', 'Date', 'Time', 'Created time'],
              ['动账金额', '变动金额', '发生金额', '交易金额', '收支金额', '金额', 'Amount', 'Transaction amount', '收入金额', '收入', '入账金额',
               'Income', 'Credit', 'Money in', '支出金额', '支出', '出账金额', 'Expense', 'Debit', 'Money out'])
DIR_OUT = ['出', '支', 'Out', 'Debit', '减']
DIR_IN = ['入', '收', 'In', 'Credit', '加']
PJ_NAMES = ['结算货款', '平台扣费', '售后退款', '推广物流扣费', '其他扣款', '其他收入', '保证金', '提现', '充值转入', '不计']   # code 1..10, 0 未分类

# ---------------------------------------------------------------- 采购入库（按 SKU，按日或按月汇总一行；人民币）
N_CG = 300 if SMALL else 3000
CG1 = R0 + N_CG - 1
CG_SPEC = [('date', '日期★'), ('wh', '仓库\n（空＝第一个仓库）'), ('sup', '供应商★'), ('sku', 'SKU★\n（编码或商品名称）'), ('skuname', '商品名称'),
           ('qty', '数量★\n（退货填负数）'), ('amt', '金额★\n（含税；退货填负数）'), ('price', '单价'), ('co', '主体\n（按仓库）'),
           ('need', '要发票\n（空＝按供应商）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('wh_i', '仓库序'), ('co_i', '主体序'), ('sup_i', '供应商序'),
           ('sku_i', 'SKU序'), ('pk', '库存键'), ('wk', '仓库键'), ('need_u', '要票'), ('lk', '进价键'), ('err', '错')]
CGc = cols_of(CG_SPEC)
CG_INPUT = ['date', 'wh', 'sup', 'sku', 'qty', 'amt', 'need', 'note']
CG_HIDDEN = hidden_after(CG_SPEC, 'ok')

# ---------------------------------------------------------------- 库存调整（期初、盘盈、盘亏、报损、调拨、其他；按 SKU）
N_KC = 100 if SMALL else 2000
KC1 = R0 + N_KC - 1
KC_SPEC = [('date', '日期\n（期初不用填）'), ('wh', '仓库\n（空＝第一个仓库）'), ('sku', 'SKU★\n（编码或商品名称）'), ('skuname', '商品名称'),
           ('type', '类型★'), ('qty', '数量★'), ('amt', '金额\n（期初必填；空＝按当月加权单价）'), ('towh', '调入仓库\n（调拨才填）'),
           ('co', '主体\n（按仓库）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('wh_i', '仓库序'), ('co_i', '主体序'), ('sku_i', 'SKU序'), ('typ_i', '类型码'),
           ('tw_i', '调入仓库序'), ('tco_i', '调入主体'), ('sq', '数量(总)'), ('sqw', '数量(本仓)'), ('tq', '调入数量'), ('sa', '金额(正负)'),
           ('hasamt', '有金额'), ('pk', '库存键'), ('wk', '仓库键'), ('twk', '调入仓库键'), ('err', '错')]
KCc = cols_of(KC_SPEC)
KC_INPUT = ['date', 'wh', 'sku', 'type', 'qty', 'amt', 'towh', 'note']
KC_HIDDEN = hidden_after(KC_SPEC, 'ok')
KC_TYPES = ['期初', '盘盈', '盘亏', '报损', '调拨', '其他']

# ---------------------------------------------------------------- 资金台帐（所有账户混合登记，一笔一行；外币账户记原币）
N_ZJ = 500 if SMALL else 5000
ZJ1 = R0 + N_ZJ - 1
ZJ_SPEC = [('date', '日期★'), ('acct', '账户\n（空＝第一个账户）'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'),
           ('bal', '余额\n（这个账户记到这一行，原币）'), ('cur', '币种'), ('rate', '汇率\n（淡绿＝当月记账汇率）'),
           ('cat', '收支类别\n（淡绿＝自动，可改）'), ('store', '店铺'), ('party', '往来单位'), ('gco', '归属主体\n（淡绿＝按店铺、单位、账户）'),
           ('peer', '对方账户\n（内部转账才填）'), ('pamt', '对方金额\n（币种不一样才填）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('acc_i', '账户序'), ('aco_i', '账户主体'), ('cur_i', '币种序'),
           ('rt', '汇率(用)'), ('cat_i', '类别序'), ('ct', '类型'), ('s_i', '店铺序'), ('scur_i', '店铺币种'), ('p_i', '单位序'), ('peer_i', '对方账户序'),
           ('pco_i', '对方主体'), ('pcur_i', '对方币种'), ('gco_i', '归属主体序'), ('eff', '记账类型'), ('net', '净额(原币)'),
           ('cnet', '净额(人民币)'), ('pnet', '对方原币'), ('cpeer', '对方人民币'), ('samt', '店铺原币'), ('cstore', '店铺人民币'),
           ('fx', '实现汇兑'), ('fxco', '汇兑主体'), ('tq', '转过去的价值'), ('fa', '转出账户'), ('ta', '转入账户'), ('fo', '转出原币'),
           ('ti', '转入原币'), ('item', '利润表项目'), ('smk', '店月键'), ('err', '错')]
ZJc = cols_of(ZJ_SPEC)
ZJ_INPUT = ['date', 'acct', 'memo', 'inc', 'out', 'store', 'party', 'peer', 'pamt', 'note']
ZJ_CALC = ['rate', 'cat', 'gco']
ZJ_HIDDEN = hidden_after(ZJ_SPEC, 'ok')

# ---------------------------------------------------------------- 对账登记（银行、钱包余额，平台待结算，供应商对账单）
N_DZ = 60 if SMALL else 1000
DZ1 = R0 + N_DZ - 1
DZ_SPEC = [('date', '日期★'), ('acct', '账户\n（银行、钱包余额核对）'), ('store', '店铺\n（平台待结算核对）'), ('party', '供应商\n（应付核对）'),
           ('co', '主体\n（供应商才用；空＝全部）'), ('theirs', '对方余额★\n（对账单、平台显示的；原币）'), ('note', '备注'),
           ('obj', '对账对象'), ('ours', '我方余额\n（记到这一天）'), ('diff', '差额\n（我方－对方）'), ('cur', '币种'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('acc_i', '账户序'), ('s_i', '店铺序'), ('p_i', '单位序'),
           ('co_i', '主体序'), ('kind', '对象类'), ('bad', '有差额'), ('err', '错')]
DZc = cols_of(DZ_SPEC)
DZ_INPUT = ['date', 'acct', 'store', 'party', 'co', 'theirs', 'note']
DZ_HIDDEN = hidden_after(DZ_SPEC, 'ok')

# ---------------------------------------------------------------- 期初余额（开账那天：应付、其他往来、借款、店铺费用、内部往来、实收资本；人民币）
N_QC = 60 if SMALL else 300
QC1 = R0 + N_QC - 1
QC_SPEC = [('item', '项目★'), ('co', '主体★'), ('party', '往来单位'), ('amt', '金额★\n（人民币）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('it', '项目码'), ('co_i', '主体序'), ('p_i', '单位序'), ('err', '错')]
QCc = cols_of(QC_SPEC)
QC_INPUT = ['item', 'co', 'party', 'amt', 'note']
QC_HIDDEN = hidden_after(QC_SPEC, 'ok')
QC_ITEMS = ['应付账款', '其他往来', '短期借款', '店铺费用', '内部往来', '实收资本']     # code 1..6

# ---------------------------------------------------------------- 发票登记（一张一行，或者一个月汇总一行；人民币）
N_FP = 60 if SMALL else 2000
FP1 = R0 + N_FP - 1
FP_SPEC = [('date', '日期★'), ('dir', '方向★'), ('co', '主体\n（空＝按店铺、单位）'), ('store', '店铺\n（销项可填）'),
           ('party', '往来单位\n（进项填供应商）'), ('no', '发票号码'), ('cnt', '张数'), ('amt', '金额\n（不含税）'), ('tax', '税额'),
           ('total', '价税合计\n（淡绿＝金额＋税额）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('d_i', '方向码'), ('co_i', '主体序'), ('s_i', '店铺序'),
           ('p_i', '单位序'), ('tot', '价税合计(用)'), ('err', '错')]
FPc = cols_of(FP_SPEC)
FP_INPUT = ['date', 'dir', 'co', 'store', 'party', 'no', 'cnt', 'amt', 'tax', 'note']
FP_CALC = ['total']
FP_HIDDEN = hidden_after(FP_SPEC, 'ok')

# ---------------------------------------------------------------- 账单分类（关键词 → 项目；越下面的越优先）
N_FL = 80 if SMALL else 200
FL1 = R0 + N_FL - 1
FL_SPEC = [('plat', '平台\n（空＝所有平台）'), ('kw', '关键词★'), ('pj', '项目★'), ('note', '说明'), ('tip', '问题提示'),
           ('pf_i', '平台序'), ('pj_i', '项目码'), ('ok', '有效'), ('kwu', '关键词(用)')]
FLc = cols_of(FL_SPEC)
FL_INPUT = ['plat', 'kw', 'pj', 'note']
FL_HIDDEN = hidden_after(FL_SPEC, 'pf_i')
