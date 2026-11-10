"""A107 (九家超市：银豹收银；统一录入、分店核算、总部费用分摊) — sheet names, capacities and column letters of the entry book.
Every list sheet: title row 1, note row 2, header row 3, data from row 4 (R0). Columns are (key, header) lists; the letters are
given out in order, the hidden helper columns come after the visible ones. The four 银豹 export sheets (销售汇总, 支付方式,
分类销售, 进货单) take the export pasted as it is from A4; their own columns start right after the paste area."""

ENTRY_FILE = 'A107-1_录入本.xlsx'
REPORT_FILE = 'A107-2_报表本.xlsx'
CO = 'A107'

JC = '基础资料'
HS = '核算设置'
LB = '收支类别'
WL = '往来单位'
QC = '期初余额'
ZJ = '资金流水'
SK = '销售汇总'
ZF = '支付方式'
FL = '分类销售'
JH = '进货单'
LY = '联营结算'
DZ = '供应商对账'
DB = '店间调拨'
BS = '商品报损'
KC = '库存调整'
YK = '月末库存'
FY = '费用登记'
YG = '员工'
GZ = '工资表'
GD = '固定资产'
TX = '长期待摊'
MSG = '提示文字'
ENTRY_SHEETS = [JC, HS, LB, WL, QC, ZJ, SK, ZF, FL, JH, LY, DZ, DB, BS, KC, YK, FY, YG, GZ, GD, TX, MSG]

R0 = 4                   # first data row of the list sheets (header on row 3)
N_ST = 12                # store slots (门店 1..12); 总部 = unit 13
HQ = N_ST + 1
PUB = '总部'
TOT = '合计'
FAR = 99999
WIN = 36                 # months from 开账 covered by the 库存底稿 / 分摊底稿 windows (报表本)


def _letters(n, start=1):
    out = []
    for i in range(start, start + n):
        s_, k = '', i
        while k:
            k, rem = divmod(k - 1, 26)
            s_ = chr(65 + rem) + s_
        out.append(s_)
    return out


def L(i):
    return _letters(1, i)[0]


def cols_of(spec, start=1):
    """(key, header) list -> {key: column letter}, in order from column `start` (a number)"""
    return dict(zip([k for k, _ in spec], _letters(len(spec), start)))


def col_no(letter):
    n = 0
    for ch in letter:
        n = n * 26 + ord(ch) - 64
    return n


# ---------------------------------------------------------------- 基础资料
SET = dict(name=5, open=6, maker=7, ly=8, alloc=9, poscost=10)
SET_LABELS = {'name': '公司名称（报表抬头）', 'open': '开账日期（从这一天开始用这套帐）', 'maker': '制表人',
              'ly': '联营收入确认（总额法／净额法）', 'alloc': '总部费用分摊（按销售额／按比例）', 'poscost': '银豹的销售成本（用／不用）'}
LY_MODES = ['总额法', '净额法']
ALLOC_MODES = ['按销售额', '按比例']
POSCOST_MODES = ['用', '不用']
ST0, ST1 = 5, 4 + N_ST                     # 门店 rows 5..16; the positional list (门店位) and the compact list go to row 17 (总部)
ST_SPEC = [('name', '门店名称'), ('ybname', '银豹门店名称\n（空＝跟门店名称一样）'), ('ybno', '银豹门店编号'),
           ('inv0', '开账库存\n（成本金额）'), ('margin', '预估毛利率\n（没有月末库存、\n银豹成本时用）'), ('weight', '分摊权重\n（比例表\n没填时用）'),
           ('area', '营业面积\n（㎡）'), ('note', '备注'), ('tip', '提示'),
           ('pos', '门店位'), ('ke', '累计'), ('list', '门店清单'), ('nokey', '编号键'), ('ybkey', '银豹名(用)'), ('w_u', '权重(用)')]
ST_INPUT = ['name', 'ybname', 'ybno', 'inv0', 'margin', 'weight', 'area', 'note']
ST_HIDDEN = ['pos', 'ke', 'list', 'nokey', 'ybkey', 'w_u']
HID0 = 23                                  # W: hidden helper columns of 基础资料 (right of the 分摊比例 table, which uses D..T)
STc = {**cols_of([x for x in ST_SPEC if x[0] not in ST_HIDDEN], 4),      # D..L
       **cols_of([x for x in ST_SPEC if x[0] in ST_HIDDEN], HID0)}       # W..AB
ACC0, ACC1 = 21, 50                        # 资金账户 rows (30)
ACC_SPEC = [('name', '账户名称'), ('type', '类型'), ('unit', '所属\n（门店或总部）'), ('open', '期初余额\n（开账那天）'), ('bal', '当前余额'),
            ('note', '备注'), ('tip', '提示'), ('unit_i', '所属序'), ('first', '第一个')]
ACC_HIDDEN = ['unit_i', 'first']
ACCc = {**cols_of([x for x in ACC_SPEC if x[0] not in ACC_HIDDEN], 4),   # D..J
        **cols_of([x for x in ACC_SPEC if x[0] in ACC_HIDDEN], HID0 + len(ST_HIDDEN))}   # AC..AD
ACC_TYPES = ['银行', '现金', '微信', '支付宝', '收款平台', '个人代付', '其他']
RT0, RT1 = 55, 64                          # 分摊比例 rows (10)
RTc = dict(start='D', note='Q', tip='R', mi='S', sum='T')   # E..P = the 12 stores


def rt_col(k):
    return L(4 + k)                        # store k (1..12) -> E..P


# ---------------------------------------------------------------- 核算设置
CH0 = 5
N_CH = 12                                  # 11 渠道 + 未分渠道 (always the last one)
CH1 = CH0 + N_CH - 1
CHc = dict(name='A', mode='B', acct='C', rate='D', note='E', mode_i='F')
CH_MODES = ['到账', '冲预收', '记费用', '记应收']          # codes 1..4
MAP0, MAP1 = 5, 64                         # 银豹支付方式 → 渠道 (60 names)
MAPc = dict(name='H', ch='I', tip='J', ch_i='K')
DED0 = 5
DEDc = dict(name='M', mode='N', note='O', mode_i='P')
DED_MODES = ['冲减成本', '其他业务收入', '冲减费用', '其他收入', '质保金']   # codes 1..5
DED_ITEMS = ['新品费', '转场费', '后台返点', '发票代扣', '堆头及端架', '店庆、节庆费', '合作费/入场费', '促管费', 'DM宣传费', '水电费', '质保金',
             '其他应扣款', '负毛利冲平', '付款抹零']
DED1 = DED0 + len(DED_ITEMS) - 1

# ---------------------------------------------------------------- 收支类别
LB1 = 83                                   # 80 categories
LB_SPEC = [('name', '类别'), ('type', '类型'), ('note', '说明'), ('tip', '问题提示'), ('tc', '类型码'), ('line', '利润表行'), ('rank', '同类第几')]
LBc = cols_of(LB_SPEC)
LB_HIDDEN = ['tc', 'line', 'rank']
LB_TYPES = ['收入', '费用', '收银到账', '付款', '收款', '预收款', '资产购置', '资产处置', '借入', '还款', '往来', '股东投入', '分红', '内部转账',
            '发工资', '缴社保个税']        # codes 1..16; 99 = 待查
TC = {t: i + 1 for i, t in enumerate(LB_TYPES)}
DC = 99
N_EXP, N_INC = 24, 6                       # 利润表 slots: 费用 1..24 (+25 其他), 收入 101..106 (+107 其他)

# ---------------------------------------------------------------- 往来单位
WL1 = 803                                  # 800 parties
WL_SPEC = [('code', '编码\n（银豹供应商编码）'), ('name', '名称'), ('kind', '类型'), ('mode', '经营方式'), ('days', '账期（天）'),
           ('rate', '扣点率\n（联营）'), ('ar0', '期初应收'), ('ap0', '期初应付'), ('ot0', '期初其他往来\n（＋对方欠／－欠对方）'),
           ('contact', '联系人'), ('phone', '电话'), ('note', '备注'), ('tip', '问题提示'), ('first', '第一个'), ('codek', '编码键')]
WLc = cols_of(WL_SPEC)
WL_INPUT = ['code', 'name', 'kind', 'mode', 'days', 'rate', 'ar0', 'ap0', 'ot0', 'contact', 'phone', 'note']
WL_HIDDEN = ['first', 'codek']
WL_KINDS = ['供应商', '客户', '员工', '个人', '其他']
SUP_MODES = ['购销', '联营', '代销']
POS_AR = '收银赊账'

# ---------------------------------------------------------------- 期初余额（按门店、总部）
QC_ITEMS = [('待到账营业款', '借'), ('会员储值余额', '贷'), ('购物卡券余额', '贷'), ('短期借款', '贷'), ('应付职工薪酬', '贷'),
            ('代扣社保个税', '贷'), ('实收资本', '贷')]
QC0 = R0
QC1 = QC0 + len(QC_ITEMS) - 1


def qc_col(u):
    return L(2 + u)                        # unit u (1..13) -> C..O


QC_TOT, QC_NOTE = 'P', 'Q'
QC_SUM0 = QC1 + 4                          # 开账汇总 rows
QC_SUM_LINES = ['资金账户期初（个人代付为负）', '库存商品（开账库存）', '固定资产净值（开账时）', '长期待摊未摊（开账时）',
                '往来单位期初（应收－应付＋其他，算总部）', '上面期初余额：借方－贷方（不含实收资本）', '减：实收资本']
QC_RE = QC_SUM0 + len(QC_SUM_LINES)        # ＝未分配利润（倒算）

# ---------------------------------------------------------------- 资金流水
ZJ1 = 6003
ZJ_SPEC = [('date', '日期'), ('acct', '账户'), ('store', '门店\n（淡绿＝\n账户所属）'), ('cat', '类别'), ('party', '往来单位'),
           ('ch', '收银渠道\n（收银到账才填）'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'), ('fee', '手续费\n（收银到账扣的）'),
           ('peer', '对方账户\n（内部转账）'), ('person', '经办人'), ('doc', '单据号'), ('note', '备注'), ('bal', '本账户余额'), ('tip', '问题提示'),
           ('acct_i', '账户序'), ('st', '店序'), ('cat_i', '类别序'), ('ct', '类型码'), ('line', '利润表行'), ('party_i', '往来序'),
           ('ch_i', '渠道序'), ('peer_i', '对方序'), ('ym', '年月'), ('net', '净额'), ('fee_n', '手续费(数)'), ('gr', '到账(含手续费)')]
ZJc = cols_of(ZJ_SPEC)
ZJ_INPUT = ['date', 'acct', 'cat', 'party', 'ch', 'memo', 'inc', 'out', 'fee', 'peer', 'person', 'doc', 'note']
ZJ_HIDDEN = ['acct_i', 'st', 'cat_i', 'ct', 'line', 'party_i', 'ch_i', 'peer_i', 'ym', 'net', 'fee_n', 'gr']

# ---------------------------------------------------------------- 银豹导出贴上的表：通用
N_HDR = 300              # header rows (pastes) per sheet


def paste_layout(last_paste, spec, hspec):
    """paste area A..last_paste, one empty column (the 'missing' position), then the sheet's own columns, an empty column,
    then the header table (one row per header found)"""
    miss = col_no(last_paste) + 1
    c = cols_of(spec, miss + 1)
    h = cols_of(hspec, miss + 1 + len(spec) + 1)
    return miss, c, h


PASTE_HIDDEN = [('is_hdr', '是表头'), ('hk', '第几个表头'), ('st_c', '门店(沿用)'), ('d_c', '日期(沿用)'), ('nm', '门店名(原)'),
                ('no', '门店编号(原)'), ('d_raw', '日期(原)'), ('st', '店序'), ('ym', '年月'), ('tot', '合计行')]
PASTE_IN = [('st_in', '门店\n（导出没有\n门店栏才填）'), ('d_in', '日期\n（导出没有\n日期栏才填）')]

# ---- 销售汇总（银豹「销售汇总」按门店按天：销售额、优惠、退货、实收、成本、单数、会员充值）
SK1 = 4003
SK_LAST = 'AH'
SK_SPEC = PASTE_IN + [('st_name', '门店（认出的）'), ('date', '日期（认出的）'), ('rev', '营业收入'), ('cost', '销售成本\n（银豹）'),
                      ('cnt', '单数'), ('topup', '会员充值'), ('use', '计入'), ('tip', '问题提示')] + PASTE_HIDDEN + \
          [('sales', '销售额'), ('disc', '优惠'), ('ret', '退货')]
SK_HSPEC = [('h_row', '表头行'), ('p_store', '门店栏'), ('p_no', '门店编号栏'), ('p_date', '日期栏'), ('p_sales', '销售额栏'),
            ('p_disc', '优惠栏'), ('p_ret', '退货栏'), ('p_rev', '实收栏'), ('p_cost', '成本栏'), ('p_gp', '毛利栏'), ('p_cnt', '单数栏'),
            ('p_topup', '充值栏')]
SK_MISS, SKc, SKh = paste_layout(SK_LAST, SK_SPEC, SK_HSPEC)

# ---- 支付方式（银豹「支付方式汇总」：一行一种支付方式；门店、日期在导出里没有就在右边填）
ZF1 = 2003
ZF_LAST = 'T'
ZF_SPEC = PASTE_IN + [('st_name', '门店（认出的）'), ('date', '日期（认出的）'), ('method', '支付方式'), ('ch', '归到渠道'), ('amt', '金额'),
                      ('use', '计入'), ('tip', '问题提示')] + PASTE_HIDDEN + [('ch_i', '渠道序'), ('mode', '方式码'), ('key', '查重键')]
ZF_HSPEC = [('h_row', '表头行'), ('p_method', '支付方式栏'), ('p_net', '实收栏'), ('p_gross', '金额栏'), ('p_refund', '退款栏'),
            ('p_store', '门店栏'), ('p_no', '门店编号栏'), ('p_date', '日期栏')]
ZF_MISS, ZFc, ZFh = paste_layout(ZF_LAST, ZF_SPEC, ZF_HSPEC)

# ---- 分类销售（银豹「商品分类销售汇总」：一行一个分类）
FL1 = 2003
FL_LAST = 'T'
FL_SPEC = PASTE_IN + [('st_name', '门店（认出的）'), ('date', '日期（认出的）'), ('cat', '分类'), ('qty', '销售数量'), ('amt', '销售额'),
                      ('cost', '成本'), ('use', '计入'), ('tip', '问题提示')] + PASTE_HIDDEN + \
          [('cat_i', '分类序'), ('first', '第一个'), ('ck', '分类累计')]
FL_HSPEC = [('h_row', '表头行'), ('p_cat', '分类栏'), ('p_qty', '数量栏'), ('p_amt', '销售额栏'), ('p_cost', '成本栏'), ('p_gp', '毛利栏'),
            ('p_store', '门店栏'), ('p_no', '门店编号栏'), ('p_date', '日期栏')]
FL_MISS, FLc, FLh = paste_layout(FL_LAST, FL_SPEC, FL_HSPEC)

# ---- 进货单（银豹「进货单／收货单」：一行一张单或一个商品；退货单记负数）
JH1 = 4003
JH_LAST = 'AD'
JH_SPEC = PASTE_IN + [('sup_pick', '供应商\n（手选；\n空＝自动认）'), ('st_name', '门店（认出的）'), ('date', '日期（认出的）'),
                      ('doc', '单号'), ('sup', '供应商（认出的）'), ('amt', '金额\n（退货为负）'), ('use', '计入'), ('tip', '问题提示')] + \
          PASTE_HIDDEN + [('party_i', '往来序'), ('key', '查重键'), ('bad', '作废')]
JH_HSPEC = [('h_row', '表头行'), ('p_doc', '单号栏'), ('p_store', '门店栏'), ('p_no', '门店编号栏'), ('p_sup', '供应商栏'),
            ('p_supcode', '供应商编码栏'), ('p_date', '日期栏'), ('p_amt', '金额栏'), ('p_type', '类型栏'), ('p_status', '状态栏'),
            ('p_item', '商品栏'), ('p_qty', '数量栏')]
JH_MISS, JHc, JHh = paste_layout(JH_LAST, JH_SPEC, JH_HSPEC)

# header names the formulas look for (first one found wins); anchors decide which rows are header rows
HDR = {
    'store': ['门店', '门店名称', '店铺', '店铺名称', '店名', '分店', '分店名称', '机构名称'],
    'no': ['门店编号', '门店编码', '店号', '分店编号', '机构编号'],
    'date': ['日期', '营业日期', '销售日期', '统计日期', '交易日期', '业务日期', '时间'],
    'sales': ['销售额', '销售金额', '商品销售额', '应收金额', '原价金额', '销售总额'],
    'disc': ['优惠金额', '优惠', '折扣金额', '让利金额', '折让金额', '优惠合计'],
    'ret': ['退货金额', '退款金额', '退货额', '退货', '退款'],
    'rev': ['实收金额', '实收', '营业额', '净销售额', '销售净额', '实收合计'],
    'cost': ['销售成本', '成本', '成本金额', '进价成本', '商品成本'],
    'gp': ['毛利', '毛利额', '销售毛利', '利润'],
    'cnt': ['单数', '客单数', '交易笔数', '销售单数', '订单数', '交易单数', '来客数'],
    'topup': ['会员充值', '充值金额', '储值充值', '会员充值金额', '充值'],
    'method': ['支付方式', '付款方式', '收款方式', '支付类型', '结算方式', '支付名称'],
    'net': ['实收金额', '实收', '净收款', '净额', '净收入', '合计金额', '合计'],
    'gross': ['金额', '收款金额', '支付金额', '交易金额', '销售金额', '总金额'],
    'refund': ['退款金额', '退款', '退货金额'],
    'cat': ['分类', '分类名称', '商品分类', '品类', '类别', '大类', '商品类别'],
    'qty': ['销售数量', '数量', '销量'],
    'amt_fl': ['销售额', '销售金额', '实收金额', '实收', '金额'],
    'doc': ['单号', '单据号', '进货单号', '单据编号', '采购单号', '入库单号', '收货单号'],
    'store_jh': ['门店', '门店名称', '收货门店', '进货门店', '仓库', '收货仓库'],
    'sup': ['供应商', '供应商名称', '供货商', '供货单位'],
    'supcode': ['供应商编码', '供应商编号', '供货商编码'],
    'date_jh': ['进货日期', '单据日期', '日期', '入库日期', '收货日期', '审核日期', '制单日期', '业务日期'],
    'amt_jh': ['进货金额', '单据金额', '金额', '合计金额', '进价金额', '采购金额', '入库金额', '总金额', '小计'],
    'type': ['单据类型', '类型', '业务类型'],
    'status': ['状态', '单据状态', '审核状态'],
    'item': ['商品名称', '商品', '品名'],
    'qty_jh': ['数量', '进货数量'],
}
ANCHORS = {
    SK: (['实收金额', '实收', '销售额', '销售金额', '营业额'], ['日期', '营业日期', '销售日期', '门店', '门店名称']),
    ZF: (['支付方式', '付款方式', '收款方式', '支付类型', '结算方式'], ['金额', '实收金额', '收款金额', '支付金额', '交易金额', '合计金额',
                                                                  '销售金额', '实收']),
    FL: (['分类', '分类名称', '商品分类', '品类', '类别'], ['销售额', '销售金额', '实收金额', '金额']),
    JH: (['供应商', '供应商名称', '供货商'], ['进货金额', '单据金额', '金额', '合计金额', '进价金额', '采购金额', '入库金额']),
}
BAD_STATUS = ['作废', '未审核', '草稿', '取消', '待审核']

# ---------------------------------------------------------------- 联营结算（手填）
LY1 = 1003
LY_SPEC = [('date', '结算日期'), ('store', '门店'), ('party', '专柜（供应商）'), ('d0', '期间起'), ('d1', '期间止'), ('sales', '销售额'),
           ('rate', '扣点率\n（淡绿＝往来单位的）'), ('comm', '扣点金额\n（淡绿＝销售额×扣点率）'), ('fees', '其他扣费\n（租金、管理费等）'),
           ('ret', '返还金额\n（应付专柜）'), ('doc', '结算单号'), ('note', '备注'), ('tip', '问题提示'),
           ('st', '店序'), ('party_i', '往来序'), ('dd', '入账日'), ('ym', '年月'), ('use', '计入'), ('s_u', '销售额(用)'), ('c_u', '扣点(用)'),
           ('r_u', '返还(用)')]
LYc = cols_of(LY_SPEC)
LY_INPUT = ['date', 'store', 'party', 'd0', 'd1', 'sales', 'fees', 'doc', 'note']
LY_CALC = ['rate', 'comm']
LY_HIDDEN = ['st', 'party_i', 'dd', 'ym', 'use', 's_u', 'c_u', 'r_u']

# ---------------------------------------------------------------- 供应商对账（扣点、返利、费用；手填）
DZ0, DZ1 = 5, 1004       # row 3 = 处理方式, row 4 = 表头
DZ_SPEC = ([('date', '对账日期'), ('store', '门店\n（空＝总部）'), ('period', '账期'), ('party', '供应商'), ('sales', '销售金额\n（联营）'),
            ('due', '应付金额')] + [(f'd{i + 1}', n) for i, n in enumerate(DED_ITEMS)] +
           [('total', '扣款合计'), ('pay', '实付金额'), ('status', '账单状态'), ('paydate', '付款日期'), ('note', '备注'), ('tip', '问题提示'),
            ('st', '店序'), ('party_i', '往来序'), ('ym', '年月'), ('cost', '冲减成本'), ('other', '其他业务收入'), ('exp', '冲减费用'),
            ('oinc', '其他收入'), ('dep', '质保金'), ('okt', '冲应付合计')])
DZc = cols_of(DZ_SPEC)
DZ_HIDDEN = ['st', 'party_i', 'ym', 'cost', 'other', 'exp', 'oinc', 'dep', 'okt']
DZ_STATUS = ['已对账待付款', '已付款', '部分付款', '有争议']

# ---------------------------------------------------------------- 店间调拨、商品报损、库存调整、月末库存
DB1 = 1003
DB_SPEC = [('date', '调拨日期'), ('doc', '单号'), ('out', '调出门店'), ('inn', '调入门店'), ('sku', '商品编码'), ('item', '商品名称'),
           ('qty', '数量'), ('amt', '成本金额'), ('note', '备注'), ('tip', '问题提示'),
           ('out_st', '调出序'), ('in_st', '调入序'), ('ym', '年月'), ('val', '金额(用)')]
DBc = cols_of(DB_SPEC)
DB_HIDDEN = ['out_st', 'in_st', 'ym', 'val']
BS1 = 1003
BS_SPEC = [('date', '报损日期'), ('doc', '单号'), ('store', '门店'), ('sku', '商品编码'), ('item', '商品名称'), ('qty', '数量'),
           ('amt', '成本金额'), ('reason', '报损原因'), ('note', '备注'), ('tip', '问题提示'), ('st', '店序'), ('ym', '年月'), ('val', '金额(用)')]
BSc = cols_of(BS_SPEC)
BS_HIDDEN = ['st', 'ym', 'val']
KC1 = 503
KC_SPEC = [('date', '日期'), ('store', '门店'), ('kind', '类型'), ('party', '供应商\n（漏录进货）'), ('amt', '金额'), ('memo', '说明'),
           ('handler', '经办人'), ('tip', '问题提示'), ('st', '店序'), ('ym', '年月'), ('delta', '库存增减'), ('party_i', '往来序'),
           ('lou', '漏录(用)')]
KCc = cols_of(KC_SPEC)
KC_HIDDEN = ['st', 'ym', 'delta', 'party_i', 'lou']
KC_KINDS = ['盘盈', '盘亏', '漏录进货', '其他调整']
YK1 = 503
YK_SPEC = [('store', '门店'), ('month', '月份\n（填那个月哪天都可以）'), ('amt', '月末库存金额\n（成本）'), ('src', '来源'), ('note', '备注'),
           ('tip', '问题提示'), ('st', '店序'), ('ym', '年月'), ('use', '计入'), ('amt_u', '金额(用)')]
YKc = cols_of(YK_SPEC)
YK_HIDDEN = ['st', 'ym', 'use', 'amt_u']
YK_SRC = ['银豹库存', '盘点']

# ---------------------------------------------------------------- 费用登记（发生了还没付、要分摊到几个月的费用；也可以登记应收的收入）
FY1 = 3003
FY_SPEC = [('date', '日期'), ('store', '门店\n（空＝总部）'), ('cat', '类别'), ('amt', '金额'), ('months', '摊销月数\n（空＝1，当月全算）'),
           ('start', '摊销起始月\n（空＝日期那个月）'), ('party', '往来单位\n（欠谁／谁欠）'), ('handler', '经办人'), ('memo', '摘要'),
           ('doc', '单据号'), ('note', '备注'), ('mamt', '每月金额'), ('tip', '问题提示'),
           ('st', '店序'), ('cat_i', '类别序'), ('ct', '类型码'), ('line', '利润表行'), ('party_i', '往来序'), ('dm', '登记月序'),
           ('s', '起始月序'), ('e', '结束月序'), ('mamt_u', '每月(用)'), ('amt_u', '金额(用)'), ('ym', '年月')]
FYc = cols_of(FY_SPEC)
FY_INPUT = ['date', 'store', 'cat', 'amt', 'months', 'start', 'party', 'handler', 'memo', 'doc', 'note']
FY_HIDDEN = ['st', 'cat_i', 'ct', 'line', 'party_i', 'dm', 's', 'e', 'mamt_u', 'amt_u', 'ym']

# ---------------------------------------------------------------- 员工、工资表
YG1 = 403
YG_SPEC = [('name', '姓名'), ('store', '门店\n（门店／总部）'), ('post', '岗位'), ('state', '状态\n（在职／离职）'), ('start', '入职日期'),
           ('end', '离职日期'), ('base', '基本工资'), ('allow', '岗位津贴'), ('soc_p', '个人社保'), ('fund_p', '个人公积金'),
           ('soc_c', '公司社保'), ('fund_c', '公司公积金'), ('bank', '工资卡'), ('note', '备注'), ('tip', '问题提示'),
           ('st', '店序'), ('ke', '累计'), ('list', '员工清单')]
YGc = cols_of(YG_SPEC)
YG_INPUT = ['name', 'store', 'post', 'state', 'start', 'end', 'base', 'allow', 'soc_p', 'fund_p', 'soc_c', 'fund_c', 'bank', 'note']
YG_HIDDEN = ['st', 'ke', 'list']
GZ1 = 4003
GZ_SPEC = [('month', '工资月份\n（填那个月哪天都可以）'), ('emp', '姓名'), ('store', '门店\n（淡绿＝员工表的）'), ('days', '应出勤\n天数'),
           ('act', '实际出勤\n天数'), ('base', '基本工资'), ('allow', '岗位津贴'), ('ot', '加班费'), ('bonus', '提成奖金'), ('other', '其他补贴'),
           ('absent', '缺勤扣款\n（淡绿＝按天算）'), ('ded', '其他扣款'), ('gross', '应发工资'), ('soc_p', '个人社保'), ('fund_p', '个人公积金'),
           ('tax', '个税\n（淡绿＝估算）'), ('net', '实发工资'), ('soc_c', '公司社保'), ('fund_c', '公司公积金'), ('note', '备注'), ('tip', '问题提示'),
           ('emp_i', '员工序'), ('st', '店序'), ('ym', '年月'), ('ok', '有效'), ('cost', '人工成本'), ('wh', '代扣代缴'), ('net_u', '实发(用)')]
GZc = cols_of(GZ_SPEC)
GZ_INPUT = ['month', 'emp', 'days', 'act', 'ot', 'bonus', 'other', 'ded', 'note']
GZ_CALC = ['store', 'base', 'allow', 'absent', 'soc_p', 'fund_p', 'tax', 'soc_c', 'fund_c']
GZ_HIDDEN = ['emp_i', 'st', 'ym', 'ok', 'cost', 'wh', 'net_u']
TAX_FREE = 5000          # 个税起征点（每月）
TAX_BRACKETS = [(0.03, 0), (0.1, 210), (0.2, 1410), (0.25, 2660), (0.3, 4410), (0.35, 7160), (0.45, 15160)]

# ---------------------------------------------------------------- 固定资产、长期待摊
GD1 = 203
GD_SPEC = [('no', '资产编号'), ('store', '门店\n（门店／总部）'), ('name', '资产名称'), ('kind', '类别'), ('buy', '购置日期'), ('cost', '原值'),
           ('salv_rate', '净残值率'), ('years', '折旧年限\n（年）'), ('pre', '开账前已提\n（空＝自动）'), ('disp', '处置日期'),
           ('disp_amt', '处置价款'), ('note', '备注'), ('mdep', '月折旧额'), ('tip', '问题提示'),
           ('st', '店序'), ('salv', '净残值'), ('s0', '起提序'), ('base', '开账时已提'), ('s1', '开账后起提'), ('n', '要提月数'),
           ('last', '末月序'), ('adj', '末月差额'), ('end', '止提序'), ('di', '处置序'), ('cum_disp', '处置时累计'), ('acq', '购置序'),
           ('open', '开账前有'), ('onet', '开账时净值')]
GDc = cols_of(GD_SPEC)
GD_INPUT = ['no', 'store', 'name', 'kind', 'buy', 'cost', 'salv_rate', 'years', 'pre', 'disp', 'disp_amt', 'note']
GD_HIDDEN = ['st', 'salv', 's0', 'base', 's1', 'n', 'last', 'adj', 'end', 'di', 'cum_disp', 'acq', 'open', 'onet']
GD_KINDS = ['货架', '冷柜冷库', '收银设备', '电器设备', '车辆', '装修设备', '其他']
TX1 = 103
TX_SPEC = [('no', '编号'), ('store', '门店\n（门店／总部）'), ('name', '项目名称'), ('cost', '原值'), ('start', '开始摊销\n月份'),
           ('months', '摊销月数'), ('pre', '开账前已摊\n（空＝自动）'), ('note', '备注'), ('mamt', '月摊销额'), ('tip', '问题提示'),
           ('st', '店序'), ('s0', '起摊序'), ('base', '开账时已摊'), ('s1', '开账后起摊'), ('n', '要摊月数'), ('last', '末月序'),
           ('adj', '末月差额'), ('acq', '发生序'), ('open', '开账前有'), ('onet', '开账时未摊')]
TXc = cols_of(TX_SPEC)
TX_INPUT = ['no', 'store', 'name', 'cost', 'start', 'months', 'pre', 'note']
TX_HIDDEN = ['st', 's0', 'base', 's1', 'n', 'last', 'adj', 'acq', 'open', 'onet']
