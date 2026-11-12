"""A079 (三家超市统一录入、分店核算) — sheet names, capacities and column letters of the entry book."""
from openpyxl.utils import get_column_letter as _CL, column_index_from_string as _CI

ENTRY_FILE = 'A079-1_录入本.xlsx'
REPORT_FILE = 'A079-2_报表本.xlsx'
CO = 'A079'

JC = '基础资料'
HS = '核算设置'
LB = '收支类别'
WL = '往来单位'
QW = '期初往来'
QC = '期初余额'
ZJ = '资金流水'
SK = '收银汇总'
JH = '购销进货'
LY = '联营结算'
DZ = '供应商对账'
DB = '店间调拨'
PY = '盘盈盘亏'
BS = '商品损耗'
KC = '库存调整'
LQ = '商品领用'
YK = '月末库存'
GZ = '挂账登记'
GD = '固定资产'
TX = '长期待摊'
MSG = '提示文字'
ENTRY_SHEETS = [JC, HS, LB, WL, QW, QC, ZJ, SK, JH, LY, DZ, DB, PY, BS, KC, LQ, YK, GZ, GD, TX, MSG]

N_ST = 3                 # 门店数（报表按 3 家店排版）
R0 = 4                   # first data row of the list sheets (header on row 3)
PUB = '公共'             # 门店栏填「公共」＝几家店一起承担，按比例分
FAR = 99999

# ---- 基础资料
SET = dict(name=5, open=6, ly=7, maker=8)       # 公司设置 A/B
LY_MODES = ['总额法', '净额法']                    # 联营收入：总额（收银全额算收入、返还算成本）/ 净额（只算扣点）
ST0 = 5                                          # 门店 rows 5..7
STc = dict(name='D', code='E', sysno='F', sysname='G', inv0='H', margin='I', ratio='J', note='K')
ACC0, ACC1 = 5, 24
ACC_TOTAL = ACC1 + 1
ACCc = dict(name='M', type='N', o1='O', o2='P', o3='Q', open='R', bal='S', note='T')
ACC_TYPES = ['银行', '现金', '微信', '支付宝', '收款平台', '个人代付', '其他']

# ---- 核算设置：结算渠道（收银汇总的付款方式归到哪个渠道、怎么记）、供应商扣款项目
CH0 = 5
CHc = dict(name='A', mode='B', acct='C', rate='D', cols='E', note='F')
CH_MODES = ['到账', '冲预收', '记费用', '记应收']
DED0 = 5
DEDc = dict(name='H', mode='I', note='J')
DED_MODES = ['冲减成本', '其他业务收入', '冲减费用', '其他收入', '质保金']
STL0 = 5                 # 门店下拉（三家店＋公共）L5:L8
STLc = 'L'
# 库存调整类型（系统导出的「类型」怎么记：增加＝库存加、减少＝库存减、按正负＝照导出的金额正负）
KT0, KT1 = 5, 24
KTc = dict(name='N', dir='O', note='P')
KT_DIRS = ['增加', '减少', '按正负']
KT_MISSED = '漏录进货'   # 这个类型：库存增加、应付增加，右边要填供应商

# ---- 收支类别
LB1 = 83
LBc = dict(name='A', type='B', p1='C', p2='D', p3='E', note='F', tip='G', typ_u='H', key='I', w1='J', w2='K', w3='L')
LB_TYPES = ['收入', '费用', '收银到账', '付款', '收款', '预收款', '资产购置', '资产处置', '借入', '还款', '往来', '股东投入', '分红', '内部转账']
PL_TYPES = ['收入', '费用']

# ---- 往来单位
WL1 = 603
WLc = dict(code='A', name='B', kind='C', mode='D', days='E', rate='F', contact='G', phone='H', note='I', tip='J')
WL_KINDS = ['供应商', '客户', '员工', '个人', '其他']
SUP_MODES = ['购销', '联营', '代销']

# ---- 期初往来（开账那天每家店跟每个单位的余额）
QW1 = 403
QWc = dict(store='A', party='B', ar='C', ap='D', ot='E', note='F', tip='G')

# ---- 期初余额（其他项目，按店）
QC_ITEMS = [('待到账营业款', '借'), ('其他应收款', '借'), ('预付账款', '借'), ('短期借款', '贷'), ('应付职工薪酬', '贷'), ('应交税费', '贷'),
            ('其他应付款', '贷'), ('预收账款-储值卡', '贷'), ('预收账款-零钱包', '贷'), ('预收账款-购物券', '贷'), ('实收资本', '贷')]
QC0 = R0
QC1 = QC0 + len(QC_ITEMS) - 1
QCc = dict(item='A', side='B', s1='C', s2='D', s3='E', total='F', note='G')
QC_SUM0 = 4              # 开账汇总 I..M, rows 4..
QC_RE = 10               # 期初余额!J10:L10 = 各店开账未分配利润（倒算）

# ---- 资金流水
ZJ1 = 5003
ZJc = dict(date='A', store='B', acct='C', cat='D', party='E', ch='F', bd0='G', bd1='H', person='I', handler='J', memo='K',
           inc='L', out='M', fee='N', peer='O', peer_st='P', doc='Q', note='R',
           bal='S', tip='T', type='U', ym='V', net='W', s1='X', s2='Y', s3='Z', a1='AA', a2='AB', a3='AC', peer_ok='AD', fee_n='AE', pst='AF')

# ---- 收银汇总（系统导出整张贴，A..BE；右边是自动的）
SK1 = 1603                # 三家店一年约 1300 行（每天一行，加上每次贴的标题、表头、合计）
SK_LAST_PASTE = 'BE'
SK_EMPTY_COL = 58        # BF: always empty (missing headers point here)
SKc = dict(is_hdr='BG', store='BH', date='BI', ym='BJ', use='BK', g0='BL')          # BL..BX: 13 channels
SK_AFTER = dict(wallet_in='BY', topup='BZ', rev='CA', chk='CB', tip='CC')
SK_POS_ROW = 2           # row 2 holds the header positions (from the first header row)
SK_POS0 = 'CE'           # positions CE2.. (labels on row 1); CD2 = index of the first header row

# ---- 购销进货（系统《供应商应付款明细报表》整张贴 A..L；N 门店、O 入账日期 手填）
JH1 = 3003                # 三家店一年约 2700 行（每月每店一张，约 70 个供应商小计）
JH_LAST_PASTE = 'L'
JH_EMPTY_COL = 13        # M
JHc = dict(store_in='N', date_in='O', is_hdr='P', batch='Q', pend='R', store='S', kind='T', use='U', code='V', sup='W', amt='X', d='Y', ym='Z',
           key='AA', a1='AB', a2='AC', a3='AD', paid='AE', tip='AF')
JH_POS0 = 'AH'           # AG2 = first header row, AH2.. positions
JH_FIELDS = ['行号', '供应商', '供应商名称', '单号', '单据金额', '已付金额', '应付款日期']

# ---- 联营结算（系统《供应商结算》整张贴 A..AR）
LY1 = 1203                # 三家店一年约 1100 行（每 10 天结算一次）
LY_LAST_PASTE = 'AR'
LY_EMPTY_COL = 45        # AS
LYc = dict(is_hdr='AU', store='AV', d0='AW', d1='AX', ym='AY', key='AZ', use='BA', code='BB', sup='BC', sales='BD', comm='BE',
           rent='BF', fees='BG', ret='BH', diff='BI', tip='BJ')
LY_POS_ROW = 2
LY_POS0 = 'BM'           # BL2 = first header row, BM2.. positions

# ---- 供应商对账（手工：扣点、返利、费用，跟原来的《供应商对账应付表》一样）
DZ0 = 5                  # row 3 = 扣款项目的处理方式（自动）, row 4 = 表头
DZ1 = 804
DED_ITEMS = ['新品费', '转场费', '后台返点', '发票代扣', '堆头及端架', '店庆、节庆费', '合作费/入场费', '促管费', 'DM宣传费', '水电费', '质保金',
             '其他应扣款', '负毛利冲平', '付款抹零']
DZc = dict(date='A', store='B', period='C', code='D', sales='E', due='F', d0='G')        # G..T: 14 扣款项目
DZ_AFTER = dict(total='U', pay='V', status='W', paydate='X', note='Y',
                sup='Z', mode='AA', ym='AB', cost='AC', other='AD', exp='AE', oinc='AF', dep='AG', okt='AH', tip='AI')
DZ_STATUS = ['已对账待付款', '已付款', '部分付款', '有争议']

# ---- 店间调拨、盘盈盘亏、商品损耗、库存调整、商品领用：系统导出整张贴在 A4（A～T），每一批照它自己的表头认栏位
#      （右边隐藏的表头表：第 k 个表头在第几行、每个栏位在第几栏）；U 永远空着（导出没有的栏位指到这里）
PASTE_LAST = 'T'
PASTE_MISS = 21          # U
N_HDR = 200              # 每张表最多贴 200 次（200 个表头）
TOT_WORDS = ['合计', '合计:', '合计：', '总计', '总计:', '总计：', '小计', '小计:', '小计：', '仓库小计:', '仓库小计：', '门店小计:', '门店小计：']


def _paste_cols(keys, start='V'):
    c0 = _CI(start)
    return {k: _CL(c0 + i) for i, k in enumerate(keys)}


def _hdr_cols(after, fields):
    c0 = _CI(after) + 2
    return {k: _CL(c0 + i) for i, k in enumerate(['h_row'] + list(fields))}


# 店间调拨（系统导出：调拨日期、单号、调出门店、调入门店、数量、成本金额、备注）
DB1 = R0 + 1000 - 1
DB_FIELDS = {'date': ['调拨日期', '日期', '单据日期', '调拨时间', '审核日期'], 'no': ['单号', '单据编号', '调拨单号', '单据号'],
             'out': ['调出门店', '调出仓库', '调出机构', '调出店', '发货门店'], 'inn': ['调入门店', '调入仓库', '调入机构', '调入店', '收货门店'],
             'qty': ['数量', '调拨数量'], 'amt': ['成本金额', '金额', '调拨金额', '成本', '进价金额'], 'note': ['备注', '说明']}
DB_ANCHORS = (['调出门店', '调出仓库', '调出机构', '调出店', '发货门店'], ['调入门店', '调入仓库', '调入机构', '调入店', '收货门店'])
DB_HDR = ['调拨日期', '单号', '调出门店', '调入门店', '数量', '成本金额', '备注']        # pre-filled on row 4 (type rows under it)
DBc = _paste_cols(['is_hdr', 'hk', 'tot', 'nm_out', 'nm_in', 'out_u', 'in_u', 'd', 'ym', 'key', 'use', 'val', 'tip'])
DB_SHOW = ['out_u', 'in_u', 'd', 'val', 'tip']
DBh = _hdr_cols(DBc['tip'], DB_FIELDS)

# 盘盈盘亏（系统《盘盈盘亏明细报表》：行号、仓库名称、货号、…、盘点批号、盘点日期、…、盈亏数量、…、成本价盈亏金额、售价盈亏金额…）
PY1 = R0 + 6000 - 1
PY_FIELDS = {'store': ['仓库名称', '门店', '门店名称', '仓库', '机构名称'], 'date': ['盘点日期', '日期', '盘点时间', '审核日期'],
             'batch': ['盘点批号', '盘点单号', '单号', '批号'], 'sku': ['货号', '商品编码', '商品代码'], 'name': ['商品名称', '品名'],
             'qty': ['盈亏数量'], 'amt': ['成本价盈亏金额', '成本盈亏金额', '盈亏金额(成本)', '盈亏成本'], 'retail': ['售价盈亏金额']}
PY_ANCHORS = (['盘点批号', '盘点单号', '盘点日期'], ['成本价盈亏金额', '成本盈亏金额', '盈亏数量'])
PYc = _paste_cols(['is_hdr', 'hk', 'tot', 'nm', 'st_u', 'd', 'ym', 'key', 'use', 'val', 'tip'])
PY_SHOW = ['st_u', 'd', 'val', 'tip']
PYh = _hdr_cols(PYc['tip'], PY_FIELDS)

# 商品损耗（系统《商品损耗报表》：操作日期、仓库名称、单号、数量、金额、零售价、零售金额、报损原因、主供应商名称、申请人）
BS1 = R0 + 3000 - 1
BS_FIELDS = {'date': ['操作日期', '报损日期', '日期', '单据日期', '审核日期'], 'store': ['仓库名称', '门店', '门店名称', '仓库', '机构名称'],
             'no': ['单号', '单据编号', '报损单号', '单据号'], 'qty': ['数量', '报损数量'], 'amt': ['金额', '成本金额', '报损金额', '进价金额'],
             'retail': ['零售金额', '售价金额'], 'reason': ['报损原因', '原因'], 'sup': ['主供应商名称', '供应商名称', '供应商'],
             'person': ['申请人', '经办人', '操作人']}
BS_ANCHORS = (['操作日期', '报损日期'], ['报损原因', '零售金额', '主供应商名称'])
BSc = _paste_cols(['is_hdr', 'hk', 'tot', 'nm', 'st_u', 'd', 'ym', 'key', 'use', 'val', 'tip'])
BS_SHOW = ['st_u', 'd', 'val', 'tip']
BSh = _hdr_cols(BSc['tip'], BS_FIELDS)

# 库存调整（系统导出：日期、单号、门店、类型、数量、成本金额、说明、经办人；V 栏手填供应商＝类型「漏录进货」的才要）
KC1 = R0 + 1000 - 1
KC_FIELDS = {'date': ['日期', '调整日期', '单据日期', '审核日期'], 'no': ['单号', '单据编号', '调整单号', '单据号'],
             'store': ['门店', '仓库名称', '门店名称', '仓库', '机构名称'], 'kind': ['类型', '调整类型', '调整原因'],
             'qty': ['数量', '调整数量'], 'amt': ['成本金额', '金额', '调整金额', '进价金额'], 'memo': ['说明', '备注'], 'person': ['经办人', '操作人']}
KC_ANCHORS = (['类型', '调整类型', '调整原因'], ['成本金额', '调整金额', '金额'])
KC_HDR = ['日期', '单号', '门店', '类型', '数量', '成本金额', '说明', '经办人']
KCc = _paste_cols(['party_in', 'is_hdr', 'hk', 'tot', 'nm', 'store', 'date', 'ym', 'kind', 'dir', 'key', 'party', 'use', 'delta', 'tip'])
KC_SHOW = ['store', 'date', 'delta', 'tip']
KCh = _hdr_cols(KCc['tip'], KC_FIELDS)

# 商品领用（系统《商品领用报表》：仓库名称、领用日期、单据编号、数量、零售价、售价金额、实际价、实际金额）
LQ1 = R0 + 1000 - 1
LQ_FIELDS = {'store': ['仓库名称', '门店', '门店名称', '领用门店', '仓库', '机构名称'], 'date': ['领用日期', '日期', '单据日期', '审核日期'],
             'no': ['单据编号', '单号', '领用单号', '单据号'], 'qty': ['数量', '领用数量'], 'retail': ['售价金额', '零售金额'],
             'amt': ['实际金额', '成本金额', '进价金额', '金额'], 'dept': ['领用部门', '领用人', '用途']}
LQ_ANCHORS = (['领用日期', '领用单号', '领用部门'], ['实际金额', '实际价', '成本金额'])
LQc = _paste_cols(['is_hdr', 'hk', 'tot', 'nm', 'st_u', 'd', 'ym', 'key', 'use', 'val', 'tip'])
LQ_SHOW = ['st_u', 'd', 'val', 'tip']
LQh = _hdr_cols(LQc['tip'], LQ_FIELDS)

# ---- 月末库存（系统库存或盘点，按店按月）
YK1 = 203
YKc = dict(store='A', month='B', amt='C', src='D', note='E', ym='F', dup='G', tip='H')
YK_SRC = ['系统库存', '盘点']

# ---- 挂账登记（发生了没付的费用、没收的收入）
GZ1 = 1003
GZc = dict(date='A', store='B', cat='C', party='D', person='E', memo='F', amt='G', doc='H', note='I',
           type='J', ym='K', a1='L', a2='M', a3='N', tip='O')

# ---- 固定资产
GD1 = 303
GDc = dict(no='A', store='B', name='C', kind='D', buy='E', cost='F', salv_rate='G', years='H', pre='I', disp='J', disp_amt='K', note='L',
           salv='M', mdep='N', s_nat='O', base='P', s0='Q', n='R', last='S', last_adj='T', end='U', disp_i='V', cum_disp='W', acq='X',
           open='Y', p1='Z', p2='AA', p3='AB', tip='AC')
GD_KINDS = ['货架', '冷柜冷库', '收银设备', '电器设备', '车辆', '其他']

# ---- 长期待摊（装修等）
TX1 = 203
TXc = dict(no='A', store='B', name='C', cost='D', start='E', months='F', pre='G', note='H',
           mamt='I', s_nat='J', base='K', s0='L', n='M', last='N', last_adj='O', acq='P', open='Q', p1='R', p2='S', p3='T', tip='U')

# 收银汇总的 13 个结算渠道（付款方式按系统导出的栏名归类；储值卡充值的钱也按付款方式算到账）
CHANNELS = [
    ('现金', '到账', ['应交现金', '储值卡充值(现金)']),
    ('银行卡', '到账', ['银行卡刷卡', '银行卡扫码', '信用卡金额', '储值卡充值(银行卡)']),
    ('外卡', '到账', ['外卡']),
    ('微信', '到账', ['微信', '储值卡充值(微信)']),
    ('支付宝', '到账', ['支付宝', '储值卡充值(支付宝)']),
    ('泰格pay', '到账', ['泰格pay微信', '泰格pay支付宝', '泰格pay云闪付', '泰格pay其他']),
    ('云闪付等', '到账', ['云闪付', '翼支付', '和支付']),
    ('其他付款', '到账', ['其它付款方式', '支票', '平台券', '电子券', '美元', '储值卡充值(其他方式)']),
    ('储值卡', '冲预收', ['储值卡']),
    ('零钱包', '冲预收', ['零钱包付款']),
    ('购物券', '冲预收', ['购物券']),
    ('积分', '记费用', ['积分付款']),
    ('赊账', '记应收', ['赊账']),
]
N_CH = len(CHANNELS)
TOPUP_COLS = ['储值卡充值(现金)', '储值卡充值(银行卡)', '储值卡充值(微信)', '储值卡充值(支付宝)', '储值卡充值(其他方式)']
SK_FIELDS = ['店号', '店名', '销售日期', '收银合计', '实际销售金额', '抹零', '零钱包存入']
SK_INFO = ['预定收取现金', '预定转销售现金', '预定取消退回现金', '收支现金', '非销售交易', '赠送', '非现金退货', '计次卡金额', '手工抹零金额']
LY_FIELDS = ['扣点金额', '开始日期', '结束日期', '专柜编码', '分店编号', '分店名称', '正常销售金额', '特价销售金额', '固定租金', '结算金额', '返还金额',
             '应付款号', '银行卡手续费', '储值卡手续费', '购物券手续费', '其它付款方式手续费', '泰格pay手续费', '微信手续费', '支付宝手续费', '信用卡手续费']
