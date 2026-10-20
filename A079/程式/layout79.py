"""A079 (三家超市统一录入、分店核算) — sheet names, capacities and column letters of the entry book."""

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
BS = '商品报损'
KC = '库存调整'
YK = '月末库存'
GZ = '挂账登记'
GD = '固定资产'
TX = '长期待摊'
MSG = '提示文字'
ENTRY_SHEETS = [JC, HS, LB, WL, QW, QC, ZJ, SK, JH, LY, DZ, DB, BS, KC, YK, GZ, GD, TX, MSG]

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

# ---- 店间调拨（系统导出格式还没给，先用这个格式）
DB1 = 1003
DBc = dict(date='A', doc='B', out='C', inn='D', sku='E', item='F', qty='G', amt='H', note='I',
           d='J', ym='K', out_u='L', in_u='M', val='N', use='O', tip='P')

# ---- 商品报损
BS1 = 1003
BSc = dict(date='A', doc='B', store='C', sku='D', item='E', qty='F', amt='G', reason='H', note='I',
           d='J', ym='K', st_u='L', val='M', use='N', tip='O')

# ---- 库存调整（盘盈、盘亏、漏录、其他）
KC1 = 503
KCc = dict(date='A', store='B', kind='C', party='D', amt='E', memo='F', handler='G', ym='H', delta='I', tip='J')
KC_KINDS = ['盘盈', '盘亏', '漏录进货', '其他调整']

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
