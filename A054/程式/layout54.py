"""A054 (嘉禾矿业／三矿／六矿，本位币先令 TZS) — sheet names, capacities and columns of the two books."""

ENTRY_FILE = 'A054-1_录入本.xlsx'
REPORT_FILE = 'A054-2_报表本.xlsx'
CO = 'A054'
BASE = '先令'                 # 记账本位币（坦桑尼亚先令 TZS）

# ---------------------------------------------------------------- entry book sheets
JC = '基础资料'
LB = '收支类别'
WL = '往来单位'
QC = '期初余额'
HL = '月度汇率'
ZJ = '资金流水'
WZ = '物资出库'
HJ = '黄金销售'
TP = '铜精矿批次'
TH = '铜精矿化验'
GZ = '工资登记'
GD = '固定资产'
TZ = '调整登记'
PD = '月末盘点'
ENTRY_SHEETS = [JC, LB, WL, QC, HL, ZJ, WZ, HJ, TP, TH, GZ, GD, TZ, PD]
MSG = '提示文字'               # hidden: texts of the 问题提示 columns

R0 = 4                        # first data row on list sheets (title 1, note 2, header 3)

# ---- 基础资料 (section labels row 3, header row 4, data from row 5)
B0 = 5
CO1 = 14                      # 公司 A..C (10)
MINE1 = 24                    # 矿区 E..H (20)
ACC1 = 44                     # 资金账户 J..S (40)
MAP1 = 44                     # 领用单位对照 U..X (40)
KW1 = 84                      # 物资归类 Z..AE (80)
COc = dict(name='A', note='B', tip='C')
MINEc = dict(name='E', co='F', ratio='G', note='H', key='I')
ACCc = dict(name='J', cur='K', owner='L', open='M', orate='N', note='O', open_t='P', bal='Q', bal_t='R', tip='S')
MAPc = dict(name='U', co='V', mine='W', note='X')
KWc = dict(kw='Z', cat='AA', stat='AB', unit='AC', factor='AD', note='AE')
JC_LAST = 'AE'

# ---- 收支类别 (header row 3, data from 4) + explanations on the right
LB1 = 153
LBc = dict(name='A', type='B', sec='C', who='D', note='E', tip='F', sec_u='G')
TYPES = [
    ('收入', '算收入（利润表）'),
    ('费用', '算成本费用（利润表），归到「利润表归属」那一段'),
    ('资产', '买设备车辆、在建工程：不算费用。「在建工程」进在建工程；其他资产类（设备车辆）要在固定资产表登记，按月提折旧'),
    ('物资入库', '嘉禾采购物资进仓库（含运费、清关、关税）：算库存，仓库发出去时才算成本'),
    ('收货款', '收客户的钱：黄金、铜精矿（85%预付款也是，批次填批次号）、嘉禾收三矿六矿的物资款。负数（退款）记在支出'),
    ('付货款', '付供应商的钱（含预付款）；三矿六矿付嘉禾物资款也是这个（往来单位选嘉禾）'),
    ('往来', '借支、还款、押金、代收代付、公司之间借钱：记成谁欠谁，不算收入费用'),
    ('借入款', '向股东、银行、个人借钱（收到）'),
    ('归还借款', '还借款本金（利息另外记「利息支出」）'),
    ('股东投入', '股东投资款'),
    ('利润分配', '分红给股东'),
    ('发工资', '发「工资登记」里记过的工资（中国员工季度发的用这个）'),
    ('内部转账', '同一家公司自己的账户之间转钱、换汇：转出、转入各记一行，汇率差自动算汇兑损益'),
]
TYPE_NAMES = [t[0] for t in TYPES]
PL_TYPES = ('收入', '费用')
PARTY_TYPES_NEEDED = ('收货款', '付货款', '往来', '借入款', '归还借款', '股东投入', '利润分配')
ONLY_IN = ('借入款', '股东投入')
ONLY_OUT = ('归还借款', '利润分配', '发工资')
# 利润表的段（归属）
SEC_INCOME = '收入'
SECTIONS = ['井下采矿', '选厂选矿', '人员生活', '管理费用', '出口销售', '物资销售成本', '财务费用', '税费', '其他支出', '未售产品调整']
SEC_DESC = {'井下采矿': '井下采矿成本：工资、火工材料、油料、维修配件、电费、井下设备折旧…',
            '选厂选矿': '选厂成本：选厂工资、药剂、钢球衬板、电费柴油、维修、选厂设备折旧…',
            '人员生活': '中方、外籍员工的伙食、生活费用，医疗费、工伤费用、福利',
            '管理费用': '管理人员工资、办公、车辆、通讯、安保、签证、其他管理费用',
            '出口销售': '黄金、铜精矿的出口和销售费用：化验、税费、许可、运输、清关、国内检测',
            '物资销售成本': '嘉禾卖给三矿、六矿的物资的成本（自动）',
            '财务费用': '利息、银行手续费、汇兑损益',
            '税费': '当地税费',
            '其他支出': '小费（待核查）、罚款、资产处置损失、物资盘点差异等，不算正常经营成本',
            '未售产品调整': '月末还没卖掉的铜精矿、黄金：成本先转到存货，卖了再算（自动，看月末盘点）'}
COST_SECS = SECTIONS[:9]                      # sections shown as cost blocks
PROD_SECS = ['井下采矿', '选厂选矿', '人员生活']  # 成本计算：生产成本
WHO = ['中国员工', '外籍员工']

# ---- 往来单位
WL1 = 503
WLc = dict(name='A', kind='B', co='C', note='D', tip='E', pick='G')
PICK1 = WL1 + 12              # G: 公司 + 往来单位 (dropdown of the journal)
PARTY_KINDS = ['客户', '供应商', '股东', '员工', '其他']

# ---- 期初余额 (settings C3..C4, header row 6, data from 7)
QC_DATE, QC_ISSUER = 'C3', 'C4'
Q0, Q1 = 7, 306
QCc = dict(co='A', item='B', party='C', amt='D', note='E', tip='F')
OPEN_ITEMS = ['应收货款', '应付货款', '其他应收', '其他应付', '借入款', '股东投入', '应付工资-中国员工', '应付工资-外籍员工',
              '物资库存', '未售产品', '在建工程', '其他资产', '其他负债']
OPEN_PARTY = ('应收货款', '应付货款', '其他应收', '其他应付', '借入款', '股东投入')

# ---- 月度汇率 (header row 4, data from 5)
H0, H1 = 5, 64
CURS = ['USD', 'CNY', 'EUR', 'KES']          # 1 单位外币 = 多少先令
ALL_CURS = ['TZS'] + CURS
HLc = dict(month='A', ym='F', tip='G')

# ---- 资金流水 — inputs A..M, automatic N..AE
ZJ1 = 6003
ZJc = dict(date='A', acct='B', inc='C', out='D', cat='E', co='F', mine='G', party='H', ref='I', memo='J', handler='K',
           rate='L', note='M',
           bal='N', tip='O', ym='P', cur='Q', rate_used='R', tzs='S', cou='T', mineu='U', owner='V', type='W', sec='X',
           rym='Y', debtor='Z', creditor='AA', wamt='AB', pl='AC', who='AD', brow='AE')
ZJ_LAST = 'AE'

# ---- 物资出库 (嘉禾仓库出库：进销存导出或《3矿物资》格式整张粘贴) — paste A..P, 批次 Q, choices R..T, automatic from U
WZ1 = 5003
WZ_HEADERS = ['日期', '客户名称', '出库凭证号', '名称', '单位', '出库数量', '单价', '总金额', '经手人', '类别', '物料编码']
WZ_POS = [('date', '日期', ['日期', '出库日期', '领用日期'], 1),
          ('unit_to', '领用单位', ['客户名称', '领用单位', '领用部门', '领用矿区', '客户'], 2),
          ('voucher', '凭证号', ['出库凭证号', '出库单号', '凭证号', '单号'], 3),
          ('name', '名称', ['名称', '物料名称', '物资名称', '品名'], 4),
          ('unit', '单位', ['单位', '计量单位'], 5),
          ('qty', '数量', ['出库数量', '数量', '领用数量'], 6),
          ('price', '单价', ['单价', '出库单价'], 7),
          ('amount', '金额', ['总金额', '金额', '出库金额'], 8),
          ('person', '经手人', ['经手人', '领用人', '领料人'], 9),
          ('kind', '类别', ['类别', '物料类别', '物资类别'], 10),
          ('code', '编码', ['物料编码', '编码', '物资编码'], 11)]
WZc = dict(batch='Q', nature='R', cat='S', cost_price='T',
           date='U', co='V', mine='W', nature_u='X', cat_u='Y', amount='Z', cost='AA', ym='AB', counted='AC', stat='AD',
           sqty='AE', tip='AF', key='AG', first='AH', person='AI', block='AJ', qty='AK', name='AL', sec='AM', use_amt='AN',
           unit='AO', kwrow='AP', cattype='AQ', craw='AR', pseq='AS')
WZ_POS0 = 'AU'
WZ_NATURES = ['销售', '自用', '暂借', '归还']

# ---- 黄金销售
HJ1 = 303
HJc = dict(date='A', co='B', mine='C', cust='D', weight='E', purity='F', price='G', cur='H', amount='I', rate='J', ref='K',
           cleared='L', note='M', tip='N', ym='O', amount_u='P', rate_used='Q', tzs='R', recv='S', left='T', cym='U',
           resid='V', mine_u='W', fees='X')

# ---- 铜精矿批次 / 化验
TP1 = 103
TPc = dict(id='A', co='B', mine='C', cust='D', load='E', export='F', trucks='G', wet='H', taxval='I', est='J', adv_pct='K',
           arrive='L', test='M', final='N', settle='O', srate='P', fee_cny='Q', done='R', p_cu='S', p_au='T', p_ag='U',
           k_cu='V', k_au='W', k_ag='X', note='Y',
           tip='Z', status='AA', est_u='AB', adv_due='AC', recv_usd='AD', recv_t='AE', rev_t='AF', fee_u='AG', fee_t='AH',
           left_usd='AI', sym='AJ', dym='AK', resid='AL', eym='AM', dry='AN', gap='AO', d_load='AP', d_arrive='AQ',
           d_test='AR', d_settle='AS', cost_t='AT', mine_u='AU', srate_u='AV', est_assay='AW', final_assay='AX')
TH1 = 1003
THc = dict(batch='A', place='B', lab='C', date='D', sample='E', truck='F', wet='G', water='H', cu='I', au='J', ag='K',
           other='L', report='M', use='N', k_cu='O', k_au='P', k_ag='Q', note='R',
           tip='S', use_u='T', dry='U', cu_t='V', au_oz='W', ag_oz='X', v_cu='Y', v_au='Z', v_ag='AA', v_sum='AB', brow='AC')
PLACES = ['当地1', '当地2', '国内']
TH_USES = ['预估', '计税', '结算', '参考']
OZ = 31.1034768
DEFAULT_ADV = 0.85
DEFAULT_FEE_CNY = 60000

# ---- 工资登记 / 固定资产 / 调整登记 / 月末盘点
GZ1 = 503
GZc = dict(month='A', co='B', mine='C', cat='D', heads='E', amt='F', cur='G', rate='H', note='I',
           tip='J', ym='K', rate_used='L', tzs='M', mine_u='N', who='O', cattype='P', sec='Q')
GD1 = 303
GDc = dict(name='A', co='B', mine='C', cat='D', kind='E', buy='F', cost='G', months='H', resid='I', acc0='J', src='K',
           disposed='L', note='M', tip='N', mdep='O', start='P', end='Q', dispym='R', acc0u='S', mine_u='T', post='U',
           buyym='V', months_u='W')
GD_KINDS = ['矿井设备', '选矿设备', '车辆', '房屋建筑', '电力设备', '办公设备', '其他']
GD_SRCS = ['购买', '在建工程转入']
DEFAULT_MONTHS, DEFAULT_RESID = 60, 0.05
TZ1 = 1003
TZc = dict(date='A', kind='B', co='C', mine='D', cat='E', party='F', amt='G', ref='H', memo='I', proof='J', note='K',
           tip='L', ym='M', type='N', sec='O', rym='P', pl='Q', mine_u='R', eff='S', who='T', brow='U')
TZ_KINDS = ['个人报销/代付', '供应商挂账', '客户挂账']
PD1 = 203
PDc = dict(month='A', co='B', item='C', qty='D', unit='E', amt='F', note='G', tip='H', ym='I')
PD_ITEMS = ['未售铜精矿', '未售黄金', '其他未售产品', '物资库存']
PD_PRODUCTS = PD_ITEMS[:3]
PD_STOCK = '物资库存'

# ---- fixed category names the books post to automatically
CAT_GOLD, CAT_CU, CAT_MSALE = '黄金销售收入', '铜精矿销售收入', '物资销售收入'
CAT_COGS, CAT_FX, CAT_CNTEST = '物资销售成本', '汇兑损益', '国内检测费'
CAT_DISPOSAL, CAT_STOCKDIFF, CAT_UNSOLD = '资产处置损失', '物资盘点差异', '未售产品变动'
CAT_CIP, CAT_DEFAULT_MAT = '在建工程', '物料消耗'
UNSETTLED = 999912            # 计入利润月 of costs of a copper batch that is not settled yet
