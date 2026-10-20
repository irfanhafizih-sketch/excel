"""A082 (塔吊、施工升降机租赁 内部帐务) — sheet names, capacities and column letters of the entry book."""

ENTRY_FILE = 'A082-1_录入本.xlsx'
REPORT_FILE = 'A082-2_报表本.xlsx'
CO = 'A082'

JC = '基础资料'
LB = '收支类别'
WL = '往来单位'
SB = '设备台账'
HT = '租赁合同'
TZ = '产值调整'
ZJ = '资金流水'
FY = '费用登记'
JK = '借款'
QC = '期初余额'
MSG = '提示文字'
ENTRY_SHEETS = [JC, LB, WL, SB, HT, TZ, ZJ, FY, JK, QC, MSG]

R0 = 4        # first data row of the list sheets (header on row 3)
B0 = 5        # first data row of 基础资料 blocks (header on row 4)

# ---- 基础资料: 公司设置 A..B
SET = dict(name=5, open=6, basis=7, maker=8)        # row of each setting (label A, value B)
BASIS = ['按30天', '按当月天数']                    # 不足一个月的租金：月租÷30×天数 / 月租÷当月天数×天数
# 资金账户 D..I
ACC0, ACC1, ACC_TOTAL = 5, 24, 25
ACCc = dict(name='D', type='E', pub='F', open='G', bal='H', note='I')
ACC_TYPES = ['银行', '现金', '微信', '支付宝', '个人代付', '其他']
PUB = ['公帐', '私帐']
# 设备类型 K..L
TYP0, TYP1 = 5, 14
TYPc = dict(name='K', note='L')
# 合同主体 N..W
ENT0, ENT1 = 5, 14
ENTc = dict(name='N', kind='O', vat='P', share='Q', base='R', extra='S', note='T', vat_u='U', share_u='V', pt_u='W', tip='X')
ENT_DEFAULT_ROW = ENT1 + 1      # 默认主体（第一个「本公司」）
ENT_KINDS = ['本公司', '合作方']
DEF_PARTNER = dict(vat=0.09, share=0.75, extra=0.02)  # 合作方没填时的默认：增值税率 9%、我方分成 3/4、税点多扣 2 个点

# ---- 收支类别
LB1 = 63
LBc = dict(name='A', type='B', note='C', tip='D', typ_u='E', key='F')
LB_TYPES = ['成本', '费用', '收入', '收款', '付款', '购置设备', '处置收款', '借入', '还款', '股东投入', '分红', '往来', '内部转账']
PL_TYPES = ['成本', '费用', '收入']

# ---- 往来单位
WL1 = 303
WLc = dict(name='A', kind='B', contact='C', phone='D', ar0='E', ap0='F', ot0='G', note='H', tip='I')
WL_KINDS = ['客户', '合作方', '供应商', '员工', '个人', '其他']

# ---- 设备台账
SB1 = 203
SBc = dict(no='A', name='B', type='C', model='D', serial='E', buy='F', cost='G', salv_rate='H', years='I', use='J', pre='K',
           manual='L', disp='M', disp_amt='N', note='O',
           salv='P', mdep='Q', ydep='R', s_nat='S', base='T', s0='U', n='V', last='W', last_adj='X', end='Y', disp_i='Z',
           cum_disp='AA', acq='AB', open='AC', tip='AD')
MANUAL_STATUS = ['维修', '停用', '报废']

# ---- 租赁合同
HT1 = 303
HTc = dict(no='A', ent='B', cust='C', proj='D', eq='E', start='F', end='G', rent='H', fee_in='I', fee_out='J', wall='K',
           maint='L', note='M',
           type='N', ent_u='O', payer='P', vat='Q', share='R', pt='S', eff='T', tip='U', start_n='V', end_n='W')

# ---- 产值调整
TZ1 = 1003
TZc = dict(date='A', no='B', item='C', amt='D', note='E',
           ym='F', eq='G', type='H', ent='I', payer='J', vat='K', share='L', pt='M', rev='N', tax='O', net='P', tip='Q',
           notax='R', oth='S')
TZ_ITEMS = ['租金', '进出场费', '维保', '附墙', '其他']

# ---- 资金流水
ZJ1 = 5003
ZJc = dict(date='A', acct='B', cat='C', party='D', eq='E', no='F', memo='G', inc='H', out='I', peer='J', loan='K',
           handler='L', voucher='M', note='N',
           bal='O', tip='P', type='Q', ym='R', acct_type='S', pub='T', eq_type='U', net='V', lkind='W', peer_ok='X', eq_u='Y')

# ---- 费用登记（没付的费用，记应付）
FY1 = 3003
FYc = dict(date='A', cat='B', eq='C', no='D', party='E', memo='F', amt='G', voucher='H', note='I',
           ym='J', type='K', eq_type='L', tip='M', eq_u='N')

# ---- 借款
JK1 = 53
JKc = dict(no='A', lender='B', kind='C', date='D', due='E', principal='F', rate='G', open='H', note='I',
           borrowed='J', repaid='K', bal='L', status='M', tip='N')
LOAN_KINDS = ['短期借款', '长期借款']

# ---- 期初余额（其他科目）
QC1 = 53
QCc = dict(item='A', party='B', dr='C', cr='D', note='E', tip='F')
QC_RE = 11                    # 期初余额!I11 = 开账未分配利润（倒算）
QC_ITEMS = ['其他应收款', '预付账款', '其他应付款', '应交税费', '应付职工薪酬', '实收资本']

N_CON = HT1 - R0 + 1          # contracts handled by the report's 产值底稿
FAR = 99999                   # "no end date" (as a date serial: year 2173)
