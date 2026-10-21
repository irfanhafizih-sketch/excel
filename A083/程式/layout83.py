"""A083 (广汽传祺、广汽埃安、红旗 4S 店：售前、售后、财务) — sheet names, capacities and column letters of the entry book."""

ENTRY_FILE = 'A083-1_录入本.xlsx'
REPORT_FILE = 'A083-2_报表本.xlsx'
CO = 'A083'

JC = '基础资料'
CX = '车型品牌'
LB = '收支类别'
WL = '往来单位'
QW = '期初往来'
QC = '期初余额'
ZJ = '资金台帐'
VH = '车辆台账'
XS = '销售出库'
PT = '配套业务'
SH = '售后结算'
PJ = '配件入库'
PD = '配件盘点'
FL = '返利登记'
FY = '运营费用'
GD = '固定资产'
TX = '长期待摊'
MSG = '提示文字'
ENTRY_SHEETS = [JC, CX, LB, WL, QW, QC, ZJ, VH, XS, PT, SH, PJ, PD, FL, FY, GD, TX, MSG]

N_ST = 3                 # 门店数（报表按 3 家店排版）
R0 = 4                   # first data row of the list sheets (header on row 3)
PUB = '公共'             # 门店填「公共」＝几家店一起承担，按比例分
FAR = 99999
RETAIL = '零售客户'      # 新车零售客户不用一个个建往来单位：付款单位空着就记在这里（按车架号对账）
AFTER = '售后散客'       # 售后结算付费单位空着就记在这里

# ---- 基础资料
SET = dict(name=5, open=6, maker=7, age1=8, age2=9, due=10, demo_m=11, demo_r=12, sales_r=13)
SET_LABELS = {'name': '公司名称', 'open': '开账日期', 'maker': '制表人', 'age1': '库龄提醒天数（橙）', 'age2': '库龄预警天数（红）',
              'due': '融资到期提前提醒天数', 'demo_m': '试驾车折旧月数', 'demo_r': '试驾车残值率', 'sales_r': '公共费用分给销售部的比例'}
ST0 = 5                  # 门店 rows 5..7
STc = dict(name='D', code='E', brand='F', inv0='G', ratio='H', note='I')
ST_W = 'L'               # 权重(用) L5:L7
ST_LIST = 'K'            # 门店下拉（三家店＋公共）K5:K8
ACC0, ACC1 = 5, 24
ACC_TOTAL = ACC1 + 1
ACCc = dict(name='M', type='N', o1='O', o2='P', o3='Q', open='R', bal='S', note='T')
ACC_TYPES = ['银行', '现金', '微信', '支付宝', 'POS', '保证金', '个人代付', '其他']

# ---- 车型品牌
CX1 = 203                # 车型 rows 4..203
CXc = dict(brand='A', model='B', energy='C', price='D', note='E', tip='F')
ENERGY = ['燃油', '混动', '纯电']
BR0, BR1 = 4, 13         # 品牌 rows 4..13
BRc = dict(name='H', maker='I', note='J', tip='K')

# ---- 收支类别
LB1 = 83
LBc = dict(name='A', type='B', grp='C', dept='D', cf='E', p1='F', p2='G', p3='H', note='I', tip='J',
           typ_u='K', key='L', grp_u='M', dept_u='N', cf_u='O', w1='P', w2='Q', w3='R')
LB_TYPES = ['收入', '费用', '收款', '付款', '收返利返佣', '往来', '借入', '还款', '资产购置', '资产处置', '股东投入', '分红', '内部转账']
EXP_GROUPS = ['销售费用', '管理费用', '财务费用', '税金及附加']
DEPTS = ['销售', '售后', '公共']
CF_ITEMS = [  # (活动, 项目)
    ('经营', '销售商品、提供劳务收到的现金'), ('经营', '收到的厂家返利、保险金融返佣'), ('经营', '收到其他与经营活动有关的现金'),
    ('经营', '购买商品、接受劳务支付的现金'), ('经营', '支付给职工以及为职工支付的现金'), ('经营', '支付的各项税费'),
    ('经营', '支付其他与经营活动有关的现金'), ('投资', '处置固定资产等收回的现金'), ('投资', '购建固定资产等支付的现金'),
    ('筹资', '吸收投资收到的现金'), ('筹资', '取得借款收到的现金'), ('筹资', '偿还借款支付的现金'), ('筹资', '分配利润支付的现金')]
CF_BY_TYPE = {'收入': 3, '费用': 7, '收款': 1, '付款': 4, '收返利返佣': 2, '借入': 11, '还款': 12, '资产购置': 9, '资产处置': 8,
              '股东投入': 10, '分红': 13}            # 往来、待查：收入＝3，支出＝7；内部转账不算

# ---- 往来单位
WL1 = 803
WLc = dict(name='A', kind='B', brand='C', contact='D', phone='E', days='F', note='G', tip='H')
WL_KINDS = ['厂家', '客户', '二级网点', '金融机构', '保险公司', '供应商', '服务方', '员工', '个人', '其他']
AR_KINDS = ['客户', '二级网点', '金融机构', '保险公司']     # 货款余额为正＝应收账款（其他类型为正＝预付账款）

# ---- 期初往来（开账那天每家店跟每个单位的余额）
QW1 = 503
QWc = dict(store='A', party='B', h='C', r='D', o='E', l='F', note='G', tip='H')

# ---- 期初余额（其他项目，按店）
QC_ITEMS = [('其他应收款', '借'), ('应付职工薪酬', '贷'), ('应交税费', '贷'), ('其他应付款', '贷'), ('实收资本', '贷')]
QC0 = R0
QC1 = QC0 + len(QC_ITEMS) - 1
QCc = dict(item='A', side='B', s1='C', s2='D', s3='E', total='F', note='G')
QC_SUM0 = 4              # 开账汇总 I..M, rows 4..
QC_RE = 12               # 期初余额!J12:L12 = 各店开账未分配利润（倒算）

# ---- 资金台帐（所有账户收支混合登记，每一行即时算本账户余额）
ZJ1 = 6003
ZJc = dict(date='A', store='B', acct='C', cat='D', party='E', vin='F', handler='G', memo='H', inc='I', out='J', peer='K', peer_st='L',
           doc='M', note='N', bal='O', tip='P', type='Q', ym='R', net='S', s1='T', s2='U', s3='V', a1='W', a2='X', a3='Y',
           peer_ok='Z', pst='AA', cf='AB', st_eff='AC')

# ---- 车辆台账（一台车一行：采购入库、融资、转试驾车；销售在销售出库）
VH1 = 3003
VHc = dict(date='A', store='B', model='C', spec='D', vin='E', no2='F', maker='G', price='H', extra='I', extra_to='J', fund='K',
           fin_org='L', fin_amt='M', fin_date='N', due='O', rate='P', demo_date='Q', note='R',
           brand='S', cost='T', sale_date='U', status='V', fin_paid='W', fin_left='X', tip='Y',
           ok='Z', ym='AA', maker_u='AB', extra_u='AC', srow='AD', sym='AE', fin_ym='AF', demo_ym='AG', open='AH',
           pt_rev='AI', pt_cost='AJ', pt_reb='AK', fl_amt='AL', recv='AM', st_i='AN', demo_mi='AO', fin_d='AP', dmdep='AQ', dbase='AR',
           sale_mi='AS', dm_s0='AT', dm_n='AU', dm_last='AV', dm_adj='AW', dm_end='AX', demo_pl='AY', sprice='AZ', is_demo='BA',
           post='BB', fpost='BC')
FUNDS = ['现款', '厂家金融', '银行承兑', '银行融资', '其他']

# ---- 销售出库（交车开票一台一行）
XS1 = 3003
XSc = dict(date='A', vin='B', cust='C', payer='D', kind='E', staff='F', price='G', loan='H', loan_org='I', note='J',
           store='K', brand='L', model='M', cost='N', gp='O', demo='P', tip='Q', ok='R', ym='S', vrow='T', payer_u='U', vin_ok='V',
           fl='W', ptgp='X', comp='Y', newsale='Z')
XS_KINDS = ['零售', '批发', '大客户', '内部', '其他']

# ---- 配套业务（精品、装潢、保险、上牌、金融、延保、二手车）
PT1 = 6003
PTc = dict(date='A', store='B', vin='C', cust='D', payer='E', item='F', desc='G', rev='H', cost='I', src='J', vendor='K', reb='L',
           reb_org='M', note='N', store_u='O', tip='P', ok='Q', ym='R', vrow='S', payer_u='T', stock='U')
PT_ITEMS = ['精品', '装潢', '保险', '上牌', '金融服务', '延保', '二手车', '其他']
PT_SRC = ['服务方', '库存']

# ---- 售后结算（一张结算单一行，或按天、按类型汇总一行）
SH1 = 6003
SHc = dict(date='A', store='B', no='C', plate='D', vin='E', cust='F', payer='G', kind='H', cnt='I', labor='J', parts='K', other='L',
           disc='M', total='N', pcost='O', ocost='P', vendor='Q', staff='R', note='S', tip='T', ok='U', ym='V', payer_u='W', inner='X',
           cnt_u='Y')
SH_KINDS = ['保养', '机修', '钣喷', '事故理赔', '保修索赔', '美容', '内部', '其他']

# ---- 配件入库（配件、精品、油品采购）、配件盘点（月末库存金额）
PJ1 = 3003
PJc = dict(date='A', store='B', vendor='C', doc='D', kind='E', amt='F', note='G', tip='H', ok='I', ym='J')
PJ_KINDS = ['配件', '精品', '油品', '其他']
PD1 = 303
PDc = dict(store='A', month='B', amt='C', src='D', note='E', tip='F', ym='G', dup='H')
PD_SRC = ['系统库存', '盘点']

# ---- 返利登记（厂家返利：计提、抵货款）
FL1 = 2003
FLc = dict(date='A', store='B', maker='C', item='D', vin='E', amt='F', way='G', cdate='H', camt='I', note='J', tip='K', ok='L',
           ym='M', cym='N', vrow='O', store_u='P', s1='Q', s2='R', s3='S', cok='T', a1='U', a2='V', a3='W', c1='X', c2='Y', c3='Z')
FL_ITEMS = ['单车返利', '季度返利', '年度返利', '市场支持', '置换补贴', '其他']
FL_WAYS = ['抵货款', '现金到账']

# ---- 运营费用（发生了还没付的：计提工资、房租、广告、金融手续费…；付的时候资金台帐记「付款」）
FY1 = 3003
FYc = dict(date='A', store='B', cat='C', party='D', person='E', memo='F', amt='G', doc='H', note='I', type='J', ym='K', a1='L', a2='M',
           a3='N', tip='O')

# ---- 固定资产
GD1 = 303
GDc = dict(no='A', store='B', name='C', kind='D', buy='E', cost='F', salv_rate='G', years='H', pre='I', disp='J', disp_amt='K', note='L',
           salv='M', mdep='N', s_nat='O', base='P', s0='Q', n='R', last='S', last_adj='T', end='U', disp_i='V', cum_disp='W', acq='X',
           open='Y', p1='Z', p2='AA', p3='AB', tip='AC')
GD_KINDS = ['展厅设备', '维修设备', '办公设备', '电子设备', '车辆', '其他']

# ---- 长期待摊（展厅装修等）
TX1 = 203
TXc = dict(no='A', store='B', name='C', cost='D', start='E', months='F', pre='G', note='H',
           mamt='I', s_nat='J', base='K', s0='L', n='M', last='N', last_adj='O', acq='P', open='Q', p1='R', p2='S', p3='T', tip='U')
