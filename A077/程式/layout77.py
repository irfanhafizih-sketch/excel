"""A077 (邦远, 商标辅料制造) 第二版 — sheet names, capacities and column letters of the entry book."""

ENTRY_FILE = 'A077-1_录入本.xlsx'
REPORT_FILE = 'A077-2_报表本.xlsx'
CO = 'A077 邦远'

JC = '基础资料'
QC = '期初余额'
ZJ = '资金台帐'
XS = '销售对账'
CG = '采购入账'
CB = '成本明细'
YG = '员工名册'
GZ = '工资明细'
GD = '固定资产'
JK = '借款'
FX = '粘贴_销项发票'
JX = '粘贴_进项发票'
MSG = '提示文字'
ENTRY_SHEETS = [JC, QC, ZJ, XS, CG, CB, YG, GZ, GD, JK, FX, JX, MSG]

R0 = 4        # first data row of the list sheets (header on row 3)
B0 = 5        # first data row of 基础资料 (header on row 4)

# ---- 基础资料: 资金账户 A..G
ACC0, ACC1, ACC_TOTAL = 5, 28, 29
ACCc = dict(name='A', type='B', pub='C', open='D', bal='E', note='F', gl='G')
ACC_TYPES = ['银行', '现金', '微信', '支付宝', '个人代付', '其他']
ACC_GL = {'银行': '银行存款', '现金': '库存现金', '微信': '其他货币资金', '支付宝': '其他货币资金', '个人代付': '其他应付款',
          '其他': '其他货币资金'}
CASH_GL = [('1001', '库存现金'), ('1002', '银行存款'), ('1012', '其他货币资金')]
PUB = ['公帐', '私帐']
# ---- 公司设置 (label in A, value in B)
SET_TITLE = 31
SET_NAME, SET_OPEN, SET_MAKER, SET_CHECK = 32, 33, 34, 35
# ---- 库存盘点 A..D
INV_TITLE, INV_HEAD, INV0, INV1 = 37, 38, 39, 46
# ---- 采购入账 → 记账科目 (按供应类别) A..D
MAP_TITLE, MAP_HEAD, MAP0, MAP1 = 48, 49, 50, 59
N_MAP = MAP1 - MAP0 + 1

# ---- 科目表 I..O (+ helpers P..Y)
SUB0, SUB1 = 5, 104
SUBc = dict(code='I', gl='J', det='K', attr='L', item='M', cf='N', auto='O', note='P',
            key='Q', attrkey='R', glseq='S', gllist='T', expglseq='U', costseq='V', costlist='W', glcode='X', item_u='Y',
            cf_u='Z', tip='AA')
ATTRS = ['收入', '营业成本', '成本', '制造费用', '费用', '税费', '资产', '往来', '借款', '内部转账', '不计损益']
PL_ATTRS = ['收入', '营业成本', '制造费用', '费用', '税费']
ITEMS = ['货币资金', '应收账款', '预付账款', '其他应收款', '存货', '固定资产', '累计折旧', '无形资产', '累计摊销', '长期待摊费用',
         '短期借款', '应付账款', '预收账款', '应付职工薪酬', '应交税费', '应付利息', '其他应付款', '长期借款', '实收资本',
         '资本公积', '盈余公积', '未分配利润']
CF_CATS = ['销售', '采购', '薪酬', '税费', '其他经营', '资产', '借款', '利息', '投资']

# ---- 往来单位 AC..AR
PTY0, PTY1 = 5, 604
PTYc = dict(code='AC', name='AD', type='AE', cat='AF', full='AG', taxid='AH', inv='AI', rate='AJ', ar0='AK', ap0='AL',
            uninv_s0='AM', uninv_p0='AN', note='AO', cseq='AP', sseq='AQ', tip='AR')
PARTY_TYPES = ['客户', '供应商', '客户+供应商', '个人', '其他']
SUP_CATS = ['原材料', '外发加工', '辅助材料', '备品配件', '设备', '水电房租', '餐费', '其他']

# subjects the automatic vouchers post to (总帐, 明细); they must stay in the 科目表 with these names
SYS = dict(ar=('应收账款', '客户货款'), ap=('应付账款', '供应商货款'),
           rev_no=('主营业务收入', '不开票'), rev_inv=('主营业务收入', '开票'), rev_tax=('主营业务收入', '开票税点'),
           wip_adj=('生产成本', '盘点调整'), cogs_adj=('主营业务成本', '盘点差异'),
           wage_mfg=('制造费用', '工资（工资表）'), wage_adm=('管理费用', '工资（工资表）'), wage_pay=('应付职工薪酬', '工资'),
           dep_mfg=('制造费用', '折旧摊销'), dep_adm=('管理费用', '折旧摊销'),
           fa=('固定资产', ''), acc_dep=('累计折旧', ''), ia=('无形资产', ''), acc_amort=('累计摊销', ''), ltpe=('长期待摊费用', ''),
           fa_clear=('其他应付款', '设备款'), disp_loss=('营业外支出', '资产处置损失'),
           int_exp=('财务费用', '借款利息'), int_pay=('应付利息', ''),
           st_loan=('短期借款', ''), lt_loan=('长期借款', ''), re=('利润分配', '未分配利润'), pending=('待查', ''))
WIP = '生产成本'
COGS = '主营业务成本'
FA_CATS = ['固定资产', '无形资产', '长期待摊费用']
FA_GRPS = ['制造', '管理']

# ---- 期初余额 (other opening balances) A..F + auto G..I
QC1 = 103
QCc = dict(gl='A', det='B', party='C', dr='D', cr='E', note='F', key='G', item='H', tip='I')

# ---- 资金台帐
ZJ1 = 5003
ZJc = dict(date='A', voucher='B', acct='C', gl='D', party='E', det='F', memo='G', inc='H', out='I', peer='J',
           handler='K', note='L', ref='M',
           bal='N', tip='O', attr='P', ym='Q', acct_type='R', peer_type='S', pub='T', vno='U', acct_gl='V',
           peer_gl='W', peer_det='X', peer_key='Y', acct_key='Z', cf='AA', cash='AB', int_base='AC', mseq='AD', vkey='AE')

# ---- 销售对账: A..Y = 生产系统导出的产值表原样，Z..AC 手填，AD 起自动
XS1 = 10003
XS_EXPORT = ['选择', '客户', '生产单号', '出库单号', '版号/款号', '品名', '规格', '数量', '单价', '金额', '日期',
             '备注/采购单号/订单号/合同编号/营业单号', '客户生产单号/物料编号', '出库人', '种类', '方式', '已对账', '对账日期',
             '已开票', '发票号', '开票单位', '开票日期', '已收款', '收款日期', '财务备注']
XSc = dict(sel='A', cust='B', po='C', dn='D', plate='E', item='F', spec='G', qty='H', price='I', amt_raw='J', date_raw='K',
           remark='L', cpo='M', shipper='N', kind='O', way='P', recon='Q', recon_date='R', invd='S', inv_no='T',
           inv_unit='U', inv_date='V', paid='W', paid_date='X', fnote='Y',
           typ='Z', inv_in='AA', rate_in='AB', batch='AC',
           date='AD', ym='AE', amt='AF', inv='AG', rate='AH', taxpt='AI', tip='AJ', knd='AK', key='AL', blk='AM',
           first='AN', cnt='AO')

# ---- 采购入账
CG1 = 3003
CGc = dict(date='A', sup='B', kind='C', doc='D', item='E', qty='F', price='G', amt_raw='H', inv_in='I', note='J',
           amt='K', cat='L', ym='M', inv='N', tip='O', map='P', knd='Q', mgl='R', mkey='S')

# ---- 成本明细
CB1 = 2003
CBc = dict(month='A', cat='B', det='C', amt='D', src='E', note='F', ym='G', tip='H')

# ---- 员工名册 (A..K) + 每月核对数 (M..T)
YG1 = 203
YGc = dict(name='A', code='B', dept='C', grp='D', start='E', end='F', open_pub='G', open_pri='H', note='I', status='J', tip='K')
YC1 = 63
YCc = dict(month='M', decl='N', tax='O', ss='P', ref='Q', note='R', ym='S', tip='T')

# ---- 工资明细: B..Y 跟原来的工资表一样（有框线的部分），Z..AF 申报工资／私卡和发放，AG 起自动
G0, GZ1 = 5, 1204
GZc = dict(month='A', no='B', dept='C', name='D', base='E', days='F', day='G', night='H', paid_leave='I', leave_days='J',
           ot_h='K', piece='L', time='M', quality='N', meal='O', ot_pay='P', housing='Q', leave_pay='R', gross='S',
           back='T', ss='U', tax='V', ded='W', net='X', remark='Y',
           decl='Z', pri='AA', pub_date='AB', pub_paid='AC', pri_date='AD', pri_paid='AE', pay_note='AF',
           ym='AG', grp='AH', pub_ym='AI', pri_ym='AJ', t_gross='AK', t_net='AL', t_time='AM', pub_due='AN',
           pri_due='AO', tip='AP', key='AQ', has='AR')

# ---- 固定资产
GD1 = 303
GDc = dict(no='A', name='B', cat='C', grp='D', date='E', cost='F', months='G', salv_rate='H', pre_dep='I', disp_date='J',
           note='K', salv='L', mdep='M', acq='N', s0='O', base='P', n='Q', last='R', last_adj='S', end='T', disp='U',
           cum_disp='V', open='W', tip='X')

# ---- 借款
JK1 = 53
JKc = dict(no='A', lender='B', kind='C', date='D', due='E', principal='F', rate='G', accrue='H', open='I', note='J',
           borrowed='K', repaid='L', bal='M', int_paid='N', status='O', tip='P', mrate='Q', open_int='R')
LOAN_KINDS = ['短期借款', '长期借款']

# ---- 发票粘贴表: A..Z 导出原样，AA..AK 自动
FP1 = 2003
FPc = dict(no='AA', date='AB', party_full='AC', net='AD', tax='AE', gross='AF', status='AG', counted='AH',
           party='AI', ym='AJ', tip='AK')
INV_HEADERS = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期',
               '金额', '税额', '价税合计', '发票来源', '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']

# ---- 自动凭证（报表本「转账分录」）：每个月固定几张转账凭证
N_MONTHS = 60          # 从开账月起 60 个月
N_COSTCAT = 8          # 成本类别（生产成本的明细）最多 8 个
