"""A077 (邦远, 商标辅料制造) — sheet names, capacities and column letters of the entry book."""

ENTRY_FILE = 'A077-1_录入本.xlsx'
REPORT_FILE = 'A077-2_报表本.xlsx'
CO = 'A077 邦远'

JC = '基础资料'
ZJ = '资金台帐'
XS = '销售对账'
CG = '采购入账'
CB = '成本明细'
FX = '粘贴_销项发票'
JX = '粘贴_进项发票'
ENTRY_SHEETS = [JC, ZJ, XS, CG, CB, FX, JX]

# ---- 基础资料 blocks
ACC0, ACC1 = 5, 28            # 资金账户 A..E, 合计 on 29
ACC_TOTAL = 29
INV_TITLE, INV_HEAD, INV0, INV1 = 31, 32, 33, 38   # 库存盘点 A..E
SUB0, SUB1 = 5, 84            # 科目表 G..P
PTY0, PTY1 = 5, 504           # 往来单位 R..AF

ATTRS = ['收入', '成本', '制造费用', '费用', '税费', '资产', '往来', '借款', '内部转账', '不计损益']
PARTY_TYPES = ['客户', '供应商', '客户+供应商', '个人', '其他']
SUP_CATS = ['原材料', '外发加工', '辅助材料', '备品配件', '设备', '水电房租', '餐费', '其他']
ACC_TYPES = ['银行', '现金', '微信', '支付宝', '个人代付', '其他']

# 科目表 columns
SUBc = dict(gl='G', det='H', attr='I', note='J', key='K', glseq='L', gllist='M', expglseq='N', memoglseq='O', costlist='P')
# 往来单位 columns
PTYc = dict(code='R', name='S', type='T', cat='U', full='V', taxid='W', inv='X', rate='Y', ar0='Z', ap0='AA',
            uninv_s0='AB', uninv_p0='AC', note='AD', cseq='AE', sseq='AF')

R0 = 4
ZJ1 = 5003   # 资金台帐 5000 rows
XS1 = 8003   # 销售对账 8000（2022 年 3 月约 390 行／月）
CG1 = 3003   # 采购入账 3000
CB1 = 2003   # 成本明细 2000
FP1 = 2003   # 发票 2000 each

ZJc = dict(date='A', voucher='B', acct='C', gl='D', party='E', det='F', memo='G', inc='H', out='I', peer='J',
           handler='K', note='L', bal='M', tip='N', attr='O', ym='P', acct_type='Q', peer_type='R')
XSc = dict(cust='A', dn='B', po='C', plate='D', spec='E', item='F', shuttles='G', strips='H', qty='I', price='J',
           taxed='K', amt_raw='L', date_in='M', kind='N', rate_in='O', note='P', date='Q', ym='R', amt='S',
           inv='T', rate='U', taxpt='V', tip='W')
CGc = dict(date='A', sup='B', kind='C', doc='D', item='E', qty='F', price='G', amt_raw='H', inv_in='I', note='J',
           amt='K', cat='L', ym='M', inv='N', tip='O')
CBc = dict(month='A', cat='B', det='C', amt='D', src='E', note='F', ym='G', tip='H')
# invoice paste sheets: pasted A..Z, auto AA..AK
FPc = dict(no='AA', date='AB', party_full='AC', net='AD', tax='AE', gross='AF', status='AG', counted='AH',
           party='AI', ym='AJ', tip='AK')
INV_HEADERS = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期',
               '金额', '税额', '价税合计', '发票来源', '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']
