"""A078 (三家公司：汽修／物业／租车) — sheet names, capacities and columns of the two books."""

ENTRY_FILE = 'A078-1_录入本.xlsx'
REPORT_FILE = 'A078-2_报表本.xlsx'
CO = 'A078'

# ---------------------------------------------------------------- entry book sheets
JC = '基础资料'
LB = '收支类别'
WL = '往来单位'
QC = '期初余额'
ZJ = '资金流水'
YS = '应收应付登记'
XS = '汽修_销售导入'
CG = '汽修_采购导入'
LL = '汽修_领料导入'
BL = '汽修_补录调整'
HT = '合同'
SF = '收费账单'
CL = '车辆台账'
DK = '贷款台账'
NB = '内部交易'
ENTRY_SHEETS = [JC, LB, WL, QC, ZJ, YS, XS, CG, LL, BL, HT, SF, CL, DK, NB]
MSG = '提示文字'                # hidden sheet: the texts of the 问题提示 columns (formulas return a number → text)

R0 = 4                       # first data row on list sheets (title 1, note 2, header 3)

# ---- 基础资料 blocks (section label row 3, header row 4, data from row 5)
B0 = 5
ENT1 = 34                    # 主体 A..D (E: 公司序号 helper)
ACC1 = 64                    # 资金账户 F..T
DEP1 = 24                    # 部门 V..Y
GRP1 = 64                    # 修理组→部门 AA..AB
UNIT1 = 104                  # 物业单元 AD..AG
COL1 = 34                    # AI: compact list of the companies (+ 通用) for dropdowns
PROJ1 = 254                  # AK: compact list 物业单元 + 车牌 + 贷款号 for the 项目 dropdown
MAP1 = 504                   # 月结车辆（车牌→客户） AM..AO
WH1 = 24                     # 仓库设置 AQ..AT
ENTc = dict(name='A', type='B', full='C', note='D', cseq='E')
ACCc = dict(name='F', type='G', owner='H', open='I', bank='J', tail='K', bill='L', due='M', limit='N', note='O',
            bal='P', otype='Q', used='R', avail='S', tip='T')
DEPc = dict(name='V', common='W', ratio='X', note='Y')
GRPc = dict(group='AA', dept='AB')
UNITc = dict(name='AD', co='AE', kind='AF', note='AG')
COLc, PROJc = 'AI', 'AK'
MAPc = dict(plate='AM', cust='AN', note='AO')
WHc = dict(name='AQ', mode='AR', dept='AS', note='AT')
WH_MODES = ['入库存', '直接进成本']

# ---- 收支类别 (header row 3, data from 4) + 业务性质说明 on the right
LB1 = 153
LBc = dict(name='A', attr='B', co='C', src='D', note='E', tip='F')
NATc = dict(name='H', dir='I', note='J', needcat='K', needparty='L', peer='M', sign='N')

# ---- 往来单位 (header row 3, data from 4)
WL1 = 803                    # 800 parties
WLc = dict(name='A', type='B', co='C', settle='D', days='E', full='F', contact='G', ent='H', note='I', tip='J', pick='L')
PICK1 = WL1 + 30             # L: 主体 + 往来单位 (the 往来单位 dropdown of the journal)

# ---- 期初余额 (settings C3..C5, header row 6, data from 7)
QC_DATE, QC_QX, QC_INREP = 'C3', 'C4', 'C5'
Q0 = 7
QA1, QB1, QO1 = 506, 106, 56
QAc = dict(co='A', party='B', ar='C', ap='D', date='E', note='F', tip='G')
QBc = dict(debtor='I', creditor='J', amt='K', note='L', tip='M')
QOc = dict(co='O', item='P', amt='Q', note='R', tip='S')
OPEN_ITEMS = ['存货', '其他固定资产净值', '付出押金', '收取押金', '其他借款', '实收资本', '其他资产', '其他负债']

# ---- 资金流水 (the unified cash journal) — inputs A..Q, automatic R..AH
ZJ1 = 6003                   # 6000 rows
ZJc = dict(date='A', voucher='B', acct='C', inc='D', out='E', nature='F', co='G', cat='H', party='I', dept='J', proj='K',
           peer='L', memo='M', handler='N', interest='O', disc='P', note='Q',
           bal='R', tip='S', ym='T', owner='U', atype='V', cou='W', powner='X', debtor='Y', creditor='Z', wamt='AA',
           int_used='AB', cardp='AC', attr='AD', pl='AE', to='AF', frm='AG', amt='AH', nidx='AI', lrow='AJ')
ZJ_LAST = 'AJ'

# 业务性质: (name, direction shown to mom, explanation)
NATURES = [
    ('营业收入', '收', '现收的营业收入（没有先挂应收的）。收支类别选收入类；退给客户记支出'),
    ('收回应收', '收', '收客户欠款：汽修导入的维修单、收费账单、应收登记、期初应收。往来单位选客户；结算时给的优惠填「优惠/折让」列'),
    ('其他收入', '收', '利息、补贴、废品等非主营收入'),
    ('费用支出', '付', '现付的成本费用（收支类别选成本费用类）；退回来的记收入（冲减）'),
    ('支付应付', '付', '付供应商欠款：汽修采购导入、补录、应付登记、期初应付。现结的供应商也选这个；供应商给的优惠填「优惠/折让」列'),
    ('账户互转', '转', '两个账户之间转钱（对方账户必填）；两个账户归属人不同会自动记往来'),
    ('信用卡还款', '转', '还信用卡：从哪个账户还的填在对方账户；不填＝持卡人用没记账的钱自己还'),
    ('往来款', '收/付', '公司跟老板、股东、其他公司或外部单位借进借出、代收代付（要用公司自己的账户）'),
    ('借款收到', '收', '借款到账：项目填贷款号（贷款台账），或往来单位填出借人'),
    ('还贷款', '付', '按贷款台账还款，项目填贷款号，自动拆本金和利息（利息算财务费用，本金不算费用）'),
    ('归还借款', '付', '没有贷款台账的借款还本金（往来单位选出借人）'),
    ('资产购置', '付', '买车、设备等；买车的项目填车牌（车辆台账）'),
    ('收押金', '收', '收租户、租车客户押金'),
    ('退押金', '付', '退还租户、租车客户押金'),
    ('付押金', '付', '付给房东等的押金'),
    ('收回押金', '收', '房东等退回的押金'),
    ('股东投资', '收', '股东出资（往来单位选股东）；从股东自己有记账的账户转进来，对方账户填那个账户'),
    ('利润分配', '付', '分红给股东（往来单位选股东）'),
]
NATURE_NAMES = [n[0] for n in NATURES]
TRANSFER_OK = ('账户互转', '信用卡还款', '股东投资', '利润分配')        # natures that may have 对方账户
PL_NATURES = ('营业收入', '其他收入', '费用支出')                      # natures that need a 收支类别
PARTY_NATURES = ('收回应收', '支付应付', '往来款', '归还借款', '收押金', '退押金', '付押金', '收回押金', '股东投资', '利润分配')
ONLY_IN = ('借款收到', '收押金', '收回押金', '股东投资')
ONLY_OUT = ('还贷款', '归还借款', '退押金', '付押金', '利润分配', '资产购置')

# ---- 应收应付登记
YS1 = 1503
YSc = dict(date='A', co='B', kind='C', party='D', doc='E', cat='F', dept='G', proj='H', amt='I', due='J', memo='K',
           note='L', tip='M', ym='N', due_used='O', attr='P', pl='Q')
YS_KINDS = ['应收', '应付']

# ---- 汽修 imports: pasted export in A..Z (header row 3), 批次 in AA, automatic columns from AB, header positions on row 3
XS1 = 10003                  # 10000 lines (维修清单汇总表)
CG1 = 5003                   # 5000 lines (入库明细表)
LL1 = 5003                   # 5000 lines (维修领料统计表)
XSc = dict(batch='AA', doc='AB', date='AC', cust='AD', dept='AE', labor='AF', parts='AG', other='AH', total='AI',
           ym='AJ', counted='AK', last='AL', docamt='AM', plate='AN', inner='AO', tip='AP', block='AQ', first='AR',
           run='AS', gzraw='AT', grp='AU', grpf='AV', grpb='AW')
CGc = dict(batch='AA', doc='AB', date='AC', sup='AD', item='AE', wh='AF', qty='AG', amt='AH', ym='AI', counted='AJ',
           mode='AK', dept='AL', tip='AM', block='AN', first='AO')
LLc = dict(batch='AA', date='AB', plate='AC', item='AD', qty='AE', cost='AF', sales='AG', dept='AH', ym='AI', key='AJ',
           counted='AK', tip='AL', block='AM', first='AN', group='AO')
# fields read from the paste area: (key, label, header names tried in order, default column if no header matches)
XS_POS = [('doc', '单号', ['单号', '结算单号'], 4), ('date', '日期', ['完工日期', '结算日期', '开单日期', '日期'], 3),
          ('gz', '挂账单位', ['挂账单位', '客户名称', '单位名称', '客户'], 0), ('owner', '车主', ['车主'], 5),
          ('plate', '车牌', ['车牌', '车牌号'], 6), ('group', '修理组', ['修理组', '班组'], 13),
          ('labor', '工时', ['工时费(折后)', '工时费（折后）', '工时费'], 12), ('parts', '配件', ['配件费', '材料费'], 19),
          ('total', '合计', ['合计金额', '结算金额', '合计'], 24)]
CG_POS = [('doc', '单号', ['单号', '入库单号'], 1), ('date', '日期', ['日期', '入库日期'], 3), ('sup', '供应商', ['供应商', '供应商名称'], 4),
          ('item', '商品', ['商品名称', '配件名称'], 8), ('wh', '仓库', ['仓库'], 12), ('qty', '数量', ['数量'], 13),
          ('amt', '含税金额', ['含税金额', '金额'], 20), ('freight', '运费', ['运费'], 22)]
LL_POS = [('date', '日期', ['领料日期', '日期'], 2), ('plate', '车牌', ['车牌', '车牌号'], 4), ('code', '编码', ['配件编码'], 6),
          ('item', '配件', ['配件名称'], 7), ('qty', '数量', ['数量'], 10), ('cost', '总成本', ['总成本', '成本金额'], 15),
          ('sales', '销售金额', ['销售金额'], 19), ('group', '部门', ['部门', '修理组', '班组'], 22)]
XS_POS0, CG_POS0, LL_POS0 = 'AY', 'AQ', 'AQ'      # first header-position helper column
# expected export headers (row 3 pre-filled)
XS_HEADERS = ['开单日期', '进厂日期', '完工日期', '单号', '车主', '车牌', '车型', '车架号码', '修理类别', '修理项目', '工时费原价',
              '工时费(折后)', '修理组', '修理工', '配件名称', '数量', '单位', '单价', '配件费', '其它杂费', '杂费金额', '工时折扣',
              '税金', '合计金额']
CG_HEADERS = ['单号', None, '日期', '供应商', None, None, '商品编码', '商品名称', '自定义', None, '规格', '仓库', '数量', '单位',
              '单价', '税前金额', None, '税额', None, '含税金额', None, '运费']
LL_HEADERS = ['领料员', '领料日期', None, '车牌', None, '配件编码', '配件名称', '自定义', '性质', '数量', None, '索赔价', None,
              '单个成本', '总成本', None, '索赔毛利', None, '销售金额', '销售毛利', '工种', '部门', '二级性质']

# ---- 汽修_补录调整
BL1 = 1003
BLc = dict(date='A', kind='B', sup='C', item='D', qty='E', amt='F', dept='G', reason='H', doc='I', note='J', tip='K',
           ym='L', inv='M', cost='N', ap='O')
BL_KINDS = ['补录入库', '补录直接领用', '盘盈', '盘亏', '其他调整']

# ---- 合同 / 收费账单
HT1 = 303
HTc = dict(id='A', co='B', dir='C', obj='D', party='E', start='F', end='G', rent='H', cycle='I', deposit='J', cat='K',
           remind='L', status='M', note='N', tip='O', months='P', left='Q', cat_used='R', otype='S')
HT_DIRS = ['出租', '承租']
HT_STATUS = ['执行中', '已续签', '已退租', '已终止']
CYCLES = ['月', '季', '半年', '年']
SF1 = 1503
SFc = dict(month='A', cid='B', rent='C', water='D', power='E', loss='F', mgmt='G', park='H', tax='I', other='J', memo='K',
           due='L', tip='M', co='N', dir='O', obj='P', party='Q', rent_used='R', total='S', ym='T', due_used='U', rcat='V',
           rattr='W')
# charge columns of 收费账单 → (category when we lease out, category when we rent in)
SF_CHARGES = [('water', '水费收入', '水费支出'), ('power', '电费收入', '电费支出'), ('loss', '电损费收入', '电费支出'),
              ('mgmt', '管理卫生费收入', '物业管理费支出'), ('park', '停车费收入', '其他费用'), ('tax', '租赁税收入', '其他税费'),
              ('other', '其他收入', '其他费用')]

# ---- 车辆台账 / 贷款台账 / 内部交易
CL1 = 103
CLc = dict(plate='A', model='B', co='C', buy='D', cost='E', months='F', resid='G', acc0='H', loan='I', ins='J', insp='K',
           status='L', disposed='M', note='N', tip='O', mdep='P', start='Q', end='R', dispym='S', acc0u='T')
DK1 = 53
DKc = dict(id='A', co='B', lender='C', plate='D', principal='E', rate='F', n='G', first='H', method='I', pay_in='J',
           mode='K', lent='L', paid0='M', note='N', tip='O', pay='P', rem0='Q')
LOAN_METHODS = ['等额本息', '等额本金', '先息后本']
LOAN_MODES = ['现金到账', '直付卖家', '期初已有']
NB1 = 503
NBc = dict(date='A', kind='B', a='C', b='D', cat_a='E', cat_b='F', amt='G', dept='H', proj='I', memo='J', tip='K', ym='L',
           catb='M', attra='N', attrb='O')
NB_KINDS = ['公司间服务', '费用分摊']

# ---- fixed category names the books post to automatically
CAT_LABOR, CAT_PARTS, CAT_OTHER_REPAIR = '维修工时收入', '维修配件收入', '维修其他收入'
CAT_MATERIAL, CAT_DIRECT, CAT_ADJ = '配件材料成本', '直接耗材', '库存盘点损益'
CAT_DEP, CAT_INTEREST = '车辆折旧', '贷款利息'
CAT_SDISC, CAT_PDISC = '销售折让', '采购优惠'
CAT_DISPOSAL = '资产处置损益'

ATTRS = ['主营收入', '其他收入', '营业成本', '期间费用', '财务费用', '税费', '其他支出']
INCOME_ATTRS = ('主营收入', '其他收入')
ENTITY_TYPES = ['公司', '个人', '其他']
ACC_TYPES = ['银行', '现金', '微信', '支付宝', '信用卡', '其他']
PARTY_TYPES = ['客户', '供应商', '租户', '房东', '租车客户', '贷款机构', '员工', '股东', '其他']
SETTLE = ['现结', '月结']
