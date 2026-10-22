"""A081 (煤炭贸易＋加工：母公司、子公司、合作人) — sheet names, capacities and column letters of the entry book."""

ENTRY_FILE = 'A081-1_录入本.xlsx'
REPORT_FILE = 'A081-2_报表本.xlsx'
CO = 'A081'

JC = '基础资料'
MZ = '煤种配方'
WL = '往来单位'
LB = '收支类别'
QC = '期初数据'
RB = '日报明细'
JG = '加工单'
PD = '盘点损耗'
ZJ = '资金台帐'
FY = '费用登记'
GZ = '工资表'
HT = '合同登记'
JX = '进项发票'
XX = '销项发票'
GD = '固定资产'
HZ = '合作项目'
MSG = '提示文字'
ENTRY_SHEETS = [JC, MZ, WL, LB, QC, RB, JG, PD, ZJ, FY, GZ, HT, JX, XX, GD, HZ, MSG]

N_CO = 4                 # 公司（母公司＋子公司）最多 4 家；报表按 4 家排版
R0 = 4                   # first data row of the list sheets (header on row 3)
FAR = 99999

# ---- 基础资料
SET = dict(name=5, open=6, maker=7, vat=8, frt_vat=9, frt_pt=10, loss=11, edu=12, edu2=13, stamp=14, stamp_buy=15, stamp_sale=16,
           micro_inc=17, micro_emp=18, micro_asset=19, micro_rate=20, cit=21, credit=22, iit_base=23, unbilled=24)
SET_LABELS = {'name': '集团（报表抬头）', 'open': '开账日期', 'maker': '制表人', 'vat': '增值税税率（煤炭）', 'frt_vat': '运费发票税率（默认）',
              'frt_pt': '网络货运平台税点（默认）', 'loss': '允许亏吨（吨/车，超过的按煤价扣运费）', 'edu': '教育费附加', 'edu2': '地方教育附加',
              'stamp': '印花税税率（买卖合同）', 'stamp_buy': '印花税核定比例（采购）', 'stamp_sale': '印花税核定比例（销售）',
              'micro_inc': '小微：年应纳税所得额不超过', 'micro_emp': '小微：从业人数不超过', 'micro_asset': '小微：资产总额不超过',
              'micro_rate': '小微企业实际税负', 'cit': '企业所得税税率', 'credit': '客户默认信用额度', 'iit_base': '个税每月减除费用',
              'unbilled': '没开票的销售也算销项税（是/否）'}
SET_DEFAULTS = {'vat': 0.13, 'frt_vat': 0.09, 'frt_pt': 0.061, 'loss': 0.2, 'edu': 0.03, 'edu2': 0.02, 'stamp': 0.0003, 'stamp_buy': 1,
                'stamp_sale': 1, 'micro_inc': 3000000, 'micro_emp': 300, 'micro_asset': 50000000, 'micro_rate': 0.05, 'cit': 0.25,
                'credit': 3500000, 'iit_base': 5000, 'unbilled': '否'}
CO0 = 5                  # 公司 rows 5..8
COc = dict(name='E', full='F', kind='G', party='H', vat_kind='I', city='J', half='K', emp='L', asset='M', note='N')
CO_KINDS = ['母公司', '子公司']
ACC0, ACC1 = 13, 42      # 资金账户 rows 13..42（公司表下面）
ACCc = dict(name='E', co='F', type='G', open='H', no='I', note='J', bal='K', co_u='L', tip='M')
ACC_TYPES = ['银行', '现金', '微信', '支付宝', '承兑', '个人代付', '其他']
EMP0, EMP1 = 5, 104      # 员工 rows 5..104
EMPc = dict(name='Q', co='R', post='S', idno='T', start='U', end='V', sad='W', note='X', co_u='Y', tip='Z')
POSTS = ['加工', '管理', '销售']

# ---- 煤种配方
MZ1 = 203
MZc = dict(name='A', kind='B', kcal='C', ash='D', water='E', sulfur='F', vol='G', size='H', price='I', note='J', tip='K')
COAL_KINDS = ['原煤', '块煤', '沫煤', '混煤', '精煤', '兰炭', '煤泥', '配煤产品', '其他']
PF0, PF1 = 4, 103        # 配方 rows 4..103
PFc = dict(prod='M', m1='N', p1='O', m2='P', p2='Q', m3='R', p3='S', loss='T', fee='U', note='V', tip='W')

# ---- 往来单位
WL1 = 803
WLc = dict(name='A', kind='B', short='C', tax_no='D', bank='E', contact='F', phone='G', credit='H', pt='I', frt_vat='J', note='K',
           tip='L', co_i='M', pt_u='N', fv_u='O', credit_u='P')
WL_KINDS = ['客户', '供应商', '承运商', '合作人', '内部公司', '个人', '其他']

# ---- 收支类别（类型决定怎么记）
LB1 = 83
LBc = dict(name='A', type='B', grp='C', tax='D', note='E', tip='F', typ_u='G', grp_u='H')
LB_TYPES = ['收款', '付款', '费用', '收入', '进货费用', '加工费用', '税费', '发工资', '社保公积金', '往来', '借入', '还款', '合作人投入',
            '合作人退回', '股东投入', '分红', '资产购置', '资产处置', '内部转账']
EXP_GROUPS = ['销售费用', '管理费用', '财务费用', '营业外支出', '其他业务成本']
INC_GROUPS = ['其他业务收入', '营业外收入', '利息收入']
TAX_KINDS = ['增值税', '附加税', '印花税', '企业所得税', '个人所得税', '其他税费']
ACCR_TYPES = ['费用', '收入', '进货费用', '加工费用']        # 费用登记能选的类型

# ---- 期初数据（开账那天）
QK1 = 303                # 期初库存 rows 4..303
QKc = dict(co='A', coal='B', qty='C', amt='D', note='E', price='F', co_u='G', tip='H', co_i='I', coal_i='J')
QW1 = 503                # 期初往来 rows 4..503
QWc = dict(co='L', party='M', ar='N', ap='O', oar='P', oap='Q', note='R', co_u='S', tip='T', co_i='U', party_i='V')
QC_ITEMS = [('应付职工薪酬', '贷'), ('应交税费', '贷'), ('其他应付-社保公积金', '贷'), ('短期借款', '贷'), ('实收资本', '贷')]
QO0 = R0                 # 期初其他 rows 4..9, companies in U..X
QOc = dict(item='X', side='Y', c1='Z', c2='AA', c3='AB', c4='AC', note='AD')
QO_RE = QO0 + len(QC_ITEMS) + 1     # 开账未分配利润（倒算）row

# ---- 日报明细（一车一行：采购、销售、直发、调拨、内倒、调价）
RB1 = 5003
RB_COLS = [  # (key, header): inputs, then automatic columns, then hidden helpers
    ('date', '日期'), ('no', '单号'), ('type', '业务类型'), ('co', '公司'), ('coal', '煤种'), ('sup', '供应商'),
    ('cus', '客户（调拨＝收货公司）'), ('ht', '合同号'), ('bd', '磅单号'), ('truck', '车号'), ('src', '装货地'), ('dst', '卸货地'),
    ('g1', '原发毛重'), ('t1', '原发皮重'), ('n1', '原发净重'), ('g2', '到场毛重'), ('t2', '到场皮重'), ('n2', '到场净重'),
    ('bq', '采购结算数量（空＝原发净重）'), ('bp', '采购单价'), ('btax', '采购含税'), ('sq', '销售结算数量（空＝到场净重）'), ('sp', '销售单价'),
    ('stax', '销售含税'), ('adj', '调价金额（含税，多收为正）'), ('car', '承运商'), ('driver', '司机'), ('fp', '运费单价'),
    ('fq', '运费结算数量（空＝自动）'), ('fbonus', '司机补助'), ('finfo', '信息费（扣）'), ('fload', '装卸费（扣）'),
    ('fother', '其他扣奖（奖＋罚－）'), ('fdin', '亏吨扣款（空＝自动）'), ('fround', '抹零（是＝抹到十元，元＝抹到元，空／否＝不抹）'), ('proj', '合作项目'), ('att', '附件位置'), ('note', '备注'),
    ('co_u', '公司(用)'), ('ym', '年月'), ('bq_u', '采购数量(用)'), ('b_net', '采购不含税'), ('b_tax', '采购税额'), ('b_gross', '采购价税合计'),
    ('sq_u', '销售数量(用)'), ('s_net', '销售不含税'), ('s_tax', '销售税额'), ('s_gross', '销售价税合计'), ('fq_u', '运费数量(用)'),
    ('short', '亏吨'), ('fded', '亏吨扣款'), ('f_drv', '应付司机运费'), ('f_gross', '运费价税合计（应付承运商）'), ('f_vat', '运费进项税'),
    ('f_cost', '运费成本（不含税）'), ('to_co', '收货公司（集团内）'), ('in_q', '入库数量'), ('out_q', '出库数量'), ('tip', '提示'),
    ('ok', '有效'), ('co_i', '公司序'), ('coal_i', '煤种序'), ('to_i', '收货公司序'), ('sup_i', '供应商序'), ('cus_i', '客户序'),
    ('car_i', '承运商序'), ('n1_u', '原发净重(用)'), ('n2_u', '到场净重(用)'), ('in2_q', '收货数量'), ('proj_i', '合作序'), ('dup', '重复')]
RB_INPUT = [k for k, _ in RB_COLS[:RB_COLS.index(('note', '备注')) + 1]]
RB_HIDDEN = ['ok', 'co_i', 'coal_i', 'to_i', 'sup_i', 'cus_i', 'car_i', 'n1_u', 'n2_u', 'in2_q', 'proj_i', 'dup']


def _letters(n):
    out = []
    for i in range(1, n + 1):
        s_, k = '', i
        while k:
            k, rem = divmod(k - 1, 26)
            s_ = chr(65 + rem) + s_
        out.append(s_)
    return out


RBc = dict(zip([k for k, _ in RB_COLS], _letters(len(RB_COLS))))
RB_TYPES = ['采购', '销售', '直发', '调拨', '内倒', '采购调价', '销售调价']
TAX_FLAGS = ['含税', '不含税']

# ---- 加工单（破碎、筛分、配煤、烘干：投料＋产出）
JG1 = 503
JG_KEYS = ['date', 'no', 'co', 'kind', 'o1', 'q1', 'o2', 'q2', 'i1', 'iq1', 'i2', 'iq2', 'i3', 'iq3', 'w2', 'proj', 'note',
           'co_u', 'ym', 'src', 'i1_u', 'iq1_u', 'i2_u', 'iq2_u', 'i3_u', 'iq3_u', 'in_q', 'out_q', 'loss_q', 'tip',
           'ok', 'co_i', 'o1_i', 'o2_i', 'i1_i', 'i2_i', 'i3_i', 'w2_u', 'pf_row']
JGc = dict(zip(JG_KEYS, _letters(len(JG_KEYS))))
JG_KINDS = ['破碎', '筛分', '配煤', '烘干', '洗选', '其他']

# ---- 盘点损耗（月底盘点填实盘数量；损耗另外记）
PD1 = 503
PDc = dict(date='A', co='B', coal='C', kind='D', qty='E', way='F', note='G', co_u='H', ym='I', tip='J', ok='K', co_i='L', coal_i='M',
           seq='N')
PD_KINDS = ['盘点', '损耗']

# ---- 资金台帐（所有账户收支混合登记，每一行即时算本账户余额）
ZJ1 = 6003
ZJc = dict(date='A', acct='B', cat='C', party='D', memo='E', inc='F', out='G', peer='H', ref='I', proj='J', att='K', note='L',
           bal='M', co='N', type='O', ym='P', net='Q', tip='R', ok='S', co_i='T', peer_co='U', acct_i='V', grp='W', tax='X', party_i='Y',
           cat_i='Z', peer_i='AA', proj_i='AB', chk='AC')

# ---- 费用登记（发生了还没付或还没收的：应付的费用、应收的收入）
FY1 = 2003
FY_COLS = [('date', '日期'), ('co', '公司'), ('cat', '收支类别'), ('party', '往来单位（欠谁、谁欠）'), ('memo', '摘要'), ('amt', '金额（不含税）'),
           ('tax', '税额（有专票的填）'), ('ref', '关联单号'), ('proj', '合作项目'), ('note', '备注'),
           ('co_u', '公司(用)'), ('type', '类型'), ('ym', '年月'), ('total', '价税合计（欠的钱）'), ('tip', '提示'),
           ('ok', '有效'), ('co_i', '公司序'), ('grp', '归属'), ('party_i', '单位序'), ('cat_i', '类别序'), ('proj_i', '合作序')]
FY_INPUT = [k for k, _ in FY_COLS[:FY_COLS.index(('note', '备注')) + 1]]
FY_HIDDEN = ['ok', 'co_i', 'grp', 'party_i', 'cat_i', 'proj_i']
FYc = dict(zip([k for k, _ in FY_COLS], _letters(len(FY_COLS))))

# ---- 工资表（一人一月一行；个税按累计预扣法）
GZ1 = 2003
GZc = dict(ym='A', name='B', base='C', perf='D', allow='E', other='F', si='G', hf='H', sad='I', ded='J', free='K', co_si='L', note='M',
           co='N', post='O', gross='P', months='Q', c_inc='R', c_base='S', c_si='T', c_sad='U', c_ded='V', c_free='W', c_taxable='X',
           c_tax='Y', prev_max='Z', tax='AA', net='AB', tip='AC', ok='AD', ym_u='AE', co_i='AF', sad_u='AG', year='AH', emp_i='AI')

# ---- 合同登记
HT1 = 503
HTc = dict(no='A', co='B', kind='C', party='D', coal='E', sign='F', start='G', end='H', qty='I', price='J', amt='K', tax='L',
           quality='M', settle='N', att='O', note='P', amt_u='Q', co_u='R', tip='S', ok='T', co_i='U', party_i='V', dup='W')
HT_KINDS = ['采购', '销售', '运输', '加工', '其他']

# ---- 进项发票、销项发票（照税务系统导出的格式，可以整张贴）
FP1 = 3003
FPc = dict(no='A', date='B', seller='C', buyer='D', goods='E', spec='F', unit='G', qty='H', price='I', amt='J', rate='K', tax='L',
           total='M', kind='N', ym_in='O', ht='P', ref='Q', att='R', note='S', co='T', party='U', ym='V', tip='W', ok='X', co_i='Y',
           party_i='Z', date_u='AA')

# ---- 固定资产
GD1 = 203
GD_COLS = [('no', '编号'), ('co', '公司'), ('name', '名称'), ('kind', '类别'), ('use', '用途'), ('buy', '购入日期'), ('cost', '原值（不含税）'),
           ('vat', '进项税额（有专票的填）'), ('salv', '残值率'), ('months', '折旧月数'), ('pre', '开账前已提'), ('vendor', '供应商'), ('disp', '处置日期'),
           ('disp_amt', '处置价款'), ('note', '备注'),
           ('co_u', '公司(用)'), ('pay', '应付设备款（原值＋税）'), ('mdep', '月折旧'), ('s0', '起提月序'), ('n', '要提月数'), ('last', '末月序'),
           ('last_adj', '末月差额'), ('di', '处置月序'), ('base', '开账已提'), ('cum_disp', '处置时累计'), ('acq', '购入月序'), ('tip', '提示'),
           ('ok', '有效'), ('co_i', '公司序'), ('vendor_i', '供应商序'), ('end', '止提序')]
GD_INPUT = [k for k, _ in GD_COLS[:GD_COLS.index(('note', '备注')) + 1]]
GD_HIDDEN = ['ok', 'co_i', 'vendor_i', 'end']
GDc = dict(zip([k for k, _ in GD_COLS], _letters(len(GD_COLS))))
GD_KINDS = ['加工设备', '运输设备', '装载机械', '房屋建筑', '办公设备', '其他']
GD_USES = ['加工', '管理', '销售']

# ---- 合作项目（公司和合作人一起出钱做的业务）
HZ1 = 53
HZc = dict(name='A', partner='B', co='C', invest='D', share='E', scope='F', start='G', end='H', status='I', terms='J', note='K',
           co_u='L', tip='M', ok='N', co_i='O', partner_i='P')
HZ_SCOPES = ['母公司段', '全链条']
