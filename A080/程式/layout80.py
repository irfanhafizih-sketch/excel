"""A080 (加油站：汽油、柴油、非油品) — sheet names, capacities and column letters of the entry book."""

ENTRY_FILE = 'A080-1_录入本.xlsx'
REPORT_FILE = 'A080-2_报表本.xlsx'
CO = 'A080'

JC = '基础资料'
YG = '油罐油枪'
SPZ = '商品资料'
WL = '往来单位'
LB = '收支类别'
RB = '加油日报'
GA = '挂账登记'
JH = '油品进货'
PD = '油罐盘点'
SPJ = '商品进出'
ZJ = '资金流水'
FY = '费用登记'
TZ = '其他调整'
SB = '税费申报'
MSG = '提示文字'
ENTRY_SHEETS = [JC, YG, SPZ, WL, LB, RB, GA, JH, PD, SPJ, ZJ, FY, TZ, SB, MSG]

R0 = 4                   # first data row of the list sheets (header on row 3)


def _letters(n, start=1):
    out = []
    for i in range(start, start + n):
        s_, k = '', i
        while k:
            k, rem = divmod(k - 1, 26)
            s_ = chr(65 + rem) + s_
        out.append(s_)
    return out


def cols_of(spec, start=1):
    """(key, header) list -> {key: column letter}, in order from column `start`"""
    return dict(zip([k for k, _ in spec], _letters(len(spec), start)))


# ---- 基础资料：设置（A/B）、期初待摊（A..D 下面）、资金账户（F..M）、员工（O..V）
SET = dict(name=5, open=6, maker=7, vat=8, city=9, edu=10, edu2=11, sur=12, taxmode=13, unrep=14, credit0=15, l_gas=16, l_die=17,
           diff_tip=18, pre_cash=19, tax_open=20, capital=21)
SET_LABELS = {'name': '加油站名称（报表抬头）', 'open': '开账日期（从这一天开始用这套帐）', 'maker': '制表人',
              'vat': '增值税税率', 'city': '城市维护建设税税率', 'edu': '教育费附加', 'edu2': '地方教育附加',
              'sur': '其他附加（水利建设基金等）', 'taxmode': '税金口径（实缴／估算）', 'unrep': '估算：没填申报的月份按全部销售计税（是／否）',
              'credit0': '开账时的增值税留抵税额', 'l_gas': '汽油换算标准（升／吨，税务标准）', 'l_die': '柴油换算标准（升／吨，税务标准）',
              'diff_tip': '营业款一天差额超过多少元提示', 'pre_cash': '开账时还没到账的营业款（开账前的扫码、现金）',
              'tax_open': '开账时欠的税费（应交税费）', 'capital': '实收资本（投资人投入的本钱，没有可空）'}
SET_DEFAULTS = {'vat': 0.13, 'city': 0.05, 'edu': 0.03, 'edu2': 0.02, 'sur': 0.005, 'taxmode': '实缴', 'unrep': '是', 'credit0': 0,
                'l_gas': 1388, 'l_die': 1176, 'diff_tip': 50, 'pre_cash': 0, 'tax_open': 0, 'capital': 0}
RE_ROW = 23              # 开账未分配利润（倒算）
DT0, DT1 = 27, 36        # 期初待摊 rows 27..36 (header row 26)
DTc = dict(name='A', item='B', amt='C', months='D')
ACC0, ACC1 = 5, 24       # 资金账户 rows 5..24
ACCc = dict(name='F', type='G', owner='H', open='I', no='J', note='K', bal='L', tip='M')
ACC_TYPES = ['公户', '私户', '现金', '微信支付宝', '个人代收', '其他']
EMP0, EMP1 = 5, 34       # 员工 rows 5..34
EMPc = dict(name='O', post='P', wage='Q', start='R', end='S', owe='T', note='U', tip='V', s='W', e='X')
HELPc = 'Z'              # hidden helper column of 基础资料 (Z6 开账序)

# ---- 油罐油枪：油罐（A..I）、油枪（K..R）、油品（T..Y）
TK0, TK1 = 5, 12         # 油罐 rows 5..12
TKc = dict(name='A', kind='B', cap='C', q0='D', v0='E', safe='F', note='G', p0='H', tip='I')
OIL_KINDS = ['汽油', '柴油']
NZ0, NZ1 = 5, 24         # 油枪 rows 5..24
NZc = dict(name='K', machine='L', tank='M', prod='N', read0='O', note='P', tip='Q', tank_i='R')
PR0, PR1 = 5, 16         # 油品 rows 5..16
PRc = dict(name='T', kind='U', price='V', note='W', tip='X', kind_i='Y')

# ---- 商品资料（非油品：尿素、防冻液、玻璃水、油桶…）
SPZ1 = 103
SPZc = dict(name='A', code='B', spec='C', unit='D', price='E', q0='F', v0='G', safe='H', note='I', p0='J', tip='K')

# ---- 往来单位
WL1 = 603
WLc = dict(name='A', kind='B', ar0='C', ap0='D', oar0='E', oap0='F', contact='G', phone='H', note='I', tip='J', kind_i='K')
WL_KINDS = ['挂账客户', '供应商', '运输', '员工', '投资人', '借款', '个人', '自用', '其他']

# ---- 收支类别（类型决定怎么记）
LB1 = 103
LBc = dict(name='A', type='B', item='C', tax='D', cf='E', months='F', note='G', tip='H', typ_u='I', item_u='J', cf_u='K')
LB_TYPES = ['营业款', '收款', '付款', '费用', '其他收入', '发工资', '税费', '往来', '内部转款', '新站项目', '资产购置']
EXP_ITEMS = ['人工工资', '水电网费', '安全经费', '检测报告费', '保险费', '维修费', '办公费', '赠品促销', '差旅交通', '业务招待', '折旧摊销',
             '其他费用', '本站自用油']
FIN_ITEMS = ['手续费', '利息收入']
OTH_ITEMS = ['其他收入', '营业外收入', '营业外支出']
PL_ITEMS = EXP_ITEMS + FIN_ITEMS + OTH_ITEMS
TAX_KINDS = ['增值税', '附加税费', '印花税', '房产税土地使用税', '工会经费', '企业所得税', '个人所得税', '其他税费']
CF_GROUPS = ['销售', '采购', '职工', '税费', '其他', '新站', '资产', '投资人', '借款']
CF_DEFAULT = {'营业款': '销售', '收款': '销售', '付款': '采购', '费用': '其他', '其他收入': '其他', '发工资': '职工', '税费': '税费',
              '往来': '其他', '新站项目': '新站', '资产购置': '资产', '内部转款': ''}
NEED_PARTY = ['收款', '付款', '往来']

# ---- 加油日报（一把枪一天一行；调价、进油当天可以拆两行）
RB1 = 6003
RB_COLS = [
    ('date', '日期'), ('time', '时间（读数时间，可空）'), ('noz', '油枪'), ('end', '止码（累计数）'), ('start', '起码（空＝上次止码）'),
    ('prod', '油品（空＝沿用这把枪上次的）'), ('price', '单价（空＝沿用上次）'), ('ret', '回罐升数（计量、测试、加错倒回罐里）'), ('disc', '优惠金额'),
    ('staff', '值班人员'), ('tank', '油罐（只有没油枪的汇总行填）'), ('qty_in', '销售升数（没有读数时直接填）'),
    ('amt_in', '销售金额（直接填；空＝升数×单价）'), ('note', '备注'),
    ('start_u', '起码(用)'), ('out', '出油升数'), ('qty', '销售升数'), ('prod_u', '油品(用)'), ('price_u', '单价(用)'), ('amt', '销售金额'),
    ('ret_amt', '回罐金额'), ('net', '净收入（金额－优惠）'), ('tank_u', '油罐(用)'), ('ym', '年月'), ('tip', '提示'),
    ('ok', '有效'), ('noz_i', '枪序'), ('tank_i', '罐序'), ('prod_i', '油品序'), ('kind', '油类序'), ('prev', '上一行'), ('end_u', '止码(用)'),
    ('pchg', '换油品'), ('key', '排序键')]
RBc = cols_of(RB_COLS)
RB_INPUT = [k for k, _ in RB_COLS[:RB_COLS.index(('note', '备注')) + 1]]
RB_HIDDEN = ['ok', 'noz_i', 'tank_i', 'prod_i', 'kind', 'prev', 'end_u', 'pchg', 'key']
RB_WIN = 40              # 往上找同一把枪的上一行：先看最近 40 行

# ---- 挂账登记（挂账客户加油、法人自用、本站自用）
GA1 = 3003
GA_COLS = [
    ('date', '日期'), ('cus', '客户'), ('item', '油品／商品'), ('qty', '数量（升）'), ('price', '原价（空＝当天牌价）'),
    ('amt_in', '金额（空＝数量×原价）'), ('dprice', '优惠后单价'), ('disc_in', '优惠金额（空＝按优惠后单价算）'), ('car', '车号／加油人'),
    ('inv', '开票'), ('note', '备注'),
    ('price_u', '原价(用)'), ('amt', '金额'), ('disc', '优惠'), ('due', '应收金额'), ('ym', '年月'), ('ctype', '客户类型'), ('tip', '提示'),
    ('ok', '有效'), ('cus_i', '客户序'), ('prod_i', '油品序'), ('goods_i', '商品序'), ('ckind', '类型序')]
GAc = cols_of(GA_COLS)
GA_INPUT = [k for k, _ in GA_COLS[:GA_COLS.index(('note', '备注')) + 1]]
GA_HIDDEN = ['ok', 'cus_i', 'prod_i', 'goods_i', 'ckind']

# ---- 油品进货（调油：一车一行；同一车分两个罐的，进货单号填一样，按升数分成本）
JH1 = 503
JH_COLS = [
    ('date', '日期'), ('time', '卸油时间（可空）'), ('no', '进货单号（一车分两个罐填一样的）'), ('tank', '油罐'), ('prod', '油品'),
    ('sup', '供应商（油厂）'), ('contact', '对接人'), ('t_out', '出厂吨数'), ('t_wb', '过磅吨数'), ('tprice', '单价（元/吨）'),
    ('oil_in', '油款（空＝吨数×单价）'), ('fprice', '运费单价（元/吨）'), ('frt_in', '运费（空＝运费单价×吨数）'),
    ('frt_to', '运费付给（空＝供应商）'), ('wb', '过磅费'), ('wb_to', '过磅费付给（空＝供应商）'), ('other', '其他费用'),
    ('inv', '发票'), ('vat_in', '进项税额（空＝专票按油款算）'), ('dens_lab', '化验密度'), ('dens', '实际密度'),
    ('v0', '卸油前液位（升）'), ('v1', '卸油后液位（升）'), ('lit_in', '实收升数（空＝卸油后－卸油前）'), ('truck', '车号司机'), ('note', '备注'),
    ('tons', '结算吨数'), ('oil', '油款'), ('frt', '运费'), ('total', '进货总额'), ('lit', '实收升数'), ('std', '标准升数（吨×换算）'),
    ('diff', '升数差（实收－标准）'), ('cpl', '本次成本（元/升）'), ('vat', '进项税额'), ('ym', '年月'), ('tip', '提示'),
    ('ok', '有效'), ('tank_i', '罐序'), ('prod_i', '油品序'), ('sup_i', '供应商序'), ('frt_i', '运费方序'), ('wb_i', '过磅方序'),
    ('kind', '油类序'), ('g_total', '同单总额'), ('g_lit', '同单升数'), ('share', '分摊成本'), ('key', '排序键')]
JHc = cols_of(JH_COLS)
JH_INPUT = [k for k, _ in JH_COLS[:JH_COLS.index(('note', '备注')) + 1]]
JH_HIDDEN = ['ok', 'tank_i', 'prod_i', 'sup_i', 'frt_i', 'wb_i', 'kind', 'g_total', 'g_lit', 'share', 'key']
INV_KINDS = ['专票', '普票', '无票']

# ---- 油罐盘点（月底量油、液位仪读数；进油前后的液位也可以记）
PD1 = 503
PD_COLS = [('date', '日期'), ('time', '时间（空＝当天营业结束后）'), ('tank', '油罐'), ('qty', '实测升数（液位仪／量油）'), ('h', '油高（毫米）'),
           ('temp', '油温'), ('who', '盘点人'), ('note', '备注'), ('ym', '年月'), ('tip', '提示'), ('ok', '有效'), ('tank_i', '罐序'),
           ('key', '排序键')]
PDc = cols_of(PD_COLS)
PD_INPUT = [k for k, _ in PD_COLS[:PD_COLS.index(('note', '备注')) + 1]]
PD_HIDDEN = ['ok', 'tank_i', 'key']

# ---- 商品进出（非油品：进货、销售、赠送领用、报损、盘点）
SPJ1 = 2003
SPJ_COLS = [('date', '日期'), ('type', '类型'), ('item', '商品'), ('qty', '数量（盘点填实盘数量）'), ('price', '单价（销售空＝参考售价）'),
            ('amt_in', '金额（空＝数量×单价）'), ('sup', '供应商（进货填）'), ('inv', '发票'), ('note', '备注'),
            ('amt', '金额'), ('ym', '年月'), ('tip', '提示'), ('ok', '有效'), ('item_i', '商品序'), ('sup_i', '供应商序'), ('key', '排序键')]
SPJc = cols_of(SPJ_COLS)
SPJ_INPUT = [k for k, _ in SPJ_COLS[:SPJ_COLS.index(('note', '备注')) + 1]]
SPJ_HIDDEN = ['ok', 'item_i', 'sup_i', 'key']
SPJ_TYPES = ['进货', '销售', '赠送领用', '报损', '盘点']

# ---- 资金流水（所有账户收支混合登记，每一笔即时算这个账户的余额）
ZJ1 = 6003
ZJ_COLS = [('date', '日期'), ('acct', '账户'), ('cat', '收支类别'), ('party', '往来单位／员工'), ('memo', '摘要'), ('inc', '收入'),
           ('out', '支出'), ('fee', '手续费（营业款到账扣的）'), ('belong', '营业日期／所属月份'), ('peer', '对方账户（内部转款）'),
           ('months', '摊销月数（空＝按类别）'), ('vno', '凭证号'), ('note', '备注'),
           ('bal', '账户余额'), ('type', '类型'), ('ym', '年月'), ('bym', '归属年月'), ('tip', '提示'),
           ('ok', '有效'), ('acct_i', '账户序'), ('cat_i', '类别序'), ('party_i', '单位序'), ('peer_i', '对方账户序'), ('item', '利润表项目'),
           ('tax', '税种'), ('cf', '现金流组'), ('am', '摊销月数(用)'), ('s', '摊起序'), ('e', '摊止序'), ('mon', '月摊额'), ('tail', '末月差'),
           ('pend', '待查额'), ('pkind', '单位类型序'), ('bday', '营业日')]
ZJc = cols_of(ZJ_COLS)
ZJ_INPUT = [k for k, _ in ZJ_COLS[:ZJ_COLS.index(('note', '备注')) + 1]]
ZJ_HIDDEN = ['ok', 'acct_i', 'cat_i', 'party_i', 'peer_i', 'item', 'tax', 'cf', 'am', 's', 'e', 'mon', 'tail', 'pend', 'pkind', 'bday']

# ---- 费用登记（员工垫付、欠着没付的费用）
FY1 = 2003
FY_COLS = [('date', '日期'), ('party', '往来单位（垫付人／欠谁）'), ('cat', '收支类别'), ('memo', '摘要'), ('amt', '金额'),
           ('belong', '所属月份（空＝日期）'), ('months', '摊销月数（空＝按类别）'), ('inv', '发票'), ('paid', '报销日期'), ('note', '备注'),
           ('bym', '归属年月'), ('type', '类型'), ('tip', '提示'),
           ('ok', '有效'), ('party_i', '单位序'), ('cat_i', '类别序'), ('item', '利润表项目'), ('am', '摊销月数(用)'), ('s', '摊起序'),
           ('e', '摊止序'), ('mon', '月摊额'), ('tail', '末月差'), ('ym', '年月')]
FYc = cols_of(FY_COLS)
FY_INPUT = [k for k, _ in FY_COLS[:FY_COLS.index(('note', '备注')) + 1]]
FY_HIDDEN = ['ok', 'party_i', 'cat_i', 'item', 'am', 's', 'e', 'mon', 'tail', 'ym']
FY_TYPES = ['费用', '资产购置', '新站项目']

# ---- 其他调整（营业款长短款、挂账收不回来、欠款不用付了）
TZ1 = 503
TZ_COLS = [('date', '日期'), ('type', '类型'), ('party', '往来单位'), ('amt', '金额'), ('memo', '摘要'), ('note', '备注'),
           ('ym', '年月'), ('tip', '提示'), ('ok', '有效'), ('party_i', '单位序'), ('t_i', '类型序')]
TZc = cols_of(TZ_COLS)
TZ_INPUT = [k for k, _ in TZ_COLS[:TZ_COLS.index(('note', '备注')) + 1]]
TZ_HIDDEN = ['ok', 'party_i', 't_i']
TZ_TYPES = ['营业款短款', '营业款长款', '挂账核销（收不回来）', '应付核销（不用付了）', '其他应收核销', '其他应付核销']
TZ_PARTY = TZ_TYPES[2:]

# ---- 税费申报（每月报税后填；空着的按估算）
SB1 = 75
SB_COLS = [('month', '所属月份'), ('sales', '申报销售额（不含税）'), ('out_tax', '销项税额'), ('in_tax', '进项税额'), ('xfer', '进项税额转出'),
           ('vat', '应纳增值税'), ('sur', '附加税费'), ('note', '备注'), ('ym', '年月'), ('tip', '提示'),
           ('ok', '有效'), ('f_sales', '填了申报销售额'), ('f_out', '填了销项'), ('f_in', '填了进项'), ('f_vat', '填了应纳'), ('f_sur', '填了附加')]
SBc = cols_of(SB_COLS)
SB_INPUT = [k for k, _ in SB_COLS[:SB_COLS.index(('note', '备注')) + 1]]
SB_HIDDEN = ['ok', 'f_sales', 'f_out', 'f_in', 'f_vat', 'f_sur']
