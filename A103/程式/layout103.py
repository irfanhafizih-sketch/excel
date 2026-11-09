"""A103 (物流运输：焦煤、钢材；燃油车、电动车约 1,000 台) — sheet names, capacities and column letters of the entry book.
Every list sheet: title row 1, note row 2, header row 3, data from row 4 (R0). Columns are (key, header) lists; the letters are
given out in order, the hidden helper columns come after the visible ones.

Month index ("月序") everywhere = YEAR*12 + MONTH (2026-01 → 24313)."""

ENTRY_FILE = 'A103-1_录入本.xlsx'
REPORT_FILE = 'A103-2_报表本.xlsx'
CO = 'A103'

TX = '填写说明'
JC = '基础资料'
XL = '线路'
YJ = '运价调整'
CL = '车辆'
YS = '运输统计'
ZJ = '资金台帐'
FY = '费用登记'
KH = '客户'
GY = '供应商'
MSG = '提示文字'
ENTRY_SHEETS = [TX, JC, XL, YJ, CL, YS, ZJ, FY, KH, GY, MSG]

R0 = 4
BIG = 999999             # "never" as a month index

VTS = ['燃油车', '电动车', '外协车']                       # 运力 (code 1..3)
ETYPES = ['燃油', '电动']                                 # 车辆能源类型 (code 1..2)
OWNS = ['自有', '融资租赁', '挂靠']                         # 车辆归属 (code 1..3); 挂靠车的固定成本进「外协车」那一池
ALLOC = ['公里', '趟数', '吨数', '收入']                     # 分摊依据 (code 1..4)
CAT_TYPES = ['收运费', '付供应商款', '费用', '其他收入', '借款', '股东投入', '分红', '内部转账', '往来', '卖车收款']   # code 1..10
CT = {t: i + 1 for i, t in enumerate(CAT_TYPES)}
PL_ITEMS = ['其他业务收入', '营业外收入', '维修保养', '车辆其他费用', '管理费用', '销售费用', '财务费用', '税金及附加', '营业外支出', '所得税']
PLI = {t: i + 1 for i, t in enumerate(PL_ITEMS)}                # code 1..10; 1、2 是收入项目
INCOME_ITEMS = (1, 2)
VEH_ITEMS = (3, 4)               # 车辆费用：按车牌／运力进那一池
OH_ITEMS = (5, 6, 7, 8)          # 期间费用（连同没分运力的车辆费用一起按「管理费用等分摊依据」分到线路）
ACC_TYPES = ['公户', '私户', '现金', '微信', '支付宝', '其他']
GY_TYPES = ['油卡加油', '充换电', '路桥ETC', '维修配件', '外协车队', '保险', '融资租赁', '购车', '员工工资', '装卸', '信息平台', '其他']
GY_WAGE = GY_TYPES.index('员工工资') + 1          # 应付职工薪酬
GY_LEASE = GY_TYPES.index('融资租赁') + 1         # 长期应付款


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


# ---------------------------------------------------------------- 基础资料
# A:B 设置 rows 5..18, 期初余额 rows 21..25;  D:G 成本项目的结算单位 rows 5..17, 货物 rows 21..30;
# I:O 资金账户 rows 5..24, 能源价格 rows 29..228 (I:M);  Q:U 收支类别 rows 5..64;  W.. hidden helpers
SET = dict(name=5, open=6, asof=7, term=8, alloc=9, ohal=10, kmf=11, kme=12, consf=13, conse=14, res=15, lifef=16, lifee=17, ohv=18)
SET_LABELS = {'name': '公司名称（报表抬头）', 'open': '开账日期（从这一天开始用这套帐；用月初 1 号）',
              'asof': '截止日期（空＝今天；录入本右边的余额、应收应付、累计折旧算到这一天）', 'term': '客户默认账期（天）',
              'alloc': '车辆固定成本分到线路，按（公里／趟数／吨数／收入）', 'ohal': '管理费用等分到线路，按（收入／公里／趟数／吨数）',
              'kmf': '燃油车每车每月能跑公里（旺季；算每车每月能跑几趟）', 'kme': '电动车每车每月能跑公里（旺季）',
              'consf': '燃油车默认百公里油耗（升）', 'conse': '电动车默认百公里电耗（度）', 'res': '车辆默认残值率',
              'lifef': '燃油车默认折旧月数', 'lifee': '电动车默认折旧月数',
              'ohv': '保本分析：每车每月要分摊的管理费用（元；空＝不算）'}
SET_DEFAULTS = {'term': 30, 'alloc': '公里', 'ohal': '收入', 'kmf': 10000, 'kme': 8000, 'consf': 32, 'conse': 140, 'res': 0.05,
                'lifef': 48, 'lifee': 60}
OPEN0 = dict(o_ar=21, o_ap=22, o_loan=23, o_cap=24, o_re=25)
OPEN_LABELS = {'o_ar': '其他应收款（押金、保证金、借支…）', 'o_ap': '其他应付款', 'o_loan': '借款（银行、个人借款）',
               'o_cap': '实收资本', 'o_re': '开账未分配利润（自动＝资产－负债－实收资本）'}
HC = 'W'                  # hidden setting values W5..W19
HSET = ['开账日', '截止', '开账月', '截止月', '默认账期', '分摊码', '管理分摊码', '月公里燃', '月公里电', '油耗默认', '电耗默认',
        '残值率默认', '折旧月燃', '折旧月电', '每车管理费']            # W5 .. W19

# 成本项目的结算单位（这些成本自动记到这个单位的应付）
UNIT_ITEMS = [('fuel', '燃油费', '运输统计'), ('elec', '电费', '运输统计'), ('toll', '过路费', '运输统计'),
              ('pay', '司机提成', '运输统计'), ('load', '装卸费', '运输统计'), ('info', '信息费及其他', '运输统计'),
              ('outs', '外协运费', '运输统计（没填外协单位的）'), ('base', '司机底薪', '车辆表'), ('ins', '车辆保险', '车辆表'),
              ('gps', 'GPS及管理费', '车辆表'), ('oth', '其他固定费用', '车辆表'),
              ('int', '融资利息', '车辆表（没填购车／融资单位的）'), ('veh', '购车款', '车辆表（开账以后买的，没填单位的）')]
UN0 = 5                   # rows 5..17 (D 成本项目, E 来自, F 结算单位, G 提示; X hidden = 单位序)
UNc = dict(item='D', src='E', unit='F', tip='G', idx='X')
UNR = {k: UN0 + i for i, (k, _, _) in enumerate(UNIT_ITEMS)}
HW0, HW1 = 21, 30         # 货物 rows (10): D 货物, E 旺季月份, F 备注, G 提示; Y hidden = 旺季(用)
HWc = dict(name='D', peak='E', note='F', tip='G', pk='Y')
ACC0, ACC1 = 5, 24        # 资金账户 rows (20)
ACCc = dict(name='I', type='J', open='K', no='L', note='M', bal='N', tip='O')
EP0, EP1 = 29, 228        # 能源价格 rows (200): I 起用日期, J 柴油, K 电, L 备注, M 提示; Z..AB hidden
EPc = dict(date='I', diesel='J', power='K', note='L', tip='M', date_u='Z', hf='AA', he='AB')
CAT0, CAT1 = 5, 64        # 收支类别 rows (60)
CATc = dict(name='Q', type='R', pl='S', note='T', tip='U', tc='AC', pc='AD')
JT = 'AF'                 # hidden totals to 截止日 (AF5.. one per UNIT_ITEMS row; used by 供应商「当前应付」)

# ---------------------------------------------------------------- 线路（一条线路一行）
XL1 = 303                 # 300 routes
XL_SPEC = [('name', '线路名称★'), ('src', '起点'), ('dst', '终点'), ('cargo', '货物★'), ('cus', '默认客户'),
           ('km1', '重载公里★\n（单程）'), ('km2', '回程公里\n（空＝跟重载一样）'), ('cap', '标准载重\n（吨/趟）'),
           ('rate', '起始运价★\n（元/吨）'), ('consf', '燃油车百公里油耗\n（升；空＝默认）'), ('conse', '电动车百公里电耗\n（度；空＝默认）'),
           ('tollf', '燃油车每趟过路费'), ('tolle', '电动车每趟过路费\n（空＝跟燃油车一样）'), ('pay', '司机每趟提成'),
           ('load', '每趟装卸费'), ('info', '每趟信息费及其他'), ('peak', '旺季月份\n（空＝按货物）'),
           ('tf', '旺季每车每月趟数\n燃油车（淡绿）'), ('te', '旺季每车每月趟数\n电动车（淡绿）'), ('state', '状态\n（空＝在用）'),
           ('note', '备注'), ('kmt', '每趟公里\n（往返）'), ('now', '当前运价\n（截止日）'), ('tip', '问题提示'),
           ('ok', '有效'), ('first', '首个'), ('cargo_i', '货物序'), ('cus_i', '客户序'), ('cf_u', '油耗(用)'), ('ce_u', '电耗(用)'),
           ('te_u', '电动过路费(用)'), ('pk', '旺季(用)'), ('len', '名称长'), ('err', '错')]
XLc = cols_of(XL_SPEC)
XL_INPUT = ['name', 'src', 'dst', 'cargo', 'cus', 'km1', 'km2', 'cap', 'rate', 'consf', 'conse', 'tollf', 'tolle', 'pay', 'load', 'info',
            'peak', 'tf', 'te', 'state', 'note']
XL_CALC = ['tf', 'te']
XL_HIDDEN = [k for k, _ in XL_SPEC[XL_SPEC.index(('ok', '有效')):]]

# ---------------------------------------------------------------- 运价调整（线路改价：起用日期以后按新运价）
YJ1 = 1003
YJ_SPEC = [('date', '起用日期★'), ('route', '线路★'), ('rate', '新运价★\n（元/吨）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('route_i', '线路序'), ('first', '同日第一个'), ('err', '错')]
YJc = cols_of(YJ_SPEC)
YJ_INPUT = ['date', 'route', 'rate', 'note']
YJ_HIDDEN = [k for k, _ in YJ_SPEC[YJ_SPEC.index(('ok', '有效')):]]

# ---------------------------------------------------------------- 车辆（一台车一行）
CL1 = 1503                # 1,500 vehicles
CL_SPEC = [('plate', '车牌号★'), ('et', '能源类型★\n（燃油／电动）'), ('model', '车型'), ('own', '归属★\n（自有／融资租赁／挂靠）'),
           ('team', '车队'), ('buy', '购置日期'), ('start', '启用日期\n（空＝购置日期）'), ('cost', '原值\n（含税）'),
           ('res', '残值率\n（空＝默认）'), ('life', '折旧月数\n（空＝默认）'), ('pre', '开账前已提折旧\n（淡绿，可改）'),
           ('ins', '每月保险'), ('int', '每月融资利息'), ('gps', '每月GPS\n及管理费'), ('base', '司机月底薪'), ('oth', '其他月固定费用'),
           ('unit', '购车／融资单位'), ('stop', '停用日期'), ('disp', '处置日期\n（卖了、报废）'), ('dprice', '处置价款'), ('note', '备注'),
           ('dep', '月折旧'), ('fix', '月固定成本合计\n（含折旧）'), ('cum', '累计折旧\n（到截止日）'), ('nbv', '净值'), ('status', '状态'),
           ('tip', '问题提示'),
           ('ok', '有效'), ('key', '车牌键'), ('first', '首个'), ('t', '能源码'), ('o', '归属码'), ('pool', '运力池'), ('vu', '利息单位序'),
           ('vb', '购车单位序'), ('pm', '购置月序'), ('sm', '起月序'), ('em', '止月序'), ('dm', '处置月序'), ('aok', '算资产'),
           ('newv', '开账后买'), ('bs', '折旧基数'), ('L', '折旧月数(用)'), ('D', '月折旧额'), ('pa', '开账前已提(自动)'),
           ('pu', '开账前已提(用)'), ('s0', '起提月序'), ('R', '剩余月数'), ('last', '末月序'), ('adj', '末月差额'), ('cdisp', '处置时累计'),
           ('fm', '固定月数(到截止)'), ('err', '错')]
CLc = cols_of(CL_SPEC)
CL_INPUT = ['plate', 'et', 'model', 'own', 'team', 'buy', 'start', 'cost', 'res', 'life', 'pre', 'ins', 'int', 'gps', 'base', 'oth', 'unit',
            'stop', 'disp', 'dprice', 'note']
CL_CALC = ['pre']
CL_HIDDEN = [k for k, _ in CL_SPEC[CL_SPEC.index(('ok', '有效')):]]
FIX_ITEMS = ['ins', 'int', 'gps', 'base', 'oth']       # 每月固定费用（折旧另算）

# ---------------------------------------------------------------- 运输统计（汇总录入：一天（或一批）× 一条线路 × 一种运力一行）
YS1 = 10003               # 10,000 rows
YS_SPEC = [('date', '日期★'), ('route', '线路★'), ('vt', '运力★\n（燃油车／电动车／外协车）'), ('cus', '客户\n（淡绿＝线路默认）'),
           ('trips', '趟数★'), ('tons', '吨数★'), ('rate', '运价（元/吨）\n（淡绿＝当天运价）'), ('rev', '运费收入\n（淡绿＝吨数×运价）'),
           ('km', '公里\n（淡绿＝趟数×每趟公里）'), ('qty', '油耗（升）／电耗（度）\n（淡绿＝公里×百公里能耗）'),
           ('ep', '油价／电价\n（淡绿＝当天价格）'), ('ecost', '油费／电费\n（淡绿＝能耗×单价）'), ('toll', '过路费\n（淡绿）'),
           ('pay', '司机提成\n（淡绿）'), ('load', '装卸费\n（淡绿）'), ('info', '信息费及其他\n（淡绿）'), ('outs', '外协运费\n（外协车填）'),
           ('ou', '外协单位\n（空＝默认）'), ('note', '备注'), ('var', '变动成本合计'), ('cm', '边际贡献'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('ym', '月序'), ('route_i', '线路序'), ('t', '运力码'), ('cus_i', '客户序'),
           ('sup_i', '外协单位序'), ('pk', '旺季'), ('ab', '车辆成本分摊基数'), ('ob', '管理费分摊基数'), ('rk', '线路月键'),
           ('rtk', '线路运力月键'), ('err', '错')]
YSc = cols_of(YS_SPEC)
YS_INPUT = ['date', 'route', 'vt', 'cus', 'trips', 'tons', 'rate', 'rev', 'km', 'qty', 'ep', 'ecost', 'toll', 'pay', 'load', 'info', 'outs',
            'ou', 'note']
YS_CALC = ['cus', 'rate', 'rev', 'km', 'qty', 'ep', 'ecost', 'toll', 'pay', 'load', 'info']
YS_HIDDEN = [k for k, _ in YS_SPEC[YS_SPEC.index(('ok', '有效')):]]
YS_COSTS = ['ecost', 'toll', 'pay', 'load', 'info', 'outs']

# ---------------------------------------------------------------- 资金台帐（所有账户混合登记，一笔一行）
ZJ1 = 5003
ZJ_SPEC = [('date', '日期★'), ('acct', '账户\n（空＝第一个账户）'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'),
           ('bal', '余额\n（这个账户记到这一行）'), ('cus', '客户'), ('sup', '供应商／收款单位'), ('cat', '收支类别\n（淡绿＝自动，可改）'),
           ('plate', '车牌\n（车辆费用才填）'), ('vt', '运力\n（淡绿＝按车牌）'), ('peer', '对方账户\n（内部转账才填）'), ('note', '备注'),
           ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('ym', '月序'), ('acct_i', '账户序'), ('cus_i', '客户序'), ('sup_i', '单位序'),
           ('cat_i', '类别序'), ('ct', '类型'), ('pl', '损益项目'), ('cls', '归类'), ('veh_i', '车辆序'), ('pool', '运力池'),
           ('peer_i', '对方账户序'), ('net', '净额'), ('pe', '费用额'), ('err', '错')]
ZJc = cols_of(ZJ_SPEC)
ZJ_INPUT = ['date', 'acct', 'memo', 'inc', 'out', 'cus', 'sup', 'plate', 'peer', 'note']
ZJ_CALC = ['cat', 'vt']
ZJ_HIDDEN = [k for k, _ in ZJ_SPEC[ZJ_SPEC.index(('ok', '有效')):]]

# ---------------------------------------------------------------- 费用登记（发生了还没付的：维修厂月结、轮胎、年检…；付钱在资金台帐付这个单位）
FY1 = 2003
FY_SPEC = [('date', '日期★'), ('sup', '单位★\n（欠谁的）'), ('cat', '收支类别★\n（费用、其他收入类）'), ('memo', '摘要'), ('amt', '金额★'),
           ('plate', '车牌'), ('vt', '运力\n（淡绿＝按车牌）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('ym', '月序'), ('sup_i', '单位序'), ('cat_i', '类别序'), ('ct', '类型'), ('pl', '损益项目'),
           ('veh_i', '车辆序'), ('pool', '运力池'), ('pe', '费用额'), ('err', '错')]
FYc = cols_of(FY_SPEC)
FY_INPUT = ['date', 'sup', 'cat', 'memo', 'amt', 'plate', 'note']
FY_CALC = ['vt']
FY_HIDDEN = [k for k, _ in FY_SPEC[FY_SPEC.index(('ok', '有效')):]]

# ---------------------------------------------------------------- 客户、供应商
KH1, GY1 = 303, 303       # 300 each
KH_SPEC = [('name', '客户名称（简称）★'), ('full', '全称'), ('term', '账期（天）\n（空＝默认）'), ('open', '期初应收\n（负数＝预收）'),
           ('contact', '联系人'), ('phone', '电话'), ('note', '备注'), ('bal', '当前应收\n（到截止日）'), ('od', '其中逾期'), ('tip', '提示'),
           ('term_u', '账期(用)'), ('len', '名称长')]
KHc = cols_of(KH_SPEC)
KH_INPUT = ['name', 'full', 'term', 'open', 'contact', 'phone', 'note']
KH_HIDDEN = ['term_u', 'len']
GY_SPEC = [('name', '名称（简称）★'), ('type', '类型'), ('open', '期初应付\n（负数＝预付，例如油卡余额）'), ('contact', '联系人'),
           ('phone', '电话'), ('note', '备注'), ('bal', '当前应付\n（到截止日；负数＝预付）'), ('tip', '提示'),
           ('type_i', '类型码'), ('len', '名称长')]
GYc = cols_of(GY_SPEC)
GY_INPUT = ['name', 'type', 'open', 'contact', 'phone', 'note']
GY_HIDDEN = ['type_i', 'len']
