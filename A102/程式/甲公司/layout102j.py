"""A102 甲公司 (原石采购 → 委托 A公司 加工 → 销售砂石) — sheet names, capacities and column letters of the entry book.
Every list sheet: title row 1, note row 2, header row 3, data from row 4 (R0). Columns are (key, header) lists; the letters are
given out in order, the hidden helper columns come after the visible ones."""

ENTRY_FILE = 'A102-甲公司-1_录入本.xlsx'
REPORT_FILE = 'A102-甲公司-2_报表本.xlsx'
CO = 'A102 甲公司'

JC = '基础资料'
DW = '往来单位'
PZ = '品种'
JJ = '加工价格'
CG = '原石采购'
JG = '委外加工'
XS = '销售明细'
ZJ = '资金台帐'
FY = '费用登记'
PD = '库存盘点'
XX = '销项发票'
JX = '进项发票'
MSG = '提示文字'
ENTRY_SHEETS = [JC, DW, PZ, JJ, CG, JG, XS, ZJ, FY, PD, XX, JX, MSG]

R0 = 4

DW_TYPES = ['客户', '矿场', '加工厂', '运输', '其他供应商', '个人', '其他']      # 类型码 1..7
DWT = {t: i + 1 for i, t in enumerate(DW_TYPES)}
TYPE_RATE = {'客户': None, '矿场': 0.13, '加工厂': 0.13, '运输': 0.09, '其他供应商': 0.13, '个人': 0, '其他': 0.13}
KIND_TXT = {1: '专票', 2: '普票', 3: '无票'}                                   # 票种码；客户的 3 写「不开票」
TAX_MODES = ['一般计税', '简易计税', '小规模']                                 # 计税码 1..3
MODE_RATE = {1: 0.13, 2: 0.03, 3: 0.01}
CAT_TYPES = ['收付款', '往来', '费用', '收入', '增值税', '股东', '内部转账']      # 类型码 1..7
CT = {t: i + 1 for i, t in enumerate(CAT_TYPES)}
PL_ITEMS = ['营业成本', '销售费用', '管理费用', '财务费用', '税金及附加', '营业外支出', '所得税', '其他收入', '营业外收入']   # 项目码 1..9
PL = {t: i + 1 for i, t in enumerate(PL_ITEMS)}
PL_EXP = PL_ITEMS[:7]
PL_INC = PL_ITEMS[7:]
ACC_TYPES = ['公户', '私户', '现金', '微信', '支付宝', '其他']
PZ_CATS = ['原石', '成品']
MODES = ['按投料', '按产出']
NOUT = 6                 # 委外加工：每一行最多 6 个产出规格
N_YD = 5                 # 报表最多分 5 个加工厂
RATES = [0.13, 0.09, 0.06, 0.03, 0.01, 0.0]
RATE_TXT = '13%,9%,6%,3%,1%,0%'
CAT_PRE = {'客户': '收客户货款', '供应商': '付供应商货款', '转账': '内部转账'}     # 资金台帐收支类别的默认名字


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


def hidden_from(spec, first):
    return [k for k, _ in spec[[k for k, _ in spec].index(first):]]


# ---------------------------------------------------------------- 基础资料
# A:B 设置 (rows 5..);  D:J 资金账户 rows 5..24;  L:P 收支类别 rows 5..64;  T hidden helpers, U/V 类别的码
SET = dict(name=5, full=6, open=7, tax=8, srate=9, term=10, cap0=11, tax0=12, loss=13, contact=14, phone=15, bank=16, stmt_note=17)
SET_LABELS = {'name': '公司简称（报表抬头）', 'full': '公司全称（发票上的名称；贴发票时核对是不是本公司的票）',
              'open': '开账日期（从这一天开始用这套帐）', 'tax': '计税方式（一般计税／简易计税／小规模）',
              'srate': '销售税率（空＝按计税方式：一般计税 13%、简易计税 3%、小规模 1%）',
              'term': '默认账期（月；往来单位没填就按这个）', 'cap0': '期初实收资本（开账时股东已经投进来的）',
              'tax0': '期初应交增值税（开账时还没交的；负数＝留抵）', 'loss': '加工损耗提醒（损耗率超过这个就提醒）',
              'contact': '联系人（对账单上印）', 'phone': '联系电话（对账单上印）', 'bank': '收款账户（对账单上印：户名、开户行、账号）',
              'stmt_note': '对账单下面的说明'}
SET_DEFAULTS = {'name': '甲公司', 'tax': '一般计税', 'term': 1, 'loss': 0.05,
                'stmt_note': '以上明细请核对，如有不符请在收到对账单 7 日内告知；没有回复视为无误。'}
HC = 'T'                 # T5 开账日, T6 计税码, T7 销售税率, T8 默认账期, T9 损耗提醒, T10 可抵扣, T11 首加工厂, T12 首原石
ACC0, ACC1 = 5, 24
ACCc = dict(name='D', type='E', open='F', no='G', note='H', bal='I', tip='J')
CAT0, CAT1 = 5, 64
CATc = dict(name='L', type='M', pl='N', note='O', tip='P')
CAT_H = dict(ct='U', pl_i='V')

# ---------------------------------------------------------------- 往来单位（客户、矿场、加工厂、运输、其他供应商、个人都在这一张）
DW1 = 303
DW_SPEC = [('name', '名称（简称）★\n（各表都选这个）'), ('type', '类型★'), ('full', '开票名称\n（发票上的全称；空＝跟简称一样）'),
           ('kind', '票种\n（专票／普票／无票；空＝专票，个人＝无票）'), ('rate', '税率\n（空＝按类型）'), ('term', '账期（月）\n（空＝默认）'),
           ('open_r', '期初应收\n（开账时对方欠我们的货款）'), ('open_p', '期初应付\n（开账时我们欠对方的）'),
           ('open_o', '期初其他往来\n（借款、押金；正＝对方欠我们）'), ('inv0', '期初未开票／未收票'), ('contact', '联系人'), ('phone', '电话'),
           ('note', '备注'),
           ('h_bal', '货款余额\n（记到最后；正＝对方欠我们）'), ('o_bal', '其他往来余额\n（正＝对方欠我们）'), ('ninv', '未开票／未收票\n（记到最后）'),
           ('tip', '提示'),
           ('type_i', '类型码'), ('kind_i', '票种码'), ('rate_u', '税率(用)'), ('term_u', '账期(用)'), ('nm_u', '开票名(用)'), ('h0', '期初货款'),
           ('o0', '期初其他'), ('kc', '累计·客户'), ('lc', '客户清单'), ('ks', '累计·供应商'), ('ls', '供应商清单'), ('kj', '累计·加工厂'),
           ('lj', '加工厂清单'), ('ka', '累计·全部'), ('la', '全部清单')]
DWc = cols_of(DW_SPEC)
DW_INPUT = ['name', 'type', 'full', 'kind', 'rate', 'term', 'open_r', 'open_p', 'open_o', 'inv0', 'contact', 'phone', 'note']
DW_HIDDEN = hidden_from(DW_SPEC, 'type_i')

# ---------------------------------------------------------------- 品种（原石、成品规格）+ 期初库存
PZ1 = 43
PZ_SPEC = [('name', '品种／规格★'), ('cat', '类别★\n（原石／成品）'), ('w', '分摊系数\n（成品；空＝1）'), ('price', '默认售价\n（元／吨，含税）'),
           ('ref', '参考成本单价\n（库存是 0 还出库时用）'), ('note', '备注'), ('tip', '提示'),
           ('cat_i', '类别码'), ('w_u', '系数(用)'), ('kr', '累计·原石'), ('lr', '原石清单'), ('kf', '累计·成品'), ('lf', '成品清单'),
           ('ka', '累计·全部'), ('la', '全部清单')]
PZc = cols_of(PZ_SPEC)
PZ_INPUT = ['name', 'cat', 'w', 'price', 'ref', 'note']
PZ_HIDDEN = hidden_from(PZ_SPEC, 'cat_i')
QK0, QK1 = 4, 63         # 期初库存（同一张表右边）
QK_SPEC = [('yard', '加工厂\n（空＝第一个加工厂）'), ('pz', '品种★'), ('qty', '数量（吨）'), ('amt', '金额\n（成本，不含能抵扣的税）'),
           ('note', '备注'), ('tip', '提示'), ('ok', '有效'), ('yard_i', '加工厂序'), ('pz_i', '品种序'), ('kk', '库存键'),
           ('qty_u', '数量(用)'), ('amt_u', '金额(用)'), ('cat', '类别码')]
QKc = cols_of(QK_SPEC, start=len(PZ_SPEC) + 2)
QK_INPUT = ['yard', 'pz', 'qty', 'amt', 'note']
QK_HIDDEN = hidden_from(QK_SPEC, 'ok')

# ---------------------------------------------------------------- 加工价格（加工费单价表：从哪天起、按投料还是按产出、多少钱一吨）
JJ1 = 303
JJ_SPEC = [('date', '起用日期★\n（这一天起的加工单用这个价）'), ('yard', '加工厂\n（空＝第一个加工厂）'), ('mode', '计费方式★\n（按投料／按产出）'),
           ('pz', '品种\n（按投料填原石、按产出填成品规格；空＝都按这个价）'), ('price', '单价★\n（元／吨，含税）'), ('note', '备注'),
           ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('yard_i', '加工厂序'), ('mode_i', '方式码'), ('pz_i', '品种序'), ('base', '查价基'),
           ('key', '查价键'), ('err', '错')]
JJc = cols_of(JJ_SPEC)
JJ_INPUT = ['date', 'yard', 'mode', 'pz', 'price', 'note']
JJ_HIDDEN = hidden_from(JJ_SPEC, 'ok')
KEY_D = 100000           # 查价键＝(加工厂序×1000＋方式码×100＋品种序)×100000＋日期

# ---------------------------------------------------------------- 原石采购（一车或一天一行；外购的成品也记在这里）
CG1 = 3003
CG_SPEC = [('date', '日期★'), ('sup', '矿场／供应商★'), ('pz', '品种\n（空＝第一个原石）'), ('yard', '送到哪个加工厂\n（空＝第一个加工厂）'),
           ('truck', '车号'), ('no', '磅单号／单号'), ('qty', '吨数★\n（过磅净重）'), ('price', '单价\n（元／吨，含税）'),
           ('amt', '金额\n（淡绿＝吨数×单价）'), ('kind', '票种\n（淡绿＝按供应商）'), ('rate', '税率\n（淡绿＝按供应商）'),
           ('fsup', '运费付给谁\n（空＝跟供应商一起结）'), ('fprice', '运费单价\n（元／吨）'), ('famt', '运费\n（淡绿＝吨数×运费单价）'),
           ('fkind', '运费票种\n（淡绿）'), ('note', '备注'),
           ('cost', '入库成本\n（不含能抵扣的税）'), ('ucost', '入库单价'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('sup_i', '供应商序'), ('pz_i', '品种序'), ('yard_i', '加工厂序'), ('kk', '库存键'),
           ('qty_u', '吨数(用)'), ('amt_u', '金额(用)'), ('kind_i', '票种码'), ('rate_u', '税率(用)'), ('ded', '可抵扣'),
           ('fpay_i', '运费单位序'), ('famt_u', '运费(用)'), ('fkind_i', '运费票种码'), ('frate_u', '运费税率'), ('fded', '运费可抵扣'),
           ('gkey', '组键'), ('first', '组首行'), ('due', '到期日'), ('fdue', '运费到期日'), ('err', '错')]
CGc = cols_of(CG_SPEC)
CG_INPUT = ['date', 'sup', 'pz', 'yard', 'truck', 'no', 'qty', 'price', 'fsup', 'fprice', 'note']
CG_CALC = ['amt', 'kind', 'rate', 'famt', 'fkind']
CG_HIDDEN = hidden_from(CG_SPEC, 'ok')

# ---------------------------------------------------------------- 委外加工（一批一行：投料一个原石、产出最多 6 个规格）
JG1 = 503
_out = []
for _j in range(1, NOUT + 1):
    _c = '①②③④⑤⑥'[_j - 1]
    _out += [(f'p{_j}', f'产出{_c}\n品种'), (f'q{_j}', f'产出{_c}\n吨数')]
JG_SPEC = ([('date', '日期★'), ('yard', '加工厂\n（空＝第一个加工厂）'), ('no', '加工单号'), ('raw', '原石品种\n（空＝第一个原石）'),
            ('qin', '投料吨数★')] + _out +
           [('fee', '加工费\n（淡绿＝按加工价格算，可改）'), ('kind', '加工费票种\n（淡绿＝按加工厂）'), ('note', '备注'),
            ('qout', '产出合计'), ('loss', '损耗吨数\n（投料－产出）'), ('yld', '出成率'), ('upin', '加工单价\n（按投料，元／吨）'),
            ('tip', '问题提示'),
            ('ok', '有效'), ('date_u', '日期(用)'), ('yard_i', '加工厂序'), ('raw_i', '原石序'), ('kk_in', '投料键'), ('qin_u', '投料(用)')] +
           [(f'i{_j}', f'产出{_j}序') for _j in range(1, NOUT + 1)] + [(f'wq{_j}', f'加权{_j}') for _j in range(1, NOUT + 1)] +
           [('wsum', '加权合计'), ('pr0', '投料价')] + [(f'pr{_j}', f'产出价{_j}') for _j in range(1, NOUT + 1)] +
           [('fee_c', '算出的加工费'), ('fee_u', '加工费(用)'), ('kind_i', '票种码'), ('rate_u', '税率'), ('ded', '可抵扣'),
            ('fee_net', '加工费成本'), ('fee_no', '没产出的加工费'), ('qout_u', '产出(用)'), ('due', '到期日'), ('err', '错')])
JGc = cols_of(JG_SPEC)
JG_INPUT = ['date', 'yard', 'no', 'raw', 'qin'] + [f'{a}{j}' for j in range(1, NOUT + 1) for a in 'pq'] + ['note']
JG_CALC = ['fee', 'kind']
JG_HIDDEN = hidden_from(JG_SPEC, 'ok')

# ---------------------------------------------------------------- 销售明细（一车一行）
XS1 = 3003
XS_SPEC = [('date', '日期★'), ('cus', '客户★'), ('pz', '品种／规格★'), ('yard', '发货的加工厂\n（空＝第一个加工厂）'), ('truck', '车号'),
           ('no', '单号／磅单号'), ('qty', '吨数★'), ('price', '单价\n（淡绿＝品种默认售价）'), ('amt', '金额\n（淡绿＝吨数×单价）'),
           ('deliv', '交货方式\n（空＝自提）'), ('fsup', '运费付给谁\n（送到才填）'), ('fprice', '运费单价\n（元／吨）'),
           ('famt', '运费\n（淡绿＝吨数×运费单价）'), ('kind', '票种\n（淡绿＝按客户）'), ('rate', '税率\n（淡绿＝按计税方式）'), ('note', '备注'),
           ('net', '不含税收入'), ('vat', '销项税额'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('cus_i', '客户序'), ('pz_i', '品种序'), ('yard_i', '加工厂序'), ('kk', '库存键'),
           ('qty_u', '吨数(用)'), ('amt_u', '金额(用)'), ('kind_i', '票种码'), ('rate_u', '税率(用)'), ('vat_u', '销项(用)'),
           ('fpay_i', '运费单位序'), ('famt_u', '运费(用)'), ('fkind_i', '运费票种码'), ('frate_u', '运费税率'), ('fded', '运费可抵扣'),
           ('fcost', '运费成本'), ('gkey', '组键'), ('g1', '组首行'), ('first', '组首'), ('due', '到期日'), ('fdue', '运费到期日'),
           ('err', '错')]
XSc = cols_of(XS_SPEC)
XS_INPUT = ['date', 'cus', 'pz', 'yard', 'truck', 'no', 'qty', 'deliv', 'fsup', 'fprice', 'note']
XS_CALC = ['price', 'amt', 'famt', 'kind', 'rate']
XS_HIDDEN = hidden_from(XS_SPEC, 'ok')

# ---------------------------------------------------------------- 资金台帐（所有账户收支混合登记，一笔一行）
ZJ1 = 3003
ZJ_SPEC = [('date', '日期★'), ('acct', '账户\n（空＝第一个账户）'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'),
           ('bal', '余额\n（这个账户记到这一行）'), ('unit', '往来单位\n（收付货款、往来要填）'), ('cat', '收支类别\n（淡绿＝自动，可改）'),
           ('peer', '对方账户\n（内部转账才填）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('acct_i', '账户序'), ('unit_i', '单位序'), ('utype', '单位类型'), ('cat_i', '类别序'),
           ('ct', '类型码'), ('pl_i', '项目码'), ('peer_i', '对方账户序'), ('peer_u', '转入账户'), ('net', '净额'), ('h', '冲货款'),
           ('o', '其他往来'), ('cap', '股东'), ('vat', '交增值税'), ('pl_amt', '利润表金额'), ('tbd', '待查'), ('err', '错')]
ZJc = cols_of(ZJ_SPEC)
ZJ_INPUT = ['date', 'acct', 'memo', 'inc', 'out', 'unit', 'peer', 'note']
ZJ_CALC = ['cat']
ZJ_HIDDEN = hidden_from(ZJ_SPEC, 'ok')

# ---------------------------------------------------------------- 费用登记（发生了还没付的费用、挂账；付的时候资金台帐记「付供应商货款」）
FY1 = 1003
FY_SPEC = [('date', '日期★'), ('unit', '欠谁（往来单位）★'), ('cat', '收支类别★\n（费用或收入类）'), ('memo', '摘要'), ('amt', '金额★\n（含税）'),
           ('kind', '票种\n（淡绿＝按单位）'), ('note', '备注'), ('pl', '计入利润表\n（不含能抵扣的税）'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('unit_i', '单位序'), ('cat_i', '类别序'), ('ct', '类型码'), ('pl_i', '项目码'),
           ('amt_u', '金额(用)'), ('kind_i', '票种码'), ('rate_u', '税率'), ('ded', '可抵扣'), ('h', '货款变动'), ('pl_amt', '利润表金额'),
           ('due', '到期日'), ('err', '错')]
FYc = cols_of(FY_SPEC)
FY_INPUT = ['date', 'unit', 'cat', 'memo', 'amt', 'note']
FY_CALC = ['kind']
FY_HIDDEN = hidden_from(FY_SPEC, 'ok')

# ---------------------------------------------------------------- 库存盘点（在加工厂量的、点的实际数）
PD1 = 303
PD_SPEC = [('date', '日期★'), ('yard', '加工厂\n（空＝第一个加工厂）'), ('pz', '品种★'), ('qty', '实盘数量★\n（吨）'), ('note', '备注'),
           ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('yard_i', '加工厂序'), ('pz_i', '品种序'), ('kk', '库存键'), ('err', '错')]
PDc = cols_of(PD_SPEC)
PD_INPUT = ['date', 'yard', 'pz', 'qty', 'note']
PD_HIDDEN = hidden_from(PD_SPEC, 'ok')

# ---------------------------------------------------------------- 销项发票、进项发票：电子税务局导出的整张表从 A4 开始贴（A..AA）
XX1, JX1 = 1503, 1503
FP_LAST = 'AA'
FP_SPEC = [('pick', '对应单位（手选；空＝自动）'), ('party', '对应单位'), ('date_u', '开票日期'), ('amt', '金额'), ('tax', '税额'),
           ('total', '价税合计'), ('rate', '税率'), ('use', '计入'), ('tip', '问题提示'),
           ('is_hdr', '是表头'), ('p_date', '位·开票日期'), ('p_no', '位·数电发票号码'), ('p_code', '位·发票代码'), ('p_no2', '位·发票号码'),
           ('p_buy', '位·购方名称'), ('p_sell', '位·销方名称'), ('p_amt', '位·金额'), ('p_tax', '位·税额'), ('p_total', '位·价税合计'),
           ('p_status', '位·发票状态'), ('p_goods', '位·货物名称'), ('p_rate', '位·税率'), ('no', '发票号码(用)'), ('other', '对方名称'),
           ('ours', '我方名称'), ('status', '发票状态'), ('goods', '货物名称'), ('rtxt', '税率原文'), ('fmt', '格式'), ('data', '是数据'),
           ('dkey', '查重键'), ('party_i', '单位序'), ('rate_u', '税率(用)'), ('rb', '税率档'), ('first', '首行'), ('err', '错')]
FPc = cols_of(FP_SPEC, start=29)          # AC .. (AB is a narrow gap after the pasted table)
FP_HIDDEN = hidden_from(FP_SPEC, 'is_hdr')
FP_DEFAULT = {'date': 9, 'no': 4, 'code': 2, 'no2': 3, 'buy': 8, 'sell': 6, 'amt': 10, 'tax': 11, 'total': 12, 'status': 15, 'goods': 0,
              'rate': 0}
FP_NAMES = {'date': ['开票日期'], 'no': ['数电发票号码', '数电票号码', '全电发票号码'], 'code': ['发票代码'], 'no2': ['发票号码'],
            'buy': ['购方名称', '购买方名称', '购货方名称', '受票方名称'], 'sell': ['销方名称', '销售方名称', '销货方名称', '开票方名称'],
            'amt': ['金额', '合计金额', '不含税金额'], 'tax': ['税额', '合计税额'], 'total': ['价税合计', '价税合计（元）', '价税合计(元)'],
            'status': ['发票状态'], 'goods': ['货物或应税劳务名称', '货物或应税劳务、服务名称', '项目名称', '商品名称'],
            'rate': ['税率', '税率/征收率', '征收率']}
