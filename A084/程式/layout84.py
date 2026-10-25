"""A084 (小型加工：输送带、硅胶包边等；采购按平方数，销售按规格) — sheet names, capacities and column letters of the entry book."""

ENTRY_FILE = 'A084-1_录入本.xlsx'
REPORT_FILE = 'A084-2_报表本.xlsx'
CO = 'A084'

JC = '基础资料'
KH = '客户'
GY = '供应商'
XS = '销售明细'
CG = '采购明细'
ZJ = '资金台帐'
XX = '销项发票'
JX = '进项发票'
MSG = '提示文字'
ENTRY_SHEETS = [JC, KH, GY, XS, CG, ZJ, XX, JX, MSG]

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


# ---- 基础资料：设置（A/B）、资金账户（D..J）、费用项目（L..N）；隐藏的 P 列放开账日、宽度除数
SET = dict(name=5, inv_name=6, open=7, contact=8, phone=9, bank=10, stmt_note=11, wdiv=12)
SET_LABELS = {'name': '公司名称（报表、对账单抬头）', 'inv_name': '公司开票名称（发票上的全称，用来认贴错表）',
              'open': '开账日期（从这一天开始用这套帐）', 'contact': '联系人（对账单上印）', 'phone': '联系电话（对账单上印）',
              'bank': '收款账户（对账单上印：户名、开户行、账号）', 'stmt_note': '对账单下面的说明',
              'wdiv': '平方数＝长度×宽度÷？（宽度按毫米填＝1000）'}
SET_DEFAULTS = {'wdiv': 1000, 'stmt_note': '以上明细请核对，如有不符请在收到对账单 7 日内告知；没有回复视为无误。'}
HELPc = 'P'              # P5 开账日、P6 宽度除数（隐藏）
ACC0, ACC1 = 5, 24       # 资金账户 rows 5..24
ACCc = dict(name='D', type='E', open='F', no='G', note='H', bal='I', tip='J')
ACC_TYPES = ['公户', '私户', '现金', '微信', '支付宝', '其他']
IT0, IT1 = 5, 64         # 费用项目 rows 5..64
ITc = dict(name='L', note='M', tip='N')

# ---- 客户、供应商（同一个格式）
PT1 = 303                # rows 4..303
PT_KEYS = ['name', 'inv_name', 'settle', 'need', 'open', 'inv0', 'contact', 'phone', 'addr', 'note', 'bal', 'ninv', 'tip',
           'nm_u', 'need_u', 'len']
PTc = dict(zip(PT_KEYS, _letters(len(PT_KEYS))))
PT_INPUT = PT_KEYS[:PT_KEYS.index('note') + 1]
PT_HIDDEN = ['nm_u', 'need_u', 'len']
KH_HEADS = ['客户名称（简称）', '开票名称（发票上的全称；空＝跟简称一样）', '结算方式', '默认要发票（空＝要）', '期初应收（开账时欠我们的）',
            '期初未开票（开账前卖的、票还没开）', '联系人', '电话', '地址', '备注', '当前未收（记到最后）', '当前未开票', '提示',
            '开票名称(用)', '要票', '名称长度']
GY_HEADS = ['供应商名称（简称）', '开票名称（发票上的全称；空＝跟简称一样）', '结算方式', '默认要发票（空＝要）', '期初应付（开账时欠他的）',
            '期初未收票（开账前买的、票还没来）', '联系人', '电话', '地址', '备注', '当前未付（记到最后）', '当前未收票', '提示',
            '开票名称(用)', '要票', '名称长度']
SETTLE = ['月结', '季结', '现结', '其他']

# ---- 销售明细（照她的格式：日期、客户、规格、数量、单价、金额）
XS1 = 3003
XS_COLS = [('date', '日期'), ('cus', '客户'), ('spec', '规格'), ('qty', '数量'), ('price', '单价'), ('amt', '金额'),
           ('inv', '是否需要发票（空＝按客户）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('cus_i', '客户序'), ('inv_u', '要票'), ('amt_u', '金额(用)'), ('err', '错')]
XSc = cols_of(XS_COLS)
XS_INPUT = ['date', 'cus', 'spec', 'qty', 'price', 'inv', 'note']
XS_HIDDEN = ['ok', 'date_u', 'cus_i', 'inv_u', 'amt_u', 'err']

# ---- 采购明细（照她的格式：日期、供应商、长度、宽度、厚度、平方数、单价、金额、型号）
CG1 = 3003
CG_COLS = [('date', '日期'), ('sup', '供应商'), ('len', '长度'), ('wid', '宽度'), ('thk', '厚度'), ('sqm', '平方数'), ('price', '单价'),
           ('amt', '金额'), ('model', '型号'), ('inv', '是否需要发票（空＝按供应商）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('sup_i', '供应商序'), ('inv_u', '要票'), ('amt_u', '金额(用)'), ('w_txt', '宽度文字'),
           ('w_mm', '宽度(算)'), ('sqm_c', '平方数(算)'), ('err', '错')]
CGc = cols_of(CG_COLS)
CG_INPUT = ['date', 'sup', 'len', 'wid', 'thk', 'price', 'model', 'inv', 'note']
CG_HIDDEN = ['ok', 'date_u', 'sup_i', 'inv_u', 'amt_u', 'w_txt', 'w_mm', 'sqm_c', 'err']

# ---- 资金台帐（所有账户收支混合登记，每一笔即时算这个账户的余额）
ZJ1 = 5003
ZJ_COLS = [('date', '日期'), ('acct', '账户（空＝第一个账户）'), ('memo', '摘要'), ('inc', '收入'), ('out', '支出'), ('bal', '余额（这个账户）'),
           ('cus', '客户'), ('sup', '供应商'), ('item', '费用项目'), ('peer', '对方账户（内部转账才填）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('acct_i', '账户序'), ('cus_i', '客户序'), ('sup_i', '供应商序'), ('item_i', '项目序'),
           ('peer_i', '对方账户序'), ('net', '净额'), ('kind', '类型'), ('recv', '收客户款'), ('paid', '付供应商款'), ('err', '错')]
ZJc = cols_of(ZJ_COLS)
ZJ_INPUT = ['date', 'acct', 'memo', 'inc', 'out', 'cus', 'sup', 'item', 'peer', 'note']
ZJ_HIDDEN = ['ok', 'date_u', 'acct_i', 'cus_i', 'sup_i', 'item_i', 'peer_i', 'net', 'kind', 'recv', 'paid', 'err']
KIND = {'客户': 1, '供应商': 2, '内部转账': 3, '费用项目': 4, '其他': 5}

# ---- 销项发票、进项发票：电子税务局导出的整张表从 A4 开始贴（A..AD），右边自动认
FP1 = 3003
FP_LAST = 'AD'           # paste area A..AD (30 columns)
FP_COLS = [('pick', '手选'), ('party', '对应'), ('date_u', '开票日期'), ('total', '价税合计'), ('use', '计入'), ('tip', '问题提示'),
           ('is_hdr', '是表头'), ('p_date', '位·开票日期'), ('p_no', '位·数电发票号码'), ('p_code', '位·发票代码'), ('p_no2', '位·发票号码'),
           ('p_buy', '位·购方名称'), ('p_sell', '位·销方名称'), ('p_amt', '位·金额'), ('p_tax', '位·税额'), ('p_total', '位·价税合计'),
           ('p_status', '位·发票状态'), ('p_kind', '位·发票票种'), ('p_goods', '位·货物名称'),
           ('no', '发票号码(用)'), ('other', '对方名称'), ('ours', '我方名称'), ('amt', '金额'), ('tax', '税额'), ('status', '发票状态'),
           ('kind', '票种'), ('goods', '货物名称'), ('fmt', '格式'), ('data', '是数据'), ('key', '查重键'), ('party_i', '单位序'),
           ('first', '首行'), ('err', '错')]
FPc = cols_of(FP_COLS, start=32)           # AF ..
FP_HIDDEN = [k for k, _ in FP_COLS[FP_COLS.index(('is_hdr', '是表头')):]]
# 电子税务局「全量发票查询」导出（发票基础信息）的栏位顺序：贴的时候没带表头就按这个
FP_DEFAULT = {'date': 9, 'no': 4, 'code': 2, 'no2': 3, 'buy': 8, 'sell': 6, 'amt': 10, 'tax': 11, 'total': 12, 'status': 15, 'kind': 14,
              'goods': 0}
FP_NAMES = {'date': ['开票日期'], 'no': ['数电发票号码', '数电票号码', '全电发票号码'], 'code': ['发票代码'], 'no2': ['发票号码'],
            'buy': ['购方名称', '购买方名称', '购货方名称', '受票方名称'], 'sell': ['销方名称', '销售方名称', '销货方名称', '开票方名称'],
            'amt': ['金额', '合计金额', '不含税金额'], 'tax': ['税额', '合计税额'], 'total': ['价税合计', '价税合计（元）', '价税合计(元)'],
            'status': ['发票状态'], 'kind': ['发票票种', '票种', '发票类型'],
            'goods': ['货物或应税劳务名称', '货物或应税劳务、服务名称', '项目名称', '商品名称']}
