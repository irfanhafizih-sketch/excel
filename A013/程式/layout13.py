"""A013 (委外生产直配客户：饲料由金鼎按配方代工、直接发给客户；自购部分原料送到厂里) — sheet names, capacities and column
letters of the entry book."""

ENTRY_FILE = 'A013-1_录入本.xlsx'
REPORT_FILE = 'A013-2_报表本.xlsx'
CO = 'A013'

JC = '基础资料'
DW = '往来单位'
CP = '产品'
DH = '订货台账'
ZJ = '资金台帐'
PF = '配方价'
ZX = '厂商杂项'
CG = '原料采购'
ZF = '客户直付厂家'
MSG = '提示文字'
ENTRY_SHEETS = [JC, DW, CP, DH, ZJ, PF, ZX, CG, ZF, MSG]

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


# ---- 基础资料：设置（A/B）、资金账户（D..J）、收支类别（L..P）、原料月末结存（R..U）；隐藏的 W 列放开账日
SET = dict(name=5, open=6, cap0=7, stock0=8, contact=9, phone=10, bank=11, stmt_note=12)
SET_LABELS = {'name': '公司名称（结算单抬头）', 'open': '开账日期（从这一天开始用这套帐）',
              'cap0': '期初实收资本（开账时股东已经投进来的）', 'stock0': '期初原料结存（开账那天放在厂里的自购原料、包装袋的金额）',
              'contact': '联系人（结算单上印）', 'phone': '联系电话（结算单上印）', 'bank': '收款账户（客户结算单上印：户名、开户行、账号）',
              'stmt_note': '客户结算单下面的说明'}
SET_DEFAULTS = {'stmt_note': '以上明细请核对，如有不符请在收到结算单 7 日内告知；没有回复视为无误。'}
HELPc = 'W'              # W5 开账日（隐藏）
ACC0, ACC1 = 5, 24       # 资金账户 rows 5..24
ACCc = dict(name='D', type='E', open='F', no='G', note='H', bal='I', tip='J')
ACC_TYPES = ['公户', '私户', '现金', '微信', '支付宝', '其他']
LB0, LB1 = 5, 64         # 收支类别 rows 5..64
LBc = dict(name='L', type='M', pl='N', note='O', tip='P')
LB_TYPES = ['收付款', '往来', '成本', '费用', '收入', '股东', '内部转账']
KIND = {t: i + 1 for i, t in enumerate(LB_TYPES)}        # 1 收付款 … 7 内部转账; 0 = 待查
PL_ITEMS = ['原料商品', '包装标签', '运费装卸', '销售费用', '管理费用', '财务费用', '税金及附加', '所得税', '其他收入']
PL = {t: i + 1 for i, t in enumerate(PL_ITEMS)}
PL_OF_KIND = {'成本': ['原料商品', '包装标签', '运费装卸'], '费用': ['销售费用', '管理费用', '财务费用', '税金及附加', '所得税'],
              '收入': ['其他收入']}
PL_DEFAULT = {'成本': '原料商品', '费用': '管理费用', '收入': '其他收入'}
KC0, KC1 = 5, 64         # 原料月末结存 rows 5..64
KCc = dict(month='R', amt='S', note='T', tip='U')

# ---- 往来单位（客户、生产厂商、供应商、个人都在这一张）
DW1 = 303                # rows 4..303
DW_COLS = [('name', '名称（简称，各表都选这个）'), ('type', '类型'), ('full', '全称（结算单上印；空＝跟名称一样）'), ('contact', '联系人'),
           ('phone', '电话'), ('open_r', '期初应收（开账时对方欠我们的货款）'), ('open_p', '期初应付（开账时我们欠对方的货款）'),
           ('open_o', '期初其他往来（借款、代垫；正＝对方欠我们，负＝我们欠对方）'), ('note', '备注'),
           ('h_bal', '货款余额（记到最后；正＝对方欠我们，负＝我们欠对方）'), ('o_bal', '其他往来余额（正＝对方欠我们）'), ('tip', '提示'),
           ('type_i', '类型码'), ('full_u', '全称(用)'), ('h0', '期初货款'), ('credit', '可冲订单的收款'), ('kc', '累计·客户'),
           ('cl', '客户清单'), ('km', '累计·厂商'), ('ml', '厂商清单'), ('ka', '累计·名称'), ('al', '名称清单')]
DWc = cols_of(DW_COLS)
DW_INPUT = ['name', 'type', 'full', 'contact', 'phone', 'open_r', 'open_p', 'open_o', 'note']
DW_HIDDEN = ['type_i', 'full_u', 'h0', 'credit', 'kc', 'cl', 'km', 'ml', 'ka', 'al']
DW_TYPES = ['客户', '生产厂商', '供应商', '个人', '其他']
DWT = {t: i + 1 for i, t in enumerate(DW_TYPES)}

# ---- 产品
CP1 = 203                # rows 4..203
CP_COLS = [('name', '产品名称（订货台账选这个）'), ('mname', '厂商品名（厂商结算单上印；空＝跟产品名称一样）'), ('cat', '类别'),
           ('unit', '单位'), ('price', '默认售价（订货台账单价空着就用它）'), ('mfr', '生产厂商（饲料填；自购转卖的商品空着）'),
           ('note', '备注（订货表上别的叫法等）'), ('cprice', '现在的配方价（配方价表最近的）'), ('tip', '提示'),
           ('cat_i', '类别码'), ('mfr_i', '厂商序'), ('mname_u', '厂商品名(用)'), ('kp', '累计'), ('pl', '产品清单')]
CPc = cols_of(CP_COLS)
CP_INPUT = ['name', 'mname', 'cat', 'unit', 'price', 'mfr', 'note']
CP_HIDDEN = ['cat_i', 'mfr_i', 'mname_u', 'kp', 'pl']
CP_CATS = ['饲料', '商品', '其他']                           # 饲料＝厂商生产；商品＝自购转卖；其他＝运费等
CPT = {t: i + 1 for i, t in enumerate(CP_CATS)}

# ---- 订货台账（一行＝一个客户订的一个产品；拉货那天算销售，也算厂商的加工费）
DH1 = 3003
DH_COLS = [('date', '订货日期'), ('cus', '客户'), ('prod', '产品'), ('qty', '数量'), ('price', '单价（空＝产品默认售价，可以改）'),
           ('amt', '金额（＝数量×单价，可以改）'), ('pick', '拉货日期（实际拉走那天；空＝按订货日期算）'),
           ('mfr', '生产厂商（空＝产品的厂商）'), ('cprice', '配方价（空＝配方价表的，可以改）'), ('note', '备注'),
           ('cost', '厂商金额（数量×配方价）'), ('gross', '毛利'), ('recv', '收款情况（按先欠先还）'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '算账日'), ('cus_i', '客户序'), ('prod_i', '产品序'), ('mfr_i', '厂商序'), ('cat_i', '类别码'),
           ('qty_u', '数量(用)'), ('amt_u', '金额(用)'), ('cost_u', '厂商金额(用)'), ('cost_ok', '配方价有'), ('paid', '已收'),
           ('unpaid', '未收'), ('err', '错')]
DHc = cols_of(DH_COLS)
DH_INPUT = ['date', 'cus', 'prod', 'qty', 'price', 'amt', 'pick', 'mfr', 'cprice', 'note']
DH_CALC = ['price', 'amt', 'mfr', 'cprice']                 # formula by default, can be typed over (light green)
DH_HIDDEN = ['ok', 'date_u', 'cus_i', 'prod_i', 'mfr_i', 'cat_i', 'qty_u', 'amt_u', 'cost_u', 'cost_ok', 'paid', 'unpaid', 'err']

# ---- 资金台帐（所有账户收支混合登记，每一笔即时算这个账户的余额）
ZJ1 = 3003
ZJ_COLS = [('date', '日期'), ('acct', '账户'), ('cat', '收支类别'), ('unit', '往来单位（收付款、往来必填）'), ('memo', '摘要'),
           ('inc', '收入'), ('out', '支出'), ('bal', '本账户余额'), ('peer', '对方账户（内部转账才填）'), ('note', '备注'),
           ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('acct_i', '账户序'), ('cat_i', '类别序'), ('kind', '类型码'), ('pl_i', '利润表项目码'),
           ('unit_i', '单位序'), ('peer_i', '对方账户序'), ('net', '净额'), ('h', '冲货款'), ('o', '其他往来'), ('cap', '股东'),
           ('pl_amt', '利润表金额'), ('tbd', '待查'), ('err', '错')]
ZJc = cols_of(ZJ_COLS)
ZJ_INPUT = ['date', 'acct', 'cat', 'unit', 'memo', 'inc', 'out', 'peer', 'note']
ZJ_HIDDEN = ['ok', 'date_u', 'acct_i', 'cat_i', 'kind', 'pl_i', 'unit_i', 'peer_i', 'net', 'h', 'o', 'cap', 'pl_amt', 'tbd', 'err']

# ---- 配方价（厂商每个月账单上的配方价：从哪天起、哪个产品、多少钱一吨）
PF1 = 1003
PF_COLS = [('date', '日期（从这天起的订货用这个价）'), ('prod', '产品'), ('price', '配方价（元／单位，含加工费）'),
           ('mfr', '生产厂商（空＝产品的厂商）'), ('note', '备注（账单月份、厂商的叫法）'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('prod_i', '产品序'), ('mfr_i', '厂商序'), ('key', '查价键'), ('err', '错')]
PFc = cols_of(PF_COLS)
PF_INPUT = ['date', 'prod', 'price', 'mfr', 'note']
PF_HIDDEN = ['ok', 'date_u', 'prod_i', 'mfr_i', 'key', 'err']
KEY_D = 100000           # 查价键＝(厂商序×1000＋产品序)×100000＋日期

# ---- 厂商杂项（厂商账单上除了产品以外的：标签、卸车费、用厂里的原料、抵扣用了我们的原料……）
ZX1 = 503
ZX_COLS = [('date', '日期'), ('mfr', '生产厂商'), ('item', '项目（照厂商账单写）'), ('amt', '金额（正＝厂商向我们收，负＝抵扣给我们）'),
           ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mfr_i', '厂商序'), ('amt_u', '金额(用)'), ('err', '错')]
ZXc = cols_of(ZX_COLS)
ZX_INPUT = ['date', 'mfr', 'item', 'amt', 'note']
ZX_HIDDEN = ['ok', 'date_u', 'mfr_i', 'amt_u', 'err']

# ---- 原料采购（自己买的原料、包装袋、转卖的商品；欠供应商的钱，付了在资金台帐记「付供应商款」）
CG1 = 1003
CG_COLS = [('date', '日期'), ('sup', '供应商'), ('item', '品名'), ('qty', '数量'), ('unit', '单位'), ('price', '单价'),
           ('amt', '金额（＝数量×单价，可以改）'), ('cat', '类别（空＝原料）'), ('to', '送到哪里（厂商）'), ('note', '备注'),
           ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('sup_i', '单位序'), ('cat_i', '利润表项目码'), ('amt_u', '金额(用)'), ('err', '错')]
CGc = cols_of(CG_COLS)
CG_INPUT = ['date', 'sup', 'item', 'qty', 'unit', 'price', 'amt', 'cat', 'to', 'note']
CG_HIDDEN = ['ok', 'date_u', 'sup_i', 'cat_i', 'amt_u', 'err']
CG_CATS = ['原料', '包装标签', '商品']
CG_PL = {'原料': '原料商品', '包装标签': '包装标签', '商品': '原料商品'}

# ---- 客户直付厂家（客户把货款直接打给厂商：冲客户的应收，也冲欠厂商的）
ZF1 = 503
ZF_COLS = [('date', '日期'), ('cus', '客户'), ('mfr', '生产厂商'), ('amt', '金额'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('cus_i', '客户序'), ('mfr_i', '厂商序'), ('amt_u', '金额(用)'), ('err', '错')]
ZFc = cols_of(ZF_COLS)
ZF_INPUT = ['date', 'cus', 'mfr', 'amt', 'note']
ZF_HIDDEN = ['ok', 'date_u', 'cus_i', 'mfr_i', 'amt_u', 'err']
