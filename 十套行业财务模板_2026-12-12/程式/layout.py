"""十套行业财务模板 — 共用程式的表名、栏位、行数（每个行业的设定在 ind_<行业>.py 的 CFG，环境变量 IND 选行业，一个进程只做一个行业）。

两本：<行业>-1_录入本.xlsx、<行业>-2_报表本.xlsx（报表本用外部链接 [1] 读录入本）。录入本每张清单表：第 1 行标题、第 2 行说明、第 3 行
表头、第 4 行起是资料（R0）；栏位是 (key, 表头) 清单，字母按顺序排，隐藏的辅助栏排在看得见的栏后面。

核算口径（内账含税：收入、成本都按含税金额；交的增值税、附加记税金及附加；不做凭证，报表本从录入本一行一行算「分录」）：
- 每一笔资料在报表本变成几笔分录（科目 KM、明细 ent、公司、月序、金额，借正贷负，一行加起来是 0）：资金台帐＝账户 ↔ 收支类别指的
  科目（收款、付款冲往来单位；费用、其他收入按利润表项目，归属月份跟付款月份不一样的经过待摊／预提；往来款、借款、股东、资产、内部转账）；
  销售＝往来单位 ↔ 营业收入（按收入项目），成本＝营业成本 ↔ 存货（每个商品每月一次加权平均）；采购＝存货 ↔ 往来单位；费用登记＝
  待摊 ↔ 往来单位，按摊销月数每月转费用；固定资产次月起提折旧；期初余额、往来单位的期初、商品的期初、账户的期初在开账那天（月序 0），
  开账那天的未分配利润倒算。资产负债表（合计，不分公司）、利润表（可以选公司）都从这些分录加。
- 资金台帐里分不了类的钱（类别没选或不对、要填的往来单位没填、对方账户不对）照样算在账户上，分类算「待查」。
- 公司（CFG companies 多于一家时）：账户属于一家公司；销售、采购、费用登记、发票、资产有公司栏（淡绿＝第一家）；资金台帐的公司＝账户的
  公司（归属公司可以改）。利润表、收支表、资金汇总、发票跟踪可以选公司；资产负债表是合计。
TEN_SMALL=1 是开发用的小容量（跑得快，不能交付）。"""
import importlib
import os

SMALL = os.environ.get('TEN_SMALL') == '1'
IND = os.environ.get('IND', 'kitchen')
CFG = importlib.import_module(f'ind_{IND}').CFG
MODS = set(CFG['modules'])
HAS_INV = 'inv' in MODS
HAS_FA = 'fa' in MODS
HAS_PROD = 'prod' in MODS                # 生产记录: 领料、产出, 制造费用 by month spread over the output
HAS_PROJ = 'proj' in MODS                # 项目: revenue when a project is delivered, its costs wait in 在做项目 (WIP) till then
HAS_SVC = 'svc' in MODS                  # 服务收入: revenue rows without goods (订单汇总、服务费)
HAS_STORE = 'store' in MODS              # 货物进出: customers' goods in and out (not our stock), 吨天 for the storage fee
HAS_CH = HAS_INV or HAS_PROJ or HAS_SVC  # 收入项目 list
COMPANIES = list(CFG['companies'])
NCO = len(COMPANIES)
MULTI = NCO > 1
SHORT = CFG['short']
ENTRY_FILE = f'{SHORT}-1_录入本.xlsx'
REPORT_FILE = f'{SHORT}-2_报表本.xlsx'
IND_NAME = CFG['name']

R0 = 4
N_MON = 18 if SMALL else 36            # 开账起几个月（报表、底稿都算到这里；这套账用 3 年）
MON_MSG = f'日期超过开账起 {N_MON} 个月（这套账算 {N_MON // 12} 年，要开新账）'
WIN = 8 if SMALL else 300              # 往上找同一个账户的上一笔：先看这么多行
FAR = 9999

# ---------------------------------------------------------------- sheet names (entry book)
GD, JC, DW, ZJ, FY, TZ, FP, ZC, QC, MSG = ('填写说明', '基础资料', '往来单位', '资金台帐', '费用登记', '往来调整', '发票登记', '固定资产',
                                           '期初余额', '提示文字')
SP, CG, XS, KT = ('商品', '采购入库', '销售出库', '库存调整')
BJ = '报价表'
SC = '生产记录'
PJ = CFG.get('proj_sheet', '项目')
SV = CFG.get('svc_sheet', '服务收入')
ST = CFG.get('store_sheet', '货物进出')
ST_TYPES = ('入库', '出库', '期初在库')
STORE_FEE = CFG.get('store_fee_ch', '仓储费')            # 收入项目 whose 数量 default is the month's 吨天
STORE_MOVE = CFG.get('store_move_ch', '装卸费')          # 收入项目 whose 数量 default is the month's 入库＋出库
SP_KINDS = ('原料', '包材', '产品', '商品')       # 商品＝买来卖的（不生产）
SC_TYPES = ('领料', '产出', '退料')
XS = CFG.get('sales_sheet', XS)
CG = CFG.get('buy_sheet', CG)

# ---------------------------------------------------------------- code lists
UNIT_TYPES = ('客户', '供应商', '客户兼供应商', '员工', '股东', '个人', '其他')
ACC_TYPES = ('银行公户', '现金', '微信', '支付宝', '平台钱包', '个人卡', '其他')
CAT_TYPES = ('收款', '付款', '费用', '其他收入', '往来款', '借款', '股东投入', '股东取款', '资产购置', '内部转账')
T_SK, T_FK, T_FY, T_QS, T_WL, T_JK, T_TR, T_TQ, T_ZC, T_NZ = range(1, 11)
PL_EXP = ['营业成本', '税金及附加', '销售费用', '管理费用', '财务费用', '营业外支出', '所得税'] + list(CFG.get('pl_exp_extra', []))
PL_INC = ['其他业务收入', '其他收益', '营业外收入', '财务费用']
PL_ITEMS = PL_EXP + [x for x in PL_INC if x not in PL_EXP]
TZ_TYPES = ('销售折让抹零', '坏账核销', '采购返利减免')
QC_ITEMS = ('短期借款（我们借的）', '借出款（别人借我们的）', '其他应收款', '其他应付款', '应交税费（欠的税）', '待摊费用', '预提费用',
            '其他资产', '其他负债', '实收资本')
FA_CATS = (('房屋建筑', 240), ('机器设备', 120), ('运输工具', 48), ('电子设备', 36), ('办公家具', 60), ('其他', 60))
FA_USE = ('销售', '管理') + tuple(CFG.get('fa_use_extra', ()))
FA_USE_NAME = dict(销售='销售费用', 管理='管理费用', 生产='制造费用', 项目='项目成本', 营业='营业成本')
INV_TYPES = ('销售', '退货')
KT_BASE = ('调拨', '盘盈', '盘亏', '报损', '其他入库', '其他出库')
KT_EXTRA = tuple(CFG.get('kt_extra', ()))                # e.g. ('领用',): an outflow charged to 营业成本「物料领用」
KT_TYPES = KT_BASE + KT_EXTRA
KT_DIR = (0, 1, -1, -1, 1, -1) + tuple(-1 for _ in KT_EXTRA)      # 1 = into stock, -1 = out of stock, 0 = moves between places
WEIGH = bool(CFG.get('weigh'))                           # 采购 by weight: 毛重 − 扣重 = 数量
HAS_SUPP = CFG.get('supplier_default') is not None
YESNO = ('是', '否')
# optional pieces (only the industries that ask for them; the ten 2026-12-12 sets have none of these)
CH_W = 2 * max((len(c) for c, _ in CFG.get('channels', [])), default=0) + 1   # 收入项目 columns fit the longest name
YIELD = CFG.get('yield_')                # 出成率 (food factory): dict(main=[商品类别], oil=[…], skip=[…]); 商品 gets 每单位公斤、口径、标准
DISC = bool(CFG.get('disc'))             # 往来单位「下浮率」: 销售单价淡绿＝参考售价×(1－下浮率)
QUOTE = bool(CFG.get('quote'))           # 报价表: 销售单价淡绿＝送货那天的报价（没有＝参考售价）×(1－下浮率)
YT_TYPES = ('主料', '用油', '产出', '不算')
assert not YIELD or HAS_PROD, '出成率要有生产记录'
assert not QUOTE or 'inv' in CFG['modules'], '报价表要有商品'

# ---------------------------------------------------------------- 科目 (posting accounts; debit positive)
CASH, UNIT, OTH, LOAN, INVM, INVP, WIP, PREP, FAV, FAD, FAP, TAX, SUSP, OTA, OTL = (11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23,
                                                                                24, 25)
CAP, DRAW, OPEN = 31, 32, 33
REV, OREV, RADJ, COGS, OCOST, MFG, PROJ, TAXF, SELL, ADM, FIN, OINC, NOI, NOE, ITAX = (41, 42, 43, 51, 52, 53, 54, 61, 62, 63, 64, 71,
                                                                                     72, 73, 74)
PL_CODE = {'营业成本': OCOST, '税金及附加': TAXF, '销售费用': SELL, '管理费用': ADM, '财务费用': FIN, '营业外支出': NOE, '所得税': ITAX,
           '其他业务收入': OREV, '其他收益': OINC, '营业外收入': NOI, '制造费用': MFG, '项目成本': PROJ}
PL_ACCTS = (REV, OREV, RADJ, COGS, OCOST, MFG, PROJ, TAXF, SELL, ADM, FIN, OINC, NOI, NOE, ITAX)
# special 明细 (ent) of the P&L accounts other than 收支类别 (1..)
E_FEE, E_ADJ, E_REB, E_USE, E_PMAT, E_P0, E_DEP, E_BAD, E_DISP, E_ALLOC = 901, 902, 903, 904, 905, 906, 911, 912, 913, 921
SPECIAL = {E_FEE: '进货运费及差价', E_ADJ: '盘亏报损（盘盈为负）', E_REB: '采购返利减免（冲成本）', E_USE: '物料领用', E_DEP: '折旧费', E_BAD: '坏账损失',
           E_DISP: '资产处置损益', E_PMAT: '项目材料（采购、领用）', E_P0: '开账前已发生的项目成本'}

# ---------------------------------------------------------------- capacities
_CAP = dict(zj=6000, fy=1000, tz=500, fp=2000, zc=100, qc=50, dw=500, sp=300, cg=4000, xs=8000, kt=1000, sc=3000, pj=500, sv=6000, acc=20,
            cat=80, lst=30, st=8000, bj=2000)
_CAP.update(CFG.get('cap', {}))
if SMALL:
    _CAP.update(zj=560, fy=40, tz=20, fp=60, zc=10, qc=12, dw=40, sp=40, cg=220, xs=640, kt=300, sc=1500, pj=40, sv=400, acc=10, cat=60, lst=14,
                st=400, bj=80)
    _CAP.update(CFG.get('cap_small', {}))
CAPS = _CAP


def _letters(n, start=1):
    out = []
    for i in range(start, start + n):
        s_, k = '', i
        while k:
            k, rem = divmod(k - 1, 26)
            s_ = chr(65 + rem) + s_
        out.append(s_)
    return out


def col_no(letter):
    n = 0
    for ch in letter:
        n = n * 26 + ord(ch) - 64
    return n


class T:
    """one list sheet: visible columns (key, header) then hidden helper columns (key, header) after one gap column"""
    def __init__(self, sheet, vis, hid, n, gap=True):
        self.sheet = sheet
        self.vis = [k for k, _ in vis]
        self.hid = [k for k, _ in hid]
        self.head = dict(vis + hid)
        letters = _letters(len(vis))
        self.c = dict(zip(self.vis, letters))
        start = len(vis) + (2 if gap else 1)
        self.c.update(zip(self.hid, _letters(len(hid), start)))
        self.n = n
        self.r0 = R0
        self.r1 = R0 + n - 1
        self.last = letters[-1]
        self.gapcol = _letters(1, len(vis) + 1)[0] if gap else None

    def __getitem__(self, k):
        return self.c[k]

    def rng(self, k, absolute=True):
        c = self.c[k]
        return f"'{self.sheet}'!${c}${self.r0}:${c}${self.r1}"


def _co(vis):
    return [('co', '公司')] if MULTI else []


# ---------------------------------------------------------------- 基础资料 blocks (row 4 down; helper columns far right)
SET_ITEMS = [('name', '帐套名称'), ('open', '开账日期'), ('term', '默认账期（天）')]
if HAS_INV:
    SET_ITEMS += [('retail', '零售客户（销售不填客户时记到它）'), ('loc_buy', '采购默认入库位置')]
    if HAS_SUPP:
        SET_ITEMS += [('supp', '散户供应商（采购不填供应商时记到它）')]
    if HAS_PROD:
        SET_ITEMS += [('loc_mat', '领料默认从哪个位置'), ('loc_out', '产出默认入哪个位置')]
SET_ITEMS += list(CFG.get('settings_extra', []))
JC0 = 5                                        # 基础资料: section labels row 3, headers row 4, data from row 5
SET = {k: JC0 + i for i, (k, _) in enumerate(SET_ITEMS)}
N_ACC = CAPS['acc']
N_CAT = CAPS['cat']
N_LST = CAPS['lst']
ACC1 = JC0 + N_ACC - 1
CAT1 = JC0 + N_CAT - 1
LST1 = JC0 + N_LST - 1
CO1 = JC0 + 8 - 1                              # up to 8 companies
# block columns
JC_SET = ('A', 'B', 'C')                       # label, value, 说明
JC_CO = ['E', 'F', 'G', 'H'] if MULTI else []  # 简称, 全称, 纳税人类型, 备注
_jc = 'J' if MULTI else 'E'
_i = col_no(_jc)
ACC_COLS = (['名称'] + (['所属公司'] if MULTI else []) + ['类型', '期初余额', '备注', '问题'])
JC_ACC = dict(zip(['name'] + (['co'] if MULTI else []) + ['type', 'open', 'note', 'tip'], _letters(len(ACC_COLS), _i)))
_i += len(ACC_COLS) + 1
JC_CAT = dict(zip(['name', 'type', 'pl', 'note', 'tip'], _letters(5, _i)))
_i += 6
LISTS = []                                     # (key, header, values, width)
if HAS_INV:
    LISTS.append(('loc', '库存位置', CFG['locations'], 10))
if HAS_CH:
    LISTS.append(('ch', '收入项目（销售渠道）' if HAS_INV else '收入项目', [c for c, _ in CFG['channels']], max(14, CH_W)))
if HAS_INV:
    LISTS.append(('chloc', '渠道默认出库位置', [l_ for _, l_ in CFG['channels']], 12))
    LISTS.append(('icat', '商品类别', CFG['item_cats'], 12))
LISTS += list(CFG.get('lists_extra', []))
JC_LST = {}
for k, h, vals, w in LISTS:
    JC_LST[k] = _letters(1, _i)[0]
    _i += 1 if (k == 'ch' and HAS_INV) else 2  # 收入项目 and its 默认出库位置 sit side by side; a gap column after every other list
JC_HELP0 = _i + 1                              # first helper column of 基础资料
JC_H = {}                                      # helper column letters by key


def _jch(keys):
    global JC_HELP0
    for k in keys:
        JC_H[k] = _letters(1, JC_HELP0)[0]
        JC_HELP0 += 1


_jch(['acc_first', 'acc_ok', 'acc_type', 'acc_co', 'acc_cum', 'cat_first', 'cat_ok', 'cat_type', 'cat_pl', 'cat_cum'])
if MULTI:
    _jch(['co_first', 'co_ok'])
if HAS_INV:
    _jch(['loc_first', 'ch_first', 'ch_loc', 'icat_first'])
elif HAS_CH:
    _jch(['ch_first'])
_jch(['set_lbl', 'set_val'])
SET_HELP = ['开账日', '帐套名称', '默认账期', '最后记录日'] + (['零售客户序', '默认入库位置'] if HAS_INV else []) + (['散户序'] if HAS_SUPP else []) \
    + (['领料位置', '产出位置'] if HAS_PROD else [])
JC_LAST = 'S'

# ---------------------------------------------------------------- 往来单位
DW_T = T(DW, [('name', '名称'), ('type', '类型'), ('invname', '开票名称'), ('taxno', '税号'), ('inv', '默认开票'), ('term', '账期（天）')]
         + ([('ch', '默认收入项目')] if HAS_CH else [])
         + ([('disc', '下浮率')] if DISC else [])
         + ([('sprice', '仓储单价（元/吨·天）'), ('mprice', '装卸单价（元/吨）')] if HAS_STORE else [])
         + [('ar0', '期初应收（他欠我们）'), ('ap0', '期初应付（我们欠他）'), ('or0', '期初其他应收'), ('op0', '期初其他应付'),
            ('ni0', '期初未开票'), ('nr0', '期初未收票'), ('contact', '联系人'), ('tel', '电话'), ('note', '备注'), ('tip', '这一行的问题')],
         [('first', '首个'), ('ok', '有效'), ('tc', '类型码'), ('termu', '账期(用)'), ('invu', '开票(用)')]
         + ([('chi', '收入项目序')] if HAS_CH else []) + ([('discu', '下浮率(用)')] if DISC else [])
         + [('h0', '期初货款'), ('o0', '期初其他'), ('err', '红字')],
         CAPS['dw'])

# ---------------------------------------------------------------- 资金台帐
_PJC = [('proj', '项目（编号或名称）')] if HAS_PROJ else []
_PJH = [('pi', '项目序')] if HAS_PROJ else []
ZJ_T = T(ZJ, [('date', '日期'), ('acc', '账户'), ('inc', '收入'), ('exp', '支出'), ('bal', '余额'), ('cat', '收支类别'),
              ('unit', '往来单位')] + _PJC + [('no', '单号'), ('memo', '摘要'), ('bmon', '归属月份')]
         + ([('bco', '归属公司')] if MULTI else []) + ([('asset', '资产编号')] if HAS_FA else [])
         + [('peer', '对方账户'), ('note', '备注'), ('tip', '这一行的问题')],
         [('du', '日期(用)'), ('mi', '月序'), ('a', '账户序'), ('pe', '对方账户序'), ('net', '净额'), ('ci', '类别序'), ('ct', '类型码'),
          ('ui', '单位序'), ('bm', '归属月序'), ('co', '账户公司'), ('bci', '归属公司序'), ('ai', '资产序'), ('prow', '上一笔'),
          ('pprow', '对方上一笔'), ('pbal', '对方余额'), ('ok', '算钱'), ('cls', '分类对')] + _PJH + [('err', '红字')],
         CAPS['zj'])

# ---------------------------------------------------------------- 费用登记
FY_T = T(FY, [('date', '日期')] + _co(None) + [('unit', '往来单位（欠谁）'), ('cat', '收支类别')] + _PJC + [('amt', '金额'),
                                                ('bmon', '归属月份'), ('n', '摊销月数'), ('no', '单号'), ('memo', '摘要'), ('tip', '这一行的问题')],
         [('du', '日期(用)'), ('mi', '月序'), ('ui', '单位序'), ('ci', '类别序'), ('ct', '类型码'), ('bm', '起始月序'), ('nu', '月数(用)'),
          ('em', '结束月序'), ('amtu', '金额(用)'), ('monthly', '每月'), ('bci', '公司序'), ('ok', '有效')] + _PJH + [('err', '红字')],
         CAPS['fy'])

# ---------------------------------------------------------------- 往来调整
TZ_T = T(TZ, [('date', '日期')] + _co(None) + [('unit', '往来单位'), ('type', '类型'), ('amt', '金额'), ('no', '单号'), ('memo', '摘要'),
                                                ('tip', '这一行的问题')],
         [('du', '日期(用)'), ('mi', '月序'), ('ui', '单位序'), ('tc', '类型码'), ('amtu', '金额(用)'), ('bci', '公司序'), ('ok', '有效'), ('err', '红字')],
         CAPS['tz'])

# ---------------------------------------------------------------- 发票登记
FP_T = T(FP, [('date', '开票日期'), ('dir', '方向')] + _co(None)
         + [('unit', '往来单位'), ('no', '发票号码'), ('kind', '票种'), ('amt', '金额'), ('tax', '税额'), ('tot', '价税合计'),
            ('ref', '关联单号'), ('note', '备注'), ('tip', '这一行的问题')],
         [('du', '日期(用)'), ('mi', '月序'), ('di', '方向码'), ('ui', '单位序'), ('totu', '价税合计(用)'), ('bci', '公司序'),
          ('nk', '号码键'), ('ok', '有效'), ('err', '红字')],
         CAPS['fp'])
FP_DIRS = ('开出', '收到')
FP_KINDS = ('数电专票', '数电普票', '纸质专票', '纸质普票', '其他')

# ---------------------------------------------------------------- 固定资产
ZC_T = T(ZC, [('code', '编号'), ('name', '名称'), ('cat', '类别')] + _co(None)
         + [('date', '购置日期'), ('cost', '原值'), ('rate', '残值率'), ('months', '折旧月数'), ('acc0', '开账前已提'), ('use', '用途'),
            ('unit', '供应商（欠谁）'), ('ddate', '处置日期'), ('dprice', '处置价款'), ('note', '备注'), ('tip', '这一行的问题')],
         [('first', '首个'), ('ok', '有效'), ('du', '购置日(用)'), ('bm', '购置月序'), ('costu', '原值(用)'), ('rateu', '残值率(用)'),
          ('mu', '月数(用)'), ('a0', '开账前已提(用)'), ('sm', '起提月序'), ('rem', '还要提几个月'), ('monthly', '月折旧'), ('em', '最后月序'),
          ('dm', '处置月序'), ('dpu', '处置价款(用)'), ('use_i', '用途码'), ('ui', '单位序'), ('bci', '公司序'), ('ddu', '处置日(用)'),
          ('err', '红字')],
         CAPS['zc'])

# ---------------------------------------------------------------- 期初余额
QC_T = T(QC, [('item', '项目'), ('unit', '往来单位'), ('amt', '金额'), ('note', '备注'), ('tip', '这一行的问题')],
         [('it', '项目码'), ('ui', '单位序'), ('amtu', '金额(用)'), ('ok', '有效'), ('err', '红字')],
         CAPS['qc'])

# ---------------------------------------------------------------- inventory
if HAS_INV:
    LOCS = list(CFG['locations'])
    NLOC = len(LOCS)
    SP_T = T(SP, [('code', '编码'), ('name', '名称'), ('spec', '规格'), ('unit', '单位'), ('cat', '类别')]
             + ([('kind', '类型'), ('coef', '分配系数')] if HAS_PROD else [])
             + ([('kgu', '每单位公斤'), ('ytype', '出成率口径'), ('ystd', '标准出成率')] if YIELD else [])
             + [(f'q0_{i}', f'期初数量（{l_}）') for i, l_ in enumerate(LOCS, 1)]
             + [('v0', '期初金额'), ('buy', '参考进价'), ('sell', '参考售价'), ('safe', '安全库存'), ('stop', '停用'), ('note', '备注'),
                ('tip', '这一行的问题')],
             [('cfirst', '编码首个'), ('nfirst', '名称首个'), ('ok', '有效'), ('ck', '编码键'), ('nk', '名称键'), ('q0', '期初数量'),
              ('v0u', '期初金额(用)'), ('cls', '大类'), ('kc', '类型码'), ('cfu', '系数(用)')]
             + ([('kgv', '公斤(用)'), ('ytc', '口径码'), ('stdv', '标准(用)')] if YIELD else []) + [('err', '红字')],
             CAPS['sp'])
    _goods = [('item', '商品（编码或名称）'), ('iname', '商品名称'), ('ispec', '规格'), ('iunit', '单位'), ('qty', '数量'), ('price', '单价'),
              ('amt', '金额')]
    _cgoods = list(_goods)
    if WEIGH:
        _cgoods[4:5] = [('gw', '毛重'), ('kw', '扣重（皮、杂）'), ('qty', '净重（数量）')]
    CG_T = T(CG, [('date', '日期')] + _co(None) + [('unit', '供应商'), ('no', '单号')] + _cgoods
             + [('loc', '入库位置')] + [(k, '用在哪个项目（直接算项目成本，不进仓库）') for k, _ in _PJC] + [('inv', '是否收票'), ('note', '备注'),
                                                                                       ('tip', '这一行的问题')],
             [('du', '日期(用)'), ('mi', '月序'), ('ui', '单位序'), ('ii', '商品序'), ('qu', '数量(用)'), ('amtu', '金额(用)'),
              ('li', '位置序'), ('invu', '收票(用)'), ('bci', '公司序'), ('ok', '有效')] + _PJH + [('err', '红字')],
             CAPS['cg'])
    XS_T = T(XS, [('date', '日期')] + _co(None) + [('ch', '收入项目'), ('unit', '客户'), ('no', '单号')] + _goods
             + [('loc', '出库位置'), ('inv', '是否开票'), ('sales', '业务员'), ('note', '备注'), ('tip', '这一行的问题')],
             [('du', '日期(用)'), ('mi', '月序'), ('ui', '客户序'), ('chi', '收入项目序'), ('ii', '商品序'), ('qu', '数量(用)'),
              ('amtu', '金额(用)'), ('li', '位置序'), ('invu', '开票(用)'), ('bci', '公司序'), ('ok', '有效')]
             + ([('qk', '报价键')] if QUOTE else []) + [('err', '红字')],
             CAPS['xs'])
    if QUOTE:
        BJ_T = T(BJ, [('date', '起用日期'), ('item', '商品（编码或名称）'), ('iname', '商品名称'), ('iunit', '单位'), ('price', '报价'),
                      ('note', '备注'), ('tip', '这一行的问题')],
                 [('du', '日期(用)'), ('ii', '商品序'), ('key', '查价键'), ('pu', '报价(用)'), ('ok', '有效'), ('err', '红字')],
                 CAPS['bj'])
    KT_T = T(KT, [('date', '日期')] + _co(None) + [('type', '类型'), ('item', '商品（编码或名称）'), ('iname', '商品名称'), ('qty', '数量'),
                  ('lf', '从位置'), ('lt', '到位置'), ('amt', '金额')] + [(k, '领到哪个项目') for k, _ in _PJC]
             + [('memo', '原因'), ('tip', '这一行的问题')],
             [('du', '日期(用)'), ('mi', '月序'), ('tc', '类型码'), ('ii', '商品序'), ('qu', '数量(用)'), ('lfi', '从位置序'),
              ('lti', '到位置序'), ('amtu', '金额(用)'), ('hv', '有金额'), ('bci', '公司序'), ('ok', '有效')] + _PJH + [('err', '红字')],
             CAPS['kt'])

if HAS_PROD:
    SC_T = T(SC, [('date', '日期')] + _co(None) + [('type', '类型'), ('item', '商品（编码或名称）'), ('iname', '商品名称'), ('iunit', '单位'),
                  ('qty', '数量'), ('loc', '位置'), ('coef', '分配系数'), ('batch', '批次／工单'), ('memo', '备注'), ('tip', '这一行的问题')],
             [('du', '日期(用)'), ('mi', '月序'), ('tc', '类型码'), ('ii', '商品序'), ('kc', '商品类型'), ('qu', '数量(用)'), ('li', '位置序'),
              ('cf', '系数(用)'), ('bci', '公司序'), ('ok', '有效'), ('err', '红字')],
             CAPS['sc'])

if HAS_PROJ:
    PJ_T = T(PJ, [('code', '项目编号'), ('name', '项目名称'), ('unit', '客户'), ('ch', '收入项目')] + _co(None)
             + [('sdate', '签订日期'), ('amt', '合同金额'), ('chg', '增减项（加减的金额）'), ('ddate', '交付日期（完工确认收入）'), ('c0', '开账前已发生成本'),
                ('r0', '开账前已收款'), ('sales', '业务员'), ('note', '备注'), ('tip', '这一行的问题')],
             [('cfirst', '编号首个'), ('nfirst', '名称首个'), ('ck', '编号键'), ('nk', '名称键'), ('ok', '有效'), ('ui', '客户序'),
              ('chi', '收入项目序'), ('ddu', '交付日(用)'), ('dm', '交付月序'), ('rev', '收入'), ('c0u', '开账前成本(用)'), ('r0u', '开账前已收(用)'),
              ('bci', '公司序'), ('err', '红字')],
             CAPS['pj'])

if HAS_SVC:
    SV_T = T(SV, [('date', '日期')] + _co(None) + [('ch', '收入项目'), ('unit', '客户'), ('sales', '业务员'), ('no', '单号'), ('content', '内容'),
                  ('qty', CFG.get('svc_qty', '数量')), ('price', '单价'), ('amt', '金额'), ('inv', '是否开票'), ('note', '备注'),
                  ('tip', '这一行的问题')],
             [('du', '日期(用)'), ('mi', '月序'), ('ui', '客户序'), ('chi', '收入项目序'), ('qu', '数量(用)'), ('amtu', '金额(用)'),
              ('invu', '开票(用)'), ('bci', '公司序'), ('ok', '有效'), ('err', '红字')],
             CAPS['sv'])

if HAS_STORE:
    ST_T = T(ST, [('date', '日期'), ('unit', '客户'), ('goods', '货物名称'), ('spec', '规格'), ('type', '类型'), ('pieces', '件数'),
                  ('qty', '重量（吨）'), ('sloc', '库房'), ('plate', '车牌'), ('memo', '备注'), ('tip', '这一行的问题')],
             [('du', '日期(用)'), ('mi', '月序'), ('tc', '类型码'), ('ui', '客户序'), ('li', '库房序'), ('qu', '重量(用)'), ('sq', '在库变化'),
              ('qin', '入库'), ('qout', '出库'), ('qmv', '装卸量'), ('tday', '吨天'), ('ok', '有效'), ('err', '红字')],
             CAPS['st'])

ENTRY_SHEETS = [GD, JC, DW] + ([SP] if HAS_INV else []) + ([BJ] if QUOTE else []) + ([PJ] if HAS_PROJ else []) + ([ST] if HAS_STORE else []) + [ZJ] \
    + ([SV] if HAS_SVC else []) \
    + ([XS, CG, KT] if HAS_INV else []) + ([SC] if HAS_PROD else []) + [FY, TZ, FP] \
    + ([ZC] if HAS_FA else []) + [QC, MSG]
