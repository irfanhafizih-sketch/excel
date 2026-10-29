"""A048 (建筑工程：施工、挂靠项目、材料／家具销售) — sheet names, capacities and column letters of the entry book.
Every column list is (key, header); the letters are worked out in order."""

ENTRY_FILE = 'A048-1_录入本.xlsx'
REPORT_FILE = 'A048-2_报表本.xlsx'
CO = 'A048'

SM = '使用说明'
HT = '合同台账'
ZJ = '资金流水'
GX = '购销业务明细'
XX = '销项发票明细'
JX = '进项发票明细'
CZ = '产值确认'
SP = '索赔扣款明细'
QC = '期初余额'
JC = '基础资料'
MSG = '提示文字'
ENTRY_SHEETS = [SM, HT, ZJ, GX, XX, JX, CZ, SP, QC, JC, MSG]

R0 = 4                   # first data row of the list sheets (header on row 3)
HT1 = R0 + 300 - 1
ZJ1 = R0 + 3000 - 1
GX1 = R0 + 1000 - 1
XX1 = R0 + 1000 - 1
JX1 = R0 + 1000 - 1
CZ1 = R0 + 1000 - 1
SP1 = R0 + 300 - 1
QC1 = R0 + 300 - 1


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


# ---- 合同台账：一个项目一行（项目只在这里建，别的表都选它）
HT_COLS = [('seq', '序号'), ('name', '项目名称'), ('cus', '客户/业主'), ('subj', '合同主体'), ('owner', '所属公司/挂靠单位'),
           ('btype', '业务类型'), ('nature', '项目性质'), ('ptype', '项目类型'), ('status', '项目状态'), ('sign', '合同签订日期'),
           ('syear', '项目结算年份'), ('amt', '合同含税金额'), ('final', '结算价/最终价'), ('rate', '税率'), ('net', '不含税合同额'),
           ('rmode', '收入确认方式'), ('mfee', '管理费比例'), ('wr', '保修款比例'), ('wm', '保修期(月)'), ('acc', '验收/结算日期'),
           ('wdue', '保修款到期日'), ('c1', '合同'), ('c2', '结算书'), ('c3', '挂靠合同'), ('mgr', '负责人'), ('note', '备注'),
           ('on', '启用状态'), ('tip', '问题提示'),
           ('one', '第一个'), ('k', '下拉序'), ('err', '错')]
HTc = cols_of(HT_COLS)
HT_INPUT = ['name', 'cus', 'subj', 'owner', 'btype', 'nature', 'ptype', 'status', 'sign', 'syear', 'amt', 'final', 'rate', 'rmode',
            'mfee', 'wr', 'wm', 'acc', 'c1', 'c2', 'c3', 'mgr', 'note', 'on']
HT_CALC = ['subj', 'btype', 'nature', 'ptype', 'status', 'syear', 'rate', 'rmode', 'on']
HT_HIDDEN = ['one', 'k', 'err']

# ---- 资金流水：所有银行、现金收付（先记钱，后面的分类大多自动带）
ZJ_COLS = [('seq', '序号'), ('date', '日期'), ('vno', '凭证号'), ('acct', '资金账户'), ('unit', '收/付款单位'), ('memo', '摘要'),
           ('inc', '收入金额(借方)'), ('out', '支出金额(贷方)'), ('bal', '余额'), ('proj', '项目名称'), ('l3', '费用三级'),
           ('cat', '成本分类'), ('dept', '部门'), ('biz', '业务性质'), ('dir', '收支方向'), ('cost', '是否计入成本'),
           ('link', '应收应付关联'), ('inv', '发票情况'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '用'), ('date_u', '日期值'), ('acct_i', '账户序'), ('unit_i', '单位序'), ('proj_i', '项目序'), ('co', '公司层面'),
           ('l3_i', '三级序'), ('cat_i', '成本分类序'), ('biz_i', '业务性质序'), ('isin', '收入行'), ('net', '净额'),
           ('rep', '报表明细'), ('cin', '进收入行'), ('cout', '进支出行'), ('err', '错')]
ZJc = cols_of(ZJ_COLS)
ZJ_INPUT = ['date', 'vno', 'acct', 'unit', 'memo', 'inc', 'out', 'proj', 'l3', 'cat', 'dept', 'biz', 'cost', 'link', 'inv', 'note']
ZJ_CALC = ['acct', 'proj', 'l3', 'cat', 'dept', 'biz', 'cost', 'link', 'inv']
ZJ_HIDDEN = ['ok', 'date_u', 'acct_i', 'unit_i', 'proj_i', 'co', 'l3_i', 'cat_i', 'biz_i', 'isin', 'net', 'rep', 'cin', 'cout', 'err']

# ---- 购销业务明细：采购、分包、销售、入库、领用（交付／去向、成本分类、费用三级、税率按业务类型自动带）
GX_COLS = [('seq', '序号'), ('date', '日期'), ('btype', '业务类型'), ('proj', '项目名称'), ('unit', '客户/供应商'),
           ('goods', '货品/服务名称'), ('spec', '规格型号'), ('uom', '单位'), ('qty', '数量'), ('price', '含税单价'),
           ('amt', '含税金额'), ('rate', '税率'), ('net', '不含税金额'), ('tax', '税额'), ('dest', '交付/去向'),
           ('invno', '关联发票号'), ('cat', '成本分类'), ('l3', '费用三级'), ('cost', '是否计入成本'), ('note', '备注'),
           ('tip', '问题提示'),
           ('ok', '用'), ('date_u', '日期值'), ('bt_i', '业务类型序'), ('proj_i', '项目序'), ('unit_i', '单位序'),
           ('rev', '收入类别'), ('ap', '形成应付'), ('rep', '报表明细'), ('err', '错')]
GXc = cols_of(GX_COLS)
GX_INPUT = ['date', 'btype', 'proj', 'unit', 'goods', 'spec', 'uom', 'qty', 'price', 'amt', 'rate', 'dest', 'invno', 'cat', 'l3', 'note']
GX_CALC = ['btype', 'amt', 'rate', 'dest', 'cat', 'l3']
GX_HIDDEN = ['ok', 'date_u', 'bt_i', 'proj_i', 'unit_i', 'rev', 'ap', 'rep', 'err']

# ---- 销项发票明细、进项发票明细：电子税务局导出的整张表从 A4 开始贴（A..AD），右边是项目名称和自动认出来的栏
FP_LAST = 'AD'           # paste area A..AD (30 columns)
FP_START = 32            # AF
XX_COLS = [('proj', '项目名称'), ('other', '购买方名称'), ('date_u', '开票日期'), ('kind_u', '发票类型'), ('amt_u', '不含税金额'),
           ('tax_u', '税额'), ('total', '价税合计'), ('use', '计入'), ('tip', '问题提示')]
JX_COLS = [('proj', '项目名称'), ('ded', '是否认证抵扣'), ('pick', '对应供应商（手选；空＝自动）'), ('party', '对应供应商'),
           ('other', '销售方名称'), ('date_u', '开票日期'), ('kind_u', '发票类型'), ('amt_u', '不含税金额'), ('tax_u', '税额'),
           ('total', '价税合计'), ('use', '计入'), ('tip', '问题提示')]
FP_HELP = [('is_hdr', '是表头'), ('p_date', '位·开票日期'), ('p_no', '位·数电发票号码'), ('p_code', '位·发票代码'),
           ('p_no2', '位·发票号码'), ('p_buy', '位·购方名称'), ('p_sell', '位·销方名称'), ('p_amt', '位·金额'), ('p_tax', '位·税额'),
           ('p_total', '位·价税合计'), ('p_status', '位·发票状态'), ('p_kind', '位·发票票种'), ('p_goods', '位·货物名称'),
           ('no', '发票号码(用)'), ('ours', '我方名称'), ('amt', '金额'), ('tax', '税额'), ('status', '发票状态'), ('kind', '票种'),
           ('goods', '货物名称'), ('fmt', '格式'), ('data', '是数据'), ('key', '查重键'), ('unit_i', '单位序'), ('proj_i', '项目序'),
           ('err', '错')]
XXc = cols_of(XX_COLS + FP_HELP, start=FP_START)
JXc = cols_of(JX_COLS + FP_HELP, start=FP_START)
FP_HIDDEN = [k for k, _ in FP_HELP]
# 电子税务局「全量发票查询」导出（发票基础信息）的栏位顺序：贴的时候没带表头就按这个
FP_HEADER = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '金额',
             '税额', '价税合计', '发票来源', '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']
FP_DEFAULT = {'date': 9, 'no': 4, 'code': 2, 'no2': 3, 'buy': 8, 'sell': 6, 'amt': 10, 'tax': 11, 'total': 12, 'status': 15, 'kind': 14,
              'goods': 0}
FP_NAMES = {'date': ['开票日期'], 'no': ['数电发票号码', '数电票号码', '全电发票号码'], 'code': ['发票代码'], 'no2': ['发票号码'],
            'buy': ['购方名称', '购买方名称', '购货方名称', '受票方名称'], 'sell': ['销方名称', '销售方名称', '销货方名称', '开票方名称'],
            'amt': ['金额', '合计金额', '不含税金额'], 'tax': ['税额', '合计税额'], 'total': ['价税合计', '价税合计（元）', '价税合计(元)'],
            'status': ['发票状态'], 'kind': ['发票票种', '票种', '发票类型'],
            'goods': ['货物或应税劳务名称', '货物或应税劳务、服务名称', '项目名称', '商品名称']}

# ---- 产值确认：施工项目每月确认一次收入
CZ_COLS = [('seq', '序号'), ('date', '确认日期'), ('proj', '项目名称'), ('cprice', '合同含税价'), ('fprice', '结算价'),
           ('amt', '本期完成产值(含税)'), ('rate', '税率'), ('net', '本期不含税产值'), ('tax', '本期销项税额'), ('rmode', '收入确认方式'),
           ('prog', '履约进度'), ('cum', '累计确认产值'), ('left', '未确认剩余合同额'), ('basis', '确认依据'), ('who', '经办人'),
           ('note', '备注'), ('tip', '问题提示'),
           ('ok', '用'), ('date_u', '日期值'), ('proj_i', '项目序'), ('err', '错')]
CZc = cols_of(CZ_COLS)
CZ_INPUT = ['date', 'proj', 'amt', 'prog', 'basis', 'who', 'note']
CZ_CALC = ['prog']
CZ_HIDDEN = ['ok', 'date_u', 'proj_i', 'err']

# ---- 索赔扣款明细：甲方（业主）扣的款、罚款（项目一览表的甲方扣款、应收账款的业主罚款、挂靠项目的罚款）
SP_COLS = [('seq', '序号'), ('date', '日期'), ('proj', '项目名称'), ('no', '索赔/扣款单号'), ('type', '类别'), ('amt', '金额'),
           ('state', '状态'), ('party', '对方单位'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '用'), ('date_u', '日期值'), ('proj_i', '项目序'), ('err', '错')]
SPc = cols_of(SP_COLS)
SP_INPUT = ['date', 'proj', 'no', 'type', 'amt', 'state', 'party', 'note']
SP_CALC = ['party']
SP_HIDDEN = ['ok', 'date_u', 'proj_i', 'err']

# ---- 期初余额
QC_COLS = [('seq', '序号'), ('type', '余额类别'), ('obj', '对象名称/账户'), ('proj', '项目名称'), ('item', '存货/明细名称'),
           ('qty', '数量'), ('amt', '金额'), ('cut', '期初截止日期'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '用'), ('cut_u', '截止日值'), ('unit_i', '单位序'), ('err', '错')]
QCc = cols_of(QC_COLS)
QC_INPUT = ['type', 'obj', 'proj', 'item', 'qty', 'amt', 'cut', 'note']
QC_CALC = ['cut']
QC_HIDDEN = ['ok', 'cut_u', 'unit_i', 'err']

# ---- 基础资料：设置（A:B）、资金账户、往来单位、成本分类、业务性质、费用三级、业务类型、各种清单；最右边隐藏的下拉清单
J0 = 5                   # first data row of every block (header on row 4, block title on row 3)
SET = dict(name=5, open=6, acct=7, dept=8, subj=9, ht_bt=10, gx_bt=11, nature=12, status=13, inc_biz=14,
           add=15, stamp=16, water=17, cit=18)
SET_LABELS = {'name': '公司名称（报表抬头、编制单位）', 'open': '开账日期（资金流水的余额从这一天算起）',
              'acct': '资金流水默认的资金账户', 'dept': '资金流水默认的部门（往来单位填了部门的按单位）',
              'subj': '合同台账默认的合同主体', 'ht_bt': '合同台账默认的业务类型', 'gx_bt': '购销业务明细默认的业务类型',
              'nature': '合同台账默认的项目性质', 'status': '合同台账默认的项目状态', 'inc_biz': '收入默认的业务性质',
              'add': '附加税综合税率（城建＋教育＋地方教育）', 'stamp': '印花税率', 'water': '水利建设基金率',
              'cit': '企业所得税实际税率'}
_next = [4]                                   # A:B 设置, C gap


def _block(keys):
    """allocate consecutive columns for a block (then one gap column)"""
    letters = _letters(len(keys), _next[0])
    _next[0] += len(keys) + 1
    return dict(zip(keys, letters))


ACC0, ACC1 = J0, J0 + 11                       # 资金账户 12 (本月账号汇总 12 栏)
ACCc = _block(['name', 'note', 'open', 'bal', 'tip'])
DW0, DW1 = J0, J0 + 299                        # 往来单位 300
DW_VIS = ['name', 'type', 'inv', 'proj', 'cat', 'l3', 'dept', 'note', 'tip']
DW_HID = ['one', 'ap', 'only', 'pdef', 'kc', 'lc', 'ke', 'le', 'kn', 'ln', 'ka', 'la', 'err']
DWc = _block(DW_VIS + DW_HID)
DW_TYPES = ['客户', '供应商', '员工', '其他']
CC0, CC1 = J0, J0 + 29                         # 成本分类 30
CCc = _block(['name', 'biz', 'note', 'tip'])
BZ0, BZ1 = J0, J0 + 39                         # 业务性质 40
BZc = _block(['name', 'dir', 'link', 'cost', 'inv', 'note', 'tip'])
BZ_DIRS = ['收入', '支出', '收支']
L30, L31 = J0, J0 + 149                        # 费用三级 150
L3c = _block(['name', 'proj', 'co', 'rep', 'biz', 'note', 'tip'])
BT0, BT1 = J0, J0 + 19                         # 业务类型 20
BTc = _block(['name', 'use', 'rate', 'rmode', 'ptype', 'dest', 'cat', 'l3', 'rev', 'note', 'tip'])
BT_USES = ['合同', '购销', '合同+购销']
LS0, LS1 = J0, J0 + 49                         # 各种清单 50
LIST_NAMES = ['部门', '其他核算项目', '项目状态', '项目性质', '项目类型', '合同主体', '税率', '收入确认方式', '发票情况', '启用状态',
              '是否', '应收应付关联', '交付/去向', '余额类别', '索赔扣款类别', '索赔状态', '报表明细']
LISTc = dict(zip(LIST_NAMES, _letters(len(LIST_NAMES), _next[0])))
_next[0] += len(LIST_NAMES)
JC_LAST = _letters(1, _next[0] - 1)[0]
_next[0] += 1
# hidden helpers (right of the visible blocks): 项目下拉（合同台账启用的＋其他核算项目）、合同／购销的业务类型下拉、开账日
HP0, HP1 = J0, J0 + 349
JHc = dict(zip(['proj', 'bt_ht_k', 'bt_ht', 'bt_gx_k', 'bt_gx', 'misc'], _letters(6, _next[0])))
# CG5 开账日, CG6 最后日 (values used by formulas)
