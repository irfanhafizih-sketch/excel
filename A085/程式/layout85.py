"""A085 (家装、全屋定制：签合同、分期收款，项目经理带班施工，材料商按项目供货、按月结算) — sheet names, capacities and column
letters of the entry book. Every column list is (key, header); the letters are worked out in order."""

ENTRY_FILE = 'A085-1_录入本.xlsx'
REPORT_FILE = 'A085-2_报表本.xlsx'
CO = 'A085'

JC = '基础资料'
DW = '往来单位'
XM = '项目台账'
ZX = '增减项'
CG = '材料采购'
GF = '项目工费'
KK = '供应商扣款'
ZJ = '资金台帐'
YG = '员工'
GZ = '工资表'
TC = '提成登记'
JK = '短期借款'
XP = '销项发票'
JP = '进项发票'
MSG = '提示文字'
ENTRY_SHEETS = [JC, DW, XM, ZX, CG, GF, KK, ZJ, YG, GZ, TC, JK, XP, JP, MSG]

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


# ---- 基础资料：设置（A/B）、资金账户、收支类别、部门、材料类别、工费项目、扣款类型；隐藏的 AH.. 放开账日和各种码
SET = dict(name=5, open=6, cap0=7, wage0=8, wh0=9, contact=10, phone=11, bank=12, stmt_note=13, overdue=14, xrate=15, jrate=16,
           warn=17)
SET_LABELS = {'name': '公司名称（报表、结算单抬头）', 'open': '开账日期（从这一天开始用这套帐）',
              'cap0': '期初实收资本（开账时股东已经投进来的）', 'wage0': '期初应付职工薪酬（开账时还欠员工的工资、提成）',
              'wh0': '期初代扣代缴（开账时还没交的社保、公积金、个税）', 'contact': '联系人（结算单上印）', 'phone': '联系电话（结算单上印）',
              'bank': '收款账户（结算单上印：户名、开户行、账号）', 'stmt_note': '完工结算单下面的说明',
              'overdue': '完工以后几天还没收清算逾期（首页提醒）', 'xrate': '销项发票默认税率', 'jrate': '进项发票默认税率',
              'warn': '借款到期前几天开始提醒'}
SET_DEFAULTS = {'stmt_note': '以上结算明细经双方核对无误。', 'overdue': 30, 'xrate': 0.09, 'jrate': 0.13, 'warn': 30}
HELPc = 'AH'             # AH5 开账日（隐藏）
ACC0, ACC1 = 5, 24       # 资金账户 rows 5..24
ACCc = dict(name='D', type='E', open='F', no='G', note='H', bal='I', tip='J')
ACC_TYPES = ['公户', '私户', '现金', '微信', '支付宝', 'POS', '备用金', '其他']
# 私户＝老板个人卡替公司收付（正数算货币资金，负数＝老板垫的钱，算其他应付）；备用金＝员工手上的公司钱（正数＝其他应收）
LB0, LB1 = 5, 84         # 收支类别 rows 5..84
LBc = dict(name='L', type='M', pl='N', note='O', tip='P')
LBh = dict(kind='AI', pl_i='AJ', pl_t='AK')      # hidden: 类型码, 利润表项目码（用）, 利润表项目码（填）
LB_TYPES = ['客户款', '材料款', '工费', '质保金', '项目费用', '费用', '收入', '发工资', '缴社保个税', '借款本金', '借款利息', '股东',
            '往来', '内部转账']
KIND = {t: i + 1 for i, t in enumerate(LB_TYPES)}        # 0 = 待查
PL_ITEMS = ['销售费用', '管理费用', '财务费用', '税金及附加', '营业外支出', '所得税', '其他业务收入', '营业外收入']
PL = {t: i + 1 for i, t in enumerate(PL_ITEMS)}
PL_OF_KIND = {'费用': ['销售费用', '管理费用', '财务费用', '税金及附加', '营业外支出', '所得税'],
              '收入': ['其他业务收入', '营业外收入', '财务费用']}
PL_DEFAULT = {'费用': '管理费用', '收入': '其他业务收入'}
BM0, BM1 = 5, 24         # 部门 rows 5..24
BMc = dict(name='R', line='S', tip='T')
BMh = dict(line_i='AL')
WAGE_LINES = ['销售费用', '管理费用', '营业成本']           # 工资、没有项目的提成计入哪一行
CL0_, CL1_ = 5, 44       # 材料类别 rows 5..44
CLc = dict(name='V', note='W')
GX0, GX1 = 5, 44         # 工费项目 rows 5..44
GXc = dict(name='Y', note='Z')
RET_ITEM = '质保金扣留'    # 工费项目：这一行是扣下来的质保金（不算成本，欠他的钱转成质保金）
KX0, KX1 = 5, 24         # 扣款类型 rows 5..24
KXc = dict(name='AB', how='AC', note='AD', tip='AE')
KXh = dict(how_i='AM')
KK_HOW = ['冲减成本', '其他收入', '质保金']

# ---- 往来单位（材料商、项目经理／施工方、关联公司、股东、出借方、个人；客户在【项目台账】）
DW1 = 303                # rows 4..303
DW_COLS = [('name', '名称（各表都选这个）'), ('type', '类型'), ('cat', '材料类别（材料商的默认类别）'), ('contact', '联系人'),
           ('phone', '电话'), ('bank', '开户行及账号（付款用）'), ('rate', '下浮率（材料采购默认）'), ('inv', '需要发票（材料采购默认：是／否）'),
           ('ap0', '期初应付（开账时欠他的）'), ('pre0', '期初预付（开账时我们多付的）'), ('ret0', '期初质保金（开账时扣着他的）'),
           ('o0', '期初其他往来（正＝他欠我们，负＝我们欠他）'), ('note', '备注'),
           ('ap', '应付余额（记到最后；正＝我们欠他，负＝预付）'), ('ret', '质保金余额（扣着他的）'), ('o', '其他往来余额（正＝他欠我们）'),
           ('tip', '提示'),
           ('type_i', '类型码'), ('apo', '期初应付净额'), ('ks', '累计·材料商'), ('sl', '材料商清单'), ('kp', '累计·项目经理'),
           ('pl', '项目经理清单'), ('ka', '累计·名称'), ('al', '名称清单'), ('one', '第一个')]
DWc = cols_of(DW_COLS)
DW_INPUT = ['name', 'type', 'cat', 'contact', 'phone', 'bank', 'rate', 'inv', 'ap0', 'pre0', 'ret0', 'o0', 'note']
DW_HIDDEN = ['type_i', 'apo', 'ks', 'sl', 'kp', 'pl', 'ka', 'al', 'one']
DW_TYPES = ['材料商', '项目经理', '关联公司', '股东', '出借方', '个人', '其他']
DWT = {t: i + 1 for i, t in enumerate(DW_TYPES)}

# ---- 项目台账（一个客户一个工地一行＝一份合同；完工结算那天确认收入和成本）
XM1 = 503                # rows 4..503
XM_COLS = [('no', '合同编号'), ('sign', '签单日期'), ('cus', '客户姓名'), ('estate', '小区（工程地址）'), ('unit', '楼栋房号'),
           ('name', '项目（＝小区＋楼栋，各表选这个；可以改）'), ('tel', '联系电话'), ('mode', '装修方式'), ('designer', '设计师'),
           ('manager', '客户经理'), ('pm', '项目经理'), ('price', '合同造价（客户要付的签约金额）'), ('custom', '其中定制（柜子）'),
           ('d_cash', '现金优惠'), ('d_gift', '赠品优惠'), ('d_extra', '额外优惠'), ('d_note', '优惠说明'), ('dfee', '设计费（另收的）'),
           ('area', '设计面积（m²）'), ('std', '标准产值'), ('days', '合同工期（天）'), ('start', '开工日期'), ('done', '完工日期'),
           ('settle', '结算日期（空＝完工日期；这天确认收入、成本）'), ('inv', '需要发票（是／否）'), ('rec0', '开账前已收'),
           ('cost0', '开账前已发生的成本（开账时还没完工的）'), ('note', '备注'),
           ('chg', '增减项'), ('total', '应收总额（合同＋设计费＋增减项）'), ('recv', '已收'), ('unpaid', '未收（负数＝多收）'),
           ('prog', '收款进度'), ('cost', '成本合计（到现在）'), ('gp', '毛利（到现在）'), ('status', '状态'), ('tip', '提示'),
           ('sd', '确认日'), ('st_i', '状态码'), ('base', '合同＋设计费'), ('kx', '累计·项目'), ('xl', '项目清单'), ('err', '错'),
           ('one', '第一个')]
XMc = cols_of(XM_COLS)
XM_INPUT = ['no', 'sign', 'cus', 'estate', 'unit', 'name', 'tel', 'mode', 'designer', 'manager', 'pm', 'price', 'custom', 'd_cash', 'd_gift',
            'd_extra', 'd_note', 'dfee', 'area', 'std', 'days', 'start', 'done', 'settle', 'inv', 'rec0', 'cost0', 'note']
XM_CALC = ['name']
XM_HIDDEN = ['sd', 'st_i', 'base', 'kx', 'xl', 'err', 'one']
MODES = ['整装', '全包', '半包', '半包+主材', '局装', '全屋定制', '软装', '其他']
STATUS = ['签单未开工', '施工中', '已完工']

# ---- 增减项
ZX1 = 1003
ZX_COLS = [('date', '日期'), ('proj', '项目'), ('amt', '金额（增项正数，减项负数）'), ('item', '内容'), ('note', '备注'),
           ('cus', '客户'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('proj_i', '项目序'), ('amt_u', '金额(用)'), ('rd', '入账日'), ('err', '错')]
ZXc = cols_of(ZX_COLS)
ZX_INPUT = ['date', 'proj', 'amt', 'item', 'note']
ZX_HIDDEN = ['ok', 'date_u', 'proj_i', 'amt_u', 'rd', 'err']

# ---- 材料采购（材料商按项目供的货，退货填负数）
CG1 = 5003
CG_COLS = [('date', '日期'), ('sup', '材料商'), ('proj', '项目（空＝公共，不算哪个工地）'), ('cat', '材料类别（空＝材料商的类别）'),
           ('item', '品名／内容'), ('amt', '采购金额（退货填负数）'), ('rebate', '返点'), ('rate', '下浮率（空＝材料商的）'),
           ('down', '下浮金额（＝采购金额×下浮率）'), ('net', '净额（＝采购金额－返点－下浮）'), ('inv', '需要发票（空＝材料商的）'),
           ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('sup_i', '单位序'), ('proj_i', '项目序'), ('cat_i', '类别序'), ('net_u', '净额(用)'),
           ('inv_u', '要票'), ('rd', '入账日'), ('err', '错')]
CGc = cols_of(CG_COLS)
CG_INPUT = ['date', 'sup', 'proj', 'cat', 'item', 'amt', 'rebate', 'rate', 'down', 'inv', 'note']
CG_CALC = ['cat', 'rate', 'down', 'inv']
CG_HIDDEN = ['ok', 'date_u', 'sup_i', 'proj_i', 'cat_i', 'net_u', 'inv_u', 'rd', 'err']

# ---- 项目工费（项目经理、施工方的人工：水电、木工、瓦工、油工……；扣下的质保金另起一行）
GF1 = 3003
GF_COLS = [('date', '日期'), ('pm', '项目经理／施工方'), ('proj', '项目（空＝公共）'), ('item', '工费项目'),
           ('calc', '计算说明（例如 6844.1×30%）'), ('amt', '金额（扣款填负数）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('unit_i', '单位序'), ('proj_i', '项目序'), ('item_i', '项目码'), ('ret', '质保金行'),
           ('cost_u', '成本'), ('pay_u', '应付'), ('ret_u', '质保金'), ('rd', '入账日'), ('err', '错')]
GFc = cols_of(GF_COLS)
GF_INPUT = ['date', 'pm', 'proj', 'item', 'calc', 'amt', 'note']
GF_HIDDEN = ['ok', 'date_u', 'unit_i', 'proj_i', 'item_i', 'ret', 'cost_u', 'pay_u', 'ret_u', 'rd', 'err']

# ---- 供应商扣款（返点、下浮、水电费、进场费、刷卡手续费、质保金……：少付给他的钱）
KK1 = 1003
KK_COLS = [('date', '日期'), ('unit', '材料商／项目经理'), ('proj', '项目（可以空）'), ('type', '扣款类型'),
           ('amt', '金额（正数＝少付他）'), ('note', '说明'), ('how', '怎么记'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('unit_i', '单位序'), ('proj_i', '项目序'), ('type_i', '类型序'), ('how_i', '记法码'),
           ('amt_u', '金额(用)'), ('cost_u', '冲减成本'), ('inc_u', '其他收入'), ('ret_u', '质保金'), ('rd', '入账日'), ('err', '错')]
KKc = cols_of(KK_COLS)
KK_INPUT = ['date', 'unit', 'proj', 'type', 'amt', 'note']
KK_HIDDEN = ['ok', 'date_u', 'unit_i', 'proj_i', 'type_i', 'how_i', 'amt_u', 'cost_u', 'inc_u', 'ret_u', 'rd', 'err']

# ---- 资金台帐（所有账户收支混合登记，一笔一行，即时算这个账户的余额）
ZJ1 = 6003
ZJ_COLS = [('date', '日期'), ('acct', '账户'), ('cat', '收支类别'), ('proj', '项目（收客户款、项目费用必填）'),
           ('unit', '往来单位（付材料款、工费、质保金、往来必填）'), ('loan', '借款编号（借款、还款、付利息才填）'), ('memo', '摘要'),
           ('inc', '收入'), ('out', '支出'), ('fee', '手续费（收款时银行、POS 扣的）'), ('bal', '本账户余额'),
           ('peer', '对方账户（内部转账才填）'), ('dept', '部门（费用）'), ('person', '经手人'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('mi', '月序'), ('acct_i', '账户序'), ('cat_i', '类别序'), ('k0', '类别类型'),
           ('kind', '类型码'), ('pl_i', '利润表项目码'), ('proj_i', '项目序'), ('unit_i', '单位序'), ('loan_i', '借款序'), ('peer_i', '对方账户序'),
           ('dept_i', '部门序'), ('gross', '收－支'), ('net', '账户净额'), ('xfer', '转入对方'), ('fee_u', '手续费(用)'), ('tbd', '待查'),
           ('rd', '入账日'), ('err', '错')]
ZJc = cols_of(ZJ_COLS)
ZJ_INPUT = ['date', 'acct', 'cat', 'proj', 'unit', 'loan', 'memo', 'inc', 'out', 'fee', 'peer', 'dept', 'person', 'note']
ZJ_HIDDEN = ['ok', 'date_u', 'mi', 'acct_i', 'cat_i', 'k0', 'kind', 'pl_i', 'proj_i', 'unit_i', 'loan_i', 'peer_i', 'dept_i', 'gross',
             'net', 'xfer', 'fee_u', 'tbd', 'rd', 'err']

# ---- 员工
YG1 = 103
YG_COLS = [('name', '姓名'), ('dept', '部门'), ('title', '职位'), ('state', '状态（在职／离职）'), ('start', '入职日期'), ('end', '离职日期'),
           ('base', '基本工资'), ('perf', '绩效工资（每月默认）'), ('allow', '津贴补贴（每月默认）'), ('soc_p', '个人社保（每月默认）'),
           ('soc_c', '公司社保（每月默认）'), ('tel', '电话'), ('bank', '工资卡'), ('note', '备注'), ('tip', '提示'),
           ('dept_i', '部门序'), ('ke', '累计'), ('el', '员工清单')]
YGc = cols_of(YG_COLS)
YG_INPUT = ['name', 'dept', 'title', 'state', 'start', 'end', 'base', 'perf', 'allow', 'soc_p', 'soc_c', 'tel', 'bank', 'note']
YG_HIDDEN = ['dept_i', 'ke', 'el']

# ---- 工资表（一个人一个月一行）
GZ1 = 2403
GZ_COLS = [('month', '工资月份'), ('emp', '姓名'), ('dept', '部门（空＝员工表的）'), ('days', '应出勤天数'), ('act', '实际出勤天数'),
           ('base', '基本工资'), ('perf', '绩效工资'), ('comm', '提成（【提成登记】自动带）'), ('allow', '津贴补贴'), ('absent', '考勤扣款'),
           ('other', '其他扣款'), ('gross', '应发工资'), ('soc_p', '个人社保'), ('fund_p', '个人公积金'), ('tax', '个税'),
           ('net', '实发工资'), ('soc_c', '公司社保'), ('fund_c', '公司公积金'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('mu', '月末'), ('emp_i', '员工序'), ('dept_i', '部门序'), ('line_i', '计入码'), ('cost', '工资费用'),
           ('wh', '代扣代缴'), ('err', '错')]
GZc = cols_of(GZ_COLS)
GZ_INPUT = ['month', 'emp', 'dept', 'days', 'act', 'base', 'perf', 'allow', 'absent', 'other', 'soc_p', 'fund_p', 'tax', 'soc_c',
            'fund_c', 'note']
GZ_CALC = ['dept', 'base', 'perf', 'allow', 'soc_p', 'soc_c']
GZ_HIDDEN = ['ok', 'mu', 'emp_i', 'dept_i', 'line_i', 'cost', 'wh', 'err']

# ---- 提成登记（设计师、客户经理……的提成；有项目的算这个项目的成本）
TC1 = 2003
TC_COLS = [('month', '月份（哪个月的工资发）'), ('emp', '员工'), ('proj', '项目（可以空）'), ('type', '提成类型'),
           ('base', '基数（空＝项目的标准产值；设计费提成＝设计费）'), ('rate', '比例'), ('amt', '金额（＝基数×比例，可以改）'),
           ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('mu', '月末'), ('emp_i', '员工序'), ('proj_i', '项目序'), ('amt_u', '金额(用)'), ('inpay', '进了工资表'),
           ('line_i', '计入码'), ('rd', '入账日'), ('err', '错')]
TCc = cols_of(TC_COLS)
TC_INPUT = ['month', 'emp', 'proj', 'type', 'base', 'rate', 'amt', 'note']
TC_CALC = ['base', 'amt']
TC_HIDDEN = ['ok', 'mu', 'emp_i', 'proj_i', 'amt_u', 'inpay', 'line_i', 'rd', 'err']
TC_TYPES = ['签单提成', '交款提成', '完工提成', '设计费提成', '增项提成', '其他提成']

# ---- 短期借款
JK1 = 53
JK_COLS = [('no', '借款编号（资金台帐选这个）'), ('lender', '出借方'), ('bdate', '借款日期'), ('amt', '合同金额'),
           ('bal0', '开账时余额（开账以前借的才填）'), ('rate', '年利率'), ('due', '到期日'),
           ('mode', '利息怎么记（付息时记／按月计提）'), ('repay', '还款方式'), ('note', '备注'),
           ('lent', '借入（资金台帐）'), ('repaid', '已还本金'), ('bal', '余额（记到最后）'), ('int_paid', '已付利息'),
           ('int_due', '应付利息（按月计提的）'), ('status', '状态'), ('tip', '提示'),
           ('mode_i', '计提'), ('k', '累计'), ('ll', '借款清单'), ('err', '错')]
JKc = cols_of(JK_COLS)
JK_INPUT = ['no', 'lender', 'bdate', 'amt', 'bal0', 'rate', 'due', 'mode', 'repay', 'note']
JK_HIDDEN = ['mode_i', 'k', 'll', 'err']
JK_MODES = ['付息时记', '按月计提']

# ---- 销项发票（开给客户的）、进项发票（材料商、施工方开来的）
XP1 = 2003
XP_COLS = [('date', '开票日期'), ('no', '发票号码'), ('proj', '项目'), ('kind', '发票类型'), ('total', '价税合计'),
           ('rate', '税率（空＝默认）'), ('tax', '税额'), ('net', '不含税金额'), ('note', '备注'), ('cus', '客户'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('proj_i', '项目序'), ('amt_u', '金额(用)'), ('err', '错')]
XPc = cols_of(XP_COLS)
XP_INPUT = ['date', 'no', 'proj', 'kind', 'total', 'rate', 'note']
XP_CALC = ['rate']
XP_HIDDEN = ['ok', 'date_u', 'proj_i', 'amt_u', 'err']
JP1 = 3003
JP_COLS = [('date', '开票日期'), ('no', '发票号码'), ('unit', '开票单位'), ('proj', '项目（可以空）'), ('kind', '发票类型'),
           ('total', '价税合计'), ('rate', '税率（空＝默认）'), ('tax', '税额'), ('net', '不含税金额'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '有效'), ('date_u', '日期(用)'), ('unit_i', '单位序'), ('proj_i', '项目序'), ('amt_u', '金额(用)'), ('err', '错')]
JPc = cols_of(JP_COLS)
JP_INPUT = ['date', 'no', 'unit', 'proj', 'kind', 'total', 'rate', 'note']
JP_CALC = ['rate']
JP_HIDDEN = ['ok', 'date_u', 'unit_i', 'proj_i', 'amt_u', 'err']
INV_KINDS = ['增值税专用发票', '普通发票', '电子专票', '电子普票']
