"""酒源物流＋锦程物流（自有车拉粮食、酒糟原料；外协车、装卸业务）合并成一套帐 — sheet names, capacities and column letters of
the entry book. Every column list is (key, header); the letters are worked out in order.
CO is the file prefix: 等媽媽給了客戶代號，改這裡（和資料夾名稱）重新產生就好。"""

CO = '酒源锦程物流'
ENTRY_FILE = f'{CO}-1_录入本.xlsx'
REPORT_FILE = f'{CO}-2_报表本.xlsx'

SM = '使用说明'
YS = '运费明细'
FY = '司机费用'
ZJ = '资金台帐'
GZB = '工资子表'
JC = '基础资料'
GJ = '工资计算'          # hidden: every driver × month (wage, tax, per-trip share) — the driver balance needs it
MSG = '提示文字'
BZ = '搬资料说明'         # only in the books with her data (added by migratewl.apply)
ENTRY_SHEETS = [SM, YS, FY, ZJ, GZB, JC, GJ, MSG]

R0 = 4                   # every entry table: header on row 3 (her layout), data from row 4
YS1 = R0 + 5000 - 1
FY1 = R0 + 3000 - 1
ZJ1 = R0 + 5000 - 1
GZ1 = R0 + 1200 - 1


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


# ---- 运费明细：一趟一行。A～O、Q、R 跟她原表一样；P 原来是空着的「供应商」，现在放客户（司机发的单上写的「供应商」就是我们的客户）
YS_COLS = [('seq', '序号'), ('date', '日期'), ('plate', '车牌号'), ('driver', '驾驶员'), ('goods', '货物名称'),
           ('sg', '发货毛重'), ('st', '发货皮重'), ('sn', '发货净重'), ('rg', '收货毛重'), ('rt', '收货皮重'), ('rn', '收货净重'),
           ('price', '运费单价'), ('basis', '运费重量'), ('amt', '运费'), ('wage', '司机工资（这一趟）'),
           ('cus', '客户'), ('src', '起点'), ('dst', '终点'), ('rbr', '回扣单价（元/吨）'),
           ('rb', '回扣'), ('co', '公司（承运方）'), ('note', '备注'), ('got', '已收（按先后自动分）'), ('due', '未收'),
           ('tip', '问题提示'),
           ('ok', '用'), ('du', '日期值'), ('ym', '年月'), ('rno', '行号'), ('plate_i', '车辆序'), ('vt', '车辆类型'),
           ('drv_i', '驾驶员序'), ('cus_i', '客户序'), ('co_i', '公司序'), ('route_i', '线路行'), ('qty', '计费数量'),
           ('key', '排序键'), ('prior', '这家客户前面的运费'), ('gm', '工资计算行'), ('err', '错')]
YSc = cols_of(YS_COLS)
YS_INPUT = ['date', 'plate', 'driver', 'goods', 'sg', 'st', 'sn', 'rg', 'rt', 'rn', 'price', 'basis', 'amt', 'wage', 'cus', 'src',
            'dst', 'rbr', 'co', 'note']
YS_CALC = ['driver', 'sn', 'rn', 'price', 'basis', 'amt', 'wage', 'rbr', 'co']        # light green: default formula, can be typed over
YS_HIDDEN = ['ok', 'du', 'ym', 'rno', 'plate_i', 'vt', 'drv_i', 'cus_i', 'co_i', 'route_i', 'qty', 'key', 'prior', 'gm', 'err']
BASIS = ['发货量', '收货量']

# ---- 司机费用：司机发的单上的费用，一张单一行（先预支后报销）；未付的（月结修理厂等）填未付金额和未付给谁
FY_COSTS = [('weigh', '过磅费'), ('raise', '加高费'), ('tarp', '换篷布'), ('fuel', '燃油费'), ('toll', '路桥费'), ('repair', '维修费'),
            ('lid', '揭盖费'), ('water', '加水费'), ('fine', '车辆罚款'), ('urea', '加尿素'), ('other', '其他支出'),
            ('ent', '业务招待费')]
FY_COLS = ([('seq', '序号'), ('date', '日期'), ('driver', '驾驶员'), ('plate', '车牌号'), ('summ', '摘要（加油站等）'),
            ('desc', '明细说明（修什么、充电、加水…）')] + FY_COSTS +
           [('total', '费用合计'), ('unpaid', '其中未付金额'), ('payee', '未付给谁（修理厂等）'), ('co', '公司'), ('note', '备注'),
            ('reimb', '司机报销（冲预支）'), ('tip', '问题提示'),
            ('ok', '用'), ('du', '日期值'), ('ym', '年月'), ('rno', '行号'), ('drv_i', '驾驶员序'), ('plate_i', '车辆序'),
            ('co_i', '公司序'), ('payee_i', '收款单位序'), ('err', '错')])
FYc = cols_of(FY_COLS)
FY_INPUT = ['date', 'driver', 'plate', 'summ', 'desc'] + [k for k, _ in FY_COSTS] + ['unpaid', 'payee', 'co', 'note']
FY_CALC = ['plate', 'co']
FY_HIDDEN = ['ok', 'du', 'ym', 'rno', 'drv_i', 'plate_i', 'co_i', 'payee_i', 'err']

# ---- 资金台帐：所有账户的钱混合登记，每一行算这个账户记到这一行的结余；后面是收支类别、客户、供应商、司机、车牌…
ZJ_COLS = [('seq', '序号'), ('date', '日期'), ('summ', '摘要'), ('acct', '账户'), ('inc', '收入'), ('exp', '支出'),
           ('bal', '结余（这个账户）'), ('cat', '收支类别'), ('cus', '客户'), ('sup', '供应商／收款单位'), ('drv', '司机'),
           ('plate', '车牌号'), ('co', '公司'), ('opp', '对方账户（内部转账）'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '用'), ('du', '日期值'), ('ym', '年月'), ('rno', '行号'), ('acct_i', '账户序'), ('opp_i', '对方账户序'),
           ('cat_i', '类别序'), ('typ', '类型'), ('pl', '利润表行'), ('cus_i', '客户序'), ('sup_i', '单位序'), ('drv_i', '司机序'),
           ('plate_i', '车辆序'), ('co_i', '公司序'), ('net', '净收入'), ('wg', '发工资'), ('err', '错'), ('vis', '看得见（筛选）')]
ZJc = cols_of(ZJ_COLS)
ZJ_INPUT = ['date', 'summ', 'acct', 'inc', 'exp', 'cat', 'cus', 'sup', 'drv', 'plate', 'co', 'opp', 'note']
ZJ_CALC = ['cat', 'co']
ZJ_HIDDEN = ['ok', 'du', 'ym', 'rno', 'acct_i', 'opp_i', 'cat_i', 'typ', 'pl', 'cus_i', 'sup_i', 'drv_i', 'plate_i', 'co_i', 'net', 'wg',
             'err', 'vis']
# 第 2 行「结余」：筛选后看得见的账户的余额（隐藏栏，一个账户一行，从第 4 行起）
ZJ_ACC = dict(zip(['nvis', 'nall', 'sel', 'bal', 'misc'], _letters(5, len(ZJ_COLS) + 1)))
ZJ_MISC = dict(lastvis=R0, nofilter=R0 + 1, mixed=R0 + 2, cut=R0 + 3)      # rows of the 'misc' column

# 收支类别的类型（决定这一行怎么记）
TYPES = ['收运费', '支付回扣', '付欠款', '司机往来', '费用', '其他收入', '往来', '内部转账']
T_RCV, T_RB, T_PAY, T_DRV, T_EXP, T_INC, T_WL, T_TR = range(1, 9)

# ---- 工资子表：哪个司机哪个月要按「保底工资＋超出趟数补贴」算，或者要加减（奖励、扣款），填一行；没填的月份按【基础资料】④驾驶员的设置
GZ_COLS = [('seq', '序号'), ('month', '月份（填那个月任何一天）'), ('drv', '驾驶员'), ('method', '计薪方式'), ('base', '保底工资'),
           ('quota', '保底趟数（含几趟）'), ('extra', '超出每趟补贴'), ('adj', '其他加减（奖励＋、扣款－）'), ('adjnote', '加减说明'),
           ('n', '本月趟数'), ('amt', '本月运费'), ('tripw', '按趟工资合计'), ('wage', '应发工资'), ('tax', '个税'), ('netw', '实发工资'),
           ('tip', '问题提示'),
           ('ok', '用'), ('mu', '月份值'), ('mk', '年月'), ('drv_i', '驾驶员序'), ('gk', '键'), ('first', '第一行'), ('gm', '工资计算行'),
           ('err', '错')]
GZc = cols_of(GZ_COLS)
GZ_INPUT = ['month', 'drv', 'method', 'base', 'quota', 'extra', 'adj', 'adjnote']
GZ_CALC = ['method', 'base', 'quota', 'extra']
GZ_HIDDEN = ['ok', 'mu', 'mk', 'drv_i', 'gk', 'first', 'gm', 'err']
METHODS = ['按趟', '保底+超趟']

# ---- 工资计算（隐藏）：每个驾驶员 × 开账起 60 个月一行
NM = 60
GJ0 = 4
GJ_COLS = [('drv_i', '驾驶员序'), ('m', '第几个月'), ('mu', '月份'), ('mk', '年月'), ('name', '驾驶员'), ('sub', '工资子表行'),
           ('n', '趟数'), ('tripw', '按趟工资'), ('amt', '运费'), ('method', '计薪方式'), ('base', '保底工资'), ('quota', '保底趟数'),
           ('extra', '超趟补贴'), ('adj', '其他加减'), ('wage', '应发工资'), ('tax', '个税'), ('netw', '实发工资'), ('share', '每趟分摊'),
           ('nodrv', '没有趟次的工资')]
GJc = cols_of(GJ_COLS)

# ---- 基础资料：A:B 设置，右边一块一块：公司、车辆、驾驶员、线路运价、往来单位、资金账户、收支类别；最右边隐藏的下拉清单
J0 = 5                   # first data row of every block (block title row 3, header row 4)
SET = dict(name=5, open=6, taxbase=7, cit=8, limit=9, warn=10)
SET_LABELS = {'name': '公司名称（报表抬头）', 'open': '开账日期（这天以前的不算）', 'taxbase': '个税起征点（元/月）',
              'cit': '企业所得税率（利润表估算用）', 'limit': '司机欠款额度（驾驶员没单独填的用这个；空＝不提示）',
              'warn': '司机欠款到额度的几成提示「接近额度」'}
_next = [4]


def _block(keys):
    """allocate consecutive columns for a block (then one gap column)"""
    letters = _letters(len(keys), _next[0])
    _next[0] += len(keys) + 1
    return dict(zip(keys, letters))


GS0, GS1 = J0, J0 + 9                          # 公司 10
GSc = _block(['name', 'full', 'note', 'tip'])
CL0, CL1 = J0, J0 + 59                         # 车辆 60
CLc = _block(['plate', 'co', 'type', 'model', 'driver', 'ins', 'insdue', 'insp', 'note', 'tip'])
CL_TYPES = ['自有车', '外协车', '公司用车', '装卸业务']
DR0, DR1 = J0, J0 + 39                         # 驾驶员 40（工资计算 40 × 60）
DR_VIS = ['name', 'phone', 'plate', 'method', 'base', 'quota', 'extra', 'open', 'limit', 'state', 'note', 'owe', 'warn', 'tip']
DR_HID = ['adv', 'reimb', 'netw', 'lim', 'last', 'err']
DRc = _block(DR_VIS + DR_HID)
DR_STATES = ['在职', '离职']
XL0, XL1 = J0, J0 + 299                        # 线路运价 300（越下面的越优先）
XL_VIS = ['name', 'cus', 'src', 'dst', 'price', 'basis', 'rbr', 'wage', 'start', 'note', 'tip']
XL_HID = ['ok', 'start_u', 'cus_t', 'k', 'err']
XLc = _block(XL_VIS + XL_HID)
DW0, DW1 = J0, J0 + 299                        # 往来单位 300
DW_VIS = ['name', 'type', 'ar0', 'ap0', 'rb0', 'ow0', 'contact', 'note', 'ar', 'ap', 'rbp', 'ow', 'tip']
DW_HID = ['frt', 'rcv', 'rbs', 'rbpaid', 'apin', 'appaid', 'owm', 'err']
DWc = _block(DW_VIS + DW_HID)
DW_TYPES = ['客户', '供应商', '其他']
ZH0, ZH1 = J0, J0 + 29                         # 资金账户 30
ZHc = _block(['name', 'co', 'type', 'open', 'note', 'now', 'tip'])
ZH_TYPES = ['银行', '微信', '现金', '个人代付']
LB0, LB1 = J0, J0 + 79                         # 收支类别 80
LBc = _block(['name', 'type', 'pl', 'note', 'tip'])
# hidden helper lists right of the blocks (dropdowns): 计薪方式／运费重量…; misc cells
JHc = dict(zip(['pl_list', 'misc', 'cus_n', 'cus_list', 'sup_n', 'sup_list'], _letters(6, _next[0])))
# cus_n／sup_n：客户、非客户（供应商、其他）的累计个数；cus_list／sup_list：排好的名称（下拉清单 L_客户、L_供应商，新加的单位自动出现）
# misc: 5 开账日, 6 最后一趟的日期, 7 最后记录日

# 利润表的行（资金台帐费用、其他收入类别选「利润表项目」；司机费用各栏固定对到这些行）
PL = ['运费收入', '其他收入', '司机工资', '燃油费', '过磅·路桥费', '维修费', '篷布·揭盖·加高费', '加水·加尿素·充电', '车辆罚款',
      '其他支出', '业务招待费', '回扣', '车辆保险·GPS·年审', '外协车运费', '办公费用（办公、广告、劳保、证照）', '税费',
      '财务费用（手续费、利息）', '其他管理费用']
PL_COST = list(range(3, 15))          # 营业成本（1-based 行号）
PL_ADMIN = list(range(15, 19))        # 期间费用
FY_PL = {'weigh': 5, 'toll': 5, 'fuel': 4, 'repair': 6, 'tarp': 7, 'lid': 7, 'raise': 7, 'water': 8, 'urea': 8, 'fine': 9,
         'other': 10, 'ent': 11}
