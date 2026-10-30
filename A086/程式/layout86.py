"""A086 (重卡运输车队：自有车＋外协车，按线路跑煤、矸石、玉米…，线下或四个平台结算) — sheet names, capacities and column
letters of the entry book. Every column list is (key, header); the letters are worked out in order."""

ENTRY_FILE = 'A086-1_录入本.xlsx'
REPORT_FILE = 'A086-2_报表本.xlsx'
CO = 'A086'

SM = '使用说明'
YS = '车辆运输统计表'
FY = '每日费用登记'
SS = '实收登记'
JC = '基础资料'
MSG = '提示文字'
ENTRY_SHEETS = [SM, YS, FY, SS, JC, MSG]

YS0 = 2                  # 车辆运输统计表：表头在第 1 行（跟原表一样），资料从第 2 行
YS1 = YS0 + 6000 - 1
R0 = 4                   # 其他录入表：表头第 3 行，资料从第 4 行
FY1 = R0 + 3000 - 1
SS1 = R0 + 3000 - 1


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


# ---- 车辆运输统计表：A～O 跟原表一样手填；P～Z 原来标色的结算栏改成自动；AA 起是新加的（线路、结算对象、每车的工资和装卸车费）
YS_COLS = [('seq', '序号'), ('date', '日期'), ('plate', '车牌号'), ('gross', '毛重'), ('tare', '皮重'), ('net', '净重（吨）'),
           ('load', '装货净重'), ('diff', '磅差'), ('rate', '运价（元/吨）'), ('amt', '金额'), ('driver', '司机'), ('src', '发货地'),
           ('dst', '收货地'), ('mat', '物料'), ('note', '备注'),
           ('pay', '结算方式'), ('done', '是否结算'), ('sdate', '结算日期'), ('voucher', '收款凭证'), ('trips', '车次'),
           ('tons', '吨位'), ('srate', '运价'), ('due', '应收金额'), ('got', '实收金额'), ('gap', '差额'), ('gapnote', '差额说明'),
           ('route', '线路'), ('obj', '结算对象'), ('batch', '结算批次'), ('duedate', '应结日期'), ('dedu', '磅差扣款'),
           ('wage', '司机工资'), ('loadfee', '装车费'), ('unload', '卸车费'), ('tip', '问题提示'),
           ('ok', '用'), ('ds', '日期文字'), ('date_u', '日期值'), ('ym', '年月'), ('rn', '行号'), ('plate_i', '车辆序'), ('own', '自有'),
           ('route_i', '线路序'), ('pay_i', '结算方式序'), ('online', '线上'), ('obj_i', '结算对象序'), ('rul', '计费吨位规则'),
           ('alw', '允许短少'), ('prc', '扣款单价'), ('sht', '短少'), ('bcode', '批次'), ('bj', '批次收款行'), ('bcum', '批次累计应收'),
           ('cum', '累计应收（没批次的）'), ('clr', '结清'), ('ccum', '累计结清（没批次的）'), ('opn', '没结清'), ('rec', '结清收款行'),
           ('fv', '当天第一趟'), ('drv_one', '司机第一次'), ('drv_k', '司机序'), ('err', '错')]
YSc = cols_of(YS_COLS)
YS_INPUT = ['date', 'plate', 'gross', 'tare', 'net', 'load', 'rate', 'driver', 'src', 'dst', 'mat', 'note', 'pay', 'tons', 'srate',
            'route', 'obj', 'batch', 'dedu', 'wage', 'loadfee', 'unload']
YS_CALC = ['net', 'rate', 'driver', 'mat', 'pay', 'tons', 'srate', 'route', 'obj', 'dedu', 'wage', 'loadfee', 'unload']
YS_HIDDEN = ['ok', 'ds', 'date_u', 'ym', 'rn', 'plate_i', 'own', 'route_i', 'pay_i', 'online', 'obj_i', 'rul', 'alw', 'prc', 'sht', 'bcode',
             'bj', 'bcum', 'cum', 'clr', 'ccum', 'opn', 'rec', 'fv', 'drv_one', 'drv_k', 'err']
YS_COLORED = ['pay', 'done', 'sdate', 'voucher', 'trips', 'tons', 'srate', 'due', 'got', 'gap', 'gapnote']     # 原表标色的 P～Z

# ---- 每日费用登记：每辆车每天的油费、过路费、停车费、维修、罚款、杂费（司机工资、装车费、卸车费按趟次在统计表）
FY_COLS = [('seq', '序号'), ('date', '日期'), ('plate', '车辆号牌'), ('driver', '司机姓名'), ('fuel', '能源费用（元）'),
           ('toll', '过路费（元）'), ('park', '停车费（元）'), ('repair', '维修保养费（元）'), ('fine', '罚款/违章（元）'),
           ('misc', '其他杂费（元）'), ('total', '合计'), ('km', '里程（km）'), ('state', '车辆状态'), ('note', '备注'), ('tip', '问题提示'),
           ('ok', '用'), ('ds', '日期文字'), ('date_u', '日期值'), ('ym', '年月'), ('plate_i', '车辆序'), ('trip', '当天有趟次'), ('err', '错')]
FYc = cols_of(FY_COLS)
FY_INPUT = ['date', 'plate', 'driver', 'fuel', 'toll', 'park', 'repair', 'fine', 'misc', 'km', 'state', 'note']
FY_CALC = ['driver', 'state']
FY_HIDDEN = ['ok', 'ds', 'date_u', 'ym', 'plate_i', 'trip', 'err']
FY_COSTS = ['fuel', 'toll', 'park', 'repair', 'fine', 'misc']

# ---- 实收登记：每一笔收款（线下一批、平台一张运单或一次提现）；扣款各栏跟平台运单详情一样
SS_COLS = [('seq', '序号'), ('date', '收款日期'), ('obj', '结算对象'), ('waybill', '结算批次/运单号'), ('plate', '车牌号（运单）'),
           ('tdate', '运输日期（运单）'), ('trips', '车次'), ('tons', '吨位'), ('gross', '运费金额（对方算的）'), ('loss', '损耗/磅差扣款'),
           ('owner', '货主扣费'), ('platf', '平台扣费'), ('round', '抹零'), ('other', '其他扣款（代办等）'), ('plus', '加价'),
           ('settle', '结算金额'), ('fuel', '消费金额（油卡）'), ('cash', '现金实收'), ('acct', '收款账户'), ('voucher', '收款凭证'),
           ('note', '备注'), ('tip', '问题提示'),
           ('ok', '用'), ('ds', '日期文字'), ('date_u', '日期值'), ('ym', '年月'), ('obj_i', '结算对象序'), ('online', '线上'), ('deduct', '扣款合计'),
           ('done', '结清金额'), ('code', '批次'), ('bt', '对到车次'), ('pool', '按先后分'), ('first', '批次第一行'),
           ('bdue', '批次应收'), ('bdone', '批次结清'), ('bcash', '批次实收'), ('blast', '批次最后一笔'), ('pcum', '累计结清（按先后分的）'),
           ('rn', '行号'), ('err', '错')]
SSc = cols_of(SS_COLS)
SS_INPUT = ['date', 'obj', 'waybill', 'plate', 'tdate', 'trips', 'tons', 'gross', 'loss', 'owner', 'platf', 'round', 'other', 'plus',
            'settle', 'fuel', 'cash', 'acct', 'voucher', 'note']
SS_CALC = ['settle']
SS_HIDDEN = ['ok', 'ds', 'date_u', 'ym', 'obj_i', 'online', 'deduct', 'done', 'code', 'bt', 'pool', 'first', 'bdue', 'bdone', 'bcash', 'blast',
             'pcum', 'rn', 'err']
SS_DEDUCT = ['loss', 'owner', 'platf', 'round', 'other']

# ---- 基础资料：设置（A:B）、车辆、结算方式、线路、月度单价、清单；最右边隐藏的下拉清单
J0 = 5                   # first data row of every block (header on row 4, block title on row 3)
SET = dict(name=5, today=6, pay=7, rule=8, allow=9, price=10)
SET_LABELS = {'name': '公司名称（报表抬头）', 'today': '对账日期（空＝今天；算逾期用）', 'pay': '线路没设时默认的结算方式',
              'rule': '线路没设时按哪个吨位算运费（较小／卸货净重／装货净重）', 'allow': '线路没设时允许短少（吨，磅差超过这个才扣款）',
              'price': '线路没设时磅差扣款单价（元/吨，空＝不扣）'}
_next = [4]                                   # A:B 设置, C gap


def _block(keys):
    """allocate consecutive columns for a block (then one gap column)"""
    letters = _letters(len(keys), _next[0])
    _next[0] += len(keys) + 1
    return dict(zip(keys, letters))


CL0, CL1 = J0, J0 + 29                         # 车辆 30
CLc = _block(['plate', 'full', 'type', 'driver', 'state', 'team', 'note', 'tip'])
CL_TYPES = ['自有', '外协']
CL_STATES = ['正常', '故障维修', '停用']
JS0, JS1 = J0, J0 + 9                          # 结算方式 10
JSc = _block(['name', 'type', 'days', 'how', 'note', 'tip', 'k', 'lst', 'err'])
JS_HID = ['k', 'lst', 'err']
JS_TYPES = ['线下', '线上']
XL0, XL1 = J0, J0 + 299                        # 线路 300（同一条线路不同写法可以写几行，线路名称一样）
XL_VIS = ['name', 'src', 'dst', 'obj', 'pay', 'mat', 'rule', 'allow', 'price', 'note', 'tip']
XL_HID = ['key', 'one', 'k', 'lst', 'mone', 'km', 'mlst', 'kr', 'rlst', 'err']
XLc = _block(XL_VIS + XL_HID)
RULES = ['较小', '卸货净重', '装货净重']
DJ0, DJ1 = J0, J0 + 1999                       # 月度单价 2000
DJ_VIS = ['date', 'route', 'rate', 'wage', 'load', 'unload', 'note', 'tip']
DJ_HID = ['ds', 'date_u', 'route_i', 'h_rate', 'h_wage', 'h_load', 'h_unload', 'err']
DJc = _block(DJ_VIS + DJ_HID)
# hidden helper lists (right of the visible blocks): 结算对象（平台＋商户＋没有商户的线路）、按先后分的收款（结清、实收）、司机
OB0, OB1 = J0, J0 + 599
DR0, DR1 = J0, J0 + 299
JHc = dict(zip(['obj', 'obj_type', 'obj_done', 'obj_cash', 'drv', 'misc'], _letters(6, _next[0])))
# misc: 5 今天, 6 最后运输日, 7 最后收款日, 8 结算对象个数（平台）, 9（商户）, 10（线路）
