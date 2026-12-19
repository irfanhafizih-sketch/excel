"""Fake books for test114 (not a client's data): 开账 2025-10-01, 2025-10 … 2026-03 (A114_SMALL=1: 12 stations, 18 months).
Stations: rent (年租金, 起租 = 竣工 or typed, a term that ends, one stopped), share (服务费 / 充电总收入), a 合并电费账单 pair, a station with
no platform data, a station whose 站点信息 row is red (its platform money goes to 公共), a station only on the order book's 站点对照.
Order book: lists pasted from A2 and from A1, a 合计 row, a row whose site name is unknown, a month without the 服务费 column, a month in the
order-detail format (no 订单数量 column), a discount bigger than the 服务费; 2026-02 and 2026-03 in the new 运营明细 format (one station a
row: 桩数, 枪数, 尖峰平谷 kWh that do not add up to the total, the text shares of a zero row, 充电总时长, 可用枪时, an alias, an unknown name,
a station pasted twice).
Bills with the five 尖峰平谷深谷 kWh (the Word example 0/628/1752/2098/2109 = 6587), a group bill with two segments only, a bill whose five do
not add up. 运维登记 rows (在线率 as 0.98 / "97%" / 99, 故障次数, notes; unless clean: a second row for the same month, an unknown station,
before 开账, 150%).
Electricity payments (2026-12-19): 付电费 with a station whose amount equals one bill (淡绿 电费账单月份), a typed 电费账单月份, payments that
cover two bills (先欠先还), a part payment, a prepayment that runs past the last bill (多付), a payment and its 冲正, a 合并电费账单 group paid
through either station, payments without a station; unless clean: a typed month with no bill, a month that is not a date, a month on a row that
is not 付电费, a station that has no bill. Invoices on bills: full, part, two numbers; unless clean: more than the bill, text, a bad date.
Entry: every 收支类别 type, refunds, 归属月份 across months, 备用金, 押金, 借款, 股东, 购置资产 with and without an asset number, 内部转账,
a 个人卡 account, bills (direct, group, group with no kWh that month, public, before 开账), assets (pre-open, new with and without supplier,
无形, 长期待摊, 待摊, disposal), 其他售电, 期初 (accounts, parties, 期初余额), and (unless clean) some rows typed wrong."""
import datetime as dt

D = dt.date
OPEN = D(2025, 10, 1)
START = (2025, 10)

ACCOUNTS = [('工商银行', '公户', 50000), ('赣州银行', '公户', None), ('现金', '现金', 800), ('老板卡', '个人卡', None)]
SETTINGS = {'open': OPEN, 'name': '赣州新能充电服务有限公司', 'alloc': '不分摊'}

# 往来单位: (名称, 类型, 账期, 期初应收, 期初应付, 期初其他往来, 期初借款, 持股)
PARTIES = [
    ('平台待结算款', '平台结算', None, 3000, None, None, None, None),
    ('国网江西', '电费单位', None, None, 1200, None, None, None),
    ('物业甲', '房东', None, None, None, None, None, None),
    ('酒店乙', '电费单位', 60, None, None, None, None, None),
    ('房东A', '房东', None, None, 500, None, None, None),
    ('房东B', '房东', None, None, None, None, None, None),
    ('房东C', '房东', None, None, None, None, None, None),
    ('房东D', '房东', None, None, None, None, None, None),
    ('李老板', '股东', None, None, None, None, 20000, 0.6),
    ('王股东', '股东', None, None, None, None, None, 0.4),
    ('员工小张', '员工', None, None, None, 300, None, None),
    ('设备厂', '设备商', 90, None, None, None, None, None),
    ('施工队', '施工方', None, None, None, None, None, None),
    ('软件公司', '其他供应商', None, None, None, None, None, None),
    ('车队丙', '其他客户', None, 800, None, None, None, None),
    ('押金单位', '其他', None, None, None, None, None, None),
]

# 站点信息: (序号, 名称, 竣工, 合作方式, 年租金, 分成比例, 租期, 房东, 起租(空=竣工), 分成按, 电费付给, 合并账单名, 停用, 桩数, 总功率)
STATIONS = [
    (1, '东站', D(2025, 6, 10), '租金', 6000, None, '2年', '房东A', None, None, None, None, None, 2, 120),
    (2, '西站', D(2025, 11, 20), '租金', 4800, None, 1, '房东B', D(2025, 12, 5), None, None, None, None, 1, 60),
    (3, '南站', D(2025, 10, 8), '分成', None, '30%', '10年', '物业甲', None, None, '物业甲', '南北合并账单', None, 3, 21),
    (4, '北站', D(2026, 1, 15), '分成', None, 0.25, '10年', '物业甲', None, '充电总收入', '物业甲', '南北合并账单', None, 2, 14),
    (5, '酒店站', D(2025, 9, 1), '分成', None, 0.35, '10年', '房东C', None, None, '酒店乙', None, None, 10, 70),
    (6, '中站', D(2025, 10, 20), '租金', 3600, None, '5年', '房东D', None, None, None, None, D(2026, 2, 10), 2, 160),
    (7, '东郊站', None, '租金', 3000, None, '10年', '房东D', None, None, None, None, None, None, None),
    (8, '新城站', None, None, None, None, None, None, None, None, None, None, None, None, None),
]
BAD_STATION = (9, '东湖站', D(2025, 12, 1), '方式错', 1000, None, '3年', '房东A', None, None, None, None, None, None, None)   # 红字的站点

# 订单本站点对照: 序号 → (名称, 别名1)
ORDER_MAP = {1: ('东站', '东站充电站'), 2: ('西站', None), 3: ('南站', None), 4: ('北站', None), 5: ('酒店站', '酒店快充'), 6: ('中站', None),
             9: ('东湖站', None), 10: ('南湖站', None)}

# 每个月的经营列表（行：(桩名, 桩号, 站点名, 订单, 次数, 时长, 电量, 总费用, 充电费, 服务费, 状态)）
HDR = ['充电桩名称', '充电桩编号', '站点名称', '订单数量', '充电次数', '充电时长', '用电量', '总费用', '充电费用', '服务费', '运行状态']


def _r(st, pile, n, kwh, fe, fs, disc=0.0, stat='在线'):
    return ['60KW快充', pile, st, n, n, '1.5', kwh, round(fe + fs - disc, 2), fe, fs, stat]


NEW_HDR = ['站点名称', '桩数', '枪数', '总充电电量_度', '电费_元', '服务费_元', '总收入_元', '尖电量_度', '峰电量_度', '平电量_度', '谷电量_度',
           '尖占比', '峰占比', '平占比', '谷占比', '订单数', '充电总时长_小时', '可用枪时_小时', '枪口利用率']


def _n(st, piles, guns, kwh, fe, fs, k, n, hrs, ghrs):
    """one station a month (the 2026-12 运营明细): the four 尖峰平谷 kWh as given (they need not add up to kwh)"""
    sh = ['\\N'] * 4 if kwh == 0 else [round(x / kwh, 3) for x in k]
    return [st, piles, guns, kwh, fe, fs, round(fe + fs, 2)] + list(k) + sh + [n, hrs, ghrs, round(hrs / ghrs, 3) if ghrs else 0]


ORDERS = {
    (2025, 10): ('A2', HDR, [_r('东站', '101', 30, 800.5, 600.0, 200.0), _r('东站充电站', '102', 10, 300.0, 210.0, 80.0, 5.0),
                             _r('南站', '301', 12, 150.0, 120.0, 30.0), _r('酒店站', '501', 40, 900.0, 700.0, 250.0, 20.0),
                             _r('中站', '601', 5, 120.0, 90.0, 30.0), _r('新区站', '999', 3, 50.0, 40.0, 10.0),
                             _r('东湖站', '901', 2, 20.0, 16.0, 4.0), ['合计', None, '合计', 102, 102, None, 2340.5, 0, 0, 0, None]]),
    (2025, 11): ('A1', HDR, [_r('东站', '101', 28, 700.0, 520.0, 180.0, 0.0, '离线'), _r('西站', '201', 6, 100.0, 80.0, 20.0),
                             _r('南站', '301', 15, 200.0, 160.0, 40.0), _r('酒店快充', '502', 20, 600.0, 450.0, 150.0, 200.0),
                             _r('南湖站', '1001', 4, 60.0, 50.0, 10.0)]),
    (2025, 12): ('A2', ['站点名称', '充电桩编号', '用电量', '总费用', '充电费用', '订单数量'],
                 [['东站', '101', 650.0, 520.0, 520.0, 25], ['西站', '201', 220.0, 180.0, 180.0, 9], ['南站', '301', 0.0, 0.0, 0.0, 0],
                  ['酒店站', '501', 500.0, 410.0, 410.0, 18], ['中站', '601', 90.0, 70.0, 70.0, 4]]),
    (2026, 1): ('A2', ['站点名称', '充电桩编号', '用电量', '总费用', '充电费用', '服务费'],
                [['东站', '101', 10.0, 9.0, 7.0, 2.0], ['东站', '101', 12.5, 11.0, 8.0, 3.0], ['西站', '201', 30.0, 25.0, 20.0, 5.0],
                 ['南站', '301', 40.0, 33.0, 26.0, 7.0], ['北站', '401', 50.0, 41.0, 31.0, 10.0], ['酒店站', '501', 70.0, 60.0, 45.0, 15.0],
                 ['中站', '601', 8.0, 6.5, 5.0, 1.5]]),
    (2026, 2): ('A2', NEW_HDR, [_n('东站', 2, 4, 520.0, 400.0, 130.0, (12.5, 80.0, 300.25, 120.0), 22, 60.5, 1344.0),
                                _n('西站', 1, 2, 260.0, 200.0, 70.0, (0, 30.0, 150.0, 80.0), 12, 25.0, 672.0),
                                _n('北站', 1, 2, 180.0, 140.0, 45.0, (0, 0, 150.0, 20.0), 9, 18.2, 672.0),
                                _n('酒店快充', 5, 10, 650.0, 480.0, 170.0, (40.0, 100.0, 330.0, 180.0), 25, 120.0, 3360.0),
                                _n('中站', 1, 2, 0, 0, 0, (0, 0, 0, 0), 0, 0, 672.0),
                                _n('新区站', 1, 1, 30.0, 25.0, 5.0, (0, 0, 30.0, 0), 2, 1.5, 336.0)]),
    (2026, 3): ('A1', NEW_HDR, [_n('东站', 2, 4, 900.0, 700.0, 230.0, (40.0, 150.0, 500.0, 160.0), 35, 95.0, 1488.0),
                                _n('西站', 1, 2, 300.0, 230.0, 80.0, (5.0, 40.0, 180.0, 60.0), 14, 30.0, 744.0),
                                _n('南站', 2, 2, 160.0, 125.0, 40.0, (0, 20.0, 100.0, 40.0), 11, 22.0, 1488.0),
                                _n('北站', 1, 2, 210.0, 165.0, 50.0, (10.0, 30.0, 120.0, 50.0), 13, 21.0, 744.0),
                                _n('酒店站', 5, 10, 700.0, 520.0, 190.0, (50.0, 120.0, 350.0, 150.0), 30, 140.0, 3720.0),
                                _n('北站', 1, 2, 10.0, 8.0, 2.0, (0, 0, 10.0, 0), 1, 1.0, 744.0)]),       # 北站贴了两行（提醒）
}

# 其他售电: (站点, 月份, 电量, 电费, 服务费, 合计(空=两项加起来), 欠款方)
SD_ROWS = [('东站', D(2026, 1, 5), 100.0, 80.0, 20.0, None, None), ('西站', D(2026, 2, 1), 50.0, 40.0, 12.0, 50.0, '车队丙')]

# 电费账单: (站点, 账期开始, 账期结束, 户号, 电量, 工商业电费, 功率因数, 合计(空=加起来), 用电月份(空=账期开始), 付给,
#            尖峰平谷深谷五段电量（None＝没填）)
NO5 = (None,) * 5
BILLS = [
    ('东站', D(2025, 10, 1), D(2025, 10, 31), '3650001000111', 1300.0, 800.0, -5.0, None, None, None, NO5),
    ('东站', D(2025, 11, 1), D(2025, 11, 30), '3650001000111', 1150.0, 700.0, -4.0, None, None, None, NO5),
    ('南北合并账单', D(2025, 11, 1), D(2025, 11, 30), None, 260.0, None, None, 190.0, None, None, NO5),
    ('南北合并账单', D(2025, 12, 1), D(2025, 12, 31), None, 30.0, None, None, 25.0, None, None, NO5),    # 那个月南站、北站都没电量：平分
    ('南北合并账单', D(2026, 1, 1), D(2026, 1, 31), None, 120.0, None, None, 95.5, None, None, (None, 40.0, 60.0, None, None)),  # 只填两段
    ('酒店站', None, None, None, 2500.0, None, None, 2100.0, D(2026, 2, 1), None, NO5),                   # 没有账期，手填用电月份
    ('西站', D(2026, 2, 1), D(2026, 3, 5), '3650001000222', 400.0, 300.0, 2.0, None, None, None, (10.0, 100.0, 200.0, 50.0, 30.0)),  # 跨月；五段差 10
    (None, D(2026, 3, 1), D(2026, 3, 31), '3650001000999', 60.0, 45.0, 0.0, None, None, None, NO5),               # 公共（办公室）
    ('中站', D(2025, 9, 1), D(2025, 9, 30), '3650001000666', 100.0, 70.0, 0.0, None, None, None, NO5),            # 开账以前（不算）
    ('东站', D(2026, 3, 1), D(2026, 3, 31), '3650003873165', 6587.0, 3503.57, -47.31, None, None, None, (0, 628.0, 1752.0, 2098.0, 2109.0)),
    ('南北合并账单', D(2026, 3, 1), D(2026, 3, 31), None, 380.0, None, None, 300.0, None, None, (0, 30.0, 250.0, 60.0, 40.0)),
]

# 示范（clean）用的：2026-03 北站只贴一行；东站 2026-03 的电费单照平台电量（测试用的那张是调整事项截图的 6,587 度）
BILL_DEMO = ('东站', D(2026, 3, 1), D(2026, 3, 31), '3650003873165', 950.0, 589.0, -8.0, None, None, None, (40.0, 160.0, 520.0, 150.0, 80.0))


def orders(clean=False):
    if not clean:
        return ORDERS
    o = dict(ORDERS)
    at, hdr, rows = o[(2026, 3)]
    assert rows[-1][0] == '北站'
    o[(2026, 3)] = (at, hdr, rows[:-1])
    return o


def bills(clean=False):
    if not clean:
        return BILLS
    out = [BILL_DEMO if (b[0], b[1]) == ('东站', D(2026, 3, 1)) else b for b in BILLS]
    assert BILL_DEMO in out
    return out


# 电费账单的开票（开票金额、开票日期、发票号码）：第几张账单（bills() 的顺序，从 0 起）
BILL_INV = {0: (795.0, D(2025, 11, 10), '25110001'), 1: (300.0, D(2025, 12, 10), '25120001'),
            6: (302.0, D(2026, 3, 8), '26030011、26030012')}
BAD_BILL_INV = {2: (200.0, D(2025, 12, 5), '25120002'), 5: ('一千', None, None), 9: (None, 'abc', None)}


def bill_inv(clean=False):
    return dict(BILL_INV) if clean else {**BILL_INV, **BAD_BILL_INV}


def east_mar(clean=False):
    """本期电费 of 东站's 2026-03 bill (the test one is the Word example, the demo one follows the platform kWh)"""
    b = BILL_DEMO if clean else [x for x in BILLS if (x[0], x[1]) == ('东站', D(2026, 3, 1))][0]
    return round(b[5] + b[6], 2)


# 运维登记: (站点, 月份, 设备在线率, 故障次数, 备注)
YW_ROWS = [('东站', D(2026, 2, 1), 0.98, 1, '调价'), ('东站', D(2026, 3, 15), '97%', 0, None), ('西站', D(2026, 3, 1), 99, None, '周末活动'),
           ('酒店站', D(2026, 2, 1), None, 2, '2 枪故障停机一周'), ('北站', D(2026, 1, 1), 1, None, None)]
BAD_YW = [('东站', D(2026, 2, 20), 0.5, 5, '同一个月第二行'), ('没有的站', D(2026, 2, 1), 0.9, None, None), ('南站', D(2025, 9, 1), 0.95, 1, None),
          ('北站', D(2026, 3, 1), '150%', None, None)]
# 基础资料① 分时电价比例、各时段每天几小时（看法用）
TOU_SET_B = dict(r1=1.5, r2=1.2, r4=0.6, r5=0.4, h1=2, h2=6, h3=8, h4=8)
TOU_SET_C = dict(h1=1, h2=7, h3=8, h4=8)

# 资产: (编码, 名称, 类别, 站点, 供应商, 原值, 入账, 开始月份, 月数, 计入, 开账前已提, 处置日期, 处置价款)
ASSETS = [
    ('Z1', '东站设备', '充电设备', '东站', None, 24000, D(2025, 6, 10), None, None, None, None, None, None),        # 开账以前
    ('Z2', '西站设备', '充电设备', '西站', '设备厂', 12000, D(2025, 11, 20), None, 24, None, None, None, None),
    ('Z3', '酒店站设备', '充电设备', '酒店站', None, 30000, D(2025, 9, 1), None, None, None, 1000, None, None),
    ('Z4', '中站设备', '充电设备', '中站', None, 9000, D(2025, 10, 20), None, 12, None, None, D(2026, 2, 15), 6000),
    ('R1', '平台软件', '无形资产（软件）', None, '软件公司', 18000, D(2025, 10, 15), None, 36, '营业成本', None, None, None),
    ('L1', '南站棚子', '长期待摊费用', '南站', '施工队', 6000, D(2025, 12, 1), None, 24, None, None, None, None),
    ('P1', '服务器一年', '待摊费用', None, None, 2400, D(2026, 1, 10), None, None, None, None, None, None),
    ('Z5', '办公电脑', '电子设备', None, None, 3600, D(2026, 2, 1), None, None, '销售费用', None, None, None),
]

# 期初余额
QC_ROWS = [('实收资本', 30000), ('应交税费', 350)]

# 资金台帐: (日期, 账户, 摘要, 收入, 支出, 往来单位, 收支类别(None=默认), 站点(None=默认, ''=空), 归属月份, 对方账户, 资产编号)
CASH = [
    (D(2025, 10, 3), '工商银行', '平台结算', 2500, None, '平台待结算款', None, None, None, None, None),
    (D(2025, 10, 8), '工商银行', '交电费', None, 1200, '国网江西', None, None, None, None, None),
    (D(2025, 10, 10), '工商银行', '东站租金一年', None, 6000, '房东A', None, None, None, None, None),
    (D(2025, 10, 12), '工商银行', '工资 9 月', None, 5000, None, '工资', None, D(2025, 9, 1), None, None),   # 归属开账以前（红）
    (D(2025, 10, 12), '工商银行', '10月工资', None, 5200, None, '工资', None, None, None, None),
    (D(2025, 10, 15), '工商银行', '李老板借款', 30000, None, '李老板', '股东借款', None, None, None, None),
    (D(2025, 10, 20), '工商银行', '软件款', None, 6000, '软件公司', None, None, None, None, None),
    (D(2025, 10, 25), '工商银行', '取现', None, 1000, None, None, None, None, '现金', None),
    (D(2025, 10, 26), '现金', '东站维修', None, 300, None, '站点运维费', '东站', None, None, None),
    (D(2025, 10, 28), '现金', '备用金', None, 200, '员工小张', '备用金', None, None, None, None),
    (D(2025, 11, 2), '工商银行', '中站设备', None, 9000, None, None, None, None, None, 'Z4'),
    (D(2025, 11, 5), '工商银行', '平台结算', 1800, None, '平台待结算款', None, None, None, None, None),
    (D(2025, 11, 10), '工商银行', '王股东投资', 20000, None, '王股东', '股东投资款', None, None, None, None),
    (D(2025, 11, 12), '工商银行', '付设备厂', None, 8000, '设备厂', None, None, None, None, None),
    (D(2025, 11, 20), '工商银行', '利息', 3.5, None, None, '利息收入', None, None, None, None),
    (D(2025, 11, 21), '工商银行', '手续费', None, 4.5, None, '银行手续费', None, None, None, None),
    (D(2025, 11, 25), '工商银行', '场地出租', 600, None, None, '其他业务收入', '中站', None, None, None),
    (D(2025, 12, 1), '工商银行', '押金', None, 2000, '押金单位', '押金', None, None, None, None),
    (D(2025, 12, 3), '工商银行', '西站租金', None, 2400, '房东B', None, None, None, None, None),
    (D(2025, 12, 10), '工商银行', '物业分成', None, 150, '物业甲', '付场地分成', '南站', None, None, None),
    (D(2025, 12, 12), '工商银行', '物业电费', None, 200, '物业甲', '付电费', '', None, None, None),
    (D(2025, 12, 15), '工商银行', '线材', None, 1500, None, '购置资产', None, None, None, None),
    (D(2025, 12, 20), '工商银行', '11月工资（12月发）', None, 5300, None, '工资', None, D(2025, 11, 1), None, None),
    (D(2025, 12, 28), '工商银行', '服务器费 1 月', None, 900, None, '平台软件服务费', None, D(2026, 1, 1), None, None),  # 预付（跨月）
    (D(2026, 1, 5), '工商银行', '调拨', None, 10000, None, None, None, None, '赣州银行', None),
    (D(2026, 1, 8), '赣州银行', '付施工队', None, 3000, '施工队', None, None, None, None, None),
    (D(2026, 1, 10), '赣州银行', '服务器', None, 2400, None, None, None, None, None, 'P1'),
    (D(2026, 1, 12), '工商银行', '王股东取款', None, 2000, '王股东', '股东取款、分红', None, None, None, None),
    (D(2026, 1, 18), '工商银行', '平台结算', 1500, None, '平台待结算款', None, None, None, None, None),
    (D(2026, 1, 20), '工商银行', '车队预付', 400, None, '车队丙', None, None, None, None, None),
    (D(2026, 1, 25), '工商银行', '补贴', 1000, None, None, '补贴收入', '西站', None, None, None),
    (D(2026, 2, 3), '工商银行', '1月水电（2月付）', None, 260, None, '办公费', None, D(2026, 1, 1), None, None),
    (D(2026, 2, 5), '老板卡', '老板卡付广告', None, 500, None, '广告宣传费', None, None, None, None),
    (D(2026, 2, 8), '工商银行', '交税', None, 350, None, '税费', None, None, None, None),
    (D(2026, 2, 16), '工商银行', '中站设备卖了', 6000, None, None, None, None, None, None, 'Z4'),
    (D(2026, 2, 20), '工商银行', '还李老板', None, 10000, '李老板', '股东借款', None, None, None, None),
    (D(2026, 2, 22), '现金', '小张还备用金', 100, None, '员工小张', '备用金', None, None, None, None),
    (D(2026, 2, 25), '工商银行', '维修退款', 80, None, None, '站点运维费', '东站', None, None, None),
    (D(2026, 3, 1), '赣州银行', '酒店电费', None, 1500, '酒店乙', None, '酒店站', None, None, None),            # 2100 的账单付一部分
    (D(2026, 3, 5), '工商银行', '罚款', None, 100, None, '营业外支出', None, None, None, None),
    (D(2026, 3, 8), '工商银行', '2月工资', None, 5400, None, '工资', None, D(2026, 2, 1), None, None),
    (D(2026, 3, 10), '工商银行', '3月社保（4月付）', None, None, None, None, None, None, None, None),   # 空行
    (D(2026, 3, 15), '工商银行', '平台结算', 1200, None, '平台待结算款', None, None, None, None, None),
    (D(2026, 3, 20), '现金', '招待', None, 150, None, '业务招待费', '北站', None, None, None),
    # 付电费（填站点，分到电费账单；第 12 项＝电费账单月份，空＝淡绿默认）
    (D(2025, 11, 8), '工商银行', '东站10月电费', None, 795, '国网江西', '付电费', '东站', None, None, None),           # 金额对上 10 月那张
    (D(2025, 12, 9), '工商银行', '东站11月电费（先付一部分）', None, 400, '国网江西', '付电费', '东站', None, None, None),
    (D(2026, 1, 15), '工商银行', '南站、北站11-12月电费', None, 215, '物业甲', '付电费', '南站', None, None, None),   # 190＋25 两张
    (D(2026, 2, 10), '工商银行', '南站电费', None, 50, '物业甲', '付电费', '南站', None, None, None),
    (D(2026, 2, 11), '工商银行', '南站电费 冲正', 50, None, '物业甲', '付电费', '南站', None, None, None),
    (D(2026, 2, 20), '工商银行', '北站1月电费', None, 95.5, '物业甲', '付电费', '北站', None, None, None),           # 合并账单 1 月那张
    (D(2026, 3, 20), '工商银行', '西站电费', None, 302, '国网江西', '付电费', '西站', None, None, None, D(2026, 2, 1)),
    (D(2026, 3, 25), '工商银行', '东站3月电费', None, 'EAST_MAR', '国网江西', '付电费', '东站', None, None, None),
    (D(2026, 3, 28), '工商银行', '东站预存电费', None, 300, '国网江西', '付电费', '东站', None, None, None),        # 先欠先还，多出来的算 3 月
]
CASH = [c for c in CASH if c[3] or c[4]]
BAD_CASH = [
    (D(2025, 11, 30), '工商银行', '没选类别', None, 50, None, None, None, None, None, None),                 # 待查（付出去）
    (D(2025, 12, 31), '工商银行', '单位不对', 70, None, '没有这个单位', '收其他客户款', None, None, None, None),  # 待查（收进来）
    (D(2026, 1, 31), '工商银行', '站点不对', None, 30, None, '办公费', '没有的站', None, None, None),
    (D(2025, 9, 30), '工商银行', '开账以前', 999, None, None, '其他收入', None, None, None, None),            # 不算
    (D(2026, 2, 12), '工商银行', '东站电费', None, 10, '国网江西', '付电费', '东站', None, None, None, D(2026, 1, 1)),   # 东站 1 月没有账单
    (D(2026, 2, 13), '工商银行', '西站电费', None, 20, '国网江西', '付电费', '西站', None, None, None, '一月'),           # 月份不是日期
    (D(2026, 2, 14), '工商银行', '办公用品', None, 20, None, '办公费', None, None, None, None, D(2026, 1, 1)),           # 不是付电费
    (D(2026, 3, 2), '工商银行', '中站电费', None, 60, '国网江西', '付电费', '中站', None, None, None),                   # 中站没有账单
]


def cash(clean=False):
    """the 资金台帐 rows (12 items: the last one is the 电费账单月份 typed, None = the 淡绿 default)"""
    rows = list(CASH) + ([] if clean else list(BAD_CASH))
    out = []
    for c in rows:
        c = list(c) + [None] * (12 - len(c))
        if c[4] == 'EAST_MAR':
            c[4] = east_mar(clean)
        out.append(tuple(c))
    return out
