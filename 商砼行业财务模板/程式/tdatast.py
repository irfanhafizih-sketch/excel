"""Made-up books for testst.py / 示范 (假资料, not the client's): a ready-mixed concrete plant, 开账 2025-10-01, data 2025-10 .. 2026-03.
Five sites of four customers (one with a site-only price and a price change, one with a typed 超距加价, one bought with a different 泵送
price, one finished in January, one paying partly with a flat), deliveries three times a month per site and grade (泵送 and 自卸,
typed 签收方量, typed 运距, typed 金额, a return), cement / sand / gravel / fly ash / slag / admixture bought (gravel in 方, sand with 扣杂,
a return, a price-only row), month-end counts, vehicles' monthly reports (two drivers on one truck, an 外雇 truck), wages with piece
rates, money in five accounts (承兑汇票 received, endorsed and discounted; the boss's card), bills registered and spread over months,
应收调整 of every kind, fixed assets (one bought after 开账 and paid in parts, one sold), 长期待摊, openings; rows typed wrong are added
unless CLEAN."""
import datetime as dt
from layoutst import *

D = dt.date
OPEN = D(2025, 10, 1)
TITLE = '示范商砼（假资料）'
MONTHS = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]
CLEAN = [False]


def mend(y, m):
    return D(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)


ACCS = [('公户（基本户）', '公户', 500000, '农商行基本户'), ('农行一般户', '公户', 200000, None), ('现金', '现金', 5000, None),
        ('承兑汇票', '承兑汇票', 0, '客户给的银行承兑汇票'), ('老板个人卡', '个人卡', 0, '老板替站里收付的钱')]
PARTIES = [  # name, type, ap0, o0
    ('甲建设集团', '客户', None, None), ('乙地产公司', '客户', None, None), ('丙市政公司', '客户', None, None), ('丁施工队', '客户', None, 5000),
    ('华新水泥', '供应商', 80000, None), ('河砂石料场', '供应商', -5000, None), ('外加剂厂', '供应商', None, None),
    ('粉煤灰矿粉公司', '供应商', None, None), ('外雇车队', '供应商', None, None), ('泵车租赁公司', '供应商', None, None),
    ('修理厂', '供应商', None, None), ('加油站', '供应商', None, None), ('供电局', '供应商', None, None), ('保险公司', '供应商', None, None),
    ('设备厂', '供应商', None, None), ('张站长', '员工', None, 2000), ('老板', '个人', None, None), ('村委会', '其他', None, None)]
PROJECTS = [  # name, cust, addr, km, ratio, days, limit, ar0, pre, state, over(typed)
    ('城南花园', '甲建设集团', '城南', 18, 0.7, 30, 1500000, 300000, 1200000, None, None),
    ('滨江大道', '甲建设集团', '滨江', 26, None, 45, None, None, None, None, 20),
    ('锦绣城', '乙地产公司', '城北', 8, 0.8, 30, 200000, 50000, None, None, None),
    ('市政管廊', '丙市政公司', '开发区', 12, 1, 60, None, 120000, 400000, '已完工', None),
    ('厂房扩建', '丁施工队', '工业园', 32, 0.6, 30, 300000, None, None, None, None)]
PRICES = [  # date, project, item, price
    (D(2025, 9, 1), None, 'C30', 410), (D(2026, 1, 1), None, 'C30', 420), (D(2025, 9, 1), None, 'C25', 395),
    (D(2025, 9, 1), None, 'C35', 440), (D(2025, 9, 1), None, 'C30P6', 430), (D(2025, 10, 1), '城南花园', 'C30', 400),
    (D(2026, 2, 1), '城南花园', 'C30', 405), (D(2025, 9, 1), None, '汽车泵', 25), (D(2025, 9, 1), '锦绣城', '车载泵', 18)]
PRICES_BAD = [(D(2026, 1, 1), None, 'C30', 999), (D(2026, 1, 1), None, 'C80', 500), (None, None, 'C30', 380),
              (D(2026, 1, 1), '不存在的工地', 'C30', 380), (D(2026, 1, 1), None, 'C25', -5)]
ML_SET = {  # name → code, unit, punit, conv, kgu, q0, a0
    '水泥': ('SN01', None, None, None, None, 200, 80000), '粉煤灰': (None, None, None, None, None, 100, 18000),
    '矿粉': (None, None, None, None, None, 80, 20800), '机制砂': (None, None, None, None, None, 1500, 112500),
    '碎石': (None, None, '方', 1.5, None, 2000, 140000), '减水剂': (None, None, None, None, None, 20, 60000)}
PB_WATER = 170                         # 第 7 栏写「水」，每方 170 公斤（不算成本）
VEHICLES = [  # no, kind, own, cap, vendor, drv
    ('罐车01', '罐车', '自有', 12, None, '李司机'), ('罐车02', '罐车', None, 12, None, '王司机'), ('罐车03', '罐车', '自有', 14, None, '赵司机'),
    ('外雇罐车A', '罐车', '外雇', 12, '外雇车队', None), ('泵车01', '泵车', '自有', None, None, '孙泵工'), ('装载机01', '装载机', '自有', None, None, None)]
EMPS = [  # name, post, use, pmode, prate, base, allow, soc_p, soc_c
    ('张站长', '站长', '管理费用', None, None, 8000, 1000, 400, 800), ('刘操作员', '操作员', '生产（搅拌站）', None, None, 5000, 300, 250, 500),
    ('陈铲车', '铲车司机', '生产', None, None, 4500, 200, 250, 500), ('李司机', '罐车司机', '运输（罐车）', '按趟', 60, 3000, None, 250, 500),
    ('王司机', '罐车司机', '运输（罐车）', '按方', 6, 3000, None, 250, 500), ('赵司机', '罐车司机', '罐车', '按趟', 60, 3000, None, 250, 500),
    ('孙泵工', '泵工', '泵送（泵车）', '按方', 4, 4000, None, 250, 500), ('周业务', '业务员', '销售费用', None, None, 3500, 500, 200, 400)]
FAS = [  # no, name, kind, use, veh, buy, cost, pre, disp, damt
    ('GD01', '搅拌站主机楼', '搅拌设备', '生产（搅拌站）', None, D(2023, 1, 10), 1500000, None, None, None),
    ('GD02', '罐车01', '罐车', '运输（罐车）', '罐车01', D(2024, 5, 1), 420000, None, None, None),
    ('GD03', '罐车02', '罐车', '运输（罐车）', '罐车02', D(2024, 5, 1), 420000, 100000, None, None),
    ('GD04', '泵车01', '泵车', '泵送（泵车）', '泵车01', D(2025, 12, 10), 900000, None, None, None),
    ('GD05', '办公用车', '其他', '管理费用', None, D(2022, 3, 1), 150000, None, D(2026, 2, 15), 40000),
    ('GD06', '罐车03', '罐车', '运输', '罐车03', D(2026, 1, 5), 450000, None, None, None)]
TXS = [  # no, name, use, cost, start, months, pre
    ('TX01', '场地租金预付', '生产（搅拌站）', 360000, D(2025, 7, 1), 36, None), ('TX02', '环保设施改造', '生产', 60000, D(2026, 1, 1), 12, None)]

# 发货汇总：每个月 5、15、25 号，每个项目每个等级一行 (project, grade, pump, part, vol by month index 1..6 (None = 不送))
FH_PLAN = [('城南花园', 'C30', '汽车泵', '主体', [360, 390, 420, 330, 270, 375]),
           ('城南花园', 'C25', None, '垫层', [120, 90, None, None, None, None]),
           ('滨江大道', 'C35', '车载泵', '桥墩', [240, 285, 300, 210, None, 255]),
           ('滨江大道', 'C30', None, '护栏', [None, 90, 105, 120, 75, 90]),
           ('锦绣城', 'C30', '车载泵', '地下室', [180, 210, 240, 180, 150, 210]),
           ('锦绣城', 'C30P6', '车载泵', '底板', [None, None, 150, None, None, None]),
           ('市政管廊', 'C30', '自卸', '管廊', [210, 225, 240, 120, None, None]),
           ('厂房扩建', 'C25', '汽车泵', '基础', [None, None, 270, 300, 330, 360])]
FH_DAYS = (5, 15, 25)
FH_TWEAK = {  # (project, grade, month index, day) → changes
    ('城南花园', 'C30', 2, 15): {'svol': 385}, ('滨江大道', 'C30', 3, 25): {'km': 30}, ('锦绣城', 'C30', 2, 5): {'extra': 10},
    ('锦绣城', 'C30', 4, 15): {'extra': 10, 'note': '抗渗加价'}, ('厂房扩建', 'C25', 5, 25): {'amt': 150000, 'note': '按合同总价'}}
FH_EXTRA = [(D(2026, 1, 20), 'R-0120', '滨江大道', 'C35', '桥墩', '车载泵', 1, -6, '退回的灰')]
FH_BAD = [(D(2026, 3, 31), None, '不存在的工地', 'C30', None, None, 2, 20, None), (D(2026, 3, 31), None, '城南花园', 'C80', None, None, 2, 20, None),
          (D(2026, 3, 31), None, '城南花园', 'C30', None, None, 2, None, None), (D(2025, 9, 30), None, '城南花园', 'C30', None, None, 2, 20, None),
          (D(2026, 3, 31), None, '城南花园', 'C30', None, '天泵', 2, 20, None)]

# 采购入库：每个月按理论用量的 1.03 倍买（分几车），单价每个月涨一点
CG_SUP = {'水泥': ('华新水泥', (3, 13, 23)), '粉煤灰': ('粉煤灰矿粉公司', (6,)), '矿粉': ('粉煤灰矿粉公司', (6,)),
          '机制砂': ('河砂石料场', (4, 18)), '碎石': ('河砂石料场', (4, 18)), '减水剂': ('外加剂厂', (8,))}
CG_PRICE = {'水泥': [400, 410, 420, 430, 440, 450], '粉煤灰': [180, 185, 185, 190, 190, 195], '矿粉': [260, 265, 265, 270, 270, 275],
            '机制砂': [76, 78, 80, 80, 82, 82], '碎石': [105, 105, 108, 110, 110, 112], '减水剂': [3000, 3000, 3100, 3100, 3100, 3200]}
CG_CONV = {'碎石': 1.5}                 # 碎石按方买：1 方＝1.5 吨


def _use_by_month():
    """theoretical use (吨) of each material in each month from FH_PLAN and the preset 配合比"""
    from presetsst import PRODUCTS
    mats = ['水泥', '粉煤灰', '矿粉', '机制砂', '碎石', '减水剂']
    kg = {p[0]: p[4:] for p in PRODUCTS}
    out = {}
    for mi in range(1, 7):
        for (p, g, pm, part, vols) in FH_PLAN:
            v = vols[mi - 1]
            if v is None:
                continue
            for s_, mat in enumerate(mats):
                out[(mat, mi)] = out.get((mat, mi), 0) + len(FH_DAYS) * v * (kg[g][s_] or 0) / 1000
    return out


_USE = _use_by_month()
CG_PLAN = []
for _mat, (_sup, _days) in CG_SUP.items():
    _months = []
    for _mi in range(1, 7):
        _q = _USE.get((_mat, _mi), 0) * 1.03 / CG_CONV.get(_mat, 1) / len(_days)
        _q = round(_q, 1) if _mat == '减水剂' else round(_q / 10) * 10
        _months.append([(d_, _q, CG_PRICE[_mat][_mi - 1]) for d_ in _days])
    CG_PLAN.append((_mat, _sup, _months))
CG_DEDUCT = {'机制砂': 0.02}
CG_EXTRA = [(D(2025, 12, 20), 'TH01', '华新水泥', '水泥', -10, None, 420, '退货（受潮）'),
            (D(2026, 1, 25), 'BC01', '河砂石料场', '机制砂', None, None, None, '补差价', 2000)]
CG_BAD = [(D(2026, 3, 31), None, '不存在的供应商', '水泥', 10, None, 450, None), (D(2026, 3, 31), None, '华新水泥', '水泥', 10, 150, 450, None),
          (D(2026, 3, 31), None, '华新水泥', '水泥', 10, None, None, None), (D(2026, 3, 31), None, '华新水泥', '石灰', 10, None, 300, None)]
PD_ROWS = [(D(2025, 11, 30), '水泥', 'COUNT'), (D(2025, 12, 31), '机制砂', 'COUNT'), (D(2026, 1, 31), 'SN01', 'COUNT'),
           (D(2026, 3, 31), '水泥', 'COUNT'), (D(2026, 3, 31), '机制砂', 'COUNT'), (D(2026, 3, 31), '碎石', 'COUNT')]
PD_COUNTS = {}                         # filled below (≈ 账面 × (1 − 损耗))
PD_LOSS = {(D(2025, 11, 30), '水泥'): 0.01, (D(2025, 12, 31), '机制砂'): 0.02, (D(2026, 1, 31), 'SN01'): -0.004,
           (D(2026, 3, 31), '水泥'): 0.008, (D(2026, 3, 31), '机制砂'): 0.015, (D(2026, 3, 31), '碎石'): 0.01}
PD_BAD = [(D(2026, 3, 31), '水泥', 100), (D(2026, 3, 31), '不存在的材料', 10)]
CY_PLAN = {  # vehicle → [(trips, vol, km, fuel)] by month; driver from 车辆 unless typed
    '罐车01': [(55, 620, 2500, 900), (60, 680, 2700, 960), (62, 700, 2800, 1000), (50, 560, 2300, 820), (40, 450, 1900, 700), (58, 650, 2600, 930)],
    '罐车02': [(50, 580, 2300, 840), (55, 630, 2500, 900), (57, 650, 2600, 920), (45, 520, 2100, 760), (38, 430, 1800, 650), (52, 600, 2400, 860)],
    '罐车03': [None, None, None, (40, 520, 2000, 720), (35, 470, 1800, 650), (45, 600, 2200, 790)],
    '外雇罐车A': [(20, 240, 1000, None), (25, 300, 1200, None), (25, 300, 1200, None), (20, 240, 950, None), (15, 180, 700, None), (20, 240, 1000, None)],
    '泵车01': [None, None, (20, 300, 300, 400), (25, 330, 350, 450), (22, 300, 300, 420), (28, 380, 380, 500)]}
CY_EXTRA = [(D(2026, 2, 1), '罐车01', '王司机', 5, 60, 250, 90, '替班')]
CY_BAD = [(D(2026, 3, 1), '罐车02', None, 1, 10, 50, 20), (D(2026, 3, 1), '不存在的车', None, 1, 10, 50, 20)]
GZ_BONUS = {('张站长', 2025, 12): 3000, ('刘操作员', 2026, 2): 500, ('周业务', 2026, 3): 2000}
GZ_DED = {('李司机', 2026, 1): 200}
GZ_BAD = [(D(2026, 3, 1), '张站长'), (D(2026, 3, 1), '不存在的人')]

ZJ_ROWS = [  # date, acct, memo, inc, out, proj, party, cat, use_in, veh, peer, asset
    (D(2025, 10, 8), None, '股东投入', 200000, None, None, None, '股东投入', None, None, None, None),
    (D(2025, 10, 20), None, '城南花园 工程款', 450000, None, '城南花园', None, None, None, None, None, None),
    (D(2025, 10, 22), None, '市政管廊 工程款', 180000, None, '市政管廊', None, None, None, None, None, None),
    (D(2025, 10, 25), None, '付水泥款', None, 300000, None, '华新水泥', None, None, None, None, None),
    (D(2025, 10, 28), None, '付砂石款', None, 180000, None, '河砂石料场', None, None, None, None, None),
    (D(2025, 11, 5), None, '借款', 300000, None, None, None, '借款、还款', None, None, None, None),
    (D(2025, 11, 10), None, '泵车押金', None, 10000, None, '泵车租赁公司', '押金、借支、往来', None, None, None, None),
    (D(2025, 11, 15), '农行一般户', '锦绣城 工程款', 210000, None, '锦绣城', None, None, None, None, None, None),
    (D(2025, 11, 20), None, '城南花园 工程款', 600000, None, '城南花园', None, None, None, None, None, None),
    (D(2025, 11, 25), None, '付水泥款', None, 450000, None, '华新水泥', None, None, None, None, None),
    (D(2025, 11, 26), None, '付外加剂', None, 80000, None, '外加剂厂', None, None, None, None, None),
    (D(2025, 11, 28), None, '付粉煤灰矿粉', None, 110000, None, '粉煤灰矿粉公司', None, None, None, None, None),
    (D(2025, 12, 5), None, '业务费（厂房扩建）', None, 5000, '厂房扩建', None, '业务费、居间费', None, None, None, None),
    (D(2025, 12, 10), '承兑汇票', '收承兑汇票', 600000, None, '城南花园', None, None, None, None, None, None),
    (D(2025, 12, 15), None, '付泵车首付', None, 500000, None, None, None, None, None, None, 'GD04'),
    (D(2025, 12, 18), None, '滨江大道 工程款', 360000, None, '滨江大道', None, None, None, None, None, None),
    (D(2025, 12, 20), '农行一般户', '转公户', None, 100000, None, None, None, None, None, '公户（基本户）', None),
    (D(2025, 12, 28), None, '付砂石款', None, 360000, None, '河砂石料场', None, None, None, None, None),
    (D(2026, 1, 5), None, '买罐车03', None, 450000, None, None, None, None, None, None, 'GD06'),
    (D(2026, 1, 8), None, '外租泵车（滨江大道）', None, 8000, '滨江大道', '泵车租赁公司', '外租泵车', None, None, None, None),
    (D(2026, 1, 10), None, '所得税', None, 10000, None, None, '所得税', None, None, None, None),
    (D(2026, 1, 12), None, '环保改造首付', None, 30000, None, None, None, None, None, None, 'TX02'),
    (D(2026, 1, 15), '承兑汇票', '背书给华新水泥', None, 450000, None, '华新水泥', None, None, None, None, None),
    (D(2026, 1, 18), None, '政府补贴', 20000, None, None, None, '政府补贴', None, None, None, None),
    (D(2026, 1, 20), None, '厂房扩建 工程款', 240000, None, '厂房扩建', None, None, None, None, None, None),
    (D(2026, 1, 25), None, '城南花园 工程款', 540000, None, '城南花园', None, None, None, None, None, None),
    (D(2026, 1, 28), None, '付水泥款', None, 480000, None, '华新水泥', None, None, None, None, None),
    (D(2026, 2, 10), None, '锦绣城 工程款', 270000, None, '锦绣城', None, None, None, None, None, None),
    (D(2026, 2, 15), None, '付泵车二期款', None, 300000, None, None, None, None, None, None, 'GD04'),
    (D(2026, 2, 18), None, '卖办公用车', 40000, None, None, None, None, None, None, None, 'GD05'),
    (D(2026, 2, 20), '承兑汇票', '汇票贴现', None, 150000, None, None, None, None, None, '公户（基本户）', None),
    (D(2026, 2, 20), None, '贴现利息', None, 2400, None, None, '票据贴现利息', None, None, None, None),
    (D(2026, 2, 22), None, '卖废料', 3000, None, None, None, '卖废料、余料', None, None, None, None),
    (D(2026, 2, 25), None, '市政管廊 工程款', 300000, None, '市政管廊', None, None, None, None, None, None),
    (D(2026, 2, 26), None, '付砂石款', None, 300000, None, '河砂石料场', None, None, None, None, None),
    (D(2026, 3, 5), None, '还借款', None, 100000, None, None, '借款、还款', None, None, None, None),
    (D(2026, 3, 8), '老板个人卡', '招待费（老板付）', None, 3000, None, None, '招待费', None, None, None, None),
    (D(2026, 3, 10), None, '甲建设集团 工程款（没分工地）', 300000, None, None, '甲建设集团', None, None, None, None, None),
    (D(2026, 3, 12), None, '丁施工队退款', None, 2000, '厂房扩建', '丁施工队', None, None, None, None, None),
    (D(2026, 3, 15), None, '股东取款', None, 30000, None, None, '股东取款、分红', None, None, None, None),
    (D(2026, 3, 20), None, '抵债房卖掉', 250000, None, None, None, '抵债房产变现', None, None, None, None),
    (D(2026, 3, 22), None, '罚款', None, 1000, None, None, '罚款、赔偿', None, None, None, None),
    (D(2026, 3, 25), None, '滨江大道 工程款', 450000, None, '滨江大道', None, None, None, None, None, None),
    (D(2026, 3, 28), None, '付外加剂', None, 150000, None, '外加剂厂', None, None, None, None, None),
    (D(2026, 3, 30), None, '付水泥款', None, 600000, None, '华新水泥', None, None, None, None, None),
    (D(2025, 12, 28), None, '城南花园 工程款', 400000, None, '城南花园', None, None, None, None, None, None),
    (D(2026, 1, 3), None, '锦绣城 工程款', 300000, None, '锦绣城', None, None, None, None, None, None),
    (D(2026, 2, 5), None, '滨江大道 工程款', 400000, None, '滨江大道', None, None, None, None, None, None),
    (D(2026, 3, 5), '农行一般户', '厂房扩建 工程款', 200000, None, '厂房扩建', None, None, None, None, None, None),
]
for (y, m) in MONTHS:
    e = mend(y, m)
    ZJ_ROWS += [
        (D(y, m, 12), None, f'{m}月电费', None, 'FY电费', None, '供电局', None, None, None, None, None),
        (D(y, m, 14), None, f'罐车01加油', None, 7000 + 100 * m, None, None, '罐车油费', None, '罐车01', None, None),
        (D(y, m, 14), None, f'罐车02加油', None, 6500 + 100 * m, None, None, '罐车油费', None, '罐车02', None, None),
        (D(y, m, 16), '现金', f'{m}月路桥费', None, 1200, None, None, '路桥费', None, None, None, None),
        (D(y, m, 26), None, '办公费', None, 1500, None, None, '办公费', None, None, None, None),
        (D(y, m, 27), None, '借款利息', None, 1500 if (y, m) != (2025, 10) else 0, None, None, '借款利息', None, None, None, None),
        (D(y, m, 28), None, '内部转现金', None, 10000, None, None, None, None, None, '现金', None),
        (e, None, '银行手续费', None, 60, None, None, '银行手续费', None, None, None, None),
        (D(y, m, 10), None, f'发{m - 1 if m > 1 else 12}月工资', None, ('WAGE', y, m), None, None, '发工资', None, None, None, None),
        (D(y, m, 10), None, f'缴{m - 1 if m > 1 else 12}月社保个税', None, ('WH', y, m), None, None, '缴社保、个税', None, None, None, None),
    ]
    if (y, m) in ((2026, 1), (2026, 3)):
        ZJ_ROWS.append((D(y, m, 21), None, '泵车加油', None, 4000, None, None, '泵车油费', None, '泵车01', None, None))
    if (y, m) == (2025, 12):
        ZJ_ROWS.append((D(y, m, 22), None, '罐车01换轮胎', None, 6000, None, '修理厂', '罐车维修', None, '罐车01', None, None))
    if m in (1, 3) and y == 2026:
        ZJ_ROWS.append((D(y, m, 29), None, '税费', None, 12000, None, None, '税费', None, None, None, None))
ZJ_BAD = [(D(2026, 3, 31), None, '不知道是什么', None, 1000, None, None, None, None, None, None, None),
          (D(2026, 3, 31), None, '不认识的工地', 5000, None, '不存在的工地', None, None, None, None, None, None),
          (D(2026, 3, 31), None, '付了没选单位', None, 500, None, None, '付材料款', None, None, None, None),
          (D(2026, 3, 31), None, '内部转账没对方', None, 300, None, None, '内部转账', None, None, None, None),
          (D(2026, 3, 31), None, '中心不对', None, 300, None, None, '电费', '隔壁站', None, None, None),
          (D(2026, 3, 31), None, '车号不对', None, 200, None, None, '罐车油费', None, '罐车99', None, None)]
FY_ROWS = [  # date, cat, amt, party, use_in, veh, proj, months, start, memo
    (D(2025, 11, 1), '罐车保险', 24000, '保险公司', None, '罐车01', None, 12, None, '罐车01 一年保险'),
    (D(2025, 11, 1), '罐车保险', 24000, '保险公司', None, '罐车02', None, 12, None, '罐车02 一年保险'),
    (D(2026, 1, 10), '泵车保险', 18000, '保险公司', None, '泵车01', None, 12, None, '泵车一年保险'),
    (D(2026, 1, 20), '搅拌站维修', 4500, '修理厂', None, None, None, None, None, '配料机维修'),
    (D(2026, 2, 12), '外租泵车', 6000, '泵车租赁公司', None, None, '厂房扩建', None, None, '厂房扩建租泵'),
    (D(2026, 3, 31), '罐车维修', 3000, '修理厂', None, '罐车02', None, None, D(2026, 3, 1), '罐车02 修离合'),
]
for (y, m) in MONTHS:
    FY_ROWS.append((mend(y, m), '电费', 20000 + 1000 * (m % 5), '供电局', None, None, None, None, None, f'{m}月电费'))
    FY_ROWS.append((mend(y, m), '外雇罐车运费', 9000 + 500 * (m % 3), '外雇车队', None, '外雇罐车A', None, None, None, f'{m}月外雇车运费'))
FY_BAD = [(D(2026, 3, 31), '外租泵车', 900, '泵车租赁公司', None, None, '滨江大道', 3, None, None),
          (D(2026, 3, 31), '发工资', 100, None, None, None, None, None, None, None)]
TZ_ROWS = [  # date, proj, type, amt, party, what
    (D(2025, 12, 31), '城南花园', '方量差', 3700, None, None), (D(2026, 1, 31), '滨江大道', '价差', -2000, None, None),
    (D(2026, 2, 28), '锦绣城', '折让', 5000, None, None), (D(2026, 2, 15), '厂房扩建', '以房抵款', 300000, None, '工业园宿舍 3 套'),
    (D(2026, 3, 10), '城南花园', '以物抵款', 60000, None, '车位 2 个'), (D(2026, 3, 25), None, '抵债资产减值', 50000, None, '宿舍卖亏了'),
    (D(2026, 3, 30), None, '抵债资产抵付供应商', 60000, '华新水泥', '车位 2 个'), (D(2026, 3, 31), '市政管廊', '坏账核销', 8000, None, None)]
TZ_BAD = [(D(2026, 3, 31), None, '折让', 100, None, None), (D(2026, 3, 31), '锦绣城', '打折', 100, None, None)]
QC_ROWS = [('应付职工薪酬', 60000), ('代扣社保个税', 8000), ('借款', 300000), ('其他应付', 20000), ('实收资本', 3000000)]


def put_row(ws, r, cmap, keys, vals):
    for k, v in zip(keys, vals):
        if v is not None:
            ws[f'{cmap[k]}{r}'] = v


def fh_rows(clean):
    out = []
    for mi, (y, m) in enumerate(MONTHS, 1):
        for day in FH_DAYS:
            for (p, g, pm, part, vols) in FH_PLAN:
                v = vols[mi - 1]
                if v is None:
                    continue
                d = D(y, m, day)
                row = dict(date=d, no=f'FH{y % 100:02d}{m:02d}{day:02d}', proj=p, prod=g, part=part, pump=pm, trips=-(-v // 12), vol=v)
                row.update(FH_TWEAK.get((p, g, mi, day), {}))
                out.append(row)
    for (d, no, p, g, part, pm, t, v, note_) in FH_EXTRA:
        out.append(dict(date=d, no=no, proj=p, prod=g, part=part, pump=pm, trips=t, vol=v, note=note_))
    out.sort(key=lambda x: x['date'])
    if not clean:
        for (d, no, p, g, part, pm, t, v, note_) in FH_BAD:
            out.append(dict(date=d, no=no, proj=p, prod=g, part=part, pump=pm, trips=t, vol=v, note=note_))
    return out


def cg_rows(clean):
    out = []
    for mi, (y, m) in enumerate(MONTHS, 1):
        for (mat, sup, months) in CG_PLAN:
            for (day, q, pr) in months[mi - 1]:
                out.append(dict(date=D(y, m, day), no=f'BD{y % 100:02d}{m:02d}{day:02d}', sup=sup, item=mat, qty=q, deduct=CG_DEDUCT.get(mat),
                                price=pr))
    for (d, no, sup, mat, q, de, pr, note_, *amt) in CG_EXTRA:
        x = dict(date=d, no=no, sup=sup, item=mat, qty=q, deduct=de, price=pr, note=note_)
        if amt:
            x['amt'] = amt[0]
        out.append(x)
    out.sort(key=lambda x: x['date'])
    if not clean:
        for (d, no, sup, mat, q, de, pr, note_) in CG_BAD:
            out.append(dict(date=d, no=no, sup=sup, item=mat, qty=q, deduct=de, price=pr, note=note_))
    return out


def cy_rows(clean):
    out = []
    for mi, (y, m) in enumerate(MONTHS, 1):
        for veh, plan in CY_PLAN.items():
            x = plan[mi - 1]
            if x:
                out.append(dict(month=D(y, m, 1), veh=veh, trips=x[0], vol=x[1], km=x[2], fuel=x[3]))
    for (d, veh, drv, t, v, k, fu, note_) in CY_EXTRA:
        out.append(dict(month=d, veh=veh, drv=drv, trips=t, vol=v, km=k, fuel=fu, note=note_))
    if not clean:
        for (d, veh, drv, t, v, k, fu) in CY_BAD:
            out.append(dict(month=d, veh=veh, drv=drv, trips=t, vol=v, km=k, fuel=fu))
    return out


def gz_rows(clean):
    out = []
    for (y, m) in MONTHS:
        for e in EMPS:
            out.append(dict(month=D(y, m, 1), emp=e[0], bonus=GZ_BONUS.get((e[0], y, m)), ded=GZ_DED.get((e[0], y, m))))
    if not clean:
        for (d, n_) in GZ_BAD:
            out.append(dict(month=d, emp=n_))
    return out


def fill_entry(wb, tr_basis=None):
    clean = CLEAN[0]
    import tmodelst
    j = wb[JC]
    j[f'B{SET["name"]}'] = TITLE
    j[f'B{SET["open"]}'] = OPEN
    if tr_basis:
        j[f'B{SET["tr_basis"]}'] = tr_basis
    for rr in range(ACC0, ACC1 + 1):
        for k in ('name', 'type', 'open', 'note'):
            j[f'{ACCc[k]}{rr}'] = None
    for i, (n_, t, o, note_) in enumerate(ACCS):
        rr = ACC0 + i
        j[f'{ACCc["name"]}{rr}'], j[f'{ACCc["type"]}{rr}'], j[f'{ACCc["open"]}{rr}'], j[f'{ACCc["note"]}{rr}'] = n_, t, o, note_
    ws = wb[DW]
    for i, p in enumerate(PARTIES):
        put_row(ws, R0 + i, DWc, ['name', 'type', 'ap0', 'o0'], p)
    if not clean:
        put_row(ws, R0 + len(PARTIES), DWc, ['name', 'type'], ('华新水泥', '供应商'))
        put_row(ws, R0 + len(PARTIES) + 1, DWc, ['name', 'type'], ('没类型的单位', None))
    ws = wb[XM]
    for i, p in enumerate(PROJECTS):
        put_row(ws, R0 + i, XMc, ['name', 'cust', 'addr', 'km', 'ratio', 'days', 'limit', 'ar0', 'pre', 'state', 'over'], p)
    if not clean:
        put_row(ws, R0 + len(PROJECTS), XMc, ['name', 'cust'], ('没客户的工地', '不存在的客户'))
    ws = wb[JG]
    for i, p in enumerate(PRICES + ([] if clean else PRICES_BAD)):
        put_row(ws, R0 + i, JGc, ['date', 'proj', 'item', 'price'], p)
    ws = wb[ML]
    for r in range(R0, ML1 + 1):
        n_ = ws[f'{MLc["name"]}{r}'].value
        if n_ in ML_SET:
            put_row(ws, r, MLc, ['code', 'unit', 'punit', 'conv', 'kgu', 'q0', 'a0'], ML_SET[n_])
    if not clean:
        last = max(r for r in range(R0, ML1 + 1) if ws[f'{MLc["name"]}{r}'].value)
        put_row(ws, last + 1, MLc, ['name', 'cat', 'unit'], ('河砂', '砂', '方'))
    ws = wb[PB]
    ws[f'{PBc["m7"]}3'] = '水'
    for r in range(R0, PB1 + 1):
        if ws[f'{PBc["name"]}{r}'].value:
            ws[f'{PBc["m7"]}{r}'] = PB_WATER
    if not clean:
        last = max(r for r in range(R0, PB1 + 1) if ws[f'{PBc["name"]}{r}'].value)
        put_row(ws, last + 1, PBc, ['name', 'price', 'm1'], ('C30', 400, 300))
    ws = wb[CLV]
    for i, v in enumerate(VEHICLES):
        put_row(ws, R0 + i, CLc, ['no', 'kind', 'own', 'cap', 'vendor', 'drv'], v)
    ws = wb[YG]
    for i, e in enumerate(EMPS):
        put_row(ws, R0 + i, YGc, ['name', 'post', 'use', 'pmode', 'prate', 'base', 'allow', 'soc_p', 'soc_c'], e)
    ws = wb[GZC]
    for i, a in enumerate(FAS):
        put_row(ws, R0 + i, GDc, ['no', 'name', 'kind', 'use', 'veh', 'buy', 'cost', 'pre', 'disp', 'damt'], a)
    ws = wb[TX]
    for i, t in enumerate(TXS):
        put_row(ws, R0 + i, TXc, ['no', 'name', 'use', 'cost', 'start', 'months', 'pre'], t)
    ws = wb[FH]
    for i, x in enumerate(fh_rows(clean)):
        for k, v in x.items():
            if v is not None:
                ws[f'{FHc[k]}{R0 + i}'] = v
    ws = wb[CG]
    for i, x in enumerate(cg_rows(clean)):
        for k, v in x.items():
            if v is not None:
                ws[f'{CGc[k]}{R0 + i}'] = v
    ws = wb[PD]
    counts = tmodelst.pd_counts()
    rows = [(d, it, counts[(d, it)]) for (d, it, _) in PD_ROWS] + ([] if clean else PD_BAD)
    for i, row in enumerate(rows):
        put_row(ws, R0 + i, PDc, ['date', 'item', 'count'], row)
    ws = wb[CY]
    for i, x in enumerate(cy_rows(clean)):
        for k, v in x.items():
            if v is not None:
                ws[f'{CYc[k]}{R0 + i}'] = v
    ws = wb[GZ]
    for i, x in enumerate(gz_rows(clean)):
        for k, v in x.items():
            if v is not None:
                ws[f'{GZc[k]}{R0 + i}'] = v
    ws = wb[ZJ]
    for i, row in enumerate(zj_rows(clean)):
        put_row(ws, R0 + i, ZJc, ['date', 'acct', 'memo', 'inc', 'out', 'proj', 'party', 'cat', 'use_in', 'veh', 'peer', 'asset'], row)
    ws = wb[FY]
    for i, row in enumerate(FY_ROWS + ([] if clean else FY_BAD)):
        put_row(ws, R0 + i, FYc, ['date', 'cat', 'amt', 'party', 'use_in', 'veh', 'proj', 'months', 'start', 'memo'], row)
    ws = wb[TZ]
    for i, row in enumerate(TZ_ROWS + ([] if clean else TZ_BAD)):
        put_row(ws, R0 + i, TZc, ['date', 'proj', 'type', 'amt', 'party', 'what'], row)
    ws = wb[QC]
    for r in range(R0, QC1 + 1):
        ws[f'{QCc["item"]}{r}'] = None
    for i, (it, amt) in enumerate(QC_ROWS):
        put_row(ws, R0 + i, QCc, ['item', 'amt'], (it, amt))


def zj_rows(clean):
    """资金流水 rows in date order; wages / withholding / electricity are the amounts the model works out"""
    import tmodelst
    out = []
    for row in sorted(ZJ_ROWS, key=lambda x: x[0]) + ([] if clean else ZJ_BAD):
        row = list(row)
        if isinstance(row[4], tuple):
            kind, y, m = row[4]
            py, pm_ = (y, m - 1) if m > 1 else (y - 1, 12)
            if D(py, pm_, 1) < OPEN:                     # 开账前的工资＝期初余额
                row[4] = dict(QC_ROWS)['应付职工薪酬' if kind == 'WAGE' else '代扣社保个税']
            else:
                row[4] = tmodelst.wage_total(kind, py, pm_)
        elif row[4] == 'FY电费':
            y, m = row[0].year, row[0].month
            py, pm_ = (y, m - 1) if m > 1 else (y - 1, 12)
            amt = [x[2] for x in FY_ROWS if x[1] == '电费' and (x[0].year, x[0].month) == (py, pm_)]
            row[4] = amt[0] if amt else 0
        if row[4] == 0 and row[3] is None:
            continue
        out.append(tuple(row))
    return out
