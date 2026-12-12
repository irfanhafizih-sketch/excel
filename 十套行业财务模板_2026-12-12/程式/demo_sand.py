"""07 砂石（自产自销）示范版的资料（模拟的半年帐：开账 2026-08-01，8 月～次年 1 月）：周一到周六开采、破碎、筛分，每天产出机制砂、
碎石 1-2、碎石 2-4、石粉，领用柴油、锤头衬板；卖给两个搅拌站、工地、路基工程队、零散客户；电费、爆破费每月账单，资源税按月交。"""
from dfill import d
import demo_prod

OPEN = d(2026, 8, 1)
END = d(2027, 1, 31)

ITEMS = [  # code, name, spec, unit, cat, kind, coef, q0 (成品料场, 辅料仓), cost, sell, safe, decimals, pack
    ('FL-CY', '柴油', '0号', '升', '油料', '原料', 1, (0, 8000), 7.4, 0, 4000, 0, 5000),
    ('FL-NM', '锤头衬板', '高锰钢', 'kg', '耐磨件', '原料', 1, (0, 2000), 16.0, 0, 800, 1, 1000),
    ('CP-JZS', '机制砂', '0-5mm', '吨', '机制砂', '产品', 1.2, (6000, 0), 21.0, 55.0, 0, 2, 0),
    ('CP-SS12', '碎石1-2', '10-20mm', '吨', '碎石', '产品', 1, (4000, 0), 18.0, 50.0, 0, 2, 0),
    ('CP-SS24', '碎石2-4', '20-40mm', '吨', '碎石', '产品', 0.9, (3000, 0), 16.0, 46.0, 0, 2, 0),
    ('CP-SF', '石粉', '0-3mm', '吨', '石粉', '产品', 0.3, (1500, 0), 5.5, 18.0, 0, 2, 0),
]

UNITS = [  # name, type, inv, ch, term, ar0, ap0, or0, op0, ni0, nr0, note
    ('零散客户', '客户', '否', '零散客户', None, None, None, None, None, None, None, '当场付钱的零散客户'),
    ('恒通油品经销部', '供应商', '是', None, 30, None, 59200, None, None, None, None, '柴油，月底对账开票'),
    ('耐磨材料厂', '供应商', '是', None, 30, None, None, None, None, None, None, '锤头、衬板'),
    ('供电局', '供应商', '否', None, None, None, None, None, None, None, None, '破碎筛分的电费，每月账单'),
    ('安达爆破公司', '供应商', '是', None, None, None, None, None, None, None, None, '爆破服务，每月按方量结算'),
    ('城建混凝土搅拌站', '客户', '是', '搅拌站', 45, 286000, None, None, None, None, None, '每天拉料，每月对账开票'),
    ('宏伟商砼', '客户', '是', '搅拌站', 30, None, None, None, None, None, None, '每月对账开票'),
    ('城东安置房工地', '客户', '否', '工地', 60, 96000, None, None, None, None, None, '工地'),
    ('路基工程队', '客户', '否', '工地', 30, None, None, None, None, None, None, '石粉做路基'),
    ('自然资源局', '其他', '否', None, None, None, None, 300000, None, None, None, '矿山地质环境治理保证金'),
    ('张建国', '员工', '否', None, None, None, None, None, None, None, None, '矿长'),
    ('李卫东', '员工', '否', None, None, None, None, None, None, None, None, '过磅、销售'),
]

ACCOUNTS = [('对公户', 1, '银行公户', 900000), ('现金', 1, '现金', 20000), ('微信', 1, '微信', 5000), ('老板个人卡', 1, '个人卡', 0)]

SPEC = dict(
    open=OPEN, end=END, seed=20261215, locs=['成品料场', '辅料仓'],
    settings=dict(name='青山砂石', open=OPEN, term=30, retail='零散客户', loc_buy='辅料仓', loc_mat='辅料仓', loc_out='成品料场'),
    accounts=ACCOUNTS, items=ITEMS, units=UNITS,
    home={'原料': '辅料仓', '包材': '辅料仓', '产品': '成品料场', '商品': '成品料场'},
    supplier={'FL-CY': '恒通油品经销部', 'FL-NM': '耐磨材料厂'},
    sup_inv={'恒通油品经销部': ('数电专票', 0.13), '耐磨材料厂': ('数电专票', 0.13), '安达爆破公司': ('数电专票', 0.06)},
    pay_cat='材料付款', pay_day=10, pay_acc='对公户',
    plan=[
        dict(days={0, 1, 2, 3, 4, 5}, base=(500, 800, 10), out=[('CP-JZS', 0.40), ('CP-SS12', 0.25), ('CP-SS24', 0.20), ('CP-SF', 0.11)],
             prefix='SC', mats={'FL-CY': 0.38, 'FL-NM': 0.08}),
    ],
    sales=[
        dict(unit='城建混凝土搅拌站', ch='搅拌站', days={0, 2, 4}, items=['CP-JZS'], qty=(200, 300, 10), pf=(0.97, 1.0), pay=45, acc='对公户',
             inv=True, no='CJ'),
        dict(unit='城建混凝土搅拌站', ch='搅拌站', days={1, 3, 5}, items=['CP-SS12'], qty=(150, 210, 10), pf=(0.97, 1.0), pay=45,
             acc='对公户', inv=True, no='CJ'),
        dict(unit='城建混凝土搅拌站', ch='搅拌站', days={2, 5}, items=['CP-SS24'], qty=(140, 190, 10), pf=(0.97, 1.0), pay=45,
             acc='对公户', inv=True, no='CJ'),
        dict(unit='宏伟商砼', ch='搅拌站', days={0, 3}, items=['CP-JZS'], qty=(180, 240, 10), pf=(0.97, 1.0), pay=30, acc='对公户',
             inv=True, no='HW'),
        dict(unit='宏伟商砼', ch='搅拌站', days={1, 4}, items=['CP-SS12'], qty=(130, 170, 10), pf=(0.97, 1.0), pay=30, acc='对公户',
             inv=True, no='HW'),
        dict(unit='宏伟商砼', ch='搅拌站', days={2}, items=['CP-SS24'], qty=(200, 260, 10), pf=(0.97, 1.0), pay=30, acc='对公户',
             inv=True, no='HW'),
        dict(unit='城东安置房工地', ch='工地', days={1, 4}, items=['CP-JZS'], qty=(100, 160, 10), pf=(1.0, 1.02), pay=60, acc='对公户',
             no='CD'),
        dict(unit='城东安置房工地', ch='工地', days={4}, items=['CP-SS24'], qty=(100, 150, 10), pf=(1.0, 1.02), pay=60, acc='对公户',
             no='CD'),
        dict(unit='路基工程队', ch='工地', days={2}, items=['CP-SF'], qty=(300, 450, 10), pf=(1.0, 1.0), pay=30, acc='对公户', no='LJ'),
        dict(unit='零散客户', ch='零散客户', days={5}, items=['CP-JZS', 'CP-SS12', 'CP-SF'], k=3, qty=(20, 60, 5), pf=(1.05, 1.1),
             cash=True, acc='微信', memo='零散客户收款', no='LS'),
    ],
    bills=[('车间电费', '供电局', (32000, 42000, 1), 8, '对公户', '{m}月电费'),
           ('爆破费', '安达爆破公司', (26000, 34000, 1), 12, '对公户', '{m}月爆破费')],
    monthly=[
        (10, '对公户', '生产工人工资', 86000, '{pm}月矿山工资', True),
        (10, '对公户', '销售人员工资', 8000, '{pm}月过磅销售工资', True),
        (10, '对公户', '管理人员工资', 16000, '{pm}月管理工资', True),
        (15, '对公户', '社保', 14200, '社保', False),
        (15, '对公户', '资源税', (26000, 34000, 1), '{m}月资源税', False),
        (20, '对公户', '设备维修', (4000, 9000, 1), '破碎机、装载机保养', False),
        (22, '现金', '环保降尘', (1500, 3000, 1), '洒水车、喷淋', False),
        (18, '现金', '安全费用', (800, 2000, 1), '劳保、安全培训', False),
        (16, '现金', '办公费', (300, 700, 1), '办公用品', False),
        (26, '现金', '业务招待费', (800, 2500, 1), '客户招待', False),
        (28, '对公户', '银行手续费', (30, 90, 0.01), '手续费', False),
        (15, '对公户', '税金及附加', {10: 38000, 1: 42000}, '季度增值税及附加', False),
    ],
    once=[
        (d(2026, 10, 20), '对公户', -130000, '购置资产', None, '买洗砂机（首付）', {'asset': 'GD-009'}),
        (d(2026, 11, 20), '对公户', -130000, '购置资产', None, '买洗砂机（尾款）', {'asset': 'GD-009'}),
        (d(2026, 9, 12), '现金', -2000, '员工借支', '李卫东', '李卫东借支'),
        (d(2026, 10, 12), '现金', 2000, '员工借支', '李卫东', '李卫东还借支'),
        (d(2026, 12, 16), '现金', 1850, '其他收入', None, '卖旧锤头衬板（废钢）'),
        (d(2026, 9, 30), '对公户', 210.4, '利息收入', None, '存款利息'),
        (d(2026, 12, 21), '对公户', 266.8, '利息收入', None, '存款利息'),
        (d(2027, 1, 18), '对公户', -200000, '老板取款', None, '老板拿走'),
    ],
    sweeps={'现金': 20000, '微信': 5000}, sweep_to='对公户', cash_floor=('现金', 10000, 15000),
    loss=[('CP-JZS', '成品料场', 0.003)],
    zc=[dict(code='GD-001', name='采矿权', cat='其他', date=d(2023, 1, 5), cost=3600000, months=120, rate=0, use='生产'),
        dict(code='GD-002', name='颚式破碎机', cat='机器设备', date=d(2023, 3, 15), cost=680000, use='生产'),
        dict(code='GD-003', name='圆锥破碎机、制砂机', cat='机器设备', date=d(2023, 3, 15), cost=920000, use='生产'),
        dict(code='GD-004', name='振动筛、输送带', cat='机器设备', date=d(2023, 3, 15), cost=360000, use='生产'),
        dict(code='GD-005', name='装载机', cat='运输工具', date=d(2024, 5, 10), cost=420000, use='生产'),
        dict(code='GD-006', name='挖掘机', cat='机器设备', date=d(2024, 5, 10), cost=780000, use='生产'),
        dict(code='GD-007', name='地磅', cat='机器设备', date=d(2023, 3, 15), cost=65000, use='销售'),
        dict(code='GD-008', name='办公板房', cat='房屋建筑', date=d(2023, 3, 1), cost=120000, use='管理'),
        dict(code='GD-009', name='洗砂机', cat='机器设备', date=d(2026, 10, 20), cost=260000, use='生产')],
    qc=[dict(item='实收资本', amt=6000000)],
)


def book():
    from ind_sand import CFG
    return demo_prod.book(SPEC, CFG)[0]


def fill(wb):
    from tbook import fill_book
    fill_book(wb, book())


def fill_report(wb):
    wb['往来对账单']['B3'] = '城建混凝土搅拌站'
