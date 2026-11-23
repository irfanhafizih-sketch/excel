"""Fake data for the A089 tests (test89.py) and for 示范/ (--pair --clean). 开账 2025-10-01, six months (2025-10 … 2026-03):
two 过票商业 with their fee rules (沧县药材 like hers, 承德润华 with 纸张费 and 底价过票费), 江明生物 (自营), 张恒春直发, a 商业 bill
for some months, 价格调整, customers with each 结算, 业务员 (高开返点 with 提成 from the 事业部 or their own, 底价结算), 后勤;
期初应收 (items with an 业务员 → 暂扣 at 开账, lumps on a 商业 / 业务员 / 往来单位), 期初库存, 期初余额 (every item); 购进 (before
开账 = statistics, returns, 直发 before 开账, explicit price / amount, region), 销售 (every 类型, returns, 快递 by 单据, explicit 单价 /
金额 / 底价, 结算 override, 开票 否, 直发, 调拨), 资金台帐 (every 类型, refunds, 内部转账, before 开账, 待查 cases), 后勤工资, 返利红包,
往来调整 (every 类型), 商业费用, 库存盘点, 任务目标, 发票, 历史数据. clean=False adds rows with mistakes (the red / orange checks).
Products: the test writes its own 商品 list (fits the SMALL capacity of 30)."""
import datetime as dt

from layout89 import *

D = dt.datetime
OPEN = D(2025, 10, 1)
CO_NAME = '示范医药代理（假资料）'

PRODUCTS = [  # name, cost, dj, gh, pack, sup, unit, cat, extra
    dict(name='六味地黄丸', cost=12.5, dj=14.5, gh=19, pack=90, sup='张恒春', unit='盒', cat='药品'),
    dict(name='逍遥丸', cost=12.5, dj=14.5, gh=19, pack=90, sup='张恒春', unit='盒', cat='药品'),
    dict(name='龙胆泻肝丸', cost=10, dj=12.5, gh=17, pack=90, sup='张恒春', unit='盒', cat='药品'),
    dict(name='张恒春丸剂', cost=12.5, dj=14.5, gh=19, pack=90, sup='张恒春', unit='盒', cat='药品'),
    dict(name='复方营养混悬剂400克', cost=95, dj=138, gh=248, pack=16, sup='力健能', unit='桶', cat='药品'),
    dict(name='肝精补血素口服液（无糖）', cost=12, dj=17.9, gh=38, pack=60, sup='今增药业', unit='盒', cat='药品'),
    dict(name='早早孕卡型', cost=0.89, dj=1.2, gh=1.5, pack=500, sup='亿康先达', unit='盒', cat='非药', tc='否'),
    dict(name='兰沙燕木糖醇燕窝', cost=75, dj=95, gh=149, pack=10, sup='北京兰沙燕', unit='盒', cat='非药'),
    dict(name='复方营养混悬剂20克', cost=2.5, dj=3.5, gh=None, pack=500, sup='力健能', unit='袋', cat='药品'),
    dict(name='旧品种', cost=8, dj=10, gh=15, pack=100, sup='张恒春', unit='盒', cat='药品', state='停售'),
]
BIZ = [  # replaces the preset 商业
    dict(name='沧县药材', full='沧县医药药材股份合作公司', type='过票商业', region='沧州', r1=0.02, b1='出库金额', r2=0.01,
         b3='开票金额减进货成本', r3a=0.09, t3=20000, r3b=0.13, r4=0.09, s_inv=0.165, s_noinv=0.035, s_exp='按底价金额',
         e_hi=450, e_mid=225, e_half=0.5),
    dict(name='承德润华', full='承德润华医药有限公司', type='过票商业', region='承德', r1=0.03, b1='进货成本', b3='开票金额减底价',
         r3a=0.13, r3b=0.13, paper=4, s_dj=0.03, s_inv=0.13, s_exp='公司承担'),
    dict(name='冀德', full='冀德沧州医药物流有限公司', type='过票商业', region='沧州', r1=0.02, b1='开票金额', r2=0.01,
         b3='开票金额减进货成本', r3a=0.09, t3=5000, r3b=0.13, r4=0.09, s_inv=0.165, s_noinv=0.035, s_exp='业务员承担'),
    dict(name='江明生物', full='示范自营', type='自营', region='天津'),
    dict(name='张恒春直发', full='安徽张恒春药业股份有限公司', type='厂家直发', sup='张恒春', region=''),
]
PERSONS = [
    dict(name='公司', rtype='公司', dept='直营'),
    dict(name='马一', code='201', dept='天津', rtype='业务员'),
    dict(name='王二', code='202', dept='石家庄', rtype='业务员'),
    dict(name='刘三', code='203', dept='承德', rtype='业务员', mode='底价结算'),
    dict(name='赵四', code='204', dept='唐山', rtype='业务员', tc=0.02),
    dict(name='孙五', code='205', dept='天津', rtype='业务员', state='离职'),
    dict(name='后勤甲', dept='公司', rtype='后勤', post='会计', base=4500, sen=200, ins1=414.4, ins2=103.6, ins3=25.9, ins4=21),
    dict(name='后勤乙', dept='公司', rtype='后勤', post='采购', base=4000, sen=100, ins1=368.36, ins2=92.09, ins3=23.02, ins4=21),
]
CUSTOMERS = [
    dict(name='甲药房', region='天津', sp='马一', ktype='单体药店', days=30),
    dict(name='乙连锁', region='唐山', sp='公司', ktype='连锁', days=60),
    dict(name='丙诊所', region='天津', sp='马一', settle='代收货款', ktype='诊所卫生室'),
    dict(name='丁医药', region='石家庄', sp='王二', ktype='医药公司'),
    dict(name='戊药房', region='承德', sp='刘三', ktype='单体药店'),
    dict(name='己连锁', region='秦皇岛', sp='公司', ktype='连锁', days=90),
    dict(name='庚药店', region='天津', ktype='单体药店'),
    dict(name='辛连锁', region='唐山', sp='赵四', ktype='连锁', days=45),
    dict(name='壬药房', region='石家庄', sp='202', ktype='单体药店'),
]
PARTIES = [('银行', '借款方', '', ''), ('股东甲', '股东', '', ''), ('张三', '个人', '', ''), ('代理X', '代理', '', '')]

T_QA = [  # 期初应收 (开账那天还没回款的)
    dict(date=D(2025, 9, 10), biz='沧县药材', obj='甲药房', sp='马一', prod='六味地黄丸', qty=30, price=19),
    dict(date=D(2025, 9, 20), biz='沧县药材', obj='甲药房', sp='马一', prod='复方营养混悬剂400克', qty=2, price=228, inv='否'),
    dict(date=D(2025, 9, 25), biz='沧县药材', obj='乙连锁', prod='逍遥丸', qty=90, price=14.4),
    dict(date=D(2025, 9, 28), biz='冀德', obj='辛连锁', sp='赵四', prod='复方营养混悬剂400克', qty=16, price=180, dj=135),
    dict(date=D(2025, 9, 30), biz='沧县药材', obj='沧县药材', amt=5000, note='商业代收还没打回来的'),
    dict(date=D(2025, 9, 30), biz='承德润华', obj='刘三', amt=1200.5, note='底价结算还没交'),
    dict(date=D(2025, 9, 30), biz='张恒春直发', obj='张恒春直发', amt=3300),
    dict(date=D(2025, 8, 15), obj='代理X', amt=800),
]
T_QK = [  # 期初库存
    dict(biz='沧县药材', prod='六味地黄丸', qty=500), dict(biz='沧县药材', prod='逍遥丸', qty=300),
    dict(biz='沧县药材', prod='复方营养混悬剂400克', qty=40, price=96), dict(biz='沧县药材', prod='肝精补血素口服液（无糖）', qty=600),
    dict(biz='承德润华', prod='六味地黄丸', qty=200), dict(biz='承德润华', prod='龙胆泻肝丸', qty=100, amt=1050),
    dict(biz='江明生物', prod='兰沙燕木糖醇燕窝', qty=20), dict(biz='冀德', prod='复方营养混悬剂400克', qty=10),
    dict(biz='沧县药材', prod='早早孕卡型', qty=1000),
]
T_QY = [  # 期初余额 (item, obj, amt)
    ('预付货款', '今增药业', 6000), ('应付货款', '张恒春', 30000), ('应付货款', '力健能', 8000), ('应收保证金', '张恒春', 100000),
    ('应收保证金', '力健能', 30000), ('应付保证金', '代理X', 5000), ('应付保证金', '沧县药材', 5000), ('其他应收', '张三', 2000),
    ('其他应收', '', 1000), ('其他应付', '银行', 1500), ('借款', '银行', 200000), ('应付商业费用', '沧县药材', 3600),
    ('应付商业费用', '承德润华', 450), ('应付高开提成', '马一', 2100), ('应付高开提成', '唐山', 800), ('应付工资', '后勤甲', 4135.1),
    ('应付工资', '', 500), ('应返红包', '乙连锁', 600), ('应返红包', '', 300), ('库存商品（无数量）', '江明生物', 2500),
]
ACC_OPEN = {'农行公户': 50000, '招商银行卡': 30000, '微信': 8000, '现金': 1200}


def _sale(date, biz, cus, prod, qty, **kw):
    return dict(date=date, biz=biz, cus=cus, prod=prod, qty=qty, **kw)


def sales():
    s = []
    # 2025-10: 甲药房 one 单据 (底价 ≥450 → 公司担快递), 丙诊所 代收货款, 乙连锁 (公司), 戊药房 (底价结算, 承德), 退货, 赠送
    s += [_sale(D(2025, 10, 8), '沧县药材', '甲药房', '六味地黄丸', 20, price=19, exp=12),
          _sale(D(2025, 10, 8), '沧县药材', '甲药房', '逍遥丸', 10, inv='否'),
          _sale(D(2025, 10, 9), '沧县药材', '丙诊所', '六味地黄丸', 5, price=20, exp=8),
          _sale(D(2025, 10, 12), '沧县药材', '乙连锁', '逍遥丸', 100, price=14.4),
          _sale(D(2025, 10, 15), '承德润华', '戊药房', '六味地黄丸', 30, price=19),
          _sale(D(2025, 10, 18), '沧县药材', '丁医药', '复方营养混悬剂400克', 4, price=228, exp=15),
          _sale(D(2025, 10, 20), '沧县药材', '甲药房', '六味地黄丸', -2, price=19, note='退货'),
          _sale(D(2025, 10, 22), '沧县药材', '乙连锁', '肝精补血素口服液（无糖）', 12, xtype='赠送'),
          _sale(D(2025, 10, 25), '冀德', '辛连锁', '复方营养混悬剂400克', 6, price=180, exp=20),
          _sale(D(2025, 10, 28), '张恒春直发', '己连锁', '张恒春丸剂', 900, price=14.4),
          _sale(D(2025, 10, 30), '江明生物', '己连锁', '兰沙燕木糖醇燕窝', 8)]
    # 2025-11: 快递 各半 (225 ≤ 底价 < 450), 样品, 内购, 活动, 调拨, 结算 override, explicit 金额 and 底价
    s += [_sale(D(2025, 11, 3), '沧县药材', '甲药房', '六味地黄丸', 10, price=19, exp=10),
          _sale(D(2025, 11, 3), '沧县药材', '甲药房', '龙胆泻肝丸', 6, price=17),
          _sale(D(2025, 11, 5), '沧县药材', '庚药店', '逍遥丸', 10, price=18),
          _sale(D(2025, 11, 6), '沧县药材', '丁医药', '肝精补血素口服液（无糖）', 60, price=35, xtype='活动'),
          _sale(D(2025, 11, 8), '沧县药材', '乙连锁', '早早孕卡型', 500, price=1.5, xtype='样品'),
          _sale(D(2025, 11, 9), '沧县药材', '甲药房', '六味地黄丸', 5, sp='公司', xtype='内购', price=14.5),
          _sale(D(2025, 11, 10), '沧县药材', '丙诊所', '逍遥丸', 50, xtype='调拨', tobiz='江明生物'),
          _sale(D(2025, 11, 12), '承德润华', '戊药房', '龙胆泻肝丸', 20, price=16, inv='否'),
          _sale(D(2025, 11, 14), '沧县药材', '辛连锁', '复方营养混悬剂400克', 8, price=180, settle='业务员结算'),
          _sale(D(2025, 11, 16), '沧县药材', '壬药房', '肝精补血素口服液（无糖）', 20, amt=700, dj=17),
          _sale(D(2025, 11, 20), '冀德', '辛连锁', '复方营养混悬剂400克', 10, price=180),
          _sale(D(2025, 11, 25), '张恒春直发', '乙连锁', '张恒春丸剂', 450, amt=6480),
          _sale(D(2025, 11, 28), '沧县药材', '丙诊所', '六味地黄丸', 8, price=19)]
    # 2025-12 … 2026-03
    s += [_sale(D(2025, 12, 2), '沧县药材', '甲药房', '六味地黄丸', 40, price=19, exp=6),
          _sale(D(2025, 12, 4), '沧县药材', '丁医药', '复方营养混悬剂400克', 8, price=218),
          _sale(D(2025, 12, 8), '沧县药材', '乙连锁', '六味地黄丸', 180, price=14.4),
          _sale(D(2025, 12, 12), '承德润华', '戊药房', '六味地黄丸', 50, price=18.5),
          _sale(D(2025, 12, 15), '沧县药材', '辛连锁', '肝精补血素口服液（无糖）', 120, price=23.4),
          _sale(D(2025, 12, 20), '江明生物', '乙连锁', '兰沙燕木糖醇燕窝', 5, price=149),
          _sale(D(2025, 12, 28), '沧县药材', '甲药房', '复方营养混悬剂400克', 1, price=248, exp=12),
          _sale(D(2026, 1, 6), '沧县药材', '甲药房', '六味地黄丸', 30, price=19),
          _sale(D(2026, 1, 9), '沧县药材', '丁医药', '六味地黄丸', 20, price=19),
          _sale(D(2026, 1, 12), '冀德', '辛连锁', '复方营养混悬剂400克', 16, price=180, exp=25),
          _sale(D(2026, 1, 15), '沧县药材', '乙连锁', '逍遥丸', 90, price=14.4),
          _sale(D(2026, 1, 20), '承德润华', '戊药房', '六味地黄丸', 40, price=19),
          _sale(D(2026, 1, 25), '张恒春直发', '己连锁', '张恒春丸剂', 1800, price=14.4),
          _sale(D(2026, 2, 3), '沧县药材', '甲药房', '逍遥丸', 20),
          _sale(D(2026, 2, 16), '沧县药材', '甲药房', '逍遥丸', 20),
          _sale(D(2026, 2, 18), '沧县药材', '丙诊所', '复方营养混悬剂400克', 2, price=240, exp=9),
          _sale(D(2026, 2, 20), '沧县药材', '丁医药', '六味地黄丸', -5, price=19),
          _sale(D(2026, 2, 26), '承德润华', '戊药房', '逍遥丸', 30, price=19),
          _sale(D(2026, 3, 2), '沧县药材', '甲药房', '六味地黄丸', 60, price=19, exp=14),
          _sale(D(2026, 3, 5), '沧县药材', '乙连锁', '六味地黄丸', 270, price=14.4),
          _sale(D(2026, 3, 10), '冀德', '辛连锁', '复方营养混悬剂400克', 32, price=180),
          _sale(D(2026, 3, 18), '沧县药材', '壬药房', '肝精补血素口服液（无糖）', 60, price=33),
          _sale(D(2026, 3, 25), '江明生物', '庚药店', '兰沙燕木糖醇燕窝', 3, price=160)]
    return s


def purchases():
    p = [dict(date=D(2025, 8, 5), sup='张恒春', prod='张恒春丸剂', qty=900, amt=12960, biz='张恒春直发', note='开账以前的直发（统计）'),
         dict(date=D(2025, 9, 12), sup='张恒春', prod='六味地黄丸', qty=900, biz='沧县药材'),
         dict(date=D(2025, 10, 5), sup='张恒春', prod='六味地黄丸', qty=900, biz='沧县药材', terms='账期'),
         dict(date=D(2025, 10, 6), sup='力健能', prod='复方营养混悬剂400克', qty=32, price=95, biz='沧县药材', inv='已开'),
         dict(date=D(2025, 10, 10), sup='今增药业', prod='肝精补血素口服液（无糖）', qty=600, biz='沧县药材'),
         dict(date=D(2025, 11, 2), sup='张恒春', prod='逍遥丸', qty=450, price=12, biz='沧县药材'),
         dict(date=D(2025, 11, 4), sup='力健能', prod='复方营养混悬剂400克', qty=48, biz='冀德', region='唐山'),
         dict(date=D(2025, 11, 20), sup='张恒春', prod='六味地黄丸', qty=270, biz='承德润华'),
         dict(date=D(2025, 12, 1), sup='北京兰沙燕', prod='兰沙燕木糖醇燕窝', qty=30, biz='江明生物'),
         dict(date=D(2025, 12, 10), sup='张恒春', prod='六味地黄丸', qty=-30, biz='沧县药材', note='退货'),
         dict(date=D(2026, 1, 3), sup='张恒春', prod='六味地黄丸', qty=450, price=13, biz='沧县药材'),
         dict(date=D(2026, 1, 8), sup='力健能', prod='复方营养混悬剂400克', qty=16, amt=1500, biz='冀德'),
         dict(date=D(2026, 2, 10), sup='张恒春', prod='逍遥丸', qty=180, biz='承德润华'),
         dict(date=D(2026, 3, 1), sup='张恒春', prod='六味地黄丸', qty=360, biz='沧县药材'),
         dict(date=D(2026, 3, 8), sup='力健能', prod='复方营养混悬剂400克', qty=32, biz='冀德')]
    return p


def cash():
    c = [
        (D(2025, 9, 20), '招商银行卡', '开账以前的回款（统计）', 2000, None, '客户回款', '甲药房', '', ''),
        (D(2025, 10, 3), '招商银行卡', '付张恒春计划款', None, 10000, '付计划款', '张恒春', '', ''),
        (D(2025, 10, 5), '招商银行卡', '手续费', None, 10, '手续费', '', '', ''),
        (D(2025, 10, 9), '微信', '甲药房回款', 600, None, '客户回款', '甲药房', '', ''),
        (D(2025, 10, 10), '招商银行卡', '沧县代收回款', 3000, None, '商业回款', '沧县药材', '', ''),
        (D(2025, 10, 12), '招商银行卡', '刘三交底价款', 1000, None, '业务员交底价款', '刘三', '承德', ''),
        (D(2025, 10, 15), '招商银行卡', '付沧县配送费', None, 3600, '付商业费用', '沧县药材', '', ''),
        (D(2025, 10, 15), '微信', '发马一9月高开', None, 2100, '发高开返点', '马一', '', ''),
        (D(2025, 10, 16), '招商银行卡', '发后勤甲9月工资', None, 4135.1, '发工资', '后勤甲', '', ''),
        (D(2025, 10, 18), '微信', '乙连锁晒单红包', None, 600, '发返利红包', '乙连锁', '', ''),
        (D(2025, 10, 20), '招商银行卡', '快递费', None, 156.5, '快递物流费', '', '公司', ''),
        (D(2025, 10, 22), '微信', '招待', None, 380, '招待费', '', '天津', ''),
        (D(2025, 10, 25), '招商银行卡', '转公户', None, 5000, '内部转账', '', '', '农行公户'),
        (D(2025, 10, 26), '农行公户', '房租', None, 4000, '房租', '', '公司', ''),
        (D(2025, 10, 28), '招商银行卡', '厂家返利', 800, None, '营业返利', '', '', ''),
        (D(2025, 10, 30), '招商银行卡', '还贷款', None, 10000, '借款还款', '银行', '', ''),
        (D(2025, 10, 30), '招商银行卡', '贷款利息', None, 900, '贷款利息', '', '公司', ''),
        (D(2025, 10, 31), '微信', '张三还借支', 1000, None, '备用金借支', '张三', '', ''),
        (D(2025, 11, 2), '招商银行卡', '乙连锁回款', 1296, None, '客户回款', '乙连锁', '', ''),
        (D(2025, 11, 5), '招商银行卡', '收代理X保证金', 2000, None, '下游保证金', '代理X', '', ''),
        (D(2025, 11, 6), '招商银行卡', '付力健能', None, 8000, '付计划款', '力健能', '', ''),
        (D(2025, 11, 8), '招商银行卡', '张恒春直发返利', 2000, None, '厂家直发返利', '张恒春直发', '', ''),
        (D(2025, 11, 10), '微信', '甲药房回款', 500, None, '客户回款', '甲药房', '', ''),
        (D(2025, 11, 12), '招商银行卡', '股东投入', 20000, None, '股东投入提款', '股东甲', '', ''),
        (D(2025, 11, 15), '微信', '发马一10月高开', None, 30, '发高开返点', '马一', '', ''),
        (D(2025, 11, 15), '微信', '发石家庄提成', None, 20, '发提成', '王二', '', ''),
        (D(2025, 11, 18), '招商银行卡', '退甲药房多付的', None, 50, '客户回款', '甲药房', '', ''),
        (D(2025, 11, 20), '招商银行卡', '交给厂家保证金', None, 10000, '上游保证金', '今增药业', '', ''),
        (D(2025, 11, 25), '招商银行卡', '辛连锁回款', 2880, None, '客户回款', '辛连锁', '', ''),
        (D(2025, 11, 26), '现金', '不知道的收入', 66, None, '', '', '', ''),
        (D(2025, 11, 27), '招商银行卡', '付款没写对象', None, 300, '付计划款', '', '', ''),
        (D(2025, 11, 28), '招商银行卡', '对象类型不对', None, 100, '付商业费用', '甲药房', '', ''),
        (D(2025, 11, 29), '微信', '转账没写对方', None, 200, '内部转账', '', '', ''),
        (D(2025, 12, 3), '招商银行卡', '丁医药回款', 912, None, '客户回款', '丁医药', '', ''),
        (D(2025, 12, 5), '招商银行卡', '辛连锁业务员交的', 1500, None, '客户回款', '赵四', '', ''),
        (D(2025, 12, 10), '招商银行卡', '戊药房底价款', 450, None, '业务员交底价款', '刘三', '承德', ''),
        (D(2025, 12, 12), '招商银行卡', '付冀德配送费', None, 500, '付商业费用', '冀德', '', ''),
        (D(2025, 12, 15), '招商银行卡', '发后勤工资', None, 3000, '发工资', '后勤乙', '', ''),
        (D(2025, 12, 18), '微信', '借款给张三', None, 1500, '备用金借支', '张三', '', ''),
        (D(2025, 12, 20), '招商银行卡', '乙连锁回款', 3000, None, '客户回款', '乙连锁', '', ''),
        (D(2025, 12, 28), '招商银行卡', '股东提款', None, 5000, '股东投入提款', '股东甲', '', ''),
        (D(2026, 1, 5), '招商银行卡', '甲药房回款', 1000, None, '客户回款', '甲药房', '', ''),
        (D(2026, 1, 10), '招商银行卡', '付张恒春', None, 20000, '付计划款', '张恒春', '', ''),
        (D(2026, 1, 15), '微信', '发马一高开', None, 100, '发高开返点', '马一', '', ''),
        (D(2026, 1, 18), '微信', '晒单红包（没写连锁）', None, 50, '发返利红包', '', '', ''),
        (D(2026, 1, 20), '招商银行卡', '张恒春直发返利', 1500, None, '厂家直发返利', '张恒春直发', '', ''),
        (D(2026, 1, 22), '农行公户', '税金', None, 88, '税金', '', '公司', ''),
        (D(2026, 1, 28), '招商银行卡', '借款', 50000, None, '借款还款', '银行', '', ''),
        (D(2026, 2, 5), '招商银行卡', '己连锁回款', 6000, None, '客户回款', '己连锁', '', ''),
        (D(2026, 2, 10), '招商银行卡', '冀德代收', 2000, None, '商业回款', '冀德', '', ''),
        (D(2026, 2, 15), '微信', '其他收入', 120, None, '其他收入', '', '', ''),
        (D(2026, 2, 20), '招商银行卡', '退代理X保证金', None, 2000, '下游保证金', '代理X', '', ''),
        (D(2026, 2, 25), '招商银行卡', '车辆费用', None, 650, '车辆费用', '', '公司', ''),
        (D(2026, 3, 3), '招商银行卡', '甲药房回款', 1140, None, '客户回款', '甲药房', '', ''),
        (D(2026, 3, 8), '招商银行卡', '付今增', None, 7000, '付计划款', '今增药业', '', ''),
        (D(2026, 3, 12), '招商银行卡', '壬药房回款', 700, None, '客户回款', '壬药房', '', ''),
        (D(2026, 3, 15), '招商银行卡', '发后勤工资', None, 4000, '发工资', '后勤甲', '', ''),
        (D(2026, 3, 20), '微信', '发红包', None, 150, '发返利红包', '乙连锁', '', ''),
        (D(2026, 3, 28), '招商银行卡', '其他往来', 300, None, '其他往来', '代理X', '', ''),
    ]
    return [dict(date=a, acct=b, memo=m, inc=i, out=o, cat=ct, obj=ob, dept=dp, peer=pe) for a, b, m, i, o, ct, ob, dp, pe in c]


T_GZ = [('2025-10', '后勤甲', {}), ('2025-10', '后勤乙', dict(bonus=500)), ('2025-11', '后勤甲', dict(travel=300, adv=1000)),
      ('2025-11', '后勤乙', {}), ('2025-12', '后勤甲', {}), ('2025-12', '后勤乙', dict(base=4200, oded=50)),
      ('2026-01', '后勤甲', {}), ('2026-02', '后勤甲', dict(oadd=200)), ('2026-03', '后勤甲', {})]
T_HB = [('2025-10', '乙连锁', '逍遥丸', 100, 0.5, None, '林总'), ('2025-11', '乙连锁', '早早孕卡型', 500, 0.1, None, ''),
      ('2025-12', '辛连锁', '肝精补血素口服液（无糖）', 120, 0.5, None, ''), ('2026-01', '乙连锁', '', None, None, 88, ''),
      ('2026-03', '己连锁', '张恒春丸剂', 1800, 0.05, None, '')]
T_TZ = [(D(2025, 11, 30), '甲药房', '客户折让', 20), (D(2025, 12, 31), '庚药店', '坏账核销', 180), (D(2026, 1, 31), '马一', '业务员扣款', 50),
      (D(2026, 2, 28), '赵四', '业务员补发', 30), (D(2026, 2, 28), '沧县药材', '商业费用调整', 66), (D(2026, 3, 31), '张恒春', '厂家返利', 500)]
T_FY = [('2025-11', '沧县药材', dict(f1=80, f2=30, f3=120, f5=15)), ('2026-01', '承德润华', dict(f1=60, f6=8, f7=2))]
T_PD = [(D(2025, 12, 31), '沧县药材', '六味地黄丸', 1700), (D(2026, 3, 31), '冀德', '复方营养混悬剂400克', 1)]
T_RW = [dict(year=2026, otype='公司', metric='销售额', target=200000, pre=0),
      dict(year=2026, otype='厂家', obj='张恒春', metric='进货额', target=100000),
      dict(year=2026, otype='厂家', obj='力健能', metric='进货数量', target=200, prod='复方营养混悬剂400克'),
      dict(year=2026, otype='业务员', obj='马一', metric='销售额', target=5000, pre=100),
      dict(year=2026, otype='客户', obj='乙连锁', metric='销售数量', target=1000, prod='六味地黄丸'),
      dict(year=2026, otype='区域', obj='天津', metric='销售额', target=8000),
      dict(year=2026, otype='商品', obj='六味地黄丸', metric='销售数量', target=1500),
      dict(year=2026, otype='事业部', obj='唐山', metric='销售额', target=20000, region='唐山')]
T_JX = [('沧县药材', D(2025, 10, 20), '张恒春', 'J001', 11250, 1294.25), ('冀德', D(2025, 11, 10), '力健能', 'J002', 4560, None),
      ('沧县药材', D(2026, 1, 5), '张恒春', 'J003', 5850, None)]
T_XX = [('沧县药材', D(2025, 10, 30), '甲药房', 'X001', 380, None), ('沧县药材', D(2025, 11, 30), '乙连锁', 'X002', 1440, 165.66),
      ('冀德', D(2026, 1, 20), '辛连锁', 'X003', 2880, None)]
T_LSM = [('2025-07', 50000, 9000, 6000, 3000), ('2025-08', 52000, 9500, 6100, 3400), ('2025-09', 48000, 8000, 6500, 1500)]
T_LSP = {'sales': 150000, 'mat': 120000, 'dist': 5000, 'rpt': 9000, 'e1': 12000, 'e4': 6000, 'e6': 800}
T_LSK = [('乙连锁', '2025-07', 12000), ('乙连锁', '2025-09', 9000), ('己连锁', '2025-08', 5000), ('甲药房', '2025-09', 800)]
T_JG = [(D(2026, 1, 1), '六味地黄丸', 13, 15, None), (D(2026, 2, 15), '逍遥丸', None, None, 20)]
# clean=False only: the same product twice on one day (the lower row counts, in the 金额 formulas of the entry book and in the report)
EXTRA_JG = [(D(2026, 2, 15), '逍遥丸', None, None, 21)]

# rows with mistakes (clean=False): (sheet, row dict)
BAD = {
    XS: [_sale(D(2025, 9, 30), '沧县药材', '甲药房', '六味地黄丸', 5, price=19, note='开账以前'),
         _sale(D(2025, 12, 9), '沧县药材', '不存在的客户', '六味地黄丸', 5),
         _sale(D(2025, 12, 9), '沧县药材', '甲药房', '不存在的商品', 5),
         _sale(D(2025, 12, 9), '沧县药材', '甲药房', '逍遥丸', 'x'),
         _sale(D(2025, 12, 9), '沧县药材', '甲药房', '逍遥丸', 5, xtype='批发'),
         _sale(D(2025, 12, 9), '沧县药材', '甲药房', '逍遥丸', 5, xtype='调拨'),
         _sale(D(2025, 12, 9), '沧县药材', '甲药房', '逍遥丸', 5, sp='没有这个人'),
         _sale(D(2025, 12, 9), '张恒春直发', '戊药房', '张恒春丸剂', 90),
         _sale(D(2025, 12, 9), '沧县药材', '甲药房', '旧品种', 5, inv='好'),
         _sale(D(2025, 12, 9), '沧县药材', '甲药房', '复方营养混悬剂20克', 10),
         _sale(D(2025, 12, 9), '沧县药材', '甲药房', '六味地黄丸', 5, price=12)],
    GJ: [dict(date=D(2025, 12, 9), sup='没有这个厂家', prod='六味地黄丸', qty=10, biz='沧县药材'),
         dict(date=D(2025, 12, 9), sup='张恒春', prod='六味地黄丸', qty=10, biz='张恒春直发'),
         dict(date=D(2025, 12, 9), sup='力健能', prod='六味地黄丸', qty=10, biz='沧县药材', region='火星')],
    ZJ: [dict(date=D(2025, 12, 9), acct='招商银行卡', memo='收支都填了', inc=10, out=10, cat='手续费'),
         dict(date=D(2025, 12, 9), acct='不存在的账户', memo='账户不对', out=10, cat='手续费'),
         dict(date=D(2025, 12, 9), acct='微信', memo='费用没选项目', out=33, cat='新加的费用'),
         dict(date=D(2025, 12, 10), acct='现金', memo='转给自己', out=50, cat='内部转账', peer='现金'),
         dict(date=D(2025, 12, 10), acct='现金', memo='对方账户不对', out=60, cat='内部转账', peer='不存在的账户'),
         dict(date=D(2025, 12, 10), acct='现金', memo='转农行', inc=None, out=70, cat='内部转账', peer=' 农行公户 ')],
    GZ: [dict(month='2025-10', name='后勤甲'), dict(month='2025-09', name='后勤乙')],
    TZ: [dict(date=D(2025, 12, 9), obj='甲药房', atype='业务员扣款', amt=10)],
}


def _rows(ws, cmap, rows, r0=R0):
    for i, row in enumerate(rows):
        for k, v in row.items():
            if k in cmap and v is not None and v != '':
                ws[f'{cmap[k]}{r0 + i}'] = v


def _clear(ws, cmap, r1):
    for r in range(R0, r1 + 1):
        for col in cmap.values():
            ws[f'{col}{r}'] = None


def fill(wb, clean=False):
    jc = wb[JC]
    jc[f'B{SET["name"]}'] = CO_NAME
    jc[f'B{SET["open"]}'] = OPEN
    for r in range(JR0, ACC1 + 1):
        n = jc[f'{ACCc["name"]}{r}'].value
        if n in ACC_OPEN:
            jc[f'{ACCc["open"]}{r}'] = ACC_OPEN[n]
    if not clean:
        r = JR0
        while jc[f'{CATc["name"]}{r}'].value:
            r += 1
        jc[f'{CATc["name"]}{r}'] = '新加的费用'
        jc[f'{CATc["type"]}{r}'] = '费用'
    _clear(wb[SP], SPc, SP1)
    _rows(wb[SP], SPc, [dict(code=f'{i:03d}', gname=p['name'], **p) for i, p in enumerate(PRODUCTS, 1)])
    _clear(wb[SY], SYc, SY1)
    _rows(wb[SY], SYc, BIZ)
    _clear(wb[RY], RYc, RY1)
    _rows(wb[RY], RYc, PERSONS)
    r = R0
    while wb[WL][f'{WLc["name"]}{r}'].value:
        r += 1
    _rows(wb[WL], WLc, [dict(name=n, wtype=t, full=f, note=nt) for n, t, f, nt in PARTIES], r)
    _rows(wb[KH], KHc, CUSTOMERS)
    _rows(wb[JG], JGc, [dict(date=d, prod=p, cost=c, dj=dj, gh=gh) for d, p, c, dj, gh in T_JG + ([] if clean else EXTRA_JG)])
    _rows(wb[QA], QAc, T_QA)
    _rows(wb[QK], QKc, T_QK)
    _rows(wb[QY], QYc, [dict(item=i, obj=o, amt=a) for i, o, a in T_QY])
    gj = purchases() + ([] if clean else BAD[GJ])
    _rows(wb[GJ], GJc, gj)
    xs = sales() + ([] if clean else BAD[XS] + [_sale(D(2026, 2, 20), '沧县药材', '甲药房', '逍遥丸', 3, note='同一天两个价，按下面那行')])
    _rows(wb[XS], XSc, xs)
    zj = cash() + ([] if clean else BAD[ZJ])
    _rows(wb[ZJ], ZJc, zj)
    gz = [dict(month=m, name=n, **kw) for m, n, kw in T_GZ] + ([] if clean else BAD[GZ])
    _rows(wb[GZ], GZc, gz)
    _rows(wb[HB], HBc, [dict(month=m, cus=c, prod=p, qty=q, unit=u, amt=a, who=w) for m, c, p, q, u, a, w in T_HB])
    tz = [dict(date=d, obj=o, atype=t, amt=a) for d, o, t, a in T_TZ] + ([] if clean else BAD[TZ])
    _rows(wb[TZ], TZc, tz)
    _rows(wb[FY], FYc, [dict(month=m, biz=b, **kw) for m, b, kw in T_FY])
    _rows(wb[PD], PDc, [dict(date=d, biz=b, prod=p, qty=q) for d, b, p, q in T_PD])
    _rows(wb[RW], RWc, T_RW)
    _rows(wb[JX], JXc, [dict(biz=b, date=d, party=p, no=n, amt=a, tax=t) for b, d, p, n, a, t in T_JX])
    _rows(wb[XX], XXc, [dict(biz=b, date=d, party=p, no=n, amt=a, tax=t) for b, d, p, n, a, t in T_XX])
    ls = wb[LS]
    for i, (ym, s_, gp, ex, pr) in enumerate(T_LSM):
        for k, v in zip('ABCDE', (ym, s_, gp, ex, pr)):
            ls[f'{k}{LS_M0 + i}'] = v
    import plitems89 as PI
    for i, (key, _l) in enumerate(PI.PL_HIST):
        if key in T_LSP:
            ls[f'I{LS_P0 + i}'] = T_LSP[key]
    for i, (c, ym, a) in enumerate(T_LSK):
        ls[f'K{LS_K0 + i}'], ls[f'L{LS_K0 + i}'], ls[f'M{LS_K0 + i}'] = c, ym, a


VIEWS = [  # 首页 selections: (年, 月, 起始日期, 截止日期)
    (2025, 12, None, None),
    (2026, 2, D(2025, 11, 1), D(2026, 1, 31)),
    (None, None, None, None),
    (2025, 9, None, None),                      # a month before 开账: the 开账 state
]


def fill_view(wb, view):
    y, m, lo, hi = view
    h = wb['首页']
    h['B4'], h['D4'], h['F4'], h['H4'] = y, m, lo, hi
