"""Fake books for the A116 test (not a client's data): a trading company with the two businesses, 开账 2025-10-01, half a year.
Every row is a dict of the cells to type (keys = layout116 column keys; calc columns only when they are typed over); BAD rows (clean=False)
are the ones that should show a red 问题提示 (the hint says which)."""
import datetime as dt

D = dt.date
OPEN = D(2025, 10, 1)
START = (2025, 10)
NAME = '杭州明禾商贸有限公司'
SETTINGS = dict(name=NAME, open=OPEN, ratio=0.6)

ACCOUNTS = [('公户', '公户', 300000), ('现金', '现金', 5000), ('微信', '微信', 0), ('支付宝', '支付宝', None), ('老板个人卡', '个人卡', 0)]
PLATFORMS = [('京东', 10), ('淘宝', None), ('天猫', None), ('拼多多', 15), ('抖音', None), ('其他', None)]


def R(**kw):
    return kw


# ---------------------------------------------------------------- 往来单位
UNITS = [
    R(name='联创电子', type='客户', seg='礼品卡', iname='联创电子有限公司', inv='是', days=30),
    R(name='海川物流', type='客户', seg='礼品卡', inv='否', days=15),
    R(name='南湖电力', type='客户', seg='超市卡', iname='南湖电力有限公司', inv='是', days=30),
    R(name='宏远机械', type='客户', seg='超市卡', inv='是'),
    R(name='城北贸易', type='客户兼供应商', inv='是'),
    R(name='京东自营', type='供应商', seg='礼品卡', iname='北京京东世纪贸易有限公司', inv='是'),
    R(name='天猫店铺', type='供应商', seg='礼品卡', inv='否'),
    R(name='粮油批发中心', type='供应商', seg='超市卡', inv='是', rate=0.03),
    R(name='农副产品公司', type='供应商', seg='超市卡', inv='是', rate='2.5%'),
    R(name='顺丰速运', type='其他'),
    R(name='王房东', type='其他', note='办公室房东'),
    R(name='工商银行', type='其他', note='流动资金贷款'),
    R(name='明禾老板', type='其他', note='股东'),
]
UNITS_BAD = [
    R(name='联创电子', type='客户', hint='名称重复'),
    R(name='坏*单位', type='客户', hint='名称里不能有'),
    R(name='没类型单位', hint='类型没选'),
]

# ---------------------------------------------------------------- 员工
EMPS = [
    R(name='张敏', dept='礼品部', seg='礼品卡', base=4500, allow=300, ssb=4000, hfb=4000),
    R(name='李强', dept='礼品部', seg='礼品卡', base=4200, ssb=4000),
    R(name='王芳', dept='商城部', seg='超市卡', base=5000, allow=500, ssb=4500, hfb=4500, sded=1000),
    R(name='赵磊', dept='行政', base=5500, ssb=4500, hfb=4500),
    R(name='陈静', dept='商城部', seg='超市卡', join=D(2026, 1, 5), base=4000, ssb=3800),
]
EMPS_BAD = [
    R(name='张敏', seg='礼品卡', hint='姓名重复'),
    R(name='周平', seg='外包部', hint='版块只选'),
]

# ---------------------------------------------------------------- 礼品卡订单（no：自己打的订单号）
ORDERS = [
    R(date=D(2025, 9, 20), cust='联创电子', item='京东E卡500元', qty=20, price=500, deliv=D(2025, 10, 8)),
    R(date=D(2025, 9, 10), cust='海川物流', item='中秋礼盒', qty=30, price=200, deliv=D(2025, 9, 25)),
    R(date=D(2025, 10, 12), cust='联创电子', item='京东E卡1000元', qty=10, price=1000, deliv=D(2025, 10, 20)),
    R(date=D(2025, 10, 25), cust='海川物流', item='定制保温杯', qty=50, price=100, deliv=D(2025, 11, 5)),
    R(date=D(2025, 11, 3), cust='联创电子', item='超市购物卡', amt=15680, deliv=D(2025, 11, 15)),
    R(date=D(2025, 11, 20), cust='城北贸易', item='年货礼盒', qty=40, price=170, deliv=D(2025, 12, 10), inv='否'),
    R(date=D(2025, 12, 5), cust='联创电子', item='京东E卡500元', qty=30, price=500, deliv=D(2026, 1, 8)),
    R(date=D(2025, 12, 18), cust='海川物流', item='春节礼包', qty=60, price=140, deliv=D(2026, 1, 20)),
    R(date=D(2026, 1, 10), cust='联创电子', item='京东E卡1000元', qty=20, price=1000, deliv=D(2026, 2, 15)),
    R(date=D(2026, 2, 8), cust='海川物流', item='定制礼品', qty=25, price=300, deliv=D(2026, 3, 2)),
    R(date=D(2026, 3, 5), cust='联创电子', item='京东E卡500元', qty=40, price=500),
    R(date=D(2026, 3, 20), cust='城北贸易', item='团建礼品', qty=10, price=300, no='CB-2603'),
    R(date=D(2026, 3, 5), cust='海川物流', item='茶叶礼盒', qty=12, price=400, deliv=D(2026, 3, 28)),
]
ORDERS_BAD = [
    R(date=D(2026, 3, 22), item='没客户', qty=1, price=100, hint='没填客户'),
    R(date=D(2026, 3, 22), cust='不认识的客户', qty=1, price=100, hint='客户不在'),
    R(date=D(2026, 3, 23), cust='城北贸易', qty=2, price=100, no='CB-2603', hint='订单号跟上面的重复'),
    R(date=D(2026, 3, 23), cust='海川物流', qty=1, price=100, deliv='三月底', hint='交付日期要填日期'),
    R(date=D(2026, 3, 24), cust='海川物流', qty='两个', price=100, amt=200, hint='数量、单价要填数字'),
]

# ---------------------------------------------------------------- 超市卡销售
CARDS = [
    R(date=D(2025, 8, 15), cust='南湖电力', face=200, n=300, pre=25000),
    R(date=D(2025, 10, 15), cust='南湖电力', face=100, n=500, price=48500),
    R(date=D(2025, 11, 10), cust='宏远机械', face=300, n=200),
    R(date=D(2025, 12, 20), cust='城北贸易', face=200, n=50, exp=D(2026, 2, 28)),
    R(date=D(2026, 1, 15), cust='南湖电力', face=500, n=100),
    R(date=D(2026, 2, 10), cust='宏远机械', face=100, n=300, inv='否'),
    R(date=D(2026, 3, 8), cust='宏远机械', face=200, n=150, price=29400, no='HY-2603'),
]
CARDS_BAD = [
    R(date=D(2025, 9, 1), cust='宏远机械', face=100, n=10, pre=2000, hint='开账时已兑换比面值合计多'),
    R(date=D(2026, 3, 9), face=100, n=10, hint='没填客户'),
    R(date=D(2026, 3, 9), cust='宏远机械', face=100, n=10, price='九五折', hint='售价合计要填数字'),
]

# ---------------------------------------------------------------- 超市卡兑换（no：'K1'…＝CARDS 第几批的批次号，test 填的时候换成那一批的号）
REDEEMS = [
    R(date=D(2025, 10, 31), cust='南湖电力', amt=12000, n=60),
    R(date=D(2025, 11, 15), cust='南湖电力', no='K2', amt=8000, n=40),
    R(date=D(2025, 11, 30), cust='南湖电力', amt=15000),
    R(date=D(2025, 11, 30), cust='宏远机械', amt=9000),
    R(date=D(2025, 12, 31), cust='南湖电力', amt=20000),
    R(date=D(2025, 12, 31), cust='宏远机械', amt=12000),
    R(date=D(2025, 12, 31), no='K4', amt=3000, mall='城北贸易员工兑换'),
    R(date=D(2026, 1, 31), cust='南湖电力', amt=18000),
    R(date=D(2026, 1, 31), cust='宏远机械', amt=15000),
    R(date=D(2026, 1, 31), cust='城北贸易', amt=2000),
    R(date=D(2026, 2, 28), cust='南湖电力', amt=22000),
    R(date=D(2026, 2, 28), cust='宏远机械', amt=10000),
    R(date=D(2026, 3, 31), cust='南湖电力', amt=25000),
    R(date=D(2026, 3, 31), cust='宏远机械', amt=18000),
    R(date=D(2026, 3, 31), cust='宏远机械', no='K7', amt=4000),
]
REDEEMS_BAD = [
    R(date=D(2025, 9, 30), cust='南湖电力', amt=1000, hint='（开账以前的兑换'),
    R(date=D(2026, 3, 30), cust='南湖电力', no='K3', amt=500, hint='这个批次是别的客户的'),
    R(date=D(2026, 3, 30), cust='南湖电力', no='CK999', amt=500, hint='批次号不在'),
]

# ---------------------------------------------------------------- 采购登记（ord：'O1'…＝ORDERS 第几单的订单号）
PURCHASES = [
    R(date=D(2025, 9, 25), supp='京东自营', plat='京东', pno='JD25092501', item='E卡500元×20', amt=9700, ord='O1'),
    R(date=D(2025, 10, 13), supp='京东自营', plat='京东', pno='JD25101301', item='E卡1000元×10', amt=9800, ord='O3', emp='张敏'),
    R(date=D(2025, 10, 28), supp='天猫店铺', plat='天猫', item='保温杯×50', qty=50, amt=3520, ord='O4', emp='李强'),
    R(date=D(2025, 11, 5), supp='京东自营', plat='京东', item='购物卡', amt=15200, ord='O5', emp='张敏'),
    R(date=D(2025, 11, 25), supp='天猫店铺', plat='天猫', item='年货礼盒×40', amt=4500, ord='O6'),
    R(date=D(2025, 12, 8), supp='京东自营', plat='京东', item='E卡500元×30', amt=14600, ord='O7', emp='李强'),
    R(date=D(2025, 12, 20), supp='天猫店铺', plat='天猫', item='春节礼包×60', amt=5400, ord='O8', emp='张敏'),
    R(date=D(2026, 1, 12), supp='京东自营', plat='拼多多', item='E卡1000元×20', amt=19500, ord='O9', emp='张敏', inv='否'),
    R(date=D(2026, 2, 10), supp='天猫店铺', plat='天猫', item='定制礼品×25', amt=5200, ord='O10', emp='李强', bnpl='否'),
    R(date=D(2026, 3, 6), supp='京东自营', plat='京东', item='E卡500元×40', amt=19400, ord='O11', emp='张敏'),
    R(date=D(2026, 3, 6), supp='京东自营', plat='京东', item='茶叶礼盒×12', amt=3600, ord='O13', emp='李强'),
    R(date=D(2026, 1, 15), supp='京东自营', plat='京东', item='E卡退一张', amt=-800, ord='O7', emp='李强'),
    R(date=D(2025, 12, 15), supp='京东自营', plat='京东', item='礼品样品', amt=1200),
    R(date=D(2025, 10, 20), supp='粮油批发中心', item='大米、食用油', amt=30000),
    R(date=D(2025, 11, 18), supp='粮油批发中心', item='面粉、食用油', amt=25000),
    R(date=D(2025, 12, 10), supp='农副产品公司', item='杂粮礼包', amt=18000),
    R(date=D(2026, 1, 20), supp='粮油批发中心', item='米面粮油', amt=32000, invamt=30000),
    R(date=D(2026, 2, 15), supp='农副产品公司', item='干货', amt=20000, rate=0.02),
    R(date=D(2026, 3, 12), supp='粮油批发中心', item='食用油', amt=28000, inv='否'),
    R(date=D(2026, 3, 15), supp='城北贸易', seg='超市卡', item='日用品', amt=6000),
    R(date=D(2026, 2, 20), supp='京东自营', seg='超市卡', plat='京东', item='商城急用的货', amt=2500, emp='王芳'),
]
PURCHASES_BAD = [
    R(date=D(2026, 3, 16), supp='京东自营', item='没金额', hint='没填金额'),
    R(date=D(2026, 3, 16), item='谁也不欠', amt=100, seg='礼品卡', hint='供应商、垫付员工至少填一个'),
    R(date=D(2026, 3, 16), supp='京东自营', amt=100, ord='LP999', hint='对应订单号不在'),
    R(date=D(2026, 3, 16), supp='京东自营', amt=100, seg='其他版块', hint='版块只选'),
    R(date=D(2026, 3, 16), emp='张敏', amt=100, seg='礼品卡', tp=10, hint='有税点要填供应商'),
]

# ---------------------------------------------------------------- 资金台帐（no：'O1'、'K4'…＝订单号、批次号）
CASH = [
    R(date=D(2025, 10, 5), memo='收联创电子上月欠款', inc=10000, party='联创电子'),
    R(date=D(2025, 10, 9), memo='收联创电子E卡款', inc=10000, party='联创电子', no='O1'),
    R(date=D(2025, 10, 10), memo='付京东自营E卡款', out=9700, party='京东自营'),
    R(date=D(2025, 10, 12), memo='报销张敏垫付', out=1500, emp='张敏'),
    R(date=D(2025, 10, 15), memo='收南湖电力卡款', inc=30000, party='南湖电力'),
    R(date=D(2025, 10, 20), memo='付粮油批发中心', out=20000, party='粮油批发中心'),
    R(date=D(2025, 10, 25), memo='10月房租', out=8000, cat='房租物业'),
    R(date=D(2025, 10, 26), memo='李强借支', out=1000, emp='李强', cat='员工借支备用金'),
    R(date=D(2025, 10, 28), acct='现金', memo='办公用品', out=600, cat='办公费'),
    R(date=D(2025, 10, 31), memo='发9月工资', out=20000, cat='发工资'),
    R(date=D(2025, 10, 31), memo='交9月社保个税', out=3000, cat='缴社保公积金个税'),
    R(date=D(2025, 10, 31), memo='手续费', out=35, cat='银行手续费'),
    R(date=D(2025, 10, 31), memo='利息', inc=120, cat='利息收入'),
    R(date=D(2025, 11, 5), memo='收海川物流', inc=5000, party='海川物流'),
    R(date=D(2025, 11, 8), memo='报销张敏E卡', out=9800, emp='张敏'),
    R(date=D(2025, 11, 12), memo='报销李强保温杯（先付一部分）', out=2000, emp='李强'),
    R(date=D(2025, 11, 15), memo='收宏远机械卡款', inc=60000, party='宏远机械'),
    R(date=D(2025, 11, 18), memo='收南湖电力卡款', inc=18500, party='南湖电力'),
    R(date=D(2025, 11, 20), memo='付粮油批发中心', out=30900, party='粮油批发中心'),
    R(date=D(2025, 11, 25), memo='付天猫店铺', out=4500, party='天猫店铺'),
    R(date=D(2025, 11, 25), memo='11月房租', out=8000, cat='房租物业'),
    R(date=D(2025, 11, 28), memo='商城服务器', out=2000, cat='商城平台费用'),
    R(date=D(2025, 11, 30), memo='发10月工资', out=18753.6, cat='发工资'),
    R(date=D(2025, 11, 30), memo='交10月社保个税', out=7295.4, cat='缴社保公积金个税'),
    R(date=D(2025, 11, 30), acct='微信', memo='收联创电子购物卡款', inc=15680, party='联创电子'),
    R(date=D(2025, 12, 1), acct='微信', memo='微信转公户', out=10000, peer='公户'),
    R(date=D(2025, 12, 2), memo='报销李强保温杯余款', out=1520, emp='李强'),
    R(date=D(2025, 12, 8), memo='报销张敏购物卡', out=15200, emp='张敏'),
    R(date=D(2025, 12, 12), memo='收城北贸易礼盒款', inc=6800, party='城北贸易', seg='礼品卡'),
    R(date=D(2025, 12, 15), memo='付京东自营样品', out=1200, party='京东自营'),
    R(date=D(2025, 12, 20), memo='收城北贸易卡款', inc=10000, party='城北贸易', no='K4'),
    R(date=D(2025, 12, 22), memo='付农副产品公司', out=18000, party='农副产品公司'),
    R(date=D(2025, 12, 25), memo='礼品快递', out=850, cat='快递物流费', seg='礼品卡'),
    R(date=D(2025, 12, 26), memo='12月房租', out=8000, cat='房租物业'),
    R(date=D(2025, 12, 28), acct='老板个人卡', memo='客户招待', out=1200, cat='业务招待费'),
    R(date=D(2025, 12, 31), memo='工商银行借款', inc=50000, party='工商银行', cat='借入款'),
    R(date=D(2025, 12, 31), memo='发11月工资', out=17665, cat='发工资'),
    R(date=D(2025, 12, 31), memo='交11月社保个税', out=7284, cat='缴社保公积金个税'),
    R(date=D(2025, 12, 31), memo='交增值税', out=2400, cat='增值税及附加'),
    R(date=D(2026, 1, 8), memo='收联创电子E卡款', inc=15000, party='联创电子'),
    R(date=D(2026, 1, 9), memo='报销李强E卡（扣退货）', out=13800, emp='李强'),
    R(date=D(2026, 1, 15), memo='收南湖电力卡款', inc=50000, party='南湖电力'),
    R(date=D(2026, 1, 16), memo='报销张敏礼包', out=5400, emp='张敏'),
    R(date=D(2026, 1, 20), memo='收海川物流', inc=8400, party='海川物流'),
    R(date=D(2026, 1, 22), memo='付粮油批发中心', out=30000, party='粮油批发中心'),
    R(date=D(2026, 1, 25), memo='股东投入', inc=100000, party='明禾老板', cat='股东投入'),
    R(date=D(2026, 1, 31), memo='1月房租', out=8000, cat='房租物业'),
    R(date=D(2026, 1, 31), memo='发12月工资', out=19415, cat='发工资'),
    R(date=D(2026, 1, 31), memo='交12月社保个税', out=7434, cat='缴社保公积金个税'),
    R(date=D(2026, 1, 31), memo='商城服务器', out=2000, cat='商城平台费用'),
    R(date=D(2026, 2, 5), memo='1月水电', out=1100, cat='水电费', gm=D(2026, 1, 1)),
    R(date=D(2026, 2, 10), memo='报销张敏E卡（先付一部分）', out=10000, emp='张敏'),
    R(date=D(2026, 2, 12), memo='报销李强定制礼品', out=5200, emp='李强'),
    R(date=D(2026, 2, 16), memo='收联创电子E卡款', inc=20000, party='联创电子'),
    R(date=D(2026, 2, 18), memo='收宏远机械卡款', inc=20000, party='宏远机械'),
    R(date=D(2026, 2, 20), memo='付农副产品公司', out=20400, party='农副产品公司'),
    R(date=D(2026, 2, 25), memo='报销王芳垫付', out=2500, emp='王芳'),
    R(date=D(2026, 2, 28), memo='2月房租', out=8000, cat='房租物业'),
    R(date=D(2026, 2, 28), memo='发1月工资', out=21666, cat='发工资'),
    R(date=D(2026, 2, 28), memo='交1月社保个税', out=8621.6, cat='缴社保公积金个税'),
    R(date=D(2026, 3, 3), memo='收海川物流', inc=7500, party='海川物流'),
    R(date=D(2026, 3, 5), memo='收联创电子预付', inc=10000, party='联创电子', no='O11'),
    R(date=D(2026, 3, 12), memo='付粮油批发中心', out=28000, party='粮油批发中心'),
    R(date=D(2026, 3, 15), memo='还工商银行借款', out=20000, party='工商银行', cat='归还借款'),
    R(date=D(2026, 3, 18), memo='老板取款', out=30000, party='明禾老板', cat='股东取款分红'),
    R(date=D(2026, 3, 20), memo='收城北贸易团建礼品预付', inc=3000, party='城北贸易', seg='礼品卡'),
    R(date=D(2026, 3, 25), memo='李强还借支', inc=1000, emp='李强', cat='员工借支备用金'),
    R(date=D(2026, 3, 28), memo='收宏远机械卡款', inc=29400, party='宏远机械'),
    R(date=D(2026, 3, 31), memo='发2月工资', out=21166, cat='发工资'),
    R(date=D(2026, 3, 31), memo='交2月社保个税', out=8621.6, cat='缴社保公积金个税'),
    R(date=D(2026, 3, 31), memo='付城北贸易日用品', out=6000, party='城北贸易', seg='超市卡'),
    R(date=D(2026, 3, 31), memo='其他收入', inc=500, cat='其他收入'),
    R(date=D(2026, 3, 31), memo='3月房租', out=8000, cat='房租物业'),
    R(date=D(2026, 3, 31), memo='付王房东押金', out=2000, party='王房东', cat='押金'),
]
CASH_BAD = [
    R(date=D(2026, 3, 30), memo='不知道是什么的钱', inc=880, hint='收支类别没选'),
    R(date=D(2026, 3, 30), memo='收款没单位', inc=500, cat='收礼品卡货款', seg='礼品卡', hint='收款、付款、借款要选往来单位'),
    R(date=D(2026, 3, 30), memo='报销没员工', out=300, cat='员工垫付报销', hint='员工报销要选员工'),
    R(date=D(2026, 3, 30), memo='转账没对方', out=500, cat='内部转账', hint='内部转账要选对方账户'),
    R(date=D(2026, 3, 30), memo='水电', out=300, cat='水电费', gm=D(2025, 8, 1), hint='归属月份在开账以前'),
    R(date=D(2026, 3, 30), memo='两边都填', inc=100, out=100, cat='办公费', hint='一行只填收入或支出一边'),
    R(date=D(2025, 9, 30), memo='开账以前的', out=100, cat='办公费', hint='（开账以前的'),
    R(date=D(2026, 3, 30), memo='收城北贸易团建款', inc=1000, party='城北贸易', no='CB-2603', seg='礼品卡', hint='单号认不出是订单还是批次'),
]

# ---------------------------------------------------------------- 工资表（mon：那个月 1 号）
_PAY = []
for _m in [D(2025, 10, 1), D(2025, 11, 1), D(2025, 12, 1), D(2026, 1, 1), D(2026, 2, 1), D(2026, 3, 1)]:
    for _e in ('张敏', '李强', '王芳', '赵磊'):
        _PAY.append(R(mon=_m, emp=_e))
    if _m >= D(2026, 1, 1):
        _PAY.append(R(mon=_m, emp='陈静'))
_PAY[0].update(bonus=1200)                       # 张敏 10 月绩效
_PAY[5].update(ot=300, ded=200)                  # 李强 11 月
_PAY[10].update(bonus=2000, tax=150)             # 王芳 12 月个税按申报的
_PAY[14].update(other=500)
PAYROLL = _PAY
PAYROLL_BAD = [
    R(mon=D(2026, 3, 1), emp='张敏', bonus=100, hint='这个人这个月上面已经有一行了'),
    R(mon=D(2026, 3, 1), emp='不认识', hint='姓名不在'),
    R(mon=D(2025, 9, 1), emp='赵磊', hint='（开账以前月份的不算'),
]

# ---------------------------------------------------------------- 往来调整
ADJUST = [
    R(date=D(2026, 1, 31), type='坏账核销', party='海川物流', amt=200, note='尾款收不回'),
    R(date=D(2026, 2, 15), type='销售折让', party='联创电子', no='O9', amt=500),
    R(date=D(2026, 3, 5), type='超市卡过期转收入', no='K4', amt=4000),
    R(date=D(2026, 3, 10), type='应付核销', party='粮油批发中心', amt=50),
    R(date=D(2026, 3, 20), type='采购返利', party='农副产品公司', amt=300),
]
ADJUST_BAD = [
    R(date=D(2026, 3, 21), type='销售折让', party='联创电子', amt=-100, hint='金额填正数'),
    R(date=D(2026, 3, 21), type='打折', party='联创电子', amt=100, hint='类型只选'),
    R(date=D(2026, 3, 21), type='超市卡过期转收入', party='南湖电力', no='K4', amt=100, hint='这个批次是别的客户的'),
]

# ---------------------------------------------------------------- 月末库存
STOCK = [
    R(mon=D(2025, 10, 1), seg='超市卡', amt=22000),
    R(mon=D(2025, 11, 1), seg='超市卡', amt=18000),
    R(mon=D(2025, 12, 1), seg='超市卡', amt=6000),
    R(mon=D(2026, 3, 1), seg='超市卡', amt=5000),
    R(mon=D(2026, 2, 1), seg='礼品卡', amt=1000),
]
STOCK_BAD = [
    R(mon=D(2026, 3, 1), seg='超市卡', amt=4000, hint='这个版块这个月上面已经填了'),
]

# ---------------------------------------------------------------- 期初余额
OPENING = [
    R(item='应收账款', party='联创电子', seg='礼品卡', amt=10000),
    R(item='预收账款', party='海川物流', seg='礼品卡', amt=2000),
    R(item='应付账款', party='京东自营', seg='礼品卡', amt=9700),
    R(item='应付账款', party='粮油批发中心', seg='超市卡', amt=6000),
    R(item='预付账款', party='农副产品公司', seg='超市卡', amt=1000),
    R(item='应收账款', party='南湖电力', seg='超市卡', amt=5000),
    R(item='应付员工垫付款', emp='张敏', seg='礼品卡', amt=1500),
    R(item='其他应收款', party='王房东', amt=3000),
    R(item='借款', party='工商银行', amt=30000),
    R(item='实收资本', amt=200000),
    R(item='应付职工薪酬', amt=20000),
    R(item='应交代扣社保个税', amt=3000),
    R(item='库存商品', seg='超市卡', amt=3000),
]
OPENING_BAD = [
    R(item='应收账款', amt=500, seg='礼品卡', hint='应收应付、预收预付要填往来单位'),
    R(item='应付员工垫付款', seg='礼品卡', amt=500, hint='应付员工垫付款要填员工'),
    R(item='应收账款', party='联创电子', amt=500, hint='这个项目要选两个业务版块的哪一个'),
]

# ---------------------------------------------------------------- 发票（cells A..：电子税务局的导出；pick/segp/nop：右边手选的）
BASIC = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '金额', '税额', '价税合计',
         '发票来源', '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']
DETAIL = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '税收分类编码', '特定业务类型',
          '货物或应税劳务名称', '规格型号', '单位', '数量', '单价', '金额', '税率', '税额', '价税合计', '发票来源', '发票票种', '发票状态', '是否正数发票',
          '发票风险等级', '开票人', '备注']
ZP, PP = '数电发票（增值税专用发票）', '数电发票（普通发票）'
OURS = NAME


def b_row(n, no, sell, buy, date, amt, tax, kind=ZP, status='正常'):
    return [n, None, None, no, '91000000000000000X', sell, '92000000000000000Y', buy, date, amt, tax, round(amt + tax, 2), '电子发票服务平台',
            kind, status, '是' if amt >= 0 else '否', '正常', '王会计', None]


def d_row(n, no, sell, buy, date, goods, amt, rate, tax, kind=ZP, status='正常'):
    return [n, None, None, no, '91000000000000000X', sell, '92000000000000000Y', buy, date, '109', None, goods, None, '个', 1, amt, amt, rate,
            tax, round(amt + tax, 2), '电子发票服务平台', kind, status, '是', '正常', '王会计', None]


def inv(cells, pick=None, segp=None, nop=None, hint=None):
    return dict(cells=cells, pick=pick, segp=segp, nop=nop, hint=hint)


XX_ROWS = [
    inv(['全量发票查询（开具发票）导出']),
    inv(BASIC, hint='（表头）'),
    inv(b_row(1, '26330000000000000101', OURS, '联创电子有限公司', '2025-10-20 10:00:00', 8849.56, 1150.44)),
    inv(b_row(2, '26330000000000000102', OURS, '联创电子有限公司', '2025-11-15 09:00:00', 13876.11, 1803.89)),
    inv(b_row(3, '26330000000000000103', OURS, '南湖电力有限公司', '2025-10-15 15:30:00', 44495.41, 4004.59)),
    inv(b_row(4, '26330000000000000104', OURS, '宏远机械股份有限公司', '2025-11-10 11:00:00', 55045.87, 4954.13)),
    inv(b_row(5, '26330000000000000105', OURS, '联创电子有限公司', '2026-01-05 11:00:00', 1000, 130, PP, '已作废'), hint='（作废的票'),
    inv(b_row(6, '26330000000000000106', OURS, '联创电子有限公司', '2026-02-20 08:30:00', -442.48, -57.52)),
    inv(b_row(7, '26330000000000000107', OURS, '联创电子有限公司', '2025-09-28 08:30:00', 8849.56, 1150.44), hint='（开账以前开的票'),
    inv(b_row(8, '26330000000000000102', OURS, '联创电子有限公司', '2025-11-15 09:00:00', 13876.11, 1803.89), hint='（重复贴的'),
    inv(b_row(9, '26330000000000000108', OURS, '城北贸易商行', '2025-12-20 14:00:00', 9174.31, 825.69), segp='超市卡'),
    inv(b_row(10, '26330000000000000109', OURS, '南湖电力有限公司', '2026-01-15 10:00:00', 45871.56, 4128.44)),
    inv(b_row(11, '26330000000000000110', OURS, '某集团财务部', '2026-03-08 10:00:00', 26972.48, 2427.52), pick='宏远机械'),
    inv(b_row(12, '26330000000000000111', OURS, '城北贸易', '2026-03-20 10:00:00', 2654.87, 345.13), nop='O12'),
]
XX_DETAIL = [
    inv([None]),
    inv(['发票明细导出']),
    inv(DETAIL, hint='（表头）'),
    inv(d_row(1, '26330000000000000101', OURS, '联创电子有限公司', '2025-10-20 10:00:00', '*预付卡*E卡', 8849.56, '13%', 1150.44),
        hint='（这张票的基础信息已经贴了'),
    inv(d_row(2, '26330000000000000112', OURS, '联创电子有限公司', '2026-02-15 09:00:00', '*预付卡*E卡', 8849.56, '13%', 1150.44)),
    inv(d_row(3, '26330000000000000112', OURS, '联创电子有限公司', '2026-02-15 09:00:00', '*预付卡*E卡（第二行）', 8849.56, '13%', 1150.44)),
    inv(d_row(4, '26330000000000000113', OURS, '宏远机械', '2026-02-10 09:00:00', '*粮油*大米', 27522.94, '9%', 2477.06)),
]
XX_BAD = [
    inv(b_row(13, '26330000000000000114', OURS, '不认识的单位', '2026-02-20 10:00:00', 943.4, 56.6, PP), hint='购方名称对不上往来单位'),
]
JX_ROWS = [
    inv(BASIC, hint='（表头）'),
    inv(b_row(1, '26440000000000000201', '北京京东世纪贸易有限公司', OURS, '2025-10-14 10:00:00', 8672.57, 1127.43)),
    inv(b_row(2, '26440000000000000202', '粮油批发中心', OURS, '2025-10-22 10:00:00', 27522.94, 2477.06)),
    inv(b_row(3, '26440000000000000203', '北京京东世纪贸易有限公司', OURS, '2025-11-06 10:00:00', 13451.33, 1748.67)),
    inv(b_row(4, '26440000000000000204', '农副产品公司', OURS, '2025-12-12 10:00:00', 16513.76, 1486.24)),
    inv(b_row(5, '26440000000000000205', '粮油批发中心', OURS, '2026-01-25 10:00:00', 27522.94, 2477.06)),
    inv(b_row(6, '26440000000000000206', '某粮油贸易商行', OURS, '2026-02-26 10:00:00', 9174.31, 825.69), pick='农副产品公司', segp='超市卡'),
    inv(b_row(7, '26440000000000000207', '城北贸易', OURS, '2026-03-16 10:00:00', 5309.73, 690.27), segp='超市卡'),
]
JX_DETAIL = [
    inv(DETAIL, hint='（表头）'),
    inv(d_row(1, '26440000000000000208', '北京京东世纪贸易有限公司', OURS, '2025-12-09 10:00:00', '*预付卡*E卡', 12920.35, '13%', 1679.65)),
]
JX_BAD = [
    inv(b_row(8, '26440000000000000209', '某个不认识的公司', OURS, '2026-02-01 10:00:00', 100, 13), hint='销方名称对不上往来单位'),
]


# ---------------------------------------------------------------- 放大到一般小公司的规模：礼品卡的单子、客户的钱 ×G；超市卡进的货、付供应商的钱 ×K
G, K = 3, 2.5
GIFT_PARTY = {'联创电子', '海川物流', '南湖电力', '宏远机械', '京东自营', '天猫店铺', '张敏', '李强'}
CARD_PARTY = {'粮油批发中心', '农副产品公司', '王芳'}


def _times(r, keys, f):
    for k in keys:
        v = r.get(k)
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            r[k] = round(v * f, 2)


def _scale():
    for r in ORDERS:
        _times(r, ('qty', 'amt'), G)
    for r in CARDS:
        _times(r, ('n', 'price', 'pre'), G)
    for r in REDEEMS:
        _times(r, ('amt', 'n'), G)
    for r in PURCHASES:
        card = r.get('seg') == '超市卡' or r.get('supp') in ('粮油批发中心', '农副产品公司')
        _times(r, ('amt', 'invamt', 'qty'), K if card else G)
    for r in CASH:
        who = r.get('party') or r.get('emp')
        if r.get('cat') in ('员工借支备用金', '借入款', '归还借款', '股东投入', '股东取款分红', '押金'):
            continue
        if who == '城北贸易':
            _times(r, ('inc', 'out'), K if r.get('seg') == '超市卡' else G)
        elif who in GIFT_PARTY:
            _times(r, ('inc', 'out'), G)
        elif who in CARD_PARTY:
            _times(r, ('inc', 'out'), K)
    for r in ADJUST:
        _times(r, ('amt',), K if r.get('party') in CARD_PARTY else G)
    for r in STOCK:
        _times(r, ('amt',), K if r.get('seg') == '超市卡' else G)
    for r in OPENING:
        who = r.get('party') or r.get('emp')
        if r.get('item') == '库存商品':
            _times(r, ('amt',), K)
        elif who in GIFT_PARTY:
            _times(r, ('amt',), G)
        elif who in CARD_PARTY:
            _times(r, ('amt',), K)
    for lst, f in ((XX_ROWS + XX_DETAIL, lambda c: G), (JX_ROWS + JX_DETAIL, lambda c: G if '京东' in str(c[5]) else K)):
        for r in lst:
            c = r['cells']
            if len(c) == len(BASIC) and isinstance(c[9], (int, float)):
                k = f(c)
                c[9], c[10] = round(c[9] * k, 2), round(c[10] * k, 2)
                c[11] = round(c[9] + c[10], 2)
            elif len(c) == len(DETAIL) and isinstance(c[16], (int, float)):
                k = f(c)
                c[15] = c[16] = round(c[16] * k, 2)
                c[18] = round(c[18] * k, 2)
                c[19] = round(c[16] + c[18], 2)


_scale()


def rows(clean=True):
    bad = lambda lst: [] if clean else lst
    return dict(units=UNITS + bad(UNITS_BAD), emps=EMPS + bad(EMPS_BAD), orders=ORDERS + bad(ORDERS_BAD), cards=CARDS + bad(CARDS_BAD),
                redeems=REDEEMS + bad(REDEEMS_BAD), purchases=PURCHASES + bad(PURCHASES_BAD), cash=CASH + bad(CASH_BAD),
                payroll=PAYROLL + bad(PAYROLL_BAD), adjust=ADJUST + bad(ADJUST_BAD), stock=STOCK + bad(STOCK_BAD),
                opening=OPENING + bad(OPENING_BAD), xx=XX_ROWS + bad(XX_BAD) + XX_DETAIL, jx=JX_ROWS + bad(JX_BAD) + JX_DETAIL)
