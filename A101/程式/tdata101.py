"""Made-up books for the A101 test and the 示范 pair (not a client's data): 开账 2025-10-01, 录入本截止 2026-03-31; two warehouses,
eight products (散装 by 公斤, 袋装 with 箱／吨, 桶装 with 箱, 原粮 by 斤, one by 吨), five customers and seven suppliers, half a year
of purchases (扣水扣杂, 专票／农产品收购发票／普票／无票, 运杂费 to the supplier or a carrier, returns, a 折让 line), sales (other units,
returns, a 折让 line, selling with no stock), 盘点／损耗／调拨／其他出入库, cash (receipts, payments, refunds, expenses, VAT, loans,
股东投入, 押金, transfers, an asset bought and one sold), fixed assets and the 电子税务局 exports pasted as they are.
Rows with `hint` are typed wrong on purpose (the tip must contain the hint); --clean leaves them out."""
import datetime as dt
from layout101 import *

D = dt.date
OPEN = D(2025, 10, 1)
ASOF = D(2026, 3, 31)
TITLE = '示范粮油（假资料）'

SETTINGS = dict(name=TITLE, open=OPEN, asof=ASOF, ttype='一般纳税人', rate=0.09, zsl=0.01, kcl=0.09, term_c=30, term_s=15, life=60,
                salv=0.05, tax0=1200, orec0=3000, opay0=None, loan0=50000, cap0=200000)
WAREHOUSES = [('主仓库', None), ('门市库', '门市后面的小仓库')]
ACC_OPEN = {'公司基本户': 80000, '老板私户': 20000, '现金': 5000}
EXTRA_CATS = [('临时工工资', '费用', None, '没选报表项目：算管理费用')]
BAD_CATS = [('错的类别', '费用', '实收资本', None, '费用的报表项目只选')]

# 编码, 名称, 类别, 规格, 基本单位, 单位2, 换算2, 单位3, 换算3, 税率, 参考售价, 参考成本, 期初仓库, 期初数量, 期初金额, 备注
PRODUCTS = [
    ('M001', '东北大米（散装）', '大米', '一级', '公斤', '袋', 25, None, None, None, 6.4, None, None, 2000, 9600, None),
    ('M002', '长粒香大米5kg', '大米', '5kg/袋', '袋', '箱', 4, None, None, None, 42, 30, None, 300, 9000, None),
    ('F001', '面粉25kg', '面粉', '25kg/袋', '袋', '吨', 40, None, None, None, 95, None, None, 100, 7500, None),
    ('Y001', '大豆油5L', '食用油', '5L/桶', '桶', '箱', 4, None, None, None, 62, None, None, None, None, None),
    ('Y002', '花生油5L', '食用油', '5L/桶', '桶', '箱', 4, None, None, 0.09, 135, None, None, 40, 4000, None),
    ('Y003', '稻谷（原粮）', '原粮', None, '斤', None, None, None, None, None, None, None, None, None, None, '收农户的'),
    ('Z001', '小米', '杂粮', None, '公斤', '袋', 10, None, None, None, 12, 8.5, None, None, None, '参考成本 8.5'),
    ('Z002', '玉米', '原粮', None, '吨', None, None, None, None, None, None, None, None, None, None, None),
]
BAD_PRODUCTS = [
    (None, '绿豆*精选', '杂粮', None, '公斤', None, None, None, None, None, None, None, None, None, None, None, WILD_HINT := '名称里不能有'),
    (None, '黑米', '杂粮', None, None, None, None, None, None, None, None, None, None, None, None, None, '基本单位没填'),
]

# 名称, 类型, 开票名称, 要发票, 账期, 期初, 期初未开票, 联系人, 电话, 备注
CUSTOMERS = [
    ('宏达粮行', '批发商', None, '是', None, 12000, 12000, '王老板', '13800000001', '发票购方是全称，靠全称里有简称对上'),
    ('好邻居超市', '超市', '好邻居商贸有限公司（示范）', '是', 45, None, None, '采购部', None, None),
    ('城东一中', '食堂', '示范县城东第一中学', '是', None, -2000, None, '总务处', None, '开账时先付了 2,000'),
    ('零售散客', '零售', None, None, 0, None, None, None, None, None),
    ('老李粮店', '批发商', None, None, 15, None, None, '老李', None, '不要发票'),
]
BAD_CUSTOMERS = [('佳*家', '超市', None, None, None, None, None, None, None, None, '名称里不能有')]
SUPPLIERS = [
    ('张大伯', '农户', None, '农产品收购发票', 0, None, None, None, None, '卖稻谷的农户'),
    ('丰收合作社', '合作社', '丰收种植专业合作社（示范）', '普票', None, None, None, None, None, None),
    ('金穗米业', '米面厂', '金穗米业有限公司（示范）', '专票', 30, 20000, 5000, '李经理', None, None),
    ('香满园油厂', '油厂', '示范香满园食品有限公司', '专票', 30, None, None, None, None, None),
    ('速达物流', '物流', None, None, 30, None, None, None, None, '运费月结'),
    ('零星农户', '农户', None, '无票', 0, None, None, None, None, None),
    ('零星运费', '物流', None, '无票', 0, None, None, None, None, None),
]
BAD_SUPPLIERS = [('坏账期', '其他', None, '增值税票', 'abc', None, None, None, None, None, '默认发票类型只选')]


def p(date, sup, prod=None, hint=None, **kw):
    r = dict(date=date, sup=sup, prod=prod, hint=hint)
    r.update(kw)
    return r


CG_ROWS = [
    p(D(2025, 10, 3), '金穗米业', '长粒香大米5kg', no='CG-001', qty=200, price=31.5, fee=100),
    p(D(2025, 10, 5), '张大伯', '稻谷（原粮）', no='CG-002', wq=5000, dw=0.02, di=0.01, price=1.3, fee=200, fee_to='速达物流',
      note='水分超了扣 2%，杂质扣 1%'),
    p(D(2025, 10, 8), '香满园油厂', '花生油5L', no='CG-003', qty=20, unit='箱', price=480),
    p(D(2025, 10, 8), '香满园油厂', '大豆油5L', no='CG-003', qty=50, unit='箱', price=230),
    p(D(2025, 11, 2), '丰收合作社', '东北大米（散装）', no='CG-004', wh='门市库', qty=2, unit='吨', price=4900),
    p(D(2025, 11, 10), '金穗米业', '面粉25kg', no='CG-005', qty=3, unit='吨', price=3600),
    p(D(2025, 11, 15), '金穗米业', '长粒香大米5kg', no='CG-006', qty=-20, price=31.5, note='退货给供应商', hint='（退货给供应商'),
    p(D(2025, 12, 1), '张大伯', '稻谷（原粮）', no='CG-007', wq=3000, dw=0.015, price=1.32, fee=150, fee_to='零星运费'),
    p(D(2025, 12, 20), '金穗米业', None, no='CG-008', amt=-500, note='年底返利折让', hint='（只记金额'),
    p(D(2026, 1, 5), '速达物流', None, no='CG-009', fee=300, note='补收运费', hint='（只记金额'),
    p(D(2026, 1, 10), '香满园油厂', '花生油5L', no='CG-010', qty=30, unit='箱', price=470),
    p(D(2026, 1, 10), '香满园油厂', '大豆油5L', no='CG-010', qty=10, unit='箱', price=240, rate=0.13, note='这批开了 13% 的票'),
    p(D(2026, 2, 10), '金穗米业', '长粒香大米5kg', no='CG-011', qty=10, price=31, amt=300, hint='注意：金额≠数量×单价'),
    p(D(2026, 2, 15), '丰收合作社', '玉米', no='CG-012', qty=5000, unit='公斤', price=2.4, fee=400, fee_to='速达物流'),
    p(D(2026, 3, 5), '零星农户', '小米', no='CG-013', qty=100, price=7.6),
    p(D(2026, 3, 20), '金穗米业', '长粒香大米5kg', no='CG-014', qty=100, price=32, wh='门市库'),
    p(D(2026, 4, 5), '金穗米业', '面粉25kg', no='CG-015', qty=40, price=92, note='录入本截止日期以后的'),
    p(D(2025, 9, 20), '金穗米业', '面粉25kg', no='CG-000', qty=10, price=90, hint='（开账以前的'),
]
CG_BAD = [
    p(D(2025, 12, 3), '不存在的供应商', '面粉25kg', qty=1, price=90, hint='供应商不在【供应商】表'),
    p(D(2026, 1, 12), '金穗米业', '面粉25kg', qty=2, unit='箱', price=90, hint='单位不是这个商品的单位'),
    p(D(2026, 2, 1), '张大伯', '稻谷（原粮）', price=1.3, hint='有商品要填数量'),
    p('2026-13-01', '金穗米业', '面粉25kg', qty=1, price=90, hint='日期不对'),
    p(D(2026, 2, 2), '香满园油厂', '花生油5L', qty=1, price=130, kind='增值税票', hint='发票类型只选'),
    p(D(2026, 2, 3), '金穗米业', '面粉25kg', qty=1, price=90, wh='三号库', hint='仓库不在【基础资料】的仓库表'),
    p(D(2026, 2, 4), '金穗米业', '面粉25kg', qty=1, price=90, fee=10, fee_to='不认识的车队', hint='运杂费付给的单位不在'),
]


def s(date, cus, prod=None, hint=None, **kw):
    r = dict(date=date, cus=cus, prod=prod, hint=hint)
    r.update(kw)
    return r


XS_ROWS = [
    s(D(2025, 10, 6), '宏达粮行', '长粒香大米5kg', no='XS-001', qty=10, unit='箱'),
    s(D(2025, 10, 10), '城东一中', '东北大米（散装）', no='XS-002', qty=500),
    s(D(2025, 10, 12), '零售散客', '花生油5L', no='XS-003', qty=15),
    s(D(2025, 10, 20), '好邻居超市', '大豆油5L', no='XS-004', qty=30, unit='箱', price=250),
    s(D(2025, 10, 25), '宏达粮行', '面粉25kg', no='XS-005', qty=50, price=98),
    s(D(2025, 11, 5), '老李粮店', '东北大米（散装）', no='XS-006', wh='门市库', qty=1, unit='吨', price=6300),
    s(D(2025, 11, 18), '宏达粮行', '长粒香大米5kg', no='XS-007', qty=-5, unit='箱', note='客户退货', hint='（客户退货'),
    s(D(2025, 11, 20), '城东一中', '小米', no='XS-008', qty=50, note='还没进货先卖了'),
    s(D(2025, 12, 5), '好邻居超市', None, no='XS-009', amt=-300, note='促销折让', hint='（只记金额'),
    s(D(2025, 12, 15), '宏达粮行', '花生油5L', no='XS-010', qty=10, unit='箱', price=520),
    s(D(2025, 12, 31), '零售散客', '东北大米（散装）', no='XS-011', wh='门市库', qty=200, price=6.5),
    s(D(2026, 1, 8), '零售散客', '东北大米（散装）', no='XS-012', qty=300),
    s(D(2026, 1, 20), '宏达粮行', '稻谷（原粮）', no='XS-013', qty=6000, price=1.45),
    s(D(2026, 1, 25), '宏达粮行', '面粉25kg', no='XS-014', qty=10, price=98, amt=1000, hint='注意：金额≠数量×单价'),
    s(D(2026, 2, 8), '好邻居超市', '大豆油5L', no='XS-015', qty=100, price=63),
    s(D(2026, 2, 25), '老李粮店', '玉米', no='XS-016', qty=2, price=2800),
    s(D(2026, 3, 10), '宏达粮行', '长粒香大米5kg', no='XS-017', qty=50, unit='袋', price=41, need='否', note='这单不开票'),
    s(D(2026, 3, 28), '城东一中', '小米', no='XS-018', qty=20, price=12.5),
    s(D(2026, 4, 10), '好邻居超市', '面粉25kg', no='XS-019', qty=20, price=99, note='录入本截止日期以后的'),
]
XS_BAD = [
    s(D(2026, 1, 15), '老王', '面粉25kg', qty=1, price=98, hint='客户不在【客户】表'),
    s(D(2026, 2, 11), '宏达粮行', '面粉25kg', price=98, hint='有商品要填数量'),
    s(D(2026, 2, 12), '宏达粮行', None, qty=5, amt=100, hint='填了数量要选商品'),
    s(D(2026, 2, 13), '好邻居超市', '面粉25kg', qty=2, unit='斤', price=5, hint='单位不是这个商品的单位'),
    s(D(2026, 2, 14), '宏达粮行', '面粉25kg', qty=3, price=98, rate='abc', hint='税率要填数字'),
]


def t(date, typ, prod, qty, hint=None, **kw):
    r = dict(date=date, typ=typ, prod=prod, qty=qty, hint=hint)
    r.update(kw)
    return r


TZ_ROWS = [
    t(D(2025, 10, 31), '盘点', '东北大米（散装）', 1480, note='月底盘点'),
    t(D(2025, 11, 30), '损耗', '稻谷（原粮）', 50, note='晾晒损耗'),
    t(D(2025, 12, 10), '调拨', '长粒香大米5kg', 30, wh2='门市库', hint='（调拨'),
    t(D(2025, 12, 31), '盘点', '东北大米（散装）', 790, wh='门市库'),
    t(D(2026, 1, 31), '盘点', '东北大米（散装）', 1190),
    t(D(2026, 2, 5), '损耗', '面粉25kg', 1, amt=50, hint='注意：金额只有其他入库才用'),
    t(D(2026, 2, 20), '其他出库', '花生油5L', 2, note='自己用'),
    t(D(2026, 2, 22), '其他入库', '小米', 20, amt=150, note='客户送的'),
    t(D(2026, 3, 15), '其他入库', '面粉25kg', 5, note='找到的，按平均成本'),
    t(D(2026, 3, 31), '盘点', '长粒香大米5kg', 128, wh='门市库'),
    t(D(2026, 3, 31), '盘点', '小米', 0, note='全部卖完了'),
    t(D(2026, 4, 20), '损耗', '稻谷（原粮）', 100, note='录入本截止日期以后的'),
]
TZ_BAD = [
    t(D(2026, 1, 10), '报废', '面粉25kg', 1, hint='类型只选'),
    t(D(2026, 1, 11), '调拨', '面粉25kg', 1, wh2='主仓库', hint='调入仓库跟调出仓库一样'),
    t(D(2026, 1, 12), '损耗', '面粉25kg', -5, hint='数量填正数'),
    t(D(2026, 1, 13), '盘点', '面粉25kg', None, hint='实盘数量没填'),
]


def z(date, memo, inc=None, out=None, acct=None, cus=None, sup=None, peer=None, hint=None, **kw):
    r = dict(date=date, memo=memo, inc=inc, out=out, acct=acct, cus=cus, sup=sup, peer=peer, hint=hint)
    r.update(kw)                       # cat typed over the light-green default
    return r


ZJ_ROWS = [
    z(D(2025, 9, 28), '开账前收的', 1000, cus='宏达粮行', hint='（开账以前的'),
    z(D(2025, 10, 3), '收宏达去年的货款', 12000, cus='宏达粮行'),
    z(D(2025, 10, 5), '付张大伯稻谷款', out=6305, acct='现金', sup='张大伯'),
    z(D(2025, 10, 6), '付金穗米业欠款', out=20000, sup='金穗米业'),
    z(D(2025, 10, 10), '付香满园油款', out=21100, sup='香满园油厂'),
    z(D(2025, 10, 15), '散客卖油', 2025, acct='微信', cus='零售散客'),
    z(D(2025, 10, 20), '仓库房租', out=2000, cat='房租仓储'),
    z(D(2025, 10, 25), '10 月工资', out=3500, cat='工资社保'),
    z(D(2025, 10, 31), '取现', out=5000, peer='现金'),
    z(D(2025, 11, 5), '老李粮店货款', 6300, acct='老板私户', cus='老李粮店'),
    z(D(2025, 11, 10), '好邻居货款', 7500, cus='好邻居超市'),
    z(D(2025, 11, 12), '付速达物流运费', out=200, sup='速达物流'),
    z(D(2025, 11, 15), '交 10 月增值税', out=1200, cat='增值税'),
    z(D(2025, 11, 20), '利息', 50, cat='利息收入'),
    z(D(2025, 11, 25), '手续费', out=30, cat='银行手续费'),
    z(D(2025, 12, 1), '借款', 100000, cat='借入款'),
    z(D(2025, 12, 5), '买烘干机', out=36000, cat='购置设备车辆'),
    z(D(2025, 12, 10), '送货运费', out=800, acct='现金', cat='送货运费'),
    z(D(2025, 12, 20), '付金穗米业', out=10000, sup='金穗米业'),
    z(D(2025, 12, 28), '城东一中货款', 1500, cus='城东一中'),
    z(D(2026, 1, 5), '附加税印花税', out=600, cat='附加税印花税'),
    z(D(2026, 1, 10), '散客卖米', 1920, acct='微信', cus='零售散客'),
    z(D(2026, 1, 15), '股东投入', 30000, cat='股东投入'),
    z(D(2026, 1, 20), '交押金', out=1000, cat='押金保证金'),
    z(D(2026, 1, 22), '临时工', out=600, acct='现金', cat='临时工工资'),
    z(D(2026, 2, 1), '宏达货款', 15000, cus='宏达粮行'),
    z(D(2026, 2, 5), '退好邻居多付的', out=500, cus='好邻居超市', hint='（退给客户的钱'),
    z(D(2026, 2, 10), '金穗米业退回多收的', 300, sup='金穗米业', hint='（供应商退回的钱'),
    z(D(2026, 2, 20), '所得税', out=2000, cat='所得税'),
    z(D(2026, 3, 1), '还借款', out=20000, cat='归还借款'),
    z(D(2026, 3, 2), '请宏达吃饭', out=120, cus='宏达粮行', cat='业务招待', hint='注意：这个类别不冲应收应付'),
    z(D(2026, 3, 5), '付零星农户小米', out=760, acct='现金', sup='零星农户'),
    z(D(2026, 3, 15), '卖旧叉车', 8000, cat='处置资产收入'),
    z(D(2026, 3, 25), '付香满园', out=15000, sup='香满园油厂'),
    z(D(2026, 3, 31), '罚款', out=500, cat='罚款滞纳金'),
    z(D(2026, 4, 15), '城东一中货款', 3000, cus='城东一中', note='录入本截止日期以后的'),
]
ZJ_BAD = [
    z(D(2026, 1, 25), '不知道什么钱', out=400, hint='收支类别没选'),
    z(D(2026, 2, 15), '老王给的钱', 1000, cus='老王', hint='客户不在【客户】表'),
    z(D(2026, 2, 16), '转到不存在的账户', out=300, peer='不存在的账户', hint='对方账户不对'),
    z(D(2026, 2, 17), '工商银行收的', 100, acct='工商银行', cat='其他收入', hint='账户不在【基础资料】的账户表'),
    z(D(2026, 2, 18), '一行两边', 100, 100, cat='其他收入', hint='一行只填收入或支出一边'),
]


def g(name, date, cost, hint=None, **kw):
    r = dict(name=name, date=date, cost=cost, hint=hint)
    r.update(kw)
    return r


GD_ROWS = [
    g('仓库货架', D(2024, 6, 15), 24000, kind='其他', note='开账前买的：开账前已提自动算'),
    g('烘干机', D(2025, 12, 5), 36000, kind='机器设备', life=120),
    g('旧叉车', D(2023, 3, 10), 15000, kind='机器设备', life=36, salv=0, pre=12000, dd=D(2026, 3, 15), note='3 月卖了'),
    g('电子秤', D(2026, 2, 10), 3000, kind='办公设备'),
    g('旧地磅', D(2020, 1, 1), 8000, dd=D(2025, 5, 1), hint='（开账以前已经处置了'),
]
GD_BAD = [
    g(None, D(2026, 1, 1), 500, hint='资产名称没填'),
    g('打包机', D(2026, 1, 5), 'abc', hint='原值要填正数'),
]

# ---------------------------------------------------------------- 发票（电子税务局导出的样子）
OURS = '示范粮油有限公司（假资料）'
B_HDR = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购方名称', '开票日期', '金额', '税额',
         '价税合计', '发票来源', '发票票种', '发票状态']
M_HDR = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购方名称', '开票日期', '税收分类编码',
         '特定业务类型', '货物或应税劳务名称', '规格型号', '单位', '数量', '单价', '金额', '税率', '税额', '价税合计', '发票来源', '发票票种',
         '发票状态']
ZP, PP, SG = '数电票（增值税专用发票）', '数电票（普通发票）', '农产品收购发票'


def b_row(n, no, sell, buy, date, amt, tax, kind=ZP, status='正常'):
    return [n, None, None, no, '91000000000000000X', sell, '92000000000000000Y', buy, date, amt, tax, round(amt + tax, 2), '电子发票服务平台',
            kind, status]


def d_row(n, no, sell, buy, date, goods, amt, rate, tax, kind=ZP, status='正常'):
    return [n, None, None, no, '91000000000000000X', sell, '92000000000000000Y', buy, date, '1010101', None, goods, None, None, None,
            None, amt, rate, tax, round(amt + tax, 2), '电子发票服务平台', kind, status]


def inv(cells, pick=None, dkp=None, hint=None):
    return dict(cells=cells, pick=pick, dkp=dkp, hint=hint)


def ds(y, m, d):
    return f'{y}-{m:02d}-{d:02d} 10:00:00'


XX_ROWS = [
    inv(['数电发票查询结果（示范）']),
    inv(B_HDR, hint='（表头）'),
    inv(b_row(1, '25000000000000000001', OURS, '示范宏达粮行有限公司', ds(2025, 10, 8), 1541.28, 138.72)),
    inv(b_row(2, '25000000000000000002', OURS, '好邻居商贸有限公司（示范）', ds(2025, 10, 22), 6880.73, 619.27)),
    inv(b_row(3, '25000000000000000003', OURS, '示范县城东第一中学', ds(2025, 10, 15), 2935.78, 264.22, kind=PP)),
    inv(b_row(4, '25000000000000000001', OURS, '示范宏达粮行有限公司', ds(2025, 10, 8), 1541.28, 138.72), hint='（重复贴的'),
    inv(b_row(5, '25000000000000000004', OURS, '好邻居商贸有限公司（示范）', ds(2025, 11, 1), 100, 9, status='已作废'), hint='（作废的'),
    inv(b_row(6, '25000000000000000005', OURS, '好邻居商贸有限公司（示范）', ds(2025, 12, 6), -275.23, -24.77)),
    inv(b_row(7, '25000000000000000006', OURS, '示范宏达粮行有限公司', ds(2025, 9, 20), 917.43, 82.57), hint='（开账以前开的票'),
    inv(b_row(8, '25000000000000000007', OURS, '某某贸易公司（示范）', ds(2026, 1, 10), 917.43, 82.57), hint='购方名称对不上'),
    inv(b_row(9, '25000000000000000008', OURS, '老李', ds(2026, 1, 12), 458.72, 41.28, kind=PP), pick='老李粮店',
        hint='注意：这家在【客户】表设的是不要发票'),
    inv(b_row(10, '25000000000000000009', OURS, '示范宏达粮行有限公司', ds(2026, 2, 2), 7981.65, 718.35)),
    inv(b_row(11, '25000000000000000010', OURS, '好邻居商贸有限公司（示范）', ds(2026, 2, 9), 5575.22, 724.78)),
    inv(['数电发票明细（示范）']),
    inv(M_HDR, hint='（表头）'),
    inv(d_row(1, '26000000000000000011', OURS, '示范县城东第一中学', ds(2026, 3, 29), '*谷物*小米', 229.36, '9%', 20.64, kind=PP)),
    inv(d_row(2, '25000000000000000002', OURS, '好邻居商贸有限公司（示范）', ds(2025, 10, 22), '*食用植物油*大豆油', 6880.73, '9%', 619.27),
        hint='（这张票的基础信息已经贴了'),
]
JX_ROWS = [
    inv(B_HDR, hint='（表头）'),
    inv(b_row(1, '25000000000000000101', '金穗米业有限公司（示范）', OURS, ds(2025, 10, 3), 5779.82, 520.18)),
    inv(b_row(2, '25000000000000000102', '示范香满园食品有限公司', OURS, ds(2025, 10, 8), 8807.34, 792.66)),
    inv(b_row(3, '25000000000000000103', '示范香满园食品有限公司', OURS, ds(2025, 10, 8), 10550.46, 949.54)),
    inv(b_row(4, '25000000000000000104', '张大伯', OURS, ds(2025, 10, 5), 6305, 0, kind=SG)),
    inv(b_row(5, '25000000000000000105', '丰收种植专业合作社（示范）', OURS, ds(2025, 11, 2), 9800, 0, kind=PP)),
    inv(b_row(6, '25000000000000000106', '金穗米业有限公司（示范）', OURS, ds(2025, 11, 10), 9908.26, 891.74), dkp='不抵扣'),
    inv(b_row(7, '25000000000000000107', '某某包装厂（示范）', OURS, ds(2025, 12, 1), 300, 39), hint='销方名称对不上'),
    inv(b_row(8, '25000000000000000108', '速达物流', OURS, ds(2026, 2, 15), 366.97, 33.03, kind=PP), hint='注意：这家在【供应商】表设的是无票'),
    inv(b_row(9, '25000000000000000109', '金穗米业有限公司（示范）', OURS, ds(2026, 1, 3), 100, 9, status='已作废'), hint='（作废的'),
    inv(b_row(10, '25000000000000000110', '李四', OURS, ds(2026, 3, 5), 760, 0, kind=SG), pick='零星农户'),
    inv(b_row(11, '25000000000000000111', '香满园油厂（示范）', OURS, ds(2026, 1, 10), 12935.78, 1164.22)),
    inv(M_HDR, hint='（表头）'),
    inv(d_row(1, '26000000000000000112', '丰收种植专业合作社（示范）', OURS, ds(2026, 2, 15), '*谷物*玉米', 12000, '免税', 0, kind=PP)),
    inv(d_row(2, '26000000000000000113', '金穗米业有限公司（示范）', OURS, ds(2026, 3, 20), '*谷物*大米', 2935.78, '9%', 264.22)),
]


def rows(clean):
    """all rows of each sheet (clean = without the rows typed wrong on purpose)"""
    bad = (lambda xs: []) if clean else (lambda xs: xs)
    return dict(cg=CG_ROWS + bad(CG_BAD), xs=XS_ROWS + bad(XS_BAD), tz=TZ_ROWS + bad(TZ_BAD), zj=ZJ_ROWS + bad(ZJ_BAD),
                gd=GD_ROWS + bad(GD_BAD), xx=[r for r in XX_ROWS if not clean or not r['hint'] or r['hint'].startswith('（')],
                jx=[r for r in JX_ROWS if not clean or not r['hint'] or r['hint'].startswith('（')],
                products=PRODUCTS + bad(BAD_PRODUCTS), customers=CUSTOMERS + bad(BAD_CUSTOMERS),
                suppliers=SUPPLIERS + bad(BAD_SUPPLIERS), cats=EXTRA_CATS + bad(BAD_CATS))


# ---------------------------------------------------------------- write them into the entry book
def fill_entry(wb, clean, small=False):
    from presets101 import CATS as PRE_CATS, ACCOUNTS as PRE_ACC
    R = rows(clean)
    ws = wb[JC]
    for k, v in SETTINGS.items():
        ws[f'B{SET[k]}'] = v
    if small:
        ws[f'B{SET["ttype"]}'] = '小规模纳税人'
    for i, (n, note_) in enumerate(WAREHOUSES):
        ws[f'{WHc["name"]}{WH0 + i}'] = n
        ws[f'{WHc["note"]}{WH0 + i}'] = note_
    for i, a in enumerate(PRE_ACC):
        if a[0] in ACC_OPEN:
            ws[f'{ACCc["open"]}{ACC0 + i}'] = ACC_OPEN[a[0]]
    for i, c in enumerate(R['cats']):
        rr = CAT0 + len(PRE_CATS) + i
        for k, v in zip(['name', 'type', 'item', 'note'], c[:4]):
            ws[f'{CATc[k]}{rr}'] = v
    ws = wb[SP]
    for i, pr in enumerate(R['products']):
        for k, v in zip(SP_INPUT, pr[:16]):
            ws[f'{SPc[k]}{R0 + i}'] = v
    for sh, lst, pre in ((KH, R['customers'], 1), (GY, R['suppliers'], 2)):
        ws = wb[sh]
        for rr in range(R0, R0 + 4):
            for k in PT_INPUT:
                ws[f'{PTc[k]}{rr}'] = None
        for i, pt in enumerate(lst):
            for k, v in zip(PT_INPUT, pt[:10]):
                ws[f'{PTc[k]}{R0 + i}'] = v

    def put(sh, C, rws, keys):
        ws_ = wb[sh]
        for i, row_ in enumerate(rws):
            for k in keys:
                if k in row_ and row_[k] is not None:
                    ws_[f'{C[k]}{R0 + i}'] = row_[k]
    put(CG, CGc, R['cg'], CG_INPUT + CG_CALC)
    put(XS, XSc, R['xs'], XS_INPUT + XS_CALC)
    put(TZ, TZc, R['tz'], TZ_INPUT)
    put(ZJ, ZJc, R['zj'], ZJ_INPUT + ZJ_CALC)
    put(GD, GDc, R['gd'], GD_INPUT)
    for sh, key in ((XX, 'xx'), (JX, 'jx')):
        ws_ = wb[sh]
        for i, v in enumerate(R[key]):
            for j, x in enumerate(v['cells']):
                if x is not None:
                    ws_.cell(R0 + i, 1 + j, x)
            if v['pick']:
                ws_[f'{FPc["pick"]}{R0 + i}'] = v['pick']
            if v['dkp']:
                ws_[f'{FPc["dkp"]}{R0 + i}'] = v['dkp']


# 首页 views: (label, 起始日期, 截止日期, 客户对账单 (单位, 起, 止), 供应商对账单 (单位, 起, 止))
VIEWS = [   # (label, 起始, 截止, 客户对账单, 供应商对账单, 录入本改成小规模纳税人)
    ('首页空着', None, None, (None, None, None), ('金穗米业', None, None), False),
    ('2025-10-01～2025-12-31', D(2025, 10, 1), D(2025, 12, 31), ('宏达粮行', D(2025, 10, 1), D(2025, 12, 31)), ('速达物流', None, None),
     False),
    ('2026-02-01～2026-06-30', D(2026, 2, 1), D(2026, 6, 30), ('城东一中', D(2026, 1, 1), None), ('张大伯', None, D(2026, 3, 31)), False),
    ('小规模纳税人 2025-10-01～2026-03-31', D(2025, 10, 1), None, ('好邻居超市', None, None), ('香满园油厂', None, None), True),
]
DEMO_VIEW = ('示范', None, None, ('宏达粮行', None, None), ('金穗米业', None, None), False)


def fill_report_for(view):
    from rbase101 import HOME, DK, DG

    def f(wb):
        wb[HOME]['B4'] = view[1]
        wb[HOME]['D4'] = view[2]
        for sh, (pn, a, b) in ((DK, view[3]), (DG, view[4])):
            wb[sh]['B3'] = pn
            wb[sh]['E3'] = a
            wb[sh]['G3'] = b
    return f
