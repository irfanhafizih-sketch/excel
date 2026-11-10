"""Made-up data of the A108 test (clearly fake names): 开账 2025-10-01, 录入本截止日期 2026-03-31; eight customers (one with * in
the name, one with an opening 代购余款, one walk-in), six suppliers, four other parties, twelve models (one is the number 980, one has
* and a space), half a year of 采购 (own stock, returns, rebates, 代购 purchases for six 代购单), 销售 (returns, 折让, a sale
before any purchase → negative stock), 代购单 (服务费 by rate, typed rate, fixed fee, 差价, 取消, delivered after 截止, not yet
bought), 库存调整, 资金台帐 (货款, 代购款, 往来款, 借款, 股东, 费用, 增值税, 内部转账, 待查), 往来调整 (all five types) and the
电子税务局 exports pasted as they are (title row, 基础信息 and 明细, the same invoice in both, pasted twice, 作废, 红字, before 开账,
a buyer picked by hand, a name only the 开票名称 matches) — plus rows typed wrong (left out with --clean)."""
import datetime as dt
from layout108 import *
from presets108 import ACCOUNTS as PRE_ACC, OTHERS as PRE_OT, CUSTOMERS as PRE_CUS, SUPPLIERS as PRE_SUP

D = dt.date
OPEN = D(2025, 10, 1)
ASOF = D(2026, 3, 31)
TITLE = '示范电脑配件（假资料）'
SETTINGS = dict(name=TITLE, open=OPEN, asof=ASOF, ttype='一般纳税人', rate=0.13, zsl=0.01, term_c=30, term_s=30, dg_mode='服务费',
                dg_fee=0.03, dg_rate=0.06, tax0=8000, loan0=None, cap0=200000)
ACC_OPEN = {'公司基本户': 250000, '老板私户': 30000, '现金': 5000, '微信': 2000}
ACC_NO = {'公司基本户': '6222 0000 1111 2222'}
OTHERS = list(PRE_OT) + [('员工小李', '员工', 1500, None, '开账时借支 1,500'), ('房东王先生', '个人', 6000, None, '门市押金'),
                         ('朋友陈某', '个人', None, None, None)]

CUS = list(PRE_CUS) + [  # 名称, 开票名称, 要发票, 账期, 期初应收, 期初代购余款, 期初往来, 期初未开票, 联系人, 电话, 备注
    ('星河科技', '星河科技有限公司', None, 30, 35000, None, None, 12000, '张经理', '138-0000-0001', None),
    ('蓝鲸网络', '蓝鲸网络技术有限公司', None, 15, None, 10000, None, None, None, None, '开账时替他保管代购款 10,000'),
    ('城东电脑城', None, '否', 7, -2000, None, None, None, None, None, '开账时预收 2,000'),
    ('启明学校', '某市启明学校', None, 60, 8000, None, None, 8000, '总务处', None, None),
    ('华信集团', '华信集团有限公司', None, 30, None, None, None, None, None, None, '代购客户'),
    ('金码*科技', '金码数码科技有限公司', None, 30, None, None, None, None, None, None, '名称里有 *'),
    ('无往来客户', None, None, None, None, None, None, None, None, None, None),
]
SUP = list(PRE_SUP) + [  # 名称, 开票名称, 默认发票, 账期, 期初应付, 期初往来, 期初未收票, 联系人, 电话, 备注
    ('英达分销', '英达电子分销有限公司', None, 30, 80000, None, 20000, '李总', None, None),
    ('存储之家', '深圳存储之家科技有限公司', '专票', 15, None, None, None, None, None, None),
    ('主板总代', '主板总代理有限公司', None, 30, -5000, None, None, None, None, '开账时预付 5,000'),
    ('显卡批发', None, '普票', 0, None, None, None, None, None, None),
    ('快达物流', None, '无票', None, None, None, None, None, None, None),
]
PRODUCTS = [  # 型号, 品名, 类别, 品牌, 单位, 参考售价, 参考成本, 期初数量, 期初金额, 备注
    ('i5-13400F', 'CPU i5-13400F 盒装', 'CPU', '英特尔', '个', 1099, None, 20, 18000, None),
    ('i7-14700K', 'CPU i7-14700K', 'CPU', '英特尔', '个', 2699, None, 4, 9600, None),
    ('R5-7600', 'CPU R5-7600', 'CPU', 'AMD', '个', 1149, 900, None, None, '先卖后买：成本按参考成本'),
    ('DDR5-16G-5600', '内存 16G DDR5 5600', '内存', '金士顿', '条', 329, None, 50, 13500, None),
    ('DDR5 16G*2套', '内存套条 32G（16G*2）', '内存', '金士顿', '套', 699, None, None, None, '型号有 * 和空格'),
    (980, '固态硬盘 980 1TB', '固态硬盘', '三星', '块', 399, None, 10, 3000, '型号是数字'),
    ('SN770-1T', '固态硬盘 SN770 1TB', '固态硬盘', '西数', '块', 459, None, None, None, None),
    ('B760M-PLUS', '主板 B760M', '主板', '华硕', '块', 899, None, None, None, None),
    ('RTX4060-8G', '显卡 RTX4060 8G', '显卡', '七彩虹', '块', 2399, None, 3, 6300, None),
    ('RTX4070S-12G', '显卡 RTX4070S 12G', '显卡', '七彩虹', '块', 4699, None, None, None, None),
    ('PSU-650W', '电源 650W 金牌', '电源', '长城', '个', 399, None, None, None, None),
    ('CASE-M2', '机箱 M2', '机箱', None, '个', 199, None, None, None, None),
]


def p(date, sup, model=None, qty=None, price=None, hint=None, **kw):
    r = dict(date=date, sup=sup, model=model, qty=qty, price=price, hint=hint)
    r.update(kw)
    return r


CG_ROWS = [
    p(D(2025, 10, 6), '英达分销', 'i5-13400F', 30, 880, no='CG2510-01'),
    p(D(2025, 10, 6), '英达分销', 'DDR5-16G-5600', 100, 255, no='CG2510-01'),
    p(D(2025, 10, 12), '存储之家', '980', 40, 290, no='CG2510-02', note='型号按文字填'),
    p(D(2025, 10, 18), '显卡批发', 'RTX4060-8G', 10, 2050, no='CG2510-03'),
    p(D(2025, 11, 3), '英达分销', 'i9-14900K', 2, 3800, no='CG2511-01', dg='DG2511-01', name='CPU i9-14900K', hint='（代购'),
    p(D(2025, 11, 3), '显卡批发', 'RTX4090-24G', 1, 14500, no='CG2511-02', dg='DG2511-01', name='显卡 RTX4090', hint='（代购'),
    p(D(2025, 11, 5), '主板总代', 'B760M-PLUS', 20, 690, no='CG2511-03'),
    p(D(2025, 11, 10), '英达分销', 'i5-13400F', -2, 880, no='CG2511-04', note='退货', hint='（退货给供应商'),
    p(D(2025, 11, 12), '零星采购', 'PSU-650W', 10, 300, no='CG2511-05'),
    p(D(2025, 11, 20), '英达分销', amt=-1500, note='十月返利', hint='（只记金额'),
    p(D(2025, 12, 1), '英达分销', 'i7-14700K', 5, 2350, no='CG2512-01'),
    p(D(2025, 12, 10), '存储之家', 'PM9A3-3.84T', 4, 2600, no='CG2512-02', dg='DG2512-01', name='企业级固态 3.84T', hint='（代购'),
    p(D(2025, 12, 15), '主板总代', 'R5-7600', 10, 950, no='CG2512-03'),
    p(D(2026, 1, 12), '主板总代', 'Z790-HERO', 2, 4000, no='CG2601-01', dg='DG2601-01', name='主板 Z790', hint='（代购'),
    p(D(2026, 1, 15), '英达分销', 'DDR5 16G*2套', 20, 560, no='CG2601-02'),
    p(D(2026, 1, 20), '存储之家', 'SN770-1T', 30, 380, no='CG2601-03', amt=11350, hint='注意：金额≠数量×单价'),
    p(D(2026, 2, 5), '存储之家', 980, 10, 300, no='CG2602-02', rate=0.13),
    p(D(2026, 2, 20), '零星采购', '机箱定制', 1, 1800, no='CG2602-01', dg='DG2602-01', hint='（代购'),
    p(D(2026, 3, 5), '显卡批发', 'RTX4070S-12G', 6, 4200, no='CG2603-01', kind='专票', rate=0.13, note='这次开了专票'),
    p(D(2026, 3, 25), '显卡批发', 'RTX4070-12G', 1, 4300, no='CG2603-02', dg='DG2603-02', name='显卡 RTX4070', hint='（代购'),
    p(D(2026, 4, 10), '英达分销', 'i5-13400F', 10, 870, no='CG2604-01'),
    p(D(2025, 9, 20), '英达分销', 'i5-13400F', 5, 880, no='CG2509-09', hint='（开账以前的'),
]
CG_BAD = [
    p(D(2026, 1, 5), '不存在的供应商', 'i5-13400F', 1, 880, hint='供应商不在【供应商】表'),
    p(D(2026, 1, 6), '英达分销', '不存在型号X', 1, 100, hint='型号不在【商品】表'),
    p(D(2026, 1, 7), '英达分销', None, 2, None, hint='填了数量要填型号'),
    p(D(2026, 1, 8), '英达分销', 'i5-13400F', 1, None, hint='没有金额'),
    p(D(2026, 1, 9), '存储之家', 'X99', 1, 100, dg='DG9999', hint='代购单号在【代购单】里找不到'),
    p(D(2026, 1, 10), '英达分销', 'i5-13400F', 1, 880, kind='增值税票', hint='发票只选'),
    p('2026年1月11日', '英达分销', 'i5-13400F', 1, 880, hint='日期不对'),
]


def s(date, cus, model=None, qty=None, hint=None, **kw):
    r = dict(date=date, cus=cus, model=model, qty=qty, hint=hint)
    r.update(kw)
    return r


XS_ROWS = [
    s(D(2025, 10, 10), '星河科技', 'i5-13400F', 10, no='XS2510-01'),
    s(D(2025, 10, 12), '城东电脑城', 'DDR5-16G-5600', 20, no='XS2510-02', price=329),
    s(D(2025, 10, 25), '启明学校', 980, 15, no='XS2510-03', note='型号按数字填'),
    s(D(2025, 11, 2), '星河科技', 'RTX4060-8G', 4, no='XS2511-01', price=2350),
    s(D(2025, 11, 15), '城东电脑城', 'DDR5-16G-5600', -2, no='XS2511-02', hint='（客户退货'),
    s(D(2025, 12, 5), '星河科技', amt=-500, note='折让', hint='（只记金额'),
    s(D(2025, 12, 12), '华信集团', 'R5-7600', 3, no='XS2512-01'),
    s(D(2025, 12, 20), '启明学校', 'B760M-PLUS', 5, no='XS2512-02', need='否'),
    s(D(2026, 1, 8), '金码*科技', 'i7-14700K', 2, no='XS2601-01'),
    s(D(2026, 1, 18), '星河科技', 'DDR5 16G*2套', 8, no='XS2601-02', price=699),
    s(D(2026, 1, 25), '启明学校', 'i7-14700K', 1, no='XS2601-03', rate='13%'),
    s(D(2026, 2, 10), '蓝鲸网络', 'SN770-1T', 12, no='XS2602-01'),
    s(D(2026, 2, 14), '零星客户', 'PSU-650W', 3, price=420, amt=1250, hint='注意：金额≠数量×单价'),
    s(D(2026, 3, 6), '星河科技', 'RTX4070S-12G', 2, no='XS2603-01', price=4699),
    s(D(2026, 3, 18), '华信集团', 'i5-13400F', 6, no='XS2603-02'),
    s(D(2026, 3, 20), '星河科技', amt=200, note='代收运费', hint='（只记金额'),
    s(D(2026, 4, 15), '星河科技', 'i5-13400F', 5, no='XS2604-01'),
    s(D(2025, 9, 28), '星河科技', 'i5-13400F', 1, hint='（开账以前的'),
]
XS_BAD = [
    s(D(2026, 1, 3), '不存在的客户', 'i5-13400F', 1, hint='客户不在【客户】表'),
    s(D(2026, 1, 4), '星河科技', 'i9-99999', 1, hint='型号不在【商品】表'),
    s(D(2026, 1, 5), '星河科技', None, 1, hint='填了数量要填型号'),
    s(D(2026, 1, 6), '星河科技', 'i5-13400F', 1, rate='abc', hint='税率要填数字'),
    s(D(2026, 1, 7), '星河科技', 'i5-13400F', 1, need='要', hint='要发票填 是 或 否'),
]


def o(no, date, cus, content=None, hint=None, **kw):
    r = dict(no=no, date=date, cus=cus, content=content, hint=hint)
    r.update(kw)
    return r


DG_ROWS = [
    o('DG2511-01', D(2025, 11, 1), '华信集团', '工作站配件（CPU、显卡）', dd=D(2025, 11, 8)),
    o('DG2512-01', D(2025, 12, 8), '蓝鲸网络', '企业级固态硬盘', mode='服务费', frate=0.05, dd=D(2025, 12, 15)),
    o('DG2601-01', D(2026, 1, 10), '华信集团', '主板 Z790', mode='差价', price=8600, dd=D(2026, 1, 20)),
    o('DG2602-01', D(2026, 2, 18), '星河科技', '定制机箱', mode='服务费', fee=300, dd=D(2026, 2, 25), need='否'),
    o('DG2603-01', D(2026, 3, 1), '华信集团', '取消的单', status='取消'),
    o('DG2603-02', D(2026, 3, 20), '蓝鲸网络', '显卡', dd=D(2026, 4, 5)),
    o('DG2603-03', D(2026, 3, 28), '城东电脑城', '电竞椅'),
    o('DG2603-04', D(2026, 3, 29), '华信集团', '还没谈好价', mode='差价', hint='注意：差价方式没填约定售价'),
]
DG_BAD = [
    o('DG2511-01', D(2026, 1, 1), '华信集团', '重复的单号', hint='代购单号重复'),
    o('DG2604-09', D(2026, 1, 2), '不存在的客户', 'x', hint='客户不在【客户】表'),
    o('DG2604-08', D(2026, 1, 3), '星河科技', 'x', mode='包干', hint='计费方式只选'),
]


def t(date, typ, model, qty, hint=None, **kw):
    r = dict(date=date, typ=typ, model=model, qty=qty, hint=hint)
    r.update(kw)
    return r


TZ_ROWS = [
    t(D(2025, 12, 31), '盘点', 'i5-13400F', 52, note='年底盘点少了一个'),
    t(D(2026, 1, 10), '损坏报废', 'DDR5-16G-5600', 2, note='运输损坏'),
    t(D(2026, 2, 1), '其他入库', 'CASE-M2', 5, amt=600, note='厂商赠送'),
    t(D(2026, 2, 2), '其他出库', 'CASE-M2', 1, note='样品'),
    t(D(2026, 2, 3), '其他入库', 'PSU-650W', 2, note='找到的'),
    t(D(2026, 3, 31), '盘点', 'RTX4060-8G', 9),
]
TZ_BAD = [
    t(D(2026, 1, 12), None, 'i5-13400F', 1, hint='类型没选'),
    t(D(2026, 1, 13), '损坏报废', '不存在型号', 1, hint='型号不在【商品】表'),
    t(D(2026, 1, 14), '损坏报废', 'i5-13400F', -1, hint='数量填正数'),
]


def z(date, memo, inc=None, out=None, acct=None, cus=None, sup=None, oth=None, peer=None, hint=None, **kw):
    r = dict(date=date, memo=memo, inc=inc, out=out, acct=acct, cus=cus, sup=sup, oth=oth, peer=peer, hint=hint)
    r.update(kw)                       # cat typed over the light-green default
    return r


ZJ_ROWS = [
    z(D(2025, 10, 1), '股东增资', 50000, cat='股东投入'),
    z(D(2025, 10, 5), '交英达押金', out=5000, sup='英达分销', cat='押金保证金'),
    z(D(2025, 10, 8), '付英达上月货款', out=80000, sup='英达分销'),
    z(D(2025, 10, 15), '收星河欠款', 35000, cus='星河科技'),
    z(D(2025, 10, 20), '城东电脑城货款', 6500, acct='微信', cus='城东电脑城'),
    z(D(2025, 10, 28), '华信代购款', 30000, cus='华信集团', cat='收代购款'),
    z(D(2025, 10, 31), '十月工资', out=9000, cat='工资社保'),
    z(D(2025, 11, 1), '房租（11月～1月）', out=6000, cat='房租物业'),
    z(D(2025, 11, 5), '员工小李借支', out=1000, acct='现金', oth='员工小李', cat='员工借支'),
    z(D(2025, 11, 10), '付存储之家', out=11600, sup='存储之家'),
    z(D(2025, 11, 12), '电脑城拿电源（现付）', out=3000, acct='现金', sup='零星采购'),
    z(D(2025, 11, 15), '付显卡批发', out=20500, sup='显卡批发'),
    z(D(2025, 11, 20), '收星河货款', 20000, cus='星河科技'),
    z(D(2025, 11, 30), '十一月工资', out=9200, cat='工资社保'),
    z(D(2025, 12, 1), '银行借款', 100000, cat='银行借款'),
    z(D(2025, 12, 5), '蓝鲸代购款', 8000, cus='蓝鲸网络', cat='收代购款'),
    z(D(2025, 12, 10), '付英达', out=50000, sup='英达分销'),
    z(D(2025, 12, 15), '交增值税', out=8000, cat='增值税'),
    z(D(2025, 12, 20), '星河借给我们周转', 20000, cus='星河科技', cat='借入款'),
    z(D(2025, 12, 25), '提现', out=5000, peer='现金'),
    z(D(2025, 12, 31), '利息', 85.6, cat='利息收入'),
    z(D(2025, 12, 31), '十二月工资', out=9300, cat='工资社保'),
    z(D(2026, 1, 5), '收回小李借支', 500, acct='现金', oth='员工小李', cat='员工借支'),
    z(D(2026, 1, 10), '启明学校货款', 8000, cus='启明学校'),
    z(D(2026, 1, 15), '运费', out=650, cat='运费快递'),
    z(D(2026, 1, 20), '附加税', out=960, cat='附加税印花税'),
    z(D(2026, 1, 31), '一月工资', out=9500, cat='工资社保'),
    z(D(2026, 2, 1), '房租（2月～4月）', out=6000, cat='房租物业'),
    z(D(2026, 2, 5), '付主板总代', out=20000, sup='主板总代'),
    z(D(2026, 2, 10), '老板拿钱', out=3000, acct='老板私户', oth='老板'),
    z(D(2026, 2, 16), '星河代购款', 2000, cus='星河科技', cat='收代购款'),
    z(D(2026, 2, 20), '银行手续费', out=35, cat='银行手续费'),
    z(D(2026, 2, 20), '定制机箱（代购，微信付）', out=1800, acct='微信', sup='零星采购'),
    z(D(2026, 2, 28), '二月工资', out=9500, cat='工资社保'),
    z(D(2026, 3, 1), '还银行借款', out=50000, cat='银行借款'),
    z(D(2026, 3, 8), '金码科技货款', 5398, cus='金码*科技'),
    z(D(2026, 3, 12), '英达退回多付的', 1200, sup='英达分销', hint='（供应商退回'),
    z(D(2026, 3, 15), '退城东多收的', out=300, cus='城东电脑城', hint='（退给客户'),
    z(D(2026, 3, 20), '罚款', out=200, acct='现金', cat='罚款滞纳金'),
    z(D(2026, 3, 25), '厂商补贴', 800, cat='厂商补贴'),
    z(D(2026, 3, 30), '退蓝鲸代购余款', out=1000, cus='蓝鲸网络', cat='退代购余款', hint='（退还客户的代购余款'),
    z(D(2026, 3, 31), '三月工资', out=9800, cat='工资社保'),
    z(D(2026, 3, 31), '所得税', out=1200, cat='所得税'),
    z(D(2026, 4, 10), '华信补代购款', 5000, cus='华信集团', cat='收代购款'),
    z(D(2026, 4, 20), '收星河', 30000, cus='星河科技'),
    z(D(2025, 9, 30), '开账前的', 1000, cus='星河科技', hint='（开账以前的'),
]
ZJ_BAD = [
    z(D(2026, 1, 10), '收付都填了', 100, 100, cus='星河科技', hint='一行只填收入或支出一边'),
    z(D(2026, 1, 11), '没分类', out=50, hint='收支类别没选'),
    z(D(2026, 1, 12), '客户写错', 100, cus='星河科技公司', hint='客户不在【客户】表'),
    z(D(2026, 1, 13), '转给自己', out=100, acct='现金', peer='现金', hint='对方账户不对'),
    z(D(2026, 1, 14), '两个单位', 100, cus='星河科技', sup='英达分销', hint='客户、供应商、其他单位只填一个'),
    z('2026年1月15日', '日期写成字', 100, cus='星河科技', hint='日期不对'),
    z(D(2026, 1, 16), '代购款没填客户', 100, sup='存储之家', cat='收代购款', hint='代购款要填客户'),
    z(D(2026, 2, 25), '不知道是什么', 520, hint='收支类别没选'),
]


# ---- 每个月整批进、整批出的内存和 CPU（英达分销进货，星河科技、城东电脑城拿货）：示范的规模才像个批发商。
# 星河下个月 12 日付款、城东一周内付，英达的货下个月 6 日付；三月的还没收、没付（截止日的应收应付）。
# (进货日, 内存进价, CPU进价, 星河拿货日, 内存售价, 城东拿货日, CPU售价)
BULK = [(D(2025, 10, 3), 255, 880, D(2025, 10, 9), 299, D(2025, 10, 16), 989),
        (D(2025, 11, 3), 250, 875, D(2025, 11, 10), 295, D(2025, 11, 17), 985),
        (D(2025, 12, 2), 248, 870, D(2025, 12, 9), 292, D(2025, 12, 16), 979),
        (D(2026, 1, 5), 252, 868, D(2026, 1, 12), 296, D(2026, 1, 19), 975),
        (D(2026, 2, 3), 258, 865, D(2026, 2, 9), 305, D(2026, 2, 16), 969),
        (D(2026, 3, 2), 260, 860, D(2026, 3, 9), 309, D(2026, 3, 16), 965)]
BQ = (300, 60, 280, 55)                # 每月：内存进 300 条、CPU 进 60 个；星河拿内存 280 条，城东拿 CPU 55 个


def _next(d, day_):
    return D(d.year + (d.month == 12), d.month % 12 + 1, day_)


def _bulk():
    cg, xs, zj = [], [], []
    for k, (d0, pd, pi, d1, sd, d2, si) in enumerate(BULK):
        no = f'{d0:%y%m}'
        cg += [p(d0, '英达分销', 'DDR5-16G-5600', BQ[0], pd, no=f'CG{no}-P'), p(d0, '英达分销', 'i5-13400F', BQ[1], pi, no=f'CG{no}-P')]
        xs += [s(d1, '星河科技', 'DDR5-16G-5600', BQ[2], no=f'XS{no}-P1', price=sd),
               s(d2, '城东电脑城', 'i5-13400F', BQ[3], no=f'XS{no}-P2', price=si)]
        zj.append(z(d2 + dt.timedelta(days=4), f'城东{d0.month}月 CPU 货款', BQ[3] * si, cus='城东电脑城'))
        if k < len(BULK) - 1:
            zj += [z(_next(d0, 6), f'付英达{d0.month}月整批货款', out=BQ[0] * pd + BQ[1] * pi, sup='英达分销'),
                   z(_next(d0, 12), f'收星河{d0.month}月内存货款', BQ[2] * sd, cus='星河科技')]
    return cg, xs, zj


def _merge(base, extra):
    """extra rows go in date order among the base rows (rows before 开账 at the end stay at the end)"""
    out = list(base)
    for r in sorted(extra, key=lambda r: r['date']):
        k = next((i for i, b in enumerate(out) if isinstance(b['date'], D) and b['date'] >= OPEN and b['date'] > r['date']), len(out))
        out.insert(k, r)
    return out


_cg, _xs, _zj = _bulk()
CG_ROWS = _merge(CG_ROWS, _cg)
XS_ROWS = _merge(XS_ROWS, _xs)
ZJ_ROWS = _merge(ZJ_ROWS, _zj)


def a(date, typ, amt, cus=None, sup=None, oth=None, hint=None, **kw):
    r = dict(date=date, typ=typ, amt=amt, cus=cus, sup=sup, oth=oth, hint=hint)
    r.update(kw)
    return r


WT_ROWS = [
    a(D(2025, 10, 20), '货款转代购款', 2000, cus='城东电脑城', note='预收的 2,000 转成代购款'),
    a(D(2026, 2, 10), '往来款抵货款', 5000, sup='英达分销', note='押金抵货款'),
    a(D(2026, 3, 15), '往来款抵货款', 10000, cus='星河科技', note='借给我们的抵货款'),
    a(D(2026, 3, 31), '代购余款抵货款', 2000, cus='华信集团'),
    a(D(2026, 3, 31), '坏账核销', 300, cus='启明学校', note='零头收不回来'),
    a(D(2026, 3, 31), '往来款核销', 200, oth='员工小李'),
]
WT_BAD = [
    a(D(2026, 1, 20), '代购余款抵货款', 100, sup='英达分销', hint='这个调整类型只用于客户'),
    a(D(2026, 1, 21), '坏账核销', 100, hint='没填单位'),
    a(D(2026, 1, 22), None, 100, cus='星河科技', hint='调整类型没选'),
    a(D(2026, 1, 23), '坏账核销', None, cus='星河科技', hint='没填金额'),
]

# ---- invoices: (cells A.., pick, hint)
BASIC = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '金额', '税额', '价税合计',
         '发票来源', '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']
DETAIL = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '税收分类编码', '特定业务类型',
          '货物或应税劳务名称', '规格型号', '单位', '数量', '单价', '金额', '税率', '税额', '价税合计', '发票来源', '发票票种', '发票状态', '是否正数发票',
          '发票风险等级', '开票人', '备注']
ZP, PP = '数电发票（增值税专用发票）', '数电发票（普通发票）'
OURS = '示范电脑配件有限公司'


def b_row(n, no, sell, buy, date, amt, tax, kind=ZP, status='正常'):
    return [n, None, None, no, '91000000000000000X', sell, '92000000000000000Y', buy, date, amt, tax, round(amt + tax, 2), '电子发票服务平台',
            kind, status, '是' if amt >= 0 else '否', '正常', '王会计', None]


def d_row(n, no, sell, buy, date, goods, amt, rate, tax, kind=ZP, status='正常'):
    return [n, None, None, no, '91000000000000000X', sell, '92000000000000000Y', buy, date, '109', None, goods, None, '个', 1, amt, amt, rate,
            tax, round(amt + tax, 2), '电子发票服务平台', kind, status, '是', '正常', '王会计', None]


def inv(cells, pick=None, hint=None):
    return dict(cells=cells, pick=pick, hint=hint)


XX_ROWS = [
    inv(['全量发票查询（开具发票）导出']),
    inv(BASIC, hint='（表头）'),
    inv(b_row(1, '26310000000000000101', OURS, '星河科技有限公司', '2025-10-12 10:12:00', 9725.66, 1264.34)),
    inv(b_row(2, '26310000000000000102', OURS, '星河科技有限公司', '2025-11-03 09:00:00', 8318.58, 1081.42)),
    inv(b_row(3, '26310000000000000103', OURS, '某市启明学校', '2025-10-26 15:30:00', 5296.46, 688.54)),
    inv(b_row(4, '26310000000000000104', OURS, '华信集团有限公司', '2025-11-09 11:00:00', 20144.25, 2618.75)),
    inv(b_row(5, '26310000000000000105', OURS, '星河科技有限公司', '2026-01-05 11:00:00', 1000, 130, PP, '已作废'), hint='（作废的票'),
    inv(b_row(6, '26310000000000000106', OURS, '星河科技有限公司', '2025-12-06 08:30:00', -442.48, -57.52)),
    inv(b_row(7, '26310000000000000107', OURS, '星河科技有限公司', '2025-09-20 08:30:00', 8849.56, 1150.44), hint='（开账以前开的票'),
    inv(b_row(8, '26310000000000000102', OURS, '星河科技有限公司', '2025-11-03 09:00:00', 8318.58, 1081.42), hint='（重复贴的'),
    inv(b_row(9, '26310000000000000108', OURS, '金码数码科技有限公司', '2026-01-08 14:00:00', 4777.88, 621.12)),
    inv(b_row(10, '26310000000000000109', OURS, '蓝鲸网络技术有限公司', '2026-02-10 10:00:00', 4874.34, 633.66)),
    inv(b_row(11, '26310000000000000111', OURS, '某市第一中学', '2026-01-26 10:00:00', 2388.5, 310.5), pick='启明学校'),
    inv(b_row(12, '26310000000000000113', OURS, '城东电脑城', '2026-03-16 10:00:00', 100, 13, PP), hint='注意：这家在【客户】表设的是不要发票'),
]
XX_DETAIL = [
    inv([None]),
    inv(['发票明细导出']),
    inv(DETAIL, hint='（表头）'),
    inv(d_row(1, '26310000000000000101', OURS, '星河科技有限公司', '2025-10-12 10:12:00', '*计算机配件*CPU', 9725.66, '13%', 1264.34),
        hint='（这张票的基础信息已经贴了'),
    inv(d_row(2, '26310000000000000112', OURS, '星河科技有限公司', '2026-03-06 09:00:00', '*计算机配件*显卡', 4158.41, '13%', 540.59)),
    inv(d_row(3, '26310000000000000112', OURS, '星河科技有限公司', '2026-03-06 09:00:00', '*计算机配件*显卡（第二张）', 4158.4, '13%', 540.6)),
    inv(d_row(4, '26310000000000000112', OURS, '星河科技有限公司', '2026-03-06 09:00:00', '*计算机配件*显卡', 4158.41, '13%', 540.59),
        hint='（重复贴的'),
]
XX_BAD = [
    inv(b_row(13, '26310000000000000110', OURS, '某某不认识的单位', '2026-02-20 10:00:00', 943.4, 56.6, PP), hint='购方名称对不上客户'),
]
JX_ROWS = [
    inv(BASIC, hint='（表头）'),
    inv(b_row(1, '26440000000000000201', '英达电子分销有限公司', OURS, '2025-10-07 10:00:00', 45929.2, 5970.8)),
    inv(b_row(2, '26440000000000000202', '深圳存储之家科技有限公司', OURS, '2025-10-13 10:00:00', 10265.49, 1334.51)),
    inv(b_row(3, '26440000000000000203', '主板总代理有限公司', OURS, '2025-11-06 10:00:00', 12212.39, 1587.61)),
    inv(b_row(4, '26440000000000000204', '显卡批发', OURS, '2025-10-19 10:00:00', 18141.59, 2358.41, PP)),
    inv(b_row(5, '26440000000000000205', '英达电子分销有限公司', OURS, '2025-11-04 10:00:00', 6725.66, 874.34)),
    inv(b_row(7, '26440000000000000207', '快达物流', OURS, '2026-01-05 10:00:00', 100, 0, PP), hint='注意：这家在【供应商】表设的是无票'),
]
JX_DETAIL = [
    inv(DETAIL, hint='（表头）'),
    inv(d_row(1, '26440000000000000208', '主板总代理有限公司', OURS, '2025-12-16 10:00:00', '*计算机配件*CPU', 8407.08, '13%', 1092.92)),
]
JX_BAD = [
    inv(b_row(6, '26440000000000000206', '某个不认识的公司', OURS, '2026-02-01 10:00:00', 100, 13), hint='销方名称对不上供应商'),
]



def _bulk_invoices():
    xx, jx = [], []
    for k, (d0, pd, pi, d1, sd, d2, si) in enumerate(BULK[:-1]):
        tot = BQ[2] * sd
        net = round(tot / 1.13, 2)
        xx.append(inv(b_row(20 + k, f'2631000000000000{201 + k:04d}', OURS, '星河科技有限公司', f'{d1:%Y-%m-%d} 16:00:00', net, round(tot - net, 2))))
        tot = BQ[0] * pd + BQ[1] * pi
        net = round(tot / 1.13, 2)
        jx.append(inv(b_row(20 + k, f'2644000000000000{301 + k:04d}', '英达电子分销有限公司', OURS, f'{d0 + dt.timedelta(days=1):%Y-%m-%d} 10:00:00',
                            net, round(tot - net, 2))))
    return xx, jx


_xx, _jx = _bulk_invoices()
XX_ROWS = XX_ROWS + _xx
JX_ROWS = JX_ROWS + _jx


def rows(clean):
    bad = lambda lst: [] if clean else lst
    return dict(cg=CG_ROWS + bad(CG_BAD), xs=XS_ROWS + bad(XS_BAD), dg=DG_ROWS + bad(DG_BAD), tz=TZ_ROWS + bad(TZ_BAD),
                zj=ZJ_ROWS + bad(ZJ_BAD), wt=WT_ROWS + bad(WT_BAD), xx=XX_ROWS + bad(XX_BAD) + XX_DETAIL, jx=JX_ROWS + bad(JX_BAD) + JX_DETAIL)


# ============================================================================= write them into the entry book
def fill_entry(wb, clean):
    d = rows(clean)
    jc = wb[JC]
    for k, v in SETTINGS.items():
        jc[f'B{SET[k]}'] = v
    for i, acc in enumerate(PRE_ACC):
        jc[f'{ACCc["open"]}{ACC0 + i}'] = ACC_OPEN.get(acc[0])
        jc[f'{ACCc["no"]}{ACC0 + i}'] = ACC_NO.get(acc[0])
    for i, row in enumerate(OTHERS):
        for k, v in zip(['name', 'kind', 'open', 'contact', 'note'], row):
            jc[f'{OTc[k]}{OT0 + i}'] = v
    for sh, C, inputs, lst in ((KH, KHc, KH_INPUT, CUS), (GY, GYc, GY_INPUT, SUP)):
        ws = wb[sh]
        for i, row in enumerate(lst):
            for k, v in zip(inputs, row):
                ws[f'{C[k]}{R0 + i}'] = v
    ws = wb[SP]
    for i, row in enumerate(PRODUCTS):
        for k, v in zip(SP_INPUT, row):
            ws[f'{SPc[k]}{R0 + i}'] = v

    def put(sh, C, rws, keys):
        ws = wb[sh]
        for i, r in enumerate(rws):
            for k in keys:
                if k in r and r[k] is not None:
                    ws[f'{C[k]}{R0 + i}'] = r[k]
    put(CG, CGc, d['cg'], CG_INPUT + CG_CALC)
    put(XS, XSc, d['xs'], XS_INPUT + XS_CALC)
    put(DG, DGc, d['dg'], DG_INPUT + DG_CALC)
    put(TZ, TZc, d['tz'], TZ_INPUT)
    put(ZJ, ZJc, d['zj'], ZJ_INPUT + ZJ_CALC)
    put(WT, WTc, d['wt'], WT_INPUT)
    for sh, rws in ((XX, d['xx']), (JX, d['jx'])):
        ws = wb[sh]
        for i, r in enumerate(rws):
            for j, v in enumerate(r['cells']):
                ws.cell(R0 + i, 1 + j, v)
            if r['pick']:
                ws[f'{FPc["pick"]}{R0 + i}'] = r['pick']


# ============================================================================= the 首页 views (and the two statements' selectors)
# (label, 起始, 截止, 客户对账单 (客户, 起, 止), 供应商对账单 (供应商, 起, 止))
VIEWS = [('首页空着', None, None, ('华信集团', D(2025, 11, 1), None), ('英达分销', None, None)),
         ('2025年第四季度', D(2025, 10, 1), D(2025, 12, 31), (None, None, None), ('显卡批发', D(2025, 11, 1), D(2025, 12, 31))),
         ('2026-02-01～06-30', D(2026, 2, 1), D(2026, 6, 30), ('蓝鲸网络', None, None), ('存储之家', None, D(2026, 5, 31)))]
DEMO_VIEW = ('示范', None, None, ('华信集团', None, None), ('英达分销', None, None))


def fill_report_for(view):
    def f(wb):
        from rbase108 import HOME, DK, DGS
        ws = wb[HOME]
        ws['B4'] = view[1]
        ws['D4'] = view[2]
        for sh, sel in ((DK, view[3]), (DGS, view[4])):
            w = wb[sh]
            w['B3'], w['E3'], w['G3'] = sel
    return f
