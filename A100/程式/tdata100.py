"""A100 synthetic test: the made-up books (开账 2025-10-01, 录入本截止日期 2026-03-31) and how they are typed into the entry book.
Three companies (一般纳税人 / 小规模 / 待确认), eight accounts (公户、私户、现金、微信、支付宝、承兑汇票、员工代收), eight customers and five
suppliers; 销售安装 projects (设备＋安装 contracts with one 项目名称: one accepted in the period, one not yet: 在建成本、预收), a project
signed before 开账 and accepted after it (开账时的预收、在建成本、开账前已发生成本), a contract accepted before 开账 whose 质保金 comes
after it, a typed-over 收入确认日期, 终止, 排产 and 变更金额; 维保合同 (季付期末 started before 开账, 月付期初, 半年付期初, 年付期末,
提前终止, 快到期, 月费合计 typed, 维保金额 that does not divide by the months, 维保人); 采购合同 (before 开账 with 开账时未付, for a
project, 外包安装 with 质保金, 配件框架协议, one for a 维保合同); 收费单 with 维保人 and 提成 at two 税费率, a 配件单 used on a 收费单,
检验检测费 (paid not received, received not paid, settled, on a 维保合同, 应收 0), 资金台帐 (费用 on a contract, 付提成, 承兑汇票 received,
endorsed in part, discounted with interest, 员工代收, 往来款 with 期初 both ways, 待查), 电梯台账 (出厂编号, 辖区, 维保人) and the
电子税务局 exports pasted as they are, plus rows typed wrong (left out with --clean)."""
import calendar
import datetime as dt
from layout100 import *
from presets100 import CATS as PRE_CATS, PEOPLE as PRE_PEOPLE

D = dt.date
OPEN = D(2025, 10, 1)
ASOF = D(2026, 3, 31)
TITLE = '示范电梯（假资料）'
FLAGS = {'clean': False}

COS = [('甲公司', '甲电梯工程有限公司', '一般纳税人', 0.13, 0.06, 0.13, 0.15, None),
       ('乙公司', '乙电梯服务有限公司', '小规模纳税人', 0.01, 0.01, 0.01, 0.10, None),
       ('丙公司', '丙电梯配件有限公司', '待确认', None, None, None, None, '类型还没确认')]
ACCS = [  # 账户名称, 所属公司, 类型, 期初余额, 账号, 备注
    ('甲公司基本户', '甲公司', '公户', 300000, '6222 0000 1111', None),
    ('乙公司基本户', '乙公司', '公户', 50000, '6222 0000 2222', None),
    ('老板私户', '个人', '私户', 20000, None, None),
    ('现金', '甲公司', '现金', 3000, None, None),
    ('微信', '甲公司', '微信', None, None, None),
    ('支付宝', '乙公司', '支付宝', None, None, None),
    ('承兑汇票', '甲公司', '承兑汇票', None, None, '电子承兑汇票'),
    ('员工代收-沈元', '甲公司', '员工代收', None, None, '沈元替公司收的钱'),
]
PEOPLE = [p if p[0] != '刘发全' else ('刘发全', '维保', 0.4, None, '提成 40%') for p in PRE_PEOPLE]
CAT_OPEN = {'借入款': 100000, '股东投入': 500000, '押金保证金': 30000, '往来款': 20000}
CATS = [c if c[0] not in CAT_OPEN else c[:4] + (CAT_OPEN[c[0]],) + c[5:] for c in PRE_CATS] + [
    ('往来-外单位', '往来款', None, '其他应付款', 15000, '开账时欠外单位 15,000')]

CUS = [  # name, 开票名称, 要发票, 账期, 期初应收, 期初未开票, 联系人
    ('东湖物业', '东湖物业服务有限公司', None, None, 60000, 28800, '王经理'),
    ('南山置业', '南山置业集团有限公司', None, 2, 3900, None, None),
    ('翠园物业', None, '是', None, 8000, 8000, None),
    ('个人业主', None, '否', None, 1500, None, None),
    ('市一中', '某市第一中学', None, 6, None, None, '总务处'),
    ('北辰置地', '北辰置地有限公司', None, None, None, None, None),
    ('金桂物业', '金桂物业服务股份有限公司', None, None, 210000, 195000, None),
    ('老客户', None, None, None, None, None, None),
]
SUP = [
    ('恒达电梯', '恒达电梯设备有限公司', None, None, 270000, 50000, '李总'),   # 开账时欠 CA-2401 75,000、CA-2505 150,000、别的 45,000
    ('安装队张三', None, '否', 1, None, None, None),
    ('配件商A', '上海安达电梯配件有限公司', None, None, None, None, None),
    ('五金店', None, '否', None, 600, None, None),
    ('检测所', '某市特种设备检测研究院', None, None, None, None, None),
]

XA_ROWS = [
    dict(no='XA-2500', date=D(2024, 12, 1), cus='金桂物业', proj='金桂一期 2 台', units=2, amt=600000, arr=D(2025, 3, 1),
         acc=D(2025, 6, 1), note='开账前就验收了：开账以后才到质保金'),
    dict(no='XA-2501', date=D(2025, 8, 10), cus='金桂物业', proj='金桂花园 3 台', units=3, amt=900000, arr=D(2025, 9, 20),
         acc=D(2025, 11, 25), oc=180000, oi=180000, pcost=300000, note='开账前签、开账后验收：开账时欠到货款 180,000'),
    dict(no='XA-2502', date=D(2025, 11, 5), cus='南山置业', xtype='设备', proj='南山中心 6 台', units=6, amt=1800000, chg=50000,
         p=(0.3, 0.1, 0.5, 0.07, 0.03), plan=D(2025, 12, 10), arr=D(2026, 1, 10), note='设备合同：排产 10%，变更 50,000'),
    dict(no='XA-2508', date=D(2025, 12, 15), cus='南山置业', xtype='安装', proj='南山中心 6 台', amt=300000, rate=0.09,
         acc=D(2026, 2, 20), note='安装合同：2 月验收，整个项目确认'),
    dict(no='XA-2503', date=D(2025, 10, 15), cus='北辰置地', xtype='设备', proj='北辰广场 2 台', units=2, amt=500000, settle=480000,
         arr=D(2025, 12, 1), acc=D(2026, 1, 15), wy=2, conf=D(2026, 1, 31), note='结算少了 20,000；收入确认日期改了'),
    dict(no='XA-2509', date=D(2026, 1, 5), cus='北辰置地', xtype='安装', proj='北辰广场 2 台', amt=120000, note='安装还没验收：项目没确认'),
    dict(no='XA-2504', date=D(2025, 10, 20), cus='市一中', proj='教学楼 1 台', units=1, amt=300000, status='终止', conf=D(2026, 1, 20),
         note='只收了预付就不做了'),
    dict(no='XA-2505', date=D(2025, 12, 1), cus='北辰置地', co='乙公司', amt=200000, p=(0.5, 0, 0.5, 0, 0), arr=D(2026, 2, 1),
         acc=D(2026, 2, 20), need='否', note='两个节点各 50%，不要票'),
    dict(no='XA-2506', date=D(2026, 2, 10), cus='南山置业', xtype='安装', amt=400000, rate=0.09, note='只做安装 9%，还没验收'),
    dict(no='XA-2507', date=D(2026, 4, 10), cus='翠园物业', amt=600000, arr=D(2026, 5, 20), note='录入本截止日期以后签的'),
]
XA_BAD = [
    dict(no='XA-2502', date=D(2026, 1, 1), cus='南山置业', amt=1000, hint='合同号重复'),
    dict(no='XA-2599', date=D(2026, 1, 5), cus='不存在的客户', amt=1000, hint='客户不在【客户】表'),
    dict(no='XA-2598', date=D(2026, 1, 5), cus='北辰置地', hint='没填合同金额'),
    dict(no='WB-2599', date=D(2026, 1, 6), cus='市一中', amt=1000, hint='合同号跟【维保合同】重复'),
    dict(no='XA-2597', date=D(2026, 1, 7), cus='市一中', amt=5000, status='终止', hint='终止的合同要填收入确认日期'),
]
WB_ROWS = [
    dict(no='WB-2401', cus='东湖物业', proj='东湖城 12 台', wr='茅玉清', units=12, ufee=800, start=D(2025, 7, 1), end=D(2026, 6, 30),
         oc=28800, oi=28800, note='开账前开始的：第一季开账时还没收'),
    dict(no='WB-2501', date=D(2025, 10, 10), cus='东湖物业', proj='东湖二期 8 台', wr='沈元', units=8, ufee=750, start=D(2025, 10, 15),
         end=D(2026, 10, 14), cyc='月付', tm='期初'),
    dict(no='WB-2502', cus='翠园物业', wr='刘发全', units=5, ufee=900, start=D(2025, 11, 1), end=D(2026, 10, 31), cyc='半年付', tm='期初'),
    dict(no='WB-2503', cus='市一中', co='乙公司', units=2, ufee=600, start=D(2025, 12, 10), end=D(2026, 12, 9), cyc='年付', tm='期末',
         note='年底收一次，发票先开了'),
    dict(no='WB-2504', cus='北辰置地', wr='黄佳宾', units=4, ufee=700, start=D(2025, 10, 1), end=D(2026, 9, 30), stop=D(2026, 2, 15),
         note='提前终止'),
    dict(no='WB-2505', cus='南山置业', units=6, ufee=650, start=D(2025, 4, 21), end=D(2026, 4, 20), cyc='月付', tm='期末', oc=3900,
         note='4 月 20 日到期'),
    dict(no='WB-2506', cus='个人业主', co='乙公司', units=1, ufee=300, start=D(2026, 1, 1), end=D(2026, 12, 31), tm='期初'),
    dict(no='WB-2507', cus='金桂物业', fee=5000, start=D(2025, 6, 1), end=D(2026, 5, 31), oc=15000, note='月费合计直接填'),
    dict(no='WB-2508', cus='老客户', wr='沈元', units=2, wamt=10000, start=D(2025, 11, 10), end=D(2026, 6, 9), cyc='月付',
         note='维保金额 10,000、7 个月（月费除不尽）'),
]
WB_BAD = [
    dict(no='WB-2599', cus='市一中', units=1, ufee=100, start=D(2026, 1, 1), end=D(2026, 12, 31), hint='合同号跟【销售安装合同】重复'),
    dict(no='WB-2598', cus='东湖物业', units=1, ufee=100, start=D(2026, 3, 1), end=D(2026, 2, 1), hint='终止日期早于起始日期'),
    dict(no='WB-2597', cus='东湖物业', start=D(2026, 1, 1), end=D(2026, 12, 31), hint='没填月费'),
]
CA_ROWS = [
    dict(no='CA-2401', date=D(2025, 3, 1), sup='恒达电梯', content='去年的设备合同', amt=1500000, p=(0.3, 0, 0.6, 0.05, 0.05),
         arr=D(2025, 6, 1), acc=D(2025, 8, 1), oc=75000, oi=50000, note='开账前签的：开账时欠验收款 75,000，票还差 50,000'),
    dict(no='CA-2505', date=D(2025, 7, 1), sup='恒达电梯', xa='XA-2501', content='金桂花园设备', amt=500000, plan=D(2025, 8, 1),
         arr=D(2025, 9, 15), oc=150000, note='开账前签的：节点都在开账前（开账时的在建项目成本）'),
    dict(no='CA-2501', date=D(2025, 11, 10), sup='恒达电梯', xa='XA-2502', content='6 台电梯设备', amt=1080000, chg=20000,
         plan=D(2025, 12, 1), arr=D(2026, 1, 5), note='5% 定金、25% 排产、70% 货款，变更 20,000'),
    dict(no='CA-2502', date=D(2025, 10, 20), sup='安装队张三', xa='XA-2503', content='外包安装', amt=60000, p=(0, 0, 0, 0.9, 0.1),
         acc=D(2026, 1, 15)),
    dict(no='CA-2503', date=D(2025, 10, 1), sup='配件商A', mod='维修保养', content='配件框架协议（按单结算）', amt=0,
         p=(None, None, None, None, None)),
    dict(no='CA-2504', date=D(2026, 1, 5), sup='检测所', co='乙公司', mod='维修保养', xa='WB-2501', content='年检检测', amt=24000,
         p=(1, 0, 0, 0, 0), rate=0.06, note='挂维保合同'),
]
CA_BAD = [
    dict(no='CA-2501', date=D(2026, 1, 1), sup='恒达电梯', amt=100, hint='合同号重复'),
    dict(no='CA-2599', date=D(2026, 1, 2), sup='不存在的供应商', amt=100, hint='供应商不在【供应商】表'),
]
SF_ROWS = [
    dict(no='SF-2601', date=D(2025, 11, 12), cus='东湖物业', con='WB-2401', elev='E-0003', item='更换钢丝绳', qty=4, price=1200, wr='茅玉清',
         cost=2400),
    dict(no='SF-2601', date=D(2025, 11, 12), cus='东湖物业', con='WB-2401', item='人工费', amt=800, wr='茅玉清'),
    dict(no='SF-2602', date=D(2025, 12, 3), cus='个人业主', item='维修门机', qty=1, price=1500, wr='刘发全', cost=600),
    dict(no='SF-2603', date=D(2026, 1, 8), cus='翠园物业', co='乙公司', item='卖配件：按钮', spec='BA-21', qty=10, price=85, wr='沈元'),
    dict(no='SF-2604', date=D(2026, 2, 2), cus='南山置业', con='XA-2502', item='增项：轿厢装潢', amt=36000),
    dict(no=None, date=D(2026, 3, 10), cus='市一中', item='临时维修', qty=1, price=600, wr='黄佳宾', tcr=0.3),
    dict(no='SF-2605', date=D(2025, 9, 20), cus='东湖物业', item='开账前的维修', qty=1, price=100, hint='（开账以前的'),
    dict(no='SF-2607', date=D(2026, 3, 25), cus='翠园物业', con='WB-2502', mod='配件', item='换控制板', amt=4200, wr='刘发全', cost=2000),
    dict(no='SF-2608', date=D(2026, 5, 6), cus='北辰置地', item='5 月的维修', qty=2, price=450, wr='沈元'),
]
SF_BAD = [
    dict(no='SF-2606', date=D(2026, 3, 20), cus='北辰置地', con='WB-2501', item='挂错合同', amt=500, hint='关联合同是别的客户的'),
    dict(no='SF-2609', date=D(2026, 3, 21), cus='不存在的客户', item='x', amt=100, hint='客户不在【客户】表'),
    dict(no='SF-2603', date=D(2026, 1, 8), cus='东湖物业', item='同单号不同客户', amt=100, hint='同一个单号前面那一行的客户不一样'),
]
PJ_ROWS = [
    dict(no='PJ-2601', date=D(2025, 11, 10), sup='五金店', item='钢丝绳', qty=4, price=600, use='WB-2401', elev='E-0003'),
    dict(no='PJ-2602', date=D(2025, 12, 5), sup='配件商A', ca='CA-2503', item='门机', qty=2, price=3500, use='XA-2502'),
    dict(no='PJ-2602', date=D(2025, 12, 5), sup='配件商A', ca='CA-2503', item='光幕', qty=3, price=800),
    dict(no='PJ-2603', date=D(2026, 1, 20), sup='配件商A', item='按钮', qty=20, price=40, use='WB-2502'),
    dict(no=None, date=D(2026, 2, 25), sup='五金店', item='螺丝', amt=180),
    dict(no='PJ-2605', date=D(2025, 9, 5), sup='五金店', item='开账前买的', amt=100, hint='（开账以前的'),
    dict(no='PJ-2606', date=D(2026, 3, 18), sup='恒达电梯', item='主板', amt=5000, mod='销售安装', use='XA-2506'),
    dict(no='PJ-2608', date=D(2026, 1, 8), sup='配件商A', item='按钮（卖给翠园的）', qty=10, price=50, use='SF-2603'),
    dict(no='PJ-2609', date=D(2026, 1, 28), sup='五金店', item='北辰安装辅材', amt=1600, use='XA-2509'),
]
PJ_BAD = [
    dict(no='PJ-2604', date=D(2026, 3, 5), sup='恒达电梯', ca='CA-2503', item='挂错合同', amt=5000, hint='采购合同是别的供应商的'),
    dict(no='PJ-2607', date=D(2026, 3, 6), sup='五金店', item='没金额', qty=2, hint='没有金额'),
]
JY_ROWS = [
    dict(date=D(2025, 11, 5), sup='检测所', cus='东湖物业', wb='WB-2401', units=12, elev='东湖城 12 台', item='年检检验费', pay=1040, hand='沈琪'),
    dict(date=D(2026, 1, 8), sup='检测所', cus='翠园物业', units=5, item='年检检验费', pay=648, fdate=D(2026, 1, 12), hand='王军平'),
    dict(date=D(2026, 2, 10), sup='检测所', cus='市一中', units=2, item='检验费（不向客户收）', pay=688, rec=0, hand='沈琪'),
    dict(date=D(2026, 3, 2), sup='检测所', cus='南山置业', units=6, item='年检检验费', pay=1200, hand='沈琪'),
]
JY_BAD = [
    dict(date=D(2026, 3, 5), sup='检测所', cus='东湖物业', item='没金额', hint='没填应付金额'),
]
TZ_ROWS = [
    dict(date=D(2026, 1, 31), side='应收', party='东湖物业', ref='WB-2401', amt=-500, kind='扣款', note='电梯困人扣款'),
    dict(date=D(2026, 2, 28), side='应收', party='南山置业', ref='XA-2502', amt=-20000, kind='折让'),
    dict(date=D(2026, 3, 15), side='应付', party='恒达电梯', ref='CA-2501', amt=3000, kind='结算差额'),
    dict(date=D(2026, 1, 10), side='应收', party='个人业主', ref='SF-2602', amt=-200, kind='坏账核销'),
    dict(date=D(2025, 12, 31), side='应收', party='北辰置地', ref=None, amt=-1000, kind='折让', note='没挂合同'),
    dict(date=D(2026, 2, 5), side='应收', party='北辰置地', ref='XA-2509', amt=5000, kind='其他', note='北辰安装增项（项目没确认）'),
    dict(date=D(2026, 3, 3), side='应付', party='五金店', ref=None, amt=-100, kind='坏账核销', note='欠五金店的零头不用付了'),
]
TZ_BAD = [
    dict(date=D(2026, 3, 1), side=None, party='东湖物业', amt=100, hint='应收／应付要选'),
    dict(date=D(2026, 3, 2), side='应收', party='东湖物业', ref='XA-2502', amt=-100, hint='关联单号是别的单位的合同'),
]


def z(date, memo, inc=None, out=None, acct=None, cus=None, sup=None, peer=None, hint=None, **kw):
    r = dict(date=date, memo=memo, inc=inc, out=out, acct=acct, cus=cus, sup=sup, peer=peer, hint=hint)
    r.update(kw)                       # cat / ref / mod typed over the light-green default; hand / fdate / bill / bdue / note
    return r


ZJ_ROWS = [
    z(D(2025, 9, 28), '开账前收的', 1000, cus='东湖物业', hint='（开账以前的'),
    z(D(2025, 10, 8), '收金桂 XA-2501 到货款', 100000, cus='金桂物业', ref='XA-2501', hand='姚凯'),
    z(D(2025, 10, 10), '付恒达去年的验收款', out=75000, sup='恒达电梯', ref='CA-2401', fdate=D(2025, 10, 12), hand='马秀成'),
    z(D(2025, 10, 25), '收东湖城第一季维保费', 28800, cus='东湖物业', ref='WB-2401'),
    z(D(2025, 11, 1), '借款', 50000, cat='借入款', note='向朋友借的'),
    z(D(2025, 11, 15), '付恒达设备定金', out=54000, sup='恒达电梯', ref='CA-2501'),
    z(D(2025, 11, 20), '收南山中心预付款', 540000, cus='南山置业', ref='XA-2502'),
    z(D(2025, 11, 20), '付五金店', out=2400, acct='现金', sup='五金店', ref='PJ-2601'),
    z(D(2025, 11, 20), '付检测所 检1', out=1040, sup='检测所', ref='检1', hand='沈琪'),
    z(D(2025, 11, 30), '收北辰预付款', 150000, cus='北辰置地', ref='XA-2503'),
    z(D(2025, 12, 1), '提现', out=5000, peer='现金'),
    z(D(2025, 12, 5), '付恒达金桂设备欠款', out=150000, sup='恒达电梯', ref='CA-2505'),
    z(D(2025, 12, 10), '东湖付检验费', 1040, cus='东湖物业', ref='检1'),
    z(D(2025, 12, 15), '收市一中预付款', 90000, cus='市一中', ref='XA-2504'),
    z(D(2025, 12, 20), '收东湖二期 10～12 月', 18000, cus='东湖物业', ref='WB-2501'),
    z(D(2026, 1, 5), '收翠园维保费', 27000, cus='翠园物业', hint='注意：这个客户有几个合同'),
    z(D(2026, 1, 6), '付检测费', out=24000, acct='乙公司基本户', sup='检测所'),
    z(D(2026, 1, 15), '利息', 120, cat='利息收入'),
    z(D(2026, 1, 15), '付检测所 检2', out=648, sup='检测所', ref='检2'),
    z(D(2026, 1, 20), '收南山承兑汇票', 300000, acct='承兑汇票', cus='南山置业', ref='XA-2502', bill='HP-001', bdue=D(2026, 7, 20)),
    z(D(2026, 1, 25), '付张三安装费', out=54000, sup='安装队张三'),
    z(D(2026, 1, 25), '北辰安装人工', out=8000, cat='安装人工费', ref='XA-2509', hand='陈斌'),
    z(D(2026, 1, 30), '东湖二期维保材料', out=600, cat='工具耗材', ref='WB-2501'),
    z(D(2026, 1, 31), '还借款', out=30000, cat='归还借款'),
    z(D(2026, 2, 1), '私户转公户', out=50000, acct='老板私户', peer='甲公司基本户'),
    z(D(2026, 2, 1), '付配件商A', out=10000, sup='配件商A', ref='CA-2503'),
    z(D(2026, 2, 1), '借给某公司', out=10000, cat='往来款'),
    z(D(2026, 2, 5), '买工具（配件业务用）', out=1500, cat='工具耗材', mod='配件'),
    z(D(2026, 2, 10), '收南山中心到货款', 600000, cus='南山置业', ref='XA-2502'),
    z(D(2026, 2, 12), '南山项目招待', out=1200, cat='业务招待', ref='XA-2502'),
    z(D(2026, 2, 15), '收个人业主维修费', 1300, acct='微信', cus='个人业主', ref='SF-2602'),
    z(D(2026, 2, 15), '外单位转来', 8000, cat='往来-外单位'),
    z(D(2026, 2, 25), '承兑汇票背书给恒达', out=200000, acct='承兑汇票', sup='恒达电梯', ref='CA-2501', bill='HP-001'),
    z(D(2026, 3, 1), '收金桂承兑汇票', 50000, acct='承兑汇票', cus='金桂物业', ref='WB-2507', bill='HP-002', bdue=D(2026, 4, 10)),
    z(D(2026, 3, 1), '某公司还回', 4000, cat='往来款'),
    z(D(2026, 3, 5), '收北辰 XA-2505', 100000, acct='乙公司基本户', cus='北辰置地', ref='XA-2505'),
    z(D(2026, 3, 8), '沈元代收东湖维修费', 4000, acct='员工代收-沈元', cus='东湖物业', ref='SF-2601', hand='沈元'),
    z(D(2026, 3, 10), '付恒达设备到货款', out=500000, sup='恒达电梯', ref='CA-2501'),
    z(D(2026, 3, 12), '配件商A退款', 300, sup='配件商A', ref='PJ-2603'),
    z(D(2026, 3, 12), '沈元交回现金', out=3000, acct='员工代收-沈元', peer='现金', hand='沈元'),
    z(D(2026, 3, 15), '承兑汇票贴现', out=100000, acct='承兑汇票', peer='甲公司基本户', bill='HP-001'),
    z(D(2026, 3, 15), '贴现利息', out=1500, cat='贴现利息'),
    z(D(2026, 3, 20), '收东湖', 5000, cus='东湖物业', hint='注意：这个客户有几个合同'),
    z(D(2026, 3, 20), '南山付检验费', 1200, cus='南山置业', ref='检4'),
    z(D(2026, 3, 22), '收翠园承兑没写票号', 10000, acct='承兑汇票', cus='翠园物业', ref='WB-2502', hint='注意：承兑汇票收进来没填票据号'),
    z(D(2026, 3, 25), '付沈元提成', out=200, cat='付维保提成', hand='沈元'),
    z(D(2026, 3, 28), '退南山多收的', out=2000, cus='南山置业', ref='XA-2502'),
    z(D(2026, 3, 30), '收金桂维保费', 15000, cus='金桂物业', ref='WB-2507'),
    z(D(2026, 3, 31), '股东投入', 100000, acct='乙公司基本户', cat='股东投入'),
    z(D(2026, 3, 31), '交投标保证金', out=20000, cat='押金保证金'),
    z(D(2026, 4, 15), '收南山中心（4 月）', 300000, cus='南山置业', ref='XA-2502'),
    z(D(2026, 5, 31), '收东湖城维保费', 50000, cus='东湖物业', ref='WB-2401'),
    z(D(2026, 6, 10), '收翠园 XA-2507 预付', 180000, cus='翠园物业', ref='XA-2507'),
]
for _y, _m in ((2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3), (2026, 4), (2026, 5), (2026, 6)):
    _e = D(_y, _m, calendar.monthrange(_y, _m)[1])
    ZJ_ROWS.append(z(_e, f'{_m}月维保人员工资', out=20000 + 500 * (_m % 3), cat='维保人员工资'))
    ZJ_ROWS.append(z(D(_y, _m, 5), f'{_m}月房租', out=5000, cat='房租水电'))
    ZJ_ROWS.append(z(D(_y, _m, 18), f'{_m}月油费', out=800 + 37 * _m, acct='现金' if _m % 2 else None, cat='车辆油费过路'))
    if _m in (1, 4, 10):
        ZJ_ROWS.append(z(D(_y, _m, 15), '交税', out=8000 + 100 * _m, cat='税费'))
ZJ_BAD = [
    z(D(2026, 1, 10), '收付都填了', 100, 100, cus='东湖物业', hint='一行只填收入或支出一边'),
    z(D(2026, 1, 11), '没分类', out=50, hint='收支类别没选'),
    z(D(2026, 1, 12), '客户写错', 100, cus='东湖物业公司', hint='客户不在【客户】表'),
    z(D(2026, 1, 13), '转给自己', out=100, acct='现金', peer='现金', hint='对方账户不对'),
    z(D(2026, 1, 14), '挂错合同', 100, cus='北辰置地', ref='XA-2502', hint='关联单号是别的单位的合同'),
    z('2026年1月15日', '日期写成字', 100, cus='东湖物业', hint='日期不对'),
]

AREAS = ['嘉兴市-港区-乍浦港区', '嘉兴市-南湖区', '嘉兴市-秀洲区']


def elevators():
    out = []
    n = 0
    for w in WB_ROWS:
        units = w.get('units') or 3
        if w['no'] == 'WB-2501':
            units -= 1                                   # 台账少登一台：合同上的台数不一样（注意）
        for j in range(units):
            n += 1
            insp = D(2026, 1, 10) + dt.timedelta(days=(n * 37) % 330)
            out.append(dict(no=f'E-{n:04d}', reg=f'3101{n:06d}', area=AREAS[n % 3], user=(w.get('proj') or w['cus']),
                            addr=f'{w["cus"]} {j + 1} 号梯', con=w['no'], brand=('通力', '日立', '三菱')[n % 3], model='乘客电梯',
                            floors=f'{8 + n % 20}/{8 + n % 20}/{8 + n % 20}', insp=insp))
    out[4]['state'] = '停保'
    out[4]['note'] = '业主自己找了别家'
    out.append(dict(no='3101000999', user='新接的单位', con=None, insp=D(2026, 8, 1), hint='注意：没挂维保合同'))
    return out


DT_BAD = [dict(no='E-0001', user='重复登的', con='WB-2401', hint='出厂编号重复'),
          dict(no='E-9001', user='合同号写错', con='WB-9999', hint='维保合同号在【维保合同】里找不到')]

# ---- invoices: (cells A.., pick, ref, copick, hint); ref=None → the light-green default stays
BASIC = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '金额', '税额', '价税合计',
         '发票来源', '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']
DETAIL = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '税收分类编码', '特定业务类型',
          '货物或应税劳务名称', '规格型号', '单位', '数量', '单价', '金额', '税率', '税额', '价税合计', '发票来源', '发票票种', '发票状态', '是否正数发票',
          '发票风险等级', '开票人', '备注']
ZP, PP = '数电发票（增值税专用发票）', '数电发票（普通发票）'


def b_row(n, no, sell, buy, date, amt, tax, kind=ZP, status='正常'):
    return [n, None, None, no, '91000000000000000X', sell, '92000000000000000Y', buy, date, amt, tax, round(amt + tax, 2), '电子发票服务平台',
            kind, status, '是' if amt >= 0 else '否', '正常', '张会计', None]


def d_row(n, no, sell, buy, date, goods, amt, rate, tax, kind=ZP, status='正常'):
    return [n, None, None, no, '91000000000000000X', sell, '92000000000000000Y', buy, date, '304', None, goods, None, '项', 1, amt, amt, rate,
            tax, round(amt + tax, 2), '电子发票服务平台', kind, status, '是', '正常', '张会计', None]


def inv(cells, pick=None, ref=None, copick=None, hint=None):
    """ref=None keeps the light-green default (the party's only contract)"""
    return dict(cells=cells, pick=pick, ref=ref, copick=copick, hint=hint)


JIA, YI, BING = '甲电梯工程有限公司', '乙电梯服务有限公司', '丙电梯配件有限公司'
XX_ROWS = [
    inv(['全量发票查询（开具发票）导出'], ref=None),
    inv(BASIC, ref=None, hint='（表头）'),
    inv(b_row(1, '26310000000000000101', JIA, '东湖物业服务有限公司', '2025-10-20 10:12:00', 27169.81, 1630.19), ref='WB-2401'),
    inv(b_row(2, '26310000000000000102', JIA, '南山置业集团有限公司', '2025-11-25 09:00:00', 477876.11, 62123.89), ref='XA-2502'),
    inv(b_row(3, '26310000000000000103', JIA, '北辰置地有限公司', '2025-12-02 15:30:00', 132743.36, 17256.64), ref='XA-2503'),
    inv(b_row(4, '26310000000000000104', JIA, '翠园物业服务股份有限公司', '2026-01-06 11:00:00', 25471.7, 1528.3, PP), ref='WB-2502'),
    inv(b_row(5, '26310000000000000105', JIA, '南山置业集团有限公司', '2026-01-15 11:00:00', 1000, 130, PP, '已作废'), ref='XA-2502',
        hint='（作废的票'),
    inv(b_row(6, '26310000000000000106', JIA, '南山置业集团有限公司', '2026-03-01 08:30:00', -4424.78, -575.22), ref='XA-2502'),
    inv(b_row(7, '26310000000000000107', JIA, '金桂物业服务股份有限公司', '2025-09-15 08:30:00', 88495.58, 11504.42), ref=None,
        hint='（开账以前开的票'),
    inv(b_row(8, '26310000000000000108', JIA, '市一中后勤', '2026-03-12 14:00:00', 530.97, 69.03, PP), pick='市一中', ref=None,
        hint='注意：这家有几个合同'),
    inv(b_row(9, '26310000000000000109', YI, '某市第一中学', '2026-01-10 10:00:00', 14257.43, 142.57, PP), ref='WB-2503'),
    inv(b_row(10, '26310000000000000110', '丙电梯配件公司（旧名）', '翠园物业服务股份有限公司', '2026-02-14 10:00:00', 2000, 260, PP),
        copick='丙公司', ref=None, hint='注意：这家有几个合同'),
    inv(b_row(11, '26310000000000000102', JIA, '南山置业集团有限公司', '2025-11-25 09:00:00', 477876.11, 62123.89), ref='XA-2502',
        hint='（重复贴的'),
    inv(b_row(12, '26310000000000000112', JIA, '北辰置地有限公司', '2026-04-20 10:00:00', 9433.96, 566.04, PP), ref='WB-2504'),
    inv(b_row(13, '26310000000000000117', JIA, '南山置业集团有限公司', '2026-02-21 10:00:00', 247706.42, 22293.58), ref='XA-2508'),
]
XX_DETAIL = [
    inv([None]),
    inv(['发票明细导出']),
    inv(DETAIL, ref=None, hint='（表头）'),
    inv(d_row(1, '26310000000000000101', JIA, '东湖物业服务有限公司', '2025-10-20 10:12:00', '*现代服务*电梯维保费', 27169.81, '6%', 1630.19),
        ref='WB-2401', hint='（这张票的基础信息已经贴了'),
    inv(d_row(2, '26310000000000000113', JIA, '东湖物业服务有限公司', '2026-02-05 09:00:00', '*修理修配劳务*更换钢丝绳', 4247.79, '13%', 552.21),
        ref='SF-2601'),
    inv(d_row(3, '26310000000000000113', JIA, '东湖物业服务有限公司', '2026-02-05 09:00:00', '*修理修配劳务*人工费', 707.96, '13%', 92.04),
        ref='SF-2601'),
    inv(d_row(4, '26310000000000000114', YI, '个人业主', '2026-03-03 09:00:00', '*现代服务*电梯维保费', 297.03, '1%', 2.97, PP), ref='WB-2506',
        hint='注意：这家在【客户】表设的是不要发票'),
    inv(d_row(5, '26310000000000000113', JIA, '东湖物业服务有限公司', '2026-02-05 09:00:00', '*修理修配劳务*更换钢丝绳', 4247.79, '13%', 552.21),
        ref='SF-2601', hint='（重复贴的'),
]
XX_BAD = [
    inv(b_row(13, '26310000000000000115', JIA, '某某不认识的单位', '2026-02-20 10:00:00', 943.4, 56.6, PP), ref=None, hint='购方名称对不上客户'),
    inv(b_row(14, '26310000000000000116', '丁公司', '东湖物业服务有限公司', '2026-02-21 10:00:00', 943.4, 56.6, PP), ref='WB-2501',
        hint='销方名称对不上我们的公司'),
]
JX_ROWS = [
    inv(BASIC, ref=None, hint='（表头）'),
    inv(b_row(1, '26440000000000000201', '恒达电梯设备有限公司', JIA, '2025-12-01 10:00:00', 44247.79, 5752.21), ref='CA-2401'),
    inv(b_row(2, '26440000000000000202', '恒达电梯设备有限公司', JIA, '2025-11-16 10:00:00', 286725.66, 37274.34), ref='CA-2501'),
    inv(b_row(3, '26440000000000000203', '上海安达电梯配件有限公司', JIA, '2025-12-06 10:00:00', 8318.58, 1081.42)),
    inv(b_row(4, '26440000000000000204', '某市特种设备检测研究院', YI, '2026-01-06 10:00:00', 22641.51, 1358.49)),
    inv(b_row(5, '26440000000000000205', '恒达电梯设备有限公司', JIA, '2026-03-12 10:00:00', 442477.88, 57522.12), ref='CA-2501'),
]
JX_DETAIL = [
    inv(DETAIL, ref=None, hint='（表头）'),
    inv(d_row(1, '26440000000000000206', '上海安达电梯配件有限公司', JIA, '2026-01-21 10:00:00', '*电梯配件*按钮', 707.96, '13%', 92.04),
        ref='PJ-2603'),
]
JX_BAD = [
    inv(b_row(6, '26440000000000000207', '不认识的公司', JIA, '2026-02-01 10:00:00', 100, 13), ref=None, hint='销方名称对不上供应商'),
]


def data():
    bad = lambda lst: [] if FLAGS['clean'] else lst
    return dict(xa=XA_ROWS + bad(XA_BAD), wb=WB_ROWS + bad(WB_BAD), ca=CA_ROWS + bad(CA_BAD), sf=SF_ROWS + bad(SF_BAD),
                pj=PJ_ROWS + bad(PJ_BAD), jy=JY_ROWS + bad(JY_BAD), tz=TZ_ROWS + bad(TZ_BAD), zj=ZJ_ROWS + bad(ZJ_BAD),
                dt=elevators() + bad(DT_BAD), xx=XX_ROWS + bad(XX_BAD) + XX_DETAIL, jx=JX_ROWS + bad(JX_BAD) + JX_DETAIL)


# ============================================================================= write them into the entry book
def _table(ws, rows, cols, r0, r1, n_keys):
    for i in range(r1 - r0 + 1):
        p = rows[i] if i < len(rows) else (None,) * n_keys
        for k, v in zip(cols, p):
            ws[f'{k}{r0 + i}'] = v


def fill(wb):
    d = data()
    jc = wb[JC]
    jc[f'B{SET["name"]}'] = TITLE
    jc[f'B{SET["open"]}'] = OPEN
    jc[f'B{SET["asof"]}'] = ASOF
    _table(jc, COS, [COc[k] for k in ('name', 'full', 'ttype', 'r1', 'r2', 'r3', 'pr', 'note')], CO0, CO1, 8)
    _table(jc, ACCS, [ACCc[k] for k in ('name', 'co', 'type', 'open', 'no', 'note')], ACC0, ACC1, 6)
    _table(jc, PEOPLE, [RYc[k] for k in ('name', 'role', 'tc', 'phone', 'note')], RY0, RY1, 5)
    _table(jc, CATS, [CATc[k] for k in ('name', 'type', 'mod', 'item', 'open', 'note')], CAT0, CAT1, 6)
    for sh, lst in ((KH, CUS), (GY, SUP)):
        ws = wb[sh]
        for i, p in enumerate(lst):
            for k, v in zip(['name', 'inv_name', 'need', 'term', 'open', 'inv0', 'contact'], p):
                ws[f'{PTc[k]}{R0 + i}'] = v

    def put(sh, C, rows, keys, extra=None):
        ws = wb[sh]
        for i, r in enumerate(rows):
            x = R0 + i
            for k in keys:
                if k in r:
                    ws[f'{C[k]}{x}'] = r[k]
            if extra:
                extra(ws, x, r)

    def ratios(ws, x, r, C):
        if 'p' in r:
            for k, v in zip(('p1', 'p2', 'p3', 'p4', 'p5'), r['p']):
                ws[f'{C[k]}{x}'] = v
        for k in ('rate', 'conf'):
            if k in r:
                ws[f'{C[k]}{x}'] = r[k]
    put(XA, XAc, d['xa'], XA_INPUT, lambda ws, x, r: ratios(ws, x, r, XAc))
    put(CA, CAc, d['ca'], CA_INPUT, lambda ws, x, r: ratios(ws, x, r, CAc))
    put(WB, WBc, d['wb'], WB_INPUT + ['fee', 'rate'])
    put(DT, DTc, d['dt'], DT_INPUT)
    put(SF, SFc, d['sf'], SF_INPUT + ['amt', 'rate', 'cost', 'trate', 'tcr'])
    put(PJ, PJc, d['pj'], PJ_INPUT + ['amt', 'rate'])
    put(JY, JYc, d['jy'], JY_INPUT + ['no', 'wb', 'rec'])
    put(TZ, TZc, d['tz'], TZ_INPUT)
    put(ZJ, ZJc, d['zj'], ZJ_INPUT + ['cat', 'ref', 'mod'])
    for sh, rows in ((XX, d['xx']), (JX, d['jx'])):
        ws = wb[sh]
        for i, r in enumerate(rows):
            x = R0 + i
            for j, v in enumerate(r['cells']):
                ws.cell(x, 1 + j, v)
            if r['pick']:
                ws[f'{FPc["pick"]}{x}'] = r['pick']
            if r['copick']:
                ws[f'{FPc["copick"]}{x}'] = r['copick']
            if r['ref'] is not None:
                ws[f'{FPc["ref"]}{x}'] = r['ref'] or None


# ============================================================================= the three looks of the report book
# (首页 B4, D4, then the selectors of the new sheets: 项目明细 B4, 合同对账单 B3/F3/H3, 维保分户账 B4, 维保人提成 B4, 资金日记账 B3/E3/G3, 往来款 B4)
VIEWS = [dict(label='首页空着', b4=None, d4=None),
         dict(label='2025年第四季度', b4=D(2025, 10, 1), d4=D(2025, 12, 31), xdt='金桂花园 3 台', dz='恒达电梯', dz_b=D(2025, 7, 1),
              wf=2025, tc='茅玉清', rj='现金', rj_b=D(2025, 11, 1), wl='借入款'),
         dict(label='2026-02-01～06-30', b4=D(2026, 2, 1), d4=D(2026, 6, 30), xdt='北辰广场 2 台', dz='南山置业', dz_e=D(2026, 3, 31),
              tc='刘发全', rj='承兑汇票', wl='往来款')]


def fill_report_for(view):
    from rbase100 import HOME, XDS, DZS, WFS, TCS, RJS, WLS

    def f(wb):
        wb[HOME]['B4'] = view.get('b4')
        wb[HOME]['D4'] = view.get('d4')
        wb[XDS]['B4'] = view.get('xdt')
        wb[DZS]['B3'] = view.get('dz')
        wb[DZS]['F3'] = view.get('dz_b')
        wb[DZS]['H3'] = view.get('dz_e')
        wb[WFS]['B4'] = view.get('wf')
        wb[TCS]['B4'] = view.get('tc')
        wb[RJS]['B3'] = view.get('rj')
        wb[RJS]['E3'] = view.get('rj_b')
        wb[RJS]['G3'] = view.get('rj_e')
        wb[WLS]['B4'] = view.get('wl')
    return f
