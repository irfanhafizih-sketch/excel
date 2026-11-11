"""Made-up data of the A088 test (clearly fake names): 开账 2025-10-01, 录入本截止日期 2026-03-31; eight own accounts, six 挂靠单位
(different fee / tax rules, one with an opening balance, one we owe at opening, one without contracts), four sites (site 1 has ten
contracts under four 挂靠单位, site 3 started before opening and is finished, site 4 has none), sixteen 往来单位; half a year of
产值确认 with retentions, 应付登记, 资金台帐 (both 挂靠 flows of the requirement: we fund a 挂靠单位 that pays suppliers; the owner
pays a 挂靠单位 that pays a supplier, deducts its fee and transfers the rest to a personal card; owners paying us directly, direct
site costs, company costs, loans, deposits, shareholder money, transfers), 往来调整 (all seven types), 借款, and the 电子税务局
exports pasted as they are — plus rows typed wrong (left out with --clean)."""
import datetime as dt
from layout088 import *

D = dt.date
OPEN = D(2025, 10, 1)
ASOF = D(2026, 3, 31)
TITLE = '示范建筑（假资料）'
SETTINGS = dict(name=TITLE, open=OPEN, asof=ASOF, term=30, need='要', remind=30, cap0=100000, vat=0.09, vmode='按发票税额', fj=0.12,
                yh=0.0003, qs=0, yj=0, sl=0, gl=0, qt=0, base='含税')
ACCOUNTS = [  # 名称, 类型, 所属, 期初, 备注
    ('农行【张0001】', '个人户', '张总', 80000, None), ('农行【李0002】', '个人户', '李总', 100000, None), ('农商行【张0003】', '个人户', '张总', None, None),
    ('【示范甲】建行', '公司户', '示范甲', 200000, None), ('【示范甲】招行', '公司户', '示范甲', 50000, None), ('【示范乙】工行', '公司户', '示范乙', None, None),
    ('现金', '现金', None, 5000, None), ('微信', '微信', None, 10000, None)]
HOSTS = [  # name, inv_name, vat, vmode, fj, yh, qs, yj, sl, gl, qt, base, open, contact, note   (None = keep the 淡绿 default)
    ('甲建设集团', '甲建设集团有限公司', None, None, None, None, None, 0.01, 0.0006, 0.02, None, None, None, '甲会计', None),
    ('乙建筑公司', '乙建筑工程有限公司', 0.03, '按税率', 0.06, None, None, 0.005, None, 0.015, None, '不含税', None, None, None),
    ('丙市政公司', '丙市政工程有限公司', None, None, None, None, 0.01, None, 0.001, 0.03, 0.005, None, 20000, None, '开账时它账上有我们 2 万'),
    ('丁建材公司', '丁建材有限公司', 0.13, '不扣', 0, None, None, None, None, 0.01, None, None, None, None, None),
    ('戊工程公司', '戊工程有限公司', None, None, None, None, None, None, None, 0.025, None, None, -5000, None, '开账时我们欠它 5,000'),
    ('己挂靠公司', None, None, None, None, None, None, None, None, None, None, None, None, None, '还没有合同'),
]
SITES = [  # name, full, owner, start, status, cost0, note
    ('示范一号工地', '示范市一号地块道路及景观工程', '示范开发公司', D(2025, 8, 1), None, 120000, None),
    ('示范二号工地', '示范二号厂房工程', '示范城投公司', D(2025, 11, 1), None, None, None),
    ('示范三号工地', '示范学校改造工程', '示范学校', D(2025, 5, 1), '完工', 300000, '开账前就开工、已完工'),
    ('示范四号工地', None, None, None, '停工', None, '还没有合同'),
]
UNITS = [  # name, typ, inv_name, site, cost, need, term, ap0, wl0, ln0, inv0, contact, phone, note
    ('示范开发公司', '业主', '示范开发有限公司', None, None, None, None, None, None, None, None, '刘经理', '138-0000-1001', None),
    ('示范城投公司', '业主', '示范城市投资有限公司', None, None, None, None, None, 50000, None, None, None, None, '开账时交了履约保证金 5 万'),
    ('示范学校', '业主', '示范市第一学校', None, None, None, None, None, None, None, None, None, None, None),
    ('示范建材', '供应商', '示范建材贸易有限公司', '示范一号工地', '材料费', '要', 30, 30000, None, None, 10000, None, None, None),
    ('示范设备租赁', '供应商', '示范设备租赁有限公司', None, '机械租赁费', '要', 15, None, None, None, None, None, None, None),
    ('示范石化', '供应商', '示范石化销售有限公司', None, '燃油费', '要', 0, None, None, None, None, None, None, None),
    ('张师傅班组', '班组', None, '示范一号工地', '人工费', '不要', None, None, None, None, None, None, None, None),
    ('李师傅劳务队', '班组', '李师傅劳务有限公司', '示范二号工地', '劳务分包', '要', None, -8000, None, None, None, None, None, '开账时预付 8,000'),
    ('示范检测中心', '供应商', None, None, '检测试验费', None, None, None, None, None, None, None, None, None),
    ('示范运输', '供应商', None, None, '运输费', '不要', None, None, None, None, None, None, None, None),
    ('王某某', '个人', None, None, None, None, None, None, None, 3000, None, None, None, '开账时欠我们 3,000（JK-001）'),
    ('赵某某', '个人', None, None, None, None, None, None, None, None, None, None, None, None),
    ('刘某某', '个人', None, None, None, None, None, None, None, None, None, None, None, '借钱给我们的'),
    ('示范物业', '其他', None, None, None, None, None, None, 6000, None, None, None, None, '办公室押金'),
    ('示范*材料', '供应商', None, '示范一号工地', '材料费', None, None, None, None, None, None, None, None, '名称里有 *'),
    ('无往来单位', '供应商', None, None, None, None, None, None, None, None, None, None, None, None),
]


def ht(site, name, host, amt, **kw):
    r = dict(site=site, name=name, host=host, amt=amt)
    r.update(kw)
    return r


HT_ROWS = [
    ht('示范一号工地', '一号001', '甲建设集团', 4600000, no='111000000B2021000600HK', cname='道路工程', sdate=D(2025, 8, 19), r1=0.01, r2=0.2,
       r3=0.03, r4=0.02, wm=3, due=D(2026, 6, 30), q0=1700000, t0=442000, i0=1500000, rc0=1200000),
    ht('示范一号工地', '一号002', '甲建设集团', 3260000, no='111000000B2021002300HJ', cname='景观工程', sdate=D(2025, 10, 29), acc=D(2026, 1, 20),
       accb='是', samt=3250000, setb='否'),
    ht('示范一号工地', '一号003', '乙建筑公司', 2700000, sdate=D(2025, 11, 20), r1=0.01, r3=0.03, wm=6),
    ht('示范一号工地', '一号004', '乙建筑公司', 800000, sdate=D(2025, 12, 1)),
    ht('示范一号工地', '一号005', '乙建筑公司', 500000, sdate=D(2026, 1, 5), due=D(2026, 4, 15)),
    ht('示范一号工地', '一号006', '丙市政公司', 1200000, sdate=D(2025, 10, 10), r3=0.03, wm=3, acc=D(2025, 12, 20), accb='是'),
    ht('示范一号工地', '一号007', '丙市政公司', 900000, sdate=D(2026, 2, 1)),
    ht('示范一号工地', '一号008', '丁建材公司', 600000, sdate=D(2025, 10, 15), vat=0.13, note='材料供应'),
    ht('示范一号工地', '一号009', '丁建材公司', 400000, sdate=D(2026, 3, 1), owner='示范城投公司', note='城投那一块'),
    ht('示范一号工地', '一号010', '甲建设集团', 1000000, sdate=D(2026, 2, 15), gl=0.025, note='这份合同管理费 2.5%'),
    ht('示范二号工地', '二号001', '戊工程公司', 2000000, sdate=D(2025, 11, 1), r2=0.1),
    ht('示范二号工地', '二号002', '甲建设集团', 800000, sdate=D(2026, 1, 10)),
    ht('示范三号工地', '三号001', '乙建筑公司', 1500000, sdate=D(2025, 5, 1), q0=1400000, t0=70000, i0=1300000, rc0=1100000, acc=D(2025, 9, 30),
       accb='是', wm=12, samt=1450000, setb='是'),
]
HT_BAD = [
    ht('示范一号工地', '一号003', '乙建筑公司', 100000, hint='合同简称重复'),
    ht('示范二号工地', '二号099', '不存在的挂靠', 100000, hint='挂靠单位不在【挂靠单位】表'),
]


def cz(date, h, qv, hint=None, **kw):
    r = dict(date=date, ht=h, qv=qv, hint=hint)
    r.update(kw)
    return r


CZ_ROWS = [
    cz(D(2025, 10, 25), '一号001', 400000, period='第5期', ded=2000, wage=40000),
    cz(D(2025, 11, 25), '一号001', 350000, period='第6期', wage=35000),
    cz(D(2025, 12, 25), '一号001', 350000, period='第7期', wage=30000),
    cz(D(2026, 1, 25), '一号001', 300000, period='第8期', t2=50000, note='保留金这期只扣 5 万'),
    cz(D(2026, 2, 25), '一号001', 280000, period='第9期'),
    cz(D(2026, 3, 25), '一号001', 300000, period='第10期', ded=1500),
    cz(D(2025, 11, 30), '一号002', 1600000, period='第1期'),
    cz(D(2026, 1, 15), '一号002', 1650000, period='结算'),
    cz(D(2025, 12, 20), '一号003', 500000, period='第1期'),
    cz(D(2026, 2, 20), '一号003', 600000, period='第2期', wage=60000),
    cz(D(2025, 11, 30), '一号006', 600000, period='第1期'),
    cz(D(2025, 12, 15), '一号006', 400000, period='第2期'),
    cz(D(2025, 12, 31), '二号001', 700000, period='第1期'),
    cz(D(2026, 3, 20), '二号001', 600000, period='第2期'),
    cz(D(2025, 12, 10), '三号001', 50000, period='尾款'),
    cz(D(2026, 3, 10), '一号005', 200000, period='第1期'),
    cz(D(2025, 9, 25), '一号001', 100000, hint='（开账以前的'),
]
CZ_BAD = [
    cz(D(2026, 1, 5), None, 1000, hint='合同没填'),
    cz(D(2026, 1, 6), '一号099', 1000, hint='合同不在【合同台账】'),
    cz(D(2026, 1, 7), '一号004', '十万', hint='本期确认产值要填数字'),
]


def yf(date, unit, amt=None, hint=None, **kw):
    r = dict(date=date, unit=unit, hint=hint)
    if amt is not None:
        r['amt'] = amt
    r.update(kw)
    return r


YF_ROWS = [
    yf(D(2025, 10, 10), '示范建材', qty=100, price=500, content='水泥', dzno='JC-2510'),
    yf(D(2025, 12, 20), '示范建材', 30000, content='钢筋', dzno='JC-2512'),
    yf(D(2026, 1, 5), '示范建材', 80000, content='沥青'),
    yf(D(2026, 3, 10), '示范建材', -2000, content='退货', hint='（负数'),
    yf(D(2025, 11, 30), '示范设备租赁', 42158, ht='一号001', content='挖机 11 月'),
    yf(D(2026, 1, 31), '示范设备租赁', 45000, site='示范二号工地', content='吊车 1 月'),
    yf(D(2025, 12, 11), '示范石化', 22245, site='示范一号工地', content='柴油'),
    yf(D(2025, 10, 31), '张师傅班组', 60000, content='10 月工钱'),
    yf(D(2025, 11, 30), '张师傅班组', 65000, content='11 月工钱'),
    yf(D(2025, 12, 31), '张师傅班组', 70000, content='12 月工钱'),
    yf(D(2026, 1, 20), '李师傅劳务队', 90000, content='劳务分包第 1 期'),
    yf(D(2026, 2, 10), '示范检测中心', 6000, site='示范二号工地', content='试块检测'),
    yf(D(2026, 3, 5), '示范运输', 3000, cost='运输费', content='公司搬家', hint='注意：没填工地'),
    yf(D(2026, 2, 15), '示范*材料', qty=40, price=300, content='透水砖', amt=12500, hint='注意：金额≠数量×单价'),
    # the bulk of the costs (so the sites do not look too profitable)
    yf(D(2025, 10, 31), '示范建材', 380000, content='10 月钢材、水泥', dzno='JC-2510B'),
    yf(D(2025, 11, 30), '示范建材', 520000, content='11 月钢材、水泥', dzno='JC-2511'),
    yf(D(2025, 12, 31), '李师傅劳务队', 260000, content='劳务分包 12 月'),
    yf(D(2026, 1, 31), '示范建材', 460000, content='1 月沥青、碎石', dzno='JC-2601'),
    yf(D(2026, 1, 31), '张师傅班组', 180000, content='1 月工钱'),
    yf(D(2026, 2, 10), '示范建材', 220000, site='示范二号工地', content='二号工地钢材', dzno='JC-2602A'),
    yf(D(2026, 2, 28), '示范建材', 300000, content='2 月路缘石', dzno='JC-2602'),
    yf(D(2026, 2, 28), '张师傅班组', 150000, content='2 月工钱'),
    yf(D(2026, 2, 28), '示范设备租赁', 120000, site='示范一号工地', content='压路机 2 月'),
    yf(D(2026, 3, 20), '李师傅劳务队', 240000, content='劳务分包第 2 期'),
    yf(D(2026, 3, 31), '示范建材', 380000, content='3 月材料', dzno='JC-2603'),
    yf(D(2026, 3, 31), '张师傅班组', 200000, content='3 月工钱'),
    yf(D(2025, 9, 30), '示范建材', 5000, content='开账前的', hint='（开账以前的'),
]
YF_BAD = [
    yf(D(2026, 1, 9), None, 1000, cost='材料费', hint='往来单位没填'),
    yf(D(2026, 1, 10), '示范建材', None, content='没金额', hint='没有金额'),
    yf(D(2026, 1, 11), '示范建材', 500, cost='不存在的分类', hint='成本分类不在'),
]


def z(date, acct, memo, inc=None, out=None, hint=None, **kw):
    r = dict(date=date, acct=acct, memo=memo, inc=inc, out=out, hint=hint)
    r.update(kw)
    return r


A1, A2, A3, A4, A5, A6, A7, A8 = (a[0] for a in ACCOUNTS)
G1, G2, G3, G4, G5 = '甲建设集团', '乙建筑公司', '丙市政公司', '丁建材公司', '戊工程公司'
S1, S2, S3 = '示范一号工地', '示范二号工地', '示范三号工地'
ZJ_ROWS = [
    z(D(2025, 10, 5), A4, '老板投入', inc=100000, cat='股东投入'),
    z(D(2025, 10, 10), A7, '物业押金', out=2000, unit='示范物业'),
    z(D(2025, 10, 12), A4, '建材押金', out=5000, unit='示范建材', cat='押金保证金'),
    z(D(2025, 10, 15), A7, '工地零碎', out=800, site=S1, cat='工地零星费用'),
    z(D(2025, 10, 20), A4, '付建材款', out=30000, unit='示范建材'),
    z(D(2025, 10, 20), A4, '赵某某借款', out=3000, unit='赵某某'),
    z(D(2025, 10, 31), A4, '10 月工资', out=20000, cat='管理人员工资'),
    z(D(2025, 10, 31), A4, '10 月房租', out=5000, cat='房租水电'),
    z(D(2025, 11, 1), A4, '取现', out=20000, peer=A7),
    z(D(2025, 11, 5), A4, '二号工地履约保证金', out=50000, unit='示范城投公司', cat='押金保证金'),
    z(D(2025, 11, 10), A1, '张师傅 10 月工钱', out=60000, unit='张师傅班组'),
    z(D(2025, 11, 20), A4, '一号001 进度款（业主直接付我们）', inc=200000, unit='示范开发公司', ht='一号001'),
    z(D(2025, 11, 30), A4, '11 月房租', out=5000, cat='房租水电'),
    z(D(2025, 11, 30), A4, '11 月工资', out=20000, cat='管理人员工资'),
    z(D(2025, 12, 1), A1, '借给王某某', out=10000, unit='王某某', loan='JK-002'),
    z(D(2025, 12, 10), A4, '张师傅 11 月工钱', out=65000, unit='张师傅班组'),
    z(D(2025, 12, 11), A2, '代付', out=64403, peer=G1, site=S1),
    z(D(2025, 12, 11), G1, '机械款', out=42158, unit='示范设备租赁', site=S1),
    z(D(2025, 12, 11), G1, '柴油款', out=22245, unit='示范石化', site=S1),
    z(D(2025, 12, 20), G3, '一号006 进度款', inc=500000, unit='示范开发公司', ht='一号006'),
    z(D(2025, 12, 21), A4, '利息', inc=350, cat='利息收入'),
    z(D(2025, 12, 22), G3, '扣管理费税费', out=35000, cat='挂靠单位扣管理费税费'),
    z(D(2025, 12, 23), G3, '转回', out=450000, peer=A1),
    z(D(2025, 12, 28), G5, '二号001 进度款', inc=500000, unit='示范城投公司'),
    z(D(2025, 12, 29), G5, '付劳务队', out=60000, unit='李师傅劳务队'),
    z(D(2025, 12, 30), G5, '扣管理费税费', out=25000, cat='挂靠单位扣管理费税费'),
    z(D(2025, 12, 31), G5, '转回', out=400000, peer=A5),
    z(D(2025, 12, 31), A4, '12 月房租', out=5000, cat='房租水电'),
    z(D(2025, 12, 31), A4, '12 月工资', out=20000, cat='管理人员工资'),
    z(D(2026, 1, 5), A4, '刘某某借给我们', inc=50000, unit='刘某某', cat='借入款', loan='JK-003'),
    z(D(2026, 1, 8), A8, '工人工资', out=1200, site=S2, cat='工人工资（直接发）'),
    z(D(2026, 1, 10), A4, '付建材款', out=120000, unit='示范建材'),
    z(D(2026, 1, 10), G1, '挂靠单位买办公用品', out=800, cat='办公费'),
    z(D(2026, 1, 15), G2, '一号003 进度款', inc=600000, unit='示范开发公司', ht='一号003'),
    z(D(2026, 1, 16), G2, '付设备租赁', out=100000, unit='示范设备租赁', site=S1),
    z(D(2026, 1, 16), G2, '扣管理费税费', out=30000, cat='挂靠单位扣管理费税费', site=S1),
    z(D(2026, 1, 17), G2, '剩下的转回张总卡', out=470000, peer=A1, site=S1),
    z(D(2026, 1, 31), A4, '1 月房租', out=5000, cat='房租水电'),
    z(D(2026, 1, 31), A4, '1 月工资', out=20000, cat='管理人员工资'),
    z(D(2026, 2, 5), G1, '工地零碎（挂靠单位垫）', out=3000, site=S1, cat='工地零星费用'),
    z(D(2026, 2, 6), G1, '残保金（挂靠单位垫）', out=1500, site=S1, cat='工地零星费用', cost='工地税费'),
    z(D(2026, 2, 10), G4, '一号008 货款', inc=300000, unit='示范开发公司'),
    z(D(2026, 2, 12), G4, '转回', out=290000, peer=A3),
    z(D(2026, 2, 15), A5, '付设备租赁（多付了）', out=20000, unit='示范设备租赁'),
    z(D(2026, 2, 15), A1, '王某某还款', inc=2000, unit='王某某', loan='JK-002'),
    z(D(2026, 2, 20), G1, '二号002 进度款', inc=300000, unit='示范城投公司'),
    z(D(2026, 2, 21), G1, '转回', out=280000, peer=A4, site=S2),
    z(D(2026, 2, 28), A4, '2 月房租', out=5000, cat='房租水电'),
    z(D(2026, 2, 28), A4, '2 月工资', out=20000, cat='管理人员工资'),
    z(D(2026, 2, 28), A1, '老板拿走', out=30000, cat='股东取用'),
    z(D(2026, 3, 1), A4, '还刘某某', out=20000, unit='刘某某', cat='归还借款', loan='JK-003'),
    z(D(2026, 3, 5), G1, '一号002 结算款', inc=1000000, unit='示范开发公司', ht='一号002'),
    z(D(2026, 3, 6), G1, '扣管理费税费', out=50000, cat='挂靠单位扣管理费税费', ht='一号002'),
    z(D(2026, 3, 7), G1, '转回', out=900000, peer=A1, site=S1),
    z(D(2026, 3, 10), G3, '一号007 进度款', inc=200000, unit='示范开发公司', ht='一号007'),
    z(D(2026, 3, 15), A2, '付透水砖', out=12000, unit='示范*材料'),
    z(D(2026, 3, 20), A8, '付检测费', out=6000, unit='示范检测中心', site=S2),
    z(D(2026, 3, 25), A4, '城投退保证金', inc=20000, unit='示范城投公司', cat='押金保证金'),
    z(D(2026, 3, 30), G3, '转给甲', out=10000, peer=G1, site=S1, hint='注意：两个挂靠单位之间转钱'),
    z(D(2026, 3, 31), A4, '3 月房租', out=5000, cat='房租水电'),
    z(D(2026, 3, 31), A4, '银行手续费', out=35, cat='银行手续费'),
    z(D(2025, 9, 28), A4, '开账以前的', out=1000, cat='办公费', hint='（开账以前的'),
]
ZJ_MORE = [
    z(D(2025, 12, 24), A1, '付建材款', out=350000, unit='示范建材'),
    z(D(2026, 1, 5), A5, '张师傅 12 月工钱', out=70000, unit='张师傅班组'),
    z(D(2026, 1, 5), A5, '付劳务队', out=200000, unit='李师傅劳务队'),
    z(D(2026, 1, 18), A1, '付建材款', out=400000, unit='示范建材'),
    z(D(2026, 2, 13), A3, '张师傅 1 月工钱', out=180000, unit='张师傅班组'),
    z(D(2026, 3, 8), A1, '付建材款', out=450000, unit='示范建材'),
    z(D(2026, 3, 9), A1, '张师傅 2 月工钱', out=150000, unit='张师傅班组'),
    z(D(2026, 3, 12), G3, '付压路机租金', out=120000, unit='示范设备租赁', site=S1),
]
_last = ZJ_ROWS.pop()
ZJ_ROWS = sorted(ZJ_ROWS + ZJ_MORE, key=lambda r: r['date']) + [_last]     # stable: same-day rows keep their order
ZJ_BAD = [
    z(D(2026, 1, 20), A4, '不知道是什么', out=500, hint='收支类别没选'),
    z(D(2026, 1, 21), A4, '收工程款没填合同', inc=1000, cat='收工程款', hint='收工程款要填合同'),
    z(D(2026, 1, 22), '不存在的账户', '账户错', out=100, cat='办公费', hint='账户不在'),
    z(D(2026, 1, 23), A4, '两边都填', inc=100, out=100, cat='办公费', hint='一行只填收入或支出一边'),
    z(D(2026, 1, 24), A4, '单位不对', out=300, unit='不认识的人', cat='付供应商款', hint='往来单位不在【往来单位】表'),
    z('2026年1月25日', A4, '日期写错', out=100, cat='办公费', hint='日期不对'),
]


def wt(date, typ, amt, hint=None, **kw):
    r = dict(date=date, typ=typ, amt=amt, hint=hint)
    r.update(kw)
    return r


WT_ROWS = [
    wt(D(2025, 12, 31), '挂靠费税调整', 5000, ht='一号006', fx='管理费', note='丙多收了管理费'),
    wt(D(2026, 1, 31), '借款抵扣', 774, unit='王某某', cost='管理人员工资', loan='JK-001', note='1 月工资抵扣，工资 0', site=None),
    wt(D(2026, 2, 28), '业主代付', 50000, ht='一号001', unit='张师傅班组', note='业主专户代付农民工资'),
    wt(D(2026, 3, 15), '业主代付', 8000, ht='一号001', cost='人工费', note='业主代付零工工资（没登应付）'),
    wt(D(2026, 3, 28), '保证金释放', 30000, ht='一号001', note='安全环保保证金提前退'),
    wt(D(2026, 3, 30), '坏账核销（借款）', 1000, unit='赵某某', note='收不回来'),
    wt(D(2026, 3, 31), '坏账核销（工程款）', 10000, ht='三号001', note='尾款收不回来'),
    wt(D(2026, 3, 31), '往来抵账', 5000, unit='示范建材', note='押金抵货款'),
]
WT_BAD = [
    wt(D(2026, 2, 1), '业主代付', 1000, hint='这个调整类型要填合同'),
    wt(D(2026, 2, 2), '挂靠费税调整', 1000, ht='一号001', hint='挂靠费税调整要选费税项目'),
    wt(D(2026, 2, 3), '随便写的', 1000, unit='王某某', hint='调整类型只选'),
]
JK_ROWS = [  # no, who, typ, date, amt, rate, due, note
    dict(no='JK-001', who='王某某', typ='借出', date=D(2025, 7, 28), amt=3000, due=D(2026, 1, 31), note='开账前借的，开账时还欠 3,000',
         hint='注意：开账以前借的'),
    dict(no='JK-002', who='王某某', typ='借出', date=D(2025, 12, 1), amt=10000, rate=0.06, due=D(2026, 6, 30)),
    dict(no='JK-003', who='刘某某', typ='借入', date=D(2026, 1, 5), amt=50000, due=D(2026, 4, 30)),
]
JK_BAD = [dict(no='JK-001', who='赵某某', typ='借出', amt=100, hint='借款编号重复')]

# ---- invoices: (cells A.., pick, spick, hint)
BASIC = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '金额', '税额', '价税合计',
         '发票来源', '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']
DETAIL = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '税收分类编码', '特定业务类型',
          '货物或应税劳务名称', '规格型号', '单位', '数量', '单价', '金额', '税率', '税额', '价税合计', '发票来源', '发票票种', '发票状态', '是否正数发票',
          '发票风险等级', '开票人', '备注']
ZP, PP = '数电发票（增值税专用发票）', '数电发票（普通发票）'
OURS = '示范甲建筑劳务有限公司'
HN = {h[0]: h[1] or h[0] for h in HOSTS}
ON = {'示范开发公司': '示范开发有限公司', '示范城投公司': '示范城市投资有限公司', '示范学校': '示范市第一学校'}


def b_row(n, no, sell, buy, date, total_, rate, kind=ZP, status='正常'):
    amt = round(total_ / (1 + rate), 2)
    tax = round(total_ - amt, 2)
    return [n, None, None, no, '91000000000000000X', sell, '92000000000000000Y', buy, date, amt, tax, total_, '电子发票服务平台', kind, status,
            '是' if total_ >= 0 else '否', '正常', '王会计', None]


def d_row(n, no, sell, buy, date, goods, total_, rate, kind=ZP, status='正常'):
    amt = round(total_ / (1 + rate), 2)
    tax = round(total_ - amt, 2)
    return [n, None, None, no, '91000000000000000X', sell, '92000000000000000Y', buy, date, '305', None, goods, None, '项', 1, amt, amt,
            f'{round(rate * 100)}%', tax, total_, '电子发票服务平台', kind, status, '是', '正常', '王会计', None]


def inv(cells, pick=None, spick=None, hint=None):
    return dict(cells=cells, pick=pick, spick=spick, hint=hint)


XX_ROWS = [
    inv(['全量发票查询（开具发票）导出']),
    inv(BASIC, hint='（表头）'),
    inv(b_row(1, '25440000000000000001', HN[G1], ON['示范开发公司'], '2025-10-28 10:00:00', 300000, 0.09), pick='一号001'),
    inv(b_row(2, '25440000000000000002', HN[G1], ON['示范开发公司'], '2025-11-30 10:00:00', 1500000, 0.09), pick='一号002'),
    inv(b_row(3, '26440000000000000003', HN[G1], ON['示范开发公司'], '2026-01-20 10:00:00', 1700000, 0.09), pick='一号002'),
    inv(b_row(4, '26440000000000000004', HN[G1], ON['示范开发公司'], '2026-02-28 10:00:00', 450000, 0.09), pick='一号001'),
    inv(b_row(5, '26440000000000000005', HN[G1], ON['示范开发公司'], '2026-03-15 10:00:00', 200000, 0.09), pick='一号010'),
    inv(b_row(6, '25440000000000000006', HN[G2], ON['示范开发公司'], '2025-12-25 10:00:00', 450000, 0.03), pick='一号003'),
    inv(b_row(7, '26440000000000000007', HN[G2], ON['示范开发公司'], '2026-01-25 10:00:00', 300000, 0.03), pick='一号004'),
    inv(b_row(8, '25440000000000000008', HN[G2], ON['示范学校'], '2025-12-12 10:00:00', 100000, 0.03)),
    inv(b_row(9, '25440000000000000009', HN[G3], ON['示范开发公司'], '2025-12-18 10:00:00', 700000, 0.09), pick='一号006'),
    inv(b_row(10, '26440000000000000010', HN[G3], ON['示范开发公司'], '2026-03-08 10:00:00', 250000, 0.09), pick='一号007'),
    inv(b_row(11, '25440000000000000011', HN[G4], ON['示范开发公司'], '2025-11-15 10:00:00', 320000, 0.13)),
    inv(b_row(12, '26440000000000000012', HN[G4], ON['示范开发公司'], '2026-02-05 10:00:00', -20000, 0.13), hint=None),
    inv(b_row(13, '26440000000000000013', HN[G4], ON['示范城投公司'], '2026-03-20 10:00:00', 150000, 0.13)),
    inv(b_row(14, '25440000000000000014', HN[G5], ON['示范城投公司'], '2025-12-26 10:00:00', 600000, 0.09)),
    inv(b_row(15, '26440000000000000015', HN[G1], ON['示范城投公司'], '2026-02-18 10:00:00', 280000, 0.09)),
    inv(b_row(16, '25440000000000000016', HN[G5], ON['示范城投公司'], '2025-09-20 10:00:00', 100000, 0.09), hint='（开账以前开的票'),
    inv(b_row(17, '26440000000000000017', HN[G5], ON['示范城投公司'], '2026-03-01 10:00:00', 50000, 0.09, PP, '已作废'), hint='（作废的票'),
    inv(b_row(18, '25440000000000000002', HN[G1], ON['示范开发公司'], '2025-11-30 10:00:00', 1500000, 0.09), pick='一号002', hint='（重复贴的'),
]
XX_DETAIL = [
    inv([None]),
    inv(DETAIL, hint='（表头）'),
    inv(d_row(1, '25440000000000000014', HN[G5], ON['示范城投公司'], '2025-12-26 10:00:00', '*建筑服务*工程款', 600000, 0.09),
        hint='（这张票的基础信息已经贴了'),
    inv(d_row(2, '26440000000000000018', HN[G5], ON['示范城投公司'], '2026-03-25 10:00:00', '*建筑服务*工程款', 300000, 0.09)),
]
XX_BAD = [
    inv(b_row(19, '26440000000000000019', HN[G1], ON['示范开发公司'], '2026-03-10 10:00:00', 1000, 0.09), hint='这家挂靠单位和这个业主有好几份合同'),
    inv(b_row(20, '26440000000000000020', '不认识的建筑公司', ON['示范开发公司'], '2026-03-11 10:00:00', 1000, 0.09), hint='销方名称对不上挂靠单位'),
]
JX_ROWS = [
    inv(BASIC, hint='（表头）'),
    inv(b_row(1, '25110000000000000101', '示范建材贸易有限公司', HN[G1], '2025-10-15 10:00:00', 50000, 0.13)),
    inv(b_row(2, '26110000000000000102', '示范建材贸易有限公司', HN[G1], '2026-01-10 10:00:00', 80000, 0.13)),
    inv(b_row(3, '25110000000000000103', '示范设备租赁有限公司', HN[G2], '2025-12-05 10:00:00', 40000, 0.13)),
    inv(b_row(4, '26110000000000000104', '示范石化销售有限公司', OURS, '2026-02-01 10:00:00', 22245, 0.13)),
    inv(b_row(5, '26110000000000000105', '李师傅劳务有限公司', HN[G5], '2026-01-25 10:00:00', 60000, 0.03, PP)),
    inv(b_row(6, '26110000000000000106', '示范检测技术服务中心', OURS, '2026-02-12 10:00:00', 6000, 0.06, PP), pick='示范检测中心', spick=S2),
    inv(b_row(7, '26110000000000000107', '示范新型材料有限公司', OURS, '2026-03-16 10:00:00', 12000, 0.13)),
    inv(b_row(8, '26110000000000000108', '张师傅班组', OURS, '2026-01-31 10:00:00', 5000, 0.03, PP), hint='注意：这家在【往来单位】设的是不要发票'),
    inv(b_row(9, '26110000000000000109', '示范设备租赁有限公司', HN[G1], '2026-02-02 10:00:00', 30000, 0.13), spick=S2),
    inv(b_row(11, '26110000000000000112', '示范建材贸易有限公司', HN[G1], '2026-02-25 10:00:00', 460000, 0.13)),
    inv(b_row(12, '26110000000000000113', '示范建材贸易有限公司', HN[G2], '2026-03-28 10:00:00', 520000, 0.13)),
]
JX_DETAIL = [
    inv(DETAIL, hint='（表头）'),
    inv(d_row(1, '26110000000000000110', '示范建材贸易有限公司', HN[G1], '2026-03-12 10:00:00', '*建筑材料*水泥', 20000, 0.13)),
]
JX_BAD = [
    inv(b_row(10, '26110000000000000111', '某个不认识的公司', OURS, '2026-02-01 10:00:00', 100, 0.13), hint='销方名称对不上往来单位'),
]


def rows(clean):
    bad = lambda lst: [] if clean else lst
    return dict(ht=HT_ROWS + bad(HT_BAD), cz=CZ_ROWS + bad(CZ_BAD), yf=YF_ROWS + bad(YF_BAD), zj=ZJ_ROWS + bad(ZJ_BAD),
                wt=WT_ROWS + bad(WT_BAD), jk=JK_ROWS + bad(JK_BAD), xx=XX_ROWS + bad(XX_BAD) + XX_DETAIL, jx=JX_ROWS + bad(JX_BAD) + JX_DETAIL)


# ============================================================================= write them into the entry book
def fill_entry(wb, clean):
    d = rows(clean)
    jc = wb[JC]
    for k, v in SETTINGS.items():
        jc[f'B{SET[k]}'] = v
    for i in range(ACC0, ACC1 + 1):
        for k in ('name', 'type', 'owner', 'open', 'note'):
            jc[f'{ACCc[k]}{i}'] = None
    for i, row in enumerate(ACCOUNTS):
        for k, v in zip(['name', 'type', 'owner', 'open', 'note'], row):
            jc[f'{ACCc[k]}{ACC0 + i}'] = v
    keys = ['name', 'inv_name', 'vat', 'vmode', 'fj', 'yh', 'qs', 'yj', 'sl', 'gl', 'qt', 'base', 'open', 'contact', 'note']
    ws = wb[GK]
    for i, row in enumerate(HOSTS):
        for k, v in zip(keys, row):
            if v is not None:
                ws[f'{GKc[k]}{R0 + i}'] = v
    for sh, C, inputs, lst in ((GD, GDc, GD_INPUT, SITES), (DW, DWc, DW_INPUT, UNITS)):
        ws = wb[sh]
        for i, row in enumerate(lst):
            for k, v in zip(inputs, row):
                ws[f'{C[k]}{R0 + i}'] = v

    def put(sh, C, rws, keys_):
        ws_ = wb[sh]
        for i, r in enumerate(rws):
            for k in keys_:
                if k in r and r[k] is not None:
                    ws_[f'{C[k]}{R0 + i}'] = r[k]
    put(HT, HTc, d['ht'], HT_INPUT + HT_CALC)
    put(CZ, CZc, d['cz'], CZ_INPUT + CZ_CALC)
    put(YF, YFc, d['yf'], YF_INPUT + YF_CALC)
    put(ZJ, ZJc, d['zj'], ZJ_INPUT + ZJ_CALC)
    put(WT, WTc, d['wt'], WT_INPUT + WT_CALC)
    put(JK, JKc, d['jk'], JK_INPUT)
    for sh, rws, C in ((XX, d['xx'], XXc), (JX, d['jx'], JXc)):
        ws = wb[sh]
        for i, r in enumerate(rws):
            for j, v in enumerate(r['cells']):
                ws.cell(R0 + i, 1 + j, v)
            if r['pick']:
                ws[f'{C["pick"]}{R0 + i}'] = r['pick']
            if r.get('spick'):
                ws[f'{C["spick"]}{R0 + i}'] = r['spick']


# ============================================================================= the 首页 views (and every other picker)
# label, 首页 (年, 月), 工地 sheets {k: (工地, 挂靠单位, 年, 月)}, 账户明细 (账户, 起, 止), 供应商对账单 (单位, 工地, 起, 止),
# 工地成本明细 (工地, 成本分类, 起, 止), 借款明细 (人, 起, 止), 挂靠单位往来 Q3, 应付账款 P3, 发票跟踪 N3, 工地汇总 期间
VIEWS = [
    dict(label='首页空着', home=(None, None), sites={}, zm=(None, None, None), dz=(None, None, None, None), gc=(None, None, None, None),
         jm=(None, None, None), gw=None, yf=None, fp=None, gh=None),
    dict(label='2025年12月', home=(2025, 12), sites={1: (S1, G2, None, None), 2: (S3, None, None, None), 3: (None, None, 2026, 2)},
         zm=(G1, None, None), dz=('示范设备租赁', S1, None, None), gc=(S1, '管理费、税费', None, None), jm=('王某某', None, None), gw='本月',
         yf=S2, fp=S1, gh='本年'),
    dict(label='2026年2月', home=(2026, 2), sites={1: (None, G3, None, None), 2: (S2, G5, None, None), 4: (S1, None, 2025, 11)},
         zm=(A1, D(2026, 1, 1), D(2026, 2, 28)), dz=('张师傅班组', None, D(2025, 11, 1), None), gc=(S2, '劳务分包', D(2026, 1, 1), None),
         jm=('刘某某', None, None), gw='开账以来', yf=S1, fp=S2, gh='本月'),
]
DEMO_VIEW = dict(label='示范', home=(None, None), sites={}, zm=(G1, D(2025, 12, 1), None), dz=('示范设备租赁', None, None, None),
                 gc=(S1, None, None, None), jm=('王某某', None, None), gw=None, yf=None, fp=None, gh=None)


def fill_report_for(view):
    def f(wb):
        from rbase088 import HOME, GS, ZM, DZ, GC, JMS, GW, YFR, FP, GH, ROWS
        ws = wb[HOME]
        ws['B4'], ws['D4'] = view['home']
        for k, (s_, h_, y_, m_) in view['sites'].items():
            w = wb[GS[k - 1]]
            w['H3'], w['H4'], w['H5'], w['H6'] = s_, h_, y_, m_
        w = wb[ZM]
        w['B3'], w['E3'], w['G3'] = view['zm']
        w = wb[DZ]
        w['B3'], w['E3'], w['H3'], w['J3'] = view['dz']
        w = wb[GC]
        w['B3'], w['E3'], w['H3'], w['J3'] = view['gc']
        w = wb[JMS]
        w['B3'], w['E3'], w['G3'] = view['jm']
        wb[GW]['Q3'] = view['gw']
        wb[YFR]['P3'] = view['yf']
        wb[FP]['N3'] = view['fp']
        wb[GH][f'R{ROWS["gh"]["top"]}'] = view['gh']
    return f
