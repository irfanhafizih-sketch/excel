"""Fake ledger for the tests (not a client's data): 开账 2025-10-01, half a year (2025-10 … 2026-03) of a company with a fleet, loaders,
a yard and coal / sand trading. Every row is a dict of entry-book column keys; 'tip' = the 问题提示 the row should show ('' = none).
make(clean=False): with the rows that are filled in wrong on purpose; clean=True leaves them out (the 示范 books)."""
import datetime as dt
from layoutyz import N_MON

D = dt.date
OPEN = D(2025, 10, 1)
NAME = '示范运输租赁（假资料）'

ACCOUNTS = [('基本户', '公户', 1500000), ('一般户', '公户', 300000), ('现金', '现金', 5000), ('微信', '微信', 0), ('支付宝', '支付宝', None),
            ('老板个人卡', '个人卡', -20000)]


def make(clean=False):
    d = {}
    d['set'] = dict(name=NAME, open=OPEN)
    d['accounts'] = ACCOUNTS
    d['ratios'] = [0.4, 0.3, 0.1, 0.2]
    dw = [
        dict(name='甲煤矿', type='客户', ar0=50000, days=30),
        dict(name='乙电厂', type='客户', days=60),
        dict(name='丙工地', type='客户', ar0=8000),
        dict(name='丁物流', type='客户兼供应商', ar0=10000, ap0=3000),
        dict(name='戊煤业', type='供应商', ap0=80000),
        dict(name='加油站', type='供应商'),
        dict(name='修理厂', type='供应商'),
        dict(name='车队老王', type='供应商'),
        dict(name='房东李', type='供应商'),
        dict(name='张三', type='员工'),
        dict(name='李四', type='员工'),
        dict(name='王会计', type='员工', o0=1000),
        dict(name='赵老板', type='个人'),
        dict(name='保险公司', type='其他'),
        dict(name='己建材', type='客户', ar0=6000, days=15),
    ]
    if not clean:
        dw += [dict(name='甲煤矿', type='客户', tip='名称重复（只认第一个）'),
               dict(name='坏*单位', type='客户', tip='名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'),
               dict(name='没类型', tip='类型没选（客户、供应商、客户兼供应商、员工、个人、其他）')]
    for x in dw:
        x.setdefault('tip', '注意：期初应收、期初应付都填了（按相减的算）' if x.get('ar0') and x.get('ap0') else '')
    d['dw'] = dw
    xm = [
        dict(name='甲煤矿运煤', bk='运输车队', cust='甲煤矿', unit='吨', price=35, cont=300000, start=D(2025, 9, 1)),
        dict(name='乙电厂短倒', bk='运输车队', cust='乙电厂', unit='趟', price=800),
        dict(name='丙工地装载机', bk='装载机租赁', cust='丙工地', unit='台班', price=1200),
        dict(name='丁物流场地', bk='场地租赁', cust='丁物流', unit='月', price=20000),
        dict(name='己建材堆场', bk='场地租赁', cust='己建材', unit='月', price=8000),
        dict(name='乙电厂供煤', bk='矿产品买卖', cust='乙电厂', unit='吨', price=650, cont=5000000),
        dict(name='己建材砂石', bk='矿产品买卖', cust='己建材', unit='吨', price=80),
        dict(name='采购倒运', bk='矿产品买卖'),
        dict(name='旧运输合同', bk='运输车队', cust='甲煤矿', state='已完成', start=D(2025, 3, 1), end=D(2025, 9, 30)),
    ]
    if not clean:
        xm += [dict(name='公共项目', bk='公共', tip='项目要属于一个业务版块（不能选公共）'),
               dict(name='没客户的单位', bk='运输车队', cust='不存在的客户', tip='客户不在【往来单位】表')]
    for x in xm:
        x.setdefault('tip', '')
    d['xm'] = xm
    cl = [
        dict(no='晋A00001', name='重卡一号', kind='货车', drv='张三', cost=380000, buy=D(2024, 6, 15)),
        dict(no='晋A00002', name='重卡二号', kind='货车', drv='张三', cost=420000, buy=D(2025, 11, 20)),
        dict(no='挂车01', name='半挂', kind='挂车', cost=60000, buy=D(2023, 1, 10), pre=30000),
        dict(no='ZL50-1', name='装载机一号', kind='装载机', drv='李四', cost=300000, buy=D(2025, 3, 1), disp=D(2026, 2, 15), damt=200000),
        dict(no='ZL50-2', name='装载机二号', kind='装载机', drv='李四', cost=320000, buy=D(2024, 10, 1)),
        dict(no='地磅', name='100吨地磅', kind='场地设施', cost=120000, buy=D(2022, 5, 1)),
        dict(no='电脑', name='办公电脑', kind='办公设备', cost=8000, buy=D(2025, 12, 5)),
        dict(no='晋A99999', name='挂靠车', kind='货车', own='挂靠'),
        dict(no='外租挖机', name='租来的挖机', kind='挖掘机', own='租入'),
    ]
    if not clean:
        cl += [dict(no='没类型车', tip='类型没选'),
               dict(no='早卖的', kind='货车', cost=100000, buy=D(2020, 1, 1), disp=D(2025, 8, 1), damt=5000, tip='（开账前已处置，不计）')]
    for x in cl:
        x.setdefault('tip', '')
    d['cl'] = cl
    ml = [
        dict(code='M01', name='原煤', unit='吨', q0=1000, a0=450000),
        dict(code='M02', name='精煤', unit='吨'),
        dict(code='M03', name='砂石', unit='吨', q0=500, a0=25000),
        dict(code='M04', name='块煤', unit='吨', ref=600),
    ]
    if not clean:
        ml += [dict(code='M05', name='原煤', tip='品种名称重复（只认第一个）')]
    for x in ml:
        x.setdefault('tip', '')
    d['ml'] = ml

    sr = []

    def S(date, proj=None, qty=None, veh=None, memo='', **kw):
        row = dict(date=date, proj=proj, qty=qty, veh=veh, memo=memo, **kw)
        row.setdefault('tip', '')
        sr.append(row)
    months = [D(2025, 10, 1), D(2025, 11, 1), D(2025, 12, 1), D(2026, 1, 1), D(2026, 2, 1), D(2026, 3, 1)]
    for k, m in enumerate(months):
        y, mo = m.year, m.month
        S(D(y, mo, 5), '甲煤矿运煤', 32.5 + k, '晋A00001', '甲煤矿→电厂')
        S(D(y, mo, 12), '甲煤矿运煤', 30 + k * 0.5, '晋A00002' if (y, mo) >= (2025, 12) else '挂车01', '甲煤矿→电厂')
        S(D(y, mo, 18), '乙电厂短倒', 3 + (k % 2), '晋A99999', '短倒')
        S(D(y, mo, 20), '丙工地装载机', 10 + k, 'ZL50-2' if k % 2 else 'ZL50-1', '台班')
        S(D(y, mo, 28), '丁物流场地', 1, None, f'{mo}月场地租金')
        if k >= 1:
            S(D(y, mo, 28), '己建材堆场', 1, None, f'{mo}月堆场租金')
        S(D(y, mo, 25), '采购倒运', None, '晋A00001', '内部：倒运原煤', amt=3000 + 200 * k, inner=None)
        sr[-1]['proj'] = None
        sr[-1]['bk'] = '运输车队'
        sr[-1]['inner'] = '采购倒运'
        sr[-1]['party'] = None
    # 内部：装载机给矿产品版块装车（服务给版块）、场地给乙电厂供煤（项目）
    S(D(2025, 11, 30), '丙工地装载机', None, 'ZL50-1', '内部：给矿产品装车', amt=2500, inner='矿产品买卖')
    sr[-1]['proj'] = None
    sr[-1]['bk'] = '装载机租赁'
    S(D(2026, 1, 31), '丁物流场地', None, None, '内部：煤占用场地', amt=4000, inner='乙电厂供煤')
    sr[-1]['proj'] = None
    sr[-1]['bk'] = '场地租赁'
    # 没项目、只填版块的零散运费；改了单价的；直接填金额的
    S(D(2025, 12, 8), None, 2, '晋A00002', '零散运输', bk='运输车队', party='己建材', price=900)
    S(D(2026, 2, 9), '甲煤矿运煤', 31, '晋A00001', '改单价', price=36)
    S(D(2026, 3, 15), '丙工地装载机', None, 'ZL50-2', '包月', amt=26000, unit='月')
    S(D(2026, 2, 25), None, 2, '晋A00002', '内部：给乙电厂供煤送货', bk='运输车队', price=800, inner='乙电厂供煤')
    if not clean:
        S(D(2025, 9, 25), '甲煤矿运煤', 30, '晋A00001', '开账以前', tip='（开账以前的，不算：开账那天客户欠的填在【往来单位】期初应收）')
        S(D(2025, 12, 9), None, 2, None, '没项目没版块', party='己建材', price=900, tip='没填项目的要填版块')
        S(D(2025, 12, 10), '不存在项目', 2, None, '项目不对', party='己建材', price=900, tip='项目不在【项目】表')
        S(D(2026, 1, 9), '采购倒运', 3, None, '项目没客户', price=500, tip='没填客户（项目没设客户的要自己填）')
        S(D(2026, 1, 10), None, None, None, '内部填了客户', bk='运输车队', inner='采购倒运', party='乙电厂', amt=800,
          tip='内部服务不要填客户（不记应收）')
        S(D(2026, 1, 11), None, None, None, '版块是公共', bk='公共', party='乙电厂', amt=800, tip='收入要记到业务版块（不能是公共）')
        S(D(2026, 1, 12), '甲煤矿运煤', None, '不存在的车', '车不对', amt=700, tip='注意：车辆设备不在【车辆设备】表（车辆设备分析算不到它）')
        S(D(2026, 1, 13), '乙电厂短倒', None, None, '没金额', tip='没有金额（填数量和单价，或者直接填金额）')
        S(D(2026, 1, 14), '甲煤矿运煤', None, None, '内部给自己项目', amt=500, inner='甲煤矿运煤', tip='内部服务给的是同一个项目（不用记）')
        S(D(2026, 1, 15), None, None, None, '内部给不存在', bk='运输车队', inner='不存在的', amt=500,
          tip='「内部：服务给」不在【项目】表，也不是版块名称')
    for x in sr:
        if x.get('inner') and x['tip'] == '':
            x.setdefault('party', None)
    d['sr'] = sr

    xs = []

    def X(date, party, item, qty, price=None, proj=None, **kw):
        row = dict(date=date, party=party, item=item, qty=qty, price=price, proj=proj, **kw)
        row.setdefault('tip', '')
        xs.append(row)
    for k, (m, q) in enumerate(zip(months, (2000, 1500, 800, 1200, 900, 1000))):
        X(D(m.year, m.month, 15), '乙电厂', '原煤', q, 650 + 5 * k, '乙电厂供煤', no=f'XS{k + 1:03d}')
        if k in (1, 3):
            xs[-1]['fee'] = 12000 + k * 1000
            xs[-1]['fpay'] = '车队老王'
    X(D(2025, 11, 22), '己建材', 'M03', 300, 80, '己建材砂石')
    X(D(2026, 1, 22), '己建材', '砂石', 200, 85, '己建材砂石')
    X(D(2025, 12, 20), '乙电厂', '原煤', -50, 660, '乙电厂供煤', memo='退货')
    X(D(2025, 11, 26), '乙电厂', '精煤', 100, 900, memo='没项目（算矿产品版块）')
    X(D(2025, 12, 26), '乙电厂', '块煤', 50, 700, memo='没进货先卖')
    X(D(2026, 3, 26), '丁物流', '精煤', 20, None, amt=17000, memo='直接填金额')
    if not clean:
        X(D(2026, 2, 5), '乙电厂', '不存在品种', 10, 600, tip='品种不在【矿产品】表')
        X(D(2026, 2, 6), '乙电厂', '原煤', 10, 600, fee=500, tip='填了运费要填付给谁')
        X(D(2026, 2, 7), None, '原煤', 10, 600, tip='没填客户')
        X(D(2026, 2, 8), '戊煤业', '原煤', 10, 600, tip='注意：这个单位的类型不是客户')
    d['xs'] = xs

    cg = []

    def G(date, party, item, qty, price=None, **kw):
        row = dict(date=date, party=party, item=item, qty=qty, price=price, **kw)
        row.setdefault('tip', '')
        cg.append(row)
    for k, (m, q) in enumerate(zip(months, (2500, 1200, 1000, 1500, 800, 1200))):
        G(D(m.year, m.month, 6), '戊煤业', '原煤', q, 420 + 5 * k, no=f'CG{k + 1:03d}')
        if k == 0:
            cg[-1]['fee'] = 20000
        if k == 1:
            cg[-1]['fee'] = 6000
            cg[-1]['fpay'] = '车队老王'
    G(D(2025, 11, 9), '戊煤业', '精煤', 300, 700)
    G(D(2026, 1, 9), '戊煤业', '块煤', 200, 610)
    G(D(2026, 2, 16), '戊煤业', '原煤', -100, 440, memo='退货')
    G(D(2025, 12, 3), '丁物流', '砂石', 100, None, amt=5500, memo='直接填金额')
    if not clean:
        G(D(2026, 3, 9), '戊煤业', None, 10, 400, tip='没填品种')
        G(D(2026, 3, 10), '甲煤矿', '原煤', 10, 400, tip='注意：这个单位的类型不是供应商')
    d['cg'] = cg

    pd = [dict(date=D(2025, 12, 31), item='原煤', count=None, tip=''),     # count filled after the model knows the book qty
          dict(date=D(2026, 3, 31), item='M01', count=None, tip=''),
          dict(date=D(2026, 1, 31), item='砂石', count=None, tip='')]
    if not clean:
        pd += [dict(date=D(2025, 12, 30), item='原煤', count=100, tip='这个品种这个月已经盘过了（只认上面那一行）'),
               dict(date=D(2026, 1, 31), item='不存在', count=1, tip='品种不在【矿产品】表')]
    d['pd'] = pd
    d['pd_delta'] = {0: -20.0, 1: -12.5, 2: 5.0}     # 实盘 = 账面 + delta (负数＝盘亏)

    zj = []

    def Z(date, acct, memo, inc=None, out=None, **kw):
        row = dict(date=date, acct=acct, memo=memo, inc=inc, out=out, **kw)
        row.setdefault('tip', '')
        zj.append(row)
    Z(D(2025, 10, 3), '基本户', '收甲煤矿欠款', inc=50000, party='甲煤矿')
    Z(D(2025, 10, 8), '基本户', '付戊煤业货款', out=80000, party='戊煤业')
    Z(D(2025, 10, 10), '现金', '加油', out=3200, cat='燃油费', veh='晋A00001')
    Z(D(2025, 10, 11), '现金', '过路费', out=860, cat='路桥费', veh='晋A00001')
    Z(D(2025, 10, 15), '基本户', '修装载机', out=4500, cat='维修费', veh='ZL50-1', proj='丙工地装载机')
    Z(D(2025, 10, 20), '基本户', '办公用品', out=1200, cat='办公费')
    Z(D(2025, 10, 22), '基本户', '场地水电', out=2300, cat='场地水电')
    Z(D(2025, 10, 25), '一般户', '收乙电厂货款', inc=600000, party='乙电厂')
    Z(D(2025, 10, 26), '基本户', '付戊煤业货款', out=900000, party='戊煤业')
    Z(D(2025, 10, 28), '基本户', '借赵老板钱', inc=200000, cat='借款', party='赵老板')
    Z(D(2025, 10, 30), '基本户', '转现金', out=5000, peer='现金')
    Z(D(2025, 10, 31), '基本户', '银行手续费', out=35, cat='银行手续费')
    Z(D(2025, 11, 2), '老板个人卡', '老板卡付油', out=2800, cat='燃油费', veh='晋A00002')
    Z(D(2025, 11, 5), '基本户', '收丙工地', inc=20000, party='丙工地')
    Z(D(2025, 11, 8), '基本户', '付晋A00002车款', out=200000, asset='晋A00002')
    Z(D(2025, 11, 10), '基本户', '付旧车欠款', out=10000, asset='晋A00001')
    Z(D(2025, 11, 12), '基本户', '房东押金', out=10000, cat='押金保证金', party='房东李')
    Z(D(2025, 11, 15), '基本户', '张三借支', out=3000, party='张三', cat='员工借支')
    Z(D(2025, 11, 18), '基本户', '收丁物流租金', inc=30000, party='丁物流')
    Z(D(2025, 11, 20), '基本户', '收乙电厂', inc=800000, party='乙电厂')
    Z(D(2025, 11, 25), '基本户', '付戊煤业', out=500000, party='戊煤业')
    Z(D(2025, 11, 28), '基本户', '发 10 月工资', out=9000, party='张三', cat='发工资')
    Z(D(2025, 11, 28), '基本户', '发 10 月工资', out=8000, party='李四', cat='发工资')
    Z(D(2025, 11, 28), '基本户', '发 10 月工资', out=6000, party='王会计', cat='发工资')
    Z(D(2025, 11, 30), '基本户', '利息收入', inc=120, cat='利息收入')
    Z(D(2025, 12, 2), '基本户', '股东投入', inc=100000, cat='股东投入')
    Z(D(2025, 12, 5), '基本户', '付晋A00002车款', out=200000, asset='晋A00002')
    Z(D(2025, 12, 8), '基本户', '付房东 2026 年地租', out=60000, party='房东李')
    Z(D(2025, 12, 10), '基本户', '付加油站', out=15000, party='加油站')
    Z(D(2025, 12, 12), '基本户', '付修理厂', out=4000, party='修理厂')
    Z(D(2025, 12, 15), '基本户', '招待', out=1800, cat='业务招待费')
    Z(D(2025, 12, 18), '基本户', '交税', out=12000, cat='税费')
    Z(D(2025, 12, 20), '基本户', '收己建材', inc=20000, party='己建材')
    Z(D(2025, 12, 22), '基本户', '退丙工地多收的', out=1000, party='丙工地')
    Z(D(2025, 12, 28), '基本户', '发 11 月工资', out=9000, party='张三')
    Z(D(2025, 12, 28), '基本户', '发 11 月工资', out=8000, party='李四')
    Z(D(2025, 12, 28), '基本户', '发 11 月工资', out=6000, party='王会计')
    Z(D(2025, 12, 30), '微信', '废料收入', inc=1500, cat='废料收入', bk='运输车队')
    Z(D(2026, 1, 1), '基本户', '开出票据到期（车队老王）', out=40000, bill='YP-OLD-OUT')
    Z(D(2026, 1, 5), '基本户', '收甲煤矿', inc=30000, party='甲煤矿')
    Z(D(2026, 1, 8), '基本户', '营业成本没分版块', out=900, cat='其他营业成本', tip='注意：营业成本没分到版块（填项目、车辆设备或版块）')
    Z(D(2026, 1, 10), '现金', '张三还借支', inc=1000, party='张三', cat='员工借支')
    Z(D(2026, 1, 12), '基本户', '还赵老板', out=50000, cat='借款', party='赵老板')
    Z(D(2026, 1, 15), '基本户', '收乙电厂', inc=700000, party='乙电厂')
    Z(D(2026, 1, 18), '基本户', '付戊煤业', out=600000, party='戊煤业')
    Z(D(2026, 1, 20), '基本户', '补贴', inc=5000, cat='补贴收入')
    Z(D(2026, 1, 28), '基本户', '发 12 月工资', out=9000, party='张三')
    Z(D(2026, 1, 28), '基本户', '发 12 月工资', out=8000, party='李四')
    Z(D(2026, 2, 3), '一般户', '旧票托收到账', inc=80000, bill='YP-OLD-IN')
    Z(D(2026, 2, 11), '一般户', '贴现到账', inc=49200, bill='YP003')
    Z(D(2026, 2, 16), '基本户', '卖装载机', inc=200000, asset='ZL50-1')
    Z(D(2026, 2, 18), '基本户', '保险理赔', inc=3000, cat='保险理赔', veh='ZL50-2')
    Z(D(2026, 2, 20), '基本户', '股东取款', out=30000, cat='股东取款')
    Z(D(2026, 2, 22), '微信', '转回基本户', out=1500, peer='基本户')
    Z(D(2026, 2, 25), '基本户', '付修理厂', out=3000, party='修理厂')
    Z(D(2026, 2, 26), '基本户', '罚款', out=500, cat='罚款滞纳金')
    Z(D(2026, 3, 5), '基本户', '收丁物流', inc=40000, party='丁物流')
    Z(D(2026, 3, 10), '基本户', '付车队老王', out=20000, party='车队老王')
    Z(D(2026, 3, 12), '基本户', '路桥费（项目）', out=1500, cat='路桥费', proj='甲煤矿运煤')
    Z(D(2026, 3, 15), '基本户', '企业所得税', out=8000, cat='企业所得税')
    Z(D(2026, 3, 20), '基本户', '开出票据到期（戊煤业）', out=150000, bill='YP007')
    Z(D(2026, 3, 22), '一般户', '托收到账', inc=30000, bill='YP004')
    Z(D(2026, 3, 25), '基本户', '收丙工地', inc=30000, party='丙工地')
    Z(D(2026, 3, 28), '基本户', '发 1 月工资', out=9000, party='张三')
    Z(D(2026, 3, 28), '基本户', '业务费（运输）', out=2000, cat='业务费', bk='运输车队')
    Z(D(2026, 3, 29), '现金', '加油（项目）', out=1800, cat='燃油费', veh='晋A00002', proj='乙电厂短倒')
    if not clean:
        Z(D(2025, 9, 28), '基本户', '开账以前', inc=100, cat='利息收入', tip='（开账以前的，不算：开账那天的余额填在【基础资料】② 期初余额）')
        Z(D(2026, 1, 3), '基本户', '没分类', out=700, tip='收支类别没选（燃油费、路桥费、工资、收款、付款…从下拉选）')
        Z(D(2026, 1, 4), '基本户', '收款没单位', inc=900, cat='收货款', tip='收款、付款要选往来单位')
        Z(D(2026, 1, 6), '基本户', '类别不对', out=300, cat='不存在的类别', tip='收支类别不在【基础资料】③')
        Z(D(2026, 1, 7), '基本户', '两边都填', inc=100, out=100, cat='办公费', tip='一行只填收入或支出一边')
        Z(D(2026, 1, 9), '基本户', '对方账户不对', out=100, peer='不存在账户', tip='对方账户不对（不在账户表，或者跟本账户一样）')
        Z(D(2026, 1, 16), '基本户', '资产不对', out=100, asset='不存在车', tip='资产编号不在【车辆设备】表')
        Z(D(2026, 1, 17), '基本户', '票号不对', inc=100, bill='不存在的票', tip='票据号不在【承兑汇票台帐】')
        Z(D(2026, 1, 19), '基本户', '没金额', cat='办公费', tip='没填金额')
        Z(D(2026, 1, 21), '基本户', '版块不对', out=100, cat='办公费', bk='不存在版块', tip='版块要填 ④ 的版块名称或「公共」')
    d['zj'] = zj

    fy = []

    def F(date, party, cat, amt, **kw):
        row = dict(date=date, party=party, cat=cat, amt=amt, **kw)
        row.setdefault('tip', '')
        fy.append(row)
    for k, m in enumerate(months):
        y, mo = m.year, m.month
        F(D(y, mo, 28), '加油站', '燃油费', 6000 + 300 * k, veh='晋A00001', memo=f'{mo}月挂账油')
        F(D(y, mo, 28), '张三', '司机工资', 9000, bk='运输车队', memo=f'{mo}月工资')
        F(D(y, mo, 28), '李四', '操作手工资', 8000, proj='丙工地装载机', memo=f'{mo}月工资')
        F(D(y, mo, 28), '王会计', '管理人员工资', 6000, memo=f'{mo}月工资')
    F(D(2025, 11, 20), '修理厂', '维修费', 5200, veh='ZL50-2')
    F(D(2026, 2, 20), '修理厂', '配件轮胎', 3600, veh='晋A00002')
    late = f'注意：摊到开账起 {N_MON} 个月以后（以后的月份这套账不算）'
    F(D(2025, 12, 1), '保险公司', '车辆保险', 12000, veh='晋A00002', months=12, start=D(2025, 12, 1), tip=late if 3 + 11 > N_MON else '')
    F(D(2025, 12, 8), '房东李', '场地租金（租来的）', 60000, months=12, start=D(2026, 1, 1), tip=late if 4 + 11 > N_MON else '')
    F(D(2025, 9, 15), None, '场地租金（租来的）', 15000, months=3, pre='是', memo='开账前付的 10～12 月地租')
    F(D(2025, 12, 31), '车队老王', '外雇车辆', 18000, proj='甲煤矿运煤')
    F(D(2026, 3, 31), '丁物流', '外雇车辆', 7000, bk='运输车队')
    if not clean:
        F(D(2026, 1, 31), None, '维修费', 100, tip='没填欠谁（往来单位）')
        F(D(2026, 1, 31), '修理厂', '收货款', 100, tip='只能登记「费用」类的收支类别')
        F(D(2026, 2, 28), '修理厂', '维修费', 100, start=D(2026, 1, 1), tip='起始月份不能早于日期那个月（先摊了再登记的，日期填早一点）')
        F(D(2026, 2, 28), '修理厂', '维修费', 1200, proj='丙工地装载机', months=3, tip='填了项目的只能当月（摊销月数空着）')
        F(D(2026, 2, 28), '修理厂', '其他营业成本', 300, tip='注意：营业成本没分到版块（填项目、车辆设备或版块）')
    d['fy'] = fy

    tz = [dict(date=D(2025, 12, 31), party='甲煤矿', type='收入折让', amt=2000, proj='甲煤矿运煤', tip=''),
          dict(date=D(2026, 1, 20), party='戊煤业', type='成本折让', amt=3000, proj='乙电厂供煤', tip=''),
          dict(date=D(2026, 2, 28), party='丙工地', type='坏账核销', amt=1500, tip=''),
          dict(date=D(2026, 3, 15), party='丁物流', type='往来抵账', amt=5000, peer='车队老王', tip='')]
    if not clean:
        tz += [dict(date=D(2026, 3, 16), party='甲煤矿', type='收入折让', amt=100, tip='折让要填项目或版块（冲减哪个版块）'),
               dict(date=D(2026, 3, 17), party='丁物流', type='往来抵账', amt=100, peer='丁物流', tip='往来抵账的两家是同一家（不用记）')]
    d['tz'] = tz

    pj = [dict(no='YP001', dir='收到', amt=100000, issue=D(2025, 11, 10), due=D(2026, 5, 10), drawer='乙电厂', acceptor='工商银行',
               got=D(2025, 11, 10), **{'from': '乙电厂'}),
          dict(no='YP002', dir='收到', amt=200000, due=D(2026, 6, 5), acceptor='建设银行', got=D(2025, 12, 5), out='背书转让',
               out_d=D(2026, 1, 15), to='戊煤业', **{'from': '乙电厂'}),
          dict(no='YP003', dir='收到', amt=50000, due=D(2026, 7, 8), got=D(2026, 1, 8), out='贴现', out_d=D(2026, 2, 10), fee=800,
               **{'from': '甲煤矿'}),
          dict(no='YP004', dir='收到', amt=30000, due=D(2026, 3, 20), got=D(2026, 2, 1), out='托收', out_d=D(2026, 3, 20),
               **{'from': '己建材'}),
          dict(no='YP005', dir='收到', amt=20000, due=D(2026, 8, 15), got=D(2026, 2, 15), out='退回', out_d=D(2026, 3, 1),
               **{'from': '丁物流'}),
          dict(no='YP-OLD-IN', dir='收到', amt=80000, due=D(2026, 2, 1), got=D(2025, 8, 1), out='托收', out_d=D(2026, 2, 1),
               **{'from': '乙电厂'}),
          dict(no='YP007', dir='开出', amt=150000, due=D(2026, 3, 20), got=D(2025, 12, 20), **{'from': '戊煤业'}),
          dict(no='YP-OLD-OUT', dir='开出', amt=40000, due=D(2026, 1, 1), got=D(2025, 7, 1), **{'from': '车队老王'}),
          dict(no='YP009', dir='开出', amt=30000, due=D(2026, 9, 1), got=D(2026, 3, 1), **{'from': '修理厂'}),
          dict(no='YP012', dir='收到', amt=10000, due=D(2026, 4, 10), got=D(2026, 3, 5), tip='注意：快到期了', **{'from': '丙工地'})]
    if not clean:
        pj += [dict(no='YP010', dir='收到', amt=5000, due=D(2026, 6, 1), got=D(2026, 3, 1), out='背书转让', out_d=D(2026, 3, 5),
                    tip='背书转让要填背书给谁', **{'from': '甲煤矿'}),
               dict(no='YP001', dir='收到', amt=1, due=D(2026, 6, 1), got=D(2026, 3, 1), tip='票据号码重复（只认第一个）', **{'from': '甲煤矿'})]
    for x in pj:
        x.setdefault('tip', '')
    d['pj'] = pj
    qc = [('借款', 100000), ('应交税费', 8000), ('实收资本', 1000000), ('其他应收（没有往来单位的）', 5000), ('其他应付（没有往来单位的）', 2000),
          ('应付职工薪酬（没有往来单位的）', 12000), ('应付设备款（开账前买的车辆设备还没付清的）', 10000)]
    d['qc'] = qc
    return d


# ===================================================================== book quantity of a 品种 just before a count (for 库存盘点)
def _mon(x):
    return (x.year - OPEN.year) * 12 + x.month - OPEN.month + 1


def book_qty(d, item, m, counts):
    """库存数量 of a 品种 at the end of month m before that month's count: last count's 实盘 (or 期初) + 入库 − 出库 since then"""
    ml = {x['name']: x for x in d['ml'] if not x['tip']}
    code = {x['code']: x['name'] for x in d['ml'] if not x['tip'] and x.get('code')}
    nm_ = code.get(item, item)
    prev = [(mm, q) for (it, mm), q in counts.items() if it == nm_ and mm < m]
    if prev:
        m0, q = max(prev)
    else:
        m0, q = 0, float(ml[nm_].get('q0') or 0)
    for x in d['cg']:
        if x['tip'] and not x['tip'].startswith('注意'):
            continue
        if code.get(x['item'], x['item']) == nm_ and m0 < _mon(x['date']) <= m and x['date'] >= OPEN:
            q += x['qty']
    for x in d['xs']:
        if x['tip'] and not x['tip'].startswith('注意'):
            continue
        if code.get(x['item'], x['item']) == nm_ and m0 < _mon(x['date']) <= m and x['date'] >= OPEN:
            q -= x['qty']
    return q


def set_counts(d):
    counts = {}
    ml = {x['code']: x['name'] for x in d['ml'] if x.get('code') and not x['tip']}
    for i, x in enumerate(d['pd']):
        if x['count'] is None:
            nm_ = ml.get(x['item'], x['item'])
            m = _mon(x['date'])
            x['count'] = round(book_qty(d, nm_, m, counts) + d['pd_delta'][i], 4)
            counts[(nm_, m)] = x['count']
    return d


# ===================================================================== fill the entry workbook
def fill(wb, d):
    from layoutyz import (JC, DW, XM, CLV, ML, SR, XS, CG, PD, ZJ, FY, TZ, PJ, QC, R0, SET, ACCc, ACC0, BKc, BK0, DWc, XMc, CLc, MLc,
                          SRc, XSc, CGc, PDc, ZJc, FYc, TZc, PJc, QCc)
    j = wb[JC]
    j[f'B{SET["name"]}'] = d['set']['name']
    j[f'B{SET["open"]}'] = d['set']['open']
    for k in ('mbk', 'alloc', 'fa_salv', 'warn', 'days'):
        if k in d['set']:
            j[f'B{SET[k]}'] = d['set'][k]
    for i, (n_, t, o) in enumerate(d['accounts']):
        r = ACC0 + i
        j[f'{ACCc["name"]}{r}'] = n_
        j[f'{ACCc["type"]}{r}'] = t
        j[f'{ACCc["open"]}{r}'] = o
    for i, v in enumerate(d.get('ratios') or []):
        j[f'{BKc["ratio"]}{BK0 + i}'] = v
    meta = {'tip'}
    for sheet, cols, rows in ((DW, DWc, d['dw']), (XM, XMc, d['xm']), (CLV, CLc, d['cl']), (ML, MLc, d['ml']), (SR, SRc, d['sr']),
                              (XS, XSc, d['xs']), (CG, CGc, d['cg']), (PD, PDc, d['pd']), (ZJ, ZJc, d['zj']), (FY, FYc, d['fy']),
                              (TZ, TZc, d['tz']), (PJ, PJc, d['pj'])):
        ws = wb[sheet]
        for i, row in enumerate(rows):
            r = R0 + i
            for k, v in row.items():
                if k in meta or v is None:
                    continue
                ws[f'{cols[k]}{r}'] = v
    q = wb[QC]
    items = {q[f'{QCc["item"]}{R0 + i}'].value: R0 + i for i in range(len(d['qc']) + 10)}
    for it, amt in d['qc']:
        q[f'{QCc["amt"]}{items[it]}'] = amt
