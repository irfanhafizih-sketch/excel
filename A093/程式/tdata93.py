"""A093 假资料（不是客户的资料）：13 家供应商（含重复名称、名称有 *、没名称、税点填错、项目不在清单、名称前后有空格、没有明细的）、
2025-11～2026-03 的进货明细（各种日期写法、默认和手改的结算数量和金额、只有金额的、退货、扣款、0 元、金额差 1 元以上、
填错的：日期认不出、没供应商、供应商不在表里、数量不是数字、没有金额），每一行的写法照 fill() 写进录入本。
make(clean=False)：clean=True 不放填错的行（示范用）。"""
import datetime as dt
import random
from layout93 import *

D = dt.date


def suppliers(clean=False):
    S = [dict(name='甲纺织', item='朗驰-支出', tax=0.07, way='对公月结', payee='广州甲纺织有限公司', acct='3602224309100034695', bank='工行广州祈福支行'),
         dict(name='乙纺织', item='朗驰-支出', tax='6.5%', way='对公月结', payee='广州乙纺织有限公司', acct='44050171728900001881', bank='建行惠州博罗园洲支行'),
         dict(name='丙辅料', item='辰辰妈-支出', way='私账月结', payee='微信支付'),
         dict(name='丁加工厂', item='制造费用-加工费', way='私账月结', contact='丁老板', phone='13800000000'),
         dict(name='戊物流', item='制造费用-物流', tax=0.03, way='对公现金', payee='惠州市戊物流有限公司'),
         dict(name='己纸业', item='包装材料', way='私账现金', note='项目不在清单（注意）'),
         dict(name='甲纺织', item='朗驰-支出', note='重复的名称（红字，不算）'),
         dict(name='庚*布行', item='朗驰-支出', note='名称有 *（红字，不算）'),
         dict(name=None, item='朗驰-支出', way='私账现金', note='没填名称（红字）'),
         dict(name='辛贸易', item='辰辰妈-支出', tax='abc', note='税点填错（红字，不算）'),
         dict(name='壬五金', item='制造费用', way='私账现金', note='没有明细'),
         dict(name='癸针车', item='制造费用', way='私账月结'),
         dict(name=' 子线业 ', item='制造费用', tax=0.06, way='对公月结', note='名称前后有空格')]
    if clean:
        S = [s for s in S if '红字' not in (s.get('note') or '')]
    return S


def lines(clean=False):
    rnd = random.Random(93)
    L = []

    def add(**kw):
        L.append(kw)
    # 甲纺织：2026-03 有 40 行（小容量的对账单只列 30 行），另外 2025-12、2026-01 各几行，有退货、空差（结算数量手改）
    for k in range(40):
        d = D(2026, 3, 1 + k % 28)
        q = round(rnd.uniform(20, 300), 1)
        add(date=d, sup='甲纺织', doc=f'BF-202603{d.day:02d}-{k:03d}', style=rnd.choice(['WTC3030', 'WTC3031', 'WSH3290']),
            name=rnd.choice(['190克CVC拉架单面', '8*4坑条抓毛210克', 'CVC羊毛绒磨毛220克']), color=f'{rnd.randint(1, 99)}#', pcs=rnd.randint(1, 12),
            qty=q, sqty=round(q - 3, 1) if k % 5 == 0 else None, unit='公斤', price=rnd.choice([25.5, 29.5, 24.5]))
    for d, q, p in ((D(2025, 12, 5), 120.5, 29.5), (D(2025, 12, 20), 80, 25.5), (D(2026, 1, 3), 60.2, 29.5), (D(2026, 1, 25), -26.3, 29.5)):
        add(date=d, sup='甲纺织', doc=f'BD-{d:%Y%m%d}', style='WTC3030', name='190克CVC拉架单面', color='70#', pcs=1 if q > 0 else -1, qty=q,
            unit='公斤', price=p, note='退货' if q < 0 else None)
    add(date=D(2026, 1, 31), sup='甲纺织', name='来布运费', amt=-45, note='对方扣的运费（只有金额）')
    # 乙纺织：按米，金额按单四舍五入到元（手改，差不到 1 元）；一行差 1 元以上（注意）
    for k, d in enumerate([D(2025, 12, 2), D(2025, 12, 15), D(2026, 1, 8), D(2026, 1, 9), D(2026, 2, 10), D(2026, 2, 11), D(2026, 3, 3)]):
        q = [743, 469, 120, 60, 1159, 58, 299][k]
        add(date=d, sup='乙纺织', doc=f'XS{d:%Y%m%d}{k:04d}', style='WTC3031', name='180克仿棉拉架', color='黑白细竖条', pcs=q // 80 + 1,
            qty=q, unit='米', price=7.8, amt=round(q * 7.8) if k % 2 else None)
    add(date=D(2026, 2, 12), sup='乙纺织', doc='XS202602120001', name='烧花费', qty=138, unit='米', price=1.2, amt=168.6, note='对方多收 3 元（注意）')
    # 文字日期、同一天几行、录的顺序跟日期不一样
    add(date='2026-01-05', sup='丙辅料', doc='0001170', name='花边', color='白', qty=800, unit='条', price=4.8)
    add(date='2026/1/6', sup='丙辅料', name='洗水唛', qty=630, unit='个', price=0.11)
    add(date='2026.1.7', sup='丙辅料', name='合格证', qty=640, unit='个', price=0.06)
    add(date='2026-01-08 14:30:00', sup='丙辅料', name='烫唛', qty=180, unit='个', price=0.2)
    add(date=D(2026, 1, 6), sup='丙辅料', name='合格证', qty=1050, unit='个', price=0.11, note='同一天第二行')
    add(date=D(2025, 12, 30), sup='丙辅料', name='包装袋', qty=4500, unit='个', price=0.21, note='录在后面、日期在前面')
    add(date=D(2026, 2, 14), sup='丙辅料', name='样品', qty=10, unit='个', price=0, note='0 元')
    # 丁加工厂：数量和结算数量（结算数 0 ＝还没对数）、返工扣款（负数）
    add(date=D(2026, 2, 3), sup='丁加工厂', style='WTC3031', name='车间+打扣子 K1床', qty=1059, sqty=1054, price=7, note='外发 2026-01-27')
    add(date=D(2026, 2, 20), sup='丁加工厂', style='WSH3290', name='车间 B床', qty=3010, sqty=0, price=8.3, amt=0, note='还没对数')
    add(date=D(2026, 2, 25), sup='丁加工厂', style='WSH3290', name='计时返工', qty=-8, price=25, note='扣款')
    add(date=D(2026, 3, 18), sup='丁加工厂', style='10263D', name='车间/尾部 8返', qty=607, sqty=600, price=3.8)
    # 戊物流：只有金额、件数
    for k, d in enumerate([D(2026, 1, 10), D(2026, 1, 20), D(2026, 2, 5), D(2026, 3, 9), D(2026, 3, 30)]):
        add(date=d, sup='戊物流', doc=f'0008{k:03d}', name='运费 布匹', pcs=[1, 23, 4, 17, 2][k], amt=[5, 115, 20, 102, 10][k])
    # 己纸业（项目不在清单）、名称前后有空格、子线业（供应商表里有空格）
    add(date=D(2026, 3, 12), sup='己纸业', name='拷贝纸', qty=100, price=14)
    add(date=D(2026, 3, 12), sup=' 己纸业 ', name='纸朴 1.85米-50D', qty=5, unit='卷', price=250, note='名称前后有空格也认得')
    add(date=D(2026, 2, 28), sup='子线业', name='线 40/2', color='14', qty=36, unit='个', price=2.3)
    add(date=D(2026, 3, 2), sup='子线业', name='线 40/2', color='581', qty=4, unit='个', price=2.3)
    # 癸针车：只有 2025-11 的
    add(date=D(2025, 11, 12), sup='癸针车', doc='9331750', name='针车配件', amt=70)
    add(date=D(2025, 11, 28), sup='癸针车', doc='9331751', name='针车维修', amt=210)
    if not clean:
        add(date='1月9号', sup='丙辅料', name='日期认不出', qty=1, price=10)
        add(date=10.2, sup='丙辅料', name='10.2 不是日期', qty=1, price=10)
        add(date=D(1999, 12, 31), sup='丙辅料', name='2000 年以前', qty=1, price=10)
        add(date=None, sup='丙辅料', name='没填日期', qty=1, price=10)
        add(date=D(2026, 3, 5), sup=None, name='没填供应商', qty=1, price=10)
        add(date=D(2026, 3, 5), sup='不认识的供应商', name='供应商不在表里', qty=1, price=10)
        add(date=D(2026, 3, 5), sup='庚*布行', name='供应商那一行有红字', qty=1, price=10)
        add(date=D(2026, 3, 5), sup='辛贸易', name='供应商的税点填错（那一行红字）', qty=1, price=10)
        add(date=D(2026, 3, 6), sup='丙辅料', name='数量不是数字', qty='十', price=10)
        add(date=D(2026, 3, 6), sup='丙辅料', name='单价是文字', qty=2, price='7.8')
        add(date=D(2026, 3, 7), sup='丙辅料', name='有数量没单价（没有金额）', qty=5)
        add(date=D(2026, 3, 7), sup='丙辅料', name='金额填文字', amt='一百')
        add(date=D(2026, 3, 8), sup='甲纺织', name='重复名称的供应商（算在上面那一家）', qty=2, price=29.5)
    return L


def make(clean=False):
    return dict(gy=suppliers(clean), jh=lines(clean))


def fill(wb, d):
    ws = wb[GY]
    for i, s in enumerate(d['gy']):
        r = R0 + i
        for k in GY_INPUT:
            v = s.get(k)
            if v is not None:
                ws[f'{GYc[k]}{r}'] = v
    ws = wb[JH]
    for i, l in enumerate(d['jh']):
        r = R0 + i
        for k in JH_INPUT:
            v = l.get(k)
            if v is None:
                continue
            if isinstance(v, dt.date) and not isinstance(v, dt.datetime):
                v = dt.datetime(v.year, v.month, v.day)
            ws[f'{JHc[k]}{r}'] = v
        for k in ('sqty', 'amt'):
            if l.get(k) is not None:
                ws[f'{JHc[k]}{r}'] = l[k]
