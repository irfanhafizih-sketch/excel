"""A094 假资料（测试和示范用，不是客户的资料）：开账 2025-10-01，2025-10～2026-03 半年。
商品 12 个（期初、预警、停用、编码有 *、没参考进价的、重复编码、没编码、预警值填错）、客户 7 个、供应商 4 个；
进货（多行单、日期供应商空着接上一行、退货、换货、补差价（有库存、没库存）、退款、运费、预订客户、自己编的单号、不在表的供应商、红字）、
销货（销售、退货、换货、补差价、退款、送货费、先卖后进、卖光、自己编的单号、预订价、不在表的客户、开账以前、红字）、
收款、付款（退钱）、库存调整（盘盈有金额、没金额、盘亏、报损、红字）、预订（带标签来货、只有一个客户自动核、两个客户要标签、部分到货、
没到货先卖、作废、逾期、开账以前、红字）。clean=True 不放故意填错的行（示范用）。"""
import datetime as dt

OPEN = dt.datetime(2025, 10, 1)
SHOP = '示范家具（假资料）'


def D(y, m, d):
    return dt.datetime(y, m, d)


def data(clean=False):
    S = dict(shop=SHOP, company='示范家具商贸有限公司（假资料）', title='示范家具销售单', addr='示范市建材城 8 号', tel='0315-0000000',
             bank='建行：6217 0000 0000 0000 示范户', open=OPEN, pre_xs='XSD', pre_jh='JHD', pre_yd='YD', copies='①存根 ②客户 ③会计',
             maker='小王')
    P = [dict(code='P001', name='五节柜/0.6下三节', unit='节', cat='柜类', sup='文件柜厂', cost=200, price=270, warn=2, q0=5),
         dict(code='P002', name='五节柜/0.6单节', unit='件', cat='柜类', sup='文件柜厂', cost=60, price=90, warn=3, q0=4, c0=55),
         dict(code='P003', name='办公桌', spec='1.4米', unit='张', ppu=2, cat='桌类', sup='家具厂', cost=500, price=800, warn=1),
         dict(code='P004', name='办公椅', spec='网布', unit='把', cat='椅类', sup='家具厂', cost=120, price=200, warn=5, q0=10, v0=1250),
         dict(code='P005', name='三人沙发', spec='布艺', unit='套', ppu=3, cat='沙发', sup='沙发厂', cost=1800, price=2800),
         dict(code='P006', name='床垫', spec='1.8米', unit='张', cat='床类', sup='沙发厂', cost=900, price=1500, warn=0, q0=2),
         dict(code='P007', name='衣柜', spec='四门', unit='组', ppu=4, cat='柜类', sup='家具厂', cost=1500, price=2600, q0=1),
         dict(code='P008', name='茶几', spec='钢化玻璃', unit='张', cat='桌类', sup='家具厂', cost=300, price=480, warn=1, stop='是'),
         dict(code='SF*2', name='双人沙发', spec='皮', unit='套', cat='沙发', sup='沙发厂', cost=1200, price=1900),
         dict(code='P010', name='书柜', unit='组', cat='柜类', sup='文件柜厂', price=650),
         None,
         dict(code='P012', name='床头柜', unit='个', cat='床类', sup='床垫厂', cost=150, price=260, q0=3, note='默认供应商不在表里')]
    if not clean:
        P += [dict(code='P001', name='重复的编码'), dict(name='没有编码的商品', cost=10), dict(code='P015', name='预警填错', warn='多')]
    K = [dict(name='富奥热力有限公司', addr='遵化市华明路 1 号', phone='0315-1234567', contact='张经理', open=1000),
         dict(name='华明物业', addr='遵化市华明小区', phone='13800000001', open=-200),
         dict(name='李先生', phone='13800000002'),
         dict(name='遵化一中', addr='遵化市文化路', open=0),
         dict(name='星*家居', phone='13800000003')]
    if not clean:
        K += [dict(name='华明物业', addr='重复的'), dict(addr='没有名称', open=50)]
    G = [dict(name='文件柜厂', contact='赵厂长', phone='0315-7000001', open=3000),
         dict(name='家具厂', phone='0315-7000002'),
         dict(name='沙发厂', open=-500)]
    if not clean:
        G += [dict(name='文件柜厂', open=1)]
    J = [dict(date=D(2025, 9, 28), sup='文件柜厂', code='P001', qty=3),
         dict(date=D(2025, 10, 2), sup='文件柜厂', code='P001', qty=10, paid=1000),
         dict(code='P002', qty=10, price=58),
         dict(name='运费', amt=50, note='送货运费'),
         dict(date=D(2025, 10, 5), sup='家具厂', code='P003', qty=4, paid=2000),
         dict(code='P004', qty=20),
         dict(date=D(2025, 10, 8), sup='沙发厂', code='P005', qty=2, tag='华明物业'),
         dict(date=D(2025, 10, 12), sup='文件柜厂', type='退货', code='P001', qty=2, price=200, note='有划痕'),
         dict(date=D(2025, 10, 15), sup='家具厂', code='P007', qty=2),
         dict(date=D(2025, 11, 3), sup='文件柜厂', code='P002', qty=5, price=62),
         dict(date=D(2025, 11, 5), sup='家具厂', type='补差价', code='P004', amt=40, note='涨价补差'),
         dict(date=D(2025, 11, 6), sup='沙发厂', type='补差价', code='SF*2', amt=30),
         dict(date=D(2025, 11, 10), sup='文件柜厂', type='退款', name='让价', amt=100),
         dict(date=D(2025, 11, 12), sup='家具厂', type='换货退回', code='P003', qty=1, price=500),
         dict(type='换货收货', code='P008', qty=1, price=300),
         dict(date=D(2025, 12, 1), sup='沙发厂', code='SF*2', qty=3, paid=3600, way='银行转账'),
         dict(date=D(2025, 12, 2), sup='沙发厂', code='P005', qty=1, tag='李先生'),
         dict(date=D(2025, 12, 5), sup='家具厂', code='P003', qty=2, tag='富奥热力有限公司'),
         dict(date=D(2025, 12, 10), sup='新家具厂', code='P006', qty=2, price=900),
         dict(date=D(2026, 1, 8), sup='文件柜厂', code='P010', qty=5, price=400, no='JH-自编-001'),
         dict(date=D(2026, 1, 15), sup='沙发厂', code='P005', qty=2),
         dict(date=D(2026, 1, 20), sup='家具厂', code='P003', qty=2, tag='遵化一中'),
         dict(date=D(2026, 2, 3), sup='家具厂', code='P007', qty=1),
         dict(date=D(2026, 2, 10), sup='沙发厂', code='SF*2', qty=1),
         dict(date=D(2026, 3, 2), sup='床垫厂', code='P012', qty=4, paid=600)]
    if not clean:
        J += [dict(date=D(2026, 3, 3), sup='家具厂', code='P999', qty=1, price=10),
              dict(date=D(2026, 3, 3), sup='家具厂', code='P003', qty='两个', price=500),
              dict(date=D(2026, 3, 4), sup='家具厂', type='赠送', code='P003', qty=1, price=0),
              dict(date=D(2026, 3, 4), sup='家具厂', type='退货', name='补差价带数量', qty=1, amt=20)]
    X = [dict(date=D(2025, 9, 30), cust='茗博客户', code='P001', qty=1),
         dict(date=D(2025, 10, 3), cust='富奥热力有限公司', code='P001', qty=2, rcv=540, way='微信'),
         dict(code='P002', qty=2),
         dict(name='送货费', amt=50),
         dict(date=D(2025, 10, 6), cust='茗博客户', code='P003', qty=1, rcv=800, way='现金'),
         dict(date=D(2025, 10, 6), cust='华明物业', code='P004', qty=5),
         dict(type='退货', code='P004', qty=1, note='坏了一把'),
         dict(date=D(2025, 10, 9), cust='华明物业', code='P005', qty=1),
         dict(code='P006', qty=1),
         dict(date=D(2025, 10, 16), cust='富奥热力有限公司', code='P007', qty=2),
         dict(date=D(2025, 10, 20), cust='李先生', code='P010', qty=1),
         dict(date=D(2025, 11, 2), cust='茗博客户', type='换货退回', code='P003', qty=1, price=800),
         dict(type='换货发出', code='P008', qty=1),
         dict(date=D(2025, 11, 8), cust='富奥热力有限公司', type='补差价', name='加急费', amt=100),
         dict(date=D(2025, 11, 9), cust='富奥热力有限公司', type='退款', code='P001', amt=30, note='让价'),
         dict(date=D(2025, 11, 15), cust='王女士', code='P004', qty=2, rcv=400, way='微信'),
         dict(date=D(2025, 12, 3), cust='李先生', code='P005', qty=1, rcv=1000),
         dict(date=D(2025, 12, 5), cust='遵化一中', code='P001', qty=4, no='XSD-自编-0001'),
         dict(code='P002', qty=3),
         dict(date=D(2025, 12, 5), cust='茗博客户', code='P004', qty=1, price=190, rcv=190),
         dict(date=D(2026, 1, 10), cust='星*家居', code='SF*2', qty=1),
         dict(date=D(2026, 1, 12), cust='茗博客户', code='P010', qty=3, rcv=1950),
         dict(date=D(2026, 2, 1), cust='遵化一中', code='P003', qty=1),
         dict(date=D(2026, 2, 14), cust='华明物业', code='P007', qty=1),
         dict(date=D(2026, 3, 5), cust='华明物业', code='P001', qty=2),
         dict(date=D(2026, 3, 6), cust='富奥热力有限公司', code='P002', qty=14),
         dict(code='P012', qty=2, amt=500),
         dict(date=D(2026, 3, 8), cust='富奥热力有限公司', code='P001', amt=100, note='只收钱'),
         dict(date=D(2026, 3, 9), cust='李先生', code='P006', qty=1, rcv=1500)]
    if not clean:
        X += [dict(date='2026-13-40', cust='李先生', code='P001', qty=1),
              dict(date=D(2026, 3, 10), cust='李先生', code='P999', qty=1, price=10),
              dict(date=D(2026, 3, 10), cust='李先生', type='赠品', code='P001', qty=1),
              dict(date=D(2026, 3, 11), cust='李先生', name='杂项', qty=2),
              dict(date=D(2026, 3, 11), cust='李先生', type='补差价', name='带数量的补差价', qty=1, amt=10)]
    SKr = [dict(date=D(2025, 9, 25), cust='富奥热力有限公司', amt=100),
           dict(date=D(2025, 10, 20), cust='富奥热力有限公司', amt=3000, way='银行转账'),
           dict(date=D(2025, 11, 30), cust='华明物业', amt=1500),
           dict(date=D(2026, 1, 5), cust='王女士', amt=500, note='不在客户表'),
           dict(date=D(2026, 2, 1), cust='李先生', amt=-200, note='退钱')]
    if not clean:
        SKr += [dict(date=D(2026, 2, 2), cust='李先生'), dict(cust='华明物业', amt=10)]
    FKr = [dict(date=D(2025, 10, 31), sup='文件柜厂', amt=2000, way='银行转账', ref='FK-01'),
           dict(date=D(2025, 12, 31), sup='沙发厂', amt=3000),
           dict(date=D(2026, 2, 28), sup='新家具厂', amt=1800),
           dict(date=D(2026, 3, 1), sup='家具厂', amt=-100, note='厂家退钱')]
    if not clean:
        FKr += [dict(date='昨天', sup='家具厂', amt=1)]
    T = [dict(date=D(2025, 11, 30), type='盘盈', code='P004', qty=1),
         dict(date=D(2025, 12, 31), type='盘亏', code='P001', qty=1, note='少了一节'),
         dict(date=D(2026, 1, 31), type='报损', code='P003', qty=1, note='运输压坏'),
         dict(date=D(2026, 2, 28), type='盘盈', code='P008', qty=1, amt=250)]
    if not clean:
        T += [dict(date=D(2026, 3, 1), type='盘亏', code='P012', qty=1, amt=99),
              dict(date=D(2026, 3, 1), code='P002', qty=1),
              dict(date=D(2026, 3, 1), type='盘盈', code='P002')]
    Y = [dict(date=D(2025, 10, 3), cust='华明物业', code='P005', qty=1, dep=1000, odate=D(2025, 10, 4), ddate=D(2025, 10, 20)),
         dict(code='P006', qty=1, ddate=D(2025, 10, 25)),
         dict(date=D(2025, 10, 10), cust='富奥热力有限公司', code='P007', qty=2, dep=2000, odate=D(2025, 10, 10)),
         dict(date=D(2025, 11, 20), cust='李先生', code='P005', qty=1, dep=500, odate=D(2025, 11, 21)),
         dict(date=D(2025, 11, 25), cust='华明物业', code='P005', qty=1, odate=D(2025, 11, 26), ddate=D(2026, 1, 10)),
         dict(date=D(2025, 12, 15), cust='遵化一中', code='P003', qty=3, odate=D(2025, 12, 15), ddate=D(2026, 4, 30)),
         dict(date=D(2025, 12, 20), cust='星*家居', code='SF*2', qty=1, price=1850, dep=500),
         dict(date=D(2026, 1, 5), cust='李先生', code='P006', qty=1, dep=300, void='作废', note='客户不要了'),
         dict(date=D(2026, 3, 1), cust='华明物业', code='P001', qty=2),
         dict(date=D(2026, 3, 3), cust='王女士', code='P012', qty=1, dep=100, ddate=D(2026, 3, 20))]
    if not clean:
        Y += [dict(date=D(2025, 9, 20), cust='李先生', code='P001', qty=1),
              dict(date=D(2026, 3, 4), cust='李先生', qty=1),
              dict(date=D(2026, 3, 4), cust='李先生', code='P001', qty=1, void='不要了'),
              dict(date=D(2026, 3, 4), cust='李先生', code='P001', qty=1, odate='明天')]
    return dict(S=S, P=P, K=K, G=G, J=J, X=X, SK=SKr, FK=FKr, T=T, Y=Y)


def fill_entry(d):
    """returns fill(wb): writes the data into the entry sheets (row R0 = first data row; customers after the preset 茗博客户)"""
    from layout94 import (R0, SET, JC, SP, SPc, KH, KHc, GY, GYc, JH, JHc, XS, XSc, SK, SKc, FK, FKc, TZ, TZc, YD, YDc)

    def fill(wb):
        ws = wb[JC]
        for k, v in d['S'].items():
            ws[f'B{SET[k]}'] = v
        for sheet, cmap, rows, start in ((SP, SPc, d['P'], R0), (KH, KHc, d['K'], R0 + 1), (GY, GYc, d['G'], R0), (JH, JHc, d['J'], R0),
                                         (XS, XSc, d['X'], R0), (SK, SKc, d['SK'], R0), (FK, FKc, d['FK'], R0), (TZ, TZc, d['T'], R0),
                                         (YD, YDc, d['Y'], R0)):
            ws = wb[sheet]
            for i, row in enumerate(rows):
                if not row:
                    continue
                for k, v in row.items():
                    ws[f'{cmap[k]}{start + i}'] = v
    return fill
