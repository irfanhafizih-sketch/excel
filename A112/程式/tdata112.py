"""Fake ledger for the A112 test (and the 示范 books): 开账 2025-10-01, 2025-10 .. 2026-03, transport (自有车 4 台 + 挂车、外部车 4 台、
6 条线路含调价) and trade (煤、砂石料). make(clean=False) adds rows filled in wrong on purpose (red / 注意 tips).
Each row is a dict of input keys (the column keys of layout112); keys starting with '_' are notes for the model, not written."""
import datetime as dt
from layout112 import *

D = dt.date

SETTINGS = dict(name='示范运输（假资料）', open=D(2025, 10, 1), remind=D(2026, 4, 10), days=30, rate=0.13, alloc='不分', salv=0.05,
                vmonths=48, stock0=10000)

ACCOUNTS = [('宝航0829对公', '对公', 200000, ''), ('许正权建行卡7416', '私卡', 20000, ''), ('现金', '现金', 5000, ''),
            ('许微信', '微信', 3000, ''), ('李娟卡', '私卡', 0, '')]


def make(clean=False):
    d = {'settings': dict(SETTINGS), 'accounts': list(ACCOUNTS)}
    dw = [
        dict(name='道创公司', type='客户', contact='高总', ar0=30000),
        dict(name='四标项目部', type='客户', contact='辛总', rate=0.13, frate=0.09),
        dict(name='乌什县宏顺建材', type='客户', contact='辛总'),
        dict(name='阿瓦提华腾水泥', type='客户', contact='刘总', rate=0.13),
        dict(name='别迭里项目部', type='客户', contact='程亚祥'),
        dict(name='五团捷威加气站', type='加气站', ap0=5000),
        dict(name='阿克苏中科加气站', type='加气站'),
        dict(name='阿克苏老杨汽修', type='修理厂', ap0=8000),
        dict(name='阿克苏润辰轮胎', type='修理厂'),
        dict(name='邹君', type='外部车主', ap0=10000),
        dict(name='林社华', type='外部车主'),
        dict(name='天池张旭萍', type='供应商', ap0=80000),
        dict(name='佘总', type='供应商'),
        dict(name='鸿盛达料场', type='供应商'),
        dict(name='申能保险', type='其他'),
        dict(name='外雇运输队', type='其他'),
        dict(name='押金单位', type='其他', o0=20000),
    ]
    if not clean:
        dw += [dict(name='错*单位', type='客户'), dict(name='道创公司', type='客户'), dict(name='没类型单位')]
    ry = [
        dict(name='艾尼瓦尔', veh='新N57198', b0=2000, w0=6000, lic=D(2026, 2, 15), qual=D(2028, 5, 1), phone='19190139313'),
        dict(name='艾尔肯', veh='新N53823', base=3000, phone='13657597334'),
        dict(name='吐尔洪', veh='新N53435', b0=-500, lic=D(2026, 4, 20)),
        dict(name='库尔班', veh='新N43386'),
        dict(name='王会计', post='管理', base=4000),
        dict(name='商贸业务员', post='商贸', base=3500),
        dict(name='离职司机', state='离职', qual=D(2025, 12, 1)),
    ]
    if not clean:
        ry += [dict(name='艾尔肯'), dict(name='岗位错的', post='司机')]
    cl = [
        dict(no='新N57198', own='自有', drv='艾尼瓦尔', phone='19190139313', d_xs=D(2026, 8, 1), d_yy=D(2026, 3, 1), d_jq=D(2027, 3, 1),
             ins='申能', jq_s=D(2025, 8, 15), jq_e=D(2026, 9, 17), jq_a=3584, tax=312, sy_s=D(2025, 8, 15), sy_e=D(2026, 4, 20), sy_a=14801.7,
             yw_s=D(2025, 8, 15), yw_e=D(2026, 8, 16), yw_a=900, sz=400, sj=20, cs=22.2, cost=380000, buy=D(2024, 6, 15)),
        dict(no='新NC271挂', own='自有', kind='挂车', main='新N57198', corp='通驰', d_xs=D(2026, 3, 1), d_yy=D(2026, 3, 1)),
        dict(no='新N53823', own='自有', drv='艾尔肯', jq_e=D(2026, 7, 17), sy_e=D(2026, 7, 17), cost=350000, buy=D(2025, 12, 10)),
        dict(no='新N53435', own='自有', drv='吐尔洪', d_xs=D(2026, 5, 1)),
        dict(no='新N43386', own='自有', drv='库尔班', cost=300000, buy=D(2023, 1, 1), disp=D(2026, 2, 20), damt=150000),
        dict(no='新N45560', own='外部', owner='邹君', drv='库尔班.米吉提', settle='邹君', cut=2),
        dict(no='新M61792', own='外部', owner='邹君', settle='邹君'),
        dict(no='新N51822', own='外部', owner='林社华', settle='林社华', mode='只结运费'),
    ]
    if not clean:
        cl += [dict(no='新N29387', own='外部'), dict(no='新N57198', own='自有'), dict(no='新X挂', own='自有', kind='挂车', main='新N00000'),
               dict(no='新N99999', own='自用')]
    xl = [
        dict(name='道创 鸿盛达-K1', cust='道创公司', **{'from': '鸿盛达'}, to='K1备料场', goods='连砂石', dist=130, way='按方', coef=2.14, price=44.2,
             eprice=40, cway='按车', cprice=60),
        dict(name='道创 鸿盛达-K1', start=D(2026, 1, 1), cust='道创公司', **{'from': '鸿盛达'}, to='K1备料场', goods='连砂石', dist=130, way='按方',
             coef=2.1, price=46, eprice=42, cway='按车', cprice=65),
        dict(name='道创 金坤-K7', cust='道创公司', **{'from': '金坤'}, to='K7备料场', goods='连砂石', dist=135, way='按方', coef=2.1, price=45.9,
             cway='按方', cprice=4.5),
        dict(name='四标 千泉-碎石', cust='四标项目部', **{'from': '乌什县千泉料场'}, to='别跌里中四标', goods='碎石', dist=150, way='按方', coef=1.6,
             perkm=0.7, eprice=95, cway='按车', cprice=150, mprice=30),
        dict(name='宏顺 运煤', cust='乌什县宏顺建材', **{'from': '建华厂'}, to='乌什县宏顺', goods='煤', way='按吨', price=200, cway='按车', cprice=350),
        dict(name='别迭里 粉煤灰', cust='别迭里项目部', **{'from': '徐帝'}, to='别迭里四标便道', goods='粉煤灰', way='按车', price=1500, eprice=1300,
             cway='按车', cprice=700),
    ]
    if not clean:
        xl += [dict(name='错的线路', cust='不在表里的客户', price=10), dict(name='按方没系数', cust='道创公司', way='按方', price=10),
               dict(name='道创 金坤-K7', cust='道创公司', price=50)]
    ly = []

    def trip(date, veh, route=None, gross=None, tare=None, **kw):
        row = dict(date=date, veh=veh, route=route, gross=gross, tare=tare)
        row.update(kw)
        ly.append(row)
    months = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]
    for mi, (y, m) in enumerate(months):
        for k in range(3):
            day = 3 + k * 8
            trip(D(y, m, day), '新N57198', '道创 鸿盛达-K1', 70.5 + k, 17.2, no=f'DC{y}{m:02d}{k}1')
            trip(D(y, m, day + 1), '新N53435', '道创 金坤-K7', 66.4 + k * 0.5, 16.8, no=f'DC{y}{m:02d}{k}2')
            trip(D(y, m, day + 2), '新N45560', '道创 鸿盛达-K1', 72.1 + k * 0.3, 17.5, no=f'DC{y}{m:02d}{k}3')
            trip(D(y, m, day + 2), '新M61792', '道创 金坤-K7', 69.0, 17.0 + k * 0.2)
        if (y, m) >= (2025, 12):
            trip(D(y, m, 5), '新N53823', '道创 鸿盛达-K1', 68.0, 16.5)
        trip(D(y, m, 12), '新N51822', '别迭里 粉煤灰', 52.0, 18.0)
        trip(D(y, m, 14), '新N53823' if (y, m) >= (2025, 12) else '新N43386', '四标 千泉-碎石', 64.0, 16.0)
        trip(D(y, m, 15), '新N45560', '四标 千泉-碎石', 65.2, 16.6)
        trip(D(y, m, 20), '新N57198', '宏顺 运煤', 52.8, 18.0, inner='是')
        if (y, m) <= (2026, 1):
            trip(D(y, m, 22), '新N43386', '别迭里 粉煤灰', 50.0, 17.0)
    trip(D(2025, 11, 25), '新NC271挂', '道创 鸿盛达-K1', 60.0, 16.0)                      # 挂车的车号 → 算到主车
    trip(D(2025, 12, 26), '新N53435', None, 40.0, 15.0, cust='别迭里项目部', note='临时线路',
         _typed=dict(goods='护筒', **{'from': '凯祥'}, to='别迭里', price=60))               # 没有线路，直接填
    trip(D(2026, 1, 27), '新N57198', '道创 鸿盛达-K1', 69.0, 17.0, disc=150, _typed=dict(price=45))   # 手改单价、扣款优惠
    trip(D(2026, 2, 26), '新N53435', '四标 千泉-碎石', 60.0, 16.0, _typed=dict(fee=4800, mat=0))     # 直接填应收运费、不卖料
    trip(D(2026, 3, 18), '新N45560', '道创 金坤-K7', 70.0, 17.0, _typed=dict(eprice=40, cprice=99))  # 手填外部车单价（提成不算）
    trip(D(2025, 9, 28), '新N57198', '道创 鸿盛达-K1', 70.0, 17.0)                          # 开账以前（灰）
    if not clean:
        trip(D(2026, 1, 9), '新N29387', '道创 鸿盛达-K1', 70.0, 17.0)                        # 外部车没结算单位
        trip(D(2026, 1, 10), '新N00000', '道创 鸿盛达-K1', 70.0, 17.0)                       # 车号不在表里
        trip(D(2026, 1, 11), '新N57198', '不在线路表', 70.0, 17.0)
        trip(D(2026, 1, 12), '新N57198', None, 30.0, 10.0, _typed=dict(price=10))            # 有运费没结账单位
        trip(None, '新N57198', '道创 鸿盛达-K1', 70.0, 17.0)                                 # 没日期
        trip(D(2026, 1, 13), '新N57198', '宏顺 运煤', 52.8, 18.0, inner='是', _typed=dict(mprice=10))   # 自运填料款
        trip(D(2026, 1, 14), '新N57198', '道创 鸿盛达-K1', 70000, 17000)                      # 注意：公斤
        trip(D(2026, 1, 15), '新N57198', '道创 鸿盛达-K1', 70.0, 17.0, inner='对')            # 商贸自运填错
        trip(D(2026, 1, 16), '新N57198', '道创 鸿盛达-K1', 70.0, 17.0, _typed=dict(drv='没这个人'))   # 提成没人
    fy = []

    def cost(date, veh, cat, amt=None, **kw):
        row = dict(date=date, veh=veh, cat=cat)
        if amt is not None:
            row['_typed'] = dict(amt=amt)
        row.update(kw)
        fy.append(row)
    for mi, (y, m) in enumerate(months):
        for k, veh in enumerate(['新N57198', '新N53435'] + (['新N53823'] if (y, m) >= (2025, 12) else ['新N43386'])):
            cost(D(y, m, 6 + k), veh, '加气', unit='五团捷威加气站', qty=280 + k * 10 + mi, uprice=2.84, km=300000 + mi * 1000)
            cost(D(y, m, 16 + k), veh, '加气', qty=150 + k, uprice=2.8)                       # 司机垫付
        cost(D(y, m, 9), '新N57198', '修车', 520 + mi * 10, unit='阿克苏老杨汽修', memo='调刹车')
        cost(D(y, m, 10), '新N53435', '信息费过磅费', 131, memo='过磅费')
        cost(D(y, m, 11), '新N45560', '加气', unit='阿克苏中科加气站', qty=200, uprice=2.9)       # 外部车，扣运费
        cost(D(y, m, 12), '新N51822', '加气', unit='阿克苏中科加气站', qty=100, uprice=2.9)       # 只结运费：我们出
    cost(D(2025, 10, 15), '新N57198', '保险', 19597.7, unit='申能保险', memo='交强险、商业险、意外险')
    cost(D(2025, 8, 15), '新N53435', '保险', 12000, unit='申能保险', memo='开账以前付的保险')
    cost(D(2025, 11, 20), '新N45560', '轮胎', 1100, unit='阿克苏润辰轮胎', memo='换轮胎')
    cost(D(2025, 12, 21), '新N57198', '罚款', 100, memo='超载')
    cost(D(2026, 1, 18), '新NC271挂', '电焊', 60, memo='焊挂车')
    cost(D(2026, 2, 8), '新N51822', '修车', 300, unit='阿克苏老杨汽修', ded='是', memo='改成扣')
    cost(D(2026, 3, 9), '新N53823', '保险', 18000, unit='申能保险', months=6)
    cost(D(2025, 6, 1), '新N57198', '审验年检', 500, memo='开账前已经摊完')
    if not clean:
        cost(D(2026, 1, 20), '新N57198', '办公费', 100)                   # 类别不是车辆费用
        cost(D(2026, 1, 21), '新N57198', '加气', 100, unit='不在表里的站')
        cost(D(2026, 1, 22), None, '加气', 100)
        cost(D(2026, 1, 23), '新N29387', '加气', 100, unit='五团捷威加气站')  # 外部车没结算单位
        cost(D(2026, 1, 24), '新N57198', '加气', 0, unit='五团捷威加气站')
        cost(D(2026, 1, 25), '新N57198', '修车', 100, _typed=dict(drv='没这个人', amt=100))   # 司机垫付没人
        cost(D(2026, 1, 26), '新N57198', '修车', 100, ded='是', unit='阿克苏老杨汽修')          # 注意：自有车填扣
    zj = []

    def cash(date, acct, inc=None, out=None, party=None, cat=None, **kw):
        row = dict(date=date, acct=acct, inc=inc, out=out, party=party)
        if cat is not None:
            row['_typed'] = dict(cat=cat)
        row.update(kw)
        zj.append(row)
    for mi, (y, m) in enumerate(months):
        nxt = D(y + (m == 12), m % 12 + 1, 5)
        cash(D(y, m, 28), '宝航0829对公', inc=18000 + mi * 500, party='道创公司', memo='收运费')
        cash(D(y, m, 28), '许正权建行卡7416', out=3000, party='艾尼瓦尔', memo='备用金')
        cash(D(y, m, 27), '宝航0829对公', out=6000, party='五团捷威加气站', memo='付加气款')
        cash(D(y, m, 26), '宝航0829对公', out=4000 + mi * 100, party='邹君', memo='付外部车运费')
        cash(D(y, m, 25), '现金', out=150, veh='新N57198', cat='过路费', memo='过路费')
        cash(D(y, m, 24), '宝航0829对公', out=800, cat='办公费', memo='办公')
        if mi >= 1:
            cash(D(y, m, 10), '宝航0829对公', out=5000, party='艾尔肯', cat='发工资', memo='发上月工资')
            cash(D(y, m, 10), '宝航0829对公', out=4000, party='王会计', memo='工资')
    cash(D(2025, 10, 8), '宝航0829对公', inc=8000, party='四标项目部', memo='四标运费料款')
    cash(D(2025, 11, 8), '宝航0829对公', inc=20000, party='乌什县宏顺建材', memo='煤款')
    cash(D(2025, 12, 8), '宝航0829对公', inc=15000, party='阿瓦提华腾水泥', memo='煤款')
    cash(D(2026, 1, 8), '宝航0829对公', inc=6000, party='别迭里项目部', memo='粉煤灰运费')
    cash(D(2026, 2, 8), '宝航0829对公', inc=9000, party='四标项目部')
    cash(D(2025, 10, 12), '宝航0829对公', out=10000, party='阿克苏中科加气站', memo='预存加气款')
    cash(D(2025, 11, 30), '宝航0829对公', out=6000, party='阿克苏老杨汽修')
    cash(D(2025, 12, 30), '宝航0829对公', out=3000, party='林社华')
    cash(D(2026, 1, 30), '李娟卡', out=40000, party='天池张旭萍', memo='煤款')
    cash(D(2026, 2, 27), '许微信', out=1500, party='外雇运输队', memo='运费')
    cash(D(2025, 10, 20), '宝航0829对公', out=19597.7, party='申能保险')
    cash(D(2025, 11, 5), '许正权建行卡7416', out=500, party='吐尔洪', cat='司机报销款', memo='支付报销')
    cash(D(2025, 12, 6), '现金', inc=200, party='艾尔肯', memo='退备用金')
    cash(D(2026, 1, 6), '宝航0829对公', out=3500, party='商贸业务员', cat='发工资')
    cash(D(2026, 1, 7), '宝航0829对公', out=6000, party='艾尼瓦尔', cat='发工资', memo='发工资')
    cash(D(2025, 11, 18), '现金', out=280, veh='新M61792', cat='修车', memo='外部车修车（扣运费）')
    cash(D(2025, 12, 18), '现金', out=120, veh='新N51822', cat='过路费', memo='外部车过路费（只结运费，我们出）')
    cash(D(2025, 12, 19), '宝航0829对公', out=600, cat='运输杂费')
    cash(D(2026, 1, 19), '宝航0829对公', out=450, cat='装卸费')
    cash(D(2026, 2, 19), '宝航0829对公', out=35, cat='银行手续费')
    cash(D(2026, 2, 20), '宝航0829对公', out=1200, cat='社保')
    cash(D(2026, 3, 20), '宝航0829对公', inc=300, cat='其他收入', memo='卖废品')
    cash(D(2026, 3, 21), '宝航0829对公', inc=500, cat='其他收入', bk='运输', memo='运输的其他收入')
    cash(D(2026, 1, 31), '宝航0829对公', out=2500, cat='缴纳增值税')
    cash(D(2025, 11, 9), '宝航0829对公', out=5000, party='押金单位', cat='押金借支', memo='押金')
    cash(D(2025, 12, 9), '宝航0829对公', inc=100000, cat='借款', memo='借款')
    cash(D(2026, 3, 9), '宝航0829对公', out=30000, cat='借款', memo='还借款')
    cash(D(2025, 10, 2), '宝航0829对公', inc=50000, cat='股东投入')
    cash(D(2026, 3, 30), '宝航0829对公', out=20000, cat='股东取款')
    cash(D(2025, 12, 12), '宝航0829对公', out=200000, veh='新N53823', cat='购车款', memo='付车款')
    cash(D(2026, 3, 1), '宝航0829对公', inc=150000, veh='新N43386', cat='购车款', memo='卖车收款')
    cash(D(2025, 10, 31), '宝航0829对公', out=3000, peer='现金', memo='提现')
    cash(D(2025, 9, 30), '宝航0829对公', out=100, cat='办公费', memo='开账以前（灰）')
    if not clean:
        cash(D(2026, 1, 3), '宝航0829对公', inc=1000, memo='没类别')
        cash(D(2026, 1, 4), '宝航0829对公', inc=1000, cat='收运费', memo='收款没单位')
        cash(D(2026, 1, 5), '宝航0829对公', out=100, cat='司机预支', party='没这个人')
        cash(D(2026, 1, 6), '宝航0829对公', out=100, peer='宝航0829对公')
        cash(D(2026, 1, 7), '不在表里的账户', out=100, cat='办公费')
        cash(D(2026, 1, 8), '宝航0829对公', inc=100, out=100, cat='办公费')
        cash(D(2026, 1, 9), '宝航0829对公', out=100, cat='不在表里的类别')
        cash(D(2026, 1, 10), '宝航0829对公', out=100, cat='修车', veh='新N29387')       # 外部车没结算单位
        cash(D(2026, 1, 11), '宝航0829对公', out=100, cat='购车款')                     # 没车号
        cash(D(2026, 1, 12), '宝航0829对公', out=100, cat='办公费', bk='乱填')
        cash(D(2026, 1, 13), '现金', out=1000000, cat='办公费', memo='注意：余额负数')
    gz = []
    for (y, m) in months:
        gz.append(dict(month=D(y, m, 1), name='艾尔肯', allow=200))
        gz.append(dict(month=D(y, m, 15), name='王会计'))
        if (y, m) >= (2026, 1):
            gz.append(dict(month=D(y, m, 1), name='商贸业务员'))
    gz.append(dict(month=D(2026, 1, 31), name='艾尼瓦尔', adj=-40, note='抹零'))
    gz.append(dict(month=D(2026, 2, 28), name='库尔班', deduct=100, _typed=dict(veh='新N53435')))
    if not clean:
        gz += [dict(month=D(2026, 1, 1), name='没这个人', allow=100), dict(month=D(2025, 9, 1), name='艾尔肯', allow=100),
               dict(month=None, name='艾尔肯', allow=100)]
    cg = [
        dict(date=D(2025, 10, 10), party='天池张旭萍', goods='煤', veh='新N59885', gross=50.88, tare=16.12, price=195, fee=6900, fpay='外雇运输队',
             buyer='乌什县宏顺建材'),
        dict(date=D(2025, 11, 10), party='天池张旭萍', goods='煤', gross=50.82, tare=15.78, price=385, buyer='乌什县宏顺建材'),
        dict(date=D(2025, 12, 10), party='佘总', goods='煤', veh='新N57198', gross=50.76, tare=18.46, price=380, buyer='别迭里项目部'),
        dict(date=D(2026, 1, 10), party='天池张旭萍', goods='煤', gross=51.26, tare=21.14, price=195, fee=6145.2, buyer='阿瓦提华腾水泥'),
        dict(date=D(2026, 2, 10), party='鸿盛达料场', goods='碎石', price=16, _typed=dict(net=300, amt=4800), buyer='四标项目部'),
        dict(date=D(2026, 3, 10), party='佘总', goods='煤', gross=45.0, tare=18.0, price=380),
        dict(date=D(2026, 3, 11), party='天池张旭萍', goods='煤', gross=40.0, tare=17.0, price=200, fee=1000, fpay='外雇运输队'),
    ]
    if not clean:
        cg += [dict(date=D(2026, 1, 11), party='不在表里', goods='煤', price=1, _typed=dict(net=1)),
               dict(date=D(2026, 1, 12), party='佘总', price=10, _typed=dict(net=10)),
               dict(date=D(2026, 1, 13), party='佘总', goods='煤', price=10, _typed=dict(net=10), fee=10, fpay='不在表里')]
    xs = [
        dict(date=D(2025, 10, 11), party='乌什县宏顺建材', goods='煤', gross=50.88, tare=16.12, price=535, inv='是'),
        dict(date=D(2025, 11, 11), party='乌什县宏顺建材', goods='煤', gross=50.82, tare=15.78, price=535, inv='是', fee=500),
        dict(date=D(2025, 12, 11), party='别迭里项目部', goods='煤', gross=50.28, tare=18.42, price=530, inv='否'),
        dict(date=D(2026, 1, 11), party='阿瓦提华腾水泥', goods='煤', gross=51.26, tare=21.14, price=490, inv='是'),
        dict(date=D(2026, 3, 12), party='别迭里项目部', goods='煤', gross=45.0, tare=18.0, price=560, _typed=dict(rate=0.03), inv='是'),
        dict(date=D(2026, 3, 13), party='阿瓦提华腾水泥', goods='粉煤灰', price=100, _typed=dict(net=20, amt=2000)),
    ]
    if not clean:
        xs += [dict(date=D(2026, 1, 14), party='乌什县宏顺建材', goods='煤', price=1, _typed=dict(net=1), inv='开了'),
               dict(date=D(2026, 1, 15), party='邹君', goods='煤', price=1, _typed=dict(net=1))]
    kc = [dict(date=D(2025, 12, 31), goods='煤', qty=50, amt=20000), dict(date=D(2026, 2, 28), goods='煤', qty=10, amt=3000),
          dict(date=D(2026, 2, 28), goods='碎石', qty=100, amt=2000)]
    tz = [
        dict(date=D(2025, 12, 15), type='收入折让', party='道创公司', amt=500, veh='新N57198', memo='少给'),
        dict(date=D(2026, 1, 15), type='成本折让', party='阿克苏老杨汽修', amt=300, memo='让价'),
        dict(date=D(2026, 2, 15), type='坏账核销', party='阿瓦提华腾水泥', amt=200),
        dict(date=D(2026, 3, 15), type='往来抵账', party='乌什县宏顺建材', amt=5000, peer='天池张旭萍'),
        dict(date=D(2026, 1, 25), type='外部车扣款', party='邹君', amt=800, veh='新N45560', memo='罚款'),
        dict(date=D(2026, 2, 25), type='备用金抵工资', party='艾尼瓦尔', amt=1000),
        dict(date=D(2026, 3, 16), type='收入折让', party='乌什县宏顺建材', amt=400, _typed=dict(bk='商贸')),
    ]
    if not clean:
        tz += [dict(date=D(2026, 1, 16), type='往来抵账', party='道创公司', amt=10), dict(date=D(2026, 1, 17), type='乱写', party='道创公司', amt=10),
               dict(date=D(2026, 1, 18), type='备用金抵工资', party='道创公司', amt=10)]
    fp = [dict(date=D(2025, 10, 30), party='道创公司', dir='开出', amt=20000, no='001'),
          dict(date=D(2026, 1, 30), party='乌什县宏顺建材', dir='开出', amt=18000),
          dict(date=D(2025, 12, 30), party='五团捷威加气站', dir='收到', amt=15000)]
    if not clean:
        fp.append(dict(date=D(2026, 1, 30), party='道创公司', amt=100))
    qc = [dict(item='借款', amt=50000), dict(item='实收资本', amt=500000), dict(item='应交税费', amt=3000),
          dict(item='其他应收（没有往来单位的）', amt=2000), dict(item='其他应付（没有往来单位的）', amt=1000),
          dict(item='应付车款（开账前买车还没付清的）', amt=20000)]
    if not clean:
        qc.append(dict(item='乱写', amt=1))
    d.update(dw=dw, ry=ry, cl=cl, xl=xl, ly=ly, fy=fy, zj=zj, gz=gz, cg=cg, xs=xs, kc=kc, tz=tz, fp=fp, qc=qc)
    return d


SHEETS = [('dw', DW, DWc), ('ry', RY, RYc), ('cl', CLV, CLc), ('xl', XL, XLc), ('ly', LY, LYc), ('fy', FY, FYc), ('zj', ZJ, ZJc),
          ('gz', GZ, GZc), ('cg', CG, CGc), ('xs', XS, XSc), ('kc', KC, KCc), ('tz', TZ, TZc), ('fp', FP, FPc), ('qc', QC, QCc)]


def fill(wb, d):
    """write the fake ledger into the entry sheets (inputs; '_typed' values go over the light-green default formulas)"""
    jc = wb[JC]
    for k, v in d['settings'].items():
        jc[f'B{SET[k]}'] = v
    for i in range(ACC0, ACC1 + 1):
        for k in ('name', 'type', 'open', 'note'):
            jc[f'{ACCc[k]}{i}'] = None
    for i, (n_, t_, o_, note_) in enumerate(d['accounts']):
        r = ACC0 + i
        jc[f'{ACCc["name"]}{r}'] = n_
        jc[f'{ACCc["type"]}{r}'] = t_
        jc[f'{ACCc["open"]}{r}'] = o_
        jc[f'{ACCc["note"]}{r}'] = note_ or None
    for key, sheet, cmap in SHEETS:
        ws = wb[sheet]
        for i, row in enumerate(d[key]):
            r = R0 + i
            for k, v in row.items():
                if k.startswith('_'):
                    continue
                if v is not None:
                    ws[f'{cmap[k]}{r}'] = v
            for k, v in row.get('_typed', {}).items():
                ws[f'{cmap[k]}{r}'] = v
