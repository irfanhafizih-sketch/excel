"""Test data: the demo book of an industry plus rows that are wrong on purpose (every red / orange message of the core and inventory
tables), and the 首页 views the tests look at."""
import copy
import datetime as dt
from layout import *

d = dt.date


def _pick(b):
    """names from the demo book the wrong rows use (so the same rows work for every industry)"""
    acc = {}
    for a in b['accounts']:
        acc.setdefault(a[2], a[0])
    bank = acc.get('银行公户', b['accounts'][0][0])
    cash = acc.get('现金', bank)
    wx = acc.get('微信', cash)
    zfb = acc.get('支付宝', wx)
    exp = next(c[0] for c in b['categories'] if c[1] == '费用' and c[2] == '管理费用')
    emps = [u['name'] for u in b['units'] if u.get('type') == '员工']
    return dict(bank=bank, cash=cash, wx=wx, zfb=zfb, exp=exp, emp1=emps[0], emp2=emps[1] if len(emps) > 1 else emps[0])


def add_bad(b):
    b = copy.deepcopy(b)
    P = _pick(b)
    bank, cash, wx, zfb, exp = P['bank'], P['cash'], P['wx'], P['zfb'], P['exp']
    b['accounts'] = list(b['accounts']) + [(cash, 1, '现金', 100), ('备用金卡', '外地公司' if MULTI else 1, '银行公户', 0),
                                           ('零钱包', 1, '钱包', 'abc')]
    b['accounts'] = b['accounts'][:N_ACC]
    b['categories'] = list(b['categories']) + [(exp, '费用', '管理费用'), ('装修费', '费用', ''), ('返利收入', '其他收入', '管理费用'),
                                               ('预收定金', '收款', '销售费用'), ('杂项', '其它', ''), ('退款*', '付款', '')]
    cu = _cust(b)
    b['units'] = list(b['units']) + [
        {'name': cu, 'type': '客户'}, {'name': '临时客户', 'type': '路人'}, {'name': '散客甲', 'type': '客户', 'inv': '要'},
        {'name': '散客乙', 'type': '客户', 'term': '三十'}, {'name': '某某'}, {'type': '客户', 'ar0': 100},
        {'name': '欠款户', 'type': '客户', 'ar0': '一百'}, {'name': '老板', 'type': '股东'}, {'name': '双向单位', 'type': '客户兼供应商'}]
    if HAS_INV:
        b['units'].append({'name': '直播间', 'type': '客户', 'ch': '直播'})
        it = b['items']
        i1, i2 = it[0]['code'], it[1]['code']
        b['items'] = list(b['items']) + [
            {'code': 'X-01', 'name': it[2]['name']}, {'code': i1, 'name': '新款' + it[0]['name']},
            {'code': it[3]['name'], 'name': it[3]['name'] + '大号'},
            {'code': 'Z-99', 'name': '新品', 'q0_1': 5}, {'code': 'Z-98', 'name': '旧品', 'q0_1': 'abc'},
            {'code': 'Z-97', 'name': '停产品', 'stop': '是', 'sell': 100, 'buy': 60}, {'code': 'Z-96', 'spec': '大'}]
    R = b['rows']
    R['zj'] = list(R['zj']) + [
        dict(acc=cash, exp=50),
        dict(date='2026-13-01', acc=cash, exp=50),
        dict(date=d(2026, 5, 20), acc=cash, exp=50, cat=exp),
        dict(date=d(2026, 9, 3), acc=cash, inc=10, exp=10),
        dict(date=d(2026, 9, 3), acc='保险箱', exp=30, cat=exp),
        dict(date=d(2026, 9, 3), acc=cash, exp=60, memo='没写用途'),
        dict(date=d(2026, 9, 4), acc=cash, exp=70, cat='不存在类别'),
        dict(date=d(2026, 9, 4), acc=cash, inc=80, cat=_cat(b, '收款'), unit='路人甲'),
        dict(date=d(2026, 9, 5), acc=wx, inc=90, cat=_cat(b, '收款')),
        dict(date=d(2026, 9, 5), acc=wx, exp=100, cat=_cat(b, '内部转账')),
        dict(date=d(2026, 9, 6), acc=wx, exp=100, cat=_cat(b, '内部转账'), peer=wx),
        dict(date=d(2026, 9, 6), acc=wx, exp=100, cat=_cat(b, '内部转账'), peer='某卡'),
        dict(date=d(2026, 9, 7), acc=cash, exp=40, cat=exp, bmon=d(2026, 4, 1)),
        dict(date=d(2026, 9, 7), acc=cash, exp=40, cat=exp, bmon='九月'),
        dict(date=d(2026, 9, 9), acc=cash, exp=20, cat=exp, peer=wx),
        dict(date=d(2026, 9, 10), acc=cash, exp='abc'),
        dict(date=d(2026, 9, 11), acc=zfb, inc=300, unit=P['emp2'], memo='还借支'),
        dict(date=d(2026, 9, 11), acc=bank, exp=1000, unit=_sup(b)),
        dict(date=d(2026, 9, 12), acc=_card(b), exp=500, cat=exp),
        dict(date=d(2029, 8, 5), acc=cash, exp=10, cat=exp),
        dict(date=d(2026, 6, 2), acc=zfb, exp=50000, cat=exp),
        dict(date=d(2026, 9, 13), acc=wx, inc=200, cat=_cat(b, '其他收入'), bmon=d(2026, 10, 1)),
        dict(date=d(2026, 9, 13), acc=cash, exp=150, unit=P['emp1']),
        dict(date=d(2026, 9, 14), acc=bank, inc=5000, unit='老板'),
        dict(date=d(2026, 9, 15), acc=bank, exp=3000, unit='老板'),
        dict(date=d(2026, 9, 16), acc=bank, inc=600, unit='双向单位'),
        dict(date=d(2026, 9, 17), acc=bank, exp=400, unit='双向单位'),
        dict(date=d(2026, 9, 14), acc=cash, exp=30, cat='退款*'),
        dict(date=d(2026, 10, 9), acc=cash, exp=45, cat=exp, bmon=d(2026, 9, 1)),
    ]
    if HAS_FA:
        a1 = b['rows']['zc'][0]['code']
        R['zj'] += [dict(date=d(2026, 9, 8), acc=bank, exp=500, cat=_cat(b, '资产购置'), asset='ZC-999'),
                    dict(date=d(2026, 9, 8), acc=bank, exp=500, cat=_cat(b, '资产购置')),
                    dict(date=d(2026, 9, 9), acc=cash, exp=20, cat=exp, asset=a1)]
    if MULTI:
        R['zj'].append(dict(date=d(2026, 9, 10), acc=cash, exp=20, cat=exp, bco='外地公司'))
        R['zj'].append(dict(date=d(2026, 9, 10), acc=cash, exp=25, cat=exp, bco=_cos(b)[1]))
    su = _sup(b)
    R['fy'] = list(R['fy']) + [
        dict(date=d(2026, 9, 1), cat=exp, amt=300),
        dict(date=d(2026, 9, 1), unit=su, cat=_cat(b, '收款'), amt=300),
        dict(date=d(2026, 9, 1), unit=su, cat=exp, amt='x'),
        dict(date=d(2026, 9, 1), unit=su, cat=exp, amt=100, n=0),
        dict(date=d(2026, 9, 1), unit=su, cat=exp, amt=96000, n=48),
        dict(date=d(2026, 9, 1), unit='某人', cat=exp, amt=100),
        dict(unit=su, cat=exp, amt=50),
        dict(date=d(2026, 9, 2), unit=su, cat=_cat(b, '其他收入'), amt=15),
        dict(date=d(2026, 9, 2), unit=su, cat=exp, amt=200, bmon=d(2026, 11, 1), n=3),
    ]
    if MULTI:
        R['fy'].append(dict(date=d(2026, 9, 1), unit=su, cat=exp, amt=100, co='外地公司'))
        R['fy'].append(dict(date=d(2026, 9, 3), unit=su, cat=exp, amt=120, co=_cos(b)[1]))
    R['tz'] = list(R['tz']) + [
        dict(date=d(2026, 9, 1), unit=cu, type='其他', amt=10),
        dict(date=d(2026, 9, 1), unit=cu, type='销售折让抹零', amt=-5),
        dict(date=d(2026, 9, 1), type='坏账核销', amt=10),
        dict(date=d(2026, 9, 1), unit=cu, type='坏账核销', amt='x'),
    ]
    fp0 = next((r for r in R['fp'] if r.get('no')), None)
    R['fp'] = list(R['fp']) + ([dict(fp0)] if fp0 else []) + [
        dict(date=d(2026, 9, 1), dir='进项', unit=cu, no='880001', amt=100),
        dict(date=d(2026, 9, 1), dir='开出', unit=cu, amt=100),
        dict(date=d(2026, 9, 1), dir='开出', unit='无名', no='9988', amt=100),
        dict(dir='开出', unit=cu, no='9989', amt=10),
        dict(date=d(2026, 9, 2), dir='开出', unit=cu, no='9990', amt='x'),
    ]
    R['qc'] = list(R['qc']) + [
        dict(item='短期借款（我们借的）', amt=5000),
        dict(item='不知道', amt=10),
        dict(item='其他应收款', unit='没这人', amt=10),
        dict(item='待摊费用', amt='x'),
        dict(item='其他应付款', unit=su, amt=800),
        dict(item='应交税费（欠的税）', amt=1200),
    ]
    if HAS_FA:
        a1 = R['zc'][0]['code']
        R['zc'] = list(R['zc']) + [
            dict(code=a1, name='货架二', cat='办公家具', date=d(2026, 9, 1), cost=1000),
            dict(code='ZC-904', name='电脑', cost=3000),
            dict(code='ZC-905', name='空调', date=d(2026, 9, 1), cost=5000, rate=100),
            dict(code='ZC-906', name='叉车', date=d(2026, 9, 1), cost=20000, cat='叉车类'),
            dict(code='ZC-907', name='展柜', date=d(2026, 9, 1), cost=6000, cat='办公家具', use='仓储'),
            dict(code='ZC-908', name='打印机', date=d(2026, 9, 1), cost=2000, cat='电子设备', ddate=d(2026, 8, 1)),
            dict(name='小推车', cost=300),
        ][:ZC_T.n - len(R['zc'])]
    if HAS_INV:
        it = b['items']
        i1, i2 = it[0]['code'], it[1]['code']
        L1, L2 = b['lists']['loc'][0], b['lists']['loc'][1]
        wq = (lambda q: dict(gw=q, kw=0) if q is not None and not isinstance(q, str) else dict(gw=q)) if WEIGH else (lambda q: dict(qty=q))
        R['cg'] = list(R['cg']) + [
            dict(date=d(2026, 9, 2), item=i1, **wq(2)) if not HAS_SUPP else dict(date=d(2026, 9, 2), unit='', item=i1, **wq(2)),
            dict(date=d(2026, 9, 2), unit=su, item='NOPE', price=10, **wq(2)),
            dict(date=d(2026, 9, 2), unit=su, item=i1, **wq('two')),
            dict(date=d(2026, 9, 2), unit=su, **wq(3)),
            dict(date=d(2026, 9, 2), unit=su, item=i1, loc='车库', **wq(2)),
            dict(date=d(2026, 9, 2), unit=su, item=i1, inv='要', **wq(1)),
            dict(date=d(2026, 9, 2), unit=su, item='Z-97', **wq(2)),
            dict(date=d(2026, 9, 2), unit=su, amt='x'),
            dict(date=d(2026, 9, 2), unit=su, item='Z-99', **wq(5)),
        ]
        if WEIGH:
            R['cg'] += [dict(date=d(2026, 9, 3), unit=su, item=i1, gw=500, kw='半斤'),
                        dict(date=d(2026, 9, 3), unit=su, item=i1, qty=88, price=3),
                        dict(date=d(2026, 9, 3), item=i2, gw=300, kw=12, price=2.5)]
        if MULTI:
            R['cg'].append(dict(date=d(2026, 9, 2), unit=su, item=i1, co='外地公司', **wq(1)))
        R['xs'] = list(R['xs']) + [
            dict(date=d(2026, 9, 3), unit='不认识', item=i1, qty=1),
            dict(date=d(2026, 9, 3), ch='直播', item=i1, qty=1),
            dict(date=d(2026, 9, 3), item=i1, qty=1, loc='车库'),
            dict(date=d(2026, 9, 3), amt=15),
            dict(date=d(2026, 9, 3), unit=cu, item=i1, qty=-1, price=209),
            dict(date=d(2026, 9, 3), item='Z-97', qty=1),
            dict(date=d(2026, 9, 3), unit='直播间', item=i2, qty=2),
        ]
        R['kt'] = list(R['kt']) + [
            dict(date=d(2026, 9, 4), type='搬家', item=i1, qty=1),
            dict(date=d(2026, 9, 4), type='调拨', item=i1, qty=1, lf=L1, lt=L1),
            dict(date=d(2026, 9, 4), type='盘盈', item=i1, qty=1),
            dict(date=d(2026, 9, 4), type='盘亏', item=i1, qty=-1, lf=L1),
            dict(date=d(2026, 9, 4), type='报损', item=i1, qty=1, lf=L1, amt=100),
            dict(date=d(2026, 9, 4), type='其他入库', item=i2, qty=2, lt=L2),
            dict(date=d(2026, 9, 4), type='盘盈', item=i2, qty=1, lt=L2, amt=120),
            dict(date=d(2026, 9, 4), type='其他出库', item=i2, qty=1, lf=L2),
            dict(date=d(2026, 9, 4), type='盘亏', item='NOPE', qty=1, lf=L2),
        ]
        if KT_EXTRA:
            R['kt'] += [dict(date=d(2026, 9, 5), type=KT_EXTRA[0], item=i2, qty=3, lf=L2),
                        dict(date=d(2026, 9, 5), type=KT_EXTRA[0], item=i2, qty=3),
                        dict(date=d(2026, 9, 5), type=KT_EXTRA[0], item=i2, qty=3, lf=L2, amt=9)]
        if MULTI:
            R['kt'].append(dict(date=d(2026, 9, 4), type='盘亏', item=i2, qty=1, lf=L2, co='外地公司'))
    if HAS_PROD:
        it = b['items']
        mat = next(x['code'] for x in it if x.get('kind') == '原料')
        pk = next((x['code'] for x in it if x.get('kind') == '包材'), mat)
        prod = next(x['code'] for x in it if x.get('kind') == '产品')
        b['items'] += [{'code': 'Z-95', 'name': '半成品料体', 'kind': '半成品'}, {'code': 'Z-94', 'name': '赠品套装', 'kind': '产品', 'coef': 0},
                       {'code': 'Z-93', 'name': '试用装', 'kind': '产品', 'coef': '一'}]
        R['sc'] = list(R.get('sc', [])) + [
            dict(type='领料', item=mat, qty=5),
            dict(date=d(2026, 9, 7), type='报废', item=mat, qty=5),
            dict(date=d(2026, 9, 7), type='领料', qty=5),
            dict(date=d(2026, 9, 7), type='领料', item='NOPE', qty=5),
            dict(date=d(2026, 9, 7), type='领料', item=mat, qty=-3),
            dict(date=d(2026, 9, 7), type='领料', item=mat, qty='五'),
            dict(date=d(2026, 9, 7), type='领料', item=mat, qty=2, loc='车库'),
            dict(date=d(2026, 9, 7), type='产出', item=mat, qty=2),
            dict(date=d(2026, 9, 7), type='领料', item=prod, qty=2),
            dict(date=d(2026, 9, 7), type='产出', item=prod, qty=10, coef=0),
            dict(date=d(2026, 9, 7), type='产出', item=prod, qty=10, coef='abc'),
            dict(date=d(2026, 5, 7), type='领料', item=mat, qty=1),
            dict(date=d(2026, 9, 7), type='退料', item=pk, qty=3),
            dict(date=d(2026, 9, 7), type='产出', item=prod, qty=20, coef=2, batch='T-01'),
            dict(date=d(2026, 9, 7), type='领料', item='Z-95', qty=1),
            dict(date=d(2026, 9, 8), type='产出', item='Z-94', qty=1),
            dict(date=d(2029, 9, 7), type='领料', item=mat, qty=1),
            dict(date=d(2027, 2, 10), type='领料', item=mat, qty=1.5, batch='T-02'),
            dict(date=d(2027, 2, 11), type='领料', item=pk, qty=40, batch='T-02'),
            dict(date=d(2027, 3, 3), type='产出', item=prod, qty=40, batch='T-02'),
        ]
    if HAS_PROJ:
        _bad_proj(b, cu, su)
    if HAS_SVC:
        _bad_svc(b, cu)
    if HAS_STORE:
        _bad_st(b, cu)
    if YIELD:
        _bad_yield(b)
    if DISC or QUOTE:
        _bad_price(b)
    return b


def _bad_yield(b):
    """出成率: items with the yield columns filled wrong, batches written with other cases / spaces, a batch over two months, a batch
    with only a 退料 (not listed)"""
    it = b['items']
    main = next(x['code'] for x in it if x.get('cat') in YIELD['main'])
    prod = next(x['code'] for x in it if x.get('kind') == '产品' and x.get('kgu'))
    bulk = next(x['code'] for x in it if x.get('kind') == '产品' and x.get('unit') == '公斤' and x.get('cat') not in YIELD['skip'])
    pk = next(x['code'] for x in it if x.get('kind') == '包材')
    oil = YIELD['oil'][0]
    b['items'] += [
        {'code': 'Y-01', 'name': '冻鸡翅', 'unit': '斤', 'kind': '原料', 'cat': YIELD['main'][0], 'ystd': 0.9},
        {'code': 'Y-02', 'name': '菜籽油', 'unit': 'KG', 'kind': '原料', 'cat': oil, 'ytype': '油'},
        {'code': 'Y-03', 'name': '礼盒凤爪', 'unit': '盒', 'kind': '产品', 'cat': '凤爪成品'},
        {'code': 'Y-04', 'name': '小袋凤爪', 'unit': '袋', 'kind': '产品', 'kgu': '两百克', 'ystd': 85},
        {'code': 'Y-05', 'name': '散装鸭掌', 'unit': '公斤', 'kind': '产品', 'cat': '鸭货成品', 'ytype': '主料'},
        {'code': 'Y-06', 'name': '香辣鸡爪', 'unit': '袋', 'kind': '产品', 'kgu': 0.2, 'ystd': 0.7, 'ytype': '产出'},
        {'code': 'Y-07', 'name': '花椒', 'unit': '公斤', 'kind': '原料', 'cat': '调味料', 'ytype': '用油'},
    ]
    R = b['rows']
    R['sc'] = list(R.get('sc', [])) + [
        dict(date=d(2026, 12, 8), type='领料', item='Y-01', qty=200, batch='fz-test'),
        dict(date=d(2026, 12, 8), type='领料', item='Y-02', qty=10, batch='FZ-TEST'),
        dict(date=d(2026, 12, 8), type='领料', item='Y-07', qty=2, batch='FZ-TEST'),
        dict(date=d(2026, 12, 9), type='产出', item='Y-03', qty=50, batch=' FZ-TEST '),
        dict(date=d(2026, 12, 9), type='产出', item='Y-04', qty=100, batch='FZ-TEST'),
        dict(date=d(2026, 12, 9), type='产出', item=prod, qty=320, batch='fz-test'),
        dict(date=d(2026, 12, 9), type='产出', item='Y-05', qty=30, batch='FZ-TEST'),
        dict(date=d(2026, 12, 10), type='退料', item='Y-01', qty=20, batch='FZ-TEST'),
        dict(date=d(2026, 11, 28), type='领料', item=main, qty=50, batch='KY-1130'),
        dict(date=d(2026, 12, 2), type='产出', item=bulk, qty=40, batch='KY-1130'),
        dict(date=d(2026, 12, 2), type='产出', item='Y-06', qty=150, batch='KY-1130'),
        dict(date=d(2026, 12, 31), type='退料', item=pk, qty=5, batch='TL-ONLY'),
        dict(date=d(2026, 12, 12), type='领料', item=main, qty=60, batch='JY*1'),
        dict(date=d(2026, 12, 12), type='产出', item=prod, qty=200, batch='JY*1'),
    ]


def _bad_price(b):
    """下浮率 written in different ways; 报价表 rows filled wrong, a second quote on the same day, a quote after the sales"""
    it = b['items']
    i1, i2 = it[0]['code'], it[1]['code']
    if DISC:
        b['units'] += [{'name': '打折客户', 'type': '客户', 'disc': '8%'}, {'name': '打折客户二', 'type': '客户', 'disc': 5},
                       {'name': '折扣写错', 'type': '客户', 'disc': '八折'}, {'name': '打零点几折', 'type': '客户', 'disc': 0.035}]
    R = b['rows']
    R['xs'] = list(R['xs']) + [
        dict(date=d(2026, 10, 14), unit='打折客户', item=i1, qty=10),
        dict(date=d(2026, 10, 14), unit='打折客户二', item=i2, qty=10),
        dict(date=d(2026, 10, 14), unit='折扣写错', item=i1, qty=10),
        dict(date=d(2026, 10, 14), unit='打零点几折', item=i1, qty=3.5),
        dict(date=d(2026, 10, 14), unit='打折客户', item=i1, qty=10, price=2.88),
        dict(date=d(2026, 10, 14), unit='打折客户', item=i1, qty=10, amt=30),
        dict(date=d(2026, 12, 31), unit='打折客户', item='Z-97', qty=1),
    ]
    if QUOTE:
        q0 = next((q for q in R.get('bj', [])), None)
        R['bj'] = list(R.get('bj', [])) + [
            dict(item=i1, price=3),
            dict(date='明天', item=i1, price=3),
            dict(date=d(2026, 9, 1), price=3),
            dict(date=d(2026, 9, 1), item='NOPE', price=3),
            dict(date=d(2026, 9, 1), item=i1, price='三块'),
            dict(date=d(2026, 9, 1), item=i1, price=-1),
            dict(date=d(2027, 3, 1), item=i1, price=99),
            dict(date=d(2025, 12, 1), item=i2, price=1.11),
        ] + ([dict(date=q0['date'], item=q0['item'], price=9.99)] if q0 else [])


def _bad_st(b, cu):
    R = b['rows']
    cu2 = next(u['name'] for u in b['units'] if u.get('type') == '客户' and u['name'] != cu)
    b['units'].append({'name': '冷库散户', 'type': '客户', 'sprice': '三块', 'mprice': 20})
    loc2 = b['lists']['sloc'][1]
    R['st'] = list(R.get('st', [])) + [
        dict(unit=cu, goods='冻品', type='入库', qty=5),
        dict(date='2026-13-01', unit=cu, goods='冻品', type='入库', qty=5),
        dict(date=d(2026, 5, 20), unit=cu, goods='冻品', type='入库', qty=5),
        dict(date=d(2029, 9, 1), unit=cu, goods='冻品', type='入库', qty=5),
        dict(date=d(2026, 9, 6), unit=cu, goods='冻品', type='移库', qty=5),
        dict(date=d(2026, 9, 6), goods='冻品', type='入库', qty=5),
        dict(date=d(2026, 9, 6), unit='路人戊', goods='冻品', type='入库', qty=5),
        dict(date=d(2026, 9, 6), unit=cu, type='入库', qty=5),
        dict(date=d(2026, 9, 6), unit=cu, goods='冻品*', type='入库', qty=5),
        dict(date=d(2026, 9, 6), unit=cu, goods='冻品', type='入库', qty='五吨'),
        dict(date=d(2026, 9, 6), unit=cu, goods='冻品', type='出库', qty=-2),
        dict(date=d(2026, 9, 6), unit=cu, goods='冻品', type='入库', qty=3, sloc='地下室'),
        dict(date=d(2026, 9, 10), type='期初在库', unit=cu, goods='冻品', qty=4),
        dict(type='期初在库', unit=cu2, goods='冻鸡', qty=2.5),
        dict(date='上个月', type='期初在库', unit=cu2, goods='冻鸭', qty=1.5),
        dict(date=d(2026, 9, 15), unit=cu, goods='冻品', type='出库', qty=50),
        dict(date=d(2026, 10, 3), unit=cu, goods='冻品', type='入库', qty=7.5, sloc=loc2, pieces=300, plate='粤A·00001'),
        dict(date=d(2026, 10, 31), unit=cu, goods='冻品', type='出库', qty=2),
    ]
    R['sv'] = list(R.get('sv', [])) + [
        dict(date=d(2026, 10, 31), ch='仓储费', unit=cu, no='CC-T1'),
        dict(date=d(2026, 10, 31), ch='装卸费', unit=cu, no='ZX-T1'),
        dict(date=d(2026, 10, 31), ch='仓储费', unit=cu, price=1.5, no='CC-T2'),
        dict(date=d(2026, 11, 30), ch='装卸费', unit=cu, qty=9, no='ZX-T2'),
        dict(date=d(2026, 11, 30), ch='仓储费', unit='冷库散户', no='CC-T3'),
    ]


def _bad_svc(b, cu):
    R = b['rows']
    ch2 = b['lists']['ch'][1] if len(b['lists']['ch']) > 1 else b['lists']['ch'][0]
    R['sv'] = list(R.get('sv', [])) + [
        dict(unit=cu, qty=1, price=100),
        dict(date='2026-13-01', unit=cu, qty=1, price=100),
        dict(date=d(2026, 5, 20), unit=cu, qty=1, price=100),
        dict(date=d(2029, 9, 1), unit=cu, qty=1, price=100),
        dict(date=d(2026, 9, 30), qty=1, price=100),
        dict(date=d(2026, 9, 30), unit='路人丁', qty=1, price=100),
        dict(date=d(2026, 9, 30), unit=cu, ch='直播带货', qty=1, price=100),
        dict(date=d(2026, 9, 30), unit=cu, qty='两', price=100),
        dict(date=d(2026, 9, 30), unit=cu, amt='x'),
        dict(date=d(2026, 9, 30), unit=cu),
        dict(date=d(2026, 9, 30), unit=cu, qty=2, price=50, inv='要'),
        dict(date=d(2026, 9, 30), unit=cu, amt=800, content='补收服务费', no='BS-01'),
        dict(date=d(2026, 10, 31), unit=cu, ch=ch2, qty=3, price=120.5, inv='是', no='BS-02'),
    ]
    if MULTI:
        R['sv'].append(dict(date=d(2026, 9, 30), unit=cu, qty=1, price=100, co='外地公司'))


def _bad_proj(b, cu, su):
    R = b['rows']
    P = b.setdefault('projects', [])
    p0 = P[0]
    live = next(p for p in P if not p.get('ddate') or p['ddate'] > d(2026, 10, 1))
    pc = next(c[0] for c in b['categories'] if c[2] == '项目成本')
    exp = next(c[0] for c in b['categories'] if c[1] == '费用' and c[2] == '管理费用')
    P += [
        dict(name='没编号的项目', unit=cu, amt=1000),
        dict(code=p0['code'], name='编号重复的项目', unit=cu, amt=1000),
        dict(code='XM-B03', name=p0['name'], unit=cu, amt=1000),
        dict(code=P[1]['name'], name='编号撞名的项目', unit=cu, amt=1000),
        dict(code='XM-B05', name='没客户的项目', amt=1000),
        dict(code='XM-B06', name='客户不在的项目', unit='路人丙', amt=1000),
        dict(code='XM-B07', name='收入项目不对的项目', unit=cu, ch='直播', amt=1000),
        dict(code='XM-B08', name='金额不对的项目', unit=cu, amt='八千'),
        dict(code='XM-B09', name='增减不对的项目', unit=cu, amt=1000, chg='加五百'),
        dict(code='XM-B10', name='交付日期不对的项目', unit=cu, amt=1000, ddate='2026-13-40'),
        dict(code='XM-B11', name='签订日期不对的项目', unit=cu, amt=1000, sdate='上个月'),
        dict(code='XM-B12', name='开账前交付的项目', unit=cu, amt=1000, ddate=d(2026, 5, 20)),
        dict(code='XM-B13', name='太晚交付的项目', unit=cu, amt=1000, ddate=d(2029, 9, 1)),
        dict(code='XM*14', name='星号项目', unit=cu, amt=1000),
        dict(code='XM-B15', name='先交付后签的项目', unit=cu, amt=5000, sdate=d(2026, 9, 20), ddate=d(2026, 9, 10), c0=400),
        dict(code='XM-B16', name='开账前收得多的项目', unit=cu, amt=3000, r0=5000),
    ]
    if MULTI:
        P.append(dict(code='XM-B17', name='公司不对的项目', unit=cu, amt=1000, co='外地公司'))
    P[:] = P[:PJ_T.n]
    bank = next(a[0] for a in b['accounts'] if a[2] == '银行公户')
    cash = next((a[0] for a in b['accounts'] if a[2] == '现金'), bank)
    sk = next(c[0] for c in b['categories'] if c[1] == '收款')
    fk = next(c[0] for c in b['categories'] if c[1] == '付款')
    oi = next(c[0] for c in b['categories'] if c[1] == '其他收入')
    R['zj'] = list(R['zj']) + [
        dict(date=d(2026, 9, 20), acc=cash, exp=120, cat=pc, proj='没有这个项目'),
        dict(date=d(2026, 9, 20), acc=cash, exp=80, cat=exp, proj=live['code']),
        dict(date=d(2026, 9, 21), acc=bank, exp=500, cat=fk, unit=su, proj=live['code']),
        dict(date=d(2026, 9, 21), acc=bank, inc=900, cat=sk, unit=cu, proj=live['code']),
        dict(date=d(2026, 9, 22), acc=cash, exp=60, cat=pc, proj=live['name']),
        dict(date=d(2026, 9, 22), acc=cash, exp=70, cat=pc, proj='XM-B05'),
        dict(date=d(2026, 10, 5), acc=cash, exp=300, cat=pc, proj='XM-B15'),
        dict(date=d(2026, 10, 6), acc=cash, exp=90, cat=pc, proj='XM-B16', bmon=d(2026, 9, 1)),
        dict(date=d(2026, 10, 7), acc=bank, inc=700, cat=sk, unit=cu, proj='XM-B15'),
    ]
    R['fy'] = list(R['fy']) + [
        dict(date=d(2026, 9, 21), unit=su, cat=pc, amt=150, proj='没有这个项目'),
        dict(date=d(2026, 9, 21), unit=su, cat=pc, amt=150, proj=live['code'], n=3),
        dict(date=d(2026, 9, 21), unit=su, cat=oi, amt=20, proj=live['code']),
        dict(date=d(2026, 9, 22), unit=su, cat=pc, amt=260, proj=live['code'], n=1),
        dict(date=d(2026, 9, 23), unit=su, cat=pc, amt=110, proj='XM-B15', bmon=d(2026, 8, 1)),
    ]
    if HAS_INV:
        it = b['items']
        i1, i2 = it[0]['code'], it[1]['code']
        L1, L2 = b['lists']['loc'][0], b['lists']['loc'][1]
        R['cg'] = list(R['cg']) + [
            dict(date=d(2026, 9, 22), unit=su, item=i1, qty=1, price=50, proj='没有这个项目'),
            dict(date=d(2026, 9, 22), unit=su, amt=300, proj=live['code']),
            dict(date=d(2026, 9, 22), unit=su, item=i2, qty=2, price=30, proj=live['name']),
            dict(date=d(2026, 11, 3), unit=su, item=i2, qty=1, price=40, proj='XM-B15'),
        ]
        R['kt'] = list(R['kt']) + [
            dict(date=d(2026, 9, 23), type='领用', item=i1, qty=1, lf=L1, proj='没有这个项目'),
            dict(date=d(2026, 9, 23), type='盘亏', item=i2, qty=1, lf=L2, proj=live['code']),
            dict(date=d(2026, 9, 23), type='领用', item=i2, qty=1, lf=L2, proj=live['code']),
            dict(date=d(2026, 12, 2), type='领用', item=i1, qty=1, lf=L1, proj='XM-B15'),
        ]


def _cos(b):
    return list(b.get('companies') or COMPANIES)


def _cat(b, ty):
    return next(c[0] for c in b['categories'] if c[1] == ty)


def _sup(b):
    return next(u['name'] for u in b['units'] if u.get('type') == '供应商')


def _cust(b):
    return next(u['name'] for u in b['units'] if u.get('type') == '客户' and u['name'] != b['settings'].get('retail'))


def _card(b):
    return next((a[0] for a in b['accounts'] if a[2] == '个人卡'), b['accounts'][0][0])


def views(b):
    cu, su = _cust(b), _sup(b)
    co2 = _cos(b)[1] if MULTI else None
    return [dict(name='V1', year=None, month=None, co=None, dz=(cu, None, None)),
            dict(name='V2', year=2026, month=8, co=co2, dz=(su, d(2026, 7, 1), d(2026, 9, 30))),
            dict(name='V3', year=2026, month=5, co=None, dz=(cu, None, None)),
            dict(name='V4', year=2027, month=3, co=_cos(b)[0] if MULTI else None, dz=(su, d(2026, 8, 1), None))]
