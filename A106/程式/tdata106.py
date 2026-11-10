"""Made-up books for test106.py / 示范 (假资料, not the client's): 开账 2025-10-01, data 2025-10 .. 2026-03.
Four companies (甲贸易 一般纳税人, 乙电商 小规模, 丙商行 个体户, 丁控股 with no store), two warehouses (主仓 of 甲, 乙仓 of 乙), eight stores
(天猫, 京东, 抖音, 拼多多, 闲鱼, 线下批发, 快手 opened 2026-01 with another company's wallet, a closed 淘宝 store), monthly and daily sales
summaries with quantities by category, platform bills (one month missing → 超期), purchases (a return, an amount-only row), stock
adjustments, money in eleven accounts (wallet withdrawals, transfers between companies, payments from another company's account,
a private card that goes negative), statement checks, openings and invoices; rows typed wrong are added unless CLEAN."""
import datetime as dt
from layout106 import *

D = dt.date
OPEN = D(2025, 10, 1)
TITLE = '示范电商（假资料）'
MONTHS = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3)]
CLEAN = [False]


def mend(y, m):
    return D(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)


COS = [('甲贸易', '示范甲贸易有限公司', '一般纳税人', None), ('乙电商', '示范乙电子商务有限公司', '小规模纳税人', None),
       ('丙商行', '示范丙商行', '个体户', None), ('丁控股', '示范丁控股有限公司', None, '没有店铺：费用分不到店铺')]
WHS = [('主仓', '甲贸易', '甲贸易的仓库，丙商行的店也从这里发货'), ('乙仓', '乙电商', None)]
ACCS = [  # name, company, type, open, no, note
    ('甲基本户', '甲贸易', '公户', 200000, '6222 0000 0001', None), ('甲天猫支付宝', '甲贸易', '支付宝', 15000, None, None),
    ('甲京东钱包', '甲贸易', '平台钱包', 0, None, None), ('乙基本户', '乙电商', '公户', 80000, '6222 0000 0002', None),
    ('乙抖音钱包', '乙电商', '平台钱包', 5000, None, None), ('乙拼多多钱包', '乙电商', '平台钱包', 0, None, None),
    ('丙支付宝', '丙商行', '支付宝', 0, None, '闲鱼、快手店都结算到这里'), ('老板私卡', '甲贸易', '私户', 0, None, '老板个人卡替公司付钱'),
    ('现金', '甲贸易', '现金', 2000, None, None), ('丁基本户', '丁控股', '公户', 50000, None, None), ('丙银行卡', '丙商行', '公户', 0, None, None)]
SKUS = [('床品四件套', '套'), ('枕芯', '个'), ('夏凉被', '条'), ('毛巾', '条'), ('赠品', '个')]
STORES = [  # name, company, platform, wallet, warehouse, rate, cycle, weight, open date, state, r0, d0
    dict(name='甲·天猫旗舰店', co='甲贸易', plat='天猫', wallet='甲天猫支付宝', wh='主仓', weight=3, r0=30000, d0=50000),
    dict(name='甲·京东店', co='甲贸易', plat='京东', wallet='甲京东钱包', wh='主仓', rate=0.08, cyc=15, weight=2, d0=30000),
    dict(name='乙·抖音小店', co='乙电商', plat='抖音', wallet='乙抖音钱包', wh='乙仓', weight=2, r0=8000),
    dict(name='乙·拼多多店', co='乙电商', plat='拼多多', wallet='乙拼多多钱包', wh='乙仓', rate='0.6%', cyc=10, weight=1),
    dict(name='丙·闲鱼店', co='丙商行', plat='闲鱼', wallet='丙支付宝', wh='主仓', weight=1),
    dict(name='丙·线下批发', co='丙商行', plat='线下批发', wh='主仓', cyc=30),
    dict(name='乙·快手店', co='乙电商', plat='快手', wallet='丙支付宝', wh='乙仓', opend=D(2026, 1, 5)),
    dict(name='甲·老店', co='甲贸易', plat='淘宝', state='停用', note='去年关了'),
]
STORES_BAD = [dict(name='坏店铺', co='甲贸易', plat='亚马逊', hint='平台不在【基础资料】③ 平台'),
              dict(name='甲·京东店', co='甲贸易', plat='京东', hint='店铺名称重复')]
PARTIES = [  # name, type, default company, need invoice
    ('南通家纺厂', '供应商', '甲贸易', None), ('义乌毛巾厂', '供应商', '乙电商', '否'), ('示范快递', '快递物流', '甲贸易', None),
    ('张老板', '股东', None, None), ('李员工', '员工', '甲贸易', None), ('小额贷款公司', '借款方', '乙电商', None),
    ('宁波枕芯厂', '供应商', None, None), ('房东王', '其他', '丁控股', None)]
PARTIES_BAD = [('没类型的单位', None, None, None, '类型没选')]
OPENINGS = [  # item, company, party, amount
    ('应付账款', '甲贸易', '南通家纺厂', 40000), ('应付账款', '乙电商', '义乌毛巾厂', -5000), ('其他往来', '甲贸易', '李员工', 3000),
    ('短期借款', '乙电商', '小额贷款公司', 50000), ('店铺费用', '甲贸易', None, 6000), ('店铺费用', '乙电商', None, -2000),
    ('内部往来', '甲贸易', None, 10000), ('内部往来', '丙商行', None, -10000),
    ('实收资本', '甲贸易', None, 300000), ('实收资本', '乙电商', None, 100000), ('实收资本', '丙商行', None, 10000),
    ('实收资本', '丁控股', None, 50000)]
OPENINGS_BAD = [dict(item='应付账款', co='甲贸易', party=None, amt=100, hint='应付账款、其他往来要选往来单位'),
                dict(item='利润', co='甲贸易', party=None, amt=100, hint='项目只选')]


def xs_rows():
    rows = []
    for k, (y, m) in enumerate(MONTHS):
        d = mend(y, m)
        if (y, m) != (2026, 3):
            rows.append(dict(date=d, store='甲·天猫旗舰店', orders=900 + 50 * k, pcs=280 + 20 * k, gmv=90000 + 5000 * k, disc=2000, refund=3000,
                             ad=4000, ship=1800 + 100 * k, oth=300, cat='床品四件套', qout=260 + 20 * k, qret=12))
        else:
            for dd, g in ((5, 33000), (15, 37000), (25, 42000)):
                rows.append(dict(date=D(2026, 3, dd), store='甲·天猫旗舰店', orders=300, pcs=95, gmv=g, disc=700, refund=900, ad=1500,
                                 ship=650, oth=100, cat='床品四件套', qout=95, qret=4, note='按天记的'))
        rows.append(dict(date=d, store='甲·天猫旗舰店', gmv=15000 + 500 * k, refund=200, cat='枕芯', qout=300 + 10 * k, qret=5))
        if k >= 1:
            r = dict(date=d, store='甲·京东店', orders=300, gmv=45000 + 1000 * k, disc=1000, refund=1500, ship=700, cat='床品四件套',
                     qout=120 + 5 * k, qret=3)
            if (y, m) == (2025, 12):
                r['fee'] = 3300
                r['note'] = '平台实际扣的'
            rows.append(r)
        rows.append(dict(date=d, store='乙·抖音小店', orders=700, gmv=40000 + 2000 * k, disc=3000, refund=4000, ad=6000, ship=1500, oth=200,
                         cat='夏凉被', qout=150 + 10 * k, qret=10))
        rows.append(dict(date=d, store='乙·抖音小店', gmv=6000, refund=300, cat='毛巾', qout=400, qret=0))
        rows.append(dict(date=d, store='乙·拼多多店', orders=1200, gmv=20000 + 1500 * k, refund=600, ad=1200, ship=900, cat='毛巾',
                         qout=1000 + 50 * k, qret=20))
        if k >= 1:
            rows.append(dict(date=d, store='丙·闲鱼店', orders=60, gmv=5000, cat='枕芯', qout=80, qret=0))
        if (y, m) in ((2025, 12), (2026, 2), (2026, 3)):
            rows.append(dict(date=d, store='丙·线下批发', gmv=28000, cat='床品四件套', qout=100, note='批发给示范客户'))
        if k >= 3:
            rows.append(dict(date=d, store='乙·快手店', orders=150, gmv=12000, refund=500, ad=800, ship=400, cat='夏凉被', qout=40, qret=2))
    rows.append(dict(date=D(2026, 1, 31), store='甲·天猫旗舰店', cat='赠品', qout=50, note='送的赠品，只记数量'))
    return rows


XS_BAD = [dict(date=D(2025, 9, 30), store='甲·天猫旗舰店', gmv=1000, hint='（开账以前的'),
          dict(date=D(2026, 1, 31), store='不存在的店', gmv=1000, hint='店铺不在【店铺】表'),
          dict(date=D(2026, 1, 31), store='甲·天猫旗舰店', qout=10, hint='有出库数量要选商品类别'),
          dict(date=D(2026, 1, 31), store='甲·天猫旗舰店', gmv='一千', hint='金额、数量要填数字'),
          dict(date=D(2026, 1, 31), store='坏店铺', gmv=100, hint='【店铺】表这家店那一行有问题'),
          dict(date=D(2026, 2, 28), store='丙·线下批发', gmv=100, disc=200, hint='注意：优惠、退款比销售额还多'),
          dict(date=D(2025, 10, 31), store='甲·老店', gmv=500, hint='注意：这家店已经停用'),
          dict(date=D(2025, 12, 31), store='乙·快手店', gmv=100, hint='注意：日期早于这家店的开店日期')]


def zd_rows():
    """bills: 结算 in month k = net sales of month k-1 (and the 期初未结算); fees as accrued (京东 one month different)"""
    out = []
    rate = {'甲·天猫旗舰店': 0.05, '甲·京东店': 0.08, '乙·抖音小店': 0.05, '乙·拼多多店': 0.006, '丙·闲鱼店': 0.01, '乙·快手店': 0.05}
    sales = {}
    for r in xs_rows():
        if r['store'] in rate and isinstance(r.get('gmv'), (int, float)) and r['date'] >= OPEN and 'hint' not in r:
            key = (r['store'], r['date'].year, r['date'].month)
            net = r.get('gmv', 0) - r.get('disc', 0) - r.get('refund', 0)
            fee = r['fee'] if 'fee' in r else round(net * rate[r['store']], 2)
            a, b = sales.get(key, (0, 0))
            sales[key] = (round(a + net, 2), round(b + fee, 2))
    for k, (y, m) in enumerate(MONTHS):
        d = D(y, m, 12)
        for st in rate:
            if st == '乙·拼多多店' and (y, m) == (2026, 2):
                continue                                                      # Feb bill missing → 超期 at Feb end
            py, pm = MONTHS[k - 1] if k else (2025, 9)
            net, fee = sales.get((st, py, pm), (0, 0))
            if st == '乙·拼多多店' and (y, m) == (2026, 3):
                n2, f2 = sales.get((st, 2026, 1), (0, 0))
                net, fee = round(net + n2, 2), round(fee + f2, 2)
            if k == 0 and st == '甲·天猫旗舰店':
                net += 30000
            if k == 0 and st == '乙·抖音小店':
                net += 8000
            if net == 0 and fee == 0:
                continue
            if st == '甲·京东店' and (y, m) == (2026, 1):
                fee = 3500                                                    # 实际扣的跟记的不一样
            row = dict(date=d, store=st, settle=net, pfee=fee)
            if st == '甲·天猫旗舰店':
                row['refund'] = 400                                           # 结算以后又退的：结算货款里含这 400
                row['settle'] = round(net + 400, 2)
                if (y, m) == (2026, 1):
                    row['pinc'] = 500
            if st == '乙·拼多多店':
                row['adpay'] = 1200 * (2 if (y, m) == (2026, 3) else 1)
            if st == '乙·抖音小店' and k == 0:
                row['dep'] = 2000
            if st == '乙·抖音小店' and (y, m) == (2025, 12):
                row['pen'] = 200
            if st == '甲·京东店' and (y, m) == (2026, 3):
                row['dep'] = -5000
            out.append(row)
    out.append(dict(date=D(2026, 3, 20), store='甲·天猫旗舰店', settle=31400, pfee=1570, note='3 月 5 日那天的结算'))
    return out


ZD_BAD = [dict(date=D(2026, 2, 12), store='丙·线下批发', settle=100, hint='这家店没设结算账户'),
          dict(date=D(2026, 2, 12), store='甲·天猫旗舰店', hint='没填金额', note='只写了备注')]


def cg_rows():
    rows = []
    for k, (y, m) in enumerate(MONTHS):
        d = D(y, m, 8)
        rows.append(dict(date=d, wh='主仓', sup='南通家纺厂', cat='床品四件套', qty=400, amt=82000 + 1000 * k))
        rows.append(dict(date=d, wh='乙仓', sup='义乌毛巾厂', cat='毛巾', qty=1500, amt=15000))
        rows.append(dict(date=d, wh='乙仓', sup='南通家纺厂', cat='夏凉被', qty=200, amt=16400 + 200 * k))
        if k in (1, 3, 5):
            rows.append(dict(date=d, wh='主仓', sup='宁波枕芯厂', cat='枕芯', qty=600, amt=18600))
    rows.append(dict(date=D(2025, 12, 20), wh=None, sup='南通家纺厂', cat='赠品', qty=200, amt=1000, note='仓库空着＝第一个仓库'))
    rows.append(dict(date=D(2026, 1, 15), wh='主仓', sup='南通家纺厂', cat='床品四件套', qty=-20, amt=-4100, note='退货'))
    rows.append(dict(date=D(2026, 2, 10), wh='主仓', sup='示范快递', cat='床品四件套', amt=800, hint='注意：只有金额没有数量',
                     note='进货运费只填金额'))
    return rows


CG_BAD = [dict(date=D(2026, 1, 9), wh='主仓', sup='不认识的厂', cat='枕芯', qty=1, amt=10, hint='供应商不在【往来单位】表'),
          dict(date=D(2026, 1, 9), wh='主仓', sup='南通家纺厂', qty=1, amt=10, hint='没填商品类别')]
KC_ROWS = [dict(wh='主仓', cat='床品四件套', type='期初', qty=500, amt=100000), dict(wh='主仓', cat='枕芯', type='期初', qty=1000, amt=30000),
           dict(wh='乙仓', cat='毛巾', type='期初', qty=2000, amt=20000), dict(wh='乙仓', cat='夏凉被', type='期初', qty=300, amt=24000),
           dict(date=D(2025, 12, 31), wh='主仓', cat='枕芯', type='盘亏', qty=10, note='月底盘点少了'),
           dict(date=D(2026, 2, 20), wh='乙仓', cat='毛巾', type='报损', qty=20, amt=150),
           dict(date=D(2026, 3, 31), wh='主仓', cat='床品四件套', type='盘盈', qty=2),
           dict(date=D(2026, 1, 20), wh='主仓', cat='赠品', type='其他', qty=-5, amt=-25, note='样品拿走'),
           dict(date=D(2025, 10, 1), wh='乙仓', cat='毛巾', type='期初', qty=100, amt=1000, hint='（期初：日期不用填')]
KC_BAD = [dict(date=D(2026, 1, 5), wh='主仓', cat='枕芯', qty=1, hint='类型没选'),
          dict(wh='主仓', cat='枕芯', type='期初', qty=5, hint='期初要填金额')]


def z(date, memo, inc=None, out=None, acct=None, store=None, party=None, peer=None, hint=None, **kw):
    r = dict(date=date, memo=memo, inc=inc, out=out, acct=acct, store=store, party=party, peer=peer, hint=hint)
    r.update(kw)                       # cat / gco typed over the light-green default
    return r


WALLETS = [  # wallet, bank, day of the month, memo
    ('甲天猫支付宝', '甲基本户', 15, '天猫钱包提现'), ('甲京东钱包', '甲基本户', 15, '京东钱包提现'), ('乙抖音钱包', '乙基本户', 16, '抖音钱包提现'),
    ('乙拼多多钱包', '乙基本户', 16, '拼多多钱包提现'), ('丙支付宝', '丙银行卡', 18, '闲鱼、快手提现')]
KEEP = 3000                            # 钱包里留着的（推广、快递从钱包付）


def withdrawals(k):
    """每个月钱包提现：钱包里（期初＋平台账单记到提现那天的）留 3000，整千提走"""
    wallet_of = {s['name']: s.get('wallet') for s in STORES}
    out = []
    for w, bank, day, memo in WALLETS:
        bal = [a[3] or 0 for a in ACCS if a[0] == w][0]
        events = [(b['date'], 0, wchg(b)) for b in zd_rows() if wallet_of.get(b['store']) == w]
        events += [(D(y, m, day), 1, j) for j, (y, m) in enumerate(MONTHS)]
        if w == '乙抖音钱包':
            events.append((D(2026, 3, 2), 0, -500))                           # 3/2 抖音钱包付的快递费
        for d, kind, v in sorted(events):
            if kind == 0:
                bal += v
                continue
            amt = int(max(0, bal - KEEP) // 1000) * 1000
            bal -= amt
            if v == k and amt > 0:
                out.append(z(d, memo, out=amt, acct=w, peer=bank))
    return out


def wchg(b):
    g = lambda key: b.get(key) or 0
    return g('settle') - g('pfee') - g('refund') - g('adpay') - g('pen') + g('pinc') - g('dep')


def zj_rows():
    rows = []
    for k, (y, m) in enumerate(MONTHS):
        e = mend(y, m)
        rows += [z(D(y, m, 20), '千川推广充值（天猫店）', out=3500 if k == 2 else 4000, acct='甲基本户', store='甲·天猫旗舰店', cat='推广充值'),
                 z(D(y, m, 21), '千川充值（抖音）', out=6000, acct='乙基本户', store='乙·抖音小店', cat='推广充值'),
                 z(D(y, m, 25), '付快递月结', out=3000, acct='甲基本户', party='示范快递'),
                 z(D(y, m, 25), '乙付快递月结', out=2400, acct='乙基本户', party='示范快递', gco='乙电商'),
                 z(e, '工资', out=18000, acct='甲基本户', cat='工资社保'),
                 z(e, '乙工资', out=9000, acct='乙基本户', cat='工资社保'),
                 z(e, '丁办公室房租', out=5000, acct='丁基本户', party='房东王', cat='房租水电'),
                 z(D(y, m, 10), '付南通家纺厂货款', out=80000, acct='甲基本户', party='南通家纺厂')]
        if k >= 1:
            rows.append(z(D(y, m, 12), '付义乌毛巾厂', out=15000, acct='乙基本户', party='义乌毛巾厂'))
        rows += withdrawals(k)
    rows += [
        z(D(2025, 12, 28), '线下批发回款', inc=20000, acct='丙银行卡', store='丙·线下批发'),
        z(D(2026, 2, 26), '线下批发回款', inc=30000, acct='丙银行卡', store='丙·线下批发'),
        z(D(2026, 3, 30), '线下批发回款（部分）', inc=15000, acct='丙银行卡', store='丙·线下批发'),
        z(D(2025, 11, 5), '甲转给乙周转', out=20000, acct='甲基本户', peer='乙基本户'),
        z(D(2026, 3, 6), '乙还甲', out=10000, acct='乙基本户', peer='甲基本户'),
        z(D(2025, 11, 10), '老板私卡付宁波枕芯厂', out=18600, acct='老板私卡', party='宁波枕芯厂'),
        z(D(2026, 2, 10), '甲替乙付义乌毛巾厂', out=5000, acct='甲基本户', party='义乌毛巾厂'),
        z(D(2026, 2, 11), '宁波枕芯厂货款', out=18600, acct='甲基本户', party='宁波枕芯厂'),
        z(D(2026, 1, 8), '天猫客服工资（记到店）', out=4000, acct='甲基本户', store='甲·天猫旗舰店', cat='工资社保'),
        z(D(2026, 2, 8), '拼多多推广（直接记费用）', out=800, acct='乙基本户', store='乙·拼多多店', cat='推广费（直接记费用）'),
        z(D(2025, 12, 9), '品牌推广（不分店）', out=3000, acct='甲基本户', cat='推广费（直接记费用）'),
        z(D(2025, 10, 10), '天猫年费', out=6000, acct='甲基本户', store='甲·天猫旗舰店', cat='平台年费服务费'),
        z(D(2026, 1, 15), '增值税', out=5200, acct='甲基本户', cat='税费'),
        z(D(2026, 1, 15), '乙增值税', out=1100, acct='乙基本户', cat='税费'),
        z(D(2025, 12, 31), '利息收入', inc=120, acct='甲基本户', cat='利息收入'),
        z(D(2026, 3, 31), '银行手续费', out=35, acct='乙基本户', cat='银行手续费'),
        z(D(2025, 10, 20), '交抖音保证金', out=3000, acct='乙基本户', store='乙·抖音小店', cat='平台保证金'),
        z(D(2025, 11, 3), '李员工借支', out=2000, acct='现金', party='李员工'),
        z(D(2026, 1, 3), '李员工还款', inc=4000, acct='现金', party='李员工'),
        z(D(2026, 1, 20), '还小额贷款', out=10000, acct='乙基本户', party='小额贷款公司'),
        z(D(2026, 1, 20), '借款利息', out=450, acct='乙基本户', cat='借款利息'),
        z(D(2025, 10, 8), '张老板投入丁控股', inc=100000, acct='丁基本户', party='张老板'),
        z(D(2026, 3, 28), '甲分红', out=50000, acct='甲基本户', party='张老板', cat='股东取用分红'),
        z(D(2025, 12, 31), '所得税', out=2000, acct='甲基本户', cat='所得税'),
        z(D(2026, 2, 14), '老板私卡买办公用品', out=650, acct='老板私卡', cat='办公费'),
        z(D(2026, 3, 18), '丁付甲的软件费', out=1200, acct='丁基本户', cat='软件服务费', gco='甲贸易'),
        z(D(2026, 1, 10), '卖废纸箱', inc=300, acct='现金', cat='其他收入'),
        z(D(2026, 2, 15), '收房东押金退回', inc=2000, acct='丁基本户', party='房东王', cat='往来款'),
        z(D(2026, 3, 2), '抖音钱包付快递费', out=500, acct='乙抖音钱包', store='乙·抖音小店', cat='快递费结算'),
    ]
    return sorted(rows, key=lambda r: r['date'])                               # 照日期记（余额才接得上）


ZJ_BAD = [z(D(2025, 9, 28), '开账前的', inc=1000, acct='甲基本户', cat='其他收入', hint='（开账以前的'),
          z(D(2026, 2, 5), '没分类的支出', out=1500, acct='甲基本户', hint='收支类别没选'),
          z(D(2026, 2, 6), '单位写错', out=800, acct='乙基本户', party='义乌毛巾', cat='付货款', hint='往来单位不在【往来单位】表'),
          z(D(2026, 2, 7), '转给自己', out=100, acct='甲基本户', peer='甲基本户', hint='对方账户不对'),
          z(D(2026, 2, 8), '两边都填', inc=100, out=100, acct='甲基本户', cat='其他收入', hint='一行只填收入或支出一边'),
          z(D(2026, 2, 9), '保证金没选店', out=500, acct='乙基本户', cat='平台保证金', hint='店铺回款、保证金要选店铺'),
          z(D(2026, 2, 9), '归属公司写错', out=60, acct='甲基本户', cat='办公费', gco='戊公司', hint='归属公司不在【基础资料】① 公司')]


def dz_rows():
    """auto: 对方余额 = our balance on that day + off (worked out by the model)"""
    return [dict(date=D(2025, 12, 31), acct='甲基本户', auto=True),
            dict(date=D(2026, 3, 31), acct='甲天猫支付宝', auto=True, off=-88, hint='注意：跟对方余额对不上'),
            dict(date=D(2026, 2, 28), store='乙·抖音小店', auto=True),
            dict(date=D(2026, 3, 31), store='乙·抖音小店', auto=True, off=300, hint='注意：跟对方余额对不上'),
            dict(date=D(2026, 3, 31), party='南通家纺厂', co='甲贸易', auto=True),
            dict(date=D(2026, 2, 28), party='南通家纺厂', auto=True, off=-1000, hint='注意：跟对方余额对不上'),
            dict(date=D(2026, 3, 31), acct='乙拼多多钱包', auto=True),
            dict(date=D(2026, 2, 28), store='乙·拼多多店', auto=True, note='平台后台显示的待结算')]


DZ_BAD = [dict(date=D(2026, 3, 31), acct='甲基本户', store='乙·抖音小店', theirs=1, hint='账户、店铺、供应商只填一个'),
          dict(date=D(2026, 3, 31), acct='乙基本户', hint='没填对方余额')]
FP_ROWS = [dict(date=D(2025, 12, 31), dir='销项', co='甲贸易', no='12月汇总', cnt=35, amt=88495.58, tax=11504.42),
           dict(date=D(2026, 3, 31), dir='销项', store='甲·京东店', no='3月汇总', cnt=12, amt=26548.67, tax=3451.33),
           dict(date=D(2026, 2, 28), dir='销项', store='乙·抖音小店', cnt=20, amt=19801.98, tax=198.02),
           dict(date=D(2025, 10, 20), dir='进项', party='南通家纺厂', no='25440000000000000001', amt=72566.37, tax=9433.63),
           dict(date=D(2026, 1, 20), dir='进项', party='南通家纺厂', no='26440000000000000002', amt=73451.33, tax=9548.67, total=83000),
           dict(date=D(2026, 2, 20), dir='进项', co='乙电商', no='26440000000000000003', amt=1000, tax=130, hint='注意：进项没填供应商'),
           dict(date=D(2026, 3, 15), dir='进项', party='宁波枕芯厂', co='甲贸易', amt=16460.18, tax=2139.82)]
FP_BAD = [dict(date=D(2026, 3, 15), co='甲贸易', amt=100, tax=13, hint='方向没选'),
          dict(date=D(2026, 3, 16), dir='进项', party='张老板', amt=100, hint='公司没选')]


def data():
    bad = lambda lst: [] if CLEAN[0] else lst
    return dict(stores=STORES + bad(STORES_BAD), parties=PARTIES + bad(PARTIES_BAD), qc=OPENINGS, qc_bad=bad(OPENINGS_BAD),
                xs=xs_rows() + bad(XS_BAD), zd=zd_rows() + bad(ZD_BAD), cg=cg_rows() + bad(CG_BAD), kc=KC_ROWS + bad(KC_BAD),
                zj=zj_rows() + bad(ZJ_BAD), dz=dz_rows() + bad(DZ_BAD), fp=FP_ROWS + bad(FP_BAD))


def fill_entry(wb, dz_theirs, alloc=None):
    """write the books into the entry book; dz_theirs = list of the 对方余额 for the 对账登记 rows (worked out by the model)"""
    d = data()
    jc = wb[JC]
    jc[f'B{SET["name"]}'] = TITLE
    jc[f'B{SET["open"]}'] = OPEN
    if alloc:
        jc[f'B{SET["alloc"]}'] = alloc
    for i, row in enumerate(COS):
        for k, v in zip(('name', 'full', 'ttype', 'note'), row):
            jc[f'{COc[k]}{CO0 + i}'] = v
    for i, row in enumerate(WHS):
        for k, v in zip(('name', 'co', 'note'), row):
            jc[f'{WHc[k]}{WH0 + i}'] = v
    for i, row in enumerate(ACCS):
        for k, v in zip(('name', 'co', 'type', 'open', 'no', 'note'), row):
            jc[f'{ACCc[k]}{ACC0 + i}'] = v
    for i, row in enumerate(SKUS):
        jc[f'{SKUc["name"]}{SKU0 + i}'] = row[0]
        jc[f'{SKUc["unit"]}{SKU0 + i}'] = row[1]
    ws = wb[DP]
    for i, st in enumerate(d['stores']):
        for k in DP_INPUT:
            if k in st:
                ws[f'{DPc[k]}{R0 + i}'] = st[k]
    ws = wb[DW]
    for i, p in enumerate(d['parties']):
        for k, v in zip(('name', 'type', 'dco', 'need'), p[:4]):
            ws[f'{DWc[k]}{R0 + i}'] = v
    ws = wb[QC]
    for i, (it, co, party, amt) in enumerate(d['qc']):
        for k, v in zip(('item', 'co', 'party', 'amt'), (it, co, party, amt)):
            ws[f'{QCc[k]}{R0 + i}'] = v
    for j, q in enumerate(d['qc_bad']):
        for k in ('item', 'co', 'party', 'amt'):
            ws[f'{QCc[k]}{R0 + len(d["qc"]) + j}'] = q.get(k)

    def put(sh, C, rows, keys):
        w = wb[sh]
        for i, r in enumerate(rows):
            for k in keys:
                if k in r and r[k] is not None:
                    w[f'{C[k]}{R0 + i}'] = r[k]
    put(XS, XSc, d['xs'], XS_INPUT + XS_CALC)
    put(ZD, ZDc, d['zd'], ZD_INPUT)
    put(CG, CGc, d['cg'], CG_INPUT)
    put(KC, KCc, d['kc'], KC_INPUT)
    put(ZJ, ZJc, d['zj'], ZJ_INPUT + ZJ_CALC)
    rows = [dict(r, theirs=t) for r, t in zip(d['dz'], dz_theirs)]
    put(DZ, DZc, rows, DZ_INPUT)
    put(FP, FPc, d['fp'], FP_INPUT + FP_CALC)
