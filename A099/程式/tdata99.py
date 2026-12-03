"""A099 假资料（测试和示范用，不是客户的资料）：开账 2025-10-01，2025-10～2026-03 半年，两家抖店、一家视频号、一家淘宝、线下、经销商。
make(clean=False) → dict D（基础资料、往来单位、员工、开单、改价、资金台帐、应付登记、三张贴上的表、考勤、工资表、期初余额）；
fill(wb, D) 写进录入本。clean=True 不放故意填错的行（示范用）。"""
import datetime as dt
import random

import presets99 as P
from layout99 import *

d = lambda y, m, dd, hh=0: dt.datetime(y, m, dd, hh)
OPEN = d(2025, 10, 1)
CUT = d(2026, 3, 31)

STORES = [('甲抖店', '抖店', '甲抖店钱包', '甲家具旗舰店', 12000, None, None),
          ('乙抖店', '抖店', '乙抖店钱包', None, None, None, None),
          ('丙视频号', '视频号', '丙视频号钱包', '丙家具', 3000, None, None),
          ('丁淘宝', '淘宝', '丁淘宝支付宝', '丁家具淘宝店', None, None, None),
          ('线下', '线下', None, None, -2000, None, '开账时线下有一单收了定金 2000 还没发货'),
          ('经销商', '经销商', None, None, 5000, None, None),
          ('停用店', '抖店', '甲抖店钱包', None, None, '停用', None)]
ACCOUNTS = [('公户', '银行', 200000, None), ('私户', '银行', 50000, None), ('现金', '现金', 3000, None), ('老板卡', '个人卡', None, '老板替公司付'),
            ('甲抖店钱包', '平台钱包', 1500, None), ('乙抖店钱包', '平台钱包', None, None), ('丙视频号钱包', '平台钱包', 800, None),
            ('丁淘宝支付宝', '平台钱包', 0, None)]
T_DW = [dict(name='一厂', type='工厂', ap0=30000), dict(name='二厂', type='工厂', pp0=5000), dict(name='外购甲', type='外购供应商'),
      dict(name='物流公司', type='物流'), dict(name='房东', type='房东', pp0=9000), dict(name='老板', type='个人'),
      dict(name='押金单位', type='其他')]
T_YG = [dict(name='张跟单', dept='私域', base=4000, full=200, tier='是', r_dl=0.015, r_rb=0.03),
      dict(name='李跟单', dept='私域', base=3000, full=200, r_rt=0.03, r_dl='1.5%', r_rb=3),
      dict(name='王主播', dept='主播', base=6000, full=200, r_an=0.01),
      dict(name='赵主播', dept='主播', base=6000, r_an='1%'),
      dict(name='钱财务', dept='财务', to='管理费用', base=5000, rest=4),
      dict(name='孙售后', dept='售后', base=4800, full=None)]
T_QC = [dict(item='其他应收', party='老板', amt=20000, note='老板借支'), dict(item='其他应收', party='张跟单', amt=1000, note='借支'),
      dict(item='存货', amt=30000), dict(item='应付工资', amt=25000, note='9 月工资'), dict(item='其他应付', party='押金单位', amt=3000),
      dict(item='实收资本', amt=100000), dict(item='待摊费用', amt=1200)]


def order_no(i):
    return str(6900000000000000000 + i * 7919)


def make(clean=False):
    rnd = random.Random(99)
    D = dict(settings=dict(name='示范家具（假资料）', open=OPEN, cut=CUT, pend=20, unpaid=30, prefix='XS'),
             stores=list(STORES), accounts=list(ACCOUNTS), cats=list(P.CATEGORIES), kws=list(P.KEYWORDS) + [('达人', '抖店', '推广费', None)],
             tiers=list(P.TIERS), dw=[dict(x) for x in T_DW], yg=[dict(x) for x in T_YG], qc=[dict(x) for x in T_QC])
    kd, gj, zj, yf = [], [], [], []
    dd_rows = {'甲抖店': [], '乙抖店': [], '丙视频号': [], '丁淘宝': []}
    ls_rows = {'甲抖店': [], '乙抖店': [], '丙视频号': [], '丁淘宝': []}
    tk_rows = {'甲抖店': [], '乙抖店': [], '丙视频号': []}
    sellers = ['张跟单', '李跟单', None]
    anchors = ['王主播', '赵主播', None]
    n = 0
    plat = ['甲抖店', '乙抖店', '丙视频号', '丁淘宝']
    for mo in range(6):
        y, m = (2025, 10 + mo) if mo < 3 else (2026, mo - 2)
        for j in range(9):
            n += 1
            store = plat[(n + mo) % 4] if j < 6 else ('线下' if j < 8 else '经销商')
            day = 2 + j * 3
            od = d(y, m, day)
            amt = float(rnd.choice([1800, 2600, 3980, 5200, 6800, 8800, 12600]))
            o = dict(date=od, store=store, cust=f'客户{n}', goods=f'配置{n}', amt=amt, sales=sellers[n % 3], anchor=anchors[n % 3],
                     ecost=round(amt * 0.58), maker='一厂' if n % 3 else '二厂')
            ship = od + dt.timedelta(days=3 + n % 6)
            if not (mo == 5 and j in (4, 5, 7)):
                o['ship'] = ship
            if n % 7 == 0:
                o['acost'] = o['ecost'] + 120
            if n % 11 == 0:
                o['efrt'] = 150
            if store in plat:
                o['ono'] = order_no(n)
                if n % 10 == 3:
                    o['ono2'] = order_no(n + 500)
                if n % 20 == 3:
                    o['ono3'] = order_no(n + 900)
            else:
                if n % 2:
                    o['dep'] = 1000
                    o['depa'] = '公户'
                if 'ship' in o and n % 3:
                    o['bal'] = amt - o.get('dep', 0)
                    o['bala'] = '私户' if n % 4 else '现金'
            if store == '经销商' and n % 2 == 0:
                o['kind'] = '回购'
            kd.append(o)
            # 后台订单（贴上的）：拆单按比例分
            if store in plat:
                parts = [o['ono']] + [o[k] for k in ('ono2', 'ono3') if o.get(k)]
                share = [amt] if len(parts) == 1 else ([amt - 1000, 1000] if len(parts) == 2 else [amt - 1500, 1000, 500])
                for p_, a_ in zip(parts, share):
                    shipt = (o['ship'] + dt.timedelta(hours=10)) if o.get('ship') else None
                    stat = '已完成' if o.get('ship') else '待发货'
                    dd_rows[store].append(dict(ono=p_, sub=p_, time=od + dt.timedelta(hours=9, minutes=n), amt=a_, stat=stat, ship=shipt,
                                               goods=o['goods']))
                # 平台到账（发货后 8～15 天结算，扣 5%）
                if o.get('ship') and o['ship'] + dt.timedelta(days=12) <= CUT and n % 9 != 0:
                    for p_, a_ in zip(parts, share):
                        ls_rows[store].append(dict(t=o['ship'] + dt.timedelta(days=12, hours=3), scene='货款结算入账', amt=round(a_ * 0.95, 2),
                                                   ono=p_, otime=od, dir='入'))
    # 直播福袋（商品名有「勿拍」：不用开单）：后台订单、平台到账；一单结算以后又退了
    for k_, day_ in ((1, 10), (2, 11)):
        fono = f'69000000000007770{k_:02d}'
        dd_rows['甲抖店'].append(dict(ono=fono, sub=fono, time=d(2026, 1, day_, 20), amt=3.9, stat='已完成', ship=d(2026, 1, day_, 21),
                                    goods='【甲抖店-勿拍不发】福袋钥匙扣挂件'))
        ls_rows['甲抖店'].append(dict(t=d(2026, 1, day_ + 8, 3), scene='货款结算入账', amt=3.7, ono=fono, otime=d(2026, 1, day_, 20), dir='入'))
    ls_rows['甲抖店'].append(dict(t=d(2026, 2, 3, 9), scene='订单退款', amt=3.7, ono='6900000000000777002', dir='出'))
    # 改价：发货前直接改成交金额（在开单表）；发货以后跨月的记改价登记
    kd[2]['amt'] = kd[2]['amt'] - 200
    gj.append(dict(date=d(2025, 12, 5), ono=kd[1].get('ono') or '', amt=-300, why='到货退差'))
    gj.append(dict(date=d(2025, 10, 20), ono=kd[10]['ono'] if kd[10].get('ono') else '', amt=150, why='加配件'))
    offline = [o for o in kd if o['store'] == '线下']
    gj.append(dict(date=d(2026, 1, 8), ono=None, amt=-100, why='线下抹零', _ref=offline[3]))
    # 退款：一单发货后退（扣收入），一单没发货就退，一单开账以前的（不算），一单不成功
    ret = [o for o in kd if o['store'] == '甲抖店' and o.get('ship')]
    tk_rows['甲抖店'] += [dict(asid='SH1', ono=ret[0]['ono'], amt=500, frt=20, stat='同意退款，退款成功', t=ret[0]['ship'] + dt.timedelta(days=20)),
                         dict(asid='SH2', ono=ret[1]['ono'], amt=ret[1]['amt'], stat='同意退款，退款成功', t=ret[1]['date'] + dt.timedelta(days=1),
                              note='发货前退'),
                         dict(asid='SH3', ono=ret[2]['ono'], amt=300, stat='退款关闭', t=ret[2]['ship']),
                         dict(asid='SH4', ono='6111222333444555', amt=800, stat='退款成功', t=d(2025, 9, 20))]
    ret[1].pop('ship', None)                            # 退了就没发货
    ret[1]['cancel'] = '撤单'
    tk_rows['丙视频号'] += [dict(asid='V1', ono=[o for o in kd if o['store'] == '丙视频号' and o.get('ship')][1]['ono'], amt=600,
                               stat='退款成功', t=d(2026, 2, 3), fmt='v')]
    y1 = [o for o in kd if o['store'] == '乙抖店' and o.get('ship')][0]
    tk_rows['乙抖店'] += [dict(asid='SY1', ono=y1['ono'], amt=1200, stat='同意退款，退款成功', t=d(2026, 1, 15))]
    ls_rows['乙抖店'].append(dict(t=d(2026, 1, 15, ), scene='订单退款', amt=1200, ono=y1['ono'], dir='出'))     # 结算以后退：从钱包退
    # 平台流水的其他场景
    ls_rows['甲抖店'] += [dict(t=d(2025, 10, 6, ), scene='货款结算入账', amt=4600, ono='6888777666555444', otime=d(2025, 9, 25), dir='入'),
                         dict(t=d(2025, 11, 2), scene='大件退换货运费险', amt=12.5, dir='出'),
                         dict(t=d(2025, 11, 9), scene='充值千川账户', amt=800, dir='出'),
                         dict(t=d(2025, 12, 1), scene='提现', amt=20000, dir='出'),
                         dict(t=d(2026, 1, 3), scene='消费者赔付', amt=50, dir='出'),
                         dict(t=d(2026, 2, 10), scene='某某达人分成', amt=88, dir='出'),
                         dict(t=d(2026, 2, 11), scene='奇怪的场景', amt=33, dir='出'),
                         dict(t=d(2026, 3, 1), scene='保证金', amt=2000, dir='出'),
                         dict(t=d(2026, 3, 2), scene='订单退款', amt=500, ono=ret[0]['ono'], dir='出')]
    ls_rows['乙抖店'] += [dict(t=d(2026, 1, 20), scene='提现', amt=5000, dir='出'), dict(t=d(2026, 2, 2), scene='平台补贴', amt=30, dir='入')]
    ls_rows['丙视频号'] += [dict(t=d(2025, 11, 20), scene='技术服务费', amt=95, dir='支'), dict(t=d(2026, 2, 3), scene='订单退款', amt=600,
                                                                                             ono=tk_rows['丙视频号'][0]['ono'], dir='支')]
    ls_rows['丁淘宝'] += [dict(t=d(2026, 1, 5), scene='交易收款', amt=999, ono='5127000000000001', dir='收')]
    # 资金台帐
    Z = lambda dd_, acct, memo, inc=None, out=None, cat=None, party=None, store=None, peer=None, note=None: zj.append(
        dict(date=dd_, acct=acct, memo=memo, inc=inc, out=out, cat=cat, party=party, store=store, peer=peer, note=note))
    for mo in range(6):
        y, m = (2025, 10 + mo) if mo < 3 else (2026, mo - 2)
        Z(d(y, m, 5), '公户', '线下收款', inc=4000 + mo * 500)
        Z(d(y, m, 8), '私户', '线下收款', inc=6000 + mo * 300, cat='销售收款')
        Z(d(y, m, 10), '公户', '付一厂货款', out=15000 + mo * 1000, party='一厂')
        Z(d(y, m, 11), '公户', '千川充值', out=2000, cat='推广充值')
        Z(d(y, m, 12), '现金', '快递费', out=300, cat='运费')
        if mo >= 2:
            Z(d(y, m, 16), '公户', '房租', out=3000, cat='房租')
    Z(d(2025, 10, 15), '公户', '发9月工资', out=25000, cat='发工资')
    Z(d(2026, 3, 15), '公户', '发2月工资', out=30000, cat='发工资')
    Z(d(2025, 12, 2), '公户', '甲抖店提现', inc=20000, cat='平台提现到账', store='甲抖店')
    Z(d(2025, 10, 3), '公户', '存现', out=5000, peer='现金')
    Z(d(2025, 10, 9), '现金', '预支工资', out=800, party='李跟单')
    Z(d(2025, 11, 9), '公户', '付二厂货款', out=12000, party='二厂', cat='付工厂货款')
    Z(d(2025, 11, 14), '老板卡', '老板卡付的礼品', out=600, cat='礼品')
    Z(d(2025, 12, 2), '公户', '外购甲 现金外购', out=4200, party='外购甲')
    Z(d(2025, 12, 3), '公户', '退客户定金', out=500, cat='退客户款')
    Z(d(2025, 12, 18), '私户', '老板取钱', out=5000, cat='股东取款')
    Z(d(2026, 1, 6), '公户', '押金', out=2000, party='押金单位', cat='押金保证金')
    Z(d(2026, 1, 7), '公户', '收到不知道是什么的钱', inc=1888, cat='其他收入（待确认）')
    Z(d(2026, 1, 9), '公户', '银行手续费', out=15, cat='银行手续费')
    Z(d(2026, 1, 21), '私户', '乙抖店提现到账', inc=5000, store='乙抖店')
    Z(d(2026, 2, 4), '公户', '税费', out=1200, cat='税费')
    Z(d(2026, 2, 5), '公户', '物流月结', out=1800, party='物流公司', cat='付外购货款')
    Z(d(2026, 2, 6), '公户', '老板个人开支', out=900, party='老板', cat='老板个人开支')
    Z(d(2026, 2, 7), '私户', '股东投入', inc=30000, cat='股东投入')
    Z(d(2026, 3, 3), '公户', '补件', out=260, cat='补件配件')
    Z(d(2026, 3, 4), '公户', '售后维修', out=150, cat='售后费用')
    Z(d(2026, 3, 9), '现金', '预支工资', out=500, party='张跟单', cat='预支工资')
    if not clean:
        Z(d(2026, 1, 12), '公户', '没选类别的支出', out=77)
        Z(d(2026, 1, 13), '不存在的账户', '账户错', out=10, cat='运费')
        Z(d(2026, 1, 14), '公户', '收支都填', inc=5, out=5, cat='运费')
        Z(d(2025, 9, 28), '公户', '开账以前', out=20, cat='运费')
        Z(d(2026, 1, 15), '公户', '付货款没填单位', out=40, cat='付工厂货款')
        Z(d(2026, 1, 16), '公户', '对方账户填自己', out=50, peer='公户')
        Z(d(2026, 1, 17), '公户', '类别打错', out=60, cat='不存在的类别')
        Z(d(2026, 1, 18), '公户', '预支没填员工', out=70, cat='预支工资', party='一厂')
        Z(d(2026, 1, 19), '公户', '平台往来店铺错', inc=80, cat='平台提现到账', store='不存在店')
    D['zj'] = [z for z in zj if z]
    # 应付登记
    yf += [dict(date=d(2025, 10, 31), party='房东', cat='房租', amt=3000, memo='10月房租摊销'),
           dict(date=d(2025, 11, 30), party='房东', cat='房租', amt=3000, memo='11月房租摊销'),
           dict(date=d(2026, 1, 31), party='物流公司', cat='运费', amt=1800, memo='物流月结'),
           dict(date=d(2026, 2, 28), party='外购甲', cat='补件配件', amt=350, memo='补件')]
    if not clean:
        yf += [dict(date=d(2026, 2, 1), party='一厂', cat='发工资', amt=10, memo='类别不对'), dict(date=d(2026, 2, 2), party='谁', cat='运费', amt=5)]
    D['yf'] = yf
    # 改价登记、开单故意填错的
    for g in gj:
        if g.get('_ref') is not None:
            g['_ref']['_gj'] = g
            if g['_ref'].get('bal'):
                g['_ref']['bal'] += g['amt']            # 抹零：尾款少收 100
    if not clean:
        gj.append(dict(date=d(2026, 1, 9), ono='不存在的单号', amt=-50))
        gj.append(dict(date=d(2026, 1, 9), ono=kd[5].get('ono') or 'x', amt=0))
        kd.append(dict(date=d(2026, 1, 20), store='不存在店', cust='错店', amt=100))
        kd.append(dict(date=d(2026, 1, 21), store='甲抖店', cust='没订单号', amt=100))
        kd.append(dict(date=d(2026, 1, 22), store='甲抖店', ono=kd[0]['ono'], cust='重复订单号', amt=100))
        kd.append(dict(date=d(2026, 1, 23), store='线下', cust='金额不是数字', amt='三千'))
        kd.append(dict(date=d(2026, 1, 24), store='线下', cust='发货早于开账', amt=500, ship=d(2025, 9, 1)))
        kd.append(dict(date=d(2026, 1, 25), store='线下', cust='销售员不在', amt=900, sales='外人', ship=d(2026, 1, 26), ecost=500))
        kd.append(dict(date=d(2025, 9, 15), store='线下', cust='开账前开单', amt=2600, ship=d(2025, 10, 4), ecost=1500, maker='一厂'))
    D['kd'], D['gj'] = kd, gj
    # 贴上的表：转成导出的格式（表头、行；一批前面有标题行、有合计行；甲抖店的订单贴两次）
    D['dd'] = []
    for store, rows in dd_rows.items():
        D['dd'].append((store, dd_block(store, rows)))
    D['dd'].append(('甲抖店', dd_block('甲抖店', dd_rows['甲抖店'][:5])))      # 贴了两次（第二批不算）
    D['ls'] = [(store, ls_block(store, rows)) for store, rows in ls_rows.items()]
    D['ls'].append(('甲抖店', ls_block('甲抖店', ls_rows['甲抖店'])[:4]))            # 前三笔又贴了一次（不算）
    if not clean:
        D['ls'][0][1].append([None, None, None, 99999.99])                             # 她的流水下面有一行合计（没有时间）
    D['tk'] = [(store, tk_block(store, rows)) for store, rows in tk_rows.items()]
    # 考勤、工资表（2026 年 2、3 月）
    D['kq'], D['gz'] = [], []
    for mon_ in (d(2026, 2, 1), d(2026, 3, 1)):
        ndays = 28 if mon_.month == 2 else 31
        for i, e in enumerate(T_YG):
            marks = {}
            for dday in range(1, ndays + 1):
                marks[dday] = '●' if (dday + i) % 9 == 0 else ('▲' if (dday + i) % 13 == 0 else '✔')
            D['kq'].append(dict(mon=mon_, name=e['name'], marks=marks))
            g = dict(mon=mon_, name=e['name'])
            if e['name'] == '李跟单':
                g.update(allow=300, late=40)
            if e['name'] == '孙售后' and mon_.month == 3:
                g.update(comm=88, oth=100, note='手改提成')
            D['gz'].append(g)
    if not clean:
        D['gz'].append(dict(mon=d(2026, 3, 1), name='张跟单', note='同一个月第二行'))
        D['gz'].append(dict(mon=d(2026, 3, 1), name='不在员工表'))
        D['qc'].append(dict(item='不认得', amt=5))
    return D


def dd_block(store, rows):
    if store in ('甲抖店', '乙抖店'):
        head = ['主订单编号', '子订单编号', '选购商品', '商品数量', '商品单价', '订单提交时间', '订单状态', '发货时间', '达人昵称']
        out = [head]
        for r in rows:
            out.append([r['ono'], r['sub'], r['goods'], 1, r['amt'], r['time'].strftime('%Y-%m-%d %H:%M:%S'), r['stat'],
                        r['ship'].strftime('%Y-%m-%d %H:%M:%S') if r['ship'] else None, '甲家具旗舰店' if store == '甲抖店' else '乙'])
        out.append(['合计', None, None, None, sum(r['amt'] for r in rows)])
        if store == '甲抖店':
            out.append(['6900000000000999999', '6900000000000999999', '没开单的订单', 1, 777, '2026-02-02 10:00:00', '已发货', None, '甲家具旗舰店'])
            out.append(['6900000000000888888', '6900000000000888888', '关闭的订单', 1, 999, '2026-02-03 10:00:00', '已关闭', None, '甲家具旗舰店'])
        return [['导出时间：2026-04-01'], []] + out if store == '甲抖店' else out
    if store == '丙视频号':
        head = ['订单号', '订单下单时间', '订单发货时间', '订单状态', '商品总价', '商品名称', '商品价格(单件)', '商品数量']
        return [head] + [[r['ono'], r['time'].strftime('%Y-%m-%d %H:%M:%S'), r['ship'].strftime('%Y-%m-%d %H:%M:%S') if r['ship'] else None,
                          r['stat'], f'{r["amt"]:.2f}', r['goods'], f'{r["amt"]:.2f}', 1] for r in rows]
    head = ['订单编号', '买家应付货款', '总金额', '订单状态', '订单创建时间', '商品标题', '宝贝总数量', '店铺名称', '发货时间']
    return [head] + [[r['ono'], f'{r["amt"]:,.2f}', f'{r["amt"]:.2f}', '交易成功' if r['ship'] else '买家已付款', r['time'], r['goods'], '1',
                      '丁家具淘宝店', r['ship']] for r in rows]


def ls_block(store, rows):
    rows = sorted(rows, key=lambda r: r['t'])
    if store in ('甲抖店', '乙抖店'):
        head = ['动账时间', '动帐流水号', '动账方向', '动账金额', '动账场景', '子订单号', '订单号', '下单时间', '备注']
        out = [head]
        for i, r in enumerate(rows):
            out.append([r['t'], f"'2025{store[0]}{i:06d}", '入账' if r['dir'] == '入' else '出账', r['amt'], r['scene'],
                        r.get('ono'), ("'" + r['ono']) if r.get('ono') else None, r.get('otime'), None])
        if store == '甲抖店':
            out.append([rows[0]['t'], f"'2025{store[0]}{0:06d}", '入账', rows[0]['amt'], rows[0]['scene'], rows[0].get('ono'),
                        ("'" + rows[0]['ono']) if rows[0].get('ono') else None, rows[0].get('otime'), '同一笔又抄了一行'])
        return out
    if store == '丙视频号':
        head = ['流水单号', '记账时间', '动帐类型', '收支类型', '收支金额', '账户余额', '关联订单号', '详情']
        bal, out = 800.0, []
        for i, r in enumerate(rows):
            a = r['amt'] if r['dir'] in ('入', '收') else -r['amt']
            bal = round(bal + a, 2)
            out.append([f'1006{i:08d}', r['t'].strftime('%Y-%m-%d %H:%M:%S'), r['scene'] if r['scene'] != '货款结算入账' else '订单支付',
                        '收入' if a > 0 else '支出', f'{abs(a):.2f}', f'{bal:.2f}', r.get('ono') or '', ''])
        return [head] + list(reversed(out))
    head = ['动账流水号', '关联订单号', '动账时间', '账户方向', '动账金额(元)', '动账场景', '账户余额(元)', '备注']
    bal, out = 0.0, [head]
    for i, r in enumerate(rows):
        a = r['amt'] if r['dir'] in ('入', '收') else -r['amt']
        bal = round(bal + a, 2)
        out.append([f'TB{i:010d}', ('`' + r['ono']) if r.get('ono') else None, r['t'], '收入' if a > 0 else '支出', a,
                    r['scene'] if r['scene'] != '货款结算入账' else '交易收款', bal, None])
    return out


def tk_block(store, rows):
    if store == '丙视频号':
        head = ['售后单号', '售后申请时间', '用户到账时间', '售后完结时间', '订单编号', '退款金额', '退款状态']
        return [head] + [[r['asid'], r['t'].strftime('%Y/%m/%d %H:%M'), r['t'].strftime('%Y/%m/%d %H:%M'), '--', r['ono'], f'¥{r["amt"]:.2f}',
                          '退款成功' if '成功' in r['stat'] else '已取消'] for r in rows]
    head = ['售后单号', '订单号', '商品名称', '退商品金额（元）', '退运费金额（元）', '售后状态', '售后申请时间', '商家退款时间', '用户到账时间', '售后完结时间']
    out = [head]
    for r in rows:
        t = r['t'].strftime('%Y-%m-%d %H:%M:%S')
        out.append([r['asid'], r['ono'], '商品', r['amt'], r.get('frt', 0), r['stat'], t, t if '成功' in r['stat'] else None, t, t])
    if store == '甲抖店':
        out.append(out[1][:])                                     # 同一个售后单贴两次
    return out


def fill(wb, D):
    """write D into a fresh entry workbook (same columns as migrate99)"""
    from entry99 import fill_jc, fill_rows
    s = D['settings']
    fill_jc(wb, name=s['name'], open_date=s['open'], stores=D['stores'], accounts=D['accounts'], cats=D['cats'], kws=D['kws'],
            tiers=D['tiers'], cut=s['cut'], settings={'pend': s['pend'], 'unpaid': s['unpaid'], 'prefix': s['prefix']})
    fill_rows(wb[DW], DWc, D['dw'], DW_INPUT)
    fill_rows(wb[YG], YGc, D['yg'], YG_INPUT)
    fill_rows(wb[QC], QCc, D['qc'], QC_INPUT)
    fill_rows(wb[YF], YFc, D['yf'], YF_INPUT)
    ws = wb[KD]
    for i, o in enumerate(D['kd']):
        for k in KD_INPUT + ['ono', 'kind', 'depd', 'bald', 'amon']:
            v = o.get(k)
            if v not in (None, ''):
                ws.cell(R0 + i, col_no(KDc[k]), v)
    ws = wb[GJ]
    kd_rows = {id(o): R0 + i for i, o in enumerate(D['kd'])}
    for i, g in enumerate(D['gj']):
        for k in GJ_INPUT:
            v = g.get(k)
            if k == 'ono' and g.get('_ref') is not None:
                v = '=' + f"'{KD}'!{KDc['ono']}{kd_rows[id(g['_ref'])]}"     # 线下单号是公式算的：照抄那一格
            if v not in (None, ''):
                ws.cell(R0 + i, col_no(GJc[k]), v)
    ws = wb[ZJ]
    for i, z in enumerate(D['zj']):
        for k in ZJ_INPUT + ['cat']:
            v = z.get(k)
            if v not in (None, ''):
                ws.cell(R0 + i, col_no(ZJc[k]), v)
    for sheet, cmap, blocks in ((DD, DDc, D['dd']), (LS, LSc, D['ls']), (TK, TKc, D['tk'])):
        ws = wb[sheet]
        r = R0
        for store, rows in blocks:
            hdr = next(i for i, row in enumerate(rows) if len(row) > 3)
            ws.cell(r + hdr, col_no(cmap['st_in']), store)
            for row in rows:
                for j, v in enumerate(row, 1):
                    if v not in (None, ''):
                        ws.cell(r, j, v)
                r += 1
    ws = wb[KQ]
    for i, k in enumerate(D['kq']):
        ws.cell(R0 + i, col_no(KQc['mon']), k['mon'])
        ws.cell(R0 + i, col_no(KQc['name']), k['name'])
        for dday, m in k['marks'].items():
            ws.cell(R0 + i, col_no(KQc[f'd{dday}']), m)
    ws = wb[GZ]
    for i, g in enumerate(D['gz']):
        for k, v in g.items():
            if v not in (None, ''):
                ws.cell(R0 + i, col_no(GZc[k]), v)
