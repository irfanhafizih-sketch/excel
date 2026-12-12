"""03 传媒公司 示范版的资料（模拟的半年帐：开账 2026-08-01，8 月～次年 1 月）：活动策划、宣传片、短视频、广告投放、品牌设计这些项目，
签合同收定金、做完交付收尾款；外包、场地、演员主持、物料、投放费记到项目；代运营、直播服务按月收服务费；编导摄像工资、房租、
管理人员工资这些每月付。"""
import random
import zlib
import datetime as dt_
from dfill import *

OPEN = d(2026, 8, 1)
END = d(2027, 1, 31)

UNITS = [  # name, type, inv, ch, term, ar0, ap0, or0, op0, ni0, nr0, note
    ('零星客户', '客户', '否', '视频拍摄制作', None, None, None, None, None, None, None, '零星的客人'),
    ('华润置地营销中心', '客户', '是', '活动策划执行', 30, 36000, None, None, None, 36000, None, '楼盘开盘、暖场活动'),
    ('奔驰4S店', '客户', '是', '活动策划执行', 30, None, None, None, None, None, None, '车展、试驾活动'),
    ('鑫达科技有限公司', '客户', '是', '视频拍摄制作', 30, None, None, None, None, None, None, '宣传片、年会'),
    ('美味佳食品', '客户', '是', '广告投放', 15, None, None, None, None, None, None, '抖音投放、直播'),
    ('城市银行', '客户', '是', '活动策划执行', 45, None, None, None, None, None, None, '年会、客户答谢会'),
    ('青禾茶饮', '客户', '是', '新媒体代运营', 15, None, None, None, None, None, None, '公众号、小红书、抖音代运营'),
    ('悦家家居', '客户', '否', '新媒体代运营', 15, None, None, None, None, None, None, '抖音代运营'),
    ('明德教育', '客户', '是', '广告投放', 15, None, None, None, None, None, None, '招生季投放'),
    ('巨量引擎', '供应商', '是', None, 0, None, None, None, None, None, None, '抖音广告投放（预充值）'),
    ('腾讯广告', '供应商', '是', None, 0, None, None, None, None, None, None, '朋友圈、公众号广告投放'),
    ('光影器材租赁', '供应商', '否', None, 30, None, 8600, None, None, None, None, '摄影器材、灯光音响'),
    ('星光演艺经纪', '供应商', '否', None, 15, None, None, None, None, None, None, '演员、模特、主持人'),
    ('创意印务', '供应商', '是', None, 30, None, None, None, None, None, None, '展板、物料、印刷'),
    ('飞帧动画工作室', '供应商', '否', None, 30, None, None, None, None, None, None, '外包的动画、剪辑'),
    ('国际会展中心', '供应商', '是', None, 0, None, None, None, None, None, None, '活动场地'),
    ('写字楼物业', '其他', '否', None, None, None, None, 12000, None, None, None, '办公室和摄影棚，押金一万二'),
    ('陈导', '员工', '否', None, None, None, None, None, None, None, None, '编导'),
    ('小林', '员工', '否', None, None, None, None, None, None, None, None, '摄像'),
    ('周敏', '员工', '否', None, None, None, None, None, None, None, None, '商务'),
]

ACCOUNTS = [('对公户', 1, '银行公户', 268000), ('现金', 1, '现金', 5000), ('微信', 1, '微信', 3600), ('支付宝', 1, '支付宝', 2400),
            ('老板个人卡', 1, '个人卡', 0)]

# code, name, customer, signed, amount, 增减项, start, delivered (None = still doing), c0, r0, costs {category: (supplier or None, share)}
EV = {'场地设备租赁': ('光影器材租赁', 0.16), '演员主持劳务': ('星光演艺经纪', 0.10), '物料印刷': ('创意印务', 0.08),
      '外包制作费': (None, 0.14), '项目差旅': (None, 0.02)}
VD = {'外包制作费': ('飞帧动画工作室', 0.18), '场地设备租赁': ('光影器材租赁', 0.08), '演员主持劳务': ('星光演艺经纪', 0.07),
      '项目差旅': (None, 0.03)}
AD = {'媒体投放费': (None, 0.80), '外包制作费': ('飞帧动画工作室', 0.04)}
DS = {'外包制作费': ('飞帧动画工作室', 0.12), '物料印刷': ('创意印务', 0.06)}
PROJECTS = [
    ('XM-2607-01', '华润·悦府开盘活动', '华润置地营销中心', d(2026, 7, 10), 128000, 6000, d(2026, 7, 25), d(2026, 8, 16), 31800, 38400, EV),
    ('XM-2607-02', '鑫达科技企业宣传片', '鑫达科技有限公司', d(2026, 7, 18), 86000, 0, d(2026, 8, 1), d(2026, 9, 12), 6200, 25800, VD),
    ('XM-2608-01', '奔驰秋季车展', '奔驰4S店', d(2026, 8, 5), 156000, 0, d(2026, 8, 20), d(2026, 9, 20), None, None, EV),
    ('XM-2608-02', '美味佳9月抖音投放', '美味佳食品', d(2026, 8, 25), 216000, 0, d(2026, 9, 1), d(2026, 9, 30), None, None, AD),
    ('XM-2609-01', '青禾茶饮品牌升级设计', '青禾茶饮', d(2026, 9, 3), 48000, 3000, d(2026, 9, 10), d(2026, 10, 25), None, None, DS),
    ('XM-2609-02', '明德教育秋招投放', '明德教育', d(2026, 9, 10), 138000, 0, d(2026, 9, 15), d(2026, 10, 20), None, None, AD),
    ('XM-2610-01', '华润·悦府样板间暖场', '华润置地营销中心', d(2026, 10, 8), 68000, 0, d(2026, 10, 20), d(2026, 11, 8), None, None, EV),
    ('XM-2610-02', '美味佳新品短视频', '美味佳食品', d(2026, 10, 15), 42000, 0, d(2026, 10, 22), d(2026, 11, 20), None, None, VD),
    ('XM-2611-01', '城市银行年度客户答谢会', '城市银行', d(2026, 11, 2), 268000, 12000, d(2026, 11, 25), d(2026, 12, 20), None, None, EV),
    ('XM-2611-02', '鑫达科技年会', '鑫达科技有限公司', d(2026, 11, 18), 135000, 0, d(2026, 12, 10), d(2027, 1, 16), None, None, EV),
    ('XM-2612-01', '美味佳年货节投放', '美味佳食品', d(2026, 12, 1), 186000, 0, d(2026, 12, 5), d(2027, 1, 10), None, None, AD),
    ('XM-2612-02', '奔驰新年试驾活动', '奔驰4S店', d(2026, 12, 15), 96000, 0, d(2027, 1, 5), None, None, None, EV),
    ('XM-2701-01', '城市银行品牌宣传片', '城市银行', d(2027, 1, 8), 120000, 0, d(2027, 1, 15), None, None, None, VD),
]
RETAINER = [('青禾茶饮', '新媒体代运营', '公众号、小红书、抖音代运营', 18000, d(2026, 8, 1)),
            ('悦家家居', '新媒体代运营', '抖音代运营', 12000, d(2026, 9, 1)),
            ('美味佳食品', '直播服务', '直播带货代播（按场）', 3500, d(2026, 10, 1))]


def _next(day, dd):
    return d(day.year + (day.month // 12), day.month % 12 + 1, dd)


def data():
    rnd = random.Random(20261217)
    bal = {a[0]: a[3] for a in ACCOUNTS}
    zj, fy, tz, fp, zc, qc, sv = [], [], [], [], [], [], []
    due = []

    def cash(day, acc, amt, cat=None, unit=None, memo=None, bmon=None, peer=None, asset=None, no=None, proj=None):
        amt = round(amt, 2)
        if amt == 0:
            return
        row = dict(date=day, acc=acc, memo=memo, no=no)
        row['inc' if amt > 0 else 'exp'] = abs(amt)
        for k, v in (('cat', cat), ('unit', unit), ('bmon', bmon), ('peer', peer), ('asset', asset), ('proj', proj)):
            if v:
                row[k] = v
        zj.append(row)
        bal[acc] += amt
        if peer:
            bal[peer] -= amt

    unit = {u[0]: u for u in UNITS}
    for p in PROJECTS:
        code, name, cu, sd, amt, chg, ws, dd_, c0, r0, costs = p
        tot = amt + chg
        term = unit[cu][4] or 0
        if sd >= OPEN:
            share = 0.6 if costs is AD else 0.4
            due.append((sd + dt_.timedelta(days=rnd.randint(1, 4)), '对公户', round(tot * share, -2), '项目收款', cu, f'{name}预付款', code))
            dep = round(tot * share, -2)
        else:
            dep = r0 or 0
        if dd_:
            due.append((dd_ + dt_.timedelta(days=term + rnd.randint(0, 5)), '对公户', round(tot - dep, 2), '项目收款', cu, f'{name}尾款', code))
            if unit[cu][2] == '是':
                fp.append(dict(date=dd_, dir='开出', unit=cu, no=f'{zlib.crc32(code.encode()) % 90000000 + 10000000}', kind='数电专票',
                               amt=round(tot / 1.06, 2), tax=round(tot - round(tot / 1.06, 2), 2), ref=code))
        # the costs: 投放费 paid to the platform at the start; the rest owed to the supplier (费用登记) when the work is done, or paid on the spot
        end = dd_ or END
        span = max(1, (min(end, END) - max(ws, OPEN)).days)
        done = 1.0 if ws >= OPEN else max(0.0, (end - OPEN).days / max(1, (end - ws).days))
        for cat, (sup, share) in costs.items():
            a_all = round(tot * share * done * rnd.uniform(0.92, 1.06), -1)
            if cat == '媒体投放费':
                plat = '巨量引擎' if '抖音' in name or '年货' in name else '腾讯广告'
                spent = 0
                for k, part in enumerate((0.5, 0.5)):
                    day = max(ws, OPEN) + dt_.timedelta(days=int(span * 0.4 * k))
                    if day > END:
                        continue
                    cash(day, '对公户', -round(a_all * part, -1), '付供应商款', plat, f'{name}投放充值')
                    fy.append(dict(date=day, unit=plat, cat=cat, amt=round(a_all * part, -1), proj=code, no=f'TF{day:%m%d}', memo=f'{name}投放消耗'))
                    spent += round(a_all * part, -1)
                fp.append(dict(date=min(end, END), dir='收到', unit=plat, no=f'{zlib.crc32((code + plat).encode()) % 90000000 + 10000000}',
                               kind='数电普票', amt=round(spent, 2), tax=0))     # the platform invoices what was spent
                continue
            day = max(ws, OPEN) + dt_.timedelta(days=int(span * 0.6))
            if day > END:
                day = END
            if sup:
                fy.append(dict(date=day, unit=sup, cat=cat, amt=a_all, proj=code, no=f'{sup[:2]}{day:%m%d}', memo=f'{name}{cat}'))
                if unit[sup][2] == '是':          # 印刷厂开专票
                    fp.append(dict(date=day, dir='收到', unit=sup, no=f'{zlib.crc32((code + sup).encode()) % 90000000 + 10000000}',
                                   kind='数电专票', amt=round(a_all / 1.13, 2), tax=round(a_all - round(a_all / 1.13, 2), 2)))
                pay = day + dt_.timedelta(days=(unit[sup][4] or 0) + rnd.randint(1, 6))
                due.append((pay, '对公户', -a_all, '付欠的费用', sup, f'付{sup}（{name}）', None))
            else:
                cash(day, '对公户' if a_all > 3000 else '现金', -a_all, cat, None, f'{name}{cat}', proj=code)
    # retainers: one row a month, invoiced at the month end, paid in 15 days
    m = OPEN
    while m <= END:
        last = _next(m, 1) - dt_.timedelta(days=1)
        for cu, ch, content, price, start in RETAINER:
            if m < start:
                continue
            qty = 1 if ch == '新媒体代运营' else rnd.randint(4, 9)
            a = xr(qty * price)
            sv.append(dict(date=last, ch=ch, unit=cu, sales='周敏', no=f'FW{last:%y%m}{cu[:1]}', content=f'{last.month}月{content}', qty=qty,
                           price=price))
            if unit[cu][2] == '是':
                fp.append(dict(date=last, dir='开出', unit=cu, no=f'{zlib.crc32((cu + str(last)).encode()) % 90000000 + 10000000}',
                               kind='数电专票', amt=round(a / 1.06, 2), tax=round(a - round(a / 1.06, 2), 2), ref=f'FW{last:%y%m}{cu[:1]}'))
            due.append((last + dt_.timedelta(days=15), '对公户', a, '项目收款', cu, f'{last.month}月服务费', None))
        m = _next(m, 1)
    due.append((d(2026, 8, 12), '对公户', 36000, '项目收款', '华润置地营销中心', '上个项目的尾款', None))
    due.append((d(2026, 8, 20), '对公户', -8600, '付供应商款', '光影器材租赁', '付7月器材租赁', None))
    day = OPEN
    while day <= END:
        y, mo, dd = day.year, day.month, day.day
        last = (day + dt_.timedelta(days=1)).month != mo
        for x in [x for x in due if x[0] == day]:
            _, acc, amt, cat, u, memo, code = x
            cash(day, acc, amt, cat, u, memo, proj=code)
        due = [x for x in due if x[0] != day]
        if last:
            cash(day, '对公户', -46000, '编导摄像工资', None, f'{mo}月编导、摄像、剪辑工资')
            cash(day, '对公户', -12500, '销售人员工资', None, f'{mo}月商务工资')
            cash(day, '对公户', -15800, '管理人员工资', None, f'{mo}月行政、财务工资')
        if dd == 5:
            cash(day, '对公户', -16000, '房租物业', '写字楼物业', f'{mo}月办公室、摄影棚租金')
        if dd == 15:
            cash(day, '对公户', -6900, '社保', None, f'{mo}月社保')
            cash(day, '对公户', -round(rnd.uniform(5000, 9000), 2), '税金及附加', None, '上月增值税、附加')
        if dd == 18:
            cash(day, '对公户', -round(rnd.uniform(1200, 1800), 2), '水电网络', None, f'{mo}月水电、宽带')
            cash(day, '支付宝', -round(rnd.uniform(800, 1500), -1), '软件会员', None, '剪辑软件、素材会员')
        if dd == 22:
            cash(day, '现金', -round(rnd.uniform(400, 1200), 2), '办公费', None, '办公用品')
            cash(day, '微信', -round(rnd.uniform(800, 2400), -1), '业务招待费', None, '客户吃饭')
            cash(day, '现金', -round(rnd.uniform(300, 900), 2), '交通差旅', None, '打车、停车')
        if dd == 10 and day > OPEN:
            cash(day, '对公户', -round(rnd.uniform(6000, 12000), -2), '业务提成', None, '上月接单提成')
        if (mo, dd) in ((9, 26), (12, 26)):
            cash(day, '对公户', round(rnd.uniform(6000, 12000), -2), '平台返点', '巨量引擎', '投放返点')
        if day == d(2026, 9, 8):
            cash(day, '对公户', -12800, '购置资产', None, '航拍无人机', asset='ZC-003')
        if day == d(2026, 11, 3):
            cash(day, '对公户', -9600, '购置资产', None, '剪辑电脑', asset='ZC-004')
        if day == d(2026, 12, 28):
            cash(day, '对公户', -40000, '老板取款', None, '老板取款')
        if day.weekday() == 0:
            for acc, keep in (('微信', 3000), ('支付宝', 2000)):
                if bal[acc] < keep:
                    cash(day, '对公户', -keep, '内部转账', None, f'对公户转到{acc}', peer=acc)
            if bal['现金'] < 2500:
                cash(day, '对公户', -5000, '内部转账', None, '对公户取现备用', peer='现金')
        day += dt_.timedelta(days=1)
    tz.append(dict(date=d(2026, 10, 30), unit='明德教育', type='销售折让抹零', amt=800, memo='投放结算差额'))
    zc += [dict(code='ZC-001', name='电影摄像机', cat='电子设备', date=d(2025, 5, 10), cost=68000, use='项目', note='拍摄'),
           dict(code='ZC-002', name='灯光套装', cat='机器设备', date=d(2025, 5, 10), cost=22000, use='项目', note='拍摄'),
           dict(code='ZC-003', name='航拍无人机', cat='电子设备', date=d(2026, 9, 8), cost=12800, use='项目', note='拍摄'),
           dict(code='ZC-004', name='剪辑电脑', cat='电子设备', date=d(2026, 11, 3), cost=9600, use='管理', note='后期')]
    for L in (fy, fp, zj, sv):
        L.sort(key=lambda r: r['date'])
    return dict(zj=zj, fy=fy, tz=tz, fp=fp, zc=zc, qc=qc, sv=sv, bal=bal)


def book():
    from ind_media import CFG
    D = data()
    units = [{k: v for k, v in zip(('name', 'type', 'inv', 'ch', 'term', 'ar0', 'ap0', 'or0', 'op0', 'ni0', 'nr0', 'note'), u)
              if v is not None and v != ''} for u in UNITS]
    projects = [dict(code=p[0], name=p[1], unit=p[2], sdate=p[3], amt=p[4], chg=p[5] or None, ddate=p[7], c0=p[8], r0=p[9],
                     sales='周敏' if p[4] < 150000 else '陈导') for p in PROJECTS]
    return dict(
        settings=dict(name='星火文化传媒', open=OPEN, term=30),
        companies=list(CFG['companies']),
        accounts=ACCOUNTS,
        categories=list(CFG['categories']),
        lists=dict(ch=[c for c, _ in CFG['channels']]),
        units=units,
        projects=projects,
        rows={k: D[k] for k in ('zj', 'fy', 'tz', 'fp', 'zc', 'qc', 'sv')},
    )


def audit():
    D = data()
    b = book()
    bal = {a[0]: a[3] for a in ACCOUNTS}
    low = {}
    for r in b['rows']['zj']:
        v = (r.get('inc') or 0) - (r.get('exp') or 0)
        bal[r['acc']] += v
        if r.get('peer'):
            bal[r['peer']] -= v
        for a in (r['acc'], r.get('peer')):
            if a:
                low[a] = min(low.get(a, 0), bal[a])
    return dict(rows={k: len(v) for k, v in b['rows'].items()}, end={k: round(v) for k, v in bal.items()},
                low={k: round(v) for k, v in low.items() if v < 0})


def fill(wb):
    from tbook import fill_book
    fill_book(wb, book())


def fill_report(wb):
    wb['往来对账单']['B3'] = '城市银行'


if __name__ == '__main__':
    print(audit())
