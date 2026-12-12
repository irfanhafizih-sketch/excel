"""02 车辆检测服务 示范版的资料（模拟的半年帐：开账 2026-08-01，8 月～次年 1 月）：六家公司，主要业务在安达检测（年检、尾气检测），
安达汽修做保养维修，安达车务做代办，安达物业把一块场地租给洗车店，安达科技、安达投资只有少量往来和转账。订单按业务员每月汇总
（一个月三千多单），散客的微信、支付宝、刷卡每周汇总记一行，车队、4S 店、保险公司按月对账开票、下个月付款。"""
import random
import zlib
import datetime as dt_
from dfill import *

OPEN = d(2026, 8, 1)
END = d(2027, 1, 31)
COS = ['安达检测', '安达汽修', '安达车务', '安达物业', '安达科技', '安达投资']

ACCOUNTS = [('检测对公户', '安达检测', '银行公户', 386000), ('检测微信', '安达检测', '微信', 12000), ('检测支付宝', '安达检测', '支付宝', 8000),
            ('检测现金', '安达检测', '现金', 6000), ('汽修对公户', '安达汽修', '银行公户', 68000), ('汽修微信', '安达汽修', '微信', 4000),
            ('车务对公户', '安达车务', '银行公户', 26000), ('物业对公户', '安达物业', '银行公户', 52000), ('科技对公户', '安达科技', '银行公户', 18000),
            ('投资对公户', '安达投资', '银行公户', 300000), ('老板个人卡', '安达投资', '个人卡', 0)]

UNITS = [  # name, type, inv, ch, term, ar0, ap0, or0, op0, ni0, nr0, note
    ('个人车主', '客户', '否', '机动车年检', None, None, None, None, None, None, None, '散客（门店、线上预约的个人车主）'),
    ('顺风物流车队', '客户', '是', '机动车年检', 30, 46800, None, None, None, None, None, '货车年检、尾气检测，月结'),
    ('城运公交公司', '客户', '是', '机动车年检', 30, None, None, None, None, None, None, '公交车年检'),
    ('恒通汽车4S店', '客户', '是', '代办服务', 30, 12600, None, None, None, 12600, None, '新车上牌、二手车过户代办'),
    ('平安保险', '客户', '是', '保养维修', 45, None, None, None, None, None, None, '事故车维修（保险公司付）'),
    ('鸿运驾校', '客户', '否', '机动车年检', 15, None, None, None, None, None, None, '教练车年检、保养'),
    ('蓝天洗车店', '客户', '否', '场地租金', 0, None, None, None, None, None, None, '租物业的场地'),
    ('华胜汽配', '供应商', '是', None, 30, None, 18600, None, None, None, None, '机油、滤芯、刹车片'),
    ('检测设备服务公司', '供应商', '是', None, 30, None, None, None, None, None, None, '检测线维护、计量校准'),
    ('智联监管平台', '供应商', '是', None, 30, None, None, None, None, None, None, '联网监管、预约系统'),
    ('供电公司', '供应商', '否', None, 15, None, None, None, None, None, None, '电费'),
    ('工业园管委会', '其他', '否', None, None, None, None, 30000, None, None, None, '检测场地的房东，押金三万'),
    ('刘洋', '员工', '否', None, None, None, None, None, None, None, None, '业务员（车队、驾校）'),
    ('陈静', '员工', '否', None, None, None, None, None, None, None, None, '业务员（4S 店、保险公司）'),
    ('王磊', '员工', '否', None, None, None, None, None, None, None, None, '门店主管'),
]

# monthly order summaries: (company, 收入项目, customer, 业务员, orders (lo, hi), price, 汇总单号前缀, every month)
SUMMARIES = [
    ('安达检测', '机动车年检', '个人车主', '门店', (1650, 1950), 270, 'NJ'),
    ('安达检测', '尾气检测', '个人车主', '门店', (420, 560), 80, 'WQ'),
    ('安达检测', '机动车年检', '顺风物流车队', '刘洋', (300, 380), 420, 'NJ'),
    ('安达检测', '尾气检测', '顺风物流车队', '刘洋', (280, 360), 90, 'WQ'),
    ('安达检测', '机动车年检', '城运公交公司', '刘洋', (60, 110), 450, 'NJ'),
    ('安达检测', '机动车年检', '鸿运驾校', '刘洋', (30, 60), 300, 'NJ'),
    ('安达汽修', '保养维修', '个人车主', '门店', (240, 320), 380, 'BY'),
    ('安达汽修', '保养维修', '平安保险', '陈静', (18, 30), 2600, 'BY'),
    ('安达车务', '代办服务', '恒通汽车4S店', '陈静', (90, 140), 300, 'DB'),
    ('安达车务', '代办服务', '个人车主', '门店', (60, 100), 200, 'DB'),
]


def _next(day, dd):
    return d(day.year + (day.month // 12), day.month % 12 + 1, dd)


def data():
    rnd = random.Random(20261218)
    acc_co = {a[0]: a[1] for a in ACCOUNTS}
    bal = {a[0]: a[3] for a in ACCOUNTS}
    zj, fy, tz, fp, zc, qc, sv = [], [], [], [], [], [], []
    due = []
    unit = {u[0]: u for u in UNITS}
    retail_week = {}                                    # (company, week monday) -> 散客 amount to collect

    def cash(day, acc, amt, cat=None, u=None, memo=None, bmon=None, peer=None, asset=None, no=None, bco=None):
        amt = round(amt, 2)
        if amt == 0:
            return
        row = dict(date=day, acc=acc, memo=memo, no=no)
        row['inc' if amt > 0 else 'exp'] = abs(amt)
        for k, v in (('cat', cat), ('unit', u), ('bmon', bmon), ('peer', peer), ('asset', asset), ('bco', bco)):
            if v:
                row[k] = v
        zj.append(row)
        bal[acc] += amt
        if peer:
            bal[peer] -= amt

    m = OPEN
    while m <= END:
        last = _next(m, 1) - dt_.timedelta(days=1)
        for k, (co, ch, cu, sales, (lo, hi), price, pre) in enumerate(SUMMARIES, 1):
            qty = rnd.randint(lo, hi)
            no = f'{pre}{last:%y%m}-{k:02d}'
            row = dict(date=last, co=co, ch=ch, unit=cu, sales=sales, no=no, content=f'{last.month}月{ch}订单汇总', qty=qty, price=price)
            if co == COS[0]:
                row.pop('co')
            sv.append(row)
            amt = xr(qty * price)
            if cu == '个人车主':
                # 散客 paid on the spot: spread over the weeks of the month
                days = [m + dt_.timedelta(days=i) for i in range((last - m).days + 1)]
                for dd_ in days:
                    wk = dd_ - dt_.timedelta(days=dd_.weekday()) + dt_.timedelta(days=7)
                    retail_week[(co, wk)] = retail_week.get((co, wk), 0) + amt / len(days)
            else:
                if unit[cu][2] == '是':
                    fp.append(dict(date=last, dir='开出', co=co if co != COS[0] else None, unit=cu,
                                   no=f'{zlib.crc32(no.encode()) % 90000000 + 10000000}', kind='数电专票',
                                   amt=round(amt / 1.06, 2), tax=round(amt - round(amt / 1.06, 2), 2), ref=no))
                term = unit[cu][4] or 0
                acc = {'安达检测': '检测对公户', '安达汽修': '汽修对公户', '安达车务': '车务对公户'}[co]
                due.append((last + dt_.timedelta(days=term + rnd.randint(1, 6)), acc, amt, '订单收款', cu, f'{last.month}月{ch}款（{no}）', None))
        # 物业's site rent from the car wash (服务收入 at the month start, paid that week)
        sv.append(dict(date=m, co='安达物业', ch='场地租金', unit='蓝天洗车店', sales=None, no=f'ZJ{m:%y%m}', content=f'{m.month}月场地租金',
                       qty=1, price=8000))
        due.append((m + dt_.timedelta(days=3), '物业对公户', 8000, '订单收款', '蓝天洗车店', f'{m.month}月场地租金', None))
        m = _next(m, 1)
    # opening receivables collected in August
    due.append((d(2026, 8, 10), '检测对公户', 46800, '订单收款', '顺风物流车队', '7月检测费', None))
    due.append((d(2026, 8, 12), '车务对公户', 12600, '订单收款', '恒通汽车4S店', '7月代办费', None))
    due.append((d(2026, 8, 15), '汽修对公户', -18600, '付供应商款', '华胜汽配', '付7月配件款', None))

    day = OPEN
    while day <= END:
        y, mo, dd = day.year, day.month, day.day
        last = (day + dt_.timedelta(days=1)).month != mo
        wd = day.weekday()
        # 散客 money every Monday (last week's 微信、支付宝、刷卡); and the month's tail at the month end
        if wd == 0:
            for co in ('安达检测', '安达汽修', '安达车务'):
                a = retail_week.pop((co, day), 0)
                if a > 0:
                    if co == '安达检测':
                        cash(day, '检测微信', a * 0.55, '订单收款', '个人车主', '上周散客微信收款')
                        cash(day, '检测支付宝', a * 0.25, '订单收款', '个人车主', '上周散客支付宝收款')
                        cash(day, '检测对公户', a * 0.20, '订单收款', '个人车主', '上周散客刷卡收款')
                    elif co == '安达汽修':
                        cash(day, '汽修微信', a * 0.6, '订单收款', '个人车主', '上周散客收款')
                        cash(day, '汽修对公户', a * 0.4, '订单收款', '个人车主', '上周散客刷卡收款')
                    else:
                        cash(day, '车务对公户', a, '订单收款', '个人车主', '上周散客代办费')
            for acc, to, keep in (('检测微信', '检测对公户', 15000), ('检测支付宝', '检测对公户', 10000), ('汽修微信', '汽修对公户', 5000)):
                if bal[acc] - keep > 2000:
                    cash(day, acc, -round(bal[acc] - keep, -2), '内部转账', None, f'{acc}提现到对公户', peer=to)
            if bal['检测现金'] < 3000:
                cash(day, '检测对公户', -5000, '内部转账', None, '取现备用', peer='检测现金')
        for x in [x for x in due if x[0] == day]:
            _, acc, amt, cat, u, memo, ex = x
            cash(day, acc, amt, cat, u, memo)
        due = [x for x in due if x[0] != day]
        if last:
            cash(day, '检测对公户', -215000, '检测员工资', None, f'{mo}月检测员、引车员工资')
            cash(day, '汽修对公户', -42000, '技师工资', None, f'{mo}月技师工资')
            cash(day, '车务对公户', -16000, '销售人员工资', None, f'{mo}月代办员工资')
            cash(day, '检测对公户', -28000, '销售人员工资', None, f'{mo}月业务员工资')
            cash(day, '检测对公户', -36000, '管理人员工资', None, f'{mo}月管理人员工资')
            # bills owed: 电费、监管系统、设备维护 (费用登记), paid next month
            for cat, u, lo, hi, pday, co in (('水电费', '供电公司', 26000, 34000, 12, '安达检测'),
                                             ('监管系统服务费', '智联监管平台', 9800, 9800, 20, '安达检测'),
                                             ('设备维护校准', '检测设备服务公司', 6000, 14000, 25, '安达检测'),
                                             ('配件材料', '华胜汽配', 88000, 108000, 15, '安达汽修')):
                a = round(rnd.uniform(lo, hi), 2)
                row = dict(date=day, unit=u, cat=cat, amt=a, no=f'ZD{day:%y%m}{u[:1]}', memo=f'{mo}月{cat}')
                if co != COS[0]:
                    row['co'] = co
                fy.append(row)
                acc = '汽修对公户' if co == '安达汽修' else '检测对公户'
                due.append((_next(day, pday), acc, -a, '付欠的费用', u, f'付{mo}月{cat}', None))
                if u in ('华胜汽配', '智联监管平台', '检测设备服务公司'):
                    fp.append(dict(date=day, dir='收到', co=co if co != COS[0] else None, unit=u,
                                   no=f'{zlib.crc32((u + str(day)).encode()) % 90000000 + 10000000}', kind='数电专票',
                                   amt=round(a / 1.13, 2), tax=round(a - round(a / 1.13, 2), 2)))
        if dd == 5:
            cash(day, '检测对公户', -60000, '场地租金', '工业园管委会', f'{mo}月检测场地租金')
        if dd == 10:
            pm = d(y, mo - 1, 1) if mo > 1 else d(y - 1, 12, 1)
            cash(day, '检测对公户', -round(rnd.uniform(26000, 32000), -2), '业务提成', None, f'{pm.month}月业务提成', bmon=pm if pm >= OPEN else None)
        if dd == 15:
            cash(day, '检测对公户', -32600, '社保', None, f'{mo}月社保')
            cash(day, '汽修对公户', -6800, '社保', None, f'{mo}月社保')
            cash(day, '检测对公户', -round(rnd.uniform(18000, 26000), 2), '税金及附加', None, '上月增值税、附加')
            cash(day, '物业对公户', -round(rnd.uniform(300, 600), 2), '税金及附加', None, '上月税费')
        if dd == 18:
            cash(day, '检测对公户', -round(rnd.uniform(4000, 9000), -2), '检测耗材', None, '检测报告纸、标签')
            cash(day, '检测支付宝', -round(rnd.uniform(3000, 6000), -2), '推广费', None, '平台推广')
        if dd == 22:
            cash(day, '检测现金', -round(rnd.uniform(500, 1500), 2), '办公费', None, '办公用品')
            cash(day, '检测微信', -round(rnd.uniform(800, 3000), -1), '业务招待费', None, '客户吃饭')
            cash(day, '检测对公户', -round(rnd.uniform(1500, 3000), 2), '车辆费用', None, '公司车油费、过路费')
            cash(day, '科技对公户', -2600, '其他费用', None, '预约小程序服务器、短信')
        # group money: 投资 lends to 汽修 in a tight month, 检测 pays the 投资 back; the boss takes money out at the year end
        if day == d(2026, 9, 1):
            cash(day, '投资对公户', -60000, '内部转账', None, '转给汽修周转', peer='汽修对公户')
        if day == d(2026, 12, 1):
            cash(day, '汽修对公户', -40000, '内部转账', None, '还投资公司', peer='投资对公户')
        if day == d(2026, 10, 8):
            cash(day, '检测对公户', -150000, '内部转账', None, '转到投资公司', peer='投资对公户')
        if day == d(2026, 12, 28):
            cash(day, '检测对公户', -500000, '内部转账', None, '转到投资公司', peer='投资对公户')
        if day == d(2026, 12, 30):
            cash(day, '投资对公户', -650000, '老板取款', None, '老板取款')
        if day == d(2026, 9, 20):
            cash(day, '检测对公户', -186000, '购置资产', None, '新增一条尾气检测线', asset='ZC-003')
        if day == d(2026, 11, 6):
            cash(day, '投资对公户', -5000, '员工借支', '王磊', '王磊借支', bco='安达检测')
        day += dt_.timedelta(days=1)
    tz.append(dict(date=d(2026, 12, 31), unit='顺风物流车队', type='销售折让抹零', amt=320, memo='年底对账抹零'))
    zc += [dict(code='ZC-001', name='机动车安全检测线', cat='机器设备', date=d(2024, 6, 1), cost=860000, use='管理', note='检测站'),
           dict(code='ZC-002', name='举升机、四轮定位仪', cat='机器设备', co='安达汽修', date=d(2025, 3, 1), cost=126000, use='管理', note='汽修车间'),
           dict(code='ZC-003', name='尾气检测线', cat='机器设备', date=d(2026, 9, 20), cost=186000, use='管理', note='检测站'),
           dict(code='ZC-004', name='业务用车', cat='运输工具', date=d(2025, 9, 1), cost=98000, use='销售', note='')]
    for L in (fy, fp, zj, sv):
        L.sort(key=lambda r: r['date'])
    for r in fp:
        if r.get('co') is None:
            r.pop('co', None)
    return dict(zj=zj, fy=fy, tz=tz, fp=fp, zc=zc, qc=qc, sv=sv, bal=bal)


def book():
    from ind_vehicle import CFG
    D = data()
    units = [{k: v for k, v in zip(('name', 'type', 'inv', 'ch', 'term', 'ar0', 'ap0', 'or0', 'op0', 'ni0', 'nr0', 'note'), u)
              if v is not None and v != ''} for u in UNITS]
    return dict(
        settings=dict(name='安达车检集团', open=OPEN, term=30),
        companies=list(COS),
        accounts=[(a[0], COS.index(a[1]) + 1, a[2], a[3]) for a in ACCOUNTS],
        categories=list(CFG['categories']),
        lists=dict(ch=[c for c, _ in CFG['channels']]),
        units=units,
        rows={k: D[k] for k in ('zj', 'fy', 'tz', 'fp', 'zc', 'qc', 'sv')},
    )


def audit():
    D = data()
    b = book()
    bal = {a[0]: a[3] for a in b['accounts']}
    low = {}
    for r in b['rows']['zj']:
        v = (r.get('inc') or 0) - (r.get('exp') or 0)
        bal[r['acc']] += v
        if r.get('peer'):
            bal[r['peer']] -= v
        for a in (r['acc'], r.get('peer')):
            if a:
                low[a] = min(low.get(a, 0), bal[a])
    rev = sum(r['qty'] * r['price'] for r in b['rows']['sv'])
    return dict(rows={k: len(v) for k, v in b['rows'].items()}, end={k: round(v) for k, v in bal.items()},
                low={k: round(v) for k, v in low.items() if v < 0}, revenue=round(rev),
                orders=sum(r['qty'] for r in b['rows']['sv'] if r['date'] == d(2026, 10, 31)))


def fill(wb):
    from tbook import fill_book
    fill_book(wb, book())


def fill_report(wb):
    wb['往来对账单']['B3'] = '顺风物流车队'


if __name__ == '__main__':
    print(audit())
