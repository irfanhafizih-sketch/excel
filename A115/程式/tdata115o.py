"""Fake platform orders for the tests (and 示范): the order book's month sheets, 客户绑定, 充电枪, and the 财付通 arrivals in 资金台帐.
2025-10 .. 2026-03 (+ two test-only months with a bad header). Each month sheet is (header row, title rows before it, data rows, extra rows):
  2025-10 header on row 2 (A2), the plain export columns; 2025-11 a title line first (header on row 3), columns in another order plus 车牌号;
  2025-12 some 结算时间 as real datetimes, a 支付宝 order (别的支付方式), 撤消 orders, an order of 2025-11-30 (pasted in the wrong month);
  2026-01 the export pasted twice (a second header row in the middle); 2026-02 groups with no unit / a unit not in 往来单位, a gun not registered,
  the group 星A组 that must not match the binding 星*组; 2026-03 discounts on 授信 and 微信 orders; 2026-04 no orders.
  test-only: 2026-05 header without 订单状态 (表头缺栏位); 2026-06 text but no 订单号 header (表头没找到)."""
import datetime as dt

D = dt.date
DTm = dt.datetime
WXU = '微信小程序（财付通）'

H_BASE = ['运营商', '订单号', '充电枪编号', '站点', '支付方式', '集团名称', '开始时间', '结束时间', '结算时间', '充电时长', '订单状态', '订单金额', '充电账单实收',
          '优惠金额', '电费(原)', '服务费(原)', '电量', '尖期电量', '峰期电量', '平期电量', '谷期电量', '深谷期电量']
H_SHUF = ['订单号', '结算时间', '支付方式', '订单状态', '集团名称', '充电枪编号', '电量', '订单金额', '优惠金额', '充电账单实收', '电费(原)', '服务费(原)',
          '峰期电量', '平期电量', '谷期电量', '尖期电量', '深谷期电量', '运营商', '站点', '开始时间', '结束时间', '充电时长', '车牌号']

# 客户绑定：平台集团名称、往来单位、备注、提示
BINDS = [('甲车队A', '甲车队', '', ''), ('甲车队B', '甲车队', '同一家两个集团名称', ''), ('乙物流', '乙物流', '', ''), ('丙运输', '丙运输', '', ''),
         ('戊空单位', None, '', '没填往来单位（这个集团的授信订单记到待查）'), ('己错单位', '不存在单位', '', ''),
         ('乙物流', '丙运输', '', '集团名称重复（只认上面那一行）'), (None, '甲车队', '', '没填平台集团名称'),
         ('星*组', '丙运输', '', '注意：名称里有 * 或 ?（照样按名称对）')]
# 充电枪：编号、桩号、类型、功率、提示
GUNS = [('G-01', '1号桩A', '超充', 480, ''), ('G-02', '1号桩B', '超充', 480, ''), ('G-03', '2号桩A', '快充', 160, ''), ('G-04', '2号桩B', '快充', None, ''),
        ('G-01', '重复', '超充', 480, '充电枪编号重复（只认上面那一行）'), ('G-05', '3号桩', '交流', 7, '注意：类型不是超充、快充、慢充'),
        ('G-06', '4号桩', '快充', '大', '功率要填数字')]


def _o(n, gun, pay, grp, tm, kwh, fe, fs, disc=0.0, st='完成', tou=None):
    """one order: (订单号, 枪, 支付, 集团, 结算时间, 状态, 订单金额, 实收, 优惠, 电费, 服务费, 电量, 尖, 峰, 平, 谷, 深谷, 时长)"""
    amt = round(fe + fs, 2)
    paid = round(amt - disc, 2) if pay == '微信支付' else 0
    if st != '完成':
        paid = 0
    j, p, f, v, d = tou if tou else (0, round(kwh * 0.3, 3), round(kwh * 0.3, 3), round(kwh * 0.4, 3), 0)
    return dict(ono=n, gun=gun, pay=pay, grp=grp, tm=tm, st=st, amt=amt, paid=paid, disc=disc, fe=fe, fs=fs, kwh=kwh, kj=j, kp=p, kf=f,
                kv=v, kd=d, mins=str(int(kwh // 5) + 10))


def _month(y, m, specs):
    """specs: (day, hh, gun, pay, grp, kwh, fe, fs[, disc[, st[, tm_override]]])"""
    out = []
    for k, s in enumerate(specs, 1):
        day, hh, gun, pay, grp, kwh, fe, fs = s[:8]
        disc = s[8] if len(s) > 8 else 0.0
        st = s[9] if len(s) > 9 else '完成'
        tm = s[10] if len(s) > 10 else f'{y}-{m:02d}-{day:02d} {hh:02d}:15:30'
        out.append(_o(f'P{y}{m:02d}{k:04d}', gun, pay, grp, tm, kwh, fe, fs, disc, st))
    return out


SX, WX, ZFB = '授信支付', '微信支付', '支付宝支付'


def orders(clean=False):
    """{(y, m): dict(head, title_rows, rows, header2_at)}: header2_at = index where the header is pasted again (2026-01)"""
    o = {}
    o[(2025, 10)] = dict(head=H_BASE, title=[], rows=_month(2025, 10, [
        (3, 9, 'G-01', SX, '甲车队A', 300, 210.5, 90.0), (3, 23, 'G-03', WX, '', 80, 56.0, 24.0), (4, 0, 'G-02', WX, '', 60, 42.0, 18.0),
        (10, 12, 'G-01', SX, '乙物流', 500, 350.0, 150.0), (15, 8, 'G-02', SX, '甲车队A', 400, 280.0, 120.0),
        (20, 18, 'G-04', WX, '甲车队A', 100, 70.0, 30.0), (31, 22, 'G-03', WX, '', 120, 84.0, 36.0)]))
    o[(2025, 11)] = dict(head=H_SHUF, title=['2025年11月 平台充电订单导出'], rows=_month(2025, 11, [
        (1, 7, 'G-01', SX, '甲车队B', 350, 245.0, 105.0), (2, 10, 'G-03', WX, '', 90, 63.0, 27.0), (2, 23, 'G-04', WX, '', 40, 28.0, 12.0),
        (8, 9, 'G-02', SX, '丁未绑定', 260, 182.0, 78.0), (12, 14, 'G-01', SX, '乙物流', 610, 427.0, 183.0),
        (18, 16, 'G-02', SX, '丁未绑定', 140, 98.0, 42.0), (25, 20, 'G-03', WX, '甲车队A', 75, 52.5, 22.5),
        (30, 21, 'G-01', SX, '甲车队A', 420, 294.0, 126.0)]))
    dec = _month(2025, 12, [
        (1, 6, 'G-01', SX, '甲车队A', 380, 266.0, 114.0), (5, 11, 'G-03', WX, '', 110, 77.0, 33.0),
        (6, 13, 'G-02', SX, '丙运输', 290, 203.0, 87.0, 0.0, '完成', DTm(2025, 12, 6, 13, 5, 0)),
        (6, 15, 'G-04', WX, '', 70, 49.0, 21.0, 0.0, '完成', DTm(2025, 12, 6, 15, 40, 0)),
        (9, 9, 'G-03', ZFB, '', 50, 35.0, 15.0), (12, 10, 'G-01', SX, '乙物流', 330, 231.0, 99.0, 0.0, '撤消'),
        (14, 18, 'G-02', WX, '', 20, 14.0, 6.0, 0.0, '撤消'), (20, 12, 'G-01', SX, '乙物流', 560, 392.0, 168.0),
        (30, 23, 'G-03', WX, '', 95, 66.5, 28.5), (31, 23, 'G-04', WX, '', 65, 45.5, 19.5)])
    dec.append(_o('P2025110999', 'G-01', SX, '甲车队A', '2025-11-30 23:58:00', 100, 70.0, 30.0))   # 贴错月份
    o[(2025, 12)] = dict(head=H_BASE, title=[], rows=dec)
    jan = _month(2026, 1, [
        (2, 8, 'G-01', SX, '甲车队A', 450, 315.0, 135.0), (3, 19, 'G-03', WX, '', 130, 91.0, 39.0), (8, 10, 'G-02', SX, '乙物流', 520, 364.0, 156.0),
        (15, 9, 'G-04', WX, '甲车队B', 60, 42.0, 18.0), (21, 13, 'G-01', SX, '丙运输', 310, 217.0, 93.0), (28, 17, 'G-03', WX, '', 140, 98.0, 42.0)])
    o[(2026, 1)] = dict(head=H_BASE, title=[], rows=jan, header2_at=3)
    o[(2026, 2)] = dict(head=H_BASE, title=[], rows=_month(2026, 2, [
        (1, 8, 'G-01', SX, '甲车队A', 410, 287.0, 123.0), (3, 11, 'G-02', SX, '戊空单位', 200, 140.0, 60.0),
        (7, 15, 'G-03', SX, '己错单位', 150, 105.0, 45.0), (9, 20, 'G-99', WX, '', 90, 63.0, 27.0), (11, 9, 'G-02', SX, '星A组', 120, 84.0, 36.0),
        (14, 10, 'G-01', SX, '星*组', 180, 126.0, 54.0), (20, 22, 'G-04', WX, '', 85, 59.5, 25.5), (28, 23, 'G-03', WX, '', 100, 70.0, 30.0)]))
    o[(2026, 3)] = dict(head=H_BASE, title=[], rows=_month(2026, 3, [
        (2, 7, 'G-01', SX, '甲车队A', 500, 350.0, 150.0, 20.0), (4, 9, 'G-03', WX, '', 120, 84.0, 36.0, 5.5), (9, 12, 'G-02', SX, '乙物流', 640, 448.0, 192.0),
        (16, 14, 'G-01', SX, '丙运输', 280, 196.0, 84.0, 90.0), (22, 18, 'G-04', WX, '甲车队A', 90, 63.0, 27.0), (31, 22, 'G-03', WX, '', 115, 80.5, 34.5)]))
    o[(2026, 4)] = dict(head=None, title=[], rows=[])
    if clean:                                # 示范：没有填错的（集团都绑定了、充电枪都登记了、没有贴错的）
        fix_g = {'丁未绑定': '乙物流', '戊空单位': '甲车队A', '己错单位': '丙运输', '星A组': '甲车队B', '星*组': '丙运输'}
        for spec in o.values():
            spec.pop('header2_at', None)
            rows = []
            for x in spec['rows']:
                if x['ono'] == 'P2025110999' or x['pay'] == ZFB:
                    continue
                x['grp'] = fix_g.get(x['grp'], x['grp'])
                x['gun'] = 'G-04' if x['gun'] == 'G-99' else x['gun']
                rows.append(x)
            spec['rows'] = rows
    if not clean:
        bad = [h for h in H_BASE if h != '订单状态']
        o[(2026, 5)] = dict(head=bad, title=[], rows=_month(2026, 5, [(3, 9, 'G-01', SX, '甲车队A', 100, 70.0, 30.0)]))
        o[(2026, 6)] = dict(head=None, title=['这里贴错了：没有表头'], rows=[])
    return o


def cells(spec):
    """the month sheet's cells {(row, col): value} as pasted from A2"""
    out = {}
    r = 2
    for t in spec['title']:
        out[(r, 1)] = t
        r += 1
    head = spec['head']
    if not head:
        return out
    key = {'订单号': 'ono', '充电枪编号': 'gun', '支付方式': 'pay', '集团名称': 'grp', '结算时间': 'tm', '订单状态': 'st', '订单金额': 'amt',
           '充电账单实收': 'paid', '优惠金额': 'disc', '电费(原)': 'fe', '服务费(原)': 'fs', '电量': 'kwh', '尖期电量': 'kj', '峰期电量': 'kp',
           '平期电量': 'kf', '谷期电量': 'kv', '深谷期电量': 'kd', '充电时长': 'mins'}
    const = {'运营商': '示范新能源（假资料）', '站点': '示范充电站', '车牌号': '示A12345'}

    def put_head(rr):
        for c, h in enumerate(head, 1):
            out[(rr, c)] = h
    put_head(r)
    r += 1
    for k, o in enumerate(spec['rows']):
        if spec.get('header2_at') == k:
            put_head(r)
            r += 1
        for c, h in enumerate(head, 1):
            if h in key:
                v = o[key[h]]
            elif h in ('开始时间', '结束时间'):
                v = o['tm'] if isinstance(o['tm'], str) else o['tm'].strftime('%Y-%m-%d %H:%M:%S')
            else:
                v = const.get(h)
            if v not in (None, ''):
                out[(r, c)] = v
        r += 1
    return out


def wx_days(o, rate=0.0054):
    """{date: (微信实收, 笔数, 手续费)} of the completed 微信 orders by 结算时间 date"""
    out = {}
    for (y, m), spec in o.items():
        if not spec['head'] or '订单状态' not in spec['head']:
            continue
        for x in spec['rows']:
            if x['st'] != '完成' or x['pay'] != '微信支付':
                continue
            t = x['tm']
            dd = D(int(t[:4]), int(t[5:7]), int(t[8:10])) if isinstance(t, str) else t.date()
            if (dd.year, dd.month) != (y, m):
                continue
            a, n, _ = out.get(dd, (0.0, 0, 0.0))
            out[dd] = (round(a + x['paid'], 2), n + 1, 0.0)
    return {dd: (a, n, round(a * rate + 1e-9, 2)) for dd, (a, n, _) in out.items()}


def wx_bank(o):
    """资金台帐 rows of the 财付通 arrivals (next day): (date, amount, tip); a missing arrival (12-31's money not yet in, 2026-02-20 not
    booked) and one day booked short (2026-01-03: 1 yuan less)"""
    rows = []
    for dd, (a, n, fee) in sorted(wx_days(o).items()):
        if dd in (D(2026, 2, 20), D(2026, 3, 31)):
            continue
        net = round(a - fee, 2)
        if dd == D(2026, 1, 3):
            net = round(net - 1, 2)
        rows.append((dd + dt.timedelta(days=1), net))
    return rows


def month_total(o, y, m):
    """订单金额－优惠 of the completed orders pasted in that month (what the 平台对账单 would say)"""
    return round(sum(x['amt'] - x['disc'] for x in o[(y, m)]['rows'] if x['st'] == '完成'), 2)
