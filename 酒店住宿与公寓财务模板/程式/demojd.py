"""示范版（酒店公寓）的模拟账（不是客户的）：临江悦居酒店管理有限公司，开账 2026-09-01，2026-09～2027-01 跨年。
一天一天模拟一间 20 间客房的酒店和 12 间公寓（10 间长租、2 间按天卖）：订单（散客、携程、美团、飞猪、两家协议单位，钟点房，取消的，
跨月住的），前台收钱和押金，渠道结算、付佣金，公寓租约（月付、季付、半年付，新签、提前退租、到期、押金抵租金、没收押金、欠租），
布草洗涤、水电、物业、房租、消耗品、维修、工资社保、税、借款利息、资产（买门锁、卖旧电视），每周把微信、支付宝、刷卡、现金转到银行。
开账那天的余额（往来单位的应收预收、押金、员工欠薪、代扣社保）按开账以前模拟出来的账算，所以账跟钱对得上。
make(small=False) -> (book, info)：small=True 是小一点的（8 间客房、4 间公寓、两个月），给 JD_SMALL=1 的假资料测试用。"""
import datetime as dt
import random
from decimal import Decimal, ROUND_HALF_UP
from layoutjd import *
import presetsjd as P

D = dt.date
DAY = dt.timedelta(days=1)


def xr(x, n=2):
    """Excel / LibreOffice ROUND (15 significant digits, then half away from zero)"""
    if x == 0:
        return 0.0
    return float(Decimal(repr(float(f'{x:.15g}'))).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def eom(d):
    nx = D(d.year + (d.month == 12), d.month % 12 + 1, 1)
    return nx - DAY


def edate(d, k):
    y, m = divmod(d.month - 1 + k, 12)
    y += d.year
    m += 1
    last = eom(D(y, m, 1)).day
    return D(y, m, min(d.day, last))


def frac(s, d):
    """months of a lease from 起租 s through day d: 整月＝1，头尾＝天数÷当月天数（跟报表本的公式一样）"""
    if d < s:
        return 0.0
    dim = lambda x: eom(x).day
    if (d.year, d.month) == (s.year, s.month):
        return (d - s).days / dim(s) + 1 / dim(s)
    return ((eom(s) - s).days + 1) / dim(s) + ((d.year - s.year) * 12 + d.month - s.month - 1) + d.day / dim(d)


def yymmdd(d):
    return d.strftime('%y%m%d')


# ===================================================================== 设置
NAME = '临江悦居酒店管理有限公司'
OPEN = D(2026, 9, 1)
SIM0 = D(2026, 8, 1)

HOTEL_TYPES = {'大床房': 268, '双床房': 298, '家庭房': 368, '套房': 498}
ACCOUNTS = [('前台现金', '现金', 3000, '前台收的现金，留 3,000 备用，多的存银行'), ('公司银行', '银行', 268000, '对公账户'),
            ('微信收款', '微信', 0, '前台收款码，每周一转银行'), ('支付宝收款', '支付宝', 0, '前台收款码，每周一转银行'),
            ('POS刷卡', '其他', 0, '银行卡刷卡，每周一结算到公司银行'), ('老板个人卡', '个人卡', 0, '老板替公司付的钱')]
CHANNELS = [('携程', 0.12, 0.95), ('美团', 0.10, 0.92), ('飞猪', 0.10, 0.93)]
AGREE = [('华信科技有限公司', 0.80), ('江城建设集团', 0.82)]
SUPPLIERS = [('洁丽布草洗涤厂', '供应商', '床单、毛巾洗涤，月结，下个月 15 号付'), ('城南物业管理公司', '供应商', '物业费每月 5 号付'),
             ('国网供电公司', '供应商', '电费，月底出账单，下个月 10 号付'), ('自来水公司', '供应商', '水费，月底出账单，下个月 10 号付'),
             ('恒达维修服务部', '供应商', '空调、热水器、门锁维修'), ('美宿用品商行', '供应商', '洗漱用品、拖鞋、矿泉水'),
             ('安居智能科技', '供应商', '智能门锁'), ('鑫源实业', '供应商', '房东：整栋楼的租金每季度预付'), ('电信公司', '供应商', '宽带、IPTV'),
             ('农商银行', '其他', '经营贷款')]
EMPLOYEES = [('刘强', '公共', '店长', 7500, 790, 1850, 45), ('李梅', '酒店', '前台', 4200, 440, 1040, 0),
             ('张华', '酒店', '前台', 4000, 420, 990, 0), ('王芳', '酒店', '客房保洁', 3600, 380, 890, 0),
             ('赵丽', '公寓', '公寓保洁', 3600, 380, 890, 0), ('陈刚', '公寓', '公寓管家', 4500, 470, 1110, 0)]
CAT_SEG = {'布草洗涤': '酒店', '客房消耗品': '酒店', '水电燃气': '公共', '物业管理费': '公共', '房屋租金': '公共', '维修保养': None,
           '保洁服务': '公寓', '网络电视': '公共', '渠道推广费': '酒店', '广告推广': '公共', '办公费': '公共', '业务招待费': '公共',
           '差旅交通': '公共', '其他费用': '公共', '银行手续费': '公共', '利息支出': '公共', '税费': '公共', '企业所得税': '公共',
           '罚款滞纳金': '公共', '利息收入': '公共', '其他收入': '酒店', '处置资产收入': '酒店'}
SURN = '王李张刘陈杨黄赵吴周徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾肖田董袁潘于蒋蔡余杜叶程苏魏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦付方白邹孟熊秦邱江尹薛闫段雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤'


def make(small=False, end=None):
    """end: 模拟到哪一天（空＝2027-01-31，small＝2026-10-31）；perfjd 用一年的量"""
    rnd = random.Random(20261219 if not small else 7)
    END = end or (D(2027, 1, 31) if not small else D(2026, 10, 31))
    # ---------------------------------------------------------------- 房间
    rooms = []
    hotel = ([(f'20{i}', '大床房') for i in range(1, 9)] + [(f'2{i}', '双床房') for i in range(10, 16)] +
             [(f'30{i}', '家庭房') for i in range(1, 5)] + [('305', '套房'), ('306', '套房')])
    if small:
        hotel = [('201', '大床房'), ('202', '大床房'), ('203', '大床房'), ('210', '双床房'), ('211', '双床房'), ('301', '家庭房'),
                 ('302', '家庭房'), ('305', '套房')]
    for no, tp in hotel:
        rooms.append(dict(no=no, seg='酒店', type=tp, floor=int(no[0]), rate=HOTEL_TYPES[tp], rent=None, start=None, stop=None, note=None))
    apt = ([(f'A10{i}', '一室一厅', 168, 2800) for i in range(1, 9)] + [(f'A20{i}', '两室一厅', 238, 3800) for i in range(1, 5)])
    if small:
        apt = [('A101', '一室一厅', 168, 2800), ('A102', '一室一厅', 168, 2800), ('A107', '一室一厅', 168, 2800), ('A202', '两室一厅', 238, 3800)]
    for no, tp, rate, rent in apt:
        rooms.append(dict(no=no, seg='公寓', type=tp, floor=1 if no[1] == '1' else 2, rate=rate, rent=rent, start=None, stop=None,
                          note='按天卖' if no in ('A107', 'A108') else None))
    if not small:
        # 306 套房 12 月 1 日起停用（改成员工宿舍）
        for r in rooms:
            if r['no'] == '306':
                r['stop'] = D(2026, 12, 1)
                r['note'] = '12 月起改员工宿舍，不对外卖'
    rate_of = {r['no']: r['rate'] for r in rooms}
    seg_of = {r['no']: r['seg'] for r in rooms}
    stop_of = {r['no']: r['stop'] for r in rooms}
    daily_rooms = [r['no'] for r in rooms if r['seg'] == '酒店'] + [x for x in ('A107', 'A108') if x in rate_of]

    # ---------------------------------------------------------------- 往来单位
    units = [dict(name=P.RETAIL, type='客户', note='前台散客（住宿登记渠道空着、资金台账收房费往来单位空着都记给它）')]
    for n_, c_, _d in CHANNELS:
        units.append(dict(name=n_, type='渠道', comm=c_, days=45, note={'携程': '预付订单，月结：下个月 10 号打款（扣佣金）',
                                                                          '美团': '到店付：客人在前台付，每月 5 号付佣金',
                                                                          '飞猪': '预付订单，月结：下个月 12 号打款（扣佣金）'}[n_]))
    for n_, _r in AGREE:
        units.append(dict(name=n_, type='客户', days=60, contact='行政部', note='协议单位，协议价，下个月 20 号转账'))
    tenants = ['王磊', '陈静', '刘洋', '赵敏', '孙浩', '马超', '林悦', '黄蕾', '周婷', '吴凯', '郑琳', '何俊']
    for t in tenants:
        units.append(dict(name=t, type='租客', note='公寓租客'))
    for n_, t_, note_ in SUPPLIERS:
        units.append(dict(name=n_, type=t_, note=note_))
    unit_ix = {u['name']: u for u in units}

    # ---------------------------------------------------------------- 订单（模拟从 8 月起，开账以前的只算期初）
    orders = []
    free = {r: SIM0 - 5 * DAY for r in daily_rooms}
    d = SIM0 - 3 * DAY
    sim_end = END + 6 * DAY
    used_no = set()

    def pick_party():
        x = rnd.random()
        if x < 0.36:
            return None
        if x < 0.64:
            return '携程'
        if x < 0.84:
            return '美团'
        if x < 0.90:
            return '飞猪'
        return AGREE[0][0] if x < 0.96 else AGREE[1][0]

    while d <= sim_end:
        wk = d.weekday()
        base_p = 0.82 if wk in (4, 5) else 0.55
        if D(2026, 10, 1) <= d <= D(2026, 10, 6):
            base_p = 0.95
        if d.month == 1:
            base_p -= 0.08
        if d.month == 12 and d.day >= 20:
            base_p += 0.05
        for room in daily_rooms:
            if free[room] > d:
                continue
            if stop_of.get(room) and d >= stop_of[room] - DAY:
                continue
            apt_r = seg_of[room] == '公寓'
            p_ = base_p - (0.15 if apt_r else 0)
            if rnd.random() > p_:
                continue
            party = pick_party()
            if apt_r and party and party not in ('携程', '美团'):
                party = '美团'
            n = rnd.choices([1, 2, 3, 4, 5], [48, 30, 13, 6, 3])[0] if not apt_r else rnd.choice([2, 3, 4, 5, 7])
            dout = d + n * DAY
            if stop_of.get(room) and dout > stop_of[room]:
                continue
            list_rate = rate_of[room]
            typed = None
            if party in dict((c[0], c) for c in CHANNELS):
                typed = int(round(list_rate * dict((c[0], c[2]) for c in CHANNELS)[party]))
            elif party in dict(AGREE):
                typed = int(round(list_rate * dict(AGREE)[party]))
            rate = typed if typed is not None else list_rate
            fee = xr(n * rate)
            comm = xr(fee * dict((c[0], c[1]) for c in CHANNELS)[party]) if party in ('携程', '美团', '飞猪') else 0.0
            oth = 0.0
            if party is None or party in dict(AGREE):
                if rnd.random() < 0.14:
                    oth = rnd.choice([30, 45, 60, 80, 120])
            pay = None
            if party is None or party == '美团':
                pay = rnd.choices(['微信收款', '支付宝收款', '前台现金', 'POS刷卡'], [46, 25, 15, 14])[0]
            guest = rnd.choice(SURN) + rnd.choice(['先生', '女士'])
            no = f'ZS{yymmdd(d)}-{room}'
            assert no not in used_no
            used_no.add(no)
            orders.append(dict(din=d, dout=dout, room=room, party=party, guest=guest, rate=rate, typed=typed, n=n, fee=fee, oth=oth,
                               comm=comm, pay=pay, no=no, state=None, deposit=(pay == '前台现金' and party is None), seg=seg_of[room]))
            free[room] = dout
        # 钟点房：平日偶尔一单，房间那天没人住、也没人当天入住
        if wk in (1, 2, 3) and rnd.random() < 0.5:
            cands = [r for r in daily_rooms if seg_of[r] == '酒店' and free[r] <= d and not (stop_of.get(r) and d >= stop_of[r] - DAY)]
            if cands:
                room = rnd.choice(cands)
                rate = 128 if HOTEL_TYPES.get([x for x in rooms if x['no'] == room][0]['type'], 0) < 300 else 168
                no = f'ZS{yymmdd(d)}-{room}'
                if no not in used_no:
                    used_no.add(no)
                    orders.append(dict(din=d, dout=d, room=room, party=None, guest=rnd.choice(SURN) + '先生', rate=rate, typed=rate, n=0,
                                       fee=xr(rate), oth=0.0, comm=0.0, pay=rnd.choice(['微信收款', '支付宝收款']), no=no, state=None,
                                       deposit=False, seg='酒店', hour=True))
        d += DAY
    # 取消的订单（记了又取消，不算）
    for cd_ in ([D(2026, 10, 14), D(2026, 12, 23)] if not small else [D(2026, 9, 23)]):
        room = daily_rooms[3]
        no = f'ZS{yymmdd(cd_)}-{room}-取消'
        orders.append(dict(din=cd_, dout=cd_ + 2 * DAY, room=room, party='携程', guest=rnd.choice(SURN) + '女士', rate=None, typed=None,
                           n=2, fee=0.0, oth=0.0, comm=0.0, pay=None, no=no, state='取消', deposit=False, seg='酒店', typed_no=no))
    orders.sort(key=lambda o: (o['din'], o['room'], o['no']))
    # 只记到 END 那天以前入住的；END 以后离店的其他消费还不知道
    for o in orders:
        if o['dout'] > END:
            o['oth'] = 0.0

    # ---------------------------------------------------------------- 钱：前台、渠道、协议单位
    cash = []          # ZJ rows (date, dict)
    world_pay = []     # (date, party, amount) 收房费 / 押金 for the opening balances

    def add(date, **row):
        cash.append((date, row))

    desk = {}          # (date, acct, party) -> amount
    deps = []
    for o in orders:
        if o['state'] == '取消':
            continue
        if o['pay']:
            party = o['party']
            if o['din'] <= END:
                desk[(o['din'], o['pay'], party)] = desk.get((o['din'], o['pay'], party), 0) + o['fee']
            if o['oth'] and o['dout'] <= END:
                desk[(o['dout'], o['pay'], party)] = desk.get((o['dout'], o['pay'], party), 0) + o['oth']
        if o['deposit'] and o['din'] >= OPEN and o['din'] <= END:
            deps.append(o)
    for (date, acct, party), amt in desk.items():
        world_pay.append((date, party or P.RETAIL, amt))
        if date >= OPEN:
            add(date, memo=('前台房费' if party is None else '美团到店付房费'), cat='收房费', party=party or P.RETAIL, acct=acct, inc=xr(amt))
    # 押金：现金付房费的散客收 200 现金押金，退房退；最后一单忘了退
    last_dep = max((o for o in deps if o['dout'] <= END), key=lambda o: (o['dout'], o['no']), default=None)
    for o in deps:
        add(o['din'], memo=f'收押金 {o["guest"]}', cat='押金', party=P.RETAIL, acct='前台现金', inc=200, ref=o['no'])
        if o['dout'] <= END and o is not last_dep:
            add(o['dout'], memo=f'退押金 {o["guest"]}', cat='押金', party=P.RETAIL, acct='前台现金', out=200, ref=o['no'])
    # 渠道、协议单位按月结
    months = []
    m = D(2026, 8, 1)
    while m <= END:
        months.append(m)
        m = edate(m, 1)
    out_month = lambda o, m_: (o['dout'].year, o['dout'].month) == (m_.year, m_.month) and o['state'] != '取消'
    for m_ in months:
        nxt = edate(m_, 1)
        for party, day_ in (('携程', 10), ('飞猪', 12)):
            amt = sum(o['fee'] - o['comm'] for o in orders if o['party'] == party and out_month(o, m_))
            dd = D(nxt.year, nxt.month, day_)
            if amt > 0 and dd <= END:
                world_pay.append((dd, party, amt))
                if dd >= OPEN:
                    add(dd, memo=f'{party} {m_.month} 月结算（扣佣金）', cat='收渠道结算款', party=party, acct='公司银行', inc=xr(amt))
        cm_ = sum(o['comm'] for o in orders if o['party'] == '美团' and out_month(o, m_))
        dd = D(nxt.year, nxt.month, 5)
        if cm_ > 0 and dd <= END:
            world_pay.append((dd, '美团', -cm_))
            if dd >= OPEN:
                add(dd, memo=f'美团 {m_.month} 月佣金', cat='付渠道佣金', party='美团', acct='公司银行', out=xr(cm_))
        for party, _r in AGREE:
            amt = sum(o['fee'] + o['oth'] for o in orders if o['party'] == party and out_month(o, m_))
            dd = D(nxt.year, nxt.month, 20)
            if party == AGREE[0][0] and m_ == D(2026, 10, 1):
                amt -= 200           # 11 月对账时折让 200（往来调整）
            if amt > 0 and dd <= END:
                world_pay.append((dd, party, amt))
                if dd >= OPEN:
                    add(dd, memo=f'{party} {m_.month} 月房费', cat='收房费', party=party, acct='公司银行', inc=xr(amt))

    # ---------------------------------------------------------------- 公寓租约
    leases = []
    L = lambda **k: leases.append(k)
    if not small:
        L(tenant='王磊', room='A101', start=D(2026, 3, 1), end=D(2027, 2, 28), cycle=None, depo=2800, late=2)
        L(tenant='陈静', room='A102', start=D(2026, 2, 21), end=D(2027, 2, 20), cycle=None, depo=2800, late=0)
        L(tenant='刘洋', room='A103', start=D(2026, 9, 1), end=D(2027, 8, 31), cycle=None, depo=2800, late=1)
        L(tenant='赵敏', room='A104', start=D(2026, 5, 10), end=D(2027, 5, 9), cycle=None, depo=2800, late=6, skip_last=True)
        L(tenant='孙浩', room='A105', start=D(2026, 3, 1), end=D(2027, 2, 28), cycle=None, depo=2800, late=0, out=D(2026, 11, 20))
        L(tenant='马超', room='A105', start=D(2026, 12, 10), end=D(2027, 12, 9), cycle=None, depo=2800, late=0)
        L(tenant='林悦', room='A106', start=D(2026, 1, 1), end=D(2026, 12, 31), cycle=None, depo=2800, late=0, skip_dec=True)
        L(tenant='黄蕾', room='A106', start=D(2027, 1, 8), end=D(2028, 1, 7), cycle=None, depo=2900, late=0, rent=2900)
        L(tenant='郑琳', room='A201', start=D(2026, 7, 1), end=D(2027, 6, 30), cycle=None, depo=3800, late=0)
        L(tenant='周婷', room='A202', start=D(2026, 6, 1), end=D(2027, 5, 31), cycle='季付', depo=3800, late=0)
        L(tenant='吴凯', room='A203', start=D(2026, 8, 15), end=D(2027, 8, 14), cycle='半年付', depo=3800, late=0)
        L(tenant='何俊', room='A204', start=D(2026, 10, 1), end=D(2027, 9, 30), cycle=None, depo=3800, late=0)
    else:
        L(tenant='王磊', room='A101', start=D(2026, 3, 1), end=D(2027, 2, 28), cycle=None, depo=2800, late=2)
        L(tenant='陈静', room='A102', start=D(2026, 9, 15), end=D(2027, 9, 14), cycle=None, depo=2800, late=0, out=D(2026, 10, 20))
        L(tenant='周婷', room='A202', start=D(2026, 6, 1), end=D(2027, 5, 31), cycle='季付', depo=3800, late=0)
    used_tenants = {x['tenant'] for x in leases}
    units = [u for u in units if u['type'] != '租客' or u['name'] in used_tenants]
    unit_ix = {u['name']: u for u in units}
    rent_of = {r['no']: r['rent'] for r in rooms}
    lease_rows = []
    rent_world = {}        # tenant -> [(date, amount)] rent payments (+), refunds (−)
    dep_world = {}         # tenant -> [(date, amount)] deposit received (+) / returned (−)
    wt = []
    for x in leases:
        R = x.get('rent') or rent_of[x['room']]
        k = {None: 1, '季付': 3, '半年付': 6, '年付': 12}[x['cycle']]
        s, t = x['start'], x['end']
        o_ = x.get('out')
        e = o_ if o_ and o_ < t else t
        no = f'GY{yymmdd(s)}-{x["room"]}'
        x.update(R=R, k=k, e=e, no=no)
        lease_rows.append(dict(tenant=x['tenant'], room=x['room'], start=s, end=t, cycle=x['cycle'], depo=x['depo'], out=o_,
                               rent=(R if x.get('rent') else None)))
        total = xr(R * frac(s, e))
        total_pay = xr(R * frac(s, t)) if o_ else total      # 提前退租的：退租那一期照合同交整期，退租时再退
        # 押金：起租那天
        dep_world.setdefault(x['tenant'], []).append((s, x['depo']))
        if s >= OPEN and s <= END:
            add(s, memo=f'{x["tenant"]} 押金', cat='押金', party=x['tenant'], acct='公司银行', inc=x['depo'], ref=no)
        # 租金：每一期开始那天该交（R×k，最后一期到止租日为止），晚几天交
        i = 0
        paid = 0.0
        while True:
            ps = edate(s, i * k)
            if ps > e:
                break
            due = min(total_pay, xr(R * k * (i + 1))) - paid
            pay_d = ps + x.get('late', 0) * DAY
            i += 1
            if due <= 0.005:
                break
            if x.get('skip_last') and pay_d <= END and edate(s, i * k) > END:
                continue                      # 赵敏：1 月那一期还没交
            if x.get('skip_dec') and ps.month == 12 and ps.year == 2026:
                continue                      # 林悦：12 月的用押金抵
            if pay_d > END:
                break
            paid += due
            rent_world.setdefault(x['tenant'], []).append((pay_d, due))
            if pay_d >= OPEN:
                add(pay_d, memo=f'{x["tenant"]} {ps.month} 月租金' + ('' if k == 1 else f'（{x["cycle"]}，{ps.month}～{edate(ps, k - 1).month} 月）'),
                    cat='收租金', party=x['tenant'], acct=('公司银行' if (i % 3) else '微信收款'), inc=xr(due))
        x['paid_rent'] = paid
        x['total'] = total
    if not small:
        # 孙浩 11-20 提前退租：11 月交了整月，退没住的 10 天，押金没收
        x = [v for v in leases if v['tenant'] == '孙浩'][0]
        rec = xr(x['R'] * frac(x['start'], x['e']))
        refund = xr(x['paid_rent'] - rec)
        add(D(2026, 11, 21), memo='孙浩 提前退租，退没住的租金', cat='收租金', party='孙浩', acct='公司银行', out=refund, ref=x['no'])
        rent_world['孙浩'].append((D(2026, 11, 21), -refund))
        wt.append(dict(date=D(2026, 11, 21), kind='押金没收转收入', party='孙浩', ref=x['no'], amt=2800, note='提前退租，按合同押金不退'))
        # 林悦 12-31 到期不续：12 月租金用押金抵
        x = [v for v in leases if v['tenant'] == '林悦'][0]
        wt.append(dict(date=D(2027, 1, 2), kind='押金抵房费租金', party='林悦', ref=x['no'], amt=2800, note='12 月租金用押金抵'))
        # 协议单位折让
        wt.append(dict(date=D(2026, 11, 20), kind='房费租金折让', party=AGREE[0][0], amt=200, note='10 月对账，空调故障房费折让'))
    else:
        x = [v for v in leases if v['tenant'] == '陈静'][0]
        rec = xr(x['R'] * frac(x['start'], x['e']))
        refund = xr(x['paid_rent'] - rec)
        if refund > 0:
            add(D(2026, 10, 21), memo='陈静 提前退租，退没住的租金', cat='收租金', party='陈静', acct='公司银行', out=refund, ref=x['no'])
            rent_world['陈静'].append((D(2026, 10, 21), -refund))
        add(D(2026, 10, 21), memo='陈静 退押金（扣 300 清洁费）', cat='押金', party='陈静', acct='公司银行', out=2500, ref=x['no'])
        wt.append(dict(date=D(2026, 10, 21), kind='押金抵房费租金', party='陈静', ref=x['no'], amt=300, note='清洁费从押金扣'))
        wt.append(dict(date=D(2026, 10, 25), kind='房费租金折让', party=AGREE[0][0], amt=100, note='对账折让'))

    # ---------------------------------------------------------------- 开账那天的往来单位期初（按开账以前的模拟）
    def pre_nights(o):
        return max(0, (min(OPEN, o['dout']) - o['din']).days) if o['n'] > 0 else (1 if o['din'] < OPEN else 0)

    open_ar = {}
    for o in orders:
        if o['state'] == '取消' or o['din'] >= OPEN:
            continue
        p = o['party'] or P.RETAIL
        if o['n'] == 0:
            pre = o['fee']
        else:
            pre = xr(o['fee'] * pre_nights(o) / o['n'])
        if o['dout'] <= OPEN:           # 开账以前离店的整单（其他消费、佣金也算）
            pre = o['fee'] + o['oth'] - o['comm']
        open_ar[p] = open_ar.get(p, 0) + pre
    for date, party, amt in world_pay:
        if date < OPEN:
            open_ar[party] = open_ar.get(party, 0) - amt
    for x in leases:
        if x['start'] >= OPEN:
            continue
        base = xr(x['R'] * frac(x['start'], min(OPEN - DAY, x['e'])))
        open_ar[x['tenant']] = open_ar.get(x['tenant'], 0) + base - sum(a for d_, a in rent_world.get(x['tenant'], []) if d_ < OPEN)
    for p, v in open_ar.items():
        v = xr(v)
        if abs(v) < 0.005:
            continue
        if v > 0:
            unit_ix[p]['ar0'] = v
        else:
            unit_ix[p]['ap0'] = -v
    for t, lst in dep_world.items():
        held = sum(a for d_, a in lst if d_ < OPEN)
        if held:
            unit_ix[t]['dep0'] = held

    # ---------------------------------------------------------------- 费用、工资、税、借款、资产
    fy = []
    gz = []
    assets = []
    sg = []
    qc = [dict(item='实收资本', amt=800000, note='股东投入')]
    unit_ix['鑫源实业']['o0'] = 60000
    unit_ix['鑫源实业']['note'] = '房东：整栋楼的租金每季度预付；我们交的房屋押金 60,000'
    unit_ix['农商银行']['ln0'] = 300000
    unit_ix['农商银行']['note'] = '经营贷款 30 万，年利率 4.5%，每月 20 号付利息'
    rooms_sold = {}             # month -> room nights (酒店＋按天的公寓)
    for o in orders:
        if o['state'] == '取消' or o['n'] == 0:
            continue
        dd = o['din']
        while dd < o['dout']:
            key = D(dd.year, dd.month, 1)
            rooms_sold[key] = rooms_sold.get(key, 0) + 1
            dd += DAY
    elec = {}
    for m_ in months:
        last = eom(m_)
        nxt = edate(m_, 1)
        nights = rooms_sold.get(m_, 0)
        linen = xr(nights * 12)
        power = xr(6200 + nights * 8.5 + rnd.randint(0, 900))
        water = xr(900 + nights * 1.6 + rnd.randint(0, 200))
        elec[m_] = (linen, power, water)
        if m_ >= OPEN and last <= END:
            fy.append(dict(date=last, party='洁丽布草洗涤厂', cat='布草洗涤', amt=linen, memo=f'{m_.month} 月布草洗涤（{nights} 间夜）'))
            fy.append(dict(date=last, party='国网供电公司', cat='水电燃气', amt=power, memo=f'{m_.month} 月电费'))
            fy.append(dict(date=last, party='自来水公司', cat='水电燃气', amt=water, memo=f'{m_.month} 月水费'))
        if m_ < OPEN:          # 开账时欠的
            unit_ix['洁丽布草洗涤厂']['ap0'] = linen
            unit_ix['国网供电公司']['ap0'] = power
            unit_ix['自来水公司']['ap0'] = water
        for dday_, party, amt, cat in ((D(nxt.year, nxt.month, 15), '洁丽布草洗涤厂', linen, '付供应商款'),
                                       (D(nxt.year, nxt.month, 10), '国网供电公司', power, '付供应商款'),
                                       (D(nxt.year, nxt.month, 10), '自来水公司', water, '付供应商款')):
            if OPEN <= dday_ <= END:
                add(dday_, memo=f'付 {m_.month} 月{"布草洗涤" if party.startswith("洁") else "电费" if party.startswith("国") else "水费"}',
                    cat=cat, party=party, acct='公司银行', out=amt)
        if m_ >= OPEN:
            add(D(m_.year, m_.month, 5), memo=f'{m_.month} 月物业费', cat='物业管理费', party='城南物业管理公司', acct='公司银行', out=3200)
            add(D(m_.year, m_.month, 8), memo=f'{m_.month} 月客房消耗品', cat='客房消耗品', party='美宿用品商行', acct='公司银行',
                out=xr(1800 + rooms_sold.get(m_, 0) * 4.2))
            add(D(m_.year, m_.month, 20), memo=f'{m_.month} 月宽带、IPTV', cat='网络电视', party='电信公司', acct='公司银行', out=1200)
            add(D(m_.year, m_.month, 20), memo=f'{m_.month} 月贷款利息', cat='利息支出', party='农商银行', acct='公司银行',
                out=(1125 if m_ < D(2026, 12, 1) else 750) if not small else 1125)
            add(D(m_.year, m_.month, 26), memo=f'{m_.month} 月停车费', cat='其他收入', acct='微信收款', inc=xr(500 + rnd.randint(0, 400)))
    if not small:
        for m_ in (D(2026, 9, 1), D(2026, 12, 1)):
            fy.append(dict(date=m_, party='鑫源实业', cat='房屋租金', amt=90000, n=3, memo=f'{m_.month}～{edate(m_, 2).month} 月房租'))
            add(m_, memo=f'付 {m_.month}～{edate(m_, 2).month} 月房租', cat='付供应商款', party='鑫源实业', acct='公司银行', out=90000)
    else:
        fy.append(dict(date=OPEN, party='鑫源实业', cat='房屋租金', amt=60000, n=3, memo='9～11 月房租'))
        add(OPEN, memo='付 9～11 月房租', cat='付供应商款', party='鑫源实业', acct='公司银行', out=60000)
    # 维修
    rep = [(D(2026, 9, 18), '208 空调加氟', '酒店', 380, '公司银行'), (D(2026, 10, 12), 'A104 热水器换新', '公寓', 1800, '老板个人卡'),
           (D(2026, 11, 7), '302 门锁维修', '酒店', 260, '前台现金'), (D(2026, 12, 16), '公寓楼道灯', '公寓', 450, '公司银行'),
           (D(2027, 1, 9), '211 马桶漏水', '酒店', 320, '前台现金')]
    for dday_, memo, seg, amt, acct in rep:
        if OPEN <= dday_ <= END:
            add(dday_, memo=memo, cat='维修保养', party='恒达维修服务部', seg=seg, acct=acct, out=amt)
    if not small:
        add(D(2026, 11, 3), memo='还老板垫付的热水器钱', cat='内部转账', acct='公司银行', peer='老板个人卡', out=1800)
        add(D(2026, 10, 15), memo='携程置顶推广', cat='渠道推广费', party='携程', acct='公司银行', out=2000)
        add(D(2026, 12, 20), memo='还贷款本金', cat='借款', party='农商银行', acct='公司银行', out=100000)
        add(D(2027, 1, 25), memo='老板取款', cat='股东取款', acct='公司银行', out=30000)
        add(D(2026, 12, 18), memo='卖旧电视机 8 台', cat='处置资产收入', acct='前台现金', inc=1500)
    # 资产
    assets.append(dict(name='酒店客房装修', cls='装修', date=D(2025, 9, 1), cost=480000, seg='酒店'))
    assets.append(dict(name='公寓装修', cls='装修', date=D(2025, 9, 1), cost=260000, seg='公寓'))
    assets.append(dict(name='客房家具家电', cls='家具家电', date=D(2025, 9, 1), cost=150000, seg='酒店'))
    assets.append(dict(name='公寓家具家电', cls='家具家电', date=D(2025, 9, 1), cost=90000, seg='公寓'))
    assets.append(dict(name='布草（床单、毛巾）', cls='布草', date=D(2026, 3, 1), cost=24000, seg='酒店'))
    if not small:
        assets.append(dict(name='电视机（旧）', cls='家具家电', date=D(2024, 9, 1), cost=12000, qty=8, seg='酒店', ddate=D(2026, 12, 18)))
        assets.append(dict(name='智能门锁', cls='设备', date=D(2026, 11, 5), cost=18000, qty=20, sup='安居智能科技', seg='酒店'))
        add(D(2026, 11, 5), memo='付智能门锁一半', cat='付装修设备款', party='安居智能科技', acct='公司银行', out=9000)
        add(D(2026, 12, 5), memo='付智能门锁尾款', cat='付装修设备款', party='安居智能科技', acct='公司银行', out=9000)
        sg.append(dict(date=D(2026, 12, 31), vno=1, memo='更正：11 月客房消耗品里有 500 元是办公用品', km='5602 管理费用', seg='公共', dr=500))
        sg.append(dict(date=D(2026, 12, 31), vno=1, memo='更正：11 月客房消耗品里有 500 元是办公用品', km='5401 主营业务成本', seg='酒店', cr=500))
    # 工资：每个月一行，下个月 10 号发，15 号交社保个税
    emps = EMPLOYEES if not small else EMPLOYEES[:4]
    wage = {}
    for m_ in months:
        tot_wh = 0.0
        for name, seg, post, base, ssp, ssc, tax in emps:
            allow = 0 if name == '刘强' else rnd.choice([0, 0, 200, 300, 450])
            gross = base + allow
            net = gross - ssp - tax
            wage[(m_, name)] = (allow, net)
            tot_wh += ssp + tax + ssc
            if m_ >= OPEN and eom(m_) <= END:
                gz.append(dict(month=m_, emp=name, allow=allow or None, tax=tax or None))
            pay_d = D(edate(m_, 1).year, edate(m_, 1).month, 10)
            if OPEN <= pay_d <= END:
                add(pay_d, memo=f'{m_.month} 月工资 {name}', cat='发工资', emp=name, acct='公司银行', out=net)
        pay_d = D(edate(m_, 1).year, edate(m_, 1).month, 15)
        if OPEN <= pay_d <= END:
            add(pay_d, memo=f'交 {m_.month} 月社保、个税', cat='交社保个税', acct='公司银行', out=xr(tot_wh))
        if m_ < OPEN:
            qc.append(dict(item='代扣社保个税（开账时没交的）', amt=xr(tot_wh), note=f'{m_.month} 月的，9 月 15 号交'))
    employees = []
    for name, seg, post, base, ssp, ssc, tax in emps:
        w0 = wage[(D(2026, 8, 1), name)][1]
        employees.append(dict(name=name, seg=seg, post=post, base=base, ssp=ssp, ssc=ssc, join=D(2025, 9, 1), w0=w0))
    # 税：每月 15 号交上个月的（按上个月营业收入的 3% 估）
    for m_ in months:
        pay_d = D(edate(m_, 1).year, edate(m_, 1).month, 15)
        if OPEN <= pay_d <= END:
            rev = sum(o['fee'] for o in orders if o['state'] != '取消' and (o['din'].year, o['din'].month) == (m_.year, m_.month))
            add(pay_d, memo=f'交 {m_.month} 月增值税、附加', cat='税费', acct='公司银行', out=xr(rev * 0.03))
    # 每月 1 号付上个月电子收款的手续费
    for m_ in months:
        nxt = edate(m_, 1)
        if OPEN <= nxt <= END:
            el = sum(a for (dd, ac, _p), a in desk.items() if ac in ('微信收款', '支付宝收款', 'POS刷卡') and (dd.year, dd.month) == (m_.year, m_.month))
            add(nxt, memo=f'{m_.month} 月微信、支付宝、刷卡手续费', cat='银行手续费', acct='公司银行', out=xr(el * 0.006))

    # ---------------------------------------------------------------- 每周一把微信、支付宝、刷卡、多的现金转银行（按日期排好以后算余额）
    cash.sort(key=lambda t: (t[0], 0 if t[1].get('inc') else 1))
    bal = {a[0]: float(a[2]) for a in ACCOUNTS}
    rows = []
    for date, row in cash:
        rows.append((date, row))
    out_rows = []
    i = 0
    d = OPEN
    while d <= END:
        todays = [r for dd, r in rows if dd == d]
        for r in todays:
            a = r['acct']
            bal[a] += r.get('inc', 0) - r.get('out', 0)
            if r.get('peer'):
                bal[r['peer']] += r.get('out', 0)
            out_rows.append((d, r))
        if d.weekday() == 0:
            for a in ('微信收款', '支付宝收款', 'POS刷卡'):
                if bal[a] > 0.005:
                    amt = xr(bal[a])
                    out_rows.append((d, dict(memo=f'{a}转银行', cat='内部转账', acct=a, peer='公司银行', out=amt)))
                    bal[a] -= amt
                    bal['公司银行'] += amt
            if bal['前台现金'] > 3000.005:
                amt = xr(bal['前台现金'] - 3000)
                out_rows.append((d, dict(memo='现金存银行', cat='内部转账', acct='前台现金', peer='公司银行', out=amt)))
                bal['前台现金'] -= amt
                bal['公司银行'] += amt
        assert min(bal.values()) > -0.005 or bal['老板个人卡'] < 0, (d, bal)
        d += DAY
    for a, v in bal.items():
        assert v > -0.005 or a == '老板个人卡', (a, v)

    zj = []
    for date, r in out_rows:
        row = dict(date=date, memo=r.get('memo'), cat=r['cat'], acct=r['acct'])
        for k in ('party', 'emp', 'peer', 'ref', 'seg', 'note'):
            if r.get(k):
                row[k] = r[k]
        if r.get('inc'):
            row['inc'] = r['inc']
        if r.get('out'):
            row['out'] = r['out']
        zj.append(row)

    zs = []
    for o in orders:
        if o['state'] != '取消' and o['n'] > 0 and o['dout'] <= OPEN:
            continue
        if o['state'] != '取消' and o['n'] == 0 and o['din'] < OPEN:
            continue
        if o['din'] > END:
            continue
        row = dict(din=o['din'], dout=o['dout'], room=o['room'], guest=o['guest'])
        if o['party']:
            row['party'] = o['party']
        if o['typed'] is not None:
            row['rate'] = o['typed']
        if o['oth']:
            row['oth'] = o['oth']
        if o['state']:
            row['state'] = o['state']
        if o.get('typed_no'):
            row['no'] = o['typed_no']
        if o.get('hour'):
            row['note'] = '钟点房'
        if o['party'] in dict(AGREE):
            row['note'] = '协议价'
        zs.append(row)

    cats = []
    for n_, t_, seg, pl, cf, note in P.CATEGORIES:
        cats.append((n_, t_, CAT_SEG.get(n_, seg), pl, cf, note))
    book = dict(
        set=dict(name=NAME, open=OPEN, alloc='按房间数分摊', days=30),
        accounts=[(a, t, o, n) for a, t, o, n in ACCOUNTS],
        categories=cats,
        rooms=[{k: v for k, v in r.items() if v is not None} for r in rooms],
        units=[{k: v for k, v in u.items() if v is not None} for u in units],
        employees=employees,
        opening=qc,
        zj=zj, zs=zs, gy=[{k: v for k, v in r.items() if v is not None} for r in lease_rows],
        zc=[{k: v for k, v in a.items() if v is not None} for a in assets],
        fy=[{k: v for k, v in r.items() if v is not None} for r in fy],
        wt=wt, gz=gz, sg=sg)
    info = dict(END=END, orders=orders, leases=leases, bal=bal)
    return book, info


if __name__ == '__main__':
    import sys
    b, inf = make('--small' in sys.argv)
    print({k: len(v) for k, v in b.items() if isinstance(v, list)})
    print('end balances', {k: round(v, 2) for k, v in inf['bal'].items()})
