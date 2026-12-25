"""测试用的大量假资料：python3 data76.py 由 test76.py 调用"""
import datetime as dt, random
from lay76 import *


def big(nl=190000, ng=30000, nb=20000, months=14, start=dt.date(2026, 1, 1), seed=7):
    R = random.Random(seed); out = {k: [] for k in CAP}
    shops = [s for s in SHOPS]; span = months * 30
    orders, k = [], 0
    offline = ['张三数码', '李四批发', '王五', '调整']
    for sh, n in ((GJ, ng), (BY, nb)):
        mine = [s for s in shops if (s[1] if sh == GJ else s[2])]
        while len(out[sh]) < n:
            d = start + dt.timedelta(R.randrange(span)); k += 1
            t = dt.datetime.combine(d, dt.time(R.randrange(9, 20), R.randrange(60)))
            on = R.random() < .7; q = R.choice([1, 1, 1, 2]) if not on else 1; pr = R.randrange(900, 9000); cost = round(pr * R.uniform(.93, 1.03), 2)
            o = f'{d - dt.timedelta(R.randrange(3)):%y%m%d}-{R.randrange(10**14, 10**15)}' if on and R.random() > .01 else ('' if on else R.choice([None, '客户自提']))
            s = R.choice(mine) if on else None; c = (s[1] or s[2]) if on else R.choice(offline)
            rows = [(q, 1)] + ([(-q, -1)] if R.random() < .06 else [])
            for qq, sg in rows:
                if sh == GJ: out[sh].append((len(out[sh]) + 1, c, f'{t:%Y-%m-%d %H:%M:%S}', '销售-销售出库单' if sg > 0 else '销售-销售退货单', f'P{k}', o, '数码港1210', f'商品{k%97}', f'S{k}', qq, '台', pr, qq * pr, round(qq * cost, 2), round(qq * (pr - cost), 2)))
                else: out[sh].append((len(out[sh]) + 1, f'S{k}', f'商品{k%89}', f'{d}', qq, pr, qq * pr, '总仓', c, str(k), '供应商', f'{d}', '', str(int(cost)), o, '超级用户', '', f'{t:%Y-%m-%d %H:%M:%S}'))
            if on and o: orders.append((o, s[0], t, q * pr, len(rows) == 2))
    L = []; batches = {}
    for o, s, t, a, back in orders:
        u = R.random(); t2 = t + dt.timedelta(days=R.randrange(1, 12), seconds=R.randrange(80000))
        if u < .08: continue
        cp = R.choice([0, 0, 100, 200]); inc = a - cp if u > .1 else a - cp - 7
        L.append((o, t2, inc, 0, '交易收入', '-', '0010002|交易收入-订单收入', s))
        if cp: L.append((o, t2, cp, 0, '优惠券结算', '交易成功', '0010005|交易收入-优惠券结算', s))
        f6, f14 = round(a * .006, 2), round(a * .014, 2)
        L.append((o, t2, 0, -f6, '技术服务费', '-', '0030002|技术服务费-基础技术服务费', s)); L.append((o, t2, 0, -f14, '技术服务费', '百亿', '0030003|技术服务费-百亿补贴技术服务费', s))
        if back or u > .97:
            t3 = t2 + dt.timedelta(days=2); L.append((o, t3, 0, -inc, '退款', '-', '0020002|交易退款-订单退款', s)); cp and L.append((o, t3, 0, -cp, '优惠券结算', '-', '0020005|交易退款-优惠券结算', s))
            L.append((o, t3, f14, 0, '技术服务费', '-', '0030003|技术服务费-百亿补贴技术服务费', s))
        elif u > .3: batches.setdefault((s, 'FW', (t2 + dt.timedelta(35)).date()), []).append((o, f14))
        if u > .5: batches.setdefault((s, 'YX', (t2 + dt.timedelta(9)).date()), []).append((o, R.choice([50, 120, 248])))
    n = 0
    for (s, kd, d), its in batches.items():
        n += 1; b = f'BO{d:%y%m%d}{n:09d}'; sh = YX if kd == 'YX' else FW; amt = round(sum(x[1] for x in its), 2); t = dt.datetime.combine(d, dt.time(9, 30, n % 60))
        if n % 41: 
            for o, x in its:
                if len(out[sh]) < CAP[sh] - 50: out[sh].append((o, '营销活动结算', '营销活动', '1', '商品', '3000', str(3000 + x - 100), str(x), b, '货款汇入', str(t), '补贴优惠券100元') if sh == YX else (o, '服务费结算', '技术服务费返还', '/', '/', '/', '/', f'{x}', b, '货款汇入', str(t), ''))
        if n % 37: L.append((None, t, amt, 0, '其他', f'批次订单共计{len(its)}单，共计汇入金额{amt}元，关联批次号为{b}', '0090001|平台补贴-补贴汇入' if sh == YX else '0030001|技术服务费-技术服务费', s))
    names = [s[0] for s in shops]
    while len(L) < nl:
        t = dt.datetime.combine(start, dt.time()) + dt.timedelta(seconds=R.randrange(span * 86400)); g, a = R.choice([('0050002|服务支出-消费者体验提升计划', -.17), ('0040002|售后费用-售后补偿消费者', -50), ('0040001|售后费用-小额打款', -20), ('0130005|其他收入-申诉补回', 30), ('0080001|提现-提现申请', -50000), ('0070002|转账-活动保证金', -500), ('0060009|推广-新扣费', -3.5)])
        L.append((None, t, max(a, 0), min(a, 0), '其他', '-', g, R.choice(names)))
    L.sort(key=lambda r: (names.index(r[7]), -r[1].timestamp())); out[ZW] = L[:nl]
    return out
