"""假资料：make(哪一种, 随机数) → dat。nice 示范本（假公司、假客户）、hard 故意有错的、few 几笔、none 全空、big 接近上限。"""
import copy, random, collections as Co
from dk import *
X_ = '（示例）'
UNITS = [('东方针织面料行' + X_, '供应商'), ('西城牛仔布行' + X_, '供应商'), ('南湾辅料商行' + X_, '供应商'), ('北岭成衣批发' + X_, '供应商'), ('甲号制衣厂' + X_, '加工厂'), ('乙号制衣厂' + X_, '加工厂'), ('丙号代发工厂' + X_, '加工厂'), ('快达快递' + X_, '快递物流'), ('远洋货代' + X_, '快递物流'), ('平台仓服务商' + X_, '快递物流'), ('客户 North Star' + X_, '外贸客户', '美元', 3200), ('客户 Blue Lake' + X_, '外贸客户', '美元'), ('客户 Olive Trade' + X_, '外贸客户', '欧元', -900), ('城南服装店' + X_, '批发客户'), ('城北服装店' + X_, '批发客户'), ('厂房房东' + X_, '其他')]
U = [u[0] for u in UNITS]
WH = [('自己的仓', '自仓', U[7], 6, .5, 0, 0, 0, .8), ('Temu仓', '平台仓', None, 0, 0, 0, 0, 0, .6), ('海外仓', '平台仓', U[9], 26, 4, 5, 1.5, 0, 1), ('代发工厂', '工厂代发', U[6], 7, .5, 0, 0, 0, .5)]
SHOP = [('Temu一店', 'Temu', None, None, None, 'Temu仓', None, None, 26500), ('Temu二店', 'Temu', None, None, None, 'Temu仓', None, None, 14800), ('国际站店', '阿里巴巴国际站', '美元', None, .025, '自己的仓', 1.8, None, None), ('1688一店', '1688', None, .006, .006, '自己的仓', None, None, 9600), ('1688代发店', '1688', None, .006, .006, '代发工厂', None, None, None), ('独立站', '独立站', '美元', None, .039, '海外仓', None, 1450, 10150), ('线下批发', '线下批发', None, None, None, '自己的仓', None, None, None)]
SM, TS = ['S', 'M', 'L', 'XL'], ['M', 'L', 'XL', '2XL']; JN = ['27', '28', '29', '30', '31']
# 款式：款号、品类、季节、颜色、尺码、怎么来（加工／采购／代发）、主料、每件用料、加工费或采购价、供货价、批发价、外贸美元、独立站美元、多好卖
ST = [('T2701', 'T恤', '夏', '黑 白 灰', SM, '加工', '全棉汗布', .24, 5.2, 21.5, 24, 3.9, 17.9, 10), ('T2702', 'T恤', '夏', '白 藏青', SM, '加工', '全棉汗布', .26, 5.8, 23.5, 27, 4.2, 19.9, 7), ('T2703', '长袖T恤', '春', '黑 杏', SM, '加工', '全棉汗布', .32, 6.5, 27, 30, 4.8, 21.9, 5), ('C2701', '衬衫', '春', '白 浅蓝', SM, '采购', None, 0, 32, 36.5, 48, 7.5, 31.9, 4), ('C2702', '衬衫', '夏', '条纹 白', SM, '代发', None, 0, 35, None, 52, 7.8, None, 4), ('L2701', '连衣裙', '夏', '红 黑 碎花', SM, '加工', '雪纺布', 2.2, 16, 54, 63, 9.8, 40.9, 8), ('L2702', '连衣裙', '夏', '墨绿 杏', SM, '加工', '雪纺布', 2.5, 18, 60, 69, 10.7, 44.9, 5), ('L2703', '连衣裙', '春', '黑 酒红', SM, '采购', None, 0, 58, 71.5, 81, 12.6, 49.9, 3), ('N2701', '牛仔裤', '四季', '蓝 黑', JN, '加工', '弹力牛仔布', 1.25, 19, 57.5, 66, 10.4, 41.9, 7), ('N2702', '牛仔裤', '四季', '浅蓝', JN, '加工', '弹力牛仔布', 1.3, 20, 60, 68, 10.7, 43.9, 4), ('W2701', '卫衣', '春', '灰 黑 粉', TS, '加工', '抓绒布', .62, 13, 50.5, 58, 9.2, 38.9, 5), ('W2702', '卫衣', '秋', '黑 米', TS, '加工', '抓绒布', .68, 14, 43, 63, 9.9, 39.9, 1), ('K2701', '运动裤', '四季', '黑 灰', TS, '加工', '全棉汗布', .45, 9, 34, 39, 6.1, 26.9, 6), ('K2702', '休闲短裤', '夏', '卡其 黑', SM, '采购', None, 0, 24, 31.5, 36, 5.6, 23.9, 5), ('B2701', '半身裙', '夏', '黑 白', SM, '代发', None, 0, 28, None, 42, 6.5, None, 4), ('Y2701', '外套', '春', '卡其 黑', SM, '采购', None, 0, 96, 111.5, 131, 20, 71.9, 2), ('Y2702', '羽绒马甲', '冬', '黑', TS, '采购', None, 0, 88, 79, 86, 13.5, 62.9, .4)]
MAT = [('全棉汗布', '公斤', 33, 0), ('雪纺布', '米', 9.6, 0), ('弹力牛仔布', '米', 17.5, 1), ('抓绒布', '公斤', 36, 0), ('拉链', '条', .9, 2), ('吊牌包装袋', '套', .35, 2)]
INFO = {s[0]: s for s in ST}; SKUS = [(s[0], c, z) for s in ST for c in s[3].split() for z in s[4]]; nm = lambda k: '-'.join(k); OF = {nm(k): INFO[k[0]] for k in SKUS}; NAMES = [nm(k) for k in SKUS]
FXR = [('美元', D(2027, 1, 1), 7.02), ('美元', D(2027, 2, 1), 7.05), ('美元', D(2027, 3, 1), 7.08), ('美元', D(2027, 4, 1), 7.04), ('美元', D(2027, 5, 1), 6.99), ('美元', D(2027, 6, 1), 7.03), ('欧元', D(2027, 1, 1), 7.62), ('欧元', D(2027, 3, 1), 7.7), ('欧元', D(2027, 5, 1), 7.58)]


def cost0(s):
    """一件大概多少钱（参考成本）"""
    p = next((m[2] for m in MAT if m[0] == s[6]), 0); return m2(s[7] * p + s[8] + (.35 if s[5] == '加工' else 0) + (1.8 if s[1] == '牛仔裤' else 0))


def base_of(d):
    """基础资料、期初"""
    d['基础'] = {'账户': [dict(账户='基本户', 账型='银行', 账期初=236000), dict(账户='Temu钱包', 账型='平台钱包', 账期初=9200), dict(账户='国际站美元账户', 账型='平台钱包', 账币='美元', 账期初=17550, 账原=2500), dict(账户='独立站收款账户', 账型='第三方支付', 账币='美元', 账期初=5616, 账原=800), dict(账户='欧元账户', 账型='银行', 账币='欧元'), dict(账户='支付宝（1688）', 账型='第三方支付', 账期初=5300), dict(账户='现金', 账型='现金', 账期初=2600)], '汇率': [dict(汇币=a, 汇日=b, 汇率=c) for a, b, c in FXR],
        '单位': [dict(zip(('单位', '单类', '单币', '单原'), u)) for u in UNITS], '仓库': [dict(zip(('仓库', '仓类', '仓单', '单运', '件运', '单操', '件操', '单包', '件包'), w)) for w in WH], '对象': [dict(zip(('对象', '象台', '象币', '象扣', '象手', '象仓', '象际', '象原', '象初'), x)) for x in SHOP],
        '货品': [dict(款号=k[0], 颜色=k[1], 尺码=k[2], 货单='条' if INFO[k[0]][1] == '牛仔裤' else '件', 货类=INFO[k[0]][1], 季节=INFO[k[0]][2], 货种='成衣', 供价=INFO[k[0]][9], 货参=cost0(INFO[k[0]]), 货低=10 if INFO[k[0]][13] >= 7 else None) for k in SKUS] + [dict(款号=m[0], 货单=m[1], 货类='面料' if i < 4 else '辅料', 货种='面料辅料', 货参=m[2]) for i, m in enumerate(MAT)],
        '代发价': [dict(代仓='代发工厂', 代款=s[0], 代价=s[8]) for s in ST if s[5] == '代发'] + [dict(代仓='代发工厂', 代款='B2701', 代起=D(2027, 4, 16), 代价=29.5)],
        '员工': [dict(员工=n, 岗位=p, 员用途=u, 员对象=o, 底薪=b, 员个社=420, 员公社=980) for n, p, u, o, b in [('小甲', '跨境运营', '运营客服', '国际站店', 7000), ('小乙', '平台运营', '运营客服', 'Temu一店', 6000), ('小丙', '打包发货', '仓库打包', None, 5000), ('小丁', '设计跟单', '设计跟单', None, 7500), ('小戊', '会计', '管理', None, 5800)]]}
    d['科目期初'] = {'应付职工薪酬': 31300, '应交税费': 3200, '实收资本': 600000, '其他应收款': 12000, '预提费用': 1800}; d['往来期初'] = [(U[0], {'应付': 28600}), (U[4], {'应付': 16400}), (U[7], {'应付': 3900}), (U[10], {'应收': 22400}), (U[12], {'应收': -6840}), (U[13], {'应收': 5200})]


def orders(R):
    """半年的订单：Temu 一天一款汇总成一行；国际站一单几个 SKU、要选客户；1688、独立站、批发一行一单"""
    O = []; days = lambda m, n: sorted(R.randint(1, calendar.monthrange(2027, m)[1]) for _ in range(n)); hot = lambda m, L: [OF[x][13] * {'夏': [.4, .4, .9, 1.5, 2.1, 2.3], '春': [1.2, 1.5, 1.7, 1, .5, .3], '冬': [1.6, .9, .2, 0, 0, 0], '秋': [.8, .5, .2, .1, 0, 0]}.get(OF[x][2], [1] * 6)[m - 1] * {'S': .7, 'M': 1.2, 'L': 1.3, 'XL': .8, '2XL': .4, '27': .5, '28': 1, '29': 1.2, '30': 1, '31': .5}[x.split('-')[2]] for x in L]; grow = [1, .75, 1.15, 1.25, 1.4, 1.5]
    made = [x for x in NAMES if OF[x][5] != '代发']; dai = [x for x in NAMES if OF[x][5] == '代发']; n1 = 0
    for m in range(1, 7):
        g = grow[m - 1]
        for s, n in (('Temu一店', 62), ('Temu二店', 34)):
            for dd in days(m, int(n * g)):
                it = R.choices(made, hot(m, made))[0]; q = R.randint(8, 42) if OF[it][9] < 45 else R.randint(4, 24); x = dict(日期=D(2027, m, dd), 对象=s, 货品=it, 数量=q, 单数=max(1, q - R.randint(0, 2)))
                if R.random() < .16: x['罚'] = m2(R.choice([5, 8, 12, 20, 35]) + R.random())
                if R.random() < .1: x.update(退款=m2(OF[it][9] * 1), 退数=1)
                O.append(x)
        for dd in days(m, int(9 * g)):                                # 外贸：一单两三个 SKU，每个几十件
            n1 += 1; no = f'GJ27{m:02d}{n1:03d}'; cu = R.choices([U[10], U[11], U[12]], [5, 4, 2])[0]; st = R.choices([s for s in ST if s[5] != '代发'], [max(.2, s[13]) for s in ST if s[5] != '代发'])[0]; eu = cu == U[12]
            for it in R.sample([x for x in made if x.startswith(st[0])], R.randint(2, 3)):
                q = R.choice([30, 30, 40, 50, 80, 100]); O.append(dict(日期=D(2027, m, dd), 对象='国际站店', 单位=cu, 单号=no, 货品=it, 数量=q, 成交=m2(q * st[11] * R.choice([1, 1, .97, .95]) * (.93 if eu else 1)), **({'币改': '欧元'} if eu else {})))
        for dd in days(m, int(46 * g)):
            it = R.choices(made, hot(m, made))[0]; q = R.choice([2, 3, 5, 5, 10, 10, 20, 30]); n1 += 1; x = dict(日期=D(2027, m, dd), 对象='1688一店', 单号=f'AL27{m:02d}{dd:02d}{n1:04d}', 货品=it, 数量=q, 成交=m2(q * OF[it][10] * (1 if q < 10 else .95 if q < 20 else .9))); O.append(x)
            if R.random() < .06:                                    # 几天以后才退的，同一个订单号再录一行
                b = R.randint(1, max(1, q // 2)); O.append(dict(日期=min(x['日期'] + dt.timedelta(R.randint(4, 12)), D(2027, 6, 30)), 对象='1688一店', 单号=x['单号'], 货品=it, 退款=m2(x['成交'] * b / q), 退数=b if R.random() < .75 else None, 快改=8, 备注='客户退货'))
        for dd in days(m, int(24 * g)):
            it = R.choices(dai, hot(m, dai))[0]; q = R.choice([1, 1, 2, 2, 3, 5]); n1 += 1; O.append(dict(日期=D(2027, m, dd), 对象='1688代发店', 单号=f'AL27{m:02d}{dd:02d}{n1:04d}', 货品=it, 数量=q, 成交=m2(q * (OF[it][10] + 10))))
        for dd in days(m, int(38 * g)):
            it = R.choices(made, hot(m, made))[0]; q = R.choices([1, 2, 3], [80, 15, 5])[0]; n1 += 1; x = dict(日期=D(2027, m, dd), 对象='独立站', 单号=f'DL27{m:02d}{n1:04d}', 货品=it, 数量=q, 成交=m2(q * OF[it][12] * R.choice([1, 1, 1, .9, .85]))); R.random() < .05 and x.update(退款=m2(x['成交'] * R.choice([.1, .2, 1])), 备注='售后补偿'); O.append(x)
        for dd in days(m, int(5 * g)):
            it = R.choices(made, hot(m, made))[0]; q = R.choice([20, 30, 50]); O.append(dict(日期=D(2027, m, dd), 对象='线下批发', 单位=R.choice([U[13], U[14]]), 货品=it, 数量=q, 成交=m2(q * OF[it][10] * .92), 快改=0, 备注='自己来提货'))
    for m, dd, it in ((3, 18, 'L2701-红-M'), (5, 9, 'T2701-黑-L')):
        O.append(dict(日期=D(2027, m, dd), 对象='国际站店', 单位=U[11], 单号=f'YP27{m:02d}', 货品=it, 数量=2, 成交=0, 际改=65, 备注='寄样衣'))
    O.sort(key=lambda x: x['日期']); return O


def nice(R, d):
    """示范：半年、七个店铺。先排订单，再照卖出去的量买面料、发加工、进成衣、调到平台仓；钱照独立模型算出来的数付"""
    import model
    T = d['表']; O = T[DD] = orders(R); ST_ = {x[0]: x for x in SHOP}; use = Co.Counter(); last = D(2027, 6, 30)
    for x in O:
        if OF[x['货品']][5] != '代发':
            use[ST_[x['对象']][5], x['货品'], x['日期'].month] += (x.get('数量') or 0)
    G = []; far = ('Temu仓', '海外仓'); spare = lambda it, n: R.choice([1, 2, 3, 4]) if n else (1 if R.random() < .15 else 0)
    for it in NAMES:                                                # 期初：够卖一月；冬装、秋装多压了一些
        if OF[it][5] == '代发':
            continue
        c = cost0(OF[it]); dead = 34 if it.startswith('Y2702') else 26 if it.startswith('W2702') else 0
        for w in ('自己的仓',) + far:
            n = use[w, it, 1] + (dead if w == '自己的仓' else 6 if use[w, it, 1] and w == 'Temu仓' else 2 if use[w, it, 1] else 0)
            n and G.append(dict(日期=None, 类型='期初库存', 货品=it, 仓库=w, 数量=n, 实额=m2(n * c * (1.05 if w != '自己的仓' else 1))))
    stock = Co.Counter({'全棉汗布': 260, '雪纺布': 420, '弹力牛仔布': 380, '抓绒布': 150, '拉链': 300, '吊牌包装袋': 1500}); price = {m[0]: m[2] for m in MAT}; G += [dict(日期=None, 类型='期初库存', 货品=k, 仓库='自己的仓', 数量=n, 实额=m2(n * price[k])) for k, n in stock.items()]; jg = 0
    for m in range(1, 7):                                           # 这个月做下个月要卖的；六月做的留一部分没收回来
        tot = Co.Counter(); mv = {}
        for it in NAMES:
            if OF[it][5] == '代发':
                continue
            f = {w: use[w, it, m + 1] + spare(it, use[w, it, m + 1]) for w in far} if m < 6 else {w: use[w, it, 6] // 3 for w in far}; mv[it] = f; tot[it] = sum(f.values()) + (use['自己的仓', it, m + 1] + spare(it, use['自己的仓', it, m + 1]) if m < 6 else use['自己的仓', it, 6] // 2)
        need = Co.Counter(); plans = []
        for s in ST:
            L = [(it, tot[it]) for it in NAMES if OF[it] is s and tot[it]]
            if s[5] == '加工' and L:
                n = sum(q for _, q in L); jg += 1; plans.append((f'JG27{jg:03d}', s, L, n)); need[s[6]] += n * s[7]; need['吊牌包装袋'] += n; need['拉链'] += n if s[1] == '牛仔裤' else 0
            elif s[5] == '采购' and L:
                day = D(2027, m, R.randint(13, 18))
                for it, q in L:
                    G.append(dict(日期=day, 类型='采购入库', 单位=U[3], 单号=f'CG27{m:02d}{day.day:02d}', 货品=it, 仓库='自己的仓', 数量=q, 单价=m2(s[8] * R.choice([1, 1, 1.02, .98]))))
        for k, n in need.items():
            buy = max(0, n * 1.03 + 20 - stock[k])
            if buy:
                step = {'全棉汗布': 10, '雪纺布': 50, '弹力牛仔布': 50, '抓绒布': 10, '拉链': 100, '吊牌包装袋': 500}[k]; q = int(buy // step + 1) * step; sup = next(x[3] for x in MAT if x[0] == k); fr = 60 if k in ('弹力牛仔布', '雪纺布') else None; stock[k] += q; G.append({a: b for a, b in dict(日期=D(2027, m, R.randint(1, 3)), 类型='采购入库', 单位=U[sup], 单号=f'ML27{m:02d}', 货品=k, 仓库='自己的仓', 数量=q, 单价=m2(price[k] * R.choice([1, 1.01, 1.02, .98])), 附加=fr, 附单位=U[7] if fr else None).items() if b is not None})
        for no, s, L, n in plans:
            fac = U[4] if s[1] in ('T恤', '长袖T恤', '卫衣', '运动裤') else U[5]; d0 = D(2027, m, R.randint(4, 7))
            for k, q in [(s[6], m2(n * s[7] * 1.02)), ('吊牌包装袋', n)] + ([('拉链', n)] if s[1] == '牛仔裤' else []):
                stock[k] -= q; G.append(dict(日期=d0, 类型='加工领料', 单位=fac, 单号=no, 货品=k, 仓库='自己的仓', 数量=q))
            late = m == 6 and s[0] in ('L2701', 'N2701', 'K2701'); half = R.random() < .45 or late; d1, d2 = D(2027, m, R.randint(14, 17)), D(2027, m, R.randint(19, 22)); first = True
            for it, q in L:
                a = q // 2 if half else q
                for day, w in ((d1, a), (d2, q - a)):
                    if w and not (late and day == d2):
                        G.append({a_: b_ for a_, b_ in dict(日期=day, 类型='加工入库', 单位=fac, 单号=no, 货品=it, 仓库='自己的仓', 数量=w, 附加=m2(w * s[8]), 整单=n if first else None).items() if b_ is not None}); first = False
        have = Co.Counter()
        if m == 6:                                                  # 六月晚到的那几款还没做完，不调拨
            for it in mv:
                if OF[it][0] in ('L2701', 'N2701', 'K2701'):
                    mv[it] = {w: 0 for w in far}
        for w in far:
            day = D(2027, m, R.randint(24, 27)); L = [(it, f[w]) for it, f in mv.items() if f[w]]; n = sum(q for _, q in L); fr = m2(n * (.45 if w == 'Temu仓' else 7.5)); left = fr
            for i, (it, q) in enumerate(L):
                a = m2(fr * q / n) if i < len(L) - 1 else m2(left); left = m2(left - a); G.append(dict(日期=day, 类型='调拨', 货品=it, 仓库='自己的仓', 调到=w, 数量=q, 附加=a, 附单位=U[7] if w == 'Temu仓' else U[8], 备注='发到平台仓的运费' if w == 'Temu仓' else '空运、清关'))
    G += [dict(日期=D(2027, 3, 31), 类型='盘点', 货品='T2701-黑-M', 仓库='自己的仓', 数量=-1, 备注='盘点少一件'), dict(日期=D(2027, 6, 30), 类型='盘点', 货品='Y2702-黑-L', 仓库='自己的仓', 数量=1), dict(日期=D(2027, 5, 18), 类型='领用', 货品='W2702-黑-L', 仓库='自己的仓', 数量=2, 对象='Temu一店', 备注='拍照用'), dict(日期=D(2027, 4, 9), 类型='采购退货', 单位=U[0], 货品='全棉汗布', 仓库='自己的仓', 数量=5, 单价=33)]
    G.sort(key=lambda x: x['日期'] or d['启用'] - DAY1); T[JH] = G
    # 费用
    F = T[FY]; sale = Co.Counter()
    for x in O:
        sale[x['对象'], x['日期'].month] += (x.get('成交') or 0) - (x.get('退款') or 0)
    for m in range(1, 7):
        F += [dict(日期=D(2027, m, 10), 类别='广告推广费', 摘要='外贸直通车充值', 金额=m2(R.randint(26, 38) * 100), 对象='国际站店', 账户='基本户'), dict(日期=D(2027, m, 11), 类别='广告推广费', 摘要='1688 推广充值', 金额=m2(R.randint(8, 14) * 100), 对象='1688一店', 账户='支付宝（1688）'), dict(日期=D(2027, m, 8), 类别='拍照、模特、样衣', 摘要='新款拍照', 金额=m2(R.randint(12, 26) * 100), 账户='基本户'), dict(日期=D(2027, m, 15), 类别='打版、开发费', 摘要='新款打版', 金额=m2(R.randint(5, 14) * 100), 单位=U[4]), dict(日期=D(2027, m, 5), 类别='办公室房租、水电', 摘要='仓库连办公室房租', 金额=6500, 单位=U[15], 账户='基本户'), dict(日期=D(2027, m, 27), 类别='平台会员费、软件费', 摘要='店铺管理软件', 金额=399, 账户='基本户'), dict(日期=eom(2027, m), 类别='快递账单差额', 摘要='快递公司账单比我们算的多', 金额=m2(R.randint(20, 180)), 单位=U[7])]
    F += [dict(日期=D(2027, 2, 20), 类别='平台罚款、售后赔付', 摘要='平台抽检不合格扣款', 金额=300, 对象='Temu二店', 账户='Temu钱包'), dict(日期=D(2027, 3, 12), 类别='办公费', 摘要='打印机、标签纸', 金额=760, 账户='现金')]; F.sort(key=lambda x: x['日期']); staff = [x['员工'] for x in d['基础']['员工']]
    for m in range(1, 7):
        for p in staff:
            T[GZ].append({k: v for k, v in dict(月份=202700 + m, 姓名=p, 计件=m2(R.randint(3, 14) * 100) if p in ('小甲', '小乙') else None, 补贴=200 if p == '小丙' else None, 扣款=80 if (p, m) == ('小丙', 3) else None, 个税=m2(R.uniform(20, 90)) if p in ('小甲', '小丁') else None).items() if v is not None})
    T[GD] = [dict(名称='货架、打包台', 类别='设备、电脑等', 数量=1, 日期=D(2026, 3, 10), 原值=11800, 残值=.05, 月数=60, 已提=1681.5, 用途='店铺仓库'), dict(名称='电脑三台', 类别='设备、电脑等', 数量=3, 日期=D(2026, 8, 2), 原值=13500, 残值=.05, 月数=36, 已提=1425, 用途='管理'), dict(名称='国际站年费', 类别='装修、平台年费', 数量=1, 日期=D(2027, 1, 6), 原值=29800, 供应商=U[9], 月数=12, 用途='店铺仓库', 对象='国际站店'), dict(名称='1688 会员年费', 类别='装修、平台年费', 数量=1, 日期=D(2026, 10, 1), 原值=6688, 月数=12, 已提=1672, 用途='店铺仓库', 对象='1688一店')]
    T[FL] = [dict(日期=D(2027, 6, 30), 摘要='计提第二季度所得税', 借方='所得税费用', 贷方='应交税费', 金额=2600)]
    # 钱：先算好每个店铺、客户该付多少，每个单位欠多少（独立模型算的），再排到账、付款
    m0 = model.Model(d); Z = T[ZJ]; add = lambda day, acc, cat, zy, sr=None, zc=None, **k: Z.append({a: v for a, v in dict(日期=day, 账户=acc, 类别=cat, 摘要=zy, 收入=sr, 支出=zc, **k).items() if v is not None}); IN, CUS = '平台结算到账', '收外贸、批发客户的钱'
    purse = {'Temu一店': 'Temu钱包', 'Temu二店': 'Temu钱包', '1688一店': '支付宝（1688）', '1688代发店': '支付宝（1688）', '独立站': '独立站收款账户'}; k_ = lambda s: 'yb'; half = lambda s, a, b: m2(sum(z['yb'] for z in m0.D if z['ob'] == s and not z['ku'] and a <= z['day'] <= b))
    for m in range(1, 7):
        for s, acc in purse.items():
            old = ST_[s][7] if s == '独立站' else ST_[s][8]
            m == 1 and old and add(D(2027, 1, 8), acc, IN, '上年 12 月下半月货款', old, 对象=s); v = half(s, D(2027, m, 1), D(2027, m, 15)); v > 0 and add(D(2027, m, 24), acc, IN, f'{m} 月上半月货款', v, 对象=s)
            if m > 1:
                v = half(s, D(2027, m - 1, 16), eom(2027, m - 1)); v > 0 and add(D(2027, m, 9), acc, IN, f'{m - 1} 月下半月货款', v, 对象=s)
        for u in (U[13], U[14]):                                    # 批发客户：下个月初结上个月的
            v = m2(sum(z['yb'] for z in m0.D if z['ku'] == u and z['day'] < D(2027, m, 1)) + (5200 if u == U[13] else 0) - sum(z.get('收入', 0) for z in Z if z.get('单位') == u)); v > 0 and add(D(2027, m, 7), '基本户', CUS, '上个月货款', v if (u, m) != (U[14], 6) else m2(v * .5), 单位=u)
    by = Co.defaultdict(float); when = {}                           # 外贸：下单收三成定金，发货以后收尾款
    for z in m0.D:
        if z['ku'] in U[10:13] and z['yb'] > 0:
            by[z['ku'], z['no']] += z['yb']; when[z['ku'], z['no']] = z['day']
    add(D(2027, 1, 12), '国际站美元账户', CUS, '上年的尾款', 3200, 单位=U[10])
    for (u, no), v in by.items():
        acc = '欧元账户' if u == U[12] else '国际站美元账户'; day = when[u, no]; a = m2(v * .3); d1, d2 = max(D(2027, 1, 2), day - dt.timedelta(R.randint(9, 15))), day + dt.timedelta(R.randint(6, 26)); add(d1, acc, CUS, f'{no} 定金 30%', a, 单位=u); d2 <= last and add(d2, acc, CUS, f'{no} 尾款', m2(v - a), 单位=u)
    for q, u, zy in ((2100, U[11], 'GJ2707001 定金 30%'),):         # 七月才发货的定金：六月底还是预收
        add(D(2027, 6, 26), '国际站美元账户', CUS, zy, q, 单位=u)
    left = lambda acc, day: m2(m0.acc[acc]['oy'] if m0.acc[acc]['cy'] else m0.acc[acc]['op']) + sum(z.get('收入', 0) - z.get('支出', 0) for z in Z if z['账户'] == acc and z['日期'] <= day) - sum(x['金额'] for x in F if x.get('账户') == acc and x['日期'] <= day)
    for m in range(1, 7):
        add(D(2027, m, 13), '独立站收款账户', '广告推广费', '社媒广告（美元）', None, R.randint(26, 40) * 10, 对象='独立站')
        for acc, cy in (('Temu钱包', 0), ('支付宝（1688）', 0), ('国际站美元账户', 1), ('独立站收款账户', 1), ('欧元账户', 2)):
            for day in ((D(2027, m, 11), D(2027, m, 26)) if not cy else (D(2027, m, 28),)):
                v = int(left(acc, day) / 100) * 100 - (500 if cy == 1 else 400 if not cy else 0)
                if v > (500 if not cy else 300) and not (cy == 2 and m % 2):
                    rt = next(c for a, b, c in reversed(FXR) if a == CCY[cy - 1] and b <= day) if cy else 0; add(day, acc, '内部转账', '结汇' if cy else '提到银行', None, v, 对方='基本户', **(dict(汇率=round(rt + R.choice([-.02, -.01, .01, .015]), 4)) if cy else {}))
        for u in U[:10]:
            owe = m2(sum(v for q, v, f in m0.P[2].get(u, []) if q is None or q < D(2027, m, 1)) - sum(z.get('支出', 0) for z in Z if z.get('单位') == u)); owe > 5 and add(D(2027, m, 20 if u in U[:7] else 12), '基本户', '付快递、平台仓账单' if u in U[7:10] else '付供应商、加工厂货款', f'付 {m - 1 or 12} 月底前的账', None, owe if u != U[1] or m % 2 else m2(owe * .6), 单位=u)
        W = [w for w in m0.W if w['ym'] == 202700 + m - 1]; add(D(2027, m, 10), '基本户', '发放工资', '发上个月工资', None, m2(sum(w['实发'] for w in W)) if W else 24500); add(D(2027, m, 15), '基本户', '缴社保公积金', '社保', None, m2(sum(w['个'] + w['公'] for w in W)) if W else 6800)
        m % 3 == 1 and add(D(2027, m, 14), '基本户', '缴增值税、附加税' if m > 1 else '缴个税、以前欠的税', '上季度的税', None, 6120.5 if m > 1 else 3200); add(D(2027, m, 21), '基本户', '利息收入' if m % 3 == 0 else '银行手续费', '结息' if m % 3 == 0 else '转账手续费', 58.7 if m % 3 == 0 else None, None if m % 3 == 0 else 45)
        intl = m2(sum(z['国际'] for z in m0.D if D(2027, m, 1) - dt.timedelta(31) < z['day'] < D(2027, m, 1))); pk = m2(sum(z['包装'] for z in m0.D if z['day'].month == m) * .95); add(D(2027, m, 18), '基本户', '付国际运费、包装吊牌', '货代账单', None, intl or 1800); add(D(2027, m, 25), '基本户', '付国际运费、包装吊牌', '包装袋、吊牌', None, pk)
    Z.sort(key=lambda x: x['日期']); buy = Co.Counter()
    for z in m0.G:
        if z['t'] == 2 and z['day'] < D(2027, 6, 1):
            buy[eom(z['day'].year, z['day'].month), z['u']] += z['je']
    T[JP] = invoices(R, JP, d['公司'], [(q, u, m2(v)) for (q, u), v in sorted(buy.items())], 5000); T[XP] = invoices(R, XP, d['公司'], sorted([(D(2027, R.randint(1, 6), R.randint(1, 28)), R.choice(['个人', U[13], U[14]]), m2(R.choice([1380, 2580, 758, 3280, 1690]))) for _ in range(24)], key=lambda x: x[0]), 8000)
    return d


def rough(R, d, last, n, bad):
    """订单的难资料：没登记的店铺、客户、SKU、仓库、早于启用、没填、重复单号、退款、负数、币种没汇率、改过的费用"""
    T, start = d['表'], d['启用']; oops = lambda p=bad: R.random() < p; O = []; nos = []; span = (last - start).days; shops = [x[0] for x in SHOP]; whs = [w[0] for w in WH]; cus = U[10:15] if U[10:15] else U
    for i in range(n):
        day = start - dt.timedelta(R.randint(1, 30)) if oops(bad / 2) else start + dt.timedelta(R.randint(0, span)); q = R.choices([1, 2, 5, 30], [60, 20, 14, 6])[0]; it = R.choice(NAMES); p = OF[it][10]; no = f'NO{i:07d}'
        if nos and R.random() < .1:
            no, d2 = R.choice(nos[-40:]); day = d2 if R.random() < .5 else day
        nos.append((no, day)); s = R.choice(shops); x = dict(日期=day, 对象=s, 单号=no if R.random() < .8 else None, 货品=it, 仓库=R.choice(whs) if R.random() < .4 else None, 数量=q, 成交=m2(p * q * R.uniform(.5, 1.3)) if not s.startswith('Temu') or R.random() < .3 else None)
        z = R.random()
        if z < .06: x.update(退款=m2(p * q * .4), 退数=q)
        elif z < .1: x['退款'] = m2(p * R.random())
        elif z < .14: x.update(数量=None, 成交=None, 退款=m2(R.uniform(20, 300)), 退数=R.choice([None, 1]))
        elif z < .16: x.update(数量=-1, 成交=-m2(p))
        if R.random() < .3: x['单位'] = R.choice(cus)
        if R.random() < .08: x['罚'] = m2(R.uniform(1, 40))
        if R.random() < .06: x['币改'] = R.choice([RMB] + CCY[:3])
        if R.random() < .05: x['汇改'] = round(R.uniform(6.5, 7.6), 4)
        if R.random() < .15: x['单数'] = R.randint(0, 6)
        for k in ('扣改', '手改', '际改', '快改', '操改', '包改'):
            if R.random() < .03: x[k] = R.choice([0, m2(R.uniform(1, 60))])
        if R.random() < .03: x['成改'] = m2(R.uniform(10, 90))
        if bad:
            if oops(): x['对象'] = R.choice([None, '没有的店'])
            if oops(): x['货品'] = R.choice([None, '没有的货'])
            if oops(): x['仓库'] = '没有的仓'
            if oops(): x['单位'] = '没有的客户'
            if oops(): x['数量'] = R.choice([None, 0])
            if oops(bad / 3): x['日期'] = None
            if oops(): x['单号'] = R.choice([None, i, ' ' + no + ' '])
            if oops(): x['退数'] = q + 1
            if oops(): x['币改'] = '港币'                           # 没有汇率的
        O.append({k: v for k, v in x.items() if v is not None})
    O.sort(key=lambda x: (x.get('日期') or start) + dt.timedelta(R.randint(-4, 4))); T[DD] = O


def fxrows(R, d, last, n):
    """外币的难资料：收外币客户、外币店铺的钱（有多收、退钱的），结汇，外币账户互转，月底调汇，外币付费用"""
    L = d['表'][ZJ]; start = d['启用']; fc = ['国际站美元账户', '独立站收款账户', '欧元账户']; CUS = '收外贸、批发客户的钱'
    for _ in range(n):
        x = dict(日期=start + dt.timedelta(R.randint(0, (last - start).days)), 账户=R.choice(fc)); z = R.random(); amt = m2(R.uniform(20, 3000)); io = '支出' if R.random() < .12 else '收入'
        if z < .4: x.update({'类别': CUS, '单位': R.choice(U[10:13]), io: amt})
        elif z < .6: x.update({'类别': '平台结算到账', '对象': R.choice(['国际站店', '独立站']), io: amt})
        elif z < .85: x.update(类别='内部转账', 支出=amt, 对方=R.choice(['基本户', '基本户'] + fc))
        elif z < .92: x.update({'类别': '汇兑损益调整', io: m2(amt / 20)})
        else: x.update(类别='广告推广费', 支出=m2(amt / 5), 对象='独立站')
        if R.random() < .15: x['汇率'] = round(R.uniform(6.8, 7.5), 4)
        if R.random() < .08: x['冲汇'] = round(R.uniform(6.8, 7.5), 4)
        L.append(x)
    L.sort(key=lambda x: (x.get('日期') or start) + dt.timedelta(R.randint(-4, 4)))


def named(d):
    """给底子的 hard 用：SKU 名称是公式算的，另外补上；表是同一份"""
    from model import sku
    return {**d, '基础': {**d['基础'], '货品': [{**x, '货品': sku(x)} for x in d['基础']['货品']]}}


def make(kind='nice', seed=0):
    R = random.Random({'nice': 27, 'hard': 11, 'few': 3, 'none': 1, 'big': 8}[kind] + 100 * seed); start = D(2027, 1, 1); d = blank(start, '示例服装电商有限公司（假资料）')
    if kind == 'none':
        return d
    base_of(d)
    if kind == 'nice':
        return nice(R, d)
    last = {'hard': D(2028, 3, 20), 'few': D(2027, 1, 9), 'big': D(2028, 6, 30)}[kind]; b = d['基础']
    if kind == 'hard':                                              # 设定也有缺的
        b['对象'][3]['象仓'] = None; b['对象'][4]['象台'] = '没有的平台'; b['平台'] = [dict(平台='Temu', 台式=MODE[0]), dict(平台='阿里巴巴国际站', 台式=MODE[1]), dict(平台='1688', 台式=None), dict(平台='独立站', 台式=MODE[2]), dict(平台='线下批发', 台式=MODE[2])]; b['仓库'][3]['仓单'] = None; b['仓库'][0]['仓单'] = '没登记的快递'; b['代发价'] = b['代发价'][1:] + [dict(代仓='代发工厂', 代款='T2701', 代起=D(2027, 6, 1), 代价=15), dict(代仓='自己的仓', 代款='T2701', 代价=9), dict(代仓='代发工厂', 代款='没有的款', 代价=9)]; b['货品'] += [dict(款号='P2799', 颜色='黑', 尺码=z, 货单='件', 货类='裤子', 货参=30, 供价=50) for z in (38, 40)] + [dict(款号='P2799', 颜色='黑', 尺码=38, 货单='件', 货参=99)]; b['账户'][4]['账原'], b['账户'][4]['账期初'] = -50, -300
    n = {FY: 90, ZJ: 160, JH: 330, GZ: 60, GD: 14, FL: 24, XP: 70, JP: 60} if kind == 'hard' else {FY: 4, ZJ: 8, JH: 8, GZ: 3, GD: 2, FL: 2, XP: 6, JP: 6} if kind == 'few' else {k: CAP[k] - 40 for k in CAP}
    if kind == 'big':                                               # 名单也放满：1500 个 SKU、30 个店铺、270 个单位、10 个仓库
        k = 0
        while len(b['货品']) < N_HP:
            k += 1; b['货品'] += [dict(款号=f'X{k:03d}', 颜色=c, 尺码=z, 货单='件', 货类=f'分类{k % 9}', 季节='四季', 货种='成衣', 供价=40, 货参=R.randint(10, 90)) for c in ('黑', '白') for z in SM][:N_HP - len(b['货品'])]
        b['对象'] += [dict(对象=f'店{i:02d}', 象台=['Temu', '1688'][i % 2], 象扣=.01, 象仓='自己的仓') for i in range(N_OB - len(SHOP))]; b['仓库'] += [dict(仓库=f'仓{i}', 仓类='自仓', 仓单=U[7], 单运=6, 件运=1) for i in range(N_WH - len(WH))]; b['账户'] += [dict(账户=f'账户{i:02d}', 账型='银行', 账期初=1000) for i in range(N_ACC - 1 - len(b['账户']))]; b['单位'] += [dict(单位=f'单位{i:03d}', 单类='供应商') for i in range(lay_un0() - len(UNITS))]
        from model import sku
        names = [sku(x) for x in b['货品']]; [OF.setdefault(a, ('', '', '', '', '', '', None, 0, 0, 40, 45, 6, 20, 1)) for a in names]; NAMES[:] = names; SHOP[:] = [(x['对象'],) for x in b['对象']]; WH[:] = [(w['仓库'],) for w in b['仓库']]
    rough(R, d, last, {'hard': 460, 'few': 14, 'big': CAP[DD] - 20}[kind], .04 if kind == 'hard' else 0 if kind == 'few' else .005); hard(R, named(d), last, n, bad=.05 if kind == 'hard' else .01 if kind == 'big' else 0); kind == 'few' or fxrows(R, d, last, 90 if kind == 'hard' else 20)
    return d


def lay_un0():
    import lay
    return lay.UN0


dat = make('nice'); LAID_DEMO = laid_of(dat, 30)
fill = lambda wb: write(wb, dat)


def pick(wb):
    """示范本打开时先选好的"""
    if '对账单' in wb.sheetnames:
        wb['对账单']['B3'].value = U[10]; wb['颜色尺码']['B3'].value = 'L2701'
