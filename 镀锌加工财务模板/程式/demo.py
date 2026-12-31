"""镀锌加工的假资料：make(种类, 随机数) → dat。nice 示范（公司、人名、单位全是编的）；hard 故意有错的；few 几笔；none 全空；big 接近上限。"""
import random
from dk import *

KH = ['宏筑钢构（示例）', '安途护栏（示例）', '立杆铁塔（示例）', '恒固紧固件（示例）', '顺通管业（示例）', '绿棚温室（示例）', '路达交通设施（示例）', '建联钢结构（示例）']; ZHA = '再生锌料行（示例）'
XY, RQ, GD_, HG, FLS, GC, HB, WX, CZ, QZ = '南岭锌业（示例）', '城北燃气（示例）', '城北供电（示例）', '祥和化工（示例）', '五金辅料行（示例）', '钢材贸易行（示例）', '环保处理公司（示例）', '机修服务部（示例）', '工业园出租方（示例）', '起重设备厂（示例）'
GQ, L1, L2 = '固定班', '挂镀线', '紧固件离心线'
RATE_ = {'钢结构': .045, '护栏板': .066, '铁塔件': .053, '管件': .061, '紧固件': .05}
WHO = {KH[0]: '钢结构', KH[1]: '护栏板', KH[2]: '铁塔件', KH[3]: '紧固件', KH[4]: '管件', KH[5]: '管件', KH[6]: '护栏板', KH[7]: '钢结构'}
wd = lambda d: d.weekday() < 6 and not (d.month == 2 and 14 <= d.day <= 22) and not (d.month == 10 and d.day <= 3)
t3 = lambda x: round(x + 1e-9, 3)


def base(d, small=False):
    ST = [('示例员工甲', '镀锌班长', '生产工人', L1, 6500, 420, 1180, 4), ('示例员工乙', '镀锌工', '生产工人', L1, 5200, 400, 1080, 3), ('示例员工丙', '镀锌工', '生产工人', L1, 5200, 400, 1080, 3), ('示例员工丁', '挂件工', '生产工人', L1, 4800, 400, 1080, 2.5), ('示例员工戊', '挂件工', '生产工人', L1, 4800, 400, 1080, 2.5), ('示例员工己', '酸洗工', '生产工人', L1, 5000, 400, 1080, 2.5), ('示例员工庚', '酸洗工', '生产工人', L1, 5000, 400, 1080, 2.5),
          ('示例员工辛', '离心班长', '生产工人', L2, 6200, 420, 1180, 9), ('示例员工壬', '离心工', '生产工人', L2, 5000, 400, 1080, 7), ('示例员工癸', '叉车工', '生产工人', None, 5600, 400, 1080, 1), ('示例业务员', '业务', '销售', None, 6000, 420, 1180, None), ('示例会计', '会计', '管理', None, 6500, 420, 1180, None), ('示例厂长', '厂长', '管理', None, 12000, 620, 1720, None)]
    d['基础'] = {'账户': [('基本户', '银行', 1286000), ('一般户', '银行', 126500.5), ('承兑汇票', '其他', 80000), ('微信', '微信', 8520.35), ('现金', '现金', 6200)], '单位': [dict(单位=n, 单类='客户', 单票=None) for n in KH + [ZHA]] + [dict(单位=n, 单类='供应商') for n in (XY, RQ, GD_, HG, FLS, GC, HB, WX, CZ, QZ)], '对象': [(L1, '两班，7 米锌锅'), (L2, '小件离心')],
        '工件': [('钢结构', .03, .07), ('护栏板', .05, .09), ('铁塔件', .035, .08), ('管件', .04, .09), ('紧固件', .03, .08), ('其他件', None, None)], '货品': [{**z, '货参': dict(锌锭=23000, 锌丝=26, 助镀剂=7.5, 盐酸=420, 双氧水=2.2).get(z['货品'], 4200 if '钢材' in z['货品'] else 6.5), '货低': dict(锌锭=10, 助镀剂=200, 盐酸=2).get(z['货品'])} for z in ZLH], '员工': [dict(zip(('员工', '岗位', '员用途', '员对象', '底薪', '员个社', '员公社', '吨提'), x)) for x in ST]}
    y = d['启用']; d['基础']['价格'] = [(None, None, '按白件重', y, 2150), (None, '紧固件', '按白件重', y, 2720), (None, '护栏板', '按白件重', y, 2080), (KH[1], '护栏板', '按白件重', y, 2020), (KH[2], None, '按黑件重', y, 2260), (KH[4], '管件', '按白件重', y, 2190), (None, None, '按白件重', D(2026, 7, 1), 2230), (None, '紧固件', '按白件重', D(2026, 7, 1), 2800), (None, '护栏板', '按白件重', D(2026, 7, 1), 2160), (KH[1], '护栏板', '按白件重', D(2026, 7, 1), 2090), (KH[2], None, '按黑件重', D(2026, 7, 1), 2350), (None, None, '按件', y, 35)]


def nice(d, R, start, last):
    T = d['表']; days = [start + DAY1 * i for i in range((last - start).days + 1)]; out, up = {}, {}; no = 0; add = lambda sh, **k: T[sh].append({a: b for a, b in k.items() if b is not None})
    months = sorted({(x.year, x.month) for x in days}); ar = {}; bill = {}; buy = {}; cl = {}
    # 启用时在厂的
    for u, w, n in ((KH[0], 21.36, 64), (KH[1], 12.5, 310), (KH[3], 5.2, 26)):
        add(LL, 单位=u, 类型='期初在厂', 工件=WHO[u], 件数=n, 黑重=w); out.setdefault(start + DAY1 * 2, []).append((u, WHO[u], n, w))
    for x in days:
        if not wd(x):
            continue
        for u in R.sample([KH[0], KH[1], KH[2], KH[4], KH[5], KH[6], KH[7]], 1 if x.day % 7 else 2) + ([KH[3]] if x.day % 4 == 0 else []):
            g = WHO[u]; small = g == '紧固件'; w = t3(R.uniform(6, 9.5) if small else R.uniform(12, 24)); n = int(w * {'钢结构': 3, '护栏板': 25, '铁塔件': 14, '管件': 60, '紧固件': 5}[g]); no += 1
            add(LL, 日期=x, 单位=u, 工件=g, 件数=n, 黑重=w, 车牌=f'示A{10000 + R.randint(1, 60)}', 单号=f'L{no:05d}'); a = x + DAY1 * R.randint(2, 4)
            if R.random() < .25 and not small:
                q = t3(w * .55); k = int(n * .55); out.setdefault(a, []).append((u, g, k, q)); out.setdefault(a + DAY1 * 2, []).append((u, g, n - k, t3(w - q)))
            else:
                out.setdefault(a, []).append((u, g, n, w))
    if days:                                                       # 一车没镀就拉回去
        add(LL, 日期=D(2026, 5, 18), 单位=KH[5], 工件='管件', 件数=300, 黑重=5.1, 备注='临时加的货'); add(LL, 日期=D(2026, 5, 20), 单位=KH[5], 类型='原样退回', 工件='管件', 件数=300, 黑重=5.1, 备注='客户说不镀了'); T[LL].sort(key=lambda z: z.get('日期') or start - DAY1)
    k = 0
    for x in days:
        for u, g, n, w in out.get(x, []):
            k += 1; b = t3(w * (1 + RATE_[g] + R.uniform(-.006, .006))) if k != 180 else t3(w * 1.118); f = '按黑件重' if u == KH[2] else None; jj = R.choice([280, 450, 600]) if R.random() < .12 else None; ln = L2 if g == '紧固件' else L1
            add(CH, 日期=x, 单位=u, 工件=g, 件数=n, 黑重=w, 白重=b, 方式=f, 加收=jj, 改价=2100 if u == KH[7] and R.random() < .15 else None, 对象=ln, 单号=f'C{k:05d}', 车牌=f'示A{10000 + R.randint(1, 60)}', 备注=None if not jj else R.choice(['代送货运费', '局部返镀', '喷塑']))
            y = x - DAY1; q = cl.setdefault((y if y >= start else x, ln), [0]); q[0] += b
            p = next((z[4] for z in reversed(d['基础']['价格']) if z[3] <= x and z[2] == (f or '按白件重') and z[0] in (u, None) and z[1] in (g, None) and (z[0] or z[1])), None) or next(z[4] for z in reversed(d['基础']['价格']) if z[3] <= x and z[2] == '按白件重' and z[0] is None and z[1] is None)
            bill[u, x.year, x.month] = bill.get((u, x.year, x.month), 0) + (T[CH][-1].get('改价') or p) * (w if f else b) + (jj or 0)
    # 生产日报
    for (x, ln), (q,) in sorted(cl.items()):
        q = t3(q); L = ln == L2; add(RB, 日期=x, 对象=ln, 班次='白班' if x.day % 2 else '夜班', 产量=q, 返镀=t3(q * .03) if R.random() < .2 else None, 用气=round(q * R.uniform(25, 29) * (1.25 if L else 1)), 用电=round(q * R.uniform(38, 46) * (1.4 if L else 1)), 锌灰=round(q * R.uniform(5.2, 6.8)), 锌渣=round(q * R.uniform(4.4, 5.8)))
    prod = lambda y, m, ln=None: sum(z['产量'] for z in T[RB] if (z['日期'].year, z['日期'].month) == (y, m) and (ln is None or z['对象'] == ln)); use = lambda y, m, c: sum(z[c] for z in T[RB] if (z['日期'].year, z['日期'].month) == (y, m))
    for g, q, v in (('锌锭', 18.6, 418500), ('锌丝', 60, 1560), ('助镀剂', 900, 6750), ('盐酸', 9, 3780), ('双氧水', 300, 660), ('挂具、铁丝', 1200, 7800)):
        add(JH, 类型='期初库存', 货品=g, 数量=q, 实额=v)
    for i, (y, m) in enumerate(months):
        e = eom(y, m); A = lambda q: min(last, D(y, m, min(q, e.day))); pr = 22300 + 150 * ((i * 5) % 9) - 60 * i // 3; need = prod(y, m) * .0605; J = []; J.append(dict(日期=A(3), 类型='采购入库', 单位=XY, 单号=f'Z{y % 100}{m:02d}1', 货品='锌锭', 数量=t3(need * .55), 单价=pr)); J.append(dict(日期=A(17), 类型='采购入库', 单位=XY, 单号=f'Z{y % 100}{m:02d}2', 货品='锌锭', 数量=t3(need * .47), 单价=pr + R.choice([-180, 90, 220])))
        J += [dict(日期=A(4), 类型='采购入库', 单位=HG, 货品='盐酸', 数量=t3(prod(y, m) * .024), 单价=420), dict(日期=A(4), 类型='采购入库', 单位=HG, 货品='助镀剂', 数量=round(prod(y, m) * 1.15), 单价=7.4), dict(日期=A(5), 类型='采购入库', 单位=FLS, 货品='挂具、铁丝', 数量=round(prod(y, m) * 1.6), 单价=6.5)]
        for ln, k_ in ((L1, .0595), (L2, .064)):
            for q in (6, 13, 20, 27):
                J.append(dict(日期=A(q), 类型='领用', 货品='锌锭', 数量=t3(prod(y, m, ln) * k_ / 4), 对象=ln))
            J += [dict(日期=A(12), 类型='领用', 货品='盐酸', 数量=t3(prod(y, m, ln) * .0235), 对象=ln), dict(日期=A(12), 类型='领用', 货品='助镀剂', 数量=round(prod(y, m, ln) * 1.12), 对象=ln), dict(日期=A(12), 类型='领用', 货品='挂具、铁丝', 数量=round(prod(y, m, ln) * 1.55), 对象=ln)]
        if e <= last and i % 3 == 1:
            J.append(dict(日期=e, 类型='盘点', 货品='锌锭', 数量=R.choice([-.16, -.09, .12]), 备注='锌锅和仓库盘点'))
        if i in (3, 9):                                               # 包工包料：买钢材、领用、出货
            J += [dict(日期=A(8), 类型='采购入库', 单位=GC, 货品='钢材（包工包料用）', 数量=12.4, 单价=4180), dict(日期=A(10), 类型='领用', 货品='钢材（包工包料用）', 数量=12.4, 对象=L1)]; add(CH, 日期=A(19), 单位=KH[7], 类型='包工包料', 工件='钢结构', 件数=38, 黑重=12.2, 白重=12.73, 改价=7650, 对象=L1, 单号=f'B{i:03d}', 备注='包料加工')
        T[JH] += [z for z in sorted(J, key=lambda z: z['日期']) if z['日期'] <= last and z['数量']]
        if A(26) <= last:                                            # 卖锌渣、锌灰
            for t, c, p in (('锌渣', '锌渣', 15200), ('锌灰', '锌灰', 9300)):
                add(CH, 日期=A(26), 单位=ZHA, 类型='卖锌渣锌灰', 白重=t3(use(y, m, c) / 1000 * .97), 改价=p, 账户='基本户', 备注=t)
        F = [(5, '厂房租金', '本月厂房租金', 38000, None, None, '基本户'), (25, '办公室房租、水电', '办公室', 2600, None, None, '基本户'), (9, '废酸、废水处理', '废酸外运处理', m2(R.uniform(14000, 19000)), None, HB, None), (15, '设备修理、配件', '行车、泵维修', m2(R.uniform(5000, 13000)), R.choice([L1, L1, L2]), WX, None), (18, '业务招待费', '客户招待', m2(R.uniform(900, 2800)), None, None, '微信'), (21, '差旅、交通费', '油费、过路费', m2(R.uniform(1200, 2600)), None, None, '微信'), (8, '叉车、行车费用', '叉车加油、保养', m2(R.uniform(2200, 3600)), None, None, '基本户'), (22, '送货运费', '代客户送货', m2(R.uniform(1500, 4200)), None, None, '基本户'), (12, '办公费', '电话、打印', m2(R.uniform(400, 900)), None, None, '现金')]
        for ln in (L1, L2):
            Z = [z for z in T[RB] if (z['日期'].year, z['日期'].month) == (y, m) and z['对象'] == ln]; F += [(e.day, '天然气费', f'{m}月用气', m2(sum(z['用气'] for z in Z) * 3.52), ln, RQ, None), (e.day, '生产电费', f'{m}月用电', m2(sum(z['用电'] for z in Z) * .83), ln, GD_, None)]
        for q, c, z, v, ob, u, a in sorted(F, key=lambda z: z[0]):
            if A(q) <= last and v and (q < e.day or e <= last):
                add(FY, 日期=A(q), 类别=c, 摘要=z, 金额=v, 对象=ob, 单位=u, 账户=a)
        Mny = []; py, pm_ = (y, m - 1) if m > 1 else (y - 1, 12)
        if i == 0:
            Mny += [(12, dict(账户='基本户', 类别='收客户的钱', 收入=186000, 单位=KH[0], 摘要='收以前的货款')), (15, dict(账户='承兑汇票', 类别='收客户的钱', 收入=120000, 单位=KH[2], 摘要='收银行承兑')), (10, dict(账户='基本户', 类别='付供应商货款、欠款', 支出=260000, 单位=XY, 摘要='付以前的锌款')), (16, dict(账户='基本户', 类别='发放工资', 支出=61200, 摘要='发上个月工资'))]
        else:
            for n_, u in enumerate(KH):
                v = bill.get((u, py, pm_), 0); r = [.97, 1, .9, 1, .95, .6 if i % 4 == 2 else 1, .92, .98][n_]
                if v:
                    a, v = ('承兑汇票', round(v * r, -4)) if u == KH[2] and i % 2 else ('基本户', m2(v * r)); Mny.append((8 + 2 * n_, dict(账户=a, 类别='收客户的钱', 收入=v, 单位=u, 摘要=f'收{pm_}月加工费')))
            B_ = lambda u: sum(m2(z['数量'] * z['单价']) for z in T[JH] if z.get('单位') == u and z.get('日期') and (z['日期'].year, z['日期'].month) == (py, pm_)); E_ = lambda u: sum(z['金额'] for z in T[FY] if z.get('单位') == u and (z['日期'].year, z['日期'].month) == (py, pm_))
            Mny += [(q, dict(账户=a, 类别='付供应商货款、欠款', 支出=m2(v), 单位=u, 摘要=f'付{pm_}月{t}')) for q, a, u, t, v in ((9, '基本户', XY, '锌款', B_(XY) * .98), (11, '一般户', HG, '盐酸、助镀剂', B_(HG)), (13, '一般户', FLS, '辅料', B_(FLS)), (10, '基本户', RQ, '气费', E_(RQ)), (10, '基本户', GD_, '电费', E_(GD_)), (20, '基本户', HB, '处理费', E_(HB)), (24, '一般户', WX, '维修费', E_(WX)), (14, '基本户', GC, '钢材款', B_(GC))) if v]
            W = [z for z in T[GZ] if z['月份'] == py * 100 + pm_]; Mny.append((15, dict(账户='基本户', 类别='发放工资', 支出=0, 摘要=f'发{pm_}月工资', _ym=py * 100 + pm_))); rev = sum(v for (u, a, b), v in bill.items() if (a, b) == (py, pm_)); Mny.append((14, dict(账户='基本户', 类别='缴增值税、附加税', 支出=m2(rev * .034), 摘要=f'缴{pm_}月增值税、附加')))
            if m % 3 == 1:
                Mny.append((19, dict(账户='基本户', 类别='缴所得税', 支出=m2(R.uniform(9000, 16000)), 摘要='预缴上季度所得税')))
        Mny += [(2, dict(账户='基本户', 类别='内部转账', 支出=32000, 对方='一般户', 摘要='转到一般户')), (17, dict(账户='基本户', 类别='内部转账', 支出=4600, 对方='微信', 摘要='微信备用')), (20, dict(账户='基本户', 类别='借款利息', 支出=1875, 摘要='短期借款利息')), (28, dict(账户='基本户', 类别='银行手续费', 支出=m2(R.uniform(60, 180)), 摘要='手续费'))]
        if i % 3 == 0:
            Mny.append((3, dict(账户='基本户', 类别='内部转账', 支出=2500, 对方='现金', 摘要='提现金备用')))
        if i % 3 == 2:
            Mny += [(23, dict(账户='承兑汇票', 类别='内部转账', 支出=200000, 对方='基本户', 摘要='承兑贴现')), (23, dict(账户='基本户', 类别='借款利息', 支出=2380, 摘要='承兑贴现利息'))]
        if (y, m) == (2026, 2):
            Mny.append((6, dict(账户='基本户', 类别='分红', 支出=150000, 摘要='股东分红')))
        if (y, m) == (2026, 9):
            Mny.append((21, dict(账户='基本户', 类别='分红', 支出=800000, 摘要='股东分红')))
        if (y, m) == (2026, 4):
            Mny.append((22, dict(账户='基本户', 类别='买设备付款', 支出=86000, 单位=QZ, 摘要='酸雾塔设备款')))
        if (y, m) == (2026, 6):
            Mny.append((26, dict(账户='基本户', 类别='卖设备收款', 收入=9000, 摘要='卖旧叉车')))
        T[ZJ] += [{'日期': A(q), **z} for q, z in sorted(Mny, key=lambda z: z[0]) if A(q) <= last and D(y, m, min(q, e.day)) <= last]
        if e <= last:
            for w in d['基础']['员工']:
                add(GZ, 月份=y * 100 + m, 姓名=w['员工'], 补贴=200 if '班长' in w['岗位'] else None, 计件=1500 if w['岗位'] == '业务' else None, 扣款=120 if w['员工'] == '示例员工丁' and m == 5 else None, 个税=46.5 if w['底薪'] > 10000 else None)
    for z in T[ZJ]:                                                # 发工资＝那个月应发－个人社保－个税（个人和公司的社保一起缴）
        ym = z.pop('_ym', None)
        if ym:
            v = 0
            for g in T[GZ]:
                if g['月份'] == ym:
                    w = next(q for q in d['基础']['员工'] if q['员工'] == g['姓名']); v += m2(w['底薪'] + g.get('补贴', 0) + g.get('计件', 0) - g.get('扣款', 0) + (w['吨提'] or 0) * prod(ym // 100, ym % 100, w['员对象'])) - w['员个社'] - g.get('个税', 0)
            z['支出'] = m2(v)
    so = sum(w['员个社'] + w['员公社'] for w in d['基础']['员工']); T[ZJ] += [dict(日期=D(y, m, 25), 账户='基本户', 类别='缴社保公积金', 支出=so, 摘要=f'缴{m}月社保') for y, m in months if D(y, m, 25) <= last]; T[ZJ].sort(key=lambda z: z['日期'])
    G = lambda *x: add(GD, **dict(zip(('名称', '类别', '数量', '对象', '日期', '原值', '供应商', '残值', '月数', '已提', '用途', '处置'), x))); a, b = list(ASSET)
    G('热镀锌锅（7 米）', a, 1, L1, D(2022, 6, 10), 680000, None, .05, 120, 209983.33, '生产', None); G('双梁行车', a, 2, L1, D(2022, 6, 10), 640000, None, .05, 120, 197600, '生产', None); G('酸洗槽、水洗槽', a, 1, L1, D(2022, 6, 20), 210000, None, .05, 96, 81047.5, '生产', None); G('离心镀锌线', a, 1, L2, D(2023, 9, 5), 365000, None, .05, 120, 72239.5, '生产', None); G('环保除尘设备', a, 1, None, D(2022, 7, 1), 450000, None, .05, 120, 138937.5, '生产', None)
    G('旧叉车', a, 1, None, D(2020, 3, 1), 78000, None, .05, 72, 68940, '生产', D(2026, 6, 26)); G('厂房地面、钢棚', b, 1, None, D(2022, 5, 1), 360000, None, None, 120, 126000, '生产', None); G('办公电脑、磅秤', a, 6, None, D(2023, 1, 10), 42000, None, .05, 60, 21945, '管理', None); G('酸雾处理塔', a, 1, L1, D(2026, 3, 28), 86000, QZ, .05, 96, None, '生产', None)
    add(FL, 日期=D(2026, 12, 30), 摘要='旧账收不回来，做坏账', 借方='营业外支出', 贷方='应收账款', 金额=1860, 单位=KH[5])
    d['科目期初'] = {'其他应收款': 20000, '短期借款': 500000, '应付职工薪酬': 61200, '应交税费': 8600, '实收资本': 1800000}; d['往来期初'] = [(KH[0], {'应收': 186000}), (KH[1], {'应收': 94500, '没开票': 21000}), (KH[2], {'应收': 152300}), (KH[4], {'应收': 66800}), (KH[6], {'应收': -20000}), (XY, {'应付': 312000, '没收票': 45000}), (HB, {'应付': 15600})]
    # 发票：客户按月开、供应商按月收
    n = 1
    for y, m in months:
        e = eom(y, m)
        if e > last:
            continue
        T[XP] += invoices(R, XP, d['公司'], [(e, u, m2(bill[u, y, m] * (1 if u != KH[5] else .7))) for u in KH if bill.get((u, y, m))], n * 1000); P = [(e, u, m2(sum(z['数量'] * z['单价'] for z in T[JH] if z.get('单位') == u and z.get('日期') and (z['日期'].year, z['日期'].month) == (y, m)))) for u in (XY, HG, FLS)] + [(e, u, m2(sum(z['金额'] for z in T[FY] if z.get('单位') == u and (z['日期'].year, z['日期'].month) == (y, m)))) for u in (RQ, GD_, HB)]; T[JP] += invoices(R, JP, d['公司'], [z for z in P if z[2] and not (z[1] == HB and m % 3 == 0)], n * 1000); n += 1
    T[CH].sort(key=lambda z: z['日期']); return d


def rough(d, R, start, last, n, bad):
    """自己三张表的随机资料"""
    T = d['表']; oops = lambda: R.random() < bad; day = lambda: start - DAY1 * R.randint(1, 9) if oops() else start + DAY1 * R.randint(0, (last - start).days); u = lambda: '没登记的客户' if oops() else None if oops() else R.choice(KH); g = lambda: '没登记的工件' if oops() else None if oops() else R.choice(list(RATE_)); w = lambda: t3(R.uniform(1, 28)); put = lambda sh, x: T[sh].append({a: b for a, b in x.items() if b is not None}); ob = lambda p=.8: '没有的线' if oops() else R.choice([L1, L2]) if R.random() < p else None
    for _ in range(n[LL]):
        t = R.choice([None] * 12 + ['来料', '期初在厂', '原样退回']); put(LL, dict(日期=None if t == '期初在厂' and R.random() < .5 or oops() else day(), 单位=u(), 类型=t, 工件=g(), 件数=R.randint(1, 400), 黑重=None if oops() else w(), 单号=str(R.randint(1, 9999))))
    for _ in range(n[CH]):
        t = R.choice([None] * 10 + list(LX)); b = w(); f = R.choice([None] * 5 + list(FS)); own = t in (None, '加工费', '包工包料'); put(CH, dict(日期=day(), 单位=u(), 类型=t, 工件=g() if own else None, 件数=R.randint(1, 300) if own else None, 黑重=b if own and not oops() else None, 白重=t3(b * R.uniform(.98, 1.14)) if not oops() else None, 方式=f, 改价=None if t in (None, '加工费') and R.random() < .8 else R.choice([0, m2(R.uniform(800, 9000))]), 加收=R.choice([None, None, None, 300, -50.5]), 账户=R.choice([None, None, None, '基本户', '现金', '没有的账户' if oops() else '微信']), 对象=ob()))
    for _ in range(n[RB]):
        q = w(); put(RB, dict(日期=day(), 对象=ob(.95), 班次=R.choice(['白班', '夜班', None]), 产量=None if oops() else q, 返镀=t3(q / 9) if R.random() < .2 else None, 用气=round(q * 27), 用电=round(q * 40), 锌灰=round(q * 6), 锌渣=round(q * 5) if R.random() < .9 else None))
    d['基础']['价格'] += [(None if oops() else R.choice(KH), R.choice([None, *RATE_]), R.choice(list(FS)[:3]), start + DAY1 * R.randint(-30, (last - start).days), m2(R.uniform(900, 3000))) for _ in range(40)] + [('没登记的', None, '按件', start, 5), (None, '钢结构', None, start, 5)]


def make(kind='nice', seed=0):
    R = random.Random({'nice': 21, 'hard': 31, 'few': 41, 'none': 51, 'big': 61}[kind] + 1000 * seed); start = D(2025, 11, 1) if kind == 'nice' else D(2026, 11, 1); d = blank(start, '示例热镀锌有限公司（假资料）'); last = {'nice': D(2026, 12, 31), 'hard': D(2028, 2, 25), 'few': D(2026, 11, 20), 'none': start, 'big': D(2028, 9, 30)}[kind]
    if kind == 'none':
        return d
    base(d)
    if kind == 'nice':
        return nice(d, R, start, last)
    d['科目期初'] = {'其他应收款': 3000, '实收资本': 500000, '应付职工薪酬': 21000}; d['往来期初'] = [(KH[0], {'应收': 8600, '没开票': 900}), (KH[1], {'应收': -3000}), (XY, {'应付': 44000, '没收票': 1200})]
    n = {LL: 90, CH: 150, RB: 60, FY: 60, ZJ: 110, JH: 110, GZ: 90, GD: 14, FL: 16, XP: 60, JP: 50} if kind == 'hard' else {k: 3 for k in LEDGERS} if kind == 'few' else {k: CAP[k] - 20 for k in LEDGERS}; b = .03 if kind != 'few' else 0; hard(R, d, last, n, bad=b); rough(d, R, start, last, n, b); T = d['表']; [T[s].sort(key=lambda z: (z.get('日期') or start)) for s in (LL, CH, RB)]
    return d


dat = make('nice'); LAID_DEMO = laid_of(dat, 25)
fill = lambda wb: write(wb, dat)
def pick(wb):
    """示范版打开时先选好的"""
    if '对账单' in wb.sheetnames:
        wb['对账单']['B3'].value = KH[1]; wb['经营分析']['B3'].value = None; wb['工件分析']['B3'].value = '本年累计'; wb['客户分析']['B3'].value = '本年累计'
