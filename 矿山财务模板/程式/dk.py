"""假资料：dat 的写法、写进活页簿、标准几张表的随机「难」资料。
dat = dict(启用=日期, 公司=名称, 参数={键: 值}, 基础={块: [{键: 值}, …]}（没写的块用版面预填的）, 科目期初={期初数据的名称: 金额}, 往来期初=[(单位, {'应收': …, '应付': …, '没开票': …})], 表={录入表: [{键: 值}, …]})"""
import random, datetime as dt, calendar
from lay import *
from kit_e import ocols
D = dt.date; DAY1 = dt.timedelta(1)
m2 = lambda x: round(x + 1e-9, 2)
eom = lambda y, m: D(y, m, calendar.monthrange(y, m)[1])


def blank(start, name='示例公司（假资料）'):
    return dict(启用=start, 公司=name, 参数={}, 基础={}, 科目期初={}, 往来期初=[], 表={s: [] for s in LEDGERS})


def write(wb, dat):
    """写进活页簿：只有录入本的表才写（报表本没有这些表就跳过）"""
    if JC not in wb.sheetnames:
        return
    ws = wb[JC]; put = lambda sh, a, v: setattr(wb[sh][a], 'value', dt.datetime(v.year, v.month, v.day) if isinstance(v, D) and not isinstance(v, dt.datetime) else v)
    for k, v in [('公司', dat['公司']), ('启用', dat['启用'])] + list(dat.get('参数', {}).items()):
        put(JC, f'B{P_[k][0]}', v)
    for s in SECTIONS:
        if s['id'] not in dat.get('基础', {}):
            continue
        ks = [x[0] for x in s['cols'] if x[3] == 'i']; rows = [x if isinstance(x, dict) else dict(zip(ks, x)) for x in dat['基础'][s['id']]]; assert len(rows) <= s['n'], (s['id'], '超过行数')
        for i in range(max(len(rows), len(s.get('data', ())))):
            x = rows[i] if i < len(rows) else {}; assert not set(x) - set(ks), (s['id'], '没有这一栏', set(x) - set(ks))
            for k in ks:
                put(JC, f'{B[k]}{T0 + i}', x.get(k))
    for n, v in dat.get('科目期初', {}).items():
        put(QC, f'B{QR[n]}', v)
    X = ocols()
    for i, (u, x) in enumerate(dat.get('往来期初', [])):
        put(QC, f'{X["往单位"]}{T0 + i}', u); [put(QC, f'{X[k]}{T0 + i}', v) for k, v in x.items()]
    for sh in LEDGERS:
        ok = {x[0] for x in LED[sh] if x[3] == 'i'}
        if sh in (XP, JP):                                          # 版面第一行预先写了表头
            [put(sh, f'{C[sh][f"p{j}"]}{T0}', None) for j in range(1, 9)] if dat['表'][sh] else None
        for i, x in enumerate(dat['表'][sh]):
            assert not set(x) - ok, (sh, '没有这一栏', set(x) - ok)
            for k, v in x.items():
                v is None or put(sh, f'{C[sh][k]}{T0 + i}', v)


def laid_of(dat, spare=0):
    """铺几行公式：资料的行数再加一点；spare＝0 就照版面的预留行数"""
    return {s: max(0 if spare else LAID[s], len(dat['表'][s]) + (spare or 20)) for s in LEDGERS}


def base_rows(dat, sec):
    from km import rows_of
    return rows_of(dat, sec)


HD_BASE = ['发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '金额', '税额', '价税合计', '发票来源', '发票票种', '发票状态', '是否正数发票', '备注']
HD_LINE = HD_BASE[:8] + ['税收分类编码', '货物或应税劳务名称', '规格型号', '单位', '数量', '单价', '金额', '税率', '税额', '价税合计', '发票状态']


def fp_batch(heads, rows):
    """一批发票：表头＋每张。rows：[{表头: 值}]"""
    return [{f'p{i}': h for i, h in enumerate(heads, 1)}] + [{f'p{i}': x[h] for i, h in enumerate(heads, 1) if x.get(h) is not None} for x in rows]


def invoices(R, sh, me, picks, n0, rate=.13, detail=False):
    """picks：[(日期, 单位, 含税金额)] → 一批标准导出格式"""
    out = []
    for i, (d, u, tot) in enumerate(picks):
        net = m2(tot / (1 + rate)); x = {'数电发票号码': f'{26 if sh == XP else 25}{n0 + i:018d}', '开票日期': f'{d:%Y-%m-%d} 10:{i % 60:02d}:00', '金额': net, '税额': m2(tot - net), '价税合计': tot, '发票状态': '正常', '发票来源': '电子发票服务平台', '发票票种': '数电发票（普通发票）', '是否正数发票': '是' if tot > 0 else '否'}
        x['购买方名称'], x['销方名称'] = (u, me) if sh == XP else (me, u)
        if detail:
            x.update({'货物或应税劳务名称': '*示例*货物', '税率': f'{rate:.0%}', '数量': 1, '单价': net})
        out.append(x)
    return fp_batch(HD_LINE if detail else HD_BASE, out)


def hard(R, dat, last, n, bad=.04):
    """标准几张表的随机资料（故意有错：没登记的名称、早于启用、没填、库存不够、日期乱序……）。n＝{录入表: 几行}；行业自己的表自己写"""
    T, start = dat['表'], dat['启用']; g = lambda s, k: [x[k] for x in base_rows(dat, s) if x.get(k)] if any(s == q['id'] for q in SECTIONS) else []; accs, units, obs, items, whs, staff, cats = g('账户', '账户'), g('单位', '单位'), g('对象', '对象'), g('货品', '货品'), g('仓库', '仓库'), g('员工', '员工'), base_rows(dat, '类别')
    code = dict(KM); fc = {x['账户']: x['账币'] for x in base_rows(dat, '账户') if x.get('账币')}; rmb = accs; PR = {'美元': 12200, '人民币': 1800, '欧元': 12900}; hr = lambda a: round(PR.get(a, 1500) * R.uniform(.95, 1.05), 4); oops = lambda: R.random() < bad; ds = lambda: start - dt.timedelta(R.randint(1, 40)) if oops() else start + dt.timedelta(R.randint(0, (last - start).days)); mny = lambda a=50, b=9000: m2(R.uniform(a, b)); some = lambda L, p=.5, x='没登记的名称': (x if oops() else R.choice(L)) if L and R.random() < p else None; O = lambda p=.5: {'对象': some(obs, p)} if obs else {}
    clean = lambda x: {k: v for k, v in x.items() if v is not None}; exp = [x['类别'] for x in cats if 31 <= code.get(x['归到'], 0) < 99 and code[x['归到']] not in INC and code[x['归到']] != 50]; anyc = [x for x in cats if x['归到'] != '内部转账']; inner = [x['类别'] for x in cats if x['归到'] == '内部转账']; near = lambda L: sorted(L, key=lambda x: (x.get('日期') or start) + dt.timedelta(R.randint(-6, 6)) if R.random() < .98 else start)
    need = {x['k'] for x in SIDES.values()}; out = {FY: [], ZJ: [], JH: [], GZ: [], GD: [], FL: []}
    for _ in range(n.get(FY, 0)):
        a = some(rmb, .6); out[FY].append(clean(dict(日期=None if oops() and oops() else ds(), 类别=R.choice(anyc)['类别'] if oops() else some(exp, .98), 摘要=R.choice(['房租', '修理', '水电', None]), 金额=-mny(1, 300) if oops() else mny(), 单位=some(units, .95 if not a else .3), 账户=a, **O())))
    for _ in range(n.get(ZJ, 0)):
        x = R.choice(anyc) if R.random() < .85 else None; a = None if oops() and oops() else some(accs, 1); k = code.get(x['归到'], 0) if x else 0; r = dict(日期=ds(), 账户=a, 摘要=R.choice(['一笔', '尾款', None])); io = '收入' if R.random() < .5 else '支出'
        if x:
            r.update({'类别': x['类别'], io: -mny(1, 99) if oops() else mny(), '单位': some(units, .96 if k in need else .2), **O(.3)})
            if k in need and R.random() < .15 or k == WG and R.random() < .1:
                r['抵原'] = mny()
            if k == WG and R.random() < .5:
                r['薪币'] = R.choice(['美元', '人民币', '苏姆', '没登记的币'] if R.random() < .3 else ['美元', '人民币'])
        elif R.random() < .15:
            r.update({io: mny()})
        else:
            b = R.choice(accs) if not oops() else None; r.update({'类别': inner[0], io if oops() else '支出': mny(), '对方': b, '转入': mny(1, 90000) if R.random() < .4 else None})
        if a in fc and R.random() < .15:
            r['汇率'] = hr(fc[a])
        out[ZJ].append(clean(r))
    if STOCK:
        for it in items:
            if '期初库存' in JTS and R.random() < .5:
                q = R.randint(5, 200); out[JH].append(clean(dict(类型='期初库存', 货品=it, 数量=q, 实额=m2(q * R.uniform(5, 60)), 仓库=R.choice(whs) if whs else None)))
        ops = [t for t in JTS if t not in ('期初库存', '加工领料', '加工入库')]; W = [dict(采购入库=5, 领用=5, 直接用掉=2, 调拨=2).get(t, 1) for t in ops]
        for _ in range(max(0, n.get(JH, 0) - len(out[JH]))):
            t = R.choices(ops, W)[0]; k = JTN[t]; r = dict(日期=ds(), 类型=t, 货品=some(items, 1), 仓库=some(whs, 1) if k != 10 else None, 数量=R.randint(1, 60) if k != 5 else R.choice([-3, -1, 2, 5]))
            if k in (2, 3, 10):
                r.update(单位=some(units, 1), 单价=m2(R.uniform(4, 70))); EXTRA and R.random() < .3 and r.update(附加=mny(5, 200), 附单位=some(units, .6))
            if k == 6:
                r['调到'] = R.choice(whs); EXTRA and R.random() < .4 and r.update(附加=mny(5, 90), 附单位=some(units, 1))
            if k == 7:
                r.update(数量=None, 实额=m2(R.uniform(-80, 120)))
            out[JH].append(clean({**r, **(O(.5) if k in (4, 10, 5) else {})}))
        if WIPS:
            for j in range(max(1, n.get(JH, 0) // 40)):
                d = start + dt.timedelta(R.randint(0, max(1, (last - start).days - 25))); no = f'JG{j + 1:03d}'; wh = {'仓库': R.choice(whs)} if whs else {}; plan = R.randint(20, 90)
                for _ in range(R.randint(1, 2)):
                    out[JH].append(dict(日期=d, 类型='加工领料', 单号=no, 货品=R.choice(items), 数量=R.randint(3, 30), **wh))
                for q in range(R.randint(1, 3)):
                    out[JH].append(clean(dict(日期=d + dt.timedelta(R.randint(1, 24)), 类型='加工入库', 单号=no, 货品=R.choice(items), 数量=max(1, plan // R.randint(1, 3)), 单位=R.choice(units), 附加=mny(50, 900) if EXTRA else None, 整单=plan if R.random() < .5 else None, **wh)))
    for k in (FY, ZJ, JH):
        if k in T:
            T[k] += near(out[k])[:n.get(k, 0)]
    y, m = start.year, start.month
    while D(y, m, 1) <= last:
        for p in staff:
            if len(T[GZ]) < n.get(GZ, 0) and R.random() < .95:
                T[GZ].append(clean(dict(月份=y * 100 + m if not oops() else y, 姓名=p if not oops() else '没登记的人', 改底=mny(1000, 5000) if R.random() < .1 else None, 计件=mny(100, 900) if R.random() < .4 else None, 补贴=100 if R.random() < .3 else None, 扣款=mny(10, 90) if R.random() < .1 else None, 个税=mny(1, 60) if R.random() < .3 else None, 个社=0 if R.random() < .05 else None, 公社=300 if R.random() < .05 else None, **({'对象': some(obs, .1)} if '对象' in C[GZ] else {}))))
        y, m = y + m // 12, m % 12 + 1
    for i in range(n.get(GD, 0)):
        old = R.random() < .5; d = start - dt.timedelta(R.randint(40, 900)) if old else ds(); v = mny(2000, 90000); d1 = max(d, start) + dt.timedelta(R.randint(20, 300))
        T[GD].append(clean(dict(名称=f'设备{i + 1}', 类别=R.choice(list(ASSET)), 数量=1, 日期=d, 原值=v, 供应商=None if d < start else some(units, .95), 残值=R.choice([.05, None, .1]), 月数=R.choice([36, 60, 7, None]), 已提=m2(v * R.uniform(0, .5)) if d < start else None, 用途=R.choice(list(YT_GD) + [None]), 处置=d1 if R.random() < .2 else None, **({'对象': some(obs, .5)} if '对象' in C[GD] else {}))))
    kms = [k for k, c in KM if c != XFER]
    for _ in range(n.get(FL, 0)):
        a, b = R.sample(kms, 2); T[FL].append(clean(dict(日期=ds(), 摘要='调整', 借方=a if not oops() else None, 贷方=b, 金额=mny(1, 900), 单位=some(units, .9), 原币=mny(1, 50) if R.random() < .1 else None, **O(.3))))
    if INV:
        for sh in (XP, JP):
            k = 10 ** 6; left = n.get(sh, 0)
            while left > 4:
                q = min(left - 1, R.randint(3, 25)); P = [(start + dt.timedelta(R.randint(0, (last - start).days)), R.choice(units) if R.random() > .06 else '没登记的单位', mny(50, 30000) * R.choice([1, 1, 1, 1, -1])) for _ in range(q)]; det = R.random() < .3; L = invoices(R, sh, dat['公司'], P, k, detail=det); hd = HD_LINE if det else HD_BASE; at = {h: f'p{hd.index(h) + 1}' for h in hd}
                for x in L[1:]:
                    z = R.random()
                    if z < .05: x[at['发票状态']] = '已作废'
                    elif z < .1: x[at['开票日期']] = x[at['开票日期']][:10].replace('-', '/')
                    elif z < .14: x[at['金额']] = f"{x[at['金额']]:,.2f}"
                    elif z < .17: x.pop(at['数电发票号码'])
                if len(T[sh]) > 8 and R.random() < .4:              # 重复贴前面的
                    old = [x for x in T[sh][-6:] if x.get('p1') != hd[0] and x.get('p1') != '发票代码']; L += old if not det else []
                T[sh] += L; k += R.randint(q - 1, q + 5); left -= len(L)
            T[sh] = T[sh][:n.get(sh, 0)] if len(T[sh]) > n.get(sh, 0) else T[sh]
    return dat


def cut(dat):
    """超过上限的行砍掉"""
    for s in LEDGERS:
        dat['表'][s] = dat['表'][s][:CAP[s] - 5]
    return dat
