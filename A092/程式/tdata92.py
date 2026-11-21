"""A092 假资料：几家公司、44 个账户、一整年的流水（跨很多块、有乱序的、开帐以前的、各种填错的），给 test92 / perf92 用。

make(n, seed) -> dict(cos, accs, cats, custs, supps, projs, rows)
fill(wb, D)  把假资料写进 rev92.apply 以后的资金日报表（基础资料、数据录入）"""
import datetime as dt
import random

from layout92 import *

COS = ['甲公司', '乙公司', '丙公司', '丁公司']
CATS = [('销售回款', '收入'), ('其他业务收入', '收入'), ('投资款', '收入'), ('借款', '收入'), ('利息收入', '收入'),
        ('退款收回', '收入'), ('政府补助', '收入'), ('票据贴现', '收入'), ('供应商', '支出'), ('办公费', '支出'),
        ('水费', '支出'), ('电费', '支出'), ('伙食费', '支出'), ('工资', '支出'), ('租赁费', '支出'), ('差旅费', '支出'),
        ('业务招待费', '支出'), ('车辆费用', '支出'), ('银行手续费', '支出'), ('税费', '支出'), ('还款', '支出'),
        ('资产购买', '支出'), ('利息支出', '支出'), ('内部转账', '内部转账'), ('备用金调拨', '内部转账')]
PROJS = ['主营业务', '其他业务', '行政', '融资', '内部调拨']


BANKS = ('工行', '农行', '中行', '建行', '招行', '民生', '兴业', '浦发')
# 示范（clean）用的收支类别权重和金额范围：收入比支出多一点，余额才不会一直往下掉
INC_W = (('销售回款', 70, 3000, 40000), ('其他业务收入', 8, 500, 8000), ('利息收入', 4, 1, 300), ('退款收回', 5, 100, 3000),
         ('政府补助', 3, 2000, 20000), ('票据贴现', 6, 5000, 30000), ('投资款', 2, 50000, 200000), ('借款', 2, 50000, 200000))
EXP_W = (('供应商', 30, 2000, 30000), ('办公费', 8, 50, 3000), ('水费', 4, 100, 2000), ('电费', 5, 300, 5000),
         ('伙食费', 6, 200, 3000), ('工资', 10, 3000, 15000), ('租赁费', 4, 2000, 10000), ('差旅费', 7, 100, 5000),
         ('业务招待费', 6, 100, 4000), ('车辆费用', 6, 100, 3000), ('银行手续费', 5, 1, 50), ('税费', 4, 500, 20000),
         ('还款', 2, 10000, 50000), ('资产购买', 2, 2000, 30000), ('利息支出', 1, 100, 2000))


# 示范里每一笔收入都有付款单位、每一笔支出都有收款单位（收支报表才不会落到「未列示」）
INC_PAYER = {'利息收入': '开户银行', '政府补助': '政府部门', '票据贴现': '贴现银行', '投资款': '股东', '借款': '贷款银行'}
EXP_PAYEE = {'工资': '员工工资', '水费': '自来水公司', '电费': '供电公司', '税费': '税务局', '银行手续费': '开户银行',
             '还款': '贷款银行', '利息支出': '贷款银行', '差旅费': '员工报销', '业务招待费': '员工报销', '伙食费': '员工报销'}


def _pick(rnd, table):
    t = rnd.uniform(0, sum(w for _, w, _, _ in table))
    for c, w, lo, hi in table:
        t -= w
        if t <= 0:
            return c, round(rnd.uniform(lo, hi), 2)
    c, _, lo, hi = table[-1]
    return c, round(rnd.uniform(lo, hi), 2)


def make_clean(n=17000, seed=7, year=2026):
    """示范用：账户类型跟名称对得上、客户供应商放得进收支报表（41、40 行）、每个账户的余额（按行的先后）都不是负数。"""
    rnd = random.Random(seed)
    kinds = BANKS + ('微信', '现金', '支付宝')
    accs = []
    for i in range(44):
        co = COS[i % 3] if i < 42 else '丁公司'
        k = kinds[i % len(kinds)]
        typ = '银行' if k in BANKS else ('第三方' if k == '支付宝' else k)
        op = round(rnd.uniform(50000, 400000), 2) if typ == '银行' else round(rnd.uniform(2000, 30000), 2)
        if i % 9 == 4:
            op = 0                                                              # 年中才开的户：期初 0
        accs.append((f'{co[0]}-{k}{1000 + i}', co, typ, op, dt.datetime(year, 1, 1) if i % 5 == 0 else None))
    custs = [f'客户{i}' for i in range(1, 31)] + sorted(set(INC_PAYER.values()))
    supps = [f'供应商{i}' for i in range(1, 31)] + sorted(set(EXP_PAYEE.values()))
    assert len(custs) <= 41 and len(supps) <= 40                # 收支报表收入区 41 行、供应商区 40 行
    names = [a[0] for a in accs]
    rows = []
    d0 = dt.date(year, 1, 1)
    for i in range(n):
        d = d0 + dt.timedelta(days=int(i * 365 / n))
        a = rnd.randrange(44) if rnd.random() < .7 else rnd.randrange(6)
        row = dict(d=dt.datetime(d.year, d.month, d.day), acc=names[a], memo=f'摘要{i}', inc=None, out=None,
                   cust=None, supp=None, opp=None, proj=rnd.choice(PROJS[:4]))
        if rnd.random() < .30:
            row['cat'], row['inc'] = _pick(rnd, INC_W)
            row['cust'] = INC_PAYER.get(row['cat']) or rnd.choice(custs[:30])
        else:
            row['cat'], row['out'] = _pick(rnd, EXP_W)
            row['supp'] = EXP_PAYEE.get(row['cat']) or rnd.choice(supps[:30])
        rows.append(row)
        if rnd.random() < .06:                   # 内部转账两头（有时是跨公司）
            b = rnd.randrange(44)
            if b != a:
                amt2 = float(rnd.randrange(1, 50) * 1000)
                cat = '内部转账' if rnd.random() < .8 else '备用金调拨'
                rows.append(dict(d=row['d'], acc=names[a], cat=cat, memo='转出', inc=None, out=amt2, cust=None,
                                 supp=None, opp=names[b], proj='内部调拨'))
                rows.append(dict(d=row['d'], acc=names[b], cat=cat, memo='转入', inc=amt2, out=None, cust=None,
                                 supp=None, opp=names[a], proj='内部调拨'))
    for j, (back, at) in enumerate(((40, len(rows) // 2), (200, len(rows) - 1), (300, len(rows) // 3))):
        while rows[at - 1]['memo'] == '转出':                                        # 别插在内部转账的两头中间
            at += 1
        d = max(rows[at]['d'] - dt.timedelta(days=back), dt.datetime(year, 1, 1))     # 补录的（日期比前面的早）
        rows.insert(at, dict(d=d, acc=names[j], cat='办公费', memo=f'补录{j}', inc=None, out=round(123.45 * (j + 1), 2),
                             cust=None, supp='供应商3', opp=None, proj='行政'))
    # 按行的先后（数据录入的「账户余额」就是这样接着算的）走一遍：支出会让余额变负的，改成收入；内部转账转出不够的，金额减到够
    bal = {nm: op for nm, _, _, op, _ in accs}
    out = []
    i = 0
    while i < len(rows):
        x = rows[i]
        if x['cat'] in ('内部转账', '备用金调拨'):
            y = rows[i + 1]
            assert y['acc'] == x['opp'] and y['inc'] == x['out']
            amt = x['out']
            if bal[x['acc']] - amt < 0:
                amt = float(int(bal[x['acc']] * .5 / 100) * 100)
            if amt >= 100:
                x['out'] = y['inc'] = amt
                bal[x['acc']] -= amt
                bal[y['acc']] += amt
                out += [x, y]
            i += 2
            continue
        if x['out'] and bal[x['acc']] - x['out'] < 0:
            x['cat'], x['inc'] = _pick(rnd, INC_W[:1])
            x['out'], x['supp'], x['cust'] = None, None, rnd.choice(custs[:30])
        bal[x['acc']] += (x['inc'] or 0) - (x['out'] or 0)
        out.append(x)
        i += 1
    assert min(bal.values()) >= 0
    out.insert(25, None)                        # 中间空一行
    out.insert(400, None)
    bills = make_bills(rnd, year, True)
    return dict(cos=COS, accs=accs, cats=CATS, custs=custs, supps=supps, projs=PROJS, rows=out, year=year,
                bill_cos=BILL_COS, bills=bills)


def make(n=2400, seed=7, year=2026, clean=False):
    """clean：不放故意填错的（核对表的勾稽要全过），用 make_clean 的示范资料"""
    if clean:
        return make_clean(n, seed, year)
    rnd = random.Random(seed)
    accs = []                                    # (名称, 公司, 类型, 期初, 启用)
    kinds = ['工行', '农行', '中行', '建行', '招行', '民生', '兴业', '浦发', '微信', '现金', '支付宝']
    for i in range(44):
        co = COS[i % 3] if i < 42 else ('丁公司' if i == 42 else (None if not clean else '丁公司'))   # 第 44 个没选公司
        name = f'{co[0] if co else "无"}-{kinds[i % len(kinds)]}{1000 + i}'
        start = None if i % 5 else dt.datetime(year, 1, 1)
        if i == 7 and not clean:
            start = dt.datetime(year, 3, 1)                                    # 3 月才启用，前面有流水（核对要提示）
        accs.append((name, co, '银行' if i % 4 else '现金', round(rnd.uniform(0, 200000), 2) if i % 6 else 0, start))
    custs = [f'客户{i}' for i in range(1, 51)]                                # 超过 41 个：收支报表要落到「未列示」
    supps = [f'供应商{i}' for i in range(1, 51)]
    names = [a[0] for a in accs]
    rows = []
    d0 = dt.date(year, 1, 1)
    days = 365
    for i in range(n):
        d = d0 + dt.timedelta(days=int(i * days / n))
        a = rnd.randrange(44) if rnd.random() < .7 else rnd.randrange(6)           # 前几个账户用得多
        c, p = rnd.choice(CATS[:23])
        amt = round(rnd.uniform(1, 9000), 2)
        row = dict(d=dt.datetime(d.year, d.month, d.day), acc=names[a], cat=c, memo=f'摘要{i}', inc=None, out=None,
                   cust=None, supp=None, opp=None, proj=rnd.choice(PROJS))
        if p == '收入':
            row['inc'] = amt
            row['cust'] = rnd.choice(custs) if rnd.random() < .8 else None
        else:
            row['out'] = amt
            row['supp'] = rnd.choice(supps) if rnd.random() < .7 else None
        rows.append(row)
        if rnd.random() < .06:                   # 内部转账两头（有时是跨公司）
            b = rnd.randrange(44)
            if b != a:
                amt2 = round(rnd.uniform(100, 5000), 2)
                rows.append(dict(d=row['d'], acc=names[a], cat='内部转账', memo='转出', inc=None, out=amt2, cust=None,
                                 supp=None, opp=names[b], proj='内部调拨'))
                rows.append(dict(d=row['d'], acc=names[b], cat='内部转账', memo='转入', inc=amt2, out=None, cust=None,
                                 supp=None, opp=names[a], proj='内部调拨'))
    # 乱序：几笔补录的（日期比前面的早很多）插在中间、放在最后
    for j, (back, at) in enumerate(((40, len(rows) // 2), (200, len(rows) - 1), (300, len(rows) // 3))):
        d = rows[at]['d'] - dt.timedelta(days=back)
        if clean and d.year < year:
            d = dt.datetime(year, 1, 1)
        rows.insert(at, dict(d=d, acc=names[j], cat='办公费', memo=f'补录{j}', inc=None, out=round(123.45 * (j + 1), 2),
                             cust=None, supp='供应商3', opp=None, proj='行政'))
    # 上一年的（不是管理年度）、没填日期、日期是文字、账户不在档案、类别不在清单、没选账户、只录一头的内部转账
    extra = [
        dict(d=dt.datetime(year - 1, 12, 28), acc=names[1], cat='销售回款', memo='上一年', inc=500, cust='客户2'),
        dict(d=None, acc=names[2], cat='办公费', memo='没填日期', out=66),
        dict(d='2026.6.28', acc=names[3], cat='办公费', memo='日期是文字', out=77),
        dict(d=dt.datetime(year, 5, 5), acc='不在档案的户', cat='销售回款', memo='账户不在档案', inc=888, cust='客户1'),
        dict(d=dt.datetime(year, 5, 6), acc=names[4], cat='不在清单的类别', memo='类别不在清单', out=99),
        dict(d=dt.datetime(year, 5, 7), acc=None, cat='办公费', memo='没选账户', out=55),
        dict(d=dt.datetime(year, 5, 8), acc=names[5], cat='内部转账', memo='只录一头', out=120, opp=names[6]),
        dict(d=dt.datetime(year, 2, 10), acc=names[7], cat='销售回款', memo='启用以前', inc=1000, cust='客户45'),
    ]
    if clean:
        extra = []
    for k, e in enumerate(extra):
        rows.insert(10 + 37 * k, {**dict(inc=None, out=None, cust=None, supp=None, opp=None, proj='行政'), **e})
    rows.insert(25, None)                        # 中间空一行
    rows.insert(400, None)
    bills = make_bills(rnd, year, clean)
    return dict(cos=COS, accs=accs, cats=CATS, custs=custs, supps=supps, projs=PROJS, rows=rows, year=year,
                bill_cos=BILL_COS, bills=bills)


BILL_COS = ['甲公司', '乙公司', '丙公司', '丁公司', '戊公司']


def make_bills(rnd, year, clean):
    """承兑汇票：收到的（在手、背书、贴现、托收、退回）、开出的（未兑付、兑付），开帐以前收的也有"""
    out = []
    for i in range(150):
        co = BILL_COS[i % 5] if i % 37 else BILL_COS[rnd.randrange(4)]
        d = dt.datetime(year - 1, 11, 1) + dt.timedelta(days=rnd.randrange(400))
        due = d + dt.timedelta(days=rnd.choice((90, 120, 180, 270, 360)))
        amt = float(rnd.randrange(1, 60) * 10000)
        b = dict(co=co, dir='收到' if rnd.random() < .8 else '开出', d=d, no=f'1{1000000 + i * 37:08d}{i:04d}',
                 kind='银行承兑汇票' if rnd.random() < .9 else '商业承兑汇票', drawer=f'出票人{i % 17}', dd=d - dt.timedelta(days=5),
                 due=due, bank=f'银行{i % 6}', amt=amt, party=f'前手{i % 11}', go=None, gd=None, to=None, fee=None, memo=None)
        x = rnd.random()
        if b['dir'] == '收到':
            if x < .35:
                b['go'], b['gd'], b['to'] = '背书转让', d + dt.timedelta(days=rnd.randrange(1, 60)), f'供应商{i % 9}'
            elif x < .55:
                b['go'], b['gd'], b['to'] = '贴现', d + dt.timedelta(days=rnd.randrange(1, 40)), '贴现银行'
                b['fee'] = round(amt * rnd.uniform(.005, .02), 2)
            elif x < .7:
                b['go'], b['gd'] = '托收', due
            elif x < .75:
                b['go'], b['gd'] = '退回', d + dt.timedelta(days=3)
        else:
            if x < .6:
                b['go'], b['gd'] = '到期兑付', due
        out.append(b)
    if not clean:
        out[3]['due'] = None                                     # 到期日没填
        out[8]['no'] = out[7]['no']                              # 票号重复
        out[12]['go'], out[12]['gd'] = '贴现', None              # 选了去向没填日期
        out[15]['go'], out[15]['gd'] = '背书转让', out[15]['d'] - dt.timedelta(days=9)   # 去向日期早于收票
        out[20]['go'], out[20]['gd'] = '卖掉了', out[20]['d']    # 去向不在清单
        out[25]['dir'], out[25]['go'], out[25]['gd'] = '收到', '到期兑付', out[25]['due']  # 收到的票选了到期兑付
        out[30]['co'] = '不在清单的公司'
    return out


def fill(wb, D):
    jc, lr = wb['基础资料'], wb['数据录入']
    for r in range(CO1, CO2 + 1):
        jc[f'J{r}'] = None
    for i, c in enumerate(D['cos']):
        jc[f'J{CO1 + i}'] = c
    for r in range(ACC1, ACC2 + 1):
        for col in 'BCDEF':
            jc[f'{col}{r}'] = None
    for i, (n, co, t, op, st) in enumerate(D['accs']):
        r = ACC1 + i
        jc[f'B{r}'], jc[f'C{r}'], jc[f'D{r}'], jc[f'E{r}'], jc[f'F{r}'] = n, co, t, op, st
    for r in range(CAT1, CAT2 + 1):
        jc[f'T{r}'] = jc[f'U{r}'] = None
    for i, (c, p) in enumerate(D['cats']):
        jc[f'T{CAT1 + i}'], jc[f'U{CAT1 + i}'] = c, p
    for r in range(5, 205):
        jc[f'W{r}'] = jc[f'Y{r}'] = None
    for i, c in enumerate(D['custs']):
        jc[f'W{5 + i}'] = c
    for i, c in enumerate(D['supps']):
        jc[f'Y{5 + i}'] = c
    jc['AD5'] = D['year']
    assert len(D['rows']) <= N_FLOW, len(D['rows'])
    for r in range(R1, R2 + 1):
        for col in 'BDEFGHJKNOP':
            lr[f'{col}{r}'] = None
    import bills92
    jc = wb['基础资料']
    for i in range(bills92.N_BCO):
        jc[f'AC{bills92.BC1 + i}'] = D['bill_cos'][i] if i < len(D['bill_cos']) else None
    pj = wb[bills92.PJ]
    for i, b in enumerate(D['bills']):
        r = bills92.B1 + i
        for c, k in zip('BCDEFGHIJKLMNOPR', ('co', 'dir', 'd', 'no', 'kind', 'drawer', 'dd', 'due', 'bank', 'amt', 'party', 'go',
                                              'gd', 'to', 'fee', 'memo')):
            pj[f'{c}{r}'] = b[k]
    for i, x in enumerate(D['rows']):
        if x is None:
            continue
        r = R1 + i
        lr[f'B{r}'], lr[f'D{r}'], lr[f'E{r}'], lr[f'F{r}'] = x['d'], x['acc'], x['cat'], x['memo']
        lr[f'G{r}'], lr[f'H{r}'], lr[f'J{r}'], lr[f'K{r}'] = x['inc'], x['out'], x['cust'], x['supp']
        lr[f'N{r}'], lr[f'O{r}'] = x['opp'], x['proj']
