"""假资料测试：两年的流水、票据、应收应付（正式、预估、扣款、多收、不计）、费用预算（好几次提报）、贷款（每种付息、还本方式），
第 4 本的每张报表跟这里独立算的比。每次看的月份、截止日、公司不一样。
usage: test4.py <用户的 A092-1> <暂存资料夹> [--reuse]"""
import calendar
import datetime as D
import multiprocessing
import os
import random
import sys
from collections import defaultdict
from decimal import ROUND_HALF_UP, Decimal

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from build4 import merged
from demo4 import company_of, write
from lay4 import *
from view4 import ROLL

E0 = D.date(1899, 12, 30)
ser = lambda d: (d - E0).days
day = lambda y, m, d: D.date(y, m, d)
dt = lambda d: D.datetime(d.year, d.month, d.day)
ix = lambda d: d.year * 12 + d.month                      # 月序
eom = lambda m: D.date((m - 1) // 12, (m - 1) % 12 + 1, calendar.monthrange((m - 1) // 12, (m - 1) % 12 + 1)[1])
bom = lambda m: D.date((m - 1) // 12, (m - 1) % 12 + 1, 1)
ymn = lambda m: (m - 1) // 12 * 100 + (m - 1) % 12 + 1      # 月序 → 202612


def rnd(x, n=2):
    return float(Decimal(f'{x:.15g}').quantize(Decimal(1).scaleb(-n), ROUND_HALF_UP)) + 0.0


OPEN = day(2025, 11, 1)
LAID_T = {DA: 60, AR: 260, AP: 260, FY: 420, LN: 20, JH: 50}
CAPS_T = {**LAID_T, 'zj': 900, 'pj': 120}
COMP = ['甲公司', '乙公司', '丙公司', '丁公司']
BUD = {'甲公司': 1, '乙公司': 1, '丙公司': 1, '丁公司': 0}      # 丁公司不进预算
VIEWS_T = [dict(m=202602, cut=None, co=None, st=('应收', '甲公司', '客户A', None, None), ar=('新能源', '', '全部没收的'), ap=('', '', '已经逾期的'), fm=202603, lc=21),
           dict(m=202512, cut=None, co=None, st=('应付', '乙公司', '供应商B', day(2025, 12, 5), day(2026, 1, 20)), ar=('', '客户A', ''), ap=('', '', '本月要付的'), fm=None, lc=22),
           dict(m=None, cut=day(2026, 1, 14), co='甲公司', st=('应付', '甲公司', '供应商A', day(2025, 11, 20), None), ar=('', '', '后面几个月的'), ap=('LED', '', '暂不计的'), fm=202605, lc=23)]


# ---------------------------------------------------------------- 假资料
class Data:
    pass


def data():
    g = random.Random(92)
    x = Data()
    x.acc = {}                                            # 账户 → (公司, 类型, 期初)
    # 往来档案
    x.da = []
    for t, who in (('应收', '客户'), ('应付', '供应商')):
        for co in COMP:
            for k, n in enumerate('ABCD'):
                if (co, n) == ('丁公司', 'D'):
                    continue
                x.da.append(dict(xz=t, co=co, nm=f'{who}{n}', bu=['消费类', '新能源', 'LED', '外贸类'][(k + COMP.index(co)) % 4], ywy=f'业务{n}', zq='次月结', days=(0, 30, 60, 45)[k],
                                 fs=('银行转账', '电票')[k % 2]))
    x.da.append(dict(xz='应收', co='甲公司', nm='客户无中心', days=30))
    # 流水：2025-10（启用日以前）～ 2026-02-09
    x.fl = []
    def flow(d, co, cat, amt, cust=None, sup=None, bz=None, kind='银行', to=None):
        x.fl.append(dict(d=d, co=co, kind=kind, cat=cat, amt=round(amt, 2), cust=cust, sup=sup, bz=bz, to=to))
    d = day(2025, 10, 20)
    while d <= day(2026, 2, 9):
        for _ in range(2):
            co = g.choice(COMP)
            r = g.random()
            if r < .30:
                flow(d, co, '销售回款', g.randint(500, 9000) + .37, cust='客户' + g.choice('ABC'))
            elif r < .55:
                flow(d, co, '供应商', -g.randint(400, 7000) - .21, sup='供应商' + g.choice('ABC'))
            elif r < .72:
                flow(d, co, g.choice(['工资', '税费', '租赁费', '电费', '差旅费', '资产购买', '银行手续费', '伙食费']), -g.randint(50, 3000) - .5, kind=g.choice(['银行', '现金']))
            elif r < .77:
                flow(d, co, g.choice(['利息收入', '其他业务收入', '政府补助']), g.randint(10, 900))
        d += D.timedelta(1)
    flow(day(2026, 1, 8), '甲公司', '销售回款', -700, cust='客户D')                          # 退给客户，比收的还多
    flow(day(2026, 1, 9), '乙公司', '退款收回', 333.33, sup='供应商B')
    flow(day(2026, 1, 12), '甲公司', '销售回款', 800, cust='没有这家')                       # 没对上
    flow(day(2026, 1, 12), '乙公司', '供应商', -650, sup=None)
    flow(day(2026, 1, 13), '甲公司', '内部转账', -5000, to='乙公司'); flow(day(2026, 1, 13), '乙公司', '内部转账', 5000, to='甲公司')
    flow(day(2026, 2, 3), '甲公司', '内部转账', -900, to='丁公司'); flow(day(2026, 2, 3), '丁公司', '内部转账', 900, to='甲公司')
    flow(day(2025, 12, 10), '甲公司', '还款', -20000, bz='L1'); flow(day(2025, 12, 21), '甲公司', '利息支出', -466.67, bz='L1')
    flow(day(2026, 1, 10), '甲公司', '还款', -20000, bz='L1'); flow(day(2026, 1, 5), '丙公司', '还款', -30000, bz='L3')
    flow(day(2026, 2, 5), '乙公司', '利息支出', -100, bz='L4'); flow(day(2026, 2, 6), '乙公司', '还款', -1, bz='没这笔')
    flow(day(2026, 1, 20), '甲公司', '借款', 500000, bz='L6')
    g.shuffle(x.fl)
    # 票据
    x.bl = []
    no = 0
    for d0 in range(0, 105, 4):
        no += 1
        got = day(2025, 10, 25) + D.timedelta(d0)
        co = g.choice(COMP)
        if no % 4:
            q = g.choice([None, None, '背书转让', '贴现', '托收', '退回'])
            b = dict(co=co, dr='收到', d=got, no=f'31{no:018d}', kind=g.choice(['银行承兑汇票', '供应链平台票据']), due=got + D.timedelta(180), amt=g.randint(1000, 30000), who='客户' + g.choice('ABC'), q=q)
            if q:
                b['qd'] = got + D.timedelta(g.randint(2, 40))
            if q == '背书转让':
                b['to'] = '供应商' + g.choice('ABC')
            if q == '贴现':
                b['fee'] = 88.8
        else:
            b = dict(co=co, dr='开出', d=got, no=f'32{no:018d}', kind='银行承兑汇票', due=got + D.timedelta(g.choice([60, 90, 180])), amt=g.randint(2000, 20000), who='供应商' + g.choice('ABC'), q=None)
            if g.random() < .3:
                b.update(q='退回', qd=got + D.timedelta(9))
        x.bl.append(b)
    x.bl.append(dict(co='甲公司', dr='收到', d=day(2025, 12, 20), no='X1', kind='银行承兑汇票', due=day(2026, 6, 1), amt=1234, who='不在档案', q=None))
    # 应收、应付
    x.ar, x.ap = [], []
    for L, t in ((x.ar, '应收'), (x.ap, '应付')):
        for p in [p for p in x.da if p['xz'] == t]:
            if p['nm'].endswith('D') and p['co'] != '甲公司':
                continue
            base = dict(co=p['co'], nm=p['nm'])
            for m in range(24000 + 309, 24000 + 315):      # 2025-09～2026-02
                m = m - 24309 + (2025 * 12 + 9)
                if g.random() < .8:
                    L.append(dict(base, tb=ymn(m), lx=g.choice([t, None]), bu=g.choice([None, p.get('bu'), '集团']), hm=ymn(m), amt=g.randint(1000, 16000) + .13,
                                  due=g.choice([None, dt(eom(m + 1)), ymn(m + g.randint(1, 4))]), exp=g.choice([None, None, None, dt(bom(m + 2) + D.timedelta(g.randint(0, 25))), ymn(m + 3), '不计']),
                                  fs=g.choice([None, '电票', '银行转账']), dh=f'{t}{p["co"][0]}{p["nm"][-1]}{m}'))
            if g.random() < .4:
                L.append(dict(base, tb=202512, lx=t, hm=202512, amt=-g.randint(50, 900), due=202512, bz='扣款', dh='K1'))
            for tb in (202512, 202602):                    # 预估，两次提报
                for k in range(4):
                    if g.random() < .5:
                        m = tb // 100 * 12 + tb % 100 + k
                        L.append(dict(base, tb=tb, lx='预估', bu=g.choice([None, p.get('bu')]), hm=g.choice([None, ymn(m - 1)]), amt=g.randint(1000, 9000), due=ymn(m + g.randint(0, 2))))
        L.append(dict(co='甲公司', nm=('客户' if t == '应收' else '供应商') + 'A', tb=202602, lx='预估', hm=None, amt=-500, due=202603, bz='预计扣款'))
        L.append(dict(co='甲公司', nm='不在档案', tb=202601, lx=t, hm=202601, amt=777, due=202601, bad=1))
        L.append(dict(co='甲公司', nm=('客户' if t == '应收' else '供应商') + 'B', tb=202601, lx=t, hm=202613, amt=778, due=202601, bad=1))
        L.append(dict(co='乙公司', nm=('客户' if t == '应收' else '供应商') + 'A', tb=202601, lx=t, hm=202601, amt='一百', due=202601, bad=1))
        g.shuffle(L)
        a = dict(co='乙公司', nm=('客户' if t == '应收' else '供应商') + 'C', tb=202601, lx=t, hm=202601, amt=4321, due=202602, dh='25442000000123456789')
        L += [a, dict(a, dh='25442000000123456790'), dict(a, bad=1)]          # 前 15 位一样的两张发票都算；第三行跟第一行一样，不算
    # 费用预算：202512 报 5 个月、202601 只有两个中心报、202602 全部报
    x.fy = []
    items = [n for n, _, w, _2 in XM if not w]
    for tb, cs in ((202511, ['财务中心', '消费类']), (202512, ['财务中心', '行政中心', '消费类', '研发中心']), (202601, ['财务中心', '消费类']), (202602, ['财务中心', '行政中心', '新能源'])):
        for c_ in cs:
            for co in COMP:
                for k in range(5):
                    if g.random() < .9:
                        m = tb // 100 * 12 + tb % 100 + k
                        x.fy.append(dict(tb=tb, qj=ymn(m), bu=c_, co=co, xm=g.choice(items), amt=g.randint(100, 5000) + .04, pay=g.choice([None, dt(bom(m) + D.timedelta(g.randint(0, 27))), dt(bom(m - 1))]), sk='某单位', zy=f'{len(x.fy)}'))
        x.fy.append(dict(tb=tb, qj=tb, bu='财务中心', co='甲公司', xm='供应商货款', amt=-1111, zy='缓付'))
        x.fy.append(dict(tb=tb, qj=ymn(tb // 100 * 12 + tb % 100 + 1), bu='财务中心', co='甲公司', xm='销售回款', amt=222, zy='调整'))
    x.fy += [dict(tb=202602, qj=202602, bu='财务中心', co='甲公司', xm='贷款利息', amt=99, bad=1), dict(tb=202602, qj=202602, bu='没有的中心', co='甲公司', xm='工资', amt=98, bad=1),
             dict(tb=202602, qj=202602, bu='财务中心', co='甲公司', xm=None, amt=97, bad=1)]
    # 贷款
    x.ln = [dict(bh='L1', co='甲公司', jg='行1', dl='银行贷款', d0=day(2024, 5, 10), d1=day(2027, 5, 10), rate=.04, amt=500000, bal=400000, fx='按月', fxr=21, hb='按计划', zt='在贷'),
            dict(bh='L2', co='甲公司', jg='行2', dl='银行贷款', d0=day(2025, 4, 2), d1=day(2026, 4, 2), rate=.031, amt=300000, fx='按季', hb='到期一次', zt='在贷', jt=365),
            dict(bh='L3', co='丙公司', jg='行3', dl='固定资产贷款', d0=day(2023, 6, 1), d1=day(2026, 1, 1), rate=.05, amt=90000, bal=60000, fx='到期付息', hb='到期一次', zt='在贷'),
            dict(bh='L4', co='乙公司', jg='租赁', dl='融资租赁', d0=day(2025, 3, 8), d1=day(2027, 3, 8), rate=.06, amt=240000, bal=160000, fx='按计划', hb='按计划', zt='在贷'),
            dict(bh='L5', co='丁公司', jg='行5', dl='其他融资', d0=day(2025, 9, 9), d1=day(2026, 3, 9), rate=.045, amt=70000, fx='按月', fxr=5, hb='到期一次', zt=None),
            dict(bh='L6', co='甲公司', jg='行6', dl='银行贷款', d0=day(2026, 1, 20), d1=day(2027, 1, 20), rate=.029, amt=500000, fx='前置', hb='到期一次', zt='在贷'),
            dict(bh='L7', co='乙公司', jg='行7', dl='银行贷款', d0=day(2026, 3, 12), d1=day(2026, 5, 20), rate=.03, amt=260000, fx='按月', fxr=20, hb='到期一次', zt='预计'),
            dict(bh='L8', co='乙公司', jg='行8', dl='银行贷款', d0=day(2024, 3, 12), d1=day(2025, 12, 1), rate=.03, amt=10000, fx='按月', hb='到期一次', zt='已结清'),
            dict(bh='L9', co='甲公司', jg='行9', dl='其他融资', d0=day(2026, 1, 5), d1=day(2026, 9, 5), rate=.03, amt=66000, fx='按季', fxr=20, hb='到期一次', zt='预计'),
            dict(bh='L1', co='甲公司', jg='编号重复', dl='银行贷款', d0=day(2025, 1, 1), d1=day(2027, 1, 1), rate=.03, amt=1, fx='按月', hb='到期一次', bad=1)]
    x.jh = [dict(bh='L1', rq=bom(2025 * 12 + 11 + k) + D.timedelta(9), bj=20000) for k in range(18)] + [dict(bh='L4', rq=bom(2025 * 12 + 11 + k) + D.timedelta(7), bj=10000, lx=round(800 - 40 * k, 2)) for k in range(17)]
    x.jh.append(dict(bh='没这笔', rq=day(2026, 1, 1), bj=5, bad=1))
    return x


def filler(x):
    def fill(wb):
        zj, pj, jc, sz = wb[ZJ], wb[PJ], wb[JC], wb[SZ]
        for r in range(5, 60):
            for L in 'BDEFGHJKNOP':
                zj[f'{L}{r}'].value = None
            for L in 'BCDEFGHIJKLMNOPR':
                pj[f'{L}{r}'].value = None
        for r in range(5, 105):                             # 示范没有丁公司的账户：借两个空着的给它
            if r in (16, 26):
                jc[f'C{r}'].value, jc[f'D{r}'].value = '丁公司', '银行' if r == 16 else '现金'
        acc = defaultdict(list)
        for r in range(5, 105):
            if jc[f'B{r}'].value:
                acc[jc[f'C{r}'].value, jc[f'D{r}'].value].append(jc[f'B{r}'].value)
        names = {co: acc[co, '银行'][0] for co in COMP}
        cash = {co: (acc[co, '现金'] or acc[co, '银行'])[0] for co in COMP}
        for i, f in enumerate(x.fl):
            r = 5 + i
            a = cash[f['co']] if f['kind'] == '现金' else names[f['co']]
            for L, v in dict(B=dt(f['d']), D=a, E=f['cat'], F=f'摘要{i}', G=f['amt'] if f['amt'] > 0 else None, H=-f['amt'] if f['amt'] < 0 else None,
                             J=f['cust'], K=f['sup'], N=names[f['to']] if f['to'] else None, P=f['bz']).items():
                zj[f'{L}{r}'].value = v
        for i in range(11, 21):
            jc[f'AC{i}'].value = COMP[i - 11] if i - 11 < len(COMP) else None
        for i, b in enumerate(x.bl):
            r = 5 + i
            for L, v in dict(B=b['co'], C=b['dr'], D=dt(b['d']), E=b['no'], F=b['kind'], G='出票人', H=dt(b['d']), I=dt(b['due']), J='银行', K=b['amt'], L=b['who'], M=b['q'], N=dt(b['qd']) if b.get('qd') else None,
                             O=b.get('to'), P=b.get('fee')).items():
                pj[f'{L}{r}'].value = v
        for r in range(5, 25):
            if jc[f'J{r}'].value:
                jc[f'S{r}'].value = None if BUD.get(jc[f'J{r}'].value, 1) else '否'
        sz['K5'].value, sz['K6'].value, sz['K7'].value, sz['K8'].value = dt(OPEN), 21, 50000, 60
        keep = lambda rows: [{k: (dt(v) if isinstance(v, D.date) and not isinstance(v, D.datetime) else v) for k, v in q.items() if k != 'bad'} for q in rows]
        for s, rows in ((DA, x.da), (AR, x.ar), (AP, x.ap), (FY, x.fy), (LN, x.ln), (JH, x.jh)):
            assert len(rows) <= LAID_T[s], (s, len(rows))
            write(wb[s], s, keep(rows))
    return fill


def picker(v):
    def pick(wb):
        h = wb['首页']
        h['C5'].value, h['C6'].value, h['C7'].value = v['m'], dt(v['cut']) if v['cut'] else None, v['co']
        s = wb['往来对账单']
        s['B3'].value, s['D3'].value, s['B4'].value = v['st'][:3]
        s['F3'].value, s['F4'].value = (dt(q) if q else None for q in v['st'][3:])
        for t, k in (('应收明细', 'ar'), ('应付明细', 'ap')):
            wb[t]['C3'].value, wb[t]['E3'].value, wb[t]['H3'].value = (q or None for q in v[k])
        ws = wb['费用预算表']
        r = next(r for r in range(40, 60) if str(ws[f'B{r}'].value or '').startswith('看哪个月'))
        ws[f'C{r}'].value = v['fm']
    return pick


def num(v):
    return 0.0 if v in (None, '') else v


def one(src, x, i, tmp, reuse):
    p = os.path.join(tmp, f't{i}.xlsx')
    if not reuse:
        info = merged(src, p, filler(x), picker(VIEWS_T[i]), LAID_T, CAPS_T)
        print(i, {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas', '秒')}, info.get('error_summary') or '', flush=True)
        if info.get('status') != 'success':
            sys.exit(1)
    from check4 import check
    bad, n = check(load_workbook(p, data_only=True), x, VIEWS_T[i])
    print(f'第 {i + 1} 次看（{VIEWS_T[i]["m"]}、{VIEWS_T[i]["cut"]}、{VIEWS_T[i]["co"]}）：比了 {n} 项，不对的 {len(bad)}', flush=True)
    for b in bad[:25]:
        print('   ', b, flush=True)
    if bad:
        sys.exit(1)


if __name__ == '__main__':
    a = [q for q in sys.argv[1:] if not q.startswith('--')]
    os.makedirs(a[1], exist_ok=True)
    x = data()
    ps = [multiprocessing.get_context('fork').Process(target=one, args=(a[0], x, i, a[1], '--reuse' in sys.argv)) for i in range(3)]
    [p.start() for p in ps]; [p.join() for p in ps]
    sys.exit(any(p.exitcode for p in ps))
