"""testzj.py <改好的檔> <xlsx skill 的 recalc.py> <暂存资料夹> [--scenario]

按公司验算：五张报表的「公司」都选成 全部公司 / 甲公司 / 乙公司 / 丙公司 / 不在清单的公司，各用 LibreOffice 算一次，
每张报表每一格跟 Python 从【数据录入】直接算的比（跟公式不同的写法：逐笔加总），再看【核对表】全过。
--scenario：另外做一份故意填错、跨好几个月的资料（账户没选公司、手改公司、对方账户不在档案、公司重名、
没有账户的公司），看提示和按公司的数。"""
import datetime
import os
import shutil
import subprocess
import sys

from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from unhide import unhide  # noqa: E402

ALL = '全部公司'
SEL = [('汇报表', 'K3'), ('月度汇报表', 'B3'), ('收支分类报表', 'B3'), ('收支报表', 'B3'), ('任意时间段收支报表', 'J3')]
SUBS = ['现金', '微信', '工行', '民生', '建行', '农行', '中行', '支付宝', '农商行', '备用', '备用1', '备用2', '备用3', '备用4']


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0


def ser(v):
    if isinstance(v, datetime.datetime):
        return float(to_excel(v))
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    return None


def eom(d):
    y, m = d.year, d.month
    n = datetime.datetime(y + (m == 12), m % 12 + 1, 1)
    return n - datetime.timedelta(days=1)


class Book:
    """从验算好的檔读出输入，按公式的意思（不照公式写法）算出每张报表。"""

    def __init__(self, R):
        jc, lr = R['基础资料'], R['数据录入']
        self.R = R
        self.year = jc['AD5'].value
        self.cos = [jc[f'J{r}'].value for r in range(5, 25)]
        self.acc = []                      # (name, company, opening, start)
        for r in range(5, 35):
            n = jc[f'B{r}'].value
            self.acc.append((n, jc[f'C{r}'].value, jc[f'E{r}'].value, jc[f'F{r}'].value))
        self.cat = [(jc[f'T{r}'].value, jc[f'U{r}'].value) for r in range(5, 45)]
        self.cust = [jc[f'W{r}'].value for r in range(5, 205)]
        self.supp = [jc[f'Y{r}'].value for r in range(5, 205)]
        self.prop = {}
        for c, p in self.cat:
            if c not in (None, '') and c not in self.prop:
                self.prop[c] = p
        self.rows = []
        for r in range(5, 5005):
            acc = lr[f'D{r}'].value
            if acc in (None, ''):
                continue
            self.rows.append(dict(r=r, d=lr[f'B{r}'].value, co=lr[f'C{r}'].value, acc=acc, cat=lr[f'E{r}'].value,
                                  inc=lr[f'G{r}'].value, out=lr[f'H{r}'].value, cust=lr[f'J{r}'].value,
                                  supp=lr[f'K{r}'].value, opp=lr[f'N{r}'].value))
        for x in self.rows:
            x['k'] = self.acc_k(x['acc'])
            x['ok'] = self.acc_k(x['opp']) if x['opp'] not in (None, '') else 0
            x['prop'] = self.prop.get(x['cat'], '') if x['cat'] not in (None, '') else ''
            x['ds'] = ser(x['d'])
            x['m'] = x['d'].year * 100 + x['d'].month if isinstance(x['d'], datetime.datetime) else None
            x['x'] = 1 if (x['prop'] == '内部转账' and x['k'] > 0 and x['ok'] > 0 and x['k'] != x['ok']) else 0

    def co_k(self, name):
        if name in (None, ''):
            return 0
        for i, c in enumerate(self.cos):
            if c == name:
                return i + 1
        return 0

    def acc_k(self, acc):
        for n, c, o, s in self.acc:
            if n == acc and n not in (None, ''):
                return self.co_k(c) if c not in (None, '') else 0
        return 0

    def sel_k(self, sel):
        if sel in (None, '', ALL):
            return 0
        k = self.co_k(sel)
        return k if k else -1

    @staticmethod
    def hit(x, k):
        return k == 0 or (k > 0 and x['k'] == k)

    def accounts(self, k):
        out = []
        for n, c, o, s in self.acc:
            if n in (None, ''):
                continue
            if k == 0 or (k > 0 and self.acc_k(n) == k):
                out.append(n)
        return out

    def opening(self, acc, upto):
        """SUMIFS(账户期初,账户表,acc,账户启用,"<="&upto,账户启用,"<>")+SUMIFS(账户期初,账户表,acc,账户启用,"")"""
        t = 0
        for n, c, o, s in self.acc:
            if n != acc:
                continue
            if s in (None, ''):
                t += num(o)
            elif ser(s) is not None and ser(s) <= upto:
                t += num(o)
        return t

    def flows(self, pred, field):
        return sum(num(x[field]) for x in self.rows if pred(x))


def expect(B, sel):
    """五张报表 + 核对表，选了 sel 公司时每一格应该是多少：{(表, 格): 值}。"""
    R = B.R
    k = B.sel_k(sel)
    E = {}
    hb = R['汇报表']
    # ---- 汇报表
    b3, e3, b41, k41 = hb['B3'].value, hb['E3'].value, hb['B41'].value, hb['K41'].value
    days = int(ser(e3) - ser(b3) + 1)
    acc = B.accounts(k)
    lst = acc + [''] * (30 - len(acc))
    tot = [0.0] * 66
    for i, a in enumerate(lst):
        r = 8 + i
        E[('汇报表', f'A{r}')] = a
        if not a:
            continue
        op = B.opening(acc=a, upto=ser(b3)) + B.flows(lambda x: x['acc'] == a and x['ds'] is not None and x['ds'] < ser(b3), 'inc') \
            - B.flows(lambda x: x['acc'] == a and x['ds'] is not None and x['ds'] < ser(b3), 'out')
        E[('汇报表', f'B{r}')] = round(op, 2)
        si = so = 0
        for j in range(31):
            if j < days:
                dd = ser(b3) + j
                vi = round(B.flows(lambda x: x['acc'] == a and x['ds'] == dd, 'inc'), 2)
                vo = round(B.flows(lambda x: x['acc'] == a and x['ds'] == dd, 'out'), 2)
                si += vi
                so += vo
                E[('汇报表', f'{col(3 + 2 * j)}{r}')] = vi
                E[('汇报表', f'{col(4 + 2 * j)}{r}')] = vo
        E[('汇报表', f'BM{r}')] = round(si, 2)
        E[('汇报表', f'BN{r}')] = round(so, 2)
        E[('汇报表', f'BO{r}')] = round(op + si - so, 2)
        # ② 某一天
        r2 = 43 + i
        E[('汇报表', f'B{r2}')] = a
        c = B.opening(acc=a, upto=ser(b41)) + B.flows(lambda x: x['acc'] == a and x['ds'] is not None and x['ds'] < ser(b41), 'inc') \
            - B.flows(lambda x: x['acc'] == a and x['ds'] is not None and x['ds'] < ser(b41), 'out')
        d_ = B.flows(lambda x: x['acc'] == a and x['ds'] == ser(b41) and x['prop'] != '内部转账', 'inc')
        e_ = B.flows(lambda x: x['acc'] == a and x['ds'] == ser(b41) and x['prop'] != '内部转账', 'out')
        f_ = B.flows(lambda x: x['acc'] == a and x['ds'] == ser(b41) and x['prop'] == '内部转账', 'inc')
        g_ = B.flows(lambda x: x['acc'] == a and x['ds'] == ser(b41) and x['prop'] == '内部转账', 'out')
        for cc, v in zip('CDEFGH', (c, d_, e_, f_, g_, c + d_ - e_ + f_ - g_)):
            E[('汇报表', f'{cc}{r2}')] = round(v, 2)
        # ③ 某个月
        E[('汇报表', f'K{r2}')] = a
        lo, hi = ser(k41), ser(eom(k41))
        inm = lambda x: x['ds'] is not None and lo <= x['ds'] <= hi
        l_ = B.opening(acc=a, upto=lo) + B.flows(lambda x: x['acc'] == a and x['ds'] is not None and x['ds'] < lo, 'inc') \
            - B.flows(lambda x: x['acc'] == a and x['ds'] is not None and x['ds'] < lo, 'out')
        m_ = B.flows(lambda x: x['acc'] == a and inm(x) and x['prop'] != '内部转账', 'inc')
        n_ = B.flows(lambda x: x['acc'] == a and inm(x) and x['prop'] != '内部转账', 'out')
        o_ = B.flows(lambda x: x['acc'] == a and inm(x) and x['prop'] == '内部转账', 'inc')
        p_ = B.flows(lambda x: x['acc'] == a and inm(x) and x['prop'] == '内部转账', 'out')
        for cc, v in zip('LMNOPQ', (l_, m_, n_, o_, p_, l_ + m_ - n_ + o_ - p_)):
            E[('汇报表', f'{cc}{r2}')] = round(v, 2)
    for cc in ['B', 'BM', 'BN', 'BO']:
        E[('汇报表', f'{cc}38')] = round(sum(num(E.get(('汇报表', f'{cc}{r}'), 0)) for r in range(8, 38)), 2)
    E[('汇报表', 'B5')] = E[('汇报表', 'B38')]
    E[('汇报表', 'D5')] = E[('汇报表', 'BM38')]
    E[('汇报表', 'F5')] = E[('汇报表', 'BN38')]
    E[('汇报表', 'H5')] = E[('汇报表', 'BO38')]
    for cc in 'CDEFGHLMNOPQ':
        E[('汇报表', f'{cc}73')] = round(sum(num(E.get(('汇报表', f'{cc}{r}'), 0)) for r in range(43, 73)), 2)
    # ---- 月度汇报表
    yd = R['月度汇报表']
    yr = B.year
    for m in range(1, 13):
        r = 5 + m
        mm = yr * 100 + m
        fm = lambda x, mm=mm: B.hit(x, k) and x['m'] == mm
        inc = B.flows(lambda x: fm(x) and x['prop'] != '内部转账', 'inc')
        out = B.flows(lambda x: fm(x) and x['prop'] != '内部转账', 'out')
        ti = B.flows(lambda x: fm(x) and x['prop'] == '内部转账', 'inc')
        to = B.flows(lambda x: fm(x) and x['prop'] == '内部转账', 'out')
        xn = B.flows(lambda x: fm(x) and x['x'] == 1, 'inc') - B.flows(lambda x: fm(x) and x['x'] == 1, 'out')
        e_ = ser(eom(datetime.datetime(yr, m, 1)))
        g = sum(num(o) for (n, c, o, s) in B.acc if (k == 0 or (k > 0 and n not in (None, '') and B.acc_k(n) == k))
                and (s in (None, '') or (ser(s) is not None and ser(s) <= e_))) \
            + B.flows(lambda x: B.hit(x, k) and x['ds'] is not None and x['ds'] <= e_, 'inc') \
            - B.flows(lambda x: B.hit(x, k) and x['ds'] is not None and x['ds'] <= e_, 'out')
        for cc, v in zip('BCDEFGI', (inc, out, inc - out, ti, to, g, xn)):
            E[('月度汇报表', f'{cc}{r}')] = round(v, 2)
        if k <= 0:
            h = '' if round(ti - to, 2) == 0 else f'※内部转入比转出多 {money(ti - to)}，有一头没录'
        elif round(ti - to - xn, 2) != 0:
            h = f'※本公司账户之间互转差 {money(ti - to - xn)}，有一头没录'
        elif round(xn, 2) == 0:
            h = ''
        else:
            h = '跟其他公司：' + ('净转入 ' if xn > 0 else '净转出 ') + money(abs(xn))
        E[('月度汇报表', f'H{r}')] = h
    for cc in 'BCDEF':
        E[('月度汇报表', f'{cc}18')] = round(sum(E[('月度汇报表', f'{cc}{r}')] for r in range(6, 18)), 2)
    E[('月度汇报表', 'G18')] = E[('月度汇报表', 'G17')]
    b21 = yd['B21'].value
    lo, hi = ser(b21), ser(eom(b21))
    gsum = 0
    vals = {}
    for i, a in enumerate(acc + [''] * (30 - len(acc))):
        r = 23 + i
        E[('月度汇报表', f'A{r}')] = a
        if not a:
            continue
        inm = lambda x: x['ds'] is not None and lo <= x['ds'] <= hi
        b_ = B.opening(acc=a, upto=lo) + B.flows(lambda x: x['acc'] == a and x['ds'] is not None and x['ds'] < lo, 'inc') \
            - B.flows(lambda x: x['acc'] == a and x['ds'] is not None and x['ds'] < lo, 'out')
        c_ = B.flows(lambda x: x['acc'] == a and inm(x) and x['prop'] != '内部转账', 'inc')
        d_ = B.flows(lambda x: x['acc'] == a and inm(x) and x['prop'] != '内部转账', 'out')
        e2 = B.flows(lambda x: x['acc'] == a and inm(x) and x['prop'] == '内部转账', 'inc')
        f2 = B.flows(lambda x: x['acc'] == a and inm(x) and x['prop'] == '内部转账', 'out')
        g_ = round(b_ + c_ - d_ + e2 - f2, 2)
        for cc, v in zip('BCDEFG', (b_, c_, d_, e2, f2, g_)):
            E[('月度汇报表', f'{cc}{r}')] = round(v, 2)
        vals[r] = g_
        gsum += g_
    for cc in 'BCDEFG':
        E[('月度汇报表', f'{cc}53')] = round(sum(num(E.get(('月度汇报表', f'{cc}{r}'), 0)) for r in range(23, 53)), 2)
    for r, g_ in vals.items():
        if round(gsum, 2) != 0:
            E[('月度汇报表', f'H{r}')] = g_ / round(gsum, 2)
    # ---- 收支分类报表
    for i, (c, p) in enumerate(B.cat):
        r = 12 + i
        E[('收支分类报表', f'A{r}')] = c or ''
        if c in (None, ''):
            continue
        tot = 0
        for m in range(1, 13):
            mm = yr * 100 + m
            v = B.flows(lambda x: B.hit(x, k) and x['cat'] == c and x['m'] == mm, 'inc') \
                - B.flows(lambda x: B.hit(x, k) and x['cat'] == c and x['m'] == mm, 'out')
            v = round((-1 if p == '支出' else 1) * v, 2)
            E[('收支分类报表', f'{col(2 + m)}{r}')] = v
            tot += v
        E[('收支分类报表', f'O{r}')] = round(tot, 2)
    for m in range(1, 13):
        L = col(2 + m)
        for rr, pp in ((5, '收入'), (6, '支出'), (7, '内部转账')):
            E[('收支分类报表', f'{L}{rr}')] = round(sum(E.get(('收支分类报表', f'{L}{12 + i}'), 0)
                                                    for i, (c, p) in enumerate(B.cat) if c and p == pp), 2)
        E[('收支分类报表', f'{L}8')] = round(E[('收支分类报表', f'{L}5')] - E[('收支分类报表', f'{L}6')], 2)
    for rr in (5, 6, 7, 8):
        E[('收支分类报表', f'O{rr}')] = round(sum(E[('收支分类报表', f'{col(2 + m)}{rr}')] for m in range(1, 13)), 2)
    # ---- 收支报表
    exp_cats = [c for c, p in B.cat if c not in (None, '') and p == '支出']
    blocks = [  # (首行, 名单, 字段, 收/支, 合计行, 未列示行)
        (8, B.cust[:41], 'cust', 'inc', 5, 7),
        (53, exp_cats[:40], 'cat', 'out', 50, 52),
        (97, B.supp[:40], 'supp', 'out', 94, 96),
    ]
    for m in range(1, 13):
        L = col(2 + m)
        mm = yr * 100 + m
        tin = round(B.flows(lambda x: B.hit(x, k) and x['m'] == mm and x['prop'] != '内部转账', 'inc'), 2)
        tout = round(B.flows(lambda x: B.hit(x, k) and x['m'] == mm and x['prop'] != '内部转账', 'out'), 2)
        E[('收支报表', f'{L}5')] = tin
        E[('收支报表', f'{L}50')] = tout
        E[('收支报表', f'{L}94')] = tout
        E[('收支报表', f'{L}4')] = round(tin - tout, 2)
        for r0, names, fld, io, rt, ru in blocks:
            s = 0
            n_ = 41 if r0 == 8 else 40
            for i in range(n_):
                nm = names[i] if i < len(names) else None
                if nm in (None, ''):
                    continue
                v = round(B.flows(lambda x: B.hit(x, k) and x['m'] == mm and x[fld] == nm and x['prop'] != '内部转账', io), 2)
                E[('收支报表', f'{L}{r0 + i}')] = v
                s += v
            E[('收支报表', f'{L}{ru}')] = round(E[('收支报表', f'{L}{rt}')] - s, 2)
    for r in list(range(4, 6)) + [7] + list(range(8, 49)) + [50, 52] + list(range(53, 93)) + [94, 96] + list(range(97, 137)):
        if ('收支报表', f'C{r}') in E:
            E[('收支报表', f'O{r}')] = round(sum(E.get(('收支报表', f'{col(2 + m)}{r}'), 0) for m in range(1, 13)), 2)
    # ---- 任意时间段
    sd = R['任意时间段收支报表']
    lo, hi = ser(sd['B3'].value), ser(sd['B4'].value)
    inr = lambda x: B.hit(x, k) and x['ds'] is not None and lo <= x['ds'] <= hi
    d3 = round(B.flows(lambda x: inr(x) and x['prop'] != '内部转账', 'inc'), 2)
    f3 = round(B.flows(lambda x: inr(x) and x['prop'] != '内部转账', 'out'), 2)
    E[('任意时间段收支报表', 'D3')] = d3
    E[('任意时间段收支报表', 'F3')] = f3
    E[('任意时间段收支报表', 'H3')] = round(d3 - f3, 2)
    E[('任意时间段收支报表', 'D4')] = round(B.flows(lambda x: inr(x) and x['prop'] == '内部转账', 'inc')
                                       - B.flows(lambda x: inr(x) and x['prop'] == '内部转账', 'out'), 2)
    cnt = sum(1 for x in B.rows if inr(x))
    E[('任意时间段收支报表', 'F4')] = f'共 {int(hi - lo + 1)} 天，{cnt} 笔'
    for cc, names, fld, io, tot in (('C', B.cust[:41], 'cust', 'inc', d3), ('G', exp_cats[:41], 'cat', 'out', f3),
                                    ('K', B.supp[:41], 'supp', 'out', f3)):
        s = 0
        for i in range(41):
            nm = names[i] if i < len(names) else None
            if nm in (None, ''):
                continue
            v = round(B.flows(lambda x: inr(x) and x[fld] == nm and x['prop'] != '内部转账', io), 2)
            E[('任意时间段收支报表', f'{cc}{8 + i}')] = v
            s += v
        E[('任意时间段收支报表', f'{cc}7')] = round(tot - s, 2)
    return E, k


def col(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def money(v):
    return f'{v:,.2f}'


def company_block(B):
    """【基础资料】二、公司清单（不看报表选什么）。"""
    E = {}
    for i, c in enumerate(B.cos):
        r = 5 + i
        if c in (None, ''):
            continue
        kk = i + 1
        first = B.co_k(c) == kk
        accs = [n for n, cc, o, s in B.acc if n not in (None, '') and B.acc_k(n) == kk] if first else []
        op = sum(num(o) for n, cc, o, s in B.acc if n not in (None, '') and B.acc_k(n) == kk) if first else 0
        f = lambda x: x['k'] == kk
        vals = (len(accs), op, B.flows(lambda x: f(x) and x['prop'] != '内部转账', 'inc'),
                B.flows(lambda x: f(x) and x['prop'] != '内部转账', 'out'), B.flows(lambda x: f(x) and x['prop'] == '内部转账', 'inc'),
                B.flows(lambda x: f(x) and x['prop'] == '内部转账', 'out'))
        for cc, v in zip('KLMNOP', vals):
            E[('基础资料', f'{cc}{r}')] = round(v, 2)
        E[('基础资料', f'Q{r}')] = round(vals[1] + vals[2] - vals[3] + vals[4] - vals[5], 2)
    f = lambda x: x['k'] == 0
    E[('基础资料', 'K25')] = sum(1 for n, cc, o, s in B.acc if n not in (None, '') and B.acc_k(n) == 0)
    E[('基础资料', 'L25')] = round(sum(num(o) for n, cc, o, s in B.acc if n in (None, '') or B.acc_k(n) == 0), 2)
    E[('基础资料', 'M25')] = round(B.flows(lambda x: f(x) and x['prop'] != '内部转账', 'inc'), 2)
    E[('基础资料', 'N25')] = round(B.flows(lambda x: f(x) and x['prop'] != '内部转账', 'out'), 2)
    E[('基础资料', 'L26')] = round(sum(num(o) for n, cc, o, s in B.acc), 2)
    E[('基础资料', 'M26')] = round(B.flows(lambda x: x['prop'] != '内部转账', 'inc'), 2)
    E[('基础资料', 'Q26')] = round(sum(num(o) for n, cc, o, s in B.acc) + B.flows(lambda x: True, 'inc') - B.flows(lambda x: True, 'out'), 2)
    return E


def compare(R, E, tag):
    bad = []
    for (sh, a), v in E.items():
        got = R[sh][a].value
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            ok = isinstance(got, (int, float)) and abs(got - v) < 0.005 or (v == 0 and got in (None, ''))
        else:
            ok = (got if got is not None else '') == v
        if not ok:
            bad.append(f'{sh}!{a}: 应该 {v!r}，算出 {got!r}')
    print(f'[{tag}] 比了 {len(E)} 格，不一样 {len(bad)}', bad[:15])
    return len(bad)


def recalc(path, recalc_py, work):
    rc = os.path.join(work, os.path.basename(path).replace('.xlsx', '_rc.xlsx'))
    unhide(path, rc)
    subprocess.run([sys.executable, recalc_py, os.path.abspath(rc), '300'], cwd=os.path.dirname(recalc_py),
                   capture_output=True, text=True, timeout=900)
    return load_workbook(rc, data_only=True)


def hedui_ok(R, tag, expect_todo=0):
    hd = R['核对表']
    bad = [f'{hd[f"A{r}"].value} {hd[f"C{r}"].value}={hd[f"D{r}"].value}' for r in range(5, 31)
           if str(hd[f'E{r}'].value).startswith(('✗', '△'))]
    gj = hd['D33'].value
    print(f'[{tag}] 核对表 勾稽 {gj}；待办/不过：{bad}')
    return gj, bad


def errors(R):
    out = []
    for ws in R.worksheets:
        sub = ws.title in SUBS
        for row in ws.iter_rows():
            for c in row:
                if sub and c.row >= 5:
                    continue
                if isinstance(c.value, str) and c.value.startswith(('#N/A', '#VALUE!', '#REF!', '#DIV/0!', '#NAME?', 'Err:')):
                    out.append(f'{ws.title}!{c.coordinate}')
    return out


def run_configs(src, recalc_py, work, tag0, configs):
    fails = 0
    for sel in configs:
        wb = load_workbook(src)
        for sh, a in SEL:
            wb[sh][a] = sel
        p = os.path.join(work, f'{tag0}_{sel}.xlsx')
        wb.save(p)
        R = recalc(p, recalc_py, work)
        B = Book(R)
        E, k = expect(B, sel)
        if sel == configs[0]:
            E.update(company_block(B))
        err = errors(R)
        print(f'[{tag0} {sel}] k={k} 公式错误 {len(err)} {err[:5]}')
        fails += compare(R, E, f'{tag0} {sel}') + len(err)
        gj, bad = hedui_ok(R, f'{tag0} {sel}')
        if not str(gj).startswith('8 / 8'):
            fails += 1
        # 选了公司时，各报表上面的提示
        for sh, a in SEL:
            note = R[sh]['M3' if sh == '汇报表' else 'D3' if sh in ('月度汇报表', '收支分类报表') else 'C3' if sh == '收支报表' else 'K3'].value
            if sel == ALL:
                ok = str(note).startswith('全部公司')
            elif k == -1:
                ok = str(note).startswith('※这个公司不在')
            else:
                ok = sel in str(note)
            if not ok:
                print('   提示不对', sh, note)
                fails += 1
    return fails


SCEN_ROWS = [  # 日期, 账户, 类别, 摘要, 收入, 支出, 客户, 供应商, 对方账户, 项目
    (datetime.datetime(2026, 1, 15), '现金', '销售回款', '1月回款', 1000, None, '客户1', None, None, '主营业务'),
    (datetime.datetime(2026, 3, 10), '工行', '供应商', '3月付款', None, 400, None, '供应商1', None, '主营业务'),
    (datetime.datetime(2026, 3, 11), '农行', '办公费', '3月办公', None, 60, None, None, None, '行政'),
    (datetime.datetime(2026, 7, 1), '备用', '销售回款', '7月回款', 900, None, '客户3', None, None, '主营业务'),
    (datetime.datetime(2026, 7, 2), '备用', '内部转账', '丙转甲', None, 500, None, None, '建行', '内部调拨'),
    (datetime.datetime(2026, 7, 2), '建行', '内部转账', '收丙公司', 500, None, None, None, '备用', '内部调拨'),
    (datetime.datetime(2026, 12, 20), '中行', '工资', '12月工资', None, 700, None, None, None, '行政'),
    (datetime.datetime(2026, 7, 3), '备用4', '销售回款', '没选公司的账户', 300, None, '客户2', None, None, '主营业务'),
    (datetime.datetime(2026, 7, 4), '农商行', '内部转账', '对方账户写错', None, 80, None, None, '不存在的户', '内部调拨'),
    (datetime.datetime(2026, 7, 5), '微信', '内部转账', '只录一头（转给乙）', None, 120, None, None, '支付宝', '内部调拨'),
]


def scenario(src, recalc_py, work):
    wb = load_workbook(src)
    jc, lr = wb['基础资料'], wb['数据录入']
    jc['J8'] = '丁公司'                     # 没有账户的公司
    jc['J9'] = '甲公司'                     # 重名
    assert jc['B18'].value == '备用4'
    jc['C18'] = None                       # 备用4 没选所属公司
    r0 = 33
    while lr[f'D{r0}'].value not in (None, ''):
        r0 += 1
    for i, (d, acc, cat, memo, inc, out, cust, supp, opp, proj) in enumerate(SCEN_ROWS):
        r = r0 + i
        lr[f'B{r}'], lr[f'D{r}'], lr[f'E{r}'], lr[f'F{r}'] = d, acc, cat, memo
        lr[f'G{r}'], lr[f'H{r}'], lr[f'J{r}'], lr[f'K{r}'], lr[f'N{r}'], lr[f'O{r}'] = inc, out, cust, supp, opp, proj
    lr['C5'] = '乙公司'                     # 手改了公司（现金是甲公司的）
    p = os.path.join(work, 'scen.xlsx')
    wb.save(p)
    fails = 0
    R = recalc(p, recalc_py, work)
    lrr, jcr = R['数据录入'], R['基础资料']
    want = {
        'C5': '※「公司」跟账户的所属公司不一样',
        f'Q{r0 + 7}': '※这个账户在【基础资料】没选所属公司',
        f'Q{r0 + 8}': '※对方账户不在【基础资料】的账户档案里',
    }
    for a, w in want.items():
        got = str(lrr['Q5' if a == 'C5' else a].value)
        if not got.startswith(w):
            print('   提示不对', a, got)
            fails += 1
    for a, w in (('R8', '△还没有账户'), ('R9', '※公司名称重复了'), ('R25', '※有账户没选所属公司'), ('G18', '※所属公司没选')):
        got = str(jcr[a].value)
        if not got.startswith(w):
            print('   基础资料提示不对', a, got)
            fails += 1
    print('  场景：数据录入 Q5', lrr['Q5'].value, '|', lrr[f'Q{r0 + 7}'].value, '|', lrr[f'Q{r0 + 8}'].value)
    print('  场景：公司清单', [(jcr[f'J{r}'].value, jcr[f'K{r}'].value, jcr[f'Q{r}'].value, jcr[f'R{r}'].value) for r in range(5, 10)],
          (jcr['K25'].value, jcr['Q25'].value, jcr['R25'].value), (jcr['Q26'].value, jcr['R26'].value))
    gj, bad = hedui_ok(R, 'scen 全部公司')
    for need in ('公司清单里的红字', '没选所属公司', '流水的「公司」跟账户的所属公司不一样', '公司之间划转'):
        if not any(need in b for b in bad):
            print('   核对表应该有：', need)
            fails += 1
    fails += run_configs(p, recalc_py, work, 'scen', [ALL, '甲公司', '乙公司', '丙公司', '丁公司'])
    return fails


def main():
    src, recalc_py, work = sys.argv[1:4]
    os.makedirs(work, exist_ok=True)
    fails = run_configs(src, recalc_py, work, 'out', [ALL, '甲公司', '乙公司', '丙公司', '戊公司'])
    if '--scenario' in sys.argv:
        fails += scenario(src, recalc_py, work)
    print('全部不一样／不对的：', fails)
    sys.exit(1 if fails else 0)


if __name__ == '__main__':
    main()
