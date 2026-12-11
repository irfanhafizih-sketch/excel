"""tmodel117.py：照规则（不看公式）用 Python 算 A117 每一张新表应该是什么数，test117 拿来跟 LibreOffice 算出来的逐格比。"""
import calendar
import datetime
from decimal import Decimal, ROUND_HALF_UP

from layout117 import (TYPES, PARTY_TYPES, ACC1, ACC2, LR1, LR2, WD1, WD2, YW1, YW2, PI1, PI2, PI_ROWS, MX_N, serial)

EPOCH = datetime.datetime(1899, 12, 30)


def xr(x, n=2):
    x = float(f'{x:.15g}')
    q = Decimal(1).scaleb(-n)
    return float(Decimal(repr(x)).quantize(q, rounding=ROUND_HALF_UP))


def num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    return v if num(v) else 0


def ser(v):
    if isinstance(v, datetime.datetime):
        return (v - EPOCH).days
    if isinstance(v, datetime.date):
        return serial(v)
    return v


def from_ser(s):
    return EPOCH + datetime.timedelta(days=s)


def eomonth(s, k=0):
    d = from_ser(s)
    y, m = d.year, d.month + k
    while m > 12:
        y, m = y + 1, m - 12
    while m < 1:
        y, m = y - 1, m + 12
    return ser(datetime.datetime(y, m, calendar.monthrange(y, m)[1]))


def date_s(y, m, d):
    return ser(datetime.datetime(y, m, d))


def money(x):
    s = f'{abs(x):,.2f}'
    return ('-' if x < 0 and round(abs(x), 2) != 0 else '') + s


def wild(s):
    return any(ch in str(s) for ch in '*?~')


class Model:
    def __init__(self, data):
        self.d = data
        self.start = ser(data['start'])
        self.share = data.get('share', 0.8)
        if num(self.share) and self.share > 1:
            self.share = self.share / 100
        elif not num(self.share):
            self.share = 0
        self.year = data['report_dates'][3]
        self.accounts()
        self.items()
        self.parties()
        self.flows()
        self.biz()
        days = [f['S'] for f in self.fl if f['S'] > 0] + [b['R'] for b in self.bz if b['R'] > 0]
        self.last = max(days) if days else 0
        self.open_avail = self.avail(self.start - 1)

    # ------------------------------------------------------------------ 基础资料
    def accounts(self):
        acc = list(self.d.get('accounts', []))
        self.acc = []
        for k in range(1, ACC2 - ACC1 + 2):
            if k <= len(acc):
                n, t, o, e = acc[k - 1]
                self.acc.append(dict(k=k, name=n, type=t, open=o, en=ser(e) if e else None))
            else:
                self.acc.append(dict(k=k, name=None, type=None, open=None, en=None))
        self.acc_names = [a['name'] for a in self.acc]

    def acc_idx(self, name):
        if name in (None, ''):
            return 0
        for a in self.acc:
            if a['name'] == name:
                return a['k']
        return 0

    def items(self):
        its = list(self.d.get('profit_items', []))
        self.it = []
        cin = cout = 0
        names = []
        for i in range(PI2 - PI1 + 1):
            n, dr = its[i] if i < len(its) else (None, None)
            names.append(n)
            hint = ''
            if n not in (None, ''):
                if names.count(n) > 1:
                    hint = '※名称重复了（只认上面那一个）'
                elif dr in (None, ''):
                    hint = '※没选收入还是支出'
                elif dr not in ('收入', '支出'):
                    hint = '※收入 / 支出要从下拉选'
            first = n not in (None, '') and names.count(n) == 1
            cin += 1 if (first and dr == '收入') else 0
            cout += 1 if (first and dr == '支出') else 0
            self.it.append(dict(i=i + 1, name=n, dir=dr, W=hint, X=cin, Y=cout))

    def item_idx(self, name):
        for x in self.it:
            if x['name'] == name and name not in (None, ''):
                return x['i']
        return None

    # ------------------------------------------------------------------ 往来单位
    def parties(self):
        ps = list(self.d.get('parties', []))
        self.pt = []
        names = []
        for k in range(1, WD2 - WD1 + 2):
            p = ps[k - 1] if k <= len(ps) else {}
            n = p.get('name')
            names.append(n)
            C, Dv, E, F, G, H = (p.get(x) for x in ('type', 'ar0', 'ap0', 'agreed', 'share', 'note'))
            others = [v for v in (C, Dv, E, F, G, H) if v not in (None, '')]
            if n in (None, ''):
                hint = '※没填名称' if others else ''
            elif wild(n):
                hint = '※名称里不能有 * ? ~（汇总会认错）'
            elif names.count(n) > 1:
                hint = '※名称重复了（只认上面那一个）'
            elif Dv not in (None, '') and not num(Dv):
                hint = '※期初应收不是数字'
            elif E not in (None, '') and not num(E):
                hint = '※期初应付不是数字'
            elif N(Dv) < 0 or N(E) < 0:
                hint = '※期初填正数（他欠我们填期初应收，我们欠他填期初应付）'
            elif G not in (None, '') and (not num(G) or N(G) < 0 or N(G) > 100):
                hint = '※分成比例填 80% 或 80'
            elif C not in (None, '') and C not in PARTY_TYPES:
                hint = '△类型从下拉选（投资人、被投资方、借款人、其他）'
            elif N(Dv) > 0 and N(E) > 0:
                hint = '△期初应收、期初应付都填了（一般只填一边）'
            else:
                hint = ''
            first = 0 if (str(n or '').strip() == '' or hint.startswith('※')) else 1
            rate = (G / 100 if G > 1 else G) if num(G) else ''
            seq = len([x for x in names if x not in (None, '')]) if n not in (None, '') else ''
            self.pt.append(dict(k=k, name=n, type=C, ar0=Dv, ap0=E, agreed=F, share=G, note=H, I=hint, K=first,
                                L=rate, A=seq))
        self.ar0_tot = xr(sum(N(p['ar0']) for p in self.pt if p['K'] == 1))
        self.ap0_tot = xr(sum(N(p['ap0']) for p in self.pt if p['K'] == 1))

    def party_idx(self, name):
        """业务明细 N：名称（没有 * ? ~）在往来单位的第一个位置，而且那一行算（首个＝1）。"""
        if name in (None, '') or wild(name):
            return 0
        for p in self.pt:
            if p['name'] == name:
                return p['k'] if p['K'] == 1 else 0
        return 0

    # ------------------------------------------------------------------ 数据录入
    def flows(self):
        fs = list(self.d.get('flows', []))
        cats = dict(self.d.get('flow_cats', []))
        self.fl = []
        seq = 0
        run = {}
        for i in range(LR2 - LR1 + 1):
            f = fs[i] if i < len(fs) else {}
            B, C, Dc, F, G, M = (f.get(x) for x in ('date', 'account', 'cat', 'inc', 'exp', 'other'))
            B = ser(B) if isinstance(B, datetime.datetime) else B
            if C not in (None, ''):
                seq += 1
            k = self.acc_idx(C)
            S = int(B) if num(B) and date_s(2000, 1, 1) <= B <= date_s(2100, 12, 31) else 0
            T = xr(N(F) - N(G)) if (k and S) else 0
            L = '' if Dc in (None, '') else cats.get(Dc, '')
            # 原来的 H：账户期初（第一个同名的）＋到这一行为止同一账户的收入－支出
            if C in (None, ''):
                H = ''
            else:
                key = C
                run[key] = run.get(key, 0) + N(F) - N(G)
                H = xr(N(self.acc[k - 1]['open']) + run[key]) if k else ''
            K = '' if not num(B) else from_ser(B).year * 100 + from_ser(B).month
            if C in (None, ''):
                P = ''
            elif k == 0:
                P = '※这个账户不在【基础资料】的账户档案里'
            elif B in (None, ''):
                P = '※没填日期，这一笔不会进任何月份的报表'
            elif not num(B):
                P = '※日期是文本不是日期（像 2026.6.28 这种），按日期取数的报表全会漏掉这一笔'
            elif F not in (None, '') and G not in (None, ''):
                P = '※收入和支出不能同时填'
            elif N(F) == 0 and N(G) == 0:
                P = '※收入和支出都没填'
            elif N(F) < 0 or N(G) < 0:
                P = '※金额不能填负数，方向反了就换一列填'
            elif Dc in (None, ''):
                P = '※没填收支类别，分类报表会漏掉这一笔'
            elif Dc not in cats:
                P = '※收支类别不在【基础资料】的清单里'
            elif L == '内部转账' and M in (None, ''):
                P = '△内部转账要在「对方账户」写上另一头'
            elif L == '内部转账' and M == C:
                P = '※对方账户跟本账户是同一个'
            elif L != '内部转账' and M not in (None, ''):
                P = '△填了对方账户，但类别不是内部转账'
            elif from_ser(B).year != self.year:
                P = '△不是管理年度的单据，按月的三张报表里看不到'
            elif num(H) and H < 0:
                P = '△这一笔之后该账户余额成负数了，核一下'
            else:
                P = ''
            self.fl.append(dict(row=LR1 + i, A=seq if C not in (None, '') else '', B=B, C=C, D=Dc, F=F, G=G, L=L,
                                H=H, K=K, P=P, R=k, S=S, T=T, M=M))

    # ------------------------------------------------------------------ 业务明细
    def biz(self):
        bs = list(self.d.get('biz', []))
        self.bz = []
        for i in range(YW2 - YW1 + 1):
            b = bs[i] if i < len(bs) else {}
            B, C, Dp, E, Fa, G, H, I, J = (b.get(x) for x in ('date', 'type', 'party', 'item', 'amount', 'interest',
                                                              'their', 'memo', 'note'))
            B = ser(B) if isinstance(B, datetime.datetime) else B
            M = TYPES.index(C) + 1 if C in TYPES else 0
            Nn = self.party_idx(Dp)
            if Nn:
                rate = self.pt[Nn - 1]['L']
                rate = self.share if rate == '' else rate
            else:
                rate = self.share
            if Fa is not None:
                F = Fa
            elif C == '项目利润' and num(H):
                F = xr(H * rate)
            else:
                F = ''
            Oo = 0
            if M >= 8 and E not in (None, ''):
                ii = self.item_idx(E)
                if ii and self.it[ii - 1]['dir'] == ('收入' if M == 8 else '支出'):
                    Oo = ii
            P = F if num(F) else 0
            Q = G if num(G) else 0
            blank = all(v in (None, '') for v in (B, C, Dp, E, G, H, I, J)) and (F in (None, '') or N(F) == 0)
            need = (1 <= M <= 4) or M == 7
            if blank:
                K = ''
            elif B in (None, ''):
                K = '※没填日期'
            elif not num(B):
                K = '※日期是文字不是日期（像 2026.12.3 这种），改成 2026/12/3'
            elif B < date_s(2000, 1, 1) or B > date_s(2100, 12, 31):
                K = '※日期不对'
            elif B < self.start:
                K = '※早于账簿启用日期，不算（开账以前的放到【往来单位】的期初）'
            elif C in (None, ''):
                K = '※没选类型'
            elif M == 0:
                K = '※类型要从下拉里选'
            elif need and Dp in (None, ''):
                K = '※这个类型要选往来对象'
            elif need and Nn == 0:
                K = '※往来对象不在【往来单位】表里（先去加上）'
            elif F not in (None, '') and not num(F):
                K = '※金额不是数字'
            elif N(F) < 0:
                K = '※金额填正数（方向看类型）'
            elif G not in (None, '') and not num(G):
                K = '※利息不是数字'
            elif N(G) < 0:
                K = '※利息填正数'
            elif N(G) != 0 and M not in (2, 4):
                K = '※只有「收回」「归还」可以填利息（单独收付利息选「利息收入」「利息支出」）'
            elif N(F) == 0 and N(G) == 0:
                K = '※项目利润没填金额（或者填对方利润）' if M == 7 else '※金额没填'
            elif Dp not in (None, '') and Nn == 0:
                K = '△往来对象不在【往来单位】表里（这一笔照算，往来里看不到）'
            elif M >= 8 and E in (None, ''):
                K = '△没选收支项目，利润表算在「未分项」'
            elif M >= 8 and Oo == 0:
                ii = self.item_idx(E)
                K = ('△收支项目不在【基础资料】利润项目里，利润表算在「未分项」' if ii is None else
                     '△收支项目是' + str(self.it[ii - 1]['dir'] or '') + '类的，跟类型对不上，利润表算在「未分项」')
            elif M < 8 and E not in (None, ''):
                K = '△这个类型不用选收支项目（只有经营收入、经营支出用）'
            elif H not in (None, '') and M != 7:
                K = '△只有「项目利润」才用填对方利润'
            elif M == 7 and num(H) and abs(N(F) - xr(H * rate)) >= 0.005:
                K = '△金额跟对方利润×分成比例对不上（照金额算）'
            else:
                K = ''
            Rr = int(B) if (num(B) and M > 0 and not K.startswith('※')) else 0
            ch = lambda vals: vals[M - 1] if Rr else 0
            row = dict(row=YW1 + i, A=(i + 1) if B not in (None, '') else '', B=B, C=C, D=Dp, E=E, F=F, G=G, H=H,
                       I=I, J=J, K=K, M=M, N=Nn, O=Oo, P=P, Q=Q, R=Rr,
                       S=ch([P, -P, 0, 0, 0, 0, P, 0, 0]), T=ch([0, 0, P, -P, 0, 0, 0, 0, 0]),
                       U=ch([0, Q, 0, 0, P, 0, P, P, 0]), V=ch([0, 0, 0, Q, 0, P, 0, 0, P]),
                       X=ch([0, Q, 0, 0, P, 0, 0, 0, 0]), Y=ch([0, 0, 0, Q, 0, P, 0, 0, 0]))
            row['Z'] = (from_ser(B).year * 100 + from_ser(B).month) if Rr else 0
            row['AA'] = Rr * 10000 + i + 1 if (Rr and Nn) else 0
            self.bz.append(row)

    # ------------------------------------------------------------------ 共用的数
    def acc_open_upto(self, x):
        lim = max(x, self.start)
        return sum(N(a['open']) for a in self.acc if a['name'] not in (None, '') and (a['en'] is None or a['en'] <= lim))

    def acc_bal(self, x):
        return self.acc_open_upto(x) + sum(f['T'] for f in self.fl if 0 < f['S'] <= x)

    def acc_bal_k(self, k, x):
        a = self.acc[k - 1]
        o = N(a['open']) if (a['en'] is None or a['en'] <= max(x, self.start)) else 0
        return o + sum(f['T'] for f in self.fl if f['R'] == k and 0 < f['S'] <= x)

    def ar(self, x):
        return self.ar0_tot + sum(b['S'] for b in self.bz if 0 < b['R'] <= x)

    def ap(self, x):
        return self.ap0_tot + sum(b['T'] for b in self.bz if 0 < b['R'] <= x)

    def avail(self, x):
        return xr(self.acc_bal(x) + self.ar(x) - self.ap(x))

    def cum(self, x):
        return xr(sum(b['U'] for b in self.bz if 0 < b['R'] <= x) - sum(b['V'] for b in self.bz if 0 < b['R'] <= x))

    def day_type(self, t, x):
        return sum(b['P'] for b in self.bz if b['M'] == t and b['R'] == x)

    def day_pl(self, x):
        return xr(sum(b['U'] for b in self.bz if b['R'] == x) - sum(b['V'] for b in self.bz if b['R'] == x))

    def sel_day(self, v):
        if v in (None, ''):
            return self.last if self.last > 0 else self.start
        return int(ser(v))

    def month_helpers(self, v):
        s = self.sel_day(v)
        d = from_ser(s)
        ms = date_s(d.year, d.month, 1)
        first = max(ms, self.start)
        lastd = min(eomonth(ms), self.last)
        n = max(0, lastd - first + 1)
        return ms, first, lastd, n

    # ------------------------------------------------------------------ 每日账簿
    def meiri(self, v):
        from layout117 import RZ1, RZ_T
        ms, first, lastd, n = self.month_helpers(v)
        out = {}
        dim = calendar.monthrange(from_ser(ms).year, from_ser(ms).month)[1]
        out['C3'] = '看 ' + f'{from_ser(ms).year}年{from_ser(ms).month}月' + '（空着＝最后一笔记录的那个月）'
        prevL = None
        prev_show = False
        for i in range(1, 32):
            r = RZ1 + i - 1
            A = ms + i - 1 if i <= dim else ''
            show = num(A) and first <= A <= lastd
            out[f'A{r}'] = A
            if not show:
                for c in 'BCDEFGHIJKLMNOPQR':
                    out[f'{c}{r}'] = ''
                out[f'S{r}'] = '' if A == '' else ('开账以前' if A < self.start else '')
                prev_show = False
                continue
            B = xr(sum(N(f['F']) for f in self.fl if f['S'] == A and f['R'] > 0 and f['L'] != '内部转账'))
            C = xr(sum(N(f['G']) for f in self.fl if f['S'] == A and f['R'] > 0 and f['L'] != '内部转账'))
            Dd = xr(self.acc_bal(A))
            H = xr(self.ar(A))
            K = xr(self.ap(A))
            L = xr(Dd + H - K)
            M = prevL if prev_show else self.avail(A - 1)
            Nn = xr(sum(b['U'] for b in self.bz if b['R'] == A))
            O = xr(sum(b['V'] for b in self.bz if b['R'] == A))
            P = xr(Nn - O)
            Q = xr(L - M - P)
            vals = dict(B=B, C=C, D=Dd, E=xr(self.day_type(1, A)), F=xr(self.day_type(7, A)), G=xr(self.day_type(2, A)),
                        H=H, I=xr(self.day_type(3, A)), J=xr(self.day_type(4, A)), K=K, L=L, M=M, N=Nn, O=O, P=P,
                        Q=Q, R=self.cum(A))
            for c, x in vals.items():
                out[f'{c}{r}'] = x
            out[f'S{r}'] = '✓ 平' if abs(Q) < 0.005 else '※ 不平，差 ' + money(Q)
            prevL, prev_show = L, True
        t = RZ_T
        rows = [RZ1 + i for i in range(31)]
        if n == 0:
            for c in 'BCDEFGHIJKLMNOPQRS':
                out[f'{c}{t}'] = ''
            out['G3'] = ''
            out['J3'] = ''
        else:
            for c in 'BCEFGIJNOPQ':
                out[f'{c}{t}'] = xr(sum(N(out[f'{c}{r}']) for r in rows))
            out[f'D{t}'] = xr(self.acc_bal(lastd))
            out[f'H{t}'] = xr(self.ar(lastd))
            out[f'K{t}'] = xr(self.ap(lastd))
            out[f'L{t}'] = xr(out[f'D{t}'] + out[f'H{t}'] - out[f'K{t}'])
            out[f'M{t}'] = self.avail(first - 1)
            out[f'R{t}'] = self.cum(lastd)
            bad = sum(1 for r in rows if str(out[f'S{r}']).startswith('※'))
            out[f'S{t}'] = '✓ 本月每天都平' if bad == 0 else f'※ 有 {bad} 天不平'
            out['G3'] = out[f'P{t}']
            out['J3'] = out[f'L{t}']
        out['M3'] = sum(1 for r in rows if str(out[f'S{r}']).startswith('※'))
        return out

    # ------------------------------------------------------------------ 流水汇总
    def liushui(self, v):
        from layout117 import LS1, LS2, LS_T, LS_X1, LS_C0
        from openpyxl.utils import get_column_letter as CL
        ms, first, lastd, n = self.month_helpers(v)
        dim = calendar.monthrange(from_ser(ms).year, from_ser(ms).month)[1]
        out = {'C3': '看 ' + f'{from_ser(ms).year}年{from_ser(ms).month}月' + '（空着＝最后一笔记录的那个月）'}
        tot = [CL(LS_C0 + 93), CL(LS_C0 + 94), CL(LS_C0 + 95)]
        flag = {}
        days = {}
        for i in range(1, 32):
            c = LS_C0 + 3 * (i - 1)
            a = CL(c)
            dd = ms + i - 1 if i <= dim else ''
            days[i] = dd
            flag[i] = 1 if (num(dd) and first <= dd <= lastd) else 0
            out[f'{a}5'] = dd
            out[f'{a}4'] = flag[i]
        for r in range(LS1, LS2 + 1):
            k = r - LS1 + 1
            name = self.acc[k - 1]['name']
            A = name if name not in (None, '') else ''
            out[f'A{r}'] = A
            out[f'B{r}'] = '' if (A == '' or n == 0) else xr(self.acc_bal_k(k, first - 1))
            sin = sout = 0
            for i in range(1, 32):
                c = LS_C0 + 3 * (i - 1)
                a, b, cc = CL(c), CL(c + 1), CL(c + 2)
                if A == '' or flag[i] != 1:
                    out[f'{a}{r}'] = out[f'{b}{r}'] = out[f'{cc}{r}'] = ''
                    continue
                dd = days[i]
                x = xr(sum(N(f['F']) for f in self.fl if f['R'] == k and f['S'] == dd))
                y = xr(sum(N(f['G']) for f in self.fl if f['R'] == k and f['S'] == dd))
                out[f'{a}{r}'], out[f'{b}{r}'] = x, y
                out[f'{cc}{r}'] = xr(self.acc_bal_k(k, dd))
                sin += x
                sout += y
            out[f'{tot[0]}{r}'] = '' if A == '' else xr(sin)
            out[f'{tot[1]}{r}'] = '' if A == '' else xr(sout)
            out[f'{tot[2]}{r}'] = '' if (A == '' or n == 0) else xr(self.acc_bal_k(k, lastd))
        t = LS_T
        rows = range(LS1, LS2 + 1)
        out[f'B{t}'] = '' if n == 0 else xr(sum(N(out[f'B{r}']) for r in rows))
        for i in range(1, 32):
            c = LS_C0 + 3 * (i - 1)
            for col in (CL(c), CL(c + 1), CL(c + 2)):
                out[f'{col}{t}'] = '' if flag[i] != 1 else xr(sum(N(out[f'{col}{r}']) for r in rows))
        for col in tot:
            out[f'{col}{t}'] = '' if n == 0 else xr(sum(N(out[f'{col}{r}']) for r in rows))
        x = {kk: LS_X1 + j for j, kk in enumerate(['ar', 'ap', 'avail', 'prev', 'pl', 'diff', 'cum'])}
        z = n == 0
        out[f'B{x["ar"]}'] = '' if z else xr(self.ar(first - 1))
        out[f'B{x["ap"]}'] = '' if z else xr(self.ap(first - 1))
        out[f'B{x["avail"]}'] = '' if z else xr(out[f'B{t}'] + out[f'B{x["ar"]}'] - out[f'B{x["ap"]}'])
        out[f'B{x["cum"]}'] = '' if z else self.cum(first - 1)
        sums = {kk: [0, 0] for kk in ('ar', 'ap', 'pl')}
        diffs = 0
        prev_av = None
        for i in range(1, 32):
            c = LS_C0 + 3 * (i - 1)
            a, b, cc = CL(c), CL(c + 1), CL(c + 2)
            dd = days[i]
            if flag[i] != 1:
                for kk in x:
                    for col in (a, b, cc):
                        if (kk in ('ar', 'ap', 'pl')) or col == cc:
                            out[f'{col}{x[kk]}'] = ''
                continue
            v_ar = (xr(self.day_type(2, dd)), xr(self.day_type(1, dd) + self.day_type(7, dd)), xr(self.ar(dd)))
            v_ap = (xr(self.day_type(3, dd)), xr(self.day_type(4, dd)), xr(self.ap(dd)))
            inc = xr(sum(bb['U'] for bb in self.bz if bb['R'] == dd))
            exp = xr(sum(bb['V'] for bb in self.bz if bb['R'] == dd))
            av = xr(out[f'{cc}{t}'] + v_ar[2] - v_ap[2])
            prv = out[f'B{x["avail"]}'] if i == 1 else (prev_av if flag[i - 1] == 1 else out[f'B{x["avail"]}'])
            pl = xr(inc - exp)
            df = xr(av - prv - pl)
            out[f'{a}{x["ar"]}'], out[f'{b}{x["ar"]}'], out[f'{cc}{x["ar"]}'] = v_ar
            out[f'{a}{x["ap"]}'], out[f'{b}{x["ap"]}'], out[f'{cc}{x["ap"]}'] = v_ap
            out[f'{cc}{x["avail"]}'] = av
            out[f'{cc}{x["prev"]}'] = prv
            out[f'{a}{x["pl"]}'], out[f'{b}{x["pl"]}'], out[f'{cc}{x["pl"]}'] = inc, exp, pl
            out[f'{cc}{x["diff"]}'] = df
            out[f'{cc}{x["cum"]}'] = self.cum(dd)
            sums['ar'][0] += v_ar[0]; sums['ar'][1] += v_ar[1]
            sums['ap'][0] += v_ap[0]; sums['ap'][1] += v_ap[1]
            sums['pl'][0] += inc; sums['pl'][1] += exp
            diffs += df
            prev_av = av
        for kk in ('ar', 'ap', 'pl'):
            out[f'{tot[0]}{x[kk]}'] = '' if z else xr(sums[kk][0])
            out[f'{tot[1]}{x[kk]}'] = '' if z else xr(sums[kk][1])
        ends = {'ar': lambda: xr(self.ar(lastd)), 'ap': lambda: xr(self.ap(lastd)),
                'avail': lambda: xr(out[f'{tot[2]}{t}'] + out[f'{tot[2]}{x["ar"]}'] - out[f'{tot[2]}{x["ap"]}']),
                'prev': lambda: out[f'B{x["avail"]}'], 'pl': lambda: xr(out[f'{tot[0]}{x["pl"]}'] - out[f'{tot[1]}{x["pl"]}']),
                'diff': lambda: xr(diffs), 'cum': lambda: self.cum(lastd)}
        for kk in ('ar', 'ap', 'avail', 'prev', 'pl', 'diff', 'cum'):
            out[f'{tot[2]}{x[kk]}'] = '' if z else ends[kk]()
        return out

    # ------------------------------------------------------------------ 往来款台账
    def taizhang(self, v):
        from layout117 import WL1, WL_T
        x = self.sel_day(v)
        out = {'C3': '算到 ' + f'{from_ser(x).year}年{from_ser(x).month}月{from_ser(x).day}日' + '（空着＝最后一笔记录那天）'}
        tots = {c: 0 for c in 'DEFGHIJKLMNOPQ'}
        maxR = 0
        cnt = {'他欠我们': 0, '我们欠他': 0}
        for p in self.pt:
            r = WL1 + p['k'] - 1
            k = p['k']
            nm = p['name'] if p['name'] not in (None, '') else ''
            if nm == '':
                for c in 'ABCDEFGHIJKLMNOPQRS':
                    out[f'{c}{r}'] = ''
                continue
            out[f'A{r}'] = k
            out[f'B{r}'] = nm
            out[f'C{r}'] = '' if p['type'] is None else str(p['type'])
            if p['K'] != 1:
                for c in 'DEFGHIJKLMNOPQR':
                    out[f'{c}{r}'] = ''
                out[f'S{r}'] = '※名称重复或者不能用（这一行不算）'
                continue
            rows = [b for b in self.bz if b['N'] == k and 0 < b['R'] <= x]
            sm = lambda t: xr(sum(b['P'] for b in rows if b['M'] == t))
            Dv = xr(N(p['ar0']))
            E, F, G, J, K = sm(1), sm(7), sm(2), sm(3), sm(4)
            H = xr(Dv + E + F - G)
            I = xr(N(p['ap0']))
            L = xr(I + J - K)
            M = xr(H - L)
            Nn = xr(sum(b['X'] for b in rows))
            O = xr(sum(b['Y'] for b in rows))
            P = '' if N(p['agreed']) == 0 else xr(p['agreed'])
            Q = '' if P == '' else xr(P - I - J)
            mx = max([b['R'] for b in rows], default=0)
            Rr = '' if mx == 0 else mx
            if abs(H) < 0.005 and abs(L) < 0.005:
                S = '没有往来' if Rr == '' else '已结清'
            elif M >= 0.005:
                S = '他欠我们'
            elif M <= -0.005:
                S = '我们欠他'
            else:
                S = '应收、应付相抵'
            vals = dict(D=Dv, E=E, F=F, G=G, H=H, I=I, J=J, K=K, L=L, M=M, N=Nn, O=O, P=P, Q=Q, R=Rr, S=S)
            for c, val in vals.items():
                out[f'{c}{r}'] = val
            for c in tots:
                tots[c] += N(vals[c])
            maxR = max(maxR, N(Rr))
            if S in cnt:
                cnt[S] += 1
        for c in tots:
            out[f'{c}{WL_T}'] = xr(tots[c])
        out[f'R{WL_T}'] = '' if maxR == 0 else maxR
        out[f'S{WL_T}'] = f'欠我们 {cnt["他欠我们"]} 个，我们欠 {cnt["我们欠他"]} 个'
        return out

    # ------------------------------------------------------------------ 往来明细
    def mingxi(self, party, d_from, d_to):
        from layout117 import MX_T, MX_B, MX1
        if party in (None, '') or str(party).strip() == '':
            k = next((p['k'] for p in self.pt if p['K'] == 1), 0)
        else:
            k = 0
            for p in self.pt:
                if p['name'] == str(party).strip():
                    k = p['k'] if p['K'] == 1 else 0
                    break
        y = int(ser(d_from)) if d_from not in (None, '') else self.start
        z = int(ser(d_to)) if d_to not in (None, '') else max(self.last, y)
        out = {}
        ents = sorted([b for b in self.bz if k and b['N'] == k and b['AA'] and y * 10000 <= b['AA'] < (z + 1) * 10000],
                      key=lambda b: b['AA'])
        cnt = len(ents)
        if k == 0:
            out['G3'] = '※没有这个往来对象（先去【往来单位】加上）'
        else:
            fs = lambda s: f'{from_ser(s).year}/{from_ser(s).month}/{from_ser(s).day}'
            out['G3'] = (f'【{self.pt[k - 1]["name"]}】{fs(y)} ～ {fs(z)}' +
                         (f'　※只列了前 {MX_N} 笔，起止日期分段看' if cnt > MX_N else ''))
        t, b0 = MX_T, MX_B
        if k == 0:
            for c in 'DEFGHIJK':
                out[f'{c}{t}'] = ''
            for c in 'IJK':
                out[f'{c}{b0}'] = ''
            for j in range(MX_N):
                for c in 'ABCDEFGHIJKL':
                    out[f'{c}{MX1 + j}'] = ''
            return out
        per = [bb for bb in self.bz if bb['N'] == k and bb['R'] and y <= bb['R'] <= z]
        before = [bb for bb in self.bz if bb['N'] == k and 0 < bb['R'] < y]
        p = self.pt[k - 1]
        I0 = xr(N(p['ar0']) + sum(bb['S'] for bb in before))
        J0 = xr(N(p['ap0']) + sum(bb['T'] for bb in before))
        out[f'I{b0}'], out[f'J{b0}'], out[f'K{b0}'] = I0, J0, xr(I0 - J0)
        Dt = xr(sum(bb['S'] for bb in per if bb['S'] > 0))
        Et = xr(-sum(bb['S'] for bb in per if bb['S'] < 0))
        Ft = xr(sum(bb['T'] for bb in per if bb['T'] > 0))
        Gt = xr(-sum(bb['T'] for bb in per if bb['T'] < 0))
        Ht = xr(sum(bb['X'] for bb in per) - sum(bb['Y'] for bb in per))
        out[f'D{t}'], out[f'E{t}'], out[f'F{t}'], out[f'G{t}'], out[f'H{t}'] = Dt, Et, Ft, Gt, Ht
        out[f'I{t}'] = xr(I0 + Dt - Et)
        out[f'J{t}'] = xr(J0 + Ft - Gt)
        out[f'K{t}'] = xr(out[f'I{t}'] - out[f'J{t}'])
        pi, pj = I0, J0
        for j in range(MX_N):
            r = MX1 + j
            if j >= cnt:
                for c in 'ABCDEFGHIJKL':
                    out[f'{c}{r}'] = ''
                continue
            bb = ents[j]
            Dv, Ev = max(0, bb['S']), max(0, -bb['S'])
            Fv, Gv = max(0, bb['T']), max(0, -bb['T'])
            pi = xr(pi + Dv - Ev)
            pj = xr(pj + Fv - Gv)
            out.update({f'A{r}': bb['B'], f'B{r}': str(bb['C'] or ''), f'C{r}': '' if bb['I'] is None else str(bb['I']),
                        f'D{r}': Dv, f'E{r}': Ev, f'F{r}': Fv, f'G{r}': Gv, f'H{r}': xr(bb['X'] - bb['Y']),
                        f'I{r}': pi, f'J{r}': pj, f'K{r}': xr(pi - pj),
                        f'L{r}': '' if bb['J'] is None else str(bb['J'])})
        return out

    # ------------------------------------------------------------------ 利润表
    def month_ok(self, ms):
        st = self.start
        return self.last > 0 and eomonth(ms) >= st and ms <= self.last

    def lirun(self, year_v):
        from layout117 import LB1, LB2_0
        from openpyxl.utils import get_column_letter as CL
        y = int(year_v) if num(year_v) else self.year
        out = {'C3': f'看 {y} 年（空着＝【基础资料】的管理年度）'}
        tot = {c: 0 for c in 'BCDEFGHIKLMNS'}
        shown = 0
        mon = {}
        for m in range(1, 13):
            r = LB1 + m - 1
            ms = date_s(y, m, 1)
            bd = min(eomonth(ms), self.last)
            ok = self.month_ok(ms)
            fd = max(ms, self.start)
            ym = y * 100 + m
            out[f'A{r}'] = ms
            if not ok:
                for c in 'BCDEFGHIJKLMNOPQRST':
                    out[f'{c}{r}'] = ''
                mon[m] = None
                continue
            shown += 1
            rows = [b for b in self.bz if b['Z'] == ym]
            sm = lambda t: xr(sum(b['P'] for b in rows if b['M'] == t))
            B = xr(sum(b['X'] for b in rows))
            C, Dd = sm(7), sm(8)
            E = xr(B + C + Dd)
            F = xr(sum(b['Y'] for b in rows))
            G = sm(9)
            H = xr(F + G)
            I = xr(E - H)
            O = xr(self.acc_bal(bd))
            P = xr(self.ar(bd))
            Q = xr(self.ap(bd))
            Rr = xr(O + P - Q)
            S = xr(Rr - self.avail(fd - 1) - I)
            vals = dict(B=B, C=C, D=Dd, E=E, F=F, G=G, H=H, I=I, J=self.cum(bd), K=sm(1), L=sm(2), M=sm(3), N=sm(4),
                        O=O, P=P, Q=Q, R=Rr, S=S, T='※ 有对不上的天（去【每日账簿】看这个月）' if abs(S) >= 0.005 else '')
            for c, val in vals.items():
                out[f'{c}{r}'] = val
            for c in tot:
                tot[c] += vals[c]
            mon[m] = vals
        t = LB1 + 12
        if shown == 0:
            for c in 'BCDEFGHIJKLMNOPQRST':
                out[f'{c}{t}'] = ''
        else:
            for c in tot:
                out[f'{c}{t}'] = xr(tot[c])
            bd = min(date_s(y, 12, 31), self.last)
            out[f'J{t}'] = self.cum(bd)
            out[f'O{t}'] = xr(self.acc_bal(bd))
            out[f'P{t}'] = xr(self.ar(bd))
            out[f'Q{t}'] = xr(self.ap(bd))
            out[f'R{t}'] = xr(out[f'O{t}'] + out[f'P{t}'] - out[f'Q{t}'])
            bad = sum(1 for m in range(1, 13) if str(out[f'T{LB1 + m - 1}']).startswith('※'))
            out[f'T{t}'] = '✓ 每个月都平' if bad == 0 else f'※ 有 {bad} 个月对不上'
        # ② 按项目
        h = LB2_0 + 1
        rr = h + 1
        layout = []
        layout.append((rr, 'link', 'B')); rr += 1
        layout.append((rr, 'link', 'C')); rr += 1
        inc_rows = list(range(rr, rr + PI_ROWS)); rr += PI_ROWS
        inc_rest = rr; rr += 1
        layout.append((rr, 'link', 'E')); rr += 1
        layout.append((rr, 'link', 'F')); rr += 1
        exp_rows = list(range(rr, rr + PI_ROWS)); rr += PI_ROWS
        exp_rest = rr; rr += 1
        layout.append((rr, 'link', 'H')); rr += 1
        layout.append((rr, 'link', 'I')); rr += 1
        for r, _, src in layout:
            for m in range(1, 13):
                out[f'{CL(m + 1)}{r}'] = '' if mon[m] is None else mon[m][src]
            out[f'N{r}'] = '' if shown == 0 else out[f'{src}{t}']
        for kind, rlist, rest, tcode, key, src in (('经营收入', inc_rows, inc_rest, 8, 'X', 'D'),
                                                   ('经营支出', exp_rows, exp_rest, 9, 'Y', 'G')):
            listed = {m: 0 for m in range(1, 13)}
            for j, r in enumerate(rlist):
                idx = next((it['i'] for it in self.it if it[key] == j + 1), 0)
                out[f'A{r}'] = '' if idx == 0 else f'{kind} · {self.it[idx - 1]["name"]}'
                rowsum = 0
                for m in range(1, 13):
                    if idx == 0 or mon[m] is None:
                        out[f'{CL(m + 1)}{r}'] = ''
                        continue
                    val = xr(sum(b['P'] for b in self.bz if b['M'] == tcode and b['O'] == idx and b['Z'] == y * 100 + m))
                    out[f'{CL(m + 1)}{r}'] = val
                    listed[m] += val
                    rowsum += val
                out[f'N{r}'] = '' if (idx == 0 or shown == 0) else xr(rowsum)
            restsum = 0
            for m in range(1, 13):
                if mon[m] is None:
                    out[f'{CL(m + 1)}{rest}'] = ''
                else:
                    val = xr(mon[m][src] - listed[m])
                    out[f'{CL(m + 1)}{rest}'] = val
                    restsum += val
            out[f'N{rest}'] = '' if shown == 0 else xr(restsum)
        return out

    # ------------------------------------------------------------------ 首页
    def home(self, v):
        d = self.sel_day(v)
        show = self.last > 0 and d >= self.start
        out = {'C3': '看 ' + f'{from_ser(d).year}年{from_ser(d).month}月{from_ser(d).day}日' + '（空着＝最后一笔记录那天）',
               'A1': (self.d.get('company') + ' · 资金台帐 · 首页') if self.d.get('company') else '资金台帐 · 首页'}
        if not show:
            for c in 'ABCDEFG':
                out[f'{c}7'] = ''
                out[f'{c}11'] = ''
            out['H7'] = '开账以前' if d < self.start else ''
            out['H11'] = ''
        else:
            A = xr(self.acc_bal(d)); B = xr(self.ar(d)); C = xr(self.ap(d)); Dd = xr(A + B - C)
            E = self.avail(d - 1); F = self.day_pl(d); G = xr(Dd - E - F)
            out.update({'A7': A, 'B7': B, 'C7': C, 'D7': Dd, 'E7': E, 'F7': F, 'G7': G,
                        'H7': '✓ 平' if abs(G) < 0.005 else '※ 不平'})
            dt = from_ser(d)
            ms, ys = date_s(dt.year, dt.month, 1), date_s(dt.year, 1, 1)
            rng = lambda a: xr(sum(b['U'] for b in self.bz if b['R'] and a <= b['R'] <= d) -
                               sum(b['V'] for b in self.bz if b['R'] and a <= b['R'] <= d))
            Dc = self.cum(d)
            out.update({'A11': F, 'B11': rng(ms), 'C11': rng(ys), 'D11': Dc, 'E11': self.open_avail,
                        'F11': xr(self.open_avail + Dc), 'G11': Dd})
            out['H11'] = xr(Dd - out['F11'])
        bz_red = sum(1 for b in self.bz if str(b['K']).startswith('※'))
        bz_amb = sum(1 for b in self.bz if str(b['K']).startswith('△'))
        fl_red = sum(1 for f in self.fl if str(f['P']).startswith('※'))
        fl_amb = sum(1 for f in self.fl if str(f['P']).startswith('△'))
        pt_red = sum(1 for p in self.pt if str(p['I']).startswith('※'))
        jc_red = sum(1 for a in self.acc_hints() if str(a).startswith('※')) + sum(
            1 for it in self.it if str(it['W']).startswith('※'))
        yr = from_ser(d).year
        diffs = []
        for m in range(1, 13):
            ms = date_s(yr, m, 1)
            col = chr(ord('B') + m - 1)
            if not self.month_ok(ms):
                out[f'{col}24'] = out[f'{col}25'] = ''
                continue
            bd = min(eomonth(ms), self.last)
            fd = max(ms, self.start)
            pl = xr(sum(b['U'] for b in self.bz if b['Z'] == yr * 100 + m) - sum(b['V'] for b in self.bz if b['Z'] == yr * 100 + m))
            out[f'{col}25'] = pl
            out[f'{col}24'] = xr(self.avail(bd) - self.avail(fd - 1) - pl)
            diffs.append(out[f'{col}24'])
        out.update({'C14': bz_red, 'C15': bz_amb, 'C16': fl_red, 'C17': fl_amb, 'C18': pt_red, 'C19': jc_red,
                    'C20': sum(1 for x in diffs if x != 0)})
        return out

    # ------------------------------------------------------------------ 基础资料（账户核对、参数）
    def acc_hints(self):
        out = []
        names = [a['name'] for a in self.acc]
        for a in self.acc:
            n = a['name']
            if n in (None, ''):
                out.append('')
                continue
            if names.count(n) > 1:
                out.append('※账户名称重复了，后面按名字取数会串')
            elif a['open'] in (None, ''):
                out.append('※期初余额没填（没有就填 0）')
            elif a['en'] is not None and any(f['C'] == n and num(f['B']) and f['B'] < a['en'] for f in self.fl):
                out.append('※有流水的日期早于启用日期，请检查启用日期或流水日期')
            elif N(a['open']) != 0 and a['en'] is not None and a['en'] > self.start:
                out.append('△账簿启用以后才开的账户：期初余额填 0，钱进来记一笔流水（不然每日账簿那天对不上）')
            else:
                out.append('')
        return out

    def template_huibao2(self, day):
        """原来【汇报表】② 某一天每个账户的本日余额（按账户名称取数）。"""
        out = {}
        dd = int(ser(day))
        for i, a in enumerate(self.acc):
            n = a['name']
            if n in (None, ''):
                out[i] = ''
                continue
            o = sum(N(x['open']) for x in self.acc if x['name'] == n and (x['en'] is None or x['en'] <= dd))
            f_before = sum(N(f['F']) - N(f['G']) for f in self.fl if f['C'] == n and num(f['B']) and f['B'] < dd)
            f_today = sum(N(f['F']) - N(f['G']) for f in self.fl if f['C'] == n and num(f['B']) and f['B'] == dd)
            out[i] = xr(xr(o + f_before) + f_today)
        return out
