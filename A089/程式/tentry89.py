"""Independent Python model of the A089 entry book (第四版): from the typed cells only (tdata89.book / migrate89.load) it works out
every default (light green), helper column, running balance, dashboard and the 实时自动库存 by the rules written in CLAUDE.md,
without the entry book's formulas. E(cells, used, today).run() → .v = {sheet: {(row, col): value}} (typed and worked out, the cells
the report book reads), .x = {sheet: {(row, col): value}} (every worked-out cell, compared with LibreOffice by tview89)."""
import datetime as dt
import re
from layout89 import *

EPOCH = dt.datetime(1899, 12, 30)


def serial(v):
    if isinstance(v, dt.datetime):
        return (v - EPOCH).total_seconds() / 86400
    if isinstance(v, dt.date):
        return (dt.datetime(v.year, v.month, v.day) - EPOCH).days
    if isinstance(v, dt.time):
        return (v.hour * 3600 + v.minute * 60 + v.second) / 86400
    return v


def isnum(v):
    v = serial(v)
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    v = serial(v)
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0


def xtext(v):
    """Excel v&"" """
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'TRUE' if v else 'FALSE'
    v = serial(v)
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return ('%.15g' % v)
    if isinstance(v, int):
        return str(v)
    return str(v)


def trim(v):
    return re.sub(' +', ' ', xtext(v).strip(' '))


def eqi(a, b):
    return a.lower() == b.lower()


def xround(x, n=2):
    from decimal import Decimal, ROUND_HALF_UP
    x = float(x)
    if x == 0:
        return 0.0
    d = Decimal(repr(float('%.15g' % x)))
    return float(d.quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def pct(v, default=0.0):
    v = serial(v)
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return v / 100 if v >= 1 else float(v)
    return default


def date_of(y, m, d):
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    return (dt.datetime(y, m, 1) - EPOCH).days + d - 1


def ymd(day):
    d = EPOCH + dt.timedelta(days=int(day))
    return d.year, d.month


def eomonth(day, months):
    y, m = ymd(day)
    return date_of(y, m + months + 1, 0)


def dday(v):
    v = serial(v)
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 36526 <= v < 73051:
        return int(v)
    return 0


def datevalue(s):
    """LibreOffice DATEVALUE of yyyy-m-d (0 when not a date)"""
    m = re.fullmatch(r'(\d{4})-(\d{1,2})-(\d{1,2})', s)
    if not m:
        return 0
    y, mo, d = map(int, m.groups())
    try:
        dt.date(y, mo, d)
    except ValueError:
        return 0
    return date_of(y, mo, d)


def month_in(v):
    if trim(v) == '':
        return 0
    x = serial(v)
    if isinstance(x, (int, float)) and not isinstance(x, bool):
        if 190001 <= x <= 299912:
            return date_of(int(x // 100), int(x % 100), 1)
        if x > 20000:
            y, m = ymd(x)
            return date_of(y, m, 1)
        return 0
    s = trim(v).replace('年', '-').replace('月', '').replace('/', '-').replace('.', '-')
    t = datevalue(s + '-1') or datevalue(s)
    if t > 0:
        y, m = ymd(t)
        return date_of(y, m, 1)
    return 0


def numtxt(v):
    x = serial(v)
    if isinstance(x, (int, float)) and not isinstance(x, bool):
        return float(x)
    s = xtext(v)
    for a in ('资质', '≥', '>=', '<', '＜'):
        s = s.replace(a, '')
    s = s.replace('元', ' ' * 60)[:60].strip()
    try:
        return float(s)
    except ValueError:
        return 0.0


def code_of(t, names):
    return names.index(t) + 1 if t in names else 0


class E:
    def __init__(self, cells, used, today=None):
        self.cells = cells
        self.used = used
        self.today = today or dt.date.today()
        self.v = {s: dict(cells.get(s, {})) for s in ENTRY_SHEETS}
        self.x = {s: {} for s in ENTRY_SHEETS}

    def g(self, sheet, r, c):
        return self.v[sheet].get((r, c))

    def put(self, sheet, r, c, val):
        """a worked-out cell (a formula of the book)"""
        self.v[sheet][(r, c)] = val
        self.x[sheet][(r, c)] = val

    def dflt(self, sheet, r, c, val):
        """a default: the typed value wins"""
        if (r, c) in self.cells.get(sheet, {}):
            return self.cells[sheet][(r, c)]
        self.put(sheet, r, c, val)
        return val

    def phys(self, sheet):
        return ROW0[sheet] + self.used.get(sheet, 0) + RESERVE[sheet] - 1

    def rows(self, sheet):
        return range(ROW0[sheet], self.phys(sheet) + 1)

    def match(self, val, sheet, c, r0, r1):
        """MATCH(text, range, 0): 1-based position (case-insensitive, text cells), 0 = not there"""
        t = xtext(val)
        for i, r in enumerate(range(r0, r1 + 1), 1):
            cv = self.g(sheet, r, c)
            if isinstance(cv, str) and eqi(cv, t):
                return i
        return 0

    def idx(self, val, sheet, c, r0, r1, bad=-1):
        t = trim(val)
        if t == '':
            return 0
        m = self.match(t, sheet, c, r0, r1)
        return m if m else bad

    # ------------------------------------------------------------------ 基础资料 and lists
    def base(self):
        g = lambda r: self.g(JC, r, 'B')
        op = g(SET['open'])
        self.open = int(serial(op)) if isnum(op) else date_of(2026, 1, 1)
        asof = g(SET['asof'])
        self.td = int(serial(asof)) if isnum(asof) else (dt.datetime(self.today.year, self.today.month, self.today.day) - EPOCH).days
        sc = trim(g(SET['scope']))
        sc = sc if sc else SCOPE_DEFAULT
        self.scope = '、' + sc.replace('，', '、').replace(',', '、').replace(' ', '') + '、'
        self.sign = -1 if trim(g(SET['sign'])) == '加' else 1
        kw = trim(g(SET['kdkw']))
        self.kdkw = kw if kw else KDKW_DEFAULT
        # 商业登记 hidden
        self.sy = {}
        seen = set()
        for i, r in enumerate(range(SY_R0, SY1 + 1), 1):
            n = trim(self.g(SY, r, SYc['name']))
            st = code_of(trim(self.g(SY, r, SYc['type'])), SY_TYPES)
            insc = 0 if n == '' else (1 if ('、' + n + '、').lower() in self.scope.lower() else 0)
            first = 0 if n == '' else (1 if n.lower() not in seen else 0)
            if n:
                seen.add(n.lower())
            self.put(SY, r, SYH['st'], st)
            self.put(SY, r, SYH['insc'], insc)
            self.put(SY, r, SYH['first'], first)
            self.sy[i] = dict(st=st, insc=insc)
        # 结算方式 hidden and 客户登记 帐期 default
        for r in range(JS_R0, JS1 + 1):
            w, gk, f_ = (trim(self.g(KH, r, JSc[k])) for k in ('who', 'gkr', 'fast'))
            self.put(KH, r, JSH['who'], 2 if w == '商业' else (3 if w == '业务员' else 1))
            self.put(KH, r, JSH['gkr'], 2 if gk == '当月发' else (3 if gk == '不发' else 1))
            self.put(KH, r, JSH['fast'], 1 if f_ == '是' else 0)
        for r in range(KH_R0, KH1 + 1):
            s = trim(self.g(KH, r, KHc['settle']))
            if s == '':
                val = ''
            else:
                j = self.match(s, KH, JSc['name'], JS_R0, JS1)
                if j == 0:
                    val = ''
                else:
                    d = self.g(KH, JS_R0 + j - 1, JSc['days'])
                    val = '' if xtext(d) == '' else d
            self.dflt(KH, r, KHc['days'], val)
        # 人员登记 hidden
        seen = set()
        for r in range(RY_R0, RY1 + 1):
            n = trim(self.g(RY, r, RYc['name']))
            rt = code_of(trim(self.g(RY, r, RYc['rtype'])), RY_TYPES)
            fa = 0 if rt != 1 else (2 if trim(self.g(RY, r, RYc['fa'])) == '不发' else 1)
            first = 0 if n == '' else (1 if n.lower() not in seen else 0)
            if n:
                seen.add(n.lower())
            self.put(RY, r, RYH['rt'], rt)
            self.put(RY, r, RYH['fa'], fa)
            self.put(RY, r, RYH['first'], first)
        for r in range(QY_R0, QY1 + 1):
            self.put(QY, r, QYH['nk'], trim(self.g(QY, r, QYc['obj'])).replace('（', '(').replace('）', ')'))
        for r in range(FY_R0, FY1 + 1):
            fees = [self.g(FY, r, FYc[k]) for k in FY_FEES]
            nums = [N(x) for x in fees if isnum(x)]
            self.put(FY, r, FYc['tot'], sum(nums) if nums else '')
        # list lengths 录_n*
        self.n = {}
        for nm_, (sh_, c_, r0, r1) in (('账户', (JC, ACCc['name'], JR0, ACC1)), ('类别', (JC, CATc['name'], JR0, CAT1)),
                                       ('商业', (SY, SYc['name'], SY_R0, SY1)), ('客户', (KH, KHc['name'], KH_R0, KH1)),
                                       ('人员', (RY, RYc['name'], RY_R0, RY1)), ('商品', (SP, SPc['name'], SP_R0, SP1)),
                                       ('结算', (KH, JSc['name'], JS_R0, JS1))):
            last = 0
            for r in range(r0, r1 + 1):
                if xtext(self.g(sh_, r, c_)) != '':
                    last = r - r0 + 1
            self.n[nm_] = last

    def price(self, field, prod, d):
        """price_expr: None when the product is not in 商品登记 (the formula's error)"""
        pt = xtext(prod)
        mx = 0
        if isnum(d):
            lim = int(serial(d)) + 1
            for r in range(JG_R0, JG1 + 1):
                jd, jp, jf = self.g(JG, r, JGc['date']), self.g(JG, r, JGc['prod']), self.g(JG, r, JGc[field])
                if isnum(jd) and serial(jd) < lim and isinstance(jp, str) and eqi(jp, pt) and isnum(jf):
                    mx = max(mx, serial(jd))
        if mx > 0:
            hit = None
            for r in range(JG_R0, JG1 + 1):
                jd, jp, jf = self.g(JG, r, JGc['date']), self.g(JG, r, JGc['prod']), self.g(JG, r, JGc[field])
                if isinstance(jp, str) and eqi(jp, pt) and isnum(jd) and int(serial(jd)) == int(mx) and isnum(jf):
                    hit = jf
            return N(hit)
        i = self.match(pt, SP, SPc['name'], SP_R0, SP1)
        if i == 0:
            return None
        return N(self.g(SP, SP_R0 + i - 1, SPc[field]))

    # ------------------------------------------------------------------ 资金录入
    def zj(self):
        H, C = ZJH, ZJc
        typed = ('date', 'acct', 'memo', 'inc', 'out', 'cat', 'peer', 'obj')
        bal = {}
        self.zjrows = []
        for r in self.rows(ZJ):
            z = lambda k: self.g(ZJ, r, C[k])
            has = 1 if any(xtext(z(k)) != '' for k in typed) else 0
            du = 0 if has == 0 else dday(z('date'))
            acc = 0 if has == 0 else self.idx(z('acct'), JC, ACCc['name'], JR0, ACC1)
            cat = 0 if has == 0 else self.idx(z('cat'), JC, CATc['name'], JR0, CAT1)
            if cat <= 0:
                ct = 0
            else:
                t = trim(self.g(JC, JR0 + cat - 1, CATc['type']))
                allt = CAT_TYPES + list(OLD_TYPES)
                m = allt.index(t) + 1 if t in allt else 0
                ct = CT['高开返点'] if m > len(CAT_TYPES) else m
            peer = 0 if has == 0 else self.idx(z('peer'), JC, ACCc['name'], JR0, ACC1)
            inc, out = z('inc'), z('out')
            ti, to = xtext(inc), xtext(out)
            amt_ok = (ti != '' or to != '') and (ti == '' or to == '') and (ti == '' or isnum(inc)) and (to == '' or isnum(out))
            ok = 1 if (du >= self.open and du > 0 and acc > 0 and amt_ok) else 0
            pe = peer if (ok and ct == CT['内部转账'] and peer > 0 and peer != acc) else 0
            net = 0.0 if ok == 0 else N(inc) - N(out)
            for k, val in (('has', has), ('du', du), ('acc', acc), ('cat', cat), ('ct', ct), ('peer', peer), ('ok', ok), ('pe', pe),
                           ('net', net)):
                self.put(ZJ, r, H[k], val)
            if ok:
                bal[acc] = bal.get(acc, 0.0) + net
            if pe:
                bal[pe] = bal.get(pe, 0.0) - net
            if ok:
                b = N(self.g(JC, JR0 + acc - 1, ACCc['open'])) + bal.get(acc, 0.0)
                self.put(ZJ, r, C['bal'], b)
            else:
                self.put(ZJ, r, C['bal'], '')
            self.zjrows.append(dict(r=r, has=has, du=du, acc=acc, cat=cat, ct=ct, pe=pe, ok=ok, net=net, inc=inc, out=out,
                                    catn=xtext(z('cat')), memo=xtext(z('memo'))))

    # ------------------------------------------------------------------ 采购录入
    def gj(self):
        H, C = GJH, GJc
        typed = ('date', 'idate', 'biz', 'prod', 'qty', 'disc')
        self.gjrows = []
        for r in self.rows(GJ):
            g = lambda k: self.g(GJ, r, C[k])
            has = 1 if any(xtext(g(k)) != '' for k in typed) else 0
            du = 0 if has == 0 else dday(g('date'))
            idu = 0 if has == 0 else dday(g('idate'))
            brow = 0 if has == 0 else self.idx(g('biz'), SY, SYc['name'], SY_R0, SY1)
            prow = 0 if has == 0 else self.idx(g('prod'), SP, SPc['name'], SP_R0, SP1)
            sup = self.dflt(GJ, r, C['sup'], '' if prow <= 0 else xtext(self.g(SP, SP_R0 + prow - 1, SPc['sup'])))
            if trim(g('prod')) == '':
                pd = ''
            else:
                p = self.price('cost', g('prod'), g('date'))
                pd = '' if p is None else p
            price = self.dflt(GJ, r, C['price'], pd)
            qty = g('qty')
            amt = xround(N(qty) * N(price)) if (isnum(qty) and isnum(price)) else ''
            self.put(GJ, r, C['amt'], amt)
            # 结算方式: this 供应商's last 结算方式 above
            terms = ''
            if trim(sup) != '':
                for r2 in range(GJ_HR, r):
                    t2 = self.g(GJ, r2, C['terms'])
                    s2 = self.g(GJ, r2, C['sup']) if r2 > GJ_HR else '供应商★'
                    if trim(s2).lower() == trim(sup).lower() and xtext(t2) != '':
                        terms = t2
            self.dflt(GJ, r, C['terms'], terms)
            self.dflt(GJ, r, C['invamt'], '' if not isnum(amt) else amt - N(g('disc')))
            ok = 1 if (du >= self.open and du > 0 and trim(sup) != '' and isnum(amt)) else 0
            ibpk = brow * 1000 + prow if (brow > 0 and prow > 0 and isnum(qty) and idu >= self.open) else 0
            for k, val in (('has', has), ('du', du), ('idu', idu), ('brow', brow), ('prow', prow), ('ok', ok), ('ibpk', ibpk)):
                self.put(GJ, r, H[k], val)
            self.gjrows.append(dict(r=r, has=has, du=du, ok=ok, ibpk=ibpk, qty=N(qty) if isnum(qty) else 0.0, amt=amt, disc=g('disc'),
                                    sup=sup, st=g('st'), date=g('date'), biz=g('biz'), prod=g('prod'), qtyraw=qty))

    # ------------------------------------------------------------------ 销售录入
    def xs(self):
        H, C = XSH, XSc
        typed = ('date', 'cus', 'prod', 'qty')
        self.xsrows = []
        K = lambda k, krow: self.g(KH, KH_R0 + krow - 1, KHc[k])
        for r in self.rows(XS):
            x = lambda k: self.g(XS, r, C[k])
            has = 1 if any(xtext(x(k)) != '' for k in typed) else 0
            du = 0 if has == 0 else dday(x('date'))
            krow = 0 if has == 0 else self.idx(x('cus'), KH, KHc['name'], KH_R0, KH1, bad=0)
            prow = 0 if has == 0 else self.idx(x('prod'), SP, SPc['name'], SP_R0, SP1)
            biz = self.dflt(XS, r, C['biz'], '' if krow == 0 else xtext(K('biz', krow)))
            sp = self.dflt(XS, r, C['sp'], '' if krow == 0 else xtext(K('sp', krow)))
            prw = 0 if has == 0 else self.idx(sp, RY, RYc['name'], RY_R0, RY1, bad=0)
            rt = 0 if prw == 0 else self.v[RY][(RY_R0 + prw - 1, RYH['rt'])]
            fa = 0 if prw == 0 else self.v[RY][(RY_R0 + prw - 1, RYH['fa'])]
            brow = 0 if has == 0 else self.idx(biz, SY, SYc['name'], SY_R0, SY1)
            bt = 0 if brow <= 0 else self.sy[brow]['st']
            insc = 0 if brow <= 0 else self.sy[brow]['insc']
            if trim(x('prod')) == '':
                pd = ''
            else:
                p = self.price('gh', x('prod'), x('date'))
                pd = '' if p is None else p
            price = self.dflt(XS, r, C['price'], pd)
            qty = x('qty')
            amt = xround(N(qty) * N(price)) if (isnum(qty) and isnum(price)) else ''
            self.put(XS, r, C['amt'], amt)
            settle = self.dflt(XS, r, C['settle'], '' if krow == 0 else xtext(K('settle', krow)))
            jsr = self.match(trim(settle), KH, JSc['name'], JS_R0, JS1)
            kd = K('days', krow) if krow > 0 else K('days', 1)
            if krow > 0 and isnum(kd):
                days = kd
            elif jsr > 0:
                jd = self.g(KH, JS_R0 + jsr - 1, JSc['days'])
                days = jd if isnum(jd) else ''
            else:
                days = ''
            self.dflt(XS, r, C['days'], '' if trim(x('cus')) == '' else days)
            inv = x('inv')
            self.dflt(XS, r, C['invamt'], amt if (trim(inv) == '是' and isnum(amt)) else '')
            if rt != 1 or trim(x('prod')) == '':
                djd = ''
            else:
                p = self.price('dj', x('prod'), x('date'))
                djd = '' if p is None else p
            dj = self.dflt(XS, r, C['dj'], djd)
            djamt = xround(N(qty) * N(dj)) if (isnum(qty) and isnum(dj)) else ''
            self.put(XS, r, C['djamt'], djamt)
            app = rt == 1 and fa == 1 and insc == 1 and isnum(amt) and isnum(dj) and N(qty) != 0
            if app:
                unit_gk = max(0.0, N(amt) / N(qty) - N(dj)) * N(qty)
                rno = pct(self.g(SY, SY_R0 + brow - 1, SYc['s_noinv']))
                rin = pct(self.g(SY, SY_R0 + brow - 1, SYc['s_inv']))
                p35 = '' if trim(inv) == '是' else xround(unit_gk * rno)
                p165 = xround(unit_gk * rin) if trim(inv) == '是' else ''
            else:
                p35 = p165 = ''
            p35 = self.dflt(XS, r, C['p35'], p35)
            p165 = self.dflt(XS, r, C['p165'], p165)
            ok = 1 if (du >= self.open and du > 0 and trim(x('cus')) != '' and prow > 0 and brow > 0 and isnum(qty) and isnum(amt)) else 0
            bpk = brow * 1000 + prow if ok else 0
            fast = 0 if (ok == 0 or jsr == 0) else self.v[KH][(JS_R0 + jsr - 1, JSH['fast'])]
            stt, invt, sett = trim(x('st')), trim(inv), trim(settle)
            stc = 0 if stt == '' else ({'已付清': 1, '部分清': 2, '未付清': 3}.get(stt, 4))
            invc = 0 if invt == '' else ({'是': 1, '否': 2}.get(invt, 3))
            setc = 0 if sett == '' else (jsr if jsr > 0 else PK['settle_bad'])
            pk1 = 0 if not has else krow + PK['k1'] * (prow + 1) + PK['k2'] * prw + PK['du'] * du
            pk2 = 0 if not has else (rt + 4 * fa + 16 * (brow + 1) + 512 * bt + 2048 * insc + 4096 * ok + 8192 * N(fast)
                                     + PK['st'] * stc + PK['inv'] * invc + PK['settle'] * setc)
            for k, val in (('has', has), ('du', du), ('krow', krow), ('prow', prow), ('prw', prw), ('rt', rt), ('fa', fa),
                           ('brow', brow), ('bt', bt), ('insc', insc), ('ok', ok), ('bpk', bpk), ('fast', fast), ('pk1', pk1),
                           ('pk2', pk2)):
                self.put(XS, r, H[k], val)
            self.xsrows.append(dict(r=r, has=has, du=du, ok=ok, bpk=bpk, qty=N(qty) if isnum(qty) else 0.0, amt=amt, djamt=djamt,
                                    cus=x('cus'), prod=x('prod'), sp=sp, biz=biz, date=x('date'), st=x('st'), fast=fast))

    # ------------------------------------------------------------------ 实时自动库存
    def kc(self):
        for b in range(1, N_KCB + 1):
            C = kc_cols(b)
            hdr = trim(self.g(KC, KC_HR, C['biz']))
            self.put(KC, 1, C['no'], f'（第{b}块：在{C["biz"]}{KC_HR}填商业）' if hdr == '' else hdr + ' 实时库存')
            lin = lout = 0.0
            lows = 0
            for r in range(KC_R0, KC1 + 1):
                p = trim(self.g(KC, r, C['prod']))
                if p == '':
                    for k in ('qin', 'qout', 'qc', 'remind'):
                        self.put(KC, r, C[k], '')
                    continue
                bz = trim(self.g(KC, r, C['biz']))
                bz = bz if bz else hdr
                bi = self.match(bz, SY, SYc['name'], SY_R0, SY1)
                pi = self.match(p, SP, SPc['name'], SP_R0, SP1)
                key = bi * 1000 + pi if (bi and pi) else -1
                qin = sum(g['qty'] for g in self.gjrows if g['ibpk'] == key and isnum(g['qtyraw']))
                qin -= sum(x['qty'] for x in self.xsrows if x['bpk'] == key and x['qty'] < 0)
                qout = sum(x['qty'] for x in self.xsrows if x['bpk'] == key and x['qty'] > 0)
                qc = N(self.g(KC, r, C['q0'])) + qin - qout
                safe = self.g(KC, r, C['safe'])
                rem = '负库存' if qc < 0 else ('低于安全库存' if (isnum(safe) and qc < N(safe)) else '')
                self.put(KC, r, C['qin'], qin)
                self.put(KC, r, C['qout'], qout)
                self.put(KC, r, C['qc'], qc)
                self.put(KC, r, C['remind'], rem)
                lin += qin
                lout += qout
                lows += 1 if rem else 0
            chk = letter(col_index(C['no']) + 6)
            if hdr == '':
                txt = ''
            else:
                bk = self.match(hdr, SY, SYc['name'], SY_R0, SY1)
                lo, hi = bk * 1000, bk * 1000 + 999
                tin = sum(g['qty'] for g in self.gjrows if lo < g['ibpk'] <= hi and isnum(g['qtyraw']))
                tin -= sum(x['qty'] for x in self.xsrows if lo < x['bpk'] <= hi and x['qty'] < 0)
                tout = sum(x['qty'] for x in self.xsrows if lo < x['bpk'] <= hi and x['qty'] > 0)
                txt = (f'{lows} 个要补货' if lows > 0 else '库存都够')
                if abs(tin - lin) + abs(tout - lout) > 0.0001:
                    txt += f'；有商品没列在下面（入库差 {_t02(tin - lin)}，销售差 {_t02(tout - lout)}）'
            self.put(KC, 1, chk, txt)

    # ------------------------------------------------------------------ 直营红包费用、后勤工资费用、往来调整
    def hb(self):
        for r in self.rows(HB):
            b = lambda k: self.g(HB, r, HBc[k])
            has = 1 if any(xtext(b(k)) != '' for k in ('month', 'cus', 'prod', 'unit')) else 0
            lo = 0 if has == 0 else month_in(b('month'))
            hi = 0 if lo == 0 else eomonth(lo, 0)
            self.put(HB, r, HBH['has'], has)
            self.put(HB, r, HBH['lo'], lo)
            self.put(HB, r, HBH['hi'], hi)
            cus, prod = trim(b('cus')), trim(b('prod'))
            if cus == '' or lo == 0:
                q = ''
            else:
                q = sum(x['qty'] for x in self.xsrows if x['ok'] and isinstance(x['cus'], str) and eqi(x['cus'], cus)
                        and (xtext(x['prod']) != '' if prod == '' else (isinstance(x['prod'], str) and eqi(x['prod'], prod)))
                        and lo <= x['du'] <= hi)
            qty = self.dflt(HB, r, HBc['qty'], q)
            unit = b('unit')
            self.dflt(HB, r, HBc['amt'], xround(N(qty) * N(unit)) if (isnum(qty) and isnum(unit)) else '')

    def gz(self):
        for r in self.rows(GZ):
            g = lambda k: self.g(GZ, r, GZc[k])
            has = 1 if any(xtext(g(k)) != '' for k in ('month', 'name')) else 0
            self.put(GZ, r, GZH['has'], has)
            name = trim(g('name'))
            pr = 0
            if name:
                for r2 in range(GZ_HR, r):
                    n2 = self.g(GZ, r2, GZc['name']) if r2 > GZ_HR else '姓名★'
                    if trim(n2).lower() == name.lower():
                        pr = r2
            for k in GZ_CARRY:
                if name == '' or pr == 0:
                    val = ''
                else:
                    src = self.g(GZ, pr, GZc[k])
                    val = xtext(src) if k == 'post' else ('' if xtext(src) == '' else src)
                self.dflt(GZ, r, GZc[k], val)
            if name == '':
                self.put(GZ, r, GZc['pay'], '')
            else:
                pay = sum(N(g(k)) for k in ('base', 'sen', 'bonus', 'travel')) - sum(N(g(k)) for k in ('ins1', 'ins2', 'ins3', 'ins4', 'oded'))
                self.put(GZ, r, GZc['pay'], pay)

    def tz(self):
        for r in self.rows(TZ):
            t = lambda k: self.g(TZ, r, TZc[k])
            has = 1 if any(xtext(t(k)) != '' for k in ('date', 'obj', 'atype', 'amt')) else 0
            self.put(TZ, r, TZH['has'], has)
            self.put(TZ, r, TZH['nk'], trim(t('obj')).replace('（', '(').replace('）', ')'))

    # ------------------------------------------------------------------ 任务登记
    def rw(self):
        def period(x):
            v = serial(x)
            if isinstance(v, (int, float)) and not isinstance(v, bool) and 2000 <= v <= 2100:
                return date_of(int(v), 1, 1), date_of(int(v), 12, 31)
            lo = month_in(x)
            return lo, (0 if lo == 0 else eomonth(lo, 0))
        for r in range(RW_R0, RW1 + 1):
            L_ = lambda k: self.g(RW, r, RWLc[k])
            R_ = lambda k: self.g(RW, r, RWRc[k])
            llo, lhi = period(L_('ym')) if trim(L_('ym')) else (0, 0)
            rlo, rhi = period(R_('y')) if trim(R_('y')) else (0, 0)
            rmt = code_of(trim(R_('metric')), RW_METRICS)
            for k, val in (('llo', llo), ('lhi', lhi), ('rlo', rlo), ('rhi', rhi), ('rmt', rmt)):
                self.put(RW, r, RWH[k], val)
            sp = trim(L_('sp'))
            if sp == '' or llo == 0:
                done = ''
            else:
                done = sum(N(x['djamt']) for x in self.xsrows if x['ok'] and isinstance(x['sp'], str) and eqi(x['sp'], sp)
                           and isnum(x['date']) and llo <= serial(x['date']) <= lhi)
            done = self.dflt(RW, r, RWLc['done'], done)
            tg = L_('target')
            self.put(RW, r, RWLc['rate'], N(done) / N(tg) if (isnum(done) and N(tg) != 0) else '')
            obj = trim(R_('obj'))
            if obj == '' or rlo == 0 or rmt == 0 or rmt > 4:
                d2 = ''
            else:
                pr = trim(R_('prod'))
                allp = pr == '' or pr == '所有产品'

                def pm(v):
                    return xtext(v) != '' if allp else (isinstance(v, str) and eqi(v, pr))

                def inr(v):
                    return isnum(v) and rlo <= serial(v) <= rhi

                def sale(key):
                    tot = 0.0
                    for col_ in ('cus', 'sp', 'biz'):
                        for x in self.xsrows:
                            if x['ok'] and isinstance(x[col_], str) and eqi(x[col_], obj) and pm(x['prod']) and inr(x['date']):
                                tot += N(x[key])
                    return tot

                def pur(key):
                    tot = 0.0
                    for col_ in ('sup', 'biz'):
                        for g in self.gjrows:
                            if g['ok'] and isinstance(g[col_], str) and eqi(g[col_], obj) and pm(g['prod']) and inr(g['date']):
                                tot += N({'amt': g['amt'], 'qty': g['qtyraw'], 'disc': g['disc']}[key])
                    return tot
                d2 = N(R_('pre')) + [sale('amt'), sale('qty'), pur('amt') - pur('disc'), pur('qty')][rmt - 1]
            d2 = self.dflt(RW, r, RWRc['done'], d2)
            tg = R_('target')
            self.put(RW, r, RWRc['rate'], N(d2) / N(tg) if (isnum(d2) and N(tg) != 0) else '')

    # ------------------------------------------------------------------ 录_ names, 快递 rows, dashboards
    def names_and_dash(self, kd_rows):
        last = self.open
        for sh_, c_ in ((XS, XSc['date']), (GJ, GJc['date']), (ZJ, ZJc['date'])):
            for (r, c), val in self.v[sh_].items():
                if c == c_ and r > HROW[sh_] and isnum(val) and serial(val) < 3e5:
                    last = max(last, serial(val))
        self.last = int(last)
        # 快递代收款
        a = N(self.g(JC, SET['kdpre'], 'B'))
        b = sum(N(x['amt']) for x in self.xsrows if x['ok'] and x['fast'] == 1 and trim(x['st']) == '已付清'
                and xtext(x['st']) == '已付清')
        c = sum(z['net'] for z in self.zjrows if z['catn'] == CAT_FAST and z['ok'])
        c += sum(z['net'] for z in self.zjrows if z['ct'] == CT['收货款'] and z['catn'] != CAT_FAST and z['ok']
                 and self.kdkw.lower() in z['memo'].lower())
        rows_ = dict(zip(['开账前快递待转款', '已结清的代收货款', '快递已转回', '快递尚未转回'], (a, b, c, xround(a + b - c))))
        for t, rr in kd_rows.items():
            self.put(JC, rr, 'B', rows_[t])
        # 资金录入 dashboard
        D = ZJ_DASH
        s0, e0 = self.g(ZJ, 2, 'C'), self.g(ZJ, 3, 'C')
        s = int(serial(s0)) if isnum(s0) else self.open
        e = int(serial(e0)) if isnum(e0) else self.last
        nrow = D['acc1'] - D['acc0'] + 1
        nacc = self.n['账户']
        G = {}
        for i in range(nrow):
            rr = D['acc0'] + i
            k = i + 1
            lastrow = i == nrow - 1

            def inn(a_):
                return (sum(N(z['inc']) for z in self.zjrows if z['acc'] == a_ and z['ok'] and s <= z['du'] <= e)
                        + sum(N(z['out']) for z in self.zjrows if z['pe'] == a_ and s <= z['du'] <= e))

            def outf(a_):
                return (sum(N(z['out']) for z in self.zjrows if z['acc'] == a_ and z['ok'] and s <= z['du'] <= e)
                        + sum(N(z['inc']) for z in self.zjrows if z['pe'] == a_ and s <= z['du'] <= e))

            def balf(a_):
                return (N(self.g(JC, JR0 + a_ - 1, ACCc['open'])) + sum(z['net'] for z in self.zjrows if z['acc'] == a_ and z['ok'] and z['du'] <= e)
                        - sum(z['net'] for z in self.zjrows if z['pe'] == a_ and z['du'] <= e))
            if lastrow and nacc > nrow:
                name = f'其余 {nacc - nrow + 1} 个账户'
                allin = sum(inn(a_) for a_ in range(1, N_ACC + 1))
                allout = sum(outf(a_) for a_ in range(1, N_ACC + 1))
                allbal = sum(N(self.g(JC, JR0 + a_ - 1, ACCc['open'])) for a_ in range(1, N_ACC + 1)) + sum(
                    z['net'] for z in self.zjrows if z['acc'] > 0 and z['ok'] and z['du'] <= e) - sum(
                    z['net'] for z in self.zjrows if z['pe'] > 0 and z['du'] <= e)
                gv = allin - sum(G[x][0] for x in G)
                hv = allout - sum(G[x][1] for x in G)
                jv = allbal - sum(G[x][2] for x in G)
            elif k > nacc:
                name, gv, hv, jv = '', '', '', ''
            else:
                name = xtext(self.g(JC, JR0 + k - 1, ACCc['name']))
                gv, hv, jv = inn(k), outf(k), balf(k)
            self.put(ZJ, rr, 'F', name)
            self.put(ZJ, rr, 'G', gv)
            self.put(ZJ, rr, 'H', hv)
            self.put(ZJ, rr, 'I', '' if name == '' else gv - hv)
            self.put(ZJ, rr, 'J', jv)
            if name != '':
                G[rr] = (gv, hv, jv)
        tot = lambda c_: sum(N(self.x[ZJ].get((rr, c_))) for rr in range(D['acc0'], D['acc1'] + 1))
        self.put(ZJ, 4, 'C', tot('G'))
        self.put(ZJ, 5, 'C', tot('H'))
        self.put(ZJ, 6, 'C', tot('G') - tot('H'))
        self.put(ZJ, 7, 'C', tot('J'))
        # 采购录入 dashboard
        net = lambda cond: sum(N(g['amt']) for g in self.gjrows if g['ok'] and cond(g)) - sum(
            N(g['disc']) for g in self.gjrows if g['ok'] and cond(g))
        unit = trim(self.g(GJ, 5, 'E'))
        d1, d2 = self.g(GJ, 5, 'H'), self.g(GJ, 5, 'K')
        lo = int(serial(d1)) if isnum(d1) else 0
        hi = int(serial(d2)) if isnum(d2) else 3e5
        sel = lambda g: (xtext(g['sup']) != '' if unit == '' else (isinstance(g['sup'], str) and eqi(g['sup'], unit))) and lo <= g['du'] <= hi
        paid = lambda g: xtext(g['st']) == '已付清'
        self.put(GJ, 3, 'D', net(lambda g: True))
        self.put(GJ, 3, 'E', net(paid))
        self.put(GJ, 3, 'G', net(lambda g: True) - net(paid))
        self.put(GJ, 7, 'D', net(sel))
        self.put(GJ, 7, 'E', net(lambda g: sel(g) and paid(g)))
        self.put(GJ, 7, 'G', net(sel) - net(lambda g: sel(g) and paid(g)))
        for rr, ref in ((5, (3, 'G')), (6, (3, 'E')), (7, (3, 'D'))):
            self.put(GJ, rr, 'B', self.x[GJ][ref])
        # 销售录入 dashboard
        td = self.td
        y0 = date_of(ymd(td)[0], 1, 1)
        m0 = date_of(ymd(td)[0], ymd(td)[1], 1)
        A = lambda cond: sum(N(x['amt']) for x in self.xsrows if x['ok'] and cond(x))
        self.put(XS, 3, 'E', A(lambda x: y0 <= x['du'] <= td))
        self.put(XS, 3, 'H', A(lambda x: m0 <= x['du'] <= td))
        self.put(XS, 3, 'L', A(lambda x: x['du'] == td))
        unit = trim(self.g(XS, 5, 'E'))
        d1, d2 = self.g(XS, 5, 'I'), self.g(XS, 5, 'L')
        lo = int(serial(d1)) if isnum(d1) else 0
        hi = int(serial(d2)) if isnum(d2) else 3e5
        sel = lambda x: (xtext(x['cus']) != '' if unit == '' else (isinstance(x['cus'], str) and eqi(x['cus'], unit))) and lo <= x['du'] <= hi
        ftot = A(sel)
        fpaid = A(lambda x: sel(x) and xtext(x['st']) == '已付清')
        self.put(XS, 7, 'E', ftot)
        self.put(XS, 7, 'H', fpaid)
        self.put(XS, 7, 'L', ftot - fpaid)
        for rr, ref in ((5, (3, 'L')), (6, (3, 'H')), (7, (3, 'E'))):
            self.put(XS, rr, 'B', self.x[XS][ref])

    def run(self, kd_rows):
        self.base()
        self.zj()
        self.gj()
        self.xs()
        self.kc()
        self.hb()
        self.gz()
        self.tz()
        self.rw()
        self.names_and_dash(kd_rows)
        return self


def col_index(c):
    n = 0
    for ch in c:
        n = n * 26 + ord(ch) - 64
    return n


def _t02(x):
    """TEXT(x,"0.##")"""
    s = '%.2f' % x
    s = s.rstrip('0').rstrip('.') if '.' in s else s
    return s if s not in ('-0', '') else '0'
