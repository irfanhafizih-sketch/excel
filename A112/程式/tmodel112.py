"""Independent Python model of the A112 books for the tests, part 1: the entry book. From the fake ledger (tdata112) it works out, by the
business rules (written again in Python, not copied from the formulas), every automatic column of every entry sheet: the light-green
defaults, the hidden columns (有效, 月序, 序号, 金额(用), 对账键…), the 问题提示 text, the running balances, and the red / 注意 counts.
Part 2 (tmodel112b) adds up the report book from these rows."""
import datetime as dt
import math
from layout112 import *
from presets112 import CATEGORIES as PRE_CATS

EPOCH = dt.date(1899, 12, 30)
WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'
SPACE_MSG = '名称前后有多余的空格（去掉，不然别的表对不上）'
DATE_BAD = '日期不对（要填真的日期，例如 2026-10-8）'


# ===================================================================== Excel-like helpers
def ser(x):
    if isinstance(x, dt.datetime):
        x = x.date()
    return (x - EPOCH).days


def from_ser(n):
    return EPOCH + dt.timedelta(days=int(n))


def V(x):
    """a typed cell value as the sheet sees it: dates → serial numbers"""
    if isinstance(x, (dt.date, dt.datetime)):
        return ser(x)
    return x


def isnum(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool)


def N(x):
    return x if isnum(x) else 0


def num_text(x):
    if float(x).is_integer():
        return str(int(x))
    return f'{x:.15g}'


def T(x):
    """TRIM(x&"")"""
    if x is None:
        return ''
    if isinstance(x, bool):
        s = 'TRUE' if x else 'FALSE'
    elif isnum(x):
        s = num_text(x)
    else:
        s = str(x)
    return ' '.join(w for w in s.split(' ') if w)


def rnd(x, n=2):
    """Excel / LibreOffice ROUND: 15 significant digits first, then half away from zero"""
    if x == 0:
        return 0.0
    x = float(f'{x:.15g}')
    q = 10 ** n
    return math.floor(abs(x) * q + 0.5) / q * (1 if x > 0 else -1)


def roundup0(x):
    x = float(f'{x:.15g}')
    return math.ceil(x) if x >= 0 else -math.ceil(-x)


def code_of(x, items):
    t = T(x)
    if t == '':
        return 0
    return items.index(t) + 1 if t in items else -1


def wild(x):
    s = '' if x is None else (num_text(x) if isnum(x) else str(x))
    return any(ch in s for ch in '*?~')


def spaced(x):
    return isinstance(x, str) and x != T(x)


def numok(*vals):
    return all(T(v) == '' or isnum(v) for v in vals)


def rate_of(x):
    """5% / 0.05 / 5 / "5%" → 0.05; '' when empty or not a number"""
    if T(x) == '':
        return ''
    if isnum(x):
        v = x
    else:
        s = T(x).replace('%', '')
        try:
            v = float(s)
        except ValueError:
            return ''
        if '%' in str(x):
            v = v / 100
    return v / 100 if v >= 1 else v


def due_of(x, monthly):
    d = int(x) if isnum(x) else 0
    if d == 0:
        return 0
    if monthly:
        dd = from_ser(d)
        if dd.day == 1:
            nxt = dt.date(dd.year + (dd.month == 12), dd.month % 12 + 1, 1)
            return ser(nxt) - 1
    return d


def eom(y, m):
    """serial of the last day of month m of year y (m may be out of 1..12)"""
    y2, m2 = y + (m // 12), m % 12 + 1
    if m == 12:
        y2, m2 = y + 1, 1
    while m2 > 12:
        y2, m2 = y2 + 1, m2 - 12
    return ser(dt.date(y2, m2, 1)) - 1


def bk_name(code):
    return '' if code <= 0 else BKS[code - 1]


class Row(dict):
    def __getattr__(self, k):
        try:
            return self[k]
        except KeyError:
            raise AttributeError(k)

    def __setattr__(self, k, v):
        self[k] = v


def red(tip):
    return bool(tip) and not tip.startswith('注意') and not tip.startswith('（')


def chain(pairs):
    for cond, msg in pairs:
        if cond:
            return msg
    return ''


# ===================================================================== the model
class Entry:
    """the entry book of the fake ledger d (tdata112.make)"""

    def __init__(self, d):
        self.d = d
        self.settings()
        self.accounts()
        self.categories()
        self.units()
        self.vehicles_keys()
        self.persons()
        self.vehicles()
        self.routes()
        self.trips()
        self.costs()
        self.cash()
        self.wages()
        self.purchases()
        self.sales()
        self.stock()
        self.adjust()
        self.invoices()
        self.opening()
        self.last_record()
        self.account_tail()
        self.counts()

    # ------------------------------------------------------------------ helpers
    def mon(self, du):
        dd = from_ser(du) if du > 0 else dt.date(1899, 12, 30)
        o = from_ser(self.open)
        return (dd.year - o.year) * 12 + dd.month - o.month + 1

    def rows_of(self, key, n):
        src = self.d.get(key, [])
        out = []
        for j in range(1, n + 1):
            raw = src[j - 1] if j <= len(src) else {}
            r = Row()
            for k, v in raw.items():
                if k.startswith('_'):
                    continue
                if v is not None:
                    r['in_' + k] = V(v)
            r['typed'] = {k: V(v) for k, v in raw.get('_typed', {}).items()}
            r.j = j
            out.append(r)
        return out

    @staticmethod
    def inp(r, k):
        """the value in a cell: what was typed (input, or typed over a light-green default)"""
        if k in r.typed:
            return r.typed[k]
        return r.get('in_' + k)

    @staticmethod
    def calc(r, k, default):
        """a light-green cell: the default formula unless something was typed over it"""
        if k in r.typed:
            return r.typed[k]
        if ('in_' + k) in r:
            return r['in_' + k]
        return default

    @staticmethod
    def match(t, lst):
        """MATCH(text, list, 0) on raw cells (exact, case-insensitive), 1-based or 0"""
        if t == '':
            return 0
        tl = t.lower()
        for i, x in enumerate(lst, 1):
            if isinstance(x, str) and x.lower() == tl:
                return i
        return 0

    def pv(self, p):
        return p > 0 and self.dw[p - 1].ok == 1

    def dvv(self, d):
        return d > 0 and self.ry[d - 1].ok == 1

    def vv(self, v):
        return v > 0 and self.cl[v - 1].ok == 1

    def unit_of(self, x):
        t = T(x)
        if t == '':
            return 0
        return self.match(t, self.dw_names) or -1

    def person_of(self, x):
        t = T(x)
        if t == '':
            return 0
        return self.match(t, self.ry_names) or -1

    def veh_raw(self, x):
        t = T(x)
        if t == '':
            return 0
        return self.match('#' + t, self.cl_keys) or -1

    def veh_main(self, x):
        raw = self.veh_raw(x)
        return raw if raw <= 0 else self.cl[raw - 1].mv

    def datechk(self, date, du, missing=None, before=None):
        out = [(T(date) != '' and du == 0, DATE_BAD)]
        if missing:
            out.append((du == 0, missing))
        if before:
            out.append((du < self.open, before))
            out.append((self.mon(du) > N_MON, MON_MSG))
        return out

    # ------------------------------------------------------------------ 基础资料
    def settings(self):
        s = {k: V(v) for k, v in self.d['settings'].items()}
        self.set_in = s
        self.open = int(s['open']) if isnum(s.get('open')) else ser(dt.date(2027, 1, 1))
        self.remind = int(s['remind']) if isnum(s.get('remind')) else ser(dt.date.today())
        self.days = max(0, int(s['days'])) if isnum(s.get('days')) else 30
        r_ = rate_of(s.get('rate'))
        self.rate = 0.13 if r_ == '' else r_
        a_ = code_of(s.get('alloc'), ALLOC_WAYS)
        self.alloc = 1 if T(s.get('alloc')) == '' else max(1, a_)
        sv = rate_of(s.get('salv'))
        self.salv = 0.05 if sv == '' else sv
        self.vmonths = max(1, int(s['vmonths'])) if isnum(s.get('vmonths')) else 48
        self.stock0 = N(s.get('stock0'))
        o = s.get('open')
        tips = [(T(o) != '' and not isnum(o), '开账日期要填日期'),
                (isnum(o) and from_ser(int(o)).day != 1, '注意：开账日期最好是月初 1 号（月度报表按整月算）'),
                (T(s.get('remind')) != '' and not isnum(s.get('remind')), '提醒日期要填日期（空着＝今天）'),
                (not numok(s.get('days'), s.get('vmonths'), s.get('stock0')), '提醒天数、折旧月数、库存金额要填数字'),
                (T(s.get('rate')) != '' and r_ == '', '税点要填数字（13% 这样）'),
                (T(s.get('salv')) != '' and sv == '', '残值率要填数字（5% 这样）'),
                (T(s.get('alloc')) != '' and a_ < 1, '公共费用分到板块只选 ' + '、'.join(ALLOC_WAYS))]
        self.set_tip = chain(tips)

    def accounts(self):
        acc = list(self.d['accounts'])
        self.acc = []
        for j in range(1, N_ACC + 1):
            p = acc[j - 1] if j <= len(acc) else (None, None, None, None)
            r = Row(j=j, name=p[0], type=p[1], open=V(p[2]) if p[2] is not None else None, note=p[3])
            self.acc.append(r)
        names = [r.name for r in self.acc]
        self.acc_names = names
        for r in self.acc:
            a = r.name
            ty = 1 if T(r.type) == '' else code_of(r.type, ACC_TYPES)
            r.acctype = 0 if T(a) == '' else ty
            r.accfirst = 0 if T(a) == '' else (1 if self.match(T(a), names) == r.j else 0)
            r.accok = 1 if (r.accfirst == 1 and r.acctype > 0 and numok(r.open) and not wild(a) and not spaced(a)) else 0
            r.tip = chain([(wild(a), WILD_MSG), (spaced(a), SPACE_MSG),
                           (T(a) == '' and (T(r.type) != '' or T(r.open) != ''), '缺账户名称'),
                           (T(a) != '' and r.accfirst == 0, '账户名称重复（只认第一个）'),
                           (T(a) != '' and ty < 1, '类型只选 ' + '、'.join(ACC_TYPES)),
                           (not numok(r.open), '期初余额要填数字')])

    def categories(self):
        self.cat = []
        for j in range(1, N_CAT + 1):
            p = PRE_CATS[j - 1] if j <= len(PRE_CATS) else (None,) * 6
            nm_, ty_, bk_, gp_, mo_, note_ = p
            r = Row(j=j, name=nm_, type=ty_, bk=bk_ or None, grp=gp_ or None, mon=mo_, note=note_ or None)
            self.cat.append(r)
        names = [r.name for r in self.cat]
        self.cat_names = names
        vc = 0
        for r in self.cat:
            a = r.name
            ty = code_of(r.type, CAT_TYPES)
            r.cattype = 0 if T(a) == '' else ty
            bkc = code_of(r.bk, BKS)
            if r.cattype == CT['车辆费用']:
                r.catbk = B_YS
            elif r.cattype in (CT['费用'], CT['其他收入']):
                r.catbk = B_GG if bkc == 0 else bkc
            else:
                r.catbk = 0
            r.catgrp = 0 if r.cattype != CT['车辆费用'] else (N_VG if T(r.grp) == '' else code_of(r.grp, VG))
            r.catmon = max(1, int(r.mon)) if isnum(r.mon) else 1
            r.catfirst = 0 if T(a) == '' else (1 if self.match(T(a), names) == r.j else 0)
            r.catok = 1 if (r.catfirst == 1 and r.cattype > 0 and r.catbk >= 0 and r.catgrp >= 0 and not wild(a) and not spaced(a)
                            and numok(r.mon)) else 0
            vc += 1 if (r.catok == 1 and r.cattype == CT['车辆费用']) else 0
            r.catvc = vc
            r.tip = chain([(wild(a), WILD_MSG), (spaced(a), SPACE_MSG),
                           (T(a) == '' and (T(r.type) != '' or T(r.bk) != '' or T(r.grp) != ''), '缺类别名称'),
                           (T(a) != '' and r.catfirst == 0, '类别名称重复（只认第一个）'),
                           (T(a) != '' and T(r.type) == '', '类型没选'),
                           (T(a) != '' and r.cattype < 1, '类型只选 ' + '、'.join(CAT_TYPES)),
                           (T(a) != '' and bkc < 0, '板块只选 运输、商贸、公共'),
                           (T(a) != '' and r.catgrp < 0, '费用组只选 ' + '、'.join(VG)),
                           (not numok(r.mon), '默认摊销月数要填数字'),
                           (T(a) != '' and T(r.bk) != '' and r.cattype not in (CT['费用'], CT['其他收入'], CT['车辆费用']),
                            '注意：只有费用、其他收入才用板块（这个不算）'),
                           (T(a) != '' and T(r.grp) != '' and r.cattype != CT['车辆费用'], '注意：只有车辆费用才用费用组（这个不算）')])
        vlist = [r.name for r in self.cat if r.catok == 1 and r.cattype == CT['车辆费用']]
        for i, r in enumerate(self.cat):
            r.vcl = vlist[i] if i < len(vlist) else ''

    def cat_first(self, t):
        for r in self.cat:
            if r.cattype == t:
                return '' if r.name is None else (num_text(r.name) if isnum(r.name) else str(r.name))
        return ''

    def cat_named(self, name, t):
        for r in self.cat:
            if isinstance(r.name, str) and r.name == name:
                return r.name
        return self.cat_first(t)

    def cat_of(self, x):
        t = T(x)
        if t == '':
            return 0
        return self.match(t, self.cat_names) or -1

    def acc_of(self, x):
        t = T(x)
        if t == '':
            return 0
        return self.match(t, self.acc_names)

    # ------------------------------------------------------------------ 往来单位
    def units(self):
        self.dw = self.rows_of('dw', N_DW)
        self.dw_names = [self.inp(r, 'name') for r in self.dw]
        cnt = 0
        for r in self.dw:
            g = lambda k: self.inp(r, k)
            a = g('name')
            empty = T(a) == '' and T(g('type')) == '' and N(g('ar0')) == 0 and N(g('ap0')) == 0 and N(g('o0')) == 0
            r.first = 0 if T(a) == '' else (1 if self.match(T(a), self.dw_names) == r.j else 0)
            r.type_i = 0 if T(a) == '' else code_of(g('type'), DW_TYPES)
            rt, frt = rate_of(g('rate')), rate_of(g('frate'))
            r.ok = 1 if (r.first == 1 and r.type_i > 0 and not wild(a) and not spaced(a) and numok(g('ar0'), g('ap0'), g('o0'))
                         and (T(g('rate')) == '' or rt != '') and (T(g('frate')) == '' or frt != '')) else 0
            r.rate_u = -1 if rt == '' else rt
            r.frate_u = 0 if frt == '' else frt
            cnt = cnt + 1 if r.ok == 1 else cnt
            r.cnt = cnt if r.ok == 1 else 0
            r.tip = '' if empty else chain([
                (wild(a), WILD_MSG), (spaced(a), SPACE_MSG), (T(a) == '', '缺名称'), (r.first == 0, '名称重复（只认第一个）'),
                (T(g('type')) == '', '类型没选'), (r.type_i < 1, '类型只选 ' + '、'.join(DW_TYPES)),
                (not numok(g('ar0'), g('ap0'), g('o0')), '期初要填数字'),
                (T(g('rate')) != '' and rt == '', '开票税点要填数字（13% 这样）'),
                (T(g('frate')) != '' and frt == '', '运费税点要填数字（9% 这样）')])
            r.name = a
            r.ar0, r.ap0, r.o0 = N(g('ar0')), N(g('ap0')), N(g('o0'))
            r.contact = g('contact')
            r.type = g('type')

    # ------------------------------------------------------------------ 车辆信息（先要车号键，人员、拉运…都用）
    def vehicles_keys(self):
        self.cl = self.rows_of('cl', N_CL)
        self.cl_keys = []
        for r in self.cl:
            no = self.inp(r, 'no')
            r.key = '' if T(no) == '' else '#' + T(no)
            self.cl_keys.append(r.key)
        for r in self.cl:
            r.first = 0 if r.key == '' else (1 if self.match(r.key, self.cl_keys) == r.j else 0)

    def persons(self):
        self.ry = self.rows_of('ry', N_RY)
        self.ry_names = [self.inp(r, 'name') for r in self.ry]
        cnt = 0
        for r in self.ry:
            g = lambda k: self.inp(r, k)
            a = g('name')
            empty = (T(a) == '' and T(g('post')) == '' and T(g('veh')) == '' and N(g('base')) == 0 and N(g('b0')) == 0
                     and N(g('w0')) == 0)
            post = 1 if T(g('post')) == '' else code_of(g('post'), POSTS)
            r.first = 0 if T(a) == '' else (1 if self.match(T(a), self.ry_names) == r.j else 0)
            r.post_i = 0 if T(a) == '' else post
            pb = POST_BK.get(r.post_i, 0)
            r.bk = self.calc(r, 'bk', '' if empty else bk_name(max(0, pb)))
            r.bk_i = 0 if T(r.bk) == '' else code_of(r.bk, BKS)
            r.v = self.veh_raw(g('veh'))
            r.ok = 1 if (r.first == 1 and r.post_i > 0 and r.bk_i > 0 and not wild(a) and not spaced(a)
                         and numok(g('base'), g('b0'), g('w0')) and numok(g('lic'), g('qual'), g('join'))) else 0
            r.e1, r.e2 = due_of(g('lic'), False), due_of(g('qual'), False)
            cnt = cnt + 1 if r.ok == 1 else cnt
            r.cnt = cnt if r.ok == 1 else 0
            e = [x for x in (r.e1, r.e2) if x > 0]
            r.mind = min(e) if e else 0
            st = g('state')
            if T(a) == '' or st == '离职':
                r.remind = ''
            else:
                r.remind = self.remind_text([(r.e1, '驾驶证'), (r.e2, '从业资格证')])
            r.tip = '' if empty else chain([
                (wild(a), WILD_MSG), (spaced(a), SPACE_MSG), (T(a) == '', '缺姓名'),
                (r.first == 0, '姓名重复（只认第一个；同名的加个字区分）'),
                (r.post_i < 1, '岗位只选 ' + '、'.join(POSTS)), (r.bk_i <= 0, '板块只选 运输、商贸、公共'),
                (not numok(g('base'), g('b0'), g('w0')), '基本工资、期初备用金、期初应付工资要填数字'),
                (not numok(g('lic'), g('qual'), g('join')), '日期要填真的日期'),
                (T(st) != '' and code_of(st, STATES) < 1, '状态只选 在职、离职'),
                (r.v < 0, '注意：常开车号不在【车辆信息】')])
            r.name = a
            r.base, r.b0, r.w0 = g('base'), N(g('b0')), N(g('w0'))
            r.state = st
            r.veh = g('veh')
            r.phone = g('phone')

    def remind_text(self, items):
        txt = ''
        for x, lab in items:
            if x == 0:
                continue
            if x < self.remind:
                txt += f'{lab}已过期{self.remind - x}天；'
            elif x - self.remind <= self.days:
                txt += f'{lab}还有{x - self.remind}天；'
        return txt[:-1] if txt else ''

    def vehicles(self):
        cnt = 0
        rate = self.salv
        # kind_i first (挂车的主车要看主车那一行的车型)
        for r in self.cl:
            kd = self.inp(r, 'kind')
            r.kind_i = 1 if T(kd) == '' else code_of(kd, KIND_TYPES)
        for r in self.cl:
            g = lambda k: self.inp(r, k)
            a = g('no')
            empty = T(a) == '' and T(g('own')) == '' and T(g('owner')) == '' and N(g('cost')) == 0
            r.months = self.calc(r, 'months', '' if (empty or N(g('cost')) <= 0) else self.vmonths)
            r.own_i = 0 if T(g('own')) == '' else max(-1, code_of(g('own'), OWN_TYPES))
            r.q = 0 if T(g('settle')) == '' else (self.match(T(g('settle')), self.dw_names) or -1)
            r.mode_i = 1 if T(g('mode')) == '' else code_of(g('mode'), MODE_TYPES)
            r.fa = 1 if N(g('cost')) > 0 else 0
            buy, disp = g('buy'), g('disp')
            r.acq = self.mon(int(buy)) if isnum(buy) else 0
            r.di = self.mon(int(disp)) if isnum(disp) else FAR
            mrow = 0 if T(g('main')) == '' else self.match('#' + T(g('main')), self.cl_keys)
            main_ok = mrow > 0 and self.cl[mrow - 1].kind_i == 1
            nums = numok(g('cut'), g('cost'), g('pre'), g('damt'), g('jq_a'), g('tax'), g('sy_a'), g('yw_a'))
            dates_ok = all(T(g(k)) == '' or isnum(g(k)) for k in CL_DATES)
            okb = (r.key != '' and r.first == 1 and r.own_i > 0 and r.kind_i > 0 and (r.kind_i == 1 or main_ok) and r.q >= 0
                   and r.mode_i > 0 and nums and dates_ok)
            ok = okb and (r.fa == 0 or (r.kind_i == 1 and isnum(buy) and N(r.months) > 0 and (T(g('pre')) == '' or r.acq < 1))) and \
                (T(disp) == '' or (isnum(disp) and 1 <= r.di <= N_MON and (r.fa == 0 or N(disp) >= N(buy))))
            r.ok = 1 if ok else 0
            r.mrow = mrow
            r.cost, r.damt, r.cut = N(g('cost')), N(g('damt')), N(g('cut'))
            r.no = a
            r.drv = g('drv')
            r.phone = g('phone')
            r.settle = g('settle')
            # 折旧
            r.cap = 0 if (not ok or r.fa == 0) else max(0, rnd(r.cost * (1 - rate)))
            r.mdep = '' if (not ok or r.fa == 0 or N(r.months) <= 0) else rnd(r.cap / N(r.months))
            if not ok or r.fa == 0 or r.acq >= 1:
                r.base = 0
            else:
                pre = g('pre')
                r.base = min(r.cap, N(pre) if T(pre) != '' else min(max(0, -r.acq), N(r.months)) * N(r.mdep))
            r.s1 = FAR if (not ok or r.fa == 0) else max(r.acq + 1, 1)
            r.n = 0 if N(r.mdep) <= 0 else max(0, roundup0(rnd((r.cap - r.base) / N(r.mdep), 6) - 0.01))
            r.last = 0 if r.n == 0 else r.s1 + r.n - 1
            r.adj = 0 if r.n == 0 else rnd(r.cap - r.base - N(r.mdep) * r.n)
            r.end = 0 if r.n == 0 else min(r.last, r.di)
            r.adjm = r.last if (r.n > 0 and r.last <= r.di) else 0
            r.cumd = 0 if (not ok or r.di == FAR) else (r.base + N(r.mdep) * max(0, r.end - r.s1 + 1)
                                                         + (r.adj if (r.adjm > 0 and r.adjm <= r.di) else 0))
            r.onet = r.cost - r.base if (ok and r.fa == 1 and r.acq < 1) else 0
            r.isnew = 1 if (ok and r.fa == 1 and r.acq >= 1) else 0
            r.gain = rnd(r.damt - (r.cost - r.cumd if r.fa == 1 else 0)) if (ok and 1 <= r.di <= N_MON) else 0
            cnt = cnt + 1 if ok else cnt
            r.cnt = cnt if ok else 0
            s4 = N(g('jq_a')) + N(g('tax')) + N(g('sy_a')) + N(g('yw_a'))
            r.prem = '' if s4 == 0 else s4
            r.e = [due_of(g(k), k in DUE_MONTHLY) for k, _ in DUE_ITEMS]
            pos = [x for x in r.e if x > 0]
            r.mind = min(pos) if pos else 0
            r.remind = '' if T(a) == '' else self.remind_text(list(zip(r.e, [lab for _, lab in DUE_ITEMS])))
            r.next = '' if (T(a) == '' or r.mind == 0) else r.mind
            fa = r.fa
            r.tip = '' if empty else chain([
                (wild(a), WILD_MSG), (T(a) == '', '缺车号'), (r.first == 0, '车号重复（只认第一个）'),
                (T(g('own')) == '', '类别没选（自有、外部）'), (r.own_i < 1, '类别只选 自有、外部'),
                (r.kind_i < 1, '车型只选 主车、挂车（空＝主车）'),
                (r.kind_i == 2 and T(g('main')) == '', '挂车要填所属主车'),
                (r.kind_i == 2 and mrow == 0, '所属主车不在这张表'),
                (r.kind_i == 2 and not main_ok, '所属主车要是主车（不能是挂车）'),
                (r.q < 0, '结算单位不在【往来单位】表'), (r.mode_i < 1, '结算方式只选 扣费用、只结运费'),
                (not nums, '运价扣减、原值、开账前已提、处置价款、保险金额要填数字'),
                (not dates_ok, '日期要填真的日期（2026-8-15 这样）'),
                (fa == 1 and r.kind_i == 2, '挂车的原值填在主车上（挂车不单独算折旧）'),
                (fa == 1 and not isnum(buy), '有原值要填购置日期'),
                (fa == 1 and N(r.months) <= 0, '缺折旧月数'),
                (fa == 1 and isnum(disp) and N(disp) < N(buy), '处置日期早于购置日期'),
                (fa == 1 and T(g('pre')) != '' and r.acq >= 1, '开账以后买的，开账前已提折旧不用填'),
                (isnum(disp) and r.di > N_MON, MON_MSG),
                (isnum(disp) and r.di < 1, '（开账前已处置，不计）'),
                (r.own_i == 2 and T(g('settle')) == '' and r.kind_i == 1, '注意：外部车没填结算单位（它的运费付不出去）'),
                (r.own_i == 1 and (T(g('settle')) != '' or T(g('mode')) != '' or N(g('cut')) != 0),
                 '注意：结算单位、结算方式、运价扣减只有外部车用'),
                (fa == 1 and r.own_i == 2, '注意：外部车一般不填原值（填了会算折旧）'),
                (N(g('damt')) != 0 and not isnum(disp), '注意：填了处置价款，没填处置日期（不算）')])
        for r in self.cl:
            r.mv = 0 if r.ok == 0 else (r.mrow if r.kind_i == 2 else r.j)
        self.cl_disp = {r.j: N(self.inp(r, 'disp')) for r in self.cl}

    # ------------------------------------------------------------------ 线路运价
    def routes(self):
        self.xl = self.rows_of('xl', N_XL)
        nks = []
        for r in self.xl:
            a = self.inp(r, 'name')
            r.nk = '' if T(a) == '' else T(a)
            nks.append(r.nk)
        self.xl_nk = nks
        seen = []
        cnt = 0
        for r in self.xl:
            g = lambda k: self.inp(r, k)
            a = g('name')
            empty = T(a) == '' and T(g('cust')) == '' and N(g('price')) == 0
            r.f = 0 if r.nk == '' else self.match(r.nk, nks)
            r.way_i = 1 if T(g('way')) == '' else code_of(g('way'), WAYS)
            r.cway_i = r.way_i if T(g('cway')) == '' else code_of(g('cway'), WAYS)
            r.mway_i = 1 if T(g('mway')) == '' else code_of(g('mway'), MWAYS)
            r.cust_i = 0 if T(g('cust')) == '' else (self.match(T(g('cust')), self.dw_names) or -1)
            need_coef = r.way_i == 2 or r.cway_i == 2 or r.mway_i == 2
            nums = numok(g('dist'), g('coef'), g('price'), g('perkm'), g('eprice'), g('cprice'), g('mprice'))
            st_cell = g('start')
            okb = (r.f > 0 and not wild(a) and nums and r.way_i > 0 and r.cway_i > 0 and r.mway_i > 0 and r.cust_i >= 0
                   and (T(st_cell) == '' or isnum(st_cell)) and (not need_coef or N(g('coef')) > 0))
            if r.f == 0:
                r.dup = 0
            else:
                crit = st_cell if isnum(st_cell) else None
                n_ = 0
                for x in self.xl[:r.j]:
                    xs_ = self.inp(x, 'start')
                    if x.get('f') != r.f and x is not r:
                        continue
                    if crit is None:
                        n_ += 1 if T(xs_) == '' else 0
                    else:
                        n_ += 1 if (isnum(xs_) and xs_ == crit) else 0
                r.dup = 1 if n_ > 1 else 0
            r.ok = 1 if (okb and r.dup == 0) else 0
            st = int(st_cell) if isnum(st_cell) else 0
            r.vk = r.f * 100000 + st if r.ok == 1 else 0
            if isnum(g('price')):
                r.price_u = g('price')
            elif isnum(g('dist')) and isnum(g('perkm')):
                r.price_u = rnd(g('dist') * g('perkm'), 4)
            else:
                r.price_u = ''
            r.eprice_u = g('eprice') if isnum(g('eprice')) else r.price_u
            if r.f == r.j and r.nk != '':
                cnt += 1
                r.cnt = cnt
            else:
                r.cnt = 0
            for k in ('cust', 'goods', 'from', 'to', 'coef', 'cprice', 'mprice'):
                r[k] = g(k)
            r.tip = '' if empty else chain([
                (wild(a), WILD_MSG), (T(a) == '', '缺线路名称'),
                (T(st_cell) != '' and not isnum(st_cell), '起用日期要填日期'),
                (r.dup == 1, '同一条线路、同一个起用日期有两行（只认上面那行）'),
                (r.cust_i < 0, '结账单位不在【往来单位】表'), (not nums, '运距、系数、单价要填数字'),
                (r.way_i < 1, '计价方式只选 按吨、按方、按车'), (r.cway_i < 1, '提成方式只选 按吨、按方、按车'),
                (r.mway_i < 1, '料计价只选 按吨、按方'),
                (need_coef and N(g('coef')) <= 0, '按方的要填系数（吨／方，方数＝净重÷系数）'),
                (r.price_u == '' and T(g('cust')) != '', '注意：没有运价（拉运登记要自己填单价）')])
        ul = [r.nk for r in self.xl if r.cnt > 0]
        for i, r in enumerate(self.xl):
            r.ul = ul[i] if i < len(ul) else ''

    def route_row(self, rf, du):
        if rf <= 0:
            return rf
        lo, hi = rf * 100000, rf * 100000 + du
        cands = [r.vk for r in self.xl if lo <= r.vk <= hi]
        mx = max(cands) if cands else 0
        if mx == 0:
            return rf
        for r in self.xl:
            if r.vk == mx:
                return r.j
        return rf

    # ------------------------------------------------------------------ 拉运登记
    def trips(self):
        self.ly = self.rows_of('ly', N_LY)
        for r in self.ly:
            g = lambda k: self.inp(r, k)
            content = any(T(g(k)) != '' for k in ('date', 'veh', 'route', 'no', 'gross', 'tare', 'disc', 'inner'))
            r.content = content
            date = g('date')
            r.du = int(date) if isnum(date) else 0
            r.v = self.veh_main(g('veh'))
            v = r.v
            r.own = self.cl[v - 1].own_i if v > 0 else 0
            rt = g('route')
            r.rf = 0 if T(rt) == '' else (self.match(T(rt), self.xl_nk) or -1)
            r.rr = self.route_row(r.rf, r.du)
            has_r = r.rr > 0
            X = self.xl[max(1, r.rr) - 1]
            nc = lambda val: val if content else ''
            txt = lambda x: '' if x is None else (num_text(x) if isnum(x) else str(x))
            r.drv = self.calc(r, 'drv', nc(txt(self.cl[v - 1].drv) if v > 0 else ''))
            r.cust = self.calc(r, 'cust', nc(txt(X.cust) if has_r else ''))
            r.goods = self.calc(r, 'goods', nc(txt(X.goods) if has_r else ''))
            r['from'] = self.calc(r, 'from', nc(txt(X['from']) if has_r else ''))
            r.to = self.calc(r, 'to', nc(txt(X.to) if has_r else ''))
            gr, ta = g('gross'), g('tare')
            r.net = self.calc(r, 'net', nc(rnd(gr - ta) if isnum(gr) and isnum(ta) else ''))
            r.coef = self.calc(r, 'coef', nc(X.coef if (has_r and N(X.coef) > 0) else ''))
            r.vol = self.calc(r, 'vol', nc(r.net / r.coef if (isnum(r.net) and N(r.coef) > 0) else ''))
            r.way = self.calc(r, 'way', nc(WAYS[X.way_i - 1] if (has_r and X.way_i > 0) else ''))
            r.way_i = 1 if T(r.way) == '' else code_of(r.way, WAYS)
            r.qty = N(r.net) if r.way_i == 1 else N(r.vol) if r.way_i == 2 else 1 if r.way_i == 3 else 0
            r.price = self.calc(r, 'price', nc(X.price_u if (has_r and isnum(X.price_u)) else ''))
            r.fee = self.calc(r, 'fee', nc(rnd(r.qty * r.price) if isnum(r.price) else ''))
            r.cway_i = X.cway_i if has_r else max(1, r.way_i)
            r.cqty = N(r.net) if r.cway_i == 1 else N(r.vol) if r.cway_i == 2 else 1 if r.cway_i == 3 else 0
            r.mway_i = X.mway_i if has_r else 1
            r.mqty = N(r.vol) if r.mway_i == 2 else N(r.net)
            r.mprice = self.calc(r, 'mprice', nc(X.mprice if (has_r and isnum(X.mprice)) else ''))
            r.mat = self.calc(r, 'mat', nc(rnd(r.mqty * r.mprice) if isnum(r.mprice) else ''))
            cut = N(self.cl[max(1, v) - 1].cut)
            r.eprice = self.calc(r, 'eprice', nc(X.eprice_u - cut if (r.own == 2 and has_r and isnum(X.eprice_u)) else ''))
            r.efee = self.calc(r, 'efee', nc(rnd(r.qty * r.eprice) if (r.own == 2 and isnum(r.eprice)) else ''))
            r.cprice = self.calc(r, 'cprice', nc(X.cprice if (r.own == 1 and has_r and isnum(X.cprice)) else ''))
            r.comm = self.calc(r, 'comm', nc(rnd(r.cqty * r.cprice) if (r.own == 1 and isnum(r.cprice)) else ''))
            disc = g('disc')
            inner = g('inner')
            r.isin = 1 if T(inner) == '是' else 0
            r.d = self.person_of(r.drv)
            r.p = self.unit_of(r.cust)
            r.q = self.cl[max(1, v) - 1].q if r.own == 2 else 0
            p, d, q_ = r.p, r.d, r.q
            md = self.mon(r.du)
            r.md = md
            nums = numok(gr, ta, r.net, r.coef, r.vol, r.price, r.fee, disc, r.mprice, r.mat, r.eprice, r.efee, r.cprice, r.comm)
            inner_ok = T(inner) in ('', '是', '否')
            route_ok = T(rt) == '' or (r.rr > 0 and self.xl[r.rr - 1].ok == 1)
            amt_any = N(r.fee) != 0 or N(disc) != 0 or N(r.mat) != 0
            okc = (r.du >= self.open and md <= N_MON and self.vv(v) and nums and r.way_i > 0 and inner_ok and route_ok
                   and (r.isin == 1 or not amt_any or self.pv(p)) and (T(r.cust) == '' or p > 0)
                   and not (r.isin == 1 and N(r.mat) != 0)
                   and (r.own != 2 or N(r.efee) == 0 or self.pv(q_)) and (r.own != 1 or N(r.comm) == 0 or self.dvv(d)))
            r.ok = 1 if okc else 0
            ok = r.ok == 1
            r.mi = md if ok else 0
            r.fnet = rnd(N(r.fee) - N(disc)) if ok else 0
            r.cu = N(r.comm) if (ok and r.own == 1 and d > 0) else 0
            r.eu = N(r.efee) if (ok and r.own == 2 and q_ > 0) else 0
            r.mu = N(r.mat) if (ok and r.isin == 0) else 0
            if ok and r.isin == 0 and p > 0:
                fr = N(self.dw[p - 1].frate_u)
                r.ftax = rnd(r.fnet / (1 + fr) * fr)
            else:
                r.ftax = 0
            if ok and r.mu != 0 and p > 0:
                rt_ = self.dw[p - 1].rate_u
                r.mtax = rnd(r.mu / (1 + rt_) * rt_) if N(rt_) > 0 else 0
            else:
                r.mtax = 0
            r.sk = r.du * 100000 + SK_OFF['ly'] + r.j if (ok and r.isin == 0 and p > 0) else 0
            r.ske = r.du * 100000 + SK_OFF['lye'] + r.j if (ok and r.own == 2 and q_ > 0) else 0
            r.vk = r.du * 100000 + VK_OFF['ly'] + r.j if ok else 0
            r.disc = disc
            r.no = g('no')
            r.veh = g('veh')
            veh = g('veh')
            r.tip = '' if not content else chain(self.datechk(date, r.du, '没填日期', '（开账以前的，不算）') + [
                (T(veh) == '', '没填车号'),
                (v < 0, '车号不在【车辆信息】（外部车也要先登记）'),
                (not self.vv(v), '【车辆信息】这台车那一行有问题'),
                (T(rt) != '' and r.rf < 0, '线路不在【线路运价】'),
                (not route_ok, '【线路运价】这条线路那一行有问题'),
                (not nums, '重量、单价、金额要填数字'),
                (r.way_i < 1, '计价方式只选 按吨、按方、按车'),
                (not inner_ok, '商贸自运只填「是」（不是的空着）'),
                (r.isin == 0 and amt_any and T(r.cust) == '', '没填结账单位（运费向谁收）'),
                (p < 0, '结账单位不在【往来单位】'),
                (p > 0 and not self.pv(p), '【往来单位】这个单位那一行有问题'),
                (r.isin == 1 and N(r.mat) != 0, '商贸自运的不填料款（货款记在商贸销售）'),
                (r.own == 2 and N(r.efee) != 0 and q_ == 0, '外部车没设结算单位（【车辆信息】）'),
                (r.own == 2 and N(r.efee) != 0 and not self.pv(q_), '外部车的结算单位那一行有问题'),
                (r.own == 1 and N(r.comm) != 0 and T(r.drv) == '', '有提成要填驾驶员'),
                (r.own == 1 and N(r.comm) != 0 and d < 0, '驾驶员不在【人员】（提成算不到人）'),
                (r.own == 1 and N(r.comm) != 0 and not self.dvv(d), '【人员】这个驾驶员那一行有问题'),
                (r.own == 2 and N(r.comm) != 0, '注意：外部车不算提成（这个不算）'),
                (r.own == 1 and N(r.efee) != 0, '注意：自有车不用外部车运费（这个不算）'),
                (r.isin == 0 and N(r.fee) == 0 and N(r.mat) == 0, '注意：没有运费（单价或数量没填）'),
                (N(r.net) > 200, '注意：净重超过 200，是不是填成公斤了？'),
                (isnum(r.net) and isnum(gr) and isnum(ta) and abs(r.net - (gr - ta)) > 0.005, '注意：净重跟毛重－皮重不一样'),
                (r.way_i == 2 and N(r.vol) == 0, '注意：按方计价，方数是 0（系数或净重没填）'),
                (r.own == 1 and T(r.drv) != '' and d < 0, '注意：驾驶员不在【人员】'),
                (r.own == 2 and N(r.efee) == 0, '注意：外部车没有外部车运费')])
            r.err = 1 if red(r.tip) else 0

    # ------------------------------------------------------------------ 车辆费用
    def costs(self):
        self.fy = self.rows_of('fy', N_FY)
        for r in self.fy:
            g = lambda k: self.inp(r, k)
            content = any(T(g(k)) != '' for k in ('date', 'veh', 'cat', 'unit', 'memo', 'qty', 'uprice', 'note'))
            date = g('date')
            r.du = int(date) if isnum(date) else 0
            r.v = self.veh_main(g('veh'))
            v = r.v
            r.own = self.cl[v - 1].own_i if v > 0 else 0
            r.cat_i = self.cat_of(g('cat'))
            cat_i = r.cat_i
            nc = lambda val: val if content else ''
            dv_ = self.cl[v - 1].drv if v > 0 else None
            r.drv = self.calc(r, 'drv', nc(('' if dv_ is None else str(dv_)) if v > 0 else ''))
            qty, up = g('qty'), g('uprice')
            r.amt = self.calc(r, 'amt', nc(rnd(qty * up) if (isnum(qty) and isnum(up)) else ''))
            unit = g('unit')
            r.pay = self.calc(r, 'pay', nc('挂账' if T(unit) != '' else '司机垫付'))
            mode_v = self.cl[max(1, v) - 1].mode_i
            r.ded = self.calc(r, 'ded', nc(('否' if mode_v == 2 else '是') if r.own == 2 else ''))
            cm = self.cat[max(1, cat_i) - 1].catmon if cat_i > 0 else 0
            r.months = self.calc(r, 'months', nc(cm if (cat_i > 0 and cm > 1) else ''))
            r.d = self.person_of(r.drv)
            r.p = self.unit_of(unit)
            r.grp = self.cat[cat_i - 1].catgrp if cat_i > 0 else 0
            r.pay_i = (1 if T(unit) != '' else 2) if T(r.pay) == '' else code_of(r.pay, PAYS)
            if r.own != 2:
                r.ded_i = 0
            elif T(r.ded) == '':
                r.ded_i = 0 if mode_v == 2 else 1
            else:
                r.ded_i = 1 if T(r.ded) == '是' else (0 if T(r.ded) == '否' else -1)
            r.q = self.cl[max(1, v) - 1].q if r.own == 2 else 0
            r.pre = 1 if (r.du > 0 and r.du < self.open) else 0
            r.n = max(1, int(r.months)) if isnum(r.months) else 1
            md = self.mon(r.du)
            r.s = md if r.du > 0 else 0
            r.e = r.s + r.n - 1
            nums = numok(qty, up, r.amt, r.months, g('km'))
            ctype = self.cat[max(1, cat_i) - 1].cattype if cat_i != 0 else self.cat[0].cattype
            if cat_i < 0:
                ctype = self.cat[0].cattype
            cat_ok = cat_i > 0 and self.cat[cat_i - 1].catok == 1 and ctype == CT['车辆费用']
            p, d, q_ = r.p, r.d, r.q
            pre, pay_i, ded_i = r.pre, r.pay_i, r.ded_i
            okc = (r.du > 0 and ((pre == 1 and r.e >= 1) or (pre == 0 and md <= N_MON)) and self.vv(v) and cat_ok and nums
                   and N(r.amt) != 0 and pay_i > 0 and ded_i >= 0 and (pre == 1 or pay_i != 1 or self.pv(p))
                   and (pre == 1 or pay_i != 2 or self.dvv(d)) and (r.own != 2 or ded_i != 1 or pre == 1 or self.pv(q_)))
            r.ok = 1 if okc else 0
            ok = okc
            r.mi = md if (ok and pre == 0) else 0
            r.mamt = rnd(N(r.amt) / r.n) if ok else 0
            r.last = rnd(N(r.amt) - r.mamt * (r.n - 1)) if ok else 0
            r.costf = (0 if (r.own == 2 and ded_i == 1) else 1) if ok else 0
            r.post = 1 if (ok and pre == 0) else 0
            r.sk = r.du * 100000 + SK_OFF['fy'] + r.j if (r.post == 1 and pay_i == 1 and p > 0) else 0
            r.skd = r.du * 100000 + SK_OFF['fyd'] + r.j if (r.post == 1 and r.own == 2 and ded_i == 1 and q_ > 0) else 0
            r.vk = r.du * 100000 + VK_OFF['fy'] + r.j if r.post == 1 else 0
            r.md = md
            r.veh = g('veh')
            r.unit = unit
            r.memo = g('memo')
            r.cat = g('cat')
            r.qty = qty
            r.tip = '' if not content else chain(self.datechk(date, r.du, '没填日期') + [
                (pre == 0 and md > N_MON, MON_MSG),
                (pre == 1 and r.e < 1, '（开账以前的，已经摊完，不算）'),
                (T(g('veh')) == '', '没填车号（不分车的费用记资金台帐）'),
                (v < 0, '车号不在【车辆信息】'),
                (not self.vv(v), '【车辆信息】这台车那一行有问题'),
                (T(g('cat')) == '', '没选费用类别'),
                (cat_i < 0, '费用类别不在【基础资料】③'),
                (ctype != CT['车辆费用'], '费用类别要选「车辆费用」类型的（加气、修车…）'),
                (not cat_ok, '【基础资料】③ 这个类别那一行有问题'),
                (not nums, '数量、单价、金额、摊销月数要填数字'),
                (N(r.amt) == 0, '没填金额'),
                (pay_i < 1, '付款方式只选 挂账、司机垫付'),
                (ded_i < 0, '从运费扣只填 是、否'),
                (pre == 0 and pay_i == 1 and T(unit) == '', '挂账要填单位（欠谁）'),
                (pre == 0 and pay_i == 1 and p < 0, '单位不在【往来单位】'),
                (pre == 0 and pay_i == 1 and not self.pv(p), '【往来单位】这个单位那一行有问题'),
                (pre == 0 and pay_i == 2 and T(r.drv) == '', '司机垫付要填驾驶员'),
                (pre == 0 and pay_i == 2 and d < 0, '驾驶员不在【人员】（备用金算不到人）'),
                (pre == 0 and pay_i == 2 and not self.dvv(d), '【人员】这个驾驶员那一行有问题'),
                (pre == 0 and r.own == 2 and ded_i == 1 and q_ == 0, '外部车没设结算单位（扣不了运费）'),
                (pre == 0 and r.own == 2 and ded_i == 1 and not self.pv(q_), '外部车的结算单位那一行有问题'),
                (pre == 1, '（开账以前付的：只算开账以后摊的部分）'),
                (r.own == 1 and T(r.ded) != '', '注意：自有车不用填从运费扣（不算）'),
                (pay_i == 2 and T(unit) != '', '注意：司机垫付的，单位只是备注（不记欠单位）')])
            r.err = 1 if red(r.tip) else 0

    # ------------------------------------------------------------------ 资金台帐
    def cash(self):
        self.zj = self.rows_of('zj', N_ZJ)
        C = CT
        cur = {}
        for r in self.zj:
            g = lambda k: self.inp(r, k)
            content = (T(g('date')) != '' or N(g('inc')) != 0 or N(g('out')) != 0 or T(g('memo')) != '' or T(g('party')) != ''
                       or T(g('veh')) != '' or T(g('peer')) != '')
            inc, out = g('inc'), g('out')
            r.p = self.unit_of(g('party'))
            r.d = self.person_of(g('party'))
            p, d = r.p, r.d
            inc_pos = N(inc) > 0
            if not content:
                dcat = ''
            elif T(g('peer')) != '':
                dcat = self.cat_first(C['内部转账'])
            elif d > 0 and p <= 0:
                post = self.ry[d - 1].post_i
                if inc_pos:
                    dcat = self.cat_named('司机还款', C['司机往来'])
                elif post == 1:
                    dcat = self.cat_named('司机预支', C['司机往来'])
                else:
                    dcat = self.cat_first(C['发工资'])
            elif p > 0:
                ptype = self.dw[p - 1].type_i
                if ptype == 1 and inc_pos:
                    dcat = self.cat_first(C['收款'])
                elif ptype == 1:
                    dcat = self.cat_first(C['付款'])
                elif inc_pos:
                    dcat = self.cat_named('其他收款', C['收款'])
                else:
                    pt = max(1, ptype)
                    dcat = {1: self.cat_first(C['付款']), 2: self.cat_named('付进货款', C['付款']),
                            3: self.cat_named('付外部车运费', C['付款']), 4: self.cat_named('付加气款', C['付款']),
                            5: self.cat_named('付修车款', C['付款']), 6: self.cat_named('付其他欠款', C['付款'])}[pt]
            else:
                dcat = ''
            r.cat = self.calc(r, 'cat', dcat)
            r.cat_i = self.cat_of(r.cat)
            cat_i = r.cat_i
            r.ct = 0 if cat_i <= 0 else self.cat[cat_i - 1].cattype
            ct = r.ct
            cbk = self.cat[max(1, cat_i) - 1].catbk if cat_i != 0 else self.cat[0].catbk
            if cat_i < 0:
                cbk = self.cat[0].catbk
            pl = ct in (C['费用'], C['其他收入'])
            r.bk = self.calc(r, 'bk', (bk_name(cbk) if ct in (C['车辆费用'], C['费用'], C['其他收入']) else '') if content else '')
            date = g('date')
            r.du = int(date) if isnum(date) else 0
            md = self.mon(r.du)
            acct = g('acct')
            if T(acct) == '':
                r.acc_i = 1 if self.acc[0].accok == 1 else 0
            else:
                r.acc_i = self.acc_of(acct)
            ok = (r.du >= self.open and md <= N_MON and r.acc_i > 0 and self.acc[max(1, r.acc_i) - 1].accok == 1 and numok(inc, out)
                  and (N(inc) != 0 or N(out) != 0) and (N(inc) == 0 or N(out) == 0))
            r.ok = 1 if ok else 0
            r.mi = md if ok else 0
            r.acc_t = 0 if r.acc_i == 0 else self.acc[r.acc_i - 1].acctype
            r.grp = self.cat[max(1, cat_i) - 1].catgrp if ct == C['车辆费用'] else 0
            r.v = self.veh_main(g('veh'))
            v = r.v
            r.own = self.cl[v - 1].own_i if v > 0 else 0
            r.q = self.cl[max(1, v) - 1].q if r.own == 2 else 0
            q_ = r.q
            r.ded = 1 if (ct == C['车辆费用'] and r.own == 2 and self.cl[max(1, v) - 1].mode_i != 2) else 0
            pi = self.acc_of(g('peer')) if T(g('peer')) != '' else 0
            r.peer_i = 0 if pi == r.acc_i else pi
            typed = code_of(r.bk, BKS)
            if ct == C['车辆费用']:
                r.bk_u = B_YS
            elif pl:
                r.bk_u = typed if typed > 0 else (-1 if typed < 0 else (cbk if cbk > 0 else B_GG))
            else:
                r.bk_u = 0
            cat_ok = cat_i > 0 and self.cat[cat_i - 1].catok == 1
            veh_bad = T(g('veh')) != '' and not self.vv(v)
            bad = (not cat_ok or (ct in (C['收款'], C['付款'], C['往来款']) and not self.pv(p))
                   or (ct in (C['司机往来'], C['发工资']) and not self.dvv(d)) or (pl and r.bk_u < 1)
                   or (ct == C['车辆费用'] and veh_bad) or (ct == C['车辆费用'] and r.ded == 1 and not self.pv(q_))
                   or (ct == C['购车'] and not self.vv(v)) or (ct == C['内部转账'] and r.peer_i == 0)
                   or (ct != C['内部转账'] and r.peer_i > 0))
            r.eff = 0 if (not ok or ct == 0) else (0 if bad else ct)
            eff = r.eff
            r.net = rnd(N(inc) - N(out)) if ok else 0
            r.su = p if eff in (C['收款'], C['付款']) else (q_ if (eff == C['车辆费用'] and r.ded == 1) else 0)
            r.sk = r.du * 100000 + SK_OFF['zj'] + r.j if r.su > 0 else 0
            r.vk = r.du * 100000 + VK_OFF['zj'] + r.j if (eff == C['车辆费用'] and v > 0) else 0
            r.key = r.acc_i if ok else 0
            r.pkey = r.peer_i if eff == C['内部转账'] else 0
            if r.key > 0:
                prev = cur.get(r.key, N(self.acc[r.key - 1].open))
                r.bal = rnd(prev + N(inc) - N(out))
                cur[r.key] = r.bal
            else:
                r.bal = ''
            if r.pkey > 0:
                prev = cur.get(r.pkey, N(self.acc[r.pkey - 1].open))
                r.pbal = rnd(prev - N(inc) + N(out))
                cur[r.pkey] = r.pbal
            else:
                r.pbal = ''
            r.party = g('party')
            r.memo = g('memo')
            r.veh = g('veh')
            r.inc, r.out = inc, out
            pv_p, dvv_d = self.pv(p), self.dvv(d)
            r.tip = '' if not content else chain(self.datechk(date, r.du, '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】② 期初余额）') + [
                (T(acct) != '' and r.acc_i == 0, '账户不在【基础资料】② 资金账户'),
                (r.acc_i == 0, '【基础资料】还没有账户'),
                (self.acc[max(1, r.acc_i) - 1].accok != 1, '【基础资料】② 这个账户那一行有问题'),
                (not numok(inc, out), '收入、支出要填数字'),
                (N(inc) != 0 and N(out) != 0, '一行只填收入或支出一边'),
                (N(inc) == 0 and N(out) == 0, '没填金额'),
                (T(g('peer')) != '' and r.peer_i == 0, '对方账户不对（不在账户表，或者跟本账户一样）'),
                (T(r.cat) == '', '收支类别没选（从下拉选）'),
                (cat_i < 0, '收支类别不在【基础资料】③'),
                (not cat_ok, '【基础资料】③ 这个类别那一行有问题'),
                (ct in (C['收款'], C['付款'], C['往来款']) and T(g('party')) == '', '收款、付款、往来款要填对方（往来单位）'),
                (ct in (C['收款'], C['付款'], C['往来款']) and p < 0, '对方不在【往来单位】'),
                (ct in (C['收款'], C['付款'], C['往来款']) and not pv_p, '【往来单位】这个单位那一行有问题'),
                (ct in (C['司机往来'], C['发工资']) and T(g('party')) == '', '司机往来、发工资要填对方（人员）'),
                (ct in (C['司机往来'], C['发工资']) and d < 0, '对方不在【人员】'),
                (ct in (C['司机往来'], C['发工资']) and not dvv_d, '【人员】这个人那一行有问题'),
                (pl and r.bk_u == -1, '板块只填 运输、商贸、公共'),
                (ct == C['车辆费用'] and T(g('veh')) != '' and v < 0, '车号不在【车辆信息】'),
                (ct == C['车辆费用'] and veh_bad, '【车辆信息】这台车那一行有问题'),
                (ct == C['车辆费用'] and r.ded == 1 and q_ == 0, '外部车没设结算单位（扣不了运费）'),
                (ct == C['车辆费用'] and r.ded == 1 and not self.pv(q_), '外部车的结算单位那一行有问题'),
                (ct == C['购车'] and T(g('veh')) == '', '购车款要填车号（【车辆信息】的车）'),
                (ct == C['购车'] and not self.vv(v), '车号不在【车辆信息】，或者那一行有问题'),
                (ct == C['内部转账'] and r.peer_i == 0, '内部转账要填对方账户'),
                (ct != C['内部转账'] and r.peer_i > 0, '填了对方账户的，收支类别要选内部转账'),
                (ct == C['车辆费用'] and T(g('veh')) == '', '注意：车辆费用没填车号（算运输的，不分车）'),
                (ct == C['购车'] and r.own == 1 and self.cl[max(1, v) - 1].cost == 0, '注意：这台车没填原值（车款算不到车上）'),
                (T(g('veh')) != '' and ct != C['车辆费用'] and ct != C['购车'], '注意：只有车辆费用、购车款才用车号（这个不算）'),
                (T(r.bk) != '' and not pl and ct != C['车辆费用'], '注意：只有费用、其他收入才用板块（这个不算）'),
                (ct == C['内部转账'] and T(g('party')) != '', '注意：内部转账不用填对方（不算）'),
                (ct == C['收款'] and p > 0 and self.dw[max(1, p) - 1].type_i != 1 and inc_pos, '注意：收款的单位不是客户（算预付冲回）'),
                (ok and N(r.bal) < -0.005 and r.acc_t != 2, '注意：这个账户的余额是负数')])
            r.err = 1 if red(r.tip) else 0

    # ------------------------------------------------------------------ 工资表
    def wages(self):
        self.gz = self.rows_of('gz', N_GZ)
        for r in self.gz:
            g = lambda k: self.inp(r, k)
            content = any(T(g(k)) != '' for k in ('month', 'name', 'allow', 'deduct', 'adj', 'note'))
            nc = lambda val: val if content else ''
            r.d = self.person_of(g('name'))
            d = r.d
            P = self.ry[d - 1] if d > 0 else None
            r.veh = self.calc(r, 'veh', nc(('' if P.veh is None else (num_text(P.veh) if isnum(P.veh) else str(P.veh))) if d > 0 else ''))
            r.base = self.calc(r, 'base', nc(P.base if (d > 0 and N(P.base) != 0) else ''))
            month = g('month')
            r.du = int(month) if isnum(month) else 0
            md = self.mon(r.du)
            r.v = self.veh_main(r.veh)
            r.bk = P.bk_i if d > 0 else 0
            allow, deduct, adj = g('allow'), g('deduct'), g('adj')
            r.total = nc(rnd(N(r.base) + N(allow) - N(deduct) + N(adj)))
            nums = numok(r.base, allow, deduct, adj)
            o = from_ser(self.open)
            first_day = ser(dt.date(o.year, o.month, 1))
            ok = r.du >= first_day and md <= N_MON and self.dvv(d) and nums
            r.ok = 1 if ok else 0
            r.mi = md if ok else 0
            du = from_ser(r.du) if r.du > 0 else None
            r.vk = (eom(du.year, du.month) * 100000 + VK_OFF['gz'] + r.j) if (ok and r.bk == B_YS and r.v > 0) else 0
            r.name = g('name')
            r.tip = '' if not content else chain([
                (T(month) != '' and r.du == 0, DATE_BAD), (r.du == 0, '没填月份'),
                (r.du < first_day, '（开账以前的月份，不算）'), (md > N_MON, MON_MSG),
                (T(g('name')) == '', '没填姓名'), (d < 0, '姓名不在【人员】'),
                (not self.dvv(d), '【人员】这个人那一行有问题'), (not nums, '工资要填数字'),
                (r.v < 0, '注意：车号不在【车辆信息】（不算到车上）')])
            r.err = 1 if red(r.tip) else 0
            r.tot = N(r.total) if ok else 0

    # ------------------------------------------------------------------ 商贸进货
    def purchases(self):
        self.cg = self.rows_of('cg', N_CG)
        for r in self.cg:
            g = lambda k: self.inp(r, k)
            content = any(T(g(k)) != '' for k in ('date', 'party', 'goods', 'veh', 'gross', 'tare', 'price', 'fee', 'fpay', 'buyer', 'note'))
            nc = lambda val: val if content else ''
            gr, ta, pr = g('gross'), g('tare'), g('price')
            r.net = self.calc(r, 'net', nc(rnd(gr - ta) if (isnum(gr) and isnum(ta)) else ''))
            r.amt = self.calc(r, 'amt', nc(rnd(r.net * pr) if (isnum(r.net) and isnum(pr)) else ''))
            date = g('date')
            r.du = int(date) if isnum(date) else 0
            md = self.mon(r.du)
            r.p = self.unit_of(g('party'))
            r.fp = self.unit_of(g('fpay'))
            r.b = self.unit_of(g('buyer'))
            fee = g('fee')
            r.fp_u = 0 if N(fee) == 0 else (r.p if T(g('fpay')) == '' else r.fp)
            nums = numok(gr, ta, r.net, pr, r.amt, fee)
            ok = (r.du >= self.open and md <= N_MON and self.pv(r.p) and T(g('goods')) != '' and nums
                  and (N(r.amt) != 0 or N(fee) != 0) and (N(fee) == 0 or self.pv(r.fp_u)) and (T(g('buyer')) == '' or self.pv(r.b)))
            r.ok = 1 if ok else 0
            r.mi = md if ok else 0
            r.cost = rnd(N(r.amt) + N(fee)) if ok else 0
            r.sk = r.du * 100000 + SK_OFF['cg'] + r.j if ok else 0
            r.fsk = r.du * 100000 + SK_OFF['cgf'] + r.j if (ok and N(fee) != 0 and r.fp_u != r.p) else 0
            r.fee = fee
            r.goods = g('goods')
            r.veh = g('veh')
            r.sa = (N(r.amt) + (N(fee) if r.fp_u == r.p else 0)) if ok else 0
            r.fa = N(fee) if (ok and N(fee) != 0 and r.fp_u != r.p) else 0
            r.tip = '' if not content else chain(self.datechk(date, r.du, '没填日期', '（开账以前的，不算）') + [
                (T(g('party')) == '', '没填供应商'), (r.p < 0, '供应商不在【往来单位】'),
                (not self.pv(r.p), '【往来单位】这个供应商那一行有问题'), (T(g('goods')) == '', '没填货物'),
                (not nums, '重量、单价、金额、运费要填数字'), (N(r.amt) == 0 and N(fee) == 0, '没填金额'),
                (N(fee) != 0 and r.fp < 0, '运费付给的单位不在【往来单位】'),
                (N(fee) != 0 and not self.pv(r.fp_u), '运费付给的单位那一行有问题'),
                (r.b < 0, '购买方不在【往来单位】'), (T(g('buyer')) != '' and not self.pv(r.b), '购买方那一行有问题'),
                (N(r.net) > 200, '注意：净重超过 200，是不是填成公斤了？'),
                (isnum(r.net) and isnum(gr) and isnum(ta) and abs(r.net - (gr - ta)) > 0.005, '注意：净重跟毛重－皮重不一样'),
                (N(fee) == 0 and T(g('fpay')) != '', '注意：没填运费，运费付给不算')])
            r.err = 1 if red(r.tip) else 0

    # ------------------------------------------------------------------ 商贸销售
    def sales(self):
        self.xs = self.rows_of('xs', N_XS)
        for r in self.xs:
            g = lambda k: self.inp(r, k)
            content = any(T(g(k)) != '' for k in ('date', 'party', 'goods', 'veh', 'gross', 'tare', 'price', 'fee', 'inv', 'contract', 'note'))
            nc = lambda val: val if content else ''
            r.p = self.unit_of(g('party'))
            p = r.p
            gr, ta, pr = g('gross'), g('tare'), g('price')
            r.net = self.calc(r, 'net', nc(rnd(gr - ta) if (isnum(gr) and isnum(ta)) else ''))
            r.amt = self.calc(r, 'amt', nc(rnd(r.net * pr) if (isnum(r.net) and isnum(pr)) else ''))
            rate_d = self.dw[p - 1].rate_u if (p > 0 and N(self.dw[p - 1].rate_u) >= 0) else self.rate
            r.rate = self.calc(r, 'rate', nc(rate_d))
            rt = rate_of(r.rate)
            rt = 0 if rt == '' else rt
            inv = g('inv')
            r.tax = self.calc(r, 'tax', nc(rnd(N(r.amt) / (1 + rt) * rt) if T(inv) == '是' else 0))
            date = g('date')
            r.du = int(date) if isnum(date) else 0
            md = self.mon(r.du)
            fee = g('fee')
            nums = numok(gr, ta, r.net, pr, r.amt, fee, r.tax)
            inv_ok = T(inv) in ('', '是', '否')
            ok = (r.du >= self.open and md <= N_MON and self.pv(p) and T(g('goods')) != '' and nums and (N(r.amt) != 0 or N(fee) != 0)
                  and inv_ok and (T(r.rate) == '' or rate_of(r.rate) != ''))
            r.ok = 1 if ok else 0
            r.mi = md if ok else 0
            r.rv = rnd(N(r.amt) + N(fee)) if ok else 0
            r.sk = r.du * 100000 + SK_OFF['xs'] + r.j if ok else 0
            r.fee = fee
            r.goods = g('goods')
            r.veh = g('veh')
            r.price = pr
            r.inv = inv
            r.tip = '' if not content else chain(self.datechk(date, r.du, '没填日期', '（开账以前的，不算）') + [
                (T(g('party')) == '', '没填客户'), (p < 0, '客户不在【往来单位】'),
                (not self.pv(p), '【往来单位】这个客户那一行有问题'), (T(g('goods')) == '', '没填货物'),
                (not nums, '重量、单价、金额、运费、税款要填数字'), (N(r.amt) == 0 and N(fee) == 0, '没填金额'),
                (not inv_ok, '开票只填 是、否'), (T(r.rate) != '' and rate_of(r.rate) == '', '税点要填数字（13% 这样）'),
                (p > 0 and self.dw[max(1, p) - 1].type_i != 1, '注意：这个单位不是客户类型'),
                (N(r.net) > 200, '注意：净重超过 200，是不是填成公斤了？'),
                (isnum(r.net) and isnum(gr) and isnum(ta) and abs(r.net - (gr - ta)) > 0.005, '注意：净重跟毛重－皮重不一样'),
                (T(inv) != '是' and N(r.tax) != 0, '注意：没开票，税款不是 0')])
            r.err = 1 if red(r.tip) else 0
            r.taxv = N(r.tax) if ok else 0

    # ------------------------------------------------------------------ 商贸库存
    def stock(self):
        self.kc = self.rows_of('kc', N_KC)
        for r in self.kc:
            g = lambda k: self.inp(r, k)
            content = any(T(g(k)) != '' for k in ('date', 'goods', 'qty', 'amt', 'note'))
            date = g('date')
            r.du = int(date) if isnum(date) else 0
            md = self.mon(r.du)
            ok = r.du >= self.open and md <= N_MON and numok(g('qty'), g('amt')) and isnum(g('amt'))
            r.ok = 1 if ok else 0
            r.mi = md if ok else 0
            r.amt = N(g('amt'))
            r.tip = '' if not content else chain(self.datechk(date, r.du, '没填盘点日期', '（开账以前的，不算：开账那天的库存填在【基础资料】①）') + [
                (not numok(g('qty'), g('amt')), '数量、金额要填数字'), (not isnum(g('amt')), '没填库存金额（没有了填 0）')])

    # ------------------------------------------------------------------ 往来调整
    def adjust(self):
        self.tz = self.rows_of('tz', N_TZ)
        for r in self.tz:
            g = lambda k: self.inp(r, k)
            content = any(T(g(k)) != '' for k in ('date', 'type', 'party', 'amt', 'veh', 'peer', 'memo'))
            r.typ = code_of(g('type'), TZ_TYPES)
            typ = r.typ
            r.bk = self.calc(r, 'bk', ('运输' if typ in (1, 2, 5) else '公共' if typ == 3 else '') if content else '')
            date = g('date')
            r.du = int(date) if isnum(date) else 0
            md = self.mon(r.du)
            r.p = 0 if typ == 6 else self.unit_of(g('party'))
            r.d = self.person_of(g('party')) if typ == 6 else 0
            r.q = self.unit_of(g('peer')) if typ == 4 else 0
            r.v = self.veh_main(g('veh'))
            typed = code_of(r.bk, BKS)
            if typ in (1, 2):
                r.bk_u = (-1 if typed == 3 else typed) if typed > 0 else (-1 if typed < 0 else B_YS)
            elif typ == 5:
                r.bk_u = B_YS
            elif typ == 3:
                r.bk_u = B_GG
            else:
                r.bk_u = 0
            amt = g('amt')
            p, d, q_, v = r.p, r.d, r.q, r.v
            ok = (r.du >= self.open and md <= N_MON and typ > 0 and numok(amt) and N(amt) > 0 and (typ == 6 or self.pv(p))
                  and (typ != 6 or self.dvv(d)) and (typ != 4 or (self.pv(q_) and q_ != p)) and (r.bk_u > 0 or typ in (4, 6))
                  and (T(g('veh')) == '' or self.vv(v)))
            r.ok = 1 if ok else 0
            r.mi = md if ok else 0
            r.sk = r.du * 100000 + SK_OFF['tz'] + r.j if (ok and typ != 6) else 0
            r.qsk = r.du * 100000 + SK_OFF['tzq'] + r.j if (ok and typ == 4) else 0
            r.vk = r.du * 100000 + VK_OFF['tz'] + r.j if (ok and v > 0 and (typ == 5 or (typ in (1, 2) and r.bk_u == B_YS))) else 0
            r.amt = N(amt)
            r.memo = g('memo')
            r.type = g('type')
            r.tip = '' if not content else chain(self.datechk(date, r.du, '没填日期', '（开账以前的，不算）') + [
                (T(g('type')) == '', '没选类型'), (typ < 1, '类型只选 ' + '、'.join(TZ_TYPES)),
                (not numok(amt), '金额要填数字'), (N(amt) <= 0, '金额填正数'), (T(g('party')) == '', '没填对象'),
                (typ != 6 and p < 0, '对象不在【往来单位】'), (typ != 6 and not self.pv(p), '【往来单位】这个单位那一行有问题'),
                (typ == 6 and d < 0, '备用金抵工资的对象要填【人员】的姓名'), (typ == 6 and not self.dvv(d), '【人员】这个人那一行有问题'),
                (typ == 4 and T(g('peer')) == '', '往来抵账要填对方单位'), (typ == 4 and q_ < 0, '对方单位不在【往来单位】'),
                (typ == 4 and q_ == p, '对方单位跟对象是同一个'), (typ == 4 and not self.pv(q_), '对方单位那一行有问题'),
                (typ in (1, 2) and r.bk_u < 0, '折让的板块只填 运输、商贸'),
                (T(g('veh')) != '' and not self.vv(v), '车号不在【车辆信息】，或者那一行有问题'),
                (T(g('peer')) != '' and typ != 4, '注意：只有往来抵账才用对方单位（不算）'),
                (T(g('veh')) != '' and typ not in (1, 2, 5), '注意：只有折让、外部车扣款才用车号（不算）'),
                (T(g('veh')) != '' and typ in (1, 2) and r.bk_u == B_SM, '注意：商贸的折让不算到车上（车号不算）'),
                (typ == 5 and p > 0 and self.dw[max(1, p) - 1].type_i != 3, '注意：外部车扣款的对象不是外部车主类型')])
            r.err = 1 if red(r.tip) else 0
            r.amtv = r.amt if ok else 0

    # ------------------------------------------------------------------ 发票登记、期初余额
    def invoices(self):
        self.fp = self.rows_of('fp', N_FP)
        for r in self.fp:
            g = lambda k: self.inp(r, k)
            content = any(T(g(k)) != '' for k in ('date', 'party', 'dir', 'amt', 'no'))
            date = g('date')
            r.du = int(date) if isnum(date) else 0
            md = self.mon(r.du)
            r.p = self.unit_of(g('party'))
            r.dir_i = code_of(g('dir'), FP_DIRS)
            ok = r.du >= self.open and md <= N_MON and self.pv(r.p) and r.dir_i > 0 and numok(g('amt')) and N(g('amt')) != 0
            r.ok = 1 if ok else 0
            r.mi = md if ok else 0
            r.amt = N(g('amt'))
            r.tip = '' if not content else chain(self.datechk(date, r.du, '没填日期', '（开账以前的，不算）') + [
                (T(g('party')) == '', '没填单位'), (r.p < 0, '单位不在【往来单位】'), (not self.pv(r.p), '【往来单位】这个单位那一行有问题'),
                (r.dir_i < 1, '开出／收到没选'), (not numok(g('amt')), '金额要填数字'), (N(g('amt')) == 0, '没填金额')])

    def opening(self):
        self.qc = self.rows_of('qc', N_QC)
        items = [t for t, _ in QC_ITEMS]
        for r in self.qc:
            g = lambda k: self.inp(r, k)
            content = any(T(g(k)) != '' for k in ('item', 'amt', 'note'))
            r.it = code_of(g('item'), items)
            r.ok = 1 if (r.it > 0 and numok(g('amt')) and N(g('amt')) != 0) else 0
            r.amt = N(g('amt'))
            r.tip = '' if not content else chain([(T(g('item')) == '', '没选项目'), (r.it < 1, '项目从下拉选'),
                                                  (not numok(g('amt')), '金额要填数字'), (N(g('amt')) == 0, '没填金额')])

    def qc_sum(self, k):
        return sum(r.amt for r in self.qc if r.ok == 1 and r.it == k)

    # ------------------------------------------------------------------ 最后记录日、账户当前余额、红字数
    def last_record(self):
        ds = [self.open]
        for rows in (self.ly, self.zj, self.gz, self.cg, self.xs, self.kc, self.tz, self.fp):
            ds += [r.du for r in rows if r.mi > 0]
        ds += [r.du for r in self.fy if r.mi > 0 and r.pre == 0]
        ds += [int(self.cl_disp[r.j]) for r in self.cl if r.ok == 1 and r.di <= N_MON and self.cl_disp[r.j]]
        self.last_date = max(ds)
        self.last_m = min(N_MON, max(1, self.mon(self.last_date)))

    def account_tail(self):
        for a in self.acc:
            if a.accok != 1:
                a.bal = ''
                continue
            s = N(a.open) + sum(r.net for r in self.zj if r.acc_i == a.j)
            s -= sum(r.net for r in self.zj if r.peer_i == a.j and r.eff == CT['内部转账'])
            a.bal = rnd(s)

    def counts(self):
        def cnt(tips):
            redn = sum(1 for t in tips if t and not t.startswith('注意') and not t.startswith('（'))
            warn = sum(1 for t in tips if t and t.startswith('注意'))
            return redn, warn
        self.cnt = {}
        self.cnt[JC] = cnt([self.set_tip] + [a.tip for a in self.acc] + [c.tip for c in self.cat])
        for sh, rows in ((CLV, self.cl), (RY, self.ry), (DW, self.dw), (XL, self.xl), (LY, self.ly), (FY, self.fy), (ZJ, self.zj),
                         (GZ, self.gz), (CG, self.cg), (XS, self.xs), (KC, self.kc), (TZ, self.tz), (FP, self.fp), (QC, self.qc)):
            self.cnt[sh] = cnt([r.tip for r in rows])
