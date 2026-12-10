"""Independent model of the A116 entry book (worked out from the rules, not from the formulas): every row of every entry sheet — the light
green defaults, the right-hand results, the 问题提示 text, the keys the report book adds up — and the masters (units, employees, accounts,
categories). The report part (one view: year, month, settings) is in tmodel116b."""
import datetime as dt
import math
import re
from layout116 import *
import presets116 as P

EPOCH = dt.date(1899, 12, 30)
DATE_BAD = '日期不对（要填真的日期，例如 2027-1-8）'
WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'


def ser(d):
    return (d - EPOCH).days


def from_ser(n):
    return EPOCH + dt.timedelta(days=int(n))


def isnum(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool)


def rnd(x, n=2):
    """Excel / LibreOffice ROUND: 15 significant digits first, then half away from zero"""
    if x == 0:
        return 0.0
    x = float(f'{x:.15g}')
    q = 10 ** n
    return math.floor(abs(x) * q + 0.5) / q * (1 if x > 0 else -1)


def num_text(x):
    if isinstance(x, float) and x.is_integer():
        return str(int(x))
    return f'{x:.15g}' if isinstance(x, float) else str(x)


def tx(x):
    """TRIM(x&"")"""
    if x is None:
        return ''
    s = num_text(x) if isnum(x) else str(x)
    return ' '.join(w for w in s.split(' ') if w)


def N(x):
    return x if isnum(x) else 0


def numok(*xs):
    return all(tx(x) == '' or isnum(x) for x in xs)


def wild(x):
    return isinstance(x, str) and any(ch in x for ch in '*?~')


def code_of(x, items):
    t = tx(x)
    return items.index(t) + 1 if t in items else 0


def rate_of(x):
    t = tx(x)
    if t == '':
        return ''
    if isnum(x):
        v = x
    else:
        try:
            v = float(t.replace('%', '')) / (100 if '%' in t else 1)
        except ValueError:
            return ''
    return v / 100 if v >= 1 else v


def num_val(x):
    """calc116.num: a number typed as text → the number (0 when not one)"""
    if isnum(x):
        return x
    try:
        return float(str(x if x is not None else '').replace(',', '').replace('¥', ''))
    except ValueError:
        return 0


def datev(x):
    if isnum(x):
        return int(x)
    s = tx(x).replace('年', '-').replace('月', '-').replace('日', '').replace('/', '-')
    s = s.split(' ')[0]
    m = re.fullmatch(r'(\d{4})-(\d{1,2})-(\d{1,2})', s)
    if not m:
        return ''
    try:
        return ser(dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))))
    except ValueError:
        return ''


def xdate(y, m, d):
    """Excel DATE(y, m, d) with months and days rolling over"""
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    return ser(dt.date(y, m, 1)) + d - 1


def search(pat, text):
    """Excel SEARCH(pat, text) found: case-insensitive, * and ? are wildcards, ~ escapes"""
    out, i = '', 0
    while i < len(pat):
        ch = pat[i]
        if ch == '~' and i + 1 < len(pat):
            out += re.escape(pat[i + 1])
            i += 2
            continue
        out += '.*' if ch == '*' else '.' if ch == '?' else re.escape(ch)
        i += 1
    return re.search(out, text, re.I | re.S) is not None


class Row(dict):
    __getattr__ = dict.get

    def __setattr__(self, k, v):
        self[k] = v


def chain(pairs, empty=False):
    if empty:
        return ''
    for cond, msg in pairs:
        if cond:
            return msg
    return ''


def is_red(msg):
    return bool(msg) and not msg.startswith('注意') and not msg.startswith('（')


class Entry:
    """the entry book with the test data (data = tdata116.rows(), refs: 'O3' → order number …)"""

    def __init__(self, data, refs, settings, accounts, platforms, cardrec='兑换时', alloc='不分摊'):
        self.data = data
        self.refs = refs
        self.S = dict(SET_DEFAULTS)
        self.S.update(settings)
        self.S['cardrec'] = cardrec
        self.S['alloc'] = alloc
        self.accounts_in = accounts
        self.platforms_in = platforms
        self.settings()
        self.masters()
        self.lp_basic()
        self.sk_basic()
        self.dh()
        self.cg_basic()
        self.zj()
        self.gz()
        self.tz()
        self.ku()
        self.qc()
        self.fp('xx')
        self.fp('jx')
        self.pools()
        self.lp_fifo()
        self.sk_fifo()
        self.cg_fifo()
        self.last_date()
        self.late_bits()
        self.acc_bal()

    # ------------------------------------------------------------ helpers
    def conv(self, v):
        if isinstance(v, dt.datetime):
            return ser(v.date()) + (v.hour * 3600 + v.minute * 60 + v.second) / 86400
        if isinstance(v, dt.date):
            return ser(v)
        return v

    def rows_of(self, key):
        out = []
        for i, d in enumerate(self.data[key]):
            r = Row()
            for k, v in d.items():
                if k == 'hint':
                    r['hint'] = v
                    continue
                if isinstance(v, str) and k in ('no', 'ord', 'nop') and v in self.refs:
                    v = self.refs[v]
                r[k] = self.conv(v)
            r.j = i + 1
            out.append(r)
        return out

    def mon(self, d):
        dd = from_ser(d)
        return (dd.year - self.open_d.year) * 12 + dd.month - self.open_d.month + 1

    def seg_code(self, x, allow_pub=True):
        t = tx(x)
        if t == '':
            return 0
        if t == self.seg1:
            return 1
        if t == self.seg2:
            return 2
        if t == '公共' and allow_pub:
            return 3
        return -1

    def seg_name(self, k):
        return {1: self.seg1, 2: self.seg2, 3: '公共'}[k]

    def unit_of(self, x):
        t = tx(x)
        if t == '':
            return 0
        return self.unit_pos.get(t, -1)

    def emp_of(self, x):
        t = tx(x)
        if t == '':
            return 0
        return self.emp_pos.get(t, -1)

    def pv(self, p):
        return p > 0 and self.dw[p - 1].ok == 1

    def yv(self, e):
        return e > 0 and self.yg[e - 1].ok == 1

    @staticmethod
    def skey(x):
        return '#' + tx(x)

    # ------------------------------------------------------------ 基础资料 ①
    def settings(self):
        S = self.S
        self.open_d = S['open'] if isinstance(S['open'], dt.date) else dt.date(*OPEN_DEFAULT)
        self.open = ser(self.open_d)
        self.seg1 = tx(S.get('seg1')) or SEGS[0]
        self.seg2 = tx(S.get('seg2')) or SEGS[1]
        self.cardrec_c = 2 if tx(S['cardrec']) == CARD_REC[1] else 1
        self.card_months = max(1, int(S['cardexp'])) if isnum(S.get('cardexp')) else 12
        self.bnpl_day = min(31, max(1, int(S['bnpl']))) if isnum(S.get('bnpl')) else 10
        self.days = max(0, int(S['days'])) if isnum(S.get('days')) else 30
        self.alloc_c = 1 if tx(S['alloc']) == '' else max(1, code_of(S['alloc'], ALLOC_WAYS))
        rt = lambda k, d: d if rate_of(S.get(k)) == '' else rate_of(S.get(k))
        self.ratio = min(1, max(0, rt('ratio', 0.5)))
        self.ssco, self.ssme = rt('ssco', SET_DEFAULTS['ssco']), rt('ssme', SET_DEFAULTS['ssme'])
        self.hfco, self.hfme = rt('hfco', SET_DEFAULTS['hfco']), rt('hfme', SET_DEFAULTS['hfme'])
        self.taxfree = S['taxfree'] if isnum(S.get('taxfree')) else 5000
        self.lpre, self.kpre = tx(S.get('lpre')), tx(S.get('kpre'))
        b = lambda k: S.get(k)
        ints = ('cardexp', 'bnpl', 'days', 'taxfree')
        self.set_tip = chain([
            (tx(b('open')) != '' and not isinstance(S['open'], dt.date), '开账日期要填日期'),
            (isinstance(S['open'], dt.date) and S['open'].day != 1, '注意：开账日期最好是月初 1 号（月度报表按整月算）'),
            (tx(b('seg1')) == '公共' or tx(b('seg2')) == '公共' or (tx(b('seg1')) != '' and tx(b('seg1')) == tx(b('seg2'))),
             '两个版块的名称不能一样，也不能叫「公共」'),
            (tx(b('cardrec')) != '' and code_of(b('cardrec'), CARD_REC) == 0, '超市卡收入只选 ' + '、'.join(CARD_REC)),
            (any(tx(b(k)) != '' and not isnum(b(k)) for k in ints), '有效期、还款日、账期、个税减除要填数字'),
            (any(tx(b(k)) != '' and rate_of(b(k)) == '' for k in SET_RATES), '比例要填数字（5% 这样）'),
            (tx(b('alloc')) != '' and code_of(b('alloc'), ALLOC_WAYS) == 0, '公共费用分摊只选 ' + '、'.join(ALLOC_WAYS)),
        ])

    # ------------------------------------------------------------ 基础资料 ②③④、往来单位、员工
    def masters(self):
        # ② 资金账户
        self.acc = []
        names = []
        for i in range(N_ACC):
            a = Row(j=i + 1)
            if i < len(self.accounts_in):
                a.name, a.type, a.open = self.accounts_in[i]
            t = tx(a.name)
            names.append(t)
            a.acctype = 0 if t == '' else max(1, code_of(a.type, ACC_TYPES))
            a.accfirst = 0 if t == '' else (1 if names.index(t) == i else 0)
            self.acc.append(a)
        for a in self.acc:
            t = tx(a.name)
            a.tip = chain([
                (wild(a.name), WILD_MSG),
                (t == '' and (tx(a.type) != '' or tx(a.open) != ''), '没填账户名称'),
                (t != '' and a.accfirst == 0, '账户名称重复（只认第一个）'),
                (tx(a.type) != '' and code_of(a.type, ACC_TYPES) == 0, '类型只选 ' + '、'.join(ACC_TYPES)),
                (tx(a.open) != '' and not isnum(a.open), '期初余额要填数字'),
                (t != '' and tx(a.type) == '', '注意：类型没选（按「公户」算）'),
            ])
        self.acc_pos = {}
        for a in self.acc:
            t = tx(a.name)
            if t and t not in self.acc_pos:
                self.acc_pos[t] = a.j
        # ③ 收支类别
        self.cat = []
        names = []
        gsmap = {}
        for k, v in GS_NAMES.items():
            gsmap[v] = k
            for al in GS_ALIAS.get(k, []):
                gsmap[al] = k
        for i in range(N_CAT):
            c = Row(j=i + 1)
            if i < len(P.CATEGORIES):
                c.name, c.type, c.gs, segc, c.note = P.CATEGORIES[i]
                c.seg = {1: self.seg1, 2: self.seg2}.get(segc, None)
                c.gs = c.gs or None
            t = tx(c.name)
            names.append(t)
            c.cattype = 0 if t == '' else code_of(c.type, CAT_TYPES)
            c.catgs = 0 if t == '' else gsmap.get(tx(c.gs), 0)
            c.catseg = 3 if tx(c.seg) == '' else self.seg_code(c.seg)
            c.catfirst = 0 if t == '' else (1 if names.index(t) == i else 0)
            exp_ok, inc_ok = c.catgs in GS_EXP, c.catgs in GS_INC
            c.catlf = (c.catgs if c.catfirst == 1 and ((c.cattype == CT['费用'] and exp_ok) or (c.cattype == CT['收入'] and inc_ok)) else 0)
            c.tip = chain([
                (wild(c.name), WILD_MSG),
                (t == '' and (tx(c.type) != '' or tx(c.gs) != ''), '没填类别名称'),
                (t != '' and c.catfirst == 0, '类别名称重复（只认第一个）'),
                (t != '' and c.cattype == 0, '类型只选下拉里的（收款、付款、员工报销、费用、收入…）'),
                (c.cattype == CT['费用'] and not exp_ok, '费用要选利润表项目：' + '、'.join(GS_NAMES[g] for g in GS_EXP)),
                (c.cattype == CT['收入'] and not inc_ok, '收入要选利润表项目：其他业务收入、其他收益（补贴）、营业外收入、财务费用（利息收入）'),
                (tx(c.seg) != '' and c.catseg < 0, '默认版块只选两个版块的名称或「公共」'),
                (c.cattype not in (CT['费用'], CT['收入']) and tx(c.gs) != '', '注意：只有费用、收入才用利润表项目（不算）'),
            ])
            self.cat.append(c)
        self.cat_pos = {}
        for c in self.cat:
            t = tx(c.name)
            if t and t not in self.cat_pos:
                self.cat_pos[t] = c.j
        # ④ 电商平台
        self.pt = []
        names = []
        for i in range(N_PT):
            p = Row(j=i + 1)
            if i < len(self.platforms_in):
                p.name, p.day = self.platforms_in[i]
            t = tx(p.name)
            names.append(t)
            p.ptfirst = 0 if t == '' else (1 if names.index(t) == i else 0)
            p.ptday = min(31, max(1, int(p.day))) if isnum(p.day) else self.bnpl_day
            p.tip = chain([
                (wild(p.name), WILD_MSG),
                (t == '' and tx(p.day) != '', '没填平台名称'),
                (t != '' and p.ptfirst == 0, '平台名称重复（只认第一个）'),
                (tx(p.day) != '' and (not isnum(p.day) or p.day < 1 or p.day > 31), '还款日填 1～31（次月几号）'),
            ])
            self.pt.append(p)
        self.pt_pos = {}
        for p in self.pt:
            t = tx(p.name)
            if t and t not in self.pt_pos:
                self.pt_pos[t] = p.j
        # 往来单位
        self.dw = self.rows_of('units')
        names = [tx(u.name) for u in self.dw]
        self.unit_pos = {}
        for u in self.dw:
            t = tx(u.name)
            if t and t not in self.unit_pos:
                self.unit_pos[t] = u.j
        for u in self.dw:
            t = tx(u.name)
            u.type_i = 0 if tx(u.type) == '' else code_of(u.type, DW_TYPES)
            u.seg_i = self.seg_code(u.seg, allow_pub=False)
            u.first = 0 if t == '' else (1 if names.index(t) == u.j - 1 else 0)
            u.ok = int(t != '' and u.first == 1 and u.type_i > 0 and not wild(u.name) and u.seg_i >= 0 and numok(u.days)
                       and (tx(u.rate) == '' or rate_of(u.rate) != '') and (tx(u.inv) == '' or code_of(u.inv, YESNO) > 0))
            u.days_u = max(0, int(u.days)) if isnum(u.days) else self.days
            u.inv_u = 1 if tx(u.inv) == '是' else 0
            u.rate_u = 0 if rate_of(u.rate) == '' else rate_of(u.rate)
            u.ikey = tx(u.iname) or t
        self.ikey_pos = {}
        for u in self.dw:
            if u.ikey and u.ikey not in self.ikey_pos:
                self.ikey_pos[u.ikey] = u.j
        # 员工
        self.yg = self.rows_of('emps')
        names = [tx(e.name) for e in self.yg]
        self.emp_pos = {}
        for e in self.yg:
            t = tx(e.name)
            if t and t not in self.emp_pos:
                self.emp_pos[t] = e.j
        for e in self.yg:
            t = tx(e.name)
            e.first = 0 if t == '' else (1 if names.index(t) == e.j - 1 else 0)
            e.seg_i = 3 if tx(e.seg) == '' else self.seg_code(e.seg)
            e.ok = int(t != '' and e.first == 1 and not wild(e.name) and e.seg_i > 0 and numok(e.base, e.allow, e.ssb, e.hfb, e.sded)
                       and (tx(e.join) == '' or isnum(e.join)) and (tx(e.leave) == '' or isnum(e.leave)))

    def first_cat(self, t):
        for c in self.cat:
            if c.cattype == t and tx(c.name):
                return tx(c.name)
        return ''

    def named_cat(self, name, t):
        return name if name in self.cat_pos else (self.first_cat(CT[t]) if t else '')

    # ------------------------------------------------------------ 礼品卡订单
    def auto_no(self, rows, r, prefix):
        if r.du == 0:
            return ''
        i = r.j - 1
        n = sum(1 for k in range(max(0, i - 400), i) if rows[k].du == r.du) + 1
        return f'{prefix}{from_ser(r.du):%y%m%d}-{n:02d}'

    def lp_basic(self):
        self.lp = self.rows_of('orders')
        L = self.lp
        for r in L:
            r.du = int(r.date) if isnum(r.date) else 0
            r.dd = int(r.deliv) if isnum(r.deliv) else 0
            r.cu = self.unit_of(r.cust)
            r.content0 = (tx(r.date) != '' or tx(r.cust) != '' or tx(r.item) != '' or N(r.qty) != 0 or N(r.price) != 0 or tx(r.deliv) != '')
        for r in L:
            if 'no' not in r:
                r.no = self.auto_no(L, r, self.lpre) if r.content0 else ''
            if 'amt' not in r:
                r.amt = (rnd(r.qty * r.price) if isnum(r.qty) and isnum(r.price) else '') if r.content0 else ''
            if 'inv' not in r:
                r.inv = '' if (not r.content0 or r.cu <= 0) else ('是' if self.dw[r.cu - 1].inv_u == 1 else '否')
            r.content = r.content0 or N(r.amt) != 0
            r.nkey = '' if tx(r.no) == '' else self.skey(r.no)
        for r in L:
            i = r.j - 1
            r.dup = r.nkey != '' and any(L[k].nkey == r.nkey for k in range(max(0, i - 400), i))
            amt = r.amt
            r.ok = int(r.du > 0 and self.mon(r.du) <= N_MON and self.pv(r.cu) and isnum(amt) and amt > 0 and numok(r.qty, r.price)
                       and r.nkey != '' and not r.dup and (tx(r.deliv) == '' or r.dd > 0) and (r.dd == 0 or self.mon(r.dd) <= N_MON)
                       and (tx(r.inv) == '' or code_of(r.inv, YESNO) > 0))
            r.first = 0 if r.dup else 1
            r.mi = self.mon(r.du) if r.du > 0 else 0
            r.dmi = self.mon(r.dd) if r.dd > 0 else FAR
            r.amtu = rnd(amt) if r.ok else 0
            r.invu = 1 if r.ok and tx(r.inv) == '是' else 0
            r.ck = r.cu if r.ok and (r.dd == 0 or r.dd >= self.open) else 0
            r.hk = (r.cu * 10 + 1) * 1000 + r.dmi if r.ok and 1 <= r.dmi <= N_MON else 0
            r.hv = r.amtu if r.hk else 0
            r.ik = (r.cu * 10 + 1) * 1000 + r.mi if r.invu == 1 and r.mi >= 1 else 0
            r.iv = r.amtu if r.ik else 0
            r.sk = r.dd * 100000 + SK_OFF['lp'] + r.j if r.hk else 0
            r.rmo = r.dmi if r.hk else 0
        self.order_pos = {}
        for r in L:
            if r.nkey and r.nkey not in self.order_pos:
                self.order_pos[r.nkey] = r.j
        run = {}
        for r in L:
            r.ivk = r.cu if r.ik else 0
            if r.ivk:
                run[r.ivk] = run.get(r.ivk, 0) + r.iv
                r.ivc = run[r.ivk]
            else:
                r.ivc = 0

    # ------------------------------------------------------------ 超市卡销售
    def sk_basic(self):
        self.sk = self.rows_of('cards')
        K = self.sk
        for r in K:
            r.du = int(r.date) if isnum(r.date) else 0
            r.cu = self.unit_of(r.cust)
            r.content0 = tx(r.date) != '' or tx(r.cust) != '' or N(r.face) != 0 or N(r.n) != 0 or N(r.pre) != 0
        for r in K:
            if 'no' not in r:
                r.no = self.auto_no(K, r, self.kpre) if r.content0 else ''
            if 'facet' not in r:
                r.facet = (rnd(r.face * r.n) if isnum(r.face) and isnum(r.n) else '') if r.content0 else ''
            if 'price' not in r:
                r.price = (r.facet if isnum(r.facet) else '') if r.content0 else ''
            if 'exp' not in r:
                d = from_ser(r.du) if r.du else None
                r.exp = '' if r.du == 0 else xdate(d.year, d.month + self.card_months, d.day) - 1
            if 'inv' not in r:
                r.inv = '是' if r.content0 else ''
            if 'invamt' not in r:
                r.invamt = (r.price if isnum(r.price) else '') if tx(r.inv) == '是' else ''
            r.content = r.content0 or N(r.facet) != 0
            r.nkey = '' if tx(r.no) == '' else self.skey(r.no)
        for r in K:
            i = r.j - 1
            r.dup = r.nkey != '' and any(K[k].nkey == r.nkey for k in range(max(0, i - N_SK), i))
            r.ok = int(r.du > 0 and self.mon(r.du) <= N_MON and self.pv(r.cu) and isnum(r.facet) and r.facet > 0 and isnum(r.price)
                       and r.price >= 0 and numok(r.face, r.n, r.pre, r.invamt) and r.nkey != '' and not r.dup
                       and (tx(r.exp) == '' or isnum(r.exp)) and (tx(r.inv) == '' or code_of(r.inv, YESNO) > 0)
                       and N(r.pre) <= N(r.facet) + 0.005)
            r.first = 0 if r.dup else 1
            r.mi = self.mon(r.du) if r.du > 0 else 0
            r.expu = int(r.exp) if isnum(r.exp) else 0
            r.fu = rnd(r.facet) if r.ok else 0
            r.pu = rnd(r.price) if r.ok else 0
            r.preu = rnd(N(r.pre)) if r.ok and r.du < self.open else 0
            r.ck = r.cu if r.ok and r.mi >= 1 else 0
            r.rk = r.cu if r.ok else 0
            r.invu = rnd(N(r.invamt)) if r.ok and tx(r.inv) == '是' and r.mi >= 1 else 0
            r.hk = (r.cu * 10 + 2) * 1000 + r.mi if r.ok and r.mi >= 1 else 0
            r.hv = r.pu if r.hk else 0
            r.ik = (r.cu * 10 + 2) * 1000 + r.mi if r.invu != 0 else 0
            r.sk = r.du * 100000 + SK_OFF['sk'] + r.j if r.hk else 0
        self.batch_pos = {}
        for r in K:
            if r.nkey and r.nkey not in self.batch_pos:
                self.batch_pos[r.nkey] = r.j
        run = {}
        for r in K:
            r.ivk = r.cu if r.ik else 0
            if r.ivk:
                run[r.ivk] = run.get(r.ivk, 0) + r.invu
                r.ivc = run[r.ivk]
            else:
                r.ivc = 0

    def key_of(self, x, pos):
        if tx(x) == '':
            return 0
        return pos.get(self.skey(x), -1)

    def noi_of(self, x):
        if tx(x) == '':
            return 0
        k = self.skey(x)
        return 1 if k in self.order_pos else 2 if k in self.batch_pos else -1

    def noi_pre(self, x):
        """资金台帐: 单号 → 版块 by the prefixes (LEFT(单号, LEN(前缀)) = 前缀, Excel compares without case)"""
        t = tx(x)
        if t == '':
            return 0
        for code, pre in ((1, self.lpre), (2, self.kpre)):
            if pre != '' and t[:len(pre)].upper() == pre.upper():
                return code
        return -1

    # ------------------------------------------------------------ 超市卡兑换
    def dh(self):
        self.dhr = self.rows_of('redeems')
        for r in self.dhr:
            r.du = int(r.date) if isnum(r.date) else 0
            r.mi = self.mon(r.du) if r.du > 0 else 0
            r.bi = self.key_of(r.no, self.batch_pos)
            bcust = self.sk[max(1, r.bi) - 1].cu if self.sk else 0
            r.cu = (bcust if r.bi > 0 else 0) if tx(r.cust) == '' else self.unit_of(r.cust)
            bok = r.bi > 0 and self.sk[r.bi - 1].ok == 1
            r.ok = int(r.du >= self.open and self.mon(r.du) <= N_MON and self.pv(r.cu) and isnum(r.amt) and r.amt != 0 and numok(r.n)
                       and (r.bi == 0 or (bok and bcust == r.cu)))
            r.amtu = rnd(r.amt) if r.ok else 0
            r.ucu = r.cu if r.ok and r.bi == 0 else 0
            content = tx(r.date) != '' or tx(r.cust) != '' or tx(r.no) != '' or N(r.amt) != 0
            r.tip = chain(self.datechk(r.date, r.du, '没填兑换日期', '（开账以前的兑换不算：算在【超市卡销售】那一批的「开账时已兑换」）') + [
                (tx(r.cust) == '' and tx(r.no) == '', '没填客户（或批次号）'),
                (r.cu < 0, '客户不在【往来单位】表'),
                (not self.pv(r.cu), '【往来单位】表这个客户那一行有问题'),
                (not isnum(r.amt) or N(r.amt) == 0, '没填兑换金额'),
                (not numok(r.n), '兑换单数要填数字'),
                (r.bi < 0, '批次号不在【超市卡销售】'),
                (r.bi > 0 and not bok, '【超市卡销售】这个批次那一行有问题'),
                (r.bi > 0 and bcust != r.cu, '这个批次是别的客户的'),
                (r.bi > 0 and r.du > 0 and r.du < self.sk[r.bi - 1].du, '注意：兑换日期早于这一批的售卡日期'),
            ], empty=not content)
            r.err = int(is_red(r.tip))

    def datechk(self, d, du, missing=None, before=None):
        out = [(tx(d) != '' and du == 0, DATE_BAD)]
        if missing:
            out.append((du == 0, missing))
        if before:
            out.append((du < self.open, before))
        out.append((du > 0 and self.mon(du) > N_MON, MON_MSG))
        return out

    # ------------------------------------------------------------ 采购登记
    def cg_basic(self):
        self.cg = self.rows_of('purchases')
        for r in self.cg:
            r.du = int(r.date) if isnum(r.date) else 0
            r.mi = self.mon(r.du) if r.du > 0 else 0
            r.su = self.unit_of(r.supp)
            r.ei = self.emp_of(r.emp)
            r.oi = self.key_of(r.ord, self.order_pos)
            r.pt = self.pt_pos.get(tx(r.plat), 0) if tx(r.plat) else 0
            r.content0 = (tx(r.date) != '' or tx(r.supp) != '' or tx(r.item) != '' or N(r.amt) != 0 or tx(r.ord) != '' or tx(r.emp) != ''
                          or tx(r.plat) != '' or tx(r.pno) != '')
            useg = self.dw[max(1, r.su) - 1].seg_i if self.dw else 0
            eseg = self.yg[max(1, r.ei) - 1].seg_i if self.yg else 0
            if 'seg' not in r:
                r.seg = ('' if not r.content0 else self.seg1 if r.oi > 0 else self.seg_name(useg) if r.su > 0 and useg > 0
                         else self.seg_name(eseg) if r.ei > 0 and 0 < eseg < 3 else '')
            if 'bnpl' not in r:
                r.bnpl = '是' if r.content0 and tx(r.emp) != '' else ''
            if 'due' not in r:
                if r.du == 0:
                    r.due = ''
                elif tx(r.bnpl) == '是':
                    d = from_ser(r.du)
                    day = self.pt[r.pt - 1].ptday if r.pt > 0 else self.bnpl_day
                    mlast = from_ser(xdate(d.year, d.month + 2, 0)).day
                    r.due = xdate(d.year, d.month + 1, min(day, mlast))
                elif tx(r.emp) != '':
                    r.due = r.du
                else:
                    r.due = ''
            if 'inv' not in r:
                r.inv = '' if not r.content0 else ('是' if r.su > 0 and self.dw[r.su - 1].inv_u == 1 else '否')
            if 'invamt' not in r:
                r.invamt = (r.amt if isnum(r.amt) else '') if tx(r.inv) == '是' else ''
            if 'rate' not in r:
                r.rate = ((self.dw[r.su - 1].rate_u if self.dw[r.su - 1].rate_u > 0 else '') if tx(r.inv) == '是' and r.su > 0 else '')
            rt = rate_of(r.rate)
            if 'tp' not in r:
                r.tp = rnd(r.invamt * rt) if isnum(r.invamt) and rt != '' else ''
            r.seg_i = self.seg_code(r.seg, allow_pub=False)
            lp = self.lp[r.oi - 1] if r.oi > 0 else None
            oval = r.oi > 0 and lp.ok == 1
            bad_tp = N(r.tp) != 0 and r.su <= 0
            si = r.seg_i
            r.ok = int(r.du > 0 and self.mon(r.du) <= N_MON and isnum(r.amt) and r.amt != 0 and si in (1, 2) and (r.su > 0 or r.ei > 0)
                       and (tx(r.supp) == '' or self.pv(r.su)) and (tx(r.emp) == '' or self.yv(r.ei)) and (tx(r.ord) == '' or oval)
                       and not (r.oi > 0 and si != 1) and (tx(r.plat) == '' or r.pt > 0) and numok(r.qty, r.invamt, r.tp)
                       and (tx(r.due) == '' or isnum(r.due)) and (tx(r.sub) == '' or isnum(r.sub))
                       and (tx(r.inv) == '' or code_of(r.inv, YESNO) > 0) and (tx(r.bnpl) == '' or code_of(r.bnpl, YESNO) > 0)
                       and (tx(r.rate) == '' or rt != '') and not bad_tp)
            r.om = lp.dmi if r.oi > 0 else 0
            r.rm = max(r.mi, r.om) if r.oi > 0 else r.mi
            r.amtu = rnd(r.amt) if r.ok else 0
            r.tpu = rnd(N(r.tp)) if r.ok else 0
            r.invu = rnd(N(r.invamt)) if r.ok and tx(r.inv) == '是' else 0
            r.dueu = int(r.due) if isnum(r.due) else 0
            r.ek = r.ei if r.ok and r.mi >= 1 and r.ei > 0 and r.amtu > 0 else 0
            owed = (0 if r.ei > 0 else r.amtu) + r.tpu
            r.hk = (r.su * 10 + si) * 1000 + r.mi if r.ok and r.mi >= 1 and r.su > 0 and owed != 0 else 0
            r.hv = -owed if r.hk else 0
            r.ek2 = (r.ei * 10 + si) * 1000 + r.mi if r.ok and r.mi >= 1 and r.ei > 0 else 0
            r.ev = r.amtu if r.ek2 else 0
            r.gk = si * 1000 + r.rm if r.ok and 1 <= r.rm <= N_MON else 0
            r.ak = (r.su * 10 + si) * 1000 + r.mi if r.invu != 0 and r.mi >= 1 and r.su > 0 else 0
            r.sk = r.du * 100000 + SK_OFF['cg'] + r.j if r.hk else 0
            r.pend = r.amtu + r.tpu
            r.owe = '' if not r.ok else (f'员工 {tx(r.emp)}' + (f'；税点欠 {tx(r.supp)}' if r.tpu != 0 else '') if r.ei > 0 else tx(r.supp))
            r.oval, r.bad_tp, r.rt = oval, bad_tp, rt

    # ------------------------------------------------------------ 资金台帐
    def zj(self):
        self.zjr = self.rows_of('cash')
        T = CT
        for r in self.zjr:
            r.content = (tx(r.date) != '' or N(r.inc) != 0 or N(r.out) != 0 or tx(r.memo) != '' or tx(r.party) != '' or tx(r.emp) != ''
                         or tx(r.peer) != '' or tx(r.no) != '')
            r.p = self.unit_of(r.party)
            r.e = self.emp_of(r.emp)
            r.noi = self.noi_pre(r.no)
            ptype = self.dw[max(1, r.p) - 1].type_i if self.dw else 0
            useg = r.noi if r.noi > 0 else (self.dw[max(1, r.p) - 1].seg_i if self.dw else 0)
            if 'cat' not in r:
                rec = self.named_cat('收超市卡款', '收款') if useg == 2 else self.named_cat('收礼品卡货款', '收款')
                pay = self.named_cat('付供应商货款', '付款')
                if not r.content:
                    r.cat = ''
                elif tx(r.peer) != '':
                    r.cat = self.first_cat(T['内部转账'])
                elif r.p > 0 and ptype > 0:
                    r.cat = {1: rec, 2: pay, 3: rec if N(r.inc) > 0 else pay, 4: self.first_cat(T['往来款'])}[ptype]
                elif r.e > 0:
                    r.cat = self.named_cat('员工垫付报销', '员工报销')
                else:
                    r.cat = ''
            r.cat_i = self.cat_pos.get(tx(r.cat), 0) if tx(r.cat) else 0
            cat = self.cat[r.cat_i - 1] if r.cat_i else None
            r.ct = cat.cattype if cat else 0
            ct = r.ct
            eseg = self.yg[max(1, r.e) - 1].seg_i if self.yg else 0
            if 'seg' not in r:
                if not r.content or r.cat_i == 0:
                    r.seg = ''
                elif ct in (T['收款'], T['付款']):
                    r.seg = self.seg_name(r.noi) if r.noi > 0 else (self.seg_name(useg) if r.p > 0 and useg > 0 else '')
                elif ct == T['员工报销']:
                    r.seg = self.seg_name(r.noi) if r.noi > 0 else (self.seg_name(eseg) if r.e > 0 and 0 < eseg < 3 else self.seg1)
                elif ct in (T['费用'], T['收入']):
                    r.seg = self.seg_name(r.noi) if r.noi > 0 else (self.seg_name(cat.catseg) if cat.catseg > 0 else '')
                else:
                    r.seg = ''
            r.seg_i = self.seg_code(r.seg)
            r.du = int(r.date) if isnum(r.date) else 0
            if tx(r.acct) == '':
                r.acc_i = 1 if tx(self.acc[0].name) != '' else 0
            else:
                r.acc_i = self.acc_pos.get(tx(r.acct), 0)
            r.ok = int(r.du >= self.open and self.mon(r.du) <= N_MON and r.acc_i > 0 and numok(r.inc, r.out)
                       and (N(r.inc) != 0 or N(r.out) != 0) and (N(r.inc) == 0 or N(r.out) == 0))
            r.mi = self.mon(r.du) if r.ok else 0
            r.acc_t = self.acc[r.acc_i - 1].acctype if r.acc_i else 0
            lf = cat.catlf if cat else 0
            r.gs = lf if r.cat_i else 0
            r.p_t = self.dw[r.p - 1].type_i if r.p > 0 else 0
            pi = self.acc_pos.get(tx(r.peer), 0) if tx(r.peer) else 0
            r.peer_i = 0 if pi == r.acc_i else pi
            pl = ct in (T['费用'], T['收入'])
            biz = ct in (T['收款'], T['付款'], T['员工报销'])
            needp = ct in (T['收款'], T['付款'], T['借款'])
            gmv = self.mon(int(r.gm)) if isnum(r.gm) else 0
            si = r.seg_i
            bad = (r.cat_i == 0 or (tx(r.party) != '' and not self.pv(r.p)) or (tx(r.emp) != '' and not self.yv(r.e))
                   or (needp and not self.pv(r.p)) or (ct == T['员工报销'] and not self.yv(r.e))
                   or (ct == T['往来款'] and not self.pv(r.p) and not self.yv(r.e)) or (pl and lf == 0)
                   or (pl and tx(r.gm) != '' and (gmv < 1 or gmv > N_MON)) or (biz and si not in (1, 2)) or (pl and si < 0)
                   or (ct == T['内部转账'] and r.peer_i == 0) or (ct != T['内部转账'] and r.peer_i > 0) or (tx(r.peer) != '' and r.peer_i == 0))
            r.eff = 0 if (r.ok == 0 or ct == 0 or bad) else ct
            eff = r.eff
            r.gi = (r.mi if tx(r.gm) == '' else gmv) if eff in (T['费用'], T['收入']) else r.mi
            r.net = rnd(N(r.inc) - N(r.out)) if r.ok else 0
            net = r.net
            su_ = 3 if pl and si == 0 else si
            r.pls = su_ if eff in (T['费用'], T['收入']) else 0
            r.pk = (su_ * 100 + r.gs) * 1000 + r.gi if eff in (T['费用'], T['收入']) else 0
            r.pa = -net if eff == T['费用'] else ((-net if r.gs == 5 else net) if eff == T['收入'] else 0)
            r.hk = (r.p * 10 + si) * 1000 + r.mi if eff in (T['收款'], T['付款']) else 0
            r.hv = -net if r.hk else 0
            r.hr = r.hv if eff == T['收款'] else 0
            r.ek = (r.e * 10 + si) * 1000 + r.mi if eff == T['员工报销'] else 0
            r.ev = net if r.ek else 0
            r.ok2 = ((r.p if r.p > 0 else 500 + r.e) * 1000 + r.mi) if eff == T['往来款'] else 0
            r.ov = -net if r.ok2 else 0
            r.lv = net if eff == T['借款'] else 0
            r.wv = -net if eff == T['发工资'] else 0
            r.sv = -net if eff == T['缴社保个税'] else 0
            r.cap = net if eff == T['股东投入'] else 0
            r.draw = -net if eff == T['股东取款'] else 0
            r.dq = -net if r.ok and eff == 0 else 0
            r.ck = r.cat_i * 1000 + r.gi if eff in (T['费用'], T['收入']) else 0
            r.sk = r.du * 100000 + SK_OFF['zj'] + r.j if r.hk else 0
            r.key = r.acc_i if r.ok else 0
            r.pkey = r.peer_i if eff == T['内部转账'] else 0
            r.pl, r.biz, r.needp, r.gmv, r.lf = pl, biz, needp, gmv, lf
            r.p_i, r.e_i = r.p, r.e
        # running balance per account
        bal = {}
        for a in self.acc:
            bal[a.j] = N(a.open)
        for r in self.zjr:
            if r.key:
                bal[r.key] = rnd(bal[r.key] + N(r.inc) - N(r.out))
                r.bal = bal[r.key]
            else:
                r.bal = ''
            if r.pkey:
                bal[r.pkey] = rnd(bal[r.pkey] - N(r.inc) + N(r.out))
                r.pbal = bal[r.pkey]
            else:
                r.pbal = ''
        for r in self.zjr:
            T_, ct, si = T, r.ct, r.seg_i
            r.tip = chain(self.datechk(r.date, r.du, '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】② 期初余额）') + [
                (tx(r.acct) != '' and r.acc_i == 0, '账户不在【基础资料】② 资金账户'),
                (r.acc_i == 0, '【基础资料】还没有账户'),
                (not numok(r.inc, r.out), '收入、支出要填数字'),
                (N(r.inc) != 0 and N(r.out) != 0, '一行只填收入或支出一边'),
                (N(r.inc) == 0 and N(r.out) == 0, '没填金额'),
                (tx(r.peer) != '' and r.peer_i == 0, '对方账户不对（不在账户表，或者跟本账户一样）'),
                (tx(r.cat) == '', '收支类别没选（收礼品卡货款、付供应商货款、员工垫付报销、办公费…从下拉选）'),
                (r.cat_i == 0, '收支类别不在【基础资料】③'),
                (tx(r.party) != '' and r.p < 0, '往来单位不在【往来单位】表'),
                (tx(r.party) != '' and not self.pv(r.p), '【往来单位】表这个单位那一行有问题'),
                (tx(r.emp) != '' and r.e < 0, '员工不在【员工】表'),
                (tx(r.emp) != '' and not self.yv(r.e), '【员工】表这个员工那一行有问题'),
                (r.needp and r.p == 0, '收款、付款、借款要选往来单位'),
                (ct == T_['员工报销'] and r.e == 0, '员工报销要选员工'),
                (ct == T_['往来款'] and r.p == 0 and r.e == 0, '往来款要选往来单位或员工'),
                (r.biz and si not in (1, 2), '收款、付款、员工报销要选两个业务版块的哪一个'),
                (r.pl and si < 0, '版块只选两个业务版块的名称或「公共」'),
                (r.pl and r.lf == 0, '这个类别没设好利润表项目（【基础资料】③）'),
                (r.pl and tx(r.gm) != '' and not isnum(r.gm), '归属月份要填日期（那个月哪天都可以）'),
                (r.pl and isnum(r.gm) and r.gmv < 1, '归属月份在开账以前'),
                (r.pl and isnum(r.gm) and r.gmv > N_MON, MON_MSG),
                (ct == T_['内部转账'] and r.peer_i == 0, '内部转账要选对方账户'),
                (ct != T_['内部转账'] and r.peer_i > 0, '填了对方账户的，收支类别要选内部转账'),
                (r.noi < 0, '注意：单号认不出是订单还是批次（按订单前缀、批次前缀认），版块要自己选'),
                (ct == T_['内部转账'] and (tx(r.party) != '' or tx(r.emp) != ''), '注意：内部转账不用填往来单位、员工（不算）'),
                (tx(r.gm) != '' and not r.pl, '注意：只有费用、收入才用归属月份（这个不算）'),
                (tx(r.seg) != '' and not r.pl and not r.biz, '注意：这个类别不分版块（版块不算）'),
                (ct == T_['收款'] and r.p > 0 and r.p_t == DT['供应商'], '注意：收款的单位是供应商类型'),
                (ct == T_['付款'] and r.p > 0 and r.p_t == DT['客户'], '注意：付款的单位是客户类型（退客户的钱要选收款类别，记在支出）'),
                (r.ok == 1 and N(r.bal) < -0.005 and r.acc_t != 5, '注意：这个账户的余额是负数'),
            ], empty=not r.content)
            r.err = int(is_red(r.tip))

    # ------------------------------------------------------------ 工资表
    def gz(self):
        self.gzr = self.rows_of('payroll')
        seen = set()
        for r in self.gzr:
            r.ei = self.emp_of(r.emp)
            has = r.ei > 0
            e = self.yg[r.ei - 1] if has else None
            if 'seg' not in r:
                r.seg = self.seg_name(e.seg_i) if has and e.seg_i > 0 else ''
            for k in ('base', 'allow'):
                if k not in r:
                    r[k] = '' if not has else ('' if N(e.get(k)) == 0 else e.get(k))
            for k, b, rate in (('ssme', 'ssb', self.ssme), ('hfme', 'hfb', self.hfme), ('ssco', 'ssb', self.ssco), ('hfco', 'hfb', self.hfco)):
                if k not in r:
                    r[k] = '' if not has else ('' if N(e.get(b)) == 0 else rnd(e.get(b) * rate))
            r.gross = '' if not has else rnd(N(r.base) + N(r.allow) + N(r.bonus) + N(r.ot) + N(r.other) - N(r.ded))
            if 'tax' not in r:
                if not has:
                    r.tax = ''
                else:
                    taxable = N(r.gross) - N(r.ssme) - N(r.hfme) - self.taxfree - N(e.sded)
                    r.tax = rnd(max(0, max(taxable * a - b for a, b in TAX_BRACKETS)))
            r.net = '' if not has else rnd(N(r.gross) - N(r.ssme) - N(r.hfme) - N(r.tax))
            r.mi = self.mon(int(r.mon)) if isnum(r.mon) else 0
            r.seg_i = self.seg_code(r.seg)
            money = [r.get(k) for k in ('base', 'allow', 'bonus', 'ot', 'other', 'ded', 'ssme', 'hfme', 'tax', 'ssco', 'hfco')]
            okb = isnum(r.mon) and 1 <= r.mi <= N_MON and self.yv(r.ei) and r.seg_i >= 0 and numok(*money)
            above = (r.ei, r.mi) not in seen
            r.ok = int(okb and above)
            if r.ok:
                seen.add((r.ei, r.mi))
            r.cost = rnd(N(r.gross) + N(r.ssco) + N(r.hfco)) if r.ok else ''
            segu = 3 if tx(r.seg) == '' else r.seg_i
            r.segu = segu
            r.wk = segu * 1000 + r.mi if r.ok else 0
            r.costu = r.cost if r.ok else 0
            r.netu = N(r.net) if r.ok else 0
            r.wh = rnd(N(r.ssme) + N(r.hfme) + N(r.tax) + N(r.ssco) + N(r.hfco)) if r.ok else 0
            content = tx(r.mon) != '' or tx(r.emp) != ''
            r.tip = chain([
                (not isnum(r.mon), '工资月份没填或不是日期（填那个月哪天都可以）'),
                (r.mi < 1, '（开账以前月份的不算：开账时还欠的工资填【期初余额】）'),
                (r.mi > N_MON, MON_MSG),
                (tx(r.emp) == '', '没填姓名'),
                (r.ei < 0, '姓名不在【员工】表'),
                (not self.yv(r.ei), '【员工】表这个员工那一行有问题'),
                (r.seg_i < 0, '版块只选两个业务版块的名称或「公共」'),
                (not numok(*money), '工资、社保、个税要填数字'),
                (not above, '这个人这个月上面已经有一行了（只算第一行）'),
                (N(r.net) < 0, '注意：实发是负数'),
            ], empty=not content)
            r.err = int(is_red(r.tip))

    # ------------------------------------------------------------ 往来调整
    def tz(self):
        self.tzr = self.rows_of('adjust')
        for r in self.tzr:
            r.du = int(r.date) if isnum(r.date) else 0
            r.mi = self.mon(r.du) if r.du > 0 else 0
            r.t_i = 0 if tx(r.type) == '' else code_of(r.type, TZ_TYPES)
            r.noi = self.noi_of(r.no)
            r.bi = self.key_of(r.no, self.batch_pos)
            bcust = self.sk[max(1, r.bi) - 1].cu if self.sk else 0
            r.p_i = ((bcust if r.t_i == 3 and r.bi > 0 else 0) if tx(r.party) == '' else self.unit_of(r.party))
            p = r.p_i
            content = tx(r.date) != '' or tx(r.type) != '' or tx(r.party) != '' or tx(r.no) != '' or N(r.amt) != 0
            useg = self.dw[max(1, p) - 1].seg_i if self.dw else 0
            if 'seg' not in r:
                r.seg = ('' if not content else self.seg2 if r.t_i == 3 else self.seg_name(r.noi) if r.noi > 0
                         else self.seg_name(useg) if p > 0 and useg > 0 else '')
            r.seg_i = si = self.seg_code(r.seg, allow_pub=False)
            bok = r.bi > 0 and self.sk[r.bi - 1].ok == 1
            r.ok = int(r.du >= self.open and self.mon(r.du) <= N_MON and r.t_i > 0 and isnum(r.amt) and r.amt > 0 and self.pv(p)
                       and si in (1, 2) and (r.t_i != 3 or (bok and bcust == p and si == 2)))
            r.amtu = rnd(r.amt) if r.ok else 0
            r.hk = (p * 10 + si) * 1000 + r.mi if r.ok and r.t_i != 3 else 0
            r.hv = TZ_SIGN[r.t_i] * r.amtu if r.hk else 0
            r.hr = r.hv if r.t_i in (1, 2) else 0
            r.xb = r.bi if r.ok and r.t_i == 3 else 0
            r.xv = r.amtu if r.xb else 0
            r.ak = (r.t_i * 10 + si) * 1000 + r.mi if r.ok else 0
            r.sk = r.du * 100000 + SK_OFF['tz'] + r.j if r.hk else 0
            ptype = self.dw[max(1, p) - 1].type_i if self.dw else 0
            r.tip = chain(self.datechk(r.date, r.du, '没填日期', '（开账以前的调整不算：直接按调整以后的余额填【期初余额】）') + [
                (tx(r.type) == '', '没选类型'),
                (r.t_i == 0, '类型只选 ' + '、'.join(TZ_TYPES)),
                (not isnum(r.amt) or N(r.amt) <= 0, '金额填正数（类型决定加还是减）'),
                (r.t_i == 3 and tx(r.no) == '', '超市卡过期转收入要填批次号'),
                (r.t_i == 3 and r.bi < 0, '批次号不在【超市卡销售】'),
                (r.t_i == 3 and r.bi > 0 and not bok, '【超市卡销售】这个批次那一行有问题'),
                (tx(r.party) == '' and p == 0, '没填往来单位'),
                (p < 0, '往来单位不在【往来单位】表'),
                (not self.pv(p), '【往来单位】表这个单位那一行有问题'),
                (r.t_i == 3 and bcust != p, '这个批次是别的客户的'),
                (si == 0, '版块没选（选两个业务版块的哪一个）'),
                (si < 0, '版块只选两个业务版块的名称'),
                (r.t_i == 3 and si != 2, '超市卡过期转收入的版块要选版块二（' + SEGS[1] + '）'),
                (r.t_i in (1, 2) and ptype == DT['供应商'], '注意：坏账核销、销售折让是客户用的（这个单位是供应商）'),
                (r.t_i in (4, 5) and ptype == DT['客户'], '注意：应付核销、采购返利是供应商用的（这个单位是客户）'),
                (tx(r.no) != '' and r.noi < 0, '注意：单号不是礼品卡订单号，也不是超市卡批次号'),
            ], empty=not content)
            r.err = int(is_red(r.tip))

    # ------------------------------------------------------------ 月末库存
    def ku(self):
        self.kur = self.rows_of('stock')
        seen = set()
        for r in self.kur:
            r.mi = self.mon(int(r.mon)) if isnum(r.mon) else 0
            r.seg_i = self.seg_code(r.seg, allow_pub=False)
            okc = 1 <= r.mi <= N_MON and r.seg_i in (1, 2) and isnum(r.amt) and r.amt >= 0
            above = (r.seg_i, r.mi) not in seen
            r.ok = int(okc and above)
            if r.ok:
                seen.add((r.seg_i, r.mi))
            r.key = r.seg_i * 1000 + r.mi if r.ok else 0
            content = tx(r.mon) != '' or tx(r.seg) != '' or tx(r.amt) != ''
            r.tip = chain([
                (not isnum(r.mon), '月份没填或不是日期（那个月哪天都可以）'),
                (r.mi < 1, '（开账以前的月份不算：开账那天的库存填【期初余额】）'),
                (r.mi > N_MON, MON_MSG),
                (r.seg_i == 0, '版块没选'),
                (r.seg_i < 0, '版块只选两个业务版块的名称'),
                (not isnum(r.amt) or N(r.amt) < 0, '库存金额要填数字（没有库存填 0）'),
                (not above, '这个版块这个月上面已经填了（只算第一行）'),
            ], empty=not content)
            r.err = int(is_red(r.tip))

    # ------------------------------------------------------------ 期初余额
    def qc(self):
        self.qcr = self.rows_of('opening')
        for r in self.qcr:
            r.it = 0 if tx(r.item) == '' else code_of(r.item, QC_ITEMS)
            r.p_i = p = self.unit_of(r.party)
            r.e_i = e = self.emp_of(r.emp)
            r.seg_i = si = self.seg_code(r.seg)
            it = r.it
            h = 1 <= it <= 4
            o = it in (QI['其他应收款'], QI['其他应付款'])
            biz = h or it == QI['应付员工垫付款'] or it == QI['库存商品']
            r.ok = int(it > 0 and isnum(r.amt) and r.amt != 0 and (not h or self.pv(p)) and (it != QI['应付员工垫付款'] or self.yv(e))
                       and (not o or self.pv(p) or (tx(r.party) == '' and self.yv(e))) and (it != QI['借款'] or tx(r.party) == '' or self.pv(p))
                       and (not biz or si in (1, 2)))
            r.amtu = rnd(r.amt) if r.ok else 0
            r.hk = (p * 10 + si) * 1000 if r.ok and h else 0
            r.hv = QC_H.get(it, 0) * r.amtu if r.hk else 0
            r.hr = r.hv if r.hk and it <= 2 else 0
            r.ek = (e * 10 + si) * 1000 if r.ok and it == QI['应付员工垫付款'] else 0
            r.ev = r.amtu if r.ek else 0
            r.ok2 = (p if p > 0 else 500 + e) * 1000 if r.ok and o else 0
            r.ov = (1 if it == QI['其他应收款'] else -1) * r.amtu if r.ok2 else 0
            content = tx(r.item) != '' or tx(r.party) != '' or tx(r.emp) != '' or tx(r.amt) != ''
            r.tip = chain([
                (tx(r.item) == '', '没选项目'),
                (it == 0, '项目只选下拉里的（应收账款、应付账款、应付员工垫付款、借款、实收资本…）'),
                (not isnum(r.amt) or N(r.amt) == 0, '没填金额'),
                (h and tx(r.party) == '', '应收应付、预收预付要填往来单位'),
                ((h or o or it == QI['借款']) and tx(r.party) != '' and p < 0, '往来单位不在【往来单位】表'),
                ((h or o or it == QI['借款']) and tx(r.party) != '' and not self.pv(p), '【往来单位】表这个单位那一行有问题'),
                (it == QI['应付员工垫付款'] and tx(r.emp) == '', '应付员工垫付款要填员工'),
                ((it == QI['应付员工垫付款'] or (o and tx(r.party) == '')) and tx(r.emp) != '' and e < 0, '员工不在【员工】表'),
                ((it == QI['应付员工垫付款'] or (o and tx(r.party) == '')) and tx(r.emp) != '' and not self.yv(e), '【员工】表这个员工那一行有问题'),
                (o and tx(r.party) == '' and tx(r.emp) == '', '其他应收应付要填往来单位或员工'),
                (biz and si not in (1, 2), '这个项目要选两个业务版块的哪一个'),
                (N(r.amt) < 0 and it > 0, '注意：金额是负数（一般填正数，项目决定方向）'),
                (not h and not o and it != QI['借款'] and tx(r.party) != '', '注意：这个项目不用填往来单位（不算）'),
            ], empty=not content)
            r.err = int(is_red(r.tip))

    # ------------------------------------------------------------ 销项发票、进项发票
    def fp(self, kind):
        xx = kind == 'xx'
        rows = []
        prev = dict(FP_DEFAULT)
        other_k = 'buy' if xx else 'sell'
        for i, d in enumerate(self.data[kind]):
            r = Row(j=i + 1)
            cells = [self.conv(v) for v in d['cells']] + [None] * 27
            cells = cells[:CI_LAST]
            for k in ('pick', 'segp', 'nop'):
                v = d.get(k)
                if isinstance(v, str) and v in self.refs:
                    v = self.refs[v]
                r[k] = v
            r.hint = d.get('hint')
            texts = [tx(c) for c in cells]
            r.is_hdr = int('开票日期' in texts and ('金额' in texts or '价税合计' in texts))
            pos = {}
            for k in FP_DEFAULT:
                if r.is_hdr:
                    p = 0
                    for nm_ in FP_NAMES[k]:
                        if nm_ in texts:
                            p = texts.index(nm_) + 1
                            break
                    pos[k] = p
                else:
                    pos[k] = prev[k]
            prev = pos
            v = lambda k: '' if pos[k] == 0 else cells[pos[k] - 1]
            vt = lambda k: '' if v(k) is None else v(k)
            if r.is_hdr:
                r.no = r.other = r.status = r.goods = r.rtxt = ''
            else:
                no_t = tx(vt('no')) if tx(vt('no')) != '' else tx(tx(vt('code')) + tx(vt('no2')))
                r.no = '#' + no_t if no_t else ''
                r.other = tx(vt(other_k))
                r.status = tx(vt('status'))
                r.goods = tx(vt('goods'))
                r.rtxt = tx(vt('rate'))
            r.fmt = '明细' if pos['goods'] > 0 else '基础'
            r.data = 0 if r.is_hdr else int(r.no != '' and (num_val(vt('amt')) != 0 or num_val(vt('tax')) != 0 or num_val(vt('total')) != 0))
            r.date_u = '' if r.data == 0 else datev(vt('date'))
            r.total = '' if r.data == 0 else (num_val(vt('total')) if pos['total'] > 0 else num_val(vt('amt')) + num_val(vt('tax')))
            r.amt = '' if r.data == 0 else num_val(vt('amt'))
            r.tax = '' if r.data == 0 else num_val(vt('tax'))
            r.dkey = '' if r.data == 0 else f'{r.no}|{r.goods}|{N(r.amt):.2f}|{N(r.tax):.2f}'
            rows.append(r)
        for r in rows:
            i = r.j - 1
            r.dup = r.dkey != '' and any(rows[k].dkey == r.dkey for k in range(i))
            r.basic = r.fmt == '明细' and any(x.no == r.no and x.fmt == '基础' and x.data == 1 for x in rows)
            r.void = '作废' in r.status
            if r.data == 0 or not isnum(r.date_u) or r.date_u < self.open or r.void or r.dup or r.basic or self.mon(r.date_u) > N_MON:
                r.use = 0
            else:
                r.use = 1
            pk = tx(r.pick)
            if r.data == 0:
                r.party_i = 0
            elif pk != '':
                r.party_i = self.unit_pos.get(pk, 0)
            elif r.other == '':
                r.party_i = 0
            else:
                r.party_i = self.ikey_pos.get(r.other, self.unit_pos.get(r.other, 0))
                if r.party_i == 0:
                    hit = [u.j for u in self.dw if len(tx(u.name)) >= 2 and search(tx(u.name), r.other)]
                    r.party_i = hit[-1] if hit else 0
            r.party = '' if r.party_i == 0 else tx(self.dw[r.party_i - 1].name)
            r.noi = self.noi_of(r.nop)
            sp = tx(r.segp)
            if r.data == 0:
                r.seg_i = 0
            elif sp != '':
                r.seg_i = self.seg_code(r.segp, allow_pub=False)
            elif r.noi > 0:
                r.seg_i = r.noi
            elif r.party_i > 0:
                r.seg_i = max(0, self.dw[r.party_i - 1].seg_i)
            else:
                r.seg_i = 0
            r.seg = self.seg_name(r.seg_i) if r.seg_i > 0 else ''
            if r.data == 0:
                r.rate = ''
            elif isnum(rate_of(r.rtxt)):
                r.rate = rate_of(r.rtxt)
            elif N(r.amt) == 0:
                r.rate = ''
            else:
                r.rate = rnd(N(r.tax) / N(r.amt), 3)
            r.mi = self.mon(r.date_u) if r.use == 1 else 0
            r.ik = (r.party_i * 10 + max(0, r.seg_i)) * 1000 + r.mi if r.use == 1 and r.party_i > 0 else 0
            r.first = 0 if r.use == 0 else int(not any(x.no == r.no and x.use == 1 for x in rows[:r.j - 1]))
            if r.is_hdr:
                r.tip = '（表头）'
            elif r.data == 0:
                r.tip = ''
            else:
                r.tip = chain([
                    (not isnum(r.date_u), '开票日期认不出来（这行不算）'),
                    (r.date_u < self.open, '（开账以前开的票，不算）'),
                    (r.void, '（作废的票，不算）'),
                    (r.dup, '（重复贴的，不算）'),
                    (r.basic, '（这张票的基础信息已经贴了，明细不重复算）'),
                    (self.mon(r.date_u) > N_MON, MON_MSG),
                    (pk != '' and r.party_i == 0, '手选的往来单位不在【往来单位】表'),
                    (r.party_i == 0, f'{"购方" if xx else "销方"}名称对不上往来单位：在「往来单位」手选，或者在【往来单位】填开票名称'),
                    (sp != '' and r.seg_i < 0, '版块只选两个业务版块的名称'),
                    (r.party_i > 0 and r.seg_i == 0, '注意：版块没对上（两个版块都有的单位在「版块」手选）'),
                    (r.noi < 0, '注意：单号不是礼品卡订单号，也不是超市卡批次号'),
                    (abs(N(r.amt) + N(r.tax) - N(r.total)) > 0.05, '注意：金额＋税额≠价税合计'),
                ])
            r.err = int(is_red(r.tip))
        setattr(self, kind, rows)

    # ------------------------------------------------------------ pools (往来单位、员工) and the first-in-first-out columns
    def ksum(self, rows, vk, kk, lo):
        return sum(getattr(r, vk) or 0 for r in rows if lo <= (getattr(r, kk) or 0) < lo + 1000)

    def pools(self):
        for u in self.dw:
            j = u.j
            for s in (1, 2):
                lo = (j * 10 + s) * 1000
                u[f'q{s}'] = self.ksum(self.qcr, 'hv', 'hk', lo)
                u[f'c{s}'] = self.ksum(self.zjr, 'hv', 'hk', lo) + self.ksum(self.tzr, 'hv', 'hk', lo)
                u[f's{s}'] = self.ksum(self.lp if s == 1 else self.sk, 'hv', 'hk', lo)
                u[f'p{s}'] = self.ksum(self.cg, 'hv', 'hk', lo)
                u[f'f{s}'] = self.ksum(self.qcr, 'hr', 'hk', lo) + self.ksum(self.zjr, 'hr', 'hk', lo) + self.ksum(self.tzr, 'hr', 'hk', lo)
            u.gpool, u.kpool = -u.f1, -u.f2
            u.dpool = sum(r.amtu for r in self.dhr if r.ucu == j)
        for e in self.yg:
            lo, hi = e.j * 10000, (e.j + 1) * 10000
            e.q = sum(r.ev for r in self.qcr if lo <= r.ek < hi)
            e.rb = -sum(r.ev for r in self.zjr if lo <= r.ek < hi)
            e.advt = sum(r.ev for r in self.cg if lo <= r.ek2 < hi)
            e.neg = -sum(r.ev for r in self.cg if lo <= r.ek2 < hi and r.ev < 0)
            e.epool = e.rb - e.q + e.neg

    def lp_fifo(self):
        cum = {}
        for r in self.lp:
            if r.ck:
                cum[r.ck] = cum.get(r.ck, 0) + r.amtu
                r.cum = cum[r.ck]
                r.paid = min(r.amtu, max(0, self.dw[r.ck - 1].gpool - (r.cum - r.amtu)))
                r.unpaid = rnd(r.amtu - r.paid)
            else:
                r.cum, r.paid, r.unpaid = 0, '', ''
            if not r.ok:
                r.stat = ''
            elif r.ck == 0:
                r.stat = '开账前交付'
            elif r.dd == 0:
                r.stat = '已收款·待交付' if r.unpaid <= 0.005 else '收了部分·待交付' if r.paid > 0 else '待交付'
            else:
                r.stat = '已结清' if r.unpaid <= 0.005 else '部分收款' if r.paid > 0 else '未收款'
            amt = r.amt
            r.tip = chain(self.datechk(r.date, r.du, '没填订单日期') + [
                (tx(r.cust) == '', '没填客户'),
                (r.cu < 0, '客户不在【往来单位】表'),
                (not self.pv(r.cu), '【往来单位】表这个客户那一行有问题'),
                (not isnum(amt) or N(amt) == 0, '没填金额（填数量、单价，或者直接填金额）'),
                (N(amt) < 0, '金额要大于 0（退货、少收的记【往来调整】销售折让）'),
                (not numok(r.qty, r.price), '数量、单价要填数字'),
                (r.nkey == '', '没有订单号'),
                (r.dup, '订单号跟上面的重复（只认上面那个）'),
                (tx(r.deliv) != '' and r.dd == 0, '交付日期要填日期'),
                (r.dd > 0 and self.mon(r.dd) > N_MON, MON_MSG),
                (tx(r.inv) != '' and code_of(r.inv, YESNO) == 0, '要票只选 是、否'),
                (r.dd > 0 and r.dd < r.du, '注意：交付日期早于订单日期'),
                (r.cu > 0 and self.dw[r.cu - 1].type_i == DT['供应商'], '注意：这个单位在【往来单位】是供应商'),
                (r.dd > 0 and r.dd < self.open, '（开账以前交付的订单不算收入：开账那天还欠的钱填【期初余额】）'),
            ], empty=not r.content)
            r.err = int(is_red(r.tip))

    def sk_fifo(self):
        cum, cumcap = {}, {}
        for r in self.sk:
            r.spec = sum(d.amtu for d in self.dhr if d.bi == r.j) if r.rk else 0
            r.xexp = sum(t.xv for t in self.tzr if t.xb == r.j) if r.rk else ''
            r.cap = max(0, r.fu - r.preu - r.spec - N(r.xexp)) if r.rk else 0
            if r.ck:
                cum[r.ck] = cum.get(r.ck, 0) + r.pu
                r.cum = cum[r.ck]
                r.paid = min(r.pu, max(0, self.dw[r.ck - 1].kpool - (r.cum - r.pu)))
                r.unpaid = rnd(r.pu - r.paid)
            else:
                r.cum, r.paid, r.unpaid = 0, '', ''
            if r.rk:
                cumcap[r.rk] = cumcap.get(r.rk, 0) + r.cap
                r.cumcap = cumcap[r.rk]
                r.alloc = min(r.cap, max(0, self.dw[r.rk - 1].dpool - (r.cumcap - r.cap)))
                r.red = rnd(r.preu + r.spec + r.alloc)
                r.bal = rnd(r.fu - r.red - N(r.xexp))
                r.rate = '' if r.fu == 0 else r.red / r.fu
            else:
                r.cumcap = r.alloc = 0
                r.red = r.bal = r.rate = ''
        for u in self.dw:
            u.kcap = sum(r.cap for r in self.sk if r.rk == u.j)

    def cg_fifo(self):
        cum = {}
        for r in self.cg:
            if r.ek:
                cum[r.ek] = cum.get(r.ek, 0) + r.amtu
                r.cum = cum[r.ek]
                r.reimb = min(r.amtu, max(0, self.yg[r.ek - 1].epool - (r.cum - r.amtu)))
                r.unre = rnd(r.amtu - r.reimb)
            else:
                r.cum, r.reimb, r.unre = 0, '', ''

    def last_date(self):
        ds = [self.open]
        ds += [r.du for r in self.lp if r.ok] + [r.dd for r in self.lp if r.ok]
        ds += [r.du for r in self.sk if r.ok] + [r.du for r in self.dhr if r.ok] + [r.du for r in self.cg if r.ok]
        ds += [r.du for r in self.zjr if r.ok] + [r.du for r in self.tzr if r.ok]
        self.last = max(ds)
        self.last_m = min(N_MON, max(1, self.mon(self.last)))

    def late_bits(self):
        L = self.last
        for r in self.sk:
            if not r.rk:
                r.stat = ''
            elif r.bal < -0.005:
                r.stat = '兑换超了'
            elif r.bal <= 0.005:
                r.stat = '已兑完（含过期）' if N(r.xexp) > 0 else '已兑完'
            elif 0 < r.expu < L:
                r.stat = '过期还有余额'
            elif r.red > 0:
                r.stat = '兑换中'
            else:
                r.stat = '未兑换'
            r.tip = chain(self.datechk(r.date, r.du, '没填售卡日期') + [
                (tx(r.cust) == '', '没填客户'),
                (r.cu < 0, '客户不在【往来单位】表'),
                (not self.pv(r.cu), '【往来单位】表这个客户那一行有问题'),
                (not isnum(r.facet) or N(r.facet) <= 0, '没填面值合计（填面值、张数，或者直接填面值合计）'),
                (not isnum(r.price) or N(r.price) < 0, '售价合计要填数字'),
                (not numok(r.face, r.n, r.pre, r.invamt), '面值、张数、开账时已兑换、开票金额要填数字'),
                (r.nkey == '', '没有批次号'),
                (r.dup, '批次号跟上面的重复（只认上面那个）'),
                (tx(r.exp) != '' and not isnum(r.exp), '有效期至要填日期'),
                (tx(r.inv) != '' and code_of(r.inv, YESNO) == 0, '要票只选 是、否'),
                (N(r.pre) > N(r.facet) + 0.005, '开账时已兑换比面值合计多'),
                (r.du >= self.open and N(r.pre) != 0, '注意：开账以后卖的批次不用填开账时已兑换（不算）'),
                (r.rk > 0 and N(r.bal) < -0.005, '注意：兑换的比面值合计多（看【超市卡兑换】填这个批次的）'),
                (r.rk > 0 and r.expu > 0 and r.expu < L and N(r.bal) > 0.005, '注意：过期了还有余额（要转收入在【往来调整】记「超市卡过期转收入」）'),
                (r.pu > r.fu + 0.005 and r.ok == 1, '注意：售价比面值合计多（多的算收入）'),
                (r.du > 0 and r.du < self.open, '（开账以前卖的批次：只算没兑换完的余额，那时还欠的钱填【期初余额】）'),
            ], empty=not r.content)
            r.err = int(is_red(r.tip))
        for r in self.cg:
            late = r.dueu > 0 and r.dueu < L
            if r.ek == 0:
                r.rstat = '退回（冲他的垫付）' if r.ek2 > 0 else ''
            elif r.unre <= 0.005:
                r.rstat = '已报销'
            elif late:
                r.rstat = '过了还款日没报'
            elif r.reimb > 0:
                r.rstat = '部分报销'
            else:
                r.rstat = '未报销'
            si = r.seg_i
            r.tip = chain(self.datechk(r.date, r.du, '没填采购日期') + [
                (not isnum(r.amt) or N(r.amt) == 0, '没填金额'),
                (si == 0, '版块没选（选两个业务版块的哪一个）'),
                (si < 0, '版块只选两个业务版块的名称'),
                (r.su == 0 and r.ei == 0, '供应商、垫付员工至少填一个（这笔钱欠谁的）'),
                (r.su < 0, '供应商不在【往来单位】表'),
                (r.su > 0 and not self.pv(r.su), '【往来单位】表这个供应商那一行有问题'),
                (r.ei < 0, '垫付员工不在【员工】表'),
                (r.ei > 0 and not self.yv(r.ei), '【员工】表这个员工那一行有问题'),
                (r.oi < 0, '对应订单号不在【礼品卡订单】'),
                (r.oi > 0 and not r.oval, '【礼品卡订单】这个订单那一行有问题'),
                (r.oi > 0 and si != 1, '对应了礼品卡订单，版块要选版块一（' + SEGS[0] + '）'),
                (tx(r.plat) != '' and r.pt == 0, '电商平台不在【基础资料】④'),
                (not numok(r.qty, r.invamt, r.tp), '数量、开票金额、税点要填数字'),
                (tx(r.due) != '' and not isnum(r.due), '还款日要填日期'),
                (tx(r.sub) != '' and not isnum(r.sub), '报销提交日期要填日期'),
                (tx(r.inv) != '' and code_of(r.inv, YESNO) == 0, '要票只选 是、否'),
                (tx(r.bnpl) != '' and code_of(r.bnpl, YESNO) == 0, '先买后用只选 是、否'),
                (tx(r.rate) != '' and r.rt == '', '税点率要填数字（3% 这样）'),
                (r.bad_tp, '有税点要填供应商（税点欠供应商的）'),
                (r.ek > 0 and N(r.unre) > 0.005 and late, '注意：过了还款日还没报销给员工'),
                (tx(r.bnpl) == '是' and r.ei == 0, '注意：先买后用要填垫付员工（不然算欠供应商）'),
                (r.du > 0 and r.du < self.open and r.oi > 0 and r.om >= 1, '（开账以前的采购：成本跟着订单交付算，那时还欠的钱填【期初余额】）'),
                (r.du > 0 and r.du < self.open, '（开账以前的采购不算：那时还欠的钱填【期初余额】）'),
            ], empty=not r.content0)
            r.err = int(is_red(r.tip))
        for u in self.dw:
            t = tx(u.name)
            u.h1 = '' if t == '' else rnd(u.q1 + u.c1 + u.s1 + u.p1)
            u.h2 = '' if t == '' else rnd(u.q2 + u.c2 + u.s2 + u.p2)
            u.cardbal = '' if t == '' else rnd(sum(N(r.bal) for r in self.sk if r.rk == u.j))
            content = t != '' or tx(u.type) != '' or tx(u.iname) != '' or tx(u.rate) != ''
            u.tip = chain([
                (wild(u.name), WILD_MSG),
                (t == '', '没填名称'),
                (u.first == 0, '名称重复（只认第一个）'),
                (tx(u.type) == '', '类型没选'),
                (u.type_i == 0, '类型只选 ' + '、'.join(DW_TYPES)),
                (u.seg_i < 0, '常用版块只选两个业务版块的名称（两个都有的空着）'),
                (not numok(u.days), '账期要填天数'),
                (tx(u.rate) != '' and rate_of(u.rate) == '', '税点率要填数字（3% 这样）'),
                (tx(u.inv) != '' and code_of(u.inv, YESNO) == 0, '默认要票只选 是、否'),
                (u.dpool > u.kcap + 0.005, '注意：没填批次的兑换比这家还没兑完的卡多（看【超市卡销售】这家的批次）'),
                (u.rate_u > 0 and u.type_i == DT['客户'], '注意：税点率是供应商用的（客户不算）'),
            ], empty=not content)
        for e in self.yg:
            t = tx(e.name)
            e.adv = '' if t == '' else e.advt
            e.reimb = '' if t == '' else e.rb
            e.owe = '' if t == '' else rnd(e.q + e.advt - e.rb)
            content = t != '' or tx(e.seg) != '' or tx(e.base) != ''
            e.tip = chain([
                (wild(e.name), WILD_MSG),
                (t == '', '没填姓名'),
                (e.first == 0, '姓名重复（只认第一个；同名的加个字区分）'),
                (e.seg_i < 0, '版块只选两个业务版块的名称或「公共」'),
                (not numok(e.base, e.allow, e.ssb, e.hfb, e.sded), '工资、基数、扣除要填数字'),
                ((tx(e.join) != '' and not isnum(e.join)) or (tx(e.leave) != '' and not isnum(e.leave)), '入职、离职日期要填日期'),
                (isnum(e.owe) and e.owe < -0.005, '注意：报销给他的比他垫付的多（多付的钱要他还，或者在资金台帐改类别）'),
            ], empty=not content)

    def acc_bal(self):
        for a in self.acc:
            if tx(a.name) == '':
                a.bal = ''
                continue
            a.bal = rnd(N(a.open) + sum(r.net for r in self.zjr if r.acc_i == a.j and r.ok)
                        - sum(r.net for r in self.zjr if r.peer_i == a.j and r.eff == CT['内部转账']))


CI_LAST = 27          # the pasted invoice table runs A..AA


class Model:
    """the entry model with the test settings; report(y, m, sel) gives the report model of one view"""

    def __init__(self, data, refs, cardrec='兑换时', alloc='不分摊'):
        import tdata116 as T
        self.cardrec, self.alloc = cardrec, alloc
        self.E = Entry(data, refs, T.SETTINGS, T.ACCOUNTS, T.PLATFORMS, cardrec, alloc)

    def report(self, y, m, sel=None, today=None):
        from tmodel116b import Report
        return Report(self.E, y, m, self.cardrec, self.alloc, sel, today)
