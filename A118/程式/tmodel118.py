"""A118 test model (第二版), part 1: the entry book worked out in Python from the book (dict) the test writes in — every rule of entry118*.py
written again (not read from the formulas): 基础资料 (设置、账户、修理类别对照、挂账车辆、客户来源对照、岗位), 收支类别, 往来单位, 员工, 期初余额,
资金流水 (running balances, 记给谁, 问题提示), 应收应付登记, 汽修_结算单导入 (text dates, batches, duplicates, 付款方, 业务类型, 接车提成),
补录调整, 管理费计提, 工资表, 贷款台账, 销项／进项发票 (header per batch, duplicates, 单位 by 开票名称／关键词). tmodel118b works out the report
book from this."""
import datetime as dt
import math
import re
from layout118 import *
import presets118 as P

EPOCH = dt.date(1899, 12, 30)
T = CT
WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'
SPACE_MSG = '名称前后有多余的空格（去掉，不然别的表对不上）'
DATE_BAD = '日期不对（要填真的日期，例如 2026-12-8）'


# ===================================================================== Excel-like helpers
def serial(d):
    if isinstance(d, dt.datetime):
        return (d.date() - EPOCH).days + (d - dt.datetime(d.year, d.month, d.day)).total_seconds() / 86400
    if isinstance(d, dt.date):
        return (d - EPOCH).days
    return d


def isnum(v):
    return isinstance(v, (int, float, dt.date, dt.datetime)) and not isinstance(v, bool)


def N(v):
    return float(serial(v)) if isnum(v) else 0.0


def gen(v):
    """Excel's text of a value (v & "")"""
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'TRUE' if v else 'FALSE'
    if isinstance(v, (dt.date, dt.datetime)):
        v = serial(v)
    if isinstance(v, (int, float)):
        f = float(v)
        if f == int(f) and abs(f) < 1e15:
            return str(int(f))
        s = f'{f:.15g}'
        if 'e' in s:
            return s
        return s.rstrip('0').rstrip('.') if '.' in s else s
    return str(v)


def TR(v):
    """TRIM(v&""): spaces at both ends gone, runs of spaces inside become one"""
    return ' '.join(x for x in gen(v).split(' ') if x)


def xround(x, n=2):
    """Excel ROUND (half away from zero, on the 15-digit value)"""
    if x is None:
        return None
    v = float(f'{x:.15g}')
    m = 10 ** n
    r = math.floor(abs(v) * m + 0.5 + 1e-9) / m
    r = float(f'{r:.15g}')
    return r if v >= 0 else -r


def ymd(s):
    return EPOCH + dt.timedelta(days=int(math.floor(s)))


def low(s):
    return s.lower() if isinstance(s, str) else s


def match(lst, val):
    """MATCH(val, list, 0) of a text: first 1-based position (case-insensitive), None when not there ("" finds the first blank)"""
    if val == '':
        for i, x in enumerate(lst, 1):
            if gen(x) == '':
                return i
        return None
    lv = low(val)
    for i, x in enumerate(lst, 1):
        if low(gen(x)) == lv:
            return i
    return None


def countif_eq(lst, val):
    lv = low(val)
    return sum(1 for x in lst if low(gen(x)) == lv)


def wild(s):
    return any(ch in gen(s) for ch in '*?~')


def spaced(v):
    return isinstance(v, str) and v != TR(v)


def code_of(v, items):
    t = TR(v)
    if t == '':
        return 0
    return items.index(t) + 1 if t in items else -1


def rate_of(v):
    if TR(v) == '':
        return ''
    if isnum(v):
        x = N(v)
    else:
        s = TR(v)
        x = tonum(s.replace('%', ''))
        if x is None:
            return ''
        x = x / (100 if '%' in gen(v) else 1)
    return x / 100 if x >= 1 else x


def numok(*vals):
    return all(TR(v) == '' or isnum(v) for v in vals)


def tonum(s):
    """Excel's --"text" (None when it is not a number)"""
    s = s.strip(' ')
    if s == '' or not re.fullmatch(r'[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?', s):
        return None
    return float(s)


def num(x):
    """IF(ISNUMBER(x), x, IFERROR(--TRIM(clean(x)), 0))"""
    if isnum(x):
        return N(x)
    s = gen(x)
    for ch in (',', '¥', '￥', '$'):
        s = s.replace(ch, '')
    v = tonum(TR(s))
    return 0.0 if v is None else v


def dtext(x):
    if isnum(x):
        return ''
    return TR(x).replace('-', '/').replace('.', '/') + ' '


def excel_date(y, m, d):
    y, m, d = int(y), int(m), int(d)
    yy = y + (m - 1) // 12
    mm = (m - 1) % 12 + 1
    return serial(dt.date(yy, mm, 1)) + d - 1


def timevalue(s):
    m = re.fullmatch(r'(\d{1,2}):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?', s)
    if not m:
        return None
    h, mi, se = int(m.group(1)), int(m.group(2)), float(m.group(3) or 0)
    if mi > 59 or se >= 60:
        return None
    return ((h * 3600 + mi * 60 + se) / 86400) % 1


def dval(x, s, with_time=False):
    """the date of a pasted cell (dval in calc118): a date number 2000..2099, or text yyyy/m/d [h:mm:ss]; 0 when not a date"""
    if isnum(x):
        v = N(x)
        if 36526 <= v < 73051:
            return v if with_time else math.floor(v)
        return 0
    if s == ' ':
        return 0
    y = tonum(s[:4])
    if y is None or not 2000 <= y <= 2100:
        return 0
    r1 = s[5:104]
    p = r1.find('/')
    if p < 0:
        return 0
    m = tonum(r1[:p])
    r2 = r1[p + 1:p + 100]
    q = r2.find(' ')
    if q < 0 or m is None:
        return 0
    d = tonum(r2[:q])
    if d is None:
        return 0
    try:
        v = excel_date(y, m, d)
    except (ValueError, OverflowError):
        return 0
    if v < 1:
        return 0
    if with_time:
        t = timevalue(TR(r2[q + 1:q + 100]))
        v += t or 0
    return v


def text_date(v, fmt):
    """TEXT(v, fmt) for the date formats the books use"""
    d = ymd(v)
    if fmt == 'yyyy-m-d h:mm':
        secs = round((v - math.floor(v)) * 86400)
        return f'{d.year}-{d.month}-{d.day} {secs // 3600}:{(secs % 3600) // 60:02d}'
    if fmt == 'yyyy-m-d':
        return f'{d.year}-{d.month}-{d.day}'
    if fmt == 'yyyy年m月d日':
        return f'{d.year}年{d.month}月{d.day}日'
    if fmt == 'm月d日':
        return f'{d.month}月{d.day}日'
    raise ValueError(fmt)


def t2(v):
    """TEXT(v,"0.00")"""
    return f'{xround(v, 2):.2f}'


def chain(pairs):
    for cond, msg in pairs:
        if cond:
            return msg
    return ''


# ===================================================================== finance functions (Excel's)
def pmt(rate, nper, pv):
    """PMT(rate, nper, pv): the payment (positive when pv is negative)"""
    return -pv * rate / (1 - (1 + rate) ** -nper) if rate else -pv / nper


def ipmt(rate, per, nper, pv):
    """IPMT(rate, per, nper, pv) (positive when pv is negative); ValueError when per is not 1..nper"""
    if per < 1 or per > nper:
        raise ValueError
    pay = pmt(rate, nper, pv)
    bal = pv
    for _ in range(int(per) - 1):
        bal = bal * (1 + rate) + pay
    return -(bal * rate)


def cumprinc(rate, nper, pv, start, end):
    """−CUMPRINC(rate, nper, pv, start, end, 0): principal paid in periods start..end (positive)"""
    if start < 1 or end < start or end > nper:
        raise ValueError
    pay = pv * rate / (1 - (1 + rate) ** -nper)
    bal = pv
    tot = 0.0
    for k in range(1, int(end) + 1):
        pr = pay - bal * rate
        if k >= start:
            tot += pr
        bal -= pr
    return tot


class Entry:
    def __init__(self, book):
        self.b = book
        self._settings()
        self._accounts()
        self._lines_cats()
        self._parties()
        self._lists()
        self._emps()
        self._qc()
        self._loans()
        self._js()
        self._zj()
        self._ys()
        self._bl()
        self._gf()
        self._gz()
        self.xf = self._fp('xf', '销项')
        self.jf = self._fp('jf', '进项')
        days = [self.open]
        days += [r['du'] for r in self.zj if r['ok']] + [r['du'] for r in self.ys if r['ok']] + [r['du'] for r in self.bl if r['ok']]
        days += [r['du'] for r in self.gz if r['ok']] + [r['du'] for r in self.gf if r['ok']] + [r['rd'] for r in self.js if r['ok']]
        self.last_day = max(days)
        self.last_mi = min(N_MON, max(1, self.mon(self.last_day)))
        for r in self.acc:                                   # ② 当前余额（记到最后）
            k = r['k']
            r['bal'] = (xround(N(r['open_raw']) + sum(z['net'] for z in self.zj if z['acc_i'] == k)
                               - sum(z['net'] for z in self.zj if z['peer_i'] == k), 2) if r['ok'] else '')

    # ------------------------------------------------------------------ ① 设置
    def _settings(self):
        s = self.b.get('settings', {})
        g = lambda k: s[k] if k in s else (dt.date(2027, 1, 1) if k == 'open' else SET_DEFAULTS.get(k))
        self.set_raw = {k: g(k) for k in SET}
        o = self.set_raw['open']
        self.open = int(math.floor(N(o))) if isnum(o) else int(serial(dt.date(2027, 1, 1)))
        r = rate_of(self.set_raw['rate'])
        self.rate = 0.05 if r == '' else r
        self.skp_name = TR(self.set_raw['skp']) or '散客'
        d = self.set_raw['days']
        self.days = max(0, int(math.floor(N(d)))) if isnum(d) else 30
        self.rdc_raw = code_of(self.set_raw['rdate'], RDATE_OPTS)
        self.rdc = 1 if self.rdc_raw <= 0 else self.rdc_raw
        self.mbc_raw = code_of(self.set_raw['mbase'], MBASE_OPTS)
        self.mbc = 1 if self.mbc_raw <= 0 else self.mbc_raw
        self.name = TR(self.set_raw['name'])

    def mon(self, d):
        a, o = ymd(d), ymd(self.open)
        return (a.year - o.year) * 12 + a.month - o.month + 1

    # ------------------------------------------------------------------ ② 资金账户
    def _accounts(self):
        self.acc = []
        raws = []
        for k, a in enumerate(self.b.get('accounts') or [], 1):
            nm_ = TR(a.get('name'))
            t = code_of(a.get('type'), ACC_TYPES)
            acc_t = 0 if nm_ == '' else (1 if t == 0 else t)
            first = countif_eq(raws, nm_) == 0
            raws.append(a.get('name'))
            ok = nm_ != '' and first and acc_t > 0 and numok(a.get('open')) and not wild(a.get('name'))
            self.acc.append(dict(k=k, raw=a, name=a.get('name'), t=acc_t, ok=1 if ok else 0, open_raw=a.get('open'),
                                 open=N(a.get('open')), first=first))
        self.acc_names = [a['name'] for a in self.acc]

    def acc_idx(self, v):
        t = TR(v)
        if t == '':
            return 0
        return match(self.acc_names, t) or -1

    def acc_ok(self, i):
        return i is not None and 0 < i <= len(self.acc) and self.acc[i - 1]['ok'] == 1

    # ------------------------------------------------------------------ 收支类别 ① 类别 ② 收支明细表的行
    def _lines_cats(self):
        cats = [dict(zip(('name', 'type', 'line', 'pl', 'ded', 'note'), c)) for c in P.CATEGORIES][:N_CAT]
        lines = [dict(name=a, block=b) for a, b in P.LINES][:N_LN]
        for i, row in self.b.get('categories') or []:
            while len(cats) <= i:
                cats.append({})
            cats[i] = {**cats[i], **row}
        for i, row in self.b.get('lines') or []:
            while len(lines) <= i:
                lines.append({})
            lines[i] = {**lines[i], **row}
        self.lines = []
        raws = []
        for x in lines:
            nm_ = TR(x.get('name'))
            first = countif_eq(raws, nm_) == 0
            raws.append(x.get('name'))
            bc = code_of(x.get('block'), LINE_BLOCKS)
            ok = nm_ != '' and first and bc >= 0 and not wild(x.get('name'))
            self.lines.append(dict(raw=x, name=x.get('name'), ok=1 if ok else 0, bc=6 if bc == 0 else bc, bc_raw=bc, first=first))
        self.line_names = [x['name'] for x in self.lines]

        def lmatch(v):
            j = match(self.line_names, v)
            return (j if self.lines[j - 1]['ok'] == 1 else -1) if j else -1
        self.cats = []
        raws = []
        for x in cats:
            nm_ = TR(x.get('name'))
            first = countif_eq(raws, nm_) == 0
            raws.append(x.get('name'))
            ct = code_of(x.get('type'), CAT_TYPES)
            plc = code_of(x.get('pl'), PL_ITEMS) if ct == T['损益'] else 0
            line = TR(x.get('line'))
            ln = 0 if nm_ == '' else (max(0, lmatch(nm_)) if line == '' else lmatch(line))
            dd = code_of(x.get('ded'), DEDS) if ct == T['损益'] else 0
            ok = (nm_ != '' and first and ct > 0 and (ct != T['损益'] or plc > 0) and ln >= 0 and dd >= 0 and not wild(x.get('name')))
            self.cats.append(dict(raw=x, name=x.get('name'), ct=ct, plc=plc, ln=ln, dd=dd, ok=1 if ok else 0, first=first))
        self.cat_names = [x['name'] for x in self.cats]

    def cat_idx(self, v):
        t = TR(v)
        if t == '':
            return 0
        return match(self.cat_names, t) or -1

    def cat_ok(self, i):
        return 0 < i <= len(self.cats) and self.cats[i - 1]['ok'] == 1

    # ------------------------------------------------------------------ 往来单位
    def _parties(self):
        self.dw = []
        raws = []
        for k, x in enumerate(self.b.get('parties') or [], 1):
            nm_ = TR(x.get('name'))
            first = countif_eq(raws, nm_) == 0
            raws.append(x.get('name'))
            ti = code_of(x.get('type'), DW_TYPES)
            inv = code_of(x.get('inv'), YESNO)
            mr = rate_of(x.get('mrate'))
            days = max(0, int(math.floor(N(x.get('days'))))) if isnum(x.get('days')) else self.days
            ok = (nm_ != '' and first and ti > 0 and numok(*(x.get(c) for c in ('days', 'ar0', 'ap0', 'o0', 'm0', 'iv0'))) and inv >= 0
                  and (TR(x.get('mrate')) == '' or mr != '') and not wild(x.get('name')))
            kw = TR(x.get('kw'))
            self.dw.append(dict(k=k, raw=x, name=x.get('name'), ti=ti, side=1 if ti in DW_AR else 2, ok=1 if ok else 0, days=days,
                                inv_i=1 if inv == 1 else (0 if inv == 2 else (1 if ti in (2, 3) else 0)), mrate=0 if mr == '' else mr,
                                kw=kw if len(kw) >= 2 else '', full=TR(x.get('full')), ar0=N(x.get('ar0')), ap0=N(x.get('ap0')),
                                o0=N(x.get('o0')), m0=N(x.get('m0')), iv0=N(x.get('iv0')), first=first, inv=inv, mr=mr))
        self.dw_names = [x['name'] for x in self.dw]
        i = match(self.dw_names, self.skp_name)
        self.skp = i if i and self.dw[i - 1]['ok'] == 1 else 0

    def dw_idx(self, v):
        t = TR(v)
        if t == '':
            return 0
        return match(self.dw_names, t) or -1

    def pv(self, p):
        return p is not None and 0 < p <= len(self.dw) and self.dw[p - 1]['ok'] == 1

    def ptype(self, p):
        """N(INDEX(单位类型码,MAX(1,p)))"""
        q = max(1, p)
        return self.dw[q - 1]['ti'] if q <= len(self.dw) else 0

    # ------------------------------------------------------------------ ③ 修理类别对照 ④ 挂账车辆 ⑤ 客户来源对照 ⑥ 岗位
    def _lists(self):
        rm = self.b.get('repair_map')
        rows = ([dict(sys=a, base=b, note=c) for a, b, c in P.REPAIR_MAP] if rm is None else rm)[:N_MAP]
        self.map = []
        raws = []
        for x in rows:
            s_ = TR(x.get('sys'))
            first = countif_eq(raws, s_) == 0
            raws.append(x.get('sys'))
            cde = code_of(x.get('base'), MAP_TYPES)
            ok = s_ != '' and first and cde > 0 and not wild(x.get('sys'))
            self.map.append(dict(raw=x, sys=x.get('sys'), cde=cde, ok=1 if ok else 0, c=cde if ok else 0, first=first))
        self.map_names = [x['sys'] for x in self.map]
        self.cars = []
        keys = []
        for x in self.b.get('cars') or []:
            pl = TR(x.get('plate'))
            k = '#' + pl if pl else ''
            dup = countif_eq(keys, k) > 0 if keys else False
            keys.append(k)
            p = self.dw_idx(x.get('unit'))
            ok = pl != '' and not dup and self.pv(p)
            self.cars.append(dict(raw=x, k=k, p=p, dup=dup, ok=1 if ok else 0, pu=p if ok else 0))
        self.car_keys = [x['k'] for x in self.cars]
        src = self.b.get('sources')
        rows = ([dict(src=a, unit=b, note=c) for a, b, c in P.SOURCES] if src is None else src)[:N_SRC]
        self.src = []
        raws = []
        for x in rows:
            s_ = TR(x.get('src'))
            first = countif_eq(raws, s_) == 0
            raws.append(x.get('src'))
            u = self.dw_idx(x.get('unit'))
            ok = s_ != '' and first and self.pv(u) and not wild(x.get('src'))
            self.src.append(dict(raw=x, src=x.get('src'), u=u, first=first, ok=1 if ok else 0, p=u if ok else 0))
        self.src_names = [x['src'] for x in self.src]
        po = self.b.get('posts')
        rows = ([dict(name=a, to=b, ext=c, note=d) for a, b, c, d in P.POSTS] if po is None else po)[:N_POST]
        self.posts = []
        raws = []
        for x in rows:
            s_ = TR(x.get('name'))
            first = countif_eq(raws, s_) == 0
            raws.append(x.get('name'))
            cde = code_of(x.get('to'), WAGE_TO)
            ext = code_of(x.get('ext'), YESNO)
            ok = s_ != '' and first and cde >= 0 and ext >= 0 and not wild(x.get('name'))
            self.posts.append(dict(raw=x, name=x.get('name'), cde=cde, ext_c=ext, first=first, ok=1 if ok else 0,
                                   to=(2 if cde == 0 else cde) if ok else 0, ext=1 if ok and ext == 1 else 0))
        self.post_names = [x['name'] for x in self.posts]

    # ------------------------------------------------------------------ 员工
    def _emps(self):
        self.yg = []
        raws, aliases = [], []
        rows = self.b.get('employees') or []
        names_all = [x.get('name') for x in rows]
        for k, x in enumerate(rows, 1):
            nm_ = TR(x.get('name'))
            first = countif_eq(raws, nm_) == 0
            raws.append(x.get('name'))
            post = TR(x.get('post'))
            pi = 0
            if post != '':
                j = match(self.post_names, post)
                pi = (j if self.posts[j - 1]['ok'] == 1 else -1) if j else -1
            if 'to' in x:
                to_txt = x['to']
            else:
                to_txt = '' if nm_ == '' else (WAGE_TO[self.posts[pi - 1]['to'] - 1] if pi > 0 else '管理费用')
            if 'ext' in x:
                ext_txt = x['ext']
            else:
                ext_txt = '' if nm_ == '' else ('是' if pi > 0 and self.posts[pi - 1]['ext'] == 1 else '否')
            ext_i = 1 if TR(ext_txt) == '是' else 0
            if 'rate' in x:
                rate_txt = x['rate']
            else:
                rate_txt = '' if nm_ == '' else (self.rate if ext_i == 1 else '')
            to = code_of(to_txt, WAGE_TO)
            r = rate_of(rate_txt)
            al = TR(x.get('alias'))
            al_dup = countif_eq(aliases, al) > 0 if k > 1 else False
            aliases.append(x.get('alias'))
            j = match(names_all, al) if al else None
            al_name = j is not None and j != k
            ok = (nm_ != '' and first and pi >= 0 and to >= 0 and numok(*(x.get(c) for c in ('base', 'allow', 'ssp', 'ssc', 'w0')))
                  and (TR(rate_txt) == '' or r != '') and not wild(x.get('name')))
            self.yg.append(dict(k=k, raw=x, name=x.get('name'), post=x.get('post'), pi=pi, to_txt=to_txt, ext_txt=ext_txt, rate_txt=rate_txt,
                                to_c=to, to_i=2 if to == 0 else to, ext=ext_i, rate_u=self.rate if r == '' else r,
                                alias_u='' if (al == '' or al_dup or al_name) else al, al=al, al_dup=al_dup, al_name=al_name,
                                ok=1 if ok else 0, first=first, base=N(x.get('base')), allow=N(x.get('allow')), ssp=N(x.get('ssp')),
                                ssc=N(x.get('ssc')), w0=N(x.get('w0'))))
        self.yg_names = [x['name'] for x in self.yg]
        self.yg_alias = [x['alias_u'] for x in self.yg]
        n = 0
        for x in self.yg:
            if x['ok'] == 1 and x['ext'] == 1:
                n += 1
            x['ecum'] = n

    def yg_idx(self, v):
        t = TR(v)
        if t == '':
            return 0
        return match(self.yg_names, t) or -1

    def ev(self, e):
        return e is not None and 0 < e <= len(self.yg) and self.yg[e - 1]['ok'] == 1

    def emp_idx(self, x):
        """the 员工 row of a name typed in the export: the name, else the 系统里的名字 (0 blank, −1 not there)"""
        if x == '':
            return 0
        i = match(self.yg_names, x)
        if i:
            return i
        i = match(self.yg_alias, x) if any(self.yg_alias) else None
        return i or -1

    def erate(self, e):
        if e > 0 and self.yg[e - 1]['ok'] == 1 and self.yg[e - 1]['ext'] == 1:
            return self.yg[e - 1]['rate_u']
        return 0

    # ------------------------------------------------------------------ 期初余额
    def _qc(self):
        names = [n for n, _ in QC_ITEMS]
        self.qc = []
        for x in self.b.get('opening') or []:
            it = code_of(x.get('item'), names)
            self.qc.append(dict(raw=x, it=it, ok=1 if it > 0 and isnum(x.get('amt')) else 0, amt=N(x.get('amt'))))

    def qcsum(self, code):
        return sum(q['amt'] for q in self.qc if q['ok'] == 1 and q['it'] == code)

    # ------------------------------------------------------------------ 贷款台账
    def _loans(self):
        self.dk = []
        raws = []
        for x in self.b.get('loans') or []:
            id_ = TR(x.get('id'))
            dup = countif_eq(raws, id_) > 0 if raws else False
            raws.append(x.get('id'))
            mi = 1 if TR(x.get('method')) == '' else code_of(x.get('method'), LOAN_METHODS)
            mo = 1 if TR(x.get('mode')) == '' else code_of(x.get('mode'), LOAN_MODES)
            P_, n_ = N(x.get('principal')), N(x.get('n'))
            rt = N(x.get('rate')) / 12
            p = self.dw_idx(x.get('lender'))
            ok = (id_ != '' and not dup and P_ > 0 and n_ > 0 and mi > 0 and mo > 0 and
                  numok(x.get('principal'), x.get('rate'), x.get('n'), x.get('paid0')) and p >= 0 and not wild(x.get('id')))
            if 'pay' in x:
                pay = x['pay']
            elif id_ == '' or mi <= 0:
                pay = ''
            else:
                try:
                    if mi == 1:
                        pay = xround(P_ / n_ if rt == 0 else pmt(rt, n_, -P_), 2)
                    elif mi == 2:
                        pay = xround(P_ / n_ + P_ * rt, 2)
                    else:
                        pay = xround(P_ * rt, 2)
                except ZeroDivisionError:
                    pay = ''
            k = N(x.get('paid0'))
            rem0 = 0
            if ok and mo == 2:
                try:
                    if mi == 1:
                        done = P_ / n_ * k if rt == 0 else cumprinc(rt, n_, P_, 1, k)
                    elif mi == 2:
                        done = P_ / n_ * k
                    else:
                        done = P_ if k >= n_ else 0
                except ValueError:
                    done = 0
                rem0 = max(0, xround(P_ - done, 2))
            self.dk.append(dict(raw=x, id=x.get('id'), ok=1 if ok else 0, mi=mi, mode=mo, P=P_, n=n_, rate=N(x.get('rate')), paid0=k,
                                rem0=rem0, lender=x.get('lender'), pay=pay, pay_u=N(pay) if isnum(pay) else 0, p=p, dup=dup))
        self.dk_ids = [x['id'] for x in self.dk]

    # ------------------------------------------------------------------ 汽修_结算单导入
    def _js(self):
        rows = self.b.get('js') or []
        pos = {}
        for k, nm_, al, d in JS_POS:
            pos[k] = d
            for a in al:
                if a in JS_HEADERS:
                    pos[k] = JS_HEADERS.index(a) + 1
                    break
        self.js = []
        keyes, amts, costs, pkds = [], [], [], []
        bs = R0
        prev_batch = None
        for i, row in enumerate(rows):
            v = list(row['v'] if isinstance(row, dict) else row)
            v += [None] * (26 - len(v))
            ex = row if isinstance(row, dict) else {}
            batch, base, pm = ex.get('batch'), ex.get('base'), ex.get('pm')
            g = lambda k: v[pos[k] - 1] if pos[k] else None
            r = R0 + i
            flag = 1 if any(c not in (None, '') for c in v + [batch, base, pm]) else 0
            hdr = 1 if flag and any(low(gen(c)) == '开单日期' for c in v) else 0
            ods = dtext(g('date')) if flag else ''
            od = dval(g('date'), ods) if flag else 0
            plate_t = TR(g('plate'))
            dat = 1 if flag and not hdr and od > 0 and plate_t != '' else 0
            if flag:
                nb = hdr == 1 or dat == 0 or (r > R0 and TR(batch) != '' and low(gen(batch)) != low(gen(prev_batch)))
            else:
                nb = False
            if nb:
                bs = r
            prev_batch = batch
            x = dict(i=i, r=r, v=v, batch=batch, base=base, pm_raw=pm, flag=flag, hdr=hdr, od=od, dat=dat, bnd=1 if nb else 0, bs=bs,
                     plate_t=plate_t, date_raw=g('date'))
            if dat:
                x['ids'] = dtext(g('intime'))
                x['idt'] = dval(g('intime'), x['ids'], True)
                x['sds'] = dtext(g('sdate'))
                x['sd'] = dval(g('sdate'), x['sds'])
                x['dst'] = TR(g('dst'))
                sd = x['sd']
                x['rd'] = [None, od, sd if sd > 0 else od, sd if sd > 0 else (od if x['dst'] == '已结算' else 0)][self.rdc]
                x['pk'] = '#' + TR(g('plate'))
                x['amt'] = num(g('amt'))
                x['cost'] = num(g('cost'))
                x['gp'] = xround(x['amt'] - x['cost'], 2)
                x['key'] = x['pk'] + '|' + (gen(xround(x['idt'] * 86400, 0)) if x['idt'] > 0 else f'D{od}|{gen(x["amt"])}')
                x['keye'] = x['key'] if x['rd'] > 0 else ''
                x['src'] = TR(g('src'))
                x['cust'] = TR(g('cust'))
                x['catraw'] = TR(g('cat'))
                x['model'] = TR(g('model'))
                x['plate'] = plate_t
                er = TR(g('emp'))
                for a in ('／', '、', '，', ','):
                    er = er.replace(a, '/')
                x['er'] = er
            else:
                x.update(ids='', idt=0, sds='', sd=0, dst='', rd=0, pk='', amt='', cost='', gp='', key='', keye='', src='', cust='',
                         catraw='', model='', plate='', er='')
            keyes.append(x['keye'])
            amts.append(x['amt'])
            costs.append(x['cost'])
            x['first'] = (match(keyes, x['keye']) if x['keye'] else '')
            x['cnt'] = 1 if x['keye'] and R0 - 1 + x['first'] >= bs else 0
            # 付款方
            if x['src']:
                j = match(self.src_names, x['src'])
                m_src = self.src[j - 1]['p'] if j else 0
                x['sp'] = m_src if m_src > 0 else (match(self.dw_names, x['src']) or -1)
            else:
                x['sp'] = 0
            x['cp'] = (match(self.dw_names, x['cust']) or -1) if x['cust'] else 0
            if not dat:
                x['pa'] = 0
            elif self.pv(x['sp']):
                x['pa'] = x['sp']
            elif self.pv(x['cp']):
                x['pa'] = x['cp']
            else:
                j = match(self.car_keys, x['pk'])
                cp_ = self.cars[j - 1]['pu'] if j else 0
                x['pa'] = cp_ if cp_ > 0 else self.skp
            x['payer'] = gen(self.dw[x['pa'] - 1]['name']) if x['pa'] > 0 else ''
            if x['catraw']:
                j = match(self.map_names, x['catraw'])
                x['mapc'] = self.map[j - 1]['c'] if j else 0
            else:
                x['mapc'] = 0
            if not dat:
                x['tc'] = 0
            elif x['mapc'] == 1:
                x['tc'] = 1 if (x['pa'] > 0 and self.ptype(x['pa']) == 3) else 2
            else:
                x['tc'] = 4 if x['mapc'] == 0 else x['mapc'] - 1
            x['btype'] = BTYPES[max(1, x['tc']) - 1] if dat else ''
            x['ok'] = 1 if x['cnt'] == 1 and x['pa'] > 0 and x['rd'] >= self.open and self.mon(x['rd']) <= N_MON else 0
            x['mi'] = self.mon(x['rd']) if x['ok'] else 0
            er = x['er']
            p1 = TR(er.split('/')[0]) if er else ''
            p2 = TR(er.split('/', 1)[1]) if '/' in er else ''
            x['e1'] = self.emp_idx(p1) if er else 0
            x['e2'] = self.emp_idx(p2) if er else 0
            x['sh'] = 1 if x['e2'] == 0 else 0.5
            x['baseu'] = N(base) if isnum(base) else N(x['amt'])
            x['c1'] = xround(x['baseu'] * self.erate(x['e1']) * x['sh'], 2) if x['ok'] and x['e1'] > 0 else 0
            x['c2'] = xround(x['baseu'] * self.erate(x['e2']) * x['sh'], 2) if x['ok'] and x['e2'] > 0 else 0
            if dat:
                s1 = gen(self.yg[x['e1'] - 1]['name']) if x['e1'] > 0 else ('？' if x['e1'] < 0 else '')
                s2 = ('/' + (gen(self.yg[x['e2'] - 1]['name']) if x['e2'] > 0 else '？')) if x['e2'] != 0 else ''
                x['emp'] = s1 + s2
            else:
                x['emp'] = ''
            x['comm'] = x['c1'] + x['c2'] if x['ok'] else ''
            if not x['ok']:
                x['pm'] = 0
            elif isnum(pm) and N(pm) >= 36526:
                x['pm'] = self.mon(N(pm))
            else:
                x['pm'] = x['mi']
            x['pkc'] = x['pk'] if x['ok'] else ''
            x['pkd'] = f"{x['pk']}|{gen(x['rd'])}" if x['ok'] else ''
            pkds.append(x['pkd'])
            x['itxt'] = text_date(x['idt'], 'yyyy-m-d h:mm') if x['idt'] > 0 else ''
            x['ym'] = ymd(x['rd']).year * 100 + ymd(x['rd']).month if x['rd'] > 0 else ''
            x['rdate'] = x['rd'] if x['rd'] > 0 else ''
            # 问题提示
            fst = x['first'] if isinstance(x['first'], int) else None
            first_amt = amts[fst - 1] if fst else None
            first_cost = costs[fst - 1] if fst else None
            ab_ok = isnum(base) or TR(base) == ''
            ac_bad = TR(pm) != '' and not (isnum(pm) and N(pm) >= 36526)
            dup_changed = (x['cnt'] == 0 and fst is not None and
                           (xround(N(x['amt']) - N(first_amt), 2) != 0 or xround(N(x['cost']) - N(first_cost), 2) != 0))
            x['tip'] = '' if not flag else chain([
                (hdr == 1, '（表头）'),
                (dat == 0 and TR(g('date')) != '' and od == 0 and plate_t != '', '开单日期认不出来（这一行没算进去）'),
                (dat == 0 and od > 0 and plate_t == '', '没有车牌（这一行没算进去）'),
                (dat == 0, '（不是明细行，不计）'),
                (x['rd'] == 0, '（还没结算，先不算：结算以后再导入会自动算进去）'),
                (dup_changed, '重复（前面批次导入过，不计）；应收金额或成本跟前面的不一样：单据改过的话把前面那一行删掉'),
                (x['cnt'] == 0, '（重复：前面批次导入过，不计）'),
                (x['rd'] < self.open, '（开账以前的单，不算：开账那天还欠的填【往来单位】期初应收）'),
                (self.mon(x['rd']) > N_MON, MON_MSG),
                (x['pa'] == 0, '付款方找不到（【基础资料】① 散客要在往来单位表）'),
                (not ab_ok, '计提成产值要填数字'),
                (ac_bad, '绩效月份要填日期（那个月任一天）'),
                (fst is not None and R0 - 1 + fst < r, '注意：这一批上面有一行同一辆车、同一进厂时间（重复贴的话删掉一行；两张都是真的单就不用管）'),
                (x['ok'] == 1 and countif_eq(pkds, x['pkd']) > 1, '注意：这辆车同一天上面还有别的单（进厂时间不一样，两张都算，不是重复贴的）'),
                (x['src'] != '' and not self.pv(x['sp']), '注意：客户来源在【基础资料】⑤、【往来单位】都找不到（按客户、挂账车辆、散客记）'),
                (x['catraw'] == '', '注意：没有修理类别（按维修算）'),
                (x['mapc'] == 0, '注意：修理类别在【基础资料】③ 没有（按维修算）'),
                (er == '', '注意：没有接车人（不算提成）'),
                (x['e1'] < 0 or x['e2'] < 0, '注意：接车人不在【员工】（姓名或「系统里的名字」对不上，不算提成）'),
                (N(x['amt']) == 0 and N(x['cost']) > 0, '注意：应收金额是 0、成本不是 0（系统里还没定价？）'),
                (N(x['amt']) == 0, '注意：应收金额是 0'),
                (N(x['amt']) < 0, '注意：应收金额是负数')])
            self.js.append(x)
        keys = [x['key'] for x in self.js if x['key']]
        ncnt = sum(x['cnt'] for x in self.js)
        self.js_stats = (f'结算单 {len(keys)} 张，计入 {ncnt} 张，应收金额 '
                         f'{xround(sum(N(x["amt"]) for x in self.js if x["cnt"] == 1), 2):,.2f}；重复、不算的 {len(keys) - ncnt} 张')

    # ------------------------------------------------------------------ 资金流水
    def _zj(self):
        self.zj = []
        rows = self.b.get('cash') or []
        tsum0 = sum(N(a['open_raw']) for a in self.acc if a['ok'] == 1)
        st_run = 0.0
        loan_cnt = {}
        for j, row in enumerate(rows, 1):
            g = row.get
            content = any(TR(g(k)) != '' for k in ZJ_INPUT)
            du = int(math.floor(N(g('date')))) if isnum(g('date')) else 0
            acc_i = self.acc_idx(g('acct'))
            ok = (du >= self.open and self.mon(du) <= N_MON and acc_i > 0 and self.acc_ok(acc_i) and numok(g('inc'), g('out')) and
                  (N(g('inc')) != 0 or N(g('out')) != 0) and (N(g('inc')) == 0 or N(g('out')) == 0))
            mi = self.mon(du) if ok else 0
            cat_i = self.cat_idx(g('cat'))
            cat_ok = self.cat_ok(cat_i)
            ct = self.cats[cat_i - 1]['ct'] if cat_ok else 0
            plc = self.cats[cat_i - 1]['plc'] if ct == T['损益'] else 0
            ln = max(0, self.cats[cat_i - 1]['ln']) if cat_i > 0 else 0
            dd = max(0, self.cats[cat_i - 1]['dd']) if ct == T['损益'] else 0
            p = self.dw_idx(g('party'))
            e = self.yg_idx(g('emp'))
            ref = TR(g('ref'))
            kk = '#' + ref if ref else ''
            party_need = ct in PARTY_CT
            ptyped = TR(g('party')) != ''
            if ct == T['收款']:
                pu = p if self.pv(p) else (self.skp if not ptyped and self.skp > 0 else 0)
            elif party_need or (ct == T['配件采购'] and ptyped):
                pu = p if self.pv(p) else 0
            else:
                pu = 0
            pok = (self.pv(p) or (not ptyped and self.skp > 0)) if ct == T['收款'] else self.pv(p)
            if ct in (T['借款'], T['还贷款']):
                lr = 0 if kk == '' else (match(self.dk_ids, ref) or -1)
            else:
                lr = 0
            loan_ok = lr > 0 and self.dk[lr - 1]['ok'] == 1
            praw = 0 if TR(g('peer')) == '' else (match(self.acc_names, TR(g('peer'))) or -1)
            peer_ok = praw > 0 and self.acc_ok(praw) and praw != acc_i
            net = xround(N(g('inc')) - abs(N(g('out'))), 2) if ok else 0.0
            outp = abs(N(g('out'))) if ok else 0.0
            bad = (not cat_ok or (party_need and not pok) or (TR(g('peer')) != '' and (ct != T['内部调账'] or not peer_ok)) or
                   (ct == T['还贷款'] and (not loan_ok or net > 0)) or (ct == T['借款'] and kk != '' and not loan_ok))
            eff = 0 if (not ok or ct == 0) else (0 if bad else ct)
            peer_i = praw if eff == T['内部调账'] and peer_ok else 0
            dsc = N(g('disc')) if ok and eff in (T['收款'], T['付款']) else 0.0
            dza = -net if eff == T['损益'] and dd > 0 and self.ev(e) else 0.0
            sk = du * 100000 + SK_OFF['zj'] + j if eff in (T['收款'], T['付款']) else 0
            st = net if ok and peer_i == 0 else 0.0
            rk = lr if ok and ct == T['还贷款'] else 0
            if rk:
                loan_cnt[rk] = loan_cnt.get(rk, 0) + 1
            intr = 0.0
            if eff == T['还贷款']:
                L_ = self.dk[lr - 1]
                kth = L_['paid0'] + loan_cnt.get(lr, 0)
                rt = L_['rate'] / 12
                try:
                    if L_['mi'] == 1:
                        sched = 0 if rt == 0 else ipmt(rt, kth, L_['n'], -L_['P'])
                    elif L_['mi'] == 2:
                        sched = L_['P'] * rt * (1 - (kth - 1) / L_['n'])
                    else:
                        sched = L_['P'] * rt
                    intr = min(-net, max(0, xround(sched, 2)))
                except ValueError:
                    intr = 0.0
            ak = acc_i if ok else 0
            st_run += st
            x = dict(j=j, row=row, content=content, flag=1 if content else 0, du=du, acc_i=acc_i, ok=1 if ok else 0, mi=mi, cat_i=cat_i,
                     cat_ok=cat_ok, ct=ct, plc=plc, ln=ln, dd=dd, p=p, e=e, kk=kk, pu=pu, lr=lr, loan_ok=loan_ok, praw=praw, peer_ok=peer_ok,
                     net=net, outp=outp, eff=eff, peer_i=peer_i, dsc=dsc, dza=dza, sk=sk, st=st, rk=rk, ak=ak, intr=intr,
                     ptyped=ptyped, party_need=party_need, pok=pok, inc=N(g('inc')),
                     acc_t=self.acc[acc_i - 1]['t'] if acc_i > 0 else 0,
                     ik=('#' + TR(g('ino'))) if eff == T['收款'] and TR(g('ino')) else '')
            x['tsum'] = xround(tsum0 + st_run, 2) if content else 0
            x['tot'] = x['tsum'] if content else ''
            self.zj.append(x)
        for x in self.zj:                                   # 本账户余额：这个账户从第一行到这一行
            a = x['ak']
            if a == 0:
                x['bal'] = ''
                continue
            upto_ = self.zj[:x['j']]
            x['bal'] = xround(N(self.acc[a - 1]['open_raw']) + sum(z['net'] for z in upto_ if z['ak'] == a)
                              - sum(z['net'] for z in upto_ if z['peer_i'] == a), 2)
        for x in self.zj:
            x['tip'] = self._zj_tip(x)

    def _datechk(self, d, du, missing, before):
        return [(TR(d) != '' and du == 0, DATE_BAD), (du == 0, missing), (du < self.open, before),
                (self.mon(du) > N_MON if du else False, MON_MSG)]

    def _zj_tip(self, x):
        if not x['content']:
            return ''
        g = x['row'].get
        ct, p, e = x['ct'], x['p'], x['e']
        etyped = TR(g('emp')) != ''
        return chain(self._datechk(g('date'), x['du'], '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】② 期初余额）') + [
            (TR(g('acct')) == '', '没选收支付账户'),
            (x['acc_i'] < 0, '账户不在【基础资料】② 资金账户'),
            (not self.acc_ok(max(1, x['acc_i'])), '【基础资料】② 这个账户那一行有问题'),
            (not numok(g('inc'), g('out')), '收入、支出要填数字'),
            (N(g('inc')) != 0 and N(g('out')) != 0, '一行只填收入或支出一边'),
            (N(g('inc')) == 0 and N(g('out')) == 0, '没填金额'),
            (x['praw'] < 0, '对方账户不在【基础资料】② 资金账户'),
            (x['praw'] > 0 and x['praw'] == x['acc_i'], '对方账户跟收支付账户一样'),
            (x['praw'] > 0 and not x['peer_ok'], '对方账户那一行有问题'),
            (TR(g('cat')) == '' and TR(g('peer')) != '', '收支类别没选：填了对方账户的选「内部调账」'),
            (TR(g('cat')) == '', '收支类别没选（从下拉选）'),
            (x['cat_i'] < 0, '收支类别不在【收支类别】'),
            (not x['cat_ok'], '【收支类别】这个类别那一行有问题'),
            (TR(g('peer')) != '' and ct != T['内部调账'], '填了对方账户的，收支类别要选内部调账'),
            (x['party_need'] and ct != T['收款'] and not x['ptyped'], '付款、保险管理费、往来款要填往来单位'),
            (x['party_need'] and x['ptyped'] and p < 0, '往来单位不在【往来单位】'),
            (x['party_need'] and x['ptyped'] and not self.pv(p), '【往来单位】这个单位那一行有问题'),
            (ct == T['收款'] and not x['pok'], '收款记给谁找不到（【基础资料】① 散客要在往来单位表）'),
            (ct == T['还贷款'] and x['kk'] == '', '还贷款要在「车牌」栏填贷款号（【贷款台账】的）'),
            (ct == T['还贷款'] and not x['loan_ok'], '贷款号不在【贷款台账】（或那一行有问题）'),
            (ct == T['还贷款'] and x['net'] > 0, '还贷款要记在支出'),
            (ct == T['借款'] and x['kk'] != '' and not x['loan_ok'], '贷款号不在【贷款台账】（或那一行有问题）'),
            (not numok(g('disc')), '优惠／折让要填数字'),
            (etyped and e < 0, '员工不在【员工】'),
            (N(g('disc')) != 0 and ct not in (T['收款'], T['付款']), '注意：优惠／折让只用在收款、付款（这个不算）'),
            (ct == T['收款'] and not x['ptyped'] and self.skp > 0 and x['kk'] == '', '注意：收款没填往来单位，记给散客'),
            (ct == T['配件采购'] and x['ptyped'] and not self.pv(p), '注意：往来单位不在表里（配件采购不用往来单位，这个不算）'),
            (x['dd'] > 0 and not etyped, '注意：返点、施救费没填员工（不扣提成）'),
            (x['dd'] > 0 and etyped and not self.ev(e), '注意：【员工】这个人那一行有问题（不扣提成）'),
            (etyped and ct != T['发工资'] and x['dd'] == 0, '注意：这个类别不用员工（只有发工资、返点施救费才用）'),
            (TR(g('ino')) != '' and ct != T['收款'], '注意：发票号码只用在收款（这个不算）'),
            (x['ptyped'] and p <= 0 and not x['party_need'] and ct != T['配件采购'], '注意：往来单位不在表里（这个类别不用往来单位，不算）'),
            (ct == T['保险管理费'] and self.pv(p) and self.ptype(p) != 3, '注意：保险管理费的往来单位一般是保险公司'),
            (x['ok'] == 1 and isnum(x['bal']) and x['bal'] < -0.005 and x['acc_t'] not in (2, 3), '注意：这个账户的余额是负数'),
            (ct == T['发工资'] and not etyped, '（发工资、交社保没填员工：只冲应付工资合计，不算到人）')])

    # ------------------------------------------------------------------ 应收应付登记
    def _ys(self):
        self.ys = []
        for j, row in enumerate(self.b.get('ys') or [], 1):
            g = row.get
            content = any(TR(g(k)) != '' for k in YS_INPUT)
            du = int(math.floor(N(g('date')))) if isnum(g('date')) else 0
            ki = code_of(g('kind'), YS_KINDS)
            p = self.dw_idx(g('party'))
            e = self.yg_idx(g('emp'))
            cat_i = self.cat_idx(g('cat'))
            cat_ok = self.cat_ok(cat_i)
            ctv = self.cats[cat_i - 1]['ct'] if cat_ok else 0
            plv = self.cats[max(1, cat_i) - 1]['plc'] if self.cats else 0
            plc = plv if ctv == T['损益'] else 0
            dd = max(0, self.cats[cat_i - 1]['dd']) if ctv == T['损益'] else 0
            ok = (du >= self.open and self.mon(du) <= N_MON and ki > 0 and self.pv(p) and ctv in (T['损益'], T['配件采购']) and
                  isnum(g('amt')) and N(g('amt')) > 0)
            hamt = (1 if ki == 1 else -1) * xround(N(g('amt')), 2) if ok else 0.0
            ref = TR(g('ref'))
            x = dict(j=j, row=row, content=content, du=du, ki=ki, p=p, e=e, cat_i=cat_i, cat_ok=cat_ok, ctv=ctv, plc=plc, plv=plv, dd=dd,
                     ok=1 if ok else 0, mi=self.mon(du) if ok else 0, hamt=hamt, pj=-hamt if ok and ctv == T['配件采购'] else 0.0,
                     kk='#' + ref if ref else '', dza=-hamt if ok and dd > 0 and self.ev(e) else 0.0,
                     sk=du * 100000 + SK_OFF['ys'] + j if ok else 0)
            etyped = TR(g('emp')) != ''
            x['tip'] = '' if not content else chain(self._datechk(g('date'), du, '没填日期', '（开账以前的，不算：开账那天还欠的填【往来单位】期初）') + [
                (ki == 0, '没选应收／应付'), (ki < 0, '应收／应付从下拉选'),
                (TR(g('party')) == '', '没填往来单位'), (p < 0, '往来单位不在【往来单位】'),
                (not self.pv(p), '【往来单位】这个单位那一行有问题'),
                (TR(g('cat')) == '', '没选收支类别'), (cat_i < 0, '收支类别不在【收支类别】'),
                (not cat_ok, '【收支类别】这个类别那一行有问题'),
                (ctv not in (T['损益'], T['配件采购']), '这里要选损益类（算利润的）或配件采购类（赊的配件）的类别'),
                (not isnum(g('amt')), '金额要填数字'), (N(g('amt')) <= 0, '金额填正数'),
                (etyped and e < 0, '员工不在【员工】'),
                (ki == 1 and ctv == T['配件采购'], '注意：配件采购登记应收＝供应商退货（冲应付、减配件）'),
                (ki == 1 and 2 <= plv <= 5, '注意：应收一般选收入类的类别（其他业务收入、营业外收支）'),
                (ki == 2 and plv == 1 and TR(g('cat')) != '维修收入差额', '注意：应付一般选成本费用类的类别'),
                (dd > 0 and not etyped, '注意：返点、施救费没填员工（不扣提成）'),
                (etyped and dd == 0, '注意：这个类别不用员工（只有返点、施救费才用）'),
                (TR(g('due')) != '' and not isnum(g('due')), '注意：到期日不是日期')])
            self.ys.append(x)

    # ------------------------------------------------------------------ 汽修_补录调整
    def _bl(self):
        self.bl = []
        for j, row in enumerate(self.b.get('bl') or [], 1):
            g = row.get
            content = any(TR(g(k)) != '' for k in BL_INPUT)
            du = int(math.floor(N(g('date')))) if isnum(g('date')) else 0
            ki = code_of(g('kind'), BL_KINDS)
            p = self.dw_idx(g('sup'))
            F = N(g('amt'))
            ok = (content and du >= self.open and self.mon(du) <= N_MON and ki > 0 and isnum(g('amt')) and F != 0 and (F > 0 or ki == 5) and
                  (TR(g('sup')) == '' or self.pv(p)) and (ki != 1 or self.pv(p)))
            inv = [0, F, 0 if p > 0 else -F, F, -F, F][ki] if ok else 0.0
            cost = [0, 0, F, -F, F, -F][ki] if ok else 0.0
            ap = F if ok and p > 0 and ki in (1, 2) else 0.0
            x = dict(j=j, row=row, content=content, du=du, ki=ki, p=p, F=F, ok=1 if ok else 0, mi=self.mon(du) if ok else 0, inv=inv,
                     cost=cost, ap=ap, sk=du * 100000 + SK_OFF['bl'] + j if ok and p > 0 and ki in (1, 2) else 0)
            x['tip'] = '' if not content else chain(self._datechk(g('date'), du, '没填日期', '（开账以前的，不算）') + [
                (ki == 0, '没选类型'), (ki < 0, '类型只选 ' + '、'.join(BL_KINDS)),
                (not isnum(g('amt')), '金额要填数字'), (F == 0, '缺金额'),
                (F < 0 and ki != 5, '金额填正数（盘盈、盘亏已经分开了）'),
                (ki == 1 and TR(g('sup')) == '', '补录入库要填供应商（记应付）'),
                (TR(g('sup')) != '' and p < 0, '供应商不在【往来单位】'),
                (TR(g('sup')) != '' and not self.pv(p), '【往来单位】这个供应商那一行有问题'),
                (ki in (3, 4, 5) and TR(g('reason')) == '', '注意：盘点调整最好写原因')])
            self.bl.append(x)

    # ------------------------------------------------------------------ 管理费计提
    def _gf(self):
        self.gf = []
        kxs = []
        for j, row in enumerate(self.b.get('gf') or [], 1):
            g = row.get
            content = any(TR(g(k)) != '' for k in GF_INPUT)
            du = int(math.floor(N(g('month')))) if isnum(g('month')) else 0
            mraw = self.mon(du) if du > 0 else 0
            p = self.dw_idx(g('party'))
            kx = p * 1000 + mraw if 1 <= mraw <= N_MON and self.pv(p) and isnum(g('amt')) else 0
            kxs.append(kx)
            ok = kx > 0 and kxs.count(kx) == 1
            x = dict(j=j, row=row, content=content, du=du, mraw=mraw, p=p, kx=kx, ok=1 if ok else 0, mi=mraw if ok else 0, amt=N(g('amt')))
            x['tip'] = '' if not content else chain([
                (TR(g('month')) != '' and du == 0, '月份要填日期（那个月任何一天）'),
                (du == 0, '没填月份'),
                (mraw < 1, '（开账以前的月份，不算：开账那天还没付的填【往来单位】期初未付管理费）'),
                (mraw > N_MON, MON_MSG),
                (TR(g('party')) == '', '没填保险公司'), (p < 0, '保险公司不在【往来单位】'),
                (not self.pv(p), '【往来单位】这个单位那一行有问题'),
                (not isnum(g('amt')), '计提金额要填数字'),
                (kxs.count(kx) > 1, '这家这个月上面已经有一行（只算上面那行）'),
                (self.ptype(p) != 3, '注意：往来单位不是保险公司'),
                (N(g('amt')) < 0, '注意：计提金额是负数')])
            self.gf.append(x)

    # ------------------------------------------------------------------ 工资表
    def _gz(self):
        self.gz = []
        kxs = []
        for j, row in enumerate(self.b.get('gz') or [], 1):
            g = row.get
            content = any(TR(g(k)) != '' for k in GZ_INPUT)
            du = int(math.floor(N(g('month')))) if isnum(g('month')) else 0
            mraw = self.mon(du) if du > 0 else 0
            e = self.yg_idx(g('name'))
            Y = self.yg[e - 1] if e > 0 else None
            val = {}
            for k in GZ_CALC:
                if k in row:
                    val[k] = row[k]
                elif Y is None:
                    val[k] = ''
                elif k == 'post':
                    val[k] = gen(Y['post'])
                elif k == 'perf':
                    perf = (sum(x['c1'] for x in self.js if x['e1'] == e and x['pm'] == mraw) +
                            sum(x['c2'] for x in self.js if x['e2'] == e and x['pm'] == mraw) -
                            sum(z['dza'] for z in self.zj if z['e'] == e and z['mi'] == mraw) -
                            sum(y['dza'] for y in self.ys if y['e'] == e and y['mi'] == mraw))
                    val[k] = xround(perf, 2)
                else:
                    val[k] = Y[k]
            nums_np = numok(val['base'], val['allow'], g('other'), g('deduct'), val['ssp'], g('tax'), val['ssc'])
            kx = e * 1000 + mraw if 1 <= mraw <= N_MON and self.ev(e) and nums_np else 0
            kxs.append(kx)
            dup = kx > 0 and kxs.count(kx) > 1
            ok = kx > 0 and numok(val['perf']) and not dup
            if e <= 0:
                to_i = 0
            else:
                post = TR(val['post'])
                if post == TR(Y['post']):
                    to_i = Y['to_i']
                else:
                    pi = match(self.post_names, post) or 0
                    to_i = self.posts[pi - 1]['to'] if pi > 0 else Y['to_i']
            x = dict(j=j, row=row, content=content, du=du, mraw=mraw, e=e, val=val, kx=kx, dup=dup, ok=1 if ok else 0,
                     mi=mraw if ok else 0, to_i=to_i)
            if ok:
                gross = xround(N(val['base']) + N(val['perf']) + N(val['allow']) + N(g('other')) - N(g('deduct')), 2)
                net = xround(gross - N(val['ssp']) - N(g('tax')), 2)
                cost = xround(gross + N(val['ssc']), 2)
            else:
                gross = net = cost = 0 if content else ''
            x.update(gross=gross, net=net, cost=cost)
            post_i = match(self.post_names, TR(val['post'])) or 0
            nums = numok(val['base'], val['perf'], val['allow'], g('other'), g('deduct'), val['ssp'], g('tax'), val['ssc'])
            x['tip'] = '' if not content else chain([
                (TR(g('month')) != '' and du == 0, '月份要填日期（那个月任何一天）'),
                (du == 0, '没填月份'),
                (mraw < 1, '（开账以前的月份，不算：开账那天还欠的工资填【员工】期初欠薪）'),
                (mraw > N_MON, MON_MSG),
                (TR(g('name')) == '', '没填姓名'), (e < 0, '姓名不在【员工】'), (not self.ev(e), '【员工】这个人那一行有问题'),
                (not nums, '金额要填数字'),
                (dup, '这个人这个月上面已经有一行（只算上面那行）'),
                (TR(val['post']) != '' and post_i == 0, '注意：岗位不在【基础资料】⑥（按员工的工资计入算）'),
                (N(net) < 0, '注意：实发是负数')])
            x['n'] = {k: N(val[k]) for k in GZ_CALC if k != 'post'}
            x['n'].update(other=N(g('other')), deduct=N(g('deduct')), tax=N(g('tax')))
            self.gz.append(x)

    # ------------------------------------------------------------------ 销项、进项发票
    def _fp(self, key, kind):
        xx = kind == '销项'
        rows = self.b.get(key) or []
        other = 'buy' if xx else 'sell'
        out = []
        hr = 0
        hpos = {}
        for i, row in enumerate(rows):
            v = list(row['v'] if isinstance(row, dict) else row)
            v += [None] * (27 - len(v))
            pick = row.get('pick') if isinstance(row, dict) else None
            r = R0 + i
            flag = 1 if any(c not in (None, '') for c in v) or TR(pick) != '' else 0
            cnt = lambda s: sum(1 for c in v if low(gen(c)) == s)
            is_hdr = 1 if flag and cnt('开票日期') > 0 and cnt('金额') + cnt('价税合计') > 0 else 0
            if is_hdr:
                hr = r
                pos = {}
                for k in FP_FIELDS:
                    pos[k] = 0
                    for nm_ in FP_NAMES[k]:
                        j = match(v, nm_)
                        if j:
                            pos[k] = j
                            break
                hpos[r] = pos
            P_ = hpos[hr] if hr else FP_DEFAULT
            val = lambda k: (None if P_[k] == 0 else v[P_[k] - 1])
            x = dict(i=i, r=r, v=v, pick=pick, flag=flag, is_hdr=is_hdr, hr=hr)
            if flag and not is_hdr:
                no_v = val('no')
                no_t = TR(gen(no_v) if gen(no_v) != '' else gen(val('code')) + gen(val('no2')))
                x['no'] = '#' + no_t if no_t else ''
                x['other'] = TR(val(other))
                x['status'] = TR(val('status'))
                x['goods'] = TR(val('goods'))
            else:
                x.update(no='', other='', status='', goods='')
            x['fmt'] = '' if not flag else ('明细' if P_['goods'] > 0 else '基础')
            data = flag and not is_hdr and x['no'] != '' and (num(val('amt')) != 0 or num(val('tax')) != 0 or num(val('total')) != 0)
            x['data'] = 1 if data else 0
            if data:
                x['date_u'] = dval(val('date'), dtext(val('date')))
                x['amt'] = num(val('amt'))
                x['tax'] = num(val('tax'))
                x['total'] = num(val('total')) if P_['total'] > 0 else num(val('amt')) + num(val('tax'))
                x['dkey'] = f"{x['no']}|{x['goods']}|{t2(x['amt'])}|{t2(x['tax'])}"
            else:
                x.update(date_u='', amt='', tax='', total='', dkey='')
            pk = TR(pick)
            oth = x['other']
            if not data:
                pi = 0
            elif pk != '':
                pi = match(self.dw_names, pk) or -1
            elif oth == '':
                pi = 0
            else:
                pi = match([d['full'] for d in self.dw], oth) or match(self.dw_names, oth)
                if not pi:
                    lo = oth.lower()
                    kw = [k for k, d in enumerate(self.dw, 1) if len(d['kw']) >= 2 and d['kw'].lower() in lo]
                    nm = [k for k, d in enumerate(self.dw, 1) if len(gen(d['name'])) >= 2 and gen(d['name']).lower() in lo]
                    pi = kw[-1] if kw else (nm[-1] if nm else 0)
            x['party_i'] = pi
            x['party'] = gen(self.dw[pi - 1]['name']) if pi > 0 else ''
            out.append(x)
        dkeys = []
        for x in out:
            x['dup'] = x['dkey'] != '' and countif_eq(dkeys, x['dkey']) > 0
            dkeys.append(x['dkey'])
        for x in out:
            x['basic'] = x['fmt'] == '明细' and any(y['no'].lower() == x['no'].lower() and y['fmt'] == '基础' and y['data'] == 1 for y in out)
            x['void'] = '作废' in x['status']
            du = x['date_u']
            dn = N(du) if isnum(du) else 0
            if x['data'] == 0 or dn < self.open or self.mon(dn) > N_MON or x['void'] or x['dup'] or x['basic']:
                use = 0
            else:
                use = 1 if self.pv(x['party_i']) else 0
            x['use'] = use
            x['mi'] = self.mon(dn) if use else 0
            pi = x['party_i']
            want = (self.dw[pi - 1]['inv_i'] == 0 if pi > 0 else False) if xx else (self.ptype(pi) == 3)
            x['tip'] = '' if not x['flag'] else chain([
                (x['is_hdr'] == 1, '（表头）'),
                (x['data'] == 0, '（不是发票行：没有发票号码或金额，不计）'),
                (not isnum(du) or dn == 0, '开票日期认不出来（这行不算）'),
                (dn < self.open, '（开账以前开的票，不算：开账那天的票差填在【往来单位】期初票差）'),
                (self.mon(dn) > N_MON, MON_MSG),
                (x['void'], '（作废的票，不算）'),
                (x['dup'], '（重复贴的，不算）'),
                (x['basic'], '（这张票的基础信息已经贴了，明细不重复算）'),
                (TR(x['pick']) != '' and pi < 0, '手选的单位不在【往来单位】'),
                (pi == 0, f'{"购方" if xx else "销方"}名称对不上往来单位：在「对应单位」手选，或者在【往来单位】填开票名称、关键词'),
                (not self.pv(pi), '【往来单位】这个单位那一行有问题'),
                (want, '注意：这家在【往来单位】设的是不要开票' if xx else '注意：对到的是保险公司（进项发票一般是配件商、外修厂开的）'),
                (abs(N(x['amt']) + N(x['tax']) - N(x['total'])) > 0.05, '注意：金额＋税额≠价税合计')])
        return out


# ===================================================================== tips of the master sheets, 首页 counts
def is_red(t):
    return bool(t) and not t.startswith('注意') and not t.startswith('（')


def jc_tips(en):
    """【基础资料】tips: the ① 设置 cell, then ② accounts, ③ map, ④ cars, ⑤ sources, ⑥ posts (row by row as the book fills them)"""
    s = en.set_raw
    o = s['open']
    out = {'set': chain([
        (TR(o) != '' and not isnum(o), '开账日期要填日期'),
        (TR(s['rate']) != '' and rate_of(s['rate']) == '', '提成比例要填数字（5% 这样）'),
        (not numok(s['days']), '账期要填数字'),
        (en.rdc_raw < 0, '维修收入算在哪一天只选 ' + '、'.join(RDATE_OPTS)),
        (en.mbc_raw < 0, '保险管理费按什么计提只选 ' + '、'.join(MBASE_OPTS)),
        (en.skp == 0, '没挂账的维修单记给谁：这个名称要在【往来单位】（空着＝散客）'),
        (isnum(o) and ymd(N(o)).day != 1, '注意：开账日期最好是月初 1 号（月度报表按整月算）')])}
    acc = []
    for a in en.acc:
        r = a['raw']
        nm_ = TR(r.get('name'))
        acc.append(chain([
            (nm_ == '' and (TR(r.get('type')) != '' or TR(r.get('open')) != ''), '没填账户名称'), (nm_ == '', ''),
            (wild(r.get('name')), WILD_MSG), (spaced(r.get('name')), SPACE_MSG), (not a['first'], '账户名称重复（只认上面那个）'),
            (a['t'] < 0, '类型只选 ' + '、'.join(ACC_TYPES)), (not numok(r.get('open')), '期初余额要填数字'),
            (TR(r.get('type')) == '', '注意：没选类型（当对公账户算）')]))
    out['acc'] = acc
    mp = []
    for m in en.map:
        r = m['raw']
        s_ = TR(r.get('sys'))
        mp.append(chain([(s_ == '' and TR(r.get('base')) != '', '没填修理类别'), (s_ == '', ''), (wild(r.get('sys')), WILD_MSG),
                         (not m['first'], '修理类别重复（只认上面那个）'), (m['cde'] == 0, '业务类型没选'),
                         (m['cde'] < 0, '业务类型只选 ' + '、'.join(MAP_TYPES))]))
    out['map'] = mp
    cars = []
    for c in en.cars:
        r = c['raw']
        pl = TR(r.get('plate'))
        cars.append(chain([(pl == '' and TR(r.get('unit')) != '', '没填车牌'), (pl == '', ''), (c['dup'], '车牌重复（只认上面那个）'),
                           (TR(r.get('unit')) == '', '没填付款单位'), (c['p'] < 0, '付款单位不在【往来单位】'),
                           (not en.pv(c['p']), '【往来单位】这个单位那一行有问题')]))
    out['car'] = cars
    srcs = []
    for c in en.src:
        r = c['raw']
        s_ = TR(r.get('src'))
        srcs.append(chain([(s_ == '' and TR(r.get('unit')) != '', '没填客户来源'), (s_ == '', ''), (wild(r.get('src')), WILD_MSG),
                           (not c['first'], '客户来源重复（只认上面那个）'), (TR(r.get('unit')) == '', '没填付款方'),
                           (c['u'] < 0, '付款方不在【往来单位】'), (not en.pv(c['u']), '【往来单位】这个单位那一行有问题')]))
    out['src'] = srcs
    posts = []
    for p in en.posts:
        r = p['raw']
        nm_ = TR(r.get('name'))
        posts.append(chain([(nm_ == '' and (TR(r.get('to')) != '' or TR(r.get('ext')) != ''), '没填岗位名称'), (nm_ == '', ''),
                            (wild(r.get('name')), WILD_MSG), (not p['first'], '岗位重复（只认上面那个）'),
                            (p['cde'] < 0, '工资计入只选 ' + '、'.join(WAGE_TO)), (p['ext_c'] < 0, '拿提成只填 是／否'),
                            (p['cde'] == 0, '注意：工资计入没选（算管理费用）')]))
    out['post'] = posts
    return out


def lb_tips(en):
    cats = []
    for c in en.cats:
        r = c['raw']
        nm_ = TR(r.get('name'))
        ct = c['ct']
        cats.append(chain([
            (nm_ == '' and (TR(r.get('type')) != '' or TR(r.get('line')) != ''), '没填类别名称'), (nm_ == '', ''),
            (wild(r.get('name')), WILD_MSG), (spaced(r.get('name')), SPACE_MSG), (not c['first'], '类别名称重复（只认上面那个）'),
            (ct == 0, '类型没选'), (ct < 0, '类型只选 ' + '、'.join(CAT_TYPES)),
            (ct == T['损益'] and TR(r.get('pl')) == '', '损益类要选利润表项目'), (c['plc'] < 0, '利润表项目只选 ' + '、'.join(PL_ITEMS)),
            (c['ln'] < 0, '收支明细表的行不在右边 ②（或者那一行有问题）'), (c['dd'] < 0, '外勤扣减只选 客户返点、施救费'),
            (ct != T['损益'] and TR(r.get('pl')) != '', '注意：只有损益类才用利润表项目（这个不算）'),
            (ct != T['损益'] and TR(r.get('ded')) != '', '注意：只有损益类才用外勤扣减（这个不算）'),
            (c['ln'] == 0, '注意：没选收支明细表的行（报表放在「没分行的类别」）')]))
    lines = []
    for x in en.lines:
        r = x['raw']
        nm_ = TR(r.get('name'))
        lines.append(chain([(nm_ == '' and TR(r.get('block')) != '', '没填行名称'), (nm_ == '', ''), (wild(r.get('name')), WILD_MSG),
                            (not x['first'], '行名称重复（只认上面那个）'), (x['bc_raw'] < 0, '大类只选 ' + '、'.join(LINE_BLOCKS)),
                            (x['bc_raw'] == 0, '注意：没选大类（算其他）')]))
    return cats, lines


def dw_tips(en):
    out = []
    for d in en.dw:
        r = d['raw']
        nm_ = TR(r.get('name'))
        filled = any(TR(r.get(k)) != '' for k in DW_INPUT if k != 'name')
        out.append(chain([
            (nm_ == '' and filled, '没填名称'), (nm_ == '', ''), (wild(r.get('name')), WILD_MSG), (spaced(r.get('name')), SPACE_MSG),
            (not d['first'], '名称重复（只认上面那个）'), (d['ti'] == 0, '类型没选'), (d['ti'] < 0, '类型只选 ' + '、'.join(DW_TYPES)),
            (not numok(*(r.get(c) for c in ('days', 'ar0', 'ap0', 'o0', 'm0', 'iv0'))), '账期、期初要填数字'),
            (d['inv'] < 0, '要开票只填 是／否'),
            (TR(r.get('mrate')) != '' and d['mr'] == '', '管理费比例要填数字（35% 这样）'),
            ((N(r.get('m0')) != 0 or TR(r.get('mrate')) != '') and d['ti'] != 3, '注意：管理费比例、期初未付管理费一般只有保险公司才填'),
            (len(TR(r.get('kw'))) == 1, '注意：开票名称关键词至少两个字（一个字不算）'),
            (N(r.get('ar0')) != 0 and N(r.get('ap0')) != 0, '注意：期初应收、应付都填了（会互相抵）')]))
    return out


def yg_tips(en):
    out = []
    for y in en.yg:
        r = y['raw']
        nm_ = TR(r.get('name'))
        filled = any(TR(r.get(k)) != '' for k in YG_INPUT if k != 'name')
        out.append(chain([
            (nm_ == '' and filled, '没填姓名'), (nm_ == '', ''), (wild(r.get('name')), WILD_MSG), (spaced(r.get('name')), SPACE_MSG),
            (not y['first'], '姓名重复（只认上面那个）'), (y['pi'] < 0, '岗位不在【基础资料】⑥'),
            (y['to_c'] < 0, '工资计入只选 ' + '、'.join(WAGE_TO)),
            (TR(y['rate_txt']) != '' and rate_of(y['rate_txt']) == '', '提成比例要填数字（5% 这样）'),
            (y['al'] != '' and y['al_dup'], '系统里的名字跟上面的人重复（只认上面那个）'),
            (y['al'] != '' and y['al_name'], '系统里的名字跟别人的姓名一样（不算）'),
            (not numok(*(r.get(c) for c in ('base', 'allow', 'ssp', 'ssc', 'w0'))), '工资、社保、欠薪要填数字'),
            (TR(r.get('join')) != '' and not isnum(r.get('join')), '注意：入职日期不是日期'),
            (TR(r.get('leave')) != '' and not isnum(r.get('leave')), '注意：离职日期不是日期'),
            (TR(r.get('post')) == '', '注意：没选岗位（工资算管理费用）')]))
    return out


def qc_tips(en):
    out = []
    for q in en.qc:
        r = q['raw']
        out.append(chain([
            (TR(r.get('item')) == '' and (TR(r.get('amt')) != '' or TR(r.get('note')) != ''), '没选项目'), (TR(r.get('item')) == '', ''),
            (q['it'] < 0, '项目从下拉选'), (not isnum(r.get('amt')), '金额要填数字'), (N(r.get('amt')) < 0, '注意：金额是负数（一般填正数）')]))
    return out


def dk_tips(en):
    out = []
    for x in en.dk:
        r = x['raw']
        id_ = TR(r.get('id'))
        out.append(chain([
            (id_ == '' and (TR(r.get('principal')) != '' or TR(r.get('lender')) != ''), '没填贷款号'), (id_ == '', ''),
            (wild(r.get('id')), '贷款号里不能有 * ? ~'), (x['dup'], '贷款号重复（只认上面那个）'),
            (not numok(r.get('principal'), r.get('rate'), r.get('n'), r.get('paid0')), '本金、利率、期数、已还期数要填数字'),
            (x['P'] <= 0, '缺本金'), (x['n'] <= 0, '缺期数'), (x['mi'] < 0, '还款方式只选 ' + '、'.join(LOAN_METHODS)),
            (x['mode'] < 0, '放款方式只选 ' + '、'.join(LOAN_MODES)),
            (x['p'] < 0, '出借方不在【往来单位】'),
            (x['mode'] == 2 and TR(r.get('paid0')) == '', '注意：期初已有的贷款要填开账前已还期数（空着当 0）'),
            (TR(r.get('rate')) == '', '注意：年利率没填（当 0 算，没有利息）')]))
    return out


def counts(en):
    """首页 ③: (红字, 注意) per sheet in COUNT_SHEETS"""
    jt = jc_tips(en)
    cats, lines = lb_tips(en)
    lists = {JC: [jt['set']] + jt['acc'] + jt['map'] + jt['car'] + jt['src'] + jt['post'], LB: cats + lines, DW: dw_tips(en),
             YG: yg_tips(en), QC: qc_tips(en), ZJ: [x['tip'] for x in en.zj], YS: [x['tip'] for x in en.ys],
             JS: [x['tip'] for x in en.js], BL: [x['tip'] for x in en.bl], GF: [x['tip'] for x in en.gf], GZ: [x['tip'] for x in en.gz],
             DK: dk_tips(en), XF: [x['tip'] for x in en.xf], JF: [x['tip'] for x in en.jf]}
    return {sh: (sum(1 for t in lst if is_red(t)), sum(1 for t in lst if t.startswith('注意'))) for sh, lst in lists.items()}
