"""Independent Python model of the 演唱会 books: from a book (fillyc format) work out every rule again (entry rows: 有效、待查、编号、
默认值、余额、问题提示; the ledger: every voucher line; inventory monthly weighted average; commission; depreciation; amortization;
the P&L by month and segment; balances; cash flow; vouchers) without reading any formula. tviewyc compares it with LibreOffice."""
import datetime as dt
import re
from decimal import Decimal, ROUND_HALF_UP
from layoutyc import *
import presetsyc as P
from ebaseyc import WILD_MSG, SPACE_MSG, DATE_BAD

EPOCH = dt.datetime(1899, 12, 30)


# ===================================================================== Excel-like helpers
def xround(v, n=2):
    v = float(v)
    if v == 0:
        return 0.0
    d = Decimal(f'{v:.15g}')
    return float(d.quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def serial(v):
    if isinstance(v, dt.datetime):
        return (v - EPOCH).total_seconds() / 86400
    if isinstance(v, dt.date):
        return (dt.datetime(v.year, v.month, v.day) - EPOCH).days
    return None


def isnum(v):
    return (isinstance(v, (int, float)) and not isinstance(v, bool)) or isinstance(v, (dt.date, dt.datetime))


def N(v):
    if isinstance(v, bool):
        return 0
    if isinstance(v, (int, float)):
        return float(v)
    s = serial(v)
    return s if s is not None else 0.0


def tr(v):
    if v is None:
        return ''
    s = v if isinstance(v, str) else _str(v)
    return re.sub(' +', ' ', s).strip(' ')


def _str(v):
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    if isinstance(v, (dt.date, dt.datetime)):
        return str(int(serial(v)))
    return str(v)


def code_of(v, items):
    t = tr(v)
    if t == '':
        return 0
    return items.index(t) + 1 if t in items else -1


def rate_of(v):
    t = tr(v)
    if t == '':
        return None
    if isnum(v):
        x = N(v)
    else:
        try:
            x = float(t.replace('%', '')) / (100 if '%' in t else 1)
        except ValueError:
            return None
    return x / 100 if x >= 1 else x


def dday(v):
    if not isnum(v):
        return 0
    x = N(v)
    return int(x) if 36526 <= x < 73051 else 0


def ymd(s):
    d = EPOCH + dt.timedelta(days=int(s))
    return d.year, d.month, d.day


def wild(s):
    return isinstance(s, str) and any(ch in s for ch in '*?~')


def spaced(v):
    return isinstance(v, str) and v != tr(v)


def numok(*vals):
    return all(tr(x) == '' or isnum(x) for x in vals)


def eom(y, m):
    """serial of the last day of month m of year y (m may be 13 / 0)"""
    y2, m2 = y + (m // 12 if m > 12 else 0), (m - 1) % 12 + 1
    if m <= 0:
        y2, m2 = y - 1 + (m + 12 - 1) // 12, (m - 1) % 12 + 1
    first_next = dt.datetime(y2 + (m2 == 12), m2 % 12 + 1, 1)
    return (first_next - EPOCH).days - 1


class Master:
    """a master list (accounts, categories, products, units, employees): names and ok per row (1-based)"""
    def __init__(self):
        self.rows = []      # dicts with 'name', 'ok', ...

    def vidx(self, x):
        t = tr(x)
        if t == '':
            return 0
        for i, r in enumerate(self.rows, 1):
            if tr(r.get('name')).lower() == t.lower() and tr(r.get('name')) != '':
                return i if r['ok'] else -1
        return -1

    def __getitem__(self, i):
        return self.rows[i - 1]


def first_above(rows, i):
    t = tr(rows[i].get('name'))
    for j in range(i):
        if tr(rows[j].get('name')).lower() == t.lower():
            return False
    return True


# ===================================================================== the model
class Model:
    def __init__(self, book, view=None):
        self.book = book
        self._settings()
        self._masters()
        self.rows = {}
        self._zj()
        self._xs()
        self._zl()
        self._cg()
        self._tz()
        self._zc()
        self._fy()
        self._wt()
        self._gz()
        self._sg()
        self._last()
        self._inventory()
        self._costs()
        self._commission()
        self._ledger()

    # ---------------------------------------------------------------- settings
    def _settings(self):
        s = self.book.get('set') or {}
        o = s.get('open', dt.datetime(2027, 1, 1))
        self.open = int(N(o)) if isnum(o) else int(serial(dt.datetime(2027, 1, 1)))
        self.oy, self.om, _ = ymd(self.open)
        self.name = tr(s.get('name')) or '演唱会周边'
        alc = code_of(s.get('alloc', '不分摊'), ALLOC_OPTS)
        self.alloc = 1 if alc <= 0 else alc
        r = rate_of(s.get('ratio', 0.5))
        self.ratio = 0.5 if r is None else min(1, r)
        d = s.get('days', 30)
        self.days = max(0, int(N(d))) if isnum(d) else 30
        cm = self.book.get('commission') or P.COMMISSION
        self.cm = {}
        for j, s_ in enumerate(('s', 'r')):
            bases = COMM_BASE_S if s_ == 's' else COMM_BASE_R
            self.cm[s_] = dict(base=max(1, code_of(cm['base'][j], bases)), mode=max(1, code_of(cm['mode'][j], COMM_MODES)),
                               rate=rate_of(cm['rate'][j]) or 0.0, t=[], r=[])
            for i in range(N_TIER):
                t, rt = cm['tiers'][j][i] if i < len(cm['tiers'][j]) else (None, None)
                self.cm[s_]['t'].append(N(t) if isnum(t) else -1)
                self.cm[s_]['r'].append(rate_of(rt) or 0.0)
        cls = self.book.get('classes') or [(n, *v) for n, v in P.CLASS_DEFAULTS]
        self.cls = []
        for name, n_, res, to, seg in cls:
            toc, sgc = code_of(to, DEP_TO), code_of(seg, SEGS)
            self.cls.append(dict(n=max(1, int(N(n_))), res=rate_of(res) or 0.0, to_i=toc if toc > 0 else DEP_TO.index(to) + 1,
                                 seg_i=sgc if sgc > 0 else SEGS.index(seg) + 1))

    def mon(self, d):
        y, m, _ = ymd(d)
        return (y - self.oy) * 12 + m - self.om + 1

    # ---------------------------------------------------------------- master lists
    def _masters(self):
        b = self.book
        A = self.acc = Master()
        for n_, t_, o_, note in (b.get('accounts') or P.ACCOUNTS):
            A.rows.append(dict(name=n_, type=t_, open=o_))
        for i, r in enumerate(A.rows):
            tc = code_of(r['type'], ACC_TYPES)
            r['t'] = tc if tc > 0 else 0
            r['ok'] = (tr(r['name']) != '' and first_above(A.rows, i) and tc > 0 and (tr(r['open']) == '' or isnum(r['open']))
                       and not wild(r['name']))
        L = self.cat = Master()
        cats = b.get('categories')
        for row in (cats if cats is not None else P.CATEGORIES):
            L.rows.append(dict(zip(('name', 'type', 'seg', 'pl', 'cf', 'note'), row)))
        for i, r in enumerate(L.rows):
            ct, plcode, sgc, cfc = (code_of(r['type'], CAT_TYPES), code_of(r['pl'], PL_ITEMS), code_of(r['seg'], SEGS),
                                    code_of(r['cf'], CF_ITEMS))
            r['ct'] = ct
            r['seg_i'] = 3 if sgc <= 0 else sgc
            r['plc'] = plcode if ct in (CT['费用'], CT['收入']) else 0
            r['cfc'] = cfc if cfc > 0 else 0
            plok = (ct == CT['费用'] and plcode in PL_FEE) or (ct == CT['收入'] and plcode in PL_INC) or ct not in (CT['费用'], CT['收入'])
            r['ok'] = (tr(r['name']) != '' and first_above(L.rows, i) and ct > 0 and plok and sgc >= 0 and cfc >= 0
                       and not wild(r['name']))
            r['segtxt'] = tr(r['seg']) or '公共'
        S = self.sp = Master()
        for row in (b.get('products') or []):
            S.rows.append(dict(row))
        for i, r in enumerate(S.rows):
            if 'v0' not in r:
                r['v0'] = xround(N(r['q0']) * N(r['c0'])) if isnum(r.get('q0')) and isnum(r.get('c0')) else None
            r['ok'] = (tr(r.get('name')) != '' and first_above(S.rows, i)
                       and numok(*(r.get(k) for k in ('price', 'rent', 'comp', 'rcost', 'q0', 'c0', 'v0'))) and not wild(r.get('name')))
        U = self.dw = Master()
        units = b.get('units')
        if units is None:
            units = [dict(name=n_, type=t_, note=note) for n_, t_, note in P.UNITS]
        for row in units:
            U.rows.append(dict(row))
        for i, r in enumerate(U.rows):
            ti = code_of(r.get('type'), DW_TYPES)
            r['type_i'] = ti
            r['kh'] = K['ar'] if ti == 1 else K['ap']
            r['ok'] = (tr(r.get('name')) != '' and first_above(U.rows, i) and ti > 0
                       and numok(*(r.get(k) for k in ('days', 'ar0', 'ap0', 'dep0', 'o0', 'ln0'))) and not wild(r.get('name')))
        ri = U.vidx(RETAIL)
        self.retail = ri if ri > 0 else 0
        E = self.yg = Master()
        for row in (b.get('employees') or []):
            E.rows.append(dict(row))
        for i, r in enumerate(E.rows):
            sgc = code_of(r.get('seg'), SEGS)
            r['seg_i'] = 1 if sgc <= 0 else sgc
            to = r.get('to', '' if tr(r.get('name')) == '' else ('管理费用' if r['seg_i'] == 3 else '销售费用'))
            toc = code_of(to, WAGE_TO)
            r['to_i'] = (2 if r['seg_i'] == 3 else 1) if toc <= 0 else toc
            rs, rr = rate_of(r.get('rs')), rate_of(r.get('rr'))
            r['rs_u'] = -1 if rs is None else rs
            r['rr_u'] = -1 if rr is None else rr
            r['ok'] = (tr(r.get('name')) != '' and first_above(E.rows, i) and sgc >= 0 and toc >= 0
                       and numok(*(r.get(k) for k in ('base', 'ssp', 'ssc', 'w0'))) and (tr(r.get('rs')) == '' or rs is not None)
                       and (tr(r.get('rr')) == '' or rr is not None) and not wild(r.get('name')))
        self.qc = []
        items = [x for x, _ in QC_ITEMS]
        for row in (b.get('opening') or []):
            it = code_of(row.get('item'), items)
            self.qc.append(dict(it=max(0, it), amt=N(row.get('amt')), ok=it > 0 and isnum(row.get('amt'))))

    def kh(self, p):
        return self.dw[p]['kh'] if p > 0 else K['ap']

    def acck(self, t):
        return K[ACC_KM[max(1, t)]]

    def plk(self, code):
        return K[PL_ITEM_KM[code]] if code else 0

    # ---------------------------------------------------------------- light sheets
    def _flag(self, sheet, row):
        return 1 if row and any(tr(row.get(k)) != '' or (row.get(k) is not None and isnum(row.get(k))) for k in INPUTS[sheet]) else 0

    def _date(self, row, key, r):
        r['du'] = dday(row.get(key)) if r['flag'] else 0
        r['mi'] = self.mon(r['du']) if r['du'] else 0

    def _date_tips(self, row, r, key='date'):
        return [(tr(row.get(key)) != '' and r['du'] == 0, DATE_BAD), (r['du'] == 0, '没填日期'),
                (r['du'] < self.open, '日期在开账以前（不算）'), (r['mi'] > N_MON, MON_MSG)]

    @staticmethod
    def chain(pairs):
        for cond, msg in pairs:
            if cond:
                return msg
        return ''

    def _rows(self, key):
        rows = self.book.get(key) or []
        return [row or {} for row in rows]

    def _zj(self):
        out = self.rows['zj'] = []
        cnt_mi = {}
        accsum = {}
        for i, row in enumerate(self._rows('zj')):
            r = dict(row=row, flag=self._flag(ZJ, row))
            self._date(row, 'date', r)
            f = r['flag']
            r['acc_i'] = self.acc.vidx(row.get('acct')) if f else 0
            r['acc_t'] = self.acc[r['acc_i']]['t'] if r['acc_i'] > 0 else 0
            r['peer_i'] = self.acc.vidx(row.get('peer')) if f else 0
            r['cat_i'] = self.cat.vidx(row.get('cat')) if f else 0
            ct = r['ct'] = self.cat[r['cat_i']]['ct'] if r['cat_i'] > 0 else 0
            plt = ct in (CT['费用'], CT['收入'])
            segtxt = row.get('seg', (self.cat[r['cat_i']]['segtxt'] if plt else ''))
            sgc = code_of(segtxt, SEGS)
            r['seg_i'] = (3 if sgc == 0 else sgc) if plt else 0
            r['plc'] = self.cat[r['cat_i']]['plc'] if r['cat_i'] > 0 else 0
            r['cfc'] = self.cat[r['cat_i']]['cfc'] if r['cat_i'] > 0 else 0
            r['p'] = self.dw.vidx(row.get('party')) if f else 0
            r['e'] = self.yg.vidx(row.get('emp')) if f else 0
            inc, out_ = row.get('inc'), row.get('out')
            r['net'] = N(inc) - N(out_) if f else 0
            nums = numok(inc, out_)
            amount_ok = nums and N(inc) >= 0 and N(out_) >= 0 and (N(inc) > 0) + (N(out_) > 0) == 1
            r['ok'] = int(r['du'] > 0 and r['du'] >= self.open and r['mi'] <= N_MON and r['acc_i'] > 0 and amount_ok)
            p, e = r['p'], r['e']
            unit_req = ct in UNIT_CT
            r['bad'] = int(r['ok'] and (r['cat_i'] <= 0 or (unit_req and p <= 0) or p < 0 or (ct == CT['发工资'] and e <= 0) or e < 0
                                        or (ct == CT['内部转账'] and (r['peer_i'] <= 0 or r['peer_i'] == r['acc_i']))
                                        or (plt and r['seg_i'] < 0)))
            r['pe'] = r['peer_i'] if r['ok'] and not r['bad'] and ct == CT['内部转账'] else 0
            if r['ok']:
                cnt_mi[r['mi']] = cnt_mi.get(r['mi'], 0) + 1
                r['vno'] = f'记-{cnt_mi[r["mi"]]:03d}'
                accsum[r['acc_i']] = accsum.get(r['acc_i'], 0) + r['net']
            else:
                r['vno'] = ''
            if r['pe']:
                accsum[r['pe']] = accsum.get(r['pe'], 0) - r['net']
            r['bal'] = (N(self.acc[r['acc_i']]['open']) + accsum.get(r['acc_i'], 0)) if r['ok'] else None
            tp = self.dw[p]['type_i'] if p > 0 else 0
            r['tip'] = '' if not f else self.chain(self._date_tips(row, r) + [
                (tr(row.get('acct')) == '', '没填账户'), (r['acc_i'] < 0, '账户不在【基础资料】②（或那一行有问题）'),
                (tr(inc) == '' and tr(out_) == '', '没填收入或支出'),
                (not nums, '收入、支出要填数字'), (N(inc) < 0 or N(out_) < 0, '收入、支出填正数（退款记在另一栏）'),
                (N(inc) > 0 and N(out_) > 0, '收入、支出只填一个'), (not amount_ok, '收入、支出是 0'),
                (tr(row.get('cat')) == '', '没选收支类别（钱算了，分类先算待查）'),
                (r['cat_i'] < 0, '收支类别不在【收支类别】或那一行有问题（钱算了，算待查）'),
                (unit_req and tr(row.get('party')) == '', '这个类别要填往来单位（钱算了，算待查）'),
                (p < 0, '往来单位不在【往来单位】或那一行有问题（算待查）'),
                (ct == CT['发工资'] and tr(row.get('emp')) == '', '发工资要填员工（算待查）'),
                (e < 0, '员工不在【员工】或那一行有问题（算待查）'),
                (ct == CT['内部转账'] and tr(row.get('peer')) == '', '内部转账要填对方账户（算待查）'),
                (ct == CT['内部转账'] and r['peer_i'] < 0, '对方账户不在【基础资料】②（算待查）'),
                (ct == CT['内部转账'] and r['peer_i'] == r['acc_i'], '对方账户跟账户一样（算待查）'),
                (plt and r['seg_i'] < 0, '板块只选 ' + '、'.join(SEGS) + '（算待查）'),
                (ct == CT['收款'] and p > 0 and tp != 1, '注意：收款的往来单位不是客户'),
                (ct == CT['押金'] and p > 0 and tp != 1, '注意：押金的往来单位不是客户'),
                (ct == CT['付款'] and p > 0 and tp == 1, '注意：付款的往来单位是客户'),
                (tr(row.get('peer')) != '' and ct != CT['内部转账'], '注意：只有内部转账才用对方账户（这个不算）'),
                (tr(row.get('emp')) != '' and ct != CT['发工资'], '注意：只有发工资才用员工栏（这个不算）'),
                (r['ok'] and r['acc_t'] != 5 and N(r['bal']) < -0.005, '注意：这个账户记到这一行是负数（漏记了收入？）')])
            out.append(r)

    def _no(self, out, r, prefix):
        if not r['flag'] or not r['du']:
            return ''
        n = sum(1 for z in out if z['flag'] and z['du'] == r['du']) + 1
        y, m, d = ymd(r['du'])
        return f'{prefix}{y % 100:02d}{m:02d}{d:02d}-{n:02d}'

    def _xs(self):
        out = self.rows['xs'] = []
        for row in self._rows('xs'):
            r = dict(row=row, flag=self._flag(XS, row))
            self._date(row, 'date', r)
            f = r['flag']
            r['no'] = row['no'] if 'no' in row else self._no(out, r, 'XS')
            r['p'] = (self.retail if tr(row.get('cust')) == '' else self.dw.vidx(row.get('cust'))) if f else 0
            r['e'] = self.yg.vidx(row.get('emp')) if f else 0
            r['g'] = self.sp.vidx(row.get('prod')) if f else 0
            g = r['g']
            price = row['price'] if 'price' in row else (self.sp[g].get('price') if g > 0 and isnum(self.sp[g].get('price')) else '')
            qty = row.get('qty')
            amt = row['amt'] if 'amt' in row else (xround(N(qty) * N(price)) if isnum(qty) and isnum(price) else '')
            r['price'], r['amt'] = price, amt
            r['amtu'] = N(amt) if isnum(amt) else 0.0
            r['qty'] = N(qty)
            r['ok'] = int(r['du'] >= self.open and r['mi'] <= N_MON and r['p'] > 0 and r['e'] >= 0 and g > 0 and isnum(qty)
                          and N(qty) != 0 and isnum(amt))
            p = r['p']
            r['tip'] = '' if not f else self.chain(self._date_tips(row, r) + [
                (tr(row.get('cust')) != '' and p < 0, '客户不在【往来单位】或那一行有问题'),
                (p <= 0, f'【往来单位】要有「{RETAIL}」（客户空着记给它）'),
                (r['e'] < 0, '业务员不在【员工】或那一行有问题'),
                (tr(row.get('prod')) == '', '没填商品'), (g < 0, '商品不在【商品】或那一行有问题'),
                (not isnum(qty), '数量要填数字'), (N(qty) == 0, '数量是 0'),
                (not isnum(amt), '没有金额（商品没有参考售价的，填单价或金额）'),
                (tr(row.get('emp')) == '', '注意：没填业务员（不算业绩、提成）'),
                (p > 0 and self.dw[p]['type_i'] != 1, '注意：客户不是「客户」类型'),
                (N(qty) * N(amt) < 0, '注意：数量和金额一正一负'),
                (N(amt) == 0, '注意：金额是 0（送的？）')])
            out.append(r)

    def _zl(self):
        out = self.rows['zl'] = []
        for row in self._rows('zl'):
            r = dict(row=row, flag=self._flag(ZL, row))
            self._date(row, 'date', r)
            f = r['flag']
            r['no'] = row['no'] if 'no' in row else self._no(out, r, 'ZL')
            r['rdu'] = dday(row.get('rdate')) if f else 0
            r['mr'] = self.mon(r['rdu']) if r['rdu'] else 0
            r['p'] = (self.retail if tr(row.get('cust')) == '' else self.dw.vidx(row.get('cust'))) if f else 0
            r['e'] = self.yg.vidx(row.get('emp')) if f else 0
            g = r['g'] = self.sp.vidx(row.get('prod')) if f else 0
            qty = row.get('qty')
            price = row['price'] if 'price' in row else (self.sp[g].get('rent') if g > 0 and isnum(self.sp[g].get('rent')) else '')
            amt = row['amt'] if 'amt' in row else (xround(N(qty) * N(price)) if isnum(qty) and isnum(price) else '')
            rdu = r['rdu']
            rqty = row['rqty'] if 'rqty' in row else (qty if rdu > 0 else '')
            lost = row['lost'] if 'lost' in row else (max(0.0, N(qty) - N(rqty)) if rdu > 0 else '')
            compprice = N(self.sp[max(1, g)].get('comp')) if self.sp.rows and g != 0 else 0.0
            if g < 0 or g == 0:
                compprice = N(self.sp[1].get('comp')) if self.sp.rows else 0.0
            comp = row['comp'] if 'comp' in row else ((xround(N(lost) * compprice) if N(lost) > 0 else 0) if rdu > 0 else '')
            dep = row.get('dep')
            r.update(price=price, amt=amt, rqty=rqty, lost=lost, comp=comp)
            r['amtu'] = N(amt) if isnum(amt) else 0.0
            r['qty'] = N(qty)
            r['rq'] = N(rqty) if rdu > 0 else 0.0
            r['lq'] = N(lost) if rdu > 0 else 0.0
            r['compu'] = N(comp) if rdu > 0 else 0.0
            r['depu'] = N(dep) if rdu > 0 else 0.0
            qn = numok(qty, rqty, lost, comp, dep)
            ret_ok = rdu == 0 or (isnum(rqty) and r['rq'] >= 0 and r['rq'] <= N(qty) and r['lq'] >= 0 and r['rq'] + r['lq'] <= N(qty))
            r['ok'] = int(r['du'] >= self.open and r['mi'] <= N_MON and r['p'] > 0 and r['e'] >= 0 and g > 0 and isnum(qty) and N(qty) > 0
                          and isnum(amt) and N(amt) >= 0 and qn
                          and (tr(row.get('rdate')) == '' or (rdu > 0 and rdu >= r['du'] and r['mr'] <= N_MON)) and ret_ok
                          and N(comp) >= 0 and N(dep) >= 0 and (rdu > 0 or (N(comp) == 0 and N(dep) == 0)))
            r['state'] = '' if not r['ok'] else ('已归还（有损坏丢失）' if r['lq'] > 0 else '已归还') if rdu > 0 else '未归还'
            p = r['p']
            r['tip'] = '' if not f else self.chain(self._date_tips(row, r) + [
                (tr(row.get('cust')) != '' and p < 0, '客户不在【往来单位】或那一行有问题'),
                (p <= 0, f'【往来单位】要有「{RETAIL}」（客户空着记给它）'),
                (r['e'] < 0, '业务员不在【员工】或那一行有问题'),
                (tr(row.get('prod')) == '', '没填商品'), (g < 0, '商品不在【商品】或那一行有问题'),
                (not qn, '数量、金额要填数字'), (N(qty) <= 0, '数量要大于 0'),
                (not isnum(amt), '没有租金（商品没有参考租金的，填租金单价或租金）'),
                (N(amt) < 0, '租金是负数'),
                (tr(row.get('rdate')) != '' and rdu == 0, '归还日期不对（要填真的日期）'),
                (rdu > 0 and rdu < r['du'], '归还日期比出租日期早'), (r['mr'] > N_MON, MON_MSG),
                (rdu > 0 and not isnum(rqty), '归还数量要填数字'),
                (rdu > 0 and (r['rq'] < 0 or r['rq'] > N(qty)), '归还数量要在 0 到出租数量之间'),
                (rdu > 0 and r['lq'] < 0, '损坏丢失不能是负数'),
                (rdu > 0 and r['rq'] + r['lq'] > N(qty), '归还加损坏丢失比出租的多'),
                (N(comp) < 0 or N(dep) < 0, '赔偿、押金抵扣填正数'),
                (rdu == 0 and (N(comp) != 0 or N(dep) != 0), '填了赔偿或押金抵扣要填归还日期'),
                (tr(row.get('emp')) == '', '注意：没填业务员（不算业绩、提成）'),
                (p > 0 and self.dw[p]['type_i'] != 1, '注意：客户不是「客户」类型'),
                (rdu > 0 and r['rq'] + r['lq'] < N(qty), '注意：归还加损坏丢失比出租的少'),
                (r['lq'] > 0 and r['compu'] == 0, '注意：有损坏丢失，赔偿是 0')])
            out.append(r)

    def _seq(self, out, r):
        return sum(1 for z in out if z['flag']) + 1 if r['flag'] else ''

    def _cg(self):
        out = self.rows['cg'] = []
        for row in self._rows('cg'):
            r = dict(row=row, flag=self._flag(CG, row))
            self._date(row, 'date', r)
            f = r['flag']
            r['seq'] = self._seq(out, r)
            r['p'] = self.dw.vidx(row.get('sup')) if f else 0
            r['g'] = self.sp.vidx(row.get('prod')) if f else 0
            qty, price = row.get('qty'), row.get('price')
            amt = row['amt'] if 'amt' in row else (xround(N(qty) * N(price)) if isnum(qty) and isnum(price) else '')
            r['amt'] = amt
            r['amtu'] = N(amt) if isnum(amt) else 0.0
            r['qty'] = N(qty)
            r['ok'] = int(r['du'] >= self.open and r['mi'] <= N_MON and r['p'] > 0 and r['g'] > 0 and isnum(qty) and N(qty) != 0
                          and isnum(amt))
            p = r['p']
            r['tip'] = '' if not f else self.chain(self._date_tips(row, r) + [
                (tr(row.get('sup')) == '', '没填供应商'), (p < 0, '供应商不在【往来单位】或那一行有问题'),
                (tr(row.get('prod')) == '', '没填商品'), (r['g'] < 0, '商品不在【商品】或那一行有问题'),
                (not isnum(qty), '数量要填数字'), (N(qty) == 0, '数量是 0'),
                (not isnum(amt), '没有金额（填单价或金额）'),
                (p > 0 and self.dw[p]['type_i'] == 1, '注意：供应商是「客户」类型'),
                (N(qty) * N(amt) < 0, '注意：数量和金额一正一负')])
            out.append(r)

    def _tz(self):
        out = self.rows['tz'] = []
        for row in self._rows('tz'):
            r = dict(row=row, flag=self._flag(TZ, row))
            self._date(row, 'date', r)
            f = r['flag']
            r['seq'] = self._seq(out, r)
            r['g'] = self.sp.vidx(row.get('prod')) if f else 0
            ki = r['kind_i'] = code_of(row.get('kind'), TZ_KINDS)
            segtxt = row['seg'] if 'seg' in row else ('' if not f else ('公共' if ki == 5 else '销售'))
            sgc = code_of(segtxt, SEGS)
            r['seg_i'] = (3 if ki == 5 else 1) if sgc == 0 else sgc
            amt, qty = row.get('amt'), row.get('qty')
            r['amtx'] = 1 if isnum(amt) else 0
            r['amt'] = N(amt)
            r['qty'] = N(qty)
            r['ok'] = int(r['du'] >= self.open and r['mi'] <= N_MON and r['g'] > 0 and ki > 0 and isnum(qty) and N(qty) > 0
                          and (tr(amt) == '' or (isnum(amt) and N(amt) >= 0)) and r['seg_i'] > 0)
            r['sign'] = TZ_SIGN[ki - 1] if r['ok'] else 0
            r['qty_signed'] = r['sign'] * r['qty']
            r['v_signed'] = r['sign'] * r['amt'] if r['amtx'] == 1 else 0.0          # 填了金额的；没填的在 _costs 按平均成本
            r['tip'] = '' if not f else self.chain(self._date_tips(row, r) + [
                (tr(row.get('prod')) == '', '没填商品'), (r['g'] < 0, '商品不在【商品】或那一行有问题'),
                (ki == 0, '没选类型'), (ki < 0, '类型只选 ' + '、'.join(TZ_KINDS)),
                (not isnum(qty), '数量要填数字'), (N(qty) <= 0, '数量填正数（类型决定加还是减）'),
                (tr(amt) != '' and (not isnum(amt) or N(amt) < 0), '金额要填正数（空着＝按平均成本）'),
                (r['seg_i'] < 0, '板块只选 ' + '、'.join(SEGS)),
                (r['amtx'] == 1 and ki != 1, '注意：填了金额就按填的算（不按平均成本）')])
            out.append(r)

    def _zc(self):
        out = self.rows['zc'] = []
        for row in self._rows('zc'):
            r = dict(row=row, flag=self._flag(ZC, row))
            f = r['flag']
            du = r['du'] = dday(row.get('date')) if f else 0
            r['mi'] = self.mon(du) if du else 0
            r['no'] = row['no'] if 'no' in row else (f'ZC-{sum(1 for z in out if z["flag"]) + 1:03d}' if f else '')
            r['op'] = 1 if du > 0 and du < self.open else 0
            r['g'] = self.sp.vidx(row.get('prod')) if f else 0
            ci = r['cls_i'] = code_of(row.get('cls'), ASSET_CLS)
            cdef = self.cls[ci - 1] if ci > 0 else None
            segtxt = row['seg'] if 'seg' in row else (SEGS[cdef['seg_i'] - 1] if ci > 0 else '')
            sgc = code_of(segtxt, SEGS)
            r['seg_i'] = (cdef['seg_i'] if ci > 0 else 3) if sgc == 0 else sgc
            src = row.get('src')
            r['src_i'] = 1 if tr(src) == '' else code_of(src, SRC_OPTS)
            r['p'] = self.dw.vidx(row.get('sup')) if f else 0
            qty = row.get('qty')
            r['qu'] = 1 if tr(qty) == '' else (N(qty) if isnum(qty) else -1)
            n_ = row['n'] if 'n' in row else (cdef['n'] if ci > 0 else '')
            r['nu'] = int(N(n_)) if isnum(n_) and N(n_) >= 1 else -1
            res = row['res'] if 'res' in row else (cdef['res'] if ci > 0 else '')
            rt = rate_of(res)
            r['resu'] = 0.0 if rt is None else rt
            to = row['to'] if 'to' in row else (DEP_TO[cdef['to_i'] - 1] if ci > 0 else '')
            toc = code_of(to, DEP_TO)
            r['to_i'] = (cdef['to_i'] if ci > 0 else 2) if toc == 0 else toc
            cost = row.get('cost')
            base0 = xround(N(cost) * (1 - r['resu']))
            months = max(0, (ymd(self.open)[0] - ymd(du)[0]) * 12 + ymd(self.open)[1] - ymd(du)[1] - 1) if du else 0
            pre = row['pre'] if 'pre' in row else (min(base0, xround(base0 / r['nu']) * months) if r['op'] == 1 and isnum(cost) and r['nu'] > 0
                                                    else '')
            r['preu'] = (N(pre) if isnum(pre) else 0.0) if r['op'] == 1 else 0.0
            dd = dday(row.get('ddate'))
            r['dmi'] = self.mon(dd) if dd > 0 else 0
            dq = row.get('dqty')
            r['dfrac'] = 0 if r['dmi'] == 0 else (1 if tr(dq) == '' else (N(dq) / r['qu'] if isnum(dq) and r['qu'] > 0 else -1))
            src_ok = (r['src_i'] == 1 and isnum(cost) and N(cost) > 0) or (r['src_i'] == 2 and r['op'] == 0 and r['g'] > 0)
            disp_ok = tr(row.get('ddate')) == '' or (dd > 0 and dd >= du and dd >= self.open and r['dmi'] <= N_MON and 0 < r['dfrac'] <= 1)
            r['ok'] = int(tr(row.get('name')) != '' and ci > 0 and r['seg_i'] > 0 and du > 0 and (r['op'] == 1 or r['mi'] <= N_MON)
                          and r['src_i'] > 0 and src_ok and r['g'] >= 0 and r['p'] >= 0 and r['qu'] > 0 and r['nu'] >= 1 and 0 <= r['resu'] < 1
                          and r['to_i'] > 0 and r['preu'] >= 0 and r['preu'] <= base0 + 0.005 and disp_ok)
            r['cost'] = cost
            r['name'] = tr(row.get('name'))
            r['tip'] = '' if not f else self.chain([
                (tr(row.get('name')) == '', '没填名称'), (ci == 0, '没选类别'), (ci < 0, '类别只选 ' + '、'.join(ASSET_CLS)),
                (r['seg_i'] < 0, '板块只选 ' + '、'.join(SEGS)),
                (tr(row.get('date')) != '' and du == 0, DATE_BAD), (du == 0, '没填增加日期'),
                (r['op'] == 0 and r['mi'] > N_MON, MON_MSG),
                (r['src_i'] < 0, '来源只选 ' + '、'.join(SRC_OPTS)),
                (r['src_i'] == 2 and r['op'] == 1, '开账前就有的不能选库存转入（选购入，填原值）'),
                (r['src_i'] == 2 and tr(row.get('prod')) == '', '库存转入要填租赁品种（哪个商品）'),
                (r['g'] < 0, '租赁品种不在【商品】或那一行有问题'),
                (r['src_i'] == 1 and not isnum(cost), '购入要填原值'),
                (r['src_i'] == 1 and N(cost) <= 0, '原值要大于 0'),
                (r['p'] < 0, '供应商不在【往来单位】或那一行有问题'),
                (r['qu'] <= 0, '数量要大于 0（空着＝1）'),
                (r['nu'] < 1, '折旧月数要填 1 以上的数字'),
                (r['resu'] < 0 or r['resu'] >= 1 or (tr(res) != '' and rt is None), '残值率要在 0～100% 之间'),
                (toc < 0, '折旧计入只选 ' + '、'.join(DEP_TO)),
                (r['op'] == 1 and tr(pre) != '' and not isnum(pre), '开账前已提要填数字'),
                (r['op'] == 1 and r['preu'] > base0 + 0.005, '开账前已提比原值（扣残值）多'),
                (tr(row.get('ddate')) != '' and dd == 0, '处置日期不对'),
                (dd > 0 and dd < du, '处置日期比增加日期早'), (dd > 0 and dd < self.open, '处置日期在开账以前（开账前处置的不用登记）'),
                (r['dmi'] > N_MON, MON_MSG),
                (r['dmi'] > 0 and (r['dfrac'] <= 0 or r['dfrac'] > 1), '处置数量要在 0 到数量之间（空＝全部）'),
                (tr(dq) != '' and r['dmi'] == 0, '注意：填了处置数量没填处置日期（不算处置）'),
                (r['op'] == 0 and tr(pre) != '' and isnum(pre), '注意：开账以后买的不用填开账前已提（不算）'),
                (r['src_i'] == 2 and tr(cost) != '', '注意：库存转入按库存成本算，填的原值不算'),
                (ci == 1 and tr(row.get('prod')) == '', '注意：租赁用品没填租赁品种（租赁汇总看不到它的数量）')])
            out.append(r)

    def _fy(self):
        out = self.rows['fy'] = []
        for row in self._rows('fy'):
            r = dict(row=row, flag=self._flag(FY, row))
            self._date(row, 'date', r)
            f = r['flag']
            r['seq'] = self._seq(out, r)
            r['p'] = self.dw.vidx(row.get('party')) if f else 0
            cat = r['cat_i'] = self.cat.vidx(row.get('cat')) if f else 0
            r['plc'] = self.cat[cat]['plc'] if cat > 0 else 0
            segtxt = row['seg'] if 'seg' in row else (self.cat[cat]['segtxt'] if cat > 0 else '')
            sgc = code_of(segtxt, SEGS)
            r['seg_i'] = 3 if sgc == 0 else sgc
            n_ = row.get('n')
            r['nu'] = 1 if tr(n_) == '' else (int(N(n_)) if isnum(n_) and N(n_) >= 1 else -1)
            amt = row.get('amt')
            r['amt'] = N(amt)
            is_fee = cat > 0 and self.cat[cat]['ct'] == CT['费用']
            r['ok'] = int(r['du'] >= self.open and r['mi'] <= N_MON and r['p'] > 0 and is_fee and isnum(amt) and N(amt) != 0
                          and r['nu'] >= 1 and r['seg_i'] > 0)
            r['tip'] = '' if not f else self.chain(self._date_tips(row, r) + [
                (tr(row.get('party')) == '', '没填往来单位（欠谁的）'), (r['p'] < 0, '往来单位不在【往来单位】或那一行有问题'),
                (tr(row.get('cat')) == '', '没选收支类别'), (cat < 0, '收支类别不在【收支类别】或那一行有问题'),
                (not is_fee, '收支类别要选费用类的'),
                (not isnum(amt), '金额要填数字'), (N(amt) == 0, '金额是 0'),
                (r['nu'] < 1, '摊销月数要填 1 以上的整数'), (r['seg_i'] < 0, '板块只选 ' + '、'.join(SEGS)),
                (r['mi'] + r['nu'] - 1 > N_MON, '注意：摊销超过这套账的月份（后面的不算）'),
                (N(amt) < 0, '注意：金额是负数（冲减费用）')])
            out.append(r)

    def _wt(self):
        out = self.rows['wt'] = []
        for row in self._rows('wt'):
            r = dict(row=row, flag=self._flag(WT, row))
            self._date(row, 'date', r)
            f = r['flag']
            r['seq'] = self._seq(out, r)
            r['p'] = self.dw.vidx(row.get('party')) if f else 0
            ki = r['kind_i'] = code_of(row.get('kind'), WT_KINDS)
            segtxt = row['seg'] if 'seg' in row else (WT_SEG[ki - 1] if ki > 0 else '')
            sgc = code_of(segtxt, SEGS)
            dflt = (SEGS.index(WT_SEG[ki - 1]) + 1 if WT_SEG[ki - 1] else 0) if ki > 0 else 0
            r['seg_i'] = 0 if ki <= 1 else (dflt if sgc == 0 else sgc)
            amt = row.get('amt')
            r['amt'] = N(amt)
            r['ok'] = int(r['du'] >= self.open and r['mi'] <= N_MON and ki > 0 and r['p'] > 0 and isnum(amt) and N(amt) > 0
                          and (ki == 1 or r['seg_i'] > 0))
            r['tip'] = '' if not f else self.chain(self._date_tips(row, r) + [
                (ki == 0, '没选类型'), (ki < 0, '类型只选 ' + '、'.join(WT_KINDS)),
                (tr(row.get('party')) == '', '没填往来单位'), (r['p'] < 0, '往来单位不在【往来单位】或那一行有问题'),
                (not isnum(amt), '金额要填数字'), (N(amt) <= 0, '金额填正数'),
                (ki > 1 and r['seg_i'] < 0, '板块只选 ' + '、'.join(SEGS))])
            out.append(r)

    def _gz(self):
        out = self.rows['gz'] = []
        seen = {}
        for row in self._rows('gz'):
            r = dict(row=row, flag=self._flag(GZ, row))
            f = r['flag']
            r['seq'] = self._seq(out, r)
            r['du'] = dday(row.get('month')) if f else 0
            r['mi'] = self.mon(r['du']) if r['du'] else 0
            e = r['e'] = self.yg.vidx(row.get('emp')) if f else 0
            for k in ('base', 'ssp', 'ssc'):
                r[k] = row[k] if k in row else (N(self.yg[e].get(k)) if e > 0 else '')
            vals = {k: (row.get(k) if k not in ('base', 'ssp', 'ssc') else r[k]) for k in ('base', 'allow', 'bonus', 'cadj', 'ded', 'ssp',
                                                                                           'tax', 'ssc')}
            r['gross'] = (N(vals['base']) + N(vals['allow']) + N(vals['bonus']) + N(vals['cadj']) - N(vals['ded'])) if f else 0.0
            r['net'] = (r['gross'] - N(vals['ssp']) - N(vals['tax'])) if f else 0.0
            for k in ('allow', 'bonus', 'cadj', 'ded', 'tax'):
                r[k] = N(vals[k])
            r['ssp'], r['ssc'], r['base'] = N(vals['ssp']), N(vals['ssc']), N(vals['base'])
            r['seg_i'] = self.yg[e]['seg_i'] if e > 0 else 0
            r['to_i'] = self.yg[e]['to_i'] if e > 0 else 0
            kx = r['kx'] = e * 1000 + r['mi'] if e > 0 and r['mi'] > 0 else 0
            nums = numok(*vals.values())
            dup = kx > 0 and seen.get(kx, 0) >= 1
            if kx > 0:
                seen[kx] = seen.get(kx, 0) + 1
            r['ok'] = int(r['du'] > 0 and 1 <= r['mi'] <= N_MON and e > 0 and nums and not dup)
            r['tip'] = '' if not f else self.chain([
                (tr(row.get('month')) != '' and r['du'] == 0, DATE_BAD), (r['du'] == 0, '没填工资月份'),
                (r['mi'] < 1, '工资月份在开账以前（不算）'), (r['mi'] > N_MON, MON_MSG),
                (tr(row.get('emp')) == '', '没填员工'), (e < 0, '员工不在【员工】或那一行有问题'),
                (not nums, '工资、社保、个税要填数字'),
                (dup, '这个人这个月上面已经有一行了（只认上面那一行）'),
                (r['net'] < 0, '注意：实发是负数')])
            out.append(r)

    def _sg(self):
        out = self.rows['sg'] = []
        rows = self._rows('sg')
        for row in rows:
            r = dict(row=row, flag=self._flag(SG, row))
            self._date(row, 'date', r)
            f = r['flag']
            km = tr(row.get('km'))
            names = [t for t, _k, _a in SG_KM]
            ko = r['ko'] = 0 if km == '' else (names.index(km) + 1 if km in names else -1)
            ax = {'h': 1, 'unit': 1, 'unit0': 2, '': 0, 'seg': 3}[SG_KM[max(1, ko) - 1][2]]
            r['p'] = self.dw.vidx(row.get('party')) if f else 0
            sgc = code_of(row.get('seg'), SEGS)
            r['seg_i'] = (3 if sgc == 0 else sgc) if ko > 0 and ax == 3 else 0
            dr, cr = row.get('dr'), row.get('cr')
            r['amt'] = (N(dr) - N(cr)) if f else 0.0
            nums = numok(dr, cr)
            one = (N(dr) != 0) + (N(cr) != 0) == 1
            unit_ok = ax in (0, 3) or (ax == 1 and r['p'] > 0) or (ax == 2 and r['p'] >= 0)
            vno = row.get('vno')
            vok = isnum(vno) and 1 <= N(vno) <= 999 and int(N(vno)) == N(vno)
            r['rok'] = int(r['du'] >= self.open and r['mi'] <= N_MON and vok and ko > 0 and unit_ok and r['seg_i'] >= 0 and nums and one)
            r['gk'] = r['mi'] * 1000 + int(N(vno)) if r['du'] > 0 and isnum(vno) and N(vno) >= 1 else 0
            r['ax'] = ax
            r['memo'] = tr(row.get('memo'))
            out.append(r)
        for r in out:
            grp = [z for z in out if z['gk'] == r['gk']] if r['gk'] else []
            r['gsum'] = xround(sum(z['amt'] for z in grp)) if r['gk'] else 0
            r['gbad'] = sum(1 for z in grp if z['rok'] == 0) if r['gk'] else 0
            r['ok'] = int(r['rok'] == 1 and abs(r['gsum']) < 0.005 and r['gbad'] == 0)
        cnt = {}
        for r in out:
            if r['ok']:
                cnt[r['gk']] = cnt.get(r['gk'], 0) + 1
                r['ln'] = cnt[r['gk']]
            else:
                r['ln'] = 0
            row, f = r['row'], r['flag']
            dr, cr, vno = row.get('dr'), row.get('cr'), row.get('vno')
            nums = numok(dr, cr)
            one = (N(dr) != 0) + (N(cr) != 0) == 1
            r['tip'] = '' if not f else self.chain(self._date_tips(row, r) + [
                (not isnum(vno), '凭证号要填数字（这个月第几号）'),
                (N(vno) < 1 or N(vno) > 999 or int(N(vno)) != N(vno), '凭证号填 1～999 的整数'),
                (tr(row.get('km')) == '', '没选科目'), (r['ko'] < 0, '科目从下拉选'),
                (r['ax'] == 1 and tr(row.get('party')) == '', '这个科目要填往来单位'), (r['p'] < 0, '往来单位不在【往来单位】或那一行有问题'),
                (r['seg_i'] < 0, '板块只选 ' + '、'.join(SEGS)),
                (not nums, '借方、贷方要填数字'), (not one, '借方、贷方只填一个（不是 0）'),
                (abs(r['gsum']) >= 0.005, '这张凭证（同月同号的几行）借贷不平，整张不算'),
                (r['gbad'] > 0, '这张凭证别的行有红字，整张不算'),
                (tr(row.get('memo')) == '', '注意：没填摘要'),
                (r['ax'] == 0 and tr(row.get('party')) != '', '注意：这个科目不用往来单位（不算）'),
                (r['ax'] != 3 and tr(row.get('seg')) != '', '注意：只有损益科目才用板块（不算）')])

    # ---------------------------------------------------------------- 最后记录日、最后月序
    def _last(self):
        ds = [self.open]
        for k, keys in (('zj', ['du']), ('xs', ['du']), ('zl', ['du', 'rdu']), ('cg', ['du']), ('tz', ['du']), ('zc', ['du']),
                        ('fy', ['du']), ('wt', ['du']), ('gz', ['du']), ('sg', ['du'])):
            for r in self.rows[k]:
                if r['ok']:
                    ds += [r[x] for x in keys]
        for r in self.rows['zc']:
            if r['ok'] and r['dmi'] > 0:
                ds.append(dday(r['row'].get('ddate')))
        self.last_day = max(ds)
        self.last = min(N_MON, max(1, self.mon(self.last_day)))

    # ---------------------------------------------------------------- 存货（每个商品每月一次加权平均）
    def _inventory(self):
        self.inv = {}
        xs, cg, tz, zc = self.rows['xs'], self.rows['cg'], self.rows['tz'], self.rows['zc']
        for g, sp in enumerate(self.sp.rows, 1):
            ok = sp['ok']
            q0, v0 = N(sp.get('q0')), N(sp.get('v0'))
            rc = N(sp.get('rcost')) if N(sp.get('rcost')) > 0 else (v0 / q0 if q0 > 0 and v0 > 0 else 0)
            prev = None
            for m in range(1, N_MON + 1):
                act = ok and m <= self.last
                s = lambda rows, key, pred=None: sum(r[key] for r in rows if r['ok'] and r['g'] == g and r['mi'] == m
                                                     and (pred is None or pred(r))) if act else 0.0
                pq, pv, sq = s(cg, 'qty'), s(cg, 'amtu'), s(xs, 'qty')
                qU = s(tz, 'qty_signed', lambda r: r['amtx'] == 0) if act else 0.0
                qT = s(tz, 'qty_signed', lambda r: r['amtx'] == 1) if act else 0.0
                vT = s(tz, 'v_signed', lambda r: r['amtx'] == 1) if act else 0.0
                zq = sum(r['qu'] for r in zc if r['ok'] and r['src_i'] == 2 and r['g'] == g and r['mi'] == m) if act else 0.0
                oq = (q0 if ok else 0) if m == 1 else prev['cq']
                ov = (v0 if ok else 0) if m == 1 else prev['cv']
                pu = rc if m == 1 else (prev['u'] if prev['u'] > 0 else rc)
                u = (ov + pv) / (oq + pq) if round(oq + pq, 6) > 0 else pu
                sva, tva, zv = xround(sq * u), xround(qU * u), xround(zq * u)
                cq = oq + pq - sq + qU + qT - zq
                cv = ov + pv - sva + tva + vT - zv
                cur = dict(pq=pq, pv=pv, sq=sq, qU=qU, qT=qT, vT=vT, zq=zq, oq=oq, ov=ov, u=u, sva=sva, tva=tva, zv=zv, cq=cq, cv=cv)
                self.inv[(g, m)] = cur
                prev = cur

    def u(self, g, m):
        return self.inv[(g, m)]['u'] if (g, m) in self.inv else 0.0

    def _costs(self):
        """the row costs that need the unit costs (xs cost, tz v, zc costu) and the 存货尾差"""
        for r in self.rows['xs']:
            r['u'] = self.u(r['g'], r['mi']) if r['ok'] else 0.0
            r['cost'] = xround(r['qty'] * r['u']) if r['ok'] else 0.0
            r['gp'] = r['amtu'] - r['cost']
            r['cb'] = r['gp'] if self.cm['s']['base'] == 2 else r['amtu']
        for r in self.rows['tz']:
            r['u'] = self.u(r['g'], r['mi']) if r['ok'] else 0.0
            r['v'] = 0.0 if not r['ok'] else (r['amt'] if r['amtx'] == 1 else xround(r['qty'] * r['u']))
            r['v_signed'] = r['sign'] * r['v']
            r['vU'] = r['v_signed'] if r['amtx'] == 0 else 0.0
        for r in self.rows['zc']:
            ok = r['ok']
            r['u'] = self.u(r['g'], r['mi']) if ok and r['src_i'] == 2 else 0.0
            r['costu'] = 0.0 if not ok else (xround(r['qu'] * r['u']) if r['src_i'] == 2 else N(r['cost']))
            r['base'] = xround(r['costu'] * (1 - r['resu']))
            r['mdep'] = 0.0 if r['nu'] < 1 else xround(r['base'] / r['nu'])
            r['s'] = 1 if r['op'] == 1 else r['mi'] + 1
            r['rem'] = max(0.0, r['base'] - r['preu'])
            r['dmo'] = r['dmi'] if ok else 0
            d, f = r['dmo'], r['dfrac']
            r['cd'] = self.C(r, d) if d else 0.0
            r['da'] = (r['preu'] + r['cd'] - xround((1 - f) * (r['preu'] + r['cd']))) if d else 0.0
            r['dg'] = xround(f * r['costu']) if d else 0.0
            r['loss'] = r['dg'] - r['da']
        for (g, m), v in self.inv.items():
            rc = sum(r['cost'] for r in self.rows['xs'] if r['ok'] and r['g'] == g and r['mi'] == m)
            rv = sum(r['vU'] for r in self.rows['tz'] if r['ok'] and r['g'] == g and r['mi'] == m)
            rz = sum(r['costu'] for r in self.rows['zc'] if r['ok'] and r['src_i'] == 2 and r['g'] == g and r['mi'] == m)
            act = self.sp[g]['ok'] and m <= self.last
            if not act:
                rc = rv = rz = 0.0
            v['rc'], v['rv'], v['rz'] = rc, rv, rz
            v['td'] = xround((rc - v['sva']) + (v['tva'] - rv) + (rz - v['zv']))

    # ---------------------------------------------------------------- 提成
    def comm(self, B, s_, ov):
        c = self.cm[s_]
        if ov >= 0:
            return xround(B * ov)
        if c['mode'] == 1:
            return xround(B * c['rate'])
        t, r = c['t'], c['r']
        if B <= 0:
            return xround(B * r[0])
        if c['mode'] == 2:
            full = 0.0
            for i in range(N_TIER):
                if t[i] >= 0 and B >= t[i]:
                    full = r[i]
            return xround(B * full)
        tot = 0.0
        for i in range(N_TIER):
            if t[i] < 0:
                continue
            nxt = (B if t[i + 1] < 0 else t[i + 1]) if i < N_TIER - 1 else B
            tot += r[i] * max(0.0, min(B, nxt) - t[i])
        return xround(tot)

    def _commission(self):
        self.ygd = {}
        xs, zl = self.rows['xs'], self.rows['zl']
        for e, emp in enumerate(self.yg.rows, 1):
            for m in range(1, N_MON + 1):
                act = emp['ok'] and m <= self.last
                if not act:
                    self.ygd[(e, m)] = dict(sp=0.0, sb=0.0, rp=0.0, cs=0.0, cr=0.0, ct=0.0)
                    continue
                sp = sum(r['amtu'] for r in xs if r['ok'] and r['e'] == e and e > 0 and r['mi'] == m)
                sb = sum(r['cb'] for r in xs if r['ok'] and r['e'] == e and r['mi'] == m)
                rp = sum(r['amtu'] for r in zl if r['ok'] and r['e'] == e and r['mi'] == m)
                cs, cr = self.comm(sb, 's', emp['rs_u']), self.comm(rp, 'r', emp['rr_u'])
                self.ygd[(e, m)] = dict(sp=sp, sb=sb, rp=rp, cs=cs, cr=cr, ct=cs + cr)

    # ---------------------------------------------------------------- 分录
    def _ledger(self):
        """every voucher line: (source, row index, slot, 科目键, 金额, month); system lines per month"""
        L = self.lines = []
        E4_ = E4

        def add(src, i, X, key, amt, m):
            L.append((src, i, X, key, amt, m))
        for i, r in enumerate(self.rows['zj']):
            if not r['ok'] or i >= CAP[ZJ]:
                continue
            a = r['net']
            add('zj', i, 'A', self.acck(r['acc_t']) * E4_ + r['acc_i'], a, r['mi'])
            ct, p, e = r['ct'], r['p'], r['e']
            if r['bad']:
                kb = K['susp'] * E4_
            else:
                kb = {1: self.kh(p) * E4_ + p, 2: self.kh(p) * E4_ + p, 3: K['dep'] * E4_ + p, 4: self.plk(r['plc']) * E4_ + r['seg_i'],
                      5: self.plk(r['plc']) * E4_ + r['seg_i'], 6: K['pay'] * E4_ + e, 7: K['wh'] * E4_, 8: K['oth'] * E4_ + p,
                      9: K['loan'] * E4_ + p, 10: K['cap'] * E4_, 11: K['div'] * E4_, 12: self.kh(p) * E4_ + max(0, p),
                      13: self.acck(self.acc[max(1, r['peer_i'])]['t']) * E4_ + r['peer_i']}[ct]
            add('zj', i, 'B', kb, -a, r['mi'])
        for i, r in enumerate(self.rows['xs']):
            if not r['ok'] or i >= CAP[XS]:
                continue
            add('xs', i, 'A', self.kh(r['p']) * E4_ + r['p'], r['amtu'], r['mi'])
            add('xs', i, 'B', K['rev'] * E4_ + 1, -r['amtu'], r['mi'])
            add('xs', i, 'C', K['cogs'] * E4_ + 1, r['cost'], r['mi'])
            add('xs', i, 'D', K['inv'] * E4_ + r['g'], -r['cost'], r['mi'])
        for i, r in enumerate(self.rows['zl']):
            if not r['ok'] or i >= CAP[ZL]:
                continue
            ar = self.kh(r['p']) * E4_ + r['p']
            add('zl', i, 'A', ar, r['amtu'], r['mi'])
            add('zl', i, 'B', K['rev'] * E4_ + 2, -r['amtu'], r['mi'])
            add('zl', i, 'C', ar, r['compu'], r['mr'])
            add('zl', i, 'D', K['orev'] * E4_ + 2, -r['compu'], r['mr'])
            add('zl', i, 'E', K['dep'] * E4_ + r['p'], r['depu'], r['mr'])
            add('zl', i, 'F', ar, -r['depu'], r['mr'])
        for i, r in enumerate(self.rows['cg']):
            if not r['ok'] or i >= CAP[CG]:
                continue
            add('cg', i, 'A', K['inv'] * E4_ + r['g'], r['amtu'], r['mi'])
            add('cg', i, 'B', self.kh(r['p']) * E4_ + r['p'], -r['amtu'], r['mi'])
        for i, r in enumerate(self.rows['tz']):
            if not r['ok'] or i >= CAP[TZ]:
                continue
            add('tz', i, 'A', K['inv'] * E4_ + r['g'], r['v_signed'], r['mi'])
            add('tz', i, 'B', K[TZ_KM[r['kind_i'] - 1]] * E4_ + r['seg_i'], -r['v_signed'], r['mi'])
        for i, r in enumerate(self.rows['zc']):
            if not r['ok'] or i >= CAP[ZC]:
                continue
            if r['op'] == 0:
                add('zc', i, 'A', K['fa'] * E4_ + r['cls_i'], r['costu'], r['mi'])
                kb = K['inv'] * E4_ + r['g'] if r['src_i'] == 2 else self.kh(r['p']) * E4_ + max(0, r['p'])
                add('zc', i, 'B', kb, -r['costu'], r['mi'])
            if r['dmo']:
                add('zc', i, 'C', K['acd'] * E4_ + r['cls_i'], r['da'], r['dmo'])
                add('zc', i, 'D', K['nexp'] * E4_ + r['seg_i'], r['loss'], r['dmo'])
                add('zc', i, 'E', K['fa'] * E4_ + r['cls_i'], -r['dg'], r['dmo'])
        for i, r in enumerate(self.rows['fy']):
            if not r['ok'] or i >= CAP[FY]:
                continue
            pk = self.plk(r['plc']) * E4_ + r['seg_i']
            add('fy', i, 'A', pk if r['nu'] == 1 else K['ppd'] * E4_, r['amt'], r['mi'])
            add('fy', i, 'B', self.kh(r['p']) * E4_ + r['p'], -r['amt'], r['mi'])
        for i, r in enumerate(self.rows['wt']):
            if not r['ok'] or i >= CAP[WT]:
                continue
            p, sg = r['p'], r['seg_i']
            h = self.kh(p) * E4_ + p
            ka = [K['dep'] * E4_ + p, K['rev'] * E4_ + sg, K['adm'] * E4_ + sg, h, h, K['dep'] * E4_ + p][r['kind_i'] - 1]
            kb = [h, h, h, K['cogs'] * E4_ + sg, K['nrev'] * E4_ + sg, K['orev'] * E4_ + sg][r['kind_i'] - 1]
            add('wt', i, 'A', ka, r['amt'], r['mi'])
            add('wt', i, 'B', kb, -r['amt'], r['mi'])
        for i, r in enumerate(self.rows['gz']):
            if not r['ok'] or i >= CAP[GZ]:
                continue
            add('gz', i, 'A', K[WAGE_KM[r['to_i'] - 1]] * E4_ + r['seg_i'], r['gross'] + r['ssc'], r['mi'])
            add('gz', i, 'B', K['pay'] * E4_ + r['e'], -(r['gross'] - r['ssp'] - r['tax']), r['mi'])
            add('gz', i, 'C', K['wh'] * E4_, -(r['ssp'] + r['tax'] + r['ssc']), r['mi'])
        for i, r in enumerate(self.rows['sg']):
            if not r['ok'] or i >= CAP[SG]:
                continue
            _t, key, aux = SG_KM[r['ko'] - 1]
            p = r['p']
            if key == 'h':
                k = self.kh(p) * E4_ + p
            elif aux in ('unit', 'unit0'):
                k = K[key] * E4_ + max(0, p)
            elif aux == 'seg':
                k = K[key] * E4_ + r['seg_i']
            else:
                k = K[key] * E4_
            add('sg', i, 'A', k, r['amt'], r['mi'])
        # 系统（月底）：提成、折旧、摊销、存货尾差（损益以外的另一边）
        S = self.sys = []
        for m in range(1, N_MON + 1):
            for e in range(1, len(self.yg.rows) + 1):
                d = self.ygd[(e, m)]
                if d['cs']:
                    S.append(('comm', K['sell'] * E4_ + 1, d['cs'], m))
                if d['cr']:
                    S.append(('comm', K['sell'] * E4_ + 2, d['cr'], m))
                if d['ct']:
                    S.append(('comm', K['pay'] * E4_ + e, -d['ct'], m))
            for i, r in enumerate(self.rows['zc']):
                if not r['ok'] or i >= CAP[ZC]:
                    continue
                dpm = self.depcum(r, m) - (self.depcum(r, m - 1) if m > 1 else 0)
                if dpm:
                    S.append(('dep', K[DEP_KM[r['to_i'] - 1]] * E4_ + r['seg_i'], dpm, m))
                    S.append(('dep', K['acd'] * E4_ + r['cls_i'], -dpm, m))
            for i, r in enumerate(self.rows['fy']):
                if not r['ok'] or i >= CAP[FY] or r['nu'] == 1:
                    continue
                a = self.am(r, m) - (self.am(r, m - 1) if m > 1 else 0)
                if a:
                    S.append(('amo', self.plk(r['plc']) * E4_ + r['seg_i'], a, m))
                    S.append(('amo', K['ppd'] * E4_, -a, m))
            td = sum(self.inv[(g, m)]['td'] for g in range(1, len(self.sp.rows) + 1))
            if td:
                S.append(('td', K['inv'] * E4_, td, m))
                S.append(('td', K['cogs'] * E4_ + 1, -td, m))

    # depreciation / amortization (same rules as the mirror formulas)
    def C(self, r, t):
        if not r['ok']:
            return 0.0
        t = min(t, self.last)
        if t < r['s']:
            return 0.0
        return min(r['rem'], r['mdep'] * (t - r['s'] + 1))

    def acc_(self, r, t):
        if not r['ok']:
            return 0.0
        if r['dmo'] > 0 and t >= r['dmo']:
            return xround((1 - r['dfrac']) * (r['preu'] + self.C(r, t)))
        if r['op'] == 1 or t >= r['mi']:
            return r['preu'] + self.C(r, t)
        return 0.0

    def gross_(self, r, t):
        if not r['ok']:
            return 0.0
        g = r['costu'] if (r['op'] == 1 or t >= r['mi']) else 0.0
        return g - (r['dg'] if r['dmo'] > 0 and t >= r['dmo'] else 0.0)

    def depcum(self, r, t):
        if t < 1:
            t = 0
        a = self.acc_(r, t)
        pre = r['preu'] if r['ok'] and (r['op'] == 1 or t >= r['mi']) else 0.0
        return a - pre + (r['da'] if r['dmo'] > 0 and r['dmo'] <= t else 0.0)

    def am(self, r, t):
        if not r['ok'] or r['nu'] == 1:
            return 0.0
        t = min(t, self.last)
        mi, nu, a = r['mi'], r['nu'], r['amt']
        if t < mi:
            return 0.0
        if t >= mi + nu - 1:
            return a
        return xround(a / nu) * (t - mi + 1)
