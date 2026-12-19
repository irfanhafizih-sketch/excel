"""Independent Python model of the 酒店公寓 books, part 1: from a book (filljd format) work out every rule of the entry book again
(settings, the master lists, every light-sheet row: 有效、待查、默认值、编号、余额、问题提示) and the view-independent part of the ledger
(every voucher line of the rows, the money each order / contract got: 先算指定了单号的，剩下的按离店（合同按登记）的先后分) without reading
any formula. tviewjd works out the reports for a 首页 year / month and compares everything with what LibreOffice computed."""
import datetime as dt
import re
from decimal import Decimal, ROUND_HALF_UP
from layoutjd import *
import presetsjd as P
from ebasejd import WILD_MSG, SPACE_MSG, DATE_BAD

EPOCH = dt.datetime(1899, 12, 30)
RED = 'red'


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
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = serial(v)
    return s if s is not None else 0.0


def _str(v):
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    if isinstance(v, (dt.date, dt.datetime)):
        s = serial(v)
        return str(int(s)) if s == int(s) else str(s)
    return str(v)


def tr(v):
    if v is None:
        return ''
    s = v if isinstance(v, str) else _str(v)
    return re.sub(' +', ' ', s).strip(' ')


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


def date_serial(y, m, d):
    """DATE(y, m, d) like Excel (m may overflow, d may be 0)"""
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    return (dt.datetime(y, m, 1) - EPOCH).days + d - 1


def eomonth(s, k):
    y, m, _d = ymd(s)
    return date_serial(y, m + k + 1, 0)


def edate(s, k):
    y, m, d = ymd(s)
    last = date_serial(y, m + k + 1, 0)
    first = date_serial(y, m + k, 1)
    return min(first + d - 1, last)


def dim(s):
    y, m, _d = ymd(s)
    return date_serial(y, m + 1, 0) - date_serial(y, m, 1) + 1


def wild(s):
    return isinstance(s, str) and any(ch in s for ch in '*?~')


def spaced(v):
    return isinstance(v, str) and v != tr(v)


def numok(*vals):
    return all(tr(x) == '' or isnum(x) for x in vals)


def yymmdd(s):
    y, m, d = ymd(s)
    return f'{y % 100:02d}{m:02d}{d:02d}'


def text_eq(a, b):
    """Excel's = on two texts (case-insensitive)"""
    return a.lower() == b.lower()


def match_text(values, t):
    """MATCH(t, range, 0) on raw cells: first text cell equal to t (case-insensitive); 0 when none"""
    for i, v in enumerate(values, 1):
        if isinstance(v, str) and text_eq(v, t):
            return i
    return 0


def countif_eq(values, t):
    """COUNTIF(range, t) with t a text (wildcards switched off): text cells equal, or numbers equal to a number-like t"""
    n = 0
    tn = None
    try:
        tn = float(t)
    except ValueError:
        pass
    for v in values:
        if isinstance(v, str):
            if text_eq(v, t):
                n += 1
        elif isnum(v) and tn is not None and abs(N(v) - tn) < 1e-9:
            n += 1
    return n


def chain(pairs):
    for cond, msg in pairs:
        if cond:
            return msg
    return ''


def is_red(msg):
    return bool(msg) and not msg.startswith('注意') and not msg.startswith('（')


def mon_of(d, open_):
    y, m, _ = ymd(d)
    oy, om, _ = ymd(open_)
    return (y - oy) * 12 + m - om + 1


# ===================================================================== the model
class Model:
    def __init__(self, book):
        self.book = book
        self._settings()
        self._masters()
        self.zs = self._zs()
        self.gy = self._gy()
        self.zj = self._zj()
        self.zc = self._zc()
        self.fy = self._fy()
        self.wt = self._wt()
        self.gz = self._gz()
        self.sg = self._sg()
        self._last()
        self._gy_state()
        self._ledger()
        self._alloc()

    # ---------------------------------------------------------------- 基础资料 ① 设置
    def _settings(self):
        raw = dict(name=None, open=dt.date(2027, 1, 1), alloc=SET_DEFAULTS['alloc'], ratio=SET_DEFAULTS['ratio'], days=SET_DEFAULTS['days'],
                   asof=None)
        raw.update(self.book.get('set') or {})
        self.raw_set = raw
        self.open = int(N(raw['open'])) if isnum(raw['open']) else date_serial(2027, 1, 1)
        self.oy, self.om, _ = ymd(self.open)
        alc = code_of(raw['alloc'], ALLOC_OPTS)
        self.alc_raw = alc
        self.alloc = 1 if alc <= 0 else alc
        r = rate_of(raw['ratio'])
        self.ratio = 0.5 if r is None else min(1, r)
        self.days = max(0, int(N(raw['days']))) if isnum(raw['days']) else 30
        nm_ = tr(raw['name'])
        self.name = nm_ if nm_ else '酒店公寓'

    def mon(self, d):
        return mon_of(d, self.open)

    # ---------------------------------------------------------------- 主档
    def _masters(self):
        b = self.book
        # ② 资金账户
        accs = b['accounts'] if 'accounts' in b else P.ACCOUNTS
        self.acc = []
        names = [a[0] for a in accs] + [None] * (N_ACC - len(accs))
        for i in range(N_ACC):
            n_, t_, o_, note_ = accs[i] if i < len(accs) else (None, None, None, None)
            first = self._first(names, i)
            tc = code_of(t_, ACC_TYPES)
            ok = tr(n_) != '' and first and tc > 0 and (tr(o_) == '' or isnum(o_)) and not wild(n_)
            tip = chain([(tr(n_) == '' and (tr(t_) != '' or tr(o_) != ''), '没填账户名称'), (tr(n_) == '', ''),
                         (wild(n_), WILD_MSG), (spaced(n_), SPACE_MSG), (not first, '账户名称重复（只认上面那个）'),
                         (tc == 0, '类型没选'), (tc < 0, '类型只选 ' + '、'.join(ACC_TYPES)),
                         (not (tr(o_) == '' or isnum(o_)), '开账余额要填数字')])
            self.acc.append(dict(name=n_, type=t_, open=o_, t=max(0, tc) if tc > 0 else 0, ok=1 if ok else 0, first=1 if first else 0,
                                 tip=tip, openv=N(o_) if isnum(o_) else 0.0))
        # ③ 资产类别
        cls = [(n_, list(v)) for n_, v in P.CLASS_DEFAULTS]
        for i, row in enumerate(b.get('classes') or []):
            cls[i] = (cls[i][0], list(row[1:5]))
        self.cls = []
        for i, (n_, (nm, res, to, seg)) in enumerate(cls):
            dto, dseg = CLS_DEFAULT[i][2], CLS_DEFAULT[i][3]
            toc = code_of(to, DEP_TO)
            sgc = code_of(seg, SEGS)
            rt = rate_of(res)
            tip = chain([(not isnum(nm) or N(nm) < 1, '折旧月数要填 1 以上的数字'),
                         (tr(res) != '' and rt is None, '残值率要填数字（5% 这样）'),
                         (toc < 0, '折旧计入只选 ' + '、'.join(DEP_TO)), (sgc < 0, '业态只选 ' + '、'.join(SEGS))])
            self.cls.append(dict(name=n_, n=nm, res=res, to=to, seg=seg, to_i=DEP_TO.index(dto) + 1 if toc <= 0 else toc,
                                 seg_i=SEGS.index(dseg) + 1 if sgc <= 0 else sgc, tip=tip,
                                 exp_n=max(1, int(N(nm))), exp_res=0.0 if rt is None else rt))
        # 收支类别
        cats = b['categories'] if b.get('categories') is not None else [tuple(v if v else None for v in c) for c in P.CATEGORIES]
        self.cat = []
        names = [c[0] for c in cats]
        for i in range(N_CAT):
            n_, t_, seg, pl, cf, note = cats[i] if i < len(cats) else (None,) * 6
            first = self._first(names + [None] * N_CAT, i)
            ct = code_of(t_, CAT_TYPES)
            plcode = code_of(pl, PL_ITEMS)
            sgc = code_of(seg, SEGS)
            cfc = code_of(cf, CF_ITEMS)
            fee_ok, inc_ok = plcode in PL_FEE, plcode in PL_INC
            ok = (tr(n_) != '' and first and ct > 0 and ((ct == CT['费用'] and fee_ok) or (ct == CT['收入'] and inc_ok) or
                                                      (ct not in (CT['费用'], CT['收入']))) and sgc >= 0 and cfc >= 0 and not wild(n_))
            filled = any(tr(v) != '' for v in (t_, seg, pl, cf, note))
            tip = chain([(tr(n_) == '' and filled, '没填类别名称'), (tr(n_) == '', ''), (wild(n_), WILD_MSG), (spaced(n_), SPACE_MSG),
                         (not first, '类别名称重复（只认上面那个）'), (ct == 0, '类型没选'), (ct < 0, '类型只选 ' + '、'.join(CAT_TYPES)),
                         (ct == CT['费用'] and tr(pl) == '', '费用类要选利润表项目'),
                         (ct == CT['收入'] and tr(pl) == '', '收入类要选利润表项目'),
                         (ct == CT['费用'] and not fee_ok, '费用类的利润表项目只选 ' + '、'.join(PL_ITEMS[x - 1] for x in PL_FEE)),
                         (ct == CT['收入'] and not inc_ok, '收入类的利润表项目只选 ' + '、'.join(PL_ITEMS[x - 1] for x in PL_INC)),
                         (sgc < 0, '默认业态只选 ' + '、'.join(SEGS)), (cfc < 0, '现金流量项目不在清单里（从下拉选）'),
                         (ct not in (CT['费用'], CT['收入']) and tr(pl) != '', '注意：只有费用、收入类才用利润表项目（这个不算）')])
            self.cat.append(dict(name=n_, type=t_, seg=seg, pl=pl, cf=cf, ok=1 if ok else 0, first=1 if first else 0, ct=ct,
                                 seg_i=3 if sgc <= 0 else sgc, plc=plcode if ct in (CT['费用'], CT['收入']) else 0,
                                 cfc=0 if cfc <= 0 else cfc, tip=tip))
        # 房间
        rooms = b.get('rooms') or []
        self.room = []
        rn = [r.get('no') for r in rooms]
        for i in range(N_FJ):
            r = rooms[i] if i < len(rooms) else {}
            no = r.get('no')
            first = self._first(rn + [None] * N_FJ, i)
            sgc = code_of(r.get('seg'), SEGS)
            nok = numok(r.get('rate'), r.get('rent'))
            dok = lambda k: tr(r.get(k)) == '' or dday(r.get(k)) > 0
            ok = tr(no) != '' and first and 0 < sgc <= 2 and nok and dok('start') and dok('stop') and not wild(no)
            filled = any(tr(r.get(k)) != '' for k in FJ_INPUT if k != 'no')
            tip = chain([(tr(no) == '' and filled, '没填房号'), (tr(no) == '', ''), (wild(no), WILD_MSG), (spaced(no), SPACE_MSG),
                         (not first, '房号重复（只认上面那个）'), (sgc == 0, '业态没选（酒店或公寓）'), (sgc < 0 or sgc > 2, '业态只选 酒店、公寓'),
                         (not nok, '门市价、月租要填数字'), (not (dok('start') and dok('stop')), '启用、停用日期要填日期'),
                         (dday(r.get('start')) > 0 and dday(r.get('stop')) > 0 and dday(r.get('stop')) <= dday(r.get('start')),
                          '注意：停用日期比启用日期早（这个房间不算可售）')])
            self.room.append(dict(no=no, seg=r.get('seg'), type=r.get('type'), rate=r.get('rate'), rent=r.get('rent'), start=r.get('start'),
                                  stop=r.get('stop'), ok=1 if ok else 0, first=1 if first else 0, seg_i=0 if sgc <= 0 else sgc,
                                  key='' if tr(no) == '' else '#' + tr(no), tip=tip))
        # 往来单位
        units = b['units'] if 'units' in b else [dict(name=n_, type=t_, note=nt) for n_, t_, nt in P.UNITS]
        self.unit = []
        un = [u.get('name') for u in units]
        for i in range(N_DW):
            u = units[i] if i < len(units) else {}
            n_ = u.get('name')
            first = self._first(un + [None] * N_DW, i)
            ti = code_of(u.get('type'), DW_TYPES)
            nok = numok(*(u.get(k) for k in ('days', 'ar0', 'ap0', 'dep0', 'o0', 'ln0')))
            cr = rate_of(u.get('comm'))
            ok = tr(n_) != '' and first and ti > 0 and nok and (tr(u.get('comm')) == '' or cr is not None) and not wild(n_)
            filled = any(tr(u.get(k)) != '' for k in DW_INPUT if k != 'name')
            tip = chain([(tr(n_) == '' and filled, '没填名称'), (tr(n_) == '', ''), (wild(n_), WILD_MSG), (spaced(n_), SPACE_MSG),
                         (not first, '名称重复（只认上面那个）'), (ti == 0, '类型没选'), (ti < 0, '类型只选 ' + '、'.join(DW_TYPES)),
                         (not nok, '账期、期初要填数字'), (tr(u.get('comm')) != '' and cr is None, '佣金率要填数字（15% 这样）'),
                         (tr(u.get('comm')) != '' and ti != 2, '注意：只有渠道才用佣金率（这个不算）'),
                         (ti == 2 and tr(u.get('comm')) == '', '注意：渠道没填佣金率（住宿登记的佣金默认 0）'),
                         (N(u.get('ar0')) != 0 and N(u.get('ap0')) != 0, '注意：期初应收、应付都填了（会互相抵）')])
            self.unit.append(dict(name=n_, type_i=ti, kh=K['ar'] if 1 <= ti <= 3 else K['ap'], commu=0.0 if cr is None else cr,
                                  ok=1 if ok else 0, first=1 if first else 0, days=u.get('days'),
                                  ar0=u.get('ar0'), ap0=u.get('ap0'), dep0=u.get('dep0'), o0=u.get('o0'), ln0=u.get('ln0'), tip=tip))
        self.retail = 0
        j = match_text([u['name'] for u in self.unit], RETAIL)
        if j and self.unit[j - 1]['ok']:
            self.retail = j
        # 员工
        emps = b.get('employees') or []
        self.emp = []
        en = [e.get('name') for e in emps]
        for i in range(N_YG):
            e = emps[i] if i < len(emps) else {}
            n_ = e.get('name')
            first = self._first(en + [None] * N_YG, i)
            sgc = code_of(e.get('seg'), SEGS)
            seg_i = 3 if sgc <= 0 else sgc
            to = e['to'] if 'to' in e else ('' if tr(n_) == '' else ('管理费用' if seg_i == 3 else '主营业务成本'))
            toc = code_of(to, WAGE_TO)
            nok = numok(*(e.get(k) for k in ('base', 'ssp', 'ssc', 'w0')))
            ok = tr(n_) != '' and first and sgc >= 0 and toc >= 0 and nok and not wild(n_)
            filled = any(tr(e.get(k)) != '' for k in YG_INPUT if k != 'name')
            tip = chain([(tr(n_) == '' and filled, '没填姓名'), (tr(n_) == '', ''), (wild(n_), WILD_MSG), (spaced(n_), SPACE_MSG),
                         (not first, '姓名重复（只认上面那个）'), (sgc < 0, '业态只选 ' + '、'.join(SEGS)),
                         (toc < 0, '工资计入只选 ' + '、'.join(WAGE_TO)), (not nok, '工资、社保、欠薪要填数字'),
                         (tr(e.get('join')) != '' and not isnum(e.get('join')), '注意：入职日期不是日期'),
                         (tr(e.get('leave')) != '' and not isnum(e.get('leave')), '注意：离职日期不是日期')])
            self.emp.append(dict(name=n_, seg_i=seg_i, to=to, to_i=(3 if seg_i == 3 else 1) if toc <= 0 else toc, ok=1 if ok else 0,
                                 first=1 if first else 0, base=e.get('base'), ssp=e.get('ssp'), ssc=e.get('ssc'), w0=e.get('w0'), tip=tip))
        # 期初余额
        qc = b.get('opening') or []
        self.qc = []
        items = [x for x, _ in QC_ITEMS]
        for i in range(N_QC):
            q = qc[i] if i < len(qc) else {}
            it = code_of(q.get('item'), items)
            amt = q.get('amt')
            tip = chain([(tr(q.get('item')) == '' and tr(amt) != '', '没选项目'), (tr(q.get('item')) == '', ''), (it < 0, '项目从下拉选'),
                         (not isnum(amt), '金额要填数字'), (N(amt) < 0, '注意：金额是负数（方向反过来了）')])
            self.qc.append(dict(it=0 if it <= 0 else it, amt=amt, ok=1 if it > 0 and isnum(amt) else 0, tip=tip))

    @staticmethod
    def _first(names, i):
        if i == 0:
            return True
        t = tr(names[i])
        if t == '':
            return False
        return countif_eq(names[:i], t) == 0

    def vidx(self, kind, x):
        rows = {'账户': self.acc, '类别': self.cat, '单位': self.unit, '员工': self.emp}[kind]
        t = tr(x)
        if t == '':
            return 0
        j = match_text([r['name'] for r in rows], t)
        if not j:
            return -1
        return j if rows[j - 1]['ok'] == 1 else -1

    def room_idx(self, x):
        t = tr(x)
        if t == '':
            return 0
        key = '#' + t
        for i, r in enumerate(self.room, 1):
            if r['key'] != '' and text_eq(r['key'], key):
                return i if r['ok'] == 1 else -1
        return -1

    def utype(self, p):
        return self.unit[max(1, p) - 1]['type_i']

    def qcsum(self, code):
        return sum(N(q['amt']) for q in self.qc if q['ok'] and q['it'] == code)

    # ---------------------------------------------------------------- 住宿登记
    def _zs(self):
        rows = self.book.get('zs') or []
        out = []
        for i, raw in enumerate(rows):
            raw = raw or {}
            r = dict(raw)
            g = lambda k: raw.get(k)
            flag = any(g(k) is not None for k in ZS_INPUT)
            r['flag'] = 1 if flag else 0
            d1 = dday(g('din')) if flag else 0
            d2 = dday(g('dout')) if flag else 0
            r['d1'], r['d2'] = d1, d2
            r['mi1'] = self.mon(d1) if d1 else 0
            r['mi2'] = self.mon(d2) if d2 else 0
            rr = self.room_idx(g('room')) if flag else 0
            r['r'] = rr
            if 'seg' not in raw:
                r['seg'] = '' if not flag else (SEGS[max(1, min(2, self.room[rr - 1]['seg_i'])) - 1] if rr > 0 else '酒店')
            sgc = code_of(r['seg'], SEGS)
            r['seg_i'] = 0 if not flag else ((self.room[rr - 1]['seg_i'] if rr > 0 else 1) if sgc == 0 else sgc)
            p = (self.retail if tr(g('party')) == '' else self.vidx('单位', g('party'))) if flag else 0
            r['p'] = p
            q = 1 if tr(g('rooms')) == '' else (N(g('rooms')) if isnum(g('rooms')) else -1)
            r['q'] = q
            n = d2 - d1 if d1 > 0 and d2 >= d1 else 0
            r['n'] = n
            if 'rate' not in raw:
                rv = self.room[rr - 1]['rate'] if rr > 0 else None
                r['rate'] = rv if (rr > 0 and isnum(rv)) else ''
            if 'fee' not in raw:
                r['fee'] = (xround(q * max(1, n) * N(r['rate'])) if (isnum(r['rate']) and q > 0 and d1 > 0 and d2 >= d1) else '')
            if 'comm' not in raw:
                r['comm'] = ''
                if p > 0 and isnum(r['fee']) and self.utype(p) == 2:
                    r['comm'] = xround(N(r['fee']) * self.unit[max(1, p) - 1]['commu'])
            r['feeu'] = N(r['fee']) if isnum(r['fee']) else 0.0
            r['othu'] = N(g('oth')) if isnum(g('oth')) else 0.0
            r['commu'] = N(r['comm']) if isnum(r['comm']) else 0.0
            if 'no' not in raw:
                if not flag or d1 == 0:
                    r['no'] = ''
                else:
                    if tr(g('room')) != '':
                        suf = tr(g('room'))
                    else:
                        cnt = sum(1 for x in out + [r] if x['d1'] == d1 and x.get('room') is None)
                        suf = f'{cnt:02d}'
                    r['no'] = 'ZS' + yymmdd(d1) + '-' + suf
            stc = code_of(g('state'), ZS_STATES)
            post = (d1 >= self.open) if n == 0 else (d2 > self.open)
            nok = numok(g('oth'), r['comm'])
            key = '#' + tr(r['no'])
            r['kno'] = key if (flag and tr(r['no']) != '' and stc != 2) else ''
            r['live'] = 1 if (flag and stc != 2 and d1 > 0 and d2 >= d1) else 0
            dup = flag and tr(r['no']) != '' and any(x['kno'] != '' and text_eq(x['kno'], key) for x in out)
            r['dupc'] = 1 if dup else 0
            tp = self.utype(p)
            ok = (d1 > 0 and d2 >= d1 and post and r['mi1'] <= N_MON and r['mi2'] <= N_MON and rr >= 0 and 1 <= r['seg_i'] <= 2 and q > 0
                  and p > 0 and tp <= 3 and isnum(r['fee']) and N(r['fee']) >= 0 and nok and N(g('oth')) >= 0 and N(r['comm']) >= 0
                  and stc >= 0 and stc != 2 and tr(r['no']) != '' and not dup)
            r['ok'] = 1 if ok else 0
            r['nights'] = d2 - d1 if d1 > 0 and d2 >= d1 else ''
            overlap = rr > 0 and n > 0 and any(x['r'] == rr and x['live'] == 1 and x['d1'] < d2 and x['d2'] > d1 for x in out)
            r['ovl'] = 1 if overlap else 0
            r['tip'] = '' if not flag else chain([
                (stc == 2, '（取消的订单不算）'), (ok and n == 0, '（钟点房：同一天进出，房费算当天，不算间夜）'),
                (tr(g('din')) != '' and d1 == 0, '入住日期不对（要填真的日期）'), (d1 == 0, '没填入住日期'),
                (tr(g('dout')) != '' and d2 == 0, '离店日期不对（要填真的日期）'), (d2 == 0, '没填离店日期'),
                (d2 < d1, '离店日期比入住日期早'), (not post, '日期在开账以前（不算）'),
                (r['mi1'] > N_MON or r['mi2'] > N_MON, MON_MSG), (rr < 0, '房号不在【房间】或那一行有问题'),
                (sgc < 0 or sgc == 3, '业态只选 酒店、公寓'), (q <= 0, '间数要填大于 0 的数字（空着＝1）'),
                (tr(g('party')) != '' and p < 0, '渠道、客户不在【往来单位】或那一行有问题'),
                (p <= 0, f'【往来单位】要有「{RETAIL}」（渠道、客户空着记给它）'),
                (not isnum(r['fee']), '没有房费（房间没有门市价的，填房价或房费）'), (N(r['fee']) < 0, '房费是负数（退款在资金台账退）'),
                (p > 0 and tp > 3, '住宿的单位要是客户、渠道或租客（供应商、其他不行）'),
                (not nok, '其他消费、佣金要填数字'), (N(g('oth')) < 0, '其他消费填正数（折让记往来调整）'),
                (N(r['comm']) < 0, '佣金是负数'), (stc < 0, '状态只选 ' + '、'.join(ZS_STATES)),
                (tr(r['no']) == '', '没有订单号'),
                (dup, '订单号重复（只认上面那个；同一天同一个房间两个订单的，订单号自己改一个）'),
                (p > 0 and tp != 2 and N(r['comm']) != 0, '注意：不是渠道的订单填了佣金'),
                (d1 < self.open, '注意：开账以前入住的，开账以前的晚上不算（开账时还没收的钱填在【往来单位】期初）'),
                (n > 31, '注意：住了一个月以上（长住的可以记公寓租约）'),
                (overlap, '注意：这个房间这几天上面还有订单（换房、续住另记的话没关系）'),
                (rr > 0 and sgc > 0 and sgc != self.room[max(1, rr) - 1]['seg_i'], '注意：业态跟房间的不一样'),
                (N(r['fee']) == 0, '注意：房费是 0（免费房？）')])
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        return out

    # ---------------------------------------------------------------- 公寓租约
    def _gy(self):
        rows = self.book.get('gy') or []
        out = []
        for i, raw in enumerate(rows):
            raw = raw or {}
            r = dict(raw)
            g = lambda k: raw.get(k)
            flag = any(g(k) is not None for k in GY_INPUT)
            r['flag'] = 1 if flag else 0
            s = dday(g('start')) if flag else 0
            t = dday(g('end')) if flag else 0
            o = dday(g('out')) if flag else 0
            e = o if (o > 0 and o < t) else t
            r.update(s=s, t=t, o=o, e=e)
            r['mis'] = self.mon(s) if s else 0
            r['mie'] = self.mon(e) if e else 0
            rr = self.room_idx(g('room')) if flag else 0
            r['r'] = rr
            r['seg_i'] = max(1, min(2, self.room[rr - 1]['seg_i'])) if rr > 0 else 2
            p = self.vidx('单位', g('tenant')) if flag else 0
            r['p'] = p
            if 'rent' not in raw:
                rv = self.room[rr - 1]['rent'] if rr > 0 else None
                r['rent'] = rv if (rr > 0 and isnum(rv)) else ''
            r['rentu'] = N(r['rent']) if isnum(r['rent']) else 0.0
            cyc = code_of(g('cycle'), CYCLES)
            r['k'] = 1 if cyc == 0 else (-1 if cyc < 0 else CYCLE_M[cyc - 1])
            if 'no' not in raw:
                r['no'] = '' if (not flag or s == 0) else 'GY' + yymmdd(s) + '-' + tr(g('room'))
            key = '#' + tr(r['no'])
            dup = any(x['kno'] != '' and text_eq(x['kno'], key) for x in out)
            tp = self.utype(p)
            depo_ok = tr(g('depo')) == '' or (isnum(g('depo')) and N(g('depo')) >= 0)
            ok = (s > 0 and t >= s and (tr(g('out')) == '' or (o > 0 and o >= s)) and e >= self.open and r['mis'] <= N_MON and rr > 0
                  and p > 0 and tp <= 3 and isnum(r['rent']) and N(r['rent']) > 0 and r['k'] > 0 and depo_ok and tr(r['no']) != ''
                  and not dup)
            r['ok'] = 1 if ok else 0
            r['kno'] = '#' + tr(r['no']) if ok else ''
            r['pos'] = i + 2 if ok else 0
            overlap = any(x['r'] == rr and x['ok'] == 1 and x['s'] <= e and x['e'] >= s for x in out)
            r['tip'] = '' if not flag else chain([
                (tr(g('tenant')) == '', '没填租客'), (p < 0, '租客不在【往来单位】或那一行有问题'),
                (tr(g('room')) == '', '没填房号'), (rr < 0, '房号不在【房间】或那一行有问题'),
                (tr(g('start')) != '' and s == 0, '起租日不对（要填真的日期）'), (s == 0, '没填起租日'),
                (tr(g('end')) != '' and t == 0, '到期日不对（要填真的日期）'), (t == 0, '没填到期日'), (t < s, '到期日比起租日早'),
                (tr(g('out')) != '' and o == 0, '退租日期不对（要填真的日期）'), (o > 0 and o < s, '退租日期比起租日早'),
                (e < self.open, '合同在开账以前就结束了（不算）'), (r['mis'] > N_MON, MON_MSG),
                (not isnum(r['rent']), '没有月租（房间没有参考月租的，填月租）'), (N(r['rent']) <= 0, '月租要大于 0'),
                (r['k'] < 0, '付款周期只选 ' + '、'.join(CYCLES)), (not depo_ok, '约定押金要填正数'),
                (tr(r['no']) == '', '没有合同号'), (dup, '合同号重复（只认上面那个）'),
                (p > 0 and tp > 3, '租客要是租客、客户或渠道（供应商、其他不行）'),
                (p > 0 and tp != 3, '注意：租客的类型不是「租客」'),
                (s < self.open, '注意：开账以前起租的，开账以前的租金不算（开账时欠的、预收的、押金填在【往来单位】期初）'),
                (o > 0 and o > t, '注意：退租日期比到期日晚（按到期日算；续租请另记一行）'),
                (overlap, '注意：这个房间这段时间上面还有合同'),
                (rr > 0 and self.room[max(1, rr) - 1]['seg_i'] != 2, '注意：这个房间是酒店的（租金算酒店）')])
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        return out

    def _gy_state(self):
        A = self.asof
        for r in self.gy:
            if r['ok'] == 0:
                r['state'] = ''
            elif A < r['s']:
                r['state'] = '未开始'
            elif A > r['e']:
                r['state'] = '已退租' if (r['o'] > 0 and r['o'] < r['t']) else '已到期'
            elif r['e'] - A < SOON:
                r['state'] = f'快到期（还有{r["e"] - A}天）'
            else:
                r['state'] = '在租'

    # ---------------------------------------------------------------- 关联单号（资金台账、往来调整）
    def _links(self, r, ct_ok, p):
        ref = tr(r['ref'])
        key = '#' + ref
        zpos = gpos = 0
        if ref != '':
            for j, x in enumerate(self.zs):
                if x['kno'] != '' and text_eq(x['kno'], key):
                    zpos = j + 2 if x['ok'] == 1 else 0
                    break
            for j, x in enumerate(self.gy):
                if x['kno'] != '' and text_eq(x['kno'], key):
                    gpos = j + 2
                    break
        zsr = zpos if (ct_ok and zpos > 0 and p > 0 and self.zs[zpos - 2]['p'] == p) else 0
        gyr = gpos if (ct_ok and zsr == 0 and gpos > 0 and p > 0 and self.gy[gpos - 2]['p'] == p) else 0
        r.update(zpos=zpos, gpos=gpos, zsr=zsr, gyr=gyr)

    def _link_tips(self, r, can, can_text):
        ref = tr(r['ref'])
        return [(ref != '' and not can, f'注意：只有{can_text}才用关联单号（这个不算）'),
                (ref != '' and r['zpos'] == 0 and r['gpos'] == 0, '注意：关联单号在住宿登记、公寓租约里找不到（或那一行有红字），按没指定算'),
                (ref != '' and r['zsr'] == 0 and r['gyr'] == 0, '注意：关联单号不是这个往来单位的，按没指定算')]

    def _date_rows(self, raw_date, du, mi):
        return [(tr(raw_date) != '' and du == 0, DATE_BAD), (du == 0, '没填日期'), (du < self.open, '日期在开账以前（不算）'),
                (mi > N_MON, MON_MSG)]

    # ---------------------------------------------------------------- 资金台账
    def _zj(self):
        rows = self.book.get('zj') or []
        out = []
        for i, raw in enumerate(rows):
            raw = raw or {}
            r = dict(raw)
            g = lambda k: raw.get(k)
            flag = any(g(k) is not None for k in ZJ_INPUT)
            r['flag'] = 1 if flag else 0
            du = dday(g('date')) if flag else 0
            mi = self.mon(du) if du else 0
            r.update(du=du, mi=mi)
            acc_i = self.vidx('账户', g('acct')) if flag else 0
            r['acc_i'] = acc_i
            r['acc_t'] = self.acc[acc_i - 1]['t'] if acc_i > 0 else 0
            r['peer_i'] = self.vidx('账户', g('peer')) if flag else 0
            cat_i = self.vidx('类别', g('cat')) if flag else 0
            r['cat_i'] = cat_i
            ct = self.cat[cat_i - 1]['ct'] if cat_i > 0 else 0
            r['ct'] = ct
            plt = ct in (CT['费用'], CT['收入'])
            if 'seg' not in raw:
                if plt:
                    ds = tr(self.cat[cat_i - 1]['seg'])
                    r['seg'] = '公共' if ds == '' else ds
                else:
                    r['seg'] = ''
            sgc = code_of(r['seg'], SEGS)
            r['seg_i'] = (3 if sgc == 0 else sgc) if plt else 0
            r['plc'] = self.cat[cat_i - 1]['plc'] if cat_i > 0 else 0
            r['cfc'] = self.cat[cat_i - 1]['cfc'] if cat_i > 0 else 0
            recv = ct in (CT['收款'], CT['押金'])
            p = 0 if not flag else ((self.retail if recv else 0) if tr(g('party')) == '' else self.vidx('单位', g('party')))
            r['p'] = p
            e = self.vidx('员工', g('emp')) if flag else 0
            r['e'] = e
            r['net'] = (N(g('inc')) - N(g('out'))) if flag else 0.0
            nums = numok(g('inc'), g('out'))
            amount_ok = nums and N(g('inc')) >= 0 and N(g('out')) >= 0 and ((N(g('inc')) > 0) + (N(g('out')) > 0)) == 1
            ok = du > 0 and du >= self.open and mi <= N_MON and acc_i > 0 and amount_ok
            r['ok'] = 1 if ok else 0
            unit_req = ct in UNIT_CT
            bad = ok and (cat_i <= 0 or (unit_req and p <= 0) or p < 0 or (ct == CT['发工资'] and e <= 0) or e < 0 or
                          (ct == CT['内部转账'] and (r['peer_i'] <= 0 or r['peer_i'] == acc_i)) or (plt and r['seg_i'] < 0))
            r['bad'] = 1 if bad else 0
            r['pe'] = r['peer_i'] if (ok and not bad and ct == CT['内部转账']) else 0
            # 关联单号的默认：租客最近（起租日不晚于这一天＋31）的合同
            if 'ref' not in raw:
                r['ref'] = ''
                if recv and p > 0 and du > 0 and self.utype(p) == 3:
                    cands = [x['pos'] for x in self.gy if x['p'] == p and x['s'] <= du + 31]
                    mx = max(cands) if cands else 0
                    if mx > 0:
                        no = self.gy[mx - 2]['no']
                        r['ref'] = '' if no is None else _str(no)
            self._links(r, recv and ok and not bad, p)
            r['vno'] = ''
            if ok:
                cnt = sum(1 for x in out if x['mi'] == mi and x['ok'] == 1) + 1
                r['vno'] = f'记-{cnt:03d}'
            if ok:
                a = acc_i
                bal = self.acc[a - 1]['openv'] + sum(x['net'] for x in out + [r] if x['acc_i'] == a and x['ok'] == 1)
                bal -= sum(x['net'] for x in out + [r] if x['pe'] == a)
                r['bal'] = bal
            else:
                r['bal'] = ''
            tp = self.utype(p)
            pr = tr(g('party'))
            r['tip'] = '' if not flag else chain(self._date_rows(g('date'), du, mi) + [
                (tr(g('acct')) == '', '没填账户'), (acc_i < 0, '账户不在【基础资料】②（或那一行有问题）'),
                (tr(g('inc')) == '' and tr(g('out')) == '', '没填收入或支出'), (not nums, '收入、支出要填数字'),
                (N(g('inc')) < 0 or N(g('out')) < 0, '收入、支出填正数（退款记在另一栏）'),
                (N(g('inc')) > 0 and N(g('out')) > 0, '收入、支出只填一个'), (not amount_ok, '收入、支出是 0'),
                (tr(g('cat')) == '', '没选收支类别（钱算了，分类先算待查）'),
                (cat_i < 0, '收支类别不在【收支类别】或那一行有问题（钱算了，算待查）'),
                (recv and pr == '' and p <= 0, f'【往来单位】要有「{RETAIL}」（往来单位空着记给它；钱算了，算待查）'),
                (unit_req and pr == '' and not recv, '这个类别要填往来单位（钱算了，算待查）'),
                (p < 0, '往来单位不在【往来单位】或那一行有问题（算待查）'),
                (ct == CT['发工资'] and tr(g('emp')) == '', '发工资要填员工（算待查）'),
                (e < 0, '员工不在【员工】或那一行有问题（算待查）'),
                (ct == CT['内部转账'] and tr(g('peer')) == '', '内部转账要填对方账户（算待查）'),
                (ct == CT['内部转账'] and r['peer_i'] < 0, '对方账户不在【基础资料】②（算待查）'),
                (ct == CT['内部转账'] and r['peer_i'] == acc_i, '对方账户跟账户一样（算待查）'),
                (plt and r['seg_i'] < 0, '业态只选 ' + '、'.join(SEGS) + '（算待查）')] + self._link_tips(r, recv, '收款、押金') + [
                (recv and pr == '', f'注意：没填往来单位，记给{RETAIL}'),
                (ct == CT['收款'] and p > 0 and tp > 3, '注意：收款的往来单位不是客户、渠道、租客'),
                (ct == CT['付款'] and p > 0 and tp in (1, 3), '注意：付款的往来单位是客户或租客（退款记在收款类别的支出栏）'),
                (tr(g('peer')) != '' and ct != CT['内部转账'], '注意：只有内部转账才用对方账户（这个不算）'),
                (tr(g('emp')) != '' and ct != CT['发工资'], '注意：只有发工资才用员工栏（这个不算）'),
                (ok and r['acc_t'] != 5 and N(r['bal']) < -0.005, '注意：这个账户记到这一行是负数（漏记了收入？）')])
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        return out

    # ---------------------------------------------------------------- 资产登记
    def _zc(self):
        rows = self.book.get('zc') or []
        out = []
        for i, raw in enumerate(rows):
            raw = raw or {}
            r = dict(raw)
            g = lambda k: raw.get(k)
            flag = any(g(k) is not None for k in ZC_INPUT)
            r['flag'] = 1 if flag else 0
            du = dday(g('date')) if flag else 0
            mi = self.mon(du) if du else 0
            r.update(du=du, mi=mi)
            op = 1 if (du > 0 and du < self.open) else 0
            r['op'] = op
            ci = code_of(g('cls'), ASSET_CLS)
            r['cls_i'] = ci
            cl = self.cls[ci - 1] if ci > 0 else None
            if 'no' not in raw:
                r['no'] = '' if not flag else f'ZC-{sum(1 for x in out + [r] if x["flag"] == 1):03d}'
            if 'seg' not in raw:
                r['seg'] = SEGS[cl['seg_i'] - 1] if cl else ''
            if 'n' not in raw:
                r['n'] = cl['n'] if cl else ''
            if 'res' not in raw:
                r['res'] = cl['res'] if cl else ''
            if 'to' not in raw:
                r['to'] = DEP_TO[cl['to_i'] - 1] if cl else ''
            sgc = code_of(r['seg'], SEGS)
            toc = code_of(r['to'], DEP_TO)
            rt = rate_of(r['res'])
            r['seg_i'] = (cl['seg_i'] if cl else 3) if sgc == 0 else sgc
            r['p'] = self.vidx('单位', g('sup')) if flag else 0
            r['qu'] = 1 if tr(g('qty')) == '' else (N(g('qty')) if isnum(g('qty')) else -1)
            r['nu'] = int(N(r['n'])) if (isnum(r['n']) and N(r['n']) >= 1) else -1
            r['resu'] = 0.0 if rt is None else rt
            r['to_i'] = (cl['to_i'] if cl else 3) if toc == 0 else toc
            base = xround(N(g('cost')) * (1 - r['resu']))
            if 'pre' not in raw:
                r['pre'] = ''
                if op == 1 and isnum(g('cost')) and r['nu'] > 0:
                    oy, om = self.oy, self.om
                    y, m, _ = ymd(du)
                    months = max(0, (oy - y) * 12 + om - m - 1)
                    r['pre'] = min(base, xround(base / r['nu']) * months)
            r['preu'] = (N(r['pre']) if isnum(r['pre']) else 0.0) if op == 1 else 0.0
            dd = dday(g('ddate'))
            r['dmi'] = self.mon(dd) if dd > 0 else 0
            if r['dmi'] == 0:
                r['dfrac'] = 0
            elif tr(g('dqty')) == '':
                r['dfrac'] = 1
            elif isnum(g('dqty')) and r['qu'] > 0:
                r['dfrac'] = N(g('dqty')) / r['qu']
            else:
                r['dfrac'] = -1
            disp_ok = tr(g('ddate')) == '' or (dd > 0 and dd >= du and dd >= self.open and r['dmi'] <= N_MON and 0 < r['dfrac'] <= 1)
            ok = (tr(g('name')) != '' and ci > 0 and r['seg_i'] > 0 and du > 0 and (op == 1 or mi <= N_MON) and isnum(g('cost'))
                  and N(g('cost')) > 0 and r['p'] >= 0 and r['qu'] > 0 and r['nu'] >= 1 and 0 <= r['resu'] < 1 and r['to_i'] > 0
                  and r['preu'] >= 0 and r['preu'] <= xround(N(g('cost')) * (1 - r['resu'])) + 0.005 and disp_ok)
            r['ok'] = 1 if ok else 0
            r['tip'] = '' if not flag else chain([
                (tr(g('name')) == '', '没填名称'), (ci == 0, '没选类别'), (ci < 0, '类别只选 ' + '、'.join(ASSET_CLS)),
                (r['seg_i'] < 0, '业态只选 ' + '、'.join(SEGS)), (tr(g('date')) != '' and du == 0, DATE_BAD), (du == 0, '没填增加日期'),
                (op == 0 and mi > N_MON, MON_MSG), (not isnum(g('cost')), '要填原值'), (N(g('cost')) <= 0, '原值要大于 0'),
                (r['p'] < 0, '供应商不在【往来单位】或那一行有问题'), (r['qu'] <= 0, '数量要大于 0（空着＝1）'),
                (r['nu'] < 1, '折旧月数要填 1 以上的数字'),
                (r['resu'] < 0 or r['resu'] >= 1 or (tr(r['res']) != '' and rt is None), '残值率要在 0～100% 之间'),
                (toc < 0, '折旧计入只选 ' + '、'.join(DEP_TO)),
                (op == 1 and tr(r['pre']) != '' and not isnum(r['pre']), '开账前已提要填数字'),
                (op == 1 and r['preu'] > xround(N(g('cost')) * (1 - r['resu'])) + 0.005, '开账前已提比原值（扣残值）多'),
                (tr(g('ddate')) != '' and dd == 0, '处置日期不对'), (dd > 0 and dd < du, '处置日期比增加日期早'),
                (dd > 0 and dd < self.open, '处置日期在开账以前（开账前处置的不用登记）'), (r['dmi'] > N_MON, MON_MSG),
                (r['dmi'] > 0 and (r['dfrac'] <= 0 or r['dfrac'] > 1), '处置数量要在 0 到数量之间（空＝全部）'),
                (tr(g('dqty')) != '' and r['dmi'] == 0, '注意：填了处置数量没填处置日期（不算处置）'),
                (op == 0 and tr(r['pre']) != '' and isnum(r['pre']), '注意：开账以后买的不用填开账前已提（不算）')])
            r['err'] = 1 if is_red(r['tip']) else 0
            r['dd'] = dd
            out.append(r)
        return out

    # ---------------------------------------------------------------- 费用登记
    def _fy(self):
        rows = self.book.get('fy') or []
        out = []
        for i, raw in enumerate(rows):
            raw = raw or {}
            r = dict(raw)
            g = lambda k: raw.get(k)
            flag = any(g(k) is not None for k in FY_INPUT)
            r['flag'] = 1 if flag else 0
            r['seq'] = '' if not flag else sum(1 for x in out + [r] if x['flag'] == 1)
            du = dday(g('date')) if flag else 0
            mi = self.mon(du) if du else 0
            r.update(du=du, mi=mi)
            r['p'] = self.vidx('单位', g('party')) if flag else 0
            cat = self.vidx('类别', g('cat')) if flag else 0
            r['cat_i'] = cat
            r['plc'] = self.cat[cat - 1]['plc'] if cat > 0 else 0
            if 'seg' not in raw:
                r['seg'] = ('公共' if tr(self.cat[cat - 1]['seg']) == '' else tr(self.cat[cat - 1]['seg'])) if cat > 0 else ''
            sgc = code_of(r['seg'], SEGS)
            r['seg_i'] = 3 if sgc == 0 else sgc
            r['nu'] = 1 if tr(g('n')) == '' else (int(N(g('n'))) if (isnum(g('n')) and N(g('n')) >= 1) else -1)
            is_fee = cat > 0 and self.cat[max(1, cat) - 1]['ct'] == CT['费用']
            ok = (du >= self.open and mi <= N_MON and r['p'] > 0 and is_fee and isnum(g('amt')) and N(g('amt')) != 0 and r['nu'] >= 1
                  and r['seg_i'] > 0)
            r['ok'] = 1 if ok else 0
            r['amt'] = g('amt')
            r['tip'] = '' if not flag else chain(self._date_rows(g('date'), du, mi) + [
                (tr(g('party')) == '', '没填往来单位（欠谁的）'), (r['p'] < 0, '往来单位不在【往来单位】或那一行有问题'),
                (tr(g('cat')) == '', '没选收支类别'), (cat < 0, '收支类别不在【收支类别】或那一行有问题'),
                (not is_fee, '收支类别要选费用类的'), (not isnum(g('amt')), '金额要填数字'), (N(g('amt')) == 0, '金额是 0'),
                (r['nu'] < 1, '摊销月数要填 1 以上的整数'), (r['seg_i'] < 0, '业态只选 ' + '、'.join(SEGS)),
                (mi + r['nu'] - 1 > N_MON, '注意：摊销超过这套账的月份（后面的不算）'), (N(g('amt')) < 0, '注意：金额是负数（冲减费用）')])
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        return out

    # ---------------------------------------------------------------- 往来调整
    def _wt(self):
        rows = self.book.get('wt') or []
        out = []
        for i, raw in enumerate(rows):
            raw = raw or {}
            r = dict(raw)
            g = lambda k: raw.get(k)
            flag = any(g(k) is not None for k in WT_INPUT)
            r['flag'] = 1 if flag else 0
            r['seq'] = '' if not flag else sum(1 for x in out + [r] if x['flag'] == 1)
            du = dday(g('date')) if flag else 0
            mi = self.mon(du) if du else 0
            r.update(du=du, mi=mi)
            p = self.vidx('单位', g('party')) if flag else 0
            r['p'] = p
            ki = code_of(g('kind'), WT_KINDS)
            r['kind_i'] = ki
            linkable = ki in WT_LINK
            r['ref'] = g('ref')
            self._links(r, linkable, p)
            if r['zsr'] > 0:
                dflt = self.zs[r['zsr'] - 2]['seg_i']
            elif r['gyr'] > 0:
                dflt = self.gy[r['gyr'] - 2]['seg_i']
            else:
                dflt = 2 if (p > 0 and self.utype(p) == 3) else 1
            if 'seg' not in raw:
                r['seg'] = '' if (not flag or ki <= 1) else SEGS[max(1, min(3, dflt)) - 1]
            sgc = code_of(r['seg'], SEGS)
            r['seg_i'] = 0 if ki <= 1 else (dflt if sgc == 0 else sgc)
            ok = (du >= self.open and mi <= N_MON and ki > 0 and p > 0 and isnum(g('amt')) and N(g('amt')) > 0 and (ki == 1 or r['seg_i'] > 0))
            r['ok'] = 1 if ok else 0
            r['amt'] = g('amt')
            r['tip'] = '' if not flag else chain(self._date_rows(g('date'), du, mi) + [
                (ki == 0, '没选类型'), (ki < 0, '类型只选 ' + '、'.join(WT_KINDS)), (tr(g('party')) == '', '没填往来单位'),
                (p < 0, '往来单位不在【往来单位】或那一行有问题'), (not isnum(g('amt')), '金额要填数字'), (N(g('amt')) <= 0, '金额填正数'),
                (ki > 1 and r['seg_i'] < 0, '业态只选 ' + '、'.join(SEGS))] + self._link_tips(r, linkable, '押金、房费租金那几种'))
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        return out

    # ---------------------------------------------------------------- 工资表
    def _gz(self):
        rows = self.book.get('gz') or []
        out = []
        for i, raw in enumerate(rows):
            raw = raw or {}
            r = dict(raw)
            g = lambda k: raw.get(k)
            flag = any(g(k) is not None for k in GZ_INPUT)
            r['flag'] = 1 if flag else 0
            r['seq'] = '' if not flag else sum(1 for x in out + [r] if x['flag'] == 1)
            du = dday(g('month')) if flag else 0
            mi = self.mon(du) if du else 0
            r.update(du=du, mi=mi)
            e = self.vidx('员工', g('emp')) if flag else 0
            r['e'] = e
            for k, src in (('base', 'base'), ('ssp', 'ssp'), ('ssc', 'ssc')):
                if k not in raw:
                    r[k] = N(self.emp[e - 1][src]) if e > 0 else ''
            r['gross'] = '' if not flag else N(r['base']) + N(g('allow')) + N(g('bonus')) - N(g('ded'))
            r['net'] = '' if not flag else N(r['gross']) - N(r['ssp']) - N(g('tax'))
            r['seg_i'] = self.emp[e - 1]['seg_i'] if e > 0 else 0
            r['to_i'] = self.emp[e - 1]['to_i'] if e > 0 else 0
            r['kx'] = e * 1000 + mi if (e > 0 and mi > 0) else 0
            dup = r['kx'] > 0 and sum(1 for x in out + [r] if x['kx'] == r['kx']) > 1
            nums = numok(r['base'], g('allow'), g('bonus'), g('ded'), r['ssp'], g('tax'), r['ssc'])
            ok = du > 0 and 1 <= mi <= N_MON and e > 0 and nums and not dup
            r['ok'] = 1 if ok else 0
            r['tip'] = '' if not flag else chain([
                (tr(g('month')) != '' and du == 0, DATE_BAD), (du == 0, '没填工资月份'), (mi < 1, '工资月份在开账以前（不算）'),
                (mi > N_MON, MON_MSG), (tr(g('emp')) == '', '没填员工'), (e < 0, '员工不在【员工】或那一行有问题'),
                (not nums, '工资、社保、个税要填数字'), (dup, '这个人这个月上面已经有一行了（只认上面那一行）'),
                (N(r['net']) < 0, '注意：实发是负数')])
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        return out

    # ---------------------------------------------------------------- 手工凭证
    def _sg(self):
        rows = self.book.get('sg') or []
        out = []
        aux = {'h': 1, 'unit': 1, 'unit0': 2, '': 0, 'seg': 3}
        km_txt = [t for t, _k, _a in SG_KM]
        for i, raw in enumerate(rows):
            raw = raw or {}
            r = dict(raw)
            g = lambda k: raw.get(k)
            flag = any(g(k) is not None for k in SG_INPUT)
            r['flag'] = 1 if flag else 0
            du = dday(g('date')) if flag else 0
            mi = self.mon(du) if du else 0
            r.update(du=du, mi=mi)
            t = tr(g('km'))
            ko = 0 if t == '' else (match_text(km_txt, t) or -1)
            r['ko'] = ko
            ax = aux[SG_KM[max(1, ko) - 1][2]]
            r['ax'] = ax
            r['p'] = self.vidx('单位', g('party')) if flag else 0
            sgc = code_of(g('seg'), SEGS)
            r['seg_i'] = (3 if sgc == 0 else sgc) if (ko > 0 and ax == 3) else 0
            r['amt'] = (N(g('dr')) - N(g('cr'))) if flag else 0.0
            nums = numok(g('dr'), g('cr'))
            one = ((N(g('dr')) != 0) + (N(g('cr')) != 0)) == 1
            unit_ok = ax == 0 or ax == 3 or (ax == 1 and r['p'] > 0) or (ax == 2 and r['p'] >= 0)
            v = g('vno')
            vok = isnum(v) and 1 <= N(v) <= 999 and int(N(v)) == N(v)
            r['rok'] = 1 if (du >= self.open and mi <= N_MON and vok and ko > 0 and unit_ok and r['seg_i'] >= 0 and nums and one) else 0
            r['gk'] = mi * 1000 + int(N(v)) if (du > 0 and isnum(v) and N(v) >= 1) else 0
            r['_nums'], r['_one'] = nums, one
            out.append(r)
        for r in out:
            g = lambda k: r.get(k)
            if r['gk'] == 0:
                r['gsum'], r['gbad'] = 0.0, 0
            else:
                r['gsum'] = xround(sum(x['amt'] for x in out if x['gk'] == r['gk']))
                r['gbad'] = sum(1 for x in out if x['gk'] == r['gk'] and x['rok'] == 0)
            r['ok'] = 1 if (r['rok'] == 1 and abs(r['gsum']) < 0.005 and r['gbad'] == 0) else 0
        for i, r in enumerate(out):
            g = lambda k: r.get(k)
            r['ln'] = sum(1 for x in out[:i + 1] if x['gk'] == r['gk']) if r['ok'] == 1 else 0
            v = g('vno')
            r['tip'] = '' if not r['flag'] else chain(self._date_rows(g('date'), r['du'], r['mi']) + [
                (not isnum(v), '凭证号要填数字（这个月第几号）'),
                (N(v) < 1 or N(v) > 999 or int(N(v)) != N(v), '凭证号填 1～999 的整数'),
                (tr(g('km')) == '', '没选科目'), (r['ko'] < 0, '科目从下拉选'),
                (r['ax'] == 1 and tr(g('party')) == '', '这个科目要填往来单位'), (r['p'] < 0, '往来单位不在【往来单位】或那一行有问题'),
                (r['seg_i'] < 0, '业态只选 ' + '、'.join(SEGS)), (not r['_nums'], '借方、贷方要填数字'),
                (not r['_one'], '借方、贷方只填一个（不是 0）'),
                (abs(r['gsum']) >= 0.005, '这张凭证（同月同号的几行）借贷不平，整张不算'),
                (r['gbad'] > 0, '这张凭证别的行有红字，整张不算'), (tr(g('memo')) == '', '注意：没填摘要'),
                (r['ax'] == 0 and tr(g('party')) != '', '注意：这个科目不用往来单位（不算）'),
                (r['ax'] != 3 and tr(g('seg')) != '', '注意：只有损益科目才用业态（不算）')])
            r['err'] = 1 if is_red(r['tip']) else 0
        return out

    # ---------------------------------------------------------------- 最后记录日、看到期日
    def _last(self):
        ds = [self.open]
        for rows, k in ((self.zj, 'du'), (self.zs, 'd1'), (self.gy, 's'), (self.zc, 'du'), (self.fy, 'du'), (self.wt, 'du'),
                        (self.gz, 'du'), (self.sg, 'du')):
            ds += [r[k] for r in rows if r['ok'] == 1]
        ds += [r['dd'] for r in self.zc if r['ok'] == 1 and r['dmi'] > 0]
        self.lastd = max(ds)
        self.last = min(N_MON, max(1, self.mon(self.lastd)))
        asof = self.raw_set.get('asof')
        self.asof = int(N(asof)) if isnum(asof) else self.lastd
        # settings tip
        raw = self.raw_set
        o = raw.get('open')
        self.set_tip = chain([(tr(o) != '' and not isnum(o), '开账日期要填日期'),
                              (self.alc_raw < 0, '公共费用分摊只选 ' + '、'.join(ALLOC_OPTS)),
                              (tr(raw.get('ratio')) != '' and rate_of(raw.get('ratio')) is None, '酒店占的比例要填数字（60% 这样）'),
                              (not isnum(raw.get('days')) and tr(raw.get('days')) != '', '账期要填数字'),
                              (tr(raw.get('asof')) != '' and not isnum(raw.get('asof')), '看欠租、到期的日期要填日期'),
                              (self.retail == 0, f'【往来单位】要有「{RETAIL}」（住宿登记渠道空着、资金台账收房费往来单位空着记给它）'),
                              (isnum(o) and ymd(int(N(o)))[2] != 1, '注意：开账日期最好是月初 1 号（月度报表按整月算）')])

    # ---------------------------------------------------------------- 凭证分录（录入的业务）
    def kh(self, p):
        return self.unit[p - 1]['kh'] if p > 0 else K['ap']

    def _ledger(self):
        L = []          # (src, i, slot, key, amt, month)
        acck = lambda t: K[ACC_KM[max(1, t)]]
        for i, r in enumerate(self.zj):
            r['kA'] = r['aA'] = r['kB'] = r['aB'] = 0
            if r['ok'] != 1:
                r['cf'], r['fk'], r['cr'], r['dep'] = 0, 0, 0.0, 0.0
                continue
            p, e, ct = r['p'], r['e'], r['ct']
            r['kA'] = acck(r['acc_t']) * E4 + r['acc_i']
            r['aA'] = r['net']
            if r['bad']:
                kb = K['susp'] * E4
            else:
                plk = K[PL_ITEM_KM[r['plc']]] if r['plc'] > 0 else 0
                peer_t = self.acc[max(1, r['peer_i']) - 1]['t']
                kb = {1: self.kh(p) * E4 + p, 2: self.kh(p) * E4 + p, 3: K['dep'] * E4 + p, 4: plk * E4 + r['seg_i'],
                      5: plk * E4 + r['seg_i'], 6: K['pay'] * E4 + e, 7: K['wh'] * E4, 8: K['oth'] * E4 + p, 9: K['loan'] * E4 + p,
                      10: K['cap'] * E4, 11: K['div'] * E4, 12: self.kh(p) * E4 + max(0, p), 13: acck(peer_t) * E4 + r['peer_i']}[ct]
            r['kB'], r['aB'] = kb, -r['net']
            L += [('zj', i, 'A', r['kA'], r['aA'], r['mi']), ('zj', i, 'B', r['kB'], r['aB'], r['mi'])]
            net = r['net']
            if r['bad']:
                r['cf'] = 2 if net > 0 else 6
            elif ct == CT['内部转账']:
                r['cf'] = 0
            elif r['cfc'] > 0:
                r['cf'] = r['cfc']
            else:
                r['cf'] = CF_BY_TYPE[ct][0] if net > 0 else CF_BY_TYPE[ct][1]
            good = r['bad'] == 0
            r['fk'] = r['cat_i'] * 1000 + r['mi'] if (good and ct in (CT['费用'], CT['收入'])) else 0
            r['cr'] = net if (good and ct in (CT['收款'], CT['付款']) and p > 0) else 0.0
            r['dep'] = net if (good and ct == CT['押金'] and p > 0) else 0.0
        for i, r in enumerate(self.zc):
            ok = r['ok'] == 1
            r['costu'] = N(r.get('cost')) if ok else 0.0
            r['base'] = xround(r['costu'] * (1 - r['resu']))
            r['mdep'] = 0.0 if r['nu'] < 1 else xround(r['base'] / r['nu'])
            r['s'] = 1 if r['op'] == 1 else r['mi'] + 1
            r['rem'] = max(0.0, r['base'] - r['preu'])
            r['dmo'] = r['dmi'] if ok else 0
            r['cd'] = 0.0 if r['dmo'] == 0 else self.Cf(r, r['dmo'])
            f = r['dfrac']
            r['da'] = 0.0 if r['dmo'] == 0 else r['preu'] + r['cd'] - xround((1 - f) * (r['preu'] + r['cd']))
            r['dg'] = 0.0 if r['dmo'] == 0 else xround(f * r['costu'])
            r['loss'] = r['dg'] - r['da']
            r['pk'] = K[DEP_KM[r['to_i'] - 1]] * E4 + r['seg_i'] if ok else 0
            if ok and r['op'] == 0:
                L += [('zc', i, 'A', K['fa'] * E4 + r['cls_i'], r['costu'], r['mi']),
                      ('zc', i, 'B', self.kh(r['p']) * E4 + max(0, r['p']), -r['costu'], r['mi'])]
            if r['dmo'] > 0:
                L += [('zc', i, 'C', K['acd'] * E4 + r['cls_i'], r['da'], r['dmo']), ('zc', i, 'D', K['nexp'] * E4 + r['seg_i'], r['loss'], r['dmo']),
                      ('zc', i, 'E', K['fa'] * E4 + r['cls_i'], -r['dg'], r['dmo'])]
        for i, r in enumerate(self.fy):
            if r['ok'] != 1:
                r['pk'] = 0
                continue
            r['pk'] = K[PL_ITEM_KM[r['plc']]] * E4 + r['seg_i']
            a = N(r['amt'])
            L += [('fy', i, 'A', r['pk'] if r['nu'] == 1 else K['ppd'] * E4, a, r['mi']), ('fy', i, 'B', self.kh(r['p']) * E4 + r['p'], -a, r['mi'])]
        for i, r in enumerate(self.wt):
            if r['ok'] != 1:
                r['cr'] = r['dep'] = 0.0
                continue
            p, sg, a = r['p'], r['seg_i'], N(r['amt'])
            h = self.kh(p) * E4 + p
            dep = K['dep'] * E4 + p
            ki = r['kind_i']
            ka = [dep, dep, K['rev'] * E4 + sg, K['adm'] * E4 + sg, h, h][ki - 1]
            kb = [h, K['orev'] * E4 + sg, h, h, K['cogs'] * E4 + sg, K['nrev'] * E4 + sg][ki - 1]
            L += [('wt', i, 'A', ka, a, r['mi']), ('wt', i, 'B', kb, -a, r['mi'])]
            r['cr'] = a * [1, 0, 1, 1, -1, -1][ki - 1]
            r['dep'] = a if ki <= 2 else 0.0
        for i, r in enumerate(self.gz):
            if r['ok'] != 1:
                continue
            gross, ssp, tax, ssc = N(r['gross']), N(r['ssp']), N(r.get('tax')), N(r['ssc'])
            L += [('gz', i, 'A', K[WAGE_KM[r['to_i'] - 1]] * E4 + r['seg_i'], gross + ssc, r['mi']),
                  ('gz', i, 'B', K['pay'] * E4 + r['e'], -(gross - ssp - tax), r['mi']),
                  ('gz', i, 'C', K['wh'] * E4, -(ssp + tax + ssc), r['mi'])]
        for i, r in enumerate(self.sg):
            if r['ok'] != 1:
                continue
            _t, key, aux = SG_KM[r['ko'] - 1]
            p = r['p']
            if key == 'h':
                k = self.kh(p) * E4 + p
            elif aux in ('unit', 'unit0'):
                k = K[key] * E4 + max(0, p)
            elif aux == 'seg':
                k = K[key] * E4 + r['seg_i']
            else:
                k = K[key] * E4
            r['kA'] = k
            L.append(('sg', i, 'A', k, r['amt'], r['mi']))
        self.lines = L

    def Cf(self, r, t):
        """资产：开账以后提到第 t 个月的折旧（只算到最后记账那个月）"""
        if r['ok'] != 1:
            return 0.0
        tt = min(t, self.last)
        if tt < r['s']:
            return 0.0
        return min(r['rem'], r['mdep'] * (tt - r['s'] + 1))

    # ---------------------------------------------------------------- 订单、合同收了多少
    def _alloc(self):
        A = self.asof
        # 订单
        for j, r in enumerate(self.zs):
            ok = r['ok'] == 1
            r['due'] = (r['feeu'] + r['othu'] - r['commu']) if ok else 0.0
            pos = j + 2
            Lv = sum(x['cr'] for x in self.zj if x.get('zsr') == pos) + sum(x['cr'] for x in self.wt if x.get('zsr') == pos) if ok else 0.0
            r['L'] = Lv
            r['lu'] = min(max(0.0, r['due']), max(0.0, Lv))
            r['rem'] = max(0.0, r['due'] - max(0.0, Lv))
            r['sk'] = r['d2'] * 100000 + pos if ok else 0
            r['dep'] = (sum(x['dep'] for x in self.zj if x.get('zsr') == pos) - sum(x['dep'] for x in self.wt if x.get('zsr') == pos)) if ok else 0.0
        # 合同
        for j, r in enumerate(self.gy):
            ok = r['ok'] == 1
            R = r['rentu']
            r['base'] = xround(R * self.frac(r, min(self.open - 1, r['e']))) if ok else 0.0
            r['rec'] = 0.0 if (not ok or A < self.open) else xround(R * self.frac(r, min(A, r['e']))) - r['base']
            r['tot'] = xround(R * self.frac(r, r['e'])) if ok else 0.0
            if not ok or A < r['s']:
                mb = -1
            else:
                sy, sm, _ = ymd(r['s'])
                ay, am, _ = ymd(A)
                k0 = (ay - sy) * 12 + am - sm
                mb = k0 - (1 if edate(r['s'], k0) > A else 0)
            np_ = 0 if mb < 0 else mb // r['k'] + 1
            r['np'] = np_
            r['due'] = max(0.0, min(r['tot'], R * r['k'] * np_) - r['base']) if ok else 0.0
            if not ok:
                r['nx'] = 0
            elif A < r['s']:
                r['nx'] = r['s']
            else:
                nxd = edate(r['s'], r['k'] * np_)
                r['nx'] = 0 if nxd > r['e'] else nxd
            pos = j + 2
            Lv = (sum(x['cr'] for x in self.zj if x.get('gyr') == pos) + sum(x['cr'] for x in self.wt if x.get('gyr') == pos)) if ok else 0.0
            r['L'] = Lv
            r['lu'] = min(max(0.0, r['due']), max(0.0, Lv))
            r['rem'] = max(0.0, r['due'] - max(0.0, Lv))
            r['depo'] = N(r.get('depo')) if r['flag'] == 1 and isnum(r.get('depo')) else 0.0
            r['pre0'] = 1 if (ok and r['s'] < self.open) else 0
            r['dcap'] = max(0.0, r['depo']) if r['pre0'] else 0.0
            p = r['p']
            r['dcum'] = sum(x['dcap'] for x in self.gy[:j] if x['p'] == p) if (r['pre0'] and j > 0) else 0.0
            link = (sum(x['dep'] for x in self.zj if x.get('gyr') == pos) - sum(x['dep'] for x in self.wt if x.get('gyr') == pos)) if ok else 0.0
            r['link_dep'] = link
        # 开账时租客交的押金（往来单位期初押金）分到开账以前起租的合同：按登记的先后，每份最多到约定押金，最后一份拿剩下的
        for j, r in enumerate(self.gy):
            ok = r['ok'] == 1
            p = r['p']
            last = max((jj for jj, x in enumerate(self.gy) if x['p'] == p and x['pre0'] == 1), default=-1) if r['pre0'] else -1
            r['dlast'] = 1 if (r['pre0'] and last == j) else 0
            u = self.unit[max(1, p) - 1] if p > 0 else None
            d0 = max(0.0, N(u['dep0'])) if (u is not None and u['ok'] and isnum(u['dep0'])) else 0.0
            if not r['pre0']:
                r['d0a'] = 0.0
            elif r['dlast']:
                r['d0a'] = max(0.0, d0 - r['dcum'])
            else:
                r['d0a'] = max(0.0, min(r['dcap'], d0 - r['dcum']))
            r['dep'] = (r['d0a'] + r['link_dep']) if ok else 0.0
        # 每个往来单位：收的钱、指定了单号用掉的、剩下的（先分订单，按离店的先后；再分合同，按登记的先后，最后一份拿剩下的）
        self.pool, self.pool2 = {}, {}
        for i in range(1, N_DW + 1):
            u = self.unit[i - 1]
            cred = 0.0
            if u['ok']:
                cred = sum(x['cr'] for x in self.zj if x['p'] == i) + sum(x['cr'] for x in self.wt if x['p'] == i)
            used = sum(x['lu'] for x in self.zs if x['p'] == i) + sum(x['lu'] for x in self.gy if x['p'] == i)
            h0 = (N(u['ar0']) - N(u['ap0'])) if u['ok'] else 0.0
            pool = cred - used - h0
            remst = sum(x['rem'] for x in self.zs if x['p'] == i)
            self.pool[i] = pool
            self.pool2[i] = max(0.0, pool - remst)
        for r in self.zs:
            if r['ok'] != 1:
                r.update(crem=0.0, alloc=0.0)
            else:
                r['crem'] = sum(x['rem'] for x in self.zs if x['p'] == r['p'] and x['sk'] < r['sk'])
                r['alloc'] = max(0.0, min(r['rem'], self.pool.get(r['p'], 0.0) - r['crem']))
            r['paid'] = r['lu'] + r['alloc']
            r['unpaid'] = r['due'] - r['paid']
            p = r['p']
            dw = self.unit[max(1, p) - 1]['days']
            days = N(dw) if N(dw) > 0 else self.days
            r['od'] = 1 if (r['ok'] == 1 and r['unpaid'] > 0.005 and r['d2'] + days < A) else 0
        last_gy = {}
        for j, r in enumerate(self.gy):
            if r['ok'] == 1:
                last_gy[r['p']] = j
        for j, r in enumerate(self.gy):
            if r['ok'] != 1:
                r.update(crem=0.0, alloc=0.0, last=0)
            else:
                r['crem'] = sum(x['rem'] for x in self.gy[:j] if x['p'] == r['p'])
                r['last'] = 1 if last_gy.get(r['p']) == j else 0
                p2 = self.pool2.get(r['p'], 0.0)
                r['alloc'] = max(0.0, p2 - r['crem']) if r['last'] else max(0.0, min(r['rem'], p2 - r['crem']))
            r['paid'] = r['lu'] + r['alloc']
            r['owe'] = max(0.0, r['due'] - r['paid'])
            r['adv'] = max(0.0, r['paid'] - r['rec'])

    def frac(self, r, D):
        """租约：起租日到 D 一共几个月（整月＝1，头尾不足一个月＝天数÷当月天数）"""
        s = r['s']
        if D < s:
            return 0.0
        sy, sm, _ = ymd(s)
        dy, dmo, dd = ymd(D)
        if (sy, sm) == (dy, dmo):
            return (D - s + 1) / dim(s)
        return (eomonth(s, 0) - s + 1) / dim(s) + ((dy - sy) * 12 + dmo - sm - 1) + dd / dim(D)


# ===================================================================== counts the 首页 reads (提示文字 D)
def counts(m):
    out = {}
    light = {ZJ: m.zj, ZS: m.zs, GY: m.gy, ZC: m.zc, FY: m.fy, WT: m.wt, GZ: m.gz, SG: m.sg}
    tips = {JC: [m.set_tip] + [a['tip'] for a in m.acc] + [c['tip'] for c in m.cls], LB: [c['tip'] for c in m.cat],
            FJ: [r['tip'] for r in m.room], DW: [u['tip'] for u in m.unit], YG: [e['tip'] for e in m.emp], QC: [q['tip'] for q in m.qc]}
    for sh in COUNT_SHEETS:
        if sh in light:
            rows = light[sh]
            out[f'红字_{sh}'] = sum(r['err'] for r in rows)
            out[f'注意_{sh}'] = sum(1 for r in rows if r['tip'].startswith('注意'))
            out[f'没公式_{sh}'] = 0
            out[f'已用_{sh}'] = sum(r['flag'] for r in rows)
        else:
            out[f'红字_{sh}'] = sum(1 for t in tips[sh] if is_red(t))
            out[f'注意_{sh}'] = sum(1 for t in tips[sh] if t.startswith('注意'))
            out[f'没公式_{sh}'] = 0
            out[f'已用_{sh}'] = 0
    return out
