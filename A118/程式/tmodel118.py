"""A118 test model, part 1: the entry book worked out in Python from the book (dict) the test writes in — every rule of entry118*.py
written again (not read from the formulas): 基础资料, 收支类别, 往来单位, 员工, 期初余额, 资金流水 (category defaults, 记给谁, running
balances, 问题提示), 应收应付登记, the three 汽修 imports (batches, duplicates, 付款方, 业务类型), 补录调整, 维修单补充 (外勤绩效), 工资表,
贷款台账. tmodel118b works out the report book from this."""
import datetime as dt
import math
from layout118 import *
import presets118 as P
from ebase118 import WILD_MSG, SPACE_MSG, DATE_BAD

EPOCH = dt.date(1899, 12, 30)
T = CT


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
        if float(v) == int(v):
            return str(int(v))
        return repr(float(v)).rstrip('0').rstrip('.') if 'e' not in repr(float(v)) else str(v)
    return str(v)


def trim(v):
    return ' '.join(gen(v).split(' ')).strip() if v is not None else ''


def TR(v):
    s = gen(v)
    return ' '.join(x for x in s.split(' ') if x)


def xround(x, n=2):
    """Excel ROUND (half away from zero, on the 15-digit value)"""
    if x is None:
        return None
    v = float(f'{x:.15g}')
    m = 10 ** n
    r = math.floor(abs(v) * m + 0.5) / m
    r = float(f'{r:.15g}')
    return r if v >= 0 else -r


def ymd(s):
    return EPOCH + dt.timedelta(days=int(s))


def match(lst, val):
    """MATCH(val, list, 0): first 1-based position (text compare, case-insensitive), None when not there"""
    if val == '':
        for i, x in enumerate(lst, 1):
            if gen(x) == '':
                return i
        return None
    lv = val.lower() if isinstance(val, str) else val
    for i, x in enumerate(lst, 1):
        g = gen(x)
        if (g.lower() if isinstance(g, str) else g) == lv:
            return i
    return None


def wild(s):
    return any(ch in s for ch in '*?~')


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
        try:
            x = float(s.replace('%', '')) / (100 if '%' in s else 1)
        except ValueError:
            return ''
    return x / 100 if x >= 1 else x


def numok(*vals):
    return all(TR(v) == '' or isnum(v) for v in vals)


class Entry:
    def __init__(self, book):
        self.b = book
        self.msgs = {}
        self._settings()
        self._lists()
        self._accounts()
        self._cats()
        self._parties()
        self._emps()
        self._qc()
        self._loans()
        self._xs()
        self._cg()
        self._ll()
        self._wb_pre()
        self._xs_pay()
        self._zj()
        self._ys()
        self._wb_ded()
        self._bl()
        self._gz()
        self.last_day = max([self.open] + [r['du'] for r in self.ys if r['ok']] + [r['du'] for r in self.bl if r['ok']] +
                            [r['du'] for r in self.gz if r['ok']] + [r['date'] for r in self.xs if r['ok']] +
                            [r['date'] for r in self.cg if r['ok']] + [r['date'] for r in self.ll if r['ok']] +
                            [r['du'] for r in self.zj if r['ok']])
        self.last_mi = min(N_MON, max(1, self.mon(self.last_day)))

    # ------------------------------------------------------------------ settings
    def _settings(self):
        s = self.b.get('settings', {})
        o = s.get('open', dt.date(2027, 1, 1))
        self.open = int(serial(o)) if isnum(o) else serial(dt.date(2027, 1, 1))
        r = rate_of(s.get('rate', 0.05))
        self.rate = 0.05 if r == '' else r
        self.skp_name = TR(s.get('skp', '散客')) or '散客'
        d = s.get('days', 30)
        self.days = max(0, int(N(d))) if isnum(d) else 30
        md = s.get('mdays', 60)
        self.mdays = max(0, int(N(md))) if isnum(md) else 60
        self.name = TR(s.get('name'))

    def mon(self, d):
        a, o = ymd(d), ymd(self.open)
        return (a.year - o.year) * 12 + a.month - o.month + 1

    def _lists(self):
        rm = self.b.get('repair_map')
        self.repair_map = ([dict(sys=a, base=b, note=c) for a, b, c in P.REPAIR_MAP] if rm is None else rm)
        wh = self.b.get('warehouses')
        self.whs = [dict(name=a, mode=b) for a, b, c in P.WAREHOUSES] if wh is None else wh
        po = self.b.get('posts')
        self.posts = [dict(name=a, to=b, ext=c) for a, b, c, d in P.POSTS] if po is None else po
        # 修理类别对照
        names = [TR(m.get('sys')) for m in self.repair_map]
        self.map_code = []
        for i, m in enumerate(self.repair_map):
            s_ = TR(m.get('sys'))
            first = s_ not in names[:i]
            c = code_of(m.get('base'), MAP_TYPES)
            ok = s_ != '' and first and c > 0 and not wild(s_)
            self.map_code.append(c if ok else 0)
        self.map_names = [m.get('sys') for m in self.repair_map]
        # 仓库
        wn = [TR(w.get('name')) for w in self.whs]
        self.wh_names = [w.get('name') for w in self.whs]
        self.wh_mode = []
        for i, w in enumerate(self.whs):
            s_ = TR(w.get('name'))
            c = code_of(w.get('mode'), WH_MODES)
            ok = s_ != '' and s_ not in wn[:i] and c >= 0 and not wild(s_)
            self.wh_mode.append(max(1, c) if ok else 0)
        # 岗位
        pn = [TR(p.get('name')) for p in self.posts]
        self.post_names = [p.get('name') for p in self.posts]
        self.post_to, self.post_ext, self.post_ok = [], [], []
        for i, p in enumerate(self.posts):
            s_ = TR(p.get('name'))
            c = code_of(p.get('to'), WAGE_TO)
            e = code_of(p.get('ext'), YESNO)
            ok = s_ != '' and s_ not in pn[:i] and c >= 0 and e >= 0 and not wild(s_)
            self.post_ok.append(1 if ok else 0)
            self.post_to.append((3 if c == 0 else c) if ok else 0)
            self.post_ext.append(1 if ok and e == 1 else 0)

    # ------------------------------------------------------------------ 资金账户
    def _accounts(self):
        self.acc = []
        names = []
        for a in self.b.get('accounts', []):
            nm_ = TR(a.get('name'))
            t = code_of(a.get('type'), ACC_TYPES)
            t = 0 if nm_ == '' else (1 if t == 0 else t)
            ok = nm_ != '' and nm_ not in names and t > 0 and numok(a.get('open')) and not wild(nm_)
            names.append(nm_)
            self.acc.append(dict(name=a.get('name'), t=t, ok=1 if ok else 0, open=N(a.get('open'))))
        self.acc_names = [a['name'] for a in self.acc]

    def acc_idx(self, v):
        t = TR(v)
        if t == '':
            return 0
        i = match(self.acc_names, t)
        return i if i else -1

    # ------------------------------------------------------------------ 收支类别、行
    def _cats(self):
        cats = [dict(zip(('name', 'type', 'line', 'pl', 'ded', 'note'), c)) for c in P.CATEGORIES]
        lines = [dict(name=a, block=b) for a, b in P.LINES]
        for i, row in self.b.get('categories') or []:
            while len(cats) <= i:
                cats.append({})
            cats[i] = {**cats[i], **row}
        for i, row in self.b.get('lines') or []:
            while len(lines) <= i:
                lines.append({})
            lines[i] = {**lines[i], **row}
        self.lines = []
        ln_names = [TR(x.get('name')) for x in lines]
        for i, x in enumerate(lines):
            s_ = TR(x.get('name'))
            bc = code_of(x.get('block'), LINE_BLOCKS)
            ok = s_ != '' and s_ not in ln_names[:i] and bc >= 0 and not wild(s_)
            self.lines.append(dict(name=x.get('name'), ok=1 if ok else 0, bc=6 if bc == 0 else bc, bc_raw=bc))
        self.line_names = [x['name'] for x in self.lines]
        self.cats = []
        cn = [TR(x.get('name')) for x in cats]
        for i, x in enumerate(cats):
            s_ = TR(x.get('name'))
            ct = code_of(x.get('type'), CAT_TYPES)
            plc = code_of(x.get('pl'), PL_ITEMS) if ct == T['损益'] else 0
            line = TR(x.get('line'))

            def lm(v):
                j = match(self.line_names, v)
                return j if j and self.lines[j - 1]['ok'] == 1 else -1
            ln = 0 if s_ == '' else (max(0, lm(s_)) if line == '' else lm(line))
            dd = code_of(x.get('ded'), DEDS) if ct == T['损益'] else 0
            first = s_ not in cn[:i]
            ok = s_ != '' and first and ct > 0 and (ct != T['损益'] or plc > 0) and ln >= 0 and dd >= 0 and not wild(s_)
            self.cats.append(dict(name=x.get('name'), ct=ct, plc=plc, ln=ln, dd=dd, ok=1 if ok else 0))
        self.cat_names = [x['name'] for x in self.cats]

    def cat_idx(self, v):
        t = TR(v)
        if t == '':
            return 0
        i = match(self.cat_names, t)
        return i if i else -1

    def first_cat(self, t):
        for x in self.cats:
            if x['ct'] == t:
                return TR(x['name'])
        return ''

    def named(self, nm_, t=None):
        if match(self.cat_names, nm_):
            return nm_
        return self.first_cat(t) if t else ''

    # ------------------------------------------------------------------ 往来单位
    def _parties(self):
        self.dw = []
        names = []
        for x in self.b.get('parties', []):
            s_ = TR(x.get('name'))
            ti = code_of(x.get('type'), DW_TYPES)
            first = s_ not in names
            names.append(s_)
            ok = s_ != '' and first and ti > 0 and numok(x.get('days'), x.get('ar0'), x.get('ap0'), x.get('o0'), x.get('m0')) and not wild(s_)
            days = max(0, int(N(x.get('days')))) if isnum(x.get('days')) else self.days
            self.dw.append(dict(name=x.get('name'), ti=ti, side=1 if ti in (1, 2, 3, 6) else 2, ok=1 if ok else 0, days=days,
                                ar0=N(x.get('ar0')), ap0=N(x.get('ap0')), o0=N(x.get('o0')), m0=N(x.get('m0')), raw=x, first=first))
        self.dw_names = [x['name'] for x in self.dw]
        i = match(self.dw_names, self.skp_name)
        self.skp = i if i and self.dw[i - 1]['ok'] == 1 else 0

    def dw_idx(self, v):
        t = TR(v)
        if t == '':
            return 0
        i = match(self.dw_names, t)
        return i if i else -1

    def pv(self, p):
        return p is not None and p > 0 and self.dw[p - 1]['ok'] == 1

    def ptype(self, p):
        return self.dw[max(1, p) - 1]['ti'] if self.dw else 0

    # ------------------------------------------------------------------ 员工
    def _emps(self):
        self.yg = []
        names = []
        for x in self.b.get('employees', []):
            s_ = TR(x.get('name'))
            first = s_ not in names
            names.append(s_)
            post = TR(x.get('post'))
            pi = 0
            if post != '':
                j = match(self.post_names, post)
                pi = (j if self.post_ok[j - 1] == 1 else -1) if j else -1
            to_txt = x.get('to', (WAGE_TO[self.post_to[pi - 1] - 1] if pi > 0 else '管理费用') if s_ else '')
            ext_txt = x.get('ext', ('是' if pi > 0 and self.post_ext[pi - 1] == 1 else '否') if s_ else '')
            ext_i = 1 if TR(ext_txt) == '是' else 0
            rate_txt = x.get('rate', (self.rate if ext_i == 1 else '') if s_ else '')
            to = code_of(to_txt, WAGE_TO)
            r = rate_of(rate_txt)
            ok = (s_ != '' and first and pi >= 0 and to >= 0 and numok(x.get('base'), x.get('allow'), x.get('ssp'), x.get('ssc'), x.get('w0'))
                  and (TR(rate_txt) == '' or r != '') and not wild(s_))
            self.yg.append(dict(name=x.get('name'), post=x.get('post'), pi=pi, to_i=3 if to == 0 else to, ext=ext_i,
                                rate_u=self.rate if r == '' else r, ok=1 if ok else 0, base=N(x.get('base')), allow=N(x.get('allow')),
                                ssp=N(x.get('ssp')), ssc=N(x.get('ssc')), w0=N(x.get('w0'))))
        self.yg_names = [x['name'] for x in self.yg]

    def yg_idx(self, v):
        t = TR(v)
        if t == '':
            return 0
        i = match(self.yg_names, t)
        return i if i else -1

    def ev(self, e):
        return e is not None and e > 0 and self.yg[e - 1]['ok'] == 1

    def _qc(self):
        names = [n for n, _ in QC_ITEMS]
        self.qc = []
        for x in self.b.get('opening', []):
            it = code_of(x.get('item'), names)
            self.qc.append(dict(it=it, ok=1 if it > 0 and isnum(x.get('amt')) else 0, amt=N(x.get('amt'))))

    def _loans(self):
        self.dk = []
        ids = []
        for x in self.b.get('loans', []):
            id_ = TR(x.get('id'))
            dup = id_ in ids
            ids.append(id_)
            mi = 1 if TR(x.get('method')) == '' else code_of(x.get('method'), LOAN_METHODS)
            mo = 1 if TR(x.get('mode')) == '' else code_of(x.get('mode'), LOAN_MODES)
            P_, n_, rt = N(x.get('principal')), N(x.get('n')), N(x.get('rate')) / 12
            p = self.dw_idx(x.get('lender'))
            ok = (id_ != '' and not dup and P_ > 0 and n_ > 0 and mi > 0 and mo > 0 and numok(x.get('principal'), x.get('rate'), x.get('n'),
                  x.get('paid0')) and (p >= 0 or TR(x.get('lender')) == '') and not wild(id_))
            k = N(x.get('paid0'))
            rem0 = 0
            if ok and mo == 2:
                if mi == 1:
                    done = P_ / n_ * k if rt == 0 else cumprinc(rt, n_, P_, 1, k)
                elif mi == 2:
                    done = P_ / n_ * k
                else:
                    done = P_ if k >= n_ else 0
                rem0 = max(0, xround(P_ - done, 2))
            self.dk.append(dict(id=x.get('id'), ok=1 if ok else 0, mi=mi, mode=mo, P=P_, n=n_, rate=N(x.get('rate')), paid0=k,
                                rem0=rem0, lender=x.get('lender')))
        self.dk_ids = [x['id'] for x in self.dk]

    # ------------------------------------------------------------------ 汽修 imports
    def _block(self, rows):
        blk, prev_batch, out = 0, None, []
        for r, row in enumerate(rows):
            vals = row['v'] if isinstance(row, dict) else row
            batch = row.get('batch') if isinstance(row, dict) else None
            tot = any(gen(v) in ('合计',) or (isinstance(v, str) and len(v) == 3 and v.startswith('合计')) for v in vals[:26])
            if r == 0:
                blk = 1 if tot else 0
            else:
                if (gen(batch) != '' and gen(batch) != gen(prev_batch)) or tot:
                    blk += 1
            prev_batch = batch
            out.append(blk)
        return out

    @staticmethod
    def _vals(row):
        v = list(row['v'] if isinstance(row, dict) else row)
        return v + [None] * (26 - len(v))

    def _xs(self):
        rows = self.b.get('xs') or []
        blocks = self._block(rows)
        pos = {k: d for k, n_, al, d in XS_POS}
        for k, n_, al, d in XS_POS:
            for a in al:
                if a in XS_HEADERS:
                    pos[k] = XS_HEADERS.index(a) + 1
                    break
        self.xs = []
        for r, row in enumerate(rows):
            v = self._vals(row)
            g = lambda k: v[pos[k] - 1] if pos[k] else ''
            date = g('date')
            doc = TR(g('doc')) if isnum(date) and gen(g('doc')) != '' else ''
            self.xs.append(dict(r=r, block=blocks[r], v=v, doc=doc, date_raw=date, date=int(N(date)) if doc else None,
                                plate=TR(g('plate')) if doc else '', owner=TR(g('owner')) if doc else '', catraw=TR(g('cat')) if doc else '',
                                gzraw=TR(g('gz')) if doc else '', amt=N(g('total')) if doc else 0.0, docraw=g('doc'),
                                batch=row.get('batch') if isinstance(row, dict) else None))
        docs = [x['doc'] for x in self.xs]
        for i, x in enumerate(self.xs):
            x['first'] = (docs.index(x['doc']) + 1) if x['doc'] else None
            x['cnt'] = 1 if x['doc'] and self.xs[x['first'] - 1]['block'] == x['block'] else 0
        for i, x in enumerate(self.xs):
            x['cat'] = self.xs[x['first'] - 1]['catraw'] if x['doc'] else ''      # 修理类别：这张单第一行的
            x['pk'] = '#' + x['plate'] if x['doc'] else ''
            x['dk'] = '#' + x['doc'] if x['doc'] else ''
            x['dkc'] = x['dk'] if x['cnt'] == 1 else ''
            x['dpk'] = f"{x['pk']}|{gen(x['date'])}" if x['doc'] else ''
            x['oft'] = 1 if x['cnt'] == 1 and x['first'] == i + 1 else 0
        self._runs(self.xs, lambda y: True)
        for x in self.xs:
            # 这张单的合计（报表本在第一行按首次行加总计入的行）；录入本的本单合计显示在最后一行
            x['dtot'] = sum(y['amt'] for y in self.xs if y['dkc'] == x['dk'] and y['dkc']) if x['oft'] == 1 else None
            x['otot'] = x['brun'] if x['cnt'] == 1 and x['lst'] == 1 else None
        self.cars = self.b.get('cars') or []
        keys = []
        self.car_k, self.car_p = [], []
        for c in self.cars:
            pl = TR(c.get('plate'))
            k = '#' + pl if pl else ''
            dup = k in keys and k != ''
            keys.append(k)
            p = self.dw_idx(c.get('unit'))
            ok = pl != '' and not dup and self.pv(p)
            self.car_k.append(k)
            self.car_p.append(p if ok else 0)
        for x in self.xs:
            if not x['doc']:
                x['pa'] = 0
                continue
            g = (match(self.dw_names, x['gzraw']) or 0) if x['gzraw'] else 0
            j = match(self.car_k, x['pk'])
            car = self.car_p[j - 1] if j else 0
            o = (match(self.dw_names, x['owner']) or 0) if x['owner'] else 0
            x['pa'] = g if self.pv(g) else (car if car > 0 else (o if self.pv(o) else self.skp))
            x['g'] = g
            x['base'] = 0
            if x['cat']:
                j = match(self.map_names, x['cat'])
                x['base'] = self.map_code[j - 1] if j else 0

    def _cg(self):
        rows = self.b.get('cg') or []
        blocks = self._block(rows)
        pos = {}
        for k, n_, al, d in CG_POS:
            pos[k] = d
            for a in al:
                if a in CG_HEADERS:
                    pos[k] = CG_HEADERS.index(a) + 1
                    break
        self.cg = []
        for r, row in enumerate(rows):
            v = self._vals(row)
            g = lambda k: v[pos[k] - 1] if pos[k] else ''
            date = g('date')
            doc = TR(g('doc')) if isnum(date) and gen(g('doc')) != '' else ''
            self.cg.append(dict(r=r, block=blocks[r], v=v, doc=doc, date=int(N(date)) if doc else None, sup=TR(g('sup')) if doc else '',
                                item=gen(g('item')) if doc else '', wh=TR(g('wh')) if doc else '', qty=N(g('qty')) if doc else 0,
                                amt=xround(N(g('amt')) + N(g('freight')), 2) if doc else 0.0, docraw=g('doc')))
        docs = [x['doc'] for x in self.cg]
        for i, x in enumerate(self.cg):
            x['first'] = (docs.index(x['doc']) + 1) if x['doc'] else None
            x['cnt'] = 1 if x['doc'] and self.cg[x['first'] - 1]['block'] == x['block'] else 0
            x['p'] = (self.dw_idx(x['sup']) if x['doc'] else 0)
            if x['doc']:
                j = match(self.wh_names, x['wh'])
                x['mode_i'] = max(1, self.wh_mode[j - 1] if j else 1)
            else:
                x['mode_i'] = 0
            x['dkc'] = '#' + x['doc'] if x['cnt'] == 1 else ''
            x['oft'] = 1 if x['cnt'] == 1 and x['first'] == i + 1 else 0
            x['ok'] = 1 if x['cnt'] == 1 and self.pv(x['p']) and x['date'] >= self.open and self.mon(x['date']) <= N_MON else 0
            x['mi'] = self.mon(x['date']) if x['ok'] else 0
        for x in self.cg:
            x['okl'] = 1 if x['doc'] and self.pv(x['p']) and x['date'] >= self.open and self.mon(x['date']) <= N_MON else 0
        self._runs(self.cg, lambda y: y['okl'] == 1)
        for x in self.cg:
            x['dtot'] = (sum(y['amt'] for y in self.cg if y['dkc'] == x['dkc'] and y['ok'] == 1) if x['oft'] == 1 and x['ok'] == 1 else None)
            x['otot'] = x['brun'] if x['ok'] == 1 and x['lst'] == 1 else None

    @staticmethod
    def _runs(rows, use):
        """本批累计：这张单在这一批、到这一行为止（use 的行）的金额；接着的最后一行：下一行换了单号或换批（最后一行之后都是空行）"""
        for i, x in enumerate(rows):
            if not x['doc']:
                x['brun'], x['lst'] = 0.0, 0
                continue
            x['brun'] = sum(y['amt'] for y in rows[:i + 1] if y['doc'] == x['doc'] and y['block'] == x['block'] and use(y))
            nx = rows[i + 1] if i + 1 < len(rows) else None
            x['lst'] = 1 if nx is None or nx['doc'] != x['doc'] or nx['block'] != x['block'] else 0

    def _ll(self):
        rows = self.b.get('ll') or []
        blocks = self._block(rows)
        pos = {}
        for k, n_, al, d in LL_POS:
            pos[k] = d
            for a in al:
                if a in LL_HEADERS:
                    pos[k] = LL_HEADERS.index(a) + 1
                    break
        self.ll = []
        for r, row in enumerate(rows):
            v = self._vals(row)
            g = lambda k: v[pos[k] - 1] if pos[k] else ''
            date = g('date')
            has = gen(g('item')) != '' or N(g('cost')) != 0 or N(g('sales')) != 0
            d = int(N(date)) if isnum(date) and has else None
            x = dict(r=r, block=blocks[r], v=v, date=d, plate=TR(g('plate')) if d else '', item=gen(g('item')) if d else '',
                     qty=N(g('qty')) if d else 0, cost=xround(N(g('cost')), 2) if d else 0.0, sales=xround(N(g('sales')), 2) if d else 0.0,
                     code=gen(g('code')), date_raw=date, qty_raw=g('qty'))
            x['key'] = (d, x['plate'], x['code'], x['item'], x['qty'], x['cost']) if d else None
            self.ll.append(x)
        keys = [x['key'] for x in self.ll]
        for x in self.ll:
            x['first'] = keys.index(x['key']) + 1 if x['key'] else None
            x['cnt'] = 1 if x['key'] and self.ll[x['first'] - 1]['block'] == x['block'] else 0
            x['pk'] = '#' + x['plate'] if x['date'] else ''
            x['ok'] = 1 if x['cnt'] == 1 and x['date'] >= self.open and self.mon(x['date']) <= N_MON else 0
            x['mi'] = self.mon(x['date']) if x['ok'] else 0

    # ------------------------------------------------------------------ 维修单补充（付款方、业务类型要先有，才算得出维修单的付款方）
    def _wb_pre(self):
        self.wb = []
        sales_doc = [x['dk'] for x in self.xs]
        sales_dpk = [x['dpk'] for x in self.xs]
        for j, w in enumerate(self.b.get('wb') or [], 1):
            du = int(N(w.get('rd'))) if isnum(w.get('rd')) else 0
            plate = TR(w.get('plate'))
            pk = '#' + plate if du > 0 and plate else ''
            dk = '#' + TR(w.get('doc')) if TR(w.get('doc')) else ''
            if pk == '':
                fdate = 0
            elif dk:
                i = match(sales_doc, dk)
                fdate = self.xs[i - 1]['date'] if i else 0
            else:
                c = [x['date'] for x in self.xs if x['doc'] and x['pk'] == pk and x['date'] >= du]
                fdate = min(c) if c else 0
            if fdate == 0:
                mdoc = ''
            elif dk:
                mdoc = dk
            else:
                i = match(sales_dpk, f'{pk}|{gen(fdate)}')
                mdoc = self.xs[i - 1]['dk'] if i else ''
            xr = (match(sales_doc, mdoc) or 0) if mdoc else 0
            self.wb.append(dict(j=j, w=w, du=du, pk=pk, dk=dk, fdate=fdate, mdoc=mdoc, xr=xr))
        seen = []
        for x in self.wb:                              # 上面有同一张维修单（导入行一样）
            dup = x['xr'] > 0 and x['xr'] in seen
            seen.append(x['xr'])
            x['dup'] = dup
            x['ok'] = 1 if x['pk'] != '' and not dup else 0
            x['pkf'] = x['pk'] if x['ok'] else ''
            x['mdocf'] = x['mdoc'] if x['ok'] and x['mdoc'] else ''
            w = x['w']
            xs = self.xs[x['xr'] - 1] if x['xr'] else None
            x['payer'] = w['payer'] if w.get('payer') is not None else (TR(self.dw_names[xs['pa'] - 1]) if xs and xs['pa'] > 0 else '')
            pyr = TR(x['payer'])
            if pyr == '':
                x['pu'] = 0
            else:
                i = match(self.dw_names, pyr)
                x['pu'] = (i if self.dw[i - 1]['ok'] == 1 else -1) if i else -1

    def _xs_pay(self):
        """录入本的销售导入只算自动的付款方（pa）、业务类型（tauto）；报表本再按【维修单补充】（有效的第一行有这张单、填了付款方／业务类型）
        换：pu、tc 是报表本用的"""
        wb_doc = [x['mdocf'] for x in self.wb]
        for x in self.xs:
            if not x['doc']:
                x.update(wbr=0, pu=0, tauto=0, tauto_f=0, tc=0, ok=0, mi=0)
                continue
            x['wbr'] = match(wb_doc, x['dk']) or 0
            w = self.wb[x['wbr'] - 1] if x['wbr'] else None
            x['pu'] = w['pu'] if w and w['pu'] > 0 else x['pa']
            b = x['base']
            ins_a = x['pa'] > 0 and self.dw[x['pa'] - 1]['ti'] == 3
            x['tauto'] = (1 if ins_a else 2) if b == 1 else (4 if b == 0 else b - 1)
            ins = x['pu'] > 0 and self.dw[x['pu'] - 1]['ti'] == 3
            x['tauto_f'] = (1 if ins else 2) if b == 1 else (4 if b == 0 else b - 1)
        for x in self.wb:                              # 业务类型（淡绿＝修理类别对照；事故维修按这一行的付款方，没有就自动的）
            xs = self.xs[x['xr'] - 1] if x['xr'] else None
            w = x['w']
            if xs:
                py = x['pu'] if x['pu'] > 0 else xs['pa']
                ins = py > 0 and self.dw[py - 1]['ti'] == 3
                b = xs['base']
                x['ta'] = (1 if ins else 2) if b == 1 else (4 if b == 0 else b - 1)
            else:
                x['ta'] = 0
            x['btype'] = w['btype'] if w.get('btype') is not None else (BTYPES[max(1, x['ta']) - 1] if xs else '')
            x['tu'] = code_of(x['btype'], BTYPES)
        for x in self.xs:
            if not x['doc']:
                continue
            w = self.wb[x['wbr'] - 1] if x['wbr'] else None
            x['tc'] = w['tu'] if w and w['tu'] > 0 else x['tauto_f']
            x['ok'] = 1 if x['cnt'] == 1 and x['pa'] > 0 and x['date'] >= self.open and self.mon(x['date']) <= N_MON else 0
            x['mi'] = self.mon(x['date']) if x['ok'] else 0

    # ------------------------------------------------------------------ 资金流水
    def _zj(self):
        self.zj = []
        rows = self.b.get('cash') or []
        bal = {}                                         # running balance of each account (after the last row that touched it)
        tsum = xround(sum(a['open'] for a in self.acc if a['ok'] == 1), 2)
        sales_doc = [x['dk'] for x in self.xs]
        sales_dpk = [x['dpk'] for x in self.xs]
        loan_seen = {}
        for j, row in enumerate(rows, 1):
            c = dict(row)
            g = lambda k: c.get(k)
            content = any(TR(g(k)) != '' for k in ('date', 'memo', 'inc', 'out', 'acct', 'party', 'ref', 'peer'))
            du = int(N(g('date'))) if isnum(g('date')) else 0
            acc_i = self.acc_idx(g('acct'))
            p = self.dw_idx(g('party'))
            e = self.yg_idx(g('party'))
            inc_pos = N(g('inc')) > 0
            # 收支类别（淡绿）
            if 'cat' in c and c['cat'] is not None:
                cat = c['cat']
            elif not content:
                cat = ''
            elif TR(g('peer')) != '':
                cat = self.first_cat(T['内部调账'])
            elif e > 0 and p <= 0:
                cat = self.named('支-工资社保', T['发工资'])
            elif p > 0:
                pt = self.dw[p - 1]['ti']
                cat = {1: self.named('收-维修收入', T['收款']) if inc_pos else '',
                       2: self.named('收-维修回款', T['收款']) if inc_pos else '',
                       3: self.named('收-维修收入', T['收款']) if inc_pos else '',
                       4: '' if inc_pos else self.named('支-应付配件款', T['付款']),
                       5: '' if inc_pos else self.named('支-外修费'),
                       6: self.named('收-挂靠点位') if inc_pos else '',
                       7: self.named('收支-股东往来', T['股东']), 8: ''}.get(max(1, pt), '')
            else:
                cat = ''
            cat_i = self.cat_idx(cat)
            cat_ok = cat_i > 0 and self.cats[cat_i - 1]['ok'] == 1
            ct = self.cats[cat_i - 1]['ct'] if cat_ok else 0
            plc = self.cats[cat_i - 1]['plc'] if ct == T['损益'] else 0
            ln = max(0, self.cats[cat_i - 1]['ln']) if cat_i > 0 else 0
            dd = max(0, self.cats[cat_i - 1]['dd']) if ct == T['损益'] else 0
            kk = '#' + TR(g('ref')) if TR(g('ref')) else ''
            ok = (du >= self.open and du > 0 and self.mon(du) <= N_MON and acc_i > 0 and self.acc[acc_i - 1]['ok'] == 1 and
                  numok(g('inc'), g('out')) and (N(g('inc')) != 0 or N(g('out')) != 0) and (N(g('inc')) == 0 or N(g('out')) == 0))
            mi = self.mon(du) if ok else 0
            party_need = ct in (T['收款'], T['付款'], T['保险管理费'], T['往来款'])
            ptyped = TR(g('party')) != ''
            # 收钱没填往来单位：录入本记给散客（pua）；报表本按车牌／单号对上维修单（xo）就记给那张单的付款方（pu：按【维修单补充】换过的）
            by_ref = by_ref_a = xo = 0
            if kk and ct == T['收款'] and not ptyped:
                i = match(sales_doc, kk)
                if not i:
                    cands = [x['date'] for x in self.xs if x['doc'] and x['pk'] == kk and x['date'] <= du]
                    d1 = max(cands) if cands else 0
                    i = match(sales_dpk, f'{kk}|{gen(d1)}') if d1 > 0 else 0
                by_ref = self.xs[i - 1]['pu'] if i else 0
                by_ref_a = self.xs[i - 1]['pa'] if i else 0
                xo = i or 0
            # 没填往来单位的收款要有散客（【基础资料】①）才算（不看对上的维修单：那样一贴导入资金流水就整张重算）
            pok = (self.pv(p) or (not ptyped and self.skp > 0)) if ct == T['收款'] else self.pv(p)
            if ct == T['收款']:
                pu = p if self.pv(p) else ((by_ref if by_ref > 0 else self.skp) if not ptyped and self.skp > 0 else 0)
                pua = p if self.pv(p) else (self.skp if not ptyped and self.skp > 0 else 0)
            elif party_need:
                pu = pua = p if self.pv(p) else 0
            else:
                pu = pua = 0
            if ct in (T['借款'], T['还贷款']):
                lr = 0 if kk == '' else (match(self.dk_ids, TR(g('ref'))) or -1)
            else:
                lr = 0
            loan_ok = lr > 0 and self.dk[lr - 1]['ok'] == 1
            praw = 0 if TR(g('peer')) == '' else (match(self.acc_names, TR(g('peer'))) or -1)
            peer_ok = praw > 0 and self.acc[praw - 1]['ok'] == 1 and praw != acc_i
            net = xround(N(g('inc')) - abs(N(g('out'))), 2) if ok else 0.0
            bad = (not cat_ok or (party_need and not pok) or (TR(g('peer')) != '' and (ct != T['内部调账'] or not peer_ok)) or
                   (ct == T['还贷款'] and (not loan_ok or net > 0)) or (ct == T['借款'] and kk != '' and not loan_ok))
            eff = 0 if (not ok or ct == 0) else (0 if bad else ct)
            peer_i = praw if eff == T['内部调账'] and peer_ok else 0
            dsc = N(g('disc')) if ok and eff in (T['收款'], T['付款']) else 0.0
            outp = abs(N(g('out'))) if ok else 0.0
            # 还贷款：第几期＝开账前已还＋到这一行为止记的还贷款（类别是还贷款、有效的行）
            intr = 0.0
            if ct == T['还贷款'] and ok and lr != 0:
                loan_seen[lr] = loan_seen.get(lr, 0) + 1
            if eff == T['还贷款']:
                L_ = self.dk[lr - 1]
                kth = L_['paid0'] + loan_seen.get(lr, 0)
                rt = L_['rate'] / 12
                if L_['mi'] == 1:
                    sched = 0 if rt == 0 else ipmt(rt, kth, L_['n'], -L_['P'])
                elif L_['mi'] == 2:
                    sched = L_['P'] * rt * (1 - (kth - 1) / L_['n'])
                else:
                    sched = L_['P'] * rt
                intr = min(-net, max(0, xround(sched, 2)))
            ak = acc_i if ok else 0
            pk_ = peer_i
            bal_v = pbal_v = None
            if ak:
                prev = bal.get(ak, self.acc[ak - 1]['open'])
                bal_v = xround(prev + net, 2)
                bal[ak] = bal_v
            if pk_:
                prev = bal.get(pk_, self.acc[pk_ - 1]['open'])
                pbal_v = xround(prev - net, 2)
                bal[pk_] = pbal_v
            if ok and peer_i == 0:
                tsum = xround(tsum + net, 2)
            x = dict(j=j, row=row, content=content, du=du, acc_i=acc_i, p=p, e=e, cat=cat, cat_i=cat_i, cat_ok=cat_ok, ct=ct, plc=plc, ln=ln,
                     dd=dd, kk=kk, ok=1 if ok else 0, mi=mi, pu=pu, pua=pua, lr=lr, loan_ok=loan_ok, praw=praw, peer_ok=peer_ok, net=net, eff=eff,
                     peer_i=peer_i, dsc=dsc, outp=outp, intr=intr, bal=bal_v, pbal=pbal_v, tsum=tsum, ptyped=ptyped, xo=xo,
                     party_need=party_need, inc=N(g('inc')), acc_t=self.acc[acc_i - 1]['t'] if acc_i > 0 else 0)
            x['tot'] = tsum if content else ''
            x['sk'] = du * 100000 + SK_OFF['zj'] + j if eff in (T['收款'], T['付款']) else 0
            self.zj.append(x)

    def _ys(self):
        self.ys = []
        for j, row in enumerate(self.b.get('ys') or [], 1):
            g = row.get
            du = int(N(g('date'))) if isnum(g('date')) else 0
            ki = code_of(g('kind'), YS_KINDS)
            p = self.dw_idx(g('party'))
            cat_i = self.cat_idx(g('cat'))
            cat_ok = cat_i > 0 and self.cats[cat_i - 1]['ok'] == 1
            ctv = self.cats[max(1, cat_i) - 1]['ct'] if self.cats else 0
            plv = self.cats[max(1, cat_i) - 1]['plc'] if self.cats else 0
            ok = (du >= self.open and du > 0 and self.mon(du) <= N_MON and ki > 0 and self.pv(p) and cat_ok and ctv == T['损益'] and
                  isnum(g('amt')) and N(g('amt')) > 0)
            hamt = (1 if ki == 1 else -1) * xround(N(g('amt')), 2) if ok else 0.0
            plc = plv if cat_ok and ctv == T['损益'] else 0
            dd = max(0, self.cats[cat_i - 1]['dd']) if cat_ok and ctv == T['损益'] else 0
            kk = '#' + TR(g('ref')) if TR(g('ref')) else ''
            x = dict(j=j, row=row, du=du, ki=ki, p=p, cat_i=cat_i, cat_ok=cat_ok, ctv=ctv, plv=plv, ok=1 if ok else 0,
                     mi=self.mon(du) if ok else 0, hamt=hamt, plc=plc, dd=dd, kk=kk)
            x['sk'] = du * 100000 + SK_OFF['ys'] + j if ok else 0
            self.ys.append(x)

    def _wb_ded(self):
        """返点、施救费（类别有外勤扣减、填了车牌／单号、扣减额不是 0）：资金流水、应收应付登记每一行先找是【维修单补充】哪一行（扣减键）——
        填车牌的算这台车（维修单补充自己填的车牌）接车日期 ≤ 这一天＋DED_BEFORE 最晚的那一次（这台车这一天的第一行）；比这台车第一次接车还早的
        记负的（这台车最早接车那一行）；车牌在维修单补充没有的是 0。维修单补充（有效的行）＝车牌对上这一行的＋对上下面重复行（同一张单）的
        ＋填这张单单号的（扣减单号键＝车牌／单号｜扣减码）"""
        for x in self.zj + self.ys:
            if x in self.zj:
                on = x['eff'] == T['损益'] and x['dd'] > 0 and x['kk'] != ''
                x['dza'] = -x['net'] if on else 0.0
            else:
                on = x['ok'] == 1 and x['dd'] > 0 and x['kk'] != ''
                x['dza'] = -x['hamt'] if on else 0.0
            x['kkd'] = f"{x['kk']}|{x['dd']}" if x['dza'] != 0 else ''
        rows = self.zj + self.ys
        for x in self.wb:
            x['pkd'] = f"{x['pk']}|{gen(x['du'])}" if x['pk'] else ''
        lo = lambda t: t.lower()                       # 文字比较不分大小写（同 Excel）
        for z in rows:
            z['wk'] = 0
            if z['dza'] == 0:
                continue
            same = [w for w in self.wb if w['pk'] and lo(w['pk']) == lo(z['kk'])]
            ds = [w['du'] for w in same if w['du'] <= z['du'] + DED_BEFORE]
            if ds:
                z['wk'] = match([w['pkd'] for w in self.wb], f"{z['kk']}|{gen(max(ds))}") * 10 + z['dd']
            elif same:
                z['wk'] = -match([w['pkd'] for w in self.wb], f"{z['kk']}|{gen(min(w_['du'] for w_ in same))}")
        for x in self.wb:
            for k in (1, 2):
                x[f'rw{k}'] = sum(z['dza'] for z in rows if z['wk'] == x['j'] * 10 + k) if x['pk'] else 0.0
            x['early'] = sum(1 for z in rows if z['wk'] == -x['j']) if x['pk'] else 0
        for x in self.wb:
            if not x['ok']:
                x.update(rebs=0.0, ress=0.0)
                continue
            for key, k in (('rebs', 1), ('ress', 2)):
                v = x[f'rw{k}']
                if x['xr'] > 0:
                    v += sum(w[f'rw{k}'] for w in self.wb if w['xr'] == x['xr'] and not w['ok'])
                    v += sum(z['dza'] for z in rows if lo(z['kkd']) == lo(f"{x['mdoc']}|{k}"))
                x[key] = v
        for x in self.wb:
            w = x['w']
            j = x['j']
            x['e'] = self.yg_idx(w.get('emp'))
            e = x['e']
            x['rate'] = w['rate'] if w.get('rate') is not None else (self.yg[e - 1]['rate_u'] if e > 0 else '')
            r = rate_of(x['rate'])
            x['rate_u'] = (self.yg[e - 1]['rate_u'] if e > 0 else self.rate) if r == '' else r
            xs = self.xs[x['xr'] - 1] if x['xr'] else None
            x['otot'] = xs['dtot'] if xs else 0
            x['base'] = w['base'] if w.get('base') is not None else (xs['dtot'] if xs else '')
            x['reb'] = w['reb'] if w.get('reb') is not None else (x['rebs'] if x['ok'] else '')
            x['res'] = w['res'] if w.get('res') is not None else (x['ress'] if x['ok'] else '')
            x['pm'] = w['pm'] if w.get('pm') is not None else (x['fdate'] if x['fdate'] > 0 else '')
            pm_ok = isnum(x['pm']) and N(x['pm']) > 0
            x['pm_ok'] = pm_ok
            if x['ok'] and e > 0 and x['xr'] > 0 and numok(x['base'], x['reb'], x['res']):
                x['perf'] = xround(N(x['base']) * x['rate_u'] - N(x['reb']) - N(x['res']), 2)
            else:
                x['perf'] = ''
            x['pmi'] = self.mon(int(N(x['pm']))) if x['ok'] and e > 0 and pm_ok else 0
            x['perfu'] = x['perf'] if self.ev(e) and 1 <= x['pmi'] <= N_MON and isnum(x['perf']) else 0.0

    def _bl(self):
        self.bl = []
        for j, row in enumerate(self.b.get('bl') or [], 1):
            g = row.get
            du = int(N(g('date'))) if isnum(g('date')) else 0
            ki = code_of(g('kind'), BL_KINDS)
            p = self.dw_idx(g('sup'))
            F = N(g('amt'))
            ok = (du >= self.open and du > 0 and self.mon(du) <= N_MON and ki > 0 and isnum(g('amt')) and F != 0 and (F > 0 or ki == 5) and
                  (TR(g('sup')) == '' or self.pv(p)) and (ki != 1 or self.pv(p)))
            if ok:
                inv = [F, 0 if p > 0 else -F, F, -F, F][ki - 1]
                cost = [0, F, -F, F, -F][ki - 1]
                ap = F if p > 0 and ki in (1, 2) else 0
            else:
                inv = cost = ap = 0
            x = dict(j=j, row=row, du=du, ki=ki, p=p, F=F, ok=1 if ok else 0, mi=self.mon(du) if ok else 0, inv=inv, cost=cost, ap=ap)
            x['sk'] = du * 100000 + SK_OFF['bl'] + j if ok and p > 0 and ki in (1, 2) else 0
            self.bl.append(x)

    def _gz(self):
        self.gz = []
        for row in self.b.get('gz') or []:
            g = row.get
            du = int(N(g('month'))) if isnum(g('month')) else 0
            e = self.yg_idx(g('name'))
            Y = self.yg[e - 1] if e > 0 else None
            mraw = self.mon(du) if du > 0 else 0
            post = g('post') if g('post') is not None else (TR(Y['post']) if Y else '')
            d = lambda k: g(k) if g(k) is not None else (Y[k] if Y else '')
            base, allow, ssp, ssc = d('base'), d('allow'), d('ssp'), d('ssc')
            perf = g('perf') if g('perf') is not None else (
                sum(w['perfu'] for w in self.wb if w['e'] == e and w['pmi'] == mraw) if e > 0 else '')
            nums = numok(base, perf, allow, g('other'), g('deduct'), ssp, g('tax'), ssc)
            nums_np = numok(base, allow, g('other'), g('deduct'), ssp, g('tax'), ssc)
            kx = e * 1000 + mraw if (1 <= mraw <= N_MON and self.ev(e) and nums_np) else 0
            dup = kx > 0 and any(z['kx'] == kx for z in self.gz)
            ok = kx > 0 and numok(perf) and not dup
            post_i = match(self.post_names, TR(post)) or 0
            if e <= 0:
                to_i = 0
            elif TR(post) == TR(Y['post']):
                to_i = Y['to_i']
            elif post_i > 0:
                to_i = self.post_to[post_i - 1]
            else:
                to_i = Y['to_i']
            content = any(TR(g(k)) != '' for k in ('month', 'name', 'other', 'deduct', 'tax'))
            x = dict(row=row, du=du, e=e, mraw=mraw, post=post, base=base, allow=allow, ssp=ssp, ssc=ssc, perf=perf, nums=nums, dup=dup, kx=kx,
                     ok=1 if ok else 0, mi=mraw if ok else 0, to_i=to_i, post_i=post_i, content=content)
            if ok:
                x['gross'] = xround(N(base) + N(perf) + N(allow) + N(g('other')) - N(g('deduct')), 2)
                x['net'] = xround(x['gross'] - N(ssp) - N(g('tax')), 2)
                x['cost'] = xround(x['gross'] + N(ssc), 2)
            else:
                x['gross'] = x['net'] = x['cost'] = 0 if content else ''
            self.gz.append(x)


def ipmt(rate, per, nper, pv, fv=0, typ=0):
    pmt = -(pv * (1 + rate) ** nper + fv) * rate / ((1 + rate) ** nper - 1)
    # interest part of payment number per (ordinary annuity)
    bal = pv * (1 + rate) ** (per - 1) + pmt * ((1 + rate) ** (per - 1) - 1) / rate
    return -bal * rate


def cumprinc(rate, nper, pv, start, end):
    pmt = pv * rate / (1 - (1 + rate) ** (-nper))
    bal, tot = pv, 0.0
    for k in range(1, int(end) + 1):
        it = bal * rate
        pr = pmt - it
        bal -= pr
        if k >= start:
            tot += pr
    return tot


# ===================================================================== 问题提示（each sheet's message, same order as the entry book）
from layout118 import MON_MSG


def _chain(pairs):
    for cond, msg in pairs:
        if cond:
            return msg
    return ''


def _datechk(en, raw, du, missing=None, before=None):
    out = [(TR(raw) != '' and du == 0, DATE_BAD)]
    if missing:
        out.append((du == 0, missing))
    if before:
        out.append((du < en.open, before))
        out.append((du >= en.open and en.mon(du) > N_MON, MON_MSG))
    return out


def tips(en):
    """{sheet: [tip of each filled row]} (and the 基础资料 tips)"""
    out = {}
    # ---- 资金流水
    zt = []
    for x in en.zj:
        r = x['row']
        if not x['content']:
            zt.append('')
            continue
        acc_ok = x['acc_i'] > 0 and en.acc[x['acc_i'] - 1]['ok'] == 1
        p, e, ct = x['p'], x['e'], x['ct']
        ptyped = x['ptyped']
        party_need = x['party_need']
        cat_typed = TR(x['cat']) != ''
        peer_typed = TR(r.get('peer')) != ''
        zt.append(_chain(_datechk(en, r.get('date'), x['du'], '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】② 期初余额）') + [
            (TR(r.get('acct')) == '', '没选收支付账户'),
            (x['acc_i'] < 0, '账户不在【基础资料】② 资金账户'),
            (not acc_ok, '【基础资料】② 这个账户那一行有问题'),
            (not numok(r.get('inc'), r.get('out')), '收入、支出要填数字'),
            (N(r.get('inc')) != 0 and N(r.get('out')) != 0, '一行只填收入或支出一边'),
            (N(r.get('inc')) == 0 and N(r.get('out')) == 0, '没填金额'),
            (x['praw'] < 0, '对方账户不在【基础资料】② 资金账户'),
            (x['praw'] > 0 and x['praw'] == x['acc_i'], '对方账户跟收支付账户一样'),
            (x['praw'] > 0 and not x['peer_ok'], '对方账户那一行有问题'),
            (not cat_typed and peer_typed, '收支类别没选：填了对方账户的选「内部调账」'),
            (not cat_typed, '收支类别没选（从下拉选）'),
            (x['cat_i'] < 0, '收支类别不在【收支类别】'),
            (not x['cat_ok'], '【收支类别】这个类别那一行有问题'),
            (peer_typed and ct != T['内部调账'], '填了对方账户的，收支类别要选内部调账'),
            (party_need and ct != T['收款'] and not ptyped, '付款、保险管理费、往来款要填往来单位'),
            (party_need and ptyped and p < 0, '往来单位不在【往来单位】'),
            (party_need and ptyped and not en.pv(p), '【往来单位】这个单位那一行有问题'),
            (ct == T['收款'] and x['pu'] <= 0, '收款记给谁找不到（【基础资料】① 散客要在往来单位表）'),
            (ct == T['还贷款'] and x['kk'] == '', '还贷款要在「车牌／单号」填贷款号（【贷款台账】的）'),
            (ct == T['还贷款'] and not x['loan_ok'], '贷款号不在【贷款台账】（或那一行有问题）'),
            (ct == T['还贷款'] and x['net'] > 0, '还贷款要记在支出'),
            (ct == T['借款'] and x['kk'] != '' and not x['loan_ok'], '贷款号不在【贷款台账】（或那一行有问题）'),
            (not numok(r.get('disc')), '优惠／折让要填数字'),
            (N(r.get('disc')) != 0 and ct not in (T['收款'], T['付款']), '注意：优惠／折让只用在收款、付款（这个不算）'),
            (ct == T['收款'] and not ptyped and en.skp > 0 and x['kk'] == '', '注意：收款没填往来单位，记给散客'),
            (ct == T['保险管理费'] and en.pv(p) and en.ptype(p) != 3, '注意：保险管理费的往来单位一般是保险公司'),
            (ct == T['发工资'] and ptyped and e <= 0, '注意：发工资的对方不在【员工】（只冲应付工资合计，不算到人）'),
            (ptyped and p <= 0 and e <= 0 and not party_need and ct != T['发工资'], '注意：往来单位不在表里（这个类别不用往来单位，不算）'),
            (x['ok'] == 1 and (x['bal'] if x['bal'] is not None else 0) < -0.005 and x['acc_t'] not in (2, 3), '注意：这个账户的余额是负数'),
        ]))
    out[ZJ] = zt
    # ---- 应收应付登记
    yt = []
    for x in en.ys:
        r = x['row']
        content = any(TR(r.get(k)) != '' for k in ('date', 'kind', 'party', 'cat', 'amt', 'ref', 'memo'))
        if not content:
            yt.append('')
            continue
        yt.append(_chain(_datechk(en, r.get('date'), x['du'], '没填日期', '（开账以前的，不算：开账那天还欠的填【往来单位】期初）') + [
            (x['ki'] == 0, '没选应收／应付'), (x['ki'] < 0, '应收／应付从下拉选'),
            (TR(r.get('party')) == '', '没填往来单位'), (x['p'] < 0, '往来单位不在【往来单位】'),
            (not en.pv(x['p']), '【往来单位】这个单位那一行有问题'),
            (TR(r.get('cat')) == '', '没选收支类别'), (x['cat_i'] < 0, '收支类别不在【收支类别】'),
            (not x['cat_ok'], '【收支类别】这个类别那一行有问题'),
            (x['ctv'] != T['损益'], '这里要选损益类的类别（算利润的）'),
            (not isnum(r.get('amt')), '金额要填数字'), (N(r.get('amt')) <= 0, '金额填正数'),
            (x['ki'] == 1 and 2 <= x['plv'] <= 6, '注意：应收一般选收入类的类别（其他业务收入、营业外收支）'),
            (x['ki'] == 2 and x['plv'] == 1, '注意：应付一般选成本费用类的类别'),
            (TR(r.get('due')) != '' and not isnum(r.get('due')), '注意：到期日不是日期')]))
    out[YS] = yt
    # ---- 汽修_销售导入
    xt = []
    xs_hdr = {k: XS_HEADERS[d - 1] if d else None for k, d in ((k, XS_HEADERS.index(al[0]) + 1 if al[0] in XS_HEADERS else 0)
                                                               for k, n_, al, dd in XS_POS)}
    for x in en.xs:
        v = x['v']
        if all(TR(c) == '' for c in v) and TR(x['batch']) == '':
            xt.append('')
            continue
        tot = any(isinstance(c, str) and c.startswith('合计') for c in v)
        hdr = gen(x['docraw']) == '单号'
        doc = x['doc']
        counted = sum(y['amt'] for y in en.xs if y['dkc'] == x['dk'] and y['dkc']) if doc else 0     # 计入的那一批（都在上面）
        xt.append(_chain([
            (doc == '' and (tot or gen(x['docraw']) == '' or hdr), '（不是明细行，不计）'),
            (doc == '' and gen(x['date_raw']) == '', '注意：没有完工日期（还没完工？）先不算，完工后再导入会自动算进去'),
            (doc == '', '日期不对（不是日期），这行没算进去'),
            (x['cnt'] == 0 and x['lst'] == 1 and xround(x['brun'] - counted, 2) != 0,
             '重复（前面批次导入过，不计）；金额跟前面的不一样：单据改过的话把前面那批的这张单删掉'),
            (x['cnt'] == 0, '（重复：前面批次导入过，不计）'),
            (doc and x['date'] < en.open, '（开账以前的维修单，不算：开账那天还欠的填【往来单位】期初应收）'),
            (doc and en.mon(x['date']) > N_MON, MON_MSG),
            (x['pa'] == 0, '付款方找不到（【基础资料】① 散客要在往来单位表）'),
            (x['gzraw'] != '' and not en.pv(x['g']), '注意：挂账单位不在【往来单位】（先加上；现在按车牌、车主找，找不到算散客）'),
            (x['oft'] == 1 and x['cat'] == '', '注意：没有修理类别（按维修算）'),
            (x['oft'] == 1 and x['base'] == 0, '注意：修理类别在【基础资料】③ 没有（按维修算）'),
            (x['cnt'] == 1 and x['lst'] == 1 and xround(x['brun'], 2) == 0, '注意：这张单合计是 0')]))
    out[XS] = xt
    # ---- 汽修_采购导入
    ct_ = []
    for x in en.cg:
        v = x['v']
        if all(TR(c) == '' for c in v):
            ct_.append('')
            continue
        tot = any(isinstance(c, str) and c.startswith('合计') for c in v)
        hdr = gen(x['docraw']) == '单号'
        doc = x['doc']
        d = x['date'] or 0
        ct_.append(_chain([
            (doc == '' and (tot or gen(x['docraw']) == '' or hdr), '（不是明细行，不计）'),
            (doc == '', '日期不对，这行没算进去'),
            (x['cnt'] == 0, '（重复：前面批次导入过，不计）'),
            (d < en.open, '（开账以前的入库，不算：开账那天的库存填【期初余额】，欠的填【往来单位】期初应付）'),
            (d and en.mon(d) > N_MON, MON_MSG),
            (x['sup'] == '', '缺供应商'),
            (x['p'] < 0, '供应商不在【往来单位】（先加上，类型选供应商）'),
            (not en.pv(x['p']), '【往来单位】这个供应商那一行有问题'),
            (x['wh'] != '' and not match(en.wh_names, x['wh']), '注意：仓库不在【基础资料】⑤（按入库存算）'),
            (x['amt'] == 0, '注意：金额是 0')]))
    out[CG] = ct_
    # ---- 汽修_领料导入
    lt = []
    for x in en.ll:
        v = x['v']
        if all(TR(c) == '' for c in v):
            lt.append('')
            continue
        tot = any(isinstance(c, str) and c.startswith('合计') for c in v)
        hdr = gen(x['date_raw']) == '领料日期'
        d = x['date'] or 0
        lt.append(_chain([
            (not d and (tot or hdr or not isnum(x['qty_raw'])), '（不是明细行，不计）'),
            (not d, '日期不对，这行没算进去'),
            (x['cnt'] == 0, '（重复：前面批次导入过，不计）'),
            (d < en.open, '（开账以前的领料，不算）'),
            (d and en.mon(d) > N_MON, MON_MSG),
            (x['cost'] == 0 and x['sales'] != 0, '注意：成本是 0（系统没有成本价），这笔毛利会偏高'),
            (x['plate'] == '', '注意：没有车牌（对不上维修单）')]))
    out[LL] = lt
    # ---- 汽修_补录调整
    bt = []
    for x in en.bl:
        r = x['row']
        if not any(TR(r.get(k)) != '' for k in ('date', 'kind', 'sup', 'item', 'amt')):
            bt.append('')
            continue
        ki, F = x['ki'], x['F']
        bt.append(_chain(_datechk(en, r.get('date'), x['du'], '没填日期', '（开账以前的，不算）') + [
            (ki == 0, '没选类型'), (ki < 0, '类型只选 ' + '、'.join(BL_KINDS)),
            (not isnum(r.get('amt')), '金额要填数字'), (F == 0, '缺金额'),
            (F < 0 and ki != 5, '金额填正数（盘盈、盘亏已经分开了）'),
            (ki == 1 and TR(r.get('sup')) == '', '补录入库要填供应商（记应付）'),
            (TR(r.get('sup')) != '' and x['p'] < 0, '供应商不在【往来单位】'),
            (TR(r.get('sup')) != '' and not en.pv(x['p']), '【往来单位】这个供应商那一行有问题'),
            (ki in (3, 4, 5) and TR(r.get('reason')) == '', '注意：盘点调整最好写原因')]))
    out[BL] = bt
    # ---- 维修单补充
    wt = []
    for x in en.wb:
        w = x['w']
        if not any(TR(w.get(k)) != '' for k in ('rd', 'plate', 'doc', 'emp', 'note')):
            wt.append('')
            continue
        e = x['e']
        r_ = rate_of(x['rate']) if TR(x['rate']) != '' else ''
        pm_ok = x['pm_ok']
        wt.append(_chain(_datechk(en, w.get('rd'), x['du'], '没填接车日期') + [
            (TR(w.get('plate')) == '', '没填车牌'),
            (x['dup'], '这张维修单上面已经有一行（只算上面那行）'),
            (x['dk'] != '' and x['fdate'] == 0, '单号在【汽修_销售导入】找不到（还没导入？）'),
            (x['pu'] < 0, '付款方不在【往来单位】（或那一行有问题）'),
            (x['tu'] < 0, '业务类型只选 ' + '、'.join(BTYPES)),
            (TR(w.get('emp')) != '' and e < 0, '外勤不在【员工】'),
            (e > 0 and not en.ev(e), '【员工】这个人那一行有问题'),
            (TR(x['rate']) != '' and r_ == '', '绩效比例要填数字（5% 这样）'),
            (not numok(x['base'], x['reb'], x['res']), '产值、返点、施救费要填数字'),
            (TR(x['pm']) != '' and not pm_ok, '绩效月份要填日期'),
            (x['fdate'] == 0, '注意：这台车接车以后还没有完工的维修单（还没导入，或者还在修）'),
            (e > 0 and pm_ok and (x['pmi'] < 1 or x['pmi'] > N_MON), '注意：绩效月份在开账以前或太远（不算到工资表）'),
            (e > 0 and en.yg[e - 1]['ext'] != 1, '注意：这个人在【员工】不是外勤（照样算绩效）'),
            (isnum(x['perf']) and x['perf'] < 0, '注意：返点、施救费比绩效多（绩效是负数，会扣工资）'),
            (x['early'] > 0, f'注意：资金流水、应收应付登记有这台车接车 {DED_BEFORE} 天以前的返点、施救费（扣不到外勤绩效：接车日期对吗？）')]))
    out[WB] = wt
    # ---- 工资表
    gt = []
    for x in en.gz:
        r = x['row']
        if not x['content']:
            gt.append('')
            continue
        gt.append(_chain([
            (TR(r.get('month')) != '' and x['du'] == 0, '月份要填日期（那个月任何一天）'),
            (x['du'] == 0, '没填月份'),
            (x['mraw'] < 1, '（开账以前的月份，不算：开账那天还欠的工资填【员工】期初欠薪）'),
            (x['mraw'] > N_MON, MON_MSG),
            (TR(r.get('name')) == '', '没填姓名'), (x['e'] < 0, '姓名不在【员工】'), (not en.ev(x['e']), '【员工】这个人那一行有问题'),
            (not x['nums'], '金额要填数字'),
            (x['dup'], '这个人这个月上面已经有一行（只算上面那行）'),
            (TR(x['post']) != '' and x['post_i'] == 0, '注意：岗位不在【基础资料】⑥（按员工的工资计入算）'),
            (isnum(x['net']) and x['net'] < 0, '注意：实发是负数')]))
    out[GZ] = gt
    # ---- 贷款台账
    dkt = []
    ids = []
    for row, x in zip(en.b.get('loans') or [], en.dk):
        id_ = TR(row.get('id'))
        dup = id_ in ids and id_ != ''
        ids.append(id_)
        P_, n_ = N(row.get('principal')), N(row.get('n'))
        dkt.append(_chain([
            (id_ == '' and (TR(row.get('principal')) != '' or TR(row.get('lender')) != ''), '没填贷款号'), (id_ == '', ''),
            (wild(id_), '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'), (dup, '贷款号重复（只认上面那个）'),
            (not numok(row.get('principal'), row.get('rate'), row.get('n'), row.get('paid0')), '本金、利率、期数、已还期数要填数字'),
            (P_ <= 0, '缺本金'), (n_ <= 0, '缺期数'), (x['mi'] < 0, '还款方式只选 ' + '、'.join(LOAN_METHODS)),
            (x['mode'] < 0, '放款方式只选 ' + '、'.join(LOAN_MODES)),
            (en.dw_idx(row.get('lender')) < 0, '出借方不在【往来单位】'),
            (x['mode'] == 2 and TR(row.get('paid0')) == '', '注意：期初已有的贷款要填开账前已还期数（空着当 0）'),
            (TR(row.get('rate')) == '', '注意：年利率没填（当 0 算，没有利息）')]))
    out[DK] = dkt
    # ---- 往来单位
    dt_ = []
    names = []
    for x in en.dw:
        r = x['raw']
        nm_ = TR(r.get('name'))
        first = nm_ not in names
        names.append(nm_)
        filled = any(TR(r.get(k)) != '' for k in DW_INPUT if k != 'name')
        dt_.append(_chain([
            (nm_ == '' and filled, '没填名称'), (nm_ == '', ''), (wild(nm_), WILD_MSG), (spaced(r.get('name')), SPACE_MSG),
            (not first, '名称重复（只认上面那个）'), (x['ti'] == 0, '类型没选'), (x['ti'] < 0, '类型只选 ' + '、'.join(DW_TYPES)),
            (not numok(r.get('days'), r.get('ar0'), r.get('ap0'), r.get('o0'), r.get('m0')), '账期、期初要填数字'),
            (N(r.get('m0')) != 0 and x['ti'] != 3, '注意：期初未退管理费只有保险公司才填'),
            (N(r.get('ar0')) != 0 and N(r.get('ap0')) != 0, '注意：期初应收、应付都填了（会互相抵）')]))
    out[DW] = dt_
    # ---- 员工
    yt2 = []
    names = []
    for r, x in zip(en.b.get('employees') or [], en.yg):
        nm_ = TR(r.get('name'))
        first = nm_ not in names
        names.append(nm_)
        filled = any(TR(r.get(k)) != '' for k in YG_INPUT if k != 'name')
        to = code_of(r.get('to'), WAGE_TO) if r.get('to') is not None else 1
        yt2.append(_chain([
            (nm_ == '' and filled, '没填姓名'), (nm_ == '', ''), (wild(nm_), WILD_MSG), (spaced(r.get('name')), SPACE_MSG),
            (not first, '姓名重复（只认上面那个）'), (x['pi'] < 0, '岗位不在【基础资料】⑥'),
            (to < 0, '工资计入只选 ' + '、'.join(WAGE_TO)),
            (r.get('rate') is not None and TR(r.get('rate')) != '' and rate_of(r.get('rate')) == '', '外勤绩效比例要填数字（5% 这样）'),
            (not numok(r.get('base'), r.get('allow'), r.get('ssp'), r.get('ssc'), r.get('w0')), '工资、社保、欠薪要填数字'),
            (TR(r.get('join')) != '' and not isnum(r.get('join')), '注意：入职日期不是日期'),
            (TR(r.get('leave')) != '' and not isnum(r.get('leave')), '注意：离职日期不是日期'),
            (TR(r.get('post')) == '', '注意：没选岗位（工资算管理费用）')]))
    out[YG] = yt2
    # ---- 期初余额
    qt = []
    for r, x in zip(en.b.get('opening') or [], en.qc):
        qt.append(_chain([
            (TR(r.get('item')) == '' and (TR(r.get('amt')) != '' or TR(r.get('note')) != ''), '没选项目'), (TR(r.get('item')) == '', ''),
            (x['it'] < 0, '项目从下拉选'), (not isnum(r.get('amt')), '金额要填数字'), (N(r.get('amt')) < 0, '注意：金额是负数（一般填正数）')]))
    out[QC] = qt
    # ---- 基础资料（账户、挂账车辆；①设置、③④⑤⑥ 用默认的，不会有提示）
    jt = []
    names = []
    for r, a in zip(en.b.get('accounts') or [], en.acc):
        nm_ = TR(r.get('name'))
        first = nm_ not in names
        names.append(nm_)
        jt.append(_chain([
            (nm_ == '' and (TR(r.get('type')) != '' or TR(r.get('open')) != ''), '没填账户名称'), (nm_ == '', ''),
            (wild(nm_), WILD_MSG), (spaced(r.get('name')), SPACE_MSG), (not first, '账户名称重复（只认上面那个）'),
            (a['t'] < 0, '类型只选 ' + '、'.join(ACC_TYPES)), (not numok(r.get('open')), '期初余额要填数字'),
            (TR(r.get('type')) == '', '注意：没选类型（当对公账户算）')]))
    keys = []
    for c in en.cars:
        pl = TR(c.get('plate'))
        k = '#' + pl if pl else ''
        dup = k in keys and k != ''
        keys.append(k)
        p = en.dw_idx(c.get('unit'))
        jt.append(_chain([
            (pl == '' and TR(c.get('unit')) != '', '没填车牌'), (pl == '', ''), (dup, '车牌重复（只认上面那个）'),
            (TR(c.get('unit')) == '', '没填付款单位'), (p < 0, '付款单位不在【往来单位】'), (not en.pv(p), '【往来单位】这个单位那一行有问题')]))
    s_ = en.b.get('settings', {})
    o = s_.get('open')
    jt.append(_chain([(o is not None and not isnum(o), '开账日期要填日期'), (en.skp == 0, '没挂账的维修单记给谁：这个名称要在【往来单位】（空着＝散客）'),
                      (isnum(o) and ymd(serial(o)).day != 1, '注意：开账日期最好是月初 1 号（月度报表按整月算）')]))
    out[JC] = jt
    return out


def is_red(t):
    return bool(t) and not t.startswith('注意') and not t.startswith('（')


def counts(tp):
    """首页 ③: red and 注意 per sheet"""
    out = {}
    for sh in COUNT_SHEETS:
        lst = tp.get(sh, [])
        out[sh] = (sum(1 for t in lst if is_red(t)), sum(1 for t in lst if t.startswith('注意')))
    return out
