"""Independent Python model of the A089 books (第三版) for test89: reads the entry sheets of the merged (recalculated) workbook,
works every rule out again in plain Python (from the rules in layout89's docstring and the report book's comments, not from the
formulas) and gives the expected value of the entry book's light-green defaults / helper results and of every 底稿 column that
matters; tview89 compares them and the reports.

src = the merged workbook loaded with data_only=True (values: the inputs and what the entry book's formulas gave), fsrc = the same
file loaded with formulas (a cell whose content starts with “=” was not typed). Dates are Excel serial numbers; months mi = 年×12＋月."""
import datetime as dt
import re
from decimal import Decimal, ROUND_HALF_UP
from collections import defaultdict

import plitems89 as PI
from layout89 import *
from rbase89 import OFFS, NXD, N_PARTY, POFF

EPOCH = dt.datetime(1899, 12, 30)


# ===================================================================================== small helpers (Excel semantics)
def serial(v):
    if isinstance(v, dt.datetime):
        return (v - EPOCH).days + (v - EPOCH).seconds / 86400
    if isinstance(v, dt.date):
        return (dt.datetime(v.year, v.month, v.day) - EPOCH).days
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return v
    return None


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def isdate(v):
    return isnum(v) or isinstance(v, (dt.datetime, dt.date))


def N(v):
    return v if isnum(v) else 0


def todate(s):
    return EPOCH + dt.timedelta(days=int(s))


def date_s(y, m, d):
    """Excel DATE(y, m, d) with month / day overflow"""
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    return (dt.datetime(y, m, 1) + dt.timedelta(days=d - 1) - EPOCH).days


def eomonth(s, k=0):
    d = todate(s)
    return date_s(d.year, d.month + k + 1, 0)


def mi_of(s):
    d = todate(s)
    return d.year * 12 + d.month


def tr(v):
    """TRIM(x&"")"""
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'TRUE' if v else 'FALSE'
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if isinstance(v, dt.datetime):
        v = int(serial(v)) if serial(v) == int(serial(v)) else serial(v)
    return re.sub(' +', ' ', str(v).strip(' '))


def nk(v):
    return tr(v).replace('（', '(').replace('）', ')')


def pct(v):
    if isnum(v):
        return v / 100 if v >= 1 else v
    return 0.0


def numtxt(v):
    if isnum(v):
        return v
    s = (str(v) if v is not None else '')
    for a in ('资质', '≥', '>=', '<', '＜'):
        s = s.replace(a, '')
    s = s.split('元')[0].strip()
    try:
        return float(s)
    except ValueError:
        return 0


def rnd(x, n=2):
    """Excel ROUND (half away from zero, on the 15-digit value)"""
    if x is None:
        return 0.0
    q = Decimal(f'{x:.15g}').quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP)
    return float(q)


def code_of(text, names):
    return names.index(text) + 1 if text in names else 0


def month_in(v):
    """first day (serial) of the month typed as a date / 202611 / '2026-11' / '2026年11月' (0 when not readable)"""
    if v is None or tr(v) == '':
        return 0
    if isinstance(v, (dt.datetime, dt.date)):
        return date_s(v.year, v.month, 1)
    if isnum(v):
        if 190001 <= v <= 299912:
            return date_s(int(v // 100), int(v % 100), 1)
        if v > 20000:
            d = todate(int(v))
            return date_s(d.year, d.month, 1)
        return 0
    s = tr(v).replace('年', '-').replace('月', '').replace('/', '-').replace('.', '-')
    parts = [p for p in s.split('-') if p]
    try:
        y, m = int(parts[0]), int(parts[1])
        if 1900 <= y <= 2999 and 1 <= m <= 12:
            return date_s(y, m, 1)
    except (ValueError, IndexError):
        pass
    return 0


class Lst:
    """a local list: names (trimmed), position by name (first occurrence, 1-based), 0 when blank or missing"""
    def __init__(self, names):
        self.names = names
        self.pos = {}
        for i, n in enumerate(names, 1):
            if n != '' and n.lower() not in self.pos:
                self.pos[n.lower()] = i

    def idx(self, x):
        return 0 if x == '' else self.pos.get(x.lower(), 0)

    def first(self, i):
        n = self.names[i - 1]
        return 1 if n != '' and self.idx(n) == i else 0


# ===================================================================================== the model
class Model:
    def __init__(self, src, view, fsrc=None):
        self.src = src
        self.fsrc = fsrc
        self.view = view
        self.read_lists()
        self.settings()

    def cell(self, sheet, col, row):
        return self.src[sheet][f'{col}{row}'].value

    def typed(self, sheet, col, row):
        """the typed value of a cell (None when the cell holds a formula — a default — or is empty)"""
        if self.fsrc is None:
            return self.cell(sheet, col, row)
        v = self.fsrc[sheet][f'{col}{row}'].value
        if isinstance(v, str) and v.startswith('='):
            return None
        if v is not None and hasattr(v, 'text'):
            return None
        return v

    # ------------------------------------------------------------------------------------------------- lists
    def read_lists(self):
        c = self.cell
        self.acc = [dict(name=tr(c(JC, ACCc['name'], r)), open=N(c(JC, ACCc['open'], r))) for r in range(JR0, ACC1 + 1)]
        self.L_acc = Lst([a['name'] for a in self.acc])
        self.cat = [dict(name=tr(c(JC, CATc['name'], r)), ct=code_of(tr(c(JC, CATc['type'], r)), CAT_TYPES),
                         pli=code_of(tr(c(JC, CATc['item'], r)), PL_ITEMS)) for r in range(JR0, CAT1 + 1)]
        self.L_cat = Lst([a['name'] for a in self.cat])
        self.js = []
        for r in range(JS_R0, JS1 + 1):
            g = lambda k: c(KH, JSc[k], r)
            w, k_ = tr(g('who')), tr(g('gkr'))
            self.js.append(dict(name=tr(g('name')), who=2 if w == '商业' else (3 if w == '业务员' else 1),
                                gkr=2 if k_ == '当月发' else (3 if k_ == '不发' else 1), days=N(g('days'))))
        self.L_js = Lst([a['name'] for a in self.js])
        # names of 客户、商业、人员 first (the 往来单位 list leaves them out)
        kh_names = [tr(c(KH, KHc['name'], r)) for r in range(KH_R0, KH1 + 1)]
        sy_names = [tr(c(SY, SYc['name'], r)) for r in range(SY_R0, SY1 + 1)]
        ry_names = [tr(c(RY, RYc['name'], r)) for r in range(RY_R0, RY1 + 1)]
        known = {x.lower() for x in kh_names + sy_names + ry_names if x}
        depts = {tr(c(RY, RYc['dept'], r)) for r in range(RY_R0, RY1 + 1)} - {''}      # 事业部 = 人员登记 C
        wl, seen = [], set()
        srcs = [(GJ, GJc['sup'], GJ_R0, N_GJ), (SP, SPc['sup'], SP_R0, N_SP), (ZJ, ZJc['obj'], ZJ_R0, N_ZJ),
                (QY, QYc['obj'], QY_R0, N_QY), (TZ, TZc['obj'], TZ_R0, N_TZ), (SY, SYc['full'], SY_R0, N_SY)]
        for sh, col_, r0, n in srcs:
            for i in range(n):
                v = c(sh, col_, r0 + i)
                if sh == SY and tr(c(SY, SYc['type'], r0 + i)) != '厂家直发':
                    v = ''
                if sh == QY and tr(c(QY, QYc['item'], r0 + i)) == '应付高开提成' and tr(v) in depts:
                    v = ''
                raw, key = tr(v), nk(v)
                if key == '' or raw.lower() in known or key.lower() in seen:
                    continue
                seen.add(key.lower())
                wl.append(key)
        assert len(wl) <= N_WL, len(wl)
        self.L_wl = Lst(wl + [''] * (N_WL - len(wl)))
        self.sy = []
        for r in range(SY_R0, SY1 + 1):
            g = lambda k: c(SY, SYc[k], r)
            tp = code_of(tr(g('type')), SY_TYPES)
            b1t = tr(g('b1'))
            ehi = numtxt(g('e_hi'))
            self.sy.append(dict(name=tr(g('name')), full=tr(g('full')), type=tp,
                                sup=self.L_wl.idx(nk(g('full'))) if tp == ST['厂家直发'] and tr(g('full')) else 0,
                                r1=pct(g('r1')), b1=3 if '提款' in b1t else (2 if '进货' in b1t else 1), r2=pct(g('r2')),
                                r3a=pct(g('r3a')), t3=g('t3') if isnum(g('t3')) else 0, r3b=pct(g('r3b')), paper=numtxt(g('paper')),
                                s_noinv=pct(g('s_noinv')), s_inv=pct(g('s_inv')), s_exp=1 if ehi > 0 else 3, e_hi=ehi,
                                e_mid=numtxt(g('e_mid')), e_half=pct(g('e_half')), b3=2 if '底价' in tr(g('b3')) else 1))
        self.L_sy = Lst([a['name'] for a in self.sy])
        self.sp = []
        for r in range(SP_R0, SP1 + 1):
            g = lambda k: c(SP, SPc[k], r)
            self.sp.append(dict(name=tr(g('name')), sup_t=tr(g('sup')), sup=self.L_wl.idx(nk(g('sup'))) if tr(g('sup')) else 0,
                                cost=N(g('cost')), dj=N(g('dj')), gh=N(g('gh'))))
        self.L_sp = Lst([a['name'] for a in self.sp])
        self.ry = []
        depts = []
        for r in range(RY_R0, RY1 + 1):
            g = lambda k: c(RY, RYc[k], r)
            d = tr(g('dept'))
            if d and d not in depts:
                depts.append(d)
            self.ry.append(dict(name=tr(g('name')), code=tr(g('code')), dept_t=d, rtype=code_of(tr(g('rtype')), RY_TYPES),
                                rule=tr(g('rule'))))
        self.L_dept = Lst(depts + [''] * (N_RY - len(depts)))
        for p in self.ry:
            p['dept'] = self.L_dept.idx(p['dept_t'])
        self.L_ry = Lst([a['name'] for a in self.ry])
        self.L_rycode = Lst([a['code'] for a in self.ry])
        self.kh = []
        for r in range(KH_R0, KH1 + 1):
            g = lambda k: c(KH, KHc[k], r)
            js = self.L_js.idx(tr(g('settle')))
            days = g('days')
            self.kh.append(dict(name=tr(g('name')), region=tr(g('region')), sp_t=tr(g('sp')), sp=self.person(tr(g('sp'))),
                                biz=self.L_sy.idx(tr(g('biz'))), js=js,
                                days=days if isnum(days) else (self.js[js - 1]['days'] if js else 0)))
        self.L_kh = Lst([a['name'] for a in self.kh])
        self.jg = []
        for r in range(JG_R0, JG1 + 1):
            g = lambda k: c(JG, JGc[k], r)
            d = int(serial(g('date'))) if isdate(g('date')) else 0
            self.jg.append(dict(d=d, p=self.L_sp.idx(tr(g('prod'))), cost=g('cost'), dj=g('dj'), gh=g('gh')))

    def person(self, x):
        if x == '':
            return 0
        return self.L_ry.idx(x) or self.L_rycode.idx(x)

    def obj_pid(self, x):
        if x == '':
            return 0
        j = self.L_kh.idx(x)
        if j:
            return PIDM + j
        j = self.L_sy.idx(x)
        if j:
            return 2 * PIDM + j
        j = self.person(x)
        if j:
            return 3 * PIDM + j
        j = self.L_wl.idx(nk(x))
        return 4 * PIDM + j if j else 0

    @staticmethod
    def prow(pid):
        if pid <= 0:
            return 0
        t, j = divmod(pid, PIDM)
        return POFF[t] + j

    def price_at(self, field, p, d):
        """the latest 价格调整 row with that price and 起用日期 ≤ d (the same day twice: the lower row), else 商品登记"""
        if p <= 0:
            return 0
        best = None
        for j in self.jg:
            if j['p'] == p and j['d'] and isnum(j[field]) and j['d'] <= d:
                if best is None or j['d'] >= best['d']:
                    best = j
        return best[field] if best else self.sp[p - 1][field]

    # ------------------------------------------------------------------------------------------------- settings
    def settings(self):
        o = self.cell(JC, 'B', SET['open'])
        self.open = int(serial(o)) if isdate(o) else date_s(2026, 1, 1)
        self.open_has = 1 if isdate(o) else 0
        self.open_mi = mi_of(self.open)
        a = self.cell(JC, 'B', SET['asof'])
        self.asof_r = int(serial(a)) if isdate(a) else None

    def set_view(self):
        """after the rows are worked out (报_最后日 needs every parsed date)"""
        y, m, lo, hi = self.view
        last = max([self.open] + [r['d'] for r in self.xd if r['d']] + [r['d'] for r in self.gd if r['d']]
                   + [r['d'] for r in self.zd if r['d']])
        self.last = last
        self.asof = self.asof_r if self.asof_r else last
        ay = todate(self.asof).year
        self.y = int(y) if (isnum(y) and 2000 <= y <= 2100) else ay
        self.m = int(m) if (isnum(m) and 1 <= m <= 12) else (todate(self.asof).month if self.y == ay else 12)
        self.sel_mi = self.y * 12 + self.m
        self.sel_k = self.sel_mi - self.open_mi
        self.mend = date_s(self.y, self.m + 1, 0)
        self.mstart0 = date_s(self.y, self.m, 0)
        self.ystart0 = date_s(self.y, 1, 0)
        self.ypoint = max(self.ystart0, self.open - 1)
        self.q_hi = int(serial(hi)) if hi is not None else self.asof
        self.q_lo = max(self.open, int(serial(lo)) if lo is not None else date_s(todate(self.q_hi).year, 1, 1))
        self.q_lo0 = self.q_lo - 1

    # ================================================================================================= 采购录入 → 购进底稿
    def calc_gd(self):
        c = self.cell
        out = []
        for i in range(1, N_GJ + 1):
            er = GJ_R0 + i - 1
            g = lambda k: c(GJ, GJc[k], er)
            r = dict(i=i, er=er)
            date_r, idate_r = g('date'), g('idate')
            sup_t, prod_t, biz_t = tr(g('sup')), tr(g('prod')), tr(g('biz'))
            qty_r, price_r, amt_r, disc_r = g('qty'), g('price'), g('amt'), g('disc')
            grp_r = N(c(GJ, GJH['grp'], er))
            has = 1 if (tr(date_r) != '' or sup_t or prod_t or tr(qty_r) != '' or tr(amt_r) != '') else 0
            d = int(serial(date_r)) if isdate(date_r) else 0
            mi = mi_of(d) if d else 0
            k = mi - self.open_mi if d else -1
            idd = int(serial(idate_r)) if isdate(idate_r) else 0
            idu = max(idd, d) if idd else 0
            ik = mi_of(idu) - self.open_mi if idu else -1
            pre = 1 if (d and d < self.open) else 0
            sup = self.L_wl.idx(nk(sup_t)) if sup_t else 0
            p = self.L_sp.idx(prod_t)
            biz = self.L_sy.idx(biz_t)
            bt = self.sy[biz - 1]['type'] if biz else 0
            q = qty_r if isnum(qty_r) else 0
            cstd = self.price_at('cost', p, d)
            price = price_r if isnum(price_r) else cstd
            amt = amt_r if isnum(amt_r) else rnd(q * price)
            notnum = lambda x: tr(x) != '' and not isdate(x)
            err = 0
            if has:
                for cond, code_ in ((d == 0, 1), (sup_t == '', 2), (p == 0, 3), (biz == 0, 4),
                                    (bt == ST['厂家直发'] and pre == 0, 5), (not isnum(qty_r), 6),
                                    (notnum(price_r) or notnum(amt_r) or notnum(disc_r), 7),
                                    (pre == 0 and (k < 0 or k >= NM), 8), (notnum(idate_r), 9), (sup == 0 and sup_t != '', 10)):
                    if cond:
                        err = code_
                        break
            st = 1 if (has and err == 0) else 0
            r.update(has=has, d=d, mi=mi, k=k, id=idd, idu=idu, ik=ik, pre=pre, sup=sup, p=p, biz=biz, bt=bt, q=q, price=price,
                     amt=amt, disc_r=disc_r, grp=(grp_r if grp_r > 0 else er) if st else 0, err=err, st=st)
            r['bal'] = 1 if (st and pre == 0) else 0
            r['trk'] = 1 if (st and bt in (ST['过票商业'], ST['自营']) and (pre == 0 or idd >= self.open)) else 0
            r['tr'] = 1 if (r['trk'] and idd > 0 and 0 <= ik < NM) else 0
            r['bp'] = biz * 1000 + p if r['tr'] else 0
            warn = 0
            if has and err == 0:
                spsup = self.sp[p - 1]['sup'] if p else 0
                for cond, code_ in ((pre == 1, 1), (p and spsup > 0 and spsup != sup, 2), (idd == 0, 3), (idd < d, 4)):
                    if cond:
                        warn = code_
                        break
            r['warn'] = warn
            out.append(r)
        # 折算 of an invoice spread over its rows by 金额
        gamt, gdisc = defaultdict(float), defaultdict(float)
        for r in out:
            if r['st']:
                gamt[r['grp']] += r['amt']
                gdisc[r['grp']] += N(r['disc_r'])
        for r in out:
            if r['st']:
                ga = gamt[r['grp']]
                r['disc'] = N(r['disc_r']) if ga == 0 else rnd(gdisc[r['grp']] * r['amt'] / ga)
                r['net'] = r['amt'] - r['disc']
            else:
                r['disc'] = N(r['disc_r'])
                r['net'] = 0
        self.gd = out

    # ================================================================================================= 资金录入 → 资金底稿
    def calc_zd(self):
        c = self.cell
        out = []
        for i in range(1, N_ZJ + 1):
            er = ZJ_R0 + i - 1
            g = lambda k: c(ZJ, ZJc[k], er)
            date_r, inc_r, out_r = g('date'), g('inc'), g('out')
            acct_t, cat_t, peer_t, obj_t = tr(g('acct')), tr(g('cat')), tr(g('peer')), tr(g('obj'))
            has = 1 if (tr(date_r) != '' or acct_t or tr(inc_r) != '' or tr(out_r) != '' or cat_t) else 0
            d = int(serial(date_r)) if isdate(date_r) else 0
            mi = mi_of(d) if d else 0
            pre = 1 if (d and d < self.open) else 0
            acct = self.L_acc.idx(acct_t)
            cat = self.L_cat.idx(cat_t)
            ct = self.cat[cat - 1]['ct'] if cat else 0
            pl = self.cat[cat - 1]['pli'] if cat else 0
            if ct == CT['费用']:
                pli = pl if pl > len(PL_INC_ITEMS) else PL_DEF[CT['费用']]
            elif ct == CT['其他收入']:
                pli = pl if 1 <= pl <= len(PL_INC_ITEMS) else PL_DEF[CT['其他收入']]
            else:
                pli = 0
            opid = self.obj_pid(obj_t)
            peer = self.L_acc.idx(peer_t)
            inc = inc_r if isnum(inc_r) else 0
            outv = out_r if isnum(out_r) else 0
            net = inc - outv
            notnum = lambda x: tr(x) != '' and not isdate(x)
            err = 0
            if has:
                for cond, code_ in ((d == 0, 1), (acct == 0, 2), (tr(inc_r) != '' and tr(out_r) != '', 3),
                                    (notnum(inc_r) or notnum(out_r), 4), (tr(inc_r) == '' and tr(out_r) == '', 5)):
                    if cond:
                        err = code_
                        break
            st = 1 if (has and err == 0) else 0
            ok = 1 if (st and pre == 0) else 0
            pc = 0
            if st:
                allowed = CT_OBJ.get(ct)
                if ct == 0:
                    pc = 1
                elif ct in CT_NEEDOBJ and obj_t == '':
                    pc = 2
                elif obj_t != '' and opid == 0 and ct != CT['内部转账']:
                    pc = 3
                elif opid > 0 and allowed is not None and opid // PIDM not in allowed:
                    pc = 4
                elif ct == CT['内部转账'] and (peer == 0 or peer == acct):
                    pc = 5
            cls = 0 if not ok else (99 if pc else ct)
            dims = dict(tf=-net if cls in (CT['收货款'], CT['付货款']) else 0, ff=net if cls == CT['付商业费用'] else 0,
                        w1f=net if cls == CT['发高开提成'] else 0, w2f=net if cls == CT['发工资'] else 0,
                        hf=net if cls == CT['付返利红包'] else 0, duf=-net if cls == CT['上游保证金'] else 0,
                        ddf=net if cls == CT['下游保证金'] else 0, of=-net if cls == CT['往来款'] else 0,
                        lf=net if cls == CT['借款'] else 0, eqf=net if cls == CT['股东往来'] else 0,
                        plx=-net if cls == CT['费用'] else (net if cls == CT['其他收入'] else 0),
                        poolx=net if cls == CT['收货款'] else 0, pend=-net if cls == 99 else 0)
            warn = 0
            if has and err == 0:
                if pre:
                    warn = 1
                elif ct == CT['费用'] and (pl if cat else 0) <= len(PL_INC_ITEMS):
                    warn = 2
                elif ct == CT['其他收入'] and not (1 <= (pl if cat else 0) <= len(PL_INC_ITEMS)):
                    warn = 3
            r = dict(i=i, er=er, d=d, mi=mi, pre=pre, acct=acct, cat=cat, ct=ct, pli=pli, opid=opid, prow=self.prow(opid), peer=peer,
                     dept=self.ry[opid % PIDM - 1]['dept'] if opid // PIDM == 3 else 0, inc=inc, out=outv, net=net, err=err,
                     pc=pc, warn=warn, st=st, ok=ok, cls=cls, peer_t2=peer if cls == CT['内部转账'] else 0, **dims)
            out.append(r)
        self.zd = out

    # ================================================================================================= 期初 (库存、余额)、工资、红包、调整、费用单
    def calc_small(self):
        c = self.cell
        # ---- 期初库存: 实时自动库存 blocks
        self.qk = []
        for b in range(1, N_KCB + 1):
            C = kc_cols(b)
            hdr = tr(c(KC, C['biz'], KC_HR))
            for i in range(N_KC):
                er = KC_R0 + i
                bt_ = tr(c(KC, C['biz'], er)) or hdr
                prod_t = tr(c(KC, C['prod'], er))
                qr = c(KC, C['q0'], er)
                has = 1 if (prod_t and tr(qr) != '') else 0
                biz = self.L_sy.idx(bt_)
                bt = self.sy[biz - 1]['type'] if biz else 0
                p = self.L_sp.idx(prod_t)
                q = qr if isnum(qr) else 0
                price = self.price_at('cost', p, self.open)
                err = 0
                if has:
                    if biz == 0 or bt not in (ST['过票商业'], ST['自营']):
                        err = 1
                    elif p == 0:
                        err = 2
                    elif not isnum(qr):
                        err = 3
                ok = 1 if (has and not err) else 0
                self.qk.append(dict(biz=biz, p=p, q=q, price=price, amt=rnd(q * price), err=err, ok=ok,
                                    bp=biz * 1000 + p if ok else 0))
        # ---- 期初余额 (items other than 应收账款; that one is in 销售底稿 block 1)
        item_dim = {QI['预付货款']: ('t', 1), QI['应付货款']: ('t', -1), QI['应收保证金']: ('du', 1), QI['应付保证金']: ('dd', 1),
                    QI['其他应收']: ('o', 1), QI['其他应付']: ('o', -1), QI['借款']: ('l', 1), QI['应付商业费用']: ('f', 1),
                    QI['应付高开提成']: ('w1', 1), QI['应付工资']: ('w2', 1), QI['应返红包']: ('h', 1), QI['库存商品（无数量）']: ('inv', 1)}
        need = {QI[x] for x in ('应收账款', '预付货款', '应付货款', '应收保证金', '应付保证金', '借款', '应付商业费用', '库存商品（无数量）')}
        self.qy = []
        for i in range(N_QY):
            er = QY_R0 + i
            item_t, obj_t, amt_r = tr(c(QY, QYc['item'], er)), tr(c(QY, QYc['obj'], er)), c(QY, QYc['amt'], er)
            has = 1 if (item_t or obj_t or tr(amt_r) != '') else 0
            it = code_of(item_t, QY_ITEMS)
            opid = self.obj_pid(obj_t)
            odept = self.L_dept.idx(obj_t) if (opid == 0 and obj_t) else 0
            amt = amt_r if isnum(amt_r) else 0
            err = 0
            if has:
                allowed = QY_OBJ.get(it, [])
                for cond, code_ in ((it == 0, 1), (obj_t != '' and opid == 0 and not (it == QI['应付高开提成'] and odept > 0), 2),
                                    (opid > 0 and opid // PIDM not in allowed, 3), (not isnum(amt_r), 4),
                                    (it in need and opid == 0, 5)):
                    if cond:
                        err = code_
                        break
            ok = 1 if (has and not err) else 0
            r = dict(it=it, opid=opid, odept=odept, amt=amt, err=err, ok=ok, prow=self.prow(opid) if ok else 0)
            for dn in ('t', 'du', 'dd', 'o', 'l', 'f', 'w1', 'w2', 'h', 'inv'):
                r[dn] = 0
            if ok and it in item_dim:
                dn, s = item_dim[it]
                r[dn] = s * amt
            self.qy.append(r)
        # ---- 后勤工资费用
        self.gz = []
        keys_seen = set()
        for i in range(1, N_GZ + 1):
            er = GZ_R0 + i - 1
            g = lambda k: c(GZ, GZc[k], er)
            name_t = tr(g('name'))
            has = 1 if (tr(g('month')) != '' or name_t or tr(g('base')) != '' or tr(g('bonus')) != '') else 0
            m = month_in(g('month'))
            mend = eomonth(m) if m else 0
            mi = mi_of(m) if m else 0
            ry = self.person(name_t)
            v = {k: (g(k) if isnum(g(k)) else 0) for k in ('base', 'sen', 'bonus', 'travel', 'ins1', 'ins2', 'ins3', 'ins4', 'oded')}
            gross = v['base'] + v['sen'] + v['bonus'] + v['travel']
            ins = v['ins1'] + v['ins2'] + v['ins3'] + v['ins4']
            pay = gross - ins - v['oded']
            key = ry * 10000 + mi - 24000 if (mi and ry) else 0
            err = 0
            if has:
                bad = any(tr(g(k)) != '' and not isnum(g(k)) for k in v)
                for cond, code_ in ((m == 0, 1), (ry == 0, 2), (bad, 3), (mend < self.open, 4), (key in keys_seen, 5)):
                    if cond:
                        err = code_
                        break
            keys_seen.add(key)
            ok = 1 if (has and not err) else 0
            self.gz.append(dict(i=i, m=m, mend=mend, mi=mi, ry=ry, gross=gross, ins=ins, pay=pay, exp=pay, err=err, ok=ok,
                                pid=3 * PIDM + ry if ok else 0, prow=self.prow(3 * PIDM + ry) if ok else 0, **v))
        # ---- 直营红包费用
        self.hb = []
        for i in range(1, N_HB + 1):
            er = HB_R0 + i - 1
            g = lambda k: c(HB, HBc[k], er)
            cus_t = tr(g('cus'))
            has = 1 if (cus_t or tr(g('amt')) != '' or tr(g('unit')) != '') else 0
            m = month_in(g('month'))
            mend = eomonth(m) if m else 0
            cus = self.L_kh.idx(cus_t)
            p = self.L_sp.idx(tr(g('prod')))
            qty_r, unit_r, amt_r = g('qty'), g('unit'), g('amt')
            amt = amt_r if isnum(amt_r) else (rnd(qty_r * unit_r) if (isnum(qty_r) and isnum(unit_r)) else 0)
            err = 0
            if has:
                bad = any(tr(x) != '' and not isnum(x) for x in (qty_r, unit_r, amt_r))
                for cond, code_ in ((m == 0, 1), (cus == 0, 2), (bad, 3),
                                    (not isnum(amt_r) and not (isnum(qty_r) and isnum(unit_r)), 4), (mend < self.open, 5)):
                    if cond:
                        err = code_
                        break
            ok = 1 if (has and not err) else 0
            sp = self.kh[cus - 1]['sp'] if cus else 0
            self.hb.append(dict(i=i, m=m, mend=mend, mi=mi_of(m) if m else 0, cus=cus, p=p, amt=amt, err=err, ok=ok,
                                pid=PIDM + cus if ok else 0, prow=self.prow(PIDM + cus) if ok else 0, sp=sp,
                                dept=self.ry[sp - 1]['dept'] if sp else 0))
        # ---- 往来调整
        eff = {TT['客户折让']: ('t', -1, 1), TT['坏账核销']: ('t', -1, 1), TT['业务员扣款']: ('w1', -1, 0),
               TT['业务员补发']: ('w1', 1, 0), TT['商业费用调整']: ('f', 1, 0), TT['厂家返利']: ('t', 1, 0)}
        self.tz = []
        for i in range(1, N_TZ + 1):
            er = TZ_R0 + i - 1
            g = lambda k: c(TZ, TZc[k], er)
            obj_t, at_t, amt_r = tr(g('obj')), tr(g('atype')), g('amt')
            has = 1 if (tr(g('date')) != '' or obj_t or at_t or tr(amt_r) != '') else 0
            d = int(serial(g('date'))) if isdate(g('date')) else 0
            at = code_of(at_t, TZ_TYPES)
            opid = self.obj_pid(obj_t)
            amt = amt_r if isnum(amt_r) else 0
            err = 0
            if has:
                for cond, code_ in ((d == 0, 1), (opid == 0, 2), (at == 0, 3),
                                    (at and opid // PIDM not in TZ_OBJ.get(at, []), 4), (not isnum(amt_r), 5), (d < self.open, 6)):
                    if cond:
                        err = code_
                        break
            ok = 1 if (has and not err) else 0
            r = dict(i=i, d=d, mi=mi_of(d) if d else 0, at=at, opid=opid, amt=amt, err=err, ok=ok,
                     prow=self.prow(opid) if ok else 0, t=0, w1=0, f=0, credit=0)
            if ok and at in eff:
                dn, s, cr = eff[at]
                r[dn] = s * amt
                r['credit'] = amt if cr else 0
            self.tz.append(r)
        # ---- 商业费用 (费用单)
        self.fy = []
        for i in range(1, N_FY + 1):
            er = FY_R0 + i - 1
            g = lambda k: c(FY, FYc[k], er)
            has = 1 if any(tr(g(k)) != '' for k in FY_FEES) else 0
            m = month_in(g('month'))
            k = mi_of(m) - self.open_mi if m else -1
            biz = self.L_sy.idx(tr(g('biz')))
            v = {f: (g(f) if isnum(g(f)) else 0) for f in FY_FEES}
            err = 0
            if has:
                bad = any(tr(g(f)) != '' and not isnum(g(f)) for f in FY_FEES)
                for cond, code_ in ((m == 0, 1), (biz == 0, 2), (bad, 3), (k < 0 or k >= NM, 4)):
                    if cond:
                        err = code_
                        break
            ok = 1 if (has and not err) else 0
            self.fy.append(dict(biz=biz, k=k, ok=ok, err=err, bk=biz * 1000 + k if ok else -1, tot=sum(v.values()), **v))

    # ================================================================================================= 销售底稿 (期初应收＋销售录入)
    def calc_xd_base(self):
        c = self.cell
        out = []
        for i in range(1, NXD + 1):
            blk1 = i <= N_QY
            r = dict(i=i, blk=1 if blk1 else 2)
            if blk1:
                er = QY_R0 + i - 1
                isar = tr(c(QY, QYc['item'], er)) == '应收账款'
                date_r = self.open - 1 if isar else None
                cus_t = tr(c(QY, QYc['obj'], er)) if isar else ''
                amt_r = c(QY, QYc['amt'], er) if isar else None
                if amt_r is not None and tr(amt_r) == '':
                    amt_r = None
                biz_t = sp_t = prod_t = settle_t = inv_t = invno = ''
                qty_r = price_r = days_r = exp_r = dj_r = None
            else:
                er = XS_R0 + i - N_QY - 1
                g = lambda k: c(XS, XSc[k], er)
                nz = lambda v: None if tr(v) == '' else v
                date_r, biz_t, cus_t, sp_t, prod_t = nz(g('date')), tr(g('biz')), tr(g('cus')), tr(g('sp')), tr(g('prod'))
                qty_r, price_r, amt_r, settle_t = nz(g('qty')), nz(g('price')), nz(g('amt')), tr(g('settle'))
                days_r, inv_t, invno, exp_r, dj_r = nz(g('days')), tr(g('inv')), tr(g('invno')), nz(g('exp')), nz(g('dj'))
            r['src'] = er
            has = 1 if (date_r is not None or biz_t or cus_t or prod_t or qty_r is not None or amt_r is not None) else 0
            d = int(serial(date_r)) if isdate(date_r) else 0
            mi = mi_of(d) if d else 0
            k = mi - self.open_mi if d else -1
            biz = self.L_sy.idx(biz_t)
            bt = self.sy[biz - 1]['type'] if biz else 0
            cus = self.L_kh.idx(cus_t)
            pid0 = self.obj_pid(cus_t) if blk1 else (PIDM + cus if cus else 0)
            spx = self.person(sp_t)
            sp = spx if sp_t else (self.kh[cus - 1]['sp'] if cus else 0)
            rt = self.ry[sp - 1]['rtype'] if (not blk1 and sp) else 0
            p = self.L_sp.idx(prod_t)
            q = qty_r if isnum(qty_r) else 0
            gh = self.price_at('gh', p, d)
            price = price_r if isnum(price_r) else gh
            notnum = lambda x: x is not None and not isdate(x)
            errs = [(d == 0, 1), (not blk1 and d < self.open, 2), (not blk1 and (k < 0 or k >= NM), 3), (not blk1 and biz == 0, 4),
                    (not blk1 and cus == 0, 5), (blk1 and pid0 == 0, 10), (blk1 and pid0 > 0 and pid0 // PIDM == 4, 10),
                    (not blk1 and p == 0, 6), (not blk1 and not isnum(qty_r), 7),
                    (notnum(price_r) or notnum(amt_r) or notnum(dj_r) or notnum(exp_r) or notnum(qty_r), 8),
                    (sp_t != '' and spx == 0, 9), (blk1 and not isnum(amt_r), 11)]
            err = 0
            if has:
                for cond, code_ in errs:
                    if cond:
                        err = code_
                        break
            ok = 1 if (has and err == 0) else 0
            amt = 0 if not ok else (amt_r if isnum(amt_r) else rnd(q * price))
            djp = dj_r if isnum(dj_r) else self.price_at('dj', p, d)
            djamt = 0 if not ok else (rnd(q * djp) if rt == RT['业务员'] else amt)
            gk = amt - djamt if rt == RT['业务员'] else 0
            inv = 1 if inv_t == '是' else 0
            js = self.L_js.idx(settle_t) if settle_t else (self.kh[cus - 1]['js'] if cus else 0)
            who = self.js[js - 1]['who'] if js else 1
            gkr = 1 if bt == ST['厂家直发'] else (self.js[js - 1]['gkr'] if js else 1)
            cstd = self.price_at('cost', p, d)
            okey = 0 if blk1 else (d * 10000000 + biz * 10000 + cus if (d and biz and cus) else 0)
            r.update(has=has, d=d, mi=mi, k=k, biz=biz, bt=bt, cus=cus, pid0=pid0, spx=spx, sp=sp, rt=rt, p=p, q=q, gh=gh,
                     price=price, amt=amt, djp=djp, djamt=djamt, gk=gk, inv=inv, js=js, who=who, gkr=gkr, cstd=cstd, err=err, ok=ok,
                     okey=okey, sp_t=sp_t, price_r=price_r, amt_r=amt_r, inv_t=inv_t, settle_t=settle_t, exp_r=exp_r, days_r=days_r,
                     cus_t=cus_t, prod_t=prod_t, biz_t=biz_t, invno=invno)
            r['exp'] = exp_r if (ok and isnum(exp_r)) else 0
            out.append(r)
        # bills: the first counted row of each 单据 and its 底价 total
        first, tot = {}, defaultdict(float)
        for r in out:
            if r['ok'] and r['okey']:
                first.setdefault(r['okey'], r['i'])
                tot[r['okey']] += r['djamt']
        for r in out:
            r['fr2'] = first.get(r['okey'], 0) if r['okey'] else 0
            r['odj'] = tot[r['okey']] if r['fr2'] else 0
            s = self.sy[r['biz'] - 1] if r['biz'] else None
            exr = s['s_exp'] if s else 0
            if exr == 1:
                eshare = 0 if r['odj'] >= s['e_hi'] else (s['e_half'] if (s['e_mid'] > 0 and r['odj'] >= s['e_mid']) else 1)
            else:
                eshare = 0
            r['eshare'] = eshare
            isyw = r['ok'] and r['rt'] == RT['业务员']
            r['expsp'] = rnd(r['exp'] * eshare) if isyw else 0
            r['kd'] = rnd(max(0, r['gk']) * (s['s_inv'] if r['inv'] else s['s_noinv'])) if (isyw and s) else 0
            r['burden'] = r['kd'] + r['expsp']
            r['net'] = r['gk'] - r['burden'] if (isyw and r['gkr'] != 3) else 0
            r['self'] = r['gk'] - r['burden'] if (isyw and r['gkr'] == 3 and r['who'] == 3) else 0
            earn = isyw and (r['gkr'] != 3 or r['who'] == 3)
            r['gkp'] = r['gk'] if earn else 0
            r['burp'] = r['burden'] if earn else 0
            r['tr'] = 1 if (r['ok'] and r['blk'] == 2 and r['bt'] in (ST['过票商业'], ST['自营'])) else 0
            r['oq'] = r['q'] if r['tr'] else 0
            r['bp'] = r['biz'] * 1000 + r['p'] if r['tr'] else 0
            fe = r['ok'] and r['blk'] == 2 and r['biz'] > 0 and r['q'] > 0
            r['fe'] = fe
            r['b1'] = r['amt'] if (fe and s['b1'] == 1) else 0
            r['b2'] = r['amt'] if (fe and r['inv']) else 0
            if fe and r['inv']:
                base = rnd(r['q'] * r['djp']) if s['b3'] == 2 else rnd(r['q'] * r['cstd'])
                r['b3'] = max(0, r['amt'] - base)
            else:
                r['b3'] = 0
            r['pf'] = 1 if (fe and r['okey'] and r['fr2'] == r['i']) else 0
            r['dept'] = self.ry[r['sp'] - 1]['dept'] if r['sp'] else 0
            r['sup'] = s['sup'] if (s and r['bt'] == ST['厂家直发']) else 0
            # warnings
            w = 0
            if r['has'] and r['err'] == 0:
                for cond, code_ in ((r['sp'] == 0 and r['blk'] == 2, 1),
                                    (r['blk'] == 2 and r['gh'] == 0 and r['price'] == 0 and r['amt'] == 0 and r['q'] != 0, 2),
                                    (r['rt'] == RT['业务员'] and (r['amt'] - r['djamt']) * (1 if r['q'] > 0 else (-1 if r['q'] < 0 else 0)) < -0.005, 3),
                                    (r['blk'] == 2 and r['inv_t'] not in ('是', '否'), 4),
                                    (r['blk'] == 2 and r['settle_t'] != '' and r['js'] == 0, 5),
                                    (r['bt'] == ST['厂家直发'] and r['js'] > 0 and self.js[r['js'] - 1]['who'] == 3, 6),
                                    (r['blk'] == 2 and r['rt'] == RT['业务员'] and r['djp'] == 0 and r['amt'] != 0, 7)):
                    if cond:
                        w = code_
                        break
            r['warn'] = w
        self.xd = out

    # ================================================================================================= inventory (库存底稿)
    def calc_kd(self):
        """一次加权平均 per product per month (all 商业 together)"""
        avg = {}
        gin, xout, qk_of = defaultdict(list), defaultdict(list), defaultdict(list)
        xp, gp = set(), set()
        for g in self.gd:
            if g['tr']:
                gin[(g['p'], g['ik'])].append(g)
                gp.add(g['p'])
        for x in self.xd:
            xout[(x['p'], x['k'])].append(x)
            xp.add(x['p'])
        for q in self.qk:
            if q['ok']:
                qk_of[q['p']].append(q)
        for p in range(1, N_SP + 1):
            act = self.L_sp.first(p) and (p in gp or p in xp or p in qk_of)
            qc = vc = 0.0
            back = 0.0
            for k in range(NM):
                mend = eomonth(self.open, k)
                if k == 0:
                    qo = sum(q['q'] for q in qk_of[p]) if act else 0
                    vo = sum(q['amt'] for q in qk_of[p]) if act else 0
                else:
                    qo, vo = qc, vc
                qin = sum(g['q'] for g in gin[(p, k)]) if act else 0
                vin = sum(g['net'] for g in gin[(p, k)]) if act else 0
                if qo + qin > 0:
                    a = (vo + vin) / (qo + qin)
                elif qin > 0:
                    a = vin / qin
                elif back > 0:
                    a = back
                else:
                    a = self.price_at('cost', p, mend)
                qout = sum(x['oq'] for x in xout[(p, k)]) if act else 0
                qc = qo + qin - qout
                vc = vo + vin - qout * a
                avg[(p, k)] = a
                back = a
        self.avg = avg
        for r in self.xd:
            if r['blk'] == 2 and r['p'] > 0 and 0 <= r['k'] < NM:
                r['avg'] = avg[(r['p'], r['k'])]
            else:
                r['avg'] = 0
            if not r['ok'] or r['blk'] == 1:
                r['cost'] = 0
            elif r['bt'] == ST['厂家直发']:
                r['cost'] = rnd(r['q'] * r['cstd'])
            elif r['bt'] > 0:
                r['cost'] = rnd(r['q'] * r['avg'])
            else:
                r['cost'] = 0
            if not r['ok']:
                r['ar'] = 0
            elif r['blk'] == 1:
                r['ar'] = r['amt']
            elif r['bt'] == ST['厂家直发']:
                r['ar'] = r['amt'] - r['cost']
            elif r['who'] == 3 and r['rt'] == RT['业务员'] and r['gkr'] == 3:
                r['ar'] = r['djamt'] + r['burden']
            else:
                r['ar'] = r['amt']
            if not r['ok']:
                pid = 0
            elif r['blk'] == 1:
                pid = r['pid0']
            elif r['bt'] == ST['厂家直发'] or r['who'] == 2:
                pid = 2 * PIDM + r['biz']
            elif r['who'] == 3 and r['sp'] > 0:
                pid = 3 * PIDM + r['sp']
            else:
                pid = r['pid0']
            r['pid'] = pid
            r['prow'] = self.prow(pid)
            r['arpos'] = max(0, r['ar']) if pid > 0 else 0
            r['arneg'] = max(0, -r['ar']) if pid > 0 else 0
            r['key'] = r['d'] * SKM + r['i'] if r['d'] > 0 else 0
            r['gbiz'] = 0 if pid == 0 else (r['biz'] if r['biz'] > 0 else (pid % PIDM if pid // PIDM == 2 else 0))
            if r['blk'] == 1:
                r['days'] = 0 if not r['cus'] else self.kh[r['cus'] - 1]['days']
            else:
                r['days'] = r['days_r'] if isnum(r['days_r']) else (self.kh[r['cus'] - 1]['days'] if r['cus'] else
                                                                     (self.js[r['js'] - 1]['days'] if r['js'] else 0))
            if r['blk'] == 1 and r['cus'] == 0:
                r['days'] = self.js[r['js'] - 1]['days'] if r['js'] else 0

    def stock_qty(self, bp, X):
        return (sum(q['q'] for q in self.qk if q['bp'] == bp) + sum(g['q'] for g in self.gd if g['bp'] == bp and g['idu'] <= X)
                - sum(x['q'] for x in self.xd if x['bp'] == bp and x['d'] <= X))

    # ================================================================================================= 商业费用 (商业底稿)
    def calc_sd(self):
        sd = {}
        last_end = eomonth(self.last)
        xbk = defaultdict(list)
        for x in self.xd:
            xbk[(x['biz'], x['k'])].append(x)
        self.xbk = xbk
        for b in range(1, N_SY + 1):
            s = self.sy[b - 1]
            for k in range(NM):
                mend = eomonth(self.open, k)
                mi = self.open_mi + k
                on = self.L_sy.first(b) and mend <= last_end
                xs = lambda key: sum(x[key] for x in xbk[(b, k)]) if on else 0
                if not on:
                    b1 = 0
                elif s['b1'] == 1:
                    b1 = xs('b1')
                elif s['b1'] == 2:
                    b1 = sum(g['net'] for g in self.gd if g['biz'] == b and g['k'] == k and g['bal'])
                else:
                    b1 = sum(z['poolx'] for z in self.zd if z['prow'] == POFF[2] + b and z['mi'] == mi)
                b2, b3, np_, ex = xs('b2'), xs('b3'), xs('pf'), xs('exp')
                bb = max(0, b3)
                f1, f2 = s['r1'] * b1, s['r2'] * b2
                if s['t3'] > 0:
                    f3a, f3b = min(bb, s['t3']) * s['r3a'], max(0, bb - s['t3']) * s['r3b']
                else:
                    f3a, f3b = (0 if s['r3b'] > 0 else bb * s['r3a']), bb * s['r3b']
                f5, f6 = ex, s['paper'] * np_
                calc = f1 + f2 + f3a + f3b + f5 + f6
                er3 = (f3a + f3b) / b3 if b3 > 0 else 0
                key = b * 1000 + k
                bills = [f for f in self.fy if f['bk'] == key]
                ytot = sum(f['tot'] for f in bills)
                fee = rnd(ytot if bills else calc)
                sd[(b, k)] = dict(b=b, k=k, mi=mi, mend=mend, on=on, b1=b1, b2=b2, b3=b3, np=np_, ex=ex, f1=f1, f2=f2, f3a=f3a, f3b=f3b,
                                  f5=f5, f6=f6, calc=calc, er3=er3, bill=len(bills), ytot=ytot, fee=fee,
                                  **{'y' + f: sum(x[f] for x in bills) for f in FY_FEES})
        # per sale row: what it brings, then the month's fee spread by that
        for r in self.xd:
            b, k = r['biz'], r['k']
            if r['fe'] and 0 <= k < NM:
                s = self.sy[b - 1]
                r['feec'] = s['r1'] * r['b1'] + s['r2'] * r['b2'] + sd[(b, k)]['er3'] * r['b3'] + r['exp'] + s['paper'] * r['pf']
            else:
                r['feec'] = 0
        for (b, k), v in sd.items():
            v['xcalc'] = sum(x['feec'] for x in xbk[(b, k)]) if v['on'] else 0
            v['factor'] = v['fee'] / v['xcalc'] if v['xcalc'] > 0 else 0
            v['unal'] = 0 if v['xcalc'] > 0 else v['fee']
            v['burden'] = sum(x['burp'] for x in xbk[(b, k)] if x['blk'] == 2) if v['on'] else 0
            v['sales'] = sum(x['amt'] for x in xbk[(b, k)] if x['blk'] == 2) if v['on'] else 0
        for r in self.xd:
            r['fee'] = 0 if r['feec'] == 0 else r['feec'] * sd[(r['biz'], r['k'])]['factor']
        self.sd = sd

    # ================================================================================================= 先欠先还 (pools, paid shares)
    def pool(self, prow_, X):
        if not hasattr(self, '_zby'):
            self._zby, self._tby, self._xby = defaultdict(list), defaultdict(list), defaultdict(list)
            for z in self.zd:
                self._zby[z['prow']].append(z)
            for t in self.tz:
                self._tby[t['prow']].append(t)
            for x in self.xd:
                if x['pid'] > 0:
                    self._xby[x['prow']].append(x)
        return rnd(-sum(z['tf'] for z in self._zby[prow_] if z['d'] <= X)
                   + sum(t['credit'] for t in self._tby[prow_] if t['d'] <= X)
                   + sum(x['arneg'] for x in self._xby[prow_] if x['d'] <= X))

    def calc_paid(self):
        V = self
        by = defaultdict(list)
        for r in self.xd:
            if r['pid'] > 0:
                by[r['prow']].append(r)
        for pr, rows in by.items():
            rows.sort(key=lambda x: (x['d'], x['i']))
            cum = 0.0
            for r in rows:
                r['cumb'] = rnd(cum) if r['arpos'] > 0 else 0
                cum += r['arpos']
        for r in self.xd:
            for t, d, P in (('pe', V.mend, None), ('ps', V.mstart0, None), ('pq', V.q_hi, None)):
                r[t] = 0
            if r['pid'] > 0 and r['arpos'] > 0:
                pr = r['prow']
                for t, d in (('pe', V.mend), ('ps', V.mstart0), ('pq', V.q_hi)):
                    if r['d'] <= d:
                        pool = self._pool_cache(pr, d)
                        r[t] = max(0, min(r['arpos'], pool - r['cumb']))
            r.setdefault('cumb', 0)
            net = r['net']

            def wf(p, d):
                if net == 0 or r['d'] > d:
                    return 0
                if r['gkr'] == 2:
                    return 1
                return r[p] / r['arpos'] if r['arpos'] > 0 else 1
            r['wfe'], r['wfs'] = wf('pe', V.mend), wf('ps', V.mstart0)
            inm = r['blk'] == 2 and V.mstart0 < r['d'] <= V.mend
            r['due'] = net if inm else 0
            r['hold'] = net * (1 - r['wfe']) if inm else 0
            r['back'] = net * (r['wfe'] - r['wfs']) if r['d'] <= V.mstart0 else 0
            r['unrel'] = net * (1 - r['wfe']) if r['d'] <= V.mend else 0
            r['opene'] = r['arpos'] - r['pe'] if (r['arpos'] > 0 and r['d'] <= V.mend) else 0
            r['openq'] = r['arpos'] - r['pq'] if (r['arpos'] > 0 and r['d'] <= V.q_hi) else 0
            r['odq'] = r['openq'] if (r['openq'] > 0.005 and r['d'] + r['days'] < V.q_hi) else 0
            r['age'] = V.q_hi - r['d'] if r['openq'] > 0.005 else -1

    _pc = None

    def _pool_cache(self, pr, d):
        if self._pc is None:
            self._pc = {}
        key = (pr, d)
        if key not in self._pc:
            self._pc[key] = self.pool(pr, d)
        return self._pc[key]

    # ================================================================================================= 往来底稿
    def party_of(self, prow_):
        for t in (4, 3, 2, 1):
            if prow_ > POFF[t]:
                return t, prow_ - POFF[t]
        return 0, 0

    def party_first(self, t, j):
        lst = {1: self.L_kh, 2: self.L_sy, 3: self.L_ry, 4: self.L_wl}[t]
        return lst.first(j)

    def calc_wd(self):
        V = self
        wd = {}
        rows_of = defaultdict(list)
        for r in self.xd:
            if r['pid'] > 0:
                rows_of[r['prow']].append(r)
        zd_of, tz_of = defaultdict(list), defaultdict(list)
        for z in self.zd:
            zd_of[z['prow']].append(z)
        for t_ in self.tz:
            tz_of[t_['prow']].append(t_)
        qy_of = defaultdict(list)
        for q in self.qy:
            qy_of[q['prow']].append(q)
        for i in range(1, N_PARTY + 1):
            t, j = self.party_of(i)
            first = self.party_first(t, j)
            w = dict(i=i, t=t, j=j, first=first, pid=t * PIDM + j)
            if t == 1:
                w['sp'] = self.kh[j - 1]['sp']
            elif t == 3:
                w['sp'] = j
            else:
                w['sp'] = 0
            w['dept'] = self.ry[w['sp'] - 1]['dept'] if w['sp'] else 0
            w['name'] = {1: self.L_kh, 2: self.L_sy, 3: self.L_ry, 4: self.L_wl}[t].names[j - 1]
            if not first:
                wd[i] = w
                continue
            xr, zr, tzr, qyr = rows_of[i], zd_of[i], tz_of[i], qy_of[i]
            t0 = rnd(sum(x['ar'] for x in xr if x['blk'] == 1) + sum(q['t'] for q in qyr))

            def T(X):
                pur = -sum(g['net'] for g in self.gd if g['sup'] == j and g['bal'] and g['d'] <= X) if t == 4 else 0
                return rnd(t0 + sum(x['ar'] for x in xr if x['blk'] == 2 and x['d'] <= X) + pur
                           + sum(z['tf'] for z in zr if z['d'] <= X) + sum(a['t'] for a in tzr if a['d'] <= X))
            w['t0'] = t0
            w['te'], w['tq'], w['tq0'] = T(V.mend), T(V.q_hi), T(V.q_lo0)
            w['qsale'] = rnd(sum(x['ar'] for x in xr if x['blk'] == 2 and V.q_lo0 < x['d'] <= V.q_hi))
            w['qpur'] = rnd(sum(g['net'] for g in self.gd if g['sup'] == j and g['bal'] and V.q_lo0 < g['d'] <= V.q_hi)) if t == 4 else 0
            w['qcash'] = rnd(sum(z['tf'] for z in zr if V.q_lo0 < z['d'] <= V.q_hi))
            w['qadj'] = rnd(sum(a['t'] for a in tzr if V.q_lo0 < a['d'] <= V.q_hi))
            w['qopen'] = rnd(sum(x['openq'] for x in xr))
            w['qod'] = rnd(sum(x['odq'] for x in xr))
            for key, (lo, hi) in AGE_BUCKETS.items():
                w[key] = rnd(sum(x['openq'] for x in xr if lo < x['age'] <= hi))

            def bal(dim, X):
                q0 = sum(q[dim] for q in qyr)
                if dim == 'f':
                    return rnd(q0 + sum(v['fee'] for (b, k), v in self.sd.items() if b == j and v['mend'] <= X)
                               + sum(a['f'] for a in tzr if a['d'] <= X) + sum(z['ff'] for z in zr if z['d'] <= X))
                if dim == 'w1':
                    return rnd(q0 + sum(x['net'] for x in self.xd if x['sp'] == j and x['blk'] == 2 and x['d'] <= X)
                               + sum(a['w1'] for a in tzr if a['d'] <= X) + sum(z['w1f'] for z in zr if z['d'] <= X))
                if dim == 'w2':
                    return rnd(q0 + sum(g['pay'] for g in self.gz if g['prow'] == i and g['mend'] <= X)
                               + sum(z['w2f'] for z in zr if z['d'] <= X))
                if dim == 'h':
                    return rnd(q0 + sum(h['amt'] for h in self.hb if h['prow'] == i and h['mend'] <= X)
                               + sum(z['hf'] for z in zr if z['d'] <= X))
                return rnd(q0 + sum(z[dim + 'f'] for z in zr if z['d'] <= X))
            for dim in WD_DIMS:
                for suf, X in (('e', V.mend), ('q', V.q_hi), ('q0', V.q_lo0)):
                    w[dim + suf] = bal(dim, X) if dim in DIMS_OF[t] else 0
            w['inv0'] = rnd(sum(q['inv'] for q in qyr)) if t == 2 else 0
            w['eqe'] = rnd(sum(z['eqf'] for z in zr if z['d'] <= V.mend)) if t == 4 else 0
            w['hold'] = rnd(sum(x['unrel'] for x in self.xd if x['sp'] == j and x['blk'] == 2)) if t == 3 else 0
            act = any(abs(w[k_]) >= 0.005 for k_ in ('tq0', 'tq', 'qsale', 'qcash', 'qpur', 'qadj'))
            w['ar_l'] = 1 if (act and (t != 4 or w['tq'] > 0.005)) else 0
            w['ap_l'] = 1 if (act or abs(w['fq']) + abs(w['fq0']) + abs(w['w1q']) + abs(w['w1q0']) + abs(w['w2q']) + abs(w['w2q0'])
                              + abs(w['hq']) + abs(w['hq0']) >= 0.005) else 0
            wd[i] = w
        self.wd = wd

    # ================================================================================================= 月度底稿
    def calc_md(self):
        md = []
        last_end = eomonth(self.last)
        for k in range(NM):
            mi = self.open_mi + k
            on = eomonth(self.open, k) <= last_end
            zpl = lambda item, ct: sum(z['plx'] for z in self.zd if z['pli'] == PLI[item] and z['mi'] == mi and z['cls'] == CT[ct])
            tzs = lambda t: sum(a['amt'] for a in self.tz if a['at'] == TT[t] and a['mi'] == mi and a['ok'])
            x = lambda key: sum(r[key] for r in self.xd if r['blk'] == 2 and r['k'] == k)
            m = dict(k=k, mi=mi, y=(mi - 1) // 12, m=(mi - 1) % 12 + 1, on=on)
            if on:
                m['sales'] = rnd(x('amt') - tzs('客户折让'))
                m['rebate'] = rnd(zpl('营业返利', '其他收入') + tzs('厂家返利'))
                m['oinc'] = rnd(zpl('其他收入', '其他收入'))
                m['mat'] = rnd(x('cost'))
                m['dist'] = rnd(sum(v['fee'] for (b, kk), v in self.sd.items() if kk == k) + zpl('配送成本', '费用')
                                + tzs('商业费用调整') - x('burp'))
                m['hb'] = rnd(sum(h['amt'] for h in self.hb if h['mi'] == mi and h['ok']))
                m['rpt'] = rnd(x('gkp') + m['hb'] + zpl('返点成本', '费用') + tzs('业务员补发') - tzs('业务员扣款'))
                for n, key in PI.EXP_KEY.items():
                    extra = 0
                    if n == '薪酬':
                        extra = sum(g['exp'] for g in self.gz if g['mi'] == mi and g['ok'])
                    if n == '坏账损失':
                        extra = tzs('坏账核销')
                    m[key] = rnd(zpl(n, '费用') + extra)
                m['eq'] = rnd(sum(z['eqf'] for z in self.zd if z['mi'] == mi))
                m['unal'] = rnd(sum(v['unal'] for (b, kk), v in self.sd.items() if kk == k))
                m['gk'], m['dj'], m['fee'], m['bur'] = rnd(x('gkp')), rnd(x('djamt')), rnd(x('fee')), rnd(x('burp'))
            else:
                for key in (['sales', 'rebate', 'oinc', 'mat', 'dist', 'hb', 'rpt', 'eq', 'unal', 'gk', 'dj', 'fee', 'bur']
                            + list(PI.EXP_KEY.values())):
                    m[key] = 0
            m['rev'] = m['sales'] + m['rebate'] + m['oinc']
            m['cost'] = m['mat'] + m['dist'] + m['rpt']
            m['exp'] = sum(m[key] for key in PI.EXP_KEY.values())
            m['gp'] = m['rev'] - m['cost']
            m['profit'] = m['gp'] - m['exp']
            md.append(m)
        self.md = md
        # accounts
        V = self
        ac = []
        for a in range(1, N_ACC + 1):
            first = self.L_acc.first(a)
            r = dict(j=a, first=first, name=self.acc[a - 1]['name'], open=self.acc[a - 1]['open'] if first else 0)

            def bal(X):
                return rnd(self.acc[a - 1]['open'] + sum(z['net'] for z in self.zd if z['acct'] == a and z['ok'] and z['d'] <= X)
                           - sum(z['net'] for z in self.zd if z['peer_t2'] == a and z['d'] <= X))
            for key, X in (('be', V.mend), ('bs', V.mstart0), ('bq0', V.q_lo0), ('bq', V.q_hi)):
                r[key] = bal(X) if first else 0
            ac.append(r)
        self.ac = ac

    # ================================================================================================= 人员底稿 (业务员工资)
    def calc_rd(self):
        V = self
        rd = []
        ck = 0
        for i in range(1, N_RY + 1):
            p = self.ry[i - 1]
            first = self.L_ry.first(i)
            on = (first and p['rtype'] == RT['业务员'] and
                  (any(x['sp'] == i for x in self.xd) or any(a['prow'] == POFF[3] + i for a in self.tz)
                   or any(z['prow'] == POFF[3] + i for z in self.zd)))
            r = dict(j=i, name=p['name'], on=on)
            inm = lambda x: V.mstart0 < x['d'] <= V.mend
            xs = [x for x in self.xd if x['sp'] == i and x['blk'] == 2] if on else []
            r['sales'] = rnd(sum(x['amt'] for x in xs if inm(x)))
            r['dj'] = rnd(sum(x['djamt'] for x in xs if inm(x) and x['rt'] == RT['业务员']))
            r['gk'] = rnd(sum(x['gkp'] for x in xs if inm(x)))
            r['bur'] = rnd(sum(x['burp'] for x in xs if inm(x)))
            r['due'] = rnd(sum(x['due'] for x in self.xd if x['sp'] == i)) if on else 0
            r['hold'] = rnd(sum(x['hold'] for x in self.xd if x['sp'] == i)) if on else 0
            r['back'] = rnd(sum(x['back'] for x in self.xd if x['sp'] == i)) if on else 0
            r['adj'] = rnd(sum(a['w1'] for a in self.tz if a['prow'] == POFF[3] + i and inm(a))) if on else 0
            r['pay'] = r['due'] - r['hold'] + r['back'] + r['adj']
            r['self'] = rnd(sum(x['self'] for x in xs if inm(x)))
            r['m3ar'] = rnd(sum(x['ar'] for x in xs if inm(x) and x['pid'] == 3 * PIDM + i))
            r['paid'] = rnd(-sum(z['w1f'] for z in self.zd if z['prow'] == POFF[3] + i and inm(z))) if on else 0
            r['act'] = 1 if (on and abs(r['sales']) + abs(r['due']) + abs(r['hold']) + abs(r['back']) + abs(r['adj']) + abs(r['self'])
                             + abs(r['m3ar']) + abs(r['paid']) >= 0.005) else 0
            ck += r['act']
            r['ck'] = ck
            rd.append(r)
        self.rd = rd

    # ================================================================================================= run
    def run(self):
        self.calc_gd()
        self.calc_zd()
        self.calc_small()
        self.calc_xd_base()
        self.set_view()
        self.calc_kd()
        self.calc_sd()
        self.calc_paid()
        self.calc_wd()
        self.calc_md()
        self.calc_rd()
        return self


AGE_BUCKETS = {'a1': (-1, 30), 'a2': (30, 90), 'a3': (90, 180), 'a4': (180, 100000)}
WD_DIMS = ('f', 'w1', 'w2', 'h', 'o', 'du', 'dd', 'l')
DIMS_OF = {1: ['h', 'o', 'dd'], 2: ['f', 'o', 'du', 'dd'], 3: ['w1', 'w2', 'o', 'dd'], 4: ['o', 'du', 'dd', 'l']}
