"""Independent Python model of the A089 report book for test89: reads the entry sheets of the merged (recalculated) workbook as
typed, works every rule out again in plain Python (from the rules in layout89's docstring, not from the formulas) and gives the
expected value of every 底稿 column that matters; tview89 compares them and the reports.

Dates are Excel serial numbers (ints) like in the sheets; months are mi = 年×12＋月."""
import datetime as dt
import math
from decimal import Decimal, ROUND_HALF_UP
import re
from collections import defaultdict

import plitems89 as PI
from layout89 import *
from rbase89 import OFFS, NXD, N_PARTY

EPOCH = dt.datetime(1899, 12, 30)
BIGV = 9e15


def serial(v):
    if isinstance(v, dt.datetime):
        return (v - EPOCH).days
    if isinstance(v, dt.date):
        return (dt.datetime(v.year, v.month, v.day) - EPOCH).days
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return int(v)
    return None


def todate(s):
    return EPOCH + dt.timedelta(days=s)


def eomonth(s, k=0):
    d = todate(s)
    y, m = d.year, d.month + k
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    nm = dt.datetime(y + (m // 12), m % 12 + 1, 1)
    return serial(nm - dt.timedelta(days=1))


def date_s(y, m, d):
    """Excel DATE(y, m, d) with month / day overflow (DATE(2026,1,0) = 2025-12-31)"""
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    return serial(dt.datetime(y, m, 1) + dt.timedelta(days=d - 1))


def mi_of(s):
    d = todate(s)
    return d.year * 12 + d.month


def tr(v):
    """TRIM(x&"") — numbers as Excel would show them in text"""
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'TRUE' if v else 'FALSE'
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if isinstance(v, dt.datetime):
        v = serial(v)
    return re.sub(' +', ' ', str(v).strip(' '))


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    return v if isnum(v) else 0


def pct(v, default=0.0):
    if isnum(v):
        return v / 100 if v >= 1 else v
    return default


def rnd(x, n=2):
    """Excel ROUND (half away from zero, on the 15-digit value)"""
    if x is None:
        return 0.0
    q = Decimal(f'{x:.15g}').quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP)
    return float(q)


def code_of(text, names):
    return names.index(text) + 1 if text in names else 0


def month_in(v):
    """first day (serial) of the month typed as a date / 202603 / '2026-03' / '2026年3月' (0 when not readable)"""
    if v is None or tr(v) == '':
        return 0
    if isnum(v):
        if 190001 <= v <= 299912:
            return date_s(int(v // 100), int(v % 100), 1)
        if v > 20000:
            d = todate(int(v))
            return date_s(d.year, d.month, 1)
        return 0
    if isinstance(v, dt.datetime):
        return date_s(v.year, v.month, 1)
    s = tr(v).replace('年', '-').replace('月', '').replace('/', '-').replace('.', '-')
    for fmt_ in ('%Y-%m-%d', '%Y-%m'):
        try:
            d = dt.datetime.strptime(s + ('-1' if fmt_ == '%Y-%m-%d' and s.count('-') == 1 else ''), fmt_)
            return date_s(d.year, d.month, 1)
        except ValueError:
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


class Model:
    def __init__(self, src, view):
        self.src = src
        self.view = view
        self.read_lists()
        self.read_rows()
        self.settings()

    # ------------------------------------------------------------------------------------------------- reading
    def cell(self, sheet, col, row):
        return self.src[sheet][f'{col}{row}'].value

    def read_lists(self):
        c = self.cell
        jc = JC
        self.acc = [dict(name=tr(c(jc, ACCc['name'], r)), type=code_of(tr(c(jc, ACCc['type'], r)), ACC_TYPES),
                         open=N(c(jc, ACCc['open'], r))) for r in range(JR0, ACC1 + 1)]
        self.L_acc = Lst([a['name'] for a in self.acc])
        self.cat = [dict(name=tr(c(jc, CATc['name'], r)), ct=code_of(tr(c(jc, CATc['type'], r)), CAT_TYPES),
                         pli=code_of(tr(c(jc, CATc['item'], r)), PL_ITEMS)) for r in range(JR0, CAT1 + 1)]
        self.L_cat = Lst([a['name'] for a in self.cat])
        self.dept = [dict(name=tr(c(jc, DEPTc['name'], r)), tc=pct(c(jc, DEPTc['tc'], r))) for r in range(JR0, DEPT1 + 1)]
        self.L_dept = Lst([a['name'] for a in self.dept])
        self.L_reg = Lst([tr(c(jc, REGc['name'], r)) for r in range(JR0, REG1 + 1)])
        self.wl = [dict(name=tr(c(WL, WLc['name'], r)), wtype=code_of(tr(c(WL, WLc['wtype'], r)), WL_TYPES)) for r in range(R0, WL1 + 1)]
        self.L_wl = Lst([a['name'] for a in self.wl])
        s = SY
        self.sy = []
        for r in range(R0, SY1 + 1):
            g = lambda k: c(s, SYc[k], r)
            t3 = g('t3')
            self.sy.append(dict(name=tr(g('name')), type=code_of(tr(g('type')), SY_TYPES), sup=self.L_wl.idx(tr(g('sup'))),
                                region=tr(g('region')), reg=self.L_reg.idx(tr(g('region'))), r1=pct(g('r1')),
                                b1=code_of(tr(g('b1')), B1_BASES), r2=pct(g('r2')), b3=code_of(tr(g('b3')), B3_BASES),
                                r3a=pct(g('r3a')), t3=t3 if isnum(t3) else BIGV, r3b=pct(g('r3b')), r4=pct(g('r4')),
                                paper=N(g('paper')), s_dj=pct(g('s_dj')), s_inv=pct(g('s_inv')), s_noinv=pct(g('s_noinv')),
                                s_exp=code_of(tr(g('s_exp')), EXP_RULES), e_hi=N(g('e_hi')), e_mid=N(g('e_mid')),
                                e_half=pct(g('e_half'))))
        self.L_sy = Lst([a['name'] for a in self.sy])
        self.sp = []
        for r in range(R0, SP1 + 1):
            g = lambda k: c(SP, SPc[k], r)
            self.sp.append(dict(name=tr(g('name')), sup=self.L_wl.idx(tr(g('sup'))), cost=N(g('cost')), dj=N(g('dj')), gh=N(g('gh')),
                                tc=0 if tr(g('tc')) == '否' else 1, safe_r=g('safe'), stop=1 if tr(g('state')) == '停售' else 0))
        self.L_sp = Lst([a['name'] for a in self.sp])
        self.ry = []
        for r in range(R0, RY1 + 1):
            g = lambda k: c(RY, RYc[k], r)
            dpt = self.L_dept.idx(tr(g('dept')))
            tcv = g('tc')
            self.ry.append(dict(name=tr(g('name')), code=tr(g('code')), dept=dpt, rtype=code_of(tr(g('rtype')), RY_TYPES),
                                mode=2 if tr(g('mode')) == '底价结算' else 1,
                                tc=pct(tcv) if isnum(tcv) else (self.dept[dpt - 1]['tc'] if dpt else 0),
                                stop=1 if tr(g('state')) == '离职' else 0, post=tr(g('post')),
                                **{k: N(g(k)) for k in ('base', 'sen', 'ins1', 'ins2', 'ins3', 'ins4')}))
        self.L_ry = Lst([a['name'] for a in self.ry])
        self.L_rycode = Lst([a['code'] for a in self.ry])
        self.kh = []
        for r in range(R0, KH1 + 1):
            g = lambda k: c(KH, KHc[k], r)
            self.kh.append(dict(name=tr(g('name')), reg=self.L_reg.idx(tr(g('region'))), sp=self.person(tr(g('sp'))),
                                biz=self.L_sy.idx(tr(g('biz'))), settle=2 if tr(g('settle')) == '代收货款' else 1, days_r=g('days')))
        self.L_kh = Lst([a['name'] for a in self.kh])
        self.jg = []
        for r in range(R0, JG1 + 1):
            g = lambda k: c(JG, JGc[k], r)
            dd = serial(g('date')) if isnum(g('date')) or isinstance(g('date'), dt.datetime) else 0
            p = self.L_sp.idx(tr(g('prod')))
            self.jg.append(dict(d=dd or 0, p=p, cost=g('cost'), dj=g('dj'), gh=g('gh')))

    def person(self, x):
        if x == '':
            return 0
        return self.L_ry.idx(x) or self.L_rycode.idx(x)

    def obj_pid(self, x):
        if x == '':
            return 0
        for t, lst in ((1, self.L_kh), (2, self.L_sy)):
            j = lst.idx(x)
            if j:
                return t * PIDM + j
        j = self.person(x)
        if j:
            return 3 * PIDM + j
        j = self.L_wl.idx(x)
        return 4 * PIDM + j if j else 0

    @staticmethod
    def prow(pid):
        if pid <= 0:
            return 0
        t, j = divmod(pid, PIDM)
        return {1: 0, 2: N_KH, 3: N_KH + N_SY, 4: N_KH + N_SY + N_RY}[t] + j

    def read_rows(self):
        c = self.cell
        def rows(sheet, cmap, r1, keys):
            out = []
            for r in range(R0, r1 + 1):
                out.append({k: c(sheet, cmap[k], r) for k in keys if k in cmap})
            return out
        self.qa_raw = rows(QA, QAc, QA1, [k for k, _ in QA_SPEC])
        self.xs_raw = rows(XS, XSc, XS1, [k for k, _ in XS_SPEC])
        self.gj_raw = rows(GJ, GJc, GJ1, [k for k, _ in GJ_SPEC])
        self.zj_raw = rows(ZJ, ZJc, ZJ1, [k for k, _ in ZJ_SPEC])
        self.qk_raw = rows(QK, QKc, QK1, [k for k, _ in QK_SPEC])
        self.qy_raw = rows(QY, QYc, QY1, [k for k, _ in QY_SPEC])
        self.gz_raw = rows(GZ, GZc, GZ1, [k for k, _ in GZ_SPEC])
        self.hb_raw = rows(HB, HBc, HB1, [k for k, _ in HB_SPEC])
        self.tz_raw = rows(TZ, TZc, TZ1, [k for k, _ in TZ_SPEC])
        self.fy_raw = rows(FY, FYc, FY1, [k for k, _ in FY_SPEC])
        self.pd_raw = rows(PD, PDc, PD1, [k for k, _ in PD_SPEC])
        self.rw_raw = rows(RW, RWc, RW1, [k for k, _ in RW_SPEC])
        self.jx_raw = rows(JX, JXc, JX1, [k for k, _ in JX_SPEC])
        self.xx_raw = rows(XX, XXc, XX1, [k for k, _ in XX_SPEC])
        ls = LS
        self.lsm_raw = [{k: c(ls, col, LS_M0 + i) for k, col in LSMc.items()} for i in range(N_LSM)]
        self.lsp_raw = [N(c(ls, LSPc['amt'], LS_P0 + i)) for i in range(len(PI.PL_HIST))]
        self.lsk_raw = [{k: c(ls, col, LS_K0 + i) for k, col in LSKc.items()} for i in range(N_LSK)]

    # ------------------------------------------------------------------------------------------------- settings and the 首页
    def settings(self):
        c = self.cell
        o = c(JC, 'B', SET['open'])
        self.open = serial(o) if (isnum(o) or isinstance(o, dt.datetime)) else serial(dt.datetime(2026, 1, 1))
        self.open_mi = mi_of(self.open)
        dsafe = c(JC, 'B', SET['safe'])
        self.safe_default = dsafe if isnum(dsafe) else 0
        dd = c(JC, 'B', SET['days'])
        self.days_default = dd if isnum(dd) else 30
        for k in self.kh:
            k['days'] = k['days_r'] if isnum(k['days_r']) else self.days_default
        for p in self.sp:
            p['safe'] = p['safe_r'] if isnum(p['safe_r']) else self.safe_default
        a = c(JC, 'B', SET['asof'])
        self.asof_r = serial(a) if (isnum(a) or isinstance(a, dt.datetime)) else None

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
        self.q_hi = serial(hi) if hi is not None else self.asof
        self.q_lo = max(self.open, serial(lo) if lo is not None else date_s(todate(self.q_hi).year, 1, 1))
        self.q_lo0 = self.q_lo - 1

    def price_at(self, field, p, d):
        if p <= 0:
            return 0
        best = None
        for j in self.jg:
            if j['p'] == p and j['d'] and isnum(j[field]) and j['d'] <= d:
                if best is None or j['d'] >= best['d']:
                    best = j if (best is None or j['d'] > best['d']) else best
        return best[field] if best else self.sp[p - 1][field]

    # ------------------------------------------------------------------------------------------------- 购进
    def calc_gd(self):
        self.gd = []
        for i, raw in enumerate(self.gj_raw, 1):
            r = dict(i=i)
            dr = raw['date']
            g = lambda k: raw.get(k)
            has = (g('date') not in (None, '') or tr(g('sup')) != '' or tr(g('prod')) != '' or g('qty') not in (None, '')
                   or g('amt') not in (None, ''))
            d = serial(dr) if (isnum(dr) or isinstance(dr, dt.datetime)) else 0
            r['has'], r['d'] = has, d
            r['mi'] = mi_of(d) if d else 0
            r['k'] = r['mi'] - self.open_mi if d else -1
            r['pre'] = 1 if (d and d < self.open) else 0
            r['sup'] = self.L_wl.idx(tr(g('sup')))
            r['p'] = self.L_sp.idx(tr(g('prod')))
            r['biz'] = self.L_sy.idx(tr(g('biz')))
            r['bt'] = self.sy[r['biz'] - 1]['type'] if r['biz'] else 0
            r['q'] = g('qty') if isnum(g('qty')) else 0
            r['cstd'] = self.price_at('cost', r['p'], d)
            r['price'] = g('price') if isnum(g('price')) else r['cstd']
            r['amt'] = g('amt') if isnum(g('amt')) else rnd(r['q'] * r['price'])
            rt_ = tr(g('region'))
            r['reg'] = self.L_reg.idx(rt_) if rt_ != '' else (self.sy[r['biz'] - 1]['reg'] if r['biz'] else 0)
            nn = lambda k: g(k) not in (None, '') and not isnum(g(k))
            err = 0
            if has:
                for cond, code in ((d == 0, 1), (r['sup'] == 0, 2), (r['p'] == 0, 3), (r['biz'] == 0, 4),
                                   (r['bt'] == ST['厂家直发'] and r['pre'] == 0, 5), (not isnum(g('qty')), 6),
                                   (nn('price') or nn('amt'), 7), (r['pre'] == 0 and (r['k'] < 0 or r['k'] >= NM), 8)):
                    if cond:
                        err = code
                        break
            r['err'] = err
            r['st'] = 1 if (has and err == 0) else 0
            r['bal'] = 1 if (r['st'] and r['pre'] == 0) else 0
            r['tr'] = 1 if (r['bal'] and r['bt'] in (ST['过票商业'], ST['自营'])) else 0
            r['bp'] = r['biz'] * 1000 + r['p'] if r['tr'] else 0
            warn = 0
            if has and err == 0:
                psup = self.sp[r['p'] - 1]['sup'] if r['p'] else 0
                for cond, code in ((r['pre'] == 1, 1), (rt_ != '' and self.L_reg.idx(rt_) == 0, 2),
                                   (r['p'] > 0 and psup > 0 and psup != r['sup'], 3)):
                    if cond:
                        warn = code
                        break
            r['warn'] = warn
            r['sk'] = d * SKM + OFFS['gd'] + i if r['bal'] else 0
            self.gd.append(r)

    # ------------------------------------------------------------------------------------------------- 资金台帐
    def calc_zd(self):
        self.zd = []
        n_inc = len(PL_INC_ITEMS)
        for i, raw in enumerate(self.zj_raw, 1):
            g = lambda k: raw.get(k)
            r = dict(i=i)
            dr = g('date')
            has = (dr not in (None, '') or tr(g('acct')) != '' or g('inc') not in (None, '') or g('out') not in (None, '')
                   or tr(g('cat')) != '')
            d = serial(dr) if (isnum(dr) or isinstance(dr, dt.datetime)) else 0
            r['has'], r['d'] = has, d
            r['mi'] = mi_of(d) if d else 0
            r['pre'] = 1 if (d and d < self.open) else 0
            r['acct'] = self.L_acc.idx(tr(g('acct')))
            r['cat'] = self.L_cat.idx(tr(g('cat')))
            ct = self.cat[r['cat'] - 1]['ct'] if r['cat'] else 0
            r['ct'] = ct
            cpli = self.cat[r['cat'] - 1]['pli'] if r['cat'] else self.cat[0]['pli']
            if ct == CT['费用']:
                r['pli'] = cpli if cpli > n_inc else PL_DEF[CT['费用']]
            elif ct == CT['其他收入']:
                r['pli'] = cpli if 1 <= cpli <= n_inc else PL_DEF[CT['其他收入']]
            else:
                r['pli'] = 0
            obj_t = tr(g('obj'))
            r['opid'] = self.obj_pid(obj_t)
            r['peer'] = self.L_acc.idx(tr(g('peer')))
            dt_ = tr(g('dept'))
            if dt_ != '':
                r['dept'] = self.L_dept.idx(dt_)
            elif r['opid'] // PIDM == 3:
                r['dept'] = self.ry[max(1, r['opid'] % PIDM) - 1]['dept']
            else:
                r['dept'] = 0
            r['inc'] = g('inc') if isnum(g('inc')) else 0
            r['out'] = g('out') if isnum(g('out')) else 0
            r['net'] = r['inc'] - r['out']
            ne = lambda k: g(k) not in (None, '')
            err = 0
            if has:
                for cond, code in ((d == 0, 1), (r['acct'] == 0, 2), (ne('inc') and ne('out'), 3),
                                   ((ne('inc') and not isnum(g('inc'))) or (ne('out') and not isnum(g('out'))), 4),
                                   (not ne('inc') and not ne('out'), 5)):
                    if cond:
                        err = code
                        break
            r['err'] = err
            r['st'] = 1 if (has and err == 0) else 0
            r['ok'] = 1 if (r['st'] and r['pre'] == 0) else 0
            pc = 0
            if r['st']:
                allowed = CT_OBJ.get(ct)
                typeok = True if allowed is None else (r['opid'] // PIDM in allowed)
                for cond, code in ((ct == 0, 1), (ct in CT_NEEDOBJ and obj_t == '', 2),
                                   (obj_t != '' and r['opid'] == 0 and ct != CT['内部转账'], 3),
                                   (r['opid'] > 0 and not typeok, 4),
                                   (ct == CT['内部转账'] and (r['peer'] == 0 or r['peer'] == r['acct']), 5)):
                    if cond:
                        pc = code
                        break
            r['pc'] = pc
            cls = 0 if r['ok'] == 0 else (99 if pc else ct)
            r['cls'] = cls
            r['peer_t2'] = r['peer'] if cls == CT['内部转账'] else 0
            r['prow'] = self.prow(r['opid'])
            n = r['net']
            r['tf'] = -n if cls in (CT['收货款'], CT['付货款']) else 0
            r['ff'] = n if cls == CT['付商业费用'] else 0
            r['w1f'] = n if cls == CT['发高开提成'] else 0
            r['w2f'] = n if cls == CT['发工资'] else 0
            r['hf'] = n if cls == CT['付返利红包'] else 0
            r['duf'] = -n if cls == CT['上游保证金'] else 0
            r['ddf'] = n if cls == CT['下游保证金'] else 0
            r['of'] = -n if cls == CT['往来款'] else 0
            r['lf'] = n if cls == CT['借款'] else 0
            r['eqf'] = n if cls == CT['股东往来'] else 0
            r['plx'] = -n if cls == CT['费用'] else (n if cls == CT['其他收入'] else 0)
            r['poolx'] = n if cls == CT['收货款'] else 0
            r['pend'] = -n if cls == 99 else 0
            warn = 0
            if has and err == 0:
                for cond, code in ((r['pre'] == 1, 1), (ct == CT['费用'] and cpli <= n_inc, 2),
                                   (ct == CT['其他收入'] and (cpli < 1 or cpli > n_inc), 4),
                                   (dt_ != '' and self.L_dept.idx(dt_) == 0, 3)):
                    if cond:
                        warn = code
                        break
            r['warn'] = warn
            r['sk'] = d * SKM + OFFS['zd'] + i if r['ok'] else 0
            r['skp'] = d * SKM + OFFS['zd'] + i if (r['ok'] and r['opid'] > 0 and pc == 0) else 0
            self.zd.append(r)

    # ------------------------------------------------------------------------------------------------- 期初库存、期初余额
    def calc_q(self):
        self.qk = []
        for raw in self.qk_raw:
            g = raw.get
            r = {}
            has = tr(g('biz')) != '' or tr(g('prod')) != '' or g('qty') not in (None, '') or g('amt') not in (None, '')
            r['biz'] = self.L_sy.idx(tr(g('biz')))
            bt = self.sy[r['biz'] - 1]['type'] if r['biz'] else 0
            r['p'] = self.L_sp.idx(tr(g('prod')))
            r['q'] = g('qty') if isnum(g('qty')) else 0
            r['price'] = g('price') if isnum(g('price')) else self.price_at('cost', r['p'], self.open)
            r['amt'] = g('amt') if isnum(g('amt')) else rnd(r['q'] * r['price'])
            nn = lambda k: g(k) not in (None, '') and not isnum(g(k))
            err = 0
            if has:
                for cond, code in ((r['biz'] == 0 or bt not in (ST['过票商业'], ST['自营']), 1), (r['p'] == 0, 2),
                                   (not isnum(g('qty')), 3), (nn('price') or nn('amt'), 4)):
                    if cond:
                        err = code
                        break
            r['err'] = err
            r['ok'] = 1 if (has and err == 0) else 0
            r['bp'] = r['biz'] * 1000 + r['p'] if r['ok'] else 0
            self.qk.append(r)
        item_dim = {QI['预付货款']: ('t', 1), QI['应付货款']: ('t', -1), QI['应收保证金']: ('du', 1), QI['应付保证金']: ('dd', 1),
                    QI['其他应收']: ('o', 1), QI['其他应付']: ('o', -1), QI['借款']: ('l', 1), QI['应付商业费用']: ('f', 1),
                    QI['应付高开提成']: ('w1', 1), QI['应付工资']: ('w2', 1), QI['应返红包']: ('h', 1), QI['库存商品（无数量）']: ('inv', 1)}
        need = [QI[x] for x in ('预付货款', '应付货款', '应收保证金', '应付保证金', '借款', '应付商业费用', '库存商品（无数量）')]
        self.qy = []
        for raw in self.qy_raw:
            g = raw.get
            r = {}
            it_t, obj_t = tr(g('item')), tr(g('obj'))
            has = it_t != '' or obj_t != '' or g('amt') not in (None, '')
            r['it'] = code_of(it_t, QY_ITEMS)
            r['opid'] = self.obj_pid(obj_t)
            r['odept'] = self.L_dept.idx(obj_t) if (r['opid'] == 0 and obj_t != '') else 0
            r['amt'] = g('amt') if isnum(g('amt')) else 0
            allowed = QY_OBJ.get(r['it'])
            typeok = True if allowed is None else (r['opid'] // PIDM in allowed)
            err = 0
            if has:
                for cond, code in ((r['it'] == 0, 1),
                                   (obj_t != '' and r['opid'] == 0 and not (r['it'] == QI['应付高开提成'] and r['odept'] > 0), 2),
                                   (r['opid'] > 0 and not typeok, 3), (not isnum(g('amt')), 4),
                                   (r['it'] in need and r['opid'] == 0, 5)):
                    if cond:
                        err = code
                        break
            r['err'] = err
            r['ok'] = 1 if (has and err == 0) else 0
            r['prow'] = self.prow(r['opid']) if r['ok'] else 0
            for dn in ('t', 'du', 'dd', 'o', 'l', 'f', 'w1', 'w2', 'h', 'inv'):
                r[dn] = 0
            if r['ok'] and r['it'] in item_dim:
                dn, s = item_dim[r['it']]
                r[dn] = s * r['amt']
            self.qy.append(r)

    # ------------------------------------------------------------------------------------------------- 后勤工资、红包、调整、商业费用单、盘点、发票
    def calc_small(self):
        self.gz = []
        keys_seen = set()
        for i, raw in enumerate(self.gz_raw, 1):
            g = raw.get
            r = dict(i=i)
            has = g('month') not in (None, '') or tr(g('name')) != '' or g('base') not in (None, '') or g('bonus') not in (None, '')
            m = month_in(g('month'))
            r['m'] = m
            r['mend'] = eomonth(m) if m else 0
            r['mi'] = mi_of(m) if m else 0
            r['ry'] = self.person(tr(g('name')))
            ry = self.ry[r['ry'] - 1] if r['ry'] else None
            for k in ('base', 'sen', 'ins1', 'ins2', 'ins3', 'ins4'):
                r[k] = g(k) if isnum(g(k)) else (ry[k] if ry else 0)
            for k in ('bonus', 'travel', 'oadd', 'adv', 'oded'):
                r[k] = g(k) if isnum(g(k)) else 0
            r['gross'] = r['base'] + r['sen'] + r['bonus'] + r['travel'] + r['oadd']
            r['ins'] = r['ins1'] + r['ins2'] + r['ins3'] + r['ins4']
            r['pay'] = r['gross'] - r['ins'] - r['adv'] - r['oded']
            r['exp'] = r['gross'] - r['ins'] - r['oded']
            r['key'] = r['ry'] * 10000 + r['mi'] - 24000 if (r['mi'] and r['ry']) else 0
            nn = any(g(k) not in (None, '') and not isnum(g(k)) for k in ('days', 'base', 'sen', 'bonus', 'travel', 'oadd', 'ins1',
                                                                            'ins2', 'ins3', 'ins4', 'adv', 'oded'))
            err = 0
            if has:
                for cond, code in ((m == 0, 1), (r['ry'] == 0, 2), (nn, 3), (r['mend'] < self.open, 4), (r['key'] in keys_seen, 5)):
                    if cond:
                        err = code
                        break
            keys_seen.add(r['key'])
            r['err'] = err
            r['ok'] = 1 if (has and err == 0) else 0
            r['pid'] = 3 * PIDM + r['ry'] if r['ok'] else 0
            r['prow'] = self.prow(r['pid'])
            self.gz.append(r)
        self.hb = []
        for raw in self.hb_raw:
            g = raw.get
            r = {}
            has = g('month') not in (None, '') or tr(g('cus')) != '' or g('amt') not in (None, '') or g('qty') not in (None, '')
            m = month_in(g('month'))
            r['m'], r['mend'], r['mi'] = m, (eomonth(m) if m else 0), (mi_of(m) if m else 0)
            r['cus'] = self.L_kh.idx(tr(g('cus')))
            r['p'] = self.L_sp.idx(tr(g('prod')))
            if isnum(g('amt')):
                r['amt'] = g('amt')
            elif isnum(g('qty')) and isnum(g('unit')):
                r['amt'] = rnd(g('qty') * g('unit'))
            else:
                r['amt'] = 0
            nn = any(g(k) not in (None, '') and not isnum(g(k)) for k in ('qty', 'unit', 'amt'))
            err = 0
            if has:
                for cond, code in ((m == 0, 1), (r['cus'] == 0, 2), (nn, 3),
                                   (not isnum(g('amt')) and not (isnum(g('qty')) and isnum(g('unit'))), 4), (r['mend'] < self.open, 5)):
                    if cond:
                        err = code
                        break
            r['err'] = err
            r['ok'] = 1 if (has and err == 0) else 0
            r['pid'] = PIDM + r['cus'] if r['ok'] else 0
            r['prow'] = self.prow(r['pid'])
            sp = self.kh[r['cus'] - 1]['sp'] if r['cus'] else 0
            r['dept'] = self.ry[sp - 1]['dept'] if sp else 0
            self.hb.append(r)
        from ledger89c import TZ_EFF
        self.tz = []
        for i, raw in enumerate(self.tz_raw, 1):
            g = raw.get
            r = dict(i=i)
            has = g('date') not in (None, '') or tr(g('obj')) != '' or tr(g('atype')) != '' or g('amt') not in (None, '')
            dr = g('date')
            d = serial(dr) if (isnum(dr) or isinstance(dr, dt.datetime)) else 0
            r['d'], r['mi'] = d, (mi_of(d) if d else 0)
            r['at'] = code_of(tr(g('atype')), TZ_TYPES)
            r['opid'] = self.obj_pid(tr(g('obj')))
            r['amt'] = g('amt') if isnum(g('amt')) else 0
            allowed = TZ_OBJ.get(r['at'])
            typeok = True if allowed is None else (r['opid'] // PIDM in allowed)
            err = 0
            if has:
                for cond, code in ((d == 0, 1), (r['opid'] == 0, 2), (r['at'] == 0, 3), (not typeok, 4), (not isnum(g('amt')), 5),
                                   (d < self.open, 6)):
                    if cond:
                        err = code
                        break
            r['err'] = err
            r['ok'] = 1 if (has and err == 0) else 0
            r['prow'] = self.prow(r['opid']) if r['ok'] else 0
            for dn in ('t', 'w1', 'f'):
                r[dn] = 0
            r['credit'] = 0
            if r['ok'] and r['at'] in TZ_EFF:
                dn, s, _pl, _ps, cr = TZ_EFF[r['at']]
                r[dn] = s * r['amt']
                r['credit'] = r['amt'] if cr else 0
            r['sk'] = d * SKM + OFFS['tz'] + i if r['ok'] else 0
            self.tz.append(r)
        self.fy = []
        for raw in self.fy_raw:
            g = raw.get
            r = {}
            has = g('month') not in (None, '') or tr(g('biz')) != '' or any(g(k) not in (None, '') for k in FY_FEES)
            m = month_in(g('month'))
            r['m'] = m
            r['k'] = mi_of(m) - self.open_mi if m else -1
            r['biz'] = self.L_sy.idx(tr(g('biz')))
            for k in FY_FEES:
                r[k] = g(k) if isnum(g(k)) else 0
            r['tot'] = sum(r[k] for k in FY_FEES)
            nn = any(g(k) not in (None, '') and not isnum(g(k)) for k in FY_FEES)
            err = 0
            if has:
                for cond, code in ((m == 0, 1), (r['biz'] == 0, 2), (nn, 3), (r['k'] < 0 or r['k'] >= NM, 4)):
                    if cond:
                        err = code
                        break
            r['err'] = err
            r['ok'] = 1 if (has and err == 0) else 0
            r['bk'] = r['biz'] * 1000 + r['k'] if r['ok'] else -1
            self.fy.append(r)
        self.fp = {}
        for side, rows_ in (('fj', self.jx_raw), ('fx', self.xx_raw)):
            out = []
            for raw in rows_:
                g = raw.get
                r = {}
                has = tr(g('biz')) != '' or g('date') not in (None, '') or g('amt') not in (None, '')
                dr = g('date')
                d = serial(dr) if (isnum(dr) or isinstance(dr, dt.datetime)) else 0
                r['d'], r['mi'] = d, (mi_of(d) if d else 0)
                r['biz'] = self.L_sy.idx(tr(g('biz')))
                r['amt'] = g('amt') if isnum(g('amt')) else 0
                r['tax'] = g('tax') if isnum(g('tax')) else 0
                err = 0
                if has:
                    for cond, code in ((r['biz'] == 0, 1), (d == 0, 2), (not isnum(g('amt')), 3)):
                        if cond:
                            err = code
                            break
                r['err'] = err
                r['ok'] = 1 if (has and err == 0) else 0
                out.append(r)
            self.fp[side] = out

    # ------------------------------------------------------------------------------------------------- 销售 (期初应收 block 1, 销售 block 2)
    def calc_xd_base(self):
        self.xd = []
        free_t = (XT['赠送'], XT['样品'], XT['调拨'])
        for i in range(1, NXD + 1):
            blk1 = i <= N_QA
            raw = self.qa_raw[i - 1] if blk1 else self.xs_raw[i - N_QA - 1]
            g = raw.get
            r = dict(i=i, blk=1 if blk1 else 2)
            biz_t, cus_t, sp_t, prod_t = tr(g('biz')), tr(g('obj') if blk1 else g('cus')), tr(g('sp')), tr(g('prod'))
            inv_t, settle_t = tr(g('inv')), tr(g('settle'))
            xtype_t = '' if blk1 else tr(g('xtype'))
            tobiz_t = '' if blk1 else tr(g('tobiz'))
            ne = lambda k: g(k) not in (None, '')
            has = ne('date') or biz_t != '' or cus_t != '' or prod_t != '' or ne('qty') or ne('amt')
            dr = g('date')
            d = serial(dr) if (isnum(dr) or isinstance(dr, dt.datetime)) else 0
            r.update(has=has, d=d, mi=(mi_of(d) if d else 0))
            r['k'] = r['mi'] - self.open_mi if d else -1
            r['biz'] = self.L_sy.idx(biz_t)
            r['bt'] = self.sy[r['biz'] - 1]['type'] if r['biz'] else 0
            r['cus'] = self.L_kh.idx(cus_t)
            if blk1:
                r['pid0'] = self.obj_pid(cus_t)
            else:
                r['pid0'] = PIDM + r['cus'] if r['cus'] else 0
            r['spx'] = self.person(sp_t)
            r['sp'] = r['spx'] if sp_t != '' else (self.kh[r['cus'] - 1]['sp'] if r['cus'] else 0)
            ry = self.ry[r['sp'] - 1] if r['sp'] else None
            r['rt'] = ry['rtype'] if ry else 0
            r['mode'] = ry['mode'] if ry else 1
            r['p'] = self.L_sp.idx(prod_t)
            r['xt'] = 1 if blk1 else (1 if xtype_t == '' else code_of(xtype_t, XS_TYPES))
            r['tb'] = 0 if blk1 else self.L_sy.idx(tobiz_t)
            r['tbt'] = self.sy[r['tb'] - 1]['type'] if r['tb'] else 0
            r['q'] = g('qty') if isnum(g('qty')) else 0
            free = r['xt'] in free_t
            r['gh'] = self.price_at('gh', r['p'], d)
            r['price'] = 0 if free else (g('price') if isnum(g('price')) else r['gh'])
            nn = lambda k: ne(k) and not isnum(g(k))
            st = (code_of(settle_t, SETTLES) if settle_t != '' else
                  (3 if r['mode'] == 2 else (self.kh[r['cus'] - 1]['settle'] if r['cus'] else 1)))
            r['st'] = st
            err = 0
            if has:
                for cond, code in ((d == 0, 1), (not blk1 and d < self.open, 2), (not blk1 and (r['k'] < 0 or r['k'] >= NM), 3),
                                   ((r['biz'] == 0) if not blk1 else (biz_t != '' and r['biz'] == 0), 4),
                                   (not blk1 and r['cus'] == 0, 5), (blk1 and r['pid0'] == 0, 13),
                                   ((not blk1 and r['p'] == 0) or (prod_t != '' and r['p'] == 0), 6),
                                   (not blk1 and not isnum(g('qty')), 7),
                                   (nn('price') or nn('amt') or nn('dj') or (not blk1 and nn('exp')) or nn('qty'), 8),
                                   (r['xt'] == 0, 9), (r['xt'] == XT['调拨'] and (r['tb'] == 0 or r['tb'] == r['biz']), 10),
                                   (settle_t != '' and code_of(settle_t, SETTLES) == 0, 11), (sp_t != '' and r['spx'] == 0, 12),
                                   (blk1 and not isnum(g('amt')) and not (isnum(g('qty')) and r['p'] > 0), 14),
                                   (r['bt'] == ST['厂家直发'] and st == 3, 15)):
                    if cond:
                        err = code
                        break
            r['err'] = err
            ok = 1 if (has and err == 0) else 0
            r['ok'] = ok
            r['amt'] = 0 if (ok == 0 or free) else (g('amt') if isnum(g('amt')) else rnd(r['q'] * r['price']))
            r['djp'] = g('dj') if isnum(g('dj')) else self.price_at('dj', r['p'], d)
            r['djamt'] = 0 if (free or not ok) else (rnd(r['q'] * r['djp']) if r['rt'] == RT['业务员'] else r['amt'])
            r['gk'] = r['amt'] - r['djamt'] if r['rt'] == RT['业务员'] else 0
            r['inv'] = 0 if inv_t == '否' else 1
            r['cstd'] = self.price_at('cost', r['p'], d)
            r['okey'] = 0 if blk1 else (d * 10000000 + r['biz'] * 10000 + r['cus'] if (d and r['biz'] and r['cus']) else 0)
            r['exp'] = 0 if blk1 else (g('exp') if isnum(g('exp')) else 0)
            r['key'] = d * SKM + i if d else 0
            warn = 0
            if has and err == 0:
                nump = isnum(g('price')) or isnum(g('amt'))
                for cond, code in ((r['sp'] == 0 and not blk1, 1),
                                   (not blk1 and not nump and r['xt'] not in free_t and r['gh'] > 0, 2),
                                   (not blk1 and not nump and r['xt'] not in free_t and r['gh'] == 0, 3),
                                   (r['rt'] == RT['业务员'] and (r['amt'] - r['djamt']) * (1 if r['q'] > 0 else (-1 if r['q'] < 0 else 0)) < -0.005, 4),
                                   (inv_t != '' and inv_t not in ('是', '否'), 5),
                                   (not blk1 and r['p'] > 0 and self.sp[r['p'] - 1]['stop'] == 1, 6)):
                    if cond:
                        warn = code
                        break
            r['warn'] = warn
            r['sk'] = r['key'] if ok else 0
            self.xd.append(r)
        # 快递: the 单据's 底价 (ok rows with the same key)
        odj = defaultdict(float)
        for r in self.xd:
            if r['ok'] and r['okey']:
                odj[r['okey']] += r['djamt']
        for r in self.xd:
            r['odj'] = odj[r['okey']] if r['okey'] else 0
            b = self.sy[r['biz'] - 1] if r['biz'] else None
            r['exr'] = b['s_exp'] if b else 0
            if r['exr'] == 1:
                r['eshare'] = 0 if r['odj'] >= b['e_hi'] else (b['e_half'] if r['odj'] >= b['e_mid'] else 1)
            elif r['exr'] == 2:
                r['eshare'] = 1
            else:
                r['eshare'] = 0
            r['expsp'] = rnd(r['exp'] * r['eshare']) if (r['ok'] and r['rt'] == RT['业务员']) else 0
            if r['ok'] and r['rt'] == RT['业务员'] and b:
                rate = b['s_inv'] if r['inv'] == 1 else b['s_noinv']
                r['burden'] = rnd(r['djamt'] * b['s_dj'] + max(0, r['gk']) * rate) + r['expsp']
            else:
                r['burden'] = 0
            r['net'] = r['gk'] - r['burden'] if (r['ok'] and r['rt'] == RT['业务员'] and r['st'] != 3) else 0
            r['tr'] = 1 if (r['ok'] and r['blk'] == 2 and r['bt'] in (ST['过票商业'], ST['自营'])) else 0
            r['oq'] = r['q'] if (r['tr'] and r['xt'] != XT['调拨']) else 0
            r['bp'] = r['biz'] * 1000 + r['p'] if r['tr'] else 0
            r['tbp'] = (r['tb'] * 1000 + r['p'] if (r['tr'] and r['xt'] == XT['调拨'] and r['tbt'] in (ST['过票商业'], ST['自营']))
                        else 0)
            r['dept'] = self.ry[r['sp'] - 1]['dept'] if r['sp'] else 0
            r['reg'] = self.kh[r['cus'] - 1]['reg'] if r['cus'] else 0
            r['sup'] = b['sup'] if (b and r['bt'] == ST['厂家直发']) else 0
            p = self.sp[r['p'] - 1] if r['p'] else None
            r['tc'] = (rnd(r['djamt'] * self.ry[r['sp'] - 1]['tc']) if (p and p['tc'] == 1) else 0) \
                if (r['ok'] and r['blk'] == 2 and r['rt'] == RT['业务员'] and r['xt'] == XT['销售'] and r['p'] > 0) else 0
            fe = r['ok'] and r['blk'] == 2 and r['bt'] == ST['过票商业'] and r['xt'] != XT['调拨'] and r['q'] > 0
            r['fe'] = fe
            if fe:
                b1 = max(1, b['b1'])
                r['b1'] = (r['amt'], r['amt'] if r['inv'] == 1 else 0, r['q'] * r['cstd'])[b1 - 1]
                r['b2'] = r['amt'] if r['inv'] == 1 else 0
                r['b3'] = ((r['amt'] - r['djamt'] if b['b3'] == 2 else r['amt'] - r['q'] * r['cstd']) if r['inv'] == 1 else 0)
                r['b4'] = 0 if r['inv'] == 1 else r['amt']
            else:
                r['b1'] = r['b2'] = r['b3'] = r['b4'] = 0
        # 纸张费: the first ok row of a 单据
        seen = {}
        for r in self.xd:
            if r['ok'] and r['okey']:
                seen.setdefault(r['okey'], []).append(r['key'])
        for r in self.xd:
            r['pf'] = (1 if r['key'] == min(seen[r['okey']]) else 0) if (r['fe'] and r['okey']) else 0

    # ------------------------------------------------------------------------------------------------- 库存 (加权平均 by 商品 and month; 数量 by 商业)
    def calc_kd(self):
        self.kd = {}
        qo = defaultdict(float)
        vo = defaultdict(float)
        for r in self.qk:
            if r['ok']:
                qo[r['p']] += r['q']
                vo[r['p']] += r['amt']
        qin = defaultdict(float)
        vin = defaultdict(float)
        for r in self.gd:
            if r['tr']:
                qin[(r['p'], r['k'])] += r['q']
                vin[(r['p'], r['k'])] += r['amt']
        qout = defaultdict(float)
        for r in self.xd:
            if r['oq']:
                qout[(r['p'], r['k'])] += r['oq']
        for p in range(1, N_SP + 1):
            q0, v0, back = qo[p], vo[p], 0
            for k in range(NM):
                qi, vi = qin[(p, k)], vin[(p, k)]
                mend = eomonth(self.open, k)
                if q0 + qi > 0:
                    avg = (v0 + vi) / (q0 + qi)
                elif qi > 0:
                    avg = vi / qi
                elif back > 0:
                    avg = back
                else:
                    avg = self.price_at('cost', p, mend)
                qo_ = qout[(p, k)]
                vout = qo_ * avg
                self.kd[(p, k)] = dict(qo=q0, vo=v0, qin=qi, vin=vi, avg=avg, qout=qo_, vout=vout, qc=q0 + qi - qo_,
                                       vc=v0 + vi - vout, mend=mend)
                q0, v0, back = q0 + qi - qo_, v0 + vi - vout, avg
        for r in self.xd:
            r['avg'] = self.kd[(r['p'], r['k'])]['avg'] if (r['blk'] == 2 and r['p'] > 0 and 0 <= r['k'] < NM) else 0
            if r['ok'] == 0 or r['blk'] == 1 or r['xt'] == XT['调拨']:
                r['cost'] = 0
            elif r['bt'] == ST['厂家直发']:
                r['cost'] = rnd(r['q'] * r['cstd'])
            elif r['bt'] > 0:
                r['cost'] = rnd(r['q'] * r['avg'])
            else:
                r['cost'] = 0
            if r['ok'] == 0:
                r['ar'] = 0
            elif r['blk'] == 1:
                r['ar'] = r['amt']
            elif r['xt'] in (XT['赠送'], XT['样品'], XT['调拨']):
                r['ar'] = 0
            elif r['bt'] == ST['厂家直发']:
                r['ar'] = r['amt'] - r['cost']
            elif r['st'] == 3:
                r['ar'] = r['djamt'] + r['burden']
            else:
                r['ar'] = r['amt']
            if r['ok'] == 0:
                r['pid'] = 0
            elif r['blk'] == 1:
                r['pid'] = r['pid0']
            elif r['bt'] == ST['厂家直发'] or r['st'] == 2:
                r['pid'] = 2 * PIDM + r['biz']
            elif r['st'] == 3:
                r['pid'] = 3 * PIDM + r['sp']
            else:
                r['pid'] = r['pid0']
            r['prow'] = self.prow(r['pid'])
            r['arpos'] = max(0, r['ar']) if r['pid'] > 0 else 0
            r['arneg'] = max(0, -r['ar']) if r['pid'] > 0 else 0
        cum = defaultdict(list)
        for r in self.xd:
            if r['arpos'] > 0:
                cum[r['pid']].append((r['key'], r['arpos']))
        for r in self.xd:
            r['cumb'] = sum(a for kk, a in cum[r['pid']] if kk < r['key']) if r['arpos'] > 0 else 0

    def stock_qty(self, bp, X):
        """quantity of 商业×商品 bp at the end of day X (期初＋购进－销售＋调入)"""
        q = sum(r['q'] for r in self.qk if r['bp'] == bp)
        q += sum(r['q'] for r in self.gd if r['bp'] == bp and r['d'] <= X)
        q -= sum(r['q'] for r in self.xd if r['bp'] == bp and r['d'] <= X)
        q += sum(r['q'] for r in self.xd if r['tbp'] == bp and r['d'] <= X)
        return q

    # ------------------------------------------------------------------------------------------------- 往来: 先欠先还 pools, then each sale's paid share
    def pool(self, prow_, X):
        p = -sum(r['tf'] for r in self.zd if r['prow'] == prow_ and r['d'] <= X)
        p += sum(r['credit'] for r in self.tz if r['prow'] == prow_ and r['d'] <= X)
        p += sum(r['arneg'] for r in self.xd if r['prow'] == prow_ and r['d'] <= X)
        return rnd(p)

    def calc_paid(self):
        pools = {}
        for X, name in ((self.mend, 'e'), (self.mstart0, 's'), (self.q_hi, 'q')):
            for prow_ in {r['prow'] for r in self.xd if r['arpos'] > 0}:
                pools[(prow_, name)] = self.pool(prow_, X) if self.party_first(prow_) else 0
        self.pools = pools
        for r in self.xd:
            for t, X, nm in (('pe', self.mend, 'e'), ('ps', self.mstart0, 's'), ('pq', self.q_hi, 'q')):
                if r['arpos'] > 0 and r['d'] <= X:
                    r[t] = max(0, min(r['arpos'], pools[(r['prow'], nm)] - r['cumb']))
                else:
                    r[t] = 0

            def wf(pv, X):
                if r['net'] == 0 or r['d'] > X:
                    return 0
                if r['blk'] == 2 and r['st'] == 2 and r['bt'] != ST['厂家直发']:
                    return 1
                if r['arpos'] > 0:
                    return pv / r['arpos']
                return 1
            r['wfe'] = wf(r['pe'], self.mend)
            r['wfs'] = wf(r['ps'], self.mstart0)
            inm = r['blk'] == 2 and self.mstart0 < r['d'] <= self.mend
            r['due'] = r['net'] if inm else 0
            r['hold'] = r['net'] * (1 - r['wfe']) if inm else 0
            r['back'] = r['net'] * (r['wfe'] - r['wfs']) if r['d'] <= self.mstart0 else 0
            r['rel'] = r['due'] - r['hold'] + r['back']
            r['unrel'] = r['net'] * (1 - r['wfe']) if r['d'] <= self.mend else 0
            r['opene'] = r['arpos'] - r['pe'] if (r['arpos'] > 0 and r['d'] <= self.mend) else 0
            if r['pid'] == 0:
                r['gbiz'] = 0
            elif r['biz'] > 0:
                r['gbiz'] = r['biz']
            elif r['pid'] // PIDM == 2:
                r['gbiz'] = r['pid'] % PIDM
            else:
                r['gbiz'] = 0
            r['openq'] = r['arpos'] - r['pq'] if (r['arpos'] > 0 and r['d'] <= self.q_hi) else 0
            r['days'] = self.kh[r['pid'] % PIDM - 1]['days'] if r['pid'] // PIDM == 1 else self.days_default
            r['odq'] = r['openq'] if (r['openq'] > 0.005 and r['d'] + r['days'] < self.q_hi) else 0
            r['age'] = self.q_hi - r['d'] if r['openq'] > 0.005 else -1

    def party_first(self, prow_):
        t, j = self.party_of(prow_)
        names = {1: self.L_kh, 2: self.L_sy, 3: self.L_ry, 4: self.L_wl}[t]
        return names.first(j)

    @staticmethod
    def party_of(prow_):
        if prow_ <= N_KH:
            return 1, prow_
        if prow_ <= N_KH + N_SY:
            return 2, prow_ - N_KH
        if prow_ <= N_KH + N_SY + N_RY:
            return 3, prow_ - N_KH - N_SY
        return 4, prow_ - N_KH - N_SY - N_RY

    # ------------------------------------------------------------------------------------------------- 商业费用 (each 商业 × month)
    def calc_sd(self):
        self.sd = {}
        for b in range(1, N_SY + 1):
            S = self.sy[b - 1]
            for k in range(NM):
                rows = [r for r in self.xd if r['biz'] == b and r['k'] == k]
                B = {n: sum(r[n] for r in rows) for n in ('b1', 'b2', 'b3', 'b4', 'pf')}
                f1 = S['r1'] * B['b1']
                f2 = S['r2'] * B['b2']
                b3 = B['b3']
                f3 = min(max(0, b3), S['t3']) * S['r3a'] + max(0, max(0, b3) - S['t3']) * S['r3b']
                f4 = S['r4'] * B['b4']
                f6 = S['paper'] * B['pf']
                calc = f1 + f2 + f3 + f4 + f6
                er3 = f3 / b3 if b3 > 0 else 0
                bills = [f for f in self.fy if f['ok'] and f['bk'] == b * 1000 + k]
                y = {n: sum(f[n] for f in bills) for n in FY_FEES}
                ytot = sum(y.values())
                fee = rnd(ytot if bills else calc)
                factor = fee / calc if calc > 0 else 0
                unal = 0 if calc > 0 else fee
                burden = sum(r['burden'] for r in rows if r['blk'] == 2)
                sales = sum(r['amt'] for r in rows if r['blk'] == 2)
                self.sd[(b, k)] = dict(b1=B['b1'], b2=B['b2'], b3=b3, b4=B['b4'], np=B['pf'], f1=f1, f2=f2, f3=f3, f4=f4, f6=f6,
                                       calc=calc, er3=er3, bill=len(bills), ytot=ytot, fee=fee, factor=factor, unal=unal,
                                       burden=burden, sales=sales, mend=eomonth(self.open, k), **{'y' + n: v for n, v in y.items()})
        for r in self.xd:
            if r['fe'] and 0 <= r['k'] < NM:
                S = self.sy[r['biz'] - 1]
                sd = self.sd[(r['biz'], r['k'])]
                r['feec'] = S['r1'] * r['b1'] + S['r2'] * r['b2'] + sd['er3'] * r['b3'] + S['r4'] * r['b4'] + S['paper'] * r['pf']
            else:
                r['feec'] = 0
            r['fee'] = 0 if r['feec'] == 0 else r['feec'] * self.sd[(r['biz'], r['k'])]['factor']

    # ------------------------------------------------------------------------------------------------- 往来底稿
    def calc_wd(self):
        self.wd = {}
        sxd = lambda col, prow_, cond=lambda r: True: sum(r[col] for r in self.xd if r['prow'] == prow_ and cond(r))
        for i in range(1, N_PARTY + 1):
            t, j = self.party_of(i)
            first = {1: self.L_kh, 2: self.L_sy, 3: self.L_ry, 4: self.L_wl}[t].first(j)
            w = dict(t=t, j=j, first=first)
            if not first:
                self.wd[i] = w
                continue
            qyrows = [q for q in self.qy if q['prow'] == i]
            t0 = rnd(sxd('ar', i, lambda r: r['blk'] == 1) + sum(q['t'] for q in qyrows))
            w['t0'] = t0

            def T(X):
                v = t0 + sxd('ar', i, lambda r: r['blk'] == 2 and r['d'] <= X)
                if t == 4:
                    v -= sum(g['amt'] for g in self.gd if g['sup'] == j and g['bal'] and g['d'] <= X)
                v += sum(z['tf'] for z in self.zd if z['prow'] == i and z['d'] <= X)
                v += sum(z['t'] for z in self.tz if z['prow'] == i and z['d'] <= X)
                return rnd(v)
            w['te'], w['tq'], w['tq0'] = T(self.mend), T(self.q_hi), T(self.q_lo0)
            w['poole'], w['pools'], w['poolq'] = self.pool(i, self.mend), self.pool(i, self.mstart0), self.pool(i, self.q_hi)
            inq = lambda r: self.q_lo0 < r['d'] <= self.q_hi
            w['qsale'] = rnd(sxd('ar', i, lambda r: r['blk'] == 2 and inq(r)))
            w['qpur'] = rnd(sum(g['amt'] for g in self.gd if g['sup'] == j and g['bal'] and inq(g))) if t == 4 else 0
            w['qcash'] = rnd(sum(z['tf'] for z in self.zd if z['prow'] == i and inq(z)))
            w['qadj'] = rnd(sum(z['t'] for z in self.tz if z['prow'] == i and inq(z)))
            w['qopen'] = rnd(sxd('openq', i))
            w['qod'] = rnd(sxd('odq', i))
            for key, lo, hi in (('a1', -1, 30), ('a2', 30, 90), ('a3', 90, 180), ('a4', 180, 100000)):
                w[key] = rnd(sxd('openq', i, lambda r: lo < r['age'] <= hi))
            dims_of = {1: ['h', 'o', 'dd'], 2: ['f', 'o', 'du', 'dd'], 3: ['w1', 'w2', 'o'], 4: ['o', 'du', 'dd', 'l']}[t]

            def bal(dim, X):
                q = sum(r[dim] for r in qyrows)
                zs = lambda col: sum(z[col] for z in self.zd if z['prow'] == i and z['d'] <= X)
                if dim == 'f':
                    return rnd(q + sum(v['fee'] for (b, k), v in self.sd.items() if b == j and v['mend'] <= X)
                               + sum(z['f'] for z in self.tz if z['prow'] == i and z['d'] <= X) + zs('ff'))
                if dim == 'w1':
                    return rnd(q + sum(r['net'] for r in self.xd if r['sp'] == j and r['blk'] == 1)
                               + sum(r['net'] for r in self.xd if r['sp'] == j and r['blk'] == 2 and r['d'] <= X)
                               + sum(r['tc'] for r in self.xd if r['sp'] == j and r['d'] <= X)
                               + sum(z['w1'] for z in self.tz if z['prow'] == i and z['d'] <= X) + zs('w1f'))
                if dim == 'w2':
                    return rnd(q + sum(g['pay'] for g in self.gz if g['prow'] == i and g['mend'] <= X) + zs('w2f'))
                if dim == 'h':
                    return rnd(q + sum(h['amt'] for h in self.hb if h['prow'] == i and h['mend'] <= X) + zs('hf'))
                if dim == 'o':
                    return rnd(q + zs('of') - sum(g['adv'] for g in self.gz if g['prow'] == i and g['mend'] <= X))
                return rnd(q + zs(dim + 'f'))
            for dim in ('f', 'w1', 'w2', 'h', 'o', 'du', 'dd', 'l'):
                for suf, X in (('e', self.mend), ('q', self.q_hi), ('q0', self.q_lo0)):
                    w[dim + suf] = bal(dim, X) if dim in dims_of else 0
            w['inv0'] = rnd(sum(q['inv'] for q in qyrows)) if t == 2 else 0
            w['eqe'] = rnd(sum(z['eqf'] for z in self.zd if z['prow'] == i and z['d'] <= self.mend)) if t == 4 else 0
            w['hold'] = rnd(sum(r['unrel'] for r in self.xd if r['sp'] == j)) if t == 3 else 0
            self.wd[i] = w

    # ------------------------------------------------------------------------------------------------- 人员底稿 (首页 month)
    def calc_rd(self):
        self.rd = {}
        inm = lambda d: self.mstart0 < d <= self.mend
        for j in range(1, N_RY + 1):
            if not self.L_ry.first(j):
                self.rd[j] = dict(first=0)
                continue
            xs_ = [r for r in self.xd if r['sp'] == j]
            o = dict(first=1)
            o['sales'] = rnd(sum(r['amt'] for r in xs_ if r['blk'] == 2 and inm(r['d'])))
            o['dj'] = rnd(sum(r['djamt'] for r in xs_ if r['blk'] == 2 and r['rt'] == 1 and inm(r['d'])))
            o['gk'] = rnd(sum(r['gk'] for r in xs_ if r['blk'] == 2 and inm(r['d'])))
            o['bur'] = rnd(sum(r['burden'] for r in xs_ if r['blk'] == 2 and inm(r['d'])))
            for k in ('due', 'hold', 'back'):
                o[k] = rnd(sum(r[k] for r in xs_))
            o['adj'] = rnd(sum(z['w1'] for z in self.tz if z['prow'] == N_KH + N_SY + j and inm(z['d'])))
            o['tc'] = rnd(sum(r['tc'] for r in xs_ if inm(r['d'])))
            o['tcb'] = rnd(sum(r['djamt'] for r in xs_ if r['tc'] != 0 and inm(r['d'])))
            o['pay'] = o['due'] - o['hold'] + o['back'] + o['adj']
            o['m3ar'] = rnd(sum(r['ar'] for r in xs_ if r['st'] == 3 and r['blk'] == 2 and inm(r['d'])))
            o['paid'] = rnd(-sum(z['w1f'] for z in self.zd if z['prow'] == N_KH + N_SY + j and inm(z['d'])))
            ry = self.ry[j - 1]
            o['act'] = 1 if (ry['rtype'] == RT['业务员'] and (abs(o['sales']) + abs(o['due']) + abs(o['hold']) + abs(o['back'])
                                                            + abs(o['adj']) + abs(o['tc']) + abs(o['m3ar'])) >= 0.005) else 0
            self.rd[j] = o

    # ------------------------------------------------------------------------------------------------- 月度底稿 (利润表 by month) and accounts
    def calc_md(self):
        self.md = {}
        E = {n: f'e{i + 1}' for i, n in enumerate(PL_EXP_ITEMS)}
        for k in range(NM):
            m = self.open_mi + k
            zpl = lambda item, ct: sum(z['plx'] for z in self.zd if z['pli'] == PLI[item] and z['mi'] == m and z['cls'] == CT[ct])
            tzs = lambda t: sum(z['amt'] for z in self.tz if z['at'] == TT[t] and z['mi'] == m and z['ok'])
            xk = [r for r in self.xd if r['blk'] == 2 and r['k'] == k]
            o = dict(mi=m, y=(m - 1) // 12, m=(m - 1) % 12 + 1)
            o['sales'] = rnd(sum(r['amt'] for r in xk) - tzs('客户折让'))
            o['rebate'] = rnd(zpl('营业返利', '其他收入') + tzs('厂家返利'))
            o['oinc'] = rnd(zpl('其他收入', '其他收入'))
            o['mat'] = rnd(sum(r['cost'] for r in xk))
            o['dist'] = rnd(sum(v['fee'] for (b, kk), v in self.sd.items() if kk == k) + zpl('配送成本', '费用') + tzs('商业费用调整')
                            - sum(r['burden'] for r in xk))
            o['rpt'] = rnd(sum(r['gk'] for r in xk) + sum(r['tc'] for r in self.xd if r['k'] == k)
                           + sum(h['amt'] for h in self.hb if h['mi'] == m and h['ok']) + zpl('返点成本', '费用')
                           + tzs('业务员补发') - tzs('业务员扣款'))
            for n, key in E.items():
                v = zpl(n, '费用')
                if n == '薪酬':
                    v += sum(g['exp'] for g in self.gz if g['mi'] == m and g['ok'])
                if n == '坏账损失':
                    v += tzs('坏账核销')
                o[key] = rnd(v)
            o['rev'] = o['sales'] + o['rebate'] + o['oinc']
            o['cost'] = o['mat'] + o['dist'] + o['rpt']
            o['exp'] = sum(o[key] for key in E.values())
            o['gp'] = o['rev'] - o['cost']
            o['profit'] = o['gp'] - o['exp']
            o['eq'] = rnd(sum(z['eqf'] for z in self.zd if z['mi'] == m))
            o['unal'] = rnd(sum(v['unal'] for (b, kk), v in self.sd.items() if kk == k))
            o['gk'] = rnd(sum(r['gk'] for r in xk))
            o['tc'] = rnd(sum(r['tc'] for r in self.xd if r['k'] == k))
            o['dj'] = rnd(sum(r['djamt'] for r in xk))
            self.md[k] = o
        self.ac = {}
        for j in range(1, N_ACC + 1):
            a = self.acc[j - 1]
            if not self.L_acc.first(j):
                self.ac[j] = dict(first=0)
                continue

            def bal(X):
                return rnd(a['open'] + sum(z['net'] for z in self.zd if z['acct'] == j and z['ok'] and z['d'] <= X)
                           - sum(z['net'] for z in self.zd if z['peer_t2'] == j and z['d'] <= X))

            def flow(lo, hi, col, other):
                return rnd(sum(z[col] for z in self.zd if z['acct'] == j and z['ok'] and lo < z['d'] <= hi)
                           + sum(z[other] for z in self.zd if z['peer_t2'] == j and lo < z['d'] <= hi))
            self.ac[j] = dict(first=1, open=a['open'], be=bal(self.mend), bs=bal(self.mstart0), bq0=bal(self.q_lo0), bq=bal(self.q_hi),
                              ine=flow(self.mstart0, self.mend, 'inc', 'out'), oute=flow(self.mstart0, self.mend, 'out', 'inc'),
                              inq=flow(self.q_lo0, self.q_hi, 'inc', 'out'), outq=flow(self.q_lo0, self.q_hi, 'out', 'inc'))

    # ------------------------------------------------------------------------------------------------- everything
    def run(self):
        self.calc_gd()
        self.calc_zd()
        self.calc_q()
        self.calc_small()
        self.calc_xd_base()
        self.set_view()
        self.calc_kd()
        self.calc_paid()
        self.calc_sd()
        self.calc_wd()
        self.calc_rd()
        self.calc_md()
        return self
