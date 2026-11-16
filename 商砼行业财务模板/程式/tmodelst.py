"""Independent Python model of the 商砼 entry book for testst.py: every auto column and 问题提示 of the rows tdatast fills in."""
import datetime as dt
import math
from layoutst import *
import tdatast as T
from presetsst import CATEGORIES as P_CAT, PUMPS as P_PM, MATERIALS as P_ML, PRODUCTS as P_PR

D = dt.date
WILD = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'
DATE_BAD = '日期不对（要填真的日期，例如 2026-10-8）'
USE_MSG = '成本中心认不出来（填 生产（搅拌站）、运输（罐车）、泵送（泵车）、管理费用、销售费用）'
FIRST_CAT = {}                          # type code → first category name (filled by the model)


def tx(x):
    if x is None:
        return ''
    if isinstance(x, float) and x == int(x):
        x = int(x)
    return str(x).strip()


def N(x):
    return x if isinstance(x, (int, float)) and not isinstance(x, bool) else 0


def isnum(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool)


def wild(s):
    return any(ch in tx(s) for ch in '*?~')


def red(msg):
    return bool(msg) and not msg.startswith('注意') and not msg.startswith('（')


def excel_date(d):
    if isinstance(d, dt.datetime):
        d = d.date()
    return (d - D(1899, 12, 30)).days


def mon(d, open_=T.OPEN):
    return (d.year - open_.year) * 12 + d.month - open_.month + 1


def r2(x):
    """ROUND(x, 2) the way the spreadsheet does it (15 significant digits first)"""
    v = float(f'{x:.15g}')
    q = abs(v) * 100
    s = int(q + 0.5 + 1e-9) / 100
    return s if v >= 0 else -s


def rn(x, n):
    v = float(f'{x:.15g}')
    q = abs(v) * 10 ** n
    s = int(q + 0.5 + 1e-9) / 10 ** n
    return s if v >= 0 else -s


def _roundup(x):
    return math.ceil(x - 1e-12) if x > 0 else math.floor(x + 1e-12)


def code_of(v, items, aliases=None):
    s = tx(v)
    if s == '':
        return 0
    for i, t in enumerate(items, 1):
        if s == t or s in (aliases or {}).get(i, []):
            return i
    return 0


def use_code(v):
    s = tx(v)
    if s == '':
        return 0
    c = code_of(s, USES, USE_ALIAS)
    return c if c else -1


def rate_of(x):
    """5% / 0.05 / 5 / "5%" → 0.05; '' when empty; None when not a number"""
    if x is None or tx(x) == '':
        return ''
    if isnum(x):
        v = x
    else:
        s = tx(x)
        try:
            v = float(s.replace('%', '')) / (100 if '%' in s else 1)
        except ValueError:
            return None
    return v / 100 if v >= 1 else v


def first_index(names):
    out = {}
    for i, n_ in enumerate(names, 1):
        if tx(n_) and tx(n_) not in out:
            out[tx(n_)] = i
    return out


def skey(x):
    return '#' + tx(x)


def wfac(u):
    return UNITS.get(tx(u), 0)


def chain(rules, empty=False):
    if empty:
        return ''
    return next((m for c, m in rules if c), '')


def datechk(d, du, missing, before):
    return [(d is not None and tx(d) != '' and du == 0, DATE_BAD), (du == 0, missing), (du < excel_date(T.OPEN), before),
            (du > 0 and mon_n(du) > N_MON, MON_MSG)]


def mon_n(du):
    return mon(D(1899, 12, 30) + dt.timedelta(days=int(du)))


def dnum(d):
    return excel_date(d) if isinstance(d, (D, dt.datetime)) else 0


class Row(dict):
    __getattr__ = dict.get
    __setattr__ = dict.__setitem__


def gs_code(text):
    s = tx(text)
    for code_, name_ in GS_NAMES.items():
        alts = [name_] + (USE_ALIAS.get(code_, []) if code_ <= 3 else []) + (['其他收益'] if code_ == 12 else [])
        if s in alts:
            return code_
    return 0


def tax_of(gross, sp):
    x = gross - sp - TAX_FREE
    return r2(max([0] + [x * rt - qd for _, rt, qd in TAX_BRACKETS]))


def wage_total(kind, y, m):
    """total net wages (WAGE) or withholding (WH) of the 工资表 rows of month y-m (the clean ones)"""
    M = _wage_model()
    tot = 0
    for x in M.gz:
        if x.ok and x.month.year == y and x.month.month == m:
            tot += N(x.net) if kind == 'WAGE' else N(x.wh)
    return r2(tot)


_WM = {}


def _wage_model():
    k = T.CLEAN[0]
    if k not in _WM:
        m = Model.__new__(Model)
        m.clean = k
        m.view = {}
        m.base_km, m.over_rate, m.tr_code, m.fa_salv = 15, 2, 1, 0.05
        m._jc()
        m._dw()
        m._yg()
        m._cl()
        m._cy()
        m._gz()
        _WM[k] = m
    return _WM[k]


def pd_counts():
    """实盘数量 of the 原材料盘点 rows: 账面 (the model's book stock at that month end) × (1 − 损耗率), one decimal"""
    import tviewst
    out = {}
    m = Model({'_no_pd': True})
    book = tviewst.book_stock(m)
    for (d, it, _) in T.PD_ROWS:
        j = m.ml_index(it)
        out[(d, it)] = round(book[(j, mon(d))] * (1 - T.PD_LOSS[(d, it)]), 1)
    return out


class Model:
    def __init__(self, view=None):
        view = view or {}
        self.clean = T.CLEAN[0]
        self.view = view
        self.base_km, self.over_rate = 15, 2
        self.tr_code = 2 if view.get('tr_basis') == '方量' else 1
        self.fa_salv = 0.05
        self.bands = [10, 20, 30, 40]
        self.build()

    def build(self):
        self._jc()
        self._dw()
        self._yg()
        self._cl()
        self._ml()
        self._pb()
        self._xm_keys()
        self._jg()
        self._fa()
        self._tx()
        self._fh()
        self._cg()
        self._pd()
        self._cy()
        self._gz()
        self._zj()
        self._fy()
        self._tz()
        self._qc()
        self._xm()
        self._last()
        self._fa_finish()
        self._tx_finish()
        self._dw_bal()
        self._acc_bal()

    # ------------------------------------------------------------------ 基础资料
    def _jc(self):
        rows = [(a[0], a[1], a[2]) for a in T.ACCS]
        self.acc_rows = rows
        self.acc_idx = first_index([r[0] for r in rows])
        self.acc_type = [max(1, code_of(t, ACC_TYPES)) if tx(n_) else 0 for n_, t, _ in rows]
        self.acc_open = [N(o) for _, _, o in rows]
        self.acc_tips = []
        for i, (n_, t, o) in enumerate(rows):
            self.acc_tips.append(chain([(wild(n_), WILD), (self.acc_idx.get(tx(n_)) != i + 1, '账户名称重复（只认第一个）'),
                                        (tx(t) != '' and code_of(t, ACC_TYPES) == 0, '类型只选 ' + '、'.join(ACC_TYPES)),
                                        (o is not None and not isnum(o), '期初余额要填数字'), (tx(t) == '', '注意：类型没选（算公户）')],
                                       empty=tx(n_) == ''))
        self.cats = []
        for i, c in enumerate(P_CAT, 1):
            name, typ, gs, nat, _ = c
            t = code_of(typ, CAT_TYPES)
            g = gs_code(gs) if t in (CT['费用'], CT['其他收入']) else 0
            nc = code_of(nat, NATURES, NAT_ALIAS)
            n = (nc or N_NAT) if t == CT['费用'] else 0
            self.cats.append(Row(name=name, t=t, gs=g, nat=n))
        self.cat_idx = first_index([c.name for c in self.cats])
        FIRST_CAT.clear()
        for c in self.cats:
            FIRST_CAT.setdefault(c.t, c.name)
        self.pumps = [Row(name=p[0], flag=0 if tx(p[1]) == '不泵送' else 1, price=p[2]) for p in P_PM]
        self.pm_idx = first_index([p.name for p in self.pumps])

    def cat(self, name):
        i = self.cat_idx.get(tx(name), 0)
        return i, (self.cats[i - 1] if i else Row(t=0, gs=0, nat=0))

    # ------------------------------------------------------------------ 往来单位
    def _dw(self):
        rows = list(T.PARTIES)
        if not self.clean:
            rows += [('华新水泥', '供应商', None, None), ('没类型的单位', None, None, None)]
        self.dw_idx = first_index([r[0] for r in rows])
        self.dw = []
        for i, (name, typ, ap0, o0) in enumerate(rows, 1):
            x = Row(name=name, typ=typ, ap0=ap0, o0=o0, i=i)
            x.first = 1 if self.dw_idx.get(tx(name)) == i else 0
            x.type_i = code_of(typ, DW_TYPES) if tx(name) else 0
            x.ok = 1 if (tx(name) and not wild(name) and x.first and x.type_i > 0) else 0
            x.tip = chain([(wild(name), WILD), (x.first == 0, '名称重复（只认第一个）'), (tx(typ) == '', '类型没选（客户、供应商、员工、个人、其他）'),
                           (x.type_i == 0, '类型只选 ' + '、'.join(DW_TYPES)),
                           (x.type_i == 1 and N(ap0) != 0, '注意：客户的期初应收填在【工程项目】（这里的期初应付是欠他的）')])
            self.dw.append(x)

    def pidx(self, name):
        return self.dw_idx.get(tx(name), 0) if tx(name) else 0

    def pv(self, p):
        return p > 0 and self.dw[p - 1].ok == 1

    # ------------------------------------------------------------------ 员工、车辆
    def _yg(self):
        self.yg_idx = first_index([e[0] for e in T.EMPS])
        self.yg = []
        for i, e in enumerate(T.EMPS, 1):
            name, post, use, pmode, prate, base, allow, sp, sc = e
            x = Row(name=name, use=use, base=base, allow=allow, sp=sp, sc=sc, prate=prate)
            x.use_i = code_of(use, USES, USE_ALIAS)
            pc = code_of(pmode, YG_MODES)
            x.pm = 0 if tx(pmode) == '' else (0 if pc == 3 else (-1 if pc == 0 else pc))
            x.ok = 1 if (x.use_i > 0 and x.pm >= 0) else 0
            self.yg.append(x)

    def eidx(self, name):
        return self.yg_idx.get(tx(name), 0) if tx(name) else 0

    def _cl(self):
        self.cl_idx = first_index([skey(v[0]) for v in T.VEHICLES])
        self.cl = []
        for i, v in enumerate(T.VEHICLES, 1):
            no, kind, own, cap, vendor, drv = v
            x = Row(no=no, kind=kind, own=own, i=i)
            x.kind_i = code_of(kind, CL_KINDS)
            x.own_i = 1 if tx(own) == '' else code_of(own, CL_OWNS)
            x.drv_i = self.eidx(drv)
            x.ok = 1 if (x.kind_i > 0 and x.own_i > 0) else 0
            x.tip = chain([(x.own_i == 2 and tx(vendor) == '', '注意：外雇车没填外雇单位')])
            self.cl.append(x)

    def vidx(self, no):
        return self.cl_idx.get(skey(no), 0) if tx(no) else 0

    # ------------------------------------------------------------------ 原材料、配合比
    def _ml(self):
        rows = []
        for (code, name, cat, spec, unit) in P_ML:
            ch = T.ML_SET.get(name)
            code_, unit_, punit, conv, kgu, q0, a0 = ch if ch else (None,) * 7
            rows.append(Row(code=code_ or code or None, name=name, cat=cat, unit=unit_ or unit or None, punit=punit, conv=conv, kgu=kgu,
                            q0=q0, a0=a0))
        if not self.clean:
            rows.append(Row(code=None, name='河砂', cat='砂', unit='方', punit=None, conv=None, kgu=None, q0=None, a0=None))
        self.ml = rows
        self.ml_names = first_index([r.name for r in rows])
        self.ml_codes = first_index([skey(r.code) if tx(r.code) else '' for r in rows])
        for j, x in enumerate(rows, 1):
            unit = tx(x.unit) or '吨'
            x.uf = wfac(unit)
            x.kg = x.uf if x.uf > 0 else N(x.kgu)
            if isnum(x.conv) and x.conv > 0:
                x.conv_u = x.conv
            elif tx(x.punit) == '':
                x.conv_u = 1
            else:
                x.conv_u = wfac(x.punit) / x.uf if (wfac(x.punit) > 0 and x.uf > 0) else 0
            x.cat_i = code_of(x.cat, ML_CATS)
            first = self.ml_names.get(tx(x.name)) == j and (not tx(x.code) or self.ml_codes.get(skey(x.code)) == j)
            x.ok = 1 if (first and x.cat_i > 0 and x.kg > 0) else 0
            x.tip = chain([(self.ml_names.get(tx(x.name)) != j, '名称重复（只认第一个）'),
                           (x.kg <= 0, '库存单位不是吨、公斤、斤，要填每个库存单位几公斤（理论消耗要换算）'),
                           (tx(x.punit) != '' and x.conv_u == 0, '注意：填了采购单位要填换算（1 采购单位＝几个库存单位）'),
                           (N(x.q0) != 0 and N(x.a0) == 0, '注意：有期初数量没有期初金额')])
            x.unit_d = tx(x.unit) or '吨'
            x.punit_d = tx(x.punit) or x.unit_d

    def ml_index(self, x):
        """item_one: the code first, then the name"""
        if tx(x) == '':
            return 0
        j = self.ml_codes.get(skey(x), 0)
        return j if j else self.ml_names.get(tx(x), 0)

    def mv(self, j):
        return j > 0 and self.ml[j - 1].ok == 1

    def _pb(self):
        heads = ['水泥', '粉煤灰', '矿粉', '机制砂', '碎石', '减水剂', '水', '']
        self.slot_j = []
        for h in heads:
            j = self.ml_index(h) if h else 0
            self.slot_j.append(j if (j > 0 and self.mv(j)) else 0)
        self.slot_hn = [1 if (tx(h) and tx(h) != '水') else 0 for h in heads]
        rows = []
        for p in P_PR:
            name, cat, price, note = p[:4]
            kg = list(p[4:]) + [T.PB_WATER, None]
            rows.append(Row(name=name, cat=cat, price=price, kg=kg))
        if not self.clean:
            rows.append(Row(name='C30', cat=None, price=400, kg=[300, None, None, None, None, None, None, None]))
        self.pb = rows
        self.pb_idx = first_index([r.name for r in rows])
        cnt = 0
        for g, x in enumerate(rows, 1):
            x.first = 1 if self.pb_idx.get(tx(x.name)) == g else 0
            x.ok = x.first
            x.tot = sum(N(k) for k in x.kg)
            if x.ok:
                cnt += 1
                x.cnt = cnt
            else:
                x.cnt = 0
            unknown = any(N(k) != 0 and self.slot_j[s] == 0 and heads[s] != '水' for s, k in enumerate(x.kg))
            x.tip = chain([(x.first == 0, '名称重复（只认第一个）'), (x.tot == 0, '注意：没填材料用量（理论材料成本算 0）'),
                           (unknown, '注意：有材料不在【原材料】表（第 3 行的名称对不上，那一栏不算成本）')])

    def gidx(self, name):
        return self.pb_idx.get(tx(name), 0) if tx(name) else 0

    def prv(self, p):
        return p > 0 and self.pb[p - 1].ok == 1

    # ------------------------------------------------------------------ 工程项目（键）、价格表
    def _xm_keys(self):
        rows = list(T.PROJECTS)
        if not self.clean:
            rows.append(('没客户的工地', '不存在的客户', None, None, None, None, None, None, None, None, None))
        self.xm = []
        self.xm_idx = first_index([r[0] for r in rows])
        for i, p in enumerate(rows, 1):
            name, cust, addr, km, ratio, days, limit, ar0, pre, state, over = p
            x = Row(name=name, cust=cust, km=km, ratio=ratio, days=days, limit=limit, ar0=ar0, pre=pre, state=state, over_t=over, i=i)
            x.first = 1 if self.xm_idx.get(tx(name)) == i else 0
            x.cust_i = self.pidx(cust)
            x.km_u = max(0, N(km))
            x.over_c = (r2((N(km) - self.base_km) * self.over_rate) if (self.base_km > 0 and N(km) > self.base_km) else 0)
            x.over = over if over is not None else x.over_c
            x.over_u = N(x.over)
            rt = rate_of(ratio)
            x.ratio_u = 1 if (tx(ratio) == '' or rt in ('', None)) else rt
            x.days_u = max(0, int(days)) if isnum(days) else 30
            x.state_i = 1 if tx(state) == '' else code_of(state, XM_STATES)
            x.ok = 1 if (x.first and not wild(name) and self.pv(x.cust_i) and x.state_i > 0 and
                         (tx(ratio) == '' or (rt not in ('', None) and 0 < rt <= 1))) else 0
            self.xm.append(x)

    def xidx(self, name):
        return self.xm_idx.get(tx(name), 0) if tx(name) else 0

    def xv(self, x):
        return x > 0 and self.xm[x - 1].ok == 1

    def _jg(self):
        rows = list(T.PRICES) + ([] if self.clean else list(T.PRICES_BAD))
        self.jg = []
        seen = set()
        for i, (d, proj, item, price) in enumerate(rows, 1):
            x = Row(i=i, date=d, proj=proj, item=item, price=price)
            x.du = dnum(d)
            x.x = self.xidx(proj) if tx(proj) else 0
            pb_ = self.gidx(item)
            pm_ = self.pm_idx.get(tx(item), 0) if tx(item) else 0
            x.o = pb_ if pb_ > 0 else (JG_PM + pm_ if pm_ > 0 else 0)
            okp = self.prv(x.o) if 0 < x.o < JG_PM else (x.o > JG_PM)
            x.ok = 1 if (x.du > 0 and x.o > 0 and (tx(proj) == '' or self.xv(x.x)) and isnum(price) and price >= 0 and okp) else 0
            x.key = (x.x * 1000 + x.o) * 100000 + x.du if x.ok else 0
            x.dup = 1 if (x.key and x.key in seen) else 0
            if x.key:
                seen.add(x.key)
            x.tip = chain([(tx(d) != '' and x.du == 0, DATE_BAD), (x.du == 0, '没填起用日期'),
                           (tx(proj) != '' and x.x == 0, '项目不在【工程项目】表'),
                           (tx(proj) != '' and not self.xv(x.x), '【工程项目】表这个项目那一行有问题'),
                           (tx(item) == '', '没填强度等级或泵送方式'), (x.o == 0, '强度等级不在【配合比】、泵送方式不在【基础资料】④'),
                           (0 < x.o < JG_PM and not self.prv(x.o), '【配合比】这个强度等级那一行有问题'),
                           (not isnum(price), '单价要填数字'), (N(price) < 0, '单价不能是负数'),
                           (x.dup == 1, '注意：同一个项目、同一个等级、同一天上面已经有一个价了（只认上面那个）')])
            self.jg.append(x)
        self.price_by_key = {}
        for x in self.jg:
            if x.key and x.key not in self.price_by_key:
                self.price_by_key[x.key] = x.price

    def price_at(self, prefix, du):
        ks = [x.key for x in self.jg if x.key and prefix < x.key <= prefix + du]
        return max(ks) if ks else 0

    # ------------------------------------------------------------------ 固定资产、长期待摊
    def _fa(self):
        self.fa = []
        for i, a in enumerate(T.FAS, 1):
            no, name, kind, use, veh, buy, cost, pre, disp, damt = a
            x = Row(no=no, name=name, kind=kind, use=use, veh=veh, buy=buy, cost=cost, pre=pre, disp=disp, damt=damt)
            x.salv = self.fa_salv
            x.months = 60 if not tx(kind) else GD_MONTHS.get(kind, 0)
            x.use_i = code_of(use, USES, USE_ALIAS)
            x.veh_i = self.vidx(veh) if tx(veh) else 0
            x.acq = mon(buy) if buy else 0
            x.di = mon(disp) if disp else FAR
            x.ok = 1 if (no and x.use_i > 0 and buy and N(cost) > 0 and x.months > 0 and x.di >= 1 and x.veh_i >= 0 and
                         (disp is None or disp >= buy) and (pre is None or x.acq < 1)) else 0
            x.cap = max(0, r2(N(cost) * (1 - x.salv))) if x.ok else 0
            x.mdep = r2(x.cap / x.months) if x.ok else 0
            if not x.ok or x.acq >= 1:
                x.base = 0
            else:
                x.base = min(x.cap, N(pre) if pre is not None else min(max(0, -x.acq), x.months) * x.mdep)
            x.s1 = max(x.acq + 1, 1) if x.ok else FAR
            x.n = 0 if x.mdep <= 0 else max(0, _roundup(round((x.cap - x.base) / x.mdep, 6) - 0.01))
            x.last = 0 if x.n == 0 else x.s1 + x.n - 1
            x.adj = 0 if x.n == 0 else r2(x.cap - x.base - x.mdep * x.n)
            x.end = 0 if x.n == 0 else min(x.last, x.di)
            x.adjm = x.last if (x.n > 0 and x.last <= x.di) else 0
            x.cumd = 0 if (not x.ok or x.di == FAR) else (x.base + x.mdep * max(0, x.end - x.s1 + 1) +
                                                         (x.adj if (x.adjm > 0 and x.adjm <= x.di) else 0))
            x.onet = N(cost) - x.base if (x.ok and x.acq < 1) else 0
            x.isnew = 1 if (x.ok and x.acq >= 1) else 0
            self.fa.append(x)
        self.fa_idx = first_index([skey(a.no) for a in self.fa])

    def acc_at(self, a, M):
        """累计折旧 of fixed asset a at month M (the 资产底稿 formula)"""
        if not a.ok:
            return 0
        return a.base + a.mdep * max(0, min(a.end, M) - a.s1 + 1) + (a.adj if (a.adjm > 0 and a.adjm <= M) else 0)

    def dep_in(self, a, m):
        if not a.ok:
            return 0
        v = a.mdep if (a.s1 <= m <= a.end) else 0
        return v + (a.adj if a.adjm == m else 0)

    def _fa_finish(self):
        L_ = self.last_m
        for x in self.fa:
            if not x.ok:
                x.accum = ''
            elif x.di <= L_:
                x.accum = x.cumd
            else:
                x.accum = self.acc_at(x, L_)

    def _tx(self):
        self.txs = []
        for i, a in enumerate(T.TXS, 1):
            no, name, use, cost, start, months, pre = a
            x = Row(no=no, name=name, use=use, cost=cost, start=start, months=months, pre=pre)
            x.use_i = code_of(use, USES, USE_ALIAS)
            x.acq = mon(start) if start else 0
            x.ok = 1 if (no and name and x.use_i > 0 and start and N(cost) > 0 and N(months) > 0 and (pre is None or x.acq < 1)) else 0
            x.mamt = r2(N(cost) / N(months)) if x.ok else 0
            x.base = 0 if (not x.ok or x.acq >= 1) else min(N(cost), N(pre) if pre is not None else min(max(0, 1 - x.acq), N(months)) * x.mamt)
            x.s1 = max(x.acq, 1) if x.ok else FAR
            x.n = 0 if x.mamt <= 0 else max(0, _roundup(round((N(cost) - x.base) / x.mamt, 6) - 0.01))
            x.last = 0 if x.n == 0 else x.s1 + x.n - 1
            x.adj = 0 if x.n == 0 else r2(N(cost) - x.base - x.mamt * x.n)
            x.onet = N(cost) - x.base if (x.ok and x.acq < 1) else 0
            x.isnew = 1 if (x.ok and x.acq >= 1) else 0
            x.end, x.adjm, x.mdep, x.di = x.last, (x.last if x.n > 0 else 0), x.mamt, FAR
            self.txs.append(x)
        self.tx_idx = first_index([skey(a.no) for a in self.txs])

    def _tx_finish(self):
        L_ = self.last_m
        for x in self.txs:
            x.left = '' if not x.ok else (N(x.cost) - x.base - x.mamt * max(0, min(x.last, L_) - x.s1 + 1) -
                                         (x.adj if (x.n > 0 and x.last <= L_) else 0))

    # ------------------------------------------------------------------ 发货汇总
    def _fh(self):
        self.fh = []
        o_du = excel_date(T.OPEN)
        for i, row in enumerate(T.fh_rows(self.clean), 1):
            x = Row(row)
            x.r = R0 + i - 1
            x.i = i
            d = x.date
            x.du = dnum(d)
            content = tx(d) != '' or tx(x.proj) != '' or tx(x.prod) != '' or tx(x.vol) != ''
            x.x = self.xidx(x.proj)
            x.c = self.xm[x.x - 1].cust_i if x.x > 0 else 0
            x.p = self.gidx(x.prod)
            x.pm = self.pm_idx.get(tx(x.pump), 0) if tx(x.pump) else 0
            x.pumped = self.pumps[x.pm - 1].flag if x.pm > 0 else 0
            x.kp = self.price_at((x.x * 1000 + x.p) * 100000, x.du) if (x.x > 0 and x.p > 0 and x.du > 0) else 0
            x.kg = self.price_at(x.p * 100000, x.du) if (x.p > 0 and x.du > 0) else 0
            x.qp = self.price_at((x.x * 1000 + JG_PM + x.pm) * 100000, x.du) if (x.x > 0 and x.pm > 0 and x.du > 0) else 0
            x.qg = self.price_at((JG_PM + x.pm) * 100000, x.du) if (x.pm > 0 and x.du > 0) else 0
            x.svol_c = x.vol if (content and isnum(x.vol)) else ''
            x.svol_v = x.svol if 'svol' in row else x.svol_c
            x.km_c = self.xm[x.x - 1].km_u if (content and x.x > 0) else ''
            x.km_v = x.km if 'km' in row else x.km_c
            if content and x.p > 0:
                x.price_c = (self.price_by_key[x.kp] if x.kp > 0 else self.price_by_key[x.kg] if x.kg > 0 else N(self.pb[x.p - 1].price))
            else:
                x.price_c = ''
            x.price_v = x.price_c
            x.over_c = self.xm[x.x - 1].over_u if (content and x.x > 0) else ''
            x.over_v = x.over_c
            if content and x.pm > 0:
                x.pprice_c = (self.price_by_key[x.qp] if x.qp > 0 else self.price_by_key[x.qg] if x.qg > 0 else N(self.pumps[x.pm - 1].price))
            else:
                x.pprice_c = ''
            x.pprice_v = x.pprice_c
            x.amt_c = r2(N(x.svol_v) * (N(x.price_v) + N(x.over_v) + N(x.extra) + N(x.pprice_v))) if content else ''
            x.amt_v = x.amt if 'amt' in row else x.amt_c
            md = mon(d) if x.du else 0
            pm_ok = tx(x.pump) == '' or x.pm > 0
            nums = all(v in (None, '') or isnum(v) for v in (x.trips, x.vol, x.svol_v, x.km_v, x.price_v, x.over_v, x.extra, x.pprice_v, x.amt_v))
            ok = (content and x.du >= o_du and md <= N_MON and self.xv(x.x) and self.prv(x.p) and pm_ok and nums and isnum(x.vol) and
                  x.vol != 0 and isnum(x.amt_v))
            x.ok = 1 if ok else 0
            x.mi = md if x.ok else 0
            x.rv2 = r2(N(x.svol_v) * N(x.pprice_v)) if x.ok else 0
            x.rv3 = r2(N(x.svol_v) * N(x.over_v)) if x.ok else 0
            x.rv4 = r2(N(x.svol_v) * N(x.extra)) if x.ok else 0
            x.rv1 = N(x.amt_v) - x.rv2 - x.rv3 - x.rv4 if x.ok else 0
            x.fk = N(x.vol) * N(x.km_v) if x.ok else 0
            x.pv = N(x.vol) if (x.ok and x.pumped == 1) else 0
            x.pkm = x.p * 100 + x.mi if x.ok else 0
            x.xm = x.x * 100 + x.mi if x.ok else 0
            x.cm = x.c * 100 + x.mi if x.ok else 0
            x.sk = x.du * 100000 + SK_OFF['fh'] + i if x.ok else 0
            st = self.xm[x.x - 1].state_i if x.x > 0 else 0
            x.tip = chain(datechk(d, x.du, '没填日期', '（开账以前的，不算：开账那天工地欠的填在【工程项目】期初应收）') + [
                (tx(x.proj) == '', '项目没填'), (x.x == 0, '项目不在【工程项目】表'), (not self.xv(x.x), '【工程项目】表这个项目那一行有问题'),
                (tx(x.prod) == '', '强度等级没填'), (x.p == 0, '强度等级不在【配合比】表'), (not self.prv(x.p), '【配合比】这个强度等级那一行有问题'),
                (tx(x.pump) != '' and x.pm == 0, '泵送方式不在【基础资料】④'), (not pm_ok, '【基础资料】④ 这个泵送方式那一行有问题'),
                (not nums, '车数、方量、运距、单价、金额要填数字'), (not isnum(x.vol), '没填发货方量'), (N(x.vol) == 0, '发货方量是 0'),
                (not isnum(x.amt_v), '没有金额'), (N(x.vol) < 0, '注意：发货方量是负数（退货）'),
                (N(x.price_v) == 0, '注意：单价是 0（价格表、配合比都没有这个等级的价）'),
                (st > 1, '注意：这个项目的状态是已完工或停供'),
                (N(x.km_v) == 0 and self.tr_code == 1, '注意：没有运距（运输成本按方公里分不到这一行）'),
                (self.pb[max(1, x.p) - 1].tot == 0, '注意：这个等级的配合比没填材料用量（理论材料成本 0）')], empty=not content)
            self.fh.append(x)

    # ------------------------------------------------------------------ 采购入库
    def _cg(self):
        self.cg = []
        o_du = excel_date(T.OPEN)
        for i, row in enumerate(T.cg_rows(self.clean), 1):
            x = Row(row)
            x.r = R0 + i - 1
            d = x.date
            x.du = dnum(d)
            content = tx(d) != '' or tx(x.sup) != '' or tx(x.item) != '' or tx(x.qty) != '' or tx(x.price) != ''
            x.j = self.ml_index(x.item)
            x.sp = self.pidx(x.sup)
            rt = rate_of(x.deduct)
            x.ded_u = 0 if (tx(x.deduct) == '' or rt in ('', None)) else rt
            x.cv = self.ml[x.j - 1].conv_u if x.j > 0 else 0
            x.sqty_c = rn(x.qty * (1 - x.ded_u), 4) if (content and isnum(x.qty)) else ''
            x.sqty_v = x.sqty_c
            x.amt_c = r2(x.sqty_v * x.price) if (content and isnum(x.sqty_v) and isnum(x.price)) else ''
            x.amt_v = x.amt if 'amt' in row and x.amt is not None else x.amt_c
            md = mon(d) if x.du else 0
            nums = all(v in (None, '') or isnum(v) for v in (x.qty, x.sqty_v, x.price, x.amt_v))
            ded_ok = tx(x.deduct) == '' or (rt not in ('', None) and 0 <= rt < 1)
            ok = (content and x.du >= o_du and md <= N_MON and self.mv(x.j) and self.pv(x.sp) and nums and ded_ok and isnum(x.amt_v) and
                  (N(x.sqty_v) != 0 or N(x.amt_v) != 0) and (N(x.sqty_v) == 0 or x.cv > 0))
            x.ok = 1 if ok else 0
            x.mi = md if x.ok else 0
            x.pk = x.j * 100 + x.mi if x.ok else 0
            x.sk = x.du * 100000 + SK_OFF['cg'] + i if x.ok else 0
            x.unit = self.ml[x.j - 1].punit_d if (content and x.j > 0) else ''
            x.qx = N(x.sqty_v) * x.cv if x.ok else ''
            styp = self.dw[x.sp - 1].type_i if x.sp > 0 else 0
            x.tip = chain(datechk(d, x.du, '没填日期', '（开账以前的，不算：开账那天的库存填在【原材料】期初）') + [
                (tx(x.sup) == '', '供应商没填'), (x.sp == 0, '供应商不在【往来单位】表'), (not self.pv(x.sp), '【往来单位】表这个单位那一行有问题'),
                (tx(x.item) == '', '材料没填'), (x.j == 0, '材料不在【原材料】表（编码或名称对不上）'), (not self.mv(x.j), '【原材料】表这个材料那一行有问题'),
                (not nums, '数量、单价、金额要填数字'), (not ded_ok, '扣杂填 0～100% 之间（2% 这样）'),
                (not isnum(x.amt_v), '没有金额（填单价，或者直接填金额）'), (N(x.sqty_v) == 0 and N(x.amt_v) == 0, '数量、金额都是 0'),
                (N(x.sqty_v) != 0 and x.cv <= 0, '【原材料】这个材料的采购单位没有换算'),
                (styp != 2, '注意：这个单位的类型不是供应商'), (N(x.sqty_v) == 0 and N(x.amt_v) != 0, '注意：只填了金额（只调整成本，不加库存）'),
                (N(x.sqty_v) < 0, '注意：数量是负数（退货）')], empty=not content)
            self.cg.append(x)

    # ------------------------------------------------------------------ 原材料盘点
    def _pd(self):
        self.pdr = []
        o_du = excel_date(T.OPEN)
        if self.view.get('_no_pd'):
            return
        counts = pd_counts()
        rows = [(d, it, counts[(d, it)]) for (d, it, _) in T.PD_ROWS] + ([] if self.clean else list(T.PD_BAD))
        seen = set()
        for i, (d, it, cnt) in enumerate(rows, 1):
            x = Row(r=R0 + i - 1, date=d, item=it, count=cnt)
            x.du = dnum(d)
            x.j = self.ml_index(it)
            md = mon(d) if x.du else 0
            key = x.j * 100 + md
            prev = key in seen
            ok = x.du >= o_du and md <= N_MON and self.mv(x.j) and isnum(cnt) and cnt >= 0 and not prev
            x.ok = 1 if ok else 0
            x.mi = md if x.ok else 0
            x.pk = x.j * 100 + x.mi if x.ok else 0
            if x.ok:
                seen.add(x.pk)
            x.unit = (self.ml[x.j - 1].unit_d if x.j > 0 else '')
            x.tip = chain(datechk(d, x.du, '没填盘点日期', '（开账以前的，不算：开账那天的库存填在【原材料】期初）') + [
                (tx(it) == '', '材料没填'), (x.j == 0, '材料不在【原材料】表'), (not self.mv(x.j), '【原材料】表这个材料那一行有问题'),
                (not isnum(cnt), '实盘数量要填数字'), (N(cnt) < 0, '实盘数量不能是负数'), (prev, '这个材料这个月上面已经盘过了（只认第一行）')])
            self.pdr.append(x)

    # ------------------------------------------------------------------ 车辆月报
    def _cy(self):
        self.cy = []
        seen = set()
        for i, row in enumerate(T.cy_rows(self.clean), 1):
            x = Row(row)
            x.r = R0 + i - 1
            x.v = self.vidx(x.veh)
            x.drv_c = (self.yg[self.cl[x.v - 1].drv_i - 1].name if (x.v > 0 and self.cl[x.v - 1].drv_i > 0) else '')
            x.drv_v = x.drv if x.drv else x.drv_c
            x.e = self.eidx(x.drv_v)
            md = mon(x.month)
            key = (x.v, x.e, md)
            prev = key in seen
            ok = 1 <= md <= N_MON and x.v > 0 and self.cl[x.v - 1].ok == 1 and (tx(x.drv_v) == '' or (x.e > 0 and self.yg[x.e - 1].ok)) and not prev
            x.ok = 1 if ok else 0
            if x.ok:
                seen.add(key)
            x.mi = md if x.ok else 0
            x.vm = x.v * 100 + x.mi if x.ok else 0
            x.em = x.e * 100 + x.mi if (x.ok and x.e > 0) else 0
            pm = self.yg[x.e - 1].pm if x.e > 0 else 0
            rate = N(self.yg[x.e - 1].prate) if x.e > 0 else 0
            x.piece = r2(N(x.trips) * rate if pm == 1 else N(x.vol) * rate if pm == 2 else 0) if (x.ok and x.e > 0) else ''
            nums = all(v in (None, '') or isnum(v) for v in (x.trips, x.vol, x.km, x.fuel))
            x.tip = chain([(not isinstance(x.month, D), '月份要填日期（那个月哪天都可以）'), (md < 1, '（开账以前的月份，不算）'), (md > N_MON, MON_MSG),
                           (tx(x.veh) == '', '车号没填'), (x.v == 0, '车号不在【车辆】表'), (self.cl[max(1, x.v) - 1].ok != 1, '【车辆】表这台车那一行有问题'),
                           (tx(x.drv_v) != '' and x.e == 0, '司机不在【员工】表'), (not nums, '趟数、方量、里程、加油要填数字'),
                           (prev, '这台车、这个司机、这个月上面已经有一行了（只认第一行）'),
                           (tx(x.drv_v) == '', '注意：没填司机（计件工资算不了）'), (x.e > 0 and pm == 0, '注意：这个司机在【员工】表不计件（计件工资 0）')])
            self.cy.append(x)

    # ------------------------------------------------------------------ 工资表
    def _gz(self):
        self.gz = []
        seen = set()
        for i, row in enumerate(T.gz_rows(self.clean), 1):
            x = Row(row)
            x.r = R0 + i - 1
            x.e = self.eidx(x.emp)
            md = mon(x.month)
            has = x.e > 0
            emp = self.yg[x.e - 1] if has else None
            x.use = emp.use if has else ''
            x.base = N(emp.base) if has else ''
            x.allow = N(emp.allow) if has else ''
            x.piece = r2(sum(N(c.piece) for c in self.cy if c.em == x.e * 100 + md)) if has else ''
            x.soc_p = N(emp.sp) if has else ''
            x.soc_c = N(emp.sc) if has else ''
            x.use_i = code_of(x.use, USES, USE_ALIAS)
            x.gross = N(x.base) + N(x.allow) + N(x.piece) + N(x.bonus) - N(x.ded)
            x.tax = tax_of(x.gross, N(x.soc_p))
            x.net = x.gross - N(x.soc_p) - x.tax
            key = (x.e, md)
            prev = key in seen
            ok = 1 <= md <= N_MON and x.e > 0 and self.yg[x.e - 1].ok and x.use_i > 0 and not prev
            x.ok = 1 if ok else 0
            if x.ok:
                seen.add(key)
            x.mi = md if x.ok else 0
            x.cost = x.gross + N(x.soc_c) if x.ok else 0
            x.wh = N(x.soc_p) + x.tax + N(x.soc_c) if x.ok else 0
            x.onk = (x.use_i * 10 + 1) * 100 + x.mi if x.ok else 0
            x.gk = x.use_i * 100 + x.mi if x.ok else 0
            x.tip = chain([(md < 1, '（开账以前的工资，不算：开账时欠的工资填【期初余额】应付职工薪酬）'), (md > N_MON, MON_MSG),
                           (tx(x.emp) == '', '姓名没填'), (x.e == 0, '姓名不在【员工】表'), (x.use_i == 0, '归属只选 ' + '、'.join(USES)),
                           (prev, '这个人这个月上面已经有一行了（只认第一行）'), (x.net < 0, '注意：实发是负数')])
            self.gz.append(x)

    # ------------------------------------------------------------------ 资金流水
    def _zj(self):
        self.zj = []
        o_du = excel_date(T.OPEN)
        bal = {}
        for i, row in enumerate(T.zj_rows(self.clean), 1):
            d, acct, memo, inc, out, proj, party, cat, use_in, veh, peer, asset = row
            x = Row(r=R0 + i - 1, date=d, acct=acct, memo=memo, inc=inc, out=out, proj=proj, party_t=party, cat_t=cat, use_in=use_in,
                    veh=veh, peer=peer, asset=asset)
            content = tx(d) != '' or N(inc) != 0 or N(out) != 0
            x.du = dnum(d)
            x.x = self.xidx(proj) if tx(proj) else 0
            x.party = party if party is not None else (self.dw[self.xm[x.x - 1].cust_i - 1].name
                                                         if (content and x.x > 0 and N(inc) > 0 and self.xm[x.x - 1].cust_i > 0) else '')
            x.p_i = self.pidx(x.party)
            ptype = self.dw[x.p_i - 1].type_i if x.p_i > 0 else 0
            bytype = {1: FIRST_CAT.get(CT['收客户款'], ''), 2: FIRST_CAT.get(CT['付供应商款'], '')}.get(ptype, FIRST_CAT.get(CT['往来款'], ''))
            if cat is not None:
                x.cat = cat
            elif not content:
                x.cat = ''
            elif tx(peer):
                x.cat = FIRST_CAT.get(CT['内部转账'], '')
            elif tx(asset):
                x.cat = FIRST_CAT.get(CT['购置资产'], '')
            elif x.p_i > 0 and ptype > 0:
                x.cat = bytype
            else:
                x.cat = ''
            x.acc_i = (1 if self.acc_rows[0][0] else 0) if tx(acct) == '' else self.acc_idx.get(tx(acct), 0)
            x.acc_t = self.acc_type[x.acc_i - 1] if x.acc_i else 0
            x.cat_i, c = self.cat(x.cat)
            ct, gs, nat = c.t, c.gs, c.nat
            x.ct, x.gs, x.nat = ct, gs, nat
            x.p_t = ptype
            x.ut = use_code(use_in)
            x.v = 0 if tx(veh) == '' else (self.vidx(veh) or -1)
            pi = self.acc_idx.get(tx(peer), 0) if tx(peer) else 0
            x.peer_i = 0 if pi == x.acc_i else pi
            fa = self.fa_idx.get(skey(asset), 0) if tx(asset) else 0
            tx_ = self.tx_idx.get(skey(asset), 0) if tx(asset) else 0
            x.as_t = 0 if tx(asset) == '' else (1 if fa else 2 if tx_ else -1)
            x.as_i = fa if x.as_t == 1 else tx_ if x.as_t == 2 else 0
            av = (self.fa[x.as_i - 1].ok if x.as_t == 1 else self.txs[x.as_i - 1].ok if x.as_t == 2 else 0)
            md = mon(d) if x.du else 0
            inmon = x.du >= o_du and md <= N_MON
            nums = all(v in (None, '') or isnum(v) for v in (inc, out))
            x.ok = 1 if (inmon and x.acc_i > 0 and nums and (N(inc) != 0 or N(out) != 0) and (N(inc) == 0 or N(out) == 0)) else 0
            x.mi = md if x.ok else 0
            x.net = r2(N(inc) - N(out)) if x.ok else 0
            exp_ok = gs in GS_EXP
            inc_ok = gs in GS_INC
            proj_bad = tx(proj) != '' and not self.xv(x.x)
            bad = (x.cat_i == 0 or (tx(x.party) != '' and not self.pv(x.p_i)) or proj_bad or (ct == CT['收客户款'] and x.x == 0 and x.p_i == 0) or
                   (ct in (CT['付供应商款'], CT['往来款']) and x.p_i == 0) or (ct == CT['费用'] and not exp_ok) or (ct == CT['费用'] and x.ut == -1) or
                   (ct == CT['其他收入'] and not inc_ok) or (ct == CT['购置资产'] and (x.as_t <= 0 or av != 1)) or
                   (ct == CT['内部转账'] and x.peer_i == 0) or (ct != CT['内部转账'] and x.peer_i > 0))
            x.eff = 0 if (x.ok == 0 or ct == 0) else (0 if bad else ct)
            eff = x.eff
            cust_x = self.xm[x.x - 1].cust_i if x.x > 0 else 0
            x.hu = ((cust_x if x.x > 0 else x.p_i) if eff == CT['收客户款'] else x.p_i if eff in (CT['付供应商款'], CT['往来款']) else 0)
            x.ot = (x.ut if x.ut >= 1 else gs) if eff == CT['费用'] else gs if eff == CT['其他收入'] else 0
            x.amt = -x.net if eff in (CT['费用'], CT['其他收入']) else 0
            x.dx = (x.x * 100 + x.mi) * 10 + x.ot if (eff == CT['费用'] and x.x > 0 and 1 <= x.ot <= 5) else 0
            x.vk = (x.v * 100 + x.mi) * 10 + nat if (eff == CT['费用'] and x.v > 0) else 0
            x.onk = (x.ot * 10 + nat) * 100 + x.mi if x.ot >= 1 else 0
            x.gk = x.ot * 100 + x.mi if x.ot >= 1 else 0
            x.sk = x.du * 100000 + SK_OFF['zj'] + i if x.ok else 0
            if x.ok:
                a = x.acc_i
                bal[a] = bal.get(a, 0) + x.net
                if eff == CT['内部转账']:
                    bal[x.peer_i] = bal.get(x.peer_i, 0) - x.net
                x.bal = r2(self.acc_open[a - 1] + bal[a])
            else:
                x.bal = ''
            empty = all(tx(v) == '' for v in (d, acct, memo, proj, peer, asset)) and N(inc) == 0 and N(out) == 0
            x.tip = chain(datechk(d, x.du, '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】② 期初余额）') + [
                (tx(acct) != '' and x.acc_i == 0, '账户不在【基础资料】② 资金账户'), (x.acc_i == 0, '【基础资料】还没有账户'),
                (not nums, '收入、支出要填数字'), (N(inc) != 0 and N(out) != 0, '一行只填收入或支出一边'), (N(inc) == 0 and N(out) == 0, '没填金额'),
                (tx(peer) != '' and x.peer_i == 0, '对方账户不对（不在账户表，或者跟本账户一样）'),
                (tx(x.cat) == '', '收支类别没选（工程款、材料款、电费、油费…从下拉选）'), (x.cat_i == 0, '收支类别不在【基础资料】③'),
                (tx(proj) != '' and x.x == 0, '项目不在【工程项目】表'), (proj_bad, '【工程项目】表这个项目那一行有问题'),
                (tx(x.party) != '' and x.p_i == 0, '往来单位不在【往来单位】表'),
                (tx(x.party) != '' and not self.pv(x.p_i), '【往来单位】表这个单位那一行有问题'),
                (ct == CT['收客户款'] and x.x == 0 and x.p_i == 0, '收工程款要填项目（或者客户）'),
                (ct == CT['付供应商款'] and x.p_i == 0, '付材料款要选往来单位（供应商）'),
                (ct == CT['往来款'] and x.p_i == 0, '往来（押金、借支）要选往来单位'),
                (ct == CT['费用'] and not exp_ok, '这个类别是「费用」却没设归属（【基础资料】③）'),
                (ct == CT['其他收入'] and not inc_ok, '这个类别是「其他收入」却没设利润表项目（【基础资料】③）'),
                (ct == CT['费用'] and x.ut == -1, USE_MSG),
                (ct == CT['购置资产'] and tx(asset) == '', '买设备、车辆、待摊要填资产编号（【固定资产】【长期待摊】的编号）'),
                (ct == CT['购置资产'] and x.as_t <= 0, '资产编号不在【固定资产】【长期待摊】'),
                (ct == CT['购置资产'] and av != 1, '那个资产那一行有问题'),
                (ct == CT['内部转账'] and x.peer_i == 0, '内部转账要选对方账户'),
                (ct != CT['内部转账'] and x.peer_i > 0, '填了对方账户的，收支类别要选内部转账'),
                (x.v < 0, '注意：车号不在【车辆】表（车辆分析算不到这台车）'),
                (tx(use_in) != '' and ct != CT['费用'], '注意：只有「费用」才用成本中心（这个不算）'),
                (tx(asset) != '' and ct != CT['购置资产'], '注意：只有「买设备、车辆、待摊」才用资产编号（这个不算）'),
                (tx(veh) != '' and ct != CT['费用'], '注意：只有「费用」才用车号（这个不算）'),
                (x.x > 0 and ct != CT['收客户款'] and ct != CT['费用'], '注意：只有收工程款、费用才用项目（这个不算）'),
                (ct == CT['费用'] and x.x > 0 and x.ot > 5, '注意：财务费用、税费这些不算项目的直接费用（项目不算）'),
                (ct == CT['内部转账'] and tx(x.party) != '', '注意：内部转账不用填往来单位（不算）'),
                (ct == CT['收客户款'] and x.x > 0 and x.p_i > 0 and x.p_i != cust_x, '注意：往来单位不是这个项目的客户（按项目的客户算）'),
                (ct == CT['收客户款'] and x.p_i > 0 and x.p_t != 1, '注意：收工程款的单位不是客户类型'),
                (ct == CT['付供应商款'] and x.p_t != 2, '注意：付材料款的单位不是供应商类型'),
                (x.ok == 1 and N(x.bal) < -0.005 and x.acc_t != 6, '注意：这个账户的余额是负数')], empty=empty)
            self.zj.append(x)

    # ------------------------------------------------------------------ 费用登记
    def _fy(self):
        self.fy = []
        o_du = excel_date(T.OPEN)
        for i, row in enumerate(T.FY_ROWS + ([] if self.clean else T.FY_BAD), 1):
            d, cat, amt, party, use_in, veh, proj, months, start, memo = row
            x = Row(r=R0 + i - 1, date=d, cat=cat, amt_in=amt, party=party, use_in=use_in, veh=veh, proj=proj, months=months, start=start)
            x.du = dnum(d)
            x.cat_i, c = self.cat(cat)
            ct, gs, nat = c.t, c.gs, c.nat
            x.ct, x.gs, x.nat = ct, gs, nat
            x.p_i = self.pidx(party)
            x.ut = use_code(use_in) if ct == CT['费用'] else 0
            x.ot = (x.ut if x.ut >= 1 else gs) if ct == CT['费用'] else gs if ct == CT['其他收入'] else 0
            x.v = 0 if tx(veh) == '' else (self.vidx(veh) or -1)
            x.x = self.xidx(proj) if tx(proj) else 0
            x.n = 1 if months is None else max(1, int(N(months)))
            md = mon(d)
            x.s = mon(start) if isinstance(start, D) else md
            x.e = x.s + x.n - 1
            exp_ok, inc_ok = gs in GS_EXP, gs in GS_INC
            ok = (x.du >= o_du and md <= N_MON and ((ct == CT['费用'] and exp_ok) or (ct == CT['其他收入'] and inc_ok)) and N(amt) != 0 and
                  (tx(party) == '' or self.pv(x.p_i)) and x.ut >= 0 and (tx(proj) == '' or self.xv(x.x)) and (x.x == 0 or x.n == 1) and
                  1 <= x.s <= N_MON)
            x.ok = 1 if ok else 0
            x.mi = md if x.ok else 0
            x.ae = (N(amt) if ct == CT['费用'] else -N(amt)) if x.ok else 0
            x.mamt_u = r2(x.ae / x.n) if x.ok else 0
            x.lamt = x.ae - x.mamt_u * (x.n - 1) if x.ok else 0
            x.mamt = abs(x.mamt_u) if x.ok else ''
            x.dx = (x.x * 100 + x.s) * 10 + x.ot if (x.ok and ct == CT['费用'] and x.x > 0 and 1 <= x.ot <= 5) else 0
            x.sk = x.du * 100000 + SK_OFF['fy'] + i if x.ok else 0
            x.tip = chain(datechk(d, x.du, '没填日期', '（开账以前的，不算：开账时欠的填在【往来单位】期初应付）') + [
                (tx(cat) == '', '收支类别没选'), (x.cat_i == 0, '收支类别不在【基础资料】③'),
                (ct not in (CT['费用'], CT['其他收入']), '只能登记「费用」或「其他收入」类的'),
                (ct == CT['费用'] and not exp_ok, '这个类别是「费用」却没设归属（【基础资料】③）'),
                (ct == CT['其他收入'] and not inc_ok, '这个类别是「其他收入」却没设利润表项目（【基础资料】③）'),
                (N(amt) == 0, '没填金额'), (tx(party) != '' and x.p_i == 0, '往来单位不在【往来单位】表'),
                (x.ut == -1, USE_MSG), (tx(proj) != '' and x.x == 0, '项目不在【工程项目】表'),
                (x.x > 0 and x.n != 1, '填了项目的只能当月（摊销月数空着）'), (x.s < 1, '起始月份在开账以前'), (x.s > N_MON, MON_MSG),
                (x.v < 0, '注意：车号不在【车辆】表（车辆分析算不到这台车）'),
                (tx(use_in) != '' and ct != CT['费用'], '注意：只有「费用」才用成本中心（这个不算）'),
                (x.x > 0 and (ct != CT['费用'] or x.ot > 5), '注意：只有生产、运输、泵送、管理、销售费用才算项目的直接费用（项目不算）'),
                (x.e > N_MON, f'注意：摊到开账起 {N_MON} 个月以后（以后的月份这套账不算）'),
                (tx(party) == '', '注意：没填欠谁（算其他应付）')])
            self.fy.append(x)

    def fy_in(self, x, m):
        """amount of 费用登记 row x amortised into month m"""
        if not x.ok:
            return 0
        if x.s <= m < x.e:
            return x.mamt_u
        if m == x.e:
            return x.lamt
        return 0

    # ------------------------------------------------------------------ 应收调整、期初
    def _tz(self):
        self.tz = []
        o_du = excel_date(T.OPEN)
        for i, row in enumerate(T.TZ_ROWS + ([] if self.clean else T.TZ_BAD), 1):
            d, proj, typ, amt, party, what = row
            x = Row(r=R0 + i - 1, date=d, proj=proj, type=typ, amt=amt, party=party, what=what)
            x.du = dnum(d)
            x.x = self.xidx(proj) if tx(proj) else 0
            x.typ = code_of(typ, TZ_TYPES) if tx(typ) else 0
            x.p_i = self.pidx(party)
            t = x.typ
            need_x = t <= 6
            md = mon(d)
            ok = (x.du >= o_du and md <= N_MON and t > 0 and isnum(amt) and amt != 0 and (self.xv(x.x) if need_x else True) and
                  (self.pv(x.p_i) if t == 8 else True))
            x.ok = 1 if ok else 0
            x.mi = md if x.ok else 0
            x.c = self.xm[x.x - 1].cust_i if (x.ok and need_x) else 0
            x.ar = N(amt) if (x.ok and need_x) else 0
            x.rv = N(amt) if (x.ok and t <= 3) else 0
            x.off = (N(amt) if t in (4, 5) else -N(amt) if t in (7, 8) else 0) if x.ok else 0
            x.ap = N(amt) if (x.ok and t == 8) else 0
            x.sk = x.du * 100000 + SK_OFF['tz'] + i if x.ok else 0
            x.tip = chain(datechk(d, x.du, '没填日期', '（开账以前的，不算）') + [
                (tx(typ) == '', '类型没选'), (t == 0, '类型只选 ' + '、'.join(TZ_TYPES)), (not isnum(amt), '金额要填数字'), (N(amt) == 0, '金额是 0'),
                (need_x and tx(proj) == '', '这个类型要填项目'), (need_x and x.x == 0, '项目不在【工程项目】表'),
                (need_x and not self.xv(x.x), '【工程项目】表这个项目那一行有问题'),
                (t == 8 and tx(party) == '', '抵付供应商要选供应商'), (t == 8 and x.p_i == 0, '供应商不在【往来单位】表'),
                (t >= 7 and tx(proj) != '', '注意：这个类型不用填项目（不算）'), (t < 8 and tx(party) != '', '注意：只有抵付供应商才用供应商（不算）'),
                (t >= 4 and t != 7 and N(amt) < 0, '注意：金额是负数'),
                (t == 7 and N(amt) < 0, '注意：负数＝抵债资产卖得比抵的价多（营业外支出是负数）')])
            self.tz.append(x)

    def _qc(self):
        names = [n_ for n_, _ in QC_ITEMS]
        self.qc = {}
        for it, amt in T.QC_ROWS:
            k = names.index(it) + 1
            self.qc[k] = self.qc.get(k, 0) + amt

    # ------------------------------------------------------------------ 工程项目（累计、提示）
    def _xm(self):
        for x in self.xm:
            i = x.i
            if not x.ok:
                x.vol = x.rev = x.got = x.bal = x.rate = ''
                x.adj = 0
            else:
                x.vol = sum(N(f.vol) for f in self.fh if f.x == i and f.ok)
                x.rev = sum(N(f.amt_v) for f in self.fh if f.x == i and f.ok)
                x.adj = sum(t.ar for t in self.tz if t.x == i)
                x.got = sum(z.net for z in self.zj if z.x == i and z.eff == CT['收客户款'])
                x.bal = r2(N(x.ar0) + x.rev - x.adj - x.got)
                base = (N(x.pre) if N(x.pre) > 0 else N(x.ar0)) + x.rev - x.adj
                num = (N(x.pre) - N(x.ar0) if N(x.pre) > 0 else 0) + x.got
                x.rate = num / base if base else ''
            rt = rate_of(x.ratio)
            ctype = self.dw[x.cust_i - 1].type_i if x.cust_i > 0 else 0
            x.tip = chain([(x.first == 0, '项目名称重复（只认第一个）'), (tx(x.cust) == '', '客户没填（往来单位）'),
                           (x.cust_i == 0, '客户不在【往来单位】表'), (not self.pv(x.cust_i), '【往来单位】表这个客户那一行有问题'),
                           (tx(x.ratio) != '' and (rt in ('', None) or rt <= 0 or rt > 1), '付款比例填 0～100% 之间（70% 这样）'),
                           (x.state_i == 0, '状态只选 ' + '、'.join(XM_STATES)), (ctype != 1, '注意：这个单位的类型不是客户'),
                           (N(x.limit) > 0 and N(x.bal) > N(x.limit), '注意：欠款超过信用额度（垫资上限）'),
                           (N(x.limit) > 0 and N(x.bal) > N(x.limit) * 0.8, '注意：欠款到了信用额度的八成'),
                           (N(x.km) == 0 and self.tr_code == 1, '注意：没填运距（运输成本按方公里分不到这个项目）')])

    # ------------------------------------------------------------------ 最后记录日、往来、账户
    def _last(self):
        ds = [excel_date(T.OPEN)]
        for rows in (self.fh, self.cg, self.pdr, self.zj, self.fy, self.tz):
            ds += [x.du for x in rows if x.mi]
        ds += [excel_date(x.month) for x in self.cy if x.mi] + [excel_date(x.month) for x in self.gz if x.mi]
        self.last_du = max(ds)
        last = D(1899, 12, 30) + dt.timedelta(days=self.last_du)
        self.last_date = last
        self.last_m = min(N_MON, max(1, mon(last)))

    def h_of(self, j, M=None):
        """货款余额 of unit j (正＝对方欠我们) up to month M (None = everything)"""
        u = lambda mi: mi > 0 and (M is None or mi <= M)
        h = -N(self.dw[j - 1].ap0) + sum(N(x.ar0) for x in self.xm if x.cust_i == j and x.ok)
        h += sum(N(f.amt_v) for f in self.fh if f.c == j and f.ok and u(f.mi))
        h -= sum(t.ar for t in self.tz if t.c == j and u(t.mi))
        h += sum(t.ap for t in self.tz if t.p_i == j and u(t.mi))
        h -= sum(z.net for z in self.zj if z.hu == j and z.eff in (CT['收客户款'], CT['付供应商款']) and u(z.mi))
        h -= sum(N(c.amt_v) for c in self.cg if c.sp == j and c.ok and u(c.mi))
        h -= sum(f.ae for f in self.fy if f.p_i == j and f.ok and u(f.mi))
        return h

    def o_of(self, j, M=None):
        u = lambda mi: mi > 0 and (M is None or mi <= M)
        return N(self.dw[j - 1].o0) - sum(z.net for z in self.zj if z.hu == j and z.eff == CT['往来款'] and u(z.mi))

    def _dw_bal(self):
        for x in self.dw:
            x.h = r2(self.h_of(x.i)) if x.ok else ''
            x.o = r2(self.o_of(x.i)) if x.ok else ''

    def acc_balance(self, a, M=None):
        u = lambda mi: mi > 0 and (M is None or mi <= M)
        v = self.acc_open[a - 1] + sum(z.net for z in self.zj if z.acc_i == a and u(z.mi))
        v -= sum(z.net for z in self.zj if z.peer_i == a and z.eff == CT['内部转账'] and u(z.mi))
        return v

    def _acc_bal(self):
        self.acc_bal = [r2(self.acc_balance(a)) for a in range(1, len(self.acc_rows) + 1)]
