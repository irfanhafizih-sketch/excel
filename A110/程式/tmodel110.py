"""Independent Python model of the A110 entry book for test110.py: every auto column and 问题提示 of the rows tdata110 fills in
(the paste sheets are read the way their formulas read them: header rows, field positions, totals, repeats)."""
import calendar
import datetime as dt
from layout110 import *
import tdata110 as T
from presets110 import ACCOUNTS as P_ACC, CATEGORIES as P_CAT, PRODUCTS as P_PR, MATERIALS as P_ML, PARTIES as P_DW

D = dt.date
WILD = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'
DATE_BAD = '日期不对（要填真的日期，例如 2026-10-8）'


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


def num_t(x):
    """num(): numbers stay, text with thousands separators → number, else 0"""
    if isnum(x):
        return x
    if isinstance(x, (D, dt.datetime)):
        return excel_date(x)
    s = tx(x).replace(',', '').replace('¥', '').replace('￥', '').strip()
    try:
        return float(s)
    except ValueError:
        return 0


def isnumtxt(x):
    if x is None or tx(x) == '' or isnum(x) or isinstance(x, (D, dt.datetime)):
        return True
    try:
        float(tx(x).replace(',', '').replace('¥', '').replace('￥', '').strip())
        return True
    except ValueError:
        return False


def excel_date(d):
    if isinstance(d, dt.datetime):
        d = d.date()
    return (d - D(1899, 12, 30)).days


def from_excel(n):
    return D(1899, 12, 30) + dt.timedelta(days=int(n))


def datev(x):
    """datev(): date cell → date; 20260105 → date; text 2026-01-05 → date; else None"""
    if isinstance(x, dt.datetime):
        return x.date()
    if isinstance(x, D):
        return x
    if isnum(x):
        if x >= 100000:
            s = str(int(x))
            try:
                return D(int(s[:4]), int(s[4:6]), int(s[6:8]))
            except ValueError:
                return None
        if x < 36526:
            return None
        return from_excel(x)
    s = tx(x)
    try:
        return D(int(s[:4]), int(s[5:7]), int(s[8:10]))
    except (ValueError, IndexError):
        return None


def mon(d, open_=T.OPEN):
    return (d.year - open_.year) * 12 + d.month - open_.month + 1


def left(d):
    return calendar.monthrange(d.year, d.month)[1] - d.day + 1


def code_of(v, items, aliases=None):
    s = tx(v)
    if s == '':
        return 0
    for i, t in enumerate(items, 1):
        if s == t or s in (aliases or {}).get(i, []):
            return i
    return 0


def use_code(v, batch_keys):
    s = tx(v)
    if s == '':
        return 0, 0
    c = code_of(s, USES, USE_ALIAS)
    if c:
        return c, 0
    k = batch_keys.get('#' + s, 0)
    return (6, k) if k else (-1, 0)


def r2(x):
    """ROUND(x, 2) the way the spreadsheet does it (15 significant digits first)"""
    v = float(f'{x:.15g}')
    q = abs(v) * 100
    s = int(q + 0.5 + 1e-9) / 100
    return s if v >= 0 else -s


def first_index(names):
    """name → position (1..) of its first row (MATCH), with TRIM"""
    out = {}
    for i, n_ in enumerate(names, 1):
        if tx(n_) and tx(n_) not in out:
            out[tx(n_)] = i
    return out


class Row(dict):
    __getattr__ = dict.get
    __setattr__ = dict.__setitem__


class Model:
    def __init__(self, view=None):
        view = view or {}
        self.clean = T.CLEAN[0]
        self.view = view
        self.open = T.OPEN
        self.alloc_b = code_of(view.get('alloc_b') or SET_DEFAULTS['alloc_b'], ALLOC_BASES) or 1
        self.alloc_a = code_of(view.get('alloc_a') or SET_DEFAULTS['alloc_a'], ALLOC_BASES) or 1
        self.sowf = view.get('sowf') if view.get('sowf') is not None else 1
        self.death = 2 if view.get('death') == '计入损失' else 1
        self.sow_salv, self.sow_m, self.fa_salv = 0.3, 36, 0.05
        self.build()

    # ------------------------------------------------------------------ masters
    def build(self):
        self._jc()
        self._dw()
        self._ml()
        self._yg()
        self._pc_keys()
        self._zz_keys()
        self._fa_keys()
        self._cg()          # parse (needs batches (keys), sows, materials, parties)
        self._xs()
        self._bd()
        self._pc_start()    # 起始月序 from the raw dates
        self._cg_ok()
        self._xs_ok()
        self._pc()          # needs cg/bd/xs ok
        self._zz()          # needs cg/bd/xs
        self._fa()
        self._tx()
        self._ly()
        self._pd()
        self._gz()
        self._zj()
        self._fy()
        self._qc()
        self._last()
        self._dw_bal()
        self._acc_bal()
        self._ml_qn()

    def _jc(self):
        self.accs = []
        acc_rows = [(n_, t, o) for n_, t, o, _ in T.ACCS] + [(None, None, None)] * 0
        n = len(P_ACC)
        rows = [(a[0], a[1], a[2]) for a in T.ACCS]
        self.acc_rows = rows
        names = [r[0] for r in rows]
        self.acc_idx = first_index(names)
        self.acc_type = [max(1, code_of(t, ACC_TYPES)) if tx(n_) else 0 for n_, t, _ in rows]
        self.acc_open = [N(o) for _, _, o in rows]
        self.acc_first = [1 if tx(n_) and self.acc_idx.get(tx(n_)) == i + 1 else 0 for i, (n_, _, _) in enumerate(rows)]
        self.acc_tips = []
        for i, (n_, t, o) in enumerate(rows):
            if not tx(n_):
                self.acc_tips.append('')
                continue
            if wild(n_):
                m = WILD
            elif not self.acc_first[i]:
                m = '账户名称重复（只认第一个）'
            elif tx(t) and code_of(t, ACC_TYPES) == 0:
                m = '类型只选 ' + '、'.join(ACC_TYPES)
            elif o is not None and tx(o) and not isnum(o):
                m = '期初余额要填数字'
            elif not tx(t):
                m = '注意：类型没选（算公户）'
            else:
                m = ''
            self.acc_tips.append(m)
        # 收支类别 (presets)
        self.cats = list(P_CAT)
        self.cat_idx = first_index([c[0] for c in self.cats])
        self.cat_type, self.cat_gs, self.cat_nat = [], [], []
        gs_rev = {v: k for k, v in GS_NAMES.items()}
        for name, ty, gs, nat, _ in self.cats:
            t = code_of(ty, CAT_TYPES)
            self.cat_type.append(t)
            g = 0
            if t in (CT['费用'], CT['其他收入']):
                s = tx(gs)
                g = gs_rev.get(s, 0)
                if not g and s in USE_ALIAS[2]:
                    g = 2
                if not g and s == '其他收益':
                    g = 12
            self.cat_gs.append(g)
            self.cat_nat.append((code_of(nat, NATURES) or 6) if t == CT['费用'] else 0)
        self.prods = list(P_PR)
        self.prod_idx = first_index([p[0] for p in self.prods])
        self.prod_type = [code_of(t, SALE_TYPES) for _, t in self.prods]

    def _dw(self):
        rows = [list(p) for p in T.PARTIES]
        if not self.clean:
            rows += [['饲料公司A', '供应商', None, None, None], ['没类型的单位', None, None, None, None]]
        self.dw = []
        idx = first_index([r[0] for r in rows])
        for i, (n_, t, ar0, ap0, o0) in enumerate(rows, 1):
            first = 1 if idx.get(tx(n_)) == i else 0
            ti = code_of(t, DW_TYPES)
            ok = 1 if tx(n_) and not wild(n_) and first and ti > 0 else 0
            if wild(n_):
                tip = WILD
            elif not first:
                tip = '名称重复（只认第一个）'
            elif not tx(t):
                tip = '类型没选（客户、供应商、员工、个人、其他）'
            elif ti == 0:
                tip = '类型只选 ' + '、'.join(DW_TYPES)
            else:
                tip = ''
            self.dw.append(Row(name=n_, type_i=ti, ar0=N(ar0), ap0=N(ap0), o0=N(o0), ok=ok, first=first, tip=tip))
        self.dw_idx = idx

    def _ml(self):
        rows = []
        for n_, cat, unit, _ in P_ML:
            code = unit_ = punit = conv = kgu = q0 = a0 = None
            unit_ = unit
            if n_ in T.ML_SET:
                c_, u_, p_, cv_, k_, q_, a_ = T.ML_SET[n_]
                code, punit, conv, kgu, q0, a0 = c_, p_, cv_, k_, q_, a_
                if u_:
                    unit_ = u_
            rows.append([code, n_, cat, unit_, punit, conv, kgu, q0, a0])
        if not self.clean:
            rows.append([None, '仔猪', '仔猪', '头', None, None, None, 5, None])
        self.ml = []
        nk = first_index([r[1] for r in rows])
        keys = {}
        for i, r in enumerate(rows, 1):
            if tx(r[0]) and '#' + tx(r[0]) not in keys:
                keys['#' + tx(r[0])] = i
        for i, (code, n_, cat, unit, punit, conv, kgu, q0, a0) in enumerate(rows, 1):
            key = '#' + tx(code) if tx(code) else ''
            first = 1 if tx(n_) and nk.get(tx(n_)) == i and (key == '' or keys.get(key) == i) else 0
            ci = code_of(cat, ML_CATS) if tx(n_) else 0
            nat = {1: 1, 2: 2, 3: 6}.get(ci, 0)
            u = tx(unit) or '公斤'
            uf = WEIGHT_UNITS.get(u, 0)
            pf = WEIGHT_UNITS.get(tx(punit), 0)
            kg = uf if uf > 0 else N(kgu)
            ok = 1 if (tx(n_) and not wild(n_) and first and ci > 0 and (ci <= 3 or (N(q0) == 0 and N(a0) == 0))) else 0
            rules = [(wild(n_), WILD), (nk.get(tx(n_)) != i, '名称重复（只认第一个）'),
                     (key != '' and keys.get(key) != i, '编码重复（只认第一个）'),
                     (tx(cat) == '', '类别没选（' + '、'.join(ML_CATS) + '）'), (ci == 0, '类别只选 ' + '、'.join(ML_CATS)),
                     (ci > 3 and (N(q0) != 0 or N(a0) != 0), '仔猪、种猪不进库存，不填期初（开账时的猪填在【批次】【种猪台账】）'),
                     (tx(punit) != '' and N(conv) <= 0 and (pf == 0 or uf == 0), '注意：填了采购单位要填换算（1 采购单位＝几个库存单位）'),
                     (ci == 1 and kg == 0, '注意：饲料的单位不是公斤、吨、斤，要填每个库存单位几公斤（不然料肉比算不了）'),
                     (N(q0) != 0 and N(a0) == 0, '注意：有期初数量没有期初金额')]
            tip = next((m for c, m in rules if c), '')
            self.ml.append(Row(code=code, name=n_, cat_i=ci, nat=nat, unit=unit, punit=punit, conv=conv, uf=uf, pf=pf, kg=kg, q0=N(q0),
                               a0=N(a0), ok=ok, first=first, key=key, nkey=tx(n_), tip=tip))
        self.ml_code = keys
        self.ml_name = nk

    def item_of(self, code, name):
        if tx(code):
            j = self.ml_code.get('#' + tx(code))
            if j:
                return j
        return self.ml_name.get(tx(name), 0) if tx(name) else 0

    def _yg(self):
        self.yg = []
        idx = first_index([e[0] for e in T.EMPS])
        for i, e in enumerate(T.EMPS, 1):
            ui = code_of(e[1], USES, USE_ALIAS)
            self.yg.append(Row(name=e[0], use=e[1], use_i=ui, base=N(e[3]), allow=N(e[4]), soc_p=N(e[5]), soc_c=N(e[6]),
                               ok=1 if idx.get(e[0]) == i and ui > 0 else 0))
        self.yg_idx = idx

    def _pc_keys(self):
        rows = [list(b) for b in T.BATCHES]
        if not self.clean:
            rows.append(['种猪群', None, None, None, None])
        self.pc_rows = rows
        self.pc_key = {}
        for i, r in enumerate(rows, 1):
            if tx(r[0]) and '#' + tx(r[0]) not in self.pc_key:
                self.pc_key['#' + tx(r[0])] = i
        fixed = set(USES + USE_ALIAS[2])
        self.pc = []
        for i, (no, barn, h0, c0, w0) in enumerate(rows, 1):
            first = 1 if self.pc_key.get('#' + tx(no)) == i else 0
            ok = 1 if tx(no) and not wild(no) and first and tx(no) not in fixed and N(h0) >= 0 else 0
            self.pc.append(Row(no=no, barn=barn, h0=N(h0), c0=N(c0), w0=N(w0), ok=ok, first=first, fixed=tx(no) in fixed))

    def batch_of(self, v):
        return self.pc_key.get('#' + tx(v), 0) if tx(v) else 0

    def _zz_keys(self):
        rows = [list(z) for z in T.SOWS]
        if not self.clean:
            rows.append(['S99', '母猪', '外购', None, None, None, None, None, None, None])
        self.zz_rows = rows
        self.zz_key = {}
        for i, r in enumerate(rows, 1):
            if tx(r[0]) and '#' + tx(r[0]) not in self.zz_key:
                self.zz_key['#' + tx(r[0])] = i
        self.zz = []
        for i, r in enumerate(rows, 1):
            no, typ, src = r[0], r[1], r[2]
            first = 1 if self.zz_key.get('#' + tx(no)) == i else 0
            ti, si = code_of(typ, ZZ_TYPES), code_of(src, ZZ_SRC)
            self.zz.append(Row(no=no, typ_i=ti, src_i=si, ok=1 if tx(no) and not wild(no) and first and ti and si else 0, first=first,
                               raw=r))

    def sow_of(self, v):
        return self.zz_key.get('#' + tx(v), 0) if tx(v) else 0

    def _fa_keys(self):
        self.fa_key = {}
        for i, a in enumerate(T.FAS, 1):
            if '#' + a[0] not in self.fa_key:
                self.fa_key['#' + a[0]] = i
        self.tx_key = {}
        for i, a in enumerate(T.TXS, 1):
            if '#' + a[0] not in self.tx_key:
                self.tx_key['#' + a[0]] = i

    def bv(self, k, mi=None):
        if k <= 0 or not self.pc[k - 1].ok or self.pc[k - 1].s <= 0:
            return False
        if mi is None:
            return True
        s = self.pc[k - 1].s
        return s <= mi <= s + N_LIFE - 1

    def win_bad(self, k, mi):
        if k <= 0 or not self.pc[k - 1].ok or self.pc[k - 1].s <= 0:
            return False
        s = self.pc[k - 1].s
        return mi < s or mi > s + N_LIFE - 1

    def pv(self, p):
        return p > 0 and self.dw[p - 1].ok == 1

    def mv(self, j):
        return j > 0 and self.ml[j - 1].ok == 1

    def zv(self, s):
        return s > 0 and self.zz[s - 1].ok == 1

    # ------------------------------------------------------------------ paste sheets
    def _paste(self, rows, prefill, fields, anchors, n_hdr):
        """rows from R0 (prefill header) on; returns per row: is_hdr, hk, tot, data, pos dict"""
        allr = [prefill] + rows
        out = []
        hk = 0
        heads = []
        for row in allr:
            row = list(row or [])
            vals = [tx(v) if not isinstance(v, (D, dt.datetime)) else '' for v in row]
            content = any(v is not None and tx(v) != '' for v in row)
            cnt = lambda words: sum(1 for v in vals if v in words)
            is_hdr = 1 if content and cnt(anchors[0]) > 0 and cnt(anchors[1]) > 0 else 0
            hk += is_hdr
            if is_hdr:
                pos = {}
                for f, names in fields.items():
                    p = None
                    for nm_ in names:
                        if nm_ in vals:
                            p = vals.index(nm_)
                            break
                    pos[f] = p
                heads.append(pos)
            tot = 1 if (not is_hdr and hk > 0 and content and cnt(TOT_WORDS) > 0) else 0
            data = (not is_hdr) and hk > 0 and hk <= n_hdr and not tot
            pos = heads[min(hk, n_hdr) - 1] if hk > 0 else {}
            out.append(Row(raw=row, content=content, is_hdr=is_hdr, hk=hk, tot=tot, data=data and content, pos=pos))
        return out

    @staticmethod
    def pv_(row, key):
        p = row.pos.get(key)
        if p is None or p >= len(row.raw):
            return None
        return row.raw[p]

    def _cg(self):
        rows = list(T.CG_ROWS) + ([None, CG_PREFILL] + T.CG_BAD if not self.clean else [])
        P = self._paste(rows, CG_PREFILL, CG_HDR, CG_ANCHORS, N_HDR_CG)
        right = {R0 + 1 + off: v for off, v in T.CG_RIGHT.items()}
        self.cg = []
        sup_c = ''
        keys_seen = {}
        for i, pr in enumerate(P):
            r = R0 + i
            sup_in, use_in, sow_in, h_in = right.get(r, (None, None, None, None))
            # carry of 供应商 typed on the right
            if tx(sup_in):
                sup_c = tx(sup_in)
            elif pr.is_hdr:
                sup_c = ''
            x = Row(r=r, is_hdr=pr.is_hdr, hk=pr.hk, tot=pr.tot, d0=pr.data, sup_in=sup_in, use_in=use_in, sow_in=sow_in, h_in=h_in,
                    content=pr.content, right=any(tx(v) for v in (sup_in, use_in, sow_in, h_in)))
            v = lambda k: self.pv_(pr, k)
            if pr.data:
                x.code, x.pname, x.unit = tx(v('code')), tx(v('name')), tx(v('unit'))
                x.no = tx(v('no'))
                x.q, x.pr = num_t(v('qty')), num_t(v('price'))
                x.a = num_t(v('amt')) if tx(v('amt')) != '' or isinstance(v('amt'), (int, float)) else r2(num_t(v('qty')) * num_t(v('price')))
                if v('amt') is None:
                    x.a = r2(num_t(v('qty')) * num_t(v('price')))
                x.hx, x.wx, x.bx = num_t(v('heads')), num_t(v('wt')), tx(v('batch'))
                x.nok = 1 if all(isnumtxt(v(k)) for k in ('qty', 'price', 'amt', 'heads', 'wt')) else 0
                x.supn = tx(v('sup')) if tx(v('sup')) else sup_c
                dr = v('date')
                x.d_raw = dr if isnum(dr) or isinstance(dr, (D, dt.datetime)) else tx(dr)
                x.date = datev(x.d_raw) if x.d_raw not in ('', None) else None
            x.has = pr.data and (x.code or x.pname)
            self.cg.append(x)
        for x in self.cg:
            if not x.has:
                x.ok, x.mi, x.tip = 0, 0, self._cg_tip(x)
                continue
            j = self.item_of(x.code, x.pname)
            x.j = j
            x.cat = self.ml[j - 1].cat_i if j else 0
            x.nat = self.ml[j - 1].nat if j else 0
            m = self.ml[j - 1] if j else None
            u = tx(x.unit)
            if j == 0:
                x.uf = 0
            elif x.cat > 3:
                x.uf = 1
            else:
                U = tx(m.unit) or '公斤'
                Pu = tx(m.punit)
                if u == '' or u == U:
                    x.uf = 1
                elif Pu and u == Pu:
                    x.uf = N(m.conv) if N(m.conv) > 0 else (m.pf / m.uf if m.pf > 0 and m.uf > 0 else 0)
                else:
                    x.uf = (WEIGHT_UNITS.get(u, 0) / m.uf) if WEIGHT_UNITS.get(u, 0) > 0 and m.uf > 0 else 0
            x.sp = self.dw_idx.get(tx(x.supn), 0) if tx(x.supn) else 0
            x.utx = tx(x.use_in) if tx(x.use_in) else (x.bx if x.cat == 4 else '')
            x.ut, kk = use_code(x.utx, self.pc_key)
            x.k = kk if x.ut == 6 else 0
            x.sw = self.sow_of(x.sow_in) if x.cat == 5 else 0
            if x.cat >= 4:
                x.heads = N(x.h_in) if N(x.h_in) > 0 else (x.hx if x.hx > 0 else (x.q if u in ('头', '') else 0))
            else:
                x.heads = None
            x.qty_x = x.q * x.uf if 0 < x.cat <= 3 else None
            x.md = mon(x.date) if x.date else 0
            x.key = (f'#{excel_date(x.date)}|{x.no}|{x.code}|{x.pname}|{fmt_num(x.q)}|{fmt_num(x.a)}' if x.date else '')
    def _cg_ok(self):
        # first occurrence of the key must be in this row's batch
        firsts = {}
        for x in self.cg:
            if x.has and x.key and x.key not in firsts:
                firsts[x.key] = x.hk
        for x in self.cg:
            if not x.has:
                continue
            x.first = (x.key == '') or firsts.get(x.key) == x.hk
            hd_ = N(x.heads)
            md = x.md
            cond = (x.nok == 1 and (x.q != 0 or x.a != 0) and x.date is not None and x.date >= self.open and md <= N_MON and
                    self.mv(x.j) and self.pv(x.sp) and x.ut >= 0)
            if cond:
                if x.cat <= 3:
                    cond = x.uf > 0 and (x.ut != 6 or self.bv(x.k, md))
                elif x.cat == 4:
                    cond = x.ut == 6 and self.bv(x.k, md) and hd_ > 0
                else:
                    cond = self.zv(x.sw) and hd_ > 0
            x.ok = 1 if cond and x.first else 0
            x.mi = md if x.ok else 0
            x.tip = self._cg_tip(x)

    def _cg_tip(self, x):
        heads = self._head_tip(x, N_HDR_CG)
        if heads is not None:
            return heads
        if not x.has:
            return '（没有物料的行：标题、空行等，不算）'
        cat, hd_, md = x.cat, N(x.heads), x.md
        rules = [
            (x.nok == 0, '数量、单价、金额、头数、重量认不出来（要是数字；这行不算）'),
            (x.q == 0 and x.a == 0, '（没有数量和金额的行，不算）'),
            (x.d_raw not in ('', None) and x.date is None, '日期认不出来（要像 2026-01-05 这样；这行不算）'),
            (x.date is None, '没有日期（这行不算）'),
            (x.date is not None and x.date < self.open, '（开账以前的，不算：开账那天的库存在【物料】填期初）'),
            (md > N_MON, MON_MSG),
            (x.j == 0, '物料认不出来：编码、名称都不在【物料】表（先到【物料】加上；这行不算）'),
            (not self.mv(x.j), '【物料】表这个物料那一行有问题（这行不算）'),
            (tx(x.supn) == '', '没有供应商：导出没有供应商栏的，在右边「供应商」填（这行不算）'),
            (x.sp == 0, '供应商不在【往来单位】表（这行不算）'),
            (not self.pv(x.sp), '【往来单位】表这个供应商那一行有问题（这行不算）'),
            (x.ut == -1, '「用在」认不出来（填种猪群、商品猪（共同）、制造费用、管理费用、销售费用或批次号；这行不算）'),
            (cat == 4 and x.utx == '', '外购仔猪要在右边「用在」填批次号（这行不算）'),
            (cat == 4 and x.ut != 6, '外购仔猪的「用在」要填批次号（这行不算）'),
            (cat <= 3 and x.uf == 0, '单位对不上：导出的单位跟【物料】的库存单位不一样（在【物料】填采购单位和换算；这行不算）'),
            (x.ut == 6 and not self.bv(x.k), '【批次】表这一批那一行有问题（这行不算）'),
            (x.ut == 6 and self.win_bad(x.k, md), f'日期不在这一批的期间（进栏起 {N_LIFE} 个月；这行不算）'),
            (cat >= 4 and hd_ <= 0, '买猪要有头数（导出没有头数栏的在右边「头数」填；这行不算）'),
            (cat == 5 and tx(x.sow_in) == '', '外购种猪要在右边「种猪编号」填【种猪台账】的编号（这行不算）'),
            (cat == 5 and x.sw == 0, '种猪编号不在【种猪台账】（这行不算）'),
            (cat == 5 and not self.zv(x.sw), '【种猪台账】这个编号那一行有问题（这行不算）'),
            (not x.first, '（同一张单上面另一批已经贴过，这行不算）'),
            (cat == 5 and self.zz[max(1, x.sw) - 1].src_i != 1, '注意：【种猪台账】这个编号的来源不是「外购」'),
            (cat <= 3 and tx(x.sow_in) != '', '注意：不是种猪，种猪编号不算'),
            (cat <= 3 and N(x.h_in) != 0, '注意：不是猪，头数不算'),
            (x.q < 0 or x.a < 0, '注意：退货（数量或金额是负数）'),
            (cat <= 3 and x.ut >= 1, '（买来直接用掉的：不进仓库，记到「用在」）'),
        ]
        for cond, msg in rules:
            if cond:
                return msg
        return ''

    def _head_tip(self, x, n_hdr):
        if not x.content and not x.right:
            return ''
        if x.is_hdr:
            return '（表头）'
        if x.hk == 0:
            return '（表头以前的行：标题等，不算）' if x.get('content', True) else ''
        if x.hk > n_hdr:
            return f'贴了超过 {n_hdr} 次（{n_hdr} 个表头），这行不算：请换一本新的录入本'
        if x.tot:
            return '（合计、小计行，不算）'
        return None

    def _xs(self):
        rows = list(T.XS_ROWS) + ([None, XS_PREFILL] + T.XS_BAD if not self.clean else [])
        P = self._paste(rows, XS_PREFILL, XS_HDR, XS_ANCHORS, N_HDR_XS)
        right = {R0 + 1 + off: v for off, v in T.XS_RIGHT.items()}
        self.xs = []
        cust_c = ''
        for i, pr in enumerate(P):
            r = R0 + i
            cust_in, type_in, batch_in, sow_in, h_in = right.get(r, (None,) * 5)
            if tx(cust_in):
                cust_c = tx(cust_in)
            elif pr.is_hdr:
                cust_c = ''
            x = Row(r=r, is_hdr=pr.is_hdr, hk=pr.hk, tot=pr.tot, d0=pr.data, cust_in=cust_in, type_in=type_in, batch_in=batch_in,
                    sow_in=sow_in, h_in=h_in, content=pr.content, right=any(tx(v) for v in (cust_in, type_in, batch_in, sow_in, h_in)))
            v = lambda k: self.pv_(pr, k)
            if pr.data:
                x.code, x.pname, x.unit, x.no = tx(v('code')), tx(v('name')), tx(v('unit')), tx(v('no'))
                x.q, x.wx, x.wjx, x.hx, x.pr = (num_t(v(k)) for k in ('qty', 'wt', 'wtj', 'heads', 'price'))
                x.a = num_t(v('amt')) if v('amt') is not None and tx(v('amt')) != '' else r2(num_t(v('qty')) * num_t(v('price')))
                x.bx = tx(v('batch'))
                x.nok = 1 if all(isnumtxt(v(k)) for k in ('qty', 'wt', 'wtj', 'heads', 'price', 'amt')) else 0
                x.custn = tx(v('cust')) if tx(v('cust')) else cust_c
                dr = v('date')
                x.d_raw = dr if isnum(dr) or isinstance(dr, (D, dt.datetime)) else tx(dr)
                x.date = datev(x.d_raw) if x.d_raw not in ('', None) else None
            x.has = pr.data and (x.code or x.pname)
            self.xs.append(x)
        for x in self.xs:
            if not x.has:
                x.ok, x.mi = 0, 0
                continue
            x.cp = self.dw_idx.get(tx(x.custn), 0) if tx(x.custn) else 0
            x.pt = self.prod_type[self.prod_idx[x.pname] - 1] if x.pname in self.prod_idx else 0
            x.bt = tx(x.batch_in) if tx(x.batch_in) else x.bx
            x.k = self.batch_of(x.bt)
            x.sw = self.sow_of(x.sow_in)
            ti = code_of(x.type_in, SALE_TYPES)
            x.ti = ti
            x.typ = ti if ti else (x.pt if x.pt else (1 if x.bt else (5 if tx(x.sow_in) else 6)))
            u = tx(x.unit)
            x.heads = N(x.h_in) if N(x.h_in) > 0 else (x.hx if x.hx > 0 else (x.q if u == '头' else 0))
            x.kg = x.wx if x.wx > 0 else (x.wjx * 0.5 if x.wjx > 0 else (x.q * WEIGHT_UNITS[u] if WEIGHT_UNITS.get(u, 0) > 0 else 0))
            x.md = mon(x.date) if x.date else 0
            x.key = (f'#{excel_date(x.date)}|{x.no}|{x.code}|{x.pname}|{fmt_num(x.q)}|{fmt_num(x.a)}|{fmt_num(x.wx)}' if x.date else '')

    def _xs_ok(self):
        firsts = {}
        for x in self.xs:
            if x.has and x.key and x.key not in firsts:
                firsts[x.key] = x.hk
        for x in self.xs:
            if not x.has:
                x.tip = self._xs_tip(x)
                continue
            x.first = (x.key == '') or firsts.get(x.key) == x.hk
            hd_, typ, md = x.heads, x.typ, x.md
            cond = (x.nok == 1 and (x.a != 0 or hd_ != 0 or x.kg != 0) and x.date is not None and x.date >= self.open and md <= N_MON and
                    self.pv(x.cp) and (tx(x.type_in) == '' or x.ti > 0) and not (x.bt and tx(x.sow_in)) and
                    (x.bt == '' or self.bv(x.k, md)) and (tx(x.sow_in) == '' or (self.zv(x.sw) and hd_ > 0)) and
                    not (typ in (1, 4) and (x.bt == '' or hd_ <= 0)) and hd_ >= 0 and x.first)
            x.ok = 1 if cond else 0
            x.mi = md if x.ok else 0
            x.tip = self._xs_tip(x)

    def _xs_tip(self, x):
        heads = self._head_tip(x, N_HDR_XS)
        if heads is not None:
            return heads
        if not x.has:
            return '（没有品名的行：标题、空行等，不算）'
        hd_, typ, md = x.heads, x.typ, x.md
        rules = [
            (x.nok == 0, '数量、重量、头数、单价、金额认不出来（要是数字；这行不算）'),
            (x.a == 0 and hd_ == 0 and x.kg == 0, '（没有金额、头数、重量的行，不算）'),
            (x.d_raw not in ('', None) and x.date is None, '日期认不出来（要像 2026-01-05 这样；这行不算）'),
            (x.date is None, '没有日期（这行不算）'),
            (x.date is not None and x.date < self.open, '（开账以前的，不算：开账那天的应收在【往来单位】填期初）'),
            (md > N_MON, MON_MSG),
            (tx(x.custn) == '', '没有客户：导出没有客户栏的，在右边「客户」填（散客可以填「零售客户」；这行不算）'),
            (x.cp == 0, '客户不在【往来单位】表（这行不算）'),
            (not self.pv(x.cp), '【往来单位】表这个客户那一行有问题（这行不算）'),
            (tx(x.type_in) != '' and x.ti == 0, '销售类型只选 ' + '、'.join(SALE_TYPES) + '（这行不算）'),
            (x.bt != '' and tx(x.sow_in) != '', '批次号、种猪编号只能填一个（这行不算）'),
            (x.bt != '' and x.k == 0, '批次号不在【批次】表（这行不算）'),
            (x.bt != '' and not self.bv(x.k), '【批次】表这一批那一行有问题，或者还没进栏（这行不算）'),
            (x.bt != '' and self.win_bad(x.k, md), f'日期不在这一批的期间（进栏起 {N_LIFE} 个月；这行不算）'),
            (typ in (1, 4) and x.bt == '', '卖商品猪、仔猪要填批次号（右边「批次号」；成本才转得出来；这行不算）'),
            (typ in (1, 4) and hd_ <= 0, '卖商品猪、仔猪要有头数（导出没有头数栏的在右边「头数」填；这行不算）'),
            (hd_ < 0, '头数不能是负数（退货的猪在【猪只变动】记盘盈；这行不算）'),
            (tx(x.sow_in) != '' and x.sw == 0, '种猪编号不在【种猪台账】（这行不算）'),
            (tx(x.sow_in) != '' and not self.zv(x.sw), '【种猪台账】这个编号那一行有问题（这行不算）'),
            (tx(x.sow_in) != '' and hd_ <= 0, '卖淘汰种猪要有头数（这行不算）'),
            (not x.first, '（同一张单上面另一批已经贴过，这行不算）'),
            (typ == 5 and tx(x.sow_in) == '', '注意：淘汰种猪没填种猪编号：种猪台账不会减少（没卖的、自宰的在【猪只变动】记种猪淘汰）'),
            (x.ti == 0 and x.pt == 0 and x.pname != '', '注意：品名不在【基础资料】④ 产品，按有没有批次、种猪编号认类型（可以在右边选）'),
            (typ not in (1, 4) and x.bt != '' and hd_ > 0, '（卖的是这一批的猪：头数和成本从这一批转出）'),
            (x.a < 0, '注意：金额是负数（退货、折让）'),
        ]
        for cond, msg in rules:
            if cond:
                return msg
        return ''

    # ------------------------------------------------------------------ 猪只变动
    def _bd(self):
        rows = list(T.BD_ROWS) + ([] if self.clean else list(T.BD_BAD))
        self.bd = []
        for i, (d, ty, batch, sow, heads, wt, val, note_) in enumerate(rows):
            x = Row(r=R0 + i, date=d, type=ty, batch=batch, sow=sow, heads=heads, wt=wt, val=val)
            x.typ = code_of(ty, BD_TYPES)
            x.kraw = self.batch_of(batch)
            x.swraw = self.sow_of(sow)
            x.md = mon(d) if d else 0
            self.bd.append(x)

    def _bd_finish(self):
        for x in self.bd:
            typ, hd_, md = x.typ, N(x.heads), x.md
            isb = 1 <= typ <= 7
            nums = all(v is None or isnum(v) for v in (x.heads, x.wt, x.val))
            cond = (x.date is not None and x.date >= self.open and md <= N_MON and typ > 0 and nums and hd_ > 0)
            if cond:
                if isb:
                    cond = self.bv(x.kraw, md) and ((self.zv(x.swraw) and self.zz[max(1, x.swraw) - 1].src_i == 2 and isnum(x.val)
                                                    and N(x.val) >= 0) if typ == 5 else tx(x.sow) == '')
                else:
                    cond = self.zv(x.swraw) and tx(x.batch) == ''
            x.ok = 1 if cond else 0
            x.mi = md if x.ok else 0
            x.k = x.kraw if x.ok and isb else 0
            x.sw = x.swraw if x.ok and (typ == 5 or typ >= 8) else 0
            rules = []
            if x.date is None:
                rules.append((True, '没填日期'))
            rules += [(x.date is not None and x.date < self.open, '（开账以前的，不算：开账那天的猪填在【批次】【种猪台账】的期初）'),
                      (md > N_MON, MON_MSG),
                      (tx(x.type) == '', '类型没选（' + '、'.join(BD_TYPES) + '）'), (typ == 0, '类型只选 ' + '、'.join(BD_TYPES)),
                      (not nums, '头数、重量、价值要填数字'), (hd_ <= 0, '头数要填（大于 0）'),
                      (isb and tx(x.batch) == '', '要填批次号'), (isb and x.kraw == 0, '批次号不在【批次】表'),
                      (isb and typ not in (1, 7) and not self.bv(x.kraw), '【批次】表这一批那一行有问题，或者还没进栏'),
                      (isb and not self.bv(x.kraw), '【批次】表这一批那一行有问题'),
                      (isb and self.win_bad(x.kraw, md), f'日期不在这一批的期间（进栏起 {N_LIFE} 个月）'),
                      (typ == 5 and tx(x.sow) == '', '转种猪要填种猪编号（先在【种猪台账】建一行，来源选自留）'),
                      ((typ == 5 or typ >= 8) and tx(x.sow) != '' and x.swraw == 0, '种猪编号不在【种猪台账】'),
                      ((typ == 5 or typ >= 8) and not self.zv(x.swraw), '【种猪台账】这个编号那一行有问题'),
                      (typ == 5 and self.zz[max(1, x.swraw) - 1].src_i != 2, '转种猪的那一行【种猪台账】来源要选「自留」'),
                      (typ == 5 and not isnum(x.val), '转种猪要填价值（转出这一批的成本，也是种猪的原值；可以看报表本【批次成本】这一批的单位成本）'),
                      (typ == 5 and N(x.val) < 0, '价值不能是负数'),
                      (typ >= 8 and tx(x.sow) == '', '种猪淘汰、死亡要填种猪编号'),
                      (typ >= 8 and tx(x.batch) != '', '种猪的不用填批次号（这行不算）'),
                      (isb and typ != 5 and tx(x.sow) != '', '这个类型不用填种猪编号（这行不算）'),
                      (typ != 5 and isnum(x.val), '注意：只有转种猪才填价值（这个不算）'),
                      (hd_ > 0 and hd_ != int(hd_), '注意：头数不是整数')]
            x.tip = next((m for c, m in rules if c), '')

    # ------------------------------------------------------------------ 批次
    def _pc_start(self):
        for k, b in enumerate(self.pc, 1):
            dbuy = min([x.date for x in self.cg if x.has and x.k == k and x.cat == 4 and x.date], default=None)
            dwean = min([x.date for x in self.bd if x.kraw == k and x.typ == 1 and x.date], default=None)
            dgain = min([x.date for x in self.bd if x.kraw == k and x.typ == 7 and x.date], default=None)
            ds = [d for d in (dbuy, dwean, dgain) if d]
            b.dmin = min(ds) if ds else None
            if not tx(b.no):
                b.s = 0
            elif b.h0 > 0 or b.c0 != 0:
                b.s = 1
            elif b.dmin is None:
                b.s = 0
            else:
                b.s = max(1, mon(b.dmin))

    def _pc(self):
        self._bd_finish()
        for k, b in enumerate(self.pc, 1):
            b.hb = sum(N(x.heads) for x in self.cg if x.has and x.k == k and x.ok and x.cat == 4)
            b.hw = sum(N(x.heads) for x in self.bd if x.k == k and x.ok and x.typ == 1)
            b.hg = sum(N(x.heads) for x in self.bd if x.k == k and x.ok and x.typ == 7)
            b.hx = sum(N(x.heads) for x in self.bd if x.k == k and x.ok and 2 <= x.typ <= 6)
            b.hs = None          # needs 销售 rows (ok): done after _xs is final
        for x in self.xs:
            pass
        for k, b in enumerate(self.pc, 1):
            b.hs = sum(N(x.heads) for x in self.xs if x.has and x.k == k and x.ok)
            if not b.ok:
                b.src = b.din = b.hin = b.hnow = b.state = ''
            else:
                if b.s == 0:
                    b.src = '还没进栏'
                else:
                    parts = (['期初'] if b.h0 > 0 else []) + (['外购'] if b.hb > 0 else []) + (['自繁'] if b.hw > 0 else [])
                    b.src = '＋'.join(parts)
                b.din = '' if b.s == 0 else (self.open if (b.h0 > 0 or b.c0 != 0) else b.dmin)
                b.hin = b.h0 + b.hb + b.hw + b.hg
                b.hnow = b.hin - b.hs - b.hx
                b.state = '还没进栏' if b.s == 0 else ('在栏' if b.hnow > 0 else ('已清栏' if b.hnow == 0 else '头数是负数'))
            if not tx(b.no):
                b.tip = ''
            elif wild(b.no):
                b.tip = WILD
            elif not b.first:
                b.tip = '批次号重复（只认第一个）'
            elif b.fixed:
                b.tip = '批次号不能叫「种猪群」「商品猪（共同）」「制造费用」「管理费用」「销售费用」'
            elif b.h0 < 0:
                b.tip = '期初头数不能是负数'
            elif b.c0 != 0 and b.h0 == 0:
                b.tip = '有期初成本没有期初头数'
            elif b.ok and b.s == 0:
                b.tip = '注意：这一批还没进栏（没有外购、断奶转入、期初）'
            elif b.ok and N(b.hnow) < 0:
                b.tip = '注意：现存头数是负数（卖的、死的比进的多？）'
            elif b.ok and b.hb > 0 and b.hw > 0:
                b.tip = '注意：外购和自繁混在一批（成本照样按一批算）'
            else:
                b.tip = ''

    # ------------------------------------------------------------------ 种猪台账
    def _zz(self):
        for i, z in enumerate(self.zz, 1):
            no, typ, src, heads, din, dprod, cost, pre, salv, months = z.raw
            z.bh = sum(N(x.heads) for x in self.cg if x.has and x.sw == i and x.cat == 5 and x.ok)
            z.bc = sum(x.a for x in self.cg if x.has and x.sw == i and x.cat == 5 and x.ok)
            z.bd = min([x.date for x in self.cg if x.has and x.sw == i and x.cat == 5 and x.ok], default=None)
            z.gh = sum(N(x.heads) for x in self.bd if x.sw == i and x.typ == 5 and x.ok)
            z.gv = sum(N(x.val) for x in self.bd if x.sw == i and x.typ == 5 and x.ok)
            z.gd = min([x.date for x in self.bd if x.sw == i and x.typ == 5 and x.ok], default=None)
            key = tx(no) != ''
            si, ti = z.src_i, z.typ_i
            # 淡绿 defaults (typed values win)
            dh = (z.bh if z.bh > 0 else '') if si == 1 else (z.gh if si == 2 else '')
            z.heads_c = dh if key else ''
            z.heads_v = heads if heads is not None else z.heads_c
            dd = (z.bd or '') if si == 1 else ((z.gd or '') if si == 2 else '')
            z.din_c = dd if key else ''
            z.din_v = din if din is not None else z.din_c
            z.dprod_c = '' if (not key or ti == 2) else (z.din_v if isinstance(z.din_v, D) else '')
            z.dprod_v = dprod if dprod is not None else z.dprod_c
            z.cost_c = ((z.bc if z.bh > 0 else '') if si == 1 else (z.gv if si == 2 else '')) if key else ''
            z.cost_v = cost if cost is not None else z.cost_c
            z.salv_c = self.sow_salv if key else ''
            z.salv_v = salv if salv is not None else z.salv_c
            z.months_c = self.sow_m if key else ''
            z.months_v = months if months is not None else z.months_c
            M = max(1, N(z.months_v))
            rate = N(z.salv_v) if z.salv_v != '' else 0
            z.h = max(0, z.heads_v) if (z.ok and isnum(z.heads_v)) else 0
            z.im = 0 if (z.h == 0 or si == 3 or not isinstance(z.din_v, D)) else (0 if z.din_v < self.open else mon(z.din_v))
            z.ph = N(z.cost_v) / z.h if z.h else 0
            prodm = mon(z.dprod_v) if isinstance(z.dprod_v, D) else FAR
            sm = prodm + 1
            el = 0 if prodm == FAR else max(0, min(M, 1 - sm))
            if z.h == 0:
                z.pa = 0
            elif si == 3 and pre is not None:
                z.pa = N(pre) / z.h
            else:
                z.pa = z.ph * (1 - rate) * el / M
            z.L = 0 if (z.h == 0 or prodm == FAR) else M - el
            z.s1 = FAR if z.L <= 0 else max(sm, 1)
            z.e = 0 if z.L <= 0 else z.s1 + z.L - 1
            z.d = 0 if z.L <= 0 else max(0, z.ph * (1 - rate) - z.pa) / z.L
            z.dh = z.d * z.h
            z.pre, z.rate, z.prodm = pre, rate, prodm

    def _zz_finish(self):
        for i, z in enumerate(self.zz, 1):
            z.ch = (sum(N(x.heads) for x in self.bd if x.sw == i and x.typ >= 8 and x.ok) +
                    sum(N(x.heads) for x in self.xs if x.has and x.sw == i and x.ok))
            if not z.ok:
                z.hnow = z.mdep = z.nv = z.state = ''
            else:
                z.hnow = z.h - z.ch
                z.mdep = z.d
                z.nv = z.hnow * (z.ph - z.pa - z.d * min(z.L, max(0, self.last_m - z.s1 + 1)))
                if z.h == 0:
                    z.state = ''
                elif z.hnow <= 0:
                    z.state = '已淘汰'
                elif z.prodm == FAR:
                    z.state = '未投产'
                elif z.L > 0:
                    z.state = '已提满' if self.last_m > z.e else '在群'
                else:
                    z.state = '已提满'
            no = z.raw[0]
            si, ti = z.src_i, z.typ_i
            nums = all(v == '' or v is None or isnum(v) for v in (z.heads_v, z.cost_v, z.pre, z.months_v))
            dbad = ((tx(z.din_v) != '' and not isinstance(z.din_v, D)) or (tx(z.dprod_v) != '' and not isinstance(z.dprod_v, D)))
            rules = [(wild(no), WILD), (not z.first, '编号重复（只认第一个）'), (ti == 0, '类型只选 ' + '、'.join(ZZ_TYPES)),
                     (si == 0, '来源只选 ' + '、'.join(ZZ_SRC)), (not nums, '头数、原值、折旧月数要填数字'),
                     (dbad, DATE_BAD),
                     (z.h <= 0, '没有头数（外购的在采购入库填种猪编号；自留的在猪只变动记转种猪；期初的手填）'),
                     (N(z.cost_v) < 0, '原值不能是负数'),
                     (si == 1 and z.bh > 0 and abs(N(z.cost_v) - z.bc) > 0.005, '原值要等于采购入库这个编号的金额（不然应付和原值对不上）'),
                     (si == 1 and z.bh > 0 and N(z.heads_v) != z.bh, '头数要等于采购入库这个编号的头数'),
                     (si == 2 and abs(N(z.cost_v) - z.gv) > 0.005, '原值要等于猪只变动「转种猪」填的价值（不然批次转出和原值对不上）'),
                     (si == 2 and N(z.heads_v) != z.gh, '头数要等于猪只变动「转种猪」的头数'),
                     (si != 3 and z.pre is not None, '开账前已提折旧只有来源「期初」才填'),
                     (si == 3 and isinstance(z.din_v, D) and z.din_v >= self.open, '来源「期初」是开账那天就有的，入群日期要在开账以前（开账以后的选外购或自留）'),
                     (si != 3 and isinstance(z.din_v, D) and z.din_v < self.open, '入群日期在开账以前：来源选「期初」'),
                     (si == 3 and ti != 2 and not isinstance(z.dprod_v, D) and z.pre is None, '期初的种猪要填投产日期（或开账前已提折旧）'),
                     (isinstance(z.dprod_v, D) and isinstance(z.din_v, D) and z.dprod_v < z.din_v, '投产日期早于入群日期'),
                     (z.rate < 0 or z.rate >= 1, '残值率填 0～1 之间（30% 填 30%）'),
                     (z.h > 0 and z.ch > z.h, '淘汰、死亡的头数比这一群的头数多'),
                     (si == 1 and z.bh == 0 and N(z.cost_v) > 0, '注意：没有采购入库：付款在资金流水记「买设备、猪舍、种猪」填这个编号（原值－已付＝应付设备款）'),
                     (ti == 2 and not isinstance(z.dprod_v, D), '注意：后备母猪还没投产，不提折旧（配上种以后填投产日期）'),
                     (z.h > 0 and N(z.cost_v) == 0, '注意：原值是 0（不提折旧）')]
            empty = tx(no) == '' and tx(z.raw[1]) == '' and tx(z.raw[2]) == ''
            z.tip = '' if empty else next((m for c, m in rules if c), '')

    # ------------------------------------------------------------------ 固定资产、长期待摊
    def _fa(self):
        self.fa = []
        for i, a in enumerate(T.FAS, 1):
            no, name, kind, use, buy, cost, pre, disp, damt, months = a
            x = Row(no=no, name=name, kind=kind, use=use, buy=buy, cost=cost, pre=pre, disp=disp, damt=damt)
            x.salv_c = self.fa_salv
            x.months_c = 60 if not tx(kind) else GD_MONTHS.get(kind, 0)
            x.months_v = months if months is not None else x.months_c
            rate = x.salv_c
            x.use_i = code_of(use, USES, USE_ALIAS)
            x.acq = mon(buy) if buy else 0
            x.di = mon(disp) if disp else FAR
            x.ok = 1 if (no and x.use_i > 0 and buy and N(cost) > 0 and N(x.months_v) > 0 and 0 <= rate < 1 and x.di >= 1 and
                         (disp is None or disp >= buy) and (pre is None or x.acq < 1)) else 0
            x.cap = max(0, r2(N(cost) * (1 - rate))) if x.ok else 0
            x.mdep = r2(x.cap / N(x.months_v)) if x.ok else 0
            if not x.ok or x.acq >= 1:
                x.base = 0
            else:
                x.base = min(x.cap, N(pre) if pre is not None else min(max(0, -x.acq), N(x.months_v)) * x.mdep)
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

    def _fa_finish(self):
        L_ = self.last_m
        for x in self.fa:
            if not x.ok:
                x.accum = ''
            elif x.di <= L_:
                x.accum = x.cumd
            else:
                x.accum = x.base + x.mdep * max(0, min(x.end, L_) - x.s1 + 1) + (x.adj if (x.adjm > 0 and x.adjm <= L_) else 0)
            x.tip = '' if x.ok else '?'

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
            self.txs.append(x)

    def _tx_finish(self):
        L_ = self.last_m
        for x in self.txs:
            x.left = '' if not x.ok else (N(x.cost) - x.base - x.mamt * max(0, min(x.last, L_) - x.s1 + 1) -
                                         (x.adj if (x.n > 0 and x.last <= L_) else 0))

    # ------------------------------------------------------------------ 领用、盘点
    def _ly(self):
        rows = list(T.LY_ROWS) + ([] if self.clean else list(T.LY_BAD))
        self.ly = []
        for i, (d, item, qty, use) in enumerate(rows):
            x = Row(r=R0 + i, date=d, item=item, qty=qty, use=use)
            x.j = self.item_of(item, item)
            x.cat = self.ml[x.j - 1].cat_i if x.j else 0
            x.nat = self.ml[x.j - 1].nat if x.j else 0
            x.ut, kk = use_code(use, self.pc_key)
            x.k = kk if x.ut == 6 else 0
            md = mon(d) if d else 0
            cond = (d is not None and d >= self.open and md <= N_MON and self.mv(x.j) and self.ml[max(1, x.j) - 1].cat_i <= 3 and
                    isnum(qty) and N(qty) != 0 and x.ut >= 1 and (x.ut != 6 or self.bv(x.k, md)))
            x.ok = 1 if cond else 0
            x.mi = md if x.ok else 0
            x.unit = (tx(self.ml[x.j - 1].unit) or '公斤') if x.j else ''
            x.kg = N(qty) * self.ml[x.j - 1].kg if (x.ok and x.nat == 1) else 0
            rules = [(d is not None and d < self.open, '（开账以前的，不算）'), (md > N_MON, MON_MSG),
                     (tx(item) == '', '物料没填'), (x.j == 0, '物料不在【物料】表（编码或名称对不上）'),
                     (not self.mv(x.j), '【物料】表这个物料那一行有问题'),
                     (x.cat > 3, '仔猪、种猪不用领用（外购的在采购入库就进批次、种猪台账了）'),
                     (not isnum(qty), '数量要填数字'), (N(qty) == 0, '没填数量'),
                     (tx(use) == '', '「用在」没选（种猪群、批次号、商品猪（共同）、制造费用…）'),
                     (x.ut == -1, '「用在」认不出来（填种猪群、商品猪（共同）、制造费用、管理费用、销售费用或批次号）'),
                     (x.ut == 6 and not self.bv(x.k), '【批次】表这一批那一行有问题，或者还没进栏'),
                     (x.ut == 6 and self.win_bad(x.k, md), f'日期不在这一批的期间（进栏起 {N_LIFE} 个月）'),
                     (N(qty) < 0, '注意：数量是负数（退回仓库）')]
            x.tip = next((m for c, m in rules if c), '')
            x.md = md
            self.ly.append(x)

    def _pd(self):
        rows = list(T.PD_ROWS) + ([] if self.clean else list(T.PD_BAD))
        self.pdr = []
        for i, (d, item, count, use) in enumerate(rows):
            x = Row(r=R0 + i, date=d, item=item, count=count)
            x.use = use if use is not None else '制造费用'
            x.j = self.item_of(item, item)
            x.nat = self.ml[x.j - 1].nat if x.j else 0
            x.ut, kk = use_code(x.use, self.pc_key)
            x.k = kk if x.ut == 6 else 0
            md = mon(d) if d else 0
            prev = sum(1 for y in self.pdr if y.j == x.j and y.mi == md and y.ok)
            cond = (d is not None and d >= self.open and md <= N_MON and self.mv(x.j) and self.ml[max(1, x.j) - 1].cat_i <= 3 and
                    isnum(count) and N(count) >= 0 and x.ut >= 1 and (x.ut != 6 or self.bv(x.k, md)))
            x.ok = 1 if (cond and prev == 0) else 0
            x.mi = md if x.ok else 0
            x.prev = prev
            x.md = md
            self.pdr.append(x)

    def _pd_finish(self):
        for x in self.pdr:
            if x.ok:
                pms = [y.mi for y in self.pdr if y.ok and y.j == x.j and y.mi < x.mi]
                x.pm = max(pms) if pms else 0
                x.pq = (self.ml[x.j - 1].q0 if x.pm == 0 else
                        sum(N(y.count) for y in self.pdr if y.ok and y.j == x.j and y.mi == x.pm))
                lo, hi = x.j * 100 + x.pm, x.j * 100 + x.mi
                x.book = (x.pq + sum(N(c.qty_x) for c in self.cg if c.has and c.pk and lo < c.pk <= hi)
                          - sum(N(l.qty) for l in self.ly if l.pk and lo < l.pk <= hi))
                x.diff = x.book - N(x.count)
            else:
                x.pm = x.pq = 0
                x.book = x.diff = ''
            x.unit = (tx(self.ml[x.j - 1].unit) or '公斤') if x.j else ''
            x.kg = N(x.diff) * self.ml[x.j - 1].kg if (x.ok and x.nat == 1) else 0
            md = x.md
            rules = [(x.date is not None and x.date < self.open, '（开账以前的，不算：开账那天的库存填在【物料】期初）'), (md > N_MON, MON_MSG),
                     (tx(x.item) == '', '物料没填'), (x.j == 0, '物料不在【物料】表（编码或名称对不上）'),
                     (not self.mv(x.j), '【物料】表这个物料那一行有问题'),
                     (self.ml[max(1, x.j) - 1].cat_i > 3, '仔猪、种猪不在这里盘（猪的盘点在【猪只变动】记盘亏、盘盈）'),
                     (not isnum(x.count), '实盘数量要填数字'), (N(x.count) < 0, '实盘数量不能是负数'),
                     (x.ut == -1, '「差额记到」认不出来（填种猪群、商品猪（共同）、制造费用、管理费用、销售费用或批次号）'),
                     (x.ut == 0, '「差额记到」没填'),
                     (x.ut == 6 and not self.bv(x.k), '【批次】表这一批那一行有问题，或者还没进栏'),
                     (x.ut == 6 and self.win_bad(x.k, md), f'日期不在这一批的期间（进栏起 {N_LIFE} 个月）'),
                     (x.prev > 0, '这个物料这个月上面已经盘过了（只认第一行）'),
                     (x.ok and N(x.diff) < 0, '注意：实盘比账面多（盘盈）')]
            x.tip = next((m for c, m in rules if c), '')

    # ------------------------------------------------------------------ 工资表
    def _gz(self):
        rows = list(T.GZ_ROWS) + ([] if self.clean else list(T.GZ_BAD))
        self.gz = []
        for i, (month, emp, piece, bonus, ded) in enumerate(rows):
            x = Row(r=R0 + i, month=month, emp=emp, piece=piece, bonus=bonus, ded=ded)
            e = self.yg_idx.get(tx(emp), 0)
            x.emp_i = e
            if e:
                y = self.yg[e - 1]
                x.use, x.base, x.allow, x.soc_p, x.soc_c = y.use, y.base, y.allow, y.soc_p, y.soc_c
            else:
                x.use = x.base = x.allow = x.soc_p = x.soc_c = ''
            x.use_i = code_of(x.use, USES, USE_ALIAS)
            x.gross = N(x.base) + N(x.allow) + N(piece) + N(bonus) - N(ded)
            xx = x.gross - N(x.soc_p) - TAX_FREE
            x.tax = r2(max([0] + [xx * rt - qd for _, rt, qd in TAX_BRACKETS]))
            x.net = x.gross - N(x.soc_p) - x.tax
            md = mon(month)
            prev = sum(1 for y in self.gz if y.emp_i == e and y.mi == md)
            ok = md >= 1 and md <= N_MON and e > 0 and self.yg[max(1, e) - 1].ok == 1 and x.use_i > 0 and prev == 0
            x.ok = 1 if ok else 0
            x.mi = md if x.ok else 0
            x.cost = x.gross + N(x.soc_c) if x.ok else 0
            x.wh = N(x.soc_p) + N(x.tax) + N(x.soc_c) if x.ok else 0
            rules = [(md < 1, '（开账以前的工资，不算：开账时欠的工资填【期初余额】应付职工薪酬）'), (md > N_MON, MON_MSG),
                     (tx(emp) == '', '姓名没填'), (e == 0, '姓名不在【员工】表'), (self.yg[max(1, e) - 1].ok == 0, '【员工】表这个人那一行有问题'),
                     (x.use_i == 0, '归属只选 ' + '、'.join(USES)), (prev > 0, '这个人这个月上面已经有一行了（只认第一行）'),
                     (x.net < 0, '注意：实发是负数')]
            x.tip = next((m for c, m in rules if c), '')
            self.gz.append(x)

    # ------------------------------------------------------------------ 资金流水
    def _zj(self):
        rows = T.zj_rows(self.clean)
        self.zj = []
        first_cat = {}
        for i, (name, ty, *_rest) in enumerate(self.cats, 1):
            t = code_of(ty, CAT_TYPES)
            first_cat.setdefault(t, name)
        for i, (d, acct, memo, inc, out, cat, party, use_in, peer, asset) in enumerate(rows):
            x = Row(r=R0 + i, date=d, acct=acct, memo=memo, inc=inc, out=out, party=party, use_in=use_in, peer=peer, asset=asset)
            p = self.dw_idx.get(tx(party), 0) if tx(party) else 0
            x.p_i = p
            pt = self.dw[p - 1].type_i if p else 0
            content = d is not None or N(inc) != 0 or N(out) != 0
            if not content:
                cdef = ''
            elif tx(peer):
                cdef = first_cat.get(12, '')
            elif tx(asset):
                cdef = first_cat.get(11, '')
            elif p > 0 and pt > 0:
                cdef = first_cat.get({1: 1, 2: 2, 3: 10, 4: 10, 5: 10}[pt], '')
            else:
                cdef = ''
            x.cat_c = cdef
            x.cat = cat if cat is not None else cdef
            x.acc_i = (1 if self.acc_rows[0][0] else 0) if tx(acct) == '' else self.acc_idx.get(tx(acct), 0)
            x.acc_t = self.acc_type[x.acc_i - 1] if x.acc_i else 0
            ci = self.cat_idx.get(tx(x.cat), 0) if tx(x.cat) else 0
            x.cat_i = ci
            x.ct = self.cat_type[ci - 1] if ci else 0
            x.gs = self.cat_gs[ci - 1] if ci else 0
            x.nat = self.cat_nat[ci - 1] if ci else 0
            x.p_t = pt
            x.ut, kk = use_code(use_in, self.pc_key)
            x.k = kk if x.ut == 6 else 0
            pi = self.acc_idx.get(tx(peer), 0) if tx(peer) else 0
            x.peer_i = 0 if pi == x.acc_i else pi
            a = '#' + tx(asset)
            if not tx(asset):
                x.as_t, x.as_i = 0, 0
            elif a in self.fa_key:
                x.as_t, x.as_i = 1, self.fa_key[a]
            elif a in self.tx_key:
                x.as_t, x.as_i = 2, self.tx_key[a]
            elif a in self.zz_key:
                x.as_t, x.as_i = 3, self.zz_key[a]
            else:
                x.as_t, x.as_i = -1, 0
            md = mon(d) if d else 0
            x.md = md
            inmon = d is not None and d >= self.open and md <= N_MON
            nums = all(v is None or isnum(v) for v in (inc, out))
            x.ok = 1 if (inmon and x.acc_i > 0 and nums and (N(inc) != 0 or N(out) != 0) and (N(inc) == 0 or N(out) == 0)) else 0
            x.mi = md if x.ok else 0
            x.net = r2(N(inc) - N(out)) if x.ok else 0
            self.zj.append(x)

    def _zj_finish(self):
        for x in self.zj:
            ct, gs, ut, k, p = x.ct, x.gs, x.ut, x.k, x.p_i
            av = (self.fa[x.as_i - 1].ok if x.as_t == 1 else self.txs[x.as_i - 1].ok if x.as_t == 2 else
                  self.zz[x.as_i - 1].ok if x.as_t == 3 else 0) if x.as_t > 0 else self.fa[0].ok
            exp_ok, inc_ok = gs in GS_EXP, gs in GS_INC
            bad = (x.cat_i == 0 or (tx(x.party) and not self.pv(p)) or (ct in (1, 2) and p == 0) or (ct == 3 and not exp_ok) or
                   (ct == 3 and ut == -1) or (ct == 3 and ut == 6 and not self.bv(k, x.mi)) or (ct == 4 and not inc_ok) or
                   (ct == 11 and (x.as_t <= 0 or av != 1)) or (ct == 12 and x.peer_i == 0) or (ct != 12 and x.peer_i > 0))
            x.eff = 0 if (x.ok == 0 or ct == 0) else (0 if bad else ct)
            x.ot = (ut if ut >= 1 else gs) if x.eff == 3 else (gs if x.eff == 4 else 0)
            x.amt = -x.net if x.eff in (3, 4) else 0
        # running balance (per account) and tips
        for i, x in enumerate(self.zj):
            if x.ok:
                a = x.acc_i
                x.bal = r2(self.acc_open[a - 1] + sum(y.net for y in self.zj[:i + 1] if y.acc_i == a) -
                           sum(y.net for y in self.zj[:i + 1] if y.peer_i == a and y.eff == 12))
            else:
                x.bal = ''
            d, ct, gs, ut, k, p, md = x.date, x.ct, x.gs, x.ut, x.k, x.p_i, x.md
            nums = all(v is None or isnum(v) for v in (x.inc, x.out))
            av = (self.fa[x.as_i - 1].ok if x.as_t == 1 else self.txs[x.as_i - 1].ok if x.as_t == 2 else
                  self.zz[x.as_i - 1].ok if x.as_t == 3 else 0) if x.as_t > 0 else self.fa[0].ok
            rules = [(d is None, '没填日期'), (d is not None and d < self.open, '（开账以前的，不算：开账那天的余额填在【基础资料】② 期初余额）'),
                     (md > N_MON, MON_MSG),
                     (tx(x.acct) and x.acc_i == 0, '账户不在【基础资料】② 资金账户'), (x.acc_i == 0, '【基础资料】还没有账户'),
                     (not nums, '收入、支出要填数字'), (N(x.inc) != 0 and N(x.out) != 0, '一行只填收入或支出一边'),
                     (N(x.inc) == 0 and N(x.out) == 0, '没填金额'),
                     (tx(x.peer) and x.peer_i == 0, '对方账户不对（不在账户表，或者跟本账户一样）'),
                     (tx(x.cat) == '', '收支类别没选（工资、电费、货款…从下拉选）'), (x.cat_i == 0, '收支类别不在【基础资料】③'),
                     (tx(x.party) and p == 0, '往来单位不在【往来单位】表'),
                     (tx(x.party) and not self.pv(p), '【往来单位】表这个单位那一行有问题'),
                     (ct in (1, 2) and tx(x.party) == '', '收客户款、付供应商款要选往来单位'),
                     (ct == 3 and gs not in GS_EXP, '这个类别是「费用」却没设归属（【基础资料】③）'),
                     (ct == 4 and gs not in GS_INC, '这个类别是「其他收入」却没设利润表项目（【基础资料】③）'),
                     (ct == 3 and ut == -1, '「用在」认不出来（填种猪群、商品猪（共同）、制造费用、管理费用、销售费用或批次号）'),
                     (ct == 3 and ut == 6 and not self.bv(k), '【批次】表这一批那一行有问题，或者还没进栏'),
                     (ct == 3 and ut == 6 and self.win_bad(k, md), f'日期不在这一批的期间（进栏起 {N_LIFE} 个月）'),
                     (ct == 11 and tx(x.asset) == '', '买设备、猪舍、种猪要填资产编号（【固定资产】【长期待摊】【种猪台账】的编号）'),
                     (ct == 11 and x.as_t <= 0, '资产编号不在【固定资产】【长期待摊】【种猪台账】'),
                     (ct == 11 and av != 1, '那个资产那一行有问题'),
                     (ct == 12 and x.peer_i == 0, '内部转账要选对方账户'),
                     (ct != 12 and x.peer_i > 0, '填了对方账户的，收支类别要选内部转账'),
                     (tx(x.use_in) and ct != 3, '注意：只有「费用」才用「用在」（这个不算）'),
                     (tx(x.asset) and ct != 11, '注意：只有「买设备、猪舍、种猪」才用资产编号（这个不算）'),
                     (ct == 12 and tx(x.party), '注意：内部转账不用填往来单位（不算）'),
                     (ct == 1 and x.p_t != 1, '注意：收客户款的单位不是客户类型'),
                     (ct == 2 and x.p_t != 2, '注意：付供应商款的单位不是供应商类型'),
                     (x.ok and N(x.bal) < -0.005 and x.acc_t != 5, '注意：这个账户的余额是负数')]
            empty = (d is None and tx(x.acct) == '' and tx(x.memo) == '' and N(x.inc) == 0 and N(x.out) == 0 and tx(x.party) == '' and
                     tx(x.peer) == '' and tx(x.asset) == '')
            x.tip = '' if empty else next((m for c, m in rules if c), '')

    # ------------------------------------------------------------------ 费用登记
    def _fy(self):
        rows = list(T.FY_ROWS) + ([] if self.clean else list(T.FY_BAD))
        self.fy = []
        for i, (d, cat, amt, party, use_in, months, start) in enumerate(rows):
            x = Row(r=R0 + i, date=d, cat=cat, amt=amt, party=party, use_in=use_in, months=months, start=start)
            ci = self.cat_idx.get(tx(cat), 0) if tx(cat) else 0
            x.cat_i, x.ct = ci, (self.cat_type[ci - 1] if ci else 0)
            x.gs = self.cat_gs[ci - 1] if ci else 0
            x.nat = self.cat_nat[ci - 1] if ci else 0
            p = self.dw_idx.get(tx(party), 0) if tx(party) else 0
            x.p_i = p
            if x.ct == CT['费用']:
                x.ut, kk = use_code(use_in, self.pc_key)
            else:
                x.ut, kk = 0, 0
            x.k = kk if x.ut == 6 else 0
            x.ot = (x.ut if x.ut >= 1 else x.gs) if x.ct == 3 else (x.gs if x.ct == 4 else 0)
            x.n = 1 if months is None else max(1, int(N(months)))
            md = mon(d) if d else 0
            x.s = mon(start) if start else md
            x.e = x.s + x.n - 1
            exp_ok, inc_ok = x.gs in GS_EXP, x.gs in GS_INC
            cond = (d is not None and d >= self.open and md <= N_MON and ((x.ct == 3 and exp_ok) or (x.ct == 4 and inc_ok)) and
                    isnum(amt) and N(amt) != 0 and (tx(party) == '' or self.pv(p)) and x.ut >= 0 and x.s >= 1 and x.s <= N_MON and
                    (x.ot != 6 or (x.n == 1 and self.bv(x.k, x.s))))
            x.ok = 1 if cond else 0
            x.mi = md if x.ok else 0
            x.ae = 0 if not x.ok else (N(amt) if x.ct == 3 else -N(amt))
            x.mamt_u = r2(x.ae / x.n) if x.ok else 0
            x.lamt = x.ae - x.mamt_u * (x.n - 1) if x.ok else 0
            x.mamt = abs(x.mamt_u) if x.ok else ''
            rules = [(d is not None and d < self.open, '（开账以前的，不算：开账时欠的填在【往来单位】期初应付）'), (md > N_MON, MON_MSG),
                     (tx(cat) == '', '收支类别没选'), (ci == 0, '收支类别不在【基础资料】③'),
                     (x.ct not in (3, 4), '只能登记「费用」或「其他收入」类的'),
                     (x.ct == 3 and not exp_ok, '这个类别是「费用」却没设归属（【基础资料】③）'),
                     (x.ct == 4 and not inc_ok, '这个类别是「其他收入」却没设利润表项目（【基础资料】③）'),
                     (not isnum(amt), '金额、摊销月数要填数字'), (N(amt) == 0, '没填金额'),
                     (tx(party) and p == 0, '往来单位不在【往来单位】表'), (tx(party) and not self.pv(p), '【往来单位】表这个单位那一行有问题'),
                     (x.ut == -1, '「用在」认不出来（填种猪群、商品猪（共同）、制造费用、管理费用、销售费用或批次号）'),
                     (x.s < 1, '起始月份在开账以前'), (x.s > N_MON, MON_MSG),
                     (x.ot == 6 and x.n != 1, '记到批次的只能当月（摊销月数空着）'),
                     (x.ot == 6 and not self.bv(x.k), '【批次】表这一批那一行有问题，或者还没进栏'),
                     (x.ot == 6 and self.win_bad(x.k, x.s), f'月份不在这一批的期间（进栏起 {N_LIFE} 个月）'),
                     (tx(use_in) and x.ct != 3, '注意：只有「费用」才用「用在」（这个不算）'),
                     (x.e > N_MON, f'注意：摊到开账起 {N_MON} 个月以后（以后的月份这套账不算）'),
                     (tx(party) == '', '注意：没填欠谁（算其他应付）')]
            x.tip = next((m for c, m in rules if c), '')
            self.fy.append(x)

    def _qc(self):
        names = [n_ for n_, _ in QC_ITEMS]
        self.qc = {}
        for it, amt in T.QC_ROWS:
            c = code_of(it, names)
            self.qc[c] = self.qc.get(c, 0) + N(amt)

    # ------------------------------------------------------------------ after everything
    def _last(self):
        dates = [x.date for x in self.bd if x.mi > 0] + [x.date for x in self.ly if x.mi > 0] + [x.date for x in self.pdr if x.mi > 0]
        dates += [x.date for x in self.zj if x.mi > 0] + [x.date for x in self.fy if x.mi > 0]
        dates += [x.date for x in self.cg if x.has and x.mi > 0] + [x.date for x in self.xs if x.has and x.mi > 0]
        dates += [x.month for x in self.gz if x.mi > 0]
        self.last_date = max([self.open] + dates)
        self.last_m = min(N_MON, max(1, mon(self.last_date)))
        # keys that depend on ok
        for x in self.cg:
            if not x.has:
                continue
            ok = x.ok
            x.pk = x.j * 100 + x.mi if (ok and x.cat <= 3 and x.ut == 0) else 0
            x.dm = x.a if (ok and x.cat <= 3 and x.ut >= 1) else 0
            x.bk = x.k * 100 + x.mi if (ok and (x.cat == 4 or (x.cat <= 3 and x.ut == 6))) else 0
            x.kg = (x.wx if x.cat == 4 else (x.q * x.uf * self.ml[x.j - 1].kg if x.nat == 1 else 0)) if ok else 0
            x.hd = N(x.heads) * left(x.date) if (ok and x.cat == 4) else 0
        for x in self.ly:
            x.pk = x.j * 100 + x.mi if x.ok else 0
        for x in self.pdr:
            x.pk = x.j * 100 + x.mi if x.ok else 0
        self._pd_finish()
        self._zz_finish()
        self._fa_finish()
        self._tx_finish()
        self._zj_finish()

    def _dw_bal(self):
        for p, x in enumerate(self.dw, 1):
            if not x.ok:
                x.h = x.o = ''
                continue
            x.h = r2(x.ar0 - x.ap0 + sum(s.a for s in self.xs if s.has and s.cp == p and s.ok) -
                     sum(c.a for c in self.cg if c.has and c.sp == p and c.ok) - sum(f.ae for f in self.fy if f.p_i == p and f.ok) -
                     sum(z.net for z in self.zj if z.p_i == p and z.eff in (1, 2)))
            x.o = r2(x.o0 - sum(z.net for z in self.zj if z.p_i == p and z.eff == 10))

    def _acc_bal(self):
        self.acc_bal = []
        for a in range(1, len(self.acc_rows) + 1):
            if not tx(self.acc_rows[a - 1][0]):
                self.acc_bal.append('')
                continue
            self.acc_bal.append(r2(self.acc_open[a - 1] + sum(z.net for z in self.zj if z.acc_i == a) -
                                   sum(z.net for z in self.zj if z.peer_i == a and z.eff == 12)))

    def _ml_qn(self):
        for j, m in enumerate(self.ml, 1):
            if not m.ok or m.cat_i > 3:
                m.qn = ''
                continue
            m.qn = (m.q0 + sum(N(c.qty_x) for c in self.cg if c.has and c.pk and j * 100 + 1 <= c.pk <= j * 100 + 99) -
                    sum(N(l.qty) for l in self.ly if l.j == j and l.ok) - sum(N(p.diff) for p in self.pdr if p.j == j and p.ok))


def _roundup(x):
    import math
    return int(math.ceil(x - 1e-12)) if x > 0 else int(math.floor(x + 1e-12))


def fmt_num(v):
    """number & "" in a formula: Excel writes up to 15 significant digits, no trailing .0"""
    if isinstance(v, float):
        if v == int(v) and abs(v) < 1e15:
            return str(int(v))
        return f'{v:.15g}'
    return str(v)
