"""Independent Python model of the A109 entry book for test109.py: every auto column and 问题提示 of the entry book (including what the
two paste sheets recognise in each pasted row), worked out from tdata109's rows by the rules of the spec (SPEC_A109), without reading
any formula. tview109 adds the report book on top of it."""
import calendar
import datetime as dt
import re
from decimal import Decimal, ROUND_HALF_UP
from layout109 import *
from presets109 import PLATFORMS, CATS as PRE_CATS, CURRENCIES, SKU_CATS, KEYWORDS
import tdata109 as T

D = dt.date
EPOCH = dt.datetime(1899, 12, 30)


# ============================================================================= helpers (Excel / LibreOffice behaviour)
def xr(x, n=2):
    """ROUND like LibreOffice: 15 significant digits first, then half away from zero"""
    if x == 0:
        return 0.0
    x = float('%.15g' % x)
    s = -1 if x < 0 else 1
    return s * float(Decimal(repr(abs(x))).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    return v if isnum(v) else 0


def txt(v):
    """x&"" (a number as text the way the books write it)"""
    if v is None:
        return ''
    if isinstance(v, (dt.datetime, D)):
        return '%.15g' % serial(v)
    if isinstance(v, float) and v == int(v):
        v = int(v)
    if isinstance(v, float):
        return ('%.15g' % v)
    return str(v)


def trim(v):
    """TRIM(x&""): spaces at both ends dropped, runs of spaces inside become one"""
    return re.sub(' +', ' ', txt(v)).strip(' ')


tx = trim


def serial(v):
    if isinstance(v, dt.datetime):
        return (v - EPOCH).total_seconds() / 86400
    if isinstance(v, D):
        return (v - EPOCH.date()).days
    return v


def from_serial(x):
    return EPOCH.date() + dt.timedelta(days=int(x))


def isdate(v):
    return isinstance(v, (D, dt.datetime))


def du(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, D):
        return v
    return 0


def mon(d):
    """month number from the 开账 month (1)"""
    return (d.year - T.OPEN.year) * 12 + d.month - T.OPEN.month + 1


def same(a, b):
    """Excel text equality (not case sensitive)"""
    return txt(a).lower() == txt(b).lower()


def first(lst, v, trimmed=False):
    """MATCH(v, list, 0) on the list as typed (v trimmed); 0 when blank or not there"""
    v = trim(v)
    if v == '':
        return 0
    for i, x in enumerate(lst, 1):
        if x is not None and txt(x).lower() == v.lower():
            return i
    return 0


def red(t):
    t = tx(t)
    return bool(t) and not t.startswith('注意') and not t.startswith('（')


def wild(s):
    return any(ch in txt(s) for ch in '*?~')


def rate_of(v):
    if tx(v) == '':
        return ''
    if isnum(v):
        x = v
    else:
        s = tx(v)
        try:
            x = float(s.replace('%', '')) / (100 if '%' in s else 1)
        except ValueError:
            return ''
    return x / 100 if x >= 1 else x


def numok(*vals):
    return all(tx(v) == '' or isnum(v) for v in vals)


def clean(v):
    return txt(v).replace(',', '').replace('¥', '').replace('￥', '').replace('$', '')


def num(v):
    if isnum(v):
        return v
    s = clean(v).strip(' ')
    try:
        return float(s)
    except ValueError:
        return 0


def isnumtxt(v):
    if tx(v) == '' or isnum(v):
        return True
    try:
        float(clean(v).strip(' '))
        return True
    except ValueError:
        return False


def datev(v):
    """a date cell (INT), 20260105, or text 2026-01-05 / 2026/01/05 (with time) → date, else ''"""
    if isnum(v) or isdate(v):
        x = serial(v)
        if x >= 100000:
            s = txt(x)
            try:
                return D(int(s[:4]), int(s[4:6]), int(s[6:8]))
            except ValueError:
                return ''
        if x < 36526:
            return ''
        return from_serial(x)
    s = txt(v)
    try:
        return D(int(s[:4]), int(s[5:7]), int(s[8:10]))
    except ValueError:
        return ''


def dtv(v):
    """like datev but keeps the time of day; returns a serial number or ''"""
    if isnum(v) or isdate(v):
        x = serial(v)
        if x >= 100000:
            d = datev(v)
            return serial(d) if d != '' else ''
        return '' if x < 36526 else x
    s = txt(v)
    try:
        d = D(int(s[:4]), int(s[5:7]), int(s[8:10]))
    except ValueError:
        return ''
    t = s[11:19].strip(' ')
    frac = 0
    m = re.match(r'^(\d{1,2}):(\d{2})(?::(\d{2}))?$', t)
    if m:
        frac = (int(m.group(1)) * 3600 + int(m.group(2)) * 60 + int(m.group(3) or 0)) / 86400
    return serial(d) + frac


DATE_BAD = '日期不对（要填真的日期，例如 2026-10-8）'
WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'
NO_RATE = '没有汇率：【月度汇率】这个月这个币种还没填过（这行不算）'


def chain(pairs):
    for cond, msg in pairs:
        if cond():
            return msg
    return ''


def datechk(date, d, missing, before):
    out = [(lambda: tx(date) != '' and d == 0, DATE_BAD), (lambda: d == 0, missing)]
    if before:
        out += [(lambda: d < T.OPEN, before), (lambda: mon(d) > N_MON, MON_MSG)]
    return out


class Obj(dict):
    __getattr__ = dict.get
    __setattr__ = dict.__setitem__


def skey(v):
    return '#' + trim(v)


# ============================================================================= the model (entry book)
class Model:
    def __init__(self, alloc=None):
        self.d = T.data()
        self.alloc = 2 if alloc == '按权重' else 1
        self.grace = 3
        self.tight, self.slow = 15, 3
        pad = lambda lst, n, fill=None: list(lst) + [fill] * (n - len(lst))
        self.cos = pad([c[0] for c in T.COS], N_CO)
        self.co_tt = pad([c[2] for c in T.COS], N_CO)
        self.whs = pad([w[0] for w in T.WHS], N_WH)
        self.wh_co = pad([first(self.cos, w[1]) for w in T.WHS], N_WH, 0)
        self.wh_type = pad([2 if w[2] == '海外仓' else 1 for w in T.WHS], N_WH, 0)
        self.pfs = pad([p[0] for p in PLATFORMS], N_PF)
        self.curs = pad([c[0] for c in CURRENCIES], N_CUR)
        self.cur_names = pad([c[1] for c in CURRENCIES], N_CUR)
        self.pf_reg = pad([2 if p[1] == '跨境' else 1 for p in PLATFORMS], N_PF, 0)
        self.pf_cur = pad([first(self.curs, p[2]) for p in PLATFORMS], N_PF, 0)
        self.pf_rate = pad([p[3] for p in PLATFORMS], N_PF, 0)
        self.pf_cyc = pad([p[4] for p in PLATFORMS], N_PF, 15)
        self.accs = pad([a[0] for a in T.ACCS], N_ACC)
        self.acc_co = pad([first(self.cos, a[1]) for a in T.ACCS], N_ACC, 0)
        self.acc_type = pad([ACC_TYPES.index(a[2]) + 1 for a in T.ACCS], N_ACC, 0)
        self.acc_cur = pad([1 if tx(a[3]) == '' else first(self.curs, a[3]) for a in T.ACCS], N_ACC, 0)
        self.acc_open = pad([a[4] for a in T.ACCS], N_ACC)
        self.acc_typed_rate = pad([a[5] for a in T.ACCS], N_ACC)
        self.cats = pad([c[0] for c in PRE_CATS], N_CAT)
        self.cat_type = pad([CT[c[1]] for c in PRE_CATS], N_CAT, 0)
        self.cat_item = pad([PL_ITEMS.index(c[2]) + 1 if c[1] == '费用' else 0 for c in PRE_CATS], N_CAT, 0)
        self.scs = pad([c[0] for c in SKU_CATS], N_SC)
        self.rates()
        self.entry()

    # ------------------------------------------------------------------ 月度汇率
    def rates(self):
        self.bk = {k: [None] * (N_MON + 2) for k in range(1, N_CUR + 1)}      # 记账汇率(用), index 1..N_MON
        self.em = {k: [None] * (N_MON + 2) for k in range(1, N_CUR + 1)}      # 月末汇率(用)
        self.rin = {k: [None] * (N_MON + 2) for k in range(1, N_CUR + 1)}     # typed 记账
        ein = {k: [None] * (N_MON + 2) for k in range(1, N_CUR + 1)}
        for cur, months in T.RATES.items():
            k = self.curs.index(cur) + 1
            for i, (b, e) in enumerate(months, 1):
                self.rin[k][i] = b
                ein[k][i] = e
        for k in range(1, N_CUR + 1):
            for i in range(1, N_MON + 1):
                if k == 1:
                    self.bk[k][i] = self.em[k][i] = 1
                    continue
                v = self.rin[k][i]
                self.bk[k][i] = v if isnum(v) else (0 if i == 1 else self.bk[k][i - 1])
            for i in range(1, N_MON + 1):
                if k == 1:
                    continue
                e = ein[k][i]
                nxt = self.rin[k][i + 1] if i < N_MON else None
                self.em[k][i] = e if isnum(e) else (nxt if isnum(nxt) else self.bk[k][i])

    def rate_at(self, mi, cur):
        if cur == 1:
            return 1
        if cur < 1 or mi < 1 or mi > N_MON:
            return 0
        return N(self.bk[cur][mi])

    def first_cat(self, t):
        for i, x in enumerate(self.cat_type):
            if x == t:
                return self.cats[i]
        return ''

    def last_cat(self, t):
        out = ''
        for i, x in enumerate(self.cat_type):
            if x == t:
                out = self.cats[i]
        return out

    # ------------------------------------------------------------------ entry book
    def entry(self):
        d = self.d
        self.e_accounts()
        self.e_skus()
        self.e_stores()
        self.e_parties()
        self.e_keywords()
        sv = lambda s: s > 0 and self.st[s - 1].ok == 1
        pv = lambda p: p > 0 and self.pt[p - 1].ok == 1
        kv = lambda k: k > 0 and self.sk[k - 1].ok == 1
        self.sv, self.pv, self.kv = sv, pv, kv
        self.e_xs()
        self.e_ck()
        self.e_zd_raw()
        self.e_dr()
        self.e_zd()
        self.e_cg()
        self.e_kc()
        self.e_zj()
        # 最后记录日 / 最后月序
        dates = ([o.du for lst in (self.xs, self.zd, self.cg, self.zj) for o in lst if o.mi > 0] + [o.du for o in self.kc if o.mi > 0]
                 + [o.date for o in self.ck if o.mi > 0] + [o.date for o in self.dr if o.mi > 0])
        self.last_date = max([T.OPEN] + dates)
        self.lastm = min(N_MON, max(1, mon(self.last_date)))
        self.e_qc()
        self.e_fp()
        self.e_dz()
        self.e_derived()

    def e_accounts(self):
        self.acc_rate = []
        for a in range(1, N_ACC + 1):
            if not self.accs[a - 1]:
                self.acc_rate.append(0)
                continue
            c = self.acc_cur[a - 1]
            typed = self.acc_typed_rate[a - 1]
            orate_show = '' if c <= 1 else (typed if typed is not None else self.rate_at(1, c))
            self.acc_rate.append(1 if c == 1 else (orate_show if isnum(orate_show) else 0))

    def e_skus(self):
        rows = self.d['skus']
        self.sk = []
        keys, k1s, k2s, k3s, nks = [], [], [], [], []
        for s in rows:
            keys.append('' if tx(s[0]) == '' else skey(s[0]))
            k1s.append('' if tx(s[5]) == '' else skey(s[5]))
            k2s.append('' if tx(s[6]) == '' else skey(s[6]))
            k3s.append('' if tx(s[7]) == '' else skey(s[7]))
            nks.append(trim(s[1]))
        n = len(rows)
        cnt = lambda lst, v: sum(1 for x in lst if x != '' and x.lower() == v.lower())
        for i, s in enumerate(rows):
            o = Obj(i=i + 1, code=s[0], name=s[1], cat=s[2], unit=s[4], a=(s[5], s[6], s[7]), ref=s[8], price=s[9], state=s[10],
                    hint=s[11] if len(s) > 11 else None)
            o.key, o.ks, o.nk = keys[i], (k1s[i], k2s[i], k3s[i]), nks[i]
            o.cat_i = first(self.scs, s[2])
            o.ref_u = s[8] if isnum(s[8]) else 0
            alias_bad = []
            for kk in o.ks:
                alias_bad.append(kk != '' and (cnt(keys, kk) - (1 if kk.lower() == o.key.lower() else 0) + cnt(k1s, kk) + cnt(k2s, kk)
                                               + cnt(k3s, kk) - 1) > 0)
            dup = o.key != '' and cnt(keys[:i + 1], o.key) > 1
            o.bad = 1 if (tx(s[0]) == '' or wild(s[0]) or dup or any(wild(x) for x in o.a) or any(alias_bad) or tx(s[1]) == ''
                          or (tx(s[2]) != '' and o.cat_i == 0) or (tx(s[8]) != '' and not isnum(s[8]))
                          or (tx(s[9]) != '' and not isnum(s[9])) or tx(s[10]) not in ('', '停售', '在售')) else 0
            o.ok = 1 if (tx(s[0]) != '' and o.bad == 0) else 0
            o.alias_bad, o.dup = alias_bad, dup
            self.sk.append(o)
        self.sk += [Obj(i=i, ok=0, key='', ks=('', '', ''), nk='', cat_i=0, ref_u=0, bad=1, code=None, name=None)
                    for i in range(n + 1, N_SKU + 1)]
        self.sk_keys = [o.key for o in self.sk]
        self.sk_k = [[o.ks[j] for o in self.sk] for j in range(3)]
        self.sk_nk = [o.nk for o in self.sk]

    def sku_of(self, code, name):
        """code (or any alias) first, then the product name (TRIM'd, exact); 0 when neither fits"""
        def look(lst, v):
            for i, x in enumerate(lst, 1):
                if x != '' and x.lower() == v.lower():
                    return i
            return 0
        if trim(code) != '':
            k = skey(code)
            for lst in [self.sk_keys] + self.sk_k:
                i = look(lst, k)
                if i:
                    return i
        nm_ = trim(name)
        if nm_ == '':
            return 0
        return look(self.sk_nk, nm_)

    def e_stores(self):
        d = self.d
        st = []
        names = [s.get('name') for s in d['stores']]
        for i, s in enumerate(d['stores'], 1):
            o = Obj(s)
            o.i = i
            o.co_i = first(self.cos, s.get('co'))
            o.pl_i = first(self.pfs, s.get('plat'))
            o.reg = self.pf_reg[o.pl_i - 1] if o.pl_i else 0
            if 'cur' in s:
                o.cur = s['cur']
            else:
                o.cur = (self.curs[self.pf_cur[o.pl_i - 1] - 1] if (o.pl_i and self.pf_cur[o.pl_i - 1]) else '')
            o.cur_i = (1 if o.reg == 1 else 0) if tx(o.cur) == '' else first(self.curs, o.cur)
            o.acc_i = first(self.accs, s.get('wallet'))
            o.aco_i = self.acc_co[o.acc_i - 1] if o.acc_i else 0
            o.acur_i = self.acc_cur[o.acc_i - 1] if o.acc_i else 0
            o.wh_i = first(self.whs, s.get('wh'))
            rr = rate_of(s.get('rate'))
            o.rate_u = (self.pf_rate[o.pl_i - 1] if o.pl_i else 0) if tx(s.get('rate')) == '' else (0 if rr == '' else rr)
            o.cyc_u = max(0, s['cyc']) if isnum(s.get('cyc')) else (self.pf_cyc[o.pl_i - 1] if o.pl_i else 15)
            o.w_u = max(0, s['weight']) if isnum(s.get('weight')) else 0
            o.orate = 1 if o.cur_i <= 1 else self.rate_at(1, o.cur_i)
            o.nocur = 1 if (tx(s.get('name')) and o.pl_i > 0 and o.cur_i == 0) else 0
            wtype = self.acc_type[o.acc_i - 1] if o.acc_i else 0
            whco = self.wh_co[o.wh_i - 1] if o.wh_i else 0
            n = s.get('name')
            o.tip = chain([
                (lambda: wild(n), WILD_MSG),
                (lambda: names[:i].count(n) > 1, '店铺名称重复（只认第一个）'),
                (lambda: tx(s.get('co')) == '', '所属主体没选'), (lambda: o.co_i == 0, '所属主体不在【基础资料】② 主体'),
                (lambda: tx(s.get('plat')) == '', '平台没选'), (lambda: o.pl_i == 0, '平台不在【基础资料】④ 平台'),
                (lambda: tx(o.cur) == '' and o.cur_i == 0, '币种没选（跨境平台要选店铺的币种：USD、MYR、PHP…）'),
                (lambda: o.cur_i == 0, '币种不在【基础资料】⑤ 币种'),
                (lambda: tx(s.get('wallet')) != '' and o.acc_i == 0, '结算账户不在【基础资料】⑥ 资金账户'),
                (lambda: o.acc_i > 0 and o.aco_i == 0, '结算账户在【基础资料】⑥ 没设所属主体'),
                (lambda: o.acc_i > 0 and o.acur_i != o.cur_i, '结算账户（钱包）的币种跟店铺不一样（要一样）'),
                (lambda: tx(s.get('wh')) != '' and o.wh_i == 0, '发货仓库不在【基础资料】③ 仓库'),
                (lambda: tx(s.get('rate')) != '' and rr == '', '扣点率要填数字（5% 这样）'),
                (lambda: tx(s.get('cyc')) != '' and not isnum(s.get('cyc')), '结算周期填天数（例如 15）'),
                (lambda: tx(s.get('weight')) != '' and not isnum(s.get('weight')), '分摊权重要填数字'),
                (lambda: tx(s.get('opend')) != '' and not isdate(s.get('opend')), '开店日期不对'),
                (lambda: tx(s.get('state')) not in ('', '停用', '在用'), '状态只填 停用（空着＝在用）'),
                (lambda: tx(s.get('r0')) != '' and not isnum(s.get('r0')), '期初未结算要填数字'),
                (lambda: tx(s.get('d0')) != '' and not isnum(s.get('d0')), '期初保证金要填数字'),
                (lambda: o.cur_i > 1 and N(s.get('r0')) + N(s.get('d0')) != 0 and o.orate == 0, '外币店铺有期初，【月度汇率】开账那个月要有这个币种的汇率'),
                (lambda: o.acc_i > 0 and o.aco_i != o.co_i, '注意：结算账户是别的主体的（结算的钱自动记两个主体的内部往来）'),
                (lambda: o.acc_i > 0 and wtype not in (3, 4, 5), '注意：结算账户的类型不是平台钱包、收款工具或支付宝'),
                (lambda: o.wh_i > 0 and whco != o.co_i, '注意：发货仓库是别的主体的（成本自动记两个主体的内部往来）'),
                (lambda: tx(s.get('wh')) == '', '注意：没设发货仓库（销售出库没填仓库的按第一个仓库）'),
                (lambda: o.acc_i == 0, '（没有结算账户：平台直接打到银行，资金台帐记「店铺回款」）'),
            ]) if tx(n) else ''
            o.ok = 1 if tx(n) and not red(o.tip) else 0
            o.region = '' if o.reg == 0 else ('国内', '跨境')[o.reg - 1]
            st.append(o)
        self.st = st + [Obj(i=i, ok=0, co_i=0, pl_i=0, reg=0, cur_i=0, acc_i=0, aco_i=0, acur_i=0, wh_i=0, rate_u=0, cyc_u=15, w_u=0, tip='',
                            orate=1, nocur=0) for i in range(len(st) + 1, N_DP + 1)]
        self.st_names = [s.get('name') for s in self.st]

    def e_parties(self):
        d = self.d
        pt = []
        pnames = [p[0] for p in d['parties']]
        for i, p in enumerate(d['parties'], 1):
            o = Obj(name=p[0], type=p[1], dco=p[2], need=p[3], hint=p[4] if len(p) > 4 else None, i=i)
            o.type_i = DW_TYPES.index(tx(p[1])) + 1 if tx(p[1]) in DW_TYPES else 0
            o.dco_i = first(self.cos, p[2])
            o.need_u = 0 if tx(p[3]) == '否' else 1
            o.tip = chain([
                (lambda: wild(p[0]), WILD_MSG), (lambda: pnames[:i].count(p[0]) > 1, '名称重复（只认第一个）'),
                (lambda: tx(p[1]) == '', '类型没选'), (lambda: o.type_i == 0, '类型只选 ' + '、'.join(DW_TYPES)),
                (lambda: tx(p[2]) != '' and o.dco_i == 0, '默认主体不在【基础资料】② 主体'),
                (lambda: tx(p[3]) not in ('', '是', '否'), '要发票填 是 或 否')]) if tx(p[0]) else ''
            o.ok = 1 if tx(p[0]) and not red(o.tip) else 0
            pt.append(o)
        self.pt = pt + [Obj(i=i, ok=0, type_i=0, dco_i=0, need_u=1, tip='', name=None) for i in range(len(pt) + 1, N_DW + 1)]
        self.pt_names = [p.name for p in self.pt]

    def e_keywords(self):
        rows = [(pf, kw, pj, nt) for pf, kw, pj, nt in KEYWORDS] + list(self.d['kw'])
        self.fl = []
        for pf, kw, pj, nt in rows:
            o = Obj(plat=pf, kw=kw, pj=pj, note=nt)
            o.pf_i = first(self.pfs, pf)
            o.pj_i = PJ_NAMES.index(tx(pj)) + 1 if tx(pj) in PJ_NAMES else 0
            empty = tx(pf) == '' and tx(kw) == '' and tx(pj) == ''
            o.tip = '' if empty else chain([
                (lambda: tx(kw) == '', '没填关键词'), (lambda: wild(kw), '关键词里不能有 * ? ~'),
                (lambda: tx(pj) == '', '项目没选'), (lambda: o.pj_i == 0, '项目只选 ' + '、'.join(PJ_NAMES)),
                (lambda: tx(pf) != '' and o.pf_i == 0, '平台不在【基础资料】④ 平台')])
            o.ok = 1 if (tx(kw) != '' and not red(o.tip)) else 0
            o.kwu = trim(kw) if o.ok else ''
            self.fl.append(o)

    def classify(self, text, pl_i):
        out = 0
        low = text.lower()
        for o in self.fl:
            if o.kwu != '' and o.kwu.lower() in low and (o.pf_i == 0 or o.pf_i == pl_i):
                out = o.pj_i
        return out

    # ------------------------------------------------------------------ 销售汇总
    def e_xs(self):
        self.xs = []
        for r in self.d['xs']:
            o = Obj(r)
            o.du = du(r.get('date')) if isdate(r.get('date')) else 0
            o.s_i = first(self.st_names, r.get('store'))
            S = self.st[o.s_i - 1] if o.s_i else None
            o.net = '' if all(tx(r.get(k)) == '' for k in ('gmv', 'disc', 'refund')) else \
                xr(N(r.get('gmv')) - N(r.get('disc')) - N(r.get('refund')))
            if 'fee' in r:
                o.fee = r['fee']
            else:
                o.fee = '' if o.net == '' or not o.s_i else xr(o.net * S.rate_u)
            o.co_i = S.co_i if S else 0
            o.cur_i = S.cur_i if S else 0
            o.cur = self.curs[o.cur_i - 1] if (S and o.cur_i) else ''
            o.mr = mon(o.du) if (o.du and o.du >= T.OPEN and mon(o.du) <= N_MON) else 0
            o.rate = 0 if (o.mr == 0 or o.cur_i == 0) else self.rate_at(o.mr, o.cur_i)
            nums = [r.get(k) for k in ('orders', 'pcs', 'gmv', 'disc', 'refund')] + [o.fee] + [r.get(k) for k in ('ad', 'ship', 'oth')]
            has = any(N(v) != 0 for v in nums[2:])
            empty = all(tx(r.get(k)) == '' for k in ('date', 'store', 'orders', 'pcs', 'gmv', 'disc', 'refund', 'ad', 'ship', 'oth'))
            o.tip = '' if empty else chain(datechk(r.get('date'), o.du, '没填日期', '（开账以前的，不算：开账那天平台还没结的填在【店铺】期初未结算）') + [
                (lambda: tx(r.get('store')) == '', '没填店铺'), (lambda: o.s_i == 0, '店铺不在【店铺】表'),
                (lambda: S.ok == 0, '【店铺】表这家店那一行有问题（看那边的红字）'),
                (lambda: not numok(*nums), '金额、数量要填数字'), (lambda: not has, '没填金额'),
                (lambda: o.cur_i > 1 and o.rate == 0, NO_RATE),
                (lambda: N(r.get('disc')) + N(r.get('refund')) > N(r.get('gmv')), '注意：优惠、退款比销售额还多'),
                (lambda: N(o.net) > 0 and N(o.fee) > N(o.net), '注意：平台扣点比净销售额还多'),
                (lambda: tx(S.get('state')) == '停用', '注意：这家店已经停用'),
                (lambda: isdate(S.get('opend')) and o.du < S.get('opend'), '注意：日期早于这家店的开店日期')])
            o.ok = 1 if (o.mr > 0 and not red(o.tip) and has) else 0
            o.mi = o.mr if o.ok else 0
            o.smk = o.s_i * 1000 + o.mi if o.ok else 0
            for k in ('net', 'fee', 'ad', 'ship', 'oth'):
                o['c_' + k] = xr(N(o.get(k) if k in ('net', 'fee') else r.get(k)) * o.rate) if o.ok else 0
            o.due = N(o.net) - N(o.fee) if o.ok else 0
            o.c_due = o.c_net - o.c_fee
            o.c_pl = o.c_net - o.c_fee - o.c_ad - o.c_ship - o.c_oth
            o.c_sf = o.c_ad + o.c_ship + o.c_oth
            self.xs.append(o)

    # ------------------------------------------------------------------ paste sheets
    def paste(self, rows, last_col, anchors, fields, n_hdr):
        """common reading of a paste sheet: is_hdr, hk, tot, header positions; returns rows with .cells, .hk, .d0, .v(field)"""
        out = []
        hk = 0
        heads = {}
        a, b = anchors
        lw = lambda s: txt(s).lower()
        for i, r in enumerate(rows):
            o = Obj(r)
            o.n = i + 1
            cells = r['cells'][:last_col]
            o.cells = cells
            counta = sum(1 for v in cells if v is not None)
            o.counta = counta
            hit = lambda words: any(any(v is not None and lw(v) == w.lower() for v in cells) for w in words)
            o.is_hdr = 1 if (counta and hit(a) and hit(b)) else 0
            hk += o.is_hdr
            o.hk = hk
            if o.is_hdr and hk <= n_hdr:
                pos = {}
                for f, names in fields.items():
                    p = last_col + 1
                    for nm_ in names:
                        found = [j for j, v in enumerate(cells, 1) if v is not None and lw(v) == nm_.lower()]
                        if found:
                            p = found[0]
                            break
                    pos[f] = p
                heads[hk] = pos
            o.tot = 0 if (o.is_hdr or o.hk == 0 or counta == 0) else (1 if hit(TOT_WORDS) else 0)
            o.d0 = (o.is_hdr == 0 and 0 < o.hk <= n_hdr and o.tot == 0 and counta > 0)
            pos = heads.get(min(max(1, o.hk), n_hdr), {f: last_col + 1 for f in fields})
            o.pos = pos
            o.has = lambda f, pos=pos: pos[f] != last_col + 1
            o.v = lambda f, pos=pos, cells=cells: cells[pos[f] - 1] if pos[f] <= last_col else None
            out.append(o)
        return out

    def carry(self, rows, key, inkey, date=False):
        prev = ''
        for i, o in enumerate(rows):
            v = o.get(inkey)
            if date:
                here = int(serial(v)) if (isnum(v) or isdate(v)) else ''
                cond = isnum(v) or isdate(v)
            else:
                here = trim(v)
                cond = here != ''
            if i == 0:
                o[key] = here
            else:
                o[key] = here if cond else ('' if o.is_hdr else prev)
            prev = o[key]

    def e_ck(self):
        rows = self.paste(self.d['ck'], col_no(CK_LAST), CK_ANCHORS, CK_HDR, N_HDR_CK)
        self.carry(rows, 'st_c', 'st_in')
        self.carry(rows, 'd_c', 'd_in', date=True)
        self.carry(rows, 'w_c', 'w_in')
        keys = []
        for o in rows:
            d0 = o.d0
            o.code = trim(o.v('sku')) if d0 else ''
            o.pname = trim(o.v('name')) if d0 else ''
            o.q = num(o.v('qty')) if d0 else 0
            o.r = abs(num(o.v('ret'))) if d0 else 0
            o.nok = 1 if (not d0 or (isnumtxt(o.v('qty')) and isnumtxt(o.v('ret')))) else 0
            o.stn = (trim(o.v('store')) if trim(o.v('store')) != '' else o.st_c) if d0 else ''
            dv_ = o.v('date')
            o.d_raw = (dv_ if (isnum(dv_) or isdate(dv_)) else trim(dv_)) if d0 else ''
            if not d0:
                o.date = ''
            elif o.d_raw != '':
                o.date = datev(o.d_raw)
            else:
                o.date = from_serial(o.d_c) if isnum(o.d_c) else ''
            o.st = first(self.st_names, o.stn) if o.stn != '' else 0
            has_sku = o.code != '' or o.pname != ''
            o.has_sku = has_sku
            o.sku = self.sku_of(o.code, o.pname) if (d0 and has_sku) else 0
            o.wtx = (trim(o.v('wh')) if trim(o.v('wh')) != '' else o.w_c) if d0 else ''
            if not (d0 and has_sku):
                o.wh = 0
            elif o.wtx != '':
                o.wh = first(self.whs, o.wtx)
            else:
                sw = self.st[o.st - 1].wh_i if o.st else 0
                o.wh = sw if (o.st > 0 and sw > 0) else (1 if self.whs[0] else 0)
            o.co_i = self.st[o.st - 1].co_i if o.st > 0 else 0
            o.wco_i = self.wh_co[o.wh - 1] if o.wh > 0 else 0
            o.key = (o.st * 1000000000 + serial(o.date) * 1000 + o.sku) if (d0 and o.st > 0 and o.sku > 0 and isdate(o.date)) else 0
            keys.append((o.key, o.hk))
        firsthk = {}
        for k, h in keys:
            if k and k not in firsthk:
                firsthk[k] = h
        for o in rows:
            o.first = (o.key == 0) or firsthk[o.key] == o.hk
            d0 = o.d0
            md = mon(o.date) if isdate(o.date) else None
            ok_all = (o.has_sku and o.nok == 1 and (o.q != 0 or o.r != 0) and o.date >= T.OPEN and md <= N_MON and self.sv(o.st)
                      and self.kv(o.sku) and o.wh > 0 and o.wco_i > 0 and o.first) if (d0 and isdate(o.date)) else False
            o.use = 1 if ok_all else 0
            o.mi = md if o.use else 0
            o.pk = o.sku * 1000 + o.mi if o.use else 0
            o.wk = o.sku * 100 + o.wh if o.use else 0
            o.smk = o.st * 1000 + o.mi if o.use else 0
            o.qn = (o.q - o.r) if (d0 and o.has_sku) else ''
            o.code_x = txt(self.sk[o.sku - 1].code) if o.sku > 0 else (o.code if d0 else '')
            o.name_x = txt(self.sk[o.sku - 1].name) if o.sku > 0 else (o.pname if d0 else '')
            o.st_x = txt(self.st[o.st - 1].name) if o.st > 0 else (o.stn if d0 else '')
            o.wh_x = self.whs[o.wh - 1] if o.wh > 0 else (o.wtx if (d0 and o.has_sku) else '')
            S = self.st[o.st - 1] if o.st > 0 else Obj()
            empty = o.counta == 0 and trim(o.get('st_in')) == '' and tx(o.get('d_in')) == '' and trim(o.get('w_in')) == ''
            o.tip = '' if empty else chain([
                (lambda: o.is_hdr == 1, '（表头）'), (lambda: o.hk == 0, '（表头以前的行：标题等，不算）'),
                (lambda: o.hk > N_HDR_CK, f'贴了超过 {N_HDR_CK} 次（{N_HDR_CK} 个表头），这行不算：请换一本新的录入本'),
                (lambda: o.tot == 1, '（合计、小计行，不算）'),
                (lambda: not o.has_sku, '（没有 SKU 的行：标题、空行等，不算）'),
                (lambda: o.nok == 0, '数量认不出来（要是数字；这行不算）'),
                (lambda: o.q == 0 and o.r == 0, '（没有数量的行，不算）'),
                (lambda: o.d_raw == '' and not isnum(o.d_c) and not o.has('date'), '导出没有日期栏：在右边「日期」填这一批的日期（这行不算）'),
                (lambda: o.d_raw != '' and not isdate(o.date), '日期认不出来（要像 2026-01-05 这样；这行不算）'),
                (lambda: not isdate(o.date), '没有日期（这行不算）'),
                (lambda: o.date < T.OPEN, '（开账以前的，不算：开账那天的库存在【库存调整】填期初）'),
                (lambda: mon(o.date) > N_MON, MON_MSG),
                (lambda: o.stn == '' and not o.has('store'), '导出没有店铺栏：在右边「店铺」填这一批是哪家店（这行不算）'),
                (lambda: o.stn == '', '没有店铺（这行不算）'),
                (lambda: o.st == 0, '店铺认不出来：不在【店铺】表（这行不算）'),
                (lambda: not self.sv(o.st), '【店铺】表这家店那一行有问题（这行不算）'),
                (lambda: o.sku == 0, 'SKU 认不出来：编码、别名、商品名称都不在【商品】表（这行不算）'),
                (lambda: not self.kv(o.sku), '【商品】表这个 SKU 那一行有问题（这行不算）'),
                (lambda: o.wtx != '' and o.wh == 0, '仓库认不出来：不在【基础资料】③ 仓库（这行不算）'),
                (lambda: o.wh == 0, '【基础资料】还没有仓库'),
                (lambda: o.wco_i == 0, '这个仓库没设所属主体（【基础资料】③）'),
                (lambda: not o.first, '（同一家店、同一天、同一个 SKU 上面另一批已经贴过，这行不算）'),
                (lambda: o.q - o.r < 0, '注意：退货比出库多（净出库是负数）'),
                (lambda: tx(S.get('state')) == '停用', '注意：这家店已经停用')])
        self.ck = rows

    def e_zd_raw(self):
        """平台账单 months (raw, before the tips) for the 两边都记 notice of 账单导入"""
        self.zd_mr = []
        for r in self.d['zd']:
            d_ = du(r.get('date')) if isdate(r.get('date')) else 0
            s = first(self.st_names, r.get('store'))
            has = any(N(r.get(k)) != 0 for k in ZD_MONEY)
            mr = mon(d_) if (d_ and d_ >= T.OPEN and mon(d_) <= N_MON and s > 0 and has) else 0
            self.zd_mr.append((s, mr))

    def e_dr(self):
        rows = self.paste(self.d['dr'], col_no(DR_LAST), DR_ANCHORS, DR_HDR, N_HDR_DR)
        self.carry(rows, 'st_c', 'st_in')
        keys = []
        for o in rows:
            d0 = o.d0
            o.stn = (trim(o.v('store')) if trim(o.v('store')) != '' else o.st_c) if d0 else ''
            dv_ = o.v('date')
            o.d_raw = (dv_ if (isnum(dv_) or isdate(dv_)) else trim(dv_)) if d0 else ''
            o.dt = '' if (o.d_raw == '' or o.d_raw is None) else dtv(o.d_raw)
            o.date = from_serial(o.dt) if isnum(o.dt) else ''
            o.st = first(self.st_names, o.stn) if o.stn != '' else 0
            S = self.st[o.st - 1] if o.st > 0 else Obj(co_i=0, pl_i=0, cur_i=0, acc_i=0)
            o.typ, o.note_ = trim(o.v('type')), trim(o.v('note'))
            o.txt = trim(o.typ + ' ' + o.note_) if d0 else ''
            o.blank_amt = trim(o.v('inc')) == '' and trim(o.v('out')) == '' and trim(o.v('amt')) == ''
            o.aok = 1 if (not d0 or (isnumtxt(o.v('inc')) and isnumtxt(o.v('out')) and isnumtxt(o.v('amt')))) else 0
            if not d0 or o.blank_amt or o.aok == 0:
                o.amt = ''
            else:
                if o.has('inc') or o.has('out'):
                    raw = num(o.v('inc')) - abs(num(o.v('out')))
                elif o.has('dir'):
                    dt_ = trim(o.v('dir')).lower()
                    a = num(o.v('amt'))
                    if any(w.lower() in dt_ for w in DIR_OUT):
                        raw = -abs(a)
                    elif any(w.lower() in dt_ for w in DIR_IN):
                        raw = abs(a)
                    else:
                        raw = a
                else:
                    raw = num(o.v('amt'))
                o.amt = xr(raw)
            o.xcur = trim(o.v('cur')) if d0 else ''
            o.txid = trim(o.v('txid')) if d0 else ''
            o.bv = num(o.v('bal')) if (d0 and o.has('bal') and trim(o.v('bal')) != '' and isnumtxt(o.v('bal'))) else ''
            o.co_i, o.pl_i, o.cur_i, o.acc_i = (S.co_i, S.pl_i, S.cur_i, S.acc_i) if o.st > 0 else (0, 0, 0, 0)
            o.aco_i = self.acc_co[o.acc_i - 1] if o.acc_i > 0 else 0
            if not d0 or o.st == 0 or o.amt == '':
                o.key = ''
            elif o.txid != '':
                o.key = f'{o.st}|{o.txid}'
            elif o.has('bal'):
                o.key = f'{o.st}|{txt(o.d_raw)}|{o.typ}|{txt(o.amt)}|{txt(o.bv)}'
            else:
                o.key = ''
            o.mr = 0
            if d0 and o.st > 0 and o.amt != '' and isnum(o.dt):
                dd = from_serial(o.dt)
                o.mr = mon(dd) if (dd >= T.OPEN and mon(dd) <= N_MON) else 0
            man = trim(o.get('pj_in'))
            o.man_ok = man == '' or man in PJ_NAMES
            if not d0 or o.amt == '':
                o.pj = 0
            elif man != '':
                o.pj = PJ_NAMES.index(man) + 1 if man in PJ_NAMES else 0
            else:
                o.pj = self.classify(o.typ + ' ' + o.note_, o.pl_i)
            o.rate = 0 if (o.mr == 0 or o.cur_i == 0) else self.rate_at(o.mr, o.cur_i)
            keys.append((o.key, o.hk))
        firsthk = {}
        for k, h in keys:
            if k and k.lower() not in firsthk:
                firsthk[k.lower()] = h
        for o in rows:
            o.first = (o.key == '') or firsthk[o.key.lower()] == o.hk
            xcur_ok = o.xcur == '' or o.xcur.lower() == txt(self.curs[max(1, o.cur_i) - 1]).lower()
            o.xcur_ok = xcur_ok
            o.use = 1 if (o.d0 and o.amt != '' and o.aok == 1 and o.mr > 0 and self.sv(o.st) and xcur_ok and o.acc_i > 0 and o.aco_i > 0
                          and o.rate > 0 and o.man_ok and o.first) else 0
            u = o.use == 1
            o.mi = o.mr if u else 0
            o.smk = o.st * 1000 + o.mi if u else 0
            o.camt = xr(o.amt * o.rate) if u else 0
            o.wchg = o.amt if (u and o.pj <= 7) else 0
            o.cwchg = o.camt if (u and o.pj <= 7) else 0
            o.cwk = o.camt if (u and 1 <= o.pj <= 7) else 0
            o.sn = o.amt if (u and 1 <= o.pj <= 3) else 0
            o.csn = o.camt if (u and 1 <= o.pj <= 3) else 0
            o.dp = -o.amt if (u and o.pj == 7) else 0
            o.cpl = o.camt if (u and o.pj in (5, 6)) else 0
            o.sk = xr(o.dt * 86400, 0) * 100000 + o.n if u else 0
            o.hasbal = 1 if (u and o.bv != '') else 0
            o.pj_x = '' if (not o.d0 or o.amt == '') else ('未分类' if o.pj == 0 else PJ_NAMES[o.pj - 1])
            o.st_x = txt(self.st[o.st - 1].name) if o.st > 0 else (o.stn if o.d0 else '')
            zd_both = o.mr > 0 and any(s == o.st and mr == o.mr for s, mr in self.zd_mr)
            empty = o.counta == 0 and trim(o.get('st_in')) == '' and trim(o.get('pj_in')) == ''
            o.tip = '' if empty else chain([
                (lambda: o.is_hdr == 1 and not o.has('txid') and not o.has('bal'), '注意：这一批没有流水号和余额栏，重复贴会算两次'),
                (lambda: o.is_hdr == 1, '（表头）'), (lambda: o.hk == 0, '（表头以前的行：标题等，不算）'),
                (lambda: o.hk > N_HDR_DR, f'贴了超过 {N_HDR_DR} 次（{N_HDR_DR} 个表头），这行不算：请换一本新的录入本'),
                (lambda: o.tot == 1, '（合计、小计行，不算）'),
                (lambda: o.blank_amt, '（没有金额的行：标题、空行等，不算）'),
                (lambda: o.aok == 0, '金额认不出来（要是数字；这行不算）'),
                (lambda: o.d_raw == '' and not o.has('date'), '导出没有日期栏（这行不算）'),
                (lambda: o.d_raw == '', '没有日期（这行不算）'),
                (lambda: not isnum(o.dt), '日期认不出来（要像 2026-01-05 10:00:00 这样；这行不算）'),
                (lambda: from_serial(o.dt) < T.OPEN, '（开账以前的，不算：开账那天的钱包余额填在【基础资料】⑥ 期初余额）'),
                (lambda: mon(from_serial(o.dt)) > N_MON, MON_MSG),
                (lambda: o.stn == '' and not o.has('store'), '导出没有店铺栏：在右边「店铺」填这一批是哪家店（这行不算）'),
                (lambda: o.stn == '', '没有店铺（这行不算）'),
                (lambda: o.st == 0, '店铺认不出来：不在【店铺】表（这行不算）'),
                (lambda: not self.sv(o.st), '【店铺】表这家店那一行有问题（这行不算）'),
                (lambda: not o.xcur_ok, '币种跟店铺不一样（这行不算）'),
                (lambda: o.acc_i == 0, '这家店没设结算账户（钱包）：先到【店铺】填（这行不算）'),
                (lambda: o.aco_i == 0, '结算账户在【基础资料】⑥ 没设所属主体（这行不算）'),
                (lambda: o.rate == 0, NO_RATE),
                (lambda: not o.man_ok, '项目只选 ' + '、'.join(PJ_NAMES) + '（这行不算）'),
                (lambda: not o.first, '（重复贴的：上面另一批已经有这一笔（同一个流水号，或同一个时间、类型、金额、余额），这行不算）'),
                (lambda: o.pj == 0, '注意：没分类（【账单分类】没有对得上的关键词；这笔钱算在钱包上，另一边记「待查」）'),
                (lambda: zd_both, '注意：这个月【平台账单】也有这家店，两边都会算（会算两次）'),
                (lambda: o.pj == 8, '（提现：不算钱包变动，跟资金台帐的内部转账核对）'),
                (lambda: o.pj == 9, '（充值转入：不算钱包变动，跟资金台帐的内部转账核对）'),
                (lambda: o.pj == 10, '（不计：钱包里面倒的，不算钱进出）')])
        self.dr = rows

    # ------------------------------------------------------------------ 平台账单
    def e_zd(self):
        self.zd = []
        for idx_, r in enumerate(self.d['zd']):
            o = Obj(r)
            o.du = du(r.get('date')) if isdate(r.get('date')) else 0
            o.s_i = first(self.st_names, r.get('store'))
            S = self.st[o.s_i - 1] if o.s_i else None
            o.co_i = S.co_i if S else 0
            o.acc_i = S.acc_i if S else 0
            o.aco_i = self.acc_co[o.acc_i - 1] if o.acc_i else 0
            o.cur_i = S.cur_i if S else 0
            o.cur = self.curs[o.cur_i - 1] if (S and o.cur_i) else ''
            vals = [r.get(k) for k in ZD_MONEY]
            o.wchg = '' if all(tx(v) == '' for v in vals) else xr(N(r.get('settle')) - N(r.get('pfee')) - N(r.get('refund')) - N(r.get('adpay'))
                                                                - N(r.get('pen')) + N(r.get('pinc')) - N(r.get('dep')))
            o.wallet = '' if not o.s_i else ('（没设）' if not o.acc_i else self.accs[o.acc_i - 1])
            has = any(N(v) != 0 for v in vals)
            o.mr = self.zd_mr[idx_][1]
            o.rate = 0 if (o.mr == 0 or o.cur_i == 0) else self.rate_at(o.mr, o.cur_i)
            both = o.mr > 0 and any(x.st == o.s_i and x.mr == o.mr for x in self.dr)
            empty = all(tx(r.get(k)) == '' for k in ['date', 'store'] + ZD_MONEY)
            o.tip = '' if empty else chain(datechk(r.get('date'), o.du, '没填日期', '（开账以前的，不算：开账那天的钱包余额填在【基础资料】⑥ 期初余额）') + [
                (lambda: tx(r.get('store')) == '', '没填店铺'), (lambda: o.s_i == 0, '店铺不在【店铺】表'),
                (lambda: S.ok == 0, '【店铺】表这家店那一行有问题（看那边的红字）'),
                (lambda: o.acc_i == 0, '这家店没设结算账户：先到【店铺】填（回款直接进银行的，在资金台帐记「店铺回款」）'),
                (lambda: o.aco_i == 0, '结算账户在【基础资料】⑥ 没设所属主体'),
                (lambda: not numok(*vals), '金额要填数字'), (lambda: not has, '没填金额'),
                (lambda: o.cur_i > 1 and o.rate == 0, NO_RATE),
                (lambda: N(r.get('refund')) > N(r.get('settle')), '注意：售后退款比结算货款还多'),
                (lambda: N(r.get('pfee')) > N(r.get('settle')), '注意：平台扣费比结算货款还多'),
                (lambda: both, '注意：这个月【账单导入】也有这家店的流水，两边都会算（会算两次）')])
            o.ok = 1 if (o.mr > 0 and not red(o.tip)) else 0
            o.mi = o.mr if o.ok else 0
            o.smk = o.s_i * 1000 + o.mi if o.ok else 0
            o.snet = xr(N(r.get('settle')) - N(r.get('pfee')) - N(r.get('refund'))) if o.ok else 0
            o.wv = N(o.wchg) if o.ok else 0
            for k in ZD_MONEY:
                o['c_' + k] = xr(N(r.get(k)) * o.rate) if o.ok else 0
            o.c_snet = o.c_settle - o.c_pfee - o.c_refund
            o.c_wchg = o.c_settle - o.c_pfee - o.c_refund - o.c_adpay - o.c_pen + o.c_pinc - o.c_dep
            o.c_pl = o.c_pinc - o.c_pen
            self.zd.append(o)

    # ------------------------------------------------------------------ 采购入库
    def e_cg(self):
        self.cg = []
        for i, r in enumerate(self.d['cg'], 1):
            o = Obj(r)
            o.du = du(r.get('date')) if isdate(r.get('date')) else 0
            o.wh_i = (1 if self.whs[0] else 0) if tx(r.get('wh')) == '' else first(self.whs, r.get('wh'))
            o.co_i = self.wh_co[o.wh_i - 1] if o.wh_i else 0
            o.sup_i = first(self.pt_names, r.get('sup'))
            o.sku_i = 0 if tx(r.get('sku')) == '' else self.sku_of(r.get('sku'), r.get('sku'))
            P = self.pt[o.sup_i - 1] if o.sup_i else None
            o.need_u = 1 if tx(r.get('need')) == '是' else 0 if tx(r.get('need')) == '否' else (P.need_u if P else 1)
            q_, a_ = r.get('qty'), r.get('amt')
            o.price = xr(a_ / q_, 4) if isnum(q_) and q_ != 0 and isnum(a_) else ''
            empty = all(tx(r.get(k)) == '' for k in ('date', 'wh', 'sup', 'sku', 'qty', 'amt'))
            o.co = '' if (o.co_i == 0 or empty) else self.cos[o.co_i - 1]
            o.skuname = txt(self.sk[o.sku_i - 1].name) if o.sku_i > 0 else ''
            o.tip = '' if empty else chain(datechk(r.get('date'), o.du, '没填日期', '（开账以前的，不算：开账那天的库存在【库存调整】填期初）') + [
                (lambda: tx(r.get('wh')) != '' and o.wh_i == 0, '仓库不在【基础资料】③ 仓库'), (lambda: o.wh_i == 0, '【基础资料】还没有仓库'),
                (lambda: o.co_i == 0, '这个仓库没设所属主体（【基础资料】③）'),
                (lambda: tx(r.get('sup')) == '', '没填供应商'), (lambda: o.sup_i == 0, '供应商不在【往来单位】表'),
                (lambda: P.ok == 0, '【往来单位】表这个单位那一行有问题'),
                (lambda: tx(r.get('sku')) == '', '没填 SKU'), (lambda: o.sku_i == 0, 'SKU 不在【商品】表（编码、别名、商品名称都对不上）'),
                (lambda: not self.kv(o.sku_i), '【商品】表这个 SKU 那一行有问题'),
                (lambda: not isnum(a_), '没填金额（要填数字）'), (lambda: tx(q_) != '' and not isnum(q_), '数量要填数字'),
                (lambda: N(q_) == 0, '要填数量（按 SKU 算成本；运费等只有金额的，记资金台帐的费用）'),
                (lambda: tx(r.get('need')) not in ('', '是', '否'), '要发票填 是 或 否'),
                (lambda: P.type_i not in (1, 2), '注意：这个单位的类型不是供应商'),
                (lambda: N(q_) * N(a_) < 0, '注意：数量、金额一正一负')])
            o.ok = 1 if (o.du and o.du >= T.OPEN and mon(o.du) <= N_MON and not red(o.tip) and isnum(a_) and isnum(q_) and N(q_) != 0) else 0
            o.mi = mon(o.du) if o.ok else 0
            o.pk = o.sku_i * 1000 + o.mi if o.ok else 0
            o.wk = o.sku_i * 100 + o.wh_i if o.ok else 0
            o.lk = serial(o.du) * 100000 + i if (o.ok and N(q_) > 0 and N(a_) > 0) else 0
            self.cg.append(o)

    # ------------------------------------------------------------------ 库存调整
    def e_kc(self):
        self.kc = []
        for r in self.d['kc']:
            o = Obj(r)
            o.du = du(r.get('date')) if isdate(r.get('date')) else 0
            o.wh_i = (1 if self.whs[0] else 0) if tx(r.get('wh')) == '' else first(self.whs, r.get('wh'))
            o.co_i = self.wh_co[o.wh_i - 1] if o.wh_i else 0
            o.sku_i = 0 if tx(r.get('sku')) == '' else self.sku_of(r.get('sku'), r.get('sku'))
            t = KC_TYPES.index(tx(r.get('type'))) + 1 if tx(r.get('type')) in KC_TYPES else 0
            o.typ_i = t
            o.tw_i = first(self.whs, r.get('towh'))
            o.tco_i = self.wh_co[o.tw_i - 1] if o.tw_i else 0
            q_, a_ = r.get('qty'), r.get('amt')
            empty = all(tx(r.get(k)) == '' for k in ('date', 'wh', 'sku', 'type', 'qty', 'amt', 'towh'))
            o.co = '' if (o.co_i == 0 or empty) else self.cos[o.co_i - 1]
            o.skuname = txt(self.sk[o.sku_i - 1].name) if o.sku_i > 0 else ''
            o.tip = '' if empty else chain([
                (lambda: tx(r.get('type')) == '', '类型没选（期初、盘盈、盘亏、报损、调拨、其他）'), (lambda: t == 0, '类型只选 ' + '、'.join(KC_TYPES)),
                (lambda: t > 1 and tx(r.get('date')) != '' and o.du == 0, DATE_BAD), (lambda: t > 1 and o.du == 0, '没填日期'),
                (lambda: t > 1 and o.du < T.OPEN, '（开账以前的，不算：开账那天的库存记「期初」）'),
                (lambda: t > 1 and mon(o.du) > N_MON, MON_MSG),
                (lambda: tx(r.get('wh')) != '' and o.wh_i == 0, '仓库不在【基础资料】③ 仓库'), (lambda: o.wh_i == 0, '【基础资料】还没有仓库'),
                (lambda: o.co_i == 0, '这个仓库没设所属主体（【基础资料】③）'),
                (lambda: tx(r.get('sku')) == '', '没填 SKU'), (lambda: o.sku_i == 0, 'SKU 不在【商品】表（编码、别名、商品名称都对不上）'),
                (lambda: not self.kv(o.sku_i), '【商品】表这个 SKU 那一行有问题'),
                (lambda: not isnum(q_), '数量要填数字'), (lambda: tx(a_) != '' and not isnum(a_), '金额要填数字'),
                (lambda: t == 1 and not isnum(a_), '期初要填金额'),
                (lambda: t == 5 and tx(r.get('towh')) == '', '调拨要填调入仓库'),
                (lambda: t == 5 and o.tw_i == 0, '调入仓库不在【基础资料】③ 仓库'),
                (lambda: t == 5 and o.tw_i == o.wh_i, '调入仓库跟仓库一样'),
                (lambda: t == 5 and o.tco_i == 0, '调入仓库没设所属主体（【基础资料】③）'),
                (lambda: t != 5 and tx(r.get('towh')) != '', '注意：只有调拨才填调入仓库（这个不算）'),
                (lambda: t == 1 and tx(r.get('date')) != '', '（期初：日期不用填，算在开账那天）'),
                (lambda: t == 5 and tx(a_) != '', '（调拨按当月加权单价算成本，填的金额不算）')])
            content = tx(q_) != '' or tx(a_) != ''
            o.ok = 1 if (not red(o.tip) and content and t > 0 and (t == 1 or (o.du and o.du >= T.OPEN and mon(o.du) <= N_MON))) else 0
            o.mi = mon(o.du) if (o.ok and t > 1) else 0
            sg = lambda v, tr_: (abs(v), abs(v), -abs(v), -abs(v), tr_, v)[t - 1]
            o.sq = sg(q_, 0) if o.ok else 0
            o.sqw = sg(q_, -abs(N(q_))) if o.ok else 0
            o.tq = abs(q_) if (o.ok and t == 5) else 0
            o.sa = sg(a_, 0) if (o.ok and isnum(a_) and t != 5) else 0
            o.hasamt = 1 if (o.ok and isnum(a_) and t != 5) else 0
            o.pk = o.sku_i * 1000 + o.mi if o.ok else 0
            o.wk = o.sku_i * 100 + o.wh_i if o.ok else 0
            o.twk = o.sku_i * 100 + o.tw_i if (o.ok and t == 5) else 0
            self.kc.append(o)

    # ------------------------------------------------------------------ 资金台帐
    def e_zj(self):
        self.zj = []
        for r in self.d['zj']:
            o = Obj(r)
            o.du = du(r.get('date')) if isdate(r.get('date')) else 0
            o.acc_i = (1 if self.accs[0] else 0) if tx(r.get('acct')) == '' else first(self.accs, r.get('acct'))
            o.aco_i = self.acc_co[o.acc_i - 1] if o.acc_i else 0
            o.cur_i = self.acc_cur[o.acc_i - 1] if o.acc_i else 0
            o.s_i = first(self.st_names, r.get('store'))
            o.scur_i = self.st[o.s_i - 1].cur_i if o.s_i else 0
            o.p_i = first(self.pt_names, r.get('party'))
            inc, out = r.get('inc'), r.get('out')
            content = tx(r.get('date')) != '' or N(inc) != 0 or N(out) != 0
            o.content = content
            o.cur = '' if (not content or o.cur_i == 0) else self.curs[o.cur_i - 1]
            inmon = o.du and o.du >= T.OPEN and mon(o.du) <= N_MON
            mm = mon(o.du) if o.du else (1899 - T.OPEN.year) * 12 + 12 - T.OPEN.month + 1
            if 'rate' in r:
                o.rate = r['rate']
            elif not content:
                o.rate = ''
            elif o.cur_i <= 1:
                o.rate = 1
            else:
                o.rate = N(self.bk[o.cur_i][mm]) if inmon else ''
            o.rt = 1 if o.cur_i <= 1 else (o.rate if isnum(o.rate) else 0)
            if 'cat' in r:
                o.cat = r['cat']
            elif not content:
                o.cat = ''
            elif tx(r.get('peer')) != '':
                o.cat = self.first_cat(10)
            elif tx(r.get('store')) != '' and N(inc) > 0:
                o.cat = self.first_cat(1)
            elif o.p_i:
                pty = self.pt[o.p_i - 1].type_i
                o.cat = ['', self.first_cat(2), self.first_cat(5), self.last_cat(9) if N(out) > 0 else self.first_cat(9), self.first_cat(7),
                         self.last_cat(8) if N(out) > 0 else self.first_cat(8), self.first_cat(7)][pty]
            else:
                o.cat = ''
            if 'gco' in r:
                o.gco = r['gco']
            elif not content:
                o.gco = ''
            elif self.sv(o.s_i):
                o.gco = self.cos[self.st[o.s_i - 1].co_i - 1]
            elif o.p_i and self.pt[o.p_i - 1].dco_i:
                o.gco = self.cos[self.pt[o.p_i - 1].dco_i - 1]
            elif o.aco_i:
                o.gco = self.cos[o.aco_i - 1]
            else:
                o.gco = ''
            o.cat_i = first(self.cats, o.cat)
            ct = self.cat_type[o.cat_i - 1] if o.cat_i else 0
            o.ct = ct
            pi = first(self.accs, r.get('peer'))
            o.peer_i = 0 if pi == o.acc_i else pi
            o.pco_i = self.acc_co[o.peer_i - 1] if o.peer_i else 0
            o.pcur_i = self.acc_cur[o.peer_i - 1] if o.peer_i else 0
            o.ok = 1 if (inmon and o.acc_i and o.aco_i and numok(inc, out) and (N(inc) != 0 or N(out) != 0) and (N(inc) == 0 or N(out) == 0)
                         and o.rt > 0) else 0
            o.mi = mon(o.du) if o.ok else 0
            o.net = xr(N(inc) - N(out)) if o.ok else 0
            o.cnet = xr(o.net * o.rt) if o.ok else 0
            o.item = self.cat_item[o.cat_i - 1] if (ct == 3 and o.cat_i) else 0
            gt = first(self.cos, o.gco)
            st_s, st_p, st_g = tx(r.get('store')), tx(r.get('party')), tx(o.gco)
            pamt = r.get('pamt')
            srt = self.rate_at(mm, o.scur_i) if inmon else 0
            prt = self.rate_at(mm, o.pcur_i) if inmon else 0
            pamt_ok = tx(pamt) == '' or isnum(pamt)
            x_t = ct == 10 and o.peer_i > 0 and o.pcur_i != o.cur_i
            x_s = ct in (1, 6) and o.s_i > 0 and o.scur_i != o.cur_i
            no_p = not isnum(pamt) or N(pamt) == 0
            same_bad = ct == 10 and o.peer_i > 0 and o.pcur_i == o.cur_i and tx(pamt) != '' and abs(abs(N(pamt)) - abs(o.net)) > 0.005
            bad_cur = ((not pamt_ok) or (x_t and no_p) or (x_t and o.pcur_i > 1 and prt == 0) or same_bad or (x_s and no_p)
                       or (ct == 1 and x_s and o.scur_i > 1 and srt == 0))
            bad = ((st_s != '' and not self.sv(o.s_i)) or (st_p != '' and not self.pv(o.p_i)) or (ct in (1, 6) and not self.sv(o.s_i))
                   or (ct in (2, 7) and not self.pv(o.p_i)) or (ct == 3 and o.item == 0) or (ct == 10 and (o.peer_i == 0 or o.pco_i == 0))
                   or (ct != 10 and tx(r.get('peer')) != '') or (ct != 10 and st_g != '' and gt == 0) or bad_cur)
            o.eff = 0 if (not o.ok or ct == 0 or bad) else ct
            o.gco_i = o.aco_i if o.eff in (0, 10) else (self.st[o.s_i - 1].co_i if self.sv(o.s_i) else (gt if gt else o.aco_i))
            e, net = o.eff, o.net
            sgn = (net > 0) - (net < 0)
            o.pnet = (-net if o.pcur_i == o.cur_i else -sgn * abs(N(pamt))) if e == 10 else 0
            o.cpeer = (-o.cnet if o.pcur_i == o.cur_i else xr(o.pnet * prt)) if e == 10 else 0
            o.samt = (net if o.scur_i == o.cur_i else sgn * abs(N(pamt))) if e in (1, 6) else 0
            o.cstore = (o.cnet if o.scur_i == o.cur_i else xr(o.samt * srt)) if e == 1 else 0
            o.fx = (0 if o.pcur_i == o.cur_i else o.cnet + o.cpeer) if e == 10 else ((o.cnet - o.cstore) if e == 1 else 0)
            o.fxco = (o.aco_i if net < 0 else o.pco_i) if e == 10 else (o.gco_i if e == 1 else 0)
            o.tq = (o.cpeer if net < 0 else -o.cnet) if e == 10 else 0
            o.fa = (o.acc_i if net < 0 else o.peer_i) if e == 10 else 0
            o.ta = (o.peer_i if net < 0 else o.acc_i) if e == 10 else 0
            o.fo = (-net if net < 0 else -o.pnet) if e == 10 else 0
            o.ti = (o.pnet if net < 0 else net) if e == 10 else 0
            o.smk = o.s_i * 1000 + o.mi if (o.ok and o.s_i > 0) else 0
            stco = self.st[o.s_i - 1].co_i if o.s_i else 0
            pty = self.pt[o.p_i - 1].type_i if o.p_i else 0
            empty = (tx(r.get('date')) == '' and tx(r.get('acct')) == '' and tx(r.get('memo')) == '' and N(inc) == 0 and N(out) == 0 and
                     st_s == '' and st_p == '' and tx(r.get('peer')) == '')
            o.tip = '' if empty else chain(datechk(r.get('date'), o.du, '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】⑥ 期初余额）') + [
                (lambda: tx(r.get('acct')) != '' and o.acc_i == 0, '账户不在【基础资料】⑥ 资金账户'), (lambda: o.acc_i == 0, '【基础资料】还没有账户'),
                (lambda: o.aco_i == 0, '这个账户没设所属主体（【基础资料】⑥）'),
                (lambda: not numok(inc, out), '收入、支出要填数字'), (lambda: N(inc) != 0 and N(out) != 0, '一行只填收入或支出一边'),
                (lambda: N(inc) == 0 and N(out) == 0, '没填金额'),
                (lambda: tx(o.rate) != '' and not isnum(o.rate), '汇率要填数字'),
                (lambda: o.rt == 0, '没有汇率：【月度汇率】这个月这个币种还没填过，也可以在「汇率」栏直接填（这行不算）'),
                (lambda: tx(r.get('peer')) != '' and o.peer_i == 0, '对方账户不对（不在账户表，或者跟本账户一样）'),
                (lambda: tx(o.cat) == '', '收支类别没选（工资、房租、税费…从下拉选）'), (lambda: o.cat_i == 0, '收支类别不在【基础资料】⑦'),
                (lambda: st_s != '' and o.s_i == 0, '店铺不在【店铺】表'), (lambda: st_s != '' and not self.sv(o.s_i), '【店铺】表这家店那一行有问题'),
                (lambda: st_p != '' and o.p_i == 0, '往来单位不在【往来单位】表'),
                (lambda: st_p != '' and not self.pv(o.p_i), '【往来单位】表这个单位那一行有问题'),
                (lambda: ct == 10 and o.peer_i == 0, '内部转账要选对方账户'),
                (lambda: ct != 10 and o.peer_i > 0, '填了对方账户的，收支类别要选内部转账'),
                (lambda: ct == 10 and o.pco_i == 0, '对方账户没设所属主体（【基础资料】⑥）'),
                (lambda: ct in (1, 6) and st_s == '', '店铺回款、保证金要选店铺'),
                (lambda: ct in (2, 7) and st_p == '', '付货款、往来要选往来单位'),
                (lambda: ct == 3 and o.item == 0, '这个类别是「费用」却没设利润表项目（【基础资料】⑦）'),
                (lambda: ct != 10 and st_g != '' and gt == 0, '归属主体不在【基础资料】② 主体'),
                (lambda: not pamt_ok, '对方金额要填数字'),
                (lambda: x_t and no_p, '对方账户的币种不一样，要填对方金额（对方账户收到的原币；这一行算待查）'),
                (lambda: x_t and o.pcur_i > 1 and prt == 0, '对方账户的币种这个月没有汇率（【月度汇率】；这一行算待查）'),
                (lambda: same_bad, '币种一样，对方金额应该等于金额（不用填；这一行算待查）'),
                (lambda: x_s and no_p, '店铺的币种跟账户不一样，要填对方金额（店铺那边的原币；这一行算待查）'),
                (lambda: ct == 1 and x_s and o.scur_i > 1 and srt == 0, '店铺的币种这个月没有汇率（【月度汇率】；这一行算待查）'),
                (lambda: ct == 10 and (st_s != '' or st_p != ''), '注意：内部转账不用填店铺、往来单位（不算）'),
                (lambda: self.sv(o.s_i) and gt > 0 and gt != stco, '注意：店铺是别的主体的，归属主体按店铺的主体算'),
                (lambda: ct == 2 and pty not in (1, 2), '注意：付货款的单位不是供应商类型'),
                (lambda: ct == 1 and N(out) > 0, '注意：店铺回款记在支出栏（退回平台的？）'),
                (lambda: tx(pamt) != '' and not x_t and not x_s and not (ct == 10 and o.peer_i > 0),
                 '注意：对方金额只有币种不一样的内部转账、店铺回款、保证金才用（这个不算）'),
                (lambda: o.eff == 10 and o.pco_i != o.aco_i, '（转到别的主体的账户：自动记两个主体的内部往来）'),
                (lambda: o.eff > 0 and o.gco_i != o.aco_i, '（用别的主体的账户收付：自动记两个主体的内部往来）')])
            self.zj.append(o)
        # running balances (原币)
        for j, o in enumerate(self.zj):
            if not o.ok:
                o.bal = ''
                continue
            a = o.acc_i
            b = (N(self.acc_open[a - 1]) + sum(x.net for x in self.zj[:j + 1] if x.acc_i == a)
                 + sum(x.pnet for x in self.zj[:j + 1] if x.peer_i == a)
                 + sum(z.wv for z in self.zd if z.acc_i == a and z.ok and z.du <= o.du)
                 + sum(x.wchg for x in self.dr if x.acc_i == a and x.use and x.date <= o.du))
            o.bal = xr(b)

    # ------------------------------------------------------------------ 期初余额、发票登记、对账登记
    def e_qc(self):
        self.qc = []
        for r in [dict(item=a, co=b, party=c, amt=e) for a, b, c, e in self.d['qc']] + self.d['qc_bad']:
            o = Obj(r)
            o.it = QC_ITEMS.index(tx(r.get('item'))) + 1 if tx(r.get('item')) in QC_ITEMS else 0
            o.co_i = first(self.cos, r.get('co'))
            o.p_i = first(self.pt_names, r.get('party'))
            it = o.it
            o.tip = chain([
                (lambda: tx(r.get('item')) == '', '项目没选'), (lambda: it == 0, '项目只选 ' + '、'.join(QC_ITEMS)),
                (lambda: tx(r.get('co')) == '', '主体没选'), (lambda: o.co_i == 0, '主体不在【基础资料】② 主体'),
                (lambda: it in (1, 2) and tx(r.get('party')) == '', '应付账款、其他往来要选往来单位'),
                (lambda: tx(r.get('party')) != '' and o.p_i == 0, '往来单位不在【往来单位】表'),
                (lambda: tx(r.get('party')) != '' and not self.pv(o.p_i), '【往来单位】表这个单位那一行有问题'),
                (lambda: not isnum(r.get('amt')), '金额要填数字'),
                (lambda: it > 2 and tx(r.get('party')) != '', '（往来单位只是备注：这一项按主体算）')])
            o.ok = 1 if (not red(o.tip) and tx(r.get('item')) != '') else 0
            o.amt = r.get('amt')
            self.qc.append(o)

    def e_fp(self):
        self.fp = []
        for r in self.d['fp']:
            o = Obj(r)
            o.du = du(r.get('date')) if isdate(r.get('date')) else 0
            o.d_i = 1 if tx(r.get('dir')) == '销项' else 2 if tx(r.get('dir')) == '进项' else 0
            o.s_i = first(self.st_names, r.get('store'))
            o.p_i = first(self.pt_names, r.get('party'))
            if 'total' in r:
                o.total = r['total']
            else:
                o.total = '' if tx(r.get('amt')) == '' and tx(r.get('tax')) == '' else xr(N(r.get('amt')) + N(r.get('tax')))
            if tx(r.get('co')) != '':
                o.co_i = first(self.cos, r.get('co'))
            elif self.sv(o.s_i):
                o.co_i = self.st[o.s_i - 1].co_i
            elif self.pv(o.p_i) and self.pt[o.p_i - 1].dco_i:
                o.co_i = self.pt[o.p_i - 1].dco_i
            else:
                o.co_i = 0
            empty = all(tx(r.get(k)) == '' for k in ('date', 'dir', 'co', 'store', 'party', 'amt', 'tax'))
            o.tip = '' if empty else chain(datechk(r.get('date'), o.du, '没填日期', '（开账以前的，不算）') + [
                (lambda: tx(r.get('dir')) == '', '方向没选（销项、进项）'), (lambda: o.d_i == 0, '方向只选 销项 或 进项'),
                (lambda: tx(r.get('store')) != '' and o.s_i == 0, '店铺不在【店铺】表'),
                (lambda: tx(r.get('party')) != '' and o.p_i == 0, '往来单位不在【往来单位】表'),
                (lambda: tx(r.get('co')) != '' and o.co_i == 0, '主体不在【基础资料】② 主体'),
                (lambda: o.co_i == 0, '主体没选（店铺、往来单位也看不出是哪个主体）'),
                (lambda: not numok(r.get('cnt'), r.get('amt'), r.get('tax'), o.total), '张数、金额要填数字'),
                (lambda: N(r.get('amt')) == 0 and N(r.get('tax')) == 0 and N(o.total) == 0, '没填金额'),
                (lambda: o.d_i == 2 and tx(r.get('party')) == '', '注意：进项没填供应商（往来单位的未收票算不到）'),
                (lambda: abs(N(r.get('amt')) + N(r.get('tax')) - N(o.total)) > 0.05, '注意：金额＋税额≠价税合计')])
            o.ok = 1 if (not red(o.tip) and o.du and o.du >= T.OPEN and mon(o.du) <= N_MON and
                         (N(r.get('amt')) != 0 or N(r.get('tax')) != 0 or N(o.total) != 0)) else 0
            o.mi = mon(o.du) if o.ok else 0
            o.tot = N(o.total) if o.ok else 0
            self.fp.append(o)

    def acc_bal(self, a, d=None):
        ok = lambda x: d is None or x <= d
        return (N(self.acc_open[a - 1]) + sum(z.net for z in self.zj if z.acc_i == a and ok(z.du))
                + sum(z.pnet for z in self.zj if z.peer_i == a and ok(z.du))
                + sum(z.wv for z in self.zd if z.acc_i == a and ok(z.du))
                + sum(x.wchg for x in self.dr if x.acc_i == a and x.use and ok(x.date)))

    def store_unset(self, s, d=None):
        ok = lambda x: d is None or x <= d
        S = self.st[s - 1]
        return (N(S.get('r0')) + sum(x.due for x in self.xs if x.s_i == s and ok(x.du))
                - sum(z.snet for z in self.zd if z.s_i == s and ok(z.du))
                - sum(x.sn for x in self.dr if x.st == s and x.use and ok(x.date))
                - sum(z.samt for z in self.zj if z.s_i == s and z.eff == 1 and ok(z.du)))

    def party_ap(self, p, co=0, d=None):
        ok = lambda x: d is None or x <= d
        cm = lambda c: not co or c == co
        return (sum(N(q.amt) for q in self.qc if q.ok and q.it == 1 and q.p_i == p and cm(q.co_i))
                + sum(N(g.get('amt')) for g in self.cg if g.sup_i == p and g.mi > 0 and cm(g.co_i) and ok(g.du))
                + sum(z.cnet for z in self.zj if z.p_i == p and z.eff == 2 and cm(z.gco_i) and ok(z.du)))

    def e_dz(self):
        self.dz = []
        for r in self.d['dz']:
            o = Obj(r)
            o.du = du(r.get('date')) if isdate(r.get('date')) else 0
            o.acc_i = first(self.accs, r.get('acct'))
            o.s_i = first(self.st_names, r.get('store'))
            o.p_i = first(self.pt_names, r.get('party'))
            o.co_i = first(self.cos, r.get('co'))
            nobj = sum(1 for k in ('acct', 'store', 'party') if tx(r.get(k)) != '')
            o.kind = 0 if nobj != 1 else (1 if tx(r.get('acct')) else 2 if tx(r.get('store')) else 3)
            if o.kind == 1:
                our = self.acc_bal(o.acc_i or 1, o.du)
            elif o.kind == 2:
                our = self.store_unset(o.s_i or 1, o.du)
            elif o.kind == 3:
                our = self.party_ap(o.p_i, o.co_i, o.du)
            else:
                our = 0
            o.theirs = xr(our + r.get('off', 0)) if r.get('auto') else r.get('theirs')
            objv = (o.kind == 1 and o.acc_i > 0) or (o.kind == 2 and self.sv(o.s_i)) or (o.kind == 3 and self.pv(o.p_i))
            o.ok = 1 if (o.du and o.du >= T.OPEN - dt.timedelta(days=1) and mon(o.du) <= N_MON and o.kind and objv and isnum(o.theirs)
                         and (tx(r.get('co')) == '' or o.co_i > 0)) else 0
            o.mi = mon(o.du) if (o.ok and o.du >= T.OPEN) else 0
            o.obj = ('账户：' + tx(r.get('acct')) if o.kind == 1 else '店铺待结算：' + tx(r.get('store')) if o.kind == 2 else
                     '供应商：' + tx(r.get('party')) + (' · ' + tx(r.get('co')) if tx(r.get('co')) else '') if o.kind == 3 else '')
            o.ours = xr(our) if o.ok else ''
            o.diff = xr(o.ours - o.theirs) if o.ok else ''
            o.bad = 1 if (o.ok and abs(N(o.diff)) > 0.005) else 0
            if not o.ok:
                o.cur = ''
            elif o.kind == 1:
                o.cur = self.curs[max(1, self.acc_cur[max(1, o.acc_i) - 1]) - 1]
            elif o.kind == 2:
                o.cur = self.curs[max(1, self.st[max(1, o.s_i) - 1].cur_i) - 1]
            else:
                o.cur = 'CNY'
            empty = all(tx(r.get(k)) == '' for k in ('date', 'acct', 'store', 'party')) and tx(o.theirs) == ''
            o.tip = '' if empty else chain(datechk(r.get('date'), o.du, '没填日期', None) + [
                (lambda: o.du < T.OPEN - dt.timedelta(days=1), '（开账前一天以前的，不算）'), (lambda: mon(o.du) > N_MON, MON_MSG),
                (lambda: nobj == 0, '账户、店铺、供应商要填一个'), (lambda: nobj > 1, '账户、店铺、供应商只填一个'),
                (lambda: tx(r.get('acct')) != '' and o.acc_i == 0, '账户不在【基础资料】⑥ 资金账户'),
                (lambda: tx(r.get('store')) != '' and o.s_i == 0, '店铺不在【店铺】表'),
                (lambda: tx(r.get('store')) != '' and not self.sv(o.s_i), '【店铺】表这家店那一行有问题'),
                (lambda: tx(r.get('party')) != '' and o.p_i == 0, '供应商不在【往来单位】表'),
                (lambda: tx(r.get('party')) != '' and not self.pv(o.p_i), '【往来单位】表这个单位那一行有问题'),
                (lambda: tx(r.get('co')) != '' and o.co_i == 0, '主体不在【基础资料】② 主体'),
                (lambda: tx(o.theirs) == '', '没填对方余额'), (lambda: not isnum(o.theirs), '对方余额要填数字'),
                (lambda: tx(r.get('co')) != '' and o.kind != 3, '注意：主体只有供应商才用（不算）'),
                (lambda: abs(N(o.diff)) > 0.005, '注意：跟对方余额对不上（看差额，查漏记、重复记）')])
            self.dz.append(o)

    # ------------------------------------------------------------------ derived entry figures
    def e_derived(self):
        self.acc_bal_now = [xr(self.acc_bal(a)) if self.accs[a - 1] else '' for a in range(1, N_ACC + 1)]
        for s in self.st:
            if s.ok:
                s.unset = xr(self.store_unset(s.i))
                s.dep = xr(N(s.get('d0')) + sum(N(z.get('dep')) for z in self.zd if z.s_i == s.i and z.mi > 0)
                           + sum(x.dp for x in self.dr if x.st == s.i) - sum(z.samt for z in self.zj if z.s_i == s.i and z.eff == 6))
                s.wbal = self.acc_bal_now[s.acc_i - 1] if s.acc_i else ''
                s.curx = self.curs[s.cur_i - 1] if s.cur_i else ''
        for p in self.pt:
            if p.ok:
                p.ap = xr(self.party_ap(p.i))
                p.o = xr(sum(N(q.amt) for q in self.qc if q.ok and q.it == 2 and q.p_i == p.i) - sum(z.cnet for z in self.zj if z.p_i == p.i and z.eff == 7))
                ivc = [f for f in self.fp if f.ok and f.p_i == p.i and f.d_i == 2]
                p.ninv = '不要票' if (p.need_u == 0 and not ivc) else xr(sum(N(g.get('amt')) for g in self.cg if g.sup_i == p.i and g.mi > 0 and g.need_u == 1)
                                                                       - sum(f.tot for f in ivc))
        # 商品 auto columns
        yr = self.last_date.year
        for o in self.sk:
            j = o.i
            if not o.ok:
                o.qty = o.yout = o.lastp = ''
            else:
                o.qty = xr(sum(k.sq for k in self.kc if k.sku_i == j and k.ok) + sum(N(g.get('qty')) for g in self.cg if g.sku_i == j and g.ok)
                           - sum(c.qn for c in self.ck if c.sku == j and c.use), 4)
                o.yout = sum(c.qn for c in self.ck if c.sku == j and c.use and c.date.year == yr)
                lk = max([g.lk for g in self.cg if g.sku_i == j], default=0)
                if lk == 0:
                    o.lastp = ''
                else:
                    g = [g for g in self.cg if g.lk == lk][0]
                    o.lastp = xr(g.get('amt') / g.get('qty'), 4)
            if o.code is None and o.name is None:
                o.tip = ''
                continue
            fo = min([c.mi for c in self.ck if c.sku == j and c.use], default=0)
            fpm = min([g.mi for g in self.cg if g.sku_i == j and g.ok and N(g.get('qty')) > 0], default=0)
            has_open = any(k.sku_i == j and k.typ_i == 1 and k.ok for k in self.kc)
            nk_dup = o.nk != '' and [x.nk.lower() for x in self.sk[:j]].count(o.nk.lower()) > 1
            o.tip = chain([
                (lambda: tx(o.code) == '', '没填 SKU 编码'), (lambda: wild(o.code), '编码里不能有 * ? ~（Excel 当通配符，会对错）'),
                (lambda: o.dup, 'SKU 编码重复（只认第一个）'), (lambda: any(wild(x) for x in o.a), '别名编码里不能有 * ? ~'),
                (lambda: any(o.alias_bad), '别名编码跟别的 SKU 的编码、别名重复（会对错）'),
                (lambda: tx(o.name) == '', '没填商品名称'),
                (lambda: tx(o.cat) != '' and o.cat_i == 0, '商品类别不在【基础资料】⑧'),
                (lambda: tx(o.ref) != '' and not isnum(o.ref), '参考成本要填数字'),
                (lambda: tx(o.price) != '' and not isnum(o.price), '参考售价要填数字'),
                (lambda: tx(o.state) not in ('', '停售', '在售'), '状态只填 停售（空着＝在售）'),
                (lambda: nk_dup, '注意：商品名称跟上面的 SKU 一样（按名称对的时候只认第一个）'),
                (lambda: tx(o.ref) == '' and fo > 0 and not has_open and (fpm == 0 or fo < fpm),
                 '注意：参考成本没填（第一次进货以前就有出库，那时的成本按参考成本算，空着＝0）'),
                (lambda: N(o.qty) < -0.000001, '注意：当前库存是负数（出库比进货多：查漏记的采购、期初）')])
        # 基础资料 tips (主体、账户) and 币种在用
        dup = lambda lst, i: [txt(x).lower() for x in lst[:i]].count(txt(lst[i - 1]).lower()) > 1
        self.co_tips = []
        for i, n in enumerate(self.cos, 1):
            tt = self.co_tt[i - 1]
            self.co_tips.append('' if not tx(n) else chain([(lambda: wild(n), WILD_MSG), (lambda: dup(self.cos, i), '主体简称重复（只认第一个）'),
                                                            (lambda: tx(tt) != '' and tx(tt) not in TAX_TYPES, '纳税人类型只选 ' + '、'.join(TAX_TYPES)),
                                                            (lambda: tx(tt) == '', '注意：纳税人类型没选')]))
        self.acc_tips = []
        for i, n in enumerate(self.accs, 1):
            a = T.ACCS[i - 1] if i <= len(T.ACCS) else None
            self.acc_tips.append('' if not tx(n) else chain([
                (lambda: wild(n), WILD_MSG), (lambda: dup(self.accs, i), '账户名称重复（只认第一个）'),
                (lambda: tx(a[1]) == '', '所属主体没选（钱算哪个主体的）'), (lambda: self.acc_co[i - 1] == 0, '所属主体不在 ② 主体'),
                (lambda: tx(a[2]) != '' and self.acc_type[i - 1] == 0, '类型只选 ' + '、'.join(ACC_TYPES)),
                (lambda: self.acc_cur[i - 1] == 0, '币种不在 ⑤ 币种'),
                (lambda: self.acc_cur[i - 1] > 1 and N(a[4]) != 0 and self.acc_rate[i - 1] == 0, '外币账户有期初余额，要有期初汇率（【月度汇率】开账那个月填，或在这里填）'),
                (lambda: tx(a[2]) == '', '注意：类型没选')]))
        self.cur_used = [1] + [1 if (self.curs[k - 1] and (sum(1 for s in self.st if s.cur_i == k) + self.acc_cur.count(k)) > 0) else 0
                               for k in range(2, N_CUR + 1)]
        self.hl_tips = []
        for i in range(1, N_MON + 1):
            used = [k for k in range(2, N_CUR + 1) if self.cur_used[k - 1]]
            none_ = any(self.bk[k][i] == 0 for k in used)
            blank = any(not isnum(self.rin[k][i]) for k in used)
            self.hl_tips.append(chain([(lambda: i <= self.lastm and none_, '有在用的外币没有汇率（这个月以前都没填过；用到它的行算不了）'),
                                       (lambda: i <= self.lastm and blank, '注意：有在用的外币这个月的记账汇率空着（沿用上个月的）')]))
