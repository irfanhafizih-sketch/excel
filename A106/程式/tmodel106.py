"""Independent Python model of the A106 books for test106.py: every auto column and 问题提示 of the entry book and every figure of
the report book (for one look of the 首页). It works from tdata106's rows the way the formulas are meant to work, without reading
any formula."""
import calendar
import datetime as dt
from decimal import Decimal, ROUND_HALF_UP
from layout106 import *
from presets106 import PLATFORMS, CATS as PRE_CATS
import tdata106 as T

D = dt.date


# ============================================================================= helpers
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


def tx(v):
    if v is None:
        return ''
    if isinstance(v, float) and v == int(v):
        v = int(v)
    return str(v).strip()


def isdate(v):
    return isinstance(v, (D, dt.datetime))


def du(v):
    return v if isinstance(v, D) and not isinstance(v, dt.datetime) else (v.date() if isinstance(v, dt.datetime) else 0)


def mon(d):
    """month number from the 开账 month (1)"""
    return (d.year - T.OPEN.year) * 12 + d.month - T.OPEN.month + 1


def first(lst, v):
    v = tx(v)
    if v == '':
        return 0
    for i, x in enumerate(lst, 1):
        if tx(x) == v:
            return i
    return 0


def red(t):
    t = tx(t)
    return bool(t) and not t.startswith('注意') and not t.startswith('（')


def wild(s):
    return any(ch in tx(s) for ch in '*?~')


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


DATE_BAD = '日期不对（要填真的日期，例如 2026-10-8）'
MON60 = '日期超过开账起 60 个月（这套帐算 5 年，要开新账）'
WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'


def chain(pairs):
    for cond, msg in pairs:
        if cond():
            return msg
    return ''


def datechk(date, d, missing, before):
    out = [(lambda: tx(date) != '' and d == 0, DATE_BAD), (lambda: d == 0, missing)]
    if before:
        out += [(lambda: d < T.OPEN, before), (lambda: mon(d) > N_MON, MON60)]
    return out


class Obj(dict):
    __getattr__ = dict.get
    __setattr__ = dict.__setitem__


# ============================================================================= the model
class Model:
    def __init__(self, alloc=None):
        self.d = T.data()
        self.alloc = 2 if alloc == '按权重' else 1
        self.grace = 3
        self.cos = [c[0] for c in T.COS] + [None] * (N_CO - len(T.COS))
        self.co_tt = [c[2] for c in T.COS] + [None] * (N_CO - len(T.COS))
        self.whs = [w[0] for w in T.WHS] + [None] * (N_WH - len(T.WHS))
        self.wh_co = [first(self.cos, w[1]) for w in T.WHS] + [0] * (N_WH - len(T.WHS))
        self.pfs = [p[0] for p in PLATFORMS] + [None] * (N_PF - len(PLATFORMS))
        self.pf_rate = [p[1] for p in PLATFORMS] + [0] * (N_PF - len(PLATFORMS))
        self.pf_cyc = [p[2] for p in PLATFORMS] + [15] * (N_PF - len(PLATFORMS))
        self.accs = [a[0] for a in T.ACCS] + [None] * (N_ACC - len(T.ACCS))
        self.acc_co = [first(self.cos, a[1]) for a in T.ACCS] + [0] * (N_ACC - len(T.ACCS))
        self.acc_type = [ACC_TYPES.index(a[2]) + 1 for a in T.ACCS] + [0] * (N_ACC - len(T.ACCS))
        self.acc_open = [a[3] for a in T.ACCS] + [None] * (N_ACC - len(T.ACCS))
        self.cats = [c[0] for c in PRE_CATS] + [None] * (N_CAT - len(PRE_CATS))
        self.cat_type = [CT[c[1]] for c in PRE_CATS] + [0] * (N_CAT - len(PRE_CATS))
        self.cat_item = [PL_ITEMS.index(c[2]) + 1 if c[1] == '费用' else 0 for c in PRE_CATS] + [0] * (N_CAT - len(PRE_CATS))
        self.skus = [s[0] for s in T.SKUS] + [None] * (N_SKU - len(T.SKUS))
        self.sku_unit = [s[1] for s in T.SKUS] + [None] * (N_SKU - len(T.SKUS))
        self.entry()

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
        # 店铺
        st = []
        names = [s.get('name') for s in d['stores']]
        for i, s in enumerate(d['stores'], 1):
            o = Obj(s)
            o.i = i
            o.co_i = first(self.cos, s.get('co'))
            o.pl_i = first(self.pfs, s.get('plat'))
            o.acc_i = first(self.accs, s.get('wallet'))
            o.aco_i = self.acc_co[o.acc_i - 1] if o.acc_i else 0
            o.wh_i = first(self.whs, s.get('wh'))
            rr = rate_of(s.get('rate'))
            o.rate_u = (self.pf_rate[o.pl_i - 1] if o.pl_i else 0) if tx(s.get('rate')) == '' else (0 if rr == '' else rr)
            o.cyc_u = max(0, s['cyc']) if isnum(s.get('cyc')) else (self.pf_cyc[o.pl_i - 1] if o.pl_i else 15)
            o.w_u = max(0, s['weight']) if isnum(s.get('weight')) else 0
            wtype = self.acc_type[o.acc_i - 1] if o.acc_i else 0
            whco = self.wh_co[o.wh_i - 1] if o.wh_i else 0
            n = s.get('name')
            o.tip = chain([
                (lambda: wild(n), WILD_MSG),
                (lambda: names[:i].count(n) > 1, '店铺名称重复（只认第一个）'),
                (lambda: tx(s.get('co')) == '', '所属公司没选'), (lambda: o.co_i == 0, '所属公司不在【基础资料】① 公司'),
                (lambda: tx(s.get('plat')) == '', '平台没选'), (lambda: o.pl_i == 0, '平台不在【基础资料】③ 平台'),
                (lambda: tx(s.get('wallet')) != '' and o.acc_i == 0, '结算账户不在【基础资料】④ 资金账户'),
                (lambda: o.acc_i > 0 and o.aco_i == 0, '结算账户在【基础资料】④ 没设所属公司'),
                (lambda: tx(s.get('wh')) != '' and o.wh_i == 0, '发货仓库不在【基础资料】② 仓库'),
                (lambda: tx(s.get('rate')) != '' and rr == '', '扣点率要填数字（5% 这样）'),
                (lambda: tx(s.get('cyc')) != '' and not isnum(s.get('cyc')), '结算周期填天数（例如 15）'),
                (lambda: tx(s.get('weight')) != '' and not isnum(s.get('weight')), '分摊权重要填数字'),
                (lambda: tx(s.get('opend')) != '' and not isdate(s.get('opend')), '开店日期不对'),
                (lambda: tx(s.get('state')) not in ('', '停用', '在用'), '状态只填 停用（空着＝在用）'),
                (lambda: tx(s.get('r0')) != '' and not isnum(s.get('r0')), '期初未结算要填数字'),
                (lambda: tx(s.get('d0')) != '' and not isnum(s.get('d0')), '期初保证金要填数字'),
                (lambda: o.acc_i > 0 and o.aco_i != o.co_i, '注意：结算账户是别家公司的（结算的钱自动记两家公司的内部往来）'),
                (lambda: o.acc_i > 0 and wtype not in (3, 4), '注意：结算账户的类型不是平台钱包或支付宝'),
                (lambda: o.wh_i > 0 and whco != o.co_i, '注意：发货仓库是别家公司的（成本自动记两家公司的内部往来）'),
                (lambda: tx(s.get('wh')) == '', '注意：没设发货仓库（销售汇总记出库数量要自己填仓库）'),
                (lambda: o.acc_i == 0, '（没有结算账户：平台直接打到银行，资金台帐记「店铺回款」）'),
            ]) if tx(n) else ''
            o.ok = 1 if tx(n) and not red(o.tip) else 0
            st.append(o)
        self.st = st + [Obj(i=i, ok=0, co_i=0, pl_i=0, acc_i=0, aco_i=0, wh_i=0, rate_u=0, cyc_u=15, w_u=0, tip='')
                        for i in range(len(st) + 1, N_DP + 1)]
        self.st_names = [s.get('name') for s in self.st]
        # 往来单位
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
                (lambda: tx(p[2]) != '' and o.dco_i == 0, '默认公司不在【基础资料】① 公司'),
                (lambda: tx(p[3]) not in ('', '是', '否'), '要发票填 是 或 否')]) if tx(p[0]) else ''
            o.ok = 1 if tx(p[0]) and not red(o.tip) else 0
            pt.append(o)
        self.pt = pt + [Obj(i=i, ok=0, type_i=0, dco_i=0, need_u=1, tip='', name=None) for i in range(len(pt) + 1, N_DW + 1)]
        self.pt_names = [p.name for p in self.pt]
        sv = lambda s: s > 0 and self.st[s - 1].ok == 1
        pv = lambda p: p > 0 and self.pt[p - 1].ok == 1
        self.sv, self.pv = sv, pv
        # 销售汇总
        self.xs = []
        for r in d['xs']:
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
            qty_row = any(tx(r.get(k)) != '' for k in ('qout', 'qret', 'cat'))
            if 'wh' in r:
                o.wh = r['wh']
            else:
                o.wh = (self.whs[S.wh_i - 1] if S.wh_i else '') if (o.s_i and qty_row) else ''
            o.cat_i = first(self.skus, r.get('cat'))
            o.wh_i = first(self.whs, o.wh)
            o.co_i = S.co_i if S else 0
            nums = [r.get(k) for k in ('orders', 'pcs', 'gmv', 'disc', 'refund')] + [o.fee] + [r.get(k) for k in ('ad', 'ship', 'oth', 'qout', 'qret')]
            has = any(N(v) != 0 for v in nums[2:])
            qty = N(r.get('qout')) != 0 or N(r.get('qret')) != 0
            empty = all(tx(r.get(k)) == '' for k in ('date', 'store', 'orders', 'pcs', 'gmv', 'disc', 'refund', 'ad', 'ship', 'oth', 'qout',
                                                     'qret', 'cat'))
            o.tip = '' if empty else chain(datechk(r.get('date'), o.du, '没填日期', '（开账以前的，不算：开账那天平台还没结的填在【店铺】期初未结算）') + [
                (lambda: tx(r.get('store')) == '', '没填店铺'), (lambda: o.s_i == 0, '店铺不在【店铺】表'),
                (lambda: S.ok == 0, '【店铺】表这家店那一行有问题（看那边的红字）'),
                (lambda: not numok(*nums), '金额、数量要填数字'), (lambda: not has, '没有金额也没有数量'),
                (lambda: qty and tx(r.get('cat')) == '', '有出库数量要选商品类别'),
                (lambda: tx(r.get('cat')) != '' and o.cat_i == 0, '商品类别不在【基础资料】⑥'),
                (lambda: qty and tx(o.wh) == '', '发货仓库没填（【店铺】也没设）'),
                (lambda: tx(o.wh) != '' and o.wh_i == 0, '发货仓库不在【基础资料】② 仓库'),
                (lambda: tx(r.get('cat')) != '' and not qty, '注意：选了商品类别却没填出库数量'),
                (lambda: N(r.get('disc')) + N(r.get('refund')) > N(r.get('gmv')), '注意：优惠、退款比销售额还多'),
                (lambda: N(o.net) > 0 and N(o.fee) > N(o.net), '注意：平台扣点比净销售额还多'),
                (lambda: tx(S.get('state')) == '停用', '注意：这家店已经停用'),
                (lambda: isdate(S.get('opend')) and o.du < S.get('opend'), '注意：日期早于这家店的开店日期')])
            o.ok = 1 if (o.du and o.du >= T.OPEN and mon(o.du) <= N_MON and not red(o.tip) and has) else 0
            o.mi = mon(o.du) if o.ok else 0
            o.pc = o.wh_i * 100 + o.cat_i if (o.ok and o.cat_i and o.wh_i and qty) else 0
            o.qn = N(r.get('qout')) - N(r.get('qret')) if o.pc else 0
            self.xs.append(o)
        # 平台账单
        self.zd = []
        for r in d['zd']:
            o = Obj(r)
            o.du = du(r.get('date')) if isdate(r.get('date')) else 0
            o.s_i = first(self.st_names, r.get('store'))
            S = self.st[o.s_i - 1] if o.s_i else None
            o.co_i = S.co_i if S else 0
            o.acc_i = S.acc_i if S else 0
            o.aco_i = self.acc_co[o.acc_i - 1] if o.acc_i else 0
            vals = [r.get(k) for k in ZD_MONEY]
            o.wchg = '' if all(tx(v) == '' for v in vals) else xr(N(r.get('settle')) - N(r.get('pfee')) - N(r.get('refund')) - N(r.get('adpay'))
                                                                - N(r.get('pen')) + N(r.get('pinc')) - N(r.get('dep')))
            o.wallet = '' if not o.s_i else ('（没设）' if not o.acc_i else self.accs[o.acc_i - 1])
            has = any(N(v) != 0 for v in vals)
            empty = all(tx(r.get(k)) == '' for k in ['date', 'store'] + ZD_MONEY)
            o.tip = '' if empty else chain(datechk(r.get('date'), o.du, '没填日期', '（开账以前的，不算：开账那天的钱包余额填在【基础资料】④ 期初余额）') + [
                (lambda: tx(r.get('store')) == '', '没填店铺'), (lambda: o.s_i == 0, '店铺不在【店铺】表'),
                (lambda: S.ok == 0, '【店铺】表这家店那一行有问题（看那边的红字）'),
                (lambda: o.acc_i == 0, '这家店没设结算账户：先到【店铺】填（回款直接进银行的，在资金台帐记「店铺回款」）'),
                (lambda: o.aco_i == 0, '结算账户在【基础资料】④ 没设所属公司'),
                (lambda: not numok(*vals), '金额要填数字'), (lambda: not has, '没填金额'),
                (lambda: N(r.get('refund')) > N(r.get('settle')), '注意：售后退款比结算货款还多'),
                (lambda: N(r.get('pfee')) > N(r.get('settle')), '注意：平台扣费比结算货款还多')])
            o.ok = 1 if (o.du and o.du >= T.OPEN and mon(o.du) <= N_MON and not red(o.tip) and has) else 0
            o.mi = mon(o.du) if o.ok else 0
            o.snet = xr(N(r.get('settle')) - N(r.get('pfee')) - N(r.get('refund'))) if o.ok else 0
            self.zd.append(o)
        # 采购入库
        self.cg = []
        for r in d['cg']:
            o = Obj(r)
            o.du = du(r.get('date')) if isdate(r.get('date')) else 0
            o.wh_i = (1 if self.whs[0] else 0) if tx(r.get('wh')) == '' else first(self.whs, r.get('wh'))
            o.co_i = self.wh_co[o.wh_i - 1] if o.wh_i else 0
            o.sup_i = first(self.pt_names, r.get('sup'))
            o.cat_i = first(self.skus, r.get('cat'))
            P = self.pt[o.sup_i - 1] if o.sup_i else None
            o.need_u = 1 if tx(r.get('need')) == '是' else 0 if tx(r.get('need')) == '否' else (P.need_u if P else 1)
            q_, a_ = r.get('qty'), r.get('amt')
            o.price = xr(a_ / q_, 4) if isnum(q_) and q_ != 0 and isnum(a_) else ''
            o.co = self.cos[o.co_i - 1] if o.co_i else ''
            empty = all(tx(r.get(k)) == '' for k in ('date', 'wh', 'sup', 'cat', 'qty', 'amt'))
            o.tip = '' if empty else chain(datechk(r.get('date'), o.du, '没填日期', '（开账以前的，不算：开账那天的库存在【库存调整】填期初）') + [
                (lambda: tx(r.get('wh')) != '' and o.wh_i == 0, '仓库不在【基础资料】② 仓库'), (lambda: o.wh_i == 0, '【基础资料】还没有仓库'),
                (lambda: o.co_i == 0, '这个仓库没设所属公司（【基础资料】②）'),
                (lambda: tx(r.get('sup')) == '', '没填供应商'), (lambda: o.sup_i == 0, '供应商不在【往来单位】表'),
                (lambda: P.ok == 0, '【往来单位】表这个单位那一行有问题'),
                (lambda: tx(r.get('cat')) == '', '没填商品类别'), (lambda: o.cat_i == 0, '商品类别不在【基础资料】⑥'),
                (lambda: not isnum(a_), '没填金额（要填数字）'), (lambda: tx(q_) != '' and not isnum(q_), '数量要填数字'),
                (lambda: tx(r.get('need')) not in ('', '是', '否'), '要发票填 是 或 否'),
                (lambda: P.type_i not in (1, 2), '注意：这个单位的类型不是供应商'),
                (lambda: N(q_) == 0, '注意：只有金额没有数量（算进库存金额，这个类别的单价会变）'),
                (lambda: N(q_) * N(a_) < 0, '注意：数量、金额一正一负')])
            o.ok = 1 if (o.du and o.du >= T.OPEN and mon(o.du) <= N_MON and not red(o.tip) and isnum(a_)) else 0
            o.mi = mon(o.du) if o.ok else 0
            o.pc = o.wh_i * 100 + o.cat_i if o.ok else 0
            self.cg.append(o)
        # 库存调整
        self.kc = []
        for r in d['kc']:
            o = Obj(r)
            o.du = du(r.get('date')) if isdate(r.get('date')) else 0
            o.wh_i = (1 if self.whs[0] else 0) if tx(r.get('wh')) == '' else first(self.whs, r.get('wh'))
            o.co_i = self.wh_co[o.wh_i - 1] if o.wh_i else 0
            o.cat_i = first(self.skus, r.get('cat'))
            t = KC_TYPES.index(tx(r.get('type'))) + 1 if tx(r.get('type')) in KC_TYPES else 0
            o.typ_i = t
            q_, a_ = r.get('qty'), r.get('amt')
            o.co = self.cos[o.co_i - 1] if o.co_i else ''
            empty = all(tx(r.get(k)) == '' for k in ('date', 'wh', 'cat', 'type', 'qty', 'amt'))
            o.tip = '' if empty else chain([
                (lambda: tx(r.get('type')) == '', '类型没选（期初、盘盈、盘亏、报损、其他）'), (lambda: t == 0, '类型只选 期初、盘盈、盘亏、报损、其他'),
                (lambda: t > 1 and tx(r.get('date')) != '' and o.du == 0, DATE_BAD), (lambda: t > 1 and o.du == 0, '没填日期'),
                (lambda: t > 1 and o.du < T.OPEN, '（开账以前的，不算：开账那天的库存记「期初」）'),
                (lambda: t > 1 and mon(o.du) > N_MON, MON60),
                (lambda: tx(r.get('wh')) != '' and o.wh_i == 0, '仓库不在【基础资料】② 仓库'), (lambda: o.wh_i == 0, '【基础资料】还没有仓库'),
                (lambda: o.co_i == 0, '这个仓库没设所属公司（【基础资料】②）'),
                (lambda: tx(r.get('cat')) == '', '没填商品类别'), (lambda: o.cat_i == 0, '商品类别不在【基础资料】⑥'),
                (lambda: not isnum(q_), '数量要填数字'), (lambda: tx(a_) != '' and not isnum(a_), '金额要填数字'),
                (lambda: t == 1 and not isnum(a_), '期初要填金额'),
                (lambda: t == 1 and tx(r.get('date')) != '', '（期初：日期不用填，算在开账那天）')])
            content = tx(q_) != '' or tx(a_) != ''
            o.ok = 1 if (not red(o.tip) and content and t > 0 and (t == 1 or (o.du and o.du >= T.OPEN and mon(o.du) <= N_MON))) else 0
            o.mi = mon(o.du) if (o.ok and t > 1) else 0
            o.pc = o.wh_i * 100 + o.cat_i if o.ok else 0
            sg = lambda v: (abs(v), abs(v), -abs(v), -abs(v), v)[t - 1]
            o.sq = sg(q_) if o.ok else 0
            o.sa = sg(a_) if (o.ok and isnum(a_)) else 0
            o.hasamt = 1 if (o.ok and isnum(a_)) else 0
            self.kc.append(o)
        # 资金台帐
        self.zj = []
        for r in d['zj']:
            o = Obj(r)
            o.du = du(r.get('date')) if isdate(r.get('date')) else 0
            o.acc_i = (1 if self.accs[0] else 0) if tx(r.get('acct')) == '' else first(self.accs, r.get('acct'))
            o.aco_i = self.acc_co[o.acc_i - 1] if o.acc_i else 0
            o.s_i = first(self.st_names, r.get('store'))
            o.p_i = first(self.pt_names, r.get('party'))
            inc, out = r.get('inc'), r.get('out')
            content = tx(r.get('date')) != '' or N(inc) != 0 or N(out) != 0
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
            elif sv(o.s_i):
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
            o.ok = 1 if (o.du and o.du >= T.OPEN and mon(o.du) <= N_MON and o.acc_i and o.aco_i and numok(inc, out)
                         and (N(inc) != 0 or N(out) != 0) and (N(inc) == 0 or N(out) == 0)) else 0
            o.mi = mon(o.du) if o.ok else 0
            o.net = xr(N(inc) - N(out)) if o.ok else 0
            o.item = self.cat_item[o.cat_i - 1] if (ct == 3 and o.cat_i) else 0
            gt = first(self.cos, o.gco)
            st_s, st_p, st_g = tx(r.get('store')), tx(r.get('party')), tx(o.gco)
            bad = ((st_s != '' and not sv(o.s_i)) or (st_p != '' and not pv(o.p_i)) or (ct in (1, 6) and not sv(o.s_i))
                   or (ct in (2, 7) and not pv(o.p_i)) or (ct == 3 and o.item == 0) or (ct == 10 and (o.peer_i == 0 or o.pco_i == 0))
                   or (ct != 10 and tx(r.get('peer')) != '') or (ct != 10 and st_g != '' and gt == 0))
            o.eff = 0 if (not o.ok or ct == 0 or bad) else ct
            o.gco_i = o.aco_i if o.eff in (0, 10) else (self.st[o.s_i - 1].co_i if sv(o.s_i) else (gt if gt else o.aco_i))
            stco = self.st[o.s_i - 1].co_i if o.s_i else 0
            pty = self.pt[o.p_i - 1].type_i if o.p_i else 0
            empty = (tx(r.get('date')) == '' and tx(r.get('acct')) == '' and tx(r.get('memo')) == '' and N(inc) == 0 and N(out) == 0 and
                     st_s == '' and st_p == '' and tx(r.get('peer')) == '')
            o.tip = '' if empty else chain(datechk(r.get('date'), o.du, '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】④ 期初余额）') + [
                (lambda: tx(r.get('acct')) != '' and o.acc_i == 0, '账户不在【基础资料】④ 资金账户'), (lambda: o.acc_i == 0, '【基础资料】还没有账户'),
                (lambda: o.aco_i == 0, '这个账户没设所属公司（【基础资料】④）'),
                (lambda: not numok(inc, out), '收入、支出要填数字'), (lambda: N(inc) != 0 and N(out) != 0, '一行只填收入或支出一边'),
                (lambda: N(inc) == 0 and N(out) == 0, '没填金额'),
                (lambda: tx(r.get('peer')) != '' and o.peer_i == 0, '对方账户不对（不在账户表，或者跟本账户一样）'),
                (lambda: tx(o.cat) == '', '收支类别没选（工资、房租、税费…从下拉选）'), (lambda: o.cat_i == 0, '收支类别不在【基础资料】⑤'),
                (lambda: st_s != '' and o.s_i == 0, '店铺不在【店铺】表'), (lambda: st_s != '' and not sv(o.s_i), '【店铺】表这家店那一行有问题'),
                (lambda: st_p != '' and o.p_i == 0, '往来单位不在【往来单位】表'),
                (lambda: st_p != '' and not pv(o.p_i), '【往来单位】表这个单位那一行有问题'),
                (lambda: ct == 10 and o.peer_i == 0, '内部转账要选对方账户'),
                (lambda: ct != 10 and o.peer_i > 0, '填了对方账户的，收支类别要选内部转账'),
                (lambda: ct == 10 and o.pco_i == 0, '对方账户没设所属公司（【基础资料】④）'),
                (lambda: ct in (1, 6) and st_s == '', '店铺回款、保证金要选店铺'),
                (lambda: ct in (2, 7) and st_p == '', '付货款、往来要选往来单位'),
                (lambda: ct == 3 and o.item == 0, '这个类别是「费用」却没设利润表项目（【基础资料】⑤）'),
                (lambda: ct != 10 and st_g != '' and gt == 0, '归属公司不在【基础资料】① 公司'),
                (lambda: ct == 10 and (st_s != '' or st_p != ''), '注意：内部转账不用填店铺、往来单位（不算）'),
                (lambda: sv(o.s_i) and gt > 0 and gt != stco, '注意：店铺是别家公司的，归属公司按店铺的公司算'),
                (lambda: ct == 2 and pty not in (1, 2), '注意：付货款的单位不是供应商类型'),
                (lambda: ct == 1 and N(out) > 0, '注意：店铺回款记在支出栏（退回平台的？）'),
                (lambda: o.eff == 10 and o.pco_i != o.aco_i, '（转到别家公司的账户：自动记两家公司的内部往来）'),
                (lambda: o.eff > 0 and o.gco_i != o.aco_i, '（用别家公司的账户收付：自动记两家公司的内部往来）')])
            self.zj.append(o)
        # running balances
        for j, o in enumerate(self.zj):
            if not o.ok:
                o.bal = ''
                continue
            a = o.acc_i
            b = N(self.acc_open[a - 1]) + sum(x.net for x in self.zj[:j + 1] if x.acc_i == a) \
                - sum(x.net for x in self.zj[:j + 1] if x.peer_i == a and x.eff == 10) \
                + sum(N(z.wchg) for z in self.zd if z.acc_i == a and z.mi > 0 and z.du <= o.du)
            o.bal = xr(b)
        # 最后记录日
        dates = [o.du for lst in (self.xs, self.zd, self.cg, self.zj) for o in lst if o.mi > 0] + [o.du for o in self.kc if o.mi > 0]
        self.last_date = max([T.OPEN] + dates)
        self.lastm = min(N_MON, max(1, mon(self.last_date)))
        # 期初余额
        self.qc = []
        for r in [dict(item=a, co=b, party=c, amt=e) for a, b, c, e in d['qc']] + d['qc_bad']:
            o = Obj(r)
            o.it = QC_ITEMS.index(tx(r.get('item'))) + 1 if tx(r.get('item')) in QC_ITEMS else 0
            o.co_i = first(self.cos, r.get('co'))
            o.p_i = first(self.pt_names, r.get('party'))
            it = o.it
            o.tip = chain([
                (lambda: tx(r.get('item')) == '', '项目没选'), (lambda: it == 0, '项目只选 ' + '、'.join(QC_ITEMS)),
                (lambda: tx(r.get('co')) == '', '公司没选'), (lambda: o.co_i == 0, '公司不在【基础资料】① 公司'),
                (lambda: it in (1, 2) and tx(r.get('party')) == '', '应付账款、其他往来要选往来单位'),
                (lambda: tx(r.get('party')) != '' and o.p_i == 0, '往来单位不在【往来单位】表'),
                (lambda: tx(r.get('party')) != '' and not pv(o.p_i), '【往来单位】表这个单位那一行有问题'),
                (lambda: not isnum(r.get('amt')), '金额要填数字'),
                (lambda: it > 2 and tx(r.get('party')) != '', '（往来单位只是备注：这一项按公司算）')])
            o.ok = 1 if (not red(o.tip) and tx(r.get('item')) != '') else 0
            o.amt = r.get('amt')
            self.qc.append(o)
        # 发票登记
        self.fp = []
        for r in d['fp']:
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
            elif sv(o.s_i):
                o.co_i = self.st[o.s_i - 1].co_i
            elif pv(o.p_i) and self.pt[o.p_i - 1].dco_i:
                o.co_i = self.pt[o.p_i - 1].dco_i
            else:
                o.co_i = 0
            empty = all(tx(r.get(k)) == '' for k in ('date', 'dir', 'co', 'store', 'party', 'amt', 'tax'))
            o.tip = '' if empty else chain(datechk(r.get('date'), o.du, '没填日期', '（开账以前的，不算）') + [
                (lambda: tx(r.get('dir')) == '', '方向没选（销项、进项）'), (lambda: o.d_i == 0, '方向只选 销项 或 进项'),
                (lambda: tx(r.get('store')) != '' and o.s_i == 0, '店铺不在【店铺】表'),
                (lambda: tx(r.get('party')) != '' and o.p_i == 0, '往来单位不在【往来单位】表'),
                (lambda: tx(r.get('co')) != '' and o.co_i == 0, '公司不在【基础资料】① 公司'),
                (lambda: o.co_i == 0, '公司没选（店铺、往来单位也看不出是哪家公司）'),
                (lambda: not numok(r.get('cnt'), r.get('amt'), r.get('tax'), o.total), '张数、金额要填数字'),
                (lambda: N(r.get('amt')) == 0 and N(r.get('tax')) == 0 and N(o.total) == 0, '没填金额'),
                (lambda: o.d_i == 2 and tx(r.get('party')) == '', '注意：进项没填供应商（往来单位的未收票算不到）'),
                (lambda: abs(N(r.get('amt')) + N(r.get('tax')) - N(o.total)) > 0.05, '注意：金额＋税额≠价税合计')])
            o.ok = 1 if (not red(o.tip) and o.du and o.du >= T.OPEN and mon(o.du) <= N_MON and
                         (N(r.get('amt')) != 0 or N(r.get('tax')) != 0 or N(o.total) != 0)) else 0
            o.mi = mon(o.du) if o.ok else 0
            o.tot = N(o.total) if o.ok else 0
            self.fp.append(o)
        self.inventory()
        # 对账登记 (theirs = ours + off for the made-up rows)
        self.dz = []
        for r in d['dz']:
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
            objv = (o.kind == 1 and o.acc_i > 0) or (o.kind == 2 and sv(o.s_i)) or (o.kind == 3 and pv(o.p_i))
            o.ok = 1 if (o.du and o.du >= T.OPEN - dt.timedelta(days=1) and mon(o.du) <= N_MON and o.kind and objv and isnum(o.theirs)
                         and (tx(r.get('co')) == '' or o.co_i > 0)) else 0
            o.mi = mon(o.du) if (o.ok and o.du >= T.OPEN) else 0
            o.obj = ('账户：' + tx(r.get('acct')) if o.kind == 1 else '店铺待结算：' + tx(r.get('store')) if o.kind == 2 else
                     '供应商：' + tx(r.get('party')) + (' · ' + tx(r.get('co')) if tx(r.get('co')) else '') if o.kind == 3 else '')
            o.ours = xr(our) if o.ok else ''
            o.diff = xr(o.ours - o.theirs) if o.ok else ''
            o.bad = 1 if (o.ok and abs(N(o.diff)) > 0.005) else 0
            empty = all(tx(r.get(k)) == '' for k in ('date', 'acct', 'store', 'party')) and tx(o.theirs) == ''
            o.tip = '' if empty else chain(datechk(r.get('date'), o.du, '没填日期', None) + [
                (lambda: o.du < T.OPEN - dt.timedelta(days=1), '（开账前一天以前的，不算）'), (lambda: mon(o.du) > N_MON, MON60),
                (lambda: nobj == 0, '账户、店铺、供应商要填一个'), (lambda: nobj > 1, '账户、店铺、供应商只填一个'),
                (lambda: tx(r.get('acct')) != '' and o.acc_i == 0, '账户不在【基础资料】④ 资金账户'),
                (lambda: tx(r.get('store')) != '' and o.s_i == 0, '店铺不在【店铺】表'),
                (lambda: tx(r.get('store')) != '' and not sv(o.s_i), '【店铺】表这家店那一行有问题'),
                (lambda: tx(r.get('party')) != '' and o.p_i == 0, '供应商不在【往来单位】表'),
                (lambda: tx(r.get('party')) != '' and not pv(o.p_i), '【往来单位】表这个单位那一行有问题'),
                (lambda: tx(r.get('co')) != '' and o.co_i == 0, '公司不在【基础资料】① 公司'),
                (lambda: tx(o.theirs) == '', '没填对方余额'), (lambda: not isnum(o.theirs), '对方余额要填数字'),
                (lambda: tx(r.get('co')) != '' and o.kind != 3, '注意：公司只有供应商才用（不算）'),
                (lambda: abs(N(o.diff)) > 0.005, '注意：跟对方余额对不上（看差额，查漏记、重复记）')])
            self.dz.append(o)
        # entry book derived figures
        self.acc_bal_now = [xr(self.acc_bal(a)) if self.accs[a - 1] else '' for a in range(1, N_ACC + 1)]
        for s in self.st:
            if s.ok:
                s.unset = xr(self.store_unset(s.i))
                s.dep = xr(N(s.get('d0')) + sum(N(z.get('dep')) for z in self.zd if z.s_i == s.i and z.mi > 0)
                           - sum(z.net for z in self.zj if z.s_i == s.i and z.eff == 6))
                s.wbal = self.acc_bal_now[s.acc_i - 1] if s.acc_i else ''
        for p in self.pt:
            if p.ok:
                p.ap = xr(self.party_ap(p.i))
                p.o = xr(sum(N(q.amt) for q in self.qc if q.ok and q.it == 2 and q.p_i == p.i) - sum(z.net for z in self.zj if z.p_i == p.i and z.eff == 7))
                ivc = [f for f in self.fp if f.ok and f.p_i == p.i and f.d_i == 2]
                p.ninv = '不要票' if (p.need_u == 0 and not ivc) else xr(sum(N(g.get('amt')) for g in self.cg if g.sup_i == p.i and g.mi > 0 and g.need_u == 1)
                                                                       - sum(f.tot for f in ivc))
        self.jc_tips()

    def acc_bal(self, a, d=None):
        ok = lambda x: d is None or x.du <= d
        return (N(self.acc_open[a - 1]) + sum(z.net for z in self.zj if z.acc_i == a and z.mi > 0 and ok(z))
                - sum(z.net for z in self.zj if z.peer_i == a and z.eff == 10 and ok(z))
                + sum(N(z.wchg) for z in self.zd if z.acc_i == a and z.mi > 0 and ok(z)))

    def store_unset(self, s, d=None):
        ok = lambda x: d is None or x.du <= d
        S = self.st[s - 1]
        return (N(S.get('r0')) + sum(N(x.net) - N(x.fee) for x in self.xs if x.s_i == s and x.mi > 0 and ok(x))
                - sum(z.snet for z in self.zd if z.s_i == s and z.mi > 0 and ok(z))
                - sum(z.net for z in self.zj if z.s_i == s and z.eff == 1 and ok(z)))

    def party_ap(self, p, co=0, d=None):
        ok = lambda x: d is None or x.du <= d
        cm = lambda c: not co or c == co
        return (sum(N(q.amt) for q in self.qc if q.ok and q.it == 1 and q.p_i == p and cm(q.co_i))
                + sum(N(g.get('amt')) for g in self.cg if g.sup_i == p and g.mi > 0 and cm(g.co_i) and ok(g))
                + sum(z.net for z in self.zj if z.p_i == p and z.eff == 2 and cm(z.gco_i) and ok(z)))

    def jc_tips(self):
        dup = lambda lst, i: lst[:i].count(lst[i - 1]) > 1
        self.co_tips = []
        for i, n in enumerate(self.cos, 1):
            self.co_tips.append('' if not tx(n) else chain([(lambda: wild(n), WILD_MSG), (lambda: dup(self.cos, i), '公司简称重复（只认第一个）'),
                                                            (lambda: tx(self.co_tt[i - 1]) == '', '注意：纳税人类型没选')]))
        self.acc_tips = []
        for i, n in enumerate(self.accs, 1):
            a = T.ACCS[i - 1] if i <= len(T.ACCS) else None
            self.acc_tips.append('' if not tx(n) else chain([(lambda: wild(n), WILD_MSG), (lambda: dup(self.accs, i), '账户名称重复（只认第一个）'),
                                                             (lambda: tx(a[1]) == '', '所属公司没选（钱算哪家公司的）'),
                                                             (lambda: self.acc_co[i - 1] == 0, '所属公司不在 ① 公司'),
                                                             (lambda: tx(a[2]) == '', '注意：类型没选')]))

    # ------------------------------------------------------------------ inventory: monthly weighted average per 仓库×类别
    def inventory(self):
        used = sorted({o.pc for lst in (self.xs, self.cg, self.kc) for o in lst if o.pc})
        self.pairs = used[:120]
        self.inv = {}
        for pc in self.pairs:
            oq = sum(k.sq for k in self.kc if k.pc == pc and k.typ_i == 1)
            oa = sum(k.sa for k in self.kc if k.pc == pc and k.typ_i == 1)
            rows = []
            q0, a0 = oq, oa
            u_prev = oa / oq if oq > 1e-6 else 0
            for m in range(1, N_MON + 1):
                g = m <= self.lastm
                qp = sum(N(c.get('qty')) for c in self.cg if c.pc == pc and c.mi == m) if g else 0
                ap = sum(N(c.get('amt')) for c in self.cg if c.pc == pc and c.mi == m) if g else 0
                qs = sum(x.qn for x in self.xs if x.pc == pc and x.mi == m) if g else 0
                qa = sum(k.sq for k in self.kc if k.pc == pc and k.mi == m and k.hasamt == 0) if g else 0
                qe = sum(k.sq for k in self.kc if k.pc == pc and k.mi == m and k.hasamt == 1) if g else 0
                ae = sum(k.sa for k in self.kc if k.pc == pc and k.mi == m and k.hasamt == 1) if g else 0
                if q0 + qp > 1e-6:
                    u = (a0 + ap) / (q0 + qp)
                elif qp > 1e-6:
                    u = ap / qp
                else:
                    u = u_prev
                cs = sum(xr(x.qn * u) for x in self.xs if x.pc == pc and x.mi == m) if g else 0
                aadj = xr(qa * u) + ae
                q1 = q0 + qp - qs + qa + qe
                a1 = a0 + ap - cs + aadj
                rows.append(Obj(m=m, q0=q0, a0=a0, qp=qp, ap=ap, qs=qs, qa=qa, qe=qe, ae=ae, u=u, cs=cs, aadj=aadj, q1=q1, a1=a1))
                q0, a0, u_prev = q1, a1, u
            self.inv[pc] = Obj(oq=oq, oa=oa, rows=rows, wco=self.wh_co[pc // 100 - 1])
        for x in self.xs:
            x.cost = xr(x.qn * self.inv[x.pc].rows[x.mi - 1].u) if x.pc in self.inv else 0
            x.wco = self.inv[x.pc].wco if x.pc in self.inv else 0

    def inv_at(self, pc, g, what):
        """q / a at the end of month g (0 = 开账那天)"""
        I = self.inv[pc]
        if g == 0:
            return I.oq if what == 'q' else I.oa
        return I.rows[g - 1].q1 if what == 'q' else I.rows[g - 1].a1

    # ------------------------------------------------------------------ report book, for one look of the 首页
    def view(self, year=None, month=None, company=None, dstore=None, dfrom=None, dto=None, gsup=None, gco=None, gfrom=None, gto=None):
        V = Obj()
        Y = year if year else self.last_date.year
        M = min(12, max(1, month)) if month else (self.last_date.month if Y == self.last_date.year else 12)
        V.Y, V.M = Y, M
        V.mend = D(Y, M, calendar.monthrange(Y, M)[1])
        V.mstart = D(Y, M, 1)
        SM = (Y - T.OPEN.year) * 12 + M - T.OPEN.month + 1
        YM0 = SM - M + 1
        V.SM, V.YM0 = SM, YM0
        bm = SM if 1 <= SM <= N_MON else -1                  # 本月序
        e_ = max(0, min(N_MON, SM))                          # 末序
        b_ = max(0, min(N_MON, SM - 1))                      # 月初序
        s_ = max(0, min(N_MON, YM0 - 1))                     # 初序
        y0 = max(1, YM0)                                     # 年起序
        V.bm, V.e, V.b, V.s, V.y0 = bm, e_, b_, s_, y0
        sel = first(self.cos, company) if company else 0
        V.sel = sel
        inco = lambda c: sel == 0 or c == sel
        gm = lambda m: YM0 + m - 1 if 1 <= YM0 + m - 1 <= N_MON else -1
        # ---------------- per store × month (首页 year)
        ST = {}
        for S in self.st:
            for m in range(1, 13):
                g = gm(m)
                o = Obj(s=S.i, m=m, g=g)
                if S.ok:
                    xs = [x for x in self.xs if x.s_i == S.i and x.mi == g]
                    zs = [z for z in self.zj if z.s_i == S.i and z.mi == g]
                    ds = [z for z in self.zd if z.s_i == S.i and z.mi == g]
                    zi = lambda it: sum(z.net for z in zs if z.eff == 3 and z.item == it)
                    o.rev = sum(N(x.net) for x in xs)
                    o.feex = sum(N(x.fee) for x in xs)
                    o.cogs = sum(x.cost for x in xs)
                    o.fee = o.feex - zi(1)
                    o.ad = sum(N(x.get('ad')) for x in xs) - zi(2)
                    o.ship = sum(N(x.get('ship')) for x in xs) - zi(3)
                    o.sfee = sum(N(x.get('oth')) for x in xs) - zi(4)
                    o.pen = sum(N(z.get('pen')) for z in ds)
                    o.pinc = sum(N(z.get('pinc')) for z in ds)
                    for key in ('wage', 'rent', 'office', 'tax', 'fin', 'oexp', 'it'):
                        o[key] = -zi({v: k for k, v in ITEM_LINE.items()}[key])
                    o.oinc = sum(z.net for z in zs if z.eff == 4)
                    o.contrib = o.rev - o.cogs - o.fee - o.ad - o.ship - o.sfee - o.pen + o.pinc
                    o.dnp = o.contrib - o.wage - o.rent - o.office - o.tax - o.fin - o.oexp - o.it + o.oinc
                    o.spos = max(0, o.rev)
                    o.settle = sum(z.snet for z in ds) + sum(z.net for z in zs if z.eff == 1)
                    o.feebill = sum(N(z.get('pfee')) for z in ds)
                    gc = max(0, min(N_MON, YM0 + m - 1))
                    o.rend = (N(S.get('r0')) + sum(N(x.net) - N(x.fee) for x in self.xs if x.s_i == S.i and 1 <= x.mi <= gc)
                              - sum(z.snet for z in self.zd if z.s_i == S.i and 1 <= z.mi <= gc)
                              - sum(z.net for z in self.zj if z.s_i == S.i and z.eff == 1 and 1 <= z.mi <= gc))
                    me = D(Y, m, calendar.monthrange(Y, m)[1])
                    lo = me - dt.timedelta(days=S.cyc_u + self.grace)
                    win = sum(N(x.net) - N(x.fee) for x in self.xs if x.s_i == S.i and x.mi > 0 and lo < x.du <= me)
                    o.over = 0 if g < 1 else max(0, o.rend - win)
                    o.wbad = 0 if (not S.acc_i or g < 1) else sum(1 for z in self.dz if z.acc_i == S.acc_i and z.kind == 1 and z.mi == g and z.bad)
                    o.sbad = 0 if g < 1 else sum(1 for z in self.dz if z.s_i == S.i and z.kind == 2 and z.mi == g and z.bad)
                    nact = abs(o.rev) > 0.005 or abs(o.settle) > 0.005 or abs(o.rend) > 0.005 or o.wbad + o.sbad > 0
                    o.stat = '' if (g < 1 or g > self.lastm or not nact) else ('余额不符' if o.wbad + o.sbad > 0 else '超期' if o.over > 0.005 else
                                                            '多结' if o.rend < -0.005 else '待结' if o.rend > 0.005 else '✓')
                else:
                    for k in ('rev', 'feex', 'cogs', 'fee', 'ad', 'ship', 'sfee', 'pen', 'pinc', 'wage', 'rent', 'office', 'tax', 'fin', 'oexp', 'it',
                              'oinc', 'contrib', 'dnp', 'spos', 'settle', 'feebill', 'rend', 'over', 'wbad', 'sbad'):
                        o[k] = 0
                    o.stat = ''
                ST[(S.i, m)] = o
        # ---------------- per company × month
        CO = {}
        for c in range(1, N_CO + 1):
            for m in range(1, 13):
                g = gm(m)
                o = Obj(c=c, m=m, g=g)
                zc = [z for z in self.zj if z.gco_i == c and z.s_i == 0 and z.mi == g]
                cl = {}
                for key in ('fee', 'ad', 'ship', 'sfee', 'wage', 'rent', 'office', 'tax', 'fin', 'oexp', 'it'):
                    it = {v: k for k, v in ITEM_LINE.items()}[key]
                    cl[key] = -sum(z.net for z in zc if z.eff == 3 and z.item == it)
                cl['oinc'] = sum(z.net for z in zc if z.eff == 4)
                cl['loss'] = -sum(self.inv[pc].rows[g - 1].aadj for pc in self.pairs if self.inv[pc].wco == c) if g >= 1 else 0
                stores = [ST[(S.i, m)] for S in self.st if S.ok and S.co_i == c]
                for key in ('rev', 'cogs', 'pen', 'pinc'):
                    o[key] = sum(x[key] for x in stores)
                for key in ('fee', 'ad', 'ship', 'sfee', 'wage', 'rent', 'office', 'tax', 'fin', 'oexp', 'it', 'oinc'):
                    o[key] = sum(x[key] for x in stores) + cl[key]
                o.loss = cl['loss']
                self.pl_totals(o)
                o.common = sum(cl[k] for k in ('fee', 'ad', 'ship', 'sfee', 'wage', 'rent', 'office', 'tax', 'fin', 'oexp', 'it')) + cl['loss'] - cl['oinc']
                o.spos = sum(x.spos for x in stores)
                o.sw = sum(S.w_u for S in self.st if S.ok and S.co_i == c)
                CO[(c, m)] = o
        for S in self.st:
            for m in range(1, 13):
                o = ST[(S.i, m)]
                C = CO[(S.co_i, m)] if (S.ok and S.co_i) else None
                if not S.ok or not C:
                    o.share = 0
                elif self.alloc == 2 and C.sw > 0:
                    o.share = S.w_u / C.sw
                elif C.spos > 0:
                    o.share = o.spos / C.spos
                else:
                    o.share = 0
                o.alloc = C.common * o.share if (C and o.share) else 0
                o.np = o.dnp - o.alloc
        for c in range(1, N_CO + 1):
            for m in range(1, 13):
                o = CO[(c, m)]
                o.salloc = sum(ST[(S.i, m)].alloc for S in self.st if S.ok and S.co_i == c)
                o.unalloc = o.common - o.salloc
        V.ST, V.CO = ST, CO
        # ---------------- balance sheet per company at 初序 (s) and 末序 (e)
        V.BS = {}
        for c in range(1, N_CO + 1):
            o_acc = sum(N(self.acc_open[a - 1]) for a in range(1, N_ACC + 1) if self.acc_co[a - 1] == c)
            o_st = sum(N(S.get('r0')) + N(S.get('d0')) for S in self.st if S.ok and S.co_i == c)
            o_inv = sum(self.inv[pc].oa for pc in self.pairs if self.inv[pc].wco == c)
            qs = lambda it: sum(N(q.amt) for q in self.qc if q.ok and q.it == it and q.co_i == c)
            plug = xr(o_acc + o_st + o_inv - qs(1) + qs(2) - qs(3) + qs(4) + qs(5) - qs(6))
            for X, cut in (('s', s_), ('e', e_)):
                inr = lambda mi: 1 <= mi <= cut
                b = Obj()
                xsr = [x for x in self.xs if x.co_i == c and inr(x.mi)]
                zdr = [z for z in self.zd if z.co_i == c and inr(z.mi)]
                b.npc = xr(sum(N(x.net) - N(x.fee) - N(x.get('ad')) - N(x.get('ship')) - N(x.get('oth')) for x in xsr)
                           - sum(x.cost for x in self.xs if x.co_i == c and inr(x.mi))
                           - sum(N(z.get('pen')) - N(z.get('pinc')) for z in zdr)
                           + sum(self.inv[pc].rows[m - 1].aadj for pc in self.pairs if self.inv[pc].wco == c for m in range(1, cut + 1))
                           + sum(z.net for z in self.zj if z.gco_i == c and z.eff in (3, 4) and inr(z.mi)))
                bals = {a: self.bal_at(a, cut) for a in range(1, N_ACC + 1) if self.accs[a - 1]}
                b.cash = xr(sum(max(0, v) if self.acc_type[a - 1] == 2 else v for a, v in bals.items() if self.acc_co[a - 1] == c))
                b.priv = xr(sum(max(0, -v) for a, v in bals.items() if self.acc_co[a - 1] == c and self.acc_type[a - 1] == 2))
                Rs = [self.R_at(S.i, cut) for S in self.st if S.ok and S.co_i == c]
                b.rp = xr(sum(v for v in Rs if v > 0))
                b.rn = xr(-sum(v for v in Rs if v < 0))
                b.dep = xr(sum(self.D_at(S.i, cut) for S in self.st if S.ok and S.co_i == c))
                b.inv = xr(sum(self.inv_at(pc, cut, 'a') for pc in self.pairs if self.inv[pc].wco == c))
                aps = [self.ap_at(p.i, c, cut) for p in self.pt if p.ok and self.has_p(p.i)]
                os_ = [self.o_at(p.i, c, cut) for p in self.pt if p.ok and self.has_p(p.i)]
                b.app, b.apn = xr(sum(v for v in aps if v > 0)), xr(-sum(v for v in aps if v < 0))
                b.op, b.on = xr(sum(v for v in os_ if v > 0)), xr(-sum(v for v in os_ if v < 0))
                zz = [z for z in self.zj if inr(z.mi)]
                b.loan = xr(qs(3) + sum(z.net for z in zz if z.gco_i == c and z.eff == 8))
                b.fnet = xr(qs(4) - sum(z.net for z in zz if z.gco_i == c and z.eff == 5) + sum(N(z.get('adpay')) for z in zdr)
                            - sum(N(x.get('ad')) + N(x.get('ship')) + N(x.get('oth')) for x in xsr))
                b.inet = xr(qs(5) - sum(z.net for z in zz if z.eff == 10 and z.aco_i == c and z.pco_i != c)
                            + sum(z.net for z in zz if z.eff == 10 and z.pco_i == c and z.aco_i != c)
                            - sum(z.net for z in zz if z.aco_i == c and z.gco_i != c) + sum(z.net for z in zz if z.gco_i == c and z.aco_i != c)
                            - sum(N(z.wchg) for z in self.zd if inr(z.mi) and z.aco_i == c and z.co_i != c)
                            + sum(N(z.wchg) for z in self.zd if inr(z.mi) and z.co_i == c and z.aco_i != c)
                            + sum(x.cost for x in self.xs if inr(x.mi) and x.wco == c and x.co_i != c)
                            - sum(x.cost for x in self.xs if inr(x.mi) and x.co_i == c and x.wco != c))
                b.qnet = xr(-sum(z.net for z in zz if z.aco_i == c and z.eff == 0))
                b.cap = xr(qs(6) + sum(z.net for z in zz if z.gco_i == c and z.eff == 9 and z.net > 0))
                b.div = xr(-sum(z.net for z in zz if z.gco_i == c and z.eff == 9 and z.net < 0))
                b.ure = xr(plug + b.npc - b.div)
                b.ta = xr(b.cash + b.rp + b.apn + max(0, b.fnet) + b.dep + b.op + max(0, b.qnet) + b.inv + max(0, b.inet))
                b.tl = xr(b.app + max(0, -b.fnet) + b.rn + b.on + b.priv + max(0, -b.qnet) + max(0, -b.inet) + b.loan)
                b.te = xr(b.cap + b.ure)
                b.chk = xr(b.ta - b.tl - b.te)
                b.plug = plug
                V.BS[(c, X)] = b
        # ---------------- inventory list
        V.JXC = []
        for j, pc in enumerate(self.pairs, 1):
            I = self.inv[pc]
            if not inco(I.wco):
                continue
            row = lambda g: I.rows[g - 1]
            mo = lambda k: getattr(row(bm), k) if bm >= 1 else 0
            yr = lambda k: sum(getattr(row(g), k) for g in range(y0, e_ + 1))
            o = Obj(whn=self.whs[pc // 100 - 1], catn=self.skus[pc % 100 - 1], unit=self.sku_unit[pc % 100 - 1] or '',
                    qb=self.inv_at(pc, b_, 'q'), ab=self.inv_at(pc, b_, 'a'), qs_=self.inv_at(pc, s_, 'q'), as_=self.inv_at(pc, s_, 'a'),
                    qe=self.inv_at(pc, e_, 'q'), ae=self.inv_at(pc, e_, 'a'), pq=mo('qp'), pa=mo('ap'), sq=mo('qs'), sc=mo('cs'),
                    jq=mo('qa') + mo('qe'), ja=mo('aadj'), pqy=yr('qp'), pay=yr('ap'), sqy=yr('qs'), scy=yr('cs'), jqy=yr('qa') + yr('qe'),
                    jay=yr('aadj'))
            o.ue = o.ae / o.qe if abs(o.qe) >= 1e-6 else ''
            act = any(abs(v) > t for v, t in ((o.qs_, 1e-6), (o.as_, 0.005), (o.qe, 1e-6), (o.ae, 0.005), (o.pqy, 1e-6), (o.pay, 0.005),
                                               (o.sqy, 1e-6), (o.jqy, 1e-6), (o.jay, 0.005)))
            if act:
                V.JXC.append(o)
        # ---------------- lists of stores / parties / accounts in scope
        V.stores = [S for S in self.st if S.ok and inco(S.co_i)]
        V.accts = [a for a in range(1, N_ACC + 1) if self.accs[a - 1] and self.acc_co[a - 1] and inco(self.acc_co[a - 1])]
        V.R = {S.i: (self.R_at(S.i, s_), self.R_at(S.i, b_), self.R_at(S.i, e_)) for S in self.st if S.ok}
        V.bal = {a: (self.bal_at(a, s_), self.bal_at(a, b_), self.bal_at(a, e_)) for a in range(1, N_ACC + 1) if self.accs[a - 1]}
        V.cut = (s_, b_, e_)
        self.view_parties(V, sel, bm, y0, e_, b_, s_)
        self.view_stmts(V, dstore, dfrom, dto, gsup, gco, gfrom, gto)
        V.dzlist = [z for z in self.dz if bm > 0 and z.mi == bm and z.bad == 1][:60]
        return V

    def pl_totals(self, o):
        o.gp = o.rev - o.cogs
        o.contrib = o.rev - o.cogs - o.fee - o.ad - o.ship - o.sfee - o.pen + o.pinc
        o.pbt = o.contrib - o.loss - o.wage - o.rent - o.office - o.tax - o.fin - o.oexp + o.oinc
        o.np = o.pbt - o.it

    def bal_at(self, a, cut):
        if not (self.accs[a - 1] and self.acc_co[a - 1]):
            return 0
        inr = lambda mi: 1 <= mi <= cut
        return xr(N(self.acc_open[a - 1]) + sum(z.net for z in self.zj if z.acc_i == a and inr(z.mi))
                  - sum(z.net for z in self.zj if z.peer_i == a and z.eff == 10 and inr(z.mi))
                  + sum(N(z.wchg) for z in self.zd if z.acc_i == a and inr(z.mi)))

    def R_at(self, s, cut):
        S = self.st[s - 1]
        inr = lambda mi: 1 <= mi <= cut
        return (N(S.get('r0')) + sum(N(x.net) - N(x.fee) for x in self.xs if x.s_i == s and inr(x.mi))
                - sum(z.snet for z in self.zd if z.s_i == s and inr(z.mi)) - sum(z.net for z in self.zj if z.s_i == s and z.eff == 1 and inr(z.mi)))

    def D_at(self, s, cut):
        S = self.st[s - 1]
        inr = lambda mi: 1 <= mi <= cut
        return (N(S.get('d0')) + sum(N(z.get('dep')) for z in self.zd if z.s_i == s and inr(z.mi))
                - sum(z.net for z in self.zj if z.s_i == s and z.eff == 6 and inr(z.mi)))

    def has_p(self, p):
        return (any(q.ok and q.p_i == p for q in self.qc) or any(g.sup_i == p and g.mi > 0 for g in self.cg) or
                any(z.p_i == p and z.mi > 0 for z in self.zj))

    def ap_at(self, p, c, cut, lo=1):
        """应付 of p for company c (0 = all) for month numbers lo..cut (lo = 1: with the 期初)"""
        cm = lambda x: c == 0 or x == c
        return ((sum(N(q.amt) for q in self.qc if q.ok and q.it == 1 and q.p_i == p and cm(q.co_i)) if lo == 1 else 0)
                + sum(N(g.get('amt')) for g in self.cg if g.sup_i == p and cm(g.co_i) and lo <= g.mi <= cut and g.mi >= 1)
                + sum(z.net for z in self.zj if z.p_i == p and z.eff == 2 and cm(z.gco_i) and lo <= z.mi <= cut and z.mi >= 1))

    def o_at(self, p, c, cut):
        return (sum(N(q.amt) for q in self.qc if q.ok and q.it == 2 and q.p_i == p and q.co_i == c)
                - sum(z.net for z in self.zj if z.p_i == p and z.eff == 7 and z.gco_i == c and 1 <= z.mi <= cut))

    def view_parties(self, V, sel, bm, y0, e_, b_, s_):
        V.parties = []
        V.pinv = []
        for p in self.pt:
            if not p.ok:
                continue
            has = self.has_p(p.i)
            o = Obj(name=p.name, type_i=p.type_i)
            if has:
                o.apb = xr(self.ap_at(p.i, sel, b_))
                o.ape = xr(self.ap_at(p.i, sel, e_))
                o.aps = xr(self.ap_at(p.i, sel, s_))
                cm = lambda x: sel == 0 or x == sel
                pur = lambda lo, hi: sum(N(g.get('amt')) for g in self.cg if g.sup_i == p.i and cm(g.co_i) and g.mi >= 1 and lo <= g.mi <= hi)
                pay = lambda lo, hi: -sum(z.net for z in self.zj if z.p_i == p.i and z.eff == 2 and cm(z.gco_i) and z.mi >= 1 and lo <= z.mi <= hi)
                o.purm, o.paym = (pur(bm, bm), pay(bm, bm)) if bm > 0 else (0, 0)
                o.pury, o.payy = pur(y0, e_), pay(y0, e_)
                o.npur = sum(N(g.get('amt')) for g in self.cg if g.sup_i == p.i and g.need_u == 1 and cm(g.co_i) and 1 <= g.mi <= e_)
            else:
                o.apb = o.ape = o.aps = o.purm = o.paym = o.pury = o.payy = o.npur = 0
            cm2 = lambda x: sel == 0 or x == sel
            o.ivd = sum(f.tot for f in self.fp if f.p_i == p.i and f.d_i == 2 and cm2(f.co_i) and 1 <= f.mi <= e_)
            o.ninv = xr(o.npur - o.ivd)
            ds = [z for z in self.dz if z.p_i == p.i and z.kind == 3 and z.ok and z.co_i == sel and z.du <= V.mend]
            o.ld = max((z.du for z in ds), default=0)
            same = [z for z in ds if z.du == o.ld]
            o.lthe = sum(z.theirs for z in same) / len(same) if same else ''
            o.ldiff = sum(z.diff for z in same) / len(same) if same else ''
            act = has and (any(abs(v) > 0.005 for v in (o.apb, o.ape, o.aps, o.pury, o.payy)) or o.ld)
            if act:
                V.parties.append(o)
            if abs(o.npur) > 0.005 or abs(o.ivd) > 0.005:
                V.pinv.append(o)

    def view_stmts(self, V, dstore, dfrom, dto, gsup, gco, gfrom, gto):
        V.dlines, V.glines = [], []
        s = first(self.st_names, dstore) if dstore else 0
        V.dstore = s
        lo, hi = (dfrom or V.mstart), (dto or V.mend)
        if s:
            S = self.st[s - 1]
            V.dopen = xr(N(S.get('r0')) + sum(N(x.net) - N(x.fee) for x in self.xs if x.s_i == s and x.mi > 0 and x.du < lo)
                         - sum(z.snet for z in self.zd if z.s_i == s and z.mi > 0 and z.du < lo)
                         - sum(z.net for z in self.zj if z.s_i == s and z.eff == 1 and z.du < lo))
            keys = []
            for i, x in enumerate(self.xs, 1):
                if x.s_i == s and x.mi > 0 and lo <= x.du <= hi and (N(x.net) != 0 or N(x.fee) != 0):
                    keys.append((x.du.toordinal() - D(1899, 12, 30).toordinal()) * 100000 + i)
            for i, z in enumerate(self.zd, 1):
                if z.s_i == s and z.mi > 0 and lo <= z.du <= hi and z.snet != 0:
                    keys.append((z.du.toordinal() - D(1899, 12, 30).toordinal()) * 100000 + 20000 + i)
            for i, z in enumerate(self.zj, 1):
                if z.s_i == s and z.eff == 1 and lo <= z.du <= hi:
                    keys.append((z.du.toordinal() - D(1899, 12, 30).toordinal()) * 100000 + 40000 + i)
            bal = V.dopen
            for key in sorted(keys)[:300]:
                src, i = (key % 100000) // 20000, key % 20000
                if src == 0:
                    x = self.xs[i - 1]
                    o = Obj(kind='销售汇总', memo=tx(x.get('note')), net=N(x.net), fee=N(x.fee), due=N(x.net) - N(x.fee), got='', date=x.du)
                elif src == 1:
                    z = self.zd[i - 1]
                    o = Obj(kind='平台账单', memo=tx(z.get('note')), net='', fee='', due='', got=z.snet, date=z.du)
                else:
                    z = self.zj[i - 1]
                    o = Obj(kind='店铺回款', memo=tx(z.get('memo')), net='', fee='', due='', got=z.net, date=z.du)
                bal = xr(bal + N(o.due) - N(o.got))
                o.bal = bal
                V.dlines.append(o)
        p = first(self.pt_names, gsup) if gsup else 0
        V.gsup = p
        c = first(self.cos, gco) if gco else 0
        lo, hi = (gfrom or V.mstart), (gto or V.mend)
        if p:
            cm = lambda x: c == 0 or x == c
            V.gopen = xr(sum(N(q.amt) for q in self.qc if q.ok and q.it == 1 and q.p_i == p and cm(q.co_i))
                         + sum(N(g.get('amt')) for g in self.cg if g.sup_i == p and cm(g.co_i) and g.mi > 0 and g.du < lo)
                         + sum(z.net for z in self.zj if z.p_i == p and z.eff == 2 and cm(z.gco_i) and z.du < lo))
            keys = []
            for i, g in enumerate(self.cg, 1):
                if g.sup_i == p and g.mi > 0 and cm(g.co_i) and lo <= g.du <= hi:
                    keys.append((g.du.toordinal() - D(1899, 12, 30).toordinal()) * 100000 + i)
            for i, z in enumerate(self.zj, 1):
                if z.p_i == p and z.eff == 2 and cm(z.gco_i) and lo <= z.du <= hi:
                    keys.append((z.du.toordinal() - D(1899, 12, 30).toordinal()) * 100000 + 50000 + i)
            bal = V.gopen
            for key in sorted(keys)[:300]:
                src, i = (key % 100000) // 50000, key % 50000
                if src == 0:
                    g = self.cg[i - 1]
                    o = Obj(kind='退货' if N(g.get('amt')) < 0 else '采购', co=g.co, memo=tx(g.get('cat')), qty=N(g.get('qty')), amt=N(g.get('amt')),
                            pay='', date=g.du)
                else:
                    z = self.zj[i - 1]
                    o = Obj(kind='退款' if z.net > 0 else '付款', co=tx(z.gco), memo=tx(z.get('memo')), qty='', amt='', pay=-z.net, date=z.du)
                bal = xr(bal + N(o.amt) - N(o.pay))
                o.bal = bal
                V.glines.append(o)
