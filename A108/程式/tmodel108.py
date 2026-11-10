"""Independent Python model of the A108 books (test108.py compares every auto column, tip and report figure with it).
Dates are Excel serial numbers here, the way the formulas see them."""
import calendar
import datetime as dt
import re
from decimal import Decimal, ROUND_HALF_UP, ROUND_HALF_EVEN
from layout108 import *
from presets108 import ACCOUNTS as PRE_ACC, CATS as PRE_CATS
import tdata108 as T

D = dt.date
EPOCH = D(1899, 12, 30)
LOW = 0.00005
BIGK = 9e15


# ============================================================================= Excel-like helpers
def xr(x, n=2):
    """Excel / LibreOffice ROUND: the value is first taken to 15 significant digits (so 595.9749999999999 counts as 595.975),
    then rounded half away from zero"""
    if x < 0:
        return -xr(-x, n)
    if x == 0:
        return 0.0
    d = Decimal(repr(float(x)))
    d = d.quantize(Decimal(1).scaleb(d.adjusted() - 14), rounding=ROUND_HALF_EVEN)
    return float(d.quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def isdate(v):
    return isinstance(v, (D, dt.datetime))


def isnum(v):
    return (isinstance(v, (int, float)) and not isinstance(v, bool)) or isdate(v)


def ser(d):
    if isinstance(d, dt.datetime):
        d = d.date()
    return (d - EPOCH).days


def N(v):
    if isdate(v):
        return ser(v)
    return v if isnum(v) else 0


def day(n):
    return EPOCH + dt.timedelta(days=int(n))


def sx(v):
    """TRIM(v&""): the cell as Excel text (numbers without .0), outer spaces off and inner runs of spaces made one"""
    if v is None:
        return ''
    if isinstance(v, bool):
        s = 'TRUE' if v else 'FALSE'
    elif isdate(v):
        s = str(ser(v))
    elif isinstance(v, int):
        s = str(v)
    elif isinstance(v, float):
        s = str(int(v)) if v.is_integer() else ('%.15g' % v)
    else:
        s = str(v)
    return re.sub(' +', ' ', s).strip(' ')


tx = sx


def eq(a, b):
    """MATCH / = on text: case-insensitive"""
    return a.lower() == b.lower()


def first_pos(lst, v):
    """MATCH(v, lst, 0) of a non-empty text (1-based; 0 when blank or missing)"""
    if v == '':
        return 0
    for i, x in enumerate(lst, 1):
        if x != '' and eq(x, v):
            return i
    return 0


def pct(v):
    return (v / 100 if v > 1 else v) if isnum(v) and not isdate(v) else 0


def rate_of(v):
    """the formula rate_of(): "" when empty or not a number"""
    if tx(v) == '':
        return ''
    if isnum(v):
        x = float(N(v))
    else:
        s = tx(v)
        try:
            x = float(s.replace('%', '')) / (100 if '%' in s else 1)
        except ValueError:
            return ''
    return x / 100 if x >= 1 else x


def code_of(v, names):
    t = tx(v)
    return names.index(t) + 1 if t in names else 0


def numv(v):
    if isnum(v):
        return N(v)
    try:
        return float(tx(v).replace(',', '').replace('¥', ''))
    except ValueError:
        return 0


def datev(v):
    if isdate(v):
        return ser(v)
    if isnum(v):
        return int(v)
    s = tx(v).replace('年', '-').replace('月', '-').replace('日', '').replace('/', '-')
    s = s.split(' ')[0]
    try:
        y, m, d = (int(x) for x in s.split('-'))
        return ser(D(y, m, d))
    except ValueError:
        return ''


def search(needle, hay):
    """SEARCH(needle, hay) is a number: case-insensitive, * ? are wildcards, ~ escapes"""
    pat, i = '', 0
    while i < len(needle):
        ch = needle[i]
        if ch == '~' and i + 1 < len(needle):
            pat += re.escape(needle[i + 1])
            i += 2
            continue
        pat += '.*' if ch == '*' else '.' if ch == '?' else re.escape(ch)
        i += 1
    return re.search(pat, hay, re.I | re.S) is not None


def red(t):
    t = tx(t)
    return bool(t) and not t.startswith('注意') and not t.startswith('（')


def chain(pairs):
    """the first message whose condition holds ("" when none)"""
    for cond, msg in pairs:
        if cond:
            return msg
    return ''


def eom(y, m):
    return D(y, m, calendar.monthrange(y, m)[1])


DATE_BAD = '日期不对（要填真的日期，例如 2026-10-8）'


def datechk(raw, du, missing, before=None, open_=None):
    out = [(tx(raw) != '' and du == 0, DATE_BAD), (du == 0, missing)]
    if before:
        out.append((du < open_, before))
    return out


# ============================================================================= the model
class Model:
    def __init__(self, clean=False):
        self.clean = clean
        self.d = T.rows(clean)
        st = T.SETTINGS
        self.open = ser(st['open'])
        self.asof = ser(st['asof'])
        self.gen = 0 if tx(st['ttype']) == '小规模纳税人' else 1
        self.rate0 = pct(st['rate']) if isnum(st['rate']) else 0.13
        self.zsl = pct(st['zsl']) if isnum(st['zsl']) else 0.01
        self.term_c = st['term_c'] if isnum(st['term_c']) and st['term_c'] >= 0 else 30
        self.term_s = st['term_s'] if isnum(st['term_s']) and st['term_s'] >= 0 else 30
        self.dgm = 2 if tx(st['dg_mode']) == '差价' else 1
        self.dgfee = pct(st['dg_fee'])
        self.dgrate = pct(st['dg_rate']) if isnum(st['dg_rate']) else 0.06
        self.tax0, self.loan0, self.cap0 = N(st['tax0']), N(st['loan0']), N(st['cap0'])
        self.title = tx(st['name']) or CO
        self.masters()
        self.orders_basic()
        self.purchases()
        self.orders()
        self.sales()
        self.stock_adjust()
        self.cash()
        self.adjust()
        self.invoices()
        self.ledger()
        self.entry_parties()

    # ---------------------------------------------------------------- masters
    def masters(self):
        self.acc = [dict(name=a[0], type=a[1], open=N(T.ACC_OPEN.get(a[0])), no=T.ACC_NO.get(a[0])) for a in PRE_ACC]
        self.acc_names = [a['name'] for a in self.acc]
        self.ot = [dict(name=o[0], kind=o[1], open=N(o[2])) for o in T.OTHERS]
        self.ot_names = [tx(o['name']) for o in self.ot]
        self.cats = []
        for c in PRE_CATS:
            t = CT.get(c[1], 0)
            it = ITEMS.get(tx(c[2]), 0)
            item = (it if it in ITEM_OK[t] else ITEM_DEFAULT[t]) if t in (7, 8) else 0
            self.cats.append(dict(name=c[0], type=c[1], t=t, item=item))
        self.cat_names = [c['name'] for c in self.cats]
        self.sp = []
        for i, p in enumerate(T.PRODUCTS, 1):
            model, name, cat, brand, unit, price, cost, q0, v0, note = p
            key = '' if tx(model) == '' else '#' + tx(model)
            self.sp.append(dict(i=i, model=model, key=key, name=tx(name), unit=tx(unit), price=price, cost=cost, q0=N(q0), v0=N(v0),
                                q0raw=q0, v0raw=v0, pr_u=price if isnum(price) and key else ''))
        self.sp_keys = [p['key'] for p in self.sp]
        self.kh = []
        for i, c in enumerate(T.CUS, 1):
            name, inv_name, need, term, open_, dg0, wl0, inv0, contact, phone, note = c
            self.kh.append(dict(i=i, name=tx(name), raw=name, inv_name=tx(inv_name), need=need, need_u=0 if tx(need) == '否' else 1,
                                term=term, term_u=term if isnum(term) and term >= 0 else self.term_c, open=N(open_), dg0=N(dg0),
                                wl0=N(wl0), inv0=N(inv0), contact=tx(contact), phone=tx(phone),
                                nm_u=(tx(inv_name) or tx(name)) if tx(name) else ''))
        self.gy = []
        for i, c in enumerate(T.SUP, 1):
            name, inv_name, need, term, open_, wl0, inv0, contact, phone, note = c
            self.gy.append(dict(i=i, name=tx(name), raw=name, inv_name=tx(inv_name), need=need, need_u=tx(need) or '专票', term=term,
                                term_u=term if isnum(term) and term >= 0 else self.term_s, open=N(open_), wl0=N(wl0), inv0=N(inv0),
                                contact=tx(contact), phone=tx(phone), nm_u=(tx(inv_name) or tx(name)) if tx(name) else ''))
        self.kh_names = [p['name'] for p in self.kh]
        self.gy_names = [p['name'] for p in self.gy]

    def pidx(self, kind, v):
        lst = {'kh': self.kh_names, 'gy': self.gy_names, 'ot': self.ot_names, 'acc': self.acc_names, 'cat': self.cat_names}[kind]
        return first_pos(lst, tx(v)) if tx(v) else 0

    def midx(self, v):
        return first_pos(self.sp_keys, '#' + tx(v)) if tx(v) else 0

    # ---------------------------------------------------------------- 代购单 (the part that does not need the purchases)
    def orders_basic(self):
        rows = self.d['dg']
        keys = ['' if tx(r.get('no')) == '' else '#' + tx(r.get('no')) for r in rows]
        self.dg = []
        for i, r0 in enumerate(rows, 1):
            r = dict(r0)
            r['i'] = i
            r['key'] = keys[i - 1]
            r['first'] = 1 if r['key'] and first_pos(keys, r['key']) == i else 0
            r['date_u'] = ser(r['date']) if isdate(r.get('date')) else 0
            r['cus_i'] = self.pidx('kh', r.get('cus'))
            r['bv'] = 1 if (r['key'] and r['first'] and r['date_u'] > 0 and r['cus_i'] > 0) else 0
            used = tx(r.get('no')) != '' or tx(r.get('cus')) != ''
            r['used'] = used
            r['mode_v'] = r['mode'] if 'mode' in r else (('差价' if self.dgm == 2 else '服务费') if used else '')
            r['mc'] = code_of(r['mode_v'], DG_MODES)
            r['frate_v'] = r['frate'] if 'frate' in r else (self.dgfee if (used and r['mc'] == 1) else '')
            r['fr_u'] = pct(r['frate_v'])
            r['rate_v'] = r['rate'] if 'rate' in r else ((self.zsl if self.gen == 0 else (self.rate0 if r['mc'] == 2 else self.dgrate))
                                                         if used else '')
            r['rate_u'] = rate_of(r['rate_v'])
            nd = tx(r.get('need'))
            r['need_u'] = 1 if nd == '是' else 0 if nd == '否' else (self.kh[r['cus_i'] - 1]['need_u'] if r['cus_i'] else 0)
            r['d_u'] = ser(r['dd']) if isdate(r.get('dd')) else 0
            r['st'] = tx(r.get('status'))
            self.dg.append(r)
        self.dg_keys = keys

    # ---------------------------------------------------------------- 采购
    def purchases(self):
        self.cg = []
        for i, r0 in enumerate(self.d['cg'], 1):
            r = dict(r0)
            r['i'] = i
            du = ser(r['date']) if isdate(r.get('date')) else 0
            r['date_u'] = du
            r['sup_i'] = self.pidx('gy', r.get('sup'))
            r['prod_i'] = self.midx(r.get('model'))
            dgk = tx(r.get('dg'))
            r['dg_i'] = first_pos(self.dg_keys, '#' + dgk) if dgk else 0
            o = self.dg[r['dg_i'] - 1] if r['dg_i'] else None
            r['name_v'] = r['name'] if 'name' in r else (self.sp[r['prod_i'] - 1]['name'] if r['prod_i'] else '')
            qty, price = r.get('qty'), r.get('price')
            r['amt_v'] = r['amt'] if 'amt' in r else (xr(qty * price) if isnum(qty) and isnum(price) else '')
            r['kind_v'] = r['kind'] if 'kind' in r else (self.gy[r['sup_i'] - 1]['need_u'] if r['sup_i'] else '')
            r['kc'] = code_of(r['kind_v'], KINDS)
            r['rate_v'] = r['rate'] if 'rate' in r else (self.rate0 if r['kc'] == 1 else '')
            r['rate_u'] = rate_of(r['rate_v'])
            r['amt_u'] = r['amt_v'] if isnum(r['amt_v']) else 0
            md, qn, an = tx(r.get('model')), isnum(qty), isnum(r['amt_v'])
            empty = (r.get('date') is None and tx(r.get('no')) == '' and tx(r.get('sup')) == '' and md == '' and not qn
                     and price is None and dgk == '' and not an)
            r['tip'] = '' if empty else chain(datechk(r.get('date'), du, '没填日期', '（开账以前的，不算：开账那天的库存填在【商品】期初，欠款填在【供应商】期初）',
                                                       self.open) + [
                (tx(r.get('sup')) == '', '供应商没填'),
                (r['sup_i'] == 0, '供应商不在【供应商】表'),
                (dgk != '' and r['dg_i'] == 0, '代购单号在【代购单】里找不到（先登代购单）'),
                (r['dg_i'] > 0 and o['bv'] == 0, '这张代购单那一行有问题（先看【代购单】的红字）'),
                (dgk == '' and md != '' and r['prod_i'] == 0, '型号不在【商品】表（自营进货要先加；替客户代购的填代购单号）'),
                (md != '' and not qn, '有型号要填数量'),
                (md == '' and qn, '填了数量要填型号（只记金额的行，数量、单价空着）'),
                ((md != '' or qn) and not an, '没有金额（填单价或者金额）'),
                (md == '' and not qn and N(r['amt_v']) == 0, '没填金额'),
                (r['kc'] == 0, '发票只选 专票、普票、无票'),
                (r['kc'] == 1 and not isnum(r['rate_u']), '专票要有税率（13% 这样）'),
                (qn and isnum(price) and an and abs(N(r['amt_v']) - xr(N(qty) * N(price))) > 0.05, '注意：金额≠数量×单价（金额是手填的？）'),
                (self.gen == 0 and r['kc'] == 1, '注意：小规模纳税人不抵扣进项，按全额算成本'),
                (dgk == '' and r['prod_i'] > 0 and qn and N(qty) == 0, '注意：数量是 0（不动库存，金额冲减或增加营业成本）'),
                (r['dg_i'] > 0 and du > 0 and du < o['date_u'], '注意：采购日期早于代购单的下单日期'),
                (r['dg_i'] > 0, '（代购：不进库存，算在代购单那个客户的代购余款里）'),
                (N(qty) < 0, '（退货给供应商：按退货金额冲减库存成本）'),
                (md == '', '（只记金额：折让、返利等，不动库存，冲减或增加营业成本）'),
            ])
            r['ok'] = 1 if (du >= self.open and not red(r['tip'])) else 0
            if not r['ok']:
                r['net'] = 0
            elif r['dg_i']:
                r['net'] = r['amt_u']
            elif self.gen == 1 and r['kc'] == 1:
                r['net'] = xr(r['amt_u'] / (1 + N(r['rate_u'])))
            else:
                r['net'] = r['amt_u']
            r['own'] = 1 if (r['ok'] and r['dg_i'] == 0) else 0
            r['mv'] = 1 if (r['own'] and r['prod_i'] > 0 and N(qty) != 0) else 0
            r['key'] = du * KEYMUL + ORDMUL + i if r['mv'] else None
            r['need'] = 1 if (r['ok'] and r['kc'] in (1, 2)) else 0
            r['dneed'] = o['need_u'] if (r['ok'] and r['dg_i']) else 0
            r['dcus'] = o['cus_i'] if (r['ok'] and r['dg_i']) else 0
            r['skey'] = du * SKM + i if r['ok'] else 0
            r['dkey'] = du * SKM + i if (r['ok'] and r['dg_i']) else 0
            r['cost'] = r['net'] if r['ok'] else ''
            r['tax'] = xr(r['amt_u'] - r['net']) if r['ok'] else ''
            r['uc'] = xr(r['net'] / qty, 4) if r['mv'] else ''
            r['qty_n'] = N(qty)
            self.cg.append(r)

    # ---------------------------------------------------------------- 代购单 (with the purchases)
    def orders(self):
        for r in self.dg:
            i = r['i']
            r['tc'] = sum(c['amt_u'] for c in self.cg if c['dg_i'] == i and c['ok'])
            fee, price = r.get('fee'), r.get('price')
            empty = tx(r.get('no')) == '' and r.get('date') is None and tx(r.get('cus')) == '' and tx(r.get('content')) == ''
            nd, st = tx(r.get('need')), r['st']
            r['tip'] = '' if empty else chain([
                (tx(r.get('no')) == '', '没填代购单号'),
                (r['first'] == 0, '代购单号重复（只算第一个）'),
            ] + datechk(r.get('date'), r['date_u'], '没填下单日期') + [
                (tx(r.get('cus')) == '', '没填客户'),
                (r['cus_i'] == 0, '客户不在【客户】表（新客户先加进去）'),
                (r['mc'] == 0, '计费方式只选 服务费、差价'),
                (tx(r['frate_v']) != '' and not isnum(r['frate_v']), '服务费率要填数字（3% 这样）'),
                (tx(fee) != '' and not isnum(fee), '服务费金额要填数字'),
                (tx(price) != '' and not isnum(price), '约定售价要填数字'),
                (tx(r['rate_v']) != '' and not isnum(r['rate_u']), '收益税率要填数字（6% 这样）'),
                (tx(r.get('dd')) != '' and r['d_u'] == 0, '交付日期不对（要填真的日期）'),
                (st != '' and st != '取消', '状态只填 取消（空着＝正常）'),
                (nd != '' and nd not in ('是', '否'), '要发票填 是 或 否'),
                (r['mc'] == 2 and not isnum(price), '注意：差价方式没填约定售价（收益按 0 算）'),
                (r['mc'] == 1 and isnum(price), '注意：服务费方式用不到约定售价（差价方式才用）'),
                (r['mc'] == 2 and isnum(fee), '注意：差价方式用不到服务费金额'),
                (r['d_u'] > 0 and r['d_u'] < r['date_u'], '注意：交付日期早于下单日期'),
                (r['d_u'] > 0 and st != '取消' and abs(r['tc']) < 0.005, '注意：交付了还没有采购（【采购】的「代购单号」填这张单）'),
                (st == '取消' and abs(r['tc']) >= 0.005, '注意：取消了还有代购采购（买了的钱照样算在客户的代购余款里）'),
                (r['date_u'] < self.open, '（开账以前的代购单：开账以前的采购、收益不算，已经在客户的期初代购余款里）'),
            ])
            r['ok'] = 1 if (r['bv'] and not red(r['tip'])) else 0
            if (not r['ok']) or st == '取消' or r['d_u'] < self.open:
                r['incf'] = 0
            elif r['mc'] == 1:
                r['incf'] = fee if isnum(fee) else xr(r['tc'] * r['fr_u'])
            else:
                r['incf'] = xr(price - r['tc']) if isnum(price) else 0
            r['incn'] = 0 if r['incf'] == 0 else xr(r['incf'] / (1 + N(r['rate_u'])))
            r['inct'] = xr(r['incf'] - r['incn'])
            r['ikey'] = r['d_u'] * SKM + OFF_ORDER + i if (r['ok'] and r['incf'] != 0) else 0

    def order_cost(self, i, d):
        return sum(c['amt_u'] for c in self.cg if c['dg_i'] == i and c['ok'] and c['date_u'] <= d)

    def order_inc(self, r, d):
        return r['incf'] if 0 < r['d_u'] <= d else 0

    # ---------------------------------------------------------------- 销售
    def sales(self):
        self.xs = []
        for i, r0 in enumerate(self.d['xs'], 1):
            r = dict(r0)
            r['i'] = i
            du = ser(r['date']) if isdate(r.get('date')) else 0
            r['date_u'] = du
            r['cus_i'] = self.pidx('kh', r.get('cus'))
            r['prod_i'] = self.midx(r.get('model'))
            p = self.sp[r['prod_i'] - 1] if r['prod_i'] else None
            used = tx(r.get('cus')) != '' or tx(r.get('model')) != ''
            r['name_v'] = r['name'] if 'name' in r else (p['name'] if p else '')
            r['price_v'] = r['price'] if 'price' in r else (p['pr_u'] if p else '')
            qty = r.get('qty')
            r['amt_v'] = r['amt'] if 'amt' in r else (xr(qty * r['price_v']) if isnum(qty) and isnum(r['price_v']) else '')
            r['rate_v'] = r['rate'] if 'rate' in r else ((self.zsl if self.gen == 0 else self.rate0) if used else '')
            r['rate_u'] = rate_of(r['rate_v'])
            r['amt_u'] = r['amt_v'] if isnum(r['amt_v']) else 0
            nd = tx(r.get('need'))
            r['need_u'] = 1 if nd == '是' else 0 if nd == '否' else (self.kh[r['cus_i'] - 1]['need_u'] if r['cus_i'] else 0)
            md, qn, an = tx(r.get('model')), isnum(qty), isnum(r['amt_v'])
            empty = (r.get('date') is None and tx(r.get('no')) == '' and tx(r.get('cus')) == '' and md == '' and not qn and not an
                     and nd == '')
            r['tip'] = '' if empty else chain(datechk(r.get('date'), du, '没填日期', '（开账以前的，不算：开账那天的欠款填在【客户】期初）', self.open) + [
                (tx(r.get('cus')) == '', '客户没填'),
                (r['cus_i'] == 0, '客户不在【客户】表'),
                (md != '' and r['prod_i'] == 0, '型号不在【商品】表（先加上；替客户代购的记【代购单】）'),
                (md != '' and not qn, '有型号要填数量'),
                (md == '' and qn, '填了数量要填型号（只记金额的行，数量、单价空着）'),
                (md != '' and not an, '没有金额（填单价或者金额）'),
                (md == '' and N(r['amt_v']) == 0, '没填金额'),
                (not isnum(r['rate_u']), '税率要填数字（13% 这样）'),
                (nd != '' and nd not in ('是', '否'), '要发票填 是 或 否'),
                (qn and isnum(r['price_v']) and an and abs(N(r['amt_v']) - xr(N(qty) * N(r['price_v']))) > 0.05,
                 '注意：金额≠数量×单价（金额是手填的？）'),
                (r['prod_i'] > 0 and qn and N(qty) == 0, '注意：数量是 0（不动库存，金额算营业收入）'),
                (N(qty) < 0, '（客户退货：按当时的平均成本退回库存）'),
                (md == '', '（只记金额：不动库存，算营业收入）'),
            ])
            r['ok'] = 1 if (du >= self.open and not red(r['tip'])) else 0
            r['mv'] = 1 if (r['ok'] and r['prod_i'] > 0 and N(qty) != 0) else 0
            r['key'] = du * KEYMUL + 3 * ORDMUL + i if r['mv'] else None
            r['skey'] = du * SKM + i if r['ok'] else 0
            r['net'] = xr(r['amt_u'] / (1 + N(r['rate_u']))) if r['ok'] else ''
            r['tax'] = xr(r['amt_u'] - r['net']) if r['ok'] else ''
            r['qty_n'] = N(qty)
            self.xs.append(r)

    # ---------------------------------------------------------------- 库存调整
    def stock_adjust(self):
        self.tz = []
        for i, r0 in enumerate(self.d['tz'], 1):
            r = dict(r0)
            r['i'] = i
            du = ser(r['date']) if isdate(r.get('date')) else 0
            r['date_u'] = du
            r['tc'] = code_of(r.get('typ'), TZ_TYPES)
            r['prod_i'] = self.midx(r.get('model'))
            qty, amt = r.get('qty'), r.get('amt')
            qn = isnum(qty)
            empty = r.get('date') is None and tx(r.get('typ')) == '' and tx(r.get('model')) == '' and qty is None and amt is None
            tc = r['tc']
            r['tip'] = '' if empty else chain(datechk(r.get('date'), du, '没填日期', '（开账以前的，不算：开账那天的库存填在【商品】期初）', self.open) + [
                (tx(r.get('typ')) == '', '类型没选（盘点、损坏报废、其他入库、其他出库）'),
                (tc == 0, '类型只选 盘点、损坏报废、其他入库、其他出库'),
                (tx(r.get('model')) == '', '型号没填'),
                (r['prod_i'] == 0, '型号不在【商品】表'),
                (tc == 1 and not qn, '实盘数量没填（盘出来是 0 就填 0）'),
                (not qn, '数量没填'),
                (tc == 1 and N(qty) < 0, '实盘数量不能是负数'),
                (tc != 1 and N(qty) <= 0, '数量填正数（损坏报废、出入库都填正数）'),
                (tc == 3 and amt is not None and not isnum(amt), '金额要填数字'),
                (tc == 3 and N(amt) < 0, '金额不能是负数'),
                (tc != 3 and amt is not None, '注意：金额只有其他入库才用（这一行按平均成本算）'),
            ])
            r['ok'] = 1 if (du >= self.open and not red(r['tip'])) else 0
            r['cq'] = qty if (r['ok'] and tc == 1) else 0
            r['isck'] = 1 if (r['ok'] and tc == 1) else 0
            r['key'] = du * KEYMUL + TZ_ORDER[tc] * ORDMUL + i if r['ok'] else None
            r['dqn'] = 0 if not r['ok'] else (-qty if tc in (2, 4) else qty if tc == 3 else 0)
            r['amt_u'] = amt if (tc == 3 and isnum(amt)) else ''
            self.tz.append(r)
        for r in self.tz:
            if not r['isck']:
                r['book'] = r['diff'] = ''
                r['dq'] = r['dqn']
                continue
            p, k = r['prod_i'], r['key']
            prev = [o['key'] for o in self.tz if o['isck'] and o['prod_i'] == p and o['key'] < k]
            lo = max(prev) if prev else 0
            base = sum(o['cq'] for o in self.tz if o['key'] == lo) if lo else self.sp[p - 1]['q0']
            moves = (sum(c['qty_n'] for c in self.cg if c['prod_i'] == p and c['mv'] and lo < c['key'] < k)
                     - sum(c['qty_n'] for c in self.xs if c['prod_i'] == p and c['mv'] and lo < c['key'] < k)
                     + sum(o['dqn'] for o in self.tz if o['prod_i'] == p and o['key'] is not None and lo < o['key'] < k))
            r['book'] = xr(base + moves, 4)
            r['diff'] = xr(r['cq'] - r['book'], 4)
            r['dq'] = r['diff']

    # ---------------------------------------------------------------- 资金台帐
    def cash(self):
        self.zj = []
        defaults = {'peer': '内部转账', 'cus': '收货款', 'sup': '付货款', 'oth': '其他往来'}
        for i, r0 in enumerate(self.d['zj'], 1):
            r = dict(r0)
            r['i'] = i
            r['row'] = R0 + i - 1
            du = ser(r['date']) if isdate(r.get('date')) else 0
            r['date_u'] = du
            if 'cat' in r:
                r['cat_v'] = r['cat']
            else:
                r['cat_v'] = next((defaults[k] for k in ('peer', 'cus', 'sup', 'oth') if tx(r.get(k))), '')
            ac = tx(r.get('acct'))
            r['acct_i'] = (1 if self.acc_names and self.acc_names[0] else 0) if ac == '' else first_pos(self.acc_names, ac)
            r['cus_i'] = self.pidx('kh', r.get('cus'))
            r['sup_i'] = self.pidx('gy', r.get('sup'))
            r['oth_i'] = self.pidx('ot', r.get('oth'))
            r['np'] = sum(1 for k in ('cus', 'sup', 'oth') if tx(r.get(k)))
            r['pt'] = 1 if tx(r.get('cus')) else 2 if tx(r.get('sup')) else 3 if tx(r.get('oth')) else 0
            r['pi'] = {1: r['cus_i'], 2: r['sup_i'], 3: r['oth_i']}.get(r['pt'], 0)
            r['cat_i'] = self.pidx('cat', r['cat_v'])
            cat = self.cats[r['cat_i'] - 1] if r['cat_i'] else None
            r['ct'] = cat['t'] if cat else 0
            r['item'] = cat['item'] if cat else 0
            pi = first_pos(self.acc_names, tx(r.get('peer'))) if tx(r.get('peer')) else 0
            r['peer_i'] = 0 if pi == r['acct_i'] else pi
            inc, out = r.get('inc'), r.get('out')
            r['ok'] = 1 if (du >= self.open and r['acct_i'] > 0 and (N(inc) != 0 or N(out) != 0) and (N(inc) == 0 or N(out) == 0)) else 0
            r['net'] = N(inc) - N(out) if r['ok'] else 0
            ct, np_ = r['ct'], r['np']
            if not r['ok']:
                cls = 0
            elif r['peer_i'] > 0:
                cls = 10
            elif ct == 1 and np_ == 1 and r['cus_i'] > 0:
                cls = 1
            elif ct == 2 and np_ == 1 and r['sup_i'] > 0:
                cls = 2
            elif ct == 3 and np_ == 1 and r['cus_i'] > 0:
                cls = 3
            elif ct == 4 and np_ == 1 and r['pi'] > 0:
                cls = 4
            elif 5 <= ct <= 9:
                cls = ct
            else:
                cls = 0
            r['cls'] = cls
            r['recv'] = r['net'] if cls == 1 else 0
            r['paid'] = -r['net'] if cls == 2 else 0
            r['dgk'] = r['net'] if cls == 3 else 0
            r['wl'] = -r['net'] if cls == 4 else 0
            r['plc'] = r['item'] if cls in (7, 8) else 0
            r['plv'] = -r['net'] if cls in (7, 8) else 0
            r['zs'] = 1 if cls in (1, 2) else 2 if cls == 3 else 3 if cls == 4 else 0
            r['zkey'] = du * SKM + OFF_CASH + i if r['zs'] else 0
            g, h, o, j = tx(r.get('cus')), tx(r.get('sup')), tx(r.get('oth')), tx(r.get('peer'))
            empty = (r.get('date') is None and ac == '' and tx(r.get('memo')) == '' and inc is None and out is None and g == '' and h == ''
                     and o == '' and j == '')
            r['tip'] = '' if empty else chain(datechk(r.get('date'), du, '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）',
                                                       self.open) + [
                (ac != '' and r['acct_i'] == 0, '账户不在【基础资料】的账户表'),
                (r['acct_i'] == 0, '【基础资料】还没有账户'),
                ((inc is not None and not isnum(inc)) or (out is not None and not isnum(out)), '金额要填数字'),
                (N(inc) != 0 and N(out) != 0, '一行只填收入或支出一边'),
                (N(inc) == 0 and N(out) == 0, '没填金额'),
                (j != '' and r['peer_i'] == 0, '对方账户不对（不在账户表，或者跟本账户一样）'),
                (tx(r['cat_v']) == '', '收支类别没选（工资、房租、运费、税费…从下拉选）'),
                (r['cat_i'] == 0, '收支类别不在【基础资料】的收支类别表'),
                (ct == 10 and r['peer_i'] == 0, '内部转账要选对方账户'),
                (r['peer_i'] > 0 and ct != 10, '填了对方账户的，收支类别要选内部转账'),
                (np_ > 1, '客户、供应商、其他单位只填一个'),
                (g != '' and r['cus_i'] == 0, '客户不在【客户】表'),
                (h != '' and r['sup_i'] == 0, '供应商不在【供应商】表'),
                (o != '' and r['oth_i'] == 0, '其他单位不在【基础资料】的其他往来单位表'),
                (ct == 1 and g == '', '收货款要填客户'),
                (ct == 2 and h == '', '付货款要填供应商'),
                (ct == 3 and g == '', '代购款要填客户（谁的代购款）'),
                (ct == 4 and np_ == 0, '往来款要填对方（客户、供应商或其他单位）'),
                (ct == 10 and np_ > 0, '注意：内部转账不用填单位'),
                (5 <= ct <= 9 and np_ > 0, '注意：这个类别不记在单位的账上（要记的话类别选收货款、付货款、代购款或往来款）'),
                (cls == 1 and r['net'] < 0, '（退给客户的货款：应收加回去）'),
                (cls == 2 and r['net'] > 0, '（供应商退回的钱：应付加回去）'),
                (cls == 3 and r['net'] < 0, '（退还客户的代购余款）'),
            ])
            self.zj.append(r)
        for r in self.zj:
            if not r['ok']:
                r['bal'] = ''
                continue
            a = r['acct_i']
            upto = [o for o in self.zj if o['i'] <= r['i']]
            r['bal'] = xr(self.acc[a - 1]['open'] + sum(o['net'] for o in upto if o['acct_i'] == a)
                          - sum(o['net'] for o in upto if o['peer_i'] == a))

    # ---------------------------------------------------------------- 往来调整
    def adjust(self):
        self.wt = []
        for i, r0 in enumerate(self.d['wt'], 1):
            r = dict(r0)
            r['i'] = i
            du = ser(r['date']) if isdate(r.get('date')) else 0
            r['date_u'] = du
            r['tc'] = code_of(r.get('typ'), WT_TYPES)
            r['cus_i'] = self.pidx('kh', r.get('cus'))
            r['sup_i'] = self.pidx('gy', r.get('sup'))
            r['oth_i'] = self.pidx('ot', r.get('oth'))
            r['np'] = sum(1 for k in ('cus', 'sup', 'oth') if tx(r.get(k)))
            r['pt'] = 1 if tx(r.get('cus')) else 2 if tx(r.get('sup')) else 3 if tx(r.get('oth')) else 0
            r['pi'] = {1: r['cus_i'], 2: r['sup_i'], 3: r['oth_i']}.get(r['pt'], 0)
            g, h, o = tx(r.get('cus')), tx(r.get('sup')), tx(r.get('oth'))
            amt, tc, pt = r.get('amt'), r['tc'], r['pt']
            empty = r.get('date') is None and g == '' and h == '' and o == '' and tx(r.get('typ')) == '' and amt is None
            r['tip'] = '' if empty else chain(datechk(r.get('date'), du, '没填日期', '（开账以前的，不算：开账那天的数填在客户、供应商的期初）', self.open) + [
                (tx(r.get('typ')) == '', '调整类型没选'),
                (tc == 0, '调整类型只选 代购余款抵货款、货款转代购款、往来款抵货款、坏账核销、往来款核销'),
                (r['np'] == 0, '没填单位（客户、供应商或其他单位填一个）'),
                (r['np'] > 1, '客户、供应商、其他单位只填一个'),
                (g != '' and r['cus_i'] == 0, '客户不在【客户】表'),
                (h != '' and r['sup_i'] == 0, '供应商不在【供应商】表'),
                (o != '' and r['oth_i'] == 0, '其他单位不在【基础资料】的其他往来单位表'),
                (tc in (1, 2, 4) and pt != 1, '这个调整类型只用于客户'),
                (tc == 3 and pt == 3, '往来款抵货款只用于客户、供应商'),
                (amt is not None and not isnum(amt), '金额要填数字'),
                (N(amt) == 0, '没填金额'),
                (N(amt) < 0, '注意：金额是负数（反方向调整）'),
            ])
            r['ok'] = 1 if (du >= self.open and not red(r['tip'])) else 0
            X = N(amt) if r['ok'] else 0
            on = (not r['ok']) or tc == 0
            r['d_ar'] = 0 if (on or pt != 1) else {1: -X, 2: X, 3: -X, 4: -X, 5: 0}[tc]
            r['d_dg'] = 0 if (on or pt != 1) else {1: -X, 2: X}.get(tc, 0)
            r['d_ap'] = 0 if (on or pt != 2) else (-X if tc == 3 else 0)
            r['d_wl'] = 0 if on else ((X if pt == 1 else -X if pt == 2 else 0) if tc == 3 else -X if tc == 5 else 0)
            r['d_pl'] = 0 if on else (X if tc in (4, 5) else 0)
            r['f_ar'] = 1 if (r['ok'] and pt == 1 and 1 <= tc <= 4) else 0
            r['f_dg'] = 1 if (r['ok'] and pt == 1 and tc in (1, 2)) else 0
            r['f_ap'] = 1 if (r['ok'] and pt == 2 and tc == 3) else 0
            r['f_wl'] = 1 if (r['ok'] and tc in (3, 5)) else 0
            r['wkey'] = du * SKM + OFF_ADJ + i if r['ok'] else 0
            self.wt.append(r)

    # ---------------------------------------------------------------- 发票
    def invoices(self):
        self.xx = self.inv_rows(self.d['xx'], 1)
        self.jx = self.inv_rows(self.d['jx'], 2)

    def inv_rows(self, rows, side):
        out = []
        pos = dict(FP_DEFAULT)
        seen = []
        plist = self.kh if side == 1 else self.gy
        names = [p['name'] for p in plist]
        nms = [p['nm_u'] for p in plist]
        for i, r0 in enumerate(rows):
            r = dict(r0)
            cells = (list(r['cells']) + [None] * 27)[:27]
            vals = [tx(c) for c in cells]
            r['is_hdr'] = 1 if ('开票日期' in vals and ('金额' in vals or '价税合计' in vals)) else 0
            if r['is_hdr']:
                for k, lst in FP_NAMES.items():
                    pos[k] = 0
                    for nm_ in lst:
                        if nm_ in vals:
                            pos[k] = vals.index(nm_) + 1
                            break
            v = lambda k: cells[pos[k] - 1] if pos[k] else None
            hdr = r['is_hdr']
            raw = '' if hdr else (tx(v('no')) if tx(v('no')) else tx(tx(v('code')) + tx(v('no2'))))
            r['no'] = '#' + raw if raw else ''
            r['other'] = '' if hdr else tx(v('buy' if side == 1 else 'sell'))
            r['status'] = '' if hdr else tx(v('status'))
            r['goods'] = '' if hdr else tx(v('goods'))
            r['rtxt'] = '' if hdr else tx(v('rate'))
            r['fmt'] = '明细' if pos['goods'] else '基础'
            r['data'] = 1 if (not hdr and r['no'] and (numv(v('amt')) != 0 or numv(v('tax')) != 0 or numv(v('total')) != 0)) else 0
            if r['data']:
                r['amt'] = numv(v('amt'))
                r['tax'] = numv(v('tax'))
                r['date_u'] = datev(v('date'))
                r['total'] = numv(v('total')) if pos['total'] else r['amt'] + r['tax']
                r['dkey'] = f"{r['no']}|{r['goods']}|{xr(r['amt']):.2f}|{xr(r['tax']):.2f}"
            else:
                r['amt'] = r['tax'] = r['total'] = r['date_u'] = r['dkey'] = ''
            r['dup'] = 1 if (r['dkey'] and r['dkey'] in seen) else 0
            seen.append(r['dkey'])
            r['void'] = 1 if '作废' in r['status'] else 0
            out.append(r)
        for j, r in enumerate(out):
            r['basic'] = 1 if (r['fmt'] == '明细' and any(o['no'] == r['no'] and o['fmt'] == '基础' and o['data'] for o in out)) else 0
            r['use'] = 1 if (r['data'] and isnum(r['date_u']) and r['date_u'] >= self.open and not r['void'] and not r['dup']
                             and not r['basic']) else 0
            pick = tx(r.get('pick'))
            if not r['data']:
                r['party_i'] = 0
            elif pick:
                r['party_i'] = first_pos(names, pick)
            elif r['other'] == '':
                r['party_i'] = 0
            else:
                r['party_i'] = first_pos(nms, r['other']) or first_pos(names, r['other'])
                if not r['party_i']:
                    hit = [k for k, nme in enumerate(names, 1) if len(nme) >= 2 and search(nme, r['other'])]
                    r['party_i'] = hit[-1] if hit else 0
            if not r['data']:
                r['rate_u'] = ''
            else:
                rv = rate_of(r['rtxt'])
                r['rate_u'] = rv if rv != '' else ('' if N(r['amt']) == 0 else xr(N(r['tax']) / N(r['amt']), 3))
            ru = r['rate_u']
            r['rb'] = 7 if ru == '' else next((k for k, rv in enumerate(RATES, 1) if xr(ru, 2) == rv), 7)
            party = plist[max(1, r['party_i']) - 1]
            no_want = (party['need_u'] == 0) if side == 1 else (party['need_u'] == '无票')
            r['tip'] = '（表头）' if r['is_hdr'] else '' if not r['data'] else chain([
                (not isnum(r['date_u']), '开票日期认不出来（这行不算）'),
                (r['date_u'] < self.open, '（开账以前开的票，不算：开账那天还没' + ('开的票填在【客户】期初未开票）' if side == 1 else
                                                                           '来的票填在【供应商】期初未收票）')),
                (r['void'], '（作废的票，不算）'),
                (r['dup'], '（重复贴的，不算）'),
                (r['basic'], '（这张票的基础信息已经贴了，明细不重复算）'),
                (pick != '' and r['party_i'] == 0, f'手选的{"客户" if side == 1 else "供应商"}不在【{"客户" if side == 1 else "供应商"}】表'),
                (r['party_i'] == 0, f'{"购方" if side == 1 else "销方"}名称对不上{"客户" if side == 1 else "供应商"}：在「对应'
                                    f'{"客户" if side == 1 else "供应商"}」手选，或者在【{"客户" if side == 1 else "供应商"}】表填开票名称'),
                (no_want, '注意：这家在【客户】表设的是不要发票' if side == 1 else '注意：这家在【供应商】表设的是无票'),
                (abs(N(r['amt']) + N(r['tax']) - N(r['total'])) > 0.05, '注意：金额＋税额≠价税合计'),
            ])
        for j, r in enumerate(out):
            r['first'] = 1 if (r['use'] and not any(o['no'] == r['no'] and o['use'] for o in out[:j])) else 0
        return out

    # ---------------------------------------------------------------- moving weighted average (库存流水)
    def ledger(self):
        for p in self.sp:
            mvp = [c for c in self.cg if c['mv'] and c['prod_i'] == p['i']]
            sq = sum(c['qty_n'] for c in mvp)
            if isnum(p['cost']) and p['cost'] > 0:
                p['fb'] = p['cost']
            elif sq > 0:
                p['fb'] = sum(c['net'] for c in mvp) / sq
            elif p['q0'] > 0:
                p['fb'] = p['v0'] / p['q0']
            else:
                p['fb'] = 0
        slots = []
        for c in self.cg:
            if c['mv']:
                slots.append(dict(src=1, srow=c['i'], key=c['key'], kk=c['prod_i'], pi=c['sup_i'], dq=c['qty_n'],
                                  tc=1 if c['qty_n'] >= 0 else 2, inv=c['net'], byavg=0, date=c['date_u'], row=c))
        for c in self.xs:
            if c['mv']:
                slots.append(dict(src=2, srow=c['i'], key=c['key'], kk=c['prod_i'], pi=c['cus_i'], dq=-c['qty_n'],
                                  tc=3 if -c['qty_n'] <= 0 else 4, inv=0, byavg=1, date=c['date_u'], row=c))
        for c in self.tz:
            if c['ok'] and c['dq'] != 0:
                slots.append(dict(src=3, srow=c['i'], key=c['key'], kk=c['prod_i'], pi=0, dq=c['dq'], tc={1: 5, 2: 6, 3: 7, 4: 8}[c['tc']],
                                  inv=N(c['amt_u']), byavg=0 if (c['tc'] == 3 and isnum(c['amt_u'])) else 1, date=c['date_u'], row=c))
        slots.sort(key=lambda s_: s_['key'])
        sums = {}
        for s_ in slots:
            p = self.sp[s_['kk'] - 1]
            dq_sum, dv_sum = sums.get(s_['kk'], (0.0, 0.0))
            qb = p['q0'] + dq_sum
            vb = p['v0'] + dv_sum
            good = qb > LOW and vb >= 0
            s_['qb'], s_['vb'] = qb, vb
            if s_['byavg']:
                uc = vb / qb if good else p['fb']
                s_['fb'] = 0 if good else 1
                if s_['dq'] < 0 and qb > LOW and abs(qb + s_['dq']) < LOW:
                    dv = -vb
                else:
                    dv = xr(s_['dq'] * uc, 2)
            else:
                s_['fb'] = 0
                dv = s_['inv']
            s_['dv'] = dv
            s_['qa'] = qb + s_['dq']
            s_['va'] = vb + dv
            sums[s_['kk']] = (dq_sum + s_['dq'], dv_sum + dv)
            if s_['src'] == 2:
                s_['row']['cost_out'] = -dv
        self.ls = slots

    # ---------------------------------------------------------------- balances by party (as of a day)
    def ar(self, i, d, lo=None):
        """customer i's 货款: (sales, receipts, adjustments) with date in (lo, d]"""
        inr = lambda x: x <= d and (lo is None or x > lo)
        bill = sum(x['amt_u'] for x in self.xs if x['cus_i'] == i and x['ok'] and inr(x['date_u']))
        cash = sum(z['recv'] for z in self.zj if z['cus_i'] == i and inr(z['date_u']))
        adj = sum(w['d_ar'] for w in self.wt if w['pt'] == 1 and w['pi'] == i and inr(w['date_u']))
        return bill, cash, adj

    def ar_bal(self, i, d):
        b, c, a = self.ar(i, d)
        return xr(self.kh[i - 1]['open'] + b - c + a)

    def ap(self, i, d, lo=None):
        inr = lambda x: x <= d and (lo is None or x > lo)
        bill = sum(x['amt_u'] for x in self.cg if x['sup_i'] == i and x['ok'] and inr(x['date_u']))
        cash = sum(z['paid'] for z in self.zj if z['sup_i'] == i and inr(z['date_u']))
        adj = sum(w['d_ap'] for w in self.wt if w['pt'] == 2 and w['pi'] == i and inr(w['date_u']))
        return bill, cash, adj

    def ap_bal(self, i, d):
        b, c, a = self.ap(i, d)
        return xr(self.gy[i - 1]['open'] + b - c + a)

    def pool(self, i, d):
        return xr(self.kh[i - 1]['dg0'] + sum(z['dgk'] for z in self.zj if z['cus_i'] == i and z['date_u'] <= d)
                  + sum(w['d_dg'] for w in self.wt if w['pt'] == 1 and w['pi'] == i and w['date_u'] <= d))

    def spent(self, i, d):
        return xr(sum(c['amt_u'] for c in self.cg if c['dcus'] == i and c['ok'] and c['date_u'] <= d)
                  + sum(o['incf'] for o in self.dg if o['cus_i'] == i and 0 < o['d_u'] <= d))

    def dg_bal(self, i, d):
        return xr(self.pool(i, d) - self.spent(i, d))

    def wl_bal(self, pt, j, d, open_):
        return xr(open_ + sum(z['wl'] for z in self.zj if z['pt'] == pt and z['pi'] == j and z['date_u'] <= d)
                  + sum(w['d_wl'] for w in self.wt if w['pt'] == pt and w['pi'] == j and w['date_u'] <= d))

    def need_kh(self, i, d):
        return (sum(x['amt_u'] for x in self.xs if x['cus_i'] == i and x['ok'] and x['need_u'] == 1 and x['date_u'] <= d)
                + sum(c['amt_u'] for c in self.cg if c['dcus'] == i and c['dneed'] == 1 and c['date_u'] <= d)
                + sum(o['incf'] for o in self.dg if o['cus_i'] == i and o['need_u'] == 1 and 0 < o['d_u'] <= d))

    def need_gy(self, i, d):
        return sum(c['amt_u'] for c in self.cg if c['sup_i'] == i and c['need'] == 1 and c['date_u'] <= d)

    def inv_of(self, side, i, d, lo=None):
        lst = self.xx if side == 1 else self.jx
        return sum(v['total'] for v in lst if v['party_i'] == i and v['use'] and v['date_u'] <= d and (lo is None or v['date_u'] > lo))

    # ---------------------------------------------------------------- entry book auto columns of the masters (as of 截止日期)
    def entry_parties(self):
        a = self.asof
        for p in self.kh:
            i = p['i']
            if not p['name']:
                continue
            b, c, adj = self.ar(i, a)
            p['bal'] = xr(p['open'] + b - c + adj)
            due_b, _, _ = self.ar(i, a - p['term_u'])
            p['od'] = xr(max(0, (p['open'] if self.open - 1 + p['term_u'] <= a else 0) + due_b - (c - adj)))
            p['pool'] = self.pool(i, a)
            p['dg'] = xr(p['pool'] - sum(x['amt_u'] for x in self.cg if x['dcus'] == i and x['ok'] and x['date_u'] <= a)
                         - sum(o['incf'] for o in self.dg if o['cus_i'] == i and 0 < o['d_u'] <= a))
            p['wl'] = self.wl_bal(1, i, a, p['wl0'])
            p['ninv'] = xr(p['inv0'] + self.need_kh(i, a) - self.inv_of(1, i, a))
        for p in self.gy:
            i = p['i']
            if not p['name']:
                continue
            b, c, adj = self.ap(i, a)
            p['bal'] = xr(p['open'] + b - c + adj)
            due_b, _, _ = self.ap(i, a - p['term_u'])
            p['od'] = xr(max(0, (p['open'] if self.open - 1 + p['term_u'] <= a else 0) + due_b - (c - adj)))
            p['wl'] = self.wl_bal(2, i, a, p['wl0'])
            p['ninv'] = xr(p['inv0'] + self.need_gy(i, a) - self.inv_of(2, i, a))
        for j, o in enumerate(self.ot, 1):
            o['bal'] = self.wl_bal(3, j, a, o['open'])
        for k, acc in enumerate(self.acc, 1):
            acc['bal'] = xr(acc['open'] + sum(z['net'] for z in self.zj if z['acct_i'] == k and z['date_u'] <= a)
                            - sum(z['net'] for z in self.zj if z['peer_i'] == k and z['date_u'] <= a))
        for p in self.sp:
            i = p['i']
            p['stock'] = xr(p['q0'] + sum(c['qty_n'] for c in self.cg if c['prod_i'] == i and c['mv'] and c['date_u'] <= a)
                            - sum(c['qty_n'] for c in self.xs if c['prod_i'] == i and c['mv'] and c['date_u'] <= a)
                            + sum(c['dq'] for c in self.tz if c['prod_i'] == i and c['ok'] and c['date_u'] <= a), 4)
            ks = [c for c in self.cg if c['prod_i'] == i and c['mv'] and c['qty_n'] > 0 and c['date_u'] <= a]
            last = max(ks, key=lambda c: c['key']) if ks else None
            p['lastp'] = xr(last['amt_u'] / last['qty_n'], 4) if last else ''
        self.master_tips()
        # 代购单 as of 截止
        prev = {}
        for o in self.dg:
            if not o['ok']:
                o['e'] = None
                continue
            cost = self.order_cost(o['i'], a)
            inc = self.order_inc(o, a)
            chg = xr(cost + inc)
            pv = prev.get(o['cus_i'], 0)
            pool = self.kh[o['cus_i'] - 1]['pool']
            paid = 0 if chg <= 0 else xr(max(0, min(chg, pool - pv)))
            due = xr(chg - paid)
            if o['st'] == '取消':
                state = '已取消'
            elif 0 < o['d_u'] <= a:
                state = '已交付' + ('，待客户补款' if due > 0.005 else '')
            else:
                state = '采购中' if cost != 0 else '还没采购'
            o['e'] = dict(cost=cost, inc=inc, chg=chg, paid=paid, due=due, state=state)
            prev[o['cus_i']] = pv + chg

    # ---------------------------------------------------------------- tips of the master sheets
    def master_tips(self):
        numbad = lambda v: v is not None and not isnum(v)
        keys = [p['key'] for p in self.sp]
        for p, raw in zip(self.sp, T.PRODUCTS):
            price, cost, q0, v0 = raw[5], raw[6], raw[7], raw[8]
            p['tip'] = '' if p['key'] == '' else chain([
                (sum(1 for k in keys if k and eq(k, p['key'])) > 1, '型号重复（只认第一个）'),
                (numbad(price), '参考售价要填数字'),
                (numbad(cost), '参考成本要填数字'),
                (numbad(q0), '期初数量要填数字'),
                (numbad(v0), '期初金额要填数字'),
                (N(q0) != 0 and v0 is None, '注意：有期初数量没填期初金额（成本按 0 算）'),
                (N(q0) == 0 and N(v0) != 0, '注意：期初数量是 0 却有期初金额'),
                (p['stock'] < -0.00005, '注意：当前库存是负数（卖的比买的多：采购漏记了？）'),
                (p['name'] == '', '注意：品名没填'),
            ])
        wild = lambda n: any(ch in n for ch in '*?~')
        note = '注意：名称里有 * ? ~（贴发票按名称对单位时会当通配符，最好改掉，或者填开票名称）'
        for lst, src, who, kinds in ((self.kh, T.CUS, '客户', None), (self.gy, T.SUP, '供应商', KINDS)):
            names = [p['name'] for p in lst]
            nms = [p['nm_u'] for p in lst]
            for p, raw in zip(lst, src):
                n = p['name']
                nd = tx(p['need'])
                if who == '客户':
                    need_bad = (nd != '' and nd not in ('是', '否'), '要发票填 是 或 否（空着＝要）')
                    opens = (raw[4], raw[5], raw[6], raw[7])
                else:
                    need_bad = (nd != '' and nd not in kinds, '默认发票只选 专票、普票、无票（空着＝专票）')
                    opens = (raw[4], raw[5], raw[6])
                term = p['term']
                p['tip'] = '' if n == '' else chain([
                    (sum(1 for x in names if x and eq(x, n)) > 1, '名称重复（只认第一个）'),
                    need_bad,
                    (tx(term) != '' and (not isnum(term) or N(term) < 0), '账期填天数（例如 30）'),
                    (any(numbad(v) for v in opens), '期初要填数字'),
                    (wild(n), note),
                    (p['inv_name'] != '' and sum(1 for x in nms if x and eq(x, p['nm_u'])) > 1, f'注意：开票名称跟别的{who}一样（发票只认第一个）'),
                    (p['inv_name'] == '' and len(n) < 2, '注意：名称只有一个字，发票的全称可能对错（填开票名称就不会）'),
                ])
        for k, acc in enumerate(self.acc):
            acc['tip'] = chain([(sum(1 for x in self.acc_names if eq(x, acc['name'])) > 1, '账户名称重复（台帐只算在第一个）'),
                                (tx(acc['type']) == '', '注意：类型没选')])
        for o in self.ot:
            n = tx(o['name'])
            o['tip'] = chain([(sum(1 for x in self.ot_names if eq(x, n)) > 1, '名称重复（只认第一个）'),
                              (any(eq(x, n) for x in self.kh_names + self.gy_names if x), '注意：客户或供应商里也有这个名称（资金台帐填在哪一栏就算哪一边）')])
