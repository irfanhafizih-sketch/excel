"""Independent model of the entry book: reads what is typed in the (not recalculated) workbook and works out, in Python and without the
formulas, every helper column the report book uses (算、订单序、金额…) and the 问题提示 of every row. tview_wd compares it with LibreOffice.
Rules are written from the 填写说明 / layout notes, not copied from the formulas."""
import datetime as dt
import math
import re
from layout_wd import *

EPOCH = dt.date(1899, 12, 30)
DATE_BAD = '日期不对（要填真的日期，例如 2027-1-8）'
WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'


# ---------------------------------------------------------------- spreadsheet-like helpers
def serial(v):
    if isinstance(v, dt.datetime):
        return (v.date() - EPOCH).days + (v - dt.datetime(v.year, v.month, v.day)).total_seconds() / 86400
    if isinstance(v, dt.date):
        return (v - EPOCH).days
    return v


def isnum(v):
    return isinstance(v, (int, float, dt.date, dt.datetime)) and not isinstance(v, bool)


def N(v):
    return serial(v) if isnum(v) else 0


def fmt_num(x):
    """a number as LibreOffice turns it into text (x&"")"""
    x = serial(x)
    if isinstance(x, float) and x.is_integer():
        x = int(x)
    if isinstance(x, int):
        return str(x)
    s = repr(float(f'{x:.15g}'))
    return s[:-2] if s.endswith('.0') else s


def text(v):
    """v&"" """
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'TRUE' if v else 'FALSE'
    if isnum(v):
        return fmt_num(v)
    return str(v)


def tr(v):
    """TRIM(v&""): outer spaces off, inner runs of spaces made one"""
    return re.sub(' +', ' ', text(v).strip(' '))


def skey(v):
    return '#' + tr(v)


def xround(x, n=2):
    """ROUND like the spreadsheet: half away from zero, on the value as 15 significant digits"""
    x = float(f'{x:.15g}')
    m = 10 ** n
    y = abs(x) * m
    y = float(f'{y:.15g}')
    r = math.floor(y + 0.5)
    return math.copysign(r / m, x) if r else 0.0


def dval(v):
    if isnum(v):
        s = serial(v)
        return int(s) if s >= 36526 else 0
    return 0


def mon(d, open_):
    """月序 of serial d (开账 month = 1)"""
    a = EPOCH + dt.timedelta(days=int(d))
    b = EPOCH + dt.timedelta(days=int(open_))
    return (a.year - b.year) * 12 + a.month - b.month + 1


def numok(*vals):
    return all(tr(v) == '' or isnum(v) for v in vals)


def clean(v):
    return text(v).replace(',', '').replace('¥', '').replace('￥', '').replace('$', '')


def _tonum(s):
    s = s.strip()
    try:
        return float(s)
    except ValueError:
        return None


def num(v):
    if isnum(v):
        return serial(v)
    x = _tonum(clean(v))
    return x if x is not None else 0


def isnumtxt(v):
    return tr(v) == '' or isnum(v) or _tonum(clean(v)) is not None


def datev(v):
    """a date, 20260105, or text 2026-01-05 (time cut off); 0 when not a date"""
    if isnum(v):
        s = serial(v)
        if s >= 100000:
            t = fmt_num(s)
            try:
                return (dt.date(int(t[:4]), int(t[4:6]), int(t[6:8])) - EPOCH).days
            except ValueError:
                return 0
        return 0 if s < 36526 else int(s)
    t = text(v)
    try:
        y, m, d = int(t[:4]), int(t[5:7]), int(t[8:10])
        return (dt.date(y, m, d) - EPOCH).days
    except (ValueError, IndexError):
        return 0


def wild(v):
    t = text(v)
    return any(c in t for c in '*?~')


def rate_of(v):
    if tr(v) == '':
        return ''
    if isnum(v):
        x = serial(v)
    else:
        t = tr(v)
        y = _tonum(t.replace('%', ''))
        if y is None:
            return ''
        x = y / 100 if '%' in text(v) else y
    return x / 100 if x >= 1 else x


def code_of(v, items):
    t = tr(v)
    if t == '':
        return 0
    return items.index(t) + 1 if t in items else -1


def is_red(msg):
    return bool(msg) and not msg.startswith('注意') and not msg.startswith('（')


def first_hit(chain):
    for cond, msg in chain:
        if cond:
            return msg
    return ''


def match(key, keys):
    """MATCH(key, keys, 0): 1-based, case-insensitive text; 0 when not there"""
    k = key.lower() if isinstance(key, str) else key
    for i, x in enumerate(keys, 1):
        if (x.lower() if isinstance(x, str) else x) == k and x != '' :
            return i
    return 0


# ---------------------------------------------------------------- the model
class Entry:
    """rows: what is typed in the entry book (from the openpyxl workbook that was saved for LibreOffice)"""

    def __init__(self, wb):
        self.wb = wb
        self.read_jc()
        self.read_dw()
        self.open = self.set['open']
        if A:
            self.do_xs()
            self.do_cg()
        else:
            self.do_imports()
            self.do_bc()
        self.do_zj()
        self.do_fy()
        self.do_kt()
        self.do_zc()
        self.do_qc()

    # ------------------------------------------------------------ inputs
    def cell(self, sheet, col_, row):
        return self.wb[sheet][f'{col_}{row}'].value

    def is_formula(self, v):
        return isinstance(v, str) and v.startswith('=')

    def rows(self, t, keys):
        out = []
        for r in range(t.r0, t.r1 + 1):
            out.append({k: self.cell(t.sheet, t.c[k], r) for k in keys})
        return out

    def read_jc(self):
        g = lambda col_, r: self.cell(JC, col_, r)
        self.set = {}
        for k, _ in SET_ITEMS:
            self.set[k] = g('B', SET[k])
        self.set['open'] = N(self.set['open'])
        self.shop = [tr(g(JC_SHOP['name'], JC0 + i)) for i in range(N_SHOP)]
        self.shop_raw = [text(g(JC_SHOP['name'], JC0 + i)) for i in range(N_SHOP)]
        self.shop_a1 = [tr(g(JC_SHOP['a1'], JC0 + i)) if B else '' for i in range(N_SHOP)]
        self.shop_a2 = [tr(g(JC_SHOP['a2'], JC0 + i)) if B else '' for i in range(N_SHOP)]
        self.brand = [tr(g(JC_BRAND['name'], JC0 + i)) for i in range(N_BRAND)]
        self.brand_raw = [text(g(JC_BRAND['name'], JC0 + i)) for i in range(N_BRAND)]
        self.brand_a1 = [tr(g(JC_BRAND['a1'], JC0 + i)) if B else '' for i in range(N_BRAND)]
        self.brand_a2 = [tr(g(JC_BRAND['a2'], JC0 + i)) if B else '' for i in range(N_BRAND)]
        self.brand_first = [1 if k and match(k, self.brand) == i + 1 else 0 for i, k in enumerate(self.brand)]
        self.brand_open = [N(g(JC_BRAND['open'], JC0 + i)) if self.brand_first[i] else 0 for i in range(N_BRAND)]
        self.brand_rate = [N(rate_of(g(JC_BRAND['rate'], JC0 + i))) for i in range(N_BRAND)]
        self.acc = [tr(g(JC_ACC['name'], JC0 + i)) for i in range(N_ACC)]
        self.acc_raw = [text(g(JC_ACC['name'], JC0 + i)) for i in range(N_ACC)]
        self.acc_first = [1 if k and match(k, self.acc) == i + 1 else 0 for i, k in enumerate(self.acc)]
        self.acc_type = [code_of(g(JC_ACC['type'], JC0 + i), ACC_TYPES) for i in range(N_ACC)]
        self.acc_open = [N(g(JC_ACC['open'], JC0 + i)) if self.acc_first[i] else 0 for i in range(N_ACC)]
        self.cat = [tr(g(JC_CAT['name'], JC0 + i)) for i in range(N_CAT)]
        self.cat_raw = [text(g(JC_CAT['name'], JC0 + i)) for i in range(N_CAT)]
        self.cat_first = [1 if k and match(k, self.cat) == i + 1 else 0 for i, k in enumerate(self.cat)]
        self.cat_type = [code_of(g(JC_CAT['type'], JC0 + i), CAT_TYPES) for i in range(N_CAT)]
        self.cat_pl = [code_of(g(JC_CAT['pl'], JC0 + i), PL_ITEMS) for i in range(N_CAT)]
        self.other = match(tr(self.set.get('other_brand')), self.brand) if B else 0
        self.jc_tips()

    def jc_tips(self):
        """问题 of 基础资料 ① settings, ② shops, ③ brands, ④ accounts, ⑤ categories"""
        g = lambda col_, r: self.cell(JC, col_, r)
        tips = {}
        for k, _ in SET_ITEMS:
            v = g('B', SET[k])
            if k == 'name':
                m = '没填账套名称' if tr(v) == '' else ''
            elif k == 'open':
                m = ('开账日期要填真的日期' if not isnum(v) else
                     ('注意：开账日期最好是某个月的 1 号' if (EPOCH + dt.timedelta(days=int(serial(v)))).day != 1 else ''))
            elif k == 'other_brand':
                m = ('注意：空着的话，认不出品牌的行都是红字（不算）' if tr(v) == '' else ('' if match(tr(v), self.brand) else '不是③里的品牌'))
            else:
                m = '' if isnum(v) else '要填天数'
            tips[('set', k)] = m
        for i in range(N_SHOP):
            r = JC0 + i
            key = self.shop[i]
            first = key != '' and match(key, self.shop) == i + 1
            chain = [(wild(g(JC_SHOP['name'], r)), WILD_MSG), (key != '' and not first, '店铺名称跟上面重复')]
            if B:
                a1 = self.shop_a1[i]
                keys = [x.lower() for x in self.shop + self.shop_a1 + self.shop_a2]
                dup = keys.count(a1.lower()) if a1 != '' else 0
                chain += [(key == '' and (g(JC_SHOP['a1'], r) is not None or g(JC_SHOP['a2'], r) is not None), '没填店铺名称'),
                          (a1 != '' and dup > 1, '注意：系统里的名称 1 跟别的名称重复（只认上面那个）')]
            tips[('shop', i)] = first_hit(chain)
        for i in range(N_BRAND):
            r = JC0 + i
            key = self.brand[i]
            op, rt = g(JC_BRAND['open'], r), g(JC_BRAND['rate'], r)
            chain = [(wild(g(JC_BRAND['name'], r)), WILD_MSG), (key != '' and not self.brand_first[i], '品牌名称跟上面重复'),
                     (key == '' and (isnum(op) or isnum(rt)), '没填品牌名称'),
                     (not numok(op), '期初库存要填数字'),
                     (tr(rt) != '' and rate_of(rt) == '', '成本率要填数字（例如 60%）'),
                     (N(op) < 0, '注意：期初库存是负数')]
            tips[('brand', i)] = first_hit(chain)
        pk = ACC_TYPES.index('个人卡') + 1
        for i in range(N_ACC):
            r = JC0 + i
            key = self.acc[i]
            ty, sh, op = g(JC_ACC['type'], r), g(JC_ACC['shop'], r), g(JC_ACC['open'], r)
            chain = [(wild(g(JC_ACC['name'], r)), WILD_MSG), (key != '' and not self.acc_first[i], '账户名称跟上面重复'),
                     (key == '' and any(x is not None for x in (ty, sh, op)), '没填账户名称'),
                     (key != '' and self.acc_type[i] <= 0, '类型要从下拉选'),
                     (self.shop_of(sh) < 0, '所属店铺不在②里'),
                     (not numok(op), '期初余额要填数字'),
                     (N(op) < 0 and self.acc_type[i] != pk, '注意：期初余额是负数')]
            tips[('acc', i)] = first_hit(chain)
        exp = [PL_ITEMS.index(x) + 1 for x in PL_EXP]
        inc = [PL_ITEMS.index(x) + 1 for x in PL_INC]
        for i in range(N_CAT):
            r = JC0 + i
            key = self.cat[i]
            ty, pl = self.cat_type[i], self.cat_pl[i]
            chain = [(wild(g(JC_CAT['name'], r)), WILD_MSG), (key != '' and not self.cat_first[i], '类别名称跟上面重复'),
                     (key == '' and (g(JC_CAT['type'], r) is not None or g(JC_CAT['pl'], r) is not None), '没填类别名称'),
                     (key != '' and ty <= 0, '类型要从下拉选'),
                     (ty == T_FY and pl not in exp, '费用要选利润表项目（税金及附加、销售费用、管理费用…）'),
                     (ty == T_QS and pl not in inc, '其他收入要选：其他业务收入、营业外收入或财务费用'),
                     (ty not in (T_FY, T_QS) and tr(g(JC_CAT['pl'], r)) != '', '注意：这个类型不用选利润表项目（不会用到）')]
            tips[('cat', i)] = first_hit(chain)
        self.jc_tip = tips

    def read_dw(self):
        t = DW_T
        self.dw = self.rows(t, ['name', 'type', 'brand'] + (['alias'] if B else []) + ['ap0', 'pre0', 'or0', 'op0'])
        self.dw_key = [tr(r['name']) for r in self.dw]
        self.dw_alias = [tr(r.get('alias')) for r in self.dw]
        for i, r in enumerate(self.dw):
            k = self.dw_key[i]
            r['first'] = 1 if k and match(k, self.dw_key[:i + 1]) == i + 1 else 0
            r['tcode'] = code_of(r['type'], UNIT_TYPES)
            r['bq'] = self.brand_of(r['brand'])
            r['h0'] = N(r['pre0']) - N(r['ap0']) if r['first'] else 0
            r['o0'] = N(r['or0']) - N(r['op0']) if r['first'] else 0
            filled = any(r.get(x) is not None for x in ['type', 'brand'] + (['alias'] if B else []) + ['ap0', 'pre0', 'or0', 'op0'])
            chain = [(wild(r['name']), WILD_MSG),
                     (k != '' and not r['first'], '往来单位名称跟上面重复'),
                     (k == '' and filled, '没填往来单位名称'),
                     (k != '' and r['tcode'] <= 0, '类型要从下拉选（供应商、员工、个人、其他）'),
                     (r['bq'] < 0, '主营品牌不在【基础资料】③里'),
                     (not numok(r['ap0'], r['pre0'], r['or0'], r['op0']), '期初金额要填数字'),
                     (N(r['ap0']) != 0 and N(r['pre0']) != 0, '注意：开账时欠他的和预付的都填了（会互相抵掉）')]
            r['tip'] = first_hit(chain)
            r['err'] = 1 if is_red(r['tip']) else 0

    # ------------------------------------------------------------ lookups (0 blank, −1 not there)
    def shop_of(self, v):
        t = tr(v)
        if t == '':
            return 0
        for keys in ([self.shop] + ([self.shop_a1, self.shop_a2] if B else [])):
            p = match(t, keys)
            if p:
                return p
        return -1

    def brand_of(self, v):
        t = tr(v)
        if t == '':
            return 0
        for keys in ([self.brand] + ([self.brand_a1, self.brand_a2] if B else [])):
            p = match(t, keys)
            if p:
                return p
        return -1

    def acc_of(self, v):
        t = tr(v)
        return 0 if t == '' else (match(t, self.acc) or -1)

    def cat_of(self, v):
        t = tr(v)
        return 0 if t == '' else (match(t, self.cat) or -1)

    def unit_of(self, v, alias=False):
        t = tr(v)
        if t == '':
            return 0
        p = match(t, self.dw_key)
        if not p and alias and B:
            p = match(t, self.dw_alias)
        return p or -1

    def catname(self, tcode):
        for i, c in enumerate(self.cat_type):
            if c == tcode:
                return self.cat_raw[i]
        return ''

    def mon(self, d):
        return mon(d, self.open)

    def order_of(self, v):
        if tr(v) == '':
            return 0
        k = skey(v).lower()
        if A:
            for r in self.xs:
                if r['key'] and r['key'].lower() == k:
                    return r['oq']
            return -1
        for r in self.do:
            if r.get('okk') and r['okk'].lower() == k:
                return r['oq']
        for r in self.bc:
            if r.get('okk') and r['okk'].lower() == k:
                return r['oq']
        return -1

    # ------------------------------------------------------------ a: 销售订单
    def do_xs(self):
        t = XS_T
        rows = self.rows(t, ['d', 'no', 'cust', 'shop', 'brand', 'amt', 'gb', 'cost', 'dd', 'pp', 'pg', 'note'])
        keys = []
        for i, r in enumerate(rows):
            idx = i + 1
            r['du'] = dval(r['d'])
            r['ddu'] = dval(r['dd'])
            r['key'] = '' if tr(r['no']) == '' else skey(r['no'])
            prior = match(r['key'], keys) if r['key'] else 0
            keys.append(r['key'])
            r['frow'] = 0 if not r['key'] else (idx if prior == 0 else prior)
            r['first'] = 1 if r['key'] and r['frow'] == idx else 0
            if not r['key']:
                r['oq'] = 0
            elif r['first']:
                r['oq'] = 1 + max([x['oq'] for x in rows[:i]] or [0])
            else:
                r['oq'] = rows[r['frow'] - 1]['oq']
            r['sq'] = self.shop_of(r['shop'])
            r['bq'] = self.brand_of(r['brand'])
            r['ms'] = 0 if r['du'] == 0 else self.mon(r['du'])
            r['md'] = FAR if r['ddu'] == 0 else self.mon(r['ddu'])
            if self.is_formula(r['cost']):
                if isnum(r['amt']) and r['bq'] > 0:
                    rate = self.brand_rate[max(1, r['bq']) - 1]
                    r['cost'] = xround(N(r['amt']) * rate) if rate > 0 else ''
                else:
                    r['cost'] = ''
            fc = rows[max(1, r['frow']) - 1]['cust']
            fs = rows[max(1, r['frow']) - 1]['sq'] if r['frow'] <= i + 1 else 0
            filled = any(r[k] not in (None, '') for k in ('d', 'no', 'cust', 'shop', 'brand', 'amt', 'dd', 'pp', 'pg'))
            amt, gb, cost = r['amt'], r['gb'], r['cost']
            chain = [(filled and not r['key'], '没填订单号'),
                     (tr(r['d']) != '' and r['du'] == 0, DATE_BAD),
                     (r['key'] and r['du'] == 0, '没填签单日期'),
                     (r['ms'] > N_MON, MON_MSG),
                     (r['key'] and tr(r['cust']) == '', '没填客户'),
                     (r['key'] and not r['first'] and tr(fc).lower() != tr(r['cust']).lower(), '这个订单号前面是别的客户（订单号重复了？）'),
                     (r['key'] and r['sq'] == 0, '没填门店'),
                     (r['sq'] < 0, '门店不在【基础资料】②里'),
                     (r['key'] and r['bq'] == 0, '没填品牌'),
                     (r['bq'] < 0, '品牌不在【基础资料】③里'),
                     (r['key'] and not isnum(amt), '成交金额要填数字'),
                     (not numok(gb, r['pp'], r['pg']), '国补、开账前已收要填数字'),
                     (N(gb) != 0 and (N(gb) * N(amt) < 0 or abs(N(gb)) > abs(N(amt))), '国补金额不对（不能比成交金额大，正负要跟成交金额一样）'),
                     (tr(r['dd']) != '' and r['ddu'] == 0, '交付日期不对（要填真的日期）'),
                     (r['ddu'] > 0 and r['du'] > 0 and r['ddu'] < r['du'], '交付日期比签单日期早'),
                     (r['ddu'] > 0 and r['md'] > N_MON, MON_MSG),
                     (N(amt) < 0 and r['ddu'] == 0, '退货（负数）要填退货那天（交付日期栏）'),
                     (r['ddu'] > 0 and not isnum(cost), '交货了要填销售成本（或在基础资料③填默认成本率）'),
                     (tr(cost) != '' and not isnum(cost), '销售成本要填数字'),
                     ((N(r['pp']) != 0 or N(r['pg']) != 0) and r['du'] >= self.open, '开账以后签的单不用填开账前已收（收款记在资金流水）'),
                     (r['key'] and not r['first'] and r['sq'] > 0 and fs != r['sq'],
                      '注意：门店跟这一单第一行不一样（收款、尾款按第一行的门店；收入按这一行的门店）'),
                     (isnum(cost) and N(cost) * N(amt) < 0, '注意：销售成本跟成交金额一正一负'),
                     (r['ddu'] > 0 and N(amt) > 0 and N(cost) > N(amt), '注意：销售成本比成交金额大（亏本卖）'),
                     (r['ddu'] > 0 and r['ddu'] < self.open, '（开账前交的货：不算本账的收入、成本，只算客户还欠多少）')]
            r['tip'] = first_hit(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            r['ok'] = 1 if r['key'] and not r['err'] else 0
            ok = r['ok']
            r['va'] = N(amt) if ok else 0
            r['vg'] = N(gb) if ok else 0
            r['vc'] = N(cost) if ok and r['ddu'] > 0 else 0
            r['vp'] = N(r['pp']) if ok else 0
            r['vq'] = N(r['pg']) if ok else 0
            r['fk'] = r['oq'] if r['first'] else 0
        self.xs = rows

    def do_cg(self):
        t = CG_T
        rows = self.rows(t, ['d', 'unit', 'brand', 'buy', 'ret', 'no', 'note'])
        for r in rows:
            r['du'] = dval(r['d'])
            r['mi'] = 0 if r['du'] == 0 else self.mon(r['du'])
            r['uq'] = self.unit_of(r['unit'])
            if self.is_formula(r['brand']):
                r['brand'] = text(self.dw[r['uq'] - 1]['brand']) if r['uq'] > 0 else ''
            r['bq'] = self.brand_of(r['brand'])
            filled = any(r[k] not in (None, '') for k in ('d', 'unit', 'buy', 'ret', 'no'))
            nb = [x for x in (r['buy'], r['ret']) if isnum(x)]
            chain = [(tr(r['d']) != '' and r['du'] == 0, DATE_BAD),
                     (filled and r['du'] == 0, '没填入账日期'),
                     (r['du'] > 0 and r['du'] < self.open, '开账以前的进货不用记（算在期初库存、往来单位的期初）'),
                     (r['mi'] > N_MON, MON_MSG),
                     (r['du'] > 0 and r['uq'] == 0, '没填供应商'),
                     (r['uq'] < 0, '供应商不在【往来单位】里'),
                     (r['du'] > 0 and r['bq'] == 0, '没填品牌'),
                     (r['bq'] < 0, '品牌不在【基础资料】③里'),
                     (not numok(r['buy'], r['ret']), '进货、退货金额要填数字'),
                     (N(r['buy']) < 0 or N(r['ret']) < 0, '进货、退货都填正数'),
                     (r['du'] > 0 and not nb, '没填金额'),
                     (r['uq'] > 0 and self.dw[max(1, r['uq']) - 1]['tcode'] != 1, '注意：这个往来单位的类型不是供应商')]
            r['tip'] = first_hit(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            r['ok'] = 1 if r['du'] > 0 and not r['err'] else 0
            r['vb'] = N(r['buy']) if r['ok'] else 0
            r['vr'] = N(r['ret']) if r['ok'] else 0
            r['net'] = r['vb'] - r['vr']
        self.cg = rows

    # ------------------------------------------------------------ b: the import sheets
    def paste_rows(self, s):
        """the pasted block (A..AD) and the inputs typed on the right, row by row"""
        C = IMP_COL[s]
        ws = self.wb[s]
        ins = [k for k, _ in IMP_SPEC[s][0]]
        out = []
        for r in range(R0, R0 + IMP[s]['cap']):
            cells = [ws.cell(r, c).value for c in range(1, PASTE_MISS)]
            cells = [None if (isinstance(v, str) and v == '') else v for v in cells]
            row = dict(cells=cells, inputs={k: ws[f'{C[k]}{r}'].value for k in ins})
            out.append(row)
        return out

    def actual(self, s, k):
        from ebase_wd import DZ_ROW
        return tr(self.cell(DZ, 'E', DZ_ROW[(s, k)]))

    def paste(self, s):
        spec = IMP[s]
        fields = {k: (zh, need, names) for k, zh, need, names, _ in spec['fields']}
        rows = self.paste_rows(s)
        low = lambda v: tr(v).lower()

        def name_count(r, k):
            a = self.actual(s, k)
            cells = [low(v) for v in r['cells'] if v is not None]
            if a:
                return sum(1 for v in cells if v == a.lower())
            return sum(sum(1 for v in cells if v == nm_.lower()) for nm_ in fields[k][2])
        hk = 0
        heads = []
        for i, r in enumerate(rows):
            cnt = sum(1 for v in r['cells'] if v is not None)
            r['cnt'] = cnt
            if cnt == 0:
                r['is_hdr'] = 0
            else:
                r['is_hdr'] = 1 if all(sum(name_count(r, k) for k in grp) > 0 for grp in spec['anchors']) else 0
            hk += r['is_hdr']
            r['hk'] = hk
            if r['is_hdr'] and hk <= N_HDR:
                heads.append(i)
            if r['is_hdr'] or hk == 0 or cnt == 0:
                r['tot'] = 0
            else:
                r['tot'] = 1 if any(low(v) in [w.lower() for w in TOT_WORDS] for v in r['cells'] if v is not None) else 0
            r['data'] = (not r['is_hdr']) and 0 < hk <= N_HDR and not r['tot'] and cnt > 1
        # positions of the fields in each header
        pos = []
        for hi in heads:
            hdr = [low(v) for v in rows[hi]['cells']]
            p = {}
            for k in fields:
                a = self.actual(s, k)
                if a:
                    p[k] = (hdr.index(a.lower()) + 1) if a.lower() in hdr else PASTE_MISS
                else:
                    p[k] = PASTE_MISS
                    for nm_ in fields[k][2]:
                        if nm_.lower() in hdr:
                            p[k] = hdr.index(nm_.lower()) + 1
                            break
            pos.append(p)
        for r in rows:
            k_ = max(1, min(r['hk'], N_HDR))
            r['pos'] = pos[k_ - 1] if len(pos) >= k_ else {k: PASTE_MISS for k in fields}
        return rows

    def v(self, r, k):
        p = r['pos'][k]
        return None if p >= PASTE_MISS else r['cells'][p - 1]

    def t(self, r, k):
        return tr(self.v(r, k))

    def carry(self, rows, key, inkey, date=False):
        prev = ''
        for i, r in enumerate(rows):
            x = r['inputs'].get(inkey)
            if date:
                here = int(N(x)) if isnum(x) else ''
                cond = isnum(x)
            else:
                here = tr(x)
                cond = here != ''
            if i == 0:
                val = here
            else:
                val = here if cond else ('' if r['is_hdr'] else prev)
            r[key] = val
            prev = val

    def dedupe(self, rows):
        """first(r): the first row with this key is in this row's batch"""
        seen = {}
        for r in rows:
            k = r.get('key', '')
            if k == '':
                r['first_ok'] = True
                continue
            kk = k.lower()
            if kk not in seen:
                seen[kk] = r['hk']
            r['first_ok'] = seen[kk] == r['hk']

    def brand_cols(self, r):
        data = r['data']
        r['braw'] = self.t(r, 'brand') if data else ''
        if not data:
            r['bq0'] = 0
        elif r['braw'] != '':
            r['bq0'] = self.brand_of(r['braw'])
        elif self.t(r, 'code') != '':
            p = self.ds_pos(self.v(r, 'code'))
            r['bq0'] = self.ds[p - 1]['bq'] if p > 0 else 0
        else:
            r['bq0'] = 0
        r['bq'] = 0 if not data else (r['bq0'] if r['bq0'] > 0 else (self.other if self.other > 0 else -1))

    def ds_pos(self, code):
        k = skey(code).lower()
        for i, r in enumerate(self.ds, 1):
            if r['ckk'] and r['ckk'].lower() == k:
                return i
        return 0

    def do_imports(self):
        # 导入-商品 first (the others look brands and costs up in it)
        rows = self.paste(DS)
        seen = set()
        for r in rows:
            r['ok0'] = 1 if r['data'] else 0
            r['ckey'] = skey(self.v(r, 'code')) if r['ok0'] and self.t(r, 'code') != '' else ''
            k = r['ckey'].lower()
            r['first'] = 1 if r['ckey'] and k not in seen else 0
            if r['ckey']:
                seen.add(k)
            r['bq0'] = self.brand_of(self.t(r, 'brand')) if r['ok0'] else 0
            r['bq'] = 0 if not r['ckey'] else (r['bq0'] if r['bq0'] > 0 else (self.other if self.other > 0 else -1))
            r['vc'] = num(self.v(r, 'cost')) if r['ok0'] else 0
            r['ok'] = 1 if r['ok0'] and r['ckey'] and r['first'] and r['bq'] > 0 else 0
            r['ckk'] = r['ckey'] if r['ok'] else ''
        self.ds = rows
        # 订单补充 keys are needed by the order sheet (门店) — read them first
        self.bc_raw = self.rows(BC_T, ['no', 'd', 'cust', 'shop', 'adj', 'gb', 'pp', 'pg', 'note'])
        bc_keys = ['' if tr(r['no']) == '' else skey(r['no']) for r in self.bc_raw]
        bc_sq = [self.shop_of(r['shop']) for r in self.bc_raw]
        # 导入-订单
        rows = self.paste(DO)
        self.carry(rows, 'c_shop', 'in_shop')
        for r in rows:
            data = r['data']
            r['du'] = datev(self.v(r, 'date')) if data else 0
            r['key'] = ('|'.join([self.t(r, 'no'), self.t(r, 'code'), fmt_num(num(self.v(r, 'qty'))), fmt_num(num(self.v(r, 'amt'))),
                                  str(r['du'])]) if data else '')
            st = self.t(r, 'st').lower()
            r['void'] = 1 if data and any(w in st for w in ('作废', '取消', '关闭')) else 0
            r['okey'] = skey(self.v(r, 'no')) if data and self.t(r, 'no') != '' else ''
            own = self.shop_of(self.t(r, 'shop')) if self.t(r, 'shop') != '' else (self.shop_of(r['c_shop']) if r['c_shop'] != '' else 0)
            bp = match(r['okey'], bc_keys) if r['okey'] else 0
            r['sq'] = 0 if not r['okey'] else ((bc_sq[bp - 1] if bc_sq[bp - 1] > 0 else own) if bp else own)
            r['ms'] = self.mon(r['du']) if r['du'] > 0 else 0
        self.dedupe(rows)
        okks = []
        n = 0
        for i, r in enumerate(rows):
            r['ok'] = 1 if (r['data'] and r['du'] > 0 and r['okey'] and isnumtxt(self.v(r, 'amt')) and r['first_ok'] and not r['void']
                            and r['sq'] > 0 and r['ms'] <= N_MON) else 0
            r['okk'] = r['okey'] if r['ok'] else ''
            prior = match(r['okk'], okks) if r['okk'] else 0
            okks.append(r['okk'])
            r['ofirst'] = 1 if r['ok'] and prior == 0 else 0
            r['frow'] = 0 if not r['ok'] else (i + 1 if r['ofirst'] else prior)
            n += r['ofirst']
            r['nfirst'] = n
            r['oq'] = 0 if not r['ok'] else (n if r['ofirst'] else rows[r['frow'] - 1]['nfirst'])
            r['va'] = num(self.v(r, 'amt')) if r['ok'] else 0
            r['vg'] = num(self.v(r, 'gb')) if r['ok'] else 0
            r['fk'] = r['oq'] if r['ofirst'] else 0
            r['tip'] = self.tip_do(r)
        self.do = rows
        self.do_n = n
        self.do_bc_keys = bc_keys
        # 订单补充 needs the order sheet; the delivery sheet needs both
        self.do_bc()
        rows = self.paste(DX)
        self.carry(rows, 'c_shop', 'in_shop')
        for r in rows:
            data = r['data']
            r['du'] = datev(self.v(r, 'date')) if data else 0
            r['ret'] = 1 if data and '退' in self.t(r, 'typ') else 0
            r['key'] = ('|'.join([self.t(r, 'no'), self.t(r, 'dno'), str(r['du']), self.t(r, 'code'), fmt_num(num(self.v(r, 'qty'))),
                                  fmt_num(num(self.v(r, 'amt')))]) if data else '')
            if not data:
                r['okey'] = ''
            elif self.t(r, 'no') != '':
                r['okey'] = skey(self.v(r, 'no'))
            elif self.t(r, 'dno') != '':
                r['okey'] = skey(self.v(r, 'dno'))
            else:
                r['okey'] = ''
            pa = match(r['okey'], [x['okk'] for x in self.do]) if r['okey'] else 0
            pb = match(r['okey'], [x['okk'] for x in self.bc]) if r['okey'] else 0
            r['oq'] = 0 if not r['okey'] else (self.do[pa - 1]['oq'] if pa else (self.bc[pb - 1]['oq'] if pb else -1))
            r['osq'] = 0 if r['oq'] <= 0 else (self.do[pa - 1]['sq'] if pa else (self.bc[pb - 1]['sq'] if pb else 0))
            own = self.shop_of(self.t(r, 'shop')) if self.t(r, 'shop') != '' else (self.shop_of(r['c_shop']) if r['c_shop'] != '' else 0)
            r['sq'] = 0 if not data else (own if own != 0 else r['osq'])
            self.brand_cols(r)
            r['md'] = self.mon(r['du']) if r['du'] > 0 else FAR
            r['qty'] = num(self.v(r, 'qty')) if data else 0
            r['cq'] = self.ds_pos(self.v(r, 'code')) if data and self.t(r, 'code') != '' else 0
        self.dedupe(rows)
        for r in rows:
            data = r['data']
            amt = num(self.v(r, 'amt'))
            sgn = -1 if (r['ret'] or amt < 0) else 1
            ref = self.ds[r['cq'] - 1]['vc'] if r['cq'] > 0 else 0
            rate = self.brand_rate[r['bq'] - 1] if r['bq'] > 0 else 0
            if self.t(r, 'cost') != '':
                cost_raw, src = num(self.v(r, 'cost')), '导出成本'
            elif self.t(r, 'ucost') != '':
                cost_raw, src = num(self.v(r, 'ucost')) * abs(r['qty']), '成本单价×数量'
            elif ref > 0 and r['qty'] != 0:
                cost_raw, src = ref * abs(r['qty']), '商品参考成本'
            elif rate > 0:
                cost_raw, src = abs(amt) * rate, '按成本率'
            else:
                cost_raw, src = '', '没有成本'
            r['cost_raw'], r['src'] = cost_raw, src
            r['ok'] = 1 if (data and r['du'] > 0 and r['first_ok'] and r['oq'] > 0 and r['sq'] > 0 and r['bq'] > 0
                            and isnumtxt(self.v(r, 'amt')) and r['md'] <= N_MON) else 0
            r['va'] = sgn * abs(amt) if r['ok'] else 0
            r['vc'] = (0 if cost_raw == '' else sgn * abs(xround(cost_raw))) if r['ok'] else 0
            if r['ok']:
                r['dkey'] = skey(self.v(r, 'dno')) if self.t(r, 'dno') != '' else r['okey'] + '|' + str(r['du'])
            else:
                r['dkey'] = ''
        dk = []
        for r in rows:
            prior = match(r['dkey'], dk) if r['dkey'] else 0
            dk.append(r['dkey'])
            r['dfirst'] = 1 if r['dkey'] and prior == 0 else 0
            r['tip'] = self.tip_dx(r)
        self.dx = rows
        rows = self.paste(DR)
        self.carry(rows, 'c_supp', 'in_supp')
        for r in rows:
            data = r['data']
            r['du'] = datev(self.v(r, 'date')) if data else 0
            r['ret'] = 1 if data and '退' in self.t(r, 'typ') else 0
            r['key'] = ('|'.join([self.t(r, 'dno'), str(r['du']), self.t(r, 'supp'), self.t(r, 'code'), fmt_num(num(self.v(r, 'qty'))),
                                  fmt_num(num(self.v(r, 'amt')))]) if data else '')
            r['stext'] = self.t(r, 'supp') if self.t(r, 'supp') != '' else r['c_supp']
            r['uq'] = max(0, self.unit_of(r['stext'], alias=True)) if data else 0
            self.brand_cols(r)
            r['mi'] = self.mon(r['du']) if r['du'] > 0 else 0
        self.dedupe(rows)
        dk = []
        for r in rows:
            amt = num(self.v(r, 'amt'))
            sgn = -1 if (r['ret'] or amt < 0) else 1
            r['ok'] = 1 if (r['data'] and r['du'] >= self.open and r['mi'] <= N_MON and r['first_ok'] and isnumtxt(self.v(r, 'amt'))
                            and r['bq'] > 0) else 0
            r['va'] = sgn * abs(amt) if r['ok'] else 0
            if r['ok']:
                r['dkey'] = (skey(self.v(r, 'dno')) if self.t(r, 'dno') != '' else '@' + str(r['du'])) + '|' + str(r['uq'])
            else:
                r['dkey'] = ''
            prior = match(r['dkey'], dk) if r['dkey'] else 0
            dk.append(r['dkey'])
            r['dfirst'] = 1 if r['dkey'] and prior == 0 else 0
            r['tip'] = self.tip_dr(r)
        self.dr = rows
        rows = self.paste(DK)
        self.carry(rows, 'c_date', 'in_date', date=True)
        for r in rows:
            data = r['data']
            if data:
                dv_ = datev(self.v(r, 'date'))
                r['du'] = dv_ if dv_ > 0 else int(N(r['c_date']))
            else:
                r['du'] = 0
            r['key'] = ('|'.join([str(r['du']), self.t(r, 'code'), self.t(r, 'brand'), self.t(r, 'wh'), fmt_num(num(self.v(r, 'amt')))])
                        if data else '')
            self.brand_cols(r)
            r['sm'] = self.mon(r['du']) if r['du'] > 0 else 0
        self.dedupe(rows)
        for r in rows:
            r['ok'] = 1 if (r['data'] and r['du'] > 0 and r['first_ok'] and isnumtxt(self.v(r, 'amt')) and r['bq'] > 0
                            and 0 <= r['sm'] <= N_MON) else 0
            r['va'] = num(self.v(r, 'amt')) if r['ok'] else 0
            r['tip'] = self.tip_dk(r)
        self.dk = rows
        for r in self.ds:
            r['tip'] = self.tip_ds(r)

    def head_tips(self, r):
        return [(r['is_hdr'] == 1, '（表头）'),
                (r['hk'] == 0, '（表头以前的行：标题等，不算）'),
                (r['hk'] > N_HDR, f'贴了超过 {N_HDR} 次（{N_HDR} 个表头），这行不算：请换一本新的录入本'),
                (r['tot'] == 1, '（合计、小计行，不算）'),
                (r['cnt'] == 1, '（只有一格：标题、说明行，不算）')]

    def tip_of(self, r, chain):
        if r['cnt'] == 0:
            return ''
        return first_hit(self.head_tips(r) + chain)

    def tip_ds(self, r):
        return self.tip_of(r, [
            (r['ok0'] and r['ckey'] == '', '没有商品编码'),
            (r['ckey'] != '' and not r['first'], '（重复：上面已经有这个编码，只认上面那一行）'),
            (r['ckey'] != '' and r['bq'] < 0, '品牌认不出（基础资料①「认不出的品牌记到」没填对）'),
            (r['ckey'] != '' and r['bq0'] <= 0, '注意：品牌认不出，记到基础资料①设的品牌'),
            (r['ok0'] and not isnumtxt(self.v(r, 'cost')), '注意：参考成本不是数字（按 0 算）')])

    def tip_do(self, r):
        d = r['data']
        return self.tip_of(r, [
            (d and self.t(r, 'date') != '' and r['du'] == 0, '认不出订单日期'),
            (d and r['du'] == 0, '没有订单日期'),
            (d and r['okey'] == '', '没有订单号'),
            (d and not r['first_ok'], '（重复贴的，不算）'),
            (d and r['void'] == 1, '（作废、取消、关闭的单，不算）'),
            (d and not isnumtxt(self.v(r, 'amt')), '金额不是数字'),
            (d and r['sq'] < 0, '认不出门店：在基础资料②填「系统里的名称」'),
            (d and r['sq'] == 0, '没有门店：在右边或【订单补充】填门店'),
            (d and r['ms'] > N_MON, MON_MSG),
            (r['ok'] and r['ofirst'] and self.t(r, 'cust') == '', '注意：没有客户名（可以在订单补充填）')])

    def tip_dx(self, r):
        d = r['data']
        return self.tip_of(r, [
            (d and self.t(r, 'date') != '' and r['du'] == 0, '认不出出库日期'),
            (d and r['du'] == 0, '没有出库日期'),
            (d and not r['first_ok'], '（重复贴的，不算）'),
            (d and r['okey'] == '', '没有订单号（也没有出库单号）'),
            (d and r['oq'] < 0, '订单号在【导入-订单】【订单补充】里都找不到：先贴订单，或在订单补充加这一单'),
            (d and r['sq'] < 0, '认不出门店：在基础资料②填「系统里的名称」'),
            (d and r['sq'] == 0, '没有门店：右边填门店，或订单要有门店'),
            (d and not isnumtxt(self.v(r, 'amt')), '销售金额不是数字'),
            (d and r['bq'] < 0, '品牌认不出（基础资料①「认不出的品牌记到」没填对）'),
            (d and r['du'] > 0 and r['md'] > N_MON, MON_MSG),
            (r['ok'] and r['bq0'] <= 0, '注意：品牌认不出，记到基础资料①设的品牌'),
            (r['ok'] and r['cost_raw'] == '', '注意：没有成本（按 0 算）'),
            (r['ok'] and r['du'] < self.open, '（开账前交的货：不算本账收入、成本，只算客户还欠多少）')])

    def tip_dr(self, r):
        d = r['data']
        return self.tip_of(r, [
            (d and self.t(r, 'date') != '' and r['du'] == 0, '认不出入库日期'),
            (d and r['du'] == 0, '没有入库日期'),
            (d and r['du'] > 0 and r['du'] < self.open, '（开账以前的进货：算在期初库存、往来单位期初，这里不算）'),
            (d and r['mi'] > N_MON, MON_MSG),
            (d and not r['first_ok'], '（重复贴的，不算）'),
            (d and not isnumtxt(self.v(r, 'amt')), '金额不是数字'),
            (d and r['bq'] < 0, '品牌认不出（基础资料①「认不出的品牌记到」没填对）'),
            (r['ok'] and r['stext'] == '', '注意：没有供应商（应付记到「往来单位表里没有的供应商」）'),
            (r['ok'] and r['uq'] == 0, '注意：供应商不在往来单位里（应付记到「往来单位表里没有的供应商」）'),
            (r['ok'] and r['bq0'] <= 0, '注意：品牌认不出，记到基础资料①设的品牌')])

    def tip_dk(self, r):
        d = r['data']
        return self.tip_of(r, [
            (d and r['du'] == 0, '不知道是哪天的库存：在表头那一行的右边填日期'),
            (d and r['du'] > 0 and r['sm'] < 0, '（开账以前的库存，不算）'),
            (d and r['sm'] > N_MON, MON_MSG),
            (d and not r['first_ok'], '（重复贴的，不算）'),
            (d and not isnumtxt(self.v(r, 'amt')), '库存金额不是数字'),
            (d and r['bq'] < 0, '品牌认不出（基础资料①「认不出的品牌记到」没填对）'),
            (r['ok'] and r['bq0'] <= 0, '注意：品牌认不出，记到基础资料①设的品牌')])

    def do_bc(self):
        rows = self.bc_raw
        keys = []
        n = 0
        for i, r in enumerate(rows):
            r['key'] = '' if tr(r['no']) == '' else skey(r['no'])
            prior = match(r['key'], keys) if r['key'] else 0
            keys.append(r['key'])
            r['first'] = 1 if r['key'] and prior == 0 else 0
            r['frow'] = match(r['key'], [x['okk'] for x in self.do]) if r['key'] else 0
            r['inx'] = 1 if r['frow'] > 0 else 0
            r['du'] = dval(r['d'])
            r['ms'] = self.mon(r['du']) if r['du'] > 0 else 0
            r['sq'] = self.shop_of(r['shop'])
            nums = numok(r['adj'], r['gb'], r['pp'], r['pg'])
            need_new = r['du'] > 0 and tr(r['cust']) != '' and r['sq'] > 0 and r['ms'] <= N_MON
            r['ok'] = 1 if r['key'] and r['first'] and nums and r['sq'] >= 0 and (r['inx'] or need_new) else 0
            new = 1 if r['ok'] and not r['inx'] else 0
            n += new
            r['nnew'] = n
            r['oq'] = 0 if not r['ok'] else (self.do[r['frow'] - 1]['oq'] if r['inx'] else self.do_n + n)
            r['okk'] = r['key'] if r['ok'] else ''
            for k, src in (('va', 'adj'), ('vg', 'gb'), ('vp', 'pp'), ('vq', 'pg')):
                r[k] = N(r[src]) if r['ok'] else 0
            filled = any(r[k] not in (None, '') for k in ('no', 'd', 'cust', 'shop', 'adj', 'gb', 'pp', 'pg', 'note'))
            chain = [(filled and not r['key'], '没填订单号'),
                     (r['key'] and not r['first'], '订单号跟上面重复（一个订单只填一行）'),
                     (not nums, '金额要填数字'),
                     (r['sq'] < 0, '门店不在【基础资料】②里'),
                     (tr(r['d']) != '' and r['du'] == 0, DATE_BAD),
                     (r['key'] and not r['inx'] and r['du'] == 0, '导出里没有这一单：要填签单日期'),
                     (r['key'] and not r['inx'] and tr(r['cust']) == '', '导出里没有这一单：要填客户'),
                     (r['key'] and not r['inx'] and r['sq'] == 0, '导出里没有这一单：要填门店'),
                     (r['key'] and not r['inx'] and r['ms'] > N_MON, MON_MSG),
                     (r['inx'] and r['du'] > 0, '注意：导出里有这一单，签单日期按导出的（这里的不算）'),
                     (not r['inx'] and r['key'] and N(r['adj']) == 0, '注意：导出里没有这一单，合同金额（调整栏）是 0')]
            r['tip'] = first_hit(chain)
        self.bc = rows

    # ------------------------------------------------------------ 资金流水
    def do_zj(self):
        t = ZJ_T
        rows = self.rows(t, ['d', 'acc', 'inc', 'exp', 'cat', 'no', 'unit', 'shop', 'brand', 'to', 'pm', 'sm', 'memo'])
        last_bal = {}
        gb_acc = ACC_TYPES.index('国补结算') + 1
        pk = ACC_TYPES.index('个人卡') + 1
        for r in rows:
            r['du'] = dval(r['d'])
            r['mi'] = self.mon(r['du']) if r['du'] else 0
            r['aq'] = self.acc_of(r['acc'])
            nums = numok(r['inc'], r['exp'])
            r['net'] = N(r['inc']) - N(r['exp']) if nums else 0
            cnt = sum(1 for x in (r['inc'], r['exp']) if isnum(x))
            r['ok'] = 1 if (r['du'] >= self.open and 1 <= r['mi'] <= N_MON and r['aq'] > 0 and nums
                            and (tr(r['inc']) == '' or tr(r['exp']) == '') and cnt == 1 and N(r['inc']) >= 0 and N(r['exp']) >= 0) else 0
            r['uq'] = self.unit_of(r['unit'])
            if self.is_formula(r['cat']):
                if tr(r['to']) != '':
                    c = self.catname(T_NZ)
                elif tr(r['no']) != '' and N(r['inc']) > 0:
                    c = self.catname(T_KS)
                elif r['uq'] > 0:
                    c = self.catname(T_GF) if self.dw[r['uq'] - 1]['tcode'] == 1 else self.catname(T_WL)
                elif r['aq'] > 0 and N(r['inc']) > 0:
                    c = self.catname(T_GB) if self.acc_type[max(1, r['aq']) - 1] == gb_acc else ''
                else:
                    c = ''
                r['cat'] = c
            r['cq'] = self.cat_of(r['cat'])
            r['ct'] = self.cat_type[r['cq'] - 1] if r['cq'] > 0 else 0
            r['pl'] = self.cat_pl[r['cq'] - 1] if r['cq'] > 0 else 0
            r['oq'] = self.order_of(r['no'])
            r['sq'] = self.shop_of(r['shop'])
            r['bq'] = self.brand_of(r['brand'])
            to_raw = self.acc_of(r['to'])
            r['to_raw'] = to_raw
            r['tq'] = to_raw if (r['ct'] == T_NZ and to_raw > 0 and to_raw != r['aq']) else 0
            if isnum(r['pm']):
                r['pmi'] = self.mon(N(r['pm']))
            elif tr(r['pm']) == '':
                r['pmi'] = r['mi']
            else:
                r['pmi'] = -1
            sm = r['sm']
            if tr(sm) == '':
                r['smn'] = 1
            elif isnum(sm) and 1 <= N(sm) <= 120 and N(sm) == int(N(sm)):
                r['smn'] = int(N(sm))
            else:
                r['smn'] = -1
            fee = r['ct'] in (T_FY, T_QS)
            bad_fee = (r['sq'] < 0 or r['bq'] < 0 or r['oq'] < 0 or r['pmi'] < 1 or r['pmi'] > N_MON or r['smn'] < 1
                       or r['pmi'] + r['smn'] - 1 > N_MON)
            if not r['ok']:
                r['sus'] = 0
            else:
                r['sus'] = 1 if (r['cq'] <= 0 or (r['ct'] == T_KS and r['oq'] <= 0) or (r['ct'] == T_GB and r['oq'] < 0)
                                 or (r['ct'] in (T_GF, T_WL) and r['uq'] <= 0) or (fee and bad_fee) or (r['ct'] == T_NZ and r['tq'] == 0)) else 0
            # running balances
            if r['aq'] > 0:
                prev = last_bal.get(r['aq'], self.acc_open[r['aq'] - 1])
                r['bal'] = xround(prev + (r['net'] if r['ok'] else 0))
                last_bal[r['aq']] = r['bal']
            else:
                r['bal'] = ''
            if r['tq'] > 0:
                prev = last_bal.get(r['tq'], self.acc_open[r['tq'] - 1])
                r['bal2'] = xround(prev - (r['net'] if r['ok'] else 0))
                last_bal[r['tq']] = r['bal2']
            else:
                r['bal2'] = ''
            need = lambda what: f'这个类别要填{what}（这笔钱先算待查）'
            ok = r['ok'] == 1
            chain = [(tr(r['d']) != '' and r['du'] == 0, DATE_BAD),
                     (r['du'] == 0 and any(x not in (None, '') for x in (r['acc'], r['inc'], r['exp'])), '没填日期'),
                     (r['du'] > 0 and r['du'] < self.open, '（开账以前的，不算：开账那天的余额填在基础资料④）'),
                     (r['mi'] > N_MON, MON_MSG),
                     (not nums, '收入、支出要填数字'),
                     (tr(r['inc']) != '' and tr(r['exp']) != '', '收入、支出只填一个（一笔一行）'),
                     (N(r['inc']) < 0 or N(r['exp']) < 0, '收入、支出都填正数（退款：同一个类别填另一栏）'),
                     (r['du'] > 0 and tr(r['acc']) == '', '没选账户'),
                     (r['aq'] < 0, '账户不在【基础资料】④里'),
                     (r['du'] > 0 and cnt == 0, '没填金额'),
                     (ok and tr(r['cat']) == '', '没选收支类别（这笔钱先算待查）'),
                     (ok and r['cq'] < 0, '收支类别不在【基础资料】⑤里（这笔钱先算待查）'),
                     (ok and r['ct'] == T_KS and tr(r['no']) == '', '客户收款要填订单号（这笔钱先算待查）'),
                     (ok and r['oq'] < 0, ('订单号在【销售订单】里找不到' if A else '订单号在【导入-订单】【订单补充】里都找不到') + '（这笔钱先算待查）'),
                     (ok and r['ct'] in (T_GF, T_WL) and r['uq'] == 0, need('往来单位')),
                     (ok and r['uq'] < 0, '往来单位不在【往来单位】表里（这笔钱先算待查）'),
                     (ok and r['ct'] == T_NZ and tr(r['to']) == '', '内部转账要填对方账户（这笔钱先算待查）'),
                     (ok and r['ct'] == T_NZ and to_raw < 0, '对方账户不在【基础资料】④里（这笔钱先算待查）'),
                     (ok and r['ct'] == T_NZ and to_raw == r['aq'], '对方账户跟账户一样（这笔钱先算待查）'),
                     (ok and fee and r['sq'] < 0, '店铺不在【基础资料】②里（这笔钱先算待查）'),
                     (ok and fee and r['bq'] < 0, '品牌不在【基础资料】③里（这笔钱先算待查）'),
                     (ok and fee and r['pmi'] < 0, '归属月份要填日期（例如 2027-3-1）（这笔钱先算待查）'),
                     (ok and fee and 0 <= r['pmi'] < 1, '归属月份在开账以前（这笔钱先算待查）'),
                     (ok and fee and r['pmi'] > N_MON, MON_MSG),
                     (ok and fee and r['smn'] < 1, '分摊月数填 1～120 的整数（这笔钱先算待查）'),
                     (ok and fee and r['pmi'] + r['smn'] - 1 > N_MON, f'分摊到开账 {N_MON} 个月以后了（这笔钱先算待查）'),
                     (tr(r['to']) != '' and r['ct'] > 0 and r['ct'] != T_NZ, '注意：填了对方账户，类别却不是内部转账（对方账户不算）'),
                     (tr(r['no']) != '' and r['ct'] > 0 and r['ct'] not in (T_KS, T_GB, T_FY, T_QS), '注意：这个类别不按订单算（订单号不算）'),
                     (any(x not in (None, '') for x in (r['shop'], r['brand'])) and r['ct'] > 0 and not fee,
                      '注意：只有费用、其他收入才按店铺、品牌算'),
                     ((tr(r['pm']) != '' or tr(r['sm']) != '') and r['ct'] > 0 and not fee, '注意：只有费用、其他收入才看归属月份、分摊月数'),
                     (r['aq'] > 0 and isnum(r['bal']) and r['bal'] < -0.005 and self.acc_type[max(1, r['aq']) - 1] != pk,
                      '注意：记到这一行余额是负数（查一下有没有漏记收入）'),
                     (ok and r['ct'] == T_GB and r['oq'] == 0, '（国补没填订单号：按订单的先后分）')]
            r['tip'] = first_hit(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
        self.zj = rows

    def do_fy(self):
        rows = self.rows(FY_T, ['d', 'cat', 'amt', 'unit', 'shop', 'brand', 'no', 'pm', 'sm', 'memo'])
        for r in rows:
            r['du'] = dval(r['d'])
            r['mi'] = self.mon(r['du']) if r['du'] else 0
            r['cq'] = self.cat_of(r['cat'])
            r['ct'] = self.cat_type[r['cq'] - 1] if r['cq'] > 0 else 0
            r['pl'] = self.cat_pl[r['cq'] - 1] if r['cq'] > 0 else 0
            r['uq'] = self.unit_of(r['unit'])
            r['sq'] = self.shop_of(r['shop'])
            r['bq'] = self.brand_of(r['brand'])
            r['oq'] = self.order_of(r['no'])
            r['pmi'] = self.mon(N(r['pm'])) if isnum(r['pm']) else (r['mi'] if tr(r['pm']) == '' else -1)
            sm = r['sm']
            r['smn'] = 1 if tr(sm) == '' else (int(N(sm)) if isnum(sm) and 1 <= N(sm) <= 120 and N(sm) == int(N(sm)) else -1)
            filled = any(r[k] not in (None, '') for k in ('d', 'cat', 'amt', 'unit', 'shop', 'brand', 'no', 'pm', 'sm'))
            chain = [(tr(r['d']) != '' and r['du'] == 0, DATE_BAD),
                     (filled and r['du'] == 0, '没填日期'),
                     (r['du'] > 0 and r['du'] < self.open, '开账以前的不用记（开账时欠的填在往来单位的期初）'),
                     (r['mi'] > N_MON, MON_MSG),
                     (r['du'] > 0 and r['cq'] == 0, '没选收支类别'),
                     (r['cq'] < 0, '收支类别不在【基础资料】⑤里'),
                     (r['cq'] > 0 and r['ct'] not in (T_FY, T_QS), '只能选费用、其他收入类的收支类别'),
                     (r['du'] > 0 and not isnum(r['amt']), '金额要填数字'),
                     (r['du'] > 0 and r['uq'] == 0, '要填欠谁（往来单位）'),
                     (r['uq'] < 0, '往来单位不在【往来单位】表里'),
                     (r['sq'] < 0, '店铺不在【基础资料】②里'),
                     (r['bq'] < 0, '品牌不在【基础资料】③里'),
                     (r['oq'] < 0, '订单号找不到'),
                     (r['pmi'] < 0, '归属月份要填日期（例如 2027-3-1）'),
                     (r['du'] > 0 and 0 <= r['pmi'] < 1, '归属月份在开账以前'),
                     (r['pmi'] > N_MON, MON_MSG),
                     (r['smn'] < 1, '分摊月数填 1～120 的整数'),
                     (r['du'] > 0 and r['pmi'] + r['smn'] - 1 > N_MON, f'分摊到开账 {N_MON} 个月以后了')]
            r['tip'] = first_hit(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            r['ok'] = 1 if r['du'] > 0 and not r['err'] else 0
            r['amt_n'] = N(r['amt'])
        self.fy = rows

    def do_kt(self):
        rows = self.rows(KT_T, ['d', 'brand', 'shop', 'type', 'amt', 'why'])
        for r in rows:
            r['du'] = dval(r['d'])
            r['mi'] = self.mon(r['du']) if r['du'] else 0
            r['bq'] = self.brand_of(r['brand'])
            r['sq'] = self.shop_of(r['shop'])
            r['tc'] = code_of(r['type'], KT_TYPES)
            filled = any(r[k] not in (None, '') for k in ('d', 'brand', 'shop', 'type', 'amt', 'why'))
            chain = [(tr(r['d']) != '' and r['du'] == 0, DATE_BAD),
                     (filled and r['du'] == 0, '没填日期'),
                     (r['du'] > 0 and r['du'] < self.open, '开账以前的不用记（改期初库存）'),
                     (r['mi'] > N_MON, MON_MSG),
                     (r['du'] > 0 and r['bq'] == 0, '没填品牌'),
                     (r['bq'] < 0, '品牌不在【基础资料】③里'),
                     (r['sq'] < 0, '店铺不在【基础资料】②里'),
                     (r['du'] > 0 and r['tc'] == 0, '没选类型'),
                     (r['tc'] < 0, '类型要从下拉选'),
                     (r['du'] > 0 and not isnum(r['amt']), '金额要填数字'),
                     (N(r['amt']) < 0, '金额填正数（增加还是减少看类型）'),
                     (r['du'] > 0 and tr(r['why']) == '', '注意：没写原因、凭证')]
            r['tip'] = first_hit(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            r['ok'] = 1 if r['du'] > 0 and not r['err'] else 0
            tc = max(1, r['tc'])
            r['dv'] = KT_DIR[tc - 1] * N(r['amt']) if r['ok'] else 0
            r['pl'] = KT_PL[tc - 1] if r['ok'] else 0
            r['cost'] = -r['dv'] if r['pl'] > 0 else 0
        self.kt = rows

    def do_zc(self):
        rows = self.rows(ZC_T, ['no', 'name', 'cat', 'shop', 'd', 'orig', 'life', 'salv', 'pre', 'dd', 'price', 'note'])
        cats = [c for c, _ in FA_CATS]
        nos = []
        for r in rows:
            r['du'] = dval(r['d'])
            r['ddu'] = dval(r['dd'])
            r['mi'] = self.mon(r['du']) if r['du'] else 0
            r['sq'] = self.shop_of(r['shop'])
            r['pl'] = P_SELL if r['sq'] > 0 else P_ADM
            r['post'] = 1 if r['du'] > 0 and r['du'] >= self.open else 0
            r['ms'] = r['mi'] + 1 if r['post'] else 1
            r['me'] = self.mon(r['ddu']) if r['ddu'] > 0 else FAR
            ci = code_of(r['cat'], cats)
            if self.is_formula(r['life']):
                r['life'] = FA_CATS[ci - 1][1] if ci > 0 else ''
            salv = N(r['salv'])
            dep_total = xround(N(r['orig']) * (1 - salv))
            monthly = xround(dep_total / N(r['life'])) if N(r['life']) > 0 else 0
            if self.is_formula(r['pre']):
                r['pre'] = min(dep_total, monthly * max(0, -r['mi'])) if (r['du'] > 0 and not r['post'] and isnum(r['orig'])) else ''
            r['mon'] = monthly
            filled = any(r[k] not in (None, '') for k in ('no', 'name', 'cat', 'shop', 'd', 'orig', 'dd', 'price'))
            no = tr(r['no'])
            prior = no != '' and no.lower() in [x.lower() for x in nos]
            nos.append(no)
            life = r['life']
            chain = [(filled and no == '', '没填编号'),
                     (no != '' and prior, '编号跟上面重复'),
                     (tr(r['d']) != '' and r['du'] == 0, DATE_BAD),
                     (no != '' and r['du'] == 0, '没填入账日期'),
                     (r['mi'] > N_MON, MON_MSG),
                     (no != '' and ci <= 0, '类别要从下拉选'),
                     (r['sq'] < 0, '店铺不在【基础资料】②里'),
                     (no != '' and (not isnum(r['orig']) or N(r['orig']) <= 0), '原值要填正数'),
                     (no != '' and (not isnum(life) or N(life) < 1 or N(life) != int(N(life))), '折旧月数要填正整数'),
                     (not numok(r['salv']) or N(r['salv']) < 0 or N(r['salv']) >= 1, '残值率填 0～99%'),
                     (tr(r['pre']) != '' and not isnum(r['pre']), '开账前已提要填数字'),
                     (r['post'] and N(r['pre']) != 0, '开账以后买的不用填开账前已提'),
                     (N(r['pre']) > dep_total + 0.005, '开账前已提比可提的总额大'),
                     (tr(r['dd']) != '' and r['ddu'] == 0, '处置日期不对'),
                     (r['ddu'] > 0 and r['ddu'] < r['du'], '处置日期比入账日期早'),
                     (r['ddu'] > 0 and r['ddu'] < self.open, '开账以前处置的不用记'),
                     (r['ddu'] > 0 and self.mon(r['ddu']) > N_MON, MON_MSG),
                     (not numok(r['price']), '处置价款要填数字'),
                     (tr(r['price']) != '' and r['ddu'] == 0, '填了处置价款要填处置日期')]
            r['tip'] = first_hit(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            r['ok'] = 1 if no != '' and not r['err'] else 0
            r['tot'] = max(0, dep_total - N(r['pre'])) if r['ok'] else 0
            r['orig_n'] = N(r['orig'])
            r['pre_n'] = N(r['pre'])
            r['price_n'] = N(r['price'])
        self.zc = rows

    def do_qc(self):
        rows = self.rows(QC_T, ['item', 'amt', 'note'])
        for r in rows:
            r['iq'] = code_of(r['item'], QC_ITEMS)
            r['ok'] = 1 if r['iq'] > 0 and isnum(r['amt']) else 0
            chain = [(tr(r['item']) == '' and tr(r['amt']) != '', '没选项目'),
                     (r['iq'] < 0, '项目要从下拉选'),
                     (r['iq'] > 0 and not isnum(r['amt']), '金额要填数字'),
                     (N(r['amt']) < 0, '注意：金额是负数')]
            r['tip'] = first_hit(chain)
            r['amt_n'] = N(r['amt'])
        self.qc = rows

    def last_date(self):
        """最后记录日期: the latest date of every list (and 开账日)"""
        ds = [self.open]
        if A:
            ds += [r['du'] for r in self.xs] + [r['ddu'] for r in self.xs] + [r['du'] for r in self.cg]
        else:
            for rows in (self.do, self.dx, self.dr):
                ds += [r['du'] for r in rows]
            ds += [r['du'] for r in self.bc]
        ds += [r['du'] for r in self.zj] + [r['du'] for r in self.fy] + [r['du'] for r in self.kt]
        ds += [r['du'] for r in self.zc] + [r['ddu'] for r in self.zc]
        return max(ds)
