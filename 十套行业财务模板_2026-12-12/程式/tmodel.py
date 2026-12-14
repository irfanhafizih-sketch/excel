"""Independent Python model of the entry book (core + inventory): masters, every row's hidden columns, 淡绿 defaults, running balances
and 问题提示 messages, worked out from the rules (not from the formulas). tmodel_r.py adds the postings and the reports.
A 'book' (see tbook.py) is the input: settings, companies, accounts, categories, lists, units, items, rows by table."""
import datetime as dt
import math
from decimal import Decimal, ROUND_HALF_UP
from layout import *

WILD_MSG_ = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'
DATE_BAD_ = '日期不对（要填真的日期，例如 2027-1-8）'
BEFORE_ = '（开账以前的，不算）'


def num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def isdate(v):
    return isinstance(v, (dt.date, dt.datetime))


def serial(d):
    if isinstance(d, dt.datetime):
        d = d.date()
    return (d - dt.date(1899, 12, 30)).days


def trim(s):
    """Excel TRIM: no leading / trailing spaces, inner runs of spaces become one"""
    return ' '.join(x for x in str(s).split(' ') if x != '')


def T(v):
    """TRIM(v&"")"""
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'TRUE' if v else 'FALSE'
    if isdate(v):
        return str(serial(v))
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return trim(v) if isinstance(v, str) else str(v)


def dval(v):
    """IF(ISNUMBER(d),INT(d),0) as a date (None = 0)"""
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if num(v):
        return dt.date(1899, 12, 30) + dt.timedelta(days=math.floor(v))
    return None


def numok(*vals):
    return all(T(v) == '' or num(v) for v in vals)


def N(v):
    return v if num(v) else 0


def given(row, k):
    """the cell was typed (put_rows skips None, so the 淡绿 default formula stays)"""
    return row.get(k) is not None


def wild(s):
    return any(c in str(s) for c in '*?~')


def INT(x):
    return math.floor(x)


def xround(x, n=2):
    """Excel / LibreOffice ROUND: 15 significant digits first, then half away from zero"""
    if x == 0:
        return 0.0
    d = Decimal(repr(float(f'{x:.15g}')))
    return float(d.quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def first_msg(chain):
    for cond, msg in chain:
        if cond:
            return msg
    return ''


def rate_of_(x):
    if T(x) == '':
        return ''
    if num(x):
        v = x
    else:
        s = T(x)
        try:
            v = float(s.replace('%', '')) / (100 if '%' in s else 1)
        except ValueError:
            return ''
    return v / 100 if v >= 1 else v


def code_of_(x, items):
    if T(x) == '':
        return 0
    return items.index(T(x)) + 1 if T(x) in items else -1


def is_red(msg):
    return bool(msg) and not msg.startswith('注意') and not msg.startswith('（')


class Model:
    def __init__(self, book):
        self.b = book
        st = book['settings']
        self.st = st
        o = st.get('open')
        dflt = CFG.get('settings_default', {}).get('open', '2027-01-01')
        self.open = dval(o) if (isdate(o) or num(o)) else dt.date(*map(int, dflt.split('-')))
        self.name = T(st.get('name')) or CFG.get('settings_default', {}).get('name', IND_NAME)
        self.term = max(0, INT(st['term'])) if num(st.get('term')) else 30
        self.masters()
        self.set_tip = first_msg([
            (T(o) != '' and not (isdate(o) or num(o)), '开账日期要填日期'),
            ((isdate(o) or num(o)) and dval(o).day != 1, '注意：开账日期最好是月初 1 号（月度报表按整月算）'),
            (T(st.get('term')) != '' and not num(st.get('term')), '默认账期填天数（数字）')]
            + ([(T(st.get('retail')) != '' and self.retail <= 0, '零售客户要先在【往来单位】加上（类型＝客户）'),
                (T(st.get('loc_buy')) != '' and self.idx(st.get('loc_buy'), self.loc) <= 0, '采购默认入库位置要选 ⑤ 的库存位置')]
               if HAS_INV else [])
            + ([(T(st.get('supp')) != '' and self.supp <= 0, '散户供应商要先在【往来单位】加上（类型＝供应商）')] if HAS_SUPP else [])
            + ([(T(st.get('loc_mat')) != '' and self.idx(st.get('loc_mat'), self.loc) <= 0, '领料默认位置要选 ⑤ 的库存位置'),
                (T(st.get('loc_out')) != '' and self.idx(st.get('loc_out'), self.loc) <= 0, '产出默认位置要选 ⑤ 的库存位置')]
               if HAS_PROD else []))
        self.rows = {}
        self.do_rows()

    # ------------------------------------------------------------------ helpers
    def mon(self, d):
        return (d.year - self.open.year) * 12 + d.month - self.open.month + 1

    def mi_of(self, du):
        if du is None or du < self.open:
            return 0
        return self.mon(du)

    @staticmethod
    def first_pos(names, x):
        """MATCH(TRIM(x), names, 0) (1-based) or 0 (names hold the cells as typed)"""
        x = T(x)
        if x == '':
            return 0
        for i, n in enumerate(names, 1):
            if n is not None and (n if isinstance(n, str) else T(n)) == x:
                return i
        return 0

    def vidx(self, x, names, ok):
        if T(x) == '':
            return 0
        p = self.first_pos(names, x)
        if p == 0:
            return -1
        return p if ok[p - 1] == 1 else -1

    def idx(self, x, names):
        if T(x) == '':
            return 0
        p = self.first_pos(names, x)
        return p if p else -1

    def first_flag(self, names, i):
        nm_ = T(names[i])
        return 1 if nm_ and self.first_pos(names, nm_) == i + 1 else 0

    # ------------------------------------------------------------------ masters
    def masters(self):
        b = self.b
        if MULTI:
            self.companies = (list(b.get('companies') or COMPANIES) + [None] * 8)[:8]
            self.co_ok = [1 if self.first_flag(self.companies, i) and not wild(T(self.companies[i])) else 0 for i in range(8)]
        else:
            self.companies, self.co_ok = [], []
        # accounts
        accs = (list(b['accounts']) + [None] * N_ACC)[:N_ACC]
        names = [a[0] if a else None for a in accs]
        self.acc = []
        for i, a in enumerate(accs):
            name = T(names[i])
            ty = a[2] if a else None
            op = a[3] if a and len(a) > 3 else None
            co_txt = ((self.companies[a[1] - 1] if isinstance(a[1], int) else a[1]) if a else None) if MULTI else None
            first = self.first_flag(names, i)
            tyc = 0 if not name else (1 if T(ty) == '' else code_of_(ty, ACC_TYPES))
            coc = (0 if not name else self.vidx(co_txt, self.companies, self.co_ok)) if MULTI else (1 if name else 0)
            ok = 1 if first and tyc > 0 and coc > 0 and numok(op) and not wild(name) else 0
            chain = [(wild(name), WILD_MSG_),
                     (name == '' and (T(ty) != '' or T(op) != ''), '没填账户名称'),
                     (name != '' and first == 0, '账户名称重复（只认第一个）')]
            if MULTI:
                chain.append((name != '' and coc <= 0, '所属公司要选 ② 里的公司'))
            chain += [(tyc < 0, '类型只选 ' + '、'.join(ACC_TYPES)),
                      (not numok(op), '期初余额要填数字'),
                      (name != '' and T(ty) == '', '注意：类型没选（按银行公户算）')]
            self.acc.append(dict(name=name, ok=ok, type=tyc, co=coc, open=N(op), first=first, tip=first_msg(chain)))
        self.acc_names = names
        self.acc_ok = [a['ok'] for a in self.acc]
        # categories
        cats = (list(b['categories']) + [None] * N_CAT)[:N_CAT]
        cnames = [c[0] if c else None for c in cats]
        exp_codes = [PL_CODE[x] for x in PL_EXP]
        inc_codes = [PL_CODE[x] for x in PL_INC]
        self.cat = []
        for i, c in enumerate(cats):
            name = T(cnames[i])
            ty = c[1] if c else None
            pl = (c[2] or None) if c else None
            first = self.first_flag(cnames, i)
            tyc = 0 if not name else code_of_(ty, CAT_TYPES)
            plc = (PL_CODE[T(pl)] if T(pl) in PL_ITEMS else 0) if tyc in (T_FY, T_QS) else 0
            good = (tyc not in (T_FY, T_QS)) or (tyc == T_FY and plc in exp_codes) or (tyc == T_QS and plc in inc_codes)
            ok = 1 if first and tyc > 0 and not wild(name) and good else 0
            chain = [(wild(name), WILD_MSG_),
                     (name == '' and (T(ty) != '' or T(pl) != ''), '没填类别名称'),
                     (name != '' and first == 0, '类别名称重复（只认第一个）'),
                     (name != '' and tyc <= 0, '类型只选下拉里的（收款、付款、费用、其他收入…）'),
                     (tyc == T_FY and plc not in exp_codes, '费用要选利润表项目：' + '、'.join(PL_EXP)),
                     (tyc == T_QS and plc not in inc_codes, '其他收入要选利润表项目：' + '、'.join(PL_INC) + '（利息收入）'),
                     (tyc not in (T_FY, T_QS) and T(pl) != '', '注意：只有费用、其他收入才用利润表项目（不算）')]
            self.cat.append(dict(name=name, ok=ok, type=tyc, pl=plc, plname=T(pl), tip=first_msg(chain)))
        self.cat_names = cnames
        self.cat_ok = [c['ok'] for c in self.cat]
        self.def_cat = {}
        for t in (T_SK, T_FK, T_WL, T_TR, T_TQ, T_ZC, T_NZ):
            self.def_cat[t] = next((T(cnames[i]) for i, c in enumerate(self.cat) if c['type'] == t and c['ok'] == 1), '')
        # lists
        L = b.get('lists', {})
        self.lists = {}
        for k, h, vals, w in LISTS:
            v = L.get(k, vals)
            self.lists[k] = (list(v) + [None] * N_LST)[:N_LST]
        self.loc = self.lists.get('loc', [])
        self.ch = self.lists.get('ch', [])
        self.icat = self.lists.get('icat', [])
        if HAS_INV:
            self.chloc = [0 if T(self.ch[i]) == '' else max(1, self.idx(self.lists['chloc'][i], self.loc)) for i in range(N_LST)]
        # units
        units = (list(b['units']) + [{}] * DW_T.n)[:DW_T.n]
        unames = [u.get('name') for u in units]
        self.unit = []
        nk = ('ar0', 'ap0', 'or0', 'op0', 'ni0', 'nr0')
        for i, u in enumerate(units):
            name = T(unames[i])
            first = self.first_flag(unames, i)
            tc = 0 if not name else (7 if T(u.get('type')) == '' else code_of_(u.get('type'), UNIT_TYPES))
            vals = [u.get(k) for k in nk]
            inv = T(u.get('inv'))
            chi = (0 if T(u.get('ch')) == '' else self.idx(u.get('ch'), self.ch)) if HAS_CH else 0
            sp_ok = numok(u.get('sprice'), u.get('mprice')) if HAS_STORE else True
            ok = 1 if first and tc > 0 and numok(*vals) and not wild(name) and inv in ('', '是', '否') and chi >= 0 and sp_ok else 0
            chain = [(wild(name), WILD_MSG_),
                     (name == '' and any(T(u.get(k)) != '' for k in ('type',) + nk), '没填名称'),
                     (name != '' and not first, '名称重复（只认第一个）'),
                     (tc < 0, '类型只选 ' + '、'.join(UNIT_TYPES)),
                     (inv not in ('', '是', '否'), '默认开票只填 是 或 否'),
                     (not numok(*vals), '期初的金额要填数字'),
                     (T(u.get('term')) != '' and not num(u.get('term')), '账期填天数（数字）')]
            if HAS_CH:
                chain.append((chi < 0, '默认收入项目要选【基础资料】的收入项目'))
            if HAS_STORE:
                chain.append((not sp_ok, '仓储单价、装卸单价要填数字'))
            chain.append((name != '' and T(u.get('type')) == '', '注意：类型没选（按「其他」算：正数其他应收、负数其他应付）'))
            disc = rate_of_(u.get('disc')) if DISC else ''
            if DISC:
                chain.append((T(u.get('disc')) != '' and not num(disc), '注意：下浮率填百分数，例如 8%（不算）'))
            self.unit.append(dict(name=name, tc=tc, ok=ok, first=first, discu=disc if num(disc) else 0,
                                  termu=max(0, INT(u['term'])) if num(u.get('term')) else self.term,
                                  invu=1 if inv == '是' else 0, h0=N(u.get('ar0')) - N(u.get('ap0')), o0=N(u.get('or0')) - N(u.get('op0')),
                                  ni0=N(u.get('ni0')), nr0=N(u.get('nr0')), chi=chi, tip=first_msg(chain),
                                  sprice=N(u.get('sprice')) if num(u.get('sprice')) else 0, mprice=N(u.get('mprice')) if num(u.get('mprice')) else 0))
        self.unit_names = unames
        self.unit_ok = [u['ok'] for u in self.unit]
        self.retail = 0
        self.loc_buy = 1
        self.loc_mat = self.loc_out = 1
        self.supp = 0
        if HAS_SUPP:
            sp = self.st.get('supp')
            self.supp = 0 if T(sp) == '' else self.vidx(sp, unames, self.unit_ok)
        if HAS_INV:
            rt = self.st.get('retail')
            self.retail = 0 if T(rt) == '' else self.vidx(rt, unames, self.unit_ok)
            lb = self.st.get('loc_buy')
            self.loc_buy = max(1, 1 if T(lb) == '' else self.idx(lb, self.loc))
            if HAS_PROD:
                lm, lo = self.st.get('loc_mat'), self.st.get('loc_out')
                self.loc_mat = max(1, 1 if T(lm) == '' else self.idx(lm, self.loc))
                self.loc_out = max(1, 1 if T(lo) == '' else self.idx(lo, self.loc))
            self.items()

    def items(self):
        items = (list(self.b['items']) + [{}] * SP_T.n)[:SP_T.n]
        key = lambda v: '' if T(v) == '' else '#' + T(v)
        ck = [key(x.get('code')) for x in items]
        nk = [key(x.get('name')) for x in items]
        self.item = []
        for i, x in enumerate(items):
            cfirst = 1 if ck[i] == '' else (1 if ck.index(ck[i]) == i else 0)
            nfirst = 0 if nk[i] == '' else (1 if nk.index(nk[i]) == i else 0)
            qs = [x.get(f'q0_{j}') for j in range(1, NLOC + 1)]
            nums = numok(*qs, x.get('v0'), x.get('buy'), x.get('sell'), x.get('safe'))
            cross = ck[i] != '' and ck[i] in nk and nk.index(ck[i]) != i
            if HAS_PROD:
                kc = 4 if T(x.get('kind')) == '' else code_of_(x.get('kind'), SP_KINDS)
                coef = x.get('coef')
                coef_ok = T(coef) == '' or (num(coef) and coef > 0)
            else:
                kc, coef, coef_ok = 4, None, True
            cfu = coef if num(coef) else 1
            ok = 1 if nfirst and cfirst and nums and not cross and kc > 0 and coef_ok else 0
            q0 = sum(N(q) for q in qs)
            v0 = N(x.get('v0'))
            chain = [(T(x.get('name')) == '' and any(T(x.get(k)) != '' for k in ('code', 'spec', 'v0', 'buy', 'sell')), '没填商品名称'),
                     (T(x.get('name')) != '' and not nfirst, '名称重复（只认第一个；同名不同规格要在名称里写上规格）'),
                     (not cfirst, '编码重复（只认第一个）'),
                     (cross, '编码跟别的商品的名称一样（认不出是哪个）'),
                     (not nums, '数量、金额、单价要填数字')]
            if HAS_PROD:
                chain += [(kc < 0, '类型只选 ' + '、'.join(SP_KINDS)), (not coef_ok, '分配系数填正数（空着＝1）')]
            chain += [(q0 != 0 and v0 == 0, '注意：有期初数量没有期初金额（成本先按 0 算）'),
                     (q0 == 0 and v0 != 0, '注意：有期初金额没有期初数量'),
                     (T(x.get('name')) != '' and T(x.get('stop')) != '', '注意：停用了（还可以用，只是提醒）')]
            yv = {}
            if YIELD:
                u_ = T(x.get('unit')).lower()
                kgd = '' if u_ == '' else {'公斤': 1, '千克': 1, 'kg': 1, '斤': 0.5, '克': 0.001, 'g': 0.001, '吨': 1000}.get(u_, '')
                kgu = x['kgu'] if given(x, 'kgu') else kgd
                kgv = kgu if num(kgu) and kgu > 0 else 0
                c_ = T(x.get('cat'))
                if T(x.get('name')) == '':
                    ytd = ''
                elif kc == 3:
                    ytd = '不算' if c_ in YIELD.get('skip', []) else '产出'
                elif kc == 1:
                    ytd = '主料' if c_ in YIELD.get('main', []) else ('用油' if c_ in YIELD.get('oil', []) else '不算')
                else:
                    ytd = '不算'
                ytype = x['ytype'] if given(x, 'ytype') else ytd
                ytc = 4 if T(ytype) == '' else code_of_(ytype, YT_TYPES)
                ystd = x.get('ystd')
                stdv = ystd if num(ystd) and 0 < ystd <= 3 else 0
                chain += [(ytc < 0, '注意：出成率口径只选 ' + '、'.join(YT_TYPES) + '（不算出成率）'),
                          (T(kgu) != '' and kgv == 0, '注意：每单位公斤填正数（出成率不算这个商品）'),
                          (T(x.get('name')) != '' and ytc in (1, 2, 3) and kgv == 0,
                           '注意：没填每单位公斤，出成率不算这个商品（单位是袋、箱的，填一袋、一箱几公斤）'),
                          (T(ystd) != '' and stdv == 0, '注意：标准出成率填百分数，例如 88%（不算）'),
                          (ytc == 3 and kc != 3, '注意：口径「产出」只给产品用（不算）'),
                          (ytc in (1, 2) and kc not in (1, 2), '注意：口径「主料」「用油」只给原料、包材用（不算）')]
                yv = dict(kgu=kgu, kgv=kgv, ytype=ytype, ytc=ytc, stdv=stdv)
            self.item.append(dict(ok=ok, ck=ck[i], nk=nk[i], q0=q0, v0=v0, cls=1 if kc in (1, 2) else 2, kc=kc, cfu=cfu,
                                  buy=x.get('buy'), sell=x.get('sell'),
                                  safe=N(x.get('safe')), q0s=[N(q) for q in qs], name=T(x.get('name')), code=T(x.get('code')),
                                  spec=T(x.get('spec')), unit=T(x.get('unit')), cat=x.get('cat'), stop=T(x.get('stop')),
                                  tip=first_msg(chain), **yv))
        self.item_ck, self.item_nk = ck, nk

    def item_of(self, x):
        if T(x) == '':
            return 0
        k = '#' + T(x)
        for keys in (self.item_ck, self.item_nk):
            if k in keys:
                p = keys.index(k) + 1
                return p if self.item[p - 1]['ok'] == 1 else -1
        return -1

    # ------------------------------------------------------------------ rows
    def do_rows(self):
        R = self.b['rows']
        self.asset_codes, self.asset_ok = [], []
        if HAS_FA:
            self.do_zc(R.get('zc', []))
        self.pj, self.pj_ck, self.pj_nk = [], [], []
        if HAS_PROJ:
            self.do_pj(self.b.get('projects', []))
        if HAS_STORE:
            self.do_st(R.get('st', []))
        self.do_zj(R.get('zj', []))
        if HAS_SVC:
            self.do_sv(R.get('sv', []))
        self.do_fy(R.get('fy', []))
        self.do_tz(R.get('tz', []))
        self.do_fp(R.get('fp', []))
        self.do_qc(R.get('qc', []))
        if QUOTE:
            self.do_bj(R.get('bj', []))
        if HAS_INV:
            self.do_cg(R.get('cg', []))
            self.do_xs(R.get('xs', []))
            self.do_kt(R.get('kt', []))
        if HAS_PROD:
            self.do_sc(R.get('sc', []))
        dates = [self.open]
        for k in ('zj', 'fy', 'tz', 'cg', 'xs', 'kt', 'zc', 'sc'):
            dates += [r['du'] for r in self.rows.get(k, []) if r.get('ok') == 1 and r.get('du')]
        dates += [r['ddu'] for r in self.rows.get('zc', []) if r.get('ok') == 1 and r.get('ddu')]
        dates += [p['ddu'] for p in self.pj if p['ok'] == 1 and p['ddu']]
        dates += [r['du'] for r in self.rows.get('sv', []) if r.get('ok') == 1 and r.get('du')]
        dates += [r['du'] for r in self.rows.get('st', []) if r.get('ok') == 1 and r.get('du')]
        self.last_date = max(dates)

    def co_of(self, row, have):
        """company index of a row with a 公司 column (淡绿 default = the first company when the row is in use)"""
        if not MULTI:
            return 1
        v = row['co'] if given(row, 'co') else (T(self.companies[0]) if have else '')
        return self.vidx(v, self.companies, self.co_ok)

    def base_chain(self, row, du, cells, missing='没填日期'):
        return [(T(row.get('date')) != '' and du is None, DATE_BAD_),
                (du is None and any(T(row.get(k)) != '' for k in cells), missing),
                (du is not None and du < self.open, BEFORE_),
                (du is not None and self.mon(du) > N_MON, MON_MSG)]

    def do_zj(self, rows):
        out = []
        last = {}                       # account index -> (row position, side)
        for i, row in enumerate(rows):
            du = dval(row.get('date'))
            mi = self.mi_of(du)
            a = self.vidx(row.get('acc'), self.acc_names, self.acc_ok)
            nums = numok(row.get('inc'), row.get('exp'))
            net = (N(row.get('inc')) - N(row.get('exp'))) if nums else 0
            both = T(row.get('inc')) != '' and T(row.get('exp')) != ''
            ok = 1 if du is not None and du >= self.open and 1 <= mi <= N_MON and a > 0 and nums and not both else 0
            ui = self.vidx(row.get('unit'), self.unit_names, self.unit_ok)
            if given(row, 'cat'):
                cat = row['cat']
            elif T(row.get('peer')) != '':
                cat = self.def_cat[T_NZ]
            elif HAS_FA and T(row.get('asset')) != '':
                cat = self.def_cat[T_ZC]
            elif ui > 0:
                tc = self.unit[ui - 1]['tc']
                cat = {1: self.def_cat[T_SK], 2: self.def_cat[T_FK], 3: self.def_cat[T_SK] if net >= 0 else self.def_cat[T_FK],
                       4: self.def_cat[T_WL], 5: self.def_cat[T_TR] if net >= 0 else self.def_cat[T_TQ], 6: self.def_cat[T_WL],
                       7: self.def_cat[T_WL]}[tc]
            else:
                cat = ''
            ci = self.vidx(cat, self.cat_names, self.cat_ok)
            ct = self.cat[ci - 1]['type'] if ci > 0 else 0
            co = self.acc[a - 1]['co'] if a > 0 else 0
            if MULTI:
                bco = row['bco'] if given(row, 'bco') else (T(self.companies[co - 1]) if a > 0 else '')
                bci = self.vidx(bco, self.companies, self.co_ok)
            else:
                bco, bci = None, co
            ai = self.vidx(row.get('asset'), self.asset_codes, self.asset_ok) if HAS_FA else 0
            bmon = row['bmon'] if given(row, 'bmon') else (dt.date(du.year, du.month, 1) if du else '')
            bm = self.mon(dval(bmon)) if (isdate(bmon) or num(bmon)) else (mi if T(bmon) == '' else -1)
            peer_raw = self.vidx(row.get('peer'), self.acc_names, self.acc_ok)
            pe = peer_raw if ct == T_NZ and peer_raw > 0 and peer_raw != a else 0
            need_unit = ct in (T_SK, T_FK, T_WL, T_JK)
            cls = (ci > 0 and (not need_unit or ui > 0) and (ct != T_NZ or pe > 0) and (ct not in (T_FY, T_QS) or 1 <= bm <= N_MON)
                   and bci > 0 and (ct != T_ZC or ai > 0 or ui > 0))
            v = net if ok else 0

            def prev_bal(acc_i):
                if acc_i in last:
                    j, side = last[acc_i]
                    return out[j]['bal'] if side == 'a' else out[j]['pbal']
                return self.acc[acc_i - 1]['open']
            bal = xround(prev_bal(a) + v, 2) if a > 0 else ''
            pbal = xround(prev_bal(pe) - v, 2) if pe > 0 else ''
            r = dict(du=du, mi=mi, a=a, net=net, ok=ok, ui=ui, cat=cat, ci=ci, ct=ct, co=co, bco=bco, bci=bci, ai=ai, bmon=bmon, bm=bm,
                     pe=pe, cls=1 if cls else 0, v=v, bal=bal, pbal=pbal)
            if HAS_PROJ:
                r['pi'] = self.proj_of(row.get('proj'))
            if a > 0:
                last[a] = (i, 'a')
            if pe > 0:
                last[pe] = (i, 'pe')
            need = lambda what: f'这个类别要填{what}（这笔钱先算待查）'
            chain = self.base_chain(row, du, ('acc', 'inc', 'exp'))
            chain += [(not nums, '收入、支出要填数字'),
                      (both, '收入、支出只填一个（一笔一行）'),
                      (du is not None and T(row.get('acc')) == '', '没选账户'),
                      (a < 0, '账户不在【基础资料】的资金账户里'),
                      (ok == 1 and T(cat) == '', '没选收支类别（这笔钱先算待查）'),
                      (ok == 1 and ci < 0, '收支类别不在【基础资料】里（这笔钱先算待查）'),
                      (ok == 1 and ui < 0, '往来单位不在【往来单位】表里（这笔钱先算待查）'),
                      (ok == 1 and need_unit and ui == 0, need('往来单位')),
                      (ok == 1 and ct == T_NZ and T(row.get('peer')) == '', '内部转账要填对方账户（这笔钱先算待查）'),
                      (ok == 1 and ct == T_NZ and peer_raw < 0, '对方账户不在【基础资料】的资金账户里'),
                      (ok == 1 and ct == T_NZ and peer_raw == a, '对方账户跟账户一样'),
                      (ok == 1 and ct in (T_FY, T_QS) and (bm < 1 or bm > N_MON), '归属月份不对（填 2027-1 这样的月份，要在开账以后）')]
            if HAS_FA:
                chain += [(ok == 1 and ai < 0, '资产编号不在【固定资产】里'),
                          (ok == 1 and ct == T_ZC and ai == 0 and ui == 0, '买资产要填资产编号（或供应商）'),
                          (T(row.get('asset')) != '' and ct != T_ZC and ct > 0, '注意：填了资产编号，类别却不是资产购置（资产编号不算）')]
            if MULTI:
                chain.append((ok == 1 and bci <= 0, '归属公司不在【基础资料】的公司里'))
            if HAS_PROJ:
                chain += [(T(row.get('proj')) != '' and r['pi'] < 0, '注意：项目不在【' + PJ + '】表里（这笔不算到项目）'),
                          (r['pi'] > 0 and ct > 0 and ct not in (T_FY, T_SK), '注意：只有费用、收款才按项目算（项目不算）')]
            chain += [(T(row.get('peer')) != '' and ct > 0 and ct != T_NZ, '注意：填了对方账户，类别却不是内部转账（对方账户不算）'),
                      (a > 0 and bal != '' and bal < -0.005 and self.acc[max(1, a) - 1]['type'] != 6,
                       '注意：记到这一行余额是负数（查一下有没有漏记收入）')]
            r['tip'] = first_msg(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        self.rows['zj'] = out

    def do_fy(self, rows):
        out = []
        for row in rows:
            du = dval(row.get('date'))
            mi = self.mi_of(du)
            ui = self.vidx(row.get('unit'), self.unit_names, self.unit_ok)
            ci = self.vidx(row.get('cat'), self.cat_names, self.cat_ok)
            ct = self.cat[ci - 1]['type'] if ci > 0 else 0
            bmon = row['bmon'] if given(row, 'bmon') else (dt.date(du.year, du.month, 1) if du else '')
            bm = self.mon(dval(bmon)) if (isdate(bmon) or num(bmon)) else (mi if T(bmon) == '' else -1)
            n = row['n'] if given(row, 'n') else (1 if du else '')
            nu = INT(n) if num(n) else (1 if T(n) == '' else 0)
            amtu = N(row.get('amt'))
            bci = self.co_of(row, du is not None)
            pi = self.proj_of(row.get('proj')) if HAS_PROJ else 0
            ok = 1 if (1 <= mi <= N_MON and ui > 0 and ct in (T_FY, T_QS) and num(row.get('amt')) and 1 <= bm <= N_MON and nu >= 1
                       and bci > 0 and pi >= 0 and (pi == 0 or ct != T_FY or nu == 1)) else 0
            r = dict(du=du, mi=mi, ui=ui, ci=ci, ct=ct, bm=bm, nu=nu, em=bm + nu - 1, amtu=amtu, monthly=amtu / nu if nu > 0 else 0,
                     bci=bci, ok=ok, bmon=bmon, n=n, pi=pi)
            chain = self.base_chain(row, du, ('unit', 'cat', 'amt'))
            chain += [(du is not None and T(row.get('unit')) == '', '没填往来单位（欠谁的）'),
                      (ui < 0, '往来单位不在【往来单位】表里'),
                      (du is not None and T(row.get('cat')) == '', '没选收支类别'),
                      (ci < 0, '收支类别不在【基础资料】里'),
                      (ci > 0 and ct not in (T_FY, T_QS), '这里只记费用、其他收入类的类别'),
                      (du is not None and not num(row.get('amt')), '金额要填数字'),
                      (bm < 0 or (du is not None and (bm < 1 or bm > N_MON)), '归属月份不对（填 2027-1 这样的月份，要在开账以后）'),
                      (du is not None and nu < 1, '摊销月数填 1 以上的整数')]
            if MULTI:
                chain.append((du is not None and bci <= 0, '公司不在【基础资料】的公司里'))
            if HAS_PROJ:
                chain += [(pi < 0, '项目不在【' + PJ + '】表里'),
                          (pi > 0 and ct == T_FY and nu != 1, '记到项目的不能分摊（摊销月数空着或填 1）'),
                          (pi > 0 and ct == T_QS, '注意：其他收入不按项目算（项目不算）')]
            chain.append((du is not None and bm + nu - 1 > N_MON, '注意：摊销到这套账以后的月份（以后的不算）'))
            r['tip'] = first_msg(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        self.rows['fy'] = out

    def do_tz(self, rows):
        out = []
        for row in rows:
            du = dval(row.get('date'))
            mi = self.mi_of(du)
            ui = self.vidx(row.get('unit'), self.unit_names, self.unit_ok)
            tc = code_of_(row.get('type'), TZ_TYPES)
            bci = self.co_of(row, du is not None)
            ok = 1 if 1 <= mi <= N_MON and ui > 0 and tc > 0 and num(row.get('amt')) and bci > 0 else 0
            r = dict(du=du, mi=mi, ui=ui, tc=tc, amtu=N(row.get('amt')), bci=bci, ok=ok)
            chain = self.base_chain(row, du, ('unit', 'type', 'amt'))
            chain += [(du is not None and T(row.get('unit')) == '', '没填往来单位'),
                      (ui < 0, '往来单位不在【往来单位】表里'),
                      (du is not None and tc <= 0, '类型只选 ' + '、'.join(TZ_TYPES)),
                      (du is not None and not num(row.get('amt')), '金额要填数字（正数）')]
            if MULTI:
                chain.append((du is not None and bci <= 0, '公司不在【基础资料】的公司里'))
            chain.append((num(row.get('amt')) and row['amt'] < 0, '注意：金额是负数（反方向调）'))
            r['tip'] = first_msg(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        self.rows['tz'] = out

    def do_fp(self, rows):
        out = []
        seen = {}
        for i, row in enumerate(rows):
            du = dval(row.get('date'))
            mi = self.mi_of(du)
            di = code_of_(row.get('dir'), FP_DIRS)
            ui = self.vidx(row.get('unit'), self.unit_names, self.unit_ok)
            if given(row, 'tot'):
                tot = row['tot']
            else:
                tot = '' if T(row.get('amt')) == '' and T(row.get('tax')) == '' else N(row.get('amt')) + N(row.get('tax'))
            bci = self.co_of(row, du is not None)
            nk = '' if T(row.get('no')) == '' else f'{di}#{T(row["no"])}'
            dup = nk != '' and seen.setdefault(nk, i) != i
            ok = 1 if 1 <= mi <= N_MON and di > 0 and ui > 0 and num(tot) and bci > 0 and not dup else 0
            r = dict(du=du, mi=mi, di=di, ui=ui, tot=tot, totu=tot if num(tot) else 0, bci=bci, nk=nk, ok=ok,
                     amt=N(row.get('amt')), tax=N(row.get('tax')))
            chain = self.base_chain(row, du, ('dir', 'unit', 'no', 'amt', 'tax'), '没填开票日期')
            chain += [(du is not None and di <= 0, '方向只选 开出（我们开给客户）、收到（供应商开给我们）'),
                      (du is not None and T(row.get('unit')) == '', '没填往来单位'),
                      (ui < 0, '往来单位不在【往来单位】表里'),
                      (du is not None and not numok(row.get('amt'), row.get('tax'), tot), '金额、税额要填数字'),
                      (dup, '发票号码重复（只算第一张）')]
            if MULTI:
                chain.append((du is not None and bci <= 0, '公司不在【基础资料】的公司里'))
            chain.append((du is not None and T(row.get('no')) == '', '注意：没填发票号码'))
            r['tip'] = first_msg(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        self.rows['fp'] = out

    def do_qc(self, rows):
        out = []
        for row in rows:
            it = code_of_(row.get('item'), QC_ITEMS)
            ui = self.vidx(row.get('unit'), self.unit_names, self.unit_ok)
            ok = 1 if it > 0 and ui >= 0 and num(row.get('amt')) else 0
            r = dict(it=it, ui=ui, amtu=N(row.get('amt')), ok=ok)
            r['tip'] = first_msg([(T(row.get('item')) == '' and any(T(row.get(k)) != '' for k in ('unit', 'amt')), '没选项目'),
                                  (it < 0, '项目只选下拉里的'),
                                  (ui < 0, '往来单位不在【往来单位】表里'),
                                  (it > 0 and not num(row.get('amt')), '金额要填数字'),
                                  (it in (1, 2) and ui == 0, '注意：借款最好填往来单位（借款汇总按单位列）')])
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        self.rows['qc'] = out

    def do_zc(self, rows):
        rows = list(rows)
        codes = [row.get('code') for row in rows] + [None] * (ZC_T.n - len(rows))
        out = []
        months_of = dict(FA_CATS)
        for i, row in enumerate(rows):
            code = T(codes[i])
            first = self.first_flag(codes, i)
            du = dval(row.get('date'))
            bm = 0 if du is None or du < self.open else self.mon(du)
            costu = N(row.get('cost'))
            rate = row['rate'] if given(row, 'rate') else (0.05 if code else '')
            rr_ = rate_of_(rate)
            rateu = 0 if rr_ == '' else rr_
            months = row['months'] if given(row, 'months') else (months_of.get(T(row.get('cat')), 0) if code else '')
            mu = max(0, INT(months)) if num(months) else 0
            before = du is not None and du < self.open
            done0 = min(mu, max(0, (self.open.year - du.year) * 12 + self.open.month - du.month - 1)) if du else mu
            if given(row, 'acc0'):
                acc0 = row['acc0']
            else:
                acc0 = (xround(costu * (1 - rateu) / max(1, mu) * done0, 2) if before else 0) if code else ''
            a0 = N(acc0) if before else 0
            sm = 1 if before else bm + 1
            rem = max(0, mu - done0) if before else mu
            monthly = max(0, costu * (1 - rateu) - a0) / rem if rem > 0 else 0
            dd = row.get('ddate')
            if isdate(dd) or num(dd):
                dm = -1 if dval(dd) < self.open else self.mon(dval(dd))
            else:
                dm = 0 if T(dd) == '' else -1
            em = 0 if rem <= 0 else (min(sm + rem - 1, dm) if dm > 0 else sm + rem - 1)
            use = T(row.get('use'))
            use_i = 2 if use == '' else code_of_(use, FA_USE)
            ui = self.vidx(row.get('unit'), self.unit_names, self.unit_ok)
            bci = self.co_of(row, code != '')
            ok = 1 if (first and du is not None and costu > 0 and mu >= 1 and use_i > 0 and ui >= 0 and bci > 0 and bm <= N_MON and dm >= 0
                       and (dm == 0 or dm >= bm) and numok(row.get('dprice'), acc0) and rr_ != '' and rateu < 1) else 0
            r = dict(first=first, du=du, bm=bm, costu=costu, rateu=rateu, mu=mu, a0=a0, sm=sm, rem=rem, monthly=monthly, em=em, dm=dm,
                     dpu=N(row.get('dprice')), use_i=use_i, ui=ui, bci=bci, ok=ok, code=code, name=T(row.get('name')), ddu=dval(dd),
                     cat=T(row.get('cat')), acc0=acc0, rate=rate, months=months)
            chain = [(code == '' and any(T(row.get(k)) != '' for k in ('name', 'date', 'cost', 'ddate', 'dprice')),
                      '没填编号（资金台帐付钱时填这个编号）'),
                     (code != '' and not first, '编号重复（只认第一个）'),
                     (code != '' and du is None, '购置日期要填日期'),
                     (code != '' and costu <= 0, '原值要填正数'),
                     (code != '' and (rr_ == '' or rateu >= 1), '残值率填 5% 这样'),
                     (code != '' and mu < 1, '折旧月数填 1 以上的整数'),
                     (use_i < 0, '用途只选 ' + '、'.join(FA_USE)),
                     (ui < 0, '供应商不在【往来单位】表里'),
                     (bm > N_MON, MON_MSG),
                     (dm < 0, '处置日期不对（要填开账以后的日期）'),
                     (dm > 0 and dm < bm, '处置日期早于购置日期'),
                     (not numok(row.get('dprice'), acc0), '处置价款、开账前已提要填数字')]
            if MULTI:
                chain.append((code != '' and bci <= 0, '公司不在【基础资料】的公司里'))
            chain += [(bm > 0 and N(acc0) != 0, '注意：开账以后买的，开账前已提不算'),
                      (code != '' and T(row.get('cat')) != '' and months_of.get(T(row.get('cat')), 0) == 0,
                       '注意：类别不在下拉里（折旧月数要自己填）')]
            r['tip'] = first_msg(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        self.rows['zc'] = out
        self.asset_codes = codes
        self.asset_ok = [r['ok'] for r in out] + [0] * (ZC_T.n - len(out))

    # ------------------------------------------------------------------ inventory rows
    def goods(self, row, r, price_key):
        ii = self.item_of(row.get('item'))
        r['ii'] = ii
        if given(row, 'price'):
            price = row['price']
        else:
            price = (self.item[ii - 1][price_key] if num(self.item[ii - 1][price_key]) else '') if ii > 0 else ''
        if given(row, 'amt'):
            amt = row['amt']
        else:
            amt = xround(row['qty'] * price, 2) if num(row.get('qty')) and num(price) else ''
        inv = row['inv'] if given(row, 'inv') else ('' if r['ui'] <= 0 else ('是' if self.unit[r['ui'] - 1]['invu'] == 1 else '否'))
        it = self.item[ii - 1] if ii > 0 else None
        r.update(price=price, amt=amt, qu=row['qty'] if num(row.get('qty')) else 0, amtu=amt if num(amt) else 0, inv=inv,
                 invu=1 if T(inv) == '是' else 0, iname=it['name'] if it else '', ispec=it['spec'] if it else '',
                 iunit=it['unit'] if it else '')
        return ii

    def goods_chain(self, row, r, who):
        return [(T(row.get('item')) != '' and r['ii'] < 0, '商品不在【商品】表里（编码或名称要一样）'),
                (r['ii'] > 0 and not num(row.get('qty')), '有商品要填数量'),
                (T(row.get('item')) == '' and T(row.get('qty')) != '', '填了数量没填商品'),
                (T(row.get('qty')) != '' and not num(row.get('qty')), '数量要填数字'),
                (r['du'] is not None and not num(r['amt']), '金额要填数字（单价空着时自己填金额）'),
                (r['ii'] > 0 and r['li'] <= 0, f'{who}位置要选【基础资料】的库存位置'),
                (T(r['inv']) not in ('', '是', '否'), '开票只填 是 或 否')]

    def goods_ok(self, row, r):
        return (r['ii'] > 0 and num(row.get('qty')) and r['li'] > 0) or (T(row.get('item')) == '' and T(row.get('qty')) == '')

    def do_cg(self, rows):
        out = []
        for row0 in rows:
            r = {}
            row = dict(row0)
            if WEIGH and not given(row0, 'qty'):
                gw, kw = row0.get('gw'), row0.get('kw')
                row['qty'] = None if (T(gw) == '' and T(kw) == '') else (N(gw) - N(kw) if numok(gw, kw) else None)
                r['qty'] = '' if row['qty'] is None else row['qty']
            du = dval(row.get('date'))
            r['du'] = du
            r['mi'] = self.mi_of(du)
            if HAS_SUPP and T(row.get('unit')) == '':      # an empty row (no date) points to no one
                r['ui'] = 0 if du is None else (self.supp if self.supp > 0 else -2)
            else:
                r['ui'] = self.vidx(row.get('unit'), self.unit_names, self.unit_ok)
            ii = self.goods(row, r, 'buy')
            loc = row['loc'] if given(row, 'loc') else (T(self.loc[self.loc_buy - 1]) if ii > 0 else '')
            r['loc'] = loc
            r['li'] = 0 if T(loc) == '' else self.idx(loc, self.loc)
            r['bci'] = self.co_of(row, du is not None)
            r['pi'] = self.proj_of(row.get('proj')) if HAS_PROJ else 0
            r['ok'] = 1 if (1 <= r['mi'] <= N_MON and r['ui'] > 0 and self.goods_ok(row, r) and num(r['amt']) and r['bci'] > 0
                            and T(r['inv']) in ('', '是', '否') and r['pi'] >= 0) else 0
            chain = self.base_chain(row0, du, ('unit', 'item') + (('gw', 'kw') if WEIGH else ('qty',)))
            if HAS_SUPP:
                chain += [(du is not None and r['ui'] == -2, '没填供应商（散户在【基础资料】① 设好散户供应商）'),
                          (r['ui'] == -1, '供应商不在【往来单位】表里')]
            else:
                chain += [(du is not None and T(row.get('unit')) == '', '没填供应商'),
                          (r['ui'] < 0, '供应商不在【往来单位】表里')]
            if WEIGH:
                chain.append((not numok(row0.get('gw'), row0.get('kw')), '毛重、扣重要填数字'))
            chain += self.goods_chain(row, r, '入库')
            if MULTI:
                chain.append((du is not None and r['bci'] <= 0, '公司不在【基础资料】的公司里'))
            if HAS_PROJ:
                chain.append((r['pi'] < 0, '项目不在【' + PJ + '】表里'))
            chain += [(du is not None and T(row.get('item')) == '' and num(r['amt']) and r['pi'] == 0,
                       '注意：没填商品，只记金额（进货运费、差价，记营业成本）'),
                      (ii > 0 and self.item[ii - 1]['stop'] != '', '注意：这个商品停用了')]
            r['tip'] = first_msg(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        self.rows['cg'] = out

    def do_bj(self, rows):
        out = []
        self.bj_keys, self.bj_price = [], {}
        for row in rows:
            du = dval(row.get('date'))
            ii = self.item_of(row.get('item'))
            pr = row.get('price')
            ok = 1 if (du is not None and ii > 0 and num(pr) and pr >= 0) else 0
            key = ii * 100000 + serial(du) if ok else 0
            it = self.item[ii - 1] if ii > 0 else None
            chain = [(T(row.get('date')) != '' and du is None, DATE_BAD_),
                     (du is None and (T(row.get('item')) != '' or T(pr) != ''), '没填起用日期'),
                     (du is not None and ii == 0, '没填商品'),
                     (ii < 0, '商品不在【商品】表里'),
                     (du is not None and (not num(pr) or pr < 0), '报价要填数字'),
                     (key > 0 and key in self.bj_keys, '注意：这个商品同一天有两个报价（只认上面那一行）')]
            tip = first_msg(chain)
            out.append(dict(du=du, ii=ii, key=key, pu=pr if ok else 0, ok=ok, tip=tip, err=1 if is_red(tip) else 0,
                            iname=it['name'] if it else '', iunit=it['unit'] if it else ''))
            if key and key not in self.bj_price:
                self.bj_price[key] = pr
            self.bj_keys.append(key)
        self.rows['bj'] = out

    def do_xs(self, rows):
        out = []
        for row in rows:
            r = {}
            du = dval(row.get('date'))
            r['du'] = du
            r['mi'] = self.mi_of(du)
            if T(row.get('unit')) == '':
                ui = 0 if du is None else (self.retail if self.retail > 0 else -2)
            else:
                ui = self.vidx(row.get('unit'), self.unit_names, self.unit_ok)
            r['ui'] = ui
            ii = self.goods(row, r, 'sell')
            if DISC or QUOTE:
                qk = 0
                if QUOTE and ii > 0:
                    lo, hi = ii * 100000, ii * 100000 + (serial(du) if du else 0)
                    ks = [k for k in self.bj_keys if lo <= k <= hi]
                    qk = max(ks) if ks else 0
                if QUOTE:
                    r['qk'] = qk
                if not given(row, 'price'):
                    if ii > 0:
                        base = self.bj_price[qk] if qk > 0 else self.item[ii - 1]['sell']
                        dsc = self.unit[ui - 1]['discu'] if (DISC and ui > 0) else 0
                        price = (xround(base * (1 - dsc), 2) if DISC else base) if num(base) else ''
                    else:
                        price = ''
                    r['price'] = price
                    if not given(row, 'amt'):
                        amt = xround(row['qty'] * price, 2) if num(row.get('qty')) and num(price) else ''
                        r.update(amt=amt, amtu=amt if num(amt) else 0)
            if given(row, 'ch'):
                ch = row['ch']
            elif du is None:
                ch = ''
            else:
                k = self.unit[ui - 1]['chi'] if ui > 0 and self.unit[ui - 1]['chi'] > 0 else 1
                ch = T(self.ch[k - 1])
            r['ch'] = ch
            r['chi'] = 0 if T(ch) == '' else self.idx(ch, self.ch)
            if given(row, 'loc'):
                loc = row['loc']
            else:
                loc = T(self.loc[(self.chloc[r['chi'] - 1] if r['chi'] > 0 else 1) - 1]) if ii > 0 else ''
            r['loc'] = loc
            r['li'] = 0 if T(loc) == '' else self.idx(loc, self.loc)
            r['bci'] = self.co_of(row, du is not None)
            r['ok'] = 1 if (1 <= r['mi'] <= N_MON and ui > 0 and r['chi'] > 0 and self.goods_ok(row, r) and num(r['amt'])
                            and r['bci'] > 0 and T(r['inv']) in ('', '是', '否')) else 0
            chain = self.base_chain(row, du, ('unit', 'item', 'qty'))
            chain += [(du is not None and ui == -2, '没填客户（零售的客户在【基础资料】① 设好零售客户）'),
                      (ui == -1, '客户不在【往来单位】表里'),
                      (du is not None and r['chi'] <= 0, '收入项目要选【基础资料】的收入项目')] + self.goods_chain(row, r, '出库')
            if MULTI:
                chain.append((du is not None and r['bci'] <= 0, '公司不在【基础资料】的公司里'))
            chain += [(du is not None and T(row.get('item')) == '' and num(r['amt']), '注意：没填商品，只记金额（运费、抹零、折让，记收入）'),
                      (ii > 0 and self.item[ii - 1]['stop'] != '', '注意：这个商品停用了')]
            r['tip'] = first_msg(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        self.rows['xs'] = out

    def do_kt(self, rows):
        out = []
        for row in rows:
            du = dval(row.get('date'))
            mi = self.mi_of(du)
            tc = code_of_(row.get('type'), KT_TYPES)
            ii = self.item_of(row.get('item'))
            lfi = 0 if T(row.get('lf')) == '' else self.idx(row['lf'], self.loc)
            lti = 0 if T(row.get('lt')) == '' else self.idx(row['lt'], self.loc)
            hv = 1 if num(row.get('amt')) else 0
            bci = self.co_of(row, du is not None)
            need_from = tc >= 1 and (tc == 1 or KT_DIR[tc - 1] == -1)
            need_to = tc >= 1 and (tc == 1 or KT_DIR[tc - 1] == 1)
            qty_ok = num(row.get('qty')) and row['qty'] > 0
            pi = self.proj_of(row.get('proj')) if HAS_PROJ else 0
            ok = 1 if (1 <= mi <= N_MON and tc > 0 and ii > 0 and qty_ok and (not need_from or lfi > 0) and (not need_to or lti > 0)
                       and (tc != 1 or lfi != lti) and numok(row.get('amt')) and bci > 0 and (pi >= 0 or tc <= len(KT_BASE))) else 0
            r = dict(du=du, mi=mi, tc=tc, ii=ii, qu=row['qty'] if num(row.get('qty')) else 0, lfi=lfi, lti=lti, amtu=N(row.get('amt')),
                     hv=hv, bci=bci, ok=ok, iname=self.item[ii - 1]['name'] if ii > 0 else '', pi=pi)
            chain = self.base_chain(row, du, ('type', 'item', 'qty', 'amt'))
            chain += [(du is not None and tc <= 0, '类型只选 ' + '、'.join(KT_TYPES)),
                      (du is not None and ii == 0, '没填商品'),
                      (ii < 0, '商品不在【商品】表里'),
                      (du is not None and not qty_ok, '数量填正数（方向按类型）'),
                      (tc > 0 and need_from and lfi <= 0, '要选从哪个位置（【基础资料】的库存位置）'),
                      (tc > 0 and need_to and lti <= 0, '要选到哪个位置（【基础资料】的库存位置）'),
                      (tc == 1 and lfi > 0 and lfi == lti, '调拨的两个位置一样'),
                      (not numok(row.get('amt')), '金额要填数字')]
            if MULTI:
                chain.append((du is not None and bci <= 0, '公司不在【基础资料】的公司里'))
            if HAS_PROJ:
                chain += [(tc > len(KT_BASE) and pi < 0, '项目不在【' + PJ + '】表里'),
                          (T(row.get('proj')) != '' and 0 < tc <= len(KT_BASE), '注意：只有领用才按项目算（项目不算）')]
            chain.append((T(row.get('amt')) != '' and need_from, '注意：出库按当月平均成本算，金额不用填（不算）'))
            r['tip'] = first_msg(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        self.rows['kt'] = out

    def do_sc(self, rows):
        out = []
        for row in rows:
            du = dval(row.get('date'))
            mi = self.mi_of(du)
            tc = code_of_(row.get('type'), SC_TYPES)
            ii = self.item_of(row.get('item'))
            kc = self.item[ii - 1]['kc'] if ii > 0 else 0
            if given(row, 'loc'):
                loc = row['loc']
            else:
                loc = T(self.loc[(self.loc_out if tc == 2 else self.loc_mat) - 1]) if ii > 0 else ''
            li = 0 if T(loc) == '' else self.idx(loc, self.loc)
            if given(row, 'coef'):
                coef = row['coef']
            else:
                coef = self.item[ii - 1]['cfu'] if (tc == 2 and ii > 0) else ''
            cf = (coef if num(coef) else 1) if tc == 2 else 0
            bci = self.co_of(row, du is not None)
            qty_ok = num(row.get('qty')) and row['qty'] > 0
            mat_ok = tc == 2 or kc in (1, 2)
            out_ok = tc != 2 or kc == 3
            coef_ok = tc != 2 or (num(coef) and coef > 0)
            ok = 1 if (1 <= mi <= N_MON and tc > 0 and ii > 0 and qty_ok and li > 0 and mat_ok and out_ok and coef_ok and bci > 0) else 0
            r = dict(du=du, mi=mi, tc=tc, ii=ii, kc=kc, qu=row['qty'] if num(row.get('qty')) else 0, li=li, cf=cf, bci=bci, ok=ok,
                     batch=row.get('batch'),
                     loc=loc, coef=coef, iname=self.item[ii - 1]['name'] if ii > 0 else '', iunit=self.item[ii - 1]['unit'] if ii > 0 else '')
            chain = self.base_chain(row, du, ('type', 'item', 'qty'))
            chain += [(du is not None and tc <= 0, '类型只选 ' + '、'.join(SC_TYPES)),
                      (du is not None and ii == 0, '没填商品'),
                      (ii < 0, '商品不在【商品】表里'),
                      (du is not None and not qty_ok, '数量填正数'),
                      (ii > 0 and li <= 0, '位置要选【基础资料】的库存位置'),
                      (ii > 0 and tc == 2 and kc != 3, '产出的商品，【商品】表的类型要是「产品」'),
                      (ii > 0 and tc in (1, 3) and kc not in (1, 2), '领料、退料的商品，【商品】表的类型要是「原料」或「包材」'),
                      (not coef_ok, '分配系数要填正数')]
            if MULTI:
                chain.append((du is not None and bci <= 0, '公司不在【基础资料】的公司里'))
            r['tip'] = first_msg(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        self.rows['sc'] = out

    # ------------------------------------------------------------------ 项目
    def proj_of(self, x):
        if T(x) == '':
            return 0
        k = '#' + T(x)
        for keys in (self.pj_ck, self.pj_nk):
            if k in keys:
                p = keys.index(k) + 1
                return p if self.pj[p - 1]['ok'] == 1 else -1
        return -1

    def do_pj(self, rows):
        rows = (list(rows) + [{}] * PJ_T.n)[:PJ_T.n]
        key = lambda v: '' if T(v) == '' else '#' + T(v)
        ck = [key(x.get('code')) for x in rows]
        nk = [key(x.get('name')) for x in rows]
        self.pj = []
        for i, x in enumerate(rows):
            code = T(x.get('code'))
            cfirst = 0 if ck[i] == '' else (1 if ck.index(ck[i]) == i else 0)
            nfirst = 1 if nk[i] == '' else (1 if nk.index(nk[i]) == i else 0)
            ui = self.vidx(x.get('unit'), self.unit_names, self.unit_ok)
            if given(x, 'ch'):
                ch = x['ch']
            elif code == '':
                ch = ''
            else:
                k = self.unit[ui - 1]['chi'] if ui > 0 and self.unit[ui - 1]['chi'] > 0 else 1
                ch = T(self.ch[k - 1])
            chi = 0 if T(ch) == '' else self.idx(ch, self.ch)
            ddu = dval(x.get('ddate'))
            dm = 0 if ddu is None else (-1 if ddu < self.open else self.mon(ddu))
            nums = numok(x.get('chg'), x.get('c0'), x.get('r0'))
            cross = ck[i] != '' and ck[i] in nk and nk.index(ck[i]) != i
            bad = wild(code) or wild(T(x.get('name')))
            if MULTI:
                co = x['co'] if given(x, 'co') else (T(self.companies[0]) if code != '' else '')
                bci = self.vidx(co, self.companies, self.co_ok)
            else:
                bci = 1
            ok = 1 if (cfirst and nfirst and not cross and not bad and ui > 0 and chi > 0 and num(x.get('amt')) and nums
                       and 0 <= dm <= N_MON and bci > 0) else 0
            sd = x.get('sdate')
            sdate_bad = T(sd) != '' and not (isdate(sd) or num(sd))
            anyv = any(T(x.get(k)) != '' for k in ('name', 'unit', 'amt', 'ddate', 'c0'))
            chain = [(bad, WILD_MSG_),
                     (code == '' and anyv, '没填项目编号'),
                     (ck[i] != '' and not cfirst, '项目编号重复（只认第一个）'),
                     (not nfirst, '项目名称重复（只认第一个；同名的在名称里加上区别）'),
                     (cross, '编号跟别的项目的名称一样（认不出是哪个）'),
                     (ck[i] != '' and T(x.get('unit')) == '', '没填客户'),
                     (ui < 0, '客户不在【往来单位】表里'),
                     (ck[i] != '' and chi <= 0, '收入项目要选【基础资料】的收入项目'),
                     (ck[i] != '' and not num(x.get('amt')), '合同金额要填数字'),
                     (not nums, '增减项、开账前的成本和收款要填数字'),
                     (T(x.get('ddate')) != '' and ddu is None, DATE_BAD_),
                     (sdate_bad, DATE_BAD_),
                     (dm < 0, '（开账以前交付的，不用登记；不算）'),
                     (dm > N_MON, MON_MSG)]
            if MULTI:
                chain.append((ck[i] != '' and bci <= 0, '公司不在【基础资料】的公司里'))
            chain += [(ddu is not None and isdate(sd) and ddu < dval(sd), '注意：交付日期比签订日期早'),
                      (ok == 1 and ddu is None and N(x.get('r0')) > N(x.get('amt')) + N(x.get('chg')), '注意：开账前收的钱比合同金额多')]
            tip = first_msg(chain)
            self.pj.append(dict(code=code, name=T(x.get('name')), ck=ck[i], nk=nk[i], cfirst=cfirst, nfirst=nfirst, ui=ui, ch=ch, chi=chi,
                                ddu=ddu, dm=dm, c0u=N(x.get('c0')), r0u=N(x.get('r0')), bci=bci, ok=ok,
                                rev=(N(x.get('amt')) + N(x.get('chg'))) if ok else 0, amt=N(x.get('amt')), chg=N(x.get('chg')),
                                tip=tip, err=1 if is_red(tip) else 0))
        self.pj_ck, self.pj_nk = ck, nk

    # ------------------------------------------------------------------ 服务收入
    # ------------------------------------------------------------------ 货物进出
    def do_st(self, rows):
        out = []
        slocs = self.lists.get('sloc', [])
        for row in rows:
            tc = code_of_(row.get('type'), ST_TYPES)
            anyv = any(T(row.get(k)) != '' for k in ('unit', 'goods', 'qty'))
            du = (self.open if anyv else None) if tc == 3 else dval(row.get('date'))
            mi = self.mi_of(du)
            ui = self.vidx(row.get('unit'), self.unit_names, self.unit_ok)
            sloc = row['sloc'] if given(row, 'sloc') else (T(slocs[0]) if du is not None else '')
            li = 0 if T(sloc) == '' else self.idx(sloc, slocs)
            goods = T(row.get('goods'))
            qty_ok = num(row.get('qty')) and row['qty'] > 0
            qu = row['qty'] if num(row.get('qty')) else 0
            ok = 1 if (1 <= mi <= N_MON and tc > 0 and ui > 0 and goods != '' and not wild(goods) and qty_ok and li > 0) else 0
            sq = ((-1 if tc == 2 else 1) * qu) if ok else 0
            if ok:
                nxt = dt.date(du.year + (du.month // 12), du.month % 12 + 1, 1)
                tday = sq * ((nxt - du).days)
            else:
                tday = 0
            date = row.get('date')
            chain = [(T(date) != '' and du is None, DATE_BAD_),
                     (du is None and anyv, '没填日期'),
                     (du is not None and du < self.open, '（开账以前的不算；开账那天在库的货记「期初在库」）'),
                     (du is not None and self.mon(du) > N_MON, MON_MSG),
                     (du is not None and tc <= 0, '类型只选 ' + '、'.join(ST_TYPES)),
                     (du is not None and T(row.get('unit')) == '', '没填客户'),
                     (ui < 0, '客户不在【往来单位】表里'),
                     (du is not None and goods == '', '没填货物名称'),
                     (wild(goods), WILD_MSG_),
                     (du is not None and not qty_ok, '重量要填正数'),
                     (du is not None and li <= 0, '库房要选【基础资料】的库房'),
                     (tc == 3 and T(date) != '' and dval(date) != self.open, '注意：期初在库按开账日期算（日期可以不填）')]
            r = dict(du=du, mi=mi, tc=tc, ui=ui, li=li, qu=qu, ok=ok, sq=sq, qin=qu if (ok and tc != 2) else 0,
                     qout=qu if (ok and tc == 2) else 0, qmv=qu if (ok and tc != 3) else 0, tday=tday, sloc=sloc)
            r['tip'] = first_msg(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            out.append(r)
        self.rows['st'] = out

    def st_tday(self, ui, mi, du):
        R = self.rows['st']
        nxt = dt.date(du.year + (du.month // 12), du.month % 12 + 1, 1)
        days = (nxt - dt.date(du.year, du.month, 1)).days
        return (sum(r['sq'] for r in R if r['ui'] == ui and r['mi'] < mi) * days
                + sum(r['tday'] for r in R if r['ui'] == ui and r['mi'] == mi))

    def st_defaults(self, row, ui, mi, du, ch):
        if given(row, 'qty'):
            qty = row['qty']
        elif ui <= 0 or mi < 1 or mi > N_MON:
            qty = ''
        elif ch == STORE_FEE:
            qty = self.st_tday(ui, mi, du)
        elif ch == STORE_MOVE:
            qty = sum(r['qmv'] for r in self.rows['st'] if r['ui'] == ui and r['mi'] == mi)
        else:
            qty = ''
        if given(row, 'price'):
            price = row['price']
        elif ui <= 0:
            price = ''
        elif ch == STORE_FEE:
            price = self.unit[ui - 1]['sprice'] or ''
        elif ch == STORE_MOVE:
            price = self.unit[ui - 1]['mprice'] or ''
        else:
            price = ''
        return qty, price

    def do_sv(self, rows):
        out = []
        for row in rows:
            r = {}
            du = dval(row.get('date'))
            r['du'] = du
            r['mi'] = self.mi_of(du)
            ui = self.vidx(row.get('unit'), self.unit_names, self.unit_ok)
            r['ui'] = ui
            if given(row, 'ch'):
                ch = row['ch']
            elif du is None:
                ch = ''
            else:
                k = self.unit[ui - 1]['chi'] if ui > 0 and self.unit[ui - 1]['chi'] > 0 else 1
                ch = T(self.ch[k - 1])
            r['ch'] = ch
            r['chi'] = 0 if T(ch) == '' else self.idx(ch, self.ch)
            qty, price = row.get('qty'), row.get('price')
            if HAS_STORE:
                qty, price = self.st_defaults(row, ui, r['mi'], du, T(ch))
            r['qty'], r['price'] = ('' if qty is None else qty), ('' if price is None else price)
            if given(row, 'amt'):
                amt = row['amt']
            else:
                amt = xround(qty * price, 2) if num(qty) and num(price) else ''
            inv = row['inv'] if given(row, 'inv') else ('' if ui <= 0 else ('是' if self.unit[ui - 1]['invu'] == 1 else '否'))
            r.update(amt=amt, amtu=amt if num(amt) else 0, qu=qty if num(qty) else 0, inv=inv, invu=1 if T(inv) == '是' else 0)
            r['bci'] = self.co_of(row, du is not None)
            inv_ok = T(inv) in ('', '是', '否')
            r['ok'] = 1 if (1 <= r['mi'] <= N_MON and ui > 0 and r['chi'] > 0 and num(amt) and numok(qty, price)
                            and r['bci'] > 0 and inv_ok) else 0
            chain = self.base_chain(row, du, ('unit', 'no', 'content') if HAS_STORE else ('unit', 'qty', 'price'))
            chain += [(du is not None and T(row.get('unit')) == '', '没填客户'),
                      (ui < 0, '客户不在【往来单位】表里'),
                      (du is not None and r['chi'] <= 0, '收入项目要选【基础资料】的收入项目'),
                      (not numok(qty, price), '数量、单价要填数字'),
                      (du is not None and not num(amt), '金额要填数字（单价空着时自己填金额）'),
                      (not inv_ok, '开票只填 是 或 否')]
            if MULTI:
                chain.append((du is not None and r['bci'] <= 0, '公司不在【基础资料】的公司里'))
            r['tip'] = first_msg(chain)
            r['err'] = 1 if is_red(r['tip']) else 0
            r['no'] = T(row.get('no'))
            r['sales'] = T(row.get('sales'))
            out.append(r)
        self.rows['sv'] = out
