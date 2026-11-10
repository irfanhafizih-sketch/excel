"""Independent Python model of A107 (九家超市): the entry book's automatic columns and tips (class Entry) and every report figure
for one 首页 selection (class View). Written from the rules, not from the formulas: the test compares the two cell by cell.
Excel behaviour that matters is copied in the helpers (TRIM, text ↔ number, ROUND from 15 significant digits, DATE roll-over)."""
import datetime as dt
import re
from decimal import Decimal, ROUND_HALF_UP

from layout107 import *
from presets107 import CHANNELS, METHOD_MAP, DED_MODE
import tdata107 as T

D = dt.date
EPOCH = D(1899, 12, 30)


# ============================================================================= Excel-like helpers
def ser(v):
    """dates as Excel serial numbers; everything else unchanged"""
    if isinstance(v, dt.datetime):
        return (v.date() - EPOCH).days
    if isinstance(v, D):
        return (v - EPOCH).days
    return v


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def N(v):
    return v if isnum(v) else 0


def xtext(v):
    if v is None:
        return ''
    if isinstance(v, str):
        return v
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return f'{v:.15g}' if isinstance(v, float) else str(v)


def trim(v):
    return re.sub(' +', ' ', xtext(v)).strip(' ')


def xr(x, n=2):
    """ROUND as Excel / LibreOffice do it: 15 significant digits first, then half away from zero"""
    if not x:
        return 0.0
    x15 = float(f'{x:.15g}')
    return float(Decimal(repr(x15)).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def roundup0(x):
    import math
    return math.ceil(x) if x >= 0 else -math.ceil(-x)


def num(v):
    """IFERROR(--SUBSTITUTE(text, ",", ""), 0)"""
    if isnum(v):
        return v
    s = xtext(v).replace(',', '').replace('¥', '').replace('￥', '')
    try:
        return float(s)
    except ValueError:
        return 0


def _tonum(s):
    try:
        return int(float(s))
    except ValueError:
        return None


def xdate(y, m, d):
    """DATE(y, m, d) with roll-over, as a serial"""
    y, m = y + (m - 1) // 12, (m - 1) % 12 + 1
    return (D(y, m, 1) - EPOCH).days + d - 1


def datev(v):
    """a date cell, 20260105, or text like 2026-01-05 / 2026/01/05 → serial, else ''"""
    if isnum(v):
        if v >= 100000:
            t = xtext(v)
            p = (_tonum(t[0:4]), _tonum(t[4:6]), _tonum(t[6:8]))
            return '' if None in p else xdate(*p)
        return '' if v < 36526 else int(v)
    t = xtext(v)
    p = (_tonum(t[0:4]), _tonum(t[5:7]), _tonum(t[8:10]))
    return '' if None in p else xdate(*p)


def to_date(s):
    return EPOCH + dt.timedelta(days=int(s))


def ym_of(s):
    if not isnum(s):
        return 0
    d = to_date(s)
    return d.year * 100 + d.month


def mi_of(s):
    if not isnum(s):
        return 0
    d = to_date(s)
    return d.year * 12 + d.month - 1


def ym2mi(ym):
    return (ym // 100) * 12 + ym % 100 - 1


def mi2ym(mi):
    return (mi // 12) * 100 + mi % 12 + 1


def nonnum(v):
    return v not in (None, '') and not isnum(v)


def has_wild(s):
    return any(ch in s for ch in '*?~')


def pick(pairs):
    for cond, msg in pairs:
        if cond:
            return msg
    return ''


def find(lst, t):
    """MATCH(t, lst, 0): 1-based position of the first text equal to t (0 = none)"""
    if t == '':
        return 0
    tl = t.lower()
    for i, v in enumerate(lst):
        if isinstance(v, str) and v.lower() == tl:
            return i + 1
    return 0


WILD = '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'
TOTALS = ('合计', '总计', '小计', '合计:', '合计：')


# ============================================================================= the entry book
class Entry:
    def __init__(self, clean=False, cfg=None):
        self.cfg = dict(T.CFG0, **(cfg or {}))
        self.d = T.data(clean)
        self.open = ser(T.OPEN)
        self.open_mi, self.open_ym = mi_of(self.open), ym_of(self.open)
        self.gross_mode = 0 if self.cfg['ly'] == LY_MODES[1] else 1
        self.by_sales = 0 if self.cfg['alloc'] == ALLOC_MODES[1] else 1
        self.use_pos = 0 if self.cfg['poscost'] == POSCOST_MODES[1] else 1
        self.hdrs = {}
        self._base(); self._hs(); self._lb(); self._wl(); self._yg()
        self._zj(); self._sk(); self._zf(); self._fl(); self._jh()
        self._ly(); self._dz(); self._small(); self._fy(); self._gz(); self._assets(); self._qc(); self._acc()

    # ---------------------------------------------------------------- 基础资料
    def _base(self):
        st = list(T.STORES) + [(None,) * 7] * (N_ST - len(T.STORES))
        self.st_name = [s[0] for s in st]
        self.pos = [trim(s[0]) for s in st] + [PUB]
        self.ybkey = ['' if trim(s[0]) == '' else (trim(s[1]) or trim(s[0])) for s in st]
        self.nokey = ['' if trim(s[2]) == '' else '#' + trim(s[2]) for s in st]
        self.inv0 = [N(s[3]) for s in st]
        self.margin = [s[4] for s in st]
        self.w_u = [0 if trim(s[0]) == '' else (max(0, s[5]) if isnum(s[5]) else 1) for s in st]
        self.area = [N(s[6]) for s in st]
        self.n_st = sum(1 for s in st if trim(s[0]) != '')
        self.st_list = [trim(s[0]) for s in st if trim(s[0]) != ''] + [PUB]
        self.st_tip = []
        for k, s in enumerate(st):
            n = trim(s[0])
            rest = [x for x in s[1:] if x is not None]
            if n == '' and not rest:
                self.st_tip.append('')
                continue
            self.st_tip.append(pick([
                (n == '' and rest, '缺门店名称'),
                (n in (PUB, TOT), '门店名称不能叫「总部」「合计」'),
                (sum(1 for x in self.st_name if isinstance(x, str) and x == n) > 1, '门店名称重复了'),
                (has_wild(n), WILD),
                (self.ybkey[k] != '' and self.ybkey.count(self.ybkey[k]) > 1, '银豹门店名称重复了'),
                (self.nokey[k] != '' and self.nokey.count(self.nokey[k]) > 1, '银豹门店编号重复了'),
                (nonnum(s[3]), '开账库存要填数字'),
                (s[4] is not None and (not isnum(s[4]) or s[4] < 0 or s[4] >= 1), '预估毛利率填 0～1（25% 填 25%）'),
                (s[5] is not None and (not isnum(s[5]) or s[5] < 0), '分摊权重填 0 或正数'),
            ]))
        n_acc = ACC1 - ACC0 + 1
        acc = list(T.ACCOUNTS) + [(None,) * 4] * (n_acc - len(T.ACCOUNTS))
        self.acc_name = [a[0] for a in acc]
        self.acc_type = [a[1] for a in acc]
        self.acc_open = [N(a[3]) for a in acc]
        self.acc_unit_txt = [a[2] for a in acc]
        self.acc_unit = []
        self.acc_first = []
        for j, a in enumerate(acc):
            n = trim(a[0])
            u = trim(a[2])
            self.acc_unit.append(0 if n == '' else (HQ if u == '' else (find(self.pos, u) or HQ)))
            self.acc_first.append(0 if n == '' else (1 if find(self.acc_name[:j], n) == 0 else 0))
        # 分摊比例
        self.rt = []
        seen = []
        for d0, rs in self.d['ratios']:
            d0 = ser(d0)
            vals = [N(x) for x in rs] + [0] * (N_ST - len(rs))
            sm = sum(vals)
            mi = mi_of(d0) if isnum(d0) else None
            if not isnum(d0) or sm <= 0 or any(x < 0 for x in vals):
                key = -1
            else:
                key = -1 if mi in seen else mi
            seen.append(key)
            tip = pick([
                (not isnum(d0) and any(isnum(x) for x in rs), '起用月份没填（这行不算）'),
                (any(x < 0 for x in vals), '比例不能是负数（这行不算）'),
                (isnum(d0) and sm <= 0, '比例都没填（这行不算）'),
                (isnum(d0) and key == -1, '起用月份跟上面重复了（只算上面那行）'),
                (isnum(d0) and mi < self.open_mi, '注意：起用月份在开账以前（开账那个月起照这行算）'),
            ])
            self.rt.append(dict(mi=key, vals=vals, tip=tip))

    def unit_of(self, x, blank):
        t = trim(x)
        return blank if t == '' else find(self.pos, t)

    def store_only(self, x):
        t = trim(x)
        if t == '':
            return 0
        return find(self.st_name, t) or find(self.ybkey, t)

    def store_of(self, nm, no):
        byno = 0 if no == '' else find(self.nokey, '#' + no)
        if nm != '':
            return find(self.st_name, nm) or find(self.ybkey, nm) or byno
        return byno

    # ---------------------------------------------------------------- 核算设置
    def _hs(self):
        self.ch_name = [c[0] for c in CHANNELS]
        self.ch_mode = [CH_MODES.index(c[1]) + 1 if c[1] in CH_MODES else 0 for c in CHANNELS]
        self.ch_rate = [T.CH_RATE.get(c[0], 0) for c in CHANNELS]
        self.map_name = [m[0] for m in METHOD_MAP]
        self.map_ch = [find(self.ch_name, trim(m[1])) for m in METHOD_MAP]
        self.ded_mode = [DED_MODE[x] for x in DED_ITEMS]

    # ---------------------------------------------------------------- 收支类别
    def _lb(self):
        self.cat = []
        names = []
        for name, typ, _ in self.d['cats']:
            n = trim(name)
            tc = 0 if n == '' else (LB_TYPES.index(typ) + 1 if typ in LB_TYPES else DC)
            first = find(names, n) == 0
            rank = 0
            if tc in (1, 2) and first:
                rank = 1 + sum(1 for c in self.cat if c['tc'] == tc and c['rank'] > 0)
            line = 0 if rank == 0 else ((rank if rank <= N_EXP else N_EXP + 1) if tc == 2 else (100 + rank if rank <= N_INC else 100 + N_INC + 1))
            tip = pick([
                (n == '', '缺类别名称'),
                (not first, '类别重复了（只认第一个）'),
                (has_wild(n), WILD),
                (tc == DC, '类型不对（从下拉选；这个类别先算待查）'),
                (tc == 2 and rank > N_EXP, f'（费用类别超过 {N_EXP} 个，利润表并到「其他费用类别」）'),
                (tc == 1 and rank > N_INC, f'（收入类别超过 {N_INC} 个，利润表并到「其他收入类别」）'),
            ])
            self.cat.append(dict(name=name, tc=tc, rank=rank, line=line, tip=tip))
            names.append(name)
        self.cat_name = names

    def line_name(self, L):
        for c in self.cat:
            if c['line'] == L:
                return c['name']
        return ''

    # ---------------------------------------------------------------- 往来单位
    def _wl(self):
        self.wl = []
        names = []
        codeks = ['' if trim(p[0]) == '' else '#' + trim(p[0]) for p in self.d['parties']]
        for i, p in enumerate(self.d['parties']):
            code, name, kind, mode, days, rate, ar0, ap0, ot0 = p
            n = trim(name)
            first = 0 if n == '' else (1 if find(names, n) == 0 else 0)
            tip = pick([
                (n == '', '缺名称（这行不算）'),
                (first == 0, '名称重复了（只认第一个）'),
                (has_wild(n), WILD),
                (codeks[i] != '' and codeks.count(codeks[i]) > 1, '编码重复了'),
                (kind not in WL_KINDS, '类型选 供应商／客户／员工／个人／其他'),
                (nonnum(ar0) or nonnum(ap0) or nonnum(ot0) or nonnum(days), '期初、账期要填数字'),
                (rate is not None and (not isnum(rate) or rate < 0 or rate >= 1), '扣点率填 0～1（18% 填 18%）'),
                (kind == '供应商' and mode not in SUP_MODES, '注意：供应商的经营方式没选（购销／联营／代销）'),
            ])
            self.wl.append(dict(name=name, kind=kind or '', mode=mode or '', days=N(days), rate=rate, first=first, codek=codeks[i],
                                ar0=first * N(ar0), ap0=first * N(ap0), ot0=first * N(ot0), tip=tip))
            names.append(name)
        self.wl_name = names
        self.wl_codek = codeks

    def party(self, x):
        return find(self.wl_name, trim(x))

    # ---------------------------------------------------------------- 员工
    def _yg(self):
        self.emp = []
        names = [e[0] for e in self.d['emps']]
        ke = 0
        for e in self.d['emps']:
            name, store, post, state, base, allow, soc_p, fund_p, soc_c, fund_c = e
            n = trim(name)
            st = 0 if n == '' else self.unit_of(store, 0)
            ke += 1 if n != '' else 0
            money = [base, allow, soc_p, fund_p, soc_c, fund_c]
            tip = '' if n == '' else pick([
                (sum(1 for x in names if x == n) > 1, '姓名重复（只认第一个；同名的加字区分）'),
                (has_wild(n), WILD),
                (trim(store) == '', '缺门店（填门店名称或「总部」；工资表先不算）'),
                (st == 0, '门店不对（从下拉选；工资表先不算）'),
                (any(nonnum(x) for x in money), '金额要填数字'),
                (trim(state) not in ('', '在职', '离职'), '注意：状态填 在职 或 离职'),
            ])
            self.emp.append(dict(name=name, store=store, st=st, base=base, allow=allow, soc_p=soc_p, fund_p=fund_p, soc_c=soc_c,
                                 fund_c=fund_c, tip=tip, ke=ke))
        self.emp_name = names

    # ---------------------------------------------------------------- 资金流水
    def _zj(self):
        self.zj = []
        bal = {}
        tr_ = TC['内部转账']
        for r in self.d['zj']:
            g = lambda k: ser(r.get(k))
            date, acct, cat, party, ch, peer = g('date'), g('acct'), g('cat'), g('party'), g('ch'), g('peer')
            inc, out, fee = g('inc'), g('out'), g('fee')
            ai = find(self.acc_name, trim(acct))
            store = r['store'] if r.get('store') is not None else ('' if ai == 0 else self.pos[self.acc_unit[ai - 1] - 1])
            st = 0 if ai == 0 else (self.acc_unit[ai - 1] if trim(store) == '' else (find(self.pos, trim(store)) or HQ))
            ci = find(self.cat_name, trim(cat))
            chi = find(self.ch_name, trim(ch))
            rawt = self.cat[ci - 1]['tc'] if ci else None
            ct = 0 if ai == 0 else (DC if ci == 0 else (DC if (rawt == TC['收银到账'] and chi == 0) else rawt))
            line = self.cat[ci - 1]['line'] if ct in (1, 2) else 0
            pi = self.party(party)
            pe = find(self.acc_name, trim(peer))
            valid = ai > 0 and isnum(date) and date >= self.open
            net = N(inc) - N(out) if valid else 0
            fee_n = N(fee) if (valid and ct == TC['收银到账']) else 0
            gr = net + fee_n if ct == TC['收银到账'] else 0
            row = dict(date=date, acct_i=ai, st=st, store=store, cat_i=ci, ct=ct, line=line, party_i=pi, ch_i=chi, peer_i=pe, ym=ym_of(date),
                       mi=mi_of(date), net=net, fee_n=fee_n, gr=gr, acct=acct, memo=r.get('memo'), default_store=r.get('store') is None)
            self.zj.append(row)
            if ai:
                b = self.acc_open[ai - 1] + sum(x['net'] for x in self.zj if x['acct_i'] == ai) \
                    - sum(x['net'] for x in self.zj if x['peer_i'] == ai and x['ct'] == tr_)
            else:
                b = ''
            row['bal'] = b
            empty = date in (None, '') and trim(acct) == '' and N(inc) == 0 and N(out) == 0 and trim(cat) == ''
            row['tip'] = '' if empty else pick([
                (not isnum(date), '日期没填或不是日期（这笔不算）'),
                (isnum(date) and date < self.open, '日期在开账日期以前（开账前的余额填在期初；这笔不算）'),
                (trim(acct) == '', '缺账户（这笔不算）'),
                (ai == 0, '账户不在基础资料（这笔不算）'),
                (nonnum(inc) or nonnum(out) or nonnum(fee), '金额要填数字'),
                (N(inc) != 0 and N(out) != 0, '收入、支出只填一边'),
                (N(inc) + N(out) == 0, '缺金额'),
                (trim(store) != '' and find(self.pos, trim(store)) == 0, '门店不对（从下拉选门店或「总部」；先算总部）'),
                (trim(cat) == '', '缺类别（这笔先算待查）'),
                (ci == 0, '类别不在收支类别（这笔先算待查）'),
                (rawt == TC['收银到账'] and trim(ch) == '', '收银到账要选收银渠道（这笔先算待查）'),
                (trim(ch) != '' and chi == 0, '收银渠道不对（从下拉选）'),
                (ct == DC, '这个类别的类型不对：到收支类别选类型（这笔先算待查）'),
                (ct == tr_ and trim(peer) == '', '内部转账要填对方账户（这笔先算待查）'),
                (trim(peer) != '' and pe == 0, '对方账户不在基础资料（这笔先算待查）'),
                (pe > 0 and pe == ai, '对方账户不能是本账户'),
                (trim(peer) != '' and ct != tr_, '填了对方账户的话，类别要选内部转账'),
                (N(fee) != 0 and ct != TC['收银到账'], '手续费只在收银到账填（别的手续费记费用类别）'),
                (ct in (TC['付款'], TC['收款'], TC['往来']) and trim(party) == '', '付款、收款、往来要选往来单位（先算待查）'),
                (trim(party) != '' and pi == 0, '往来单位不在往来单位表（付款、收款、往来的先算待查）'),
                (trim(ch) != '' and ct != TC['收银到账'], '注意：填了收银渠道，但类别不是收银到账'),
                (ct == 1 and N(out) != 0, '注意：收入类别记在支出（退款可以，其他请看一下）'),
                (ct == 2 and N(inc) != 0, '注意：费用类别记在收入（退回可以，其他请看一下）'),
                (ai > 0 and N(b) < -0.005 and self.acc_type[ai - 1] != '个人代付', '注意：余额为负：期初没填或漏记收入'),
            ])

    # ---------------------------------------------------------------- 银豹导出贴上的表：通用
    def _paste(self, sheet, rows, ins, last, fields, amt_keys):
        """rows as pasted; returns one dict per row with the columns every paste sheet shares, and v() / has() to read fields"""
        n = col_no(last)
        miss = n + 1
        A, B = ANCHORS[sheet]
        cells_all = []
        hdrs = []
        for raw in rows:
            cells = [None if v == '' else ser(v) for v in raw] + [None] * (n - len(raw))
            cnt = lambda names: sum(1 for v in cells if isinstance(v, str) and v in names)
            is_hdr = 1 if (cnt(A) > 0 and cnt(B) > 0) else 0
            cells_all.append((cells, is_hdr))
            if is_hdr:
                p = {}
                for key, names in fields.items():
                    p[key] = miss
                    for nm_ in names:
                        j = find(cells, nm_)
                        if j:
                            p[key] = j
                            break
                p['_row'] = len(cells_all)
                hdrs.append(p)
        out = []
        hk, st_c, d_c = 0, '', ''
        for (cells, is_hdr), inp in zip(cells_all, ins):
            hk += is_hdr
            st_in, d_in = trim(inp.get('st_in')), ser(inp.get('d_in'))
            st_c = st_in if st_in != '' else ('' if is_hdr else st_c)
            d_c = int(d_in) if isnum(d_in) else ('' if is_hdr else d_c)
            slot = max(1, min(hk, N_HDR))
            P = hdrs[slot - 1] if slot <= len(hdrs) else {k: miss for k in fields}
            v = (lambda P, cells: (lambda key: cells[P[key] - 1] if P[key] <= n else None))(P, cells)
            has = (lambda P: (lambda key: P[key] != miss))(P)
            tot = 1 if any(isinstance(c, str) and c in TOTALS for c in cells) else (2 if all(trim(v(k)) == '' for k in amt_keys) else 0)
            nm = '' if hk == 0 else (trim(v('store')) if trim(v('store')) != '' else st_c)
            no = '' if hk == 0 else trim(v('no'))
            dv = v('date')
            d_raw = '' if hk == 0 else (dv if isnum(dv) else trim(dv))
            st = 0 if (is_hdr or hk == 0) else self.store_of(nm, no)
            data0 = is_hdr == 0 and 0 < hk <= N_HDR and tot == 0
            date = '' if not data0 else (datev(d_raw) if d_raw != '' else (d_c if isnum(d_c) else ''))
            st_name = '' if not data0 else (self.st_name[st - 1] if st > 0 else nm)
            empty = all(c is None for c in cells) and st_in == '' and d_in in (None, '')
            tips = [
                (is_hdr == 1, '（表头）'),
                (hk == 0, '（表头以前的行：标题等，不算）'),
                (hk > N_HDR, f'贴的次数太多（超过 {N_HDR} 个表头），这行不算：请换一本新的录入本'),
                (tot == 1, '（合计行，不算）'),
                (tot == 2, '（没有金额的行：标题、空行等，不算）'),
                (d_raw == '' and not isnum(d_c) and not has('date'), '导出没有日期栏：在右边「日期」填这一批的日期（这行不算）'),
                (d_raw != '' and not isnum(date) and st > 0, '日期认不出来（要像 2026-01-05 这样；这行不算）'),
                (not isnum(date), '（没有日期的行，不算）'),
                (st == 0 and nm == '' and no == '', '导出没有门店栏：在右边「门店」填这一批是哪家店（这行不算）'),
                (st == 0, '门店认不出来：基础资料填「银豹门店名称」或「银豹门店编号」，或在右边「门店」填（这行不算）'),
                (isnum(date) and date < self.open, '（开账以前的，不算）'),
            ]
            out.append(dict(cells=cells, is_hdr=is_hdr, hk=hk, st=st, date=date, ym=ym_of(date), mi=mi_of(date), tot=tot, data0=data0,
                            st_name=st_name, v=v, has=has, tips=tips, empty=empty, nm=nm, inp=inp, st_c=st_c, d_c=d_c, no=no, d_raw=d_raw))
        self.hdrs[sheet] = hdrs
        return out

    def _sk(self):
        rows, ins = self.d['sk']
        f = {'store': HDR['store'], 'no': HDR['no'], 'date': HDR['date'], 'sales': HDR['sales'], 'disc': HDR['disc'], 'ret': HDR['ret'],
             'rev': HDR['rev'], 'cost': HDR['cost'], 'gp': HDR['gp'], 'cnt': HDR['cnt'], 'topup': HDR['topup']}
        self.sk = self._paste(SK, rows, ins, SK_LAST, f, ['rev', 'sales'])
        seen = set()
        for r in self.sk:
            v, has = r['v'], r['has']
            if r['data0']:
                r['sales'], r['disc'], r['ret'] = num(v('sales')), abs(num(v('disc'))), abs(num(v('ret')))
                r['rev'] = num(v('rev')) if has('rev') else r['sales'] - r['disc'] - r['ret']
                r['cost'] = num(v('cost')) if has('cost') else (r['rev'] - num(v('gp')) if has('gp') else 0)
                r['cnt'], r['topup'] = num(v('cnt')), num(v('topup'))
            else:
                for k in ('sales', 'disc', 'ret', 'rev', 'cost', 'cnt', 'topup'):
                    r[k] = ''
            key = (r['st'], r['date'])
            r['use'] = 1 if (r['data0'] and r['st'] > 0 and isnum(r['date']) and r['date'] >= self.open and key not in seen) else 0
            if isnum(r['date']):
                seen.add(key)
            r['tip'] = '' if r['empty'] else pick(r['tips'] + [
                (r['use'] == 0, '（同一家店同一天贴过了，这行不算）'),
                (N(r['rev']) < 0, '注意：营业收入是负数'),
                (not has('rev') and not has('sales'), '注意：这一批没有实收、销售额栏'),
            ])

    def _zf(self):
        rows, ins = self.d['zf']
        f = {'method': HDR['method'], 'net': HDR['net'], 'gross': HDR['gross'], 'refund': HDR['refund'], 'store': HDR['store'],
             'no': HDR['no'], 'date': HDR['date']}
        self.zf = self._paste(ZF, rows, ins, ZF_LAST, f, ['net', 'gross'])
        seen = set()
        for r in self.zf:
            v, has = r['v'], r['has']
            m = trim(v('method')) if r['data0'] else ''
            j = find(self.map_name, m)
            chi = self.map_ch[j - 1] if j else 0
            r['method'], r['ch_i'] = m, chi
            r['ch'] = self.ch_name[chi - 1] if chi else ''
            r['mode'] = self.ch_mode[chi - 1] if chi else 0
            r['amt'] = (num(v('net')) if has('net') else num(v('gross')) - abs(num(v('refund')))) if r['data0'] else ''
            key = f'#{r["st"]}|{r["date"]}|{m}' if (r['st'] > 0 and isnum(r['date']) and m != '') else ''
            r['key'] = key
            r['use'] = 1 if (r['data0'] and r['st'] > 0 and isnum(r['date']) and m != '' and chi > 0 and r['date'] >= self.open
                             and key not in seen) else 0
            if key:
                seen.add(key)
            r['tip'] = '' if r['empty'] else pick(r['tips'] + [
                (m == '', '（没有支付方式的行，不算）'),
                (chi == 0, '这个支付方式在「核算设置」的对照表里没有：加上就算（这行不算）'),
                (r['use'] == 0, '（同一家店同一天这个支付方式贴过了，这行不算）'),
                (chi == N_CH, '（归到未分渠道，不单独算）'),
            ])

    def _fl(self):
        rows, ins = self.d['fl']
        f = {'cat': HDR['cat'], 'qty': HDR['qty'], 'amt': HDR['amt_fl'], 'cost': HDR['cost'], 'gp': HDR['gp'], 'store': HDR['store'],
             'no': HDR['no'], 'date': HDR['date']}
        self.fl = self._paste(FL, rows, ins, FL_LAST, f, ['amt'])
        seen, firsts, ck = set(), set(), 0
        cats = []
        for r in self.fl:
            v, has = r['v'], r['has']
            c = trim(v('cat')) if r['data0'] else ''
            r['cat'] = c
            cats.append(c)
            if r['data0']:
                r['qty'], r['amt'] = num(v('qty')), num(v('amt'))
                r['cost'] = num(v('cost')) if has('cost') else (r['amt'] - num(v('gp')) if has('gp') else 0)
            else:
                r['qty'] = r['amt'] = r['cost'] = ''
            key = (r['st'], r['date'], c.lower())
            r['use'] = 1 if (r['data0'] and r['st'] > 0 and isnum(r['date']) and c != '' and r['date'] >= self.open and key not in seen) else 0
            if isnum(r['date']) and c != '':
                seen.add(key)
        for r in self.fl:
            r['cat_i'] = find(cats, r['cat']) if r['use'] else 0
            r['first'] = 1 if (r['use'] and r['cat_i'] not in firsts) else 0
            if r['use']:
                firsts.add(r['cat_i'])
            ck += r['first']
            r['ck'] = ck
            r['tip'] = '' if r['empty'] else pick(r['tips'] + [
                (r['cat'] == '', '（没有分类的行，不算）'),
                (r['use'] == 0, '（同一家店同一天这个分类贴过了，这行不算）'),
                (has_wild(r['cat']), '注意：分类名称里有 * ? ~'),
            ])

    def _jh(self):
        rows, ins = self.d['jh']
        f = {'doc': HDR['doc'], 'store': HDR['store_jh'], 'no': HDR['no'], 'sup': HDR['sup'], 'supcode': HDR['supcode'],
             'date': HDR['date_jh'], 'amt': HDR['amt_jh'], 'type': HDR['type'], 'status': HDR['status'], 'item': HDR['item'],
             'qty': HDR['qty_jh']}
        self.jh = self._paste(JH, rows, ins, JH_LAST, f, ['amt'])
        seen = set()
        for r in self.jh:
            v = r['v']
            d0 = r['data0']
            pk = trim(r['inp'].get('sup_pick'))
            sname, scode = trim(v('sup')), trim(v('supcode'))
            byname = find(self.wl_name, sname)
            if not d0:
                pi = 0
            elif pk != '':
                pi = find(self.wl_name, pk)
            elif scode != '':
                pi = find(self.wl_codek, '#' + scode) or byname
            else:
                pi = byname
            raw = num(v('amt'))
            signed = -abs(raw) if '退' in xtext(v('type')) else raw
            r['doc'] = trim(v('doc')) if d0 else ''
            r['party_i'] = pi
            r['sup'] = '' if not d0 else (self.wl_name[pi - 1] if pi else sname)
            r['amt'] = signed if d0 else ''
            r['bad'] = 1 if (d0 and any(x in xtext(v('status')) for x in BAD_STATUS)) else 0
            if not d0 or r['st'] == 0:
                key = ''
            else:
                mid = r['doc'] if r['doc'] != '' else f'{int(N(r["date"]))}|{pi}'
                key = f'#{r["st"]}|{mid}|{trim(v("item"))}|{trim(v("qty"))}|{xr(N(r["amt"]), 2):.2f}'
            r['key'] = key
            r['use'] = 1 if (d0 and r['st'] > 0 and isnum(r['date']) and pi > 0 and r['bad'] == 0 and N(r['amt']) != 0
                             and r['date'] >= self.open and key not in seen) else 0
            if key:
                seen.add(key)
            empty = r['empty'] and pk == ''
            mode = self.wl[pi - 1]['mode'] if pi else ''
            r['tip'] = '' if empty else pick(r['tips'] + [
                (r['bad'] == 1, '（作废、未审核的单，不算）'),
                (pk != '' and pi == 0, '手选的供应商不在往来单位（这行不算）'),
                (sname == '' and scode == '', '没有供应商（在右边「供应商」手选；这行不算）'),
                (pi == 0, '供应商认不出来：先加进往来单位（名称或编码要一样），或在右边「供应商」手选（这行不算）'),
                (N(r['amt']) == 0, '（金额是 0，不算）'),
                (r['use'] == 0, '（同一家店同一张单贴过了，这行不算）'),
                (mode != '购销', '注意：这个供应商的经营方式不是购销（联营的请用联营结算）'),
            ])

    # ---------------------------------------------------------------- 联营结算、供应商对账
    def _ly(self):
        self.ly = []
        for r in self.d['ly']:
            g = lambda k: ser(r.get(k))
            date, sales, fees, d0, d1 = g('date'), g('sales'), g('fees'), g('d0'), g('d1')
            st = self.store_only(r.get('store'))
            pi = self.party(r.get('party'))
            rate0 = self.wl[pi - 1]['rate'] if pi else None
            rate = r['rate'] if 'rate' in r else (rate0 if isnum(rate0) else '')
            comm = r['comm'] if 'comm' in r else (xr(sales * rate, 2) if (isnum(sales) and isnum(rate)) else '')
            dd = d1 if isnum(d1) else (date if isnum(date) else '')
            ret = sales - N(comm) - N(fees) if isnum(sales) else ''
            use = 1 if (isnum(date) and date >= self.open and st > 0 and pi > 0 and isnum(sales) and (comm == '' or isnum(comm))
                        and (fees in (None, '') or isnum(fees))) else 0
            mode = self.wl[pi - 1]['mode'] if pi else ''
            empty = date in (None, '') and trim(r.get('store')) == '' and trim(r.get('party')) == '' and sales in (None, '')
            tip = '' if empty else pick([
                (not isnum(date), '结算日期没填或不是日期（这行不算）'),
                (isnum(date) and date < self.open, '结算日期在开账以前（开账时没结的填往来单位期初应付；这行不算）'),
                (st == 0, '门店不对（联营要选一家店；这行不算）'),
                (trim(r.get('party')) == '', '缺专柜（往来单位里的供应商；这行不算）'),
                (pi == 0, '专柜不在往来单位（这行不算）'),
                (not isnum(sales), '缺销售额（这行不算）'),
                (nonnum(comm) or nonnum(fees), '扣点、扣费要填数字（这行不算）'),
                (rate != '' and (not isnum(rate) or rate < 0 or rate >= 1), '注意：扣点率填 0～1'),
                (comm == '', '注意：没有扣点（往来单位没填扣点率，这里也没填）'),
                (N(ret) < 0, '注意：返还金额是负数'),
                (nonnum(d0) or nonnum(d1), '注意：期间要填日期'),
                (mode == '购销', '注意：这个供应商的经营方式是购销'),
            ])
            self.ly.append(dict(st=st, party_i=pi, dd=dd, ym=ym_of(dd), mi=mi_of(dd), use=use, rate=rate, comm=comm, ret=ret, tip=tip,
                                s_u=sales if use else 0, c_u=N(comm) + N(fees) if use else 0, r_u=ret if use else 0))

    def _dz(self):
        self.dz = []
        for r in self.d['dz']:
            date = ser(r.get('date'))
            st = self.unit_of(r.get('store'), HQ)
            pi = self.party(r.get('party'))
            ded = r['ded']
            total = sum(ded.values())
            due = r.get('due')
            pay = '' if (N(due) == 0 and total == 0) else N(due) - total
            ok = isnum(date) and date >= self.open and st > 0 and pi > 0
            by = lambda mode: sum(v for k, v in ded.items() if DED_MODE[k] == mode) if ok else 0
            cost, other, exp, oinc, dep = by('冲减成本'), by('其他业务收入'), by('冲减费用'), by('其他收入'), by('质保金')
            tip = pick([
                (not isnum(date), '对账日期没填或不是日期（这行不算）'),
                (isnum(date) and date < self.open, '对账日期在开账以前（这行不算）'),
                (st == 0, '门店不对（从下拉选门店，总部的空着；这行不算）'),
                (trim(r.get('party')) == '', '缺供应商（这行不算）'),
                (pi == 0, '供应商不在往来单位（这行不算）'),
                (any(v < 0 for v in ded.values()), '注意：扣款有负数（退给供应商的？请看一下）'),
                (due is not None and N(pay) < 0, '注意：扣款比应付还多'),
            ])
            self.dz.append(dict(date=date, st=st, party_i=pi, ym=ym_of(date), mi=mi_of(date), total=total, pay=pay, cost=cost, other=other,
                                exp=exp, oinc=oinc, dep=dep, okt=cost + other + exp + oinc + dep, tip=tip, period=r.get('period')))

    # ---------------------------------------------------------------- 店间调拨、商品报损、库存调整、月末库存
    def _small(self):
        self.db, self.bs, self.kc, self.yk = [], [], [], []
        for r in self.d['db']:
            date, amt = ser(r.get('date')), r.get('amt')
            o, i_ = self.store_only(r.get('out')), self.store_only(r.get('inn'))
            ok = isnum(date) and date >= self.open and o > 0 and i_ > 0 and o != i_ and isnum(amt)
            tip = pick([
                (not isnum(date), '调拨日期没填或不是日期（这行不算）'),
                (isnum(date) and date < self.open, '（开账以前的，不算）'),
                (o == 0, '调出门店认不出来（这行不算）'),
                (i_ == 0, '调入门店认不出来（这行不算）'),
                (o == i_, '调出、调入是同一家店（这行不算）'),
                (not isnum(amt), '缺成本金额（这行不算）'),
                (isnum(amt) and amt < 0, '注意：成本金额是负数（退回调拨请把调出、调入对调）'),
            ])
            self.db.append(dict(out_st=o, in_st=i_, ym=ym_of(date), mi=mi_of(date), val=amt if ok else 0, tip=tip))
        for r in self.d['bs']:
            date, amt = ser(r.get('date')), r.get('amt')
            st = self.store_only(r.get('store'))
            ok = isnum(date) and date >= self.open and st > 0 and isnum(amt)
            tip = pick([
                (not isnum(date), '报损日期没填或不是日期（这行不算）'),
                (isnum(date) and date < self.open, '（开账以前的，不算）'),
                (st == 0, '门店认不出来（这行不算）'),
                (not isnum(amt), '缺成本金额（这行不算）'),
                (trim(r.get('reason')) == '', '注意：没写报损原因'),
            ])
            self.bs.append(dict(st=st, ym=ym_of(date), mi=mi_of(date), val=amt if ok else 0, tip=tip))
        for r in self.d['kc']:
            date, amt, kind = ser(r.get('date')), r.get('amt'), r.get('kind')
            st = self.store_only(r.get('store'))
            pi = self.party(r.get('party'))
            ok = isnum(date) and date >= self.open and st > 0 and isnum(amt)
            delta = 0
            if ok:
                delta = {'盘盈': amt, '盘亏': -amt, '漏录进货': amt if pi > 0 else 0, '其他调整': amt}.get(kind, 0)
            lou = amt if (ok and kind == '漏录进货' and pi > 0) else 0
            tip = pick([
                (not isnum(date), '日期没填或不是日期（这行不算）'),
                (isnum(date) and date < self.open, '日期在开账以前（这行不算）'),
                (st == 0, '门店不对（一家店一行；这行不算）'),
                (kind not in KC_KINDS, '类型选 盘盈／盘亏／漏录进货／其他调整（这行不算）'),
                (not isnum(amt), '缺金额（这行不算）'),
                (kind == '漏录进货' and pi == 0, '漏录进货要填供应商（往来单位里的；这行不算）'),
                (kind != '其他调整' and isnum(amt) and amt < 0, '金额填正数（盘亏也填正数）'),
            ])
            self.kc.append(dict(date=date, st=st, ym=ym_of(date), mi=mi_of(date), delta=delta, lou=lou, party_i=pi, tip=tip))
        seen = set()
        for r in self.d['yk']:
            month, amt = ser(r.get('month')), r.get('amt')
            st = self.store_only(r.get('store'))
            ym = ym_of(month)
            okb = st > 0 and isnum(month) and isnum(amt) and mi_of(month) >= self.open_mi
            use = 1 if (okb and (st, ym) not in seen) else 0
            if use:
                seen.add((st, ym))
            tip = pick([
                (st == 0, '门店不对（这行不算）'),
                (not isnum(month), '月份没填或不是日期（这行不算）'),
                (not isnum(amt), '缺库存金额（这行不算）'),
                (mi_of(month) < self.open_mi, '月份在开账以前（开账库存填在基础资料；这行不算）'),
                (use == 0, '同一家店同一个月登记了两行（只算第一行）'),
            ])
            self.yk.append(dict(st=st, ym=ym, mi=mi_of(month), use=use, amt_u=amt if use else 0, tip=tip))

    # ---------------------------------------------------------------- 费用登记
    def _fy(self):
        self.fy = []
        for r in self.d['fy']:
            date, amt, months, start = ser(r.get('date')), r.get('amt'), r.get('months'), ser(r.get('start'))
            st = self.unit_of(r.get('store'), HQ)
            ci = find(self.cat_name, trim(r.get('cat')))
            ct = self.cat[ci - 1]['tc'] if ci else 0
            line = self.cat[ci - 1]['line'] if ct in (1, 2) else 0
            pi = self.party(r.get('party'))
            nmo = max(1, int(months)) if isnum(months) else 1
            s_ = mi_of(start) if isnum(start) else mi_of(date)
            okm = months is None or (isnum(months) and months >= 1)
            ok = (isnum(date) and date >= self.open and st > 0 and ct in (1, 2) and pi > 0 and isnum(amt) and amt != 0 and okm
                  and (start is None or isnum(start)) and s_ >= self.open_mi)
            tip = pick([
                (not isnum(date), '日期没填或不是日期（这行不算）'),
                (isnum(date) and date < self.open, '日期在开账以前（开账时欠的填往来单位期初应付；这行不算）'),
                (st == 0, '门店不对（填门店名称或「总部」，空着＝总部；这行不算）'),
                (trim(r.get('cat')) == '', '缺类别（这行不算）'),
                (ci == 0, '类别不在收支类别（这行不算）'),
                (ct not in (1, 2), '这里只登记费用、收入类别（付款、收款在资金流水记；这行不算）'),
                (not isnum(amt), '缺金额（这行不算）'),
                (amt == 0, '缺金额（这行不算）'),
                (not okm, '摊销月数填 1、2、3…（这行不算）'),
                (nonnum(start), '摊销起始月要填日期（这行不算）'),
                (s_ < self.open_mi, '摊销起始月在开账以前（开账前已摊的不用登记；这行不算）'),
                (trim(r.get('party')) == '', '要填往来单位：欠谁（员工垫付的填员工）（这行不算）'),
                (pi == 0, '往来单位不在往来单位表（这行不算）'),
                (trim(r.get('store')) == '', '注意：门店没填，算总部（每个月分摊到各店）'),
            ])
            self.fy.append(dict(date=date, st=st, cat_i=ci, ct=ct, line=line, party_i=pi, dm=mi_of(date) if ok else -1, s=s_ if ok else -1,
                                e=s_ + nmo - 1 if ok else -1, mamt=amt / nmo if isnum(amt) else '', mamt_u=amt / nmo if ok else 0,
                                amt_u=amt if ok else 0, ym=ym_of(date) if ok else 0, tip=tip, ok=ok))

    # ---------------------------------------------------------------- 工资表
    def _gz(self):
        self.gz = []
        seen = set()
        for r in self.d['gz']:
            month = ser(r.get('month'))
            ei = find(self.emp_name, trim(r.get('emp')))
            e = self.emp[ei - 1] if ei else None
            store = r['store'] if 'store' in r else ('' if not e else xtext(e['store']))
            st = 0 if not e else (e['st'] if trim(store) == '' else find(self.pos, trim(store)))
            dflt = lambda k: '' if (not e or N(e[k]) == 0) else e[k]
            val = {k: (r[k] if k in r else dflt(k)) for k in ('base', 'allow', 'soc_p', 'fund_p', 'soc_c', 'fund_c')}
            days, act = r.get('days'), r.get('act')
            absent = r['absent'] if 'absent' in r else (xr(N(val['base']) / days * (days - act), 2)
                                                        if (isnum(days) and days > 0 and isnum(act) and act < days) else '')
            ot, bonus, other, ded = r.get('ot'), r.get('bonus'), r.get('other'), r.get('ded')
            gross = '' if not e else xr(N(val['base']) + N(val['allow']) + N(ot) + N(bonus) + N(other) - N(absent) - N(ded), 2)
            if 'tax' in r:
                tax = r['tax']
            elif not e:
                tax = ''
            else:
                t = N(gross) - N(val['soc_p']) - N(val['fund_p']) - TAX_FREE
                tax = xr(max(0, max(t * a - b for a, b in TAX_BRACKETS)), 2)
            net = '' if not e else xr(N(gross) - N(val['soc_p']) - N(val['fund_p']) - N(tax), 2)
            ym = ym_of(month)
            okb = isnum(month) and ym >= self.open_ym and ei > 0 and st > 0
            ok = 1 if (okb and (ei, ym) not in seen) else 0
            if ok:
                seen.add((ei, ym))
            money = [val['base'], val['allow'], ot, bonus, other, absent, ded, val['soc_p'], val['fund_p'], tax, val['soc_c'], val['fund_c']]
            empty = month in (None, '') and trim(r.get('emp')) == ''
            tip = '' if empty else pick([
                (not isnum(month), '工资月份没填或不是日期（填那个月哪天都可以）'),
                (ym < self.open_ym, '（开账以前月份的不算：开账时还欠的工资填在期初余额）'),
                (trim(r.get('emp')) == '', '缺姓名'),
                (ei == 0, '姓名不在员工表（这行不算）'),
                (st == 0, '门店不对（从下拉选门店或「总部」；这行不算）'),
                (ok == 0, '这个人这个月上面已经有一行（只算上面那行）'),
                (any(nonnum(x) for x in money), '金额要填数字'),
                (nonnum(days) or nonnum(act), '出勤天数要填数字'),
                (N(net) < 0, '注意：实发是负数'),
            ])
            self.gz.append(dict(emp=r.get('emp'), emp_i=ei, store=store, st=st, ym=ym, mi=mi_of(month), ok=ok, gross=gross, tax=tax,
                                net=net, absent=absent, act=act, tip=tip, default_store='store' not in r, **{'v_' + k: v for k, v in val.items()},
                                cost=xr(N(gross) + N(val['soc_c']) + N(val['fund_c']), 2) if ok else 0,
                                wh=xr(N(val['soc_p']) + N(val['fund_p']) + N(tax) + N(val['soc_c']) + N(val['fund_c']), 2) if ok else 0,
                                net_u=N(net) if ok else 0))

    # ---------------------------------------------------------------- 固定资产、长期待摊
    def _assets(self):
        self.assets = []
        om = self.open_mi
        nos = [trim(r.get('no')) for r in self.d['gd']]
        for r in self.d['gd']:
            buy, cost, years, disp = ser(r.get('buy')), r.get('cost'), r.get('years'), ser(r.get('disp'))
            st = self.unit_of(r.get('store'), HQ)
            salv = xr(N(cost) * N(r.get('salv_rate')), 2)
            mdep = 0 if (N(cost) == 0 or N(years) <= 0) else xr((N(cost) - salv) / (years * 12), 2)
            s0 = mi_of(buy) + 1 if isnum(buy) else 0
            acq = mi_of(buy) if isnum(buy) else 0
            cap = N(cost) - salv
            pre = r.get('pre')
            if acq > 0 and acq >= om:
                base = 0
            else:
                base = min(cap, N(pre) if pre is not None else (min(om - s0, N(years) * 12) * mdep if (0 < s0 < om) else 0))
            s1 = 0 if s0 == 0 else max(s0, om)
            n = 0 if mdep <= 0 else max(0, roundup0(round((cap - base) / mdep, 6) - 0.01))
            last = 0 if n == 0 else s1 + n - 1
            adj = 0 if n == 0 else xr(cap - base - mdep * n, 2)
            di = mi_of(disp) if isnum(disp) else FAR
            end = 0 if n == 0 else min(last, di)
            cum_disp = 0 if di == FAR else base + mdep * max(0, end - s1 + 1) * (n > 0) + (adj if (n > 0 and last <= di) else 0)
            name = trim(r.get('name'))
            open_ = 1 if (st > 0 and 0 < acq < om and di >= om and N(cost) > 0 and name != '') else 0
            act = 1 if (name != '' and N(cost) > 0 and acq > 0 and st > 0 and di >= om) else 0
            no = trim(r.get('no'))
            tip = pick([
                (name == '', '缺资产名称（这行不算）'),
                (no != '' and nos.count(no) > 1, '资产编号重复了'),
                (st == 0, '门店不对（填门店名称或「总部」；这行不算）'),
                (not isnum(buy), '缺购置日期（这行不算）'),
                (N(cost) <= 0, '缺原值（这行不算）'),
                (N(years) <= 0, '缺折旧年限'),
                (N(r.get('salv_rate')) < 0 or N(r.get('salv_rate')) >= 1, '净残值率填 0～1 之间（5% 填 5%）'),
                (isnum(disp) and isnum(buy) and disp < buy, '处置日期早于购置日期'),
                (N(r.get('disp_amt')) != 0 and not isnum(disp), '填了处置价款，缺处置日期'),
                (pre is not None and acq >= om, '开账以后买的，开账前已提折旧不用填'),
                (di < om, '（开账前已处置，不计）'),
            ])
            self.assets.append(dict(kind=1, st=st, no=no, name=name, cat=r.get('kind') or '', buy=buy, cost=N(cost), mdep=mdep, s0=s0, salv=salv,
                                    s1=s1, n=n,
                                    last=last, adj=adj, end=end, di=di, base=base, cum_disp=cum_disp, acq=acq,
                                    disp_amt=N(r.get('disp_amt')), act=act, open=open_, onet=N(cost) - base if open_ else 0, tip=tip))
        for r in self.d['tx']:
            start, cost, months = ser(r.get('start')), r.get('cost'), r.get('months')
            st = self.unit_of(r.get('store'), HQ)
            mamt = 0 if (N(cost) == 0 or N(months) <= 0) else xr(N(cost) / N(months), 2)
            s0 = mi_of(start) if isnum(start) else 0
            acq = s0
            pre = r.get('pre')
            if acq > 0 and acq >= om:
                base = 0
            else:
                base = min(N(cost), N(pre) if pre is not None else (min(om - s0, N(months)) * mamt if (0 < s0 < om) else 0))
            s1 = 0 if s0 == 0 else max(s0, om)
            n = 0 if mamt <= 0 else max(0, roundup0(round((N(cost) - base) / mamt, 6) - 0.01))
            last = 0 if n == 0 else s1 + n - 1
            adj = 0 if n == 0 else xr(N(cost) - base - mamt * n, 2)
            name = trim(r.get('name'))
            open_ = 1 if (st > 0 and 0 < acq < om and N(cost) > 0 and name != '') else 0
            act = 1 if (name != '' and N(cost) > 0 and acq > 0 and st > 0) else 0
            tip = pick([
                (name == '', '缺项目名称（这行不算）'),
                (st == 0, '门店不对（填门店名称或「总部」；这行不算）'),
                (N(cost) <= 0, '缺原值（这行不算）'),
                (not isnum(start), '缺开始摊销月份（这行不算）'),
                (N(months) <= 0, '缺摊销月数'),
                (pre is not None and acq >= om, '开账以后开始的，开账前已摊不用填'),
            ])
            self.assets.append(dict(kind=2, st=st, no=trim(r.get('no')), name=name, cat='长期待摊', buy=start, cost=N(cost), mdep=mamt, s0=s0, s1=s1,
                                    n=n, last=last, adj=adj, end=last, di=FAR, base=base, cum_disp=0, acq=acq, disp_amt=0, act=act,
                                    open=open_, onet=N(cost) - base if open_ else 0, tip=tip))

    # ---------------------------------------------------------------- 期初余额、账户余额
    def qc(self, item, u=None):
        if u is None:
            return sum(v for (it, _), v in T.QC_DATA.items() if it == item)
        return T.QC_DATA.get((item, u), 0)

    def _qc(self):
        self.qc_sum = {}
        self.re_open = {}
        for u in range(1, HQ + 1):
            lines = [
                sum(self.acc_open[j] for j in range(len(self.acc_name)) if self.acc_unit[j] == u and self.acc_first[j] == 1),
                self.inv0[u - 1] if u <= N_ST else 0,
                sum(a['onet'] for a in self.assets if a['kind'] == 1 and a['st'] == u),
                sum(a['onet'] for a in self.assets if a['kind'] == 2 and a['st'] == u),
                sum(p['ar0'] - p['ap0'] + p['ot0'] for p in self.wl) if u == HQ else 0,
                self.qc('待到账营业款', u) - sum(self.qc(x, u) for x in ('会员储值余额', '购物卡券余额', '短期借款', '应付职工薪酬', '代扣社保个税')),
                -self.qc('实收资本', u),
            ]
            self.qc_sum[u] = lines
            self.re_open[u] = sum(lines)

    def _acc(self):
        tr_ = TC['内部转账']
        self.acc_bal = []
        for j, n in enumerate(self.acc_name):
            if trim(n) == '':
                self.acc_bal.append('')
                continue
            a = j + 1
            self.acc_bal.append(self.acc_open[j] + sum(x['net'] for x in self.zj if x['acct_i'] == a)
                                - sum(x['net'] for x in self.zj if x['peer_i'] == a and x['ct'] == tr_))
        self.acc_tip = []
        for j, n in enumerate(self.acc_name):
            n = trim(n)
            if n == '':
                self.acc_tip.append('')
                continue
            u = trim(self.acc_unit_txt[j])
            self.acc_tip.append(pick([
                (self.acc_first[j] == 0, '账户名称重复了（流水只算在第一个）'),
                (has_wild(n), WILD),
                (u != '' and find(self.pos, u) == 0, '所属不对（填门店名称或「总部」；先算总部）'),
                (self.acc_type[j] not in ACC_TYPES, '注意：类型没选（个人代付的余额为负＝公司欠他）'),
                (N(self.acc_bal[j]) < -0.005 and self.acc_type[j] != '个人代付', '注意：余额为负：期初没填或漏记收入'),
            ]))


# ============================================================================= report figures that do not depend on the 首页
EXPL = list(range(1, N_EXP + 1))
INCL = list(range(101, 101 + N_INC))
MODE_TXT = {1: '到账', 2: '冲预收', 3: '记费用', 4: '记应收'}
HOW_TXT = {1: '月末登记', 2: '银豹成本', 3: '预估毛利率', 4: '进货即成本'}


def add(dct, key, v):
    dct[key] = dct.get(key, 0) + v


class Model:
    def __init__(self, E):
        self.E = E
        self.win = list(range(E.open_mi, E.open_mi + WIN))
        self._index()
        self._kd()
        self._ft_parts()
        self._pl()
        self._ft()

    # ---------------------------------------------------------------- sums by unit and month
    def _index(self):
        E = self.E
        self.sk = {}
        self.skd = {}
        for r in E.sk:
            if r['use'] == 1:
                for k in ('rev', 'sales', 'disc', 'ret', 'cost', 'cnt', 'topup'):
                    add(self.sk, (r['st'], r['ym'], k), r[k])
                    add(self.skd, (r['st'], r['date'], k), r[k])
        self.zf = {}
        self.zfm = {}
        for r in E.zf:
            if r['use'] == 1:
                add(self.zf, (r['st'], r['ym'], r['ch_i']), r['amt'])
                add(self.zfm, (r['st'], r['ym'], r['mode']), r['amt'])
        self.lyx = {}
        for r in E.ly:
            for k in ('s_u', 'c_u', 'r_u'):
                add(self.lyx, (r['st'], r['ym'], k), r[k])
        self.dzx = {}
        for r in E.dz:
            for k in ('cost', 'other', 'exp', 'oinc', 'dep', 'okt'):
                add(self.dzx, (r['st'], r['ym'], k), r[k])
        self.bsx, self.kcx, self.din, self.dout, self.jhx, self.gzx = {}, {}, {}, {}, {}, {}
        for r in E.bs:
            add(self.bsx, (r['st'], r['ym']), r['val'])
        for r in E.kc:
            add(self.kcx, (r['st'], r['ym'], 'delta'), r['delta'])
            add(self.kcx, (r['st'], r['ym'], 'lou'), r['lou'])
        for r in E.db:
            add(self.din, (r['in_st'], r['ym']), r['val'])
            add(self.dout, (r['out_st'], r['ym']), r['val'])
        for r in E.jh:
            if r['use'] == 1:
                add(self.jhx, (r['st'], r['ym']), r['amt'])
        for r in E.gz:
            add(self.gzx, (r['st'], r['ym']), r['cost'])
        self.zjl, self.zjfee, self.zjct = {}, {}, {}
        for r in E.zj:
            if r['line']:
                add(self.zjl, (r['st'], r['ym'], r['line']), r['net'])
            add(self.zjfee, (r['st'], r['ym']), r['fee_n'])
            add(self.zjct, (r['st'], r['ym'], r['ct']), r['net'])

    def g(self, dct, *key):
        return dct.get(key, 0)

    def fyam(self, u, mi, line):
        return sum(r['mamt_u'] for r in self.E.fy if r['st'] == u and r['line'] == line and r['s'] <= mi <= r['e'])

    def dep(self, kind, u, X):
        """depreciation / amortisation of month X for unit u (or a set of units)"""
        units = u if isinstance(u, (set, frozenset)) else {u}
        out = 0
        for a in self.E.assets:
            if a['kind'] != kind or not a['act'] or a['n'] <= 0 or a['st'] not in units:
                continue
            if a['s1'] <= X <= a['end']:
                out += a['mdep']
            if a['last'] == X and a['last'] <= a['di']:
                out += a['adj']
        return out

    # ---------------------------------------------------------------- 库存底稿
    def _kd(self):
        E = self.E
        self.kd = {}
        for k in range(1, N_ST + 1):
            end = None
            mg = E.margin[k - 1]
            for i, mi in enumerate(self.win):
                ym = mi2ym(mi)
                jh = self.g(self.jhx, k, ym)
                din, dout = self.g(self.din, k, ym), self.g(self.dout, k, ym)
                loss = self.g(self.bsx, k, ym)
                adj, lou = self.g(self.kcx, k, ym, 'delta'), self.g(self.kcx, k, ym, 'lou')
                net = jh + din - dout - loss + adj
                sales = self.g(self.sk, k, ym, 'rev') - self.g(self.lyx, k, ym, 's_u')
                pcost = self.g(self.sk, k, ym, 'cost') if E.use_pos else 0
                regs = [r for r in E.yk if r['st'] == k and r['ym'] == ym and r['use'] == 1]
                reg = 1 if regs else 0
                regamt = sum(r['amt_u'] for r in E.yk if r['st'] == k and r['ym'] == ym)
                start = E.inv0[k - 1] if i == 0 else end
                if reg:
                    cogs, how = start + net - regamt, 1
                elif pcost != 0:
                    cogs, how = pcost, 2
                elif isnum(mg):
                    cogs, how = sales * (1 - mg), 3
                else:
                    cogs, how = net, 4
                end = start + net - cogs
                self.kd[(k, mi)] = dict(jh=jh, din=din, dout=dout, loss=loss, adj=adj, lou=lou, net=net, sales=sales, pcost=pcost,
                                        reg=reg, start=start, cogs=cogs, end=end, how=how)

    def kd_get(self, k, mi, key):
        x = self.kd.get((k, mi))
        return x[key] if x else 0

    # ---------------------------------------------------------------- 利润表 lines by unit and month (before the allocation)
    def _pl(self):
        E = self.E
        self.pl = {}
        for u in range(1, HQ + 1):
            for mi in self.win:
                ym = mi2ym(mi)
                g = lambda dct, *k: self.g(dct, u, ym, *k)
                L = {}
                L['pos'] = g(self.sk, 'rev')
                L['ly_sales'], L['ly_comm'], L['ly_ret'] = g(self.lyx, 's_u'), g(self.lyx, 'c_u'), g(self.lyx, 'r_u')
                L['ly_net'] = 0 if E.gross_mode else L['ly_ret']
                L['oth_biz'] = g(self.dzx, 'other')
                L['rev'] = L['pos'] - L['ly_net'] + L['oth_biz']
                L['cogs'] = self.kd_get(u, mi, 'cogs') if u <= N_ST else 0
                L['ly_cost'] = L['ly_ret'] if E.gross_mode else 0
                L['rebate'] = g(self.dzx, 'cost')
                L['cost'] = L['cogs'] + L['ly_cost'] - L['rebate']
                L['gross'] = L['rev'] - L['cost']
                L['loss'] = self.g(self.bsx, u, ym)
                L['count'] = -(g(self.kcx, 'delta') - g(self.kcx, 'lou'))
                L['disc'] = g(self.zfm, 3)
                L['wage'] = self.g(self.gzx, u, ym)
                for i in EXPL + [N_EXP + 1]:
                    L[f'exp_{i}' if i <= N_EXP else 'exp_x'] = -g(self.zjl, i) + self.fyam(u, mi, i)
                L['fee'] = self.g(self.zjfee, u, ym)
                L['cut'] = g(self.dzx, 'exp')
                L['dep'] = self.dep(1, u, mi)
                L['amort'] = self.dep(2, u, mi)
                L['opex'] = (L['loss'] + L['count'] + L['disc'] + L['wage'] + sum(L[f'exp_{i}'] for i in EXPL) + L['exp_x'] + L['fee']
                             - L['cut'] + L['dep'] + L['amort'])
                L['op'] = L['gross'] - L['opex']
                for i in INCL + [101 + N_INC]:
                    L[f'inc_{i - 100}' if i <= 100 + N_INC else 'inc_x'] = g(self.zjl, i) + self.fyam(u, mi, i)
                L['oinc'] = g(self.dzx, 'oinc')
                L['disp'] = sum(a['disp_pl'] for a in self.assets_disp() if a['st'] == u and a['disp_ym'] == ym)
                L['other'] = sum(L[f'inc_{i}'] for i in range(1, N_INC + 1)) + L['inc_x'] + L['oinc'] + L['disp']
                L['pre'] = L['op'] + L['other']
                L['self_sales'] = L['pos'] - L['ly_sales']
                L['sales_g'], L['disc_g'], L['ret_g'], L['cnt'] = g(self.sk, 'sales'), g(self.sk, 'disc'), g(self.sk, 'ret'), g(self.sk, 'cnt')
                self.pl[(u, mi)] = L

    def assets_disp(self):
        if not hasattr(self, '_ad'):
            out = []
            for a in self.E.assets:
                dy = (a['di'] // 12) * 100 + a['di'] % 12 + 1 if (a['act'] and a['di'] < FAR) else 0
                out.append(dict(a, disp_ym=dy, disp_pl=(a['disp_amt'] - (a['cost'] - a['cum_disp'])) if dy else 0))
            self._ad = out
        return self._ad

    # ---------------------------------------------------------------- 分摊底稿
    def _ft_parts(self):
        pass

    def _ft(self):
        E = self.E
        self.ft = {}
        for mi in self.win:
            ym = mi2ym(mi)
            hqpa = self.pl[(HQ, mi)]['pre']
            R = [self.g(self.sk, k, ym, 'rev') for k in range(1, N_ST + 1)]
            RS = sum(R)
            cands = [x['mi'] for x in E.rt] + [-1] * (RT1 - RT0 + 1 - len(E.rt))
            lt = max([c for c in cands if c <= mi])
            if lt < 0:
                r_ = list(E.w_u)
            else:
                r_ = [sum(x['vals'][k] for x in E.rt if x['mi'] == lt) for k in range(N_ST)]
            rS = sum(r_)
            s = []
            for k in range(N_ST):
                if E.by_sales == 1 and RS != 0:
                    s.append(R[k] / RS)
                else:
                    s.append(r_[k] / rS if rS > 0 else 0)
            a = [-hqpa * x for x in s]
            self.ft[mi] = dict(hqpa=hqpa, R=R, RS=RS, lt=lt, r=r_, rS=rS, s=s, a=a, ahq=-sum(a))
            for k in range(1, N_ST + 1):
                self.pl[(k, mi)]['alloc'] = a[k - 1]
                self.pl[(k, mi)]['profit'] = self.pl[(k, mi)]['pre'] - a[k - 1]
            self.pl[(HQ, mi)]['alloc'] = -sum(a)
            self.pl[(HQ, mi)]['profit'] = hqpa + sum(a)

    def plv(self, u, mi, key):
        x = self.pl.get((u, mi))
        return x[key] if x else 0


# ============================================================================= one look of the 首页
class View:
    def __init__(self, M, b4=None, d4=None, f4=None, stmt=None):
        self.M, self.E = M, M.E
        E = self.E
        today = (D.today() - EPOCH).days
        last = max([0] + [r['date'] for r in E.zj if isnum(r['date']) and r['date'] <= today] +
                   [r['date'] for r in E.sk if isnum(r['date']) and r['date'] <= today])
        self.y = int(b4) if b4 is not None else (to_date(last).year if last else D.today().year)
        self.m = max(1, min(12, int(d4))) if d4 is not None else (to_date(last).month if last else D.today().month)
        self.sel = TOT if trim(f4) == '' else trim(f4)
        self.si = 0 if self.sel == TOT else find(E.pos[:HQ], self.sel)
        y, m = self.y, self.m
        self.ym = y * 100 + m
        self.mi = y * 12 + m - 1
        self.y0 = y * 12
        self.yp = max(self.y0 - 1, E.open_mi - 1)
        self.month_start = xdate(y, m, 1)
        self.month_end = xdate(y, m + 1, 1) - 1
        self.prev_ym = (y - 1) * 100 + 12 if m == 1 else y * 100 + m - 1
        self.ly_ym = (y - 1) * 100 + m
        self.out_win = 1 if (self.mi < E.open_mi or self.mi > E.open_mi + WIN - 1) else 0
        self.stmt = stmt or (None, None, None)
        self.units_sel = set(range(1, HQ + 1)) if self.si == 0 else {self.si}
        self._assets()

    # ---------------------------------------------------------------- periods
    def months(self, p):
        if p == 'M':
            return [self.mi]
        if p == 'Y':
            return [x for x in range(self.y0, self.mi + 1)]
        if p == 'P':
            return [x for x in self.M.win if x < self.y0]
        return [self.y * 12 + p - 1] if p <= self.m else []

    def line(self, key, u, p):
        units = self.units_sel if u == 'S' else {u}
        if key == 'alloc' and u == 'S' and self.si == 0:
            return 0
        if key == 'profit' and u == 'S' and self.si == 0:
            return sum(self.M.plv(x, mi, 'pre') for x in units for mi in self.months(p))
        return sum(self.M.plv(x, mi, key) for x in units for mi in self.months(p))

    # ---------------------------------------------------------------- 资产底稿 at this view
    def _assets(self):
        E = self.E
        self.ad = []
        for a in self.M.assets_disp():
            def cumf(X):
                if not a['act']:
                    return 0
                return (a['base'] + a['mdep'] * max(0, min(X, a['end']) - a['s1'] + 1) * (a['n'] > 0)
                        + (a['adj'] if (a['n'] > 0 and a['last'] <= X and a['last'] <= a['di']) else 0))
            x = dict(a)
            x['cumA'], x['cumM'] = cumf(self.yp), cumf(self.mi)
            x['dep_m'] = 0 if not a['act'] else ((a['mdep'] if (a['n'] > 0 and a['s1'] <= self.mi <= a['end']) else 0)
                                                 + (a['adj'] if (a['n'] > 0 and a['last'] == self.mi and a['last'] <= a['di']) else 0))
            x['dep_y'] = x['cumM'] - x['cumA']
            x['heldA'] = 1 if (a['act'] and a['acq'] <= self.yp and a['di'] > self.yp) else 0
            x['heldM'] = 1 if (a['act'] and a['acq'] <= self.mi and a['di'] > self.mi) else 0
            x['dispA'] = a['disp_amt'] if (a['act'] and a['di'] <= self.yp) else 0
            x['dispM'] = a['disp_amt'] if (a['act'] and a['di'] <= self.mi) else 0
            x['newA'] = a['cost'] if (a['act'] and E.open_mi <= a['acq'] <= self.yp) else 0
            x['newM'] = a['cost'] if (a['act'] and E.open_mi <= a['acq'] <= self.mi) else 0
            x['show'] = 1 if (a['act'] and a['di'] >= self.y0 and a['acq'] <= self.mi) else 0
            self.ad.append(x)

    # ---------------------------------------------------------------- ym criteria
    def ok_ym(self, ym, X):
        """X: 'A' before the year, 'B' before the month, 'E' up to the month end, 'M' this month, 'Y' this year"""
        if X == 'A':
            return ym < y_m(self.y, 1)
        if X == 'B':
            return ym < self.ym
        if X == 'E':
            return ym <= self.ym
        if X == 'M':
            return ym == self.ym
        if X == 'Y':
            return y_m(self.y, 1) <= ym <= self.ym
        raise ValueError(X)

    # ---------------------------------------------------------------- 资金汇总
    def zb(self):
        E = self.E
        tr_ = TC['内部转账']
        rows = []
        for j, n in enumerate(E.acc_name):
            a = j + 1
            fo = E.acc_first[j]
            name = xtext(n)
            bal = lambda X: fo * (E.acc_open[j] + sum(r['net'] for r in E.zj if r['acct_i'] == a and self.ok_ym(r['ym'], X))
                                  - sum(r['net'] for r in E.zj if r['peer_i'] == a and r['ct'] == tr_ and self.ok_ym(r['ym'], X)))
            mz = [r for r in E.zj if r['ym'] == self.ym]
            inc = fo * sum(r['net'] for r in mz if r['acct_i'] == a and r['ct'] != tr_ and r['net'] > 0)
            out = -fo * sum(r['net'] for r in mz if r['acct_i'] == a and r['ct'] != tr_ and r['net'] < 0)
            tin = fo * (sum(r['net'] for r in mz if r['acct_i'] == a and r['ct'] == tr_ and r['net'] > 0)
                        - sum(r['net'] for r in mz if r['peer_i'] == a and r['ct'] == tr_ and r['net'] < 0))
            tout = fo * (-sum(r['net'] for r in mz if r['acct_i'] == a and r['ct'] == tr_ and r['net'] < 0)
                         + sum(r['net'] for r in mz if r['peer_i'] == a and r['ct'] == tr_ and r['net'] > 0))
            A_, B_ = bal('A'), bal('B')
            J_ = B_ + inc - out + tin - tout
            typ = xtext(E.acc_type[j])
            if name == '':
                note = ''
            elif fo == 0:
                note = '名称重复了（流水只算在第一个）'
            elif typ == '个人代付':
                note = '公司欠他（其他应付款）' if J_ < 0 else ('他欠公司（其他应收款）' if J_ > 0 else '')
            else:
                note = '余额为负，请检查' if J_ < -0.005 else ''
            u = E.acc_unit[j]
            rows.append(dict(name=name, type=typ, unit=('' if name == '' else E.pos[max(1, u) - 1]), A=A_, B=B_, inc=inc, out=out, tin=tin,
                             tout=tout, M=J_, note=note, u=u, cash=1 if (fo == 1 and typ != '个人代付') else 0,
                             df=1 if (fo == 1 and typ == '个人代付') else 0))
        return rows

    def zb_flows(self):
        """本月资金流向 by type × unit (row unit)"""
        E = self.E
        tr_ = TC['内部转账']
        types = [t for t in LB_TYPES if t != '内部转账'] + ['待查', '内部转账错']
        out = []
        for t in types:
            row = []
            for u in range(1, HQ + 1):
                if t == '待查':
                    pred = lambda r: r['ct'] == DC
                elif t == '内部转账错':
                    pred = lambda r: r['ct'] == tr_ and r['peer_i'] == 0
                else:
                    pred = (lambda c: (lambda r: r['ct'] == c))(TC[t])
                row.append(sum(r['net'] for r in E.zj if pred(r) and r['st'] == u and r['ym'] == self.ym))
            out.append(row)
        return out

    # ---------------------------------------------------------------- 渠道底稿
    def qd(self):
        """per channel j (1..12) and store k: P (A, B, m), T (A, B, m), N (A, B, M); company P, T, U, C, H"""
        E = self.E
        M = self.M
        res = {}
        crit = {'A': lambda ym: ym < y_m(self.y, 1), 'B': lambda ym: ym < self.ym, 'm': lambda ym: ym == self.ym}
        for j in range(1, N_CH + 1):
            mode = E.ch_mode[j - 1]
            co = {}
            for k in range(1, N_ST + 1):
                for c, f in crit.items():
                    if j < N_CH:
                        P = sum(v for (st, ym, ch), v in M.zf.items() if st == k and ch == j and f(ym))
                    else:
                        P = sum(v for (st, ym, kk), v in M.sk.items() if st == k and kk in ('rev', 'topup') and f(ym))
                        P = xr(P - sum(res[(i, k)]['P' + c] for i in range(1, N_CH)), 2)
                    Tg = sum(r['gr'] for r in E.zj if r['ch_i'] == j and r['st'] == k and f(r['ym']))
                    res.setdefault((j, k), {})['P' + c] = P
                    res[(j, k)]['T' + c] = Tg
            for c in ('A', 'B', 'm'):
                co['P' + c] = sum(res[(j, k)]['P' + c] for k in range(1, N_ST + 1))
                co['T' + c] = sum(res[(j, k)]['T' + c] for k in range(1, N_ST + 1))
                co['U' + c] = sum(r['gr'] for r in E.zj if r['ch_i'] == j and r['st'] == HQ and crit[c](r['ym']))
            to = 1 if mode == 1 else 0
            # 总部 receipts (U) go to the stores by what each still has pending (R = max(0, 收银 − its own 到账))
            per = {'A': lambda x: (x['PA'], x['TA']), 'B': lambda x: (x['PB'], x['TB']),
                   'M': lambda x: (x['PB'] + x['Pm'], x['TB'] + x['Tm'])}
            U = {'A': co['UA'], 'B': co['UB'], 'M': co['UB'] + co['Um']}
            for X, f in per.items():
                for k in range(1, N_ST + 1):
                    P_, T_ = f(res[(j, k)])
                    res[(j, k)]['R' + X] = max(0, to * P_ - T_)
                co['S' + X] = sum(res[(j, k)]['R' + X] for k in range(1, N_ST + 1))
                for k in range(1, N_ST + 1):
                    x = res[(j, k)]
                    P_, T_ = f(x)
                    x['N' + X] = to * P_ - T_ - (0 if co['S' + X] == 0 else U[X] * x['R' + X] / co['S' + X])
                CP = co['PA'] if X == 'A' else (co['PB'] if X == 'B' else co['PB'] + co['Pm'])
                CT = co['TA'] if X == 'A' else (co['TB'] if X == 'B' else co['TB'] + co['Tm'])
                co['C' + X] = to * CP - CT - U[X]
                co['H' + X] = -U[X] if co['S' + X] == 0 else 0
            co['mode'] = mode
            res[(j, 0)] = co
        return res

    # ---------------------------------------------------------------- 往来底稿
    def wd(self):
        E = self.E
        out = []
        for i, p in enumerate(E.wl):
            pi = i + 1
            fo = p['first']
            if not fo:
                out.append(dict(name=xtext(p['name']), kind=p['kind'], mode=p['mode'], first=0, **{k: 0 for k in (
                    'apA', 'apM', 'arA', 'arM', 'otA', 'otM', 'jh_y', 'ly_y', 'fy_y', 'ded_y', 'pay_y', 'overdue')}, show=0))
                continue
            r = dict(name=xtext(p['name']), kind=p['kind'], mode=p['mode'], first=1, ap0=p['ap0'])
            for d, X in (('A', 'A'), ('M', 'E')):
                ok = lambda ym: self.ok_ym(ym, X)
                r['ap' + d] = (p['ap0'] + sum(x['amt'] for x in E.jh if x['use'] == 1 and x['party_i'] == pi and ok(x['ym']))
                               + sum(x['r_u'] for x in E.ly if x['party_i'] == pi and ok(x['ym']))
                               + sum(x['lou'] for x in E.kc if x['party_i'] == pi and ok(x['ym']))
                               + sum(x['amt_u'] for x in E.fy if x['party_i'] == pi and x['ct'] == 2 and ok(x['ym']))
                               - sum(x['okt'] for x in E.dz if x['party_i'] == pi and ok(x['ym']))
                               + sum(x['net'] for x in E.zj if x['party_i'] == pi and x['ct'] == TC['付款'] and ok(x['ym'])))
                posar = sum(v for (st, ym, mode), v in self.M.zfm.items() if mode == 4 and ok(ym)) if r['name'] == POS_AR else 0
                r['ar' + d] = (p['ar0'] + sum(x['amt_u'] for x in E.fy if x['party_i'] == pi and x['ct'] == 1 and ok(x['ym']))
                               - sum(x['net'] for x in E.zj if x['party_i'] == pi and x['ct'] == TC['收款'] and ok(x['ym'])) + posar)
                r['ot' + d] = (p['ot0'] - sum(x['net'] for x in E.zj if x['party_i'] == pi and x['ct'] == TC['往来'] and ok(x['ym']))
                               - sum(x['dep'] for x in E.dz if x['party_i'] == pi and ok(x['ym'])))
            yy = lambda ym: self.ok_ym(ym, 'Y')
            r['jh_y'] = (sum(x['amt'] for x in E.jh if x['use'] == 1 and x['party_i'] == pi and yy(x['ym']))
                         + sum(x['lou'] for x in E.kc if x['party_i'] == pi and yy(x['ym'])))
            r['ly_y'] = sum(x['r_u'] for x in E.ly if x['party_i'] == pi and yy(x['ym']))
            r['fy_y'] = sum(x['amt_u'] for x in E.fy if x['party_i'] == pi and x['ct'] == 2 and yy(x['ym']))
            r['ded_y'] = sum(x['okt'] for x in E.dz if x['party_i'] == pi and yy(x['ym']))
            r['pay_y'] = -sum(x['net'] for x in E.zj if x['party_i'] == pi and x['ct'] == TC['付款'] and yy(x['ym']))
            lo, hi = self.month_end - p['days'], self.month_end
            win = lambda d_: isnum(d_) and lo < d_ <= hi
            recent = (sum(x['amt'] for x in E.jh if x['use'] == 1 and x['party_i'] == pi and win(x['date']))
                      + sum(x['r_u'] for x in E.ly if x['party_i'] == pi and win(x['dd']))
                      + sum(x['lou'] for x in E.kc if x['party_i'] == pi and win(x['date']))
                      + sum(x['amt_u'] for x in E.fy if x['party_i'] == pi and x['ct'] == 2 and win(x['date'])))
            r['overdue'] = 0 if (p['days'] <= 0 or r['apM'] <= 0.005) else max(0, r['apM'] - recent)
            r['show'] = 1 if any(abs(r[k]) > 0.005 for k in ('apA', 'apM', 'arA', 'arM', 'otA', 'otM', 'jh_y', 'pay_y', 'ded_y')) else 0
            out.append(r)
        return out

    # ---------------------------------------------------------------- 门店资产负债表
    def bs(self):
        E = self.E
        zb = self.zb()
        qd = self.qd()
        wd = self.wd()
        res = {}
        for d in ('M', 'A'):
            X = self.mi if d == 'M' else self.yp
            XC = 'E' if d == 'M' else 'A'
            ok = lambda ym: self.ok_ym(ym, XC)
            zs = lambda ct, extra=lambda r: True: sum(r['net'] for r in E.zj if r['ct'] == ct and extra(r) and ok(r['ym']))
            bal = (lambda r: r['M']) if d == 'M' else (lambda r: r['A'])
            H = {}
            for u in range(1, HQ + 1):
                h = {}
                h['cash'] = sum(bal(r) for r in zb if r['u'] == u and r['cash'] == 1)
                h['df_pos'] = sum(bal(r) for r in zb if r['u'] == u and r['df'] == 1 and bal(r) > 0)
                h['df_neg'] = -sum(bal(r) for r in zb if r['u'] == u and r['df'] == 1 and bal(r) < 0)
                if u <= N_ST:
                    h['pend'] = E.qc('待到账营业款', u) + sum(qd[(j, u)]['N' + d] for j in range(1, N_CH + 1))
                else:
                    h['pend'] = E.qc('待到账营业款', u) + sum(qd[(j, 0)]['H' + d] for j in range(1, N_CH + 1))
                hq = u == HQ
                for t in ('ar', 'ap', 'ot'):
                    h[t + '_pos'] = sum(max(0, w[t + d]) for w in wd) if hq else 0
                    h[t + '_neg'] = -sum(min(0, w[t + d]) for w in wd) if hq else 0
                if u == HQ:
                    h['inv'] = 0
                else:
                    h['inv'] = E.inv0[u - 1] if X < E.open_mi else self.M.kd_get(u, X, 'end')

                def fyp(ct):
                    tot = 0
                    for r in E.fy:
                        if r['st'] != u or r['ct'] != ct:
                            continue
                        n_ = r['e'] - r['s'] + 1
                        v = X - r['s'] + 1
                        tot += (r['amt_u'] if r['dm'] <= X else 0) - r['mamt_u'] * max(0, min(n_, v))
                    return tot
                h['prep'], h['defer'] = fyp(2), fyp(1)
                held = 'heldM' if d == 'M' else 'heldA'
                cum = 'cumM' if d == 'M' else 'cumA'
                h['fa_cost'] = sum(a['cost'] for a in self.ad if a['kind'] == 1 and a['st'] == u and a[held])
                h['fa_acc'] = sum(a[cum] for a in self.ad if a['kind'] == 1 and a['st'] == u and a[held])
                h['tx_net'] = sum(a['cost'] - a[cum] for a in self.ad if a['kind'] == 2 and a['st'] == u and a[held])
                nw = 'newM' if d == 'M' else 'newA'
                dp = 'dispM' if d == 'M' else 'dispA'
                h['clear'] = (sum(a[nw] for a in self.ad) + zs(TC['资产购置'])) if hq else 0
                h['dispr'] = (sum(a[dp] for a in self.ad) - zs(TC['资产处置'])) if hq else 0
                h['loan'] = (E.qc('短期借款') + zs(TC['借入']) + zs(TC['还款'])) if hq else 0
                h['sv'] = (E.qc('会员储值余额') + E.qc('购物卡券余额') + sum(v for (st, ym, k), v in self.M.sk.items() if k == 'topup' and ok(ym))
                           + zs(TC['预收款']) - sum(v for (st, ym, mode), v in self.M.zfm.items() if mode == 2 and ok(ym))) if hq else 0
                h['wage'] = (E.qc('应付职工薪酬') + sum(r['net_u'] for r in E.gz if ok(r['ym'])) + zs(TC['发工资'])) if hq else 0
                h['wh'] = (E.qc('代扣社保个税') + sum(r['wh'] for r in E.gz if ok(r['ym'])) + zs(TC['缴社保个税'])) if hq else 0
                h['cap'] = (E.qc('实收资本') + zs(TC['股东投入'])) if hq else 0
                h['div'] = -zs(TC['分红']) if hq else 0
                h['dc'] = -(zs(DC) + zs(TC['内部转账'], lambda r: r['peer_i'] == 0)
                            + sum(zs(TC[t], lambda r: r['party_i'] == 0) for t in ('付款', '收款', '往来'))) if hq else 0
                h['re_open'] = E.re_open[u]
                h['re_prev'] = self.line('profit', u, 'P')
                h['re_year'] = self.line('profit', u, 'Y') if d == 'M' else 0
                h['re'] = h['re_open'] + h['re_prev'] + h['re_year'] - h['div']
                H[u] = h
            lines = {}
            for u in range(1, HQ + 1):
                h = H[u]
                L = {}
                L['cash'], L['pend'], L['ar'], L['pre'] = h['cash'], h['pend'], h['ar_pos'], h['ap_neg']
                L['or'] = h['ot_pos'] + h['df_pos'] + max(0, h['dispr']) + max(0, h['dc']) + max(0, -h['defer'])
                L['or_dc'] = max(0, h['dc'])
                L['inv'] = h['inv']
                L['prep'] = max(0, h['prep'])
                L['fa_cost'], L['fa_acc'] = h['fa_cost'], h['fa_acc']
                L['tx'] = h['tx_net']
                L['fa_pre'] = max(0, -h['clear'])
                L['loan'], L['ap'] = h['loan'], h['ap_pos']
                L['adv'] = h['ar_neg'] + h['sv'] + max(0, h['defer'])
                L['wage'] = h['wage']
                L['op'] = h['ot_neg'] + h['df_neg'] + h['wh'] + max(0, -h['dispr']) + max(0, -h['dc']) + max(0, -h['prep'])
                L['op_dc'] = max(0, -h['dc'])
                L['fa_ap'] = max(0, h['clear'])
                L['cap'], L['re'] = h['cap'], h['re']
                a_ex = sum(L[k] for k in ('cash', 'pend', 'ar', 'pre', 'or', 'inv', 'prep', 'fa_cost', 'tx', 'fa_pre')) - L['fa_acc']
                l_ex = sum(L[k] for k in ('loan', 'ap', 'adv', 'wage', 'op', 'fa_ap', 'cap', 're'))
                L['ic_own'] = a_ex - l_ex if u <= N_ST else None
                lines[u] = L
            lines[HQ]['ic_own'] = -sum(lines[k]['ic_own'] for k in range(1, N_ST + 1))
            for u in range(1, HQ + 1):
                L = lines[u]
                L['ic_a'] = max(0, -L['ic_own'])
                L['ic_l'] = max(0, L['ic_own'])
            tot = {}
            for k in lines[1]:
                if k == 'ic_own':
                    continue
                tot[k] = sum(lines[u][k] for u in range(1, HQ + 1))
            net = sum(lines[u]['ic_own'] for u in range(1, HQ + 1))
            tot['ic_a'], tot['ic_l'] = max(0, -net), max(0, net)
            lines[HQ + 1] = tot
            for u in range(1, HQ + 2):
                L = lines[u]
                L['ca'] = sum(L[k] for k in ('cash', 'pend', 'ar', 'pre', 'or', 'inv', 'prep', 'ic_a'))
                L['fa_net'] = L['fa_cost'] - L['fa_acc']
                L['nca'] = L['fa_net'] + L['tx'] + L['fa_pre']
                L['assets'] = L['ca'] + L['nca']
                L['liab'] = sum(L[k] for k in ('loan', 'ap', 'adv', 'wage', 'op', 'fa_ap', 'ic_l'))
                L['eq'] = L['cap'] + L['re']
                L['le'] = L['liab'] + L['eq']
                L['check'] = xr(L['assets'] - L['le'], 2)
            res[d] = dict(lines=lines, H=H)
        return res


def y_m(y, m):
    return y * 100 + m
