"""A099 的独立模型：照规则（不是照公式）把录入本每一行自动算的格子和报表本的底稿、报表重算一次，test99.py 拿来逐格比。
Model(D, view)：D＝tdata99.make() 的资料（或从录入本读回来的），view＝(选年, 选月) 或 None（首页空着）。"""
import calendar
import datetime as dt
import re
from collections import defaultdict

from layout99 import *

EPOCH = dt.datetime(1899, 12, 30)


def ser(v):
    """date → Excel serial (int part kept for dates, fraction for times)"""
    if isinstance(v, dt.datetime):
        delta = v - EPOCH
        return delta.days + delta.seconds / 86400
    if isinstance(v, dt.date):
        return (dt.datetime(v.year, v.month, v.day) - EPOCH).days
    return v


def from_ser(x):
    return EPOCH + dt.timedelta(days=x)


def tr(v):
    if v is None:
        return ''
    if isinstance(v, float) and v == int(v):
        v = int(v)
    if isinstance(v, (dt.datetime, dt.date)):
        v = ser(v)
        if isinstance(v, float) and v == int(v):
            v = int(v)
    return ' '.join(str(v).split()) if isinstance(v, str) else str(v)


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool) or isinstance(v, (dt.datetime, dt.date))


def N(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return ser(v)
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0


def clean_txt(v):
    s = (str(v) if not isinstance(v, str) else v)
    return s.replace(',', '').replace('¥', '').replace('￥', '').replace('$', '')


def to_num(v):
    """--TRIM(clean(x)): None when not a number"""
    if isnum(v):
        return N(v)
    if v is None:
        return None
    s = clean_txt(v).strip()
    if s == '':
        return None
    try:
        return float(s)
    except ValueError:
        return None


def num(v):
    x = to_num(v)
    return x if x is not None else 0.0


def isnumtxt(v):
    return tr(v) == '' or isnum(v) or to_num(v) is not None


def _txt_date(t):
    try:
        y, m, dd = int(t[:4]), int(t[5:7]), int(t[8:10])
        return ser(dt.datetime(y, 1, 1) + _mdelta(m - 1)) + dd - 1 if 1 <= m <= 12 else None
    except (ValueError, IndexError):
        pass
    head = t.split(' ')[0]
    for f in ('%Y/%m/%d', '%Y-%m-%d', '%Y.%m.%d'):
        try:
            return ser(dt.datetime.strptime(head, f))
        except ValueError:
            pass
    return None


def _mdelta(k):
    return dt.timedelta(days=sum(calendar.monthrange(2026, 1 + i)[1] for i in range(k)))  # only used through _txt_date below


def txt_date(t):
    """DATE(LEFT(t,4),MID(t,6,2),MID(t,9,2)) or DATEVALUE(first word)"""
    try:
        y, m, dd = int(t[:4]), int(t[5:7]), int(t[8:10])
        return ser(dt.datetime(y, m, 1)) + dd - 1
    except (ValueError, IndexError):
        pass
    head = t.split(' ')[0]
    for f in ('%Y/%m/%d', '%Y-%m-%d'):
        try:
            return ser(dt.datetime.strptime(head, f))
        except ValueError:
            pass
    return None


def datev(v):
    if isnum(v):
        x = N(v)
        if x >= 100000:
            s = str(int(x)) if x == int(x) else str(x)
            try:
                return ser(dt.datetime(int(s[:4]), int(s[4:6]), 1)) + int(s[6:8]) - 1
            except ValueError:
                return None
        return None if x < 36526 else float(int(x))
    t = tr(v)
    return txt_date(t) if t else None


def dtv(v):
    if isnum(v):
        x = N(v)
        if x >= 100000:
            return datev(v)
        return None if x < 36526 else x
    t = tr(v)
    if not t:
        return None
    d0 = txt_date(t)
    if d0 is None:
        return None
    rest = t[t.find(' ') + 1:][:8].strip() if ' ' in t else ''
    tv = 0.0
    if rest:
        p = rest.split(':')
        try:
            hh, mm = int(p[0]), int(p[1])
            ss = int(p[2]) if len(p) > 2 and p[2] else 0
            tv = (hh * 3600 + mm * 60 + ss) / 86400
        except (ValueError, IndexError):
            tv = 0.0
    return d0 + tv


def okey(v):
    t = tr(v).replace("'", '').replace('`', '').replace(' ', '').replace('\t', '')
    return '#' + t if t else ''


def rate_of(v):
    if tr(v) == '':
        return None
    if isnum(v):
        x = N(v)
    else:
        s = tr(v).replace('%', '')
        try:
            x = float(s) / (100 if '%' in tr(v) else 1)
        except ValueError:
            return None
    return x / 100 if x >= 1 else x


def code_of(x, items):
    t = tr(x)
    if t == '':
        return 0
    return items.index(t) + 1 if t in items else 0


def r2(x):
    """ROUND(x,2) like Excel (15 significant digits first)"""
    if x is None:
        return None
    x = float(f'{x:.15g}')
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(repr(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))


def has_word(s, words):
    return any(w in s for w in words)


class Model:
    def __init__(self, D, view=None):
        self.D = D
        self.view = view
        s = D['settings']
        o = s['open']
        self.open = ser(dt.datetime(o.year, o.month, 1))
        self.oy, self.om = o.year, o.month
        self.cut = ser(s['cut']) if s.get('cut') else ser(dt.date.today())          # 报表本：空着＝TODAY()
        self.pend = s.get('pend', 20) if isinstance(s.get('pend'), (int, float)) else 20
        self.unpaid = s.get('unpaid', 30) if isinstance(s.get('unpaid'), (int, float)) else 30
        self.prefix = tr(s.get('prefix')) or 'XS'
        self.skipw = tr(s['skip']) if 'skip' in s else SET_DEFAULTS['skip']      # 不用开单的后台订单：商品名有这几个字

    def mi(self, du):
        if not du:
            return 0
        d0 = from_ser(du)
        return (d0.year - self.oy) * 12 + d0.month - self.om + 1

    # ================================================================= 基础资料
    def masters(self):
        D = self.D
        self.st = []                                       # stores
        acc_names = [a[0] for a in D['accounts']]
        self.acc = []
        seen = set()
        for i in range(N_ACC):
            row = D['accounts'][i] if i < len(D['accounts']) else (None,) * 4
            name, typ, op = tr(row[0]), row[1], row[2] if len(row) > 2 else None
            t = code_of(typ, ACC_TYPES)
            dup = name in seen and name != ''
            if name:
                seen.add(name)
            ok = 1 if name and not dup and t and (tr(op) == '' or isnum(op)) and not has_word(name, '*?~') else 0
            self.acc.append(dict(name=name, type=t, open=N(op) if isnum(op) else 0.0, ok=ok))
        self.acc_pos = {}
        for i, a in enumerate(self.acc, 1):
            if a['name'] and a['name'] not in self.acc_pos:
                self.acc_pos[a['name']] = i
        seen = set()
        for i in range(N_ST):
            row = D['stores'][i] if i < len(D['stores']) else (None,) * 7
            name, typ, acct, bname, r0, state = tr(row[0]), row[1], tr(row[2]), tr(row[3]), row[4], tr(row[5])
            t = code_of(typ, ST_TYPES)
            plat = 1 <= t <= 4
            accp = 0
            if plat and acct:
                p = self.acc_pos.get(acct, 0)
                accp = -1 if p == 0 else (p if self.acc[p - 1]['ok'] == 1 else -1)
            dup = name in seen and name != ''
            if name:
                seen.add(name)
            red = (name == '' or has_word(name, '*?~') or dup or t == 0 or (plat and accp == 0) or accp == -1 or not (tr(r0) == '' or isnum(r0)))
            filled = any(tr(x) != '' for x in row[:7])
            ok = 1 if name and not red else 0
            self.st.append(dict(name=name, type=t, acc=accp if plat else 0, bname=bname, r0=N(r0) if isnum(r0) else 0.0, ok=ok,
                                filled=filled, red=red and filled))
        self.st_pos = {}
        for i, s_ in enumerate(self.st, 1):
            if s_['name'] and s_['name'] not in self.st_pos:
                self.st_pos[s_['name']] = i
        self.bn_pos = {}
        for i, s_ in enumerate(self.st, 1):
            if s_['bname'] and s_['bname'] not in self.bn_pos:
                self.bn_pos[s_['bname']] = i
        self.cat = []
        seen = set()
        need = (CT['现付成本'], CT['费用'], CT['其他收入'], CT['税费'])
        for i in range(N_CAT):
            row = D['cats'][i] if i < len(D['cats']) else (None,) * 3
            name, typ, item = tr(row[0]), row[1], row[2] if len(row) > 2 else None
            t = code_of(typ, CAT_TYPES)
            ni = t in need
            it = code_of(item, PL_ITEMS) if ni else 0
            inc = it in INCOME_ITEMS
            dup = name in seen and name != ''
            if name:
                seen.add(name)
            red = (name == '' or has_word(name, '*?~') or dup or t == 0 or (ni and tr(item) == '') or (ni and it == 0)
                   or (t == CT['其他收入'] and not inc) or (t != CT['其他收入'] and ni and inc))
            self.cat.append(dict(name=name, type=t, item=it, ok=1 if name and not red else 0))
        self.cat_pos = {}
        for i, c in enumerate(self.cat, 1):
            if c['name'] and c['name'] not in self.cat_pos:
                self.cat_pos[c['name']] = i
        self.kw = []
        for i in range(N_KW):
            row = D['kws'][i] if i < len(D['kws']) else (None,) * 3
            kw, plat, cls = tr(row[0]), row[1], row[2]
            pc = code_of(plat, KW_PLATS)
            cc = code_of(cls, LS_CLS)
            ok = 1 if kw and not (tr(plat) != '' and pc == 0) and cc else 0
            self.kw.append(dict(kw=kw, plat=pc, cls=cc, ok=ok))
        # 往来单位、员工
        self.dw = []
        seen = set()
        yg_names = [tr(e.get('name')) for e in D['yg']]
        for i in range(N_DW):
            e = D['dw'][i] if i < len(D['dw']) else {}
            name = tr(e.get('name'))
            t = code_of(e.get('type'), DW_TYPES)
            dup = name in seen and name != ''
            if name:
                seen.add(name)
            red = (name == '' or has_word(name, '*?~') or dup or t == 0 or not (tr(e.get('ap0')) == '' or isnum(e.get('ap0')))
                   or not (tr(e.get('pp0')) == '' or isnum(e.get('pp0'))))
            self.dw.append(dict(name=name, type=t, ap0=N(e.get('ap0')), pp0=N(e.get('pp0')), ok=1 if name and not red else 0))
        self.dw_pos = {}
        for i, x in enumerate(self.dw, 1):
            if x['name'] and x['name'] not in self.dw_pos:
                self.dw_pos[x['name']] = i
        self.yg = []
        seen = set()
        for i in range(N_YG):
            e = D['yg'][i] if i < len(D['yg']) else {}
            name = tr(e.get('name'))
            to = 1 if tr(e.get('to')) == '' else code_of(e.get('to'), WAGE_TO)
            rates_ok = all(tr(e.get(k)) == '' or rate_of(e.get(k)) is not None for k in ('r_rt', 'r_dl', 'r_rb', 'r_an'))
            dup = name in seen and name != ''
            if name:
                seen.add(name)
            red = (name == '' or has_word(name, '*?~') or dup or to == 0
                   or not all(tr(e.get(k)) == '' or isnum(e.get(k)) for k in ('base', 'rest', 'full')) or not rates_ok
                   or (tr(e.get('tier')) not in ('', '是'))
                   or any(tr(e.get(k)) != '' and not isnum(e.get(k)) for k in ('ind', 'outd')))
            self.yg.append(dict(name=name, dept=tr(e.get('dept')), to=to, base=e.get('base'), rest=N(e.get('rest')) if isnum(e.get('rest')) else 3,
                                full=N(e.get('full')), tier=1 if tr(e.get('tier')) == '是' else 0,
                                r_rt=rate_of(e.get('r_rt')), r_dl=rate_of(e.get('r_dl')), r_rb=rate_of(e.get('r_rb')),
                                r_an=rate_of(e.get('r_an')), outd=e.get('outd'), ok=1 if name and not red else 0))
        self.yg_pos = {}
        for i, x in enumerate(self.yg, 1):
            if x['name'] and x['name'] not in self.yg_pos:
                self.yg_pos[x['name']] = i
        tiers = D['tiers']
        self.tiers = [tiers[i] if i < len(tiers) else (None, None) for i in range(N_TIER)]

    def lookup(self, pos, rows, text):
        """0 blank / -1 not there or red / position"""
        t = tr(text)
        if t == '':
            return 0
        p = pos.get(t, 0)
        if p == 0:
            return -1
        return p if rows[p - 1]['ok'] == 1 else -1

    def party(self, text):
        t = tr(text)
        if t == '':
            return 0
        a = self.dw_pos.get(t, 0)
        if a:
            return a if self.dw[a - 1]['ok'] == 1 else -1
        b = self.yg_pos.get(t, 0)
        if b:
            return PARTY_EMP_OFF + b if self.yg[b - 1]['ok'] == 1 else -1
        return -1

    # ================================================================= 贴上的表
    def paste(self, blocks, spec_fields, anchors, last, n_hdr):
        """rows as the sheet holds them: [(cells, st_in)], then the header table and the per-row read"""
        rows = []
        for store, b in blocks:
            hdr = next(i for i, row in enumerate(b) if len(row) > 3)
            for i, row in enumerate(b):
                rows.append((row, store if i == hdr else None))
        width = col_no(last)
        out = []
        hk = 0
        heads = []
        st_c = ''
        for row, st_in in rows:
            cells = [row[j] if j < len(row) else None for j in range(width)]
            vals = [c for c in cells if tr(c) != '']
            nonempty = len(vals) > 0
            texts = set(tr(c) for c in cells if tr(c) != '')
            is_hdr = 1 if nonempty and any(a in texts for a in anchors[0]) and any(a in texts for a in anchors[1]) else 0
            hk += is_hdr
            if is_hdr:
                pos = {}
                for f, names in spec_fields.items():
                    p = None
                    for nm_ in names:
                        hit = [j for j, c in enumerate(cells) if tr(c).lower() == nm_.lower() and tr(c) != '']
                        if hit:
                            p = hit[0]
                            break
                    pos[f] = p
                heads.append(pos)
            tot = 1 if (not is_hdr and hk > 0 and nonempty and any(w in texts for w in TOT_WORDS)) else 0
            data = (not is_hdr) and 0 < hk <= n_hdr and tot == 0 and nonempty
            t_in = tr(st_in)
            st_c = t_in if t_in else ('' if is_hdr else st_c)
            pos = heads[min(hk, n_hdr) - 1] if hk > 0 else {}
            v = lambda f, cells=cells, pos=pos: cells[pos[f]] if pos.get(f) is not None else None
            has = lambda f, pos=pos: pos.get(f) is not None
            out.append(dict(cells=cells, is_hdr=is_hdr, hk=hk, tot=tot, data=data, st_c=st_c, v=v, has=has, nonempty=nonempty,
                            st_in=t_in))
        return out

    def dd(self):
        R = self.paste(self.D['dd'], DD_HDR, DD_ANCHORS, DD_LAST, N_HDR_DD)
        keys = {}
        for i, x in enumerate(R):
            v, has, data = x['v'], x['has'], x['data']
            stn = tr(v('shop')) if has('shop') else ''
            if not data:
                st = 0
            elif x['st_c']:
                st = self.lookup(self.st_pos, self.st, x['st_c'])
            else:
                p = self.bn_pos.get(stn, 0) or self.st_pos.get(stn, 0) if stn else 0
                st = 0 if p == 0 else (p if self.st[p - 1]['ok'] == 1 else -1)
            x['st'] = st
            x['ka'] = okey(v('ono')) if data else ''
            x['kb'] = okey(v('sub')) if data and has('sub') else ''
            d_raw = v('time') if data else None
            x['du'] = datev(d_raw) or 0
            x['mi'] = self.mi(x['du'])
            x['time'] = dtv(d_raw) if data else None
            q = (num(v('qty')) if has('qty') else 1) if data else 0
            pr = num(v('price')) if data else 0
            x['amt'] = (num(v('amt')) if has('amt') else pr * q) if data else None
            x['stat'] = tr(v('stat')) if data else None
            x['vv'] = 1 if data and x['stat'] and not has_word(x['stat'], DD_BAD_STAT) else 0
            x['key'] = (st, x['ka'], x['kb']) if data and x['ka'] else None
            if x['key'] is not None and x['key'] not in keys:
                keys[x['key']] = x['hk']
            x['goods'] = tr(v('goods')) if data else None
            x['skip'] = 1 if data and self.skipw and self.skipw.lower() in (x['goods'] or '').lower() else 0
            x['kskip'] = x['ka'] if x['skip'] and x['ka'] else ''
        for x in R:
            x['first'] = 1 if x['key'] is None or keys[x['key']] == x['hk'] else 0
            x['sv'] = 1 if x['vv'] == 1 and x['first'] == 1 and x['st'] > 0 and x['ka'] and x['du'] > 0 and x['skip'] == 0 else 0
        self.DD = R

    def ls(self):
        R = self.paste(self.D['ls'], LS_HDR, LS_ANCHORS, LS_LAST, N_HDR_LS)
        firstrow = {}
        for i, x in enumerate(R):
            v, has, data = x['v'], x['has'], x['data']
            st = self.lookup(self.st_pos, self.st, x['st_c']) if data else 0
            x['st'] = st
            x['stp'] = self.st[st - 1]['type'] if st > 0 else 0
            x['acc_i'] = max(0, self.st[st - 1]['acc']) if st > 0 else 0
            d_raw = v('time') if data else None
            x['dt'] = dtv(d_raw) or 0
            x['du'] = int(x['dt'])
            x['mi'] = self.mi(x['du'])
            x['a_raw'] = num(v('amt')) if data else 0
            x['aok'] = 1 if data and has('amt') and isnumtxt(v('amt')) and tr(v('amt')) != '' else 0
            dir_ = tr(v('dir')) if data and has('dir') else ''
            sign = 1 if has_word(dir_, DIR_IN) else (-1 if has_word(dir_, DIR_OUT) else 0)
            x['amt'] = (x['a_raw'] if dir_ == '' or sign == 0 else abs(x['a_raw']) * sign) if data else None
            x['scene'] = tr(v('scene')) if data else None
            x['ka'] = okey(v('ono')) if data else ''
            x['hasbal'] = 1 if data and has('bal') and tr(v('bal')) != '' and isnumtxt(v('bal')) else 0
            x['bv'] = num(v('bal')) if x['hasbal'] else 0
            txid = tr(v('txid')).replace("'", '').replace('`', '') if data and has('txid') else ''
            if not data:
                key = None
            elif txid:
                key = (st, 'tx', txid)
            elif x['hasbal']:
                key = (st, 'b', round(x['dt'], 5), x['scene'], x['amt'], x['bv'])
            else:
                key = None
            x['key'] = key
            if key is not None and key not in firstrow:
                firstrow[key] = i
            x['first'] = 1 if key is None or firstrow[key] == i else 0
            cl_in = tr(x['cells'][col_no(LSc['cl_in']) - 1]) if False else ''
            if not data:
                cl = 0
            else:
                cl = 0
                for k_ in self.kw:
                    if k_['ok'] == 1 and k_['kw'] and k_['kw'].lower() in x['scene'].lower() and (k_['plat'] == 0 or k_['plat'] == x['stp']):
                        cl = k_['cls']
            x['cl'] = cl
            sv = (data and x['first'] == 1 and st > 0 and x['acc_i'] > 0 and x['du'] >= self.open and x['mi'] <= N_MON and x['aok'] == 1
                  and cl != LC['不计'])
            x['sv'] = 1 if sv else 0
            x['wv'] = x['amt'] if sv else 0.0
            x['rc'] = 1 if sv and cl in (LC['货款到账'], LC['订单退款']) else 0
            x['rcp'] = 1 if sv and cl == LC['货款到账'] else 0
            x['it'] = CLS_ITEM.get(cl, 0) if sv and cl > 0 else 0
            x['od'] = (datev(v('otime')) or 0) if data and has('otime') else 0
            x['old'] = 1 if x['rc'] == 1 and x['od'] > 0 and x['od'] < self.open else 0
        for i, x in enumerate(R):
            x['sk'] = (round(x['dt'] * 100000) * 100000 + (R0 + i)) if x['sv'] and x['hasbal'] else 0
        self.LS = R

    def tk(self):
        R = self.paste(self.D['tk'], TK_HDR, TK_ANCHORS, TK_LAST, N_HDR_TK)
        firstrow = {}
        for i, x in enumerate(R):
            v, has, data = x['v'], x['has'], x['data']
            st = self.lookup(self.st_pos, self.st, x['st_c']) if data else 0
            x['st'] = st
            x['ka'] = okey(v('ono')) if data else ''
            asid = tr(v('as')).replace("'", '') if data and has('as') else ''
            ts = [(datev(v(k)) or 0) if data and has(k) else 0 for k in ('t1', 't2', 't3', 't4')]
            x['du'] = next((t for t in ts if t > 0), 0)
            x['mi'] = self.mi(x['du'])
            a1 = num(v('a1')) if data else 0
            a2 = num(v('a2')) if data and has('a2') else 0
            x['amt'] = a1 + a2 if data else None
            x['stat'] = tr(v('stat')) if data else None
            x['ok_s'] = 1 if data and TK_OK_WORD in x['stat'] else 0
            key = (st, asid) if data and asid else None
            if key is not None and key not in firstrow:
                firstrow[key] = i
            x['first'] = 1 if key is None or firstrow[key] == i else 0
            sv = (data and x['first'] == 1 and st > 0 and x['ok_s'] == 1 and x['ka'] and x['du'] >= self.open and x['mi'] <= N_MON
                  and isnumtxt(v('a1')))
            x['sv'] = 1 if sv else 0
        self.TK = R

    # ================================================================= 销售开单、改价
    def kd(self):
        rows = self.D['kd']
        K = []
        for i in range(len(rows)):
            o = rows[i]
            r = R0 + i
            x = dict(o=o, r=r)
            filled = any(tr(o.get(k)) != '' for k in KD_INPUT if k in o)
            x['filled'] = filled
            du = datev(o.get('date')) or 0
            x['du'] = du
            x['om'] = self.mi(du)
            s_i = self.lookup(self.st_pos, self.st, o.get('store'))
            x['s_i'] = s_i
            stp = self.st[s_i - 1]['type'] if s_i > 0 else 0
            x['stp'] = stp
            x['pf'] = 1 if 1 <= stp <= 4 else 0
            above = K[max(0, i - KD_WIN):i]
            x['seq'] = 0 if du == 0 or stp < 5 else 1 + sum(1 for y in above if y['du'] == du and y['stp'] >= 5)
            if 'ono' in o and tr(o['ono']) != '':
                ono = tr(o['ono'])
            else:
                ono = (self.prefix + from_ser(du).strftime('%y%m%d') + '-' + f'{x["seq"]:02d}') if du > 0 and stp >= 5 else ''
            x['ono'] = ono
            x['k1'], x['k2'], x['k3'] = okey(ono), okey(o.get('ono2')), okey(o.get('ono3'))
            K.append(x)
        win = KD_WIN
        for i, x in enumerate(K):
            above = K[max(0, i - win):i]
            keys = set()
            for y in above:
                keys.update(k for k in (y['k1'], y['k2'], y['k3']) if k)
            ks = [k for k in (x['k1'], x['k2'], x['k3']) if k]
            x['dup'] = 1 if x['k1'] and any(k in keys for k in ks) else 0
        for x in K:
            o = x['o']
            sd = datev(o.get('ship')) or 0
            x['sd'] = sd
            x['sm'] = self.mi(sd)
            x['mk_i'] = self.lookup(self.dw_pos, self.dw, o.get('maker'))
            x['sl_i'] = self.lookup(self.yg_pos, self.yg, o.get('sales'))
            x['an_i'] = self.lookup(self.yg_pos, self.yg, o.get('anchor'))
            if 'kind' in o and tr(o['kind']) != '':
                kind = tr(o['kind'])
            else:
                kind = '' if tr(o.get('store')) == '' else ('经销商' if x['stp'] == 6 else '零售')
            x['kind'] = kind
            x['kd_i'] = 1 if kind == '' else code_of(kind, KINDS)
            if tr(o.get('depd')) != '':
                depd = o['depd']
            else:
                depd = '' if tr(o.get('dep')) == '' else (x['du'] if x['du'] > 0 else '')
            if tr(o.get('bald')) != '':
                bald = o['bald']
            else:
                bald = '' if tr(o.get('bal')) == '' else (sd if sd > 0 else (x['du'] if x['du'] > 0 else ''))
            x['depd'], x['bald'] = depd, bald
            x['d1'] = 0 if tr(o.get('dep')) == '' else (datev(depd) or 0)
            x['d2'] = 0 if tr(o.get('bal')) == '' else (datev(bald) or 0)
            x['a1'] = self.lookup(self.acc_pos, self.acc, o.get('depa'))
            x['a2'] = self.lookup(self.acc_pos, self.acc, o.get('bala'))
            x['m1'], x['m2'] = self.mi(x['d1']), self.mi(x['d2'])
            if tr(o.get('amon')) != '':
                amon = o['amon']
            elif tr(o.get('acost')) == '' or not sd:
                amon = ''
            else:
                sdd = from_ser(sd)
                y_, m_ = (sdd.year + (sdd.month == 12), sdd.month % 12 + 1)
                amon = ser(dt.datetime(y_, m_, 1))
            x['amon'] = amon
            x['acm'] = 0 if tr(o.get('acost')) == '' else self.mi(datev(amon) or 0)
            cancel = tr(o.get('cancel')) == '撤单'
            x['cancel'] = cancel
            amt = o.get('amt')
            reds = [tr(o.get('date')) == '', x['du'] == 0, x['om'] > N_MON, tr(o.get('store')) == '', x['s_i'] == -1, not isnum(amt),
                    x['pf'] == 1 and x['k1'] == '', x['dup'] == 1,
                    (x['k2'] != '' and x['k2'] == x['k1']) or (x['k3'] != '' and x['k3'] in (x['k1'], x['k2'])),
                    x['kd_i'] == 0, tr(o.get('ship')) != '' and sd == 0, sd > 0 and sd < self.open, x['sm'] > N_MON,
                    tr(o.get('cancel')) != '' and not cancel,
                    not all(tr(o.get(k)) == '' or isnum(o.get(k)) for k in ('dep', 'bal', 'ecost', 'efrt', 'acost')),
                    (tr(o.get('dep')) != '' and x['d1'] == 0) or (tr(o.get('bal')) != '' and x['d2'] == 0),
                    x['a1'] == -1 or x['a2'] == -1, x['mk_i'] == -1, tr(o.get('acost')) != '' and x['acm'] == 0]
            x['err'] = (reds.index(True) + 1) if x['filled'] and any(reds) else 0
            x['ok'] = 1 if x['filled'] and x['err'] == 0 else 0
            ok = x['ok']
            x['shp'] = 1 if ok and sd > 0 and not cancel else 0
            x['cu'] = (N(o['acost']) if isnum(o.get('acost')) else N(o.get('ecost'))) if ok else 0.0
            x['cu_e'] = 1 if x['shp'] and not isnum(o.get('acost')) else 0
            x['rev'] = N(amt) if x['shp'] else 0.0
            x['pull'] = 1 if ok and x['k1'] and (x['pf'] == 1 or x['k1'][1:2].isdigit()) else 0
            ks = [k for k in (x['k1'], x['k2'], x['k3']) if k]
            pull = x['pull']
            x['adj'] = sum(self.gj_by_key.get(k, 0) for k in ks) if ok else None
            x['ref'] = sum(self.tk_by_key.get(k, 0) for k in ks) if pull else None
            x['bk'] = sum(self.dd_by_key.get(k, (0, 0))[0] for k in ks) if pull else None
            x['bkn'] = sum(self.dd_by_key.get(k, (0, 0))[1] for k in ks) if pull else 0
            x['bkd'] = (N(amt) - (x['bk'] or 0)) if x['bkn'] > 0 else None
            x['pin'] = sum(self.ls_by_key.get(k, 0) for k in ks) if pull else None
            x['setd'] = max([self.ls_setd.get(k, 0) for k in ks] + [0]) if pull else 0
            x['stm'] = self.mi(x['setd'])
            x['rcv'] = (N(o.get('dep')) + N(o.get('bal')) + (x['pin'] or 0)) if ok else None
            net_due = N(amt) + (x['adj'] or 0) - (x['ref'] or 0)
            x['net_due'] = net_due
            x['f'] = (net_due - (x['rcv'] or 0)) if x['shp'] and x['setd'] > 0 and x['pf'] == 1 else 0.0
            x['due'] = ((net_due if x['shp'] else 0) - (x['rcv'] or 0) - x['f']) if ok else None
            x['cost'] = x['cu'] if ok else None
            x['gp'] = (net_due - x['cu'] - N(o.get('efrt'))) if ok else None
            due = x['due'] or 0
            if not ok:
                st = ''
            elif cancel:
                st = '撤单'
            elif x['shp'] == 0:
                st = '未发货'
            elif abs(due) < 0.005:
                st = '已结清'
            elif due < 0:
                st = '多收'
            elif x['pf'] == 1 and x['setd'] == 0:
                st = '平台待结算'
            else:
                st = '未收清'
            x['st'] = st
            x['days'] = (self.cut - sd) if x['shp'] and due >= 0.005 else 0
            x['f_up'] = 1 if x['shp'] and due >= 0.005 else 0
            x['f_us'] = 1 if ok and x['shp'] == 0 and not cancel else 0
            x['f_ur'] = 1 if x['shp'] and not isnum(o.get('acost')) else 0
            x['live'] = 1 if ok and not cancel else 0
        c = [0, 0, 0]
        for x in K:
            for j, f in enumerate(('f_up', 'f_us', 'f_ur')):
                c[j] += x[f]
                x['c' + f[1:]] = c[j]
        self.KD = K
        self.kd_by_key = {}
        for col in ('k1', 'k2', 'k3'):
            for i, x in enumerate(K):
                k = x[col]
                if k and k not in self.kd_by_key:
                    self.kd_by_key[k] = i

    def _gj_pre(self):
        self.dd_by_key = defaultdict(lambda: (0, 0))
        tmp = defaultdict(lambda: [0.0, 0])
        for x in self.DD:
            if x['sv'] == 1:
                tmp[x['ka']][0] += x['amt']
                tmp[x['ka']][1] += 1
        self.dd_by_key = {k: tuple(v) for k, v in tmp.items()}
        self.tk_by_key = defaultdict(float)
        for x in self.TK:
            if x['sv'] == 1:
                self.tk_by_key[x['ka']] += x['amt']
        self.ls_by_key = defaultdict(float)
        self.ls_setd = defaultdict(float)
        for x in self.LS:
            if x['rc'] == 1:
                self.ls_by_key[x['ka']] += x['amt']
            if x['rcp'] == 1:
                self.ls_setd[x['ka']] = max(self.ls_setd[x['ka']], x['du'])

    def gj(self, ono_of=None):
        """改价登记 needs the 开单 keys; the sum by key feeds 开单 adj (two passes)"""
        G = []
        for i, g in enumerate(self.D['gj']):
            x = dict(g=g)
            ono = g.get('ono')
            if g.get('_ref') is not None and ono_of:
                ono = ono_of(g['_ref'])
            filled = any(tr(v) != '' for k, v in (('date', g.get('date')), ('ono', ono), ('amt', g.get('amt')), ('why', g.get('why'))))
            x['filled'] = filled
            x['du'] = datev(g.get('date')) or 0
            x['key'] = okey(ono)
            own = [tr(g.get('date')) == '', x['du'] == 0, x['du'] < self.open, self.mi(x['du']) > N_MON, x['key'] == '',
                   not isnum(g.get('amt')) or N(g.get('amt')) == 0]
            x['aok'] = 1 if filled and not any(own) else 0          # 只看改价登记自己：开单的「改价」按订单号加这些
            G.append(x)
        self.GJ = G

    def gj_finish(self):
        for x in self.GJ:
            g = x['g']
            kr = self.kd_by_key.get(x['key'], -1) + 1 if x['key'] else 0
            x['kd_r'] = kr
            kv = self.KD[kr - 1] if kr > 0 else self.KD[0] if self.KD else None
            reds = [tr(g.get('date')) == '', x['du'] == 0, x['du'] < self.open, self.mi(x['du']) > N_MON, x['key'] == '', kr == 0,
                    kv['ok'] != 1 if kv else True, not isnum(g.get('amt')) or N(g.get('amt')) == 0]
            x['err'] = (reds.index(True) + 1) if x['filled'] and any(reds) else 0
            x['ok'] = 1 if x['filled'] and x['err'] == 0 else 0
            x['s_i'] = self.KD[kr - 1]['s_i'] if kr > 0 else 0
            x['sl_i'] = self.KD[kr - 1]['sl_i'] if kr > 0 else 0
            x['rd'] = max(x['du'], self.KD[kr - 1]['sd']) if x['ok'] and kr > 0 and self.KD[kr - 1]['shp'] == 1 else 0
            x['rmi'] = self.mi(x['rd'])
            x['amt'] = N(g.get('amt'))

    # ================================================================= 资金台帐
    def zj(self):
        Z = []
        last = {}
        for i, z in enumerate(self.D['zj']):
            x = dict(z=z)
            filled = any(tr(z.get(k)) != '' for k in ('date', 'acct', 'memo', 'inc', 'out', 'party', 'store', 'peer', 'note'))
            x['filled'] = filled
            du = datev(z.get('date')) or 0
            x['du'], x['mi'] = du, self.mi(du)
            a = tr(z.get('acct'))
            if a == '':
                ai = 1 if self.acc and self.acc[0]['ok'] == 1 else 0
            else:
                p = self.acc_pos.get(a, 0)
                ai = p if p and self.acc[p - 1]['ok'] == 1 else -1
            x['acc_i'] = ai
            peer = tr(z.get('peer'))
            pp = self.acc_pos.get(peer, 0) if peer else 0
            praw = 0 if peer == '' else ((-2 if pp == ai else pp) if pp and self.acc[pp - 1]['ok'] == 1 else -1)
            x['praw'] = praw
            pi = self.party(z.get('party'))
            x['p_i'] = pi
            x['s_i'] = self.lookup(self.st_pos, self.st, z.get('store'))
            ptype = self.dw[pi - 1]['type'] if 0 < pi < PARTY_EMP_OFF else 0
            emp = pi > PARTY_EMP_OFF
            memo = tr(z.get('memo'))
            wage = ('工资' in memo) and ('预支' not in memo)
            inc, out = z.get('inc'), z.get('out')
            if not filled:
                guess = ''
            elif peer:
                guess = '内部转账'
            elif tr(z.get('store')):
                guess = '平台提现到账' if N(inc) > 0 else '充值到平台'
            elif emp:
                guess = '发工资' if wage else '预支工资'
            elif tr(z.get('party')):
                guess = ['往来款', '付工厂货款', '付外购货款', '运费', '房租', '往来款', '往来款'][max(1, ptype)] if True else ''
            else:
                guess = '销售收款' if N(inc) > 0 else ''
            cat = tr(z['cat']) if tr(z.get('cat')) != '' else guess
            x['cat'] = cat
            cti = self.lookup(self.cat_pos, self.cat, cat)
            x['cat_i'] = cti
            ct = self.cat[cti - 1]['type'] if cti > 0 else 0
            x['ct'] = ct
            x['it'] = self.cat[cti - 1]['item'] if cti > 0 else 0
            reds = [tr(z.get('date')) == '', du == 0, du < self.open, x['mi'] > N_MON, ai == -1, ai == 0,
                    tr(inc) != '' and tr(out) != '', tr(inc) == '' and tr(out) == '',
                    not ((tr(inc) == '' or isnum(inc)) and (tr(out) == '' or isnum(out)))]
            x['err'] = (reds.index(True) + 1) if filled and any(reds) else 0
            x['ok'] = 1 if filled and x['err'] == 0 else 0
            ok = x['ok']
            if not ok or ct == 0:
                eff = 0
            elif ct == CT['内部转账']:
                eff = CT['内部转账'] if praw > 0 else 0
            elif praw != 0:
                eff = 0
            elif ct == CT['付货款']:
                eff = ct if 0 < pi < PARTY_EMP_OFF else 0
            elif ct == CT['预支借支']:
                eff = ct if pi > PARTY_EMP_OFF else 0
            elif ct in (CT['往来款'], CT['押金保证金']):
                eff = ct if pi > 0 else 0
            else:
                eff = 0 if x['s_i'] == -1 else ct
            x['eff'] = eff
            x['peer_i'] = praw if eff == CT['内部转账'] else 0
            x['net'] = (N(inc) - N(out)) if ok else 0.0
            if ok:
                k = ai
                b0 = last.get(k, self.acc[k - 1]['open'])
                x['bal'] = b0 + N(inc) - N(out)
                last[k] = x['bal']
                if x['peer_i'] > 0:
                    pk = x['peer_i']
                    pb0 = last.get(pk, self.acc[pk - 1]['open'])
                    x['pbal'] = pb0 - N(inc) + N(out)
                    last[pk] = x['pbal']
            else:
                x['bal'] = None
            x['kq'] = (pi - PARTY_EMP_OFF) * 1000 + x['mi'] if eff == CT['预支借支'] else 0
            Z.append(x)
        self.ZJ = Z

    # ================================================================= 应付登记、期初、考勤、工资表
    def yf(self):
        Y = []
        for g in self.D['yf']:
            x = dict(g=g)
            filled = any(tr(g.get(k)) != '' for k in ('date', 'party', 'cat', 'amt', 'memo', 'note'))
            du = datev(g.get('date')) or 0
            x['du'], x['mi'] = du, self.mi(du)
            x['p_i'] = self.lookup(self.dw_pos, self.dw, g.get('party'))
            x['cat_i'] = self.lookup(self.cat_pos, self.cat, g.get('cat'))
            ct = self.cat[x['cat_i'] - 1]['type'] if x['cat_i'] > 0 else 0
            reds = [tr(g.get('date')) == '', du == 0, du < self.open, x['mi'] > N_MON, tr(g.get('party')) == '', x['p_i'] == -1,
                    tr(g.get('cat')) == '', x['cat_i'] == -1, ct not in (CT['现付成本'], CT['费用'], CT['税费']), not isnum(g.get('amt'))]
            x['err'] = (reds.index(True) + 1) if filled and any(reds) else 0
            x['ok'] = 1 if filled and x['err'] == 0 else 0
            x['it'] = self.cat[x['cat_i'] - 1]['item'] if x['ok'] else 0
            x['amt'] = N(g.get('amt'))
            Y.append(x)
        self.YF = Y

    def qc(self):
        Q = []
        for g in self.D['qc']:
            x = dict(g=g)
            filled = any(tr(g.get(k)) != '' for k in ('item', 'party', 'amt', 'note'))
            x['it'] = code_of(g.get('item'), QC_ITEMS)
            x['p_i'] = self.party(g.get('party'))
            red = x['it'] == 0 or not isnum(g.get('amt')) or x['p_i'] == -1
            x['ok'] = 1 if filled and not red else 0
            x['amt'] = N(g.get('amt'))
            Q.append(x)
        self.QC = Q

    def kq(self):
        out = []
        keys = set()
        for g in self.D['kq']:
            x = dict(g=g)
            mu = datev(g.get('mon')) or 0
            if mu:
                d0 = from_ser(mu)
                mu = ser(dt.datetime(d0.year, d0.month, 1))
            x['mu'], x['mi'] = mu, self.mi(mu)
            x['e_i'] = self.lookup(self.yg_pos, self.yg, g.get('name'))
            marks = g.get('marks', {})
            full = sum(1 for m in marks.values() if m in ('✔', '√'))
            half = sum(1 for m in marks.values() if m == '▲')
            off = sum(1 for m in marks.values() if m == '●')
            x['att'] = full + half * 0.5
            key = x['e_i'] * 1000 + x['mi']
            red = mu == 0 or mu < self.open or x['mi'] > N_MON or tr(g.get('name')) == '' or x['e_i'] == -1 or key in keys
            x['ok'] = 0 if red else 1
            x['key'] = key if x['ok'] else 0
            if x['ok']:
                keys.add(key)
            out.append(x)
        self.KQ = out

    def gz(self):
        out = []
        keys = set()
        kq_att = {x['key']: x['att'] for x in self.KQ if x['key']}
        for g in self.D['gz']:
            x = dict(g=g)
            mu = datev(g.get('mon')) or 0
            if mu:
                d0 = from_ser(mu)
                mu = ser(dt.datetime(d0.year, d0.month, 1))
            x['mu'], x['mi'] = mu, self.mi(mu)
            e = self.lookup(self.yg_pos, self.yg, g.get('name'))
            x['e_i'] = e
            key = e * 1000 + x['mi'] if e > 0 and x['mi'] > 0 else 0
            x['dup'] = 1 if key and key in keys else 0
            if key and not x['dup']:
                keys.add(key)
            filled = any(tr(g.get(k)) != '' for k in ('mon', 'name', 'p_ref', 'allow', 'late', 'oth', 'note'))
            on = filled and e > 0
            ev = self.yg[e - 1] if e > 0 else None
            nd = calendar.monthrange(from_ser(mu).year, from_ser(mu).month)[1] if mu else 0
            ov = lambda k, dflt: g[k] if k in g and tr(g[k]) != '' else dflt
            base = ov('base', N(ev['base']) if on else None)
            rest = ov('rest', ev['rest'] if on else None)
            att = ov('att', kq_att.get(key) if on and key in kq_att else None)
            leave = ov('leave', max(0, nd - att - N(rest)) if on and isnum(att) else None)
            unrest = ov('unrest', max(0, N(rest) - (nd - att)) if on and isnum(att) else None)
            k1 = e * 100000 + x['mi'] * 10
            perf = defaultdict(float)
            for y in self.KD:
                if y['live'] and y['om'] > 0:
                    if y['sl_i'] > 0:
                        perf[y['sl_i'] * 100000 + y['om'] * 10 + y['kd_i']] += N(y['o'].get('amt'))
                    if y['an_i'] > 0:
                        perf[('a', y['an_i'] * 100000 + y['om'] * 10)] += N(y['o'].get('amt'))
            p_rt = ov('p_rt', perf.get(k1 + 1, 0.0) if on else None)
            p_dl = ov('p_dl', perf.get(k1 + 2, 0.0) if on else None)
            p_rb = ov('p_rb', perf.get(k1 + 3, 0.0) if on else None)
            p_an = ov('p_an', perf.get(('a', k1), 0.0) if on else None)
            p_ref = g.get('p_ref')
            if on:
                rb = N(p_rt) - N(p_ref)
                if ev['tier'] == 1:
                    retail = self.tier_comm(rb)
                else:
                    retail = N(ev['r_rt'] or 0) * rb
                comm_def = r2(retail + N(ev['r_dl'] or 0) * N(p_dl) + N(ev['r_rb'] or 0) * N(p_rb) + N(ev['r_an'] or 0) * N(p_an))
            comm = ov('comm', comm_def if on else None)
            ot = ov('ot', r2(N(base) / nd * unrest) if on and isnum(unrest) and nd > 0 else None)
            fullb = ov('fullb', (ev['full'] if leave == 0 else 0) if on and isnum(leave) else None)
            lv = ov('lv', r2(N(base) / nd * leave) if on and isnum(leave) and nd > 0 else None)
            adv = ov('adv', -sum(z['net'] for z in self.ZJ if z['kq'] == e * 1000 + x['mi'] and z['kq'] != 0) if on else None)
            gross = (N(base) + N(comm) + N(ot) + N(fullb) + N(g.get('allow')) - N(g.get('late')) - N(lv) - N(g.get('oth'))) if on else None
            net = (N(gross) - N(adv)) if on else None
            red = (mu == 0 or mu < self.open or x['mi'] > N_MON or tr(g.get('name')) == '' or e == -1 or x['dup'] == 1)
            x['ok'] = 1 if filled and not red else 0
            x.update(base=base, ndays=nd, rest=rest, att=att, leave=leave, unrest=unrest, p_rt=p_rt, p_dl=p_dl, p_rb=p_rb, p_an=p_an,
                     comm=comm, ot=ot, fullb=fullb, lv=lv, gross=gross, adv=adv, net=net, to_i=ev['to'] if e > 0 else 1,
                     late=N(g.get('late')), oth=N(g.get('oth')), allow=N(g.get('allow')), p_ref=N(p_ref))
            out.append(x)
        self.GZ = out

    def tier_comm(self, xv):
        tot = 0.0
        prev_hi = 0.0
        for k, (up, rt) in enumerate(self.tiers):
            hi = N(up) if isnum(up) else 1e15
            lo = 0.0 if k == 0 else (N(self.tiers[k - 1][0]) if isnum(self.tiers[k - 1][0]) else 1e15)
            if isnum(rt):
                tot += max(0.0, min(xv, hi) - lo) * N(rt)
        return tot

    # ================================================================= 全部
    def run(self):
        self.masters()
        self.dd()
        self.ls()
        self.tk()
        self._gj_pre()
        self.gj_by_key = defaultdict(float)
        self.kd()                                  # 开单 keys (线下单号 is worked out here); 改价 sums come next
        self.gj(lambda o: next(x['ono'] for x in self.KD if x['o'] is o))
        self.gj_finish()
        for x in self.GJ:
            if x['aok']:
                self.gj_by_key[x['key']] += N(x['g'].get('amt'))
        self.kd()
        self.gj_finish()
        self.zj()
        self.yf()
        self.qc()
        self.kq()
        self.gz()
        self.report()
        model_report(self)
        return self

    # ================================================================= 报表本
    def sel(self):
        last = 0
        dates = ([x['du'] for x in self.KD if x['du']] + [x['sd'] for x in self.KD if x['sd']] + [x['du'] for x in self.ZJ if x['du']]
                 + [x['du'] for x in self.YF if x['du']] + [x['du'] for x in self.GJ if x['du']] + [x['du'] for x in self.LS if x['du']]
                 + [x['du'] for x in self.TK if x['du']])
        lastd = max(dates) if dates else 0
        self.last_m = self.mi(lastd) if lastd else 0
        if self.view and self.view[0]:
            y = self.view[0]
            if self.view[1]:
                m = max(1, min(12, self.view[1]))
            else:
                ld = self.ym(max(0, self.last_m - 1) + 1)
                m = ld[1] if y == ld[0] else 12
        else:
            if self.last_m > 0:
                y, m = self.ym(self.last_m)
            else:
                y, m = self.oy, self.om
        self.Y, self.M = y, m
        self.t = (y - self.oy) * 12 + m - self.om + 1
        self.t0 = self.t - 1
        self.ty = max(0, (y - self.oy) * 12 + 0 - self.om + 1)
        self.ok_m = 1 <= self.t <= N_MON

    def ym(self, mi):
        k = self.om - 1 + mi - 1
        return self.oy + k // 12, k % 12 + 1

    def report(self):
        self.sel()
        t = self.t
        K, Z, L, T, G, Y, Q, W = self.KD, self.ZJ, self.LS, self.TK, self.GJ, self.YF, self.QC, self.GZ
        kdkeys = set(self.kd_by_key)
        skipkeys = set(x['kskip'] for x in self.DD if x['kskip'])
        for x in L:            # 不用开单的后台订单（直播福袋等）的到账：算收入，不冲待结算、不列进核对
            x['fd'] = 1 if x['rc'] == 1 and x['ka'] and x['ka'] not in kdkeys and x['ka'] in skipkeys else 0
        # 月度底稿
        md = {}
        for m in range(1, N_MON + 1):
            v = {}
            v['rev'] = sum(x['rev'] for x in K if x['sm'] == m)
            v['ref'] = sum(self.tk_rm_amt(x, m) for x in T)
            v['adj'] = sum(x['amt'] for x in G if x['ok'] and x['rmi'] == m)
            v['fd'] = sum(x['wv'] for x in L if x['fd'] and x['mi'] == m)
            v['inc'] = v['rev'] - v['ref'] + v['adj'] + v['fd']
            v['cost'] = sum(x['cu'] for x in K if x['sm'] == m and x['shp'])
            items = {}
            for k in range(1, len(PL_ITEMS) + 1):
                zj = sum(x['net'] for x in Z if x['eff'] >= 5 and x['it'] == k and x['mi'] == m)
                yf = sum(x['amt'] for x in Y if x['ok'] and x['it'] == k and x['mi'] == m)
                ls = sum(x['wv'] for x in L if x['sv'] and x['it'] == k and x['mi'] == m)
                items[k] = (zj + ls - yf) if k in INCOME_ITEMS else (-zj - ls + yf)
            v['c1'] = items[1]
            v['ccost'] = v['cost'] + v['c1']
            v['gp'] = v['inc'] - v['ccost']
            v['f'] = sum(x['f'] for x in K if x['stm'] == m)
            for k in range(2, len(PL_ITEMS) + 1):
                v[f'i{k}'] = items[k]
            v['w1'] = sum(x['gross'] or 0 for x in W if x['ok'] and x['to_i'] == 1 and x['mi'] == m)
            v['w2'] = sum(x['gross'] or 0 for x in W if x['ok'] and x['to_i'] == 2 and x['mi'] == m)
            v['n_ship'] = sum(1 for x in K if x['sm'] == m and x['shp'])
            v['n_open'] = sum(1 for x in K if x['om'] == m and x['live'])
            v['fee'] = v['i2'] + v['f']
            v['sales'] = v['fee'] + v['i3'] + v['i4'] + v['i5'] + v['w1'] + v['i6'] + v['i7']
            v['mgmt'] = v['w2'] + v['i8'] + v['i9']
            v['fin'], v['tax'] = v['i10'], v['i11']
            v['op'] = v['gp'] - v['sales'] - v['mgmt'] - v['fin'] - v['tax']
            v['oth'] = v['i12'] + v['i13'] - v['i14']
            v['ebt'] = v['op'] + v['oth']
            v['np'] = v['ebt'] - v['i15']
            v['m'] = m
            md[m] = v
        self.md = md

    def tk_rm_amt(self, x, m):
        if x['sv'] != 1:
            return 0.0
        kr = self.kd_by_key.get(x['ka'], -1) + 1
        if kr == 0:
            return 0.0
        y = self.KD[kr - 1]
        if y['shp'] != 1:
            return 0.0
        rd = max(x['du'], y['sd'])
        return x['amt'] if self.mi(rd) == m else 0.0

    def md_sum(self, k, t0, t1):
        return sum(self.md[m][k] for m in range(1, N_MON + 1) if t0 < m <= t1)


# ===================================================================== 报表本的底稿（照规则）
def _le(m, t):
    return 1 <= m <= t


def model_report(M):
    """store, supplier/party, account 底稿 and the balance sheet of the month M.t (adds to M)"""
    t, ty = M.t, M.ty
    K, Z, L, T, G, Y, Q, W = M.KD, M.ZJ, M.LS, M.TK, M.GJ, M.YF, M.QC, M.GZ
    kdkeys = set(M.kd_by_key)
    for x in M.DD:
        x['hit'] = 1 if x['sv'] == 1 and x['ka'] in kdkeys else 0
    for x in L:
        x['hit'] = 1 if x['rc'] == 1 and x['ka'] in kdkeys else 0
    for x in T:
        kr = M.kd_by_key.get(x['ka'], -1) + 1 if x['sv'] == 1 else 0
        x['kr'] = kr
        y = M.KD[kr - 1] if kr > 0 else None
        x['ks'] = y['s_i'] if y else 0
        x['rd'] = max(x['du'], y['sd']) if y and y['shp'] == 1 else 0
        x['rm'] = M.mi(x['rd'])

    def acct_bal(a, tt):
        return (M.acc[a - 1]['open'] + sum(z['net'] for z in Z if z['acc_i'] == a and _le(z['mi'], tt))
                - sum(z['net'] for z in Z if z['peer_i'] == a and _le(z['mi'], tt))
                + sum(x['wv'] for x in L if x['acc_i'] == a and _le(x['mi'], tt)))
    M.acct_bal = acct_bal

    def store_ar(s, tt):
        return (M.st[s - 1]['r0'] + sum(x['rev'] for x in K if x['s_i'] == s and _le(x['sm'], tt))
                + sum(g['amt'] for g in G if g['s_i'] == s and g['ok'] and _le(g['rmi'], tt))
                - sum(x['amt'] for x in T if x['ks'] == s and _le(x['rm'], tt))
                - sum(x['f'] for x in K if x['s_i'] == s and _le(x['stm'], tt))
                - sum(x['wv'] for x in L if x['st'] == s and x['rc'] == 1 and not x['fd'] and _le(x['mi'], tt))
                - sum(N(x['o'].get('dep')) for x in K if x['s_i'] == s and x['ok'] and _le(x['m1'], tt))
                - sum(N(x['o'].get('bal')) for x in K if x['s_i'] == s and x['ok'] and _le(x['m2'], tt)))
    SD = []
    for s in range(1, N_ST + 1):
        st = M.st[s - 1]
        v = dict(name=st['name'], type=st['type'], acc=max(0, st['acc']), used=1 if st['ok'] == 1 and st['name'] else 0)
        cls = lambda ks: sum(x['wv'] for x in L if x['st'] == s and x['cl'] in ks and x['mi'] == t and x['sv'])
        v['n_open'] = sum(1 for x in K if x['s_i'] == s and x['om'] == t and x['live'])
        v['a_open'] = sum(N(x['o'].get('amt')) for x in K if x['s_i'] == s and x['om'] == t and x['live'])
        v['n_ship'] = sum(1 for x in K if x['s_i'] == s and x['sm'] == t and x['shp'])
        v['a_ship'] = sum(x['rev'] for x in K if x['s_i'] == s and x['sm'] == t)
        v['n_bk'] = sum(1 for x in M.DD if x['st'] == s and x['mi'] == t and x['sv'])
        v['a_bk'] = sum(x['amt'] for x in M.DD if x['st'] == s and x['mi'] == t and x['sv'])
        v['n_bkun'] = sum(1 for x in M.DD if x['st'] == s and x['mi'] == t and x['sv'] and x['hit'] == 0)
        v['a_bkun'] = sum(x['amt'] for x in M.DD if x['st'] == s and x['mi'] == t and x['sv'] and x['hit'] == 0)
        v['n_hit'] = sum(1 for x in K if x['s_i'] == s and x['om'] == t and x['pull'] == 1 and x['bkn'] > 0)
        v['n_miss'] = sum(1 for x in K if x['s_i'] == s and x['om'] == t and x['pull'] == 1 and x['bkn'] == 0)
        v['bkd'] = sum(N(x['bkd']) for x in K if x['s_i'] == s and x['om'] == t and x['bkn'] > 0)
        v['tk_all'] = sum(x['amt'] for x in T if x['st'] == s and x['mi'] == t and x['sv'])
        v['tk_rec'] = sum(x['amt'] for x in T if x['ks'] == s and x['rm'] == t)
        v['adj'] = sum(g['amt'] for g in G if g['s_i'] == s and g['rmi'] == t and g['ok'])
        v['pin'], v['pout'] = cls([1]), cls([2])
        v['fd'] = sum(x['wv'] for x in L if x['st'] == s and x['fd'] and x['mi'] == t)
        v['pun'] = sum(x['wv'] for x in L if x['st'] == s and x['mi'] == t and x['rc'] == 1 and x['hit'] == 0 and x['old'] == 0 and not x['fd'])
        v['wd'] = cls([3, 4])
        v['fee_ls'] = cls(list(range(5, 11)) + [12, 13])
        v['dep_ls'] = cls([11])
        v['uncl'] = sum(x['wv'] for x in L if x['st'] == s and x['cl'] == 0 and x['mi'] == t and x['sv'])
        v['alloc'] = (sum(N(x['o'].get('dep')) for x in K if x['s_i'] == s and x['m1'] == t and x['ok'])
                      + sum(N(x['o'].get('bal')) for x in K if x['s_i'] == s and x['m2'] == t and x['ok']))
        v['f'] = sum(x['f'] for x in K if x['s_i'] == s and x['stm'] == t)
        v['ar0'], v['ar1'], v['ary'], v['aro'] = store_ar(s, t - 1), store_ar(s, t), store_ar(s, ty), st['r0']
        a = v['acc']
        v['wb0'] = acct_bal(a, t - 1) if a else 0.0
        v['wb1'] = acct_bal(a, t) if a else 0.0
        sks = [x for x in L if x['st'] == s and x['mi'] <= t and x['sk'] > 0]
        v['wshow'] = max(sks, key=lambda x: x['sk'])['bv'] if sks else ''
        v['wdiff'] = (v['wb1'] - v['wshow']) if v['wshow'] != '' else ''
        lim = M.pend if 1 <= st['type'] <= 4 else M.unpaid
        v['n_pend'] = sum(1 for x in K if x['s_i'] == s and N(x['due']) >= 0.005 and x['shp'])
        v['a_pend'] = sum(N(x['due']) for x in K if x['s_i'] == s and N(x['due']) >= 0.005 and x['shp'])
        v['n_old'] = sum(1 for x in K if x['s_i'] == s and x['shp'] and N(x['due']) >= 0.005 and x['days'] > lim)
        v['zj_pt'] = sum(z['net'] for z in Z if z['eff'] == CT['平台往来'] and z['s_i'] == s and _le(z['mi'], t))
        v['transit'] = (-sum(x['wv'] for x in L if x['st'] == s and x['cl'] == 3 and _le(x['mi'], t))
                        - sum(x['wv'] for x in L if x['st'] == s and x['cl'] == 4 and _le(x['mi'], t)) - v['zj_pt'])
        SD.append(v)
    M.SD = SD

    def supplier_ap(p, tt):
        o = (M.dw[p - 1]['ap0'] - M.dw[p - 1]['pp0']) if p else 0.0
        return (o + sum(x['cu'] for x in K if x['mk_i'] == p and x['shp'] and _le(x['sm'], tt))
                + sum(y['amt'] for y in Y if y['p_i'] == p and y['ok'] and _le(y['mi'], tt))
                + sum(z['net'] for z in Z if z['p_i'] == p and z['eff'] == CT['付货款'] and _le(z['mi'], tt)))
    WL = []
    for p in range(0, N_DW + 1):
        v = dict(p=p, name='（未指定发货方）' if p == 0 else M.dw[p - 1]['name'], type=0 if p == 0 else M.dw[p - 1]['type'])
        v['ap1'], v['apy'], v['ap0'], v['apo'] = supplier_ap(p, t), supplier_ap(p, ty), supplier_ap(p, t - 1), supplier_ap(p, 0)
        v['cost'] = sum(x['cu'] for x in K if x['mk_i'] == p and x['sm'] == t and x['shp'])
        v['cost_e'] = sum(x['cu'] for x in K if x['mk_i'] == p and x['sm'] == t and x['cu_e'] == 1)
        v['n_e'] = sum(1 for x in K if x['mk_i'] == p and x['sm'] == t and x['cu_e'] == 1)
        v['acost'] = sum(N(x['o'].get('acost')) for x in K if x['mk_i'] == p and x['acm'] == t and x['shp'])
        v['yfm'] = sum(y['amt'] for y in Y if y['p_i'] == p and y['mi'] == t and y['ok'])
        v['paym'] = -sum(z['net'] for z in Z if z['p_i'] == p and z['eff'] == CT['付货款'] and z['mi'] == t)
        v['n_unrec'] = sum(1 for x in K if x['mk_i'] == p and x['cu_e'] == 1)
        v['a_unrec'] = sum(x['cu'] for x in K if x['mk_i'] == p and x['cu_e'] == 1)
        v['used'] = 1 if (abs(v['ap1']) >= 0.005 or abs(v['apy']) >= 0.005 or abs(v['cost']) >= 0.005 or abs(v['yfm']) >= 0.005
                          or abs(v['paym']) >= 0.005 or v['n_unrec'] > 0) else 0
        WL.append(v)
    M.WL = WL

    def party_or(q, tt, emp=None):
        qc = sum(x['amt'] for x in Q if x['it'] == 1 and x['p_i'] == q and x['ok']) - sum(x['amt'] for x in Q if x['it'] == 2 and x['p_i'] == q and x['ok'])
        zj = sum(z['net'] for z in Z if z['p_i'] == q and z['eff'] in (CT['预支借支'], CT['往来款'], CT['押金保证金']) and _le(z['mi'], tt))
        gz = sum(N(g['adv']) for g in W if g['e_i'] == emp and g['ok'] and _le(g['mi'], tt)) if emp else 0.0
        return qc - zj - gz
    PQ = []
    for j in range(N_DW + N_YG + 1):
        if j < N_DW:
            q, qn, emp = j + 1, M.dw[j]['name'], None
        elif j < N_DW + N_YG:
            e = j - N_DW + 1
            q, qn, emp = PARTY_EMP_OFF + e, M.yg[e - 1]['name'], e
        else:
            q, qn, emp = 0, '（未指定）', None
        v = dict(q=q, qname=qn, or1=party_or(q, t, emp), ory=party_or(q, ty, emp), oro=party_or(q, 0, emp))
        v['orm'] = (-sum(z['net'] for z in Z if z['p_i'] == q and z['eff'] in (CT['预支借支'], CT['往来款'], CT['押金保证金']) and z['mi'] == t)
                    - (sum(N(g['adv']) for g in W if g['e_i'] == emp and g['ok'] and g['mi'] == t) if emp else 0.0))
        v['qused'] = 1 if abs(v['or1']) >= 0.005 or abs(v['ory']) >= 0.005 or abs(v['orm']) >= 0.005 else 0
        PQ.append(v)
    M.PQ = PQ
    ZH = []
    for a in range(1, N_ACC + 1):
        ac = M.acc[a - 1]
        v = dict(a=a, name=ac['name'], type=ac['type'], used=1 if ac['ok'] == 1 and ac['name'] else 0, bo=ac['open'])
        v['by'], v['b0'], v['b1'] = acct_bal(a, ty), acct_bal(a, t - 1), acct_bal(a, t)
        v['inm'] = (sum(z['net'] for z in Z if z['acc_i'] == a and z['mi'] == t and z['net'] > 0)
                    - sum(z['net'] for z in Z if z['peer_i'] == a and z['mi'] == t and z['net'] < 0)
                    + sum(x['wv'] for x in L if x['acc_i'] == a and x['mi'] == t and x['wv'] > 0))
        v['outm'] = (-sum(z['net'] for z in Z if z['acc_i'] == a and z['mi'] == t and z['net'] < 0)
                     + sum(z['net'] for z in Z if z['peer_i'] == a and z['mi'] == t and z['net'] > 0)
                     - sum(x['wv'] for x in L if x['acc_i'] == a and x['mi'] == t and x['wv'] < 0))
        v['sk_in'] = sum(z['net'] for z in Z if z['acc_i'] == a and z['mi'] == t and z['eff'] in (CT['销售收款'], CT['退客户款']))
        v['pt_m'] = sum(z['net'] for z in Z if z['acc_i'] == a and z['mi'] == t and z['eff'] == CT['平台往来'])
        v['alloc_m'] = (sum(N(x['o'].get('dep')) for x in K if x['a1'] == a and x['m1'] == t and x['ok'])
                        + sum(N(x['o'].get('bal')) for x in K if x['a2'] == a and x['m2'] == t and x['ok']))
        ZH.append(v)
    M.ZH = ZH
    # 资产负债表
    BS = {}
    for col, tt, ar, ap, or_, b in (('B', t, 'ar1', 'ap1', 'or1', 'b1'), ('C', ty, 'ary', 'apy', 'ory', 'by'), ('D', 0, 'aro', 'apo', 'oro', 'bo')):
        v = {}
        acc = lambda cond: sum(z[b] for z in ZH if z['used'] and cond(z['type']))
        v['bank'] = acc(lambda x: x == 1)
        v['cash'] = acc(lambda x: x in (2, 3, 4, 7))
        v['wallet'] = acc(lambda x: x == 5)
        v['pcard'] = sum(z[b] for z in ZH if z['used'] and z['type'] == 6 and z[b] > 0)
        v['transit'] = (-sum(x['wv'] for x in L if x['cl'] == 3 and _le(x['mi'], tt)) - sum(x['wv'] for x in L if x['cl'] == 4 and _le(x['mi'], tt))
                        - sum(z['net'] for z in Z if z['eff'] == CT['平台往来'] and _le(z['mi'], tt)))
        v['ar_p'] = sum(sd[ar] for sd in SD if sd['used'] and 1 <= sd['type'] <= 4 and sd[ar] > 0)
        v['ar_o'] = sum(sd[ar] for sd in SD if sd['used'] and sd['type'] >= 5 and sd[ar] > 0)
        v['prepaid'] = -sum(w[ap] for w in WL if w[ap] < 0)
        v['or_pos'] = sum(w[or_] for w in PQ if w[or_] > 0)
        v['deposit'] = -sum(x['wv'] for x in L if x['cl'] == LC['保证金'] and _le(x['mi'], tt))
        v['tbd'] = (-sum(z['net'] for z in Z if z['ok'] and z['eff'] == 0 and _le(z['mi'], tt))
                    - sum(x['wv'] for x in L if x['cl'] == 0 and x['sv'] and _le(x['mi'], tt)))
        qsum = lambda it: sum(x['amt'] for x in Q if x['it'] == it and x['ok'])
        v['stock'], v['prep_exp'], v['oasset'] = qsum(3), qsum(4), qsum(5)
        v['ap'] = sum(w[ap] for w in WL if w[ap] > 0)
        v['adv'] = -sum(sd[ar] for sd in SD if sd['used'] and sd['type'] >= 1 and sd[ar] < 0)
        v['pool'] = (sum(z['net'] for z in Z if z['eff'] in (CT['销售收款'], CT['退客户款']) and _le(z['mi'], tt))
                     - sum(N(x['o'].get('dep')) for x in K if x['ok'] and _le(x['m1'], tt))
                     - sum(N(x['o'].get('bal')) for x in K if x['ok'] and _le(x['m2'], tt)))
        v['wage'] = (qsum(6) + sum(N(g['gross']) for g in W if g['ok'] and _le(g['mi'], tt)) - sum(N(g['adv']) for g in W if g['ok'] and _le(g['mi'], tt))
                     + sum(z['net'] for z in Z if z['eff'] == CT['发工资'] and _le(z['mi'], tt)))
        v['oap'] = -sum(w[or_] for w in PQ if w[or_] < 0) - sum(z[b] for z in ZH if z['used'] and z['type'] == 6 and z[b] < 0) + qsum(7)
        v['cap'] = qsum(8) + sum(z['net'] for z in Z if z['eff'] == CT['股东投入'] and _le(z['mi'], tt))
        v['draw'] = sum(z['net'] for z in Z if z['eff'] == CT['股东取款'] and _le(z['mi'], tt))
        v['np'] = M.md_sum('np', 0, tt)
        v['cashsum'] = v['bank'] + v['cash'] + v['wallet'] + v['pcard']
        v['asum'] = sum(v[k] for k in ('cashsum', 'transit', 'ar_p', 'ar_o', 'prepaid', 'or_pos', 'deposit', 'tbd', 'stock', 'prep_exp', 'oasset'))
        v['lsum'] = sum(v[k] for k in ('ap', 'adv', 'pool', 'wage', 'oap'))
        BS[col] = v
    D_ = BS['D']
    open_eq = D_['asum'] - D_['lsum'] - D_['cap']
    for col in 'BCD':
        v = BS[col]
        v['ret'] = (open_eq + v['np'] + v['draw']) if col != 'D' else open_eq
        v['esum'] = v['cap'] + v['ret']
        v['total'] = v['lsum'] + v['esum']
        v['chk'] = r2(v['asum'] - v['total'])
    M.BS = BS
    return M
