"""A093 独立的 Python 模型：照规则算录入本每个自动栏、提示，和报表本（列表、首页、供应商汇总、供应商明细、月度汇总）每一格。"""
import datetime as dt
import re
from decimal import Decimal, ROUND_HALF_UP
from layout93 import *
from presets93 import ITEMS, SETTINGS
import rbase93 as RB

EPOCH = dt.date(1899, 12, 30)


def xround(x, n=2):
    return float(Decimal(f'{x:.15g}').quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def serial(d):
    return (d - EPOCH).days


def from_serial(n):
    return EPOCH + dt.timedelta(days=int(n))


def isnum(v):
    return isinstance(v, (int, float, dt.date)) and not isinstance(v, bool)


def numv(v):
    if isinstance(v, dt.datetime):
        return serial(v.date()) + (v - dt.datetime(v.year, v.month, v.day)).total_seconds() / 86400
    if isinstance(v, dt.date):
        return serial(v)
    return float(v)


def xtrim(v):
    """TRIM(v&"")"""
    if v is None:
        return ''
    if isinstance(v, dt.date):
        v = numv(v)
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v)
    return re.sub(' +', ' ', s).strip(' ')


def as_text(v):
    """v&"" (numbers the way Excel writes them)"""
    if v is None:
        return ''
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return fmt_num(v)
    return str(v)


def fmt_num(v):
    v = float(v)
    if v.is_integer():
        return str(int(v))
    return f'{v:.15g}'


def dateval(v):
    if xtrim(v) == '':
        return 0
    if isnum(v):
        n = int(numv(v) // 1)
    else:
        t = xtrim(xtrim(v)[:10]).replace('.', '-').replace('/', '-')
        m = re.fullmatch(r'(\d{4})-(\d{1,2})-(\d{1,2})', t)
        if not m:
            return 0
        try:
            n = serial(dt.date(int(m[1]), int(m[2]), int(m[3])))
        except ValueError:
            return 0
    return n if D_MIN <= n <= D_MAX else 0


def rate_of(v):
    if xtrim(v) == '':
        return ''
    if isnum(v):
        x = numv(v)
    else:
        t = xtrim(v)
        try:
            x = float(t.replace('%', '')) / (100 if '%' in str(v) else 1)
        except ValueError:
            return ''
    return x / 100 if x >= 1 else x


def wild(s):
    return any(ch in s for ch in '*?~')


def red(msg):
    return bool(msg) and not msg.startswith('注意') and not msg.startswith('（')


def cn_int(n):
    n = int(n)
    digits = f'{n:012d}'
    units = {1: '仟', 2: '佰', 3: '拾', 4: '亿' if n >= 100000000 else '', 5: '仟', 6: '佰', 7: '拾',
             8: '万' if (n // 10000) % 10000 > 0 else '', 9: '仟', 10: '佰', 11: '拾'}
    T = ' 壹贰叁肆伍陆柒捌玖'
    raw = ''.join(T[int(digits[k - 1])] + units.get(k, '') for k in range(1, 13))
    s1 = raw.replace(' 仟', ' ').replace(' 佰', ' ').replace(' 拾', ' ')
    s1 = re.sub(' +', ' ', s1).strip(' ')
    return s1.replace(' 亿', '亿').replace(' 万', '万').replace(' ', '零')


def cn_upper(x):
    c = xround(abs(x) * 100, 0)
    c = int(c)
    if c == 0:
        return '零元整'
    yuan, jiao, fen = c // 100, (c % 100) // 10, c % 10
    D_ = '零壹贰叁肆伍陆柒捌玖'
    out = ('负' if x < 0 else '') + (cn_int(yuan) + '元' if yuan > 0 else '')
    if c % 100 == 0:
        return out + '整'
    out += (D_[jiao] + '角') if jiao > 0 else ('零' if yuan > 0 else '')
    out += (D_[fen] + '分') if fen > 0 else '整'
    return out


MSG_GY = dict(noname='没填供应商名称（这一行别的栏有内容）', wild='名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）',
              dup='名称跟上面的重复了（只认上面那一行，进货明细都算在上面那一家）', tax='税点要填数字（例如 7% 或 0.07）',
              item='注意：项目不在【基础资料】② 的清单里（首页按项目汇总时算在「其他」）')
MSG_JH = dict(baddate='日期不对（要填日期，例如 2026-10-08）', nodate='没填日期', nosup='没填供应商',
              badsup='供应商不在【供应商】表里（先到【供应商】加上，名称要一模一样；那一行有红字的也不算）',
              num='条数、数量、结算数量、单价、金额要填数字', noamt='没有金额（填金额，或者填结算数量和单价）',
              diff='注意：金额跟「结算数量×单价」差 1 元以上（对方抹零、扣款，还是填错了？）')


class Model:
    def __init__(self, d):
        self.items = [t for t, _ in ITEMS]
        self.settings = dict(SETTINGS)
        self.gy = []
        for i in range(N_GY):
            s = d['gy'][i] if i < len(d['gy']) else {}
            self.gy.append(dict(s))
        keys = [xtrim(s.get('name')) for s in self.gy]
        low = [k.lower() for k in keys]
        for i, s in enumerate(self.gy):
            s['i'] = i + 1
            s['key'] = keys[i]
            s['first'] = 1 if keys[i] and low.index(low[i]) == i else 0
            t = rate_of(s.get('tax'))
            s['taxv'] = 0 if t == '' else t
            blank = all(xtrim(s.get(k)) == '' for k in GY_INPUT)
            item = xtrim(s.get('item'))
            tip = ''
            if not blank:
                if s['key'] == '':
                    tip = MSG_GY['noname']
                elif wild(s['key']):
                    tip = MSG_GY['wild']
                elif s['first'] == 0:
                    tip = MSG_GY['dup']
                elif xtrim(s.get('tax')) != '' and t == '':
                    tip = MSG_GY['tax']
                elif item != '' and item.lower() not in [x.lower() for x in self.items]:
                    tip = MSG_GY['item']
            s['tip'] = tip
            s['ok'] = 1 if s['key'] != '' and not red(tip) else 0
        self.jh = []
        for i, l0 in enumerate(d['jh']):
            l = dict(l0)
            l['i'] = i + 1
            l['du'] = dateval(l.get('date'))
            sup = xtrim(l.get('sup'))
            if sup == '':
                l['s'] = 0
            else:
                pos = next((j + 1 for j, k in enumerate(low) if k == sup.lower()), 0)
                l['s'] = -1 if pos == 0 else (pos if self.gy[pos - 1]['ok'] == 1 else -1)
            q, p = l.get('qty'), l.get('price')
            l['sqty_d'] = l['sqty'] if l.get('sqty') is not None else (numv(q) if isnum(q) else '')
            if l.get('amt') is not None:
                l['amt_d'] = l['amt']
            elif isnum(l['sqty_d']) and isnum(p):
                l['amt_d'] = xround(numv(l['sqty_d']) * numv(p), 2)
            else:
                l['amt_d'] = ''
            cells = [l.get('date'), l.get('sup'), l.get('doc'), l.get('style'), l.get('name'), l.get('color'), l.get('pcs'), q,
                     l['sqty_d'], l.get('unit'), p, l['amt_d'], l.get('note')]
            blank = all(as_text(v) == '' for v in cells)
            numok = all(xtrim(v) == '' or isnum(v) for v in (l.get('pcs'), q, l['sqty_d'], p, l['amt_d']))
            tip = ''
            if not blank:
                if xtrim(l.get('date')) != '' and l['du'] == 0:
                    tip = MSG_JH['baddate']
                elif l['du'] == 0:
                    tip = MSG_JH['nodate']
                elif sup == '':
                    tip = MSG_JH['nosup']
                elif l['s'] == -1:
                    tip = MSG_JH['badsup']
                elif not numok:
                    tip = MSG_JH['num']
                elif not isnum(l['amt_d']):
                    tip = MSG_JH['noamt']
                elif isnum(l['sqty_d']) and isnum(p) and abs(numv(l['amt_d']) - xround(numv(l['sqty_d']) * numv(p), 2)) >= AMT_TOL:
                    tip = MSG_JH['diff']
            l['tip'] = tip
            l['err'] = 1 if red(tip) else 0
            l['ok'] = 1 if l['du'] > 0 and l['s'] > 0 and isnum(l['amt_d']) and not red(tip) else 0
            l['key'] = l['s'] * KEY_S + l['du'] * KEY_D + l['i'] if l['ok'] else 0
            if l['ok']:
                dd = from_serial(l['du'])
                l['mk'] = l['s'] * 1000000 + dd.year * 100 + dd.month
            else:
                l['mk'] = 0
            l['amt_n'] = numv(l['amt_d']) if l['ok'] else 0
            self.jh.append(l)
        ok = [l for l in self.jh if l['ok']]
        self.last = max((l['du'] for l in ok), default=0)
        self.first = min((l['du'] for l in ok), default=0)
        self.n_ok = len(ok)
        self.n_red = sum(l['err'] for l in self.jh)
        self.n_warn = sum(1 for l in self.jh if l['tip'].startswith('注意'))
        self.gy_red = sum(1 for s in self.gy if red(s['tip']))
        self.gy_n = sum(s['ok'] for s in self.gy)

    # ───────────── 报表
    def lines_of(self, i, a, b):
        return sorted((l for l in self.jh if l['ok'] and l['s'] == i and a <= l['du'] <= b), key=lambda l: l['key'])

    def stats(self, i, a, b):
        L = self.lines_of(i, a, b)
        pos = sum(l['amt_n'] for l in L if l['amt_n'] > 0)
        neg = sum(l['amt_n'] for l in L if l['amt_n'] < 0)
        return dict(n=len(L), pos=pos, neg=neg, net=pos + neg, dmin=min((l['du'] for l in L), default=0),
                    dmax=max((l['du'] for l in L), default=0), L=L)

    def view(self, v):
        """v: dict(home=(a, b), hz=(a, b, item, all), mx=(sup, a, b), yd=(year, item)) with None = 空着"""
        R = {}
        last = self.last
        eom = lambda n: serial((dt.date(from_serial(n).year + (from_serial(n).month == 12), from_serial(n).month % 12 + 1, 1)
                                - dt.timedelta(days=1)))
        ha, hb = v['home']
        a = serial(ha) if ha else (serial(from_serial(last).replace(day=1)) if last > 0 else 0)
        b = serial(hb) if hb else (max(a, eom(last)) if last > 0 else a)
        R['home_ab'] = (a, b)
        za, zb, zitem, zall = v['hz']
        z_a = serial(za) if za else a
        z_b = serial(zb) if zb else (max(z_a, b) if za else b)
        R['hz_ab'] = (z_a, z_b)
        zitem = xtrim(zitem)
        zall = 1 if xtrim(zall) == '全部供应商' else 0
        yr, yitem = v['yd']
        year = int(yr) if yr else (from_serial(last).year if last > 0 else 2026)
        yitem = xtrim(yitem)
        R['year'] = year
        lb = []
        for s in self.gy:
            i = s['i']
            row = dict(i=i, name=s['key'] if s['ok'] else '')
            nmok = row['name'] != ''
            for k in ('item', 'way', 'payee', 'acct', 'bank'):
                row[k] = xtrim(s.get(k)) if nmok else ''
            row['tax'] = s['taxv'] if nmok else 0
            anyl = [l for l in self.jh if l['ok'] and l['s'] == i]
            row['any'] = 1 if nmok and anyl else 0
            h = self.stats(i, a, b) if row['any'] else dict(n=0, pos=0, neg=0, net=0, dmin=0, dmax=0, L=[])
            z = self.stats(i, z_a, z_b) if row['any'] else dict(n=0, pos=0, neg=0, net=0, dmin=0, dmax=0, L=[])
            row.update(nh=h['n'], ph=h['pos'], gh=h['neg'], mh=h['net'], th=xround(h['net'] * row['tax'], 2),
                       nz=z['n'], pz=z['pos'], gz=z['neg'], mz=z['net'], tz=xround(z['net'] * row['tax'], 2), dmin=z['dmin'], dmax=z['dmax'])
            row['sz'] = 1 if nmok and (z['n'] > 0 or zall == 1) and (zitem == '' or row['item'].lower() == zitem.lower()) else 0
            y0, y1 = serial(dt.date(year, 1, 1)), serial(dt.date(year + 1, 1, 1))
            row['ny'] = sum(1 for l in anyl if y0 <= l['du'] < y1) if row['any'] else 0
            row['sy'] = 1 if row['ny'] > 0 and (yitem == '' or row['item'].lower() == yitem.lower()) else 0
            row['months'] = [sum(l['amt_n'] for l in anyl if from_serial(l['du']).year == year and from_serial(l['du']).month == m)
                             for m in range(1, 13)]
            row['has'] = 1 if nmok else 0
            lb.append(row)
        c = 0
        cy = 0
        ch = 0
        for row in lb:
            c += row['sz']
            row['cz'] = c
            cy += row['sy']
            row['cy'] = cy
            ch += row['has']
            row['ch'] = ch
        names = [row['name'] for row in lb if row['has']]
        for k, row in enumerate(lb):
            row['lname'] = names[k] if k < len(names) else ''
        R['lb'] = lb
        R['lb_count'] = (ch, len([x for x in self.items if x]))
        # 首页
        home = dict(n=sum(1 for r in lb if r['nh'] > 0), cnt=sum(r['nh'] for r in lb), pos=sum(r['ph'] for r in lb),
                    neg=sum(r['gh'] for r in lb), net=sum(r['mh'] for r in lb), tax=sum(r['th'] for r in lb))
        home['gross'] = home['net'] + home['tax']
        direct = sum(l['amt_n'] for l in self.jh if l['ok'] and a <= l['du'] <= b)
        home['chk'] = xround(home['net'] - direct, 2)
        R['home'] = home
        R['chk'] = dict(cnt=self.n_ok, red=self.n_red, warn=self.n_warn, gy=self.gy_n, gyred=self.gy_red,
                        dmin=self.first if self.first else '', dmax=self.last if self.last else '')
        items = [x for x in self.items if x]
        xm = []
        for it in items:
            rr = [r for r in lb if r['item'].lower() == it.lower()]
            e = dict(item=it, n=sum(1 for r in rr if r['nh'] > 0), cnt=sum(r['nh'] for r in rr), pos=sum(r['ph'] for r in rr),
                     neg=sum(r['gh'] for r in rr), net=sum(r['mh'] for r in rr), tax=sum(r['th'] for r in rr))
            e['gross'] = e['net'] + e['tax']
            xm.append(e)
        R['xm'] = xm
        R['xm_oth'] = {k: xround(home[k] - sum(e[k] for e in xm), 2) for k in ('n', 'cnt', 'pos', 'neg', 'net', 'tax', 'gross')}
        if last > 0 or ha:
            R['home_text'] = ('这段期间：' + from_serial(a).isoformat() + ' 至 ' + from_serial(b).isoformat()
                              + ('（空着＝最后一笔来货那个月）' if not ha and not hb else '')) if a else '录入本【进货明细】还没有算得进来的行'
        else:
            R['home_text'] = '录入本【进货明细】还没有算得进来的行'
        # 供应商汇总
        hz = [r for r in lb if r['sz']]
        R['hz'] = hz
        R['hz_text'] = '' if z_a == 0 else f'期间：{from_serial(z_a).isoformat()} 至 {from_serial(z_b).isoformat()}，共 {len(hz)} 家'
        # 月度汇总
        R['yd'] = [r for r in lb if r['sy']]
        R['yd_text'] = f'{year}年，共 {len(R["yd"])} 家'
        # 供应商明细
        msup, ma, mb = v['mx']
        first_hz = hz[0]['i'] if hz else 0
        if xtrim(msup) == '':
            sel = first_hz if first_hz > 0 else next((r['i'] for r in lb if r['any']), 0)
        else:
            sel = next((r['i'] for r in lb if r['name'] and r['name'].lower() == xtrim(msup).lower()), -1)
        m_a = serial(ma) if ma else a
        m_b = serial(mb) if mb else (max(m_a, b) if ma else b)
        R['mx_sel'] = sel
        R['mx_ab'] = (m_a, m_b)
        if sel > 0:
            row = lb[sel - 1]
            st = self.stats(sel, m_a, m_b)
            rate = row['tax']
        else:
            row, st, rate = None, dict(n=0, pos=0, neg=0, net=0, L=[]), 0
        n = st['n']
        nl = min(n, RB.N_MX)
        taxamt = xround(st['net'] * rate, 2)
        gross = st['net'] + taxamt
        t = 2 if rate > 0 else 0
        L = st['L']
        tot = dict(n=n, nl=nl, pos=st['pos'], neg=st['neg'], net=st['net'], rate=rate, tax=taxamt, gross=gross, t=t,
                   pcs=sum(numv(l['pcs']) for l in L if isnum(l.get('pcs'))),
                   qty=sum(numv(l['qty']) for l in L if isnum(l.get('qty'))),
                   sqty=sum(numv(l['sqty_d']) for l in L if isnum(l['sqty_d'])),
                   upper=cn_upper(gross if t > 0 else st['net']))
        R['mx_tot'] = tot
        R['mx_lines'] = L[:nl]
        R['mx_row'] = row
        if sel == -1:
            R['mx_hint'] = '供应商不在【供应商】表里（名称要一模一样）'
        elif sel == 0:
            R['mx_hint'] = '还没有供应商'
        else:
            R['mx_hint'] = f'共 {n} 笔' + (f'，只列前 {RB.N_MX:,} 笔（缩短日期再看）' if n > RB.N_MX else '')
        R['mx_last'] = RB.MX_HEAD if sel <= 0 else RB.MX0 - 1 + nl + 5 + t
        maker = xtrim(self.settings.get('maker'))
        body = []
        for kk in range(1, RB.N_MX + RB.MX_TAIL + 1):
            if sel <= 0:
                seg = 0
            elif kk <= nl:
                seg = 1
            elif kk == nl + 1:
                seg = 2
            elif kk == nl + 2:
                seg = 3
            elif t > 0 and kk == nl + 3:
                seg = 4
            elif t > 0 and kk == nl + 4:
                seg = 5
            elif kk == nl + 3 + t:
                seg = 6
            elif kk == nl + 4 + t:
                seg = 7
            elif kk == nl + 5 + t:
                seg = 8
            else:
                seg = 0
            cells = dict.fromkeys(['seq', 'date', 'doc', 'style', 'name', 'color', 'pcs', 'qty', 'sqty', 'unit', 'price', 'amt', 'note'], '')
            if seg == 1:
                l = L[kk - 1]
                nv = lambda v: '' if as_text(v) == '' else (numv(v) if isnum(v) else 0)
                cells.update(seq=kk, date=l['du'], doc=as_text(l.get('doc')), style=as_text(l.get('style')), name=as_text(l.get('name')),
                             color=as_text(l.get('color')), pcs=nv(l.get('pcs')), qty=nv(l.get('qty')), sqty=nv(l['sqty_d']),
                             unit=as_text(l.get('unit')), price=nv(l.get('price')), amt=l['amt_n'], note=as_text(l.get('note')))
            elif seg == 2:
                cells.update(seq='合计', pcs=tot['pcs'], qty=tot['qty'], sqty=tot['sqty'], amt=tot['net'])
            elif seg == 3:
                cells.update(seq='其中', date='来货', doc=tot['pos'], style='退货、扣款', name=tot['neg'])
            elif seg == 4:
                cells.update(seq='税额', date='税点', doc=fmt_num(round(rate * 100, 4)) + '%', amt=taxamt)
            elif seg == 5:
                cells.update(seq='含税合计', amt=gross)
            elif seg == 6:
                cells.update(seq='大写', date='含税合计' if t > 0 else '对账金额', name=tot['upper'])
            elif seg == 8:
                cells.update(seq='制单：', date=maker, style='审核：', name='供应商确认（签字盖章）：', amt='日期：')
            body.append((seg, cells))
        R['mx_body'] = body
        return R
