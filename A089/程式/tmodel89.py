"""Independent Python model of the A089 report book (第四版): from the entry sheets' values (the typed cells and the entry book's own
row helpers, after LibreOffice recalculated the merged copy) it works out every report number by the rules in CLAUDE.md, the same
way a person would, without the report book's formulas. tview89 compares it with what LibreOffice calculated.
Model(vals, view): vals = {sheet: {(row, col_letter): value}} of the merged copy; view = the 首页 / selector settings."""
import datetime as dt
from layout89 import *
DEPT_NONE = '（业务员没登记或没填事业部）'
from tentry89 import (EPOCH, serial, isnum, N, xtext, trim, xround, pct, numtxt, ymd, date_of, eomonth, month_in, code_of)


def T(v):
    return xtext(v)


def nk(v):
    return trim(v).replace('（', '(').replace('）', ')')


class Model:
    def __init__(self, vals, view):
        self.v = vals
        self.view = view

    def c(self, sheet, row, col):
        return self.v.get(sheet, {}).get((row, col))

    # ------------------------------------------------------------------ settings and lists
    def settings(self):
        c = lambda k: self.c(JC, SET[k], 'B')
        op = serial(c('open'))
        self.open = int(op) if isinstance(op, (int, float)) else date_of(2026, 1, 1)
        oy, om = ymd(self.open)
        self.open_mi = oy * 12 + om
        self.sign = -1 if T(c('sign')).strip() == '加' else 1
        self.kdpre = N(c('kdpre'))
        kw = T(c('kdkw')).strip()
        self.kdkw = kw if kw else KDKW_DEFAULT

    def kof(self, day):
        y, m = ymd(day)
        return y * 12 + m - self.open_mi + 1

    def lists(self):
        g = self.c
        self.sy = []
        for i in range(1, N_SY + 1):
            r = SY_R0 + i - 1
            s = lambda k: g(SY, r, SYc[k])
            b1t = T(s('b1')).strip()[:4]
            self.sy.append(dict(
                name=T(s('name')), type=N(g(SY, r, SYH['st'])), insc=N(g(SY, r, SYH['insc'])), first=N(g(SY, r, SYH['first'])),
                r1=pct(s('r1')), b1={'出库金额': 1, '进货金额': 2, '提款金额': 3, '高开金额': 4}.get(b1t, 1), r2=pct(s('r2')),
                r3a=pct(s('r3a')), t3=N(s('t3')), r3b=pct(s('r3b')), paper=numtxt(s('paper')), e_hi=numtxt(s('e_hi')),
                e_mid=numtxt(s('e_mid')), e_half=pct(s('e_half'), 0.5), b3=2 if T(s('b3')).strip() == '开票减底价' else 1))
        self.kh = [dict(name=T(g(KH, KH_R0 + i, KHc['name'])), sp=T(g(KH, KH_R0 + i, KHc['sp']))) for i in range(N_KH)]
        self.ry = [dict(name=T(g(RY, RY_R0 + i, RYc['name'])), rt=N(g(RY, RY_R0 + i, RYH['rt'])), fa=N(g(RY, RY_R0 + i, RYH['fa'])),
                        first=N(g(RY, RY_R0 + i, RYH['first'])), dept=T(g(RY, RY_R0 + i, RYc['dept']))) for i in range(N_RY)]
        # 事业部 key: the first 人员 row (among each name's first row) with the same trimmed 事业部 (MATCH: no case)
        seen_d = {}
        for i, p in enumerate(self.ry, 1):
            p['dkey'] = trim(p['dept']) if (p['first'] == 1 and trim(p['dept']) != '') else ''
            if p['dkey'] and p['dkey'].lower() not in seen_d:
                seen_d[p['dkey'].lower()] = i
        for i, p in enumerate(self.ry, 1):
            p['dk'] = seen_d[p['dkey'].lower()] if p['dkey'] else 0
            p['dfirst'] = 1 if (p['dk'] > 0 and p['dk'] == i) else 0
        sp = []
        seen = {}
        for i in range(N_SP):
            r = SP_R0 + i
            name = T(g(SP, r, SPc['name']))
            d = dict(name=name, cost=N(g(SP, r, SPc['cost'])), dj=N(g(SP, r, SPc['dj'])), gh=N(g(SP, r, SPc['gh'])),
                     sup=T(g(SP, r, SPc['sup'])))
            key = name.strip().lower()
            d['first'] = 1 if name.strip() and key not in seen else 0
            if d['first']:
                seen[key] = i
            cat = T(g(SP, r, SPc['cat'])).strip()
            d['ckey'] = (cat if cat else name.strip()) if d['first'] else ''
            d['gtxt'] = T(g(SP, r, SPc['gift'])).strip()
            sp.append(d)
        cidx, ck_first = {}, {}
        n = 0
        for i, d in enumerate(sp):
            if d['ckey'] and d['ckey'].lower() not in ck_first:
                n += 1
                ck_first[d['ckey'].lower()] = n
                cidx[n] = d['ckey']
        for d in sp:
            d['grp'] = ck_first.get(d['ckey'].lower(), 0) if d['ckey'] else 0
            d['gift'] = ck_first.get(d['gtxt'].lower(), 0) if (d['first'] and d['gtxt']) else 0
        self.sp, self.n_grp, self.gname = sp, n, cidx
        self.ac = [dict(name=T(g(JC, JR0 + i, ACCc['name'])), open=N(g(JC, JR0 + i, ACCc['open']))) for i in range(N_ACC)]
        ca = []
        for i in range(N_CAT):
            r = JR0 + i
            t = T(g(JC, r, CATc['type'])).strip()
            allt = CAT_TYPES + list(OLD_TYPES)
            m = allt.index(t) + 1 if t in allt else 0
            ct = CT['高开返点'] if m > len(CAT_TYPES) else m
            it = T(g(JC, r, CATc['item'])).strip()
            pl = 0 if ct == 0 else (PLI[it] if it in PLI else PL_DEF.get(ct, 0))
            ca.append(dict(name=T(g(JC, r, CATc['name'])), ct=ct, pl=pl))
        self.ca = ca
        self.js = [dict(name=T(g(KH, JS_R0 + i, JSc['name'])).strip(), fast=1 if T(g(KH, JS_R0 + i, JSc['fast'])).strip() == '是' else 0)
                   for i in range(N_JS)]
        names = [d['name'] for d in sp]

        def pidx(txt):
            t = txt.strip()
            for i, nm_ in enumerate(names):
                if nm_.lower() == t.lower() and t:
                    return i + 1
            return 0
        self.pidx = pidx
        jg = []
        for i in range(N_JG):
            r = JG_R0 + i
            p = pidx(T(g(JG, r, JGc['prod'])))
            dd = serial(g(JG, r, JGc['date']))
            d = int(dd) if isinstance(dd, (int, float)) else 0
            row = dict(p=p, d=d)
            for k in ('cost', 'dj', 'gh'):
                v = serial(g(JG, r, JGc[k]))
                row[k] = N(v)
                row['k' + k] = p * 100000 + d if (p > 0 and d > 0 and isinstance(v, (int, float))) else 0
            jg.append(row)
        self.jg = jg
        fy = []
        for i in range(N_FY):
            r = FY_R0 + i
            m0 = month_in(g(FY, r, FYc['month']))
            bz = T(g(FY, r, FYc['biz'])).strip()
            b = next((j + 1 for j, s in enumerate(self.sy) if s['name'].lower() == bz.lower() and bz), 0)
            bk = 0 if (b == 0 or m0 == 0) else b * 1000 + self.kof(m0)
            fees = {k: N(g(FY, r, FYc[k])) for k in FY_FEES}
            has = 1 if any(isnum(serial(g(FY, r, FYc[k]))) for k in FY_FEES) else 0
            fy.append(dict(bk=bk, fees=fees, has=has))
        self.fy = fy
        qk = []
        for b in range(1, N_KCB + 1):
            C = kc_cols(b)
            for i in range(N_KC):
                r = KC_R0 + i
                prod = T(g(KC, r, C['prod'])).strip()
                qk.append(dict(p=pidx(prod) if prod else 0, q=N(g(KC, r, C['q0']))))
        self.qk = qk
        qy = []
        for i in range(N_QY):
            r = QY_R0 + i
            it = T(g(QY, r, QYc['item'])).strip()
            code = QY_ITEMS.index(it) + 1 if it in QY_ITEMS else 0
            qy.append(dict(it=code, obj=nk(g(QY, r, QYc['obj'])), amt=N(g(QY, r, QYc['amt'])) if code else 0.0,
                           cl=1 if T(g(QY, r, QYc['st'])).strip() == '已付清' else 0))
        self.qy = qy

    def price_at(self, field, p, d):
        if p <= 0 or d <= 0:
            return 0.0
        k = 'k' + field
        lo, hi = p * 100000, p * 100000 + d
        cands = [row[k] for row in self.jg if lo < row[k] <= hi]
        if cands:
            mx = max(cands)
            last = [row for row in self.jg if row[k] == mx][-1]
            return last[field]
        return self.sp[p - 1][field]

    # ------------------------------------------------------------------ mirrors
    def rows(self, sheet, r0, n):
        return [r0 + i for i in range(n)]

    def mirrors(self):
        g = self.c
        NMm = NM
        # ---- 销售
        xm = []
        H, C = XSH, XSc
        for r in range(XS_R0, XS_R0 + CAP[XS]):
            has = N(g(XS, r, H['has']))
            row = dict(r=r, has=has)
            for key, colm in (('du', H['du']), ('krow', H['krow']), ('prow', H['prow']), ('prw', H['prw']), ('rt', H['rt']),
                              ('fa', H['fa']), ('brow', H['brow']), ('bt', H['bt']), ('insc', H['insc']), ('eok', H['ok']),
                              ('fast', H['fast']), ('qty', C['qty']), ('amt', C['amt']), ('djamt', C['djamt']), ('p35', C['p35']),
                              ('p165', C['p165']), ('exp', C['exp'])):
                row[key] = 0.0 if has == 0 else N(g(XS, r, colm))
            for key, colm in (('cus', C['cus']), ('sp', C['sp']), ('st', C['st']), ('inv', C['inv']), ('settle', C['settle'])):
                row[key] = '' if has == 0 else T(g(XS, r, colm))
            row['prod'] = T(g(XS, r, C['prod']))           # read straight from the entry row (业务员高开 ②)
            row['price'] = N(g(XS, r, C['price']))
            xm.append(row)
        self.xm = xm
        for x in xm:
            # the names the report shows: registered ones as in 客户登记／人员登记, others as typed
            x['cusn'] = self.kh[int(x['krow']) - 1]['name'] if x['krow'] > 0 else x['cus']
            x['spn'] = self.ry[int(x['prw']) - 1]['name'] if x['prw'] > 0 else x['sp']
            x['k'] = self.kof(x['du']) if x['eok'] == 1 else 0
            x['ok'] = 1 if (x['eok'] == 1 and 1 <= x['k'] <= NMm) else 0
            x['yi'] = (ymd(x['du'])[0] - 2000) * 12 + ymd(x['du'])[1] if x['ok'] else 0
        # customers not in 客户登记 (numbered by first appearance)
        cu = {}
        for x in xm:
            if x['ok'] and x['krow'] == 0:
                key = x['cus'].lower()
                if key not in cu:
                    cu[key] = len(cu) + 1
        self.cu = cu
        self.cu_names = {}
        for x in xm:
            if x['ok'] and x['krow'] == 0 and x['cus'].lower() in cu and cu[x['cus'].lower()] not in self.cu_names:
                self.cu_names[cu[x['cus'].lower()]] = x['cus']
        N_KX = 300 if not SMALL else 30
        for x in xm:
            if x['ok'] == 0:
                x['ck'] = 0
            elif x['krow'] > 0:
                x['ck'] = int(x['krow'])
            else:
                n = cu.get(x['cus'].lower(), 0)
                x['ck'] = 0 if n > N_KX else N_KH + n
        # ---- 采购
        gm = []
        H, C = GJH, GJc
        for r in range(GJ_R0, GJ_R0 + CAP[GJ]):
            has = N(g(GJ, r, H['has']))
            row = dict(r=r, has=has)
            for key, colm in (('du', H['du']), ('idu', H['idu']), ('brow', H['brow']), ('prow', H['prow']), ('eok', H['ok']),
                              ('ibpk', H['ibpk']), ('qty', C['qty']), ('amt', C['amt']), ('disc', C['disc'])):
                row[key] = 0.0 if has == 0 else N(g(GJ, r, colm))
            for key, colm in (('sup', C['sup']), ('st', C['st'])):
                row[key] = '' if has == 0 else T(g(GJ, r, colm))
            gm.append(row)
        for x in gm:
            x['k'] = self.kof(x['du']) if x['eok'] == 1 else 0
            x['ok'] = 1 if (x['eok'] == 1 and 1 <= x['k'] <= NMm and x['brow'] > 0 and x['prow'] > 0) else 0
            x['net'] = x['amt'] - x['disc'] if x['ok'] else 0.0
            x['ik'] = self.kof(max(x['idu'], x['du'])) if x['ibpk'] > 0 else 0
            inr = x['ibpk'] > 0 and 1 <= x['ik'] <= NMm
            x['snet'] = x['amt'] - x['disc'] if inr else 0.0
            x['sq'] = x['qty'] if inr else 0.0
            x['skm'] = x['prow'] * 100 + x['ik'] if inr else 0
            x['pre'] = 1 if (x['du'] > 0 and x['du'] < self.open and inr) else 0
            x['yi'] = (ymd(x['du'])[0] - 2000) * 12 + ymd(x['du'])[1] if x['ok'] else 0
            x['open'] = 1 if (x['ok'] and x['st'].strip() != '已付清') else 0
            x['apc'] = x['net'] if (x['ok'] and not x['open']) else 0.0
        sid = {}
        for x in gm:
            if x['ok']:
                key = nk(x['sup'])
                if key and key.lower() not in sid:
                    sid[key.lower()] = (len(sid) + 1, key)
        self.sup = sid
        for x in gm:
            key = nk(x['sup']).lower() if x['ok'] else ''
            x['sid'] = sid[key][0] if key in sid else 0
        self.gm = gm
        # ---- 资金
        zm = []
        H, C = ZJH, ZJc
        for r in range(ZJ_R0, ZJ_R0 + CAP[ZJ]):
            has = N(g(ZJ, r, H['has']))
            row = dict(r=r, has=has)
            for key in ('du', 'acc', 'cat', 'ct', 'peer', 'pe', 'ok', 'net'):
                row[key if key != 'ok' else 'eok'] = 0.0 if has == 0 else N(g(ZJ, r, H[key]))
            for key, colm in (('memo', C['memo']), ('catn', C['cat']), ('obj', C['obj'])):
                row[key] = '' if has == 0 else T(g(ZJ, r, colm))
            zm.append(row)
        for x in zm:
            x['k'] = self.kof(x['du']) if x['eok'] == 1 else 0
            x['ok'] = 1 if (x['eok'] == 1 and 1 <= x['k'] <= NMm) else 0
            x['v'] = x['net'] if x['ok'] else 0.0
            x['pev'] = x['pe'] if x['ok'] else 0
            x['pl'] = self.ca[int(x['cat']) - 1]['pl'] if x['cat'] > 0 else 0
            x['kd'] = 1 if (x['ok'] and (x['catn'].strip() == CAT_FAST or (x['ct'] == CT['收货款'] and self.kdkw.lower() in x['memo'].lower())))\
                else 0
            if x['ok'] == 0:
                x['typ'] = 0
            elif x['cat'] <= 0 or x['ct'] == 0 or (x['ct'] == CT['内部转账'] and x['pe'] == 0):
                x['typ'] = 99
            else:
                x['typ'] = int(x['ct'])
            x['rcv'] = x['v'] if (x['typ'] == CT['收货款'] and x['kd'] == 0) else 0.0
            x['kdm'] = x['v'] if x['kd'] else 0.0
            plt = x['typ'] in (CT['费用'], CT['收费用'], CT['其他收入'])
            x['plk'] = x['pl'] * 100 + x['k'] if (plt and x['pl'] > 0) else 0
            x['plv'] = 0.0 if x['plk'] == 0 else (x['v'] if x['pl'] <= len(PL_INC_ITEMS) else -x['v'])
            x['nob'] = nk(x['obj']) if x['ok'] else ''
        self.zm = zm
        # ---- 红包, 工资, 调整
        hm = []
        for r in range(HB_R0, HB_R0 + CAP[HB]):
            has = N(g(HB, r, HBH['has']))
            lo = 0 if has == 0 else N(g(HB, r, HBH['lo']))
            amt = 0 if has == 0 else N(g(HB, r, HBc['amt']))
            k = self.kof(lo) if (lo > 0 and amt != 0) else 0
            ok = 1 if 1 <= k <= NMm else 0
            cus = T(g(HB, r, HBc['cus'])).strip() if has else ''
            prod = T(g(HB, r, HBc['prod'])).strip() if has else ''
            ck = next((i + 1 for i, d in enumerate(self.kh) if d['name'].lower() == cus.lower() and cus), 0) if ok else 0
            p = self.pidx(prod) if (ok and prod) else 0
            hm.append(dict(r=r, has=has, k=k, ok=ok, mend=eomonth(lo, 0) if ok else 0, ck=ck, p=p, v=amt if ok else 0.0))
        self.hm = hm
        wm = []
        for r in range(GZ_R0, GZ_R0 + CAP[GZ]):
            has = N(g(GZ, r, GZH['has']))
            lo = 0 if has == 0 else month_in(g(GZ, r, GZc['month']))
            k = self.kof(lo) if lo > 0 else 0
            ok = 1 if (1 <= k <= NMm and T(g(GZ, r, GZc['name'])).strip()) else 0
            wm.append(dict(has=has, lo=lo, k=k, ok=ok, v=N(g(GZ, r, GZc['pay'])) if ok else 0.0))
        self.wm = wm
        tm = []
        for r in range(TZ_R0, TZ_R0 + CAP[TZ]):
            has = N(g(TZ, r, TZH['has']))
            d0 = 0 if has == 0 else N(g(TZ, r, TZc['date']))
            du = int(d0) if 36526 <= d0 < 73051 else 0
            k = self.kof(du) if du >= self.open else 0
            typ = T(g(TZ, r, TZc['atype'])).strip() if has else ''
            tt = TZ_TYPES.index(typ) + 1 if typ in TZ_TYPES else 0
            ok = 1 if (1 <= k <= NMm and tt > 0) else 0
            tm.append(dict(r=r, has=has, du=du, k=k, tt=tt, ok=ok, v=N(g(TZ, r, TZc['amt'])) if ok else 0.0,
                           nob=nk(g(TZ, r, TZc['obj'])) if ok else ''))
        self.tm = tm
        # 首页 录入检查: the first entry row a mirror does not read has data (超出取数上限); the last row with data (快满了)
        self.over, self.lastx = {}, {}
        for p, sh_, hcol, rows_ in (('xm', XS, XSH['has'], self.xm), ('gm', GJ, GJH['has'], self.gm), ('zm', ZJ, ZJH['has'], self.zm),
                                    ('tm', TZ, TZH['has'], self.tm), ('hm', HB, HBH['has'], self.hm), ('wm', GZ, GZH['has'], self.wm)):
            self.over[p] = 1 if N(g(sh_, ROW0[sh_] + CAP[sh_], hcol)) == 1 else 0
            self.lastx[p] = max([i + 1 for i, x in enumerate(rows_) if x['has'] == 1] or [0])

    # ------------------------------------------------------------------ 列表 dates
    def dates(self):
        vw = self.view
        cands = [self.open]
        cands += [x['du'] for x in self.xm if x['ok']]
        cands += [x['du'] for x in self.gm if x['ok']] + [x['idu'] for x in self.gm if x['ok']]
        cands += [x['du'] for x in self.zm if x['ok']]
        self.last = int(max(cands))
        ly, lm = ymd(self.last)
        self.lastk = ly * 12 + lm - self.open_mi + 1
        b4 = serial(vw.get('B4'))
        self.y = int(b4) if isinstance(b4, (int, float)) else ly
        d4 = serial(vw.get('D4'))
        self.m = int(d4) if isinstance(d4, (int, float)) and 1 <= d4 <= 12 else (lm if self.y == ly else 12)
        self.selk = self.y * 12 + self.m - self.open_mi + 1
        self.mend = date_of(self.y, self.m + 1, 0)
        self.mpre = date_of(self.y, self.m, 0)
        self.ypre = date_of(self.y, 1, 0)
        h4, f4 = serial(vw.get('H4')), serial(vw.get('F4'))
        self.qhi = int(h4) if isinstance(h4, (int, float)) else self.mend
        self.qlo = int(f4) - 1 if isinstance(f4, (int, float)) else self.ypre
        b5 = T(vw.get('B5')).strip()
        self.per = 2 if b5 == '本年' else (3 if b5 == '区间' else 1)
        self.plo = [self.mpre, self.ypre, self.qlo][self.per - 1]
        self.phi = [self.mend, self.mend, self.qhi][self.per - 1]
        self.ystart_k = self.y * 12 + 1 - self.open_mi + 1
        self.bk = max(0, min(self.selk, NM))
        self.bdate = self.open - 1 if self.selk < 1 else (eomonth(self.open, NM - 1) if self.selk > NM else self.mend)

    # ------------------------------------------------------------------ sales row amounts, 库存, 商业费用
    def ledgers(self):
        xm, NMm = self.xm, NM
        # 库存底稿 (weighted average per product per month)
        self.kd = {}
        for p in range(1, N_SP + 1):
            sp = self.sp[p - 1]
            prev_avg, qc, vc = 0.0, 0.0, 0.0
            for k in range(1, NMm + 1):
                on = 1 if (sp['first'] == 1 and k <= max(1, self.lastk)) else 0
                if not on:
                    self.kd[(p, k)] = dict(avg=0.0, qo=0.0, vo=0.0, qc=0.0, vc=0.0, qin=0.0, vin=0.0, qout=0.0)
                    prev_avg = 0.0
                    qc, vc = 0.0, 0.0
                    continue
                if k == 1:
                    qo = sum(q['q'] for q in self.qk if q['p'] == p)
                    vo = qo * self.price_at('cost', p, self.open)
                else:
                    qo, vo = qc, vc
                key = p * 100 + k
                qin = sum(x['sq'] for x in self.gm if x['skm'] == key)
                vin = sum(x['snet'] for x in self.gm if x['skm'] == key)
                if qo + qin > 0:
                    avg = (vo + vin) / (qo + qin)
                elif qin > 0:
                    avg = vin / qin
                elif k > 1 and prev_avg > 0:
                    avg = prev_avg
                else:
                    avg = self.price_at('cost', p, eomonth(self.open, k - 1))
                qout = sum(x['qty'] for x in xm if x.get('skm') == key)
                qc = qo + qin - qout
                vc = vo + vin - qout * avg
                prev_avg = avg
                self.kd[(p, k)] = dict(avg=avg, qo=qo, vo=vo, qc=qc, vc=vc, qin=qin, vin=vin, qout=qout)
        # must know skm before the loop above: computed in rows()
        return

    def sales_rows(self):
        xm = self.xm
        for x in xm:
            ok = x['ok'] == 1
            p = int(x['prow'])
            x['skm'] = p * 100 + x['k'] if (ok and x['bt'] != 2 and p > 0) else 0
        self.ledgers()
        for x in xm:
            ok = x['ok'] == 1
            p, b = int(x['prow']), int(x['brow'])
            spd = self.sp[p - 1] if p > 0 else None
            x['grp'] = spd['grp'] if p > 0 else 0
            x['gift'] = spd['gift'] if p > 0 else 0
            x['avg'] = self.kd[(p, x['k'])]['avg'] if (ok and x['bt'] != 2 and p > 0) else 0.0
            x['cstd'] = self.price_at('cost', p, int(x['du'])) if (ok and x['bt'] == 2) else 0.0
            if not ok:
                x['cost'] = 0.0
            elif x['bt'] == 2:
                x['cost'] = xround(x['qty'] * x['cstd'])
            else:
                x['cost'] = xround(x['qty'] * x['avg'])
            x['cin'] = x['cost'] if x['gift'] == 0 else 0.0
            x['cup'] = x['cost'] if x['gift'] > 0 else 0.0
            x['gk'] = x['amt'] - x['djamt'] if (ok and x['rt'] == 1) else 0.0
            x['app'] = ok and x['rt'] == 1 and x['fa'] == 1 and x['insc'] == 1
            x['bkey'] = int(x['du']) * 1000000 + b * 10000 + x['ck'] if ok else 0
        billdj = {}
        for x in xm:
            if x['ok']:
                billdj[x['bkey']] = billdj.get(x['bkey'], 0.0) + x['djamt']
        first_bkey = {}
        for i, x in enumerate(xm):
            if x['bkey'] not in first_bkey:
                first_bkey[x['bkey']] = i
        for i, x in enumerate(xm):
            ok = x['ok'] == 1
            b = int(x['brow'])
            sy = self.sy[b - 1] if b > 0 else None
            if x['app'] and x['exp'] > 0:
                bd = billdj[x['bkey']]
                f = 0 if bd >= sy['e_hi'] else (sy['e_half'] if (sy['e_mid'] > 0 and bd >= sy['e_mid']) else 1)
                x['exs'] = xround(x['exp'] * f)
            else:
                x['exs'] = 0.0
            x['ded'] = x['p35'] + x['p165'] + x['exs'] if x['app'] else 0.0
            x['fan'] = x['gk'] - self.sign * x['ded'] if (ok and x['rt'] == 1 and x['fa'] == 1) else 0.0
            x['slf'] = x['gk'] if (ok and x['rt'] == 1 and x['fa'] == 2) else 0.0
            x['rb'] = x['fan'] + x['slf']
            x['ar'] = 0.0 if not ok else (x['djamt'] if (x['rt'] == 1 and x['fa'] == 2) else x['amt'])
            x['open'] = 1 if (ok and x['st'].strip() != '已付清') else 0
            x['arc'] = x['ar'] if (ok and not x['open'] and x['fast'] == 0) else 0.0
            x['arf'] = x['ar'] if (ok and not x['open'] and x['fast'] == 1) else 0.0
            x['apz'] = x['cost'] if (ok and x['bt'] == 2) else 0.0
            fe = ok and b > 0 and x['qty'] > 0
            x['fe'] = fe
            inv = x['inv'].strip() == '是'
            if fe:
                x['b1'] = [x['amt'], 0, 0, x['amt'] - x['cost']][sy['b1'] - 1]
                x['b2'] = x['amt'] if inv else 0.0
                if inv:
                    pr = self.price_at('dj' if sy['b3'] == 2 else 'cost', int(x['prow']), int(x['du']))
                    x['b3'] = max(0.0, x['amt'] - xround(x['qty'] * pr))
                else:
                    x['b3'] = 0.0
                x['pf'] = 1 if first_bkey[x['bkey']] == i else 0
            else:
                x['b1'] = x['b2'] = x['b3'] = 0.0
                x['pf'] = 0
            x['sbk'] = b * 100 + x['k'] if ok else 0
        # 商业底稿
        self.sd = {}
        for b in range(1, N_SY + 1):
            sy = self.sy[b - 1]
            for k in range(1, NM + 1):
                on = sy['first'] == 1 and k <= max(1, self.lastk)
                rows_ = [x for x in self.xm if x['sbk'] == b * 100 + k] if on else []
                if not on:
                    self.sd[(b, k)] = dict(fee=0.0, factor=0.0, er3=0.0, unal=0.0, mend=eomonth(self.open, k - 1))
                    continue
                if sy['b1'] == 1 or sy['b1'] == 4:
                    b1 = sum(x['b1'] for x in rows_)
                elif sy['b1'] == 2:
                    b1 = sum(x['net'] for x in self.gm if x['ok'] and x['brow'] == b and x['k'] == k)
                else:
                    b1 = sum(z['rcv'] for z in self.zm if z['ok'] and z['obj'].strip().lower() == sy['name'].lower() and z['k'] == k)
                b2 = sum(x['b2'] for x in rows_)
                b3 = sum(x['b3'] for x in rows_)
                npf = sum(x['pf'] for x in rows_)
                ex = sum(x['exp'] for x in rows_)
                f1, f2 = sy['r1'] * b1, sy['r2'] * b2
                bb = max(0.0, b3)
                if sy['t3'] > 0:
                    f3a = min(bb, sy['t3']) * sy['r3a']
                    f3b = max(0.0, bb - sy['t3']) * sy['r3b']
                else:
                    f3a = 0.0 if sy['r3b'] > 0 else bb * sy['r3a']
                    f3b = bb * sy['r3b']
                calc = f1 + f2 + f3a + f3b + ex + sy['paper'] * npf
                er3 = (f3a + f3b) / b3 if b3 > 0 else 0.0
                bills = [f for f in self.fy if f['bk'] == b * 1000 + k]
                bill = sum(f['has'] for f in bills)
                ytot = sum(sum(f['fees'].values()) for f in bills)
                fee = xround(ytot if bill > 0 else calc)
                self.sd[(b, k)] = dict(fee=fee, er3=er3, calc=calc, mend=eomonth(self.open, k - 1))
        for x in self.xm:
            if x['fe']:
                b = int(x['brow'])
                sy = self.sy[b - 1]
                x['feec'] = (sy['r1'] * x['b1'] + sy['r2'] * x['b2'] + self.sd[(b, x['k'])]['er3'] * x['b3'] + x['exp']
                             + sy['paper'] * x['pf'])
            else:
                x['feec'] = 0.0
        for (b, k), d in self.sd.items():
            if 'calc' not in d:
                continue
            xc = sum(x['feec'] for x in self.xm if x['sbk'] == b * 100 + k)
            d['xcalc'] = xc
            d['factor'] = d['fee'] / xc if xc > 0 else 0.0
            d['unal'] = 0.0 if xc > 0 else d['fee']
        for x in self.xm:
            x['fee'] = 0.0 if x['feec'] == 0 else xround(x['feec'] * self.sd[(int(x['brow']), x['k'])]['factor'])
            ok = x['ok'] == 1
            x['ip'] = 1 if (ok and self.plo < x['du'] <= self.phi) else 0
            pw = int(x['prw'])
            x['dkp'] = 0 if not x['ip'] else (self.ry[pw - 1]['dk'] if pw > 0 and self.ry[pw - 1]['dk'] > 0 else N_RY + 1)

    # ------------------------------------------------------------------ 月度底稿
    def monthly(self):
        md = {}
        for k in range(1, NM + 1):
            on = k <= max(1, self.lastk)
            t = lambda typ: sum(x['v'] for x in self.tm if x['ok'] and x['tt'] == TT[typ] and x['k'] == k)
            pl = lambda item: sum(z['plv'] for z in self.zm if z['plk'] == PLI[item] * 100 + k)
            d = {}
            if on:
                d['sales'] = sum(x['amt'] for x in self.xm if x['ok'] and x['k'] == k) - t('客户折让')
                d['rebate'] = pl('营业返利') + t('厂家返利')
                d['oinc'] = pl('其他收入')
                d['mat'] = sum(x['cost'] for x in self.xm if x['ok'] and x['k'] == k)
                d['dist'] = sum(v['fee'] for (b, kk), v in self.sd.items() if kk == k) + t('商业费用调整') + pl('配送成本')
                d['rpt'] = (sum(x['rb'] for x in self.xm if x['ok'] and x['k'] == k) + sum(h['v'] for h in self.hm if h['k'] == k and h['ok'])
                            + pl('返点成本') - t('业务员扣款') + t('业务员补发'))
                for j, n in enumerate(PL_EXP_ITEMS, 1):
                    extra = 0.0
                    if n == '薪酬':
                        extra = sum(w['v'] for w in self.wm if w['ok'] and w['k'] == k)
                    elif n == '坏账损失':
                        extra = t('坏账核销')
                    d[f'e{j}'] = pl(n) + extra
            else:
                for key in ['sales', 'rebate', 'oinc', 'mat', 'dist', 'rpt'] + [f'e{j}' for j in range(1, len(PL_EXP_ITEMS) + 1)]:
                    d[key] = 0.0
            d['inc'] = d['sales'] + d['rebate'] + d['oinc']
            d['cost'] = d['mat'] + d['dist'] + d['rpt']
            d['exp'] = sum(d[f'e{j}'] for j in range(1, len(PL_EXP_ITEMS) + 1))
            d['profit'] = d['inc'] - d['cost'] - d['exp']
            d['gm'] = d['sales'] - d['mat'] - d['dist'] - d['rpt']
            y, m = ymd(eomonth(self.open, k - 1))
            d['y'], d['m'] = y, m
            md[k] = d
        self.md = md

    def pl_view(self):
        """利润分析表: {line key: (C 期初, D 本月, E 本年, [1..12 月 or None])}"""
        out = {}
        for _l, key in [(None, k) for k in ['inc', 'sales', 'rebate', 'oinc', 'cost', 'mat', 'dist', 'rpt', 'exp']
                        + [f'e{j}' for j in range(1, len(PL_EXP_ITEMS) + 1)] + ['profit']]:
            dd = self.md[self.selk][key] if 1 <= self.selk <= NM else 0.0
            ee = sum(v[key] for k, v in self.md.items() if v['y'] == self.y and k <= self.selk)
            months = []
            for m in range(1, 13):
                km = self.y * 12 + m - self.open_mi + 1
                months.append(self.md[km][key] if (1 <= km <= min(NM, max(self.selk, self.lastk))) else None)
            out[key] = (ee - dd, dd, ee, months)
        return out

    # ------------------------------------------------------------------ 资产负债表
    def bs(self):
        X, K = self.bdate, self.bk
        le = lambda d: d <= X
        q = lambda it, cl=None: sum(r['amt'] for r in self.qy if r['it'] == QI[it] and (cl is None or r['cl'] == cl))
        zt = lambda typ: sum(z['v'] for z in self.zm if z['typ'] == CT[typ] and le(z['du']))
        tt = lambda typ: sum(t['v'] for t in self.tm if t['tt'] == TT[typ] and t['ok'] and le(t['du']))
        xs = lambda key, cond=lambda x: True: sum(x[key] for x in self.xm if x['ok'] and le(x['du']) and cond(x))
        T_ = {}
        T_['acc'] = sum(xround(a['open'] + sum(z['v'] for z in self.zm if z['acc'] == i and le(z['du']))
                               - sum(z['v'] for z in self.zm if z['pev'] == i and le(z['du'])))
                        for i, a in enumerate(self.ac, 1) if a['name'] != '')
        T_['kd'] = self.kdpre + xs('arf') - sum(z['kdm'] for z in self.zm if le(z['du']))
        T_['arr'] = xs('ar', lambda x: x['open'] == 1)
        T_['arq'] = q('应收账款', 0)
        T_['stock'] = (sum(self.kd[(p, 1)]['vo'] for p in range(1, N_SP + 1)) + sum(x['snet'] for x in self.gm if 1 <= x['ik'] <= K)
                       - xs('cost', lambda x: x['skm'] > 0) + q('库存商品（无数量）'))
        T_['transit'] = (sum(x['net'] for x in self.gm if le(x['du'])) - sum(x['snet'] for x in self.gm if x['ok'] and x['ik'] <= K)
                         + sum(x['snet'] for x in self.gm if x['pre'] and x['ik'] > K))
        T_['preq'] = q('预付货款', 0)
        T_['depr'] = q('应收保证金') - zt('上游保证金')
        T_['oth'] = q('其他应收') - q('其他应付') - zt('往来款')
        T_['chkar'] = xs('arc') + q('应收账款', 1) - sum(z['rcv'] for z in self.zm if le(z['du'])) - tt('客户折让') - tt('坏账核销')
        T_['chkap'] = (sum(x['apc'] for x in self.gm if le(x['du'])) + xs('apz', lambda x: x['open'] == 0) + q('应付货款', 1)
                       - q('预付货款', 1) + zt('付货款') - tt('厂家返利'))
        T_['z99'] = sum(z['v'] for z in self.zm if z['typ'] == 99 and le(z['du']))
        T_['apr'] = sum(x['net'] for x in self.gm if x['open'] and le(x['du']))
        T_['apz'] = xs('apz', lambda x: x['open'] == 1)
        T_['apq'] = q('应付货款', 0)
        T_['gk'] = q('应付高开返点') + xs('fan') - tt('业务员扣款') + tt('业务员补发') + zt('高开返点')
        T_['fee'] = (q('应付商业费用') + sum(v['fee'] for (b, k), v in self.sd.items() if k <= K) + tt('商业费用调整') + zt('付商业费用'))
        T_['wage'] = q('应付工资') + sum(w['v'] for w in self.wm if w['ok'] and w['k'] <= K) + zt('发工资')
        T_['hb'] = q('应返红包') + sum(h['v'] for h in self.hm if h['ok'] and h['k'] <= K) + zt('付返利红包')
        T_['depp'] = q('应付保证金') + zt('下游保证金')
        T_['loan'] = q('借款') + zt('借款')
        T_['e0'] = (sum(a['open'] for a in self.ac) + sum(self.kd[(p, 1)]['vo'] for p in range(1, N_SP + 1)) + self.kdpre
                    + sum(x['snet'] for x in self.gm if x['pre'])
                    + sum(q(it) for it in ('应收账款', '预付货款', '应收保证金', '其他应收', '库存商品（无数量）'))
                    - sum(q(it) for it in ('应付货款', '应付保证金', '其他应付', '借款', '应付商业费用', '应付高开返点', '应付工资',
                                           '应返红包')))
        T_['pft'] = sum(v['profit'] for k, v in self.md.items() if k <= K)
        T_['eq'] = zt('股东往来')
        T_ = {k: xround(v) for k, v in T_.items()}
        assets = (T_['acc'] + T_['kd'] + T_['arr'] + T_['arq'] + T_['stock'] + T_['transit'] + T_['preq'] + T_['depr']
                  + max(0, T_['oth']) + max(0, T_['chkar']) + max(0, -T_['chkap']) + max(0, -T_['z99']))
        liabs = (T_['apr'] + T_['apz'] + T_['apq'] + T_['gk'] + T_['fee'] + T_['wage'] + T_['hb'] + T_['depp'] + T_['loan']
                 + max(0, -T_['oth']) + max(0, -T_['chkar']) + max(0, T_['chkap']) + max(0, T_['z99']))
        self.bsT = T_
        self.bs_sum = dict(assets=assets, liabs=liabs, net=assets - liabs, check=xround(assets - liabs - (T_['e0'] + T_['pft'] + T_['eq'])))
        # per-entity lists
        self.bs_lists = {}
        accs = []
        for i, a in enumerate(self.ac, 1):
            if a['name'] != '':
                accs.append((a['name'], xround(a['open'] + sum(z['v'] for z in self.zm if z['acc'] == i and le(z['du']))
                                               - sum(z['v'] for z in self.zm if z['pev'] == i and le(z['du'])))))
        self.bs_lists['wa'] = accs
        wb_ = []
        for b, s in enumerate(self.sy, 1):
            name = s['name'] if s['first'] == 1 else ''
            if not name:
                continue
            k_ = nk(name).lower()
            ar = xround(sum(x['ar'] for x in self.xm if x['ok'] and x['open'] and x['brow'] == b and le(x['du'])))
            zf = xround(sum(x['apz'] for x in self.xm if x['ok'] and x['open'] and x['brow'] == b and le(x['du'])))
            fee = xround(sum(r['amt'] for r in self.qy if r['it'] == QI['应付商业费用'] and r['obj'].lower() == k_)
                         + sum(v['fee'] for (bb, kk), v in self.sd.items() if bb == b and kk <= K)
                         + sum(t['v'] for t in self.tm if t['ok'] and t['tt'] == TT['商业费用调整'] and t['nob'].lower() == k_ and le(t['du']))
                         + sum(z['v'] for z in self.zm if z['typ'] == CT['付商业费用'] and z['nob'].lower() == k_ and le(z['du'])))
            wb_.append((name, ar, zf, fee))
        self.bs_lists['wb'] = wb_
        wr = []
        for i, p in enumerate(self.ry, 1):
            name = p['name'] if p['first'] == 1 else ''
            if not name:
                continue
            k_ = nk(name).lower()
            gk = xround(sum(r['amt'] for r in self.qy if r['it'] == QI['应付高开返点'] and r['obj'].lower() == k_)
                        + sum(x['fan'] for x in self.xm if x['ok'] and x['prw'] == i and le(x['du']))
                        - sum(t['v'] for t in self.tm if t['ok'] and t['tt'] == TT['业务员扣款'] and t['nob'].lower() == k_ and le(t['du']))
                        + sum(t['v'] for t in self.tm if t['ok'] and t['tt'] == TT['业务员补发'] and t['nob'].lower() == k_ and le(t['du']))
                        + sum(z['v'] for z in self.zm if z['typ'] == CT['高开返点'] and z['nob'].lower() == k_ and le(z['du'])))
            wr.append((name, gk))
        self.bs_lists['wr'] = wr
        wg = []
        for key, (i, name) in sorted(self.sup.items(), key=lambda kv: kv[1][0]):
            wg.append((name, xround(sum(x['net'] for x in self.gm if x['open'] and x['sid'] == i and le(x['du'])))))
        self.bs_lists['wg'] = wg

    # ------------------------------------------------------------------ the period tables
    def profit_tables(self):
        ip = [x for x in self.xm if x['ip']]
        hip = [h for h in self.hm if h['ok'] and self.plo < h['mend'] <= self.phi]
        tt = lambda typ: sum(t['v'] for t in self.tm if t['ok'] and t['tt'] == TT[typ] and self.plo < t['du'] <= self.phi)
        zip_ = [z for z in self.zm if z['ok'] and self.plo < z['du'] <= self.phi]
        pl = lambda item: sum(z['plv'] for z in zip_ if z['pl'] == PLI[item])
        p_dis = tt('客户折让')
        p_fee_o = (sum(v['fee'] for v in self.sd.values() if self.plo < v['mend'] <= self.phi) - sum(x['fee'] for x in ip)
                   + tt('商业费用调整') + pl('配送成本'))
        p_rb_o = pl('返点成本') - tt('业务员扣款') + tt('业务员补发')
        p_hb = sum(h['v'] for h in hip)

        def table(keyf, hkeyf, names):
            rows_ = {}
            for x in ip:
                k = keyf(x)
                if k <= 0:
                    continue
                d = rows_.setdefault(k, dict(cost=0.0, dj=0.0, amt=0.0, rb=0.0, fee=0.0, hb=0.0, cup=0.0))
                d['cost'] += x['cin']
                d['dj'] += x['djamt']
                d['amt'] += x['amt']
                d['rb'] += x['rb']
                d['fee'] += x['fee']
                d['cup'] += x['cup']
            if hkeyf:
                for h in hip:
                    k = hkeyf(h)
                    if k > 0 and k in names:
                        d = rows_.setdefault(k, dict(cost=0.0, dj=0.0, amt=0.0, rb=0.0, fee=0.0, hb=0.0, cup=0.0))
                        d['hb'] += h['v']
            out = []
            for k, d in rows_.items():
                d = {kk: xround(v) for kk, v in d.items()}
                d['gm'] = d['amt'] - d['cost'] - d['rb'] - d['fee'] - d['hb'] - d['cup']
                act = abs(d['amt']) + abs(d['cost']) + abs(d['rb']) + abs(d['fee']) + abs(d['hb']) + abs(d['cup']) > 0.005
                if act:
                    out.append((k, names.get(k, ''), d))
            return out

        gnames = {g: self.gname[g] for g in self.gname}
        pnames = {i + 1: d['name'] for i, d in enumerate(self.sp) if d['first'] == 1}
        grp = table(lambda x: x['gift'] if x['gift'] > 0 else x['grp'], lambda h: self.sp[h['p'] - 1]['grp'] if h['p'] > 0 else 0, gnames)
        prod = table(lambda x: int(x['prow']), lambda h: h['p'], pnames)
        # customers in order of first appearance in the period
        order = []
        for x in ip:
            if x['ck'] > 0 and x['ck'] not in order:
                order.append(x['ck'])
        cnames = {}
        for ck in order:
            if ck <= N_KH:
                cnames[ck] = self.kh[ck - 1]['name']
            else:
                cnames[ck] = self.cu_names.get(ck - N_KH, '')
        cus = table(lambda x: x['ck'], lambda h: h['ck'], {h['ck']: '' for h in hip if h['ck']} | {ck: cnames[ck] for ck in order})
        cus = [(k, n, d) for k, n, d in cus if k in order]
        pos = {ck: i for i, ck in enumerate(order)}
        sp_of = {}
        for ck in order:
            if ck <= N_KH and self.kh[ck - 1]['sp'] != '':
                sp_of[ck] = self.kh[ck - 1]['sp']
            else:
                sp_of[ck] = next(x['spn'] for x in ip if x['ck'] == ck)

        def ranked(rows_, idx):
            return sorted(rows_, key=lambda t: (-t[2]['gm'], idx(t[0])))
        dnames = {i: p['dept'] for i, p in enumerate(self.ry, 1) if p['dfirst'] == 1}
        dnames[N_RY + 1] = DEPT_NONE
        dept = table(lambda x: x['dkp'], None, dnames)
        self.p_grp = ranked(grp, lambda k: k)
        self.p_prod = ranked(prod, lambda k: k)
        self.p_dept = ranked(dept, lambda k: k)
        self.p_cus = ranked(cus, lambda k: pos[k])
        self.cus_sp = sp_of
        hb_grp = sum(d['hb'] for _k, _n, d in grp)
        hb_prod = sum(d['hb'] for _k, _n, d in prod)
        hb_cus = sum(d['hb'] for _k, _n, d in cus)
        self.p_other = {'grp': dict(amt=-p_dis, fee=p_fee_o, rb=p_rb_o, hb=p_hb - hb_grp),
                        'prod': dict(amt=-p_dis, fee=p_fee_o, rb=p_rb_o, hb=p_hb - hb_prod),
                        'cus': dict(amt=-p_dis, fee=p_fee_o, rb=p_rb_o, hb=p_hb - hb_cus),
                        'dept': dict(amt=-p_dis, fee=p_fee_o, rb=p_rb_o, hb=p_hb)}
        if self.per == 3:
            self.p_md = None
        else:
            lo = self.selk if self.per == 1 else max(1, self.ystart_k)
            self.p_md = sum(v['gm'] for k, v in self.md.items() if lo <= k <= self.selk)
        # 业务员高开
        yw = []
        for i, p in enumerate(self.ry, 1):
            if not (p['first'] == 1 and p['rt'] == 1):
                continue
            rs = [x for x in ip if x['prw'] == i]
            d = dict(amt=xround(sum(x['amt'] for x in rs)), dj=xround(sum(x['djamt'] for x in rs)))
            for k in ('gk', 'p35', 'p165', 'exs', 'fan'):
                d[k] = xround(sum(x[k] for x in rs)) if p['fa'] == 1 else 0.0
            act = abs(d['amt']) + abs(d['dj']) + abs(d['fan']) > 0.005
            if act:
                yw.append((p['name'], p['fa'], d))
        self.yw = yw

    def year_tables(self, year):
        """应收汇总, 应付汇总 ①②, 客户销售, 供应商进货 of a year (sorted by 合计, high to low)"""
        Y = year if year else self.y
        y1 = (Y - 2000) * 12 + 1
        # 应收: customers with open rows (order of first appearance among open rows), then 期初 open AR rows
        order = []
        for x in self.xm:
            if x['open'] and x['ck'] > 0 and x['ck'] not in order:
                order.append(x['ck'])
        rows_ = []
        for i, ck in enumerate(order):
            name = self.kh[ck - 1]['name'] if ck <= N_KH else self.cu_names.get(ck - N_KH, '')
            if ck <= N_KH and self.kh[ck - 1]['sp'] != '':
                spn = self.kh[ck - 1]['sp']
            else:
                spn = next(x['spn'] for x in self.xm if x['open'] and x['ck'] == ck)
            pre = xround(sum(x['ar'] for x in self.xm if x['open'] and x['ck'] == ck and x['yi'] < y1))
            ms = [xround(sum(x['ar'] for x in self.xm if x['open'] and x['ck'] == ck and x['yi'] == y1 + m)) for m in range(12)]
            rows_.append((i + 1, name, spn, pre, ms))
        for j, r in enumerate(self.qy):
            if r['it'] == QI['应收账款'] and r['cl'] == 0:
                rows_.append((LY_ + j + 1, r['obj'] + '（期初）', '', xround(r['amt']), [0.0] * 12))
        self.ys = _rank(rows_)
        # 应付 ①
        rows_ = []
        for key, (i, name) in self.sup.items():
            pre = xround(sum(x['net'] for x in self.gm if x['open'] and x['sid'] == i and x['yi'] < y1))
            ms = [xround(sum(x['net'] for x in self.gm if x['open'] and x['sid'] == i and x['yi'] == y1 + m)) for m in range(12)]
            rows_.append((i, name, '', pre, ms))
        for j, r in enumerate(self.qy):
            if r['it'] == QI['应付货款'] and r['cl'] == 0:
                rows_.append((N_SUP_ + j + 1, r['obj'] + '（期初）', '', xround(r['amt']), [0.0] * 12))
        self.yf = _rank(rows_)
        rows_ = []
        for b, s in enumerate(self.sy, 1):
            if s['first'] != 1:
                continue
            pre = xround(sum(x['apz'] for x in self.xm if x['open'] and x['bt'] == 2 and x['brow'] == b and x['yi'] < y1))
            ms = [xround(sum(x['apz'] for x in self.xm if x['open'] and x['bt'] == 2 and x['brow'] == b and x['yi'] == y1 + m))
                  for m in range(12)]
            rows_.append((b, s['name'], '', pre, ms))
        self.yz = _rank(rows_)
        # 客户销售
        order = []
        for x in self.xm:
            if x['ok'] and x['ck'] > 0 and x['ck'] not in order:
                order.append(x['ck'])
        rows_ = []
        for i, ck in enumerate(order):
            name = self.kh[ck - 1]['name'] if ck <= N_KH else self.cu_names.get(ck - N_KH, '')
            if ck <= N_KH and self.kh[ck - 1]['sp'] != '':
                spn = self.kh[ck - 1]['sp']
            else:
                spn = next(x['spn'] for x in self.xm if x['ok'] and x['ck'] == ck)
            ms = [xround(sum(x['amt'] for x in self.xm if x['ok'] and x['ck'] == ck and x['yi'] == y1 + m)) for m in range(12)]
            rows_.append((i + 1, name, spn, 0.0, ms))
        self.ks = _rank(rows_, pre=False)
        self.ks_total = xround(sum(x['amt'] for x in self.xm if x['ok'] and y1 <= x['yi'] < y1 + 12))
        rows_ = []
        for key, (i, name) in self.sup.items():
            ms = [xround(sum(x['net'] for x in self.gm if x['ok'] and x['sid'] == i and x['yi'] == y1 + m)) for m in range(12)]
            rows_.append((i, name, '', 0.0, ms))
        self.gs = _rank(rows_, pre=False)
        self.gs_total = xround(sum(x['net'] for x in self.gm if x['ok'] and y1 <= x['yi'] < y1 + 12))

    # ------------------------------------------------------------------ problem codes (数据检查, 首页)
    def codes(self):
        sts = ('已付清', '部分清', '未付清', '')
        jsn = [j['name'].lower() for j in self.js]
        for x in self.xm:
            ap = x['ok'] == 1 and x['rt'] == 1 and x['fa'] == 1 and x['insc'] == 1
            if x['has'] == 0:
                pc = 0
            elif x['du'] == 0:
                pc = 1
            elif x['du'] < self.open:
                pc = 2
            elif x['prow'] <= 0:
                pc = 3
            elif x['brow'] <= 0:
                pc = 4
            elif trim(x['cus']) == '':
                pc = 6
            elif x['eok'] == 0:
                pc = 5
            elif x['ok'] == 0:
                pc = 7
            elif x['krow'] == 0:
                pc = 101
            elif trim(x['sp']) != '' and x['prw'] == 0:
                pc = 102
            elif x['rt'] == 1 and x['djamt'] == 0 and x['amt'] != 0:
                pc = 103
            elif ap and trim(x['inv']) == '':
                pc = 104
            elif trim(x['settle']) != '' and trim(x['settle']).lower() not in jsn:
                pc = 105
            elif trim(x['st']) not in sts:
                pc = 106
            else:
                pc = 0
            x['pc'] = pc
        for x in self.gm:
            if x['has'] == 0:
                pc = 0
            elif x['du'] == 0:
                pc = 1
            elif x['du'] < self.open:
                pc = 2
            elif trim(x['sup']) == '':
                pc = 6
            elif x['eok'] == 0:
                pc = 5
            elif x['prow'] <= 0:
                pc = 3
            elif x['brow'] <= 0:
                pc = 4
            elif x['ok'] == 0:
                pc = 7
            elif x['idu'] == 0:
                pc = 101
            elif trim(x['st']) not in sts:
                pc = 102
            else:
                pc = 0
            x['pc'] = pc
        for x in self.zm:
            if x['has'] == 0:
                pc = 0
            elif x['du'] == 0:
                pc = 1
            elif x['du'] < self.open:
                pc = 2
            elif x['acc'] <= 0:
                pc = 3
            elif x['eok'] == 0:
                pc = 4
            elif x['ok'] == 0:
                pc = 7
            elif x['cat'] == 0:
                pc = 101
            elif x['cat'] < 0:
                pc = 102
            elif x['ct'] == 0:
                pc = 103
            elif x['ct'] == CT['内部转账'] and x['pe'] == 0:
                pc = 104
            else:
                pc = 0
            x['pc'] = pc
        for x in self.tm:
            if x['has'] == 0:
                pc = 0
            elif x['du'] == 0:
                pc = 1
            elif x['du'] < self.open:
                pc = 2
            elif x['tt'] == 0:
                pc = 3
            elif x['ok'] == 0:
                pc = 7
            else:
                pc = 0
            x['pc'] = pc

    # ------------------------------------------------------------------ 资产负债表 lines (both sides, as the sheet lists them)
    def zk_lines(self):
        T_ = self.bsT
        L = self.bs_lists

        def one(label, v, e='', pos=None):
            val = {None: v, 'pos': max(0.0, v), 'neg': max(0.0, -v)}[pos]
            return dict(label=label, items=[('', val, e)] if abs(val) > 0.005 else [])

        def lst(label, rows_, rest=None, rest_label=''):
            items = [(n, a, '') for n, a in rows_]
            if rest is not None and abs(rest) > 0.005:
                items.append((rest_label, rest, ''))
            return dict(label=label, items=items)
        flag = lambda rows_: [(n, a) for n, a in rows_ if abs(a) > 0.005]
        wb = L['wb']
        e_chk = '见下面货款核对'
        e_99 = '资金录入没选收支类别、类别不对的钱'
        assets = [lst('货币资金（账户余额）', [(n, a) for n, a in L['wa']]),
                  one('快递代收还没转回', T_['kd'], '京东等快递代收、已结清的货款，还没转回账户的'),
                  lst('应收账款（没付清的销售）', flag([(n, ar) for n, ar, zf, fee in wb]), T_['arq'], '期初（没核销的）'),
                  one('库存商品', T_['stock'], '每月一次加权平均进价'), one('在途（发货了还没入库）', T_['transit']),
                  one('预付货款（期初，没核销的）', T_['preq']), one('应收保证金', T_['depr']),
                  one('其他应收（往来款）', T_['oth'], pos='pos'), one('已核销还没收到钱的货款（待查）', T_['chkar'], e_chk, 'pos'),
                  one('付了钱还没核销的货款（待查）', T_['chkap'], e_chk, 'neg'),
                  one('资金录入没分类的支出（待查）', T_['z99'], e_99, 'neg')]
        sum_wr = sum(a for _n, a in L['wr'])
        sum_fee = sum(fee for _n, ar, zf, fee in wb)
        liabs = [lst('应付货款（采购，没付清的）', flag(L['wg'])), lst('应付货款（厂家直发，没付清的）', flag([(n, zf) for n, ar, zf, fee in wb])),
                 one('应付货款（期初，没核销的）', T_['apq']),
                 lst('应付高开返点（业务员）', flag(L['wr']), T_['gk'] - sum_wr, '（没填对象的发放、事业部等）'),
                 lst('应付商业费用', flag([(n, fee) for n, ar, zf, fee in wb]), T_['fee'] - sum_fee, '（没填对象的付款）'),
                 one('应付工资', T_['wage']), one('应返红包', T_['hb']), one('应付保证金', T_['depp']), one('借款', T_['loan']),
                 one('其他应付（往来款）', T_['oth'], pos='neg'), one('收了钱还没核销的货款（待查）', T_['chkar'], e_chk, 'neg'),
                 one('已核销还没付钱的货款（待查）', T_['chkap'], e_chk, 'pos'), one('资金录入没分类的收入（待查）', T_['z99'], e_99, 'pos')]

        def side(secs, cat, nmax):
            lines = []
            for s in secs:
                for j, (c, d, e) in enumerate(s['items']):
                    lines.append((cat if not lines else '', s['label'] if j == 0 else '', c, d, e))
            total = xround(sum(d for _a, _b, _c, d, _e in lines[:nmax]))
            if len(lines) > nmax:
                more = f'（还有{len(lines) - nmax + 1}项没列出来，合计照算）'
                total = xround(sum(d for _a, _b, _c, d, _e in lines[:nmax - 1]))
                lines = lines[:nmax - 1] + [('', more, '', '', '')]
            return lines, total
        from report89a import L_ZK
        self.zk_a, self.zk_ta = side(assets, '资金', L_ZK)
        self.zk_l, self.zk_tl = side(liabs, '负债', L_ZK)

    def run(self):
        self.settings()
        self.lists()
        self.mirrors()
        self.dates()
        self.sales_rows()
        self.monthly()
        self.bs()
        self.zk_lines()
        self.profit_tables()
        self.year_tables(self.view.get('year'))
        self.codes()
        return self


LY_ = 1200 if not SMALL else 60
N_SUP_ = 300 if not SMALL else 30


def _rank(rows_, pre=True):
    """rows (i, name, sp, pre, months) with a total ≠ 0, by total high to low (ties: i)"""
    out = []
    for i, name, spn, p, ms in rows_:
        tot = (p if pre else 0.0) + sum(ms)
        if abs(xround(tot)) > 0.005:
            out.append((i, name, spn, p, ms, xround(tot)))
    return sorted(out, key=lambda t: (-t[5], t[0]))
