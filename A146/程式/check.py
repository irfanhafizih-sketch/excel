"""独立的记账模型：从 demo.make() 的纯资料（不看表格公式）一笔一笔记借贷、查进价、分共用费用，跟报表本每个数字比。"""
import calendar, collections as Co, datetime as dt, re
from lay import *


def r2(x, n=2):
    x = float(f'{x:.15g}'); s = -1 if x < 0 else 1; k = 10 ** n; y = float(f'{abs(x) * k:.15g}'); return s * int(y + .5) / k


N = lambda v: v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0
YM = lambda d: d.year * 100 + d.month
KMC = dict(KM)
eom = lambda y, m: dt.date(y, m, calendar.monthrange(y, m)[1])
LATE = dt.date(2050, 12, 31)
star = lambda x: x.replace('*', '×').replace('?', '？').replace('~', '～')
trim = lambda x: re.sub(r' +', ' ', str(x)).strip(' ') if x is not None else ''
T_ = lambda v: '' if v is None else f'{v:g}' if isinstance(v, float) else str(v)
plate = lambda x: trim(x).replace('.', '').replace('·', '').replace(' ', '').upper()


def money(v):
    """导出文件里的金额：数字，或 ¥1,254.50、1,999.00元 这种文字"""
    if isinstance(v, str):
        t = re.sub(r'[¥,元\s]', '', v)
        try:
            return float(t)
        except ValueError:
            return 0
    return N(v)


def when(v):
    """认得出来的日期；认不出来＝None"""
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if v is None or v == '':
        return None
    s = str(v)
    if isinstance(v, (int, float)) and 20200101 <= v <= 20991231:
        s = f'{int(v) // 10000}-{int(v) // 100 % 100}-{int(v) % 100}'
    elif isinstance(v, (int, float)):
        return None if v < 36526 else dt.date(1899, 12, 30) + dt.timedelta(int(v))
    s = trim(s.replace('年', '-').replace('月', '-').replace('日', ' ').replace('/', '-').replace('.', '-').replace('--', '-')); m = re.match(r'(\d{4})-(\d{1,2})-(\d{1,2})(?!\d)', s) or re.match(r'(\d{4})(\d\d)(\d\d)$', s)
    try:
        return dt.date(*map(int, m.groups())) if m else None
    except ValueError:
        return None


class Model:
    def __init__(s, d):
        s.d, s.start = d, d['启用']; s.co = [x[0] for x in d['公司']]; s.own = [x[:4] for x in d['公司'][:NC]]; s.hang = s.co.index(d['挂家']); s.rate = d['估率']
        s.acc = [a[1] for a in d['账户']]; s.acco = [s.co.index(a[0]) for a in d['账户']]; s.accp = [{'银行': CASH, '现金': XJ}.get(a[2], QT) for a in d['账户']]; s.units = [x[0] for x in d['单位']]; s.kind = {x[0]: x[1] for x in d['单位']}; s.staff = {x['员工']: x for x in d['员工']}
        s.J = []; s.IC = []; s.AP = Co.defaultdict(list); s.AR_ = Co.defaultdict(list); s.lost = Co.defaultdict(list); s.cash = Co.defaultdict(list); s.JV = []; s.share = []
        s.opening(); s.repair(); s.match(); s.buying(); s.costs(); s.money(); s.wages(); s.assets(); s.journal(); s.pricing(); s.months()

    ok = lambda s, x: isinstance(x, dt.date) and s.start <= x <= LATE
    comp = lambda s, x: s.co.index(x) if x in s.co else None

    def unit(s, nm):
        """名称一样的；没有就看有没有登记过的关键字（好几个都像，认最后一个）"""
        if nm in s.units:
            return nm
        hit = [u for u, _, k in s.d['单位'] if k and k in nm]; return hit[-1] if hit else None

    def post(s, day, src, *legs):
        """legs：(公司, 科目, '借'|'贷', 金额)。一笔里两家各自不平的差，就是两家往来"""
        legs = [x for x in legs if x[3]]; by = Co.Counter()
        for c, k, e, a in legs:
            s.J.append((day, c, k, a if e == '借' else -a, src)); s.JV.append((day, c, k, e, a, src)); by[c] += a if e == '借' else -a
        two = {c: r2(v) for c, v in by.items() if abs(v) > .001}
        if two:
            assert set(two) == {0, 1} and abs(two[0] + two[1]) < .006, (day, src, legs, two)
            s.peer_(day, src, 0, -two[0], legs)

    def peer_(s, day, src, c, v, legs=()):
        """第 c 家的两家往来增加 v（正＝另一家欠它），另一家反过来。收钱的在贷、付钱的在借"""
        for k, a in ((c, v), (1 - c, -v)):
            s.J.append((day, k, IC, a, src)); s.JV.append((day, k, IC, '借' if a > 0 else '贷', abs(a), src))

    def side(s, k, co, u, day, amt, f):
        """往来：amt 正＝欠多了；f 0＝业务增加、1＝收付款"""
        (s.AP if k == AP else s.AR_)[co, u].append((day, amt, f)) if u in s.units else s.lost[co, 2 if k == AP else 1].append((day, amt, f))

    def opening(s):
        d = s.d; O = lambda c, k, v: v and s.J.append((None, c, k, v, '期'))
        for c, p, a in zip(s.acco, s.accp, d['账户']):
            O(c, p, N(a[3]))
        sg = {'其他应收款': (OR_, 1), '存货（配件）': (STK, 1), '短期借款': (SB, -1), '应付职工薪酬': (WG, -1), '应交税费': (TX, -1), '其他应付款': (OP_, -1), '长期借款': (LB_, -1), '实收资本': (CAP_, -1)}
        for k, vs in d['科目期初'].items():
            [O(c, sg[k][0], sg[k][1] * v) for c, v in enumerate(vs)]
        for c, w, z, v in d['往来期初']:
            k = AR if z == '应收' else AP; O(c, k, v if k == AR else -v); s.side(k, c, w, None, v, 0)
        O(0, IC, N(d.get('互欠'))); O(1, IC, -N(d.get('互欠')))

    def table(s, sh, n, heads, ok):
        """贴进来的表：认表头，换表头就换栏位。给出 (第几行, 这一行, 表头那行, 第几个表头, 取值)"""
        col = top = None; no = 0
        for i, x in enumerate(s.d['表'][sh]):
            cells = [x.get(f'p{j}') for j in range(1, n + 1)]
            if not any(v is not None for v in x.values()):
                continue
            new = {k: next(cells.index(a) for a in names if a in cells) for k, names in heads.items() if any(a in cells for a in names)}
            if sh == CG and '名' not in new and '商' in new and new['商'] + 1 < n and cells[new['商'] + 1] is None:
                new['名'] = new['商'] + 1                                    # 配件名那栏没写表头的：供应商右边那一栏
            if list(heads)[0] in new and ok(new):
                col, top, no = new, x, no + 1; continue
            if col:
                yield i, x, top, no, (lambda k, col=col, cells=cells: cells[col[k]] if k in col else None), (lambda k, col=col: k in col), cells

    def repair(s):
        """维修单"""
        s.W = []; seen = set(); pay = [(s.comp(a), b, c) for a, b, c in s.d['结算']]; walk = next((u for u, k in s.kind.items() if k == '散户'), None)
        for i, x, top, _, get, has, cells in s.table(WX, N_WP, dict(zip(HW, WK)), lambda c: {'营', '工', '配'} & set(c)):
            t = lambda k: trim(T_(get(k))); co = s.comp(top.get('公司')) if top.get('公司') else next((j for j, o in enumerate(s.own) if o[1] and o[1] == t('店')), None); co = None if co == 2 else co; no = t('号')
            day = when(get('结') if t('结') else get('完') if t('完') else get('开')); bad = not no or any(isinstance(v, str) and v[:2] in ('合计', '总计', '小计') for v in cells) or any(w in t('态') for w in ('未', '待', '作废', '取消', '删除', '维修中', '施工中', '进行中'))
            if bad:
                continue
            dup = no.upper() in seen; seen.add(no.upper())
            if dup or co is None or not s.ok(day):
                continue
            g0, p0, b0, off = (money(get(k)) for k in ('工', '配', '营', '优')); tot = r2((b0 if abs(g0 + p0 - off - b0) < .005 else b0 - off) if b0 else g0 + p0 - off); part = r2(max(0, tot) if tot < p0 else p0); hang = '挂' in t('法')
            nm = star(t('挂') or t('主')); u = (s.unit(nm) if nm else None) or (None if hang else walk); acc = None if hang else next((c for a, b, c in reversed(pay) if a == co and b and b in t('法')), None); acc = acc if acc in s.acc else None
            got = 0 if acc is None else min(money(get('收')), tot) if has('收') and T_(get('收')) else tot; men = [w for w in re.split(r'[,，/| ；;、]+', x.get('师傅') or t('人')) if w]
            z = dict(i=i, day=day, co=co, no=no, cp=plate(T_(get('车'))), u=u, kh=u or nm, g=r2(tot - part), p=part, je=tot, acc=acc, ss=r2(got), gs=r2(tot - got), men=men, rn=r2(tot - part) / len(men) if men else 0, hand=x.get('手成'), sys=money(get('本')) if has('本') and T_(get('本')) else None, tx=T_(get('明'))[:N_TX * TXL]); s.W.append(z)
            legs = [(co, 31, '贷', z['g']), (co, 32, '贷', z['p']), (co, AR, '借', z['gs'])]
            if acc:
                a = s.acc.index(acc); legs.append((s.acco[a], s.accp[a], '借', z['ss'])); z['ss'] and s.cash[acc].append((day, z['ss'], '修', z))
            s.post(day, '修', *legs); z['gs'] and s.side(AR, co, u, day, z['gs'], 0)

    def match(s):
        """配件对照"""
        s.DZ = []
        for i, x in enumerate(s.d['表'][DZ]):
            hs = star(trim(x.get('进名'))); kd = KIND.index(x['类']) + 1 if x.get('类') in KIND else 1; me = next((j for j, z in enumerate(s.DZ) if z['hs'] == hs), i) if hs else i; s.DZ.append(dict(mm=star(trim(x.get('单名'))), hs=hs, lx=kd, gp=me, hh=x['换'] if N(x.get('换')) > 0 else 1, cj=N(x.get('参价'))))

    def buying(s):
        """采购明细"""
        s.B = []; s.P = []; old = Co.Counter(); now = Co.Counter(); blk = None; day0 = sup0 = None; many = 0; rows = []
        for r in s.table(CG, N_CP, dict(zip(HC, CK_)), lambda c: ('额' in c or {'数', '价'} <= set(c)) and {'名', '商'} & set(c)):
            rows.append(r); many = max(many, r[3])
        for i, x, top, no, get, has, cells in rows:
            t = lambda k: trim(T_(get(k)))
            if no != blk:
                old += now; now = Co.Counter(); blk, day0, sup0 = no, None, None
            day0 = get('日') if t('日') else day0; sup0 = star(t('商')) if t('商') else sup0; nm = star(t('名')); hc = s.comp(top.get('公司')); day = when(day0)
            if not nm or hc is None:
                continue
            co = s.comp(x['归']) if x.get('归') else hc; a = s.acc.index(top['账户']) if top.get('账户') in s.acc else None; zc = s.acco[a] if a is not None else s.hang if hc == 2 else hc; hit = [(-len(z['hs']), j) for j, z in enumerate(s.DZ) if z['hs'] and z['hs'] in nm]; k = s.DZ[min(hit)[1]] if hit else None
            lx = (KIND.index(x['类']) + 1 if x['类'] in KIND else 1) if x.get('类') else k['lx'] if k else 1; q = money(get('数')); v = r2(money(get('额')) if t('额') else q * money(get('价'))); key = (hc, day, (sup0 or '')[:40], nm[:80].upper(), q, v); now[key] += 1; dup = many > 1 and now[key] <= old[key]
            u = s.unit(sup0) if sup0 else None; z = dict(i=i, day=day, co=co, zc=zc, acc=top['账户'] if a is not None else None, u=u, sh=sup0 or '', nm=nm, q=q, je=v, lx=lx, gp=k['gp'] if k and lx == 1 else None, dj=v / q if q > 0 else 0, gc=plate(T_(x.get('用车'))), od=None)
            z['good'] = co is not None and lx != 6 and not dup and s.ok(day); z['look'] = lx == 1 and q > 0 and v > 0 and day is not None; s.B.append(z)
        ids = {}
        for z in s.B:
            if z['look']:
                z['id'] = ('对', z['gp']) if z['gp'] is not None else ('名', ids.setdefault(z['nm'].upper(), z['nm'].upper()))
                s.P.append(z)
        s.named = {}
        for z in s.P:
            s.named.setdefault(z['nm'].upper(), z['id'])
        car = Co.defaultdict(list)
        for w in s.W:
            w['cp'] and car[w['cp']].append(w)
        num = {w['no'].upper(): w for w in s.W}
        for z in s.B:
            if not z['good']:
                continue
            if z['gc']:
                L = sorted(car.get(z['gc'], []), key=lambda w: (w['day'], w['i'])); z['od'] = num.get(z['gc']) or next((w for w in L if w['day'] >= z['day']), L[-1] if L else None)
            code = KCODE[z['lx'] - 1]; co, zc, v, day = z['co'], z['zc'], z['je'], z['day']; pay = (zc, s.accp[s.acc.index(z['acc'])], '贷', v) if z['acc'] else (zc, AP, '贷', v)
            if z['acc']:
                s.cash[z['acc']].append((day, -v, '采', z))
            else:
                s.side(AP, zc, z['u'], day, v, 0)
            if co == 2:
                s.common(day, '采', C_PJ if z['lx'] == 1 else code, v, pay)
            else:
                s.post(day, '采', (co, code, '借', v), pay)

    def common(s, day, src, code, v, *pay):
        """共用的：付钱（或欠钱）的那家先记两家往来，月底再分。v＝成本增加（收入是负数）"""
        s.share.append((day, code, v)); s.J += [(day, c, k, a if e == '借' else -a, src) for c, k, e, a in pay if a]; s.JV += [(day, c, k, e, a, src) for c, k, e, a in pay if a]; by = Co.Counter()
        for c, k, e, a in pay:
            by[c] += a if e == '贷' else -a
        s.pool = getattr(s, 'pool', []); s.pool += [(day, c, a) for c, a in by.items() if a]
        for c, a in by.items():
            if a:
                s.J.append((day, c, IC, a, src)); s.JV.append((day, c, IC, '借' if (src != '资' or a > 0) else '贷', a if (src != '资' or a > 0) else -a, src))

    def costs(s):
        cat = {c[0]: KMC[c[2]] for c in CATS}; s.E = []
        for i, x in enumerate(s.d['表'][FY]):
            co = s.comp(x.get('公司')); day = x.get('日期')
            if co is None or not s.ok(day) or x.get('账户') and x['账户'] not in s.acc:
                continue
            g = cat.get(x.get('类别'), 0); g = 37 if g < 34 or g in (42, 43, XFER) else g; v = r2(N(x.get('金额'))); acc = x.get('账户'); u = x.get('单位') if x.get('单位') in s.units else None; zc = s.acco[s.acc.index(acc)] if acc else s.hang if co == 2 else co; z = dict(i=i, day=day, co=co, zc=zc, g=g, je=v, acc=acc, u=u, cat=x.get('类别') if x.get('类别') in cat else None, zy=x.get('摘要') or ''); s.E.append(z); pay = (zc, s.accp[s.acc.index(acc)] if acc else AP, '贷', v)
            s.cash[acc].append((day, -v, '费', z)) if acc else s.side(AP, zc, u, day, v, 0)
            s.common(day, '费', g, v, pay) if co == 2 else s.post(day, '费', (co, g, '借', v), pay)

    def money(s):
        cat = {c[0]: (SXS.index(c[1]), KMC[c[2]]) for c in CATS}; s.M = []
        for i, x in enumerate(s.d['表'][ZJ]):
            a, day = x.get('账户'), x.get('日期')
            if a not in s.acc or not s.ok(day):
                continue
            za = s.acc.index(a); zc = s.acco[za]; sx, k = cat.get(x.get('类别'), (None, 0)); v = r2(N(x.get('收入')) - N(x.get('支出'))); u = x.get('单位') if x.get('单位') in s.units else None; co = s.comp(x['归属']) if x.get('归属') else zc; o = x.get('对方') if k == XFER and x.get('对方') in s.acc else None
            if co is None:
                continue
            co = s.hang if co == 2 and (k < 33 or k == XFER) else co; c2 = s.acco[s.acc.index(o)] if o else co; code = s.accp[s.acc.index(o)] if o else OP_ if k in (0, XFER) else k; z = dict(i=i, day=day, a=a, zc=zc, co=co, c2=c2, k=k, code=code, sx=sx, cat=x.get('类别') if x.get('类别') in cat else None, v=v, u=u, dw=x.get('单位') or '', o=o, sr=N(x.get('收入')), zo=N(x.get('支出')), zy=x.get('摘要') or ''); s.M.append(z)
            s.cash[a].append((day, v, '资', z)); o and s.cash[o].append((day, -v, '转', z)); up, dn = ('借', '贷') if v > 0 else ('贷', '借'); w = abs(v)
            if c2 == 2:
                s.common(day, '资', code, -v, (zc, s.accp[za], up, w))
            else:
                s.post(day, '资', (zc, s.accp[za], up, w), (c2, code, dn, w))
            k in (AP, AR) and s.side(k, co, u, day, v if k == AP else -v, 1)

    def wages(s):
        s.G = []
        for i, x in enumerate(s.d['表'][GZ]):
            w = s.staff.get(x.get('姓名')); ym = N(x.get('月份'))
            if not w or not (202001 <= ym <= 209912 and 1 <= ym % 100 <= 12) or eom(ym // 100, ym % 100) < s.start:
                continue
            co = s.co.index(w['员公司']); end = eom(ym // 100, ym % 100); base = r2(N(w['底薪']) * (1 if x.get('出勤') is None else x['出勤'] / s.d['满勤'])); yj = r2(sum(z['rn'] for z in s.W if YM(z['day']) == ym and w['员工'] in z['men'])); tc = r2(yj * N(w['提率'])); yf = r2(base + tc + N(x.get('补贴')) - N(x.get('扣款')))
            gs = x['个社'] if x.get('个社') is not None else N(w['员个社']); qs = x['公社'] if x.get('公社') is not None else N(w['员公社']); ge = N(x.get('个税')); zc = s.hang if co == 2 else co; z = dict(i=i, ym=ym, day=end, co=co, zc=zc, w=w['员工'], 底=base, 业=yj, 提=tc, 补=N(x.get('补贴')), 扣=N(x.get('扣款')), 应=yf, 个=gs, 税=ge, 实=r2(yf - gs - ge), 公=qs, 总=r2(yf + qs), code=YT[w['员用途']]); s.G.append(z)
            pay = [(zc, WG, '贷', r2(z['总'] - ge)), (zc, TX, '贷', ge)]; s.common(end, '薪', z['code'], z['总'], *pay) if co == 2 else s.post(end, '薪', (co, z['code'], '借', z['总']), *pay)

    def assets(s):
        s.A = []; stop = dt.date(2032, 12, 31)
        for i, x in enumerate(s.d['表'][GD]):
            co, day, bp, zp = s.co.index(x['公司']), x['日期'], x['原值'], x.get('处置'); code = ASSET[x['类别']]; ut = YT[x['用途']] if x.get('用途') in YT_GD else 40; old = day < s.start; y0 = N(x.get('已提')) if old else 0; ms = N(x.get('月数')); m = r2(bp * (1 - N(x.get('残值'))) / ms) if ms > 0 else 0; lim = max(y0, r2(bp * (1 - N(x.get('残值'))))); u = x.get('供应商') if x.get('供应商') in s.units else None
            if old:
                s.J += [(None, co, code, bp if code == FA else bp - y0, '期')] + ([(None, co, AD, -y0, '期')] if code == FA else [])
            else:
                s.post(day, '固', (co, code, '借', bp), (co, AP, '贷', bp)); s.side(AP, co, u, day, bp, 0)
            done, mon = y0, {}; k = max(s.start.year * 12 + s.start.month - 1, day.year * 12 + day.month)          # 下个月开始提；启用前买的，启用那个月就提
            while m and k <= stop.year * 12 + 11 and (zp is None or k <= zp.year * 12 + zp.month - 1):
                a = min(m, r2(lim - done))
                if a <= 0:
                    break
                mon[(k // 12) * 100 + k % 12 + 1] = a; done = r2(done + a); k += 1
            for ym, a in mon.items():
                e = eom(ym // 100, ym % 100); s.J += [(e, co, ut, a, '固'), (e, co, AD if code == FA else LT, -a, '固')]; s.JV += [(e, co, ut, '借', a, '固'), (e, co, AD if code == FA else LT, '贷', a, '固')]
            if zp:
                left = r2(bp - done); L = [(44, '借', left), (code, '贷', bp if code == FA else left)] + ([(AD, '借', done)] if code == FA else []); s.J += [(zp, co, k_, a if e == '借' else -a, '固') for k_, e, a in L]; s.JV += [(zp, co, k_, e, a, '固') for k_, e, a in L]
            s.A.append(dict(i=i, old=old, u=u, co=co, mc=x['名称'], code=code, day=day, bp=bp, y0=y0, mon=mon, zp=zp, ut=ut))

    def journal(s):
        s.F = []
        for i, x in enumerate(s.d['表'][FL]):
            co = s.comp(x.get('公司')); a, b = KMC.get(x.get('借方')), KMC.get(x.get('贷方')); m = r2(N(x.get('金额'))); day = x.get('日期'); u = x.get('单位') if x.get('单位') in s.units else None
            if co is None or not a or not b or XFER in (a, b) or not s.ok(day):
                continue
            s.J += [(day, co, a, m, '分'), (day, co, b, -m, '分')]; s.JV += [(day, co, a, '借', m, '分'), (day, co, b, '贷', m, '分')]; s.F.append(dict(day=day, co=co, a=a, b=b, m=m, u=u, zy=x.get('摘要') or '', i=i))
            for k, v, f in ((a, m, 0), (b, -m, 1)):
                k == AR and s.side(AR, co, u, day, v, f)
            for k, v, f in ((b, m, 0), (a, -m, 1)):
                k == AP and s.side(AP, co, u, day, v, f)

    def pricing(s):
        """维修单每样配件的进价、每张单的成本"""
        by = Co.defaultdict(list); s.L = []
        for z in s.P:
            by[z['id']].append(z)
        for L in by.values():
            L.sort(key=lambda z: (z['day'], z['i']))
        for w in s.W:
            w['parts'] = []
            for seg in re.split('；', w['tx']):
                seg = seg.replace('\r', '').replace('\n', '').replace('_x000D_', '')
                if '数量' not in seg:
                    continue
                nm = star(trim(re.split('OE码|数量', seg)[0])); q = re.search(r'数量[:：]?\s*([\d.]+)', seg); v = re.search(r'折后金额[:：]?\s*([\d.,]+)\s*元', seg) or re.search(r'售价[:：]?\s*([\d.,]+)\s*元', seg); q, v = float(q[1]) if q else 0, float(v[1].replace(',', '')) if v else 0
                d = next((z for z in s.DZ if z['mm'] == nm), None) if nm else None; L = by.get(('对', d['gp']) if d and d['hs'] else s.named.get(nm.upper()), []) if nm else []
                if d and d['lx'] != 1:
                    r = dict(fs=4, uj=0, cb=0, pr=None)
                else:
                    was = [z for z in L if z['day'] <= w['day']]; pr = was[-1] if was else L[0] if L else None; uj = (pr['dj'] if pr else d['cj'] if d else 0) / (d['hh'] if d else 1); fs = 3 if uj <= 0 or q <= 0 else 1 if pr else 2; r = dict(fs=fs, uj=uj if fs < 3 else 0, cb=r2(v * s.rate) if fs == 3 else r2(q * uj), pr=pr)
                r.update(w=w, nm=nm, q=q, je=v, d=d, id=(('对', d['gp']) if d and d['hs'] else s.named.get(nm.upper())) if nm and not (d and d['lx'] != 1) else None, sq=q / (d['hh'] if d else 1)); w['parts'].append(r); s.L.append(r)
            own = [z for z in s.B if z['od'] is w]; w['zp'], w['zw'] = r2(sum(z['je'] for z in own if z['lx'] == 1)), r2(sum(z['je'] for z in own if z['lx'] > 1)); au, ge = (r2(sum(z['cb'] for z in w['parts'])), r2(sum(z['cb'] for z in w['parts'] if z['fs'] == 3))) if w['parts'] else (r2(w['p'] * s.rate),) * 2
            w['ge'] = ge; w['fs'] = 1 if w['hand'] is not None else 2 if w['zp'] else 3 if w['sys'] is not None else 0 if not au else 4 if not ge else 5 if ge < au else 6; w['cc'] = [0, w['hand'], w['zp'], w['sys'], au, au, au][w['fs']]; w['ml'] = r2(w['je'] - w['cc'] - w['zw'])

    def months(s):
        """每个月底：共用的费用怎么分、配件成本多少"""
        last = max([z['day'] for L in (s.W, s.E, s.M, s.G, s.F) for z in L] + [z['day'] for z in s.B if z['good']] + [s.start]); s.last = last; s.MO = {}; own = {(c, a): v for c, a, v in []}; stock = [s.d['科目期初'].get('存货（配件）', [0, 0])[c] for c in (0, 1)]; fill = {(ym, s.co.index(c)): v for ym, c, v in s.d['剩余']}; y, m = s.start.year, s.start.month
        last = max([last] + [when(z) for z in getattr(s, 'inv_days', [])]) if getattr(s, 'inv_days', None) else last
        while (y, m) <= (last.year, last.month) or y * 100 + m <= YM(s.lastinv()):
            E = eom(y, m); ym = y * 100 + m; on = lambda d: d is not None and YM(d) == ym; inc = [r2(sum(z['je'] for z in s.W if z['co'] == c and on(z['day'])) - sum(j[3] for j in s.J if j[1] == c and j[2] == 33 and on(j[0]) and j[4] in '资分')) for c in (0, 1)]; fix = s.d['分法'] == FFA[1] or min(inc) < 0 or sum(inc) <= 0; bl = min(1, max(0, N(s.d['固比']))) if fix else inc[0] / (inc[0] + inc[1]); T = Co.Counter()
            for d, k, v in s.share:
                if on(d):
                    T[k] += v
            a = {k: r2(r2(v) * bl) for k, v in T.items()}; b = {k: r2(r2(v) - a[k]) for k, v in T.items()}; z = s.MO[ym] = dict(bl=bl, t={k: r2(v) for k, v in T.items()}, a=a, b=b, hz=r2(sum(r2(v) for v in T.values())), h1=r2(sum(a.values())), paid=[r2(sum(v for d, c, v in getattr(s, 'pool', []) if c == q and on(d))) for q in (0, 1)], st=[])
            for c, L in ((0, a), (1, b)):
                for k, v in L.items():
                    if v:
                        s.J += [(E, c, k, v, '共'), (E, c, IC, -v, '共')]; s.JV += [(E, c, k, '贷' if k in INC else '借', -v if k in INC else v, '共'), (E, c, IC, '贷', v, '共')]
            for c in (0, 1):
                buy = r2(sum(j[3] for j in s.J if j[1] == c and j[2] == STK and on(j[0]) and j[4] in '采资分')); use = r2(sum(w['cc'] for w in s.W if w['co'] == c and on(w['day']))); left = fill.get((ym, c)); cost = r2(stock[c] + buy - left) if left is not None else use if s.own[c][2] == CBF[1] else buy; now = r2(stock[c] + buy - cost); z['st'].append(dict(b=stock[c], m=buy, u=use, c=cost, e=now, by='按盘点（填了月底剩余）' if left is not None else s.own[c][2])); stock[c] = now
                if cost:
                    s.J += [(E, c, C_PJ, cost, '料'), (E, c, STK, -cost, '料')]; s.JV += [(E, c, C_PJ, '借', cost, '料'), (E, c, STK, '贷', cost, '料')]
            y, m = (y + 1, 1) if m == 12 else (y, m + 1)

    def lastinv(s):
        s.invoices() if not hasattr(s, 'V') else None; return max([z['day'] for z in s.V] + [s.start])

    def invoices(s):
        s.V = []
        for sh, e in ((XP, 1), (JP, 2)):
            L = list(s.table(sh, N_FP, {k: a or FP_HEAD[sh] for k, a in FP_KEYS}, lambda c: '方' in c and {'额', '计'} & set(c))); num = lambda get: trim(T_(get('数'))) or (trim(T_(get('代'))) + '-' + trim(T_(get('号'))) if trim(T_(get('号'))) else ''); dead = {num(r[4]) for r in L if '作废' in T_(r[4]('态'))}; base = {num(r[4]) for r in L if not r[5]('明')}; seen = {}
            for i, x, top, no, get, has, cells in L:
                q = num(get); co = s.comp(top.get('公司')); day = when(get('日'))
                if not q or q in dead or co is None or not s.ok(day) or has('明') and q in base or seen.setdefault((q, has('明')), no if has('明') else i) != (no if has('明') else i):
                    continue
                v, t = money(get('额')), money(get('税')); tot = r2(money(get('计')) if has('计') else v + t); nm = star(trim(T_(get('方')))); s.V.append(dict(e=e, day=day, co=co, u=s.unit(nm) if nm else None, df=nm, je=tot, se=r2(t)))

    # ---------- 报表
    def peer(s, co, day):
        """另一家欠我们多少（负数＝我们欠它）"""
        return r2(sum(j[3] for j in s.J if j[1] == co and j[2] == IC and (j[0] is None or j[0] <= day)))
