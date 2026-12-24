"""验算：usage: python3 test_gz.py <她上传档的资料夹> <暂存资料夹> [real|alt|june|big|edit ...]（不写＝全部同时跑；edit 要用有 uno 的 python3，不能加 -I）"""
import collections, copy, datetime as dt, os, random, re, subprocess, sys, time
here = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, here)
from openpyxl import load_workbook
import lay_gz as Z
import data_gz as G


# ---------- 独立写的算法（不看公式） ----------
def split(v):
    if v in (None, ''): return 0, 0
    if isinstance(v, (int, float)): return v, 0
    a = re.search(r'(\d+)往返', v); b = re.search(r'(\d+)单程', v)
    return int(a.group(1)) if a else 0, int(b.group(1)) if b else 0


def model(d, ratio=None, mode='结算价', role_oil=None):
    role_oil = role_oil or {}
    price = collections.defaultdict(list)
    for m, who, way, p, *_ in d['prices']:
        price[(who, way)].append((m, p))
    def look(x, proj, way):
        for who in ((x['牌'], x['名']), (x['组'],), (x.get('身份'),)):
            for w in who:                                     # 车牌有一行就用车牌那一行，没有才看姓名
                c = [y for y in price.get((w, way), []) if y[0] <= x['月']] if w else []
                if c:
                    v = max(c, key=lambda y: y[0])[1].get(proj)
                    if v is not None: return v
                    break
        return None
    attr = dict(Z.GROUPS); alias = {a: b for a, b, _ in d['alias']}
    keys, names = {}, {}
    for i, x in enumerate(d['trips']):
        keys.setdefault((x['月'], x['名'], x['牌']), i); names.setdefault((x['月'], x['名']), i)
    model.n = 0; oil = collections.Counter(); left = collections.Counter(); only = collections.Counter()
    for c in d['cards']:
        m = c['日期'].year * 100 + c['日期'].month
        amt = c['升'] * (c['单价2'] if mode == '结算价' and c['单价2'] else c['单价'])
        who = c['改归'] or alias.get(c['姓名'], c['姓名'])
        if who == '只记油': only[m] += amt; continue
        i = keys.get((m, who, c['牌']), names.get((m, who)))
        if i is None: left[m] += amt; model.n += 1
        else: oil[i] += amt
    out = {}
    for i, x in enumerate(d['trips']):
        if attr[x['组']] != '发工资': only[x['月']] += oil[i]; continue
        k = (x['月'], x['组'], x['名'])
        o = out.setdefault(k, collections.defaultdict(float)); o.setdefault('缺', []); o['行'] += 1
        fare = 0
        for p, v in x['p'].items():
            w, s = split(v); o['往返'] += w; o['单程'] += s
            pw = look(x, p, '往返')
            if w:
                if pw is None: o['缺'].append((p, w))
                else: fare += w * pw
            if s:
                ps = look(x, p, '单程')
                if ps is None and ratio and pw is not None: ps = round(pw * ratio + 1e-9, 2)
                if ps is None: o['缺'].append((p + '单程', s))
                else: fare += s * ps
        o['运费'] += round(fare + 1e-9, 2)
        f = 0 if role_oil.get(x.get('身份')) == '否' else round(oil[i] + 1e-9, 2)
        o['油费'] += f
        net = fare + sum(x.get(z) or 0 for z in ('拼货', '高速', '其他加')) - f - sum(x.get(z) or 0 for z in ('焊退', '预支', '其他扣'))
        o['发'] += 0 if x.get('不结') == '是' else round(net + 1e-9, 2)
    return out, left, only


def read(path, sheets):
    wb = load_workbook(path, data_only=True); out = {}
    for s in sheets:
        ws = wb[s]; m = ws['V2'].value
        for r in range(Z.G0, Z.G0 + Z.G_N):
            if ws.cell(r, 1).value in (None, ''): break
            k = (m, ws.cell(r, 2).value, ws.cell(r, 3).value)
            assert k not in out, k
            out[k] = dict(往返=ws.cell(r, 5).value, 单程=ws.cell(r, 6).value, 运费=ws.cell(r, 7).value, 油费=ws.cell(r, 11).value, 应发=ws.cell(r, 15).value, 暂算=ws.cell(r, 16).value, 状态=ws.cell(r, 17).value, 缺=ws.cell(r, 19).value or '')
    return out, wb


def compare(tag, got, want):
    bad = n = 0
    assert set(got) == set(want), (tag, set(got) ^ set(want))
    for k, w in want.items():
        g = got[k]
        miss = bool(w['缺']); none = w['往返'] + w['单程'] == 0
        exp = {'往返': w['往返'], '单程': w['单程'], '运费': w['运费'], '油费': w['油费'], '应发': 0 if miss or none else w['发'], '暂算': w['发'] if miss or none else 0}
        for a, b in exp.items():
            n += 1
            if abs((g[a] or 0) - b) > 0.011: bad += 1; print(tag, '不一样', k, a, g[a], b)
        n += 1
        txt = ''.join(f'{p}{c:g}趟、' if True else '' for p, c in sorted(w['缺']))
        if sorted(x for x in g['缺'].split('、') if x) != sorted(x for x in txt.split('、') if x): bad += 1; print(tag, '缺价不一样', k, g['缺'], txt)
        st = '缺单价' if miss else (None if g['状态'] == '暂不结算' else ('没有趟数' if none else ('算好了(负数)' if w['发'] < 0 else '算好了')))
        n += 1
        if st and st != g['状态']: bad += 1; print(tag, '状态不一样', k, g['状态'], st)
    print(tag, f'{n} 项，{bad} 项不一样', flush=True)
    return bad


def build(d, name, tmp, tweak=None):
    import build_gz as B
    wb = B.make(d)
    if tweak: tweak(wb)
    os.makedirs(tmp, exist_ok=True)
    B.save(wb, os.path.join(tmp, name), tmp)
    return os.path.join(tmp, name), os.path.join(tmp, '_calc_' + name)


def t_real(U, tmp):
    import build_gz as B
    d = B.data(U); _, c = build(d, 'real.xlsx', tmp)
    got, wb = read(c, ['9月工资表', '工资表']); want, left, only = model(d)
    bad = compare('9、10月实际资料', got, want)
    assert not left, left
    # 油费跟工资表上原来的「加油费」一格一格比（7.8 那栏；10 月 7 元的另外比）
    _, _, only2 = want, left, only
    a, _, _ = model(d, mode='油站价'); n = b2 = 0
    src = collections.Counter(); src7 = collections.Counter()
    for x in d['trips']:
        k = (x['月'], x['组'], x['名']); src[k] += x['油表'][0] or 0
        if len(x['油表']) > 1 and x['油表'][1]: src7[k] += x['油表'][1]
    for k, v in src.items():
        if k[1] == '加油车牌': continue
        n += 1
        if abs(a[k]['油费'] - v) > 0.02: b2 += 1; print('加油费跟工资表原来的不一样', k, round(a[k]['油费'], 2), v)
    for k, v in src7.items():
        if k in want: n += 1; b2 += abs(want[k]['油费'] - v) > 0.02
    print('加油费跟原工资表', n, '人，', b2, '人不一样')
    # 9 月原表 N 栏公式 E*G-K 的结果，跟只算往返的一样
    ws = load_workbook(f'{U}/{G.F9}', data_only=True)['9月工资']; m = 0
    byrow = {x['源行']: x for x in d['trips'] if x['月'] == 202609}
    pr = {(r[0], r[1]): r[3] for r in d['prices'] if r[2] == '往返'}
    for r, x in byrow.items():
        v = ws[f'N{r}'].value; e = ws[f'E{r}'].value
        if isinstance(v, (int, float)) and e:
            p = pr.get((202609, x['牌']), pr.get((202609, x['名']), pr[(202609, x['组'])])).get(G.WS)
            assert abs(e * p - (ws[f'K{r}'].value or 0) - v) < 0.01, (r, x['名']); m += 1
    print('9月往返单价跟原表公式一样', m, '行')
    # 10 月工资表括号里写的单价，一格一格跟【趟数录入】找到的单价比（自己再从原表读一次）
    raw = load_workbook(f'{U}/{G.F10}')['10月工资']; ts = wb[Z.S_TS]; n3 = b3 = 0
    special = {'M6': {('杰峰-安庆', 0): 1060, ('杰峰-安庆', 1): 950}, 'X6': {('顺威-短驳', 0): 180}, 'H8': {('安庆福莱克斯器具', 1): 450}, 'I8': {('马鞍山奥特佳', 1): 1100}, 'Y14': {('高普', 0): 1300}, 'E18': {('瑞昌', 0): 1400},
               'G18': {('福莱克斯', 1): 950}, 'I18': {('马鞍山奥特佳', 1): 1100}, 'M18': {('杰峰-安庆', 1): 950}, 'E20': {('一体化', 0): 1400, ('瑞昌', 1): 1400}, 'I20': {('马鞍山奥特佳', 1): 1100}, 'M20': {('杰峰-安庆', 1): 950},
               'E22': {('瑞昌', 0): 1400}, 'E25': {('瑞昌', 0): 1400}, 'X26': {('顺威-安庆', 0): 1400}, 'E27': {('禾瑞', 0): 1300}, 'F69': {('成飞', 0): 1940}, 'E81': {('瑞昌', 0): 1400}}
    for i, x in enumerate(d['trips']):
        if x['月'] != 202610: continue
        for co, p in G.C10.items():
            t = raw[f'{co}{x["源行"]}'].value
            if not isinstance(t, str) or not re.search(r'[（(]\d', t): continue
            m1 = re.fullmatch(r'\s*(\d+)（(\d+)）\s*', t); ref = f'{co}{x["源行"]}'
            for (pj, way), v in (special[ref] if ref in special else {(p, 0): int(m1[2])}).items():
                n3 += 1; c1 = ts.cell(Z.T0 + i, (Z.TS_V0 if way else Z.TS_U0) + Z.PROJ.index(pj)).value
                if c1 != v or (m1 and ref not in special and ts.cell(Z.T0 + i, Z.TS_W0 + Z.PROJ.index(pj)).value != int(m1[1])): b3 += 1; print('单价跟10月工资表不一样', ref, x['名'], t, c1)
    print('10月工资表括号里的单价', n3, '个，', b3, '个不一样'); assert n3 > 90
    for s, mm in (('核对', 202610),):
        w = wb[s]; print([w.cell(r, 3).value for r in range(5, 14)], [w.cell(r, 4).value for r in range(16, 24)])
    return bad + b2 + b3


def t_alt(U, tmp):
    """单程按 0.5、按油站价扣、补上没给的价、填了身份和分地点的趟数、支援不扣油"""
    import build_gz as B
    d = B.data(U); d = copy.deepcopy(d); rnd = random.Random(5)
    for i, x in enumerate(d['trips']):
        if G.JM in x['p'] and i % 2:
            t = split(x['p'].pop(G.JM))[0]; x['身份'] = Z.ROLES[i // 2 % 3]
            a = t // 3; x['p'].update({k: v for k, v in (('金美-短驳', t - 2 * a), ('金美-城南', a), ('金美-超三', a)) if v})
        if i % 7 == 0: x['p'][Z.PROJ[-1]] = 2 if i % 2 else '1往返1单程'          # 第 60 个项目也要一路算到工资表
        if G.RQ in x['p']: x['p']['三方库-四期'] = '5往返3单程'; x['身份'] = '车辆'
    pr = []
    for m, w, way, p, l, n in d['prices']:
        p = dict(p)
        if w in dict(Z.GROUPS):
            for k in Z.PROJ[:26] + ['顺威-短驳', Z.PROJ[-1]]:
                if k not in p and rnd.random() < (0.8 if way == '往返' else 0.4): p[k] = rnd.choice([120, 180.5, 260, 900, 1333.33])
        pr.append((m, w, way, p, l, n))
    pr.append((202610, '皖B69981', '往返', {'高普': 1234}, set(), '')); pr.append((202610, '许豪', '往返', {'成飞': 1999}, set(), '')); pr.append((202608, '9.6三桥', '往返', {'乐普': 1}, set(), ''))
    d['prices'] = pr
    def tweak(wb):
        ws = wb[Z.S_JC]; ws['P6'] = 0.5; ws['P7'] = '油站价'; ws['I8'] = '否'
    _, c = build(d, 'alt.xlsx', tmp, tweak)
    got, _ = read(c, ['9月工资表', '工资表']); want, _, _ = model(d, 0.5, '油站价', {'支援': '否'})
    return compare('换参数、补单价、分地点', got, want)


def t_june(U, tmp):
    """6 月那张（她说准确的）：有公式的每一行，趟数、单价、油费、高速、拼货、焊退、预支照抄进来，应发要跟她的公式一样"""
    ws = load_workbook(f'{U}/{G.F6}', data_only=True)['6月工资']; wf = load_workbook(f'{U}/{G.F6}')['6月工资']
    d = dict(trips=[], cards=[], prices=[], alias=[], extra_month=None); want = {}
    num = lambda v: v if isinstance(v, (int, float)) else None
    for r0, r1, g, c in ((4, 9, G.G1, 'N'), (12, 73, G.G2, 'N'), (75, 82, G.G3, 'N'), (85, 91, G.G4, 'W'), (93, 96, G.G5, 'N'), (98, 105, G.G6, 'N'), (109, 110, G.G7, 'L'), (112, 118, G.G8, 'L')):
        for r in range(r0, r1 + 1):
            if not str(wf[f'{c}{r}'].value or '').startswith('='): continue
            v = lambda k: num(ws[f'{k}{r}'].value)
            week = g in (G.G7, G.G8)
            x = dict(月=202606, 组=g, 名=G.clean(ws[f'B{r}'].value), 牌=G.clean(ws[f'C{r}'].value), 身份='', p={G.WS: v('E')} if v('E') else {}, 其他扣=v('H'), 高速=None if week else v('I'), 拼货=None if week else v('L'),
                     焊退=v('I') if week else (v('J')), 预支=v('J') if week else None, 备注='')
            d['trips'].append(x); d['prices'].append((202606, x['牌'] or x['名'], '往返', {G.WS: v('F')} if v('F') else {}, set(), '')); want[(202606, g, x['名'])] = (v(c), r)
    _, c = build(d, 'june.xlsx', tmp); got, _ = read(c, ['工资表']); bad = 0
    for k, (w, r) in want.items():
        g = got[k]['应发'] + got[k]['暂算']
        if abs(g - w) > 0.011: bad += 1; print('6月不一样', k, '第', r, '行', '模板', g, '她的公式', w, '高速费', ws[f'I{r}'].value)
    print('6月有公式的', len(want), '人，', bad, '人不一样'); return max(0, bad - 1)       # 陈秀龙：她的公式漏了高速费 528


def year(U, months=12):
    """一整年的量：把 9 月、10 月轮流当成 2026-11～2027-10 的资料"""
    import build_gz as B
    d = B.data(U); base = {m: [x for x in d['trips'] if x['月'] == m] for m in (202609, 202610)}
    oil = {m: [x for x in d['cards'] if x['日期'].year * 100 + x['日期'].month == m] for m in base}
    for i in range(months - 2):
        y, mo = divmod(10 + i, 12); m = (2026 + y) * 100 + mo + 1; s = (202609, 202610)[i % 2]
        for x in base[s]: x = copy.deepcopy(x); x['月'] = m; d['trips'].append(x)
        for x in oil[s]:
            x = dict(x); x['日期'] = dt.datetime(m // 100, m % 100, min(x['日期'].day, 28)); d['cards'].append(x)
    return d


def t_big(U, tmp):
    import build_gz as B
    d = year(U); Z.T_LAID = B.T_LAID = len(d['trips']) + 60; Z.Y_LAID = B.Y_LAID = len(d['cards']) + 100
    d['extra_month'] = ('2027年7月', 202707)
    p, c = build(d, 'big.xlsx', tmp); got, wb = read(c, ['2027年7月', '工资表']); want, left, _ = model(d)
    assert not left
    print('一整年', len(d['trips']), '行趟数、', len(d['cards']), '行油卡，档案', round(os.path.getsize(p) / 1e6, 2), 'MB')
    return compare('一整年', got, {k: v for k, v in want.items() if k[0] in (202707, wb['工资表']['V2'].value)})


if __name__ == '__main__':
    U, tmp, *what = sys.argv[1:]
    if len(what) != 1:
        ps = [(w, subprocess.Popen([sys.executable, os.path.abspath(__file__), U, tmp, w], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True)) for w in (what or ['real', 'alt', 'june', 'big', 'edit'])]
        rc = 0
        for w, p in ps:
            o = p.communicate()[0]; rc |= p.returncode; print(f'--- {w}（{p.returncode}）\n{o}', flush=True)
        sys.exit(rc)
    t = time.time(); w = what[0]
    if w == 'edit':
        from testedit_gz import t_edit as f
    else:
        f = globals()['t_' + w]
    bad = f(U, os.path.join(tmp, w)); print('用时', round(time.time() - t), '秒'); sys.exit(1 if bad else 0)
