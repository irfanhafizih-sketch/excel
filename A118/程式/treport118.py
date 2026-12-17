"""A118 test (第二版), part 3: every visible report of the report book compared cell by cell with tmodel118b.Report (the rows and columns
of each report come from the report modules' layout: RB.ROWS and the column lists; the values are worked out in the model)."""
import math
from layout118 import *
from tmodel118 import TR, gen, N, isnum, xround, ymd, text_date, t2, low
import rbase118 as RB
import report118a as RA
import report118b as RBB
import report118c as RC
import report118d as RD

T = CT


def ensure_rows():
    if not RB.ROWS:
        from entry118 import build_entry
        from report118 import build_report
        wb = build_entry()
        build_report(wb, ext=False)


def div(a, b):
    return '' if abs(N(b)) < 0.000001 else N(a) / N(b)


def cn_int(n):
    T_ = ' 壹贰叁肆伍陆柒捌玖'
    s = ''
    for k in range(1, 13):
        d = int((n % 10 ** (13 - k)) // 10 ** (12 - k))
        s += T_[d]
        unit = {1: '仟', 2: '佰', 3: '拾', 4: '亿' if n >= 100000000 else '', 5: '仟', 6: '佰', 7: '拾',
                8: '万' if (n // 10000) % 10000 > 0 else '', 9: '仟', 10: '佰', 11: '拾'}.get(k, '')
        s += unit
    for u in ('仟', '佰', '拾'):
        s = s.replace(' ' + u, ' ')
    s = ' '.join(x for x in s.split(' ') if x)
    return s.replace(' 亿', '亿').replace(' 万', '万').replace(' ', '零')


def cn_upper(x):
    c = round(abs(x) * 100 + 1e-9)
    yuan, jiao, fen = c // 100, (c % 100) // 10, c % 10
    D = '零壹贰叁肆伍陆柒捌玖'
    if c == 0:
        return '零元整'
    s = ('负' if x < 0 else '') + (cn_int(yuan) + '元' if yuan > 0 else '')
    if c % 100 == 0:
        return s + '整'
    s += (D[jiao] + '角') if jiao > 0 else ('零' if yuan > 0 else '')
    s += (D[fen] + '分') if fen > 0 else '整'
    return s


def name_of(en, i):
    return gen(en.dw[i - 1]['name']) if 0 < i <= len(en.dw) else ''


def btype(tc):
    return BTYPES[max(1, tc) - 1]


MONEYS = (RB.MONEYZ, RB.MONEY, RB.CNT)


def table(c, ws, label, cols, r0, total_row, items, body, start=1, extra_rows=2, n_max=None):
    """a list made by report118b.table: row r0+k−1 shows items[k−1] (n_max rows at most); the total row sums the money / count columns"""
    assert n_max, label
    shown = items[:n_max]
    sums = {}
    for k, it in enumerate(shown):
        rr = r0 + k
        for j, (key, h, w, f) in enumerate(cols):
            e = body(key, it)
            c.eq(f'{label} {k + 1} {key}', ws.cell(rr, start + j).value, e)
            if f in MONEYS and j > 0 and key not in RBB.NO_TOTAL:
                sums[key] = sums.get(key, 0) + (N(e) if isinstance(e, (int, float)) else 0)
    for k in range(len(shown), min(len(shown) + extra_rows, n_max)):
        rr = r0 + k
        for j, (key, h, w, f) in enumerate(cols):
            c.eq(f'{label} {k + 1} {key} (空)', ws.cell(rr, start + j).value, '')
    if total_row:
        for j, (key, h, w, f) in enumerate(cols):
            if f in MONEYS and j > 0 and key not in RBB.NO_TOTAL:
                c.eq(f'{label} 合计 {key}', ws.cell(total_row, start + j).value, sums.get(key, 0))


def compare(c, wb, en, rp):
    ensure_rows()
    for fn in (home, lr, zc, sz, sn, zr, jy, dc, dcm, hk, ysr, yf, wj, stmt_kd, stmt_gd, gl, tc, gzh, fp, fym, zjh, kcb):
        fn(c, wb, en, rp)


# ===================================================================== 首页
def home(c, wb, en, rp):
    ws = wb[RB.HOME]
    c.eq('首页 标题', ws['A1'].value, f'{rp.name}　汽修财务报表')
    c.eq('首页 E4', ws['E4'].value, f'　现在看：{rp.pname}（空着＝最后记账的那个月）')
    cur, ys_, mo = rp.cur, rp.ystart, rp.mo
    kp = ['cnt', 'PROD', 'rev', 'gross', '%', 'np', 'cash', 'comm', 'mfee']
    for col_, (a, b) in (('B', (cur, cur)), ('C', (ys_, mo))):
        vals = {}
        for j, key in enumerate(kp):
            if key == 'PROD':
                e = sum(rp.mds(f'r{t}', a, b) for t in range(1, 6))
            elif key == '%':
                e = '' if N(vals['rev']) == 0 else N(vals['gross']) / N(vals['rev'])
            else:
                e = rp.mds(key, a, b)
            vals[key] = e
            c.eq(f'首页 {key} {col_}', ws[f'{col_}{8 + j}'].value, e)
    r2 = 8 + len(kp) + 1
    bsE = rp.bs(rp.mo)
    wl = rp.wl
    bal = [rp.zsum('bE'),
           sum(w['hE'] for w in wl if w['d']['ti'] == 3 and w['hE'] > 0),
           sum(w['hE'] for w in wl if w['d']['ti'] == 2 and w['hE'] > 0),
           sum(w['hE'] for w in wl if w['d']['side'] == 1 and w['d']['ti'] not in (2, 3) and w['hE'] > 0),
           sum(w['mE'] for w in wl if w['mE'] > 0),
           -sum(w['hE'] for w in wl if w['d']['side'] == 2 and w['hE'] < 0),
           bsE['wage'], bsE['inv'], sum(w['xgap'] for w in wl if w['xgap'] > 0), sum(w['jgap'] for w in wl if w['jgap'] > 0)]
    for j, e in enumerate(bal):
        c.eq(f'首页 ② {j + 1}', ws[f'B{r2 + 1 + j}'].value, e)
    from tmodel118 import counts
    cnts = counts(en)
    for i, sh in enumerate(COUNT_SHEETS):
        c.eq(f'首页 ③ {sh} 红字', ws[f'G{8 + i}'].value, cnts[sh][0])
        c.eq(f'首页 ③ {sh} 注意', ws[f'H{8 + i}'].value, cnts[sh][1])
    rc = RB.ROWS['home_checks']
    upm = lambda mi: 1 <= mi <= rp.mo
    js_mo = [x for x in en.js if x['ok'] and x['mi'] == cur]
    gl_ = [g for g in rp.gl.values() if g['m'] == cur and g['Lp'] > 0 and g['P'] == 0] if cur <= rp.last_mi else []
    sz_tot = sum(x['rin'] for x in en.zj if x['mi'] == cur) - sum(x['rout'] for x in en.zj if x['mi'] == cur)
    checks = [('', bsE['CHK']), ('', xround(rp.zsum('bP') + sz_tot - rp.zsum('bE'), 2)),
              (sum(1 for x in en.zj if x['tu'] != 0 and upm(x['mi'])), sum(x['tu'] for x in en.zj if upm(x['mi']))),
              (sum(1 for x in en.zj if x['dq'] != 0 and upm(x['mi'])), sum(x['dq'] for x in en.zj if upm(x['mi']))),
              (len(gl_), sum(g['Lp'] for g in gl_)),
              (sum(1 for x in js_mo if x['e1'] == 0), sum(N(x['amt']) for x in js_mo if x['e1'] == 0)),
              (sum(1 for x in js_mo if x['e1'] < 0) + sum(1 for x in js_mo if x['e1'] > 0 and x['e2'] < 0), ''),
              ('', min(0, bsE['inv'])),
              ('', rp.wl[en.skp - 1]['hE'] if en.skp > 0 else 0),
              (sum(1 for x in en.zj if x['nx'] == 1 and upm(x['mi'])), sum(x['net'] for x in en.zj if x['nx'] == 1 and upm(x['mi']))),
              (max(0, sum(1 for w in wl if w['insc']) - RB.N_INS), '')]
    for j, (n_, a) in enumerate(checks):
        rr = rc + j
        if n_ != '':
            c.eq(f'首页 检查{j + 1} 数', ws[f'G{rr}'].value, n_)
        if a != '':
            c.eq(f'首页 检查{j + 1} 金额', ws[f'H{rr}'].value, a)


# ===================================================================== 利润表
def lr(c, wb, en, rp):
    ws = wb[RB.LR]
    c.eq('利润表 标题', ws['A1'].value, f'{rp.name}　利润表　{rp.pname}')
    rows = RA.PL_ROWS
    keys = [k for _, k, _ in rows]
    for j, (lab, key, bold) in enumerate(rows):
        rr = 4 + j
        if key == '%':
            continue
        sign = -1 if key.startswith('-') else 1
        k = key.lstrip('-')
        f = lambda a, b: sign * rp.mds(k, a, b)
        vals = [f(rp.cur, rp.cur), f(rp.ystart, rp.mo)]
        for m in range(1, 13):
            mi = rp.ybase + m
            vals.append('' if (mi > rp.mo or mi < 1) else f(mi, mi))
        vals.append(f(1, rp.mo))
        for i, e in enumerate(vals):
            c.eq(f'利润表 {key} {i + 2}', ws.cell(rr, 2 + i).value, e)
    rv, gr, pc = 4 + keys.index('rev'), 4 + keys.index('gross'), 4 + keys.index('%')
    for col in range(2, 17):
        rev, gross = ws.cell(rv, col).value, ws.cell(gr, col).value
        e = '' if N(rev) == 0 else N(gross) / N(rev)
        c.eq(f'利润表 毛利率 {col}', ws.cell(pc, col).value, e)


# ===================================================================== 资产负债表
def zc(c, wb, en, rp):
    ws = wb[RB.ZC]
    c.eq('资产负债表 标题', ws['A1'].value, f'{rp.name}　资产负债表　{rp.pname}月末')
    pe, py = rp.bs(rp.mo), rp.bs(rp.ystart0)
    for j, (lab, key, kind) in enumerate(RA.BS_ROWS):
        if key is None:
            continue
        rr = 4 + j
        c.eq(f'资产负债表 {key} 月末', ws[f'B{rr}'].value, pe[key])
        c.eq(f'资产负债表 {key} 年初', ws[f'C{rr}'].value, py[key])


# ===================================================================== 收支明细表
def sz(c, wb, en, rp):
    ws = wb[RB.SZ]
    c.eq('收支明细表 标题', ws['A1'].value, f'{rp.year}年{rp.month}月收支出明细表')
    c.eq('收支明细表 H3', ws['H3'].value, f'至{text_date(rp.mstart - 1, "m月d日")}余额')
    i3 = (f'今日结余（记到{text_date(rp.last_day, "m月d日")}）' if rp.mend >= rp.last_day else f'至{text_date(rp.mend, "m月d日")}结余')
    c.eq('收支明细表 I3', ws['I3'].value, i3)
    zj = en.zj
    cur = rp.cur
    nl = len(rp.ln_cum)
    na = len(rp.ac)
    st = max(nl + 5, na + 4)
    flows = rp.zj_mlc[:RB.N_MLIST]
    nm_ = len(flows)
    tot = sum(x['rin'] for x in zj if x['mi'] == cur) - sum(x['rout'] for x in zj if x['mi'] == cur)
    for r, e in ((4, nl), (5, na), (6, st), (7, nm_), (8, tot), (9, 3 + st + nm_)):
        c.eq(f'收支明细表 Q{r}', ws[f'Q{r}'].value, e)
    rin = lambda ln: sum(x['rin'] for x in zj if x['ln'] == ln and x['mi'] == cur)
    rout = lambda ln: -sum(x['rout'] for x in zj if x['ln'] == ln and x['mi'] == cur)
    blocks = []
    for k in range(1, nl + 1):
        li = rp.ln_cum[k - 1]
        blk = max(1, en.lines[li - 1]['bc'])
        blocks.append((li, blk, [1, 2, 3, 3, 5, 6][blk - 1]))
    grp_sum = {}
    for li, blk, grp in blocks:
        grp_sum[grp] = grp_sum.get(grp, 0) + rin(li) + rout(li)
    NR = N_LN + 6 + RB.N_MLIST
    prevb = prevg = 0
    sumC = sum(rin(li) for li, _, _ in blocks) + rin(0)
    sumD = sum(rout(li) for li, _, _ in blocks) + rout(0)
    for k in range(1, min(NR, st + nm_ + 3) + 1):
        rr = 3 + k
        L = (1 if k <= nl else 2 if k == nl + 1 else 3 if k == nl + 2 else 4 if k == nl + 3 else 5 if k == st else
             6 if (k > st and k - st <= nm_) else 0)
        e = {}
        blk = grp = 0
        if L == 1:
            li, blk, grp = blocks[k - 1]
            e['A'] = LINE_BLOCKS[blk - 1] if blk != prevb else ''
            e['B'] = gen(en.lines[li - 1]['name'])
            e['C'], e['D'] = rin(li), rout(li)
            e['E'] = grp_sum[grp] if grp != prevg else ''
        elif L == 2:
            e.update(A='', B='没分行的类别', C=rin(0), D=rout(0), E=rin(0) + rout(0))
        elif L == 3:
            e.update(A='', B='本月收支合计', C=sumC, D=sumD, E=sumC + sumD)
        elif L == 4:
            e.update(A='', B='月初 → 月末结余', C=rp.zsum('bP'), D='', E=rp.zsum('bE'))
        elif L == 5:
            e.update(A='日期', B='内容', C='收支类别名称', D='收入', E='支出', F='结余合计', J='车牌')
        elif L == 6:
            x = flows[k - st - 1]
            g = x['row'].get
            e.update(A=text_date(x['du'], 'yyyy年m月d日'), B=gen(g('memo')), C=gen(g('cat')), D='' if x['inc'] == 0 else x['inc'],
                     E='' if x['outp'] == 0 else -x['outp'], F=x['tsum'], J=gen(g('ref')))
        else:
            e.update(A='', B='', C='', D='', E='')
        prevb, prevg = blk, grp
        if L not in (5, 6):
            e['F'] = ''
            e['J'] = ''
        # 账户 G..I
        if k <= na:
            h = rp.zh[rp.ac[k - 1] - 1]
            e.update(G=gen(h['a']['name']), H=h['bP'], I=h['bE'])
        elif k == na + 1:
            e.update(G='合计', H=rp.zsum('bP'), I=rp.zsum('bE'))
        elif k == na + 2:
            e.update(G='核对（0 才对）', H='', I=xround(rp.zsum('bP') + tot - rp.zsum('bE'), 2))
        elif L == 5:
            e.update(G='收支付账户', H='备注', I='往来单位')
        elif L == 6:
            g = flows[k - st - 1]['row'].get
            e.update(G=gen(g('acct')), H=gen(g('note')), I=gen(g('party')))
        else:
            e.update(G='', H='', I='')
        for col_, ev in e.items():
            c.eq(f'收支明细表 {k} {col_}', ws[f'{col_}{rr}'].value, ev)


# ===================================================================== 收支年表
def sn(c, wb, en, rp):
    ws = wb[RB.SN]
    zj = en.zj
    nl = len(rp.ln_cum)
    c.eq('收支年表 Q2', ws['Q2'].value, nl)
    c.eq('收支年表 Q3', ws['Q3'].value, 3 + nl + 4)
    net = lambda ln, mi: (sum(x['rin'] for x in zj if (ln is None or x['ln'] == ln) and x['mi'] == mi)
                          - sum(x['rout'] for x in zj if (ln is None or x['ln'] == ln) and x['mi'] == mi))
    prevb = 0
    for k in range(1, nl + 6):
        rr = 3 + k
        L = 1 if k <= nl else 2 if k == nl + 1 else 3 if k == nl + 2 else 4 if k == nl + 3 else 5 if k == nl + 4 else 0
        blk = 0
        if L == 1:
            li = rp.ln_cum[k - 1]
            blk = max(1, en.lines[li - 1]['bc'])
            c.eq(f'收支年表 {k} A', ws[f'A{rr}'].value, LINE_BLOCKS[blk - 1] if blk != prevb else '')
            c.eq(f'收支年表 {k} B', ws[f'B{rr}'].value, gen(en.lines[li - 1]['name']))
        elif L:
            c.eq(f'收支年表 {k} B', ws[f'B{rr}'].value, ['没分行的类别', '本月收支合计', '月初结余（所有账户）', '月末结余（所有账户）'][L - 2])
        prevb = blk
        tot = 0
        for m in range(1, 13):
            mi = rp.ybase + m
            if L == 0 or mi > rp.mo or mi < 1:
                e = ''
            elif L == 1:
                e = net(rp.ln_cum[k - 1], mi)
            elif L == 2:
                e = net(0, mi)
            elif L == 3:
                e = net(None, mi)
            elif L == 4:
                e = sum(h['bY'] if m == 1 else h[f'b{m - 1}'] for h in rp.zh if not isinstance(h['bY'] if m == 1 else h[f'b{m - 1}'], str))
            else:
                e = sum(h[f'b{m}'] for h in rp.zh if not isinstance(h[f'b{m}'], str))
            tot += N(e) if isinstance(e, (int, float)) else 0
            c.eq(f'收支年表 {k} {m}月', ws.cell(rr, 2 + m).value, e)
        eo = '' if L == 0 else (tot if L <= 3 else (rp.zsum('bY') if L == 4 else rp.zsum('bE')))
        c.eq(f'收支年表 {k} 全年', ws[f'O{rr}'].value, eo)


# ===================================================================== 资金日报
def zr(c, wb, en, rp):
    ws = wb[RB.ZR]
    c.eq('资金日报 标题', ws['A1'].value, f'资金日报　{text_date(rp.day, "yyyy年m月d日")}')
    accs = [rp.zh[k - 1] for k in rp.ac]
    body1 = lambda k, h: (ACC_TYPES[max(1, h['a']['t']) - 1] if k == 'type' else gen(h['a']['name']) if k == 'name' else h[k])
    table(c, ws, '资金日报①', RD.ZR1_COLS, 7, 6, accs, body1, n_max=N_ACC)
    x = 7 + N_ACC + 1
    flows = rp.zj_dlc[:RB.N_DLIST]

    def body2(k, z):
        g = z['row'].get
        if k == 'inc':
            return '' if z['inc'] == 0 else z['inc']
        if k == 'out':
            return '' if z['outp'] == 0 else z['outp']
        if k == 'bal':
            return z['bal']
        return gen(g(k))
    table(c, ws, '资金日报②', RD.ZR2_COLS, x + 3, x + 2, flows, body2, n_max=RB.N_DLIST)
    y = x + 3 + RB.N_DLIST + 1
    zj = en.zj
    open_all = sum(N(a['open_raw']) for a in en.acc if a['ok'] == 1)
    day0 = ymd(rp.day0)
    tots = [0, 0, 0]
    for d in range(1, 32):
        rr = y + 1 + d
        day = rp.day0 + d - 1
        okd = ymd(day).month == day0.month
        vals = ['', '', '', '', '']
        if okd:
            vals = [day,
                    sum(z['net'] for z in zj if z['eff'] != T['内部调账'] and z['net'] > 0 and z['du'] == day),
                    -sum(z['net'] for z in zj if z['eff'] != T['内部调账'] and z['net'] < 0 and z['du'] == day),
                    sum(z['outp'] for z in zj if z['eff'] == T['内部调账'] and z['du'] == day),
                    xround(open_all + sum(z['net'] for z in zj if z['du'] <= day and z['peer_i'] == 0), 2)]
            for i in range(3):
                tots[i] += vals[1 + i]
        for i, e in enumerate(vals):
            c.eq(f'资金日报③ {d} {i}', ws.cell(rr, 1 + i).value, e)
        for j in range(RD.N_DACC):
            if okd and j < len(rp.ac):
                a = rp.ac[j]
                e = xround(N(en.acc[a - 1]['open_raw']) + sum(z['net'] for z in zj if z['acc_i'] == a and z['du'] <= day)
                           - sum(z['net'] for z in zj if z['peer_i'] == a and z['du'] <= day), 2)
            else:
                e = ''
            c.eq(f'资金日报③ {d} 账户{j + 1}', ws.cell(rr, 6 + j).value, e)
    for j in range(RD.N_DACC):
        c.eq(f'资金日报③ 表头{j + 1}', ws.cell(y + 1, 6 + j).value, gen(en.acc[rp.ac[j] - 1]['name']) if j < len(rp.ac) else '')
    for i in range(3):
        c.eq(f'资金日报③ 全月 {i}', ws.cell(y + 33, 2 + i).value, tots[i])


# ===================================================================== 经营分析
def jy(c, wb, en, rp):
    ws = wb[RB.JY]
    dd = rp.dd
    cur = rp.cur
    mo = lambda d: d['mi'] == cur
    yr = lambda d: rp.ystart <= d['mi'] <= rp.mo
    for (r_first, tr_), key, n_ in ((RB.ROWS['jy1'], 'tc', len(BTYPES)), (RB.ROWS['jy2'], 'kind', 3)):
        tot = dict(B=0, C=0, D=0, E=0, H=0, I=0, J=0, K=0, M=0, N=0)
        for j in range(n_):
            rr = r_first + j
            sel_ = [d for d in dd if d[key] == j + 1]
            B = sum(1 for d in sel_ if mo(d))
            C = sum(d['amt'] for d in sel_ if mo(d))
            D = sum(d['cost'] for d in sel_ if mo(d))
            H = sum(1 for d in sel_ if yr(d))
            I = sum(d['amt'] for d in sel_ if yr(d))
            J = sum(d['cost'] for d in sel_ if yr(d))
            Mv = sum(d['got'] for d in sel_ if yr(d))
            Nv = sum(d['due'] for d in sel_ if yr(d))
            vals = dict(B=B, C=C, D=D, E=C - D, F=div(C - D, C), G=div(C, B), H=H, I=I, J=J, K=I - J, L=div(I - J, I), M=Mv, N=Nv)
            for col_, e in vals.items():
                c.eq(f'经营分析 {key}{j + 1} {col_}', ws[f'{col_}{rr}'].value, e)
            for k_ in tot:
                tot[k_] += vals[k_]
        for col_, e in tot.items():
            c.eq(f'经营分析 {key} 合计 {col_}', ws[f'{col_}{tr_}'].value, e)
        c.eq(f'经营分析 {key} 合计 F', ws[f'F{tr_}'].value, div(tot['E'], tot['C']))
        c.eq(f'经营分析 {key} 合计 G', ws[f'G{tr_}'].value, div(tot['C'], tot['B']))
        c.eq(f'经营分析 {key} 合计 L', ws[f'L{tr_}'].value, div(tot['K'], tot['I']))
    m0, mt = RB.ROWS['jy3']
    tots = {}
    from openpyxl.utils import get_column_letter as CL
    for m in range(1, 13):
        rr = m0 + m - 1
        mi = rp.ybase + m
        inr = 1 <= mi <= rp.mo
        vals = {}
        for j, k in enumerate(['cnt', 'r1', 'r2', 'r3', 'r4', 'r5']):
            vals[CL(2 + j)] = rp.md[mi][k] if inr else ''
        vals['H'] = sum(rp.md[mi][f'r{t}'] for t in range(1, 6)) if inr else ''
        for j, k in enumerate(['rev', 'gross', 'np', 'cash']):
            vals[CL(9 + j)] = rp.md[mi][k] if inr else ''
        for col_, e in vals.items():
            c.eq(f'经营分析 ③ {m}月 {col_}', ws[f'{col_}{rr}'].value, e)
            tots[col_] = tots.get(col_, 0) + (N(e) if isinstance(e, (int, float)) else 0)
    for col_, e in tots.items():
        c.eq(f'经营分析 ③ 全年 {col_}', ws[f'{col_}{mt}'].value, e)
    r4 = RB.ROWS['jy4']
    yrm = set(range(rp.ystart, rp.mo + 1))
    items = [rp.gls('A', months=yrm), rp.gls('I', months=yrm), rp.gls('P', months=yrm), rp.gls('T', months=yrm),
             sum(w['mE'] for w in rp.wl if w['mE'] > 0), rp.mds('comm', cur, cur), rp.mds('ded', cur, cur),
             sum(N(g['val']['perf']) for g in en.gz if g['ok'] and g['mi'] == cur)]
    for j, e in enumerate(items):
        c.eq(f'经营分析 ④ {j + 1}', ws[f'D{r4 + j}'].value, e)


# ===================================================================== 单车利润、单车明细
def dc(c, wb, en, rp):
    ws = wb[RB.DC]
    c.eq('单车利润 标题', ws['A1'].value, f'单车利润（每辆车）　{text_date(rp.car_a, "yyyy-m-d")}～{text_date(rp.car_b, "yyyy-m-d")}')
    items = rp.dd_pfc

    def body(k, d):
        if k == 'plate':
            return d['plate']
        if k == 'model':
            return d['model']
        p = rp.car_parts(d['pk'])
        return p[k] if k != 'last' else (p['last'] or 0)
    table(c, ws, '单车利润', RD.DC_COLS, 6, 5, items, body, n_max=RB.N_CARL)


def dcm(c, wb, en, rp):
    ws = wb[RB.DCM]
    ck = rp.car_k
    c.eq('单车明细 标题', ws['A1'].value, f'单车明细　{ck[1:]}　{text_date(rp.car_a, "yyyy-m-d")}～{text_date(rp.car_b, "yyyy-m-d")}')
    has = any(low(d['pk']) == low(ck) and d['inp'] == 1 for d in rp.dd)
    c.eq('单车明细 C3', ws['C3'].value, '这辆车在这个期间没有计入的结算单' if ck != '' and not has else '')
    p = rp.car_parts(ck) if ck != '' else None
    for j, (k, h, w, f) in enumerate(RD.DC_COLS[2:]):
        e = '' if p is None else (p[k] if k != 'last' else p['last'])
        c.eq(f'单车明细① {k}', ws.cell(6, 1 + j).value, e)
    r2 = RB.ROWS['dcm']['r2']

    def body2(k, d):
        if k == 'payer':
            return name_of(en, max(1, d['pu']))
        if k == 'btype':
            return btype(d['tc'])
        if k == 'gp':
            return xround(d['amt'] - d['cost'], 2)
        return d[k]
    table(c, ws, '单车明细②', RD.DM2_COLS, r2, r2 - 1, rp.dd_cdo, body2, n_max=RB.N_CDL)
    r3 = RB.ROWS['dcm']['r3']
    body3 = lambda k, z: {'du': z['du'], 'cat': gen(z['row'].get('cat')), 'memo': gen(z['row'].get('memo')),
                          'emp': gen(z['row'].get('emp')), 'amt': -z['pl'], 'dza': z['dza']}[k]
    table(c, ws, '单车明细③', RD.DM3_COLS, r3, r3 - 1, rp.zj_cdl, body3, n_max=RB.N_CDL)
    r4 = RB.ROWS['dcm']['r4']
    body4 = lambda k, y: {'du': y['du'], 'cat': gen(en.cats[max(1, y['cat_i']) - 1]['name']), 'memo': gen(y['row'].get('memo')),
                          'emp': gen(en.yg[y['e'] - 1]['name']) if y['e'] > 0 else '', 'amt': -y['hamt'], 'dza': y['dza']}[k]
    table(c, ws, '单车明细④', RD.DM3_COLS, r4, r4 - 1, rp.ys_cdl, body4, n_max=RB.N_CDL)


# ===================================================================== 维修单回款
def hk(c, wb, en, rp):
    ws = wb[RB.HK]
    c.eq('维修单回款 标题', ws['A1'].value, f'维修单回款　至{text_date(rp.mend, "yyyy-m-d")}')
    f3 = ('付款方不在往来单位表' if rp.hk_u < 0 else
          (f'只列了前 {RB.N_OLIST} 张（选一个付款方，或只看还欠的）' if len(rp.dd_hkc) > RB.N_OLIST else ''))
    c.eq('维修单回款 F3', ws['F3'].value, f3)

    def body(k, d):
        if k == 'payer':
            return name_of(en, max(1, d['pu']))
        if k == 'btype':
            return btype(d['tc'])
        if k == 'age':
            return d['age'] if d['due'] > 0.005 else ''
        if k == 'state':
            days = en.dw[max(1, d['pu']) - 1]['days']
            return ('多收' if d['due'] < -0.005 else '已收清' if d['due'] <= 0.005 else '超账期' if d['age'] > days else
                    '部分收' if d['got'] > 0.005 else '未收')
        return d[k]
    table(c, ws, '维修单回款', RBB.HK_COLS, 7, 6, rp.dd_hkc, body, n_max=RB.N_OLIST)


# ===================================================================== 应收账款、应付账款、往来借款
def ysr(c, wb, en, rp):
    ws = wb[RB.YSR]
    items = [rp.wl[i - 1] for i in rp.arc]

    def body(k, w):
        d = w['d']
        if k == 'name':
            return gen(d['name'])
        if k == 'type':
            return DW_TYPES[max(1, d['ti']) - 1]
        if k == 'days':
            return d['days']
        if k == 'oth':
            return w['hE'] - (w['hY'] + w['sy'] - w['ry'])
        if k == 'rest':
            return w['hE'] - (w['a1'] + w['a2'] + w['a3'] + w['a4'] + w['unp0'])
        if k == 'mE':
            return w['mE'] if d['ti'] == 3 else ''
        return w[k]
    table(c, ws, '应收账款', RBB.YSR_COLS, 6, 5, items, body, n_max=RB.N_PLIST)


def _party_body(k, w):
    d = w['d']
    return {'name': gen(d['name']), 'type': DW_TYPES[max(1, d['ti']) - 1], 'pY': -w['hY'], 'pE': -w['hE'], 'by': w['pjy'] + w['bly'],
            'yo': -(w['yy'] + w['pjy']), 'py': w['py'],
            'oth': -w['hE'] - (-w['hY'] + w['pjy'] + w['bly'] - (w['yy'] + w['pjy']) - w['py']),
            'chg': w['oE'] - w['oY'], 'oY': w['oY'], 'oE': w['oE']}[k]


def yf(c, wb, en, rp):
    ws = wb[RB.YF]
    table(c, ws, '应付账款', RBB.YF_COLS, 6, 5, [rp.wl[i - 1] for i in rp.apc], _party_body, n_max=RB.N_PLIST)


def wj(c, wb, en, rp):
    ws = wb[RB.WJ]
    table(c, ws, '往来借款①', RBB.YO_COLS, 6, 5, [rp.wl[i - 1] for i in rp.ocl], _party_body, n_max=RBB.N_OLIST2)
    s2 = RB.ROWS['wj']['s2']
    zj = en.zj
    up = lambda mi: 1 <= mi <= rp.mo

    def body(k, d):
        i = en.dk.index(d) + 1
        if k in ('id', 'lender'):
            return gen(d['raw'].get(k if k == 'id' else 'lender'))
        if k == 'principal':
            return d['P']
        if k == 'rate':
            return d['rate']
        if k == 'n':
            return d['n']
        if k == 'rem0':
            return d['rem0']
        if k in ('lb', 'lp', 'intr'):
            return sum(z[k] for z in zj if z['lr'] == i and up(z['mi']))
        return xround(d['rem0'] + sum(z['lb'] for z in zj if z['lr'] == i and up(z['mi'])) -
                      sum(z['lp'] for z in zj if z['lr'] == i and up(z['mi'])), 2)
    table(c, ws, '往来借款②', RBB.DK_COLS, 6, 5, rp.dk_lc, body, start=s2, n_max=N_DK)
    z = RB.ROWS['wj']['z']
    from openpyxl.utils import get_column_letter as CL
    LJ = CL(s2 + len(RBB.DK_COLS) - 1)
    nol = xround(en.qcsum(5) + sum(x['lb'] for x in zj if x['lr'] == 0 and up(x['mi'])) -
                 sum(x['lp'] for x in zj if x['lr'] == 0 and up(x['mi'])), 2)
    c.eq('往来借款 没有台账的', ws[f'{LJ}{z}'].value, nol)
    c.eq('往来借款 合计＝资产负债表', ws[f'{LJ}{z + 1}'].value, rp.bs(rp.mo)['loan'])


# ===================================================================== 对账单
def _stmt(c, wb, en, rp, kind):
    ws = wb[RB.KD if kind == 'kd' else RB.GDZ]
    who = '客户对账单' if kind == 'kd' else '供应商对账单'
    u, a, b = (rp.kd_u, rp.kd_a, rp.kd_b) if kind == 'kd' else (rp.gd_u, rp.gd_a, rp.gd_b)
    sign = 1 if kind == 'kd' else -1
    c.eq(f'{who} 标题', ws['A1'].value, f'{rp.name}　{who}　{name_of(en, u) if u > 0 else ""}　{text_date(a, "yyyy-m-d")}～{text_date(b, "yyyy-m-d")}')
    dflt = '应收账款第一个单位' if kind == 'kd' else '应付账款第一个单位'
    c.eq(f'{who} G3', ws['G3'].value, '单位不在往来单位表' if u == 0 else f'单位空着＝{dflt}，日期空着＝首页那个月')

    def h_at(op):
        f = (lambda d: d < a) if op == '<' else (lambda d: d <= b)
        w = rp.wl[u - 1]
        return (w['h0'] + sum(N(x['amt']) for x in en.js if x['pa'] == u and x['ok'] and f(x['rd'])) +
                sum(y['hamt'] for y in en.ys if y['p'] == u and f(y['du'])) - sum(x['ap'] for x in en.bl if x['p'] == u and f(x['du'])) -
                sum(z['hn'] for z in en.zj if z['pur'] == u and f(z['du'])))
    before = xround(sign * h_at('<'), 2) if u > 0 else 0
    after = xround(sign * h_at('<='), 2) if u > 0 else 0
    rows = rp.kd_rows if kind == 'kd' else rp.gd_rows
    x0 = RB.ROWS[kind]['x']
    r0 = RB.ROWS[kind]['r0']
    bal = before
    sinc = sdec = 0
    for k, (key, src, i) in enumerate(rows, 1):
        rr = r0 + k - 1
        if src == 1:
            x = en.js[i - 1]
            kindt, doc, item = f'结算单（{btype(x["tc"])}）', x['itxt'], x['plate']
            memo, delta = TR(x['model'] + ' ' + x['cust']), N(x['amt'])
        elif src == 2:
            y = en.ys[i - 1]
            g = y['row'].get
            kindt, doc, item, memo, delta = '登记应收' if y['ki'] == 1 else '登记应付', gen(g('doc')), gen(g('ref')), gen(g('memo')), y['hamt']
        elif src == 3:
            b_ = en.bl[i - 1]
            g = b_['row'].get
            kindt, doc, item, memo, delta = BL_KINDS[max(1, b_['ki']) - 1], gen(g('doc')), gen(g('item')), '', -b_['ap']
        else:
            z = en.zj[i - 1]
            g = z['row'].get
            kindt = ('收款' if z['eff'] == T['收款'] else '付款') + (f'（含优惠 {t2(z["dsc"])}）' if z['dsc'] != 0 else '')
            doc, item, memo, delta = '', gen(g('ref')), gen(g('memo')) + '（' + gen(g('acct')) + '）', -z['hn']
        J = sign * delta
        bal = xround(bal + J, 2)
        inc = J if J > 0 else ''
        dec = -J if J < 0 else ''
        sinc += J if J > 0 else 0
        sdec += -J if J < 0 else 0
        for j, (k2, e) in enumerate((('date', key // 100000), ('kind', kindt), ('doc', doc), ('item', item), ('memo', memo), ('inc', inc),
                                     ('dec', dec), ('bal', bal))):
            c.eq(f'{who} {k} {k2}', ws.cell(rr, 1 + j).value, e)
    for k in range(len(rows) + 1, len(rows) + 3):
        if k > RB.N_STMT:
            break
        c.eq(f'{who} {k} 空', ws.cell(r0 + k - 1, 1).value, '')
    c.eq(f'{who} 期初', ws[f'B{x0}'].value, before)
    c.eq(f'{who} 增加', ws[f'D{x0}'].value, sinc)
    c.eq(f'{who} 减少', ws[f'F{x0}'].value, sdec)
    c.eq(f'{who} 期末', ws[f'H{x0}'].value, after)
    neg = ('（他欠我们的是负数：预收）' if kind == 'kd' else '（我们欠他的是负数：预付）') if after < 0 else ''
    c.eq(f'{who} 大写', ws.cell(x0 + 1, 2).value, neg + cn_upper(abs(after)))
    chk = abs(before + sinc - sdec - after) > 0.005
    c.eq(f'{who} 只列了', ws.cell(x0 + 1, 7).value, f'明细只列了前 {RB.N_STMT} 行' if chk else '')


def stmt_kd(c, wb, en, rp):
    _stmt(c, wb, en, rp, 'kd')


def stmt_gd(c, wb, en, rp):
    _stmt(c, wb, en, rp, 'gd')


# ===================================================================== 保险管理费
def gl(c, wb, en, rp):
    ws = wb[RB.GL]
    yrm = set(range(rp.ystart, rp.mo + 1))
    items = [rp.wl[i - 1] for i in rp.ins]

    def body1(k, w):
        u = w['k']
        if k == 'name':
            return gen(w['d']['name'])
        if k == 'rate':
            return w['d']['mrate']
        if k in ('mY', 'mE'):
            return w[k]
        g = {'ay': 'A', 'iy': 'I', 'py': 'P', 'ty': 'T', 'am': 'A', 'pm': 'P'}[k]
        return rp.gls(g, u=u, months=yrm if k.endswith('y') else {rp.cur})
    table(c, ws, '保险管理费①', RC.GL1_COLS, 6, 5, items, body1, n_max=RB.N_INS)
    x = 6 + RB.N_INS + 1
    tots = [0] * 4
    for m in range(1, 13):
        rr = x + 1 + m
        mi = rp.ybase + m
        for j, h in enumerate(('A', 'I', 'P', 'T', 'L')):
            e = rp.gls(h, months={mi}) if 1 <= mi <= rp.mo else ''
            c.eq(f'保险管理费② {m}月 {h}', ws.cell(rr, 2 + j).value, e)
            if j < 4 and e != '':
                tots[j] += e
    for j in range(4):
        c.eq(f'保险管理费② 全年 {j}', ws.cell(x + 14, 2 + j).value, tots[j])
    y = x + 14 + 2
    for g in ('A', 'P'):
        for k in range(1, RB.N_INS + 1):
            rr = y + 1 + k
            if k > len(rp.ins):
                if k <= len(rp.ins) + 2:
                    c.eq(f'保险管理费{g} {k} 空', ws.cell(rr, 1).value, '')
                continue
            u = rp.ins[k - 1]
            c.eq(f'保险管理费{g} {k} 名称', ws.cell(rr, 1).value, gen(en.dw[u - 1]['name']))
            tot = 0
            for m in range(1, 13):
                mi = rp.ybase + m
                e = rp.gls(g, u=u, months={mi}) if 1 <= mi <= rp.mo else ''
                tot += e if e != '' else 0
                c.eq(f'保险管理费{g} {k} {m}月', ws.cell(rr, 1 + m).value, e)
            c.eq(f'保险管理费{g} {k} 全年', ws.cell(rr, 14).value, tot)
        y = y + 2 + RB.N_INS + 1


# ===================================================================== 员工提成
def tc(c, wb, en, rp):
    ws = wb[RB.TC]
    c.eq('员工提成 D3', ws['D3'].value, '这个人不在员工表' if rp.tc_e < 0 else ('空着＝全部员工' if rp.tc_e == 0 else ''))
    cur = rp.cur
    R = RB.ROWS['tc']
    items = [(i, en.yg[i - 1]) for i in rp.yg_tcc]

    def body1(k, it):
        i, y = it
        js = en.js
        gross = sum(x['c1'] for x in js if x['e1'] == i and x['pm'] == cur) + sum(x['c2'] for x in js if x['e2'] == i and x['pm'] == cur)
        ded = sum(z['dza'] for z in en.zj if z['e'] == i and z['mi'] == cur) + sum(q['dza'] for q in en.ys if q['e'] == i and q['mi'] == cur)
        gz = sum(N(g['val']['perf']) for g in en.gz if g['e'] == i and g['mi'] == cur and g['ok'])
        return {'name': gen(y['name']), 'n': sum(1 for x in js if x['e1'] == i and x['pm'] == cur) + sum(1 for x in js if x['e2'] == i and x['pm'] == cur),
                'base': sum(x['bsh'] for x in js if x['e1'] == i and x['pm'] == cur) + sum(x['bsh'] for x in js if x['e2'] == i and x['pm'] == cur),
                'gross': gross, 'ded': ded, 'net': xround(gross - ded, 2), 'gz': gz, 'diff': xround(gz - (gross - ded), 2)}[k]
    table(c, ws, '员工提成①', RC.TC1_COLS, R['r1'], R['r1'] - 1, items, body1, n_max=RC.N_EMP)
    r2 = R['r2']
    for k, (i, y) in enumerate(items[:RC.N_EMP], 1):
        rr = r2 + k - 1
        c.eq(f'员工提成② {k} 名称', ws.cell(rr, 1).value, gen(y['name']))
        tot = 0
        for m in range(1, 13):
            mi = rp.ybase + m
            if 1 <= mi <= rp.mo:
                e = xround(sum(x['c1'] for x in en.js if x['e1'] == i and x['pm'] == mi) + sum(x['c2'] for x in en.js if x['e2'] == i and x['pm'] == mi)
                           - sum(z['dza'] for z in en.zj if z['e'] == i and z['mi'] == mi)
                           - sum(q['dza'] for q in en.ys if q['e'] == i and q['mi'] == mi), 2)
                tot += e
            else:
                e = ''
            c.eq(f'员工提成② {k} {m}月', ws.cell(rr, 1 + m).value, e)
        c.eq(f'员工提成② {k} 全年', ws.cell(rr, 14).value, tot)
    sel = rp.tc_e

    def body3(k, x):
        if k == 'payer':
            return name_of(en, max(1, x['pa']))
        if k == 'btype':
            return btype(x['tc'])
        if k == 'comm':
            return ((x['c1'] if x['e1'] == sel else 0) + (x['c2'] if x['e2'] == sel else 0)) if sel > 0 else x['c1'] + x['c2']
        if k == 'rd':
            return x['rd']
        return x[k]
    table(c, ws, '员工提成③', RC.TC3_COLS, R['r3'], R['r3'] - 1, rp.js_tlc, body3, n_max=RB.N_TLIST)
    body4 = lambda k, z: {'du': z['du'], 'emp': gen(z['row'].get('emp')), 'cat': gen(z['row'].get('cat')), 'ref': gen(z['row'].get('ref')),
                          'memo': gen(z['row'].get('memo')), 'dza': z['dza']}[k]
    table(c, ws, '员工提成④', RC.TC4_COLS, R['r4'], R['r4'] - 1, rp.zj_tdc, body4, n_max=RC.N_TDL)
    body5 = lambda k, q: {'du': q['du'], 'emp': gen(en.yg[max(1, q['e']) - 1]['name']), 'cat': gen(en.cats[max(1, q['cat_i']) - 1]['name']),
                          'ref': gen(q['row'].get('ref')), 'memo': gen(q['row'].get('memo')), 'dza': q['dza']}[k]
    table(c, ws, '员工提成⑤', RC.TC4_COLS, R['r5'], R['r5'] - 1, rp.ys_tdc, body5, n_max=RC.N_TDL)


# ===================================================================== 工资汇总
def gzh(c, wb, en, rp):
    ws = wb[RB.GZH]
    tots = [0] * 4
    for m in range(1, 13):
        rr = 4 + m
        mi = rp.ybase + m
        inr = 1 <= mi <= rp.mo
        vals = [rp.md[mi]['lab1'], rp.md[mi]['lab2'], rp.md[mi]['lab1'] + rp.md[mi]['lab2'],
                sum(z['wg'] for z in en.zj if z['mi'] == mi)] if inr else [''] * 4
        for j, e in enumerate(vals):
            c.eq(f'工资汇总① {m}月 {j}', ws.cell(rr, 2 + j).value, e)
            tots[j] += e if e != '' else 0
    for j in range(4):
        c.eq(f'工资汇总① 全年 {j}', ws.cell(17, 2 + j).value, tots[j])
    R = RB.ROWS['gzh']
    up = lambda mi: 1 <= mi <= rp.mo
    items = [(i, en.yg[i - 1]) for i in rp.yg_cum]

    def body2(k, it):
        i, y = it
        net = sum(N(g['net']) for g in en.gz if g['e'] == i and g['ok'] and up(g['mi']))
        paid = sum(z['wg'] for z in en.zj if z['e'] == i and up(z['mi']))
        return {'name': gen(y['name']), 'w0': y['w0'], 'net': net, 'paid': paid, 'owe': xround(y['w0'] + net - paid, 2)}[k]
    table(c, ws, '工资汇总②', RC.GZ2_COLS, R['r2'], R['r2'] - 1, items, body2, n_max=RC.N_EMP)
    z = R['z']
    C_ = sum(g['n']['ssp'] + g['n']['tax'] + g['n']['ssc'] for g in en.gz if g['ok'] and up(g['mi']))
    D_ = sum(x['wg'] for x in en.zj if x['e'] <= 0 and up(x['mi']))
    c.eq('工资汇总 社保个税 C', ws[f'C{z}'].value, C_)
    c.eq('工资汇总 社保个税 D', ws[f'D{z}'].value, D_)
    c.eq('工资汇总 社保个税 E', ws[f'E{z}'].value, xround(C_ - D_, 2))
    c.eq('工资汇总 合计＝资产负债表', ws[f'E{z + 1}'].value, rp.bs(rp.mo)['wage'] if True else 0)

    def body3(k, g):
        Y = en.yg[max(1, g['e']) - 1]
        if k == 'name':
            return gen(Y['name'])
        if k == 'post':
            return gen(Y['post'])
        if k == 'to':
            return WAGE_TO[max(1, g['to_i']) - 1]
        if k in ('gross', 'net', 'cost'):
            return g[k]
        return g['n'][k]
    table(c, ws, '工资汇总③', RC.GZ1_COLS, R['r3'], R['r3'] - 1, rp.gz_mc, body3, n_max=RC.N_GZL)


# ===================================================================== 发票跟踪
def fp(c, wb, en, rp):
    ws = wb[RB.FP]
    u = rp.fp_u
    c.eq('发票跟踪 D3', ws['D3'].value, '单位不在往来单位表' if u <= 0 else f'现在看：{name_of(en, u)}')
    up = lambda mi: 1 <= mi <= rp.mo

    def lr_(i):
        v = [z['du'] for z in en.zj if z['pur'] == i and z['eff'] == T['收款'] and up(z['mi'])]
        return max(v) if v else ''

    def li_(i, rows):
        v = [f['date_u'] for f in rows if f['party_i'] == i and f['use'] == 1 and f['mi'] <= rp.mo]
        return max(v) if v else ''

    def body1(k, w):
        d = w['d']
        if k == 'name':
            return gen(d['name'])
        if k == 'type':
            return DW_TYPES[max(1, d['ti']) - 1]
        if k == 'inv':
            return '要' if d['inv_i'] == 1 else '不要'
        if k == 'iv0':
            return d['iv0']
        if k == 'lr':
            return lr_(w['k'])
        if k == 'li':
            return li_(w['k'], en.xf)
        return w[k]
    R = RB.ROWS['fp']
    table(c, ws, '发票跟踪①', RD.FP1_COLS, R['r1'], R['r1'] - 1, [rp.wl[i - 1] for i in rp.xlc], body1, n_max=RB.N_FPU)
    body2 = lambda k, w: li_(w['k'], en.jf) if k == 'li' else body1(k, w)
    table(c, ws, '发票跟踪②', RD.FP2_COLS, R['r2'], R['r2'] - 1, [rp.wl[i - 1] for i in rp.jlc], body2, n_max=RB.N_FPU)
    y = R['r3'] - 3
    if u > 0:
        tagged = sum(z['rcv'] for z in en.zj if z['pur'] == u and z['tg'] == 1 and up(z['mi']))
        pool = max(0, xround(rp.wl[u - 1]['xivE'] - tagged - en.dw[u - 1]['iv0'], 2))
    else:
        pool = 0
    c.eq('发票跟踪 票池', ws[f'Q{y}'].value, pool)

    def done(z):
        return z['rcv'] if z['tg'] == 1 else min(z['rcv'], max(0, pool - z['rpre']))

    def body3(k, z):
        g = z['row'].get
        if k in ('ref', 'memo', 'acct', 'ino'):
            return gen(g(k))
        if k == 'done':
            return done(z)
        if k == 'left':
            return xround(z['rcv'] - done(z), 2)
        if k == 'state':
            return ('发票号码没找到' if gen(g('ino')) != '' and z['tg'] == 0 else '已开票' if z['rcv'] - done(z) <= 0.005 else
                    '开了一部分' if done(z) > 0.005 else '还没开票')
        return z[k]
    table(c, ws, '发票跟踪③', RD.FP3_COLS, R['r3'], R['r3'] - 1, rp.zj_rl, body3, n_max=RB.N_RLIST)
    body4 = lambda k, f: f['no'][1:] if k == 'no' else f[k]
    table(c, ws, '发票跟踪④', RD.FP4_COLS, R['r4'], R['r4'] - 1, rp.xf_ilc, body4, n_max=RB.N_RLIST)


# ===================================================================== 费用明细
def fym(c, wb, en, rp):
    ws = wb[RB.FYM]
    r0 = RB.ROWS['fym']
    cur = rp.cur
    val = lambda i, f: (sum(z['pl'] for z in en.zj if z['cat_i'] == i and f(z['mi'])) +
                        sum(y['hamt'] for y in en.ys if y['cat_i'] == i and f(y['mi'])))
    tots = {}
    from openpyxl.utils import get_column_letter as CL
    for k, i in enumerate(rp.lb_pcum, 1):
        rr = r0 + k - 1
        x = en.cats[i - 1]
        vals = {'A': gen(x['name']), 'B': PL_ITEMS[max(1, x['plc']) - 1], 'C': val(i, lambda mi: mi == cur),
                'D': val(i, lambda mi: rp.ystart <= mi <= rp.mo)}
        for m in range(1, 13):
            mi = rp.ybase + m
            vals[CL(4 + m)] = '' if (mi > rp.mo or mi < 1) else val(i, lambda q, mi=mi: q == mi)
        for col_, e in vals.items():
            c.eq(f'费用明细 {k} {col_}', ws[f'{col_}{rr}'].value, e)
            if col_ not in ('A', 'B'):
                tots[col_] = tots.get(col_, 0) + (e if e != '' else 0)
    c.eq('费用明细 完', ws[f'A{r0 + len(rp.lb_pcum)}'].value, '')
    for col_, e in tots.items():
        c.eq(f'费用明细 合计 {col_}', ws[f'{col_}5'].value, e)


# ===================================================================== 资金汇总
def zjh(c, wb, en, rp):
    ws = wb[RB.ZJH]
    accs = [rp.zh[k - 1] for k in rp.ac]
    body = lambda k, h: (ACC_TYPES[max(1, h['a']['t']) - 1] if k == 'type' else gen(h['a']['name']) if k == 'name' else h[k])
    table(c, ws, '资金汇总', RC.ZH_COLS, 6, 5, accs, body, n_max=N_ACC)
    x = RB.ROWS['zjh']['x']
    tots = [0] * 12
    for k, h in enumerate(accs, 1):
        rr = x + 1 + k
        c.eq(f'资金汇总 月末 {k} 名称', ws.cell(rr, 1).value, gen(h['a']['name']))
        for m in range(1, 13):
            e = '' if rp.ybase + m < 1 else h[f'b{m}']
            c.eq(f'资金汇总 月末 {k} {m}月', ws.cell(rr, 1 + m).value, e)
            tots[m - 1] += e if isinstance(e, (int, float)) else 0
    tr_ = x + 2 + N_ACC
    for m in range(1, 13):
        mi = rp.ybase + m
        c.eq(f'资金汇总 月末 合计 {m}月', ws.cell(tr_, 1 + m).value, '' if (mi > rp.mo or mi < 1) else tots[m - 1])


# ===================================================================== 配件库存
def kcb(c, wb, en, rp):
    ws = wb[RB.KCB]
    zj, ys, bl, js = en.zj, en.ys, en.bl, en.js

    def inv_at(t):
        up = lambda mi: 1 <= mi <= t
        return (en.qcsum(1) + sum(z['pj'] for z in zj if up(z['mi'])) + sum(y['pj'] for y in ys if up(y['mi']))
                + sum(b['inv'] for b in bl if up(b['mi'])) - sum(N(x['cost']) for x in js if up(x['mi'])))
    tots = {}
    ks = {}
    for m in range(1, 13):
        rr = 4 + m
        mi = rp.ybase + m
        if not (1 <= mi <= rp.mo):
            for col_ in 'BCDEFGHIJK':
                c.eq(f'配件库存 {m}月 {col_}', ws[f'{col_}{rr}'].value, '')
            continue
        blk = lambda kind: sum(b['inv'] for b in bl if b['ki'] == kind and b['mi'] == mi)
        vals = dict(B=xround(inv_at(mi - 1), 2), C=sum(z['pj'] for z in zj if z['mi'] == mi), D=sum(y['pj'] for y in ys if y['mi'] == mi),
                    E=blk(1), F=sum(N(x['cost']) for x in js if x['mi'] == mi), G=-blk(2), H=blk(3), I=-blk(4), J=blk(5))
        vals['K'] = xround(vals['B'] + vals['C'] + vals['D'] + vals['E'] - vals['F'] - vals['G'] + vals['H'] - vals['I'] + vals['J'], 2)
        ks[m] = vals['K']
        for col_, e in vals.items():
            c.eq(f'配件库存 {m}月 {col_}', ws[f'{col_}{rr}'].value, e)
            if col_ in 'CDEFGHIJ':
                tots[col_] = tots.get(col_, 0) + e
    for col_, e in tots.items():
        c.eq(f'配件库存 全年 {col_}', ws[f'{col_}17'].value, e)
    if rp.mo < 1:
        e = 0
    else:
        idx = max(1, min(12, rp.mo - rp.ybase))
        e = xround(N(ks.get(idx, '')) - rp.bs(rp.mo)['inv'], 2)
    c.eq('配件库存 核对', ws['K19'].value, e)
