"""Compare the recalculated merged book (entry + report sheets) with tmodel.Model (entry) and tmodel_r.RModel (report), cell by cell."""
import datetime as dt
import re
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from layout import *
from tmodel import T, N, num, xround, serial, is_red
import rbase as RB
from rbase import HOME, LR, SZ, SZN, ZCB, ZJH, WLG, DZ, FPG, FYM, ZJB, JXC, XSFX, SCB, PJB
from r_ledger import NCH
import r_report_a as RA


def cn_int(n):
    t = ' 壹贰叁肆伍陆柒捌玖'
    unit = {1: '仟', 2: '佰', 3: '拾', 4: '亿' if n >= 100000000 else '', 5: '仟', 6: '佰', 7: '拾',
            8: '万' if (n // 10000) % 10000 > 0 else '', 9: '仟', 10: '佰', 11: '拾'}
    raw = ''
    for k in range(1, 13):
        dg = (n % 10 ** (13 - k)) // 10 ** (12 - k)
        raw += t[dg] + unit.get(k, '')
    s1 = raw.replace(' 仟', ' ').replace(' 佰', ' ').replace(' 拾', ' ')
    s1 = ' '.join(w for w in s1.split(' ') if w)
    return s1.replace(' 亿', '亿').replace(' 万', '万').replace(' ', '零')


def cn_upper(x):
    c = int(xround(abs(x) * 100, 0))
    if c == 0:
        return '零元整'
    yuan, jiao, fen = c // 100, (c % 100) // 10, c % 10
    D = '零壹贰叁肆伍陆柒捌玖'
    s = ('负' if x < 0 else '') + (cn_int(yuan) + '元' if yuan > 0 else '')
    if c % 100 == 0:
        return s + '整'
    s += (D[jiao] + '角') if jiao > 0 else ('零' if yuan > 0 else '')
    s += (D[fen] + '分') if fen > 0 else '整'
    return s


def norm(v):
    if v is None:
        return ''
    if isinstance(v, bool):
        return int(v)
    if isinstance(v, dt.datetime):
        if v.hour == 0 and v.minute == 0 and v.second == 0:
            return serial(v.date())
        return serial(v.date()) + (v.hour * 3600 + v.minute * 60 + v.second) / 86400
    if isinstance(v, dt.date):
        return serial(v)
    if isinstance(v, dt.time):
        return (v.hour * 3600 + v.minute * 60 + v.second) / 86400
    return v


class Cmp:
    def __init__(self, wb, tag=''):
        self.wb = wb
        self.n = 0
        self.bad = []
        self.tag = tag

    def get(self, sheet, cell):
        return norm(self.wb[sheet][cell].value)

    def eq(self, sheet, cell, exp, label='', tol=0.006):
        self.n += 1
        got = self.get(sheet, cell)
        e = norm(exp)
        if isinstance(e, (int, float)) and not isinstance(e, bool):
            if isinstance(got, (int, float)) and abs(got - e) <= max(tol, abs(e) * 1e-9):
                return True
        elif got == ('' if e is None else e):
            return True
        self.bad.append((self.tag, sheet, cell, label, got, e))
        return False

    def report(self, limit=40):
        print(f'{self.tag}: {self.n} checks, {len(self.bad)} bad', flush=True)
        for b in self.bad[:limit]:
            print('   ', b, flush=True)


def ncell(name, i):
    """(sheet, cell) of the i-th row (1-based) of a defined name of the report book"""
    ref = RB.NAMES[name]
    m = re.match(r"'(.+)'!\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)", ref)
    sh, c, r0 = m.group(1), m.group(2), int(m.group(3))
    return sh, f'{c}{r0 + i - 1}'


def blank(cond, v):
    return '' if cond else v


# ===================================================================== entry book
def entry(C, M):
    tables = {'zj': ZJ_T, 'fy': FY_T, 'tz': TZ_T, 'fp': FP_T, 'qc': QC_T}
    if HAS_FA:
        tables['zc'] = ZC_T
    if HAS_INV:
        tables.update(cg=CG_T, xs=XS_T, kt=KT_T)
    if HAS_PROD:
        tables['sc'] = SC_T
    if HAS_SVC:
        tables['sv'] = SV_T
    if HAS_STORE:
        tables['st'] = ST_T
    dshow = lambda d: serial(d) if d else 0
    for key, t in tables.items():
        rows = M.rows[key]
        for i, r in enumerate(rows):
            x = t.r0 + i
            g = lambda k: f'{t.c[k]}{x}'
            lab = f'{key}{i + 1}'
            C.eq(t.sheet, g('tip'), r['tip'], lab + ' tip')
            for k in t.hid:
                if k in ('err',):
                    C.eq(t.sheet, g(k), r['err'], lab + ' err')
                    continue
                if k in ('prow', 'pprow', 'first', 'cfirst', 'nfirst', 'ck', 'nk', 'li', 'lfi', 'lti') and k not in r:
                    continue
                if k not in r:
                    continue
                v = r[k]
                if k in ('du', 'ddu'):
                    v = dshow(v)
                elif k == 'pbal':
                    v = r['pbal']
                C.eq(t.sheet, g(k), v, f'{lab} {k}')
            # visible automatic / default cells
            if key == 'zj':
                C.eq(t.sheet, g('bal'), r['bal'], lab + ' bal')
                C.eq(t.sheet, g('cat'), T(r['cat']) if not isinstance(r['cat'], str) else r['cat'], lab + ' cat')
                C.eq(t.sheet, g('bmon'), r['bmon'] if r['bmon'] != '' else '', lab + ' bmon')
                if MULTI:
                    C.eq(t.sheet, g('bco'), r['bco'], lab + ' bco')
            if key == 'fy':
                C.eq(t.sheet, g('bmon'), r['bmon'], lab + ' bmon')
                C.eq(t.sheet, g('n'), r['n'], lab + ' n')
            if key == 'fp':
                C.eq(t.sheet, g('tot'), r['tot'], lab + ' tot')
            if key == 'zc':
                for k in ('rate', 'months', 'acc0'):
                    C.eq(t.sheet, g(k), r[k], f'{lab} {k}')
            if key in ('cg', 'xs'):
                for k in ('iname', 'ispec', 'iunit', 'price', 'amt', 'inv', 'loc'):
                    C.eq(t.sheet, g(k), r[k], f'{lab} {k}')
                if key == 'xs':
                    C.eq(t.sheet, g('ch'), r['ch'], f'{lab} ch')
                if key == 'cg' and WEIGH and 'qty' in r:
                    C.eq(t.sheet, g('qty'), r['qty'], f'{lab} qty')
            if key == 'kt':
                C.eq(t.sheet, g('iname'), r['iname'], lab + ' iname')
            if key == 'sc':
                for k in ('iname', 'iunit', 'loc', 'coef'):
                    C.eq(t.sheet, g(k), r[k], f'{lab} {k}')
            if key == 'sv':
                for k in ('ch', 'amt', 'inv') + (('qty', 'price') if HAS_STORE else ()):
                    C.eq(t.sheet, g(k), r[k], f'{lab} {k}')
            if key == 'st':
                C.eq(t.sheet, g('sloc'), r['sloc'], f'{lab} sloc')
            if MULTI and 'co' in t.c and key != 'zj':
                pass
        # the rows right under the data stay empty
        for i in range(len(rows), min(len(rows) + 3, t.n)):
            x = t.r0 + i
            C.eq(t.sheet, f'{t.c["tip"]}{x}', '', f'{key}{i + 1} empty tip')
            C.eq(t.sheet, f'{t.c["err"]}{x}', 0, f'{key}{i + 1} empty err')
            if key == 'zj':
                C.eq(t.sheet, f'{t.c["bal"]}{x}', '', f'{key}{i + 1} empty bal')
                C.eq(t.sheet, f'{t.c["cat"]}{x}', '', f'{key}{i + 1} empty cat')
    # 项目
    if HAS_PROJ:
        t = PJ_T
        for i, p in enumerate(M.pj):
            if i >= len(M.b.get('projects', [])) + 2:
                break
            x = t.r0 + i
            g = lambda k: f'{t.c[k]}{x}'
            C.eq(PJ, g('tip'), p['tip'], f'pj{i + 1} tip')
            C.eq(PJ, g('ch'), p['ch'], f'pj{i + 1} ch')
            for k in ('cfirst', 'nfirst', 'ck', 'nk', 'ok', 'ui', 'chi', 'dm', 'rev', 'c0u', 'r0u', 'bci', 'err'):
                C.eq(PJ, g(k), p[k], f'pj{i + 1} {k}')
            C.eq(PJ, g('ddu'), dshow(p['ddu']), f'pj{i + 1} ddu')
    # 往来单位
    t = DW_T
    for i, u in enumerate(M.unit):
        x = t.r0 + i
        g = lambda k: f'{t.c[k]}{x}'
        if i >= len(M.b['units']) + 2:
            break
        C.eq(DW, g('tip'), u['tip'], f'dw{i + 1} tip')
        for k in ('first', 'ok', 'tc', 'termu', 'invu', 'h0', 'o0') + (('chi',) if HAS_CH else ()):
            C.eq(DW, g(k), u[k], f'dw{i + 1} {k}')
        C.eq(DW, g('err'), 1 if is_red(u['tip']) else 0, f'dw{i + 1} err')
    if HAS_INV:
        t = SP_T
        for i, it in enumerate(M.item):
            if i >= len(M.b['items']) + 2:
                break
            x = t.r0 + i
            g = lambda k: f'{t.c[k]}{x}'
            C.eq(SP, g('tip'), it['tip'], f'sp{i + 1} tip')
            C.eq(SP, g('ok'), it['ok'], f'sp{i + 1} ok')
            C.eq(SP, g('ck'), it['ck'], f'sp{i + 1} ck')
            C.eq(SP, g('nk'), it['nk'], f'sp{i + 1} nk')
            C.eq(SP, g('q0'), it['q0'], f'sp{i + 1} q0')
            for k in ('kc', 'cls', 'cfu'):
                C.eq(SP, g(k), it[k], f'sp{i + 1} {k}')
            C.eq(SP, g('err'), 1 if is_red(it['tip']) else 0, f'sp{i + 1} err')
    # 基础资料
    for i, a in enumerate(M.acc):
        x = JC0 + i
        C.eq(JC, f'{JC_ACC["tip"]}{x}', a['tip'], f'acc{i + 1} tip')
        for k, hk in (('ok', 'acc_ok'), ('type', 'acc_type'), ('co', 'acc_co'), ('first', 'acc_first')):
            C.eq(JC, f'{JC_H[hk]}{x}', a[k], f'acc{i + 1} {k}')
    for i, c in enumerate(M.cat):
        x = JC0 + i
        C.eq(JC, f'{JC_CAT["tip"]}{x}', c['tip'], f'cat{i + 1} tip')
        for k, hk in (('ok', 'cat_ok'), ('type', 'cat_type'), ('pl', 'cat_pl')):
            C.eq(JC, f'{JC_H[hk]}{x}', c[k], f'cat{i + 1} {k}')
    hv = JC_H['set_val']
    vals = {'开账日': serial(M.open), '帐套名称': M.name, '默认账期': M.term, '最后记录日': serial(M.last_date),
            '零售客户序': M.retail, '默认入库位置': M.loc_buy, '散户序': M.supp, '领料位置': M.loc_mat, '产出位置': M.loc_out}
    for i, k in enumerate(SET_HELP):
        C.eq(JC, f'{hv}{JC0 + i}', vals[k], 'set ' + k)
    from e_core import DEF_CATS
    base = JC0 + len(SET_HELP) + 1
    for j, (name_, t_) in enumerate(DEF_CATS):
        C.eq(JC, f'{hv}{base + j}', M.def_cat[t_], name_)
    C.eq(JC, f'A{max(SET.values()) + 1}', M.set_tip, 'set tip')
    import tview_x
    tview_x.entry_x(C, M)


# ===================================================================== report: hidden 底稿
def hidden(C, Rm):
    M = Rm.m
    if HAS_INV:
        for i in range(1, SP_T.n + 1):
            if not M.item[i - 1]['ok'] and i > len(M.b['items']) + 1:
                continue
            for mo in range(1, N_MON + 1):
                d = Rm.chd[(i, mo)]
                k = (i - 1) * N_MON + mo
                for key in ('act', 'oq', 'ov', 'iq', 'iv', 'fq', 'avg', 'xq', 'cq', 'cv'):
                    C.eq(*ncell(f'chd_{key}', k), d[key], f'chd {i}/{mo} {key}', tol=0.0001 if key == 'avg' else 0.006)
    if HAS_PROD:
        from r_ledger import SCD_COLS
        for i in range(1, SP_T.n + 1):
            if not M.item[i - 1]['ok'] and i > len(M.b['items']) + 1:
                continue
            for mo in range(1, N_MON + 1):
                d = Rm.chm[(i, mo)]
                k = (i - 1) * N_MON + mo
                for key in ('act', 'oq', 'ov', 'iq', 'iv', 'fq', 'avg', 'xq', 'cq', 'cv'):
                    C.eq(*ncell(f'chm_{key}', k), d[key], f'chm {i}/{mo} {key}', tol=0.0001 if key == 'avg' else 0.006)
        for mo in range(1, N_MON + 1):
            for key in SCD_COLS:
                C.eq(*ncell(f'scd_{key}', mo), Rm.scd[mo][key], f'scd {mo} {key}', tol=0.0001 if key == 'unit' else 0.006)
        for i, r in enumerate(M.rows['sc'], 1):
            for key in ('sq', 'ikm', 'mv', 'wq', 'pkm', 'pq', 'pv'):
                C.eq(*ncell(f'scm_{key}', i), r[key], f'scm {i} {key}')
    from r_ledger import YD
    for mo in range(1, N_MON + 1):
        for k, h, fn in YD:
            C.eq(*ncell(f'ydd_{k}', mo), Rm.ydd[mo][k], f'ydd {mo} {k}')
    for c, d in enumerate(Rm.lbd, 1):
        if c > len(M.b['categories']) + 2:
            break
        for k, v in d.items():
            if k in ('name',):
                C.eq(*ncell('lbd_name', c), v, f'lbd {c} name')
                continue
            C.eq(*ncell(f'lbd_{k}', c), v, f'lbd {c} {k}')
    for j, d in enumerate(Rm.wld, 1):
        if j > len(M.b['units']) + 2:
            break
        for k, v in d.items():
            C.eq(*ncell(f'wld_{k}', j), v, f'wld {j} {k}')
    for j, d in enumerate(Rm.zhd, 1):
        for k, v in d.items():
            C.eq(*ncell(f'zhd_{k}', j), v, f'zhd {j} {k}')
    # mirror extras that carry the postings
    R = M.rows
    for i, r in enumerate(R['zj'], 1):
        for k in ('k2', 'e2', 'c2', 'iv') + (('pj', 'pjr', 'pr') if HAS_PROJ else ()):
            C.eq(*ncell(f'zjm_{k}', i), r[k], f'zjm {i} {k}')
    for i, r in enumerate(R['fy'], 1):
        C.eq(*ncell('fym_iv', i), r['iv'], f'fym {i} iv')
    if HAS_PROJ:
        for i, r in enumerate(R['fy'], 1):
            for k in ('pj', 'pr'):
                C.eq(*ncell(f'fym_{k}', i), r[k], f'fym {i} {k}')
        for key, mp in (('cg', 'cgm'), ('kt', 'ktm')) if HAS_INV else ():
            for i, r in enumerate(R[key], 1):
                for k in ('pj', 'pr'):
                    C.eq(*ncell(f'{mp}_{k}', i), r[k], f'{mp} {i} {k}')
        for i, p in enumerate(M.pj, 1):
            if i > len(M.b.get('projects', [])) + 2:
                break
            for k in ('rv', 'invp'):
                C.eq(*ncell(f'pjm_{k}', i), p[k], f'pjm {i} {k}')
        for i, d in enumerate(Rm.pjd, 1):
            if i > len(M.b.get('projects', [])) + 2:
                break
            for k, v in d.items():
                C.eq(*ncell(f'pjd_{k}', i), v, f'pjd {i} {k}')
    if HAS_SVC:
        for i, r in enumerate(R['sv'], 1):
            C.eq(*ncell('svm_sa', i), r['sa'], f'svm {i} sa')
    if HAS_INV:
        for i, r in enumerate(R['xs'], 1):
            C.eq(*ncell('xsm_cost', i), r['cost'], f'xsm {i} cost')
        for i, r in enumerate(R['kt'], 1):
            C.eq(*ncell('ktm_kval', i), r['kval'], f'ktm {i} kval')


# ===================================================================== report: visible sheets
def lr(C, Rm):
    rows = RB.ROWS['lr']
    cols = ['B', 'C'] + [CL(3 + i) for i in range(1, 13)]
    val = lambda key, j: Rm.ydm(key, Rm.cur) if j == 0 else (Rm.ydy(key) if j == 1 else Rm.ydm(key, Rm.ym(j - 1)))
    chs = Rm.m.ch
    for key, label, kind in RA.pl_lines():
        x = rows[key]
        for j, c_ in enumerate(cols):
            if kind == 'ch':
                k = label
                nm_ = chs[k - 1] if k - 1 < len(chs) else None
                C.eq(LR, f'A{x}', '' if not nm_ else '  ' + nm_, f'lr A{x}') if j == 0 else None
                C.eq(LR, f'{c_}{x}', '' if not nm_ else val(f'rev{k}', j), f'lr {key} {c_}')
            elif key == 'revx':
                C.eq(LR, f'{c_}{x}', val('revall', j) - sum(val(f'rev{k}', j) for k in range(1, NCH + 1)), f'lr revx {c_}')
            elif kind == 'pct':
                rv, gr = val('rev', j), val('gross', j)
                C.eq(LR, f'{c_}{x}', '' if abs(rv) < 0.005 else gr / rv, f'lr pct {c_}', tol=1e-6)
            else:
                C.eq(LR, f'{c_}{x}', val(key, j), f'lr {key} {c_}')
    x = rows['win']
    for j, c_ in enumerate(cols):
        npv = val('np', j)
        C.eq(LR, f'{c_}{x}', '赚了' if npv > 0.005 else ('亏了' if npv < -0.005 else '持平'), f'lr win {c_}')


def _zj(Rm):
    return [r for r in Rm.m.rows['zj'] if r['ok']]


def _sk(Rm, months):
    return sum(r['v'] for r in _zj(Rm) if r['ct'] == T_SK and r['mi'] in months and Rm.co_ok(r['co']))


def _unclass(Rm, months, sign=0):
    out = 0
    for r in _zj(Rm):
        if r['mi'] in months and Rm.co_ok(r['co']) and (r['ci'] <= 0 or (r['ct'] == T_NZ and r['pe'] == 0)):
            if sign == 0 or (sign > 0 and r['v'] > 0) or (sign < 0 and r['v'] < 0):
                out += r['v']
    return out


def sz(C, Rm):
    rows = RB.ROWS['sz']
    s = lambda key, c_: f'{c_}{rows[key]}'
    mo = Rm.month
    D = lambda i: sum(d[f'D{i}'] for d in Rm.wld)
    year = set(range(Rm.ys, Rm.E + 1))
    C.eq(SZ, s('sale_m', 'C'), Rm.ydm('rev', Rm.cur), 'sale_m')
    C.eq(SZ, s('sale_m', 'D'), Rm.ydy('rev'), 'sale_m D')
    C.eq(SZ, s('sale_b', 'C'), Rm.ydy('rev') - Rm.ydm('rev', Rm.cur), 'sale_b')
    C.eq(SZ, s('sale_y', 'C'), Rm.ydy('rev'), 'sale_y')
    new_m = _sk(Rm, {Rm.ym(mo)}) - D(mo)
    new_y = _sk(Rm, year) - sum(D(i) for i in range(1, mo + 1))
    old_m, old_y = D(mo), sum(D(i) for i in range(1, mo + 1))
    C.eq(SZ, s('inc_new', 'C'), new_m, 'inc_new')
    C.eq(SZ, s('inc_new', 'D'), new_y, 'inc_new D')
    C.eq(SZ, s('inc_old', 'C'), old_m, 'inc_old')
    C.eq(SZ, s('inc_old', 'D'), old_y, 'inc_old D')
    inc_l = [d for d in Rm.lbd if d['fI']]
    exp_l = [d for d in Rm.lbd if d['fE']]
    inc_c = lambda d, p: d[f'pos{p}'] - (d[f'neg{p}'] if d['type'] == T_QS else 0)
    exp_c = lambda d, p: d[f'neg{p}'] - (0 if d['type'] == T_WL else d[f'pos{p}'])
    io_m, io_y = sum(inc_c(d, 'M') for d in inc_l), sum(inc_c(d, 'Y') for d in inc_l)
    C.eq(SZ, s('inc_oth', 'C'), io_m, 'inc_oth')
    C.eq(SZ, s('inc_oth', 'D'), io_y, 'inc_oth D')
    un_in_m, un_in_y = _unclass(Rm, {Rm.cur}, 1), _unclass(Rm, year, 1)
    un_out_m, un_out_y = -_unclass(Rm, {Rm.cur}, -1), -_unclass(Rm, year, -1)
    inc_m, inc_y = new_m + old_m + io_m + un_in_m, new_y + old_y + io_y + un_in_y
    exp_m = sum(exp_c(d, 'M') for d in exp_l) + un_out_m
    exp_y = sum(exp_c(d, 'Y') for d in exp_l) + un_out_y
    C.eq(SZ, s('inc_tot', 'C'), inc_m, 'inc_tot')
    C.eq(SZ, s('inc_tot', 'D'), inc_y, 'inc_tot D')
    C.eq(SZ, s('exp_tot', 'C'), exp_m, 'exp_tot')
    C.eq(SZ, s('exp_tot', 'D'), exp_y, 'exp_tot D')
    C.eq(SZ, s('gap', 'C'), inc_m - exp_m, 'gap')
    C.eq(SZ, s('gap', 'D'), inc_y - exp_y, 'gap D')
    gm = round(inc_m - exp_m, 2)
    C.eq(SZ, s('gap', 'E'), f'够付，还多 {gm:,.2f}' if gm >= 0 else f'不够付，差 {-gm:,.2f}', 'gap text')
    by = lambda ty, k: sum(d[k] for d in Rm.lbd if d['type'] == ty)
    for key, f in (('borrow', lambda p: by(T_JK, f'pos{p}')), ('repay', lambda p: by(T_JK, f'neg{p}')),
                   ('inv', lambda p: by(T_TR, f'pos{p}') + by(T_TQ, f'pos{p}')),
                   ('draw', lambda p: by(T_TQ, f'neg{p}') + by(T_TR, f'neg{p}'))):
        C.eq(SZ, s(key, 'C'), f('M'), key)
        C.eq(SZ, s(key, 'D'), f('Y'), key + ' D')
    C.eq(SZ, s('susp', 'C'), _unclass(Rm, {Rm.cur}), 'susp')
    C.eq(SZ, s('susp', 'D'), _unclass(Rm, year), 'susp D')
    if MULTI:
        def xf(months):
            out = 0
            for r in _zj(Rm):
                if r['ct'] == T_NZ and r['pe'] > 0 and r['mi'] in months:
                    if Rm.co_ok(r['co']):
                        out += r['v']
                    if Rm.co_ok(r['c2']):
                        out -= r['v']
            return out
        C.eq(SZ, s('xfer', 'C'), xf({Rm.cur}), 'xfer')
        C.eq(SZ, s('xfer', 'D'), xf(year), 'xfer D')
    f = [d for d in Rm.zhd if d['f']]
    C.eq(SZ, s('bal_b', 'C'), sum(d['balM'] for d in f), 'bal_b')
    C.eq(SZ, s('bal_b', 'D'), sum(d['balB'] for d in f), 'bal_b D')
    C.eq(SZ, s('bal_e', 'C'), sum(d['balE'] for d in f), 'bal_e')
    C.eq(SZ, s('bal_chk', 'C'), 0, 'bal_chk')
    C.eq(SZ, s('bal_chk', 'D'), 0, 'bal_chk D')
    for k in range(N_CAT):
        x = rows['inc_l0'] + k
        if k < len(inc_l):
            d = inc_l[k]
            C.eq(SZ, f'B{x}', d['name'] + ('（收回）' if d['type'] == T_WL else ''), f'inc {k} B')
            C.eq(SZ, f'C{x}', inc_c(d, 'M'), f'inc {k} C')
            C.eq(SZ, f'D{x}', inc_c(d, 'Y'), f'inc {k} D')
            C.eq(SZ, f'E{x}', '其他收入' if d['type'] == T_QS else '往来款收回', f'inc {k} E')
        elif k < len(inc_l) + 2:
            C.eq(SZ, f'B{x}', '', f'inc {k} B blank')
        x = rows['exp_l0'] + k
        if k < len(exp_l):
            d = exp_l[k]
            lab = {T_FK: '付货款', T_FY: '费用', T_WL: '往来款', T_ZC: '买资产'}.get(d['type'], '')
            C.eq(SZ, f'A{x}', lab, f'exp {k} A')
            C.eq(SZ, f'B{x}', d['name'] + ('（付出）' if d['type'] == T_WL else ''), f'exp {k} B')
            C.eq(SZ, f'C{x}', exp_c(d, 'M'), f'exp {k} C')
            C.eq(SZ, f'D{x}', exp_c(d, 'Y'), f'exp {k} D')
        elif k < len(exp_l) + 2:
            C.eq(SZ, f'B{x}', '', f'exp {k} B blank')
    C.eq(SZ, s('inc_un', 'C'), un_in_m, 'inc_un')
    C.eq(SZ, s('exp_un', 'C'), un_out_m, 'exp_un')
    C.eq(SZ, s('exp_un', 'D'), un_out_y, 'exp_un D')


def szn(C, Rm):
    rows = RB.ROWS['szn']
    mo = Rm.month
    D = lambda i: sum(d[f'D{i}'] for d in Rm.wld)
    inc_l = [d for d in Rm.lbd if d['fI']]
    exp_l = [d for d in Rm.lbd if d['fE']]
    vals = {}

    def line(key, fn):
        tot = 0
        for i in range(1, 13):
            v = '' if mo < i else fn(i)
            vals[(key, i)] = v
            C.eq(SZN, f'{CL(3 + i)}{rows[key]}', v, f'szn {key} {i}')
            tot += v if v != '' else 0
        C.eq(SZN, f'B{rows[key]}', tot, f'szn {key} B')
    line('sale', lambda i: Rm.ydm('rev', Rm.ym(i)))
    line('new', lambda i: _sk(Rm, {Rm.ym(i)}) - D(i))
    line('old', lambda i: D(i))
    inc_v = lambda d, i: d[f'pos{i}'] - (d[f'neg{i}'] if d['type'] == T_QS else 0)
    exp_v = lambda d, i: d[f'neg{i}'] - (0 if d['type'] == T_WL else d[f'pos{i}'])
    for k, d in enumerate(inc_l):
        x = rows['oth0'] + k
        C.eq(SZN, f'A{x}', '  ' + d['name'], f'szn inc {k} A')
        for i in range(1, 13):
            C.eq(SZN, f'{CL(3 + i)}{x}', '' if mo < i else inc_v(d, i), f'szn inc {k} {i}')
    line('un_in', lambda i: _unclass(Rm, {Rm.ym(i)}, 1))
    line('inc', lambda i: _sk(Rm, {Rm.ym(i)}) + sum(inc_v(d, i) for d in inc_l) + _unclass(Rm, {Rm.ym(i)}, 1))
    for k, d in enumerate(exp_l):
        x = rows['exp0'] + k
        C.eq(SZN, f'A{x}', '  ' + d['name'], f'szn exp {k} A')
        for i in range(1, 13):
            C.eq(SZN, f'{CL(3 + i)}{x}', '' if mo < i else exp_v(d, i), f'szn exp {k} {i}')
    line('un_out', lambda i: -_unclass(Rm, {Rm.ym(i)}, -1))
    line('exp', lambda i: sum(exp_v(d, i) for d in exp_l) - _unclass(Rm, {Rm.ym(i)}, -1))
    line('gap', lambda i: vals[('inc', i)] - vals[('exp', i)])
    by = lambda ty, k: sum(d[k] for d in Rm.lbd if d['type'] == ty)
    line('loan', lambda i: by(T_JK, f'pos{i}') - by(T_JK, f'neg{i}'))
    line('owner', lambda i: by(T_TR, f'pos{i}') + by(T_TQ, f'pos{i}') - by(T_TR, f'neg{i}') - by(T_TQ, f'neg{i}'))


def bs_values(Rm, t):
    """资产负债表 values at 末序 (t='E') or 初序 (t='B')"""
    q = Rm.qe if t == 'E' else Rm.qb
    W = Rm.wld
    s = lambda k: sum(d[k + t] for d in W)
    zh = Rm.zhd
    cash = sum(d['bal' + t] for d in zh if d['type'] != 6) + sum(d['bal' + t] for d in zh if d['type'] == 6 and d['bal' + t] > 0)
    pneg = -sum(d['bal' + t] for d in zh if d['type'] == 6 and d['bal' + t] < 0)
    fap = []
    if HAS_FA:
        for j, r in enumerate(Rm.m.rows['zc'], 1):
            fap.append(q(FAP, j) if r['ok'] == 1 else 0)
    susp = q(SUSP)
    prep = [d['prep' + t] for d in Rm.lbd]
    v = {}
    v['cash'] = cash
    v['ar'] = s('ar')
    v['pp'] = s('pp')
    v['oar'] = (s('oh') + sum(d['o' + t] for d in W if d['o' + t] > 0) + sum(d['l' + t] for d in W if d['l' + t] > 0)
                + max(0, q(OTH, 0)) + max(0, q(LOAN, 0)) + sum(x for x in fap if x > 0) + max(0, susp))
    v['susp_a'] = max(0, susp)
    v['inv'] = q(INVM) + q(INVP) + q(WIP)
    v['prep'] = sum(x for x in prep if x > 0) + max(0, q(PREP, 0))
    v['fav'] = q(FAV)
    v['fad'] = -q(FAD)
    v['fan'] = v['fav'] - v['fad']
    v['ota'] = q(OTA)
    v['loan'] = -sum(d['l' + t] for d in W if d['l' + t] < 0) + max(0, -q(LOAN, 0))
    v['ap'] = s('ap')
    v['pre'] = s('pre')
    v['oap'] = (s('ol') - sum(d['o' + t] for d in W if d['o' + t] < 0) + max(0, -q(OTH, 0)) + pneg - sum(x for x in fap if x < 0)
                + max(0, -susp))
    v['susp_l'] = max(0, -susp)
    v['acc'] = -sum(x for x in prep if x < 0) + max(0, -q(PREP, 0))
    v['tax'] = -q(TAX)
    v['otl'] = -q(OTL)
    v['liab'] = v['loan'] + v['ap'] + v['pre'] + v['oap'] + v['acc'] + v['tax'] + v['otl']
    v['cap'] = -q(CAP)
    v['open'] = -q(OPEN)
    v['pl'] = -q(lambda a: a >= 41)
    v['draw'] = q(DRAW)
    v['eq'] = v['cap'] + v['open'] + v['pl'] - v['draw']
    v['ta'] = v['cash'] + v['ar'] + v['pp'] + v['oar'] + v['inv'] + v['prep'] + v['fan'] + v['ota']
    v['tl'] = v['liab'] + v['eq']
    return v


def zcb(C, Rm):
    rows = RB.ROWS['bs']
    for t, ca, cl in (('E', 'B', 'E'), ('B', 'C', 'F')):
        v = bs_values(Rm, t)
        for k in ('cash', 'ar', 'pp', 'oar', 'susp_a', 'inv', 'prep', 'fav', 'fad', 'fan', 'ota'):
            C.eq(ZCB, f'{ca}{rows[k]}', v[k], f'bs {k} {t}')
        for k in ('loan', 'ap', 'pre', 'oap', 'susp_l', 'acc', 'tax', 'otl', 'liab', 'cap', 'open', 'pl', 'draw', 'eq'):
            C.eq(ZCB, f'{cl}{rows[k]}', v[k], f'bs {k} {t}')
        C.eq(ZCB, f'{ca}{rows["tot"]}', v['ta'], f'bs total assets {t}')
        C.eq(ZCB, f'{cl}{rows["tot"]}', v['tl'], f'bs total liab {t}')
        C.eq(ZCB, f'{ca}{rows["chk"]}', 0, f'bs chk {t}')
        assert abs(v['ta'] - v['tl']) < 0.01, ('model BS does not balance', t, v['ta'], v['tl'])


def listing(C, sheet, first, rows_, cols, n, label, total_row=None):
    """rows_ = the model rows to list (in order); cols = [(col, fn(d) → value, summed?)]"""
    for k in range(min(n, len(rows_) + 2)):
        x = first + k
        if k < len(rows_):
            d = rows_[k]
            for c_, fn, sm in cols:
                C.eq(sheet, f'{c_}{x}', fn(d), f'{label} {k} {c_}')
        else:
            C.eq(sheet, f'{cols[0][0]}{x}', '', f'{label} {k} blank')
    if total_row:
        for c_, fn, sm in cols:
            if sm:
                C.eq(sheet, f'{c_}{total_row}', sum(fn(d) for d in rows_ if fn(d) != ''), f'{label} total {c_}')


def zjh(C, Rm):
    rows = RB.ROWS['zjh']
    f = [d for d in Rm.zhd if d['f']]
    cols = [('A', lambda d: d['name'], False)]
    if MULTI:
        cols.append(('B', lambda d: T(Rm.m.companies[d['co'] - 1]) if d['co'] > 0 else '', False))
    k0 = 3 if MULTI else 2
    keys = [('type', False), ('balM', True), ('min', True), ('mout', True), ('mtin', True), ('mtout', True), ('balE', True),
            ('balB', True), ('yin', True), ('yout', True), ('ytin', True), ('ytout', True)]
    for i, (k, sm) in enumerate(keys):
        if k == 'type':
            cols.append((CL(k0 + i), lambda d: ACC_TYPES[max(1, d['type']) - 1], False))
        else:
            cols.append((CL(k0 + i), (lambda kk: lambda d: d[kk])(k), sm))
    listing(C, ZJH, rows['acc0'], f, cols, N_ACC, 'zjh', total_row=rows['acc0'] - 1)
    mo = Rm.month
    for blk in ('in', 'out'):
        x0 = rows[blk + '_t'] + 1
        cols = [('A', lambda d: d['name'], False)] + [(CL(2 + k), (lambda kk: lambda d: '' if mo < kk else d[f'{blk}{kk}'])(k), True)
                                                      for k in range(1, 13)]
        cols.append(('B', lambda d: sum(d[f'{blk}{k}'] for k in range(1, 13) if mo >= k), True))
        listing(C, ZJH, x0, f, cols, N_ACC, 'zjh ' + blk, total_row=rows[blk + '_t'])


def wlg(C, Rm):
    rows = RB.ROWS['wlg']
    W = Rm.wld
    ar = [d for d in W if d['fAR']]
    cols = [('A', lambda d: d['name'], False), ('B', lambda d: d['hB'], True), ('C', lambda d: d['ysale'], True),
            ('D', lambda d: d['yrec'], True), ('E', lambda d: d['hE'], True), ('F', lambda d: d['a30'], True),
            ('G', lambda d: d['a60'], True), ('H', lambda d: d['a90'], True), ('I', lambda d: d['a90p'], True),
            ('J', lambda d: d['over'], True), ('K', lambda d: d['term'], False), ('L', lambda d: '' if d['lastr'] == 0 else d['lastr'], False)]
    listing(C, WLG, rows['ar0'], ar, cols, DW_T.n, 'wlg ar', total_row=rows['ar0'] - 1)
    ap = [d for d in W if d['fAP']]
    cols = [('A', lambda d: d['name'], False), ('B', lambda d: -d['hB'], True), ('C', lambda d: d['ybuy'], True),
            ('D', lambda d: d['yadj'], True), ('E', lambda d: d['ypay'], True), ('F', lambda d: -d['hE'], True),
            ('G', lambda d: d['p30'], True), ('H', lambda d: d['pover'], True), ('I', lambda d: d['term'], False)]
    listing(C, WLG, rows['ap0'], ap, cols, DW_T.n, 'wlg ap', total_row=rows['ap0'] - 1)
    o = [d for d in W if d['fO']]
    cols = [('A', lambda d: d['name'], False), ('B', lambda d: UNIT_TYPES[d['tc'] - 1], False),
            ('C', lambda d: d['oB'] + (d['hB'] if d['tc'] >= 4 else 0), True), ('D', lambda d: d['oE'] + (d['hE'] if d['tc'] >= 4 else 0), True)]
    listing(C, WLG, rows['o0'], o, cols, DW_T.n, 'wlg o', total_row=rows['o0'] - 1)
    ln = [d for d in W if d['fL']]
    cols = [('A', lambda d: d['name'], False), ('B', lambda d: d['lB'], True), ('C', lambda d: d['lE'], True)]
    listing(C, WLG, rows['l0'], ln, cols, DW_T.n, 'wlg l', total_row=rows['l0'] - 1)


def fpg(C, Rm):
    rows = RB.ROWS['fpg']
    W = Rm.wld
    cols = [('A', lambda d: d['name'], False), ('B', lambda d: d['ni0'], True), ('C', lambda d: d['needi'], True),
            ('D', lambda d: d['gotI'], True), ('E', lambda d: d['ni0'] + d['needi'] - d['gotI'], True), ('F', lambda d: d['myi'], True),
            ('G', lambda d: d['mgi'], True)]
    listing(C, FPG, rows['i0'], [d for d in W if d['fI']], cols, DW_T.n, 'fpg i', total_row=rows['it'])
    cols = [('A', lambda d: d['name'], False), ('B', lambda d: d['nr0'], True), ('C', lambda d: d['needr'], True),
            ('D', lambda d: d['gotR'], True), ('E', lambda d: d['nr0'] + d['needr'] - d['gotR'], True), ('F', lambda d: d['myr'], True),
            ('G', lambda d: d['mgr'], True)]
    listing(C, FPG, rows['r0'], [d for d in W if d['fR']], cols, DW_T.n, 'fpg r', total_row=rows['rt'])


def fym(C, Rm):
    rows = RB.ROWS['fym']
    mo = Rm.month
    lst = [d for d in Rm.lbd if d['fF']]
    cols = [('A', lambda d: d['name'], False), ('B', lambda d: Rm.m.cat[d['c'] - 1]['plname'], False), ('P', lambda d: d['type'], False),
            ('C', lambda d: d['accY'], False)] + [(CL(3 + k), (lambda kk: lambda d: '' if mo < kk else d[f'acc{kk}'])(k), False)
                                                 for k in range(1, 13)]
    listing(C, FYM, rows['l0'], lst, cols, N_CAT, 'fym')
    for c_ in ['C'] + [CL(3 + i) for i in range(1, 13)]:
        k = None if c_ == 'C' else CI(c_) - 3
        tot = sum((d['accY'] if k is None else (d[f'acc{k}'] if mo >= k else 0)) for d in lst if d['type'] == T_FY)
        C.eq(FYM, f'{c_}{rows["tot"]}', tot, f'fym total {c_}')
    specials = [(E_DEP, [SELL, ADM, MFG, PROJ]), (E_BAD, [ADM]), (E_DISP, [NOE]), (E_FEE, [OCOST]), (E_ADJ, [OCOST]), (E_REB, [OCOST])]
    if KT_EXTRA:
        specials.append((E_USE, [OCOST]))
    if HAS_PROD:
        specials.append((E_ALLOC, [MFG]))
    if HAS_PROJ:
        specials += [(E_PMAT, [PROJ]), (E_P0, [PROJ])]
    for ent, accts in specials:
        x = rows[f'sp{ent}']
        tot = 0
        for i in range(1, 13):
            mm = Rm.ym(i)
            v = '' if mo < i else (sum(Rm.q(a, ent, m=mm) for a in accts) if 1 <= mm <= N_MON else 0)
            tot += v if v != '' else 0
            C.eq(FYM, f'{CL(3 + i)}{x}', v, f'fym sp{ent} {i}')
        C.eq(FYM, f'C{x}', tot, f'fym sp{ent} C')


def zjb(C, Rm):
    if not HAS_FA:
        return
    rows = RB.ROWS['zjb']
    lst = []
    for r in Rm.m.rows['zc']:
        if r['ok'] == 1:
            lst.append(r)
    E, cur, ys = Rm.E, Rm.cur, Rm.ys
    months = lambda r, a, b: max(0, min(r['ze'], b) - max(r['sm'], a) + 1)
    disp = lambda r: 1 <= r['dm'] <= E
    zcE = lambda r: r['zm'] * max(0, min(r['ze'], E) - r['sm'] + 1)

    def status(r):
        if disp(r):
            return '已处置'
        if r['bm'] > E:
            return '还没买'
        if 0 < r['em'] <= E:
            return '已提足'
        return '在用'
    cols = [('A', lambda r: r['code'], False), ('B', lambda r: r['name'], False), ('C', lambda r: r['cat'], False),
            ('D', lambda r: serial(r['du']), False), ('E', lambda r: r['costu'], True), ('F', lambda r: r['zm'], False),
            ('G', lambda r: r['zm'] * months(r, cur, cur), True), ('H', lambda r: r['zm'] * months(r, ys, E), True),
            ('I', lambda r: 0 if disp(r) else r['a0'] + zcE(r), True), ('J', lambda r: 0 if disp(r) else r['costu'] - r['a0'] - zcE(r), True),
            ('K', status, False)]
    listing(C, ZJB, rows['first'], lst, cols, ZC_T.n, 'zjb', total_row=rows['first'] - 1)


def jxc(C, Rm):
    if not HAS_INV:
        return
    rows = RB.ROWS['jxc']
    M, R = Rm.m, Rm.m.rows
    lst = [i for i in range(1, SP_T.n + 1) if Rm.chd[(i, 1)]['act'] == 1]
    ch = lambda i, k: Rm.chd[(i, Rm.cur)][k] if Rm.cur >= 1 else 0

    def locq(i, L):
        q = M.item[i - 1]['q0s'][L - 1]
        q += sum(r['qu'] for r in R['cg'] if r['ok'] and r['ii'] == i and r['li'] == L and r['mi'] <= Rm.E and not r.get('pj'))
        q -= sum(r['qu'] for r in R['xs'] if r['ok'] and r['ii'] == i and r['li'] == L and r['mi'] <= Rm.E)
        q += sum(r['qu'] for r in R['kt'] if r['ok'] and r['ii'] == i and r['lti'] == L and r['mi'] <= Rm.E and (r['tc'] == 1 or r['kd'] == 1))
        q -= sum(r['qu'] for r in R['kt'] if r['ok'] and r['ii'] == i and r['lfi'] == L and r['mi'] <= Rm.E and (r['tc'] == 1 or r['kd'] == -1))
        if HAS_PROD:
            q += sum(r['pq'] - r['sq'] for r in R['sc'] if r['ii'] == i and r['li'] == L and r['mi'] <= Rm.E)
        return q
    it = lambda i: M.item[i - 1]
    cols = [('A', lambda i: it(i)['code'], False), ('B', lambda i: it(i)['name'], False), ('C', lambda i: it(i)['spec'], False),
            ('D', lambda i: it(i)['unit'], False), ('E', lambda i: ch(i, 'oq'), True), ('F', lambda i: ch(i, 'ov'), True),
            ('G', lambda i: ch(i, 'iq') + ch(i, 'fq'), True), ('H', lambda i: ch(i, 'iv') + ch(i, 'fq') * ch(i, 'avg'), True),
            ('I', lambda i: ch(i, 'xq'), True), ('J', lambda i: ch(i, 'xq') * ch(i, 'avg'), True), ('K', lambda i: ch(i, 'cq'), True),
            ('L', lambda i: ch(i, 'cv'), True), ('M', lambda i: ch(i, 'avg'), False)]
    for L in range(1, NLOC + 1):
        cols.append((CL(13 + L), (lambda LL: lambda i: locq(i, LL))(L), True))
    cols.append((CL(14 + NLOC), lambda i: '' if it(i)['safe'] == 0 else it(i)['safe'], False))
    listing(C, JXC, rows['first'], lst, cols, SP_T.n, 'jxc', total_row=rows['first'] - 1)


def xsfx(C, Rm):
    if not HAS_INV:
        return
    rows = RB.ROWS['xsfx']
    M, R = Rm.m, Rm.m.rows
    mo = Rm.month
    for k in range(1, NCH + 1):
        nm_ = M.ch[k - 1] if k - 1 < len(M.ch) else None
        for j, key in enumerate((f'rev{k}', f'cogs{k}', None)):
            x = rows['ch0'] + (k - 1) * 3 + j
            vals = []
            for i in range(1, 13):
                if not nm_ or mo < i:
                    v = ''
                elif key:
                    v = Rm.ydm(key, Rm.ym(i))
                else:
                    v = Rm.ydm(f'rev{k}', Rm.ym(i)) - Rm.ydm(f'cogs{k}', Rm.ym(i))
                vals.append(v)
                C.eq(XSFX, f'{CL(3 + i)}{x}', v, f'xsfx ch{k} {j} {i}')
            C.eq(XSFX, f'C{x}', '' if not nm_ else sum(v for v in vals if v != ''), f'xsfx ch{k} {j} C')
    year = set(range(Rm.ys, Rm.E + 1))
    xs = [r for r in R['xs'] if r['ok'] and r['ii'] > 0]
    icat = [x for x in M.icat]

    def xcat(r):
        c = M.item[r['ii'] - 1]['cat']
        if c is None or T(c) == '':
            return 0
        for k, n_ in enumerate(icat, 1):
            if n_ is not None and str(n_) == str(c):
                return k
        return 0
    for k in range(1, N_LST + 2):
        x = rows['cat0'] + k - 1
        is_un = k == N_LST + 1
        nm_ = icat[k - 1] if not is_un else '没分类的商品'
        for months, cols_ in (({Rm.cur}, 'BCDEF'), (year, 'GHIJK')):
            sel = [r for r in xs if (xcat(r) == (0 if is_un else k)) and r['mi'] in months and Rm.co_ok(r['bci'])]
            q_, s_, c_, gp, pc = cols_
            if not is_un and (nm_ is None or nm_ == ''):
                for cc in cols_[:4]:
                    C.eq(XSFX, f'{cc}{x}', '', f'xsfx cat{k} {cc}')
                continue
            sq, sa, co = sum(r['qu'] for r in sel), sum(r['amtu'] for r in sel), sum(r['cost'] for r in sel)
            C.eq(XSFX, f'{q_}{x}', sq, f'xsfx cat{k} q')
            C.eq(XSFX, f'{s_}{x}', sa, f'xsfx cat{k} s')
            C.eq(XSFX, f'{c_}{x}', co, f'xsfx cat{k} c')
            C.eq(XSFX, f'{gp}{x}', sa - co, f'xsfx cat{k} g')
            C.eq(XSFX, f'{pc}{x}', '' if sa == 0 else (sa - co) / sa, f'xsfx cat{k} pct', tol=1e-6)


def dz(C, Rm, unit_name, d_from, d_to):
    rows = RB.ROWS['dz']
    M, R = Rm.m, Rm.m.rows
    names = [T(x) for x in M.unit_names]
    names = [x if x else None for x in names]
    j = 0
    if unit_name and T(unit_name) in [str(x) for x in M.unit_names if x is not None]:
        j = [str(x) if x is not None else None for x in M.unit_names].index(T(unit_name)) + 1
    start = dt.date.fromordinal(d_from.toordinal()) if d_from else max(Rm.open, dt.date(Rm.year, 1, 1))
    end = d_to if d_to else Rm.mend
    srcs = []
    if HAS_INV:
        srcs.append((1, 'xs', 'sa', 1, 'ui', '销售'))
        srcs.append((2, 'cg', 'pa', -1, 'ui', '采购'))
    srcs.append((3, 'zj', 'v', -1, 'e2', '收付款'))
    srcs.append((4, 'fy', 'fa', -1, 'ui', '费用登记'))
    srcs.append((5, 'tz', 'ta', -1, 'ui', '往来调整'))
    if HAS_FA:
        srcs.append((6, 'zc', 'zacq', -1, 'ze2', '买资产'))
    if HAS_SVC:
        srcs.append((7, 'sv', 'sa', 1, 'ui', SV))
    if HAS_PROJ:
        srcs.append((8, 'pj', 'rv', 1, 'ui', '项目交付'))
    R = dict(R)
    if HAS_PROJ:
        R['pj'] = [dict(p, du=p['ddu']) for p in M.pj]
    if HAS_FA:
        for jj, r in enumerate(R['zc'], 1):
            r['zacq'] = r['costu'] if r['ok'] and r['bm'] >= 1 else 0
            r['zk2'] = UNIT if r['ui'] > 0 else FAP
            r['ze2'] = r['ui'] if r['ui'] > 0 else jj
    book = dict(M.b['rows'])
    if HAS_PROJ:
        book['pj'] = (list(M.b.get('projects', [])) + [{}] * PJ_T.n)[:PJ_T.n]
    items = []
    opening = (M.unit[j - 1]['h0'] if M.unit[j - 1]['ok'] else 0) if j > 0 else 0
    closing = opening
    for code_, key, amt, sg, uk, lab in srcs:
        for i, r in enumerate(R[key], 1):
            if key == 'zj' and r['k2'] != UNIT:
                continue
            if key == 'zc' and r['zk2'] != UNIT:
                continue
            if r.get(uk) != j or j == 0 or r['du'] is None:
                continue
            a = r[amt]
            if r['du'] < start:
                opening += sg * a
            if r['du'] <= end:
                closing += sg * a
            if start <= r['du'] <= end and a != 0:
                src_row = book[key][i - 1]
                no = T(src_row.get('no')) if key in ('xs', 'cg', 'zj', 'fy', 'tz', 'sv') else (r['code'] if key == 'pj' else '')
                qty = r['qu'] if key in ('xs', 'cg', 'sv') else ''
                if key in ('xs', 'cg'):
                    memo = r['iname']
                elif key in ('zj', 'fy', 'tz'):
                    memo = T(src_row.get('memo'))
                elif key == 'sv':
                    memo = T(src_row.get('content'))
                else:
                    memo = r['name']
                items.append((serial(r['du']) * 100000 + code_ * 10000 + i, lab, no, qty, memo, sg * a))
    items.sort()
    C.eq(DZ, 'B5', '' if j == 0 else opening, 'dz opening')
    bal = opening
    n = rows['n']
    for k in range(min(n, len(items) + 2)):
        x = rows['r0'] + k
        if k < len(items):
            key, lab, no, qty, memo, a = items[k]
            bal += a
            C.eq(DZ, f'A{x}', key // 100000, f'dz {k} date')
            C.eq(DZ, f'B{x}', lab, f'dz {k} src')
            C.eq(DZ, f'C{x}', no, f'dz {k} no')
            C.eq(DZ, f'D{x}', qty if qty is not None else '', f'dz {k} qty')
            C.eq(DZ, f'E{x}', memo, f'dz {k} memo')
            C.eq(DZ, f'F{x}', a if a > 0 else '', f'dz {k} inc')
            C.eq(DZ, f'G{x}', -a if a < 0 else '', f'dz {k} dec')
            C.eq(DZ, f'H{x}', bal, f'dz {k} bal')
        else:
            C.eq(DZ, f'A{x}', '', f'dz {k} blank')
    xe = rows['end']
    C.eq(DZ, f'F{xe}', sum(a for *_, a in items[:n] if a > 0), 'dz inc total')
    C.eq(DZ, f'G{xe}', sum(-a for *_, a in items[:n] if a < 0), 'dz dec total')
    C.eq(DZ, f'B{xe + 1}', '' if j == 0 else closing, 'dz closing')
    C.eq(DZ, f'E{xe + 1}', '' if j == 0 else cn_upper(closing), 'dz upper')
    return len(items)


def home(C, Rm):
    rows = RB.ROWS['home']
    for k in ('rev', 'cost', 'gross', 'np'):
        C.eq(HOME, f'B{rows[k]}', Rm.ydm(k, Rm.cur), 'home ' + k)
        C.eq(HOME, f'C{rows[k]}', Rm.ydy(k), 'home ' + k + ' C')
    fee_m = sum(Rm.ydm(k, Rm.cur) for k in ('taxf', 'sell', 'adm', 'fin'))
    fee_y = sum(Rm.ydy(k) for k in ('taxf', 'sell', 'adm', 'fin'))
    C.eq(HOME, f'B{rows["fee"]}', fee_m, 'home fee')
    C.eq(HOME, f'C{rows["fee"]}', fee_y, 'home fee C')
    b = bs_values(Rm, 'E')
    C.eq(HOME, f'B{rows["ar"]}', b['ar'], 'home ar')
    C.eq(HOME, f'B{rows["ap"]}', b['ap'], 'home ap')
    C.eq(HOME, f'B{rows["inv"]}', b['inv'], 'home inv')
    C.eq(HOME, f'B{rows["susp"]}', b['susp_a'] - b['susp_l'], 'home susp')
    C.eq(HOME, f'B{rows["over"]}', sum(d['over'] for d in Rm.wld if d['fAR']), 'home over')
    C.eq(HOME, f'B{rows["noi"]}', sum(d['ni0'] + d['needi'] - d['gotI'] for d in Rm.wld if d['fI']), 'home noi')
    C.eq(HOME, f'B{rows["nor"]}', sum(d['nr0'] + d['needr'] - d['gotR'] for d in Rm.wld if d['fR']), 'home nor')
    C.eq(HOME, f'B{rows["chk"]}', 0, 'home chk')
    M = Rm.m
    errs = [('dw', sum(1 for u in M.unit if is_red(u['tip'])))]
    if HAS_INV:
        errs.append(('sp', sum(1 for it in M.item if is_red(it['tip']))))
    if QUOTE:
        errs.append(('bj', sum(r['err'] for r in M.rows.get('bj', []))))
    if HAS_PROJ:
        errs.append(('pj', sum(p['err'] for p in M.pj)))
    keys = (['st'] if HAS_STORE else []) + ['zj'] + (['sv'] if HAS_SVC else []) + (['xs', 'cg', 'kt'] if HAS_INV else []) + (['sc'] if HAS_PROD else []) \
        + ['fy', 'tz', 'fp', 'qc'] + (['zc'] if HAS_FA else [])
    errs += [(k, sum(r['err'] for r in M.rows[k])) for k in keys]
    for i, (k, n_) in enumerate(errs):
        C.eq(HOME, f'B{rows["err0"] + i}', n_, 'home err ' + k)


def scb(C, Rm):
    if not HAS_PROD:
        return
    rows = RB.ROWS['scb']
    M, R = Rm.m, Rm.m.rows
    mo = Rm.month
    sdv = lambda k, i: Rm.scd[Rm.ym(i)][k] if 1 <= Rm.ym(i) <= N_MON else 0

    def line(key, fn, summed=True):
        x = rows[key]
        tot = 0
        for i in range(1, 13):
            v = '' if mo < i else fn(i)
            tot += v if v != '' else 0
            C.eq(SCB, f'{CL(3 + i)}{x}', v, f'scb {key} {i}', tol=0.0001 if key == 'unit' else 0.006)
        if summed:
            C.eq(SCB, f'B{x}', tot, f'scb {key} B')
    line('carry', lambda i: sdv('carry', i), False)
    line('matl', lambda i: sdv('matl', i))
    line('mfg', lambda i: sdv('mfg', i))
    cats = [d for d in Rm.lbd if d['ok'] == 1 and M.cat[d['c'] - 1]['pl'] == MFG]
    for k in range(min(N_CAT, len(cats) + 2)):
        x = rows['cat0'] + k
        if k >= len(cats):
            C.eq(SCB, f'A{x}', '', f'scb cat {k} blank')
            continue
        d = cats[k]
        C.eq(SCB, f'A{x}', '  其中：' + d['name'], f'scb cat {k} A')
        tot = 0
        for i in range(1, 13):
            v = '' if mo < i else d[f'acc{i}']
            tot += v if v != '' else 0
            C.eq(SCB, f'{CL(3 + i)}{x}', v, f'scb cat {k} {i}')
        C.eq(SCB, f'B{x}', tot, f'scb cat {k} B')
    line('dep', lambda i: Rm.q(MFG, E_DEP, m=Rm.ym(i), co=False) if 1 <= Rm.ym(i) <= N_MON else 0)
    line('pool', lambda i: sdv('pool', i))
    line('wq', lambda i: sdv('wq', i))
    line('unit', lambda i: sdv('unit', i), False)
    line('left', lambda i: sdv('mfg', i) - sdv('amfg', i))
    line('wip', lambda i: sdv('wipE', i), False)
    cur = Rm.cur
    at = lambda i, k: sum(r[k] for r in R['sc'] if r['ii'] == i and r['mi'] == cur)
    it = lambda i: M.item[i - 1]
    outs = [i for i in range(1, SP_T.n + 1) if at(i, 'pq') > 0]
    cols = [('A', lambda i: it(i)['name'], False), ('B', lambda i: at(i, 'pq'), True), ('D', lambda i: it(i)['unit'], False),
            ('E', lambda i: at(i, 'wq'), True), ('F', lambda i: at(i, 'pv'), True),
            ('G', lambda i: '' if at(i, 'pq') == 0 else at(i, 'pv') / at(i, 'pq'), False)]
    listing(C, SCB, rows['out0'], outs, cols, SP_T.n, 'scb out', total_row=rows['out0'] - 1)
    mats = [i for i in range(1, SP_T.n + 1) if at(i, 'sq') != 0 or at(i, 'mv') != 0]
    cols = [('A', lambda i: it(i)['name'], False), ('B', lambda i: at(i, 'sq'), True), ('D', lambda i: it(i)['unit'], False),
            ('E', lambda i: at(i, 'mv'), True), ('F', lambda i: '' if at(i, 'sq') == 0 else at(i, 'mv') / at(i, 'sq'), False)]
    listing(C, SCB, rows['mat0'], mats, cols, SP_T.n, 'scb mat', total_row=rows['mat0'] - 1)


def pjb(C, Rm):
    if not HAS_PROJ:
        return
    from r_proj import K_CAT
    rows = RB.ROWS['pjb']
    M = Rm.m
    P = Rm.pjd
    fd = [d for d in P if d['fd']]
    fw = [d for d in P if d['fw']]
    vals = dict(d_n=len(fd), d_rev=sum(d['rev'] for d in fd), d_cost=sum(d['tot'] for d in fd), d_gross=sum(d['gross'] for d in fd),
                w_n=len(fw), w_cost=sum(d['tot'] for d in fw), np=Rm.ydy('np'))
    vals['diff'] = vals['d_gross'] - vals['np']
    for k, v in vals.items():
        C.eq(PJB, f'D{rows[k]}', v, 'pjb ' + k)
    C.eq(PJB, f'E{rows["d_gross"]}', '' if vals['d_rev'] == 0 else vals['d_gross'] / vals['d_rev'], 'pjb pct', tol=1e-6)
    for k in range(1, K_CAT + 1):
        c = Rm.pjc[k - 1]
        C.eq(PJB, f'{CL(9 + k)}{rows["h"]}', T(M.cat_names[c - 1]) if c else '（预留）', f'pjb head {k}')
    lst = [d for d in P if d['flag']]
    pj = lambda d: M.pj[d['j'] - 1]
    cols = [('A', lambda d: pj(d)['code'], False), ('B', lambda d: pj(d)['name'], False),
            ('C', lambda d: T(M.unit_names[pj(d)['ui'] - 1]), False),
            ('D', lambda d: serial(pj(d)['ddu']) if d['deliv'] else '', False), ('E', lambda d: '已交付' if d['deliv'] else '在做', False),
            ('F', lambda d: d['rev'], True), ('G', lambda d: d['rev'] if d['deliv'] else 0, True), ('H', lambda d: d['c0'], True),
            ('I', lambda d: d['mat'], True)]
    for k in range(1, K_CAT + 1):
        cols.append((CL(9 + k), (lambda kk: lambda d: '' if Rm.pjc[kk - 1] == 0 else d[f'k{kk}'])(k), True))
    cols += [('P', lambda d: d['oth'], True), ('Q', lambda d: d['tot'], True), ('R', lambda d: d['gross'] if d['deliv'] else '', True),
             ('S', lambda d: d['gross'] / d['rev'] if d['deliv'] and d['rev'] != 0 else '', False),
             ('T', lambda d: d['rec'], True), ('U', lambda d: d['unrec'], True)]
    listing(C, PJB, rows['l0'], lst, cols, PJ_T.n, 'pjb', total_row=rows['l0'] - 1)


def cashpl(C, Rm):
    """流水利润表: every company's cash (by the account's company), 本月 and 本年, the category list"""
    if 'r_cashpl' not in CFG.get('report_modules', []):
        return
    from r_cashpl import CPL
    rows = RB.ROWS['cpl']
    m = Rm.m
    R = [r for r in m.rows['zj'] if r['ok']]
    n = NCO
    cm = [CL(2 + k) for k in range(1, n + 2)]
    cy = [CL(3 + n + k) for k in range(1, n + 2)]
    per = {'M': lambda mi: mi == Rm.cur, 'Y': lambda mi: Rm.ys <= mi <= Rm.E}

    def ty(t, k, p, cls=1):
        return sum(r['v'] for r in R if r['cls'] == cls and r['ct'] == t and r['co'] == k and per[p](r['mi']))

    def peer(k, p):
        return sum(r['v'] for r in R if r['cls'] == 1 and r['ct'] == T_NZ and r['c2'] == k and per[p](r['mi']))

    def opening(k):
        return sum(a['open'] for a in m.acc if a['ok'] == 1 and a['co'] == k)

    def upto(k, test):
        return (sum(r['v'] for r in R if r['co'] == k and test(r['mi']))
                - sum(r['v'] for r in R if r['cls'] == 1 and r['ct'] == T_NZ and r['c2'] == k and test(r['mi'])))
    for p, cols in (('M', cm), ('Y', cy)):
        tot = {}
        for k in range(1, n + 1):
            v = {}
            v['inc'] = ty(T_SK, k, p) + ty(T_QS, k, p)
            v['exp'] = -(ty(T_FK, k, p) + ty(T_FY, k, p))
            v['pl'] = v['inc'] - v['exp']
            v['wl'], v['jk'], v['tr'], v['tq'], v['zc'] = (ty(t, k, p) for t in (T_WL, T_JK, T_TR, T_TQ, T_ZC))
            v['nz'] = ty(T_NZ, k, p) - peer(k, p)
            v['susp'] = sum(r['v'] for r in R if r['cls'] == 0 and r['co'] == k and per[p](r['mi']))
            v['chg'] = sum(v[x] for x in ('pl', 'wl', 'jk', 'tr', 'tq', 'zc', 'nz', 'susp'))
            if p == 'M':
                v['beg'] = 0 if Rm.cur < 1 else opening(k) + upto(k, lambda mi: mi < Rm.cur)
            else:
                v['beg'] = opening(k) + upto(k, lambda mi: mi < Rm.ys)
            v['end'] = 0 if Rm.cur < 1 else opening(k) + upto(k, lambda mi: mi <= Rm.cur)
            v['chk'] = v['beg'] + v['chg'] - v['end']
            for key, val in v.items():
                C.eq(CPL, f'{cols[k - 1]}{rows[key]}', val, f'cpl {p} {k} {key}')
                tot[key] = tot.get(key, 0) + val
        for key, val in tot.items():
            C.eq(CPL, f'{cols[-1]}{rows[key]}', val, f'cpl {p} tot {key}')
    cats = [c for c in range(1, N_CAT + 1) if m.cat[c - 1]['ok'] == 1 and m.cat[c - 1]['type'] in (T_SK, T_QS, T_FK, T_FY)]
    for kk in range(N_CAT):
        x = rows['d0'] + kk
        if kk >= len(cats):
            C.eq(CPL, f'A{x}', '', f'cpl d{kk} A')
            continue
        c = cats[kk]
        sg = -1 if m.cat[c - 1]['type'] in (T_FK, T_FY) else 1
        C.eq(CPL, f'A{x}', T(m.cat_names[c - 1]), f'cpl d{kk} name')
        C.eq(CPL, f'B{x}', '收入' if sg == 1 else '支出', f'cpl d{kk} type')
        for p, cols in (('M', cm), ('Y', cy)):
            tot = 0
            for k in range(1, n + 1):
                val = sg * sum(r['v'] for r in R if r['cls'] == 1 and r['ci'] == c and r['co'] == k and per[p](r['mi']))
                tot += val
                C.eq(CPL, f'{cols[k - 1]}{x}', val, f'cpl d{kk} {p} {k}')
            C.eq(CPL, f'{cols[-1]}{x}', tot, f'cpl d{kk} {p} tot')


def stb(C, Rm):
    """库存货物: per customer and per 库房, the month picked on 首页"""
    if not HAS_STORE:
        return
    from rbase import STB
    rows = RB.ROWS['stb']
    m = Rm.m
    S = [r for r in m.rows['st'] if r['ok']]
    cur = Rm.cur
    import calendar
    days = calendar.monthrange(Rm.year, Rm.month)[1]
    SV = m.rows.get('sv', [])
    fee_i = next((k + 1 for k, c in enumerate(m.ch) if T(c) == STORE_FEE), 0)
    mv_i = next((k + 1 for k, c in enumerate(m.ch) if T(c) == STORE_MOVE), 0)

    def blk(key, i):
        beg = 0 if cur < 1 else sum(r['sq'] for r in S if r[key] == i and r['mi'] < cur)
        qin = sum(r['qin'] for r in S if r[key] == i and r['mi'] == cur)
        qout = sum(r['qout'] for r in S if r[key] == i and r['mi'] == cur)
        end = 0 if cur < 1 else sum(r['sq'] for r in S if r[key] == i and r['mi'] <= cur)
        td = 0 if cur < 1 else beg * days + sum(r['tday'] for r in S if r[key] == i and r['mi'] == cur)
        mv = sum(r['qmv'] for r in S if r[key] == i and r['mi'] == cur)
        return beg, qin, qout, end, td, mv
    custs = [j for j in range(1, DW_T.n + 1) if m.unit[j - 1]['ok'] == 1 and any(r['ui'] == j for r in S)]
    tot = [0.0] * 11
    for k in range(DW_T.n):
        x = rows['c0'] + k
        if k >= len(custs):
            C.eq(STB, f'A{x}', '', f'stb c{k} A')
            continue
        j = custs[k]
        u = m.unit[j - 1]
        beg, qin, qout, end, td, mv = blk('ui', j)
        fee = sum(r['amtu'] for r in SV if r['ok'] and r['ui'] == j and r['chi'] == fee_i and r['mi'] == cur) if fee_i else 0
        mfee = sum(r['amtu'] for r in SV if r['ok'] and r['ui'] == j and r['chi'] == mv_i and r['mi'] == cur) if mv_i else 0
        sp = u['sprice']
        calc = xround(td * sp, 2) if sp else ''
        diff = (fee - calc) if sp else ''
        vals = [u['name'], beg, qin, qout, end, td, sp if sp else '', calc, fee, diff, mv, mfee]
        for c_, v in zip('ABCDEFGHIJKL', vals):
            C.eq(STB, f'{c_}{x}', v, f'stb c{k} {c_}')
        for n_, v in enumerate([beg, qin, qout, end, td, None, calc, fee, diff, mv, mfee]):
            if isinstance(v, (int, float)):
                tot[n_] += v
    for n_, c_ in enumerate('BCDEFGHIJKL'):
        if c_ == 'G':
            continue
        C.eq(STB, f'{c_}{rows["c0"] - 1}', tot[n_], f'stb tot {c_}')
    locs = [L for L in range(1, N_LST + 1) if T(m.lists['sloc'][L - 1]) != '']
    for k in range(N_LST):
        x = rows['l0'] + k
        if k >= len(locs):
            C.eq(STB, f'A{x}', '', f'stb l{k} A')
            continue
        L = locs[k]
        beg, qin, qout, end, td, mv = blk('li', L)
        for c_, v in zip('ABCDEF', [T(m.lists['sloc'][L - 1]), beg, qin, qout, end, td]):
            C.eq(STB, f'{c_}{x}', v, f'stb l{k} {c_}')


def report(C, Rm, dz_sel):
    hidden(C, Rm)
    cashpl(C, Rm)
    stb(C, Rm)
    lr(C, Rm)
    sz(C, Rm)
    szn(C, Rm)
    zcb(C, Rm)
    zjh(C, Rm)
    wlg(C, Rm)
    fpg(C, Rm)
    fym(C, Rm)
    zjb(C, Rm)
    jxc(C, Rm)
    xsfx(C, Rm)
    scb(C, Rm)
    pjb(C, Rm)
    home(C, Rm)
    import tview_x
    tview_x.run(C, Rm)
    return dz(C, Rm, *dz_sel)
