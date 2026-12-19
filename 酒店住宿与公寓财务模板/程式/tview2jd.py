"""Expected cells of the 酒店公寓 books for a view (tmodeljd + tviewjd), and the comparison with what LibreOffice computed.
expected_entry(m) -> {(sheet, cell): value}; expected_report(m, v, NAMES, ROWS, M) -> {(sheet, cell): value}; compare(wb, E)."""
import datetime as dt
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from layoutjd import *
from tmodeljd import xround, N, tr, ymd, serial, counts, EPOCH, isnum, _str
import tviewjd as TV
from ledgerjd3 import SRC_T, SYS_T, N_VL
from rbasejd import (HOME, LR, YT, BS, XL, JY, FS, QD, DD, GYZ, YJT, WL, ZJH, FYM, GZH, KMB, PZL, PZ, MIRROR, FJD, YDD, WLD, ZHD, KMD, PZD,
                     LBR)
import reportjd_a as RA
import reportjd_b as RB
import reportjd_c as RC

ALL = (1, 2, 3)


def div(a, b):
    return '' if abs(b) < 0.000001 else a / b


# ===================================================================== compare
def close(a, b):
    if isinstance(a, (dt.datetime, dt.date)):
        a = serial(a)
    if isinstance(b, (dt.datetime, dt.date)):
        b = serial(b)
    if isinstance(a, dt.time):
        a = 0.0
    if isinstance(a, str) or isinstance(b, str) or a is None or b is None:
        aa = '' if a is None else a
        bb = '' if b is None else b
        if isinstance(aa, bool) or isinstance(bb, bool):
            return aa == bb
        if isinstance(aa, (int, float)) and isinstance(bb, str) and bb == '':
            return abs(aa) < 0.005
        if isinstance(bb, (int, float)) and isinstance(aa, str) and aa == '':
            return abs(bb) < 0.005
        return aa == bb
    return abs(float(a) - float(b)) < 0.005 + 1e-9 * abs(float(b))


def compare(wb, E, label='', show=40):
    bad = []
    for (sheet, cell), want in E.items():
        got = wb[sheet][cell].value
        if not close(got, want):
            bad.append((sheet, cell, got, want))
    print(f'{label} compared {len(E)} cells, {len(bad)} differ', flush=True)
    for b in bad[:show]:
        print('   ', b)
    return bad


def name_ref(NAMES, name):
    ref = NAMES[name]
    sh, rng = ref.rsplit('!', 1)
    sh = sh.strip("'")
    a, b = rng.replace('$', '').split(':') if ':' in rng else (rng.replace('$', ''), rng.replace('$', ''))
    col = ''.join(ch for ch in a if ch.isalpha())
    r0 = int(''.join(ch for ch in a if ch.isdigit()))
    r1 = int(''.join(ch for ch in b if ch.isdigit()))
    return sh, col, r0, r1


def put_col(E, NAMES, name, values):
    sh, col, r0, _r1 = name_ref(NAMES, name)
    for i, v in enumerate(values):
        E[(sh, f'{col}{r0 + i}')] = v


# ===================================================================== entry
def expected_entry(m):
    E = {}
    jc = JC
    E[(jc, f'A{max(SET.values()) + 1}')] = m.set_tip
    hc = {'开账日': m.open, '最后记录日': m.lastd, '最后月序': m.last, '散客序': m.retail, '分摊方式码': m.alloc, '酒店分摊比例': m.ratio,
          '默认账期': m.days, '开账月初': TV.date_serial(m.oy, m.om, 1), '看到期日': m.asof}
    for i, k in enumerate(HC_ITEMS):
        E[(jc, f'{HC}{5 + i}')] = hc[k]
    for i, a in enumerate(m.acc):
        r = ACC0 + i
        E[(jc, f'{ACCc["tip"]}{r}')] = a['tip']
        E[(jc, f'{JCh["acc_t"]}{r}')] = a['t']
        E[(jc, f'{JCh["acc_ok"]}{r}')] = a['ok']
        if tr(a['name']) != '':
            E[(jc, f'{JCh["acc_first"]}{r}')] = a['first']
        cur = ''
        if a['ok']:
            k = i + 1
            cur = a['openv'] + sum(x['net'] for x in m.zj if x['acc_i'] == k and x['ok'] == 1) - sum(x['net'] for x in m.zj
                                                                                                   if x['pe'] == k and x['ok'] == 1)
        E[(jc, f'{ACCc["cur"]}{r}')] = cur
    for i, c in enumerate(m.cls):
        r = CL0 + i
        E[(jc, f'{CLc["tip"]}{r}')] = c['tip']
        E[(jc, f'{JCh["cl_to"]}{r}')] = c['to_i']
        E[(jc, f'{JCh["cl_seg"]}{r}')] = c['seg_i']
    for i, c in enumerate(m.cat):
        r = R0 + i
        for k in ('tip', 'ok', 'ct', 'seg_i', 'plc', 'cfc'):
            E[(LB, f'{LBc[k]}{r}')] = c[k]
        if tr(c['name']) != '':
            E[(LB, f'{LBc["first"]}{r}')] = c['first']
    for i, x in enumerate(m.room):
        r = R0 + i
        for k in ('tip', 'ok', 'seg_i', 'key'):
            E[(FJ, f'{FJc[k]}{r}')] = x[k]
        if tr(x['no']) != '':
            E[(FJ, f'{FJc["first"]}{r}')] = x['first']
    for i, u in enumerate(m.unit):
        r = R0 + i
        for k in ('tip', 'ok', 'type_i', 'kh', 'commu'):
            E[(DW, f'{DWc[k]}{r}')] = u[k]
        if tr(u['name']) != '':
            E[(DW, f'{DWc["first"]}{r}')] = u['first']
    for i, e in enumerate(m.emp):
        r = R0 + i
        for k in ('tip', 'ok', 'seg_i', 'to_i', 'to'):
            E[(YG, f'{YGc[k]}{r}')] = e[k]
        if tr(e['name']) != '':
            E[(YG, f'{YGc["first"]}{r}')] = e['first']
    for i, q in enumerate(m.qc):
        r = R0 + i
        for k in ('tip', 'ok', 'it'):
            E[(QC, f'{QCc[k]}{r}')] = q[k]
    cols = {ZJ: ['vno', 'ref', 'seg', 'bal', 'tip', 'flag', 'du', 'mi', 'acc_i', 'acc_t', 'peer_i', 'cat_i', 'ct', 'seg_i', 'plc', 'cfc', 'p',
                 'e', 'net', 'ok', 'bad', 'pe', 'zpos', 'gpos', 'zsr', 'gyr', 'err'],
            ZS: ['no', 'seg', 'nights', 'rate', 'fee', 'comm', 'tip', 'flag', 'd1', 'd2', 'mi1', 'mi2', 'r', 'seg_i', 'p', 'q', 'n', 'feeu',
                 'othu', 'commu', 'kno', 'ok', 'err', 'live', 'dupc', 'ovl'],
            GY: ['no', 'rent', 'state', 'tip', 'flag', 's', 't', 'o', 'e', 'mis', 'mie', 'r', 'seg_i', 'p', 'rentu', 'k', 'kno', 'pos', 'ok',
                 'err'],
            ZC: ['no', 'seg', 'n', 'res', 'to', 'pre', 'tip', 'flag', 'du', 'mi', 'op', 'cls_i', 'seg_i', 'p', 'qu', 'nu', 'resu', 'to_i',
                 'preu', 'dmi', 'dfrac', 'ok', 'err'],
            FY: ['seq', 'seg', 'tip', 'flag', 'du', 'mi', 'p', 'cat_i', 'plc', 'seg_i', 'nu', 'ok', 'err'],
            WT: ['seq', 'seg', 'tip', 'flag', 'du', 'mi', 'p', 'kind_i', 'seg_i', 'zpos', 'gpos', 'zsr', 'gyr', 'ok', 'err'],
            GZ: ['seq', 'base', 'gross', 'ssp', 'net', 'ssc', 'tip', 'flag', 'du', 'mi', 'e', 'seg_i', 'to_i', 'kx', 'ok', 'err'],
            SG: ['tip', 'flag', 'du', 'mi', 'ko', 'p', 'seg_i', 'amt', 'rok', 'gk', 'gsum', 'gbad', 'ln', 'ok', 'err']}
    rows = {ZJ: m.zj, ZS: m.zs, GY: m.gy, ZC: m.zc, FY: m.fy, WT: m.wt, GZ: m.gz, SG: m.sg}
    for sh, keys in cols.items():
        cm = SPECS[sh][1]
        for i, r in enumerate(rows[sh]):
            x = R0 + i
            for k in keys:
                v = r.get(k, '')
                if k in ('gross', 'net') and sh == GZ and r['flag'] == 0:
                    v = ''
                if v is None:
                    v = ''
                E[(sh, f'{cm[k]}{x}')] = v
            if sh == ZJ and r['flag'] == 0:
                for k in ('vno', 'bal', 'tip'):
                    E[(sh, f'{cm[k]}{x}')] = ''
    from entryjd import EXP
    cnt = counts(m)
    vals = {'开账日': m.open, '账套名称': m.name, '分摊方式码': m.alloc, '酒店分摊比例': m.ratio, '默认账期': m.days, '最后记录日': m.lastd,
            '最后月序': m.last, '散客序': m.retail, '看到期日': m.asof}
    for i, c in enumerate(m.cls, 1):
        vals[f'类别月数{i}'] = c['exp_n']
        vals[f'类别残值{i}'] = c['exp_res']
        vals[f'类别计入{i}'] = c['to_i']
        vals[f'类别业态{i}'] = c['seg_i']
    vals.update(cnt)
    for n_, row in EXP.items():
        E[(MSG, f'D{row}')] = vals[n_]
    return E


# ===================================================================== report
class Ctx:
    def __init__(self, m, v, NAMES, ROWS, M):
        self.m, self.v, self.NAMES, self.ROWS, self.M = m, v, NAMES, ROWS, M


def expected_report(m, v, NAMES, ROWS, M):
    E = {}
    c = Ctx(m, v, NAMES, ROWS, M)
    _lists(E, c)
    _mirrors(E, c)
    _ledgers(E, c)
    _pzd(E, c)
    lr = _lr(E, c)
    yt = _yt(E, c, lr)
    bs = _bs(E, c)
    xl = _xl(E, c, bs)
    _jy(E, c)
    _fs(E, c, lr)
    _qd(E, c)
    _dd(E, c)
    _gyz(E, c)
    _yjt(E, c, bs)
    _wlr(E, c, bs)
    zj_tot = _zjh(E, c, xl)
    _fym(E, c)
    _gzh(E, c, bs)
    kmb = _kmb(E, c)
    pzl = _pzl(E, c)
    _pz(E, c)
    _home(E, c, lr, yt, bs, xl, kmb, pzl)
    return E


# ---------------------------------------------------------------- 列表
def _lists(E, c):
    m, v = c.m, c.v
    items = {'报开账日': m.open, '报账套名': m.name, '报分摊码': m.alloc, '报酒店比例': m.ratio, '报默认账期': m.days, '报最后日': m.lastd,
             '报最后月序': m.last, '报散客序': m.retail, '报看到期日': m.asof, '选年': v.y, '选月': v.mo, '月末序': v.end, '年基序': v.base,
             '年初序': v.y0, '年起序': v.ys, '本月序': v.cur, '末序': v.t1, '月初序': v.t0, '月末日': v.eod, '月初日': v.bom,
             '年初日': v.boy, '期间名': v.pname, '月天数': v.mdays, '年天数': v.ydays, '凭月': v.vm}
    for k in range(13):
        items[f'点月{k}'] = v.pm[k]
        items[f'点日{k}'] = v.pd[k]
    for n_, val in items.items():
        sh, col, r0, _ = name_ref(c.NAMES, n_)
        E[(sh, f'{col}{r0}')] = val


# ---------------------------------------------------------------- 镜像（录入的表一行一行）
def _mirrors(E, c):
    m, v, NAMES = c.m, c.v, c.NAMES

    def put(prefix, rows, keys, n_cap):
        for key in keys:
            name = f'{prefix}_{key}'
            sh, col, r0, _ = name_ref(NAMES, name)
            for i, r in enumerate(rows[:n_cap]):
                if key.startswith('c') and key[1:].isdigit() and 'c' in r and isinstance(r['c'], list):
                    val = r['c'][int(key[1:])]
                elif key.startswith('g') and key[1:].isdigit() and 'g' in r and isinstance(r['g'], list):
                    val = r['g'][int(key[1:])]
                elif key == 'rn':
                    val = r0 + i
                else:
                    val = r.get(key, 0)
                if val is None or val == '':
                    val = 0
                E[(sh, f'{col}{r0 + i}')] = val
    zs_keys = ([f'c{k}' for k in range(13)] + [f'g{k}' for k in range(13)] +
               ['base', 'mo', 'cm1', 'cm0', 'gm1', 'gm0', 'rvm', 'rvy', 'ntm', 'nty', 'othm', 'commm', 'othy', 'commy', 'ar_y0', 'ar_m0',
                'ar_m1', 'due', 'L', 'lu', 'rem', 'sk', 'crem', 'alloc', 'paid', 'unpaid', 'od', 'dep', 'ml', 'lf', 'lc', 'df', 'dc', 'rn'])
    put('zs', m.zs, zs_keys, CAP[ZS])
    gy_keys = (['base'] + [f'c{k}' for k in range(13)] + [f'g{k}' for k in range(13)] +
               ['cm1', 'cm0', 'gm1', 'gm0', 'rvm', 'rvy', 'ldm', 'ldy', 'ar_y0', 'ar_m0', 'ar_m1', 'rec', 'tot', 'np', 'due', 'nx', 'L', 'lu',
                'rem', 'crem', 'last', 'alloc', 'paid', 'owe', 'adv', 'depo', 'pre0', 'dcap', 'dcum', 'dlast', 'd0a', 'dep', 'lf', 'lc', 'df',
                'dc', 'rn'])
    put('gy', m.gy, gy_keys, CAP[GY])
    zj = []
    for j, r in enumerate(m.zj):
        jm, mo, vr = v.rank['zj'][j]
        zj.append(dict(r, vm=mo, vr=vr, mk=mo * E5 + vr if mo else 0, vd=max(0, r['aA']) + max(0, r['aB']), fa=-r['net']))
    put('zj', zj, ['kA', 'aA', 'kB', 'aB', 'vm', 'vr', 'mk', 'vd', 'cf', 'fk', 'fa', 'cr', 'dep', 'rn'], CAP[ZJ])
    zc = []
    for j, r in enumerate(m.zc):
        _, mo, vr = v.rank['zc'][j]
        _, mo7, vr7 = v.rank['zc7'][j]
        d = dict(r, vm=mo, vr=vr, mk=mo * E5 + vr if mo else 0, vm7=mo7, vr7=vr7, mk7=mo7 * E5 + vr7 if mo7 else 0)
        for X in 'ABCDE':
            d[f'k{X}'], d[f'a{X}'] = 0, 0.0
        for src, i, X, key, amt, mo_ in m.lines:
            if src == 'zc' and i == j:
                d[f'k{X}'], d[f'a{X}'] = key, amt
        d['vd'] = max(0, d['aA']) + max(0, d['aB'])
        d['vd7'] = max(0, d['aC']) + max(0, d['aD']) + max(0, d['aE'])
        zc.append(d)
    put('zc', zc, ['costu', 'base', 'mdep', 's', 'rem', 'dmo', 'cd', 'da', 'dg', 'loss', 'acc_y0', 'acc_m0', 'acc_m1', 'gr_y0', 'gr_m0', 'gr_m1',
                   'dc_y0', 'dc_m0', 'dc_m1'] + [f'dp{k}' for k in range(1, 13)] +
        ['pk', 'kA', 'aA', 'kB', 'aB', 'kC', 'aC', 'kD', 'aD', 'kE', 'aE', 'vm', 'vr', 'mk', 'vm7', 'vr7', 'mk7', 'vd', 'vd7'], CAP[ZC])
    for prefix, rows, srcs, slots in (('fy', m.fy, 'fy', 'AB'), ('wt', m.wt, 'wt', 'AB'), ('gz', m.gz, 'gz', 'ABC'), ('sg', m.sg, 'sg', 'A')):
        out = []
        for j, r in enumerate(rows):
            _, mo, vr = v.rank[srcs][j]
            d = dict(r, vm=mo, vr=vr, mk=mo * E5 + vr if mo else 0)
            for X in slots:
                d[f'k{X}'], d[f'a{X}'] = 0, 0.0
            for src, i, X, key, amt, mo_ in m.lines:
                if src == srcs and i == j:
                    d[f'k{X}'], d[f'a{X}'] = key, amt
            d['vd'] = sum(max(0, d[f'a{X}']) for X in slots)
            if prefix == 'gz':
                d['ek'] = r['e'] * 1000 + r['mi'] if r['ok'] == 1 else 0
            if prefix == 'sg':
                d['lk'] = r['gk'] * 100 + r['ln'] if r['ok'] == 1 else 0
            if prefix in ('wt',) and r['ok'] != 1:
                d['cr'] = d['dep'] = 0
            out.append(d)
        keys = ['vm', 'vr', 'mk'] + [f'{a}{X}' for X in slots for a in 'ka']
        if prefix != 'sg':
            keys.append('vd')
        keys += {'fy': ['pk', 'am_y0', 'am_m0', 'am_m1'] + [f'am{k}' for k in range(1, 13)] + ['nm1'], 'wt': ['cr', 'dep'], 'gz': ['ek'],
                 'sg': ['lk']}[prefix]
        put(prefix, out, keys, CAP[{'fy': FY, 'wt': WT, 'gz': GZ, 'sg': SG}[prefix]])


# ---------------------------------------------------------------- 底稿
def _ledgers(E, c):
    m, v, NAMES = c.m, c.v, c.NAMES
    # 房间底稿
    put_col(E, NAMES, 'fjd_ok', [d['ok'] for d in v.fjd])
    put_col(E, NAMES, 'fjd_seg', [d['seg'] for d in v.fjd])
    put_col(E, NAMES, 'fjd_st', [d['st'] for d in v.fjd])
    for k in range(13):
        put_col(E, NAMES, f'fjd_a{k}', [d['a'][k] for d in v.fjd])
    for key in ('am1', 'am0', 'avm', 'avy', 'nm', 'ny', 'fm', 'fy', 'ldm', 'ldy', 'lrm', 'lry'):
        put_col(E, NAMES, f'fjd_{key}', [d[key] for d in v.fjd])
    # 月度底稿
    yd = v.ydd
    for key in ('lo', 'hi', 'v', 'pl', 'np', 'sp1', 'sp2', 'sp3', 'rv1', 'rv2', 'rv3', 'itx', 'fee1', 'fee2', 'rent1', 'rent2', 'oth1', 'oth2',
                'comm1', 'comm2', 'av1', 'av2', 'sn1', 'sn2', 'ld1', 'ld2', 'oc1', 'oc2', 'sh1', 'al', 'a1', 'a2', 'wd'):
        put_col(E, NAMES, f'ydd_{key}', [r[key] for r in yd])
    for pk in PL_KEYS:
        for s in ALL:
            put_col(E, NAMES, f'ydd_b_{pk}{s}', [r['b'][(pk, s)] for r in yd])
            put_col(E, NAMES, f'ydd_s_{pk}{s}', [r['s'][(pk, s)] for r in yd])
    # 往来底稿
    keys = ['ok', 'ti', 'kh', 'h0', 'd0', 'o0', 'l0', 'bm', 'by', 'cm', 'cy']
    for kind in 'hdol':
        keys += [f'{kind}_{pt}' for pt in ('y0', 'm0', 'm1')]
    for pt in ('y0', 'm0', 'm1'):
        keys += [f'ar_{pt}', f'adv_{pt}', f'pre_{pt}', f'ap_{pt}']
    for key in keys:
        put_col(E, NAMES, f'wl_{key}', [d[key] for d in v.wl])
    pool = [0.0] + [m.pool[i] for i in range(1, N_DW + 1)]
    put_col(E, NAMES, 'wl_pool', pool)
    put_col(E, NAMES, 'wl_pool2', [max(0.0, pool[0])] + [m.pool2[i] for i in range(1, N_DW + 1)])
    # 账户底稿
    for key in ('ok', 'k', 'open', 'b_y0', 'b_m0', 'b_m1', 'im', 'om', 'iy', 'oy'):
        put_col(E, NAMES, f'zh_{key}', [d[key] for d in v.zh])
    # 科目底稿
    keys_km = [k for k, *_x in KM]
    for key in ('op', 'b_y0', 'b_m0', 'b_m1', 'dm', 'cm', 'dy', 'cy'):
        put_col(E, NAMES, f'kmd_{key}', [v.kmd[k][key] for k in keys_km])


# ---------------------------------------------------------------- 凭证底稿
def _pzd(E, c):
    m, v, NAMES = c.m, c.v, c.NAMES
    sh = PZD
    E[(sh, 'G3')] = v.nji
    for t in range(1, len(SRC_T) + len(SYS_T) + 1):
        E[(sh, f'G{3 + t}')] = v.ntype[t - 1]
        E[(sh, f'H{3 + t}')] = v.ecum[t - 1]
    for key in ('t', 'k', 'amt', 'nz', 'ln', 'lk'):
        put_col(E, NAMES, f'sys_{key}', [x[key] for x in v.sys])
    rows = []
    for h in range(1, N_VL + 1):
        if h <= len(v.vouchers):
            x = v.vouchers[h - 1]
            no = h if x['zi'] == 1 else h - v.nji
            rk = h if x['zi'] == 1 else (h - v.nji - (0 if x['T'] == 1 else v.ecum[x['T'] - 2]))
            rows.append(dict(h=h, act=1, zi=x['zi'], T=x['T'], rk=rk, j=x['j'], no=no, vno=x['vno'], dt=x['dt'], dr=x['dr'], cr=x['cr'],
                             gk=x['gk']))
        else:
            rows.append(dict(h=h, act=0, zi=0, T=0, rk=0, j=0, no=0, vno='', dt=0, dr=0, cr=0, gk=0))
    for key in ('h', 'act', 'zi', 'T', 'rk', 'j', 'no', 'vno', 'dt', 'dr', 'cr', 'gk'):
        put_col(E, NAMES, f'pzh_{key}', [r[key] for r in rows])
    c.pzh = rows


# ---------------------------------------------------------------- 利润表
def pl_value(v, no, w):
    item = lambda pks, sign=1: sign * sum(v.yv(pk, s, w) for pk in pks for s in ALL)
    cols = lambda keys: sum(v.ycol(k, w) for k in keys)
    room = cols(['fee1', 'fee2', 'rent1', 'rent2'])
    f = {2: lambda: cols(['fee1']), 3: lambda: cols(['fee2']), 4: lambda: cols(['rent1', 'rent2']),
         5: lambda: item(['rev', 'orev'], -1) - room, 6: lambda: item(['cogs', 'ocost']), 7: lambda: item(['taxs']),
         8: lambda: item(['sell']), 9: lambda: cols(['comm1', 'comm2']), 10: lambda: item(['adm']), 11: lambda: item(['fin']),
         13: lambda: item(['nrev'], -1), 14: lambda: item(['nexp']), 16: lambda: item(['itax'])}
    return xround(f[no]())


def pl_column(v, w):
    out = {}
    for no in (2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 14, 16):
        out[no] = pl_value(v, no, w)
    out[1] = out[2] + out[3] + out[4] + out[5]
    out[12] = out[1] - out[6] - out[7] - out[8] - out[10] - out[11]
    out[15] = out[12] + out[13] - out[14]
    out[17] = out[15] - out[16]
    return out


def _lr(E, c):
    v, R = c.v, c.ROWS['lr']
    res = {}
    for col, w in [('C', 'm'), ('D', 'y')] + [(CL(4 + k), k) for k in range(1, 13)]:
        vals = pl_column(v, w)
        res[w] = vals
        for no, x in R.items():
            E[(LR, f'{col}{x}')] = vals[no]
    return res


# ---------------------------------------------------------------- 业态利润
def _yt(E, c, lr):
    v, row = c.v, c.ROWS['yt']
    out = {}
    for w, cols_ in (('m', 'BCDE'), ('y', 'FGHI')):
        for si, col in enumerate(cols_):
            s = si + 1
            segs = ALL if s == 4 else [s]
            tot = s == 4
            d = {}
            item = lambda pks, sign=1: sign * sum(v.yv(pk, sg, w) for pk in pks for sg in segs)
            colv = lambda base: (sum(v.ycol(f'{base}{z}', w) for z in ([1, 2] if tot else ([s] if s in (1, 2) else []))))
            has = tot or s in (1, 2)
            d['rev'] = xround(item(['rev', 'orev'], -1))
            for k in ('fee', 'rent', 'comm', 'av', 'sn', 'ld', 'oc'):
                if k in RA.YT_KPI and s == 3:
                    d[k] = ''
                else:
                    d[k] = xround(colv(k)) if has else 0
            d['cost'] = xround(item(['cogs', 'ocost']))
            d['gp'] = d['rev'] - d['cost']
            d['gpr'] = div(d['gp'], d['rev'])
            for k in ('taxs', 'sell', 'adm', 'fin'):
                d[k] = xround(item([k]))
            d['nonop'] = xround(item(['nrev'], -1) - item(['nexp']))
            d['sp'] = d['gp'] - d['taxs'] - d['sell'] - d['adm'] - d['fin'] + d['nonop']
            if s in (1, 2):
                d['al'] = v.ycol(f'a{s}', w)
            elif s == 3:
                d['al'] = -(out[(w, 1)]['al'] + out[(w, 2)]['al'])
            else:
                d['al'] = 0
            d['spa'] = d['sp'] + d['al']
            d['itx'] = xround(item(['itax'])) if tot else ''
            d['np'] = d['spa'] - d['itx'] if tot else ''
            if s == 3:
                for k in ('occ', 'adr', 'revpar', 'adrl'):
                    d[k] = ''
            else:
                num = d['sn'] if s == 1 else d['sn'] + d['ld']
                d['occ'] = div(num, d['av'])
                d['adr'] = div(d['fee'], d['sn'])
                d['revpar'] = div(d['fee'] + d['rent'], d['av'])
                d['adrl'] = div(d['rent'], d['ld'])
            out[(w, s)] = d
            for k, x in row.items():
                E[(YT, f'{col}{x}')] = d[k]
    x = c.ROWS['yt_chk']
    E[(YT, f'E{x}')] = xround(out[('m', 4)]['np'] - lr['m'][RA.NP])
    E[(YT, f'I{x}')] = xround(out[('y', 4)]['np'] - lr['y'][RA.NP])
    return out


# ---------------------------------------------------------------- 资产负债表
def _bs(E, c):
    v = c.v
    rows_l, rows_r = c.ROWS['bs_l'], c.ROWS['bs_r']
    out = {}
    for pt, (cl_, cr_) in (('m1', ('B', 'E')), ('y0', ('C', 'F')), ('m0', ('H', 'I'))):
        kb = lambda key: v.kmd[key][f'b_{pt}']
        wl = v.wl
        zh = v.zh
        personal = sum(max(0.0, -d[f'b_{pt}']) for d, a in zip(zh, c.m.acc) if a['t'] == 5)
        val = {
            'cash': kb('cash') + kb('bank') + kb('ocash') + personal,
            'ar': sum(d[f'ar_{pt}'] for d in wl), 'pre': sum(d[f'pre_{pt}'] for d in wl),
            'orec': (sum(max(0.0, d[f'o_{pt}']) for d in wl) + sum(max(0.0, d[f'd_{pt}']) for d in wl) +
                     sum(max(0.0, d[f'l_{pt}']) for d in wl) + max(0.0, kb('susp')) + max(0.0, kb('wh')) + max(0.0, kb('tax'))),
            'ppd': kb('ppd'), 'fa': kb('fa'), 'acd': -kb('acd'),
            'loan': sum(max(0.0, -d[f'l_{pt}']) for d in wl), 'ap': sum(d[f'ap_{pt}'] for d in wl), 'adv': sum(d[f'adv_{pt}'] for d in wl),
            'pay': -kb('pay'), 'tax': max(0.0, -kb('tax')),
            'opay': (sum(max(0.0, -d[f'o_{pt}']) for d in wl) + sum(max(0.0, -d[f'd_{pt}']) for d in wl) + max(0.0, -kb('susp')) +
                     max(0.0, -kb('wh')) + personal),
            'dep': sum(max(0.0, -d[f'd_{pt}']) for d in wl), 'cap': -kb('cap'), 're': -(kb('ytd') + kb('re') + kb('div'))}
        val = {k: xround(x) for k, x in val.items()}
        val['ca'] = val['cash'] + val['ar'] + val['pre'] + val['orec'] + val['ppd']
        val['nfa'] = val['fa'] - val['acd']
        val['nca'] = val['nfa']
        val['ta'] = val['ca'] + val['nca']
        val['cl'] = val['loan'] + val['ap'] + val['adv'] + val['pay'] + val['tax'] + val['opay']
        val['tl'] = val['cl']
        val['te'] = val['cap'] + val['re']
        val['tle'] = val['tl'] + val['te']
        out[pt] = val
        for k, x in rows_l.items():
            if k is not None:
                E[(BS, f'{cl_}{x}')] = val[k]
        for k, x in rows_r.items():
            if k is not None:
                E[(BS, f'{cr_}{x}')] = val[k]
        col_chk = {'m1': 'B', 'y0': 'C', 'm0': 'H'}[pt]
        E[(BS, f'{col_chk}{c.ROWS["bs_chk"]}')] = xround(val['ta'] - val['tle'])
    return out


# ---------------------------------------------------------------- 现金流量表
def _xl(E, c, bs):
    m, v, row = c.m, c.v, c.ROWS['xl']
    out = {}
    for col, per in (('B', 'm'), ('C', 'y')):
        d = {}
        for k in range(1, 13):
            if (per == 'm' and v.vm == 0) or (per == 'y' and v.t1 < 1):
                d[k] = 0.0
            else:
                inm = (lambda mo: mo == v.vm) if per == 'm' else (lambda mo: v.ys <= mo <= v.t1)
                s = sum(r['net'] for r in m.zj if r['ok'] == 1 and r['cf'] == k and inm(r['mi']))
                d[k] = xround(-s if k in RA.CF_OUT else s)
        d['in1'] = d[1] + d[2]
        d['out1'] = d[3] + d[4] + d[5] + d[6]
        d['net1'] = d['in1'] - d['out1']
        d['net2'] = d[7] - d[8]
        d['net3'] = d[9] + d[10] - d[11] - d[12]
        d['net'] = d['net1'] + d['net2'] + d['net3']
        d['beg'] = xround(sum(z['b_m0' if per == 'm' else 'b_y0'] for z in v.zh))
        d['end'] = d['net'] + d['beg']
        d['card'] = xround(sum(z['b_m1'] for z, a in zip(v.zh, m.acc) if a['t'] == 5 and z['b_m1'] < 0))
        d['bsc'] = d['end'] - d['card']
        d['chk'] = xround(d['end'] - sum(z['b_m1'] for z in v.zh))
        out[per] = d
        for k, x in row.items():
            if isinstance(k, str) and k.startswith('h') and k[1:].isdigit():
                continue
            E[(XL, f'{col}{x}')] = d[k]
    return out


# ---------------------------------------------------------------- list helpers
def ordered(items):
    """items: [(i, flag, sk)] → the visible order (LARGE of sk)"""
    fl = [(sk, i) for i, f, sk in items if f]
    fl.sort(key=lambda t: -t[0])
    return [i for _sk, i in fl]


def vis_rows(E, sheet, r0, show, order, row_fn, cols):
    for k in range(1, show + 1):
        x = r0 + k - 1
        if k <= len(order):
            vals = row_fn(order[k - 1])
            for col in cols:
                E[(sheet, f'{col}{x}')] = vals[col]
        else:
            for col in cols:
                E[(sheet, f'{col}{x}')] = ''


def seg_name(s):
    return SEGS[min(3, s) - 1] if s > 0 else ''


def unit_name(m, p):
    return tr_raw(m.unit[p - 1]['name']) if p > 0 else ''


def tr_raw(v):
    return '' if v is None else _str(v)


def room_name(m, r):
    return tr_raw(m.room[r - 1]['no']) if r > 0 else ''


# ---------------------------------------------------------------- 经营分析
def _jy(E, c):
    m, v = c.m, c.v
    r1, yt = c.ROWS['jy_m']
    costk = [(pk, s) for pk in ('cogs', 'ocost') for s in ALL]
    feek = [(pk, s) for pk in ('taxs', 'sell', 'adm', 'fin') for s in ALL]
    vals = {}
    for k in range(1, 13):
        y = r1 + k - 1
        yd = v.ydd[k]
        d = {}
        d['B'] = xround(yd['fee1'])
        d['C'] = xround(yd['fee2'] + yd['rent1'] + yd['rent2'])
        d['E'] = xround(yd['rv1'] + yd['rv2'] + yd['rv3'])
        d['D'] = d['E'] - d['B'] - d['C']
        d['F'] = xround(sum(yd['b'][x] + yd['s'][x] for x in costk))
        d['G'] = d['E'] - d['F']
        d['H'] = xround(sum(yd['b'][x] + yd['s'][x] for x in feek))
        d['I'] = xround(yd['np'])
        d['J'] = div(yd['sn1'], yd['av1'])
        d['K'] = div(yd['sn2'] + yd['ld2'], yd['av2'])
        d['L'] = div(yd['fee1'], yd['sn1'])
        d['M'] = yd['oc1'] + yd['oc2']
        vals[k] = d
        for col, val in d.items():
            E[(JY, f'{col}{y}')] = val
    for col in 'BCDEFGHIM':
        E[(JY, f'{col}{yt}')] = sum(vals[k][col] for k in range(1, 13) if k <= v.mo)
    yy = lambda key: sum(v.ydd[i][key] for i in range(1, 13) if i <= v.mo)
    E[(JY, f'J{yt}')] = div(yy('sn1'), yy('av1'))
    E[(JY, f'K{yt}')] = div(yy('sn2') + yy('ld2'), yy('av2'))
    E[(JY, f'L{yt}')] = div(yy('fee1'), yy('sn1'))
    # ② 房型
    info = c.ROWS['jy_tp']
    tr_, r0, show = info['tot'], info['r0'], info['show']
    items, data = [], {}
    seen = set()
    for i, rm in enumerate(m.room, 1):
        tp = tr(rm['type'])
        ok = rm['ok'] == 1 and tp != ''
        rows = [j for j, x in enumerate(m.room, 1) if x['ok'] == 1 and isinstance(x['type'], str) and x['type'].lower() == tp.lower()] if ok else []
        fj = v.fjd
        d = dict(tp=tp, seg=seg_name(rm['seg_i']) if True else '', n=len(rows) if ok else 0)
        for key in ('avm', 'nm', 'ldm', 'fm', 'lrm', 'avy', 'ny', 'ldy', 'fy', 'lry'):
            d[key] = sum(fj[j - 1][key] for j in rows) if ok else 0.0
        first = ok and tp.lower() not in seen
        if ok:
            seen.add(tp.lower())
        flag = 1 if first else 0
        items.append((i, flag, xround(d['fy'] + d['lry']) + i / 1000000))
        data[i] = d
    order = ordered(items)

    def row(i):
        d = data[i]
        o = {'A': d['tp'], 'B': d['seg'], 'C': d['n'], 'D': d['avm'], 'E': d['nm'] + d['ldm'], 'G': d['fm'] + d['lrm'], 'J': d['avy'],
             'K': d['ny'] + d['ldy'], 'M': d['fy'] + d['lry']}
        o['F'] = div(o['E'], o['D'])
        o['H'] = div(d['fm'], d['nm'])
        o['I'] = div(o['G'], o['D'])
        o['L'] = div(o['K'], o['J'])
        return o
    vis_rows(E, JY, r0, show, order, row, 'ABCDEFGHIJKLM')
    fl = [i for i, f, _ in items if f]
    T = lambda key: sum(data[i][key] for i in fl)
    t = {'C': T('n'), 'D': T('avm'), 'E': T('nm') + T('ldm'), 'G': T('fm') + T('lrm'), 'J': T('avy'), 'K': T('ny') + T('ldy'),
         'M': T('fy') + T('lry')}
    t['F'] = div(t['E'], t['D'])
    t['H'] = div(T('fm'), T('nm'))
    t['I'] = div(t['G'], t['D'])
    t['L'] = div(t['K'], t['J'])
    for col, val in t.items():
        E[(JY, f'{col}{tr_}')] = val
    E[(JY, f'N{tr_ - 1}')] = f'房型超过 {RB.N_TYPE} 种，只列了收入最多的 {RB.N_TYPE} 种' if len(fl) > RB.N_TYPE else ''


# ---------------------------------------------------------------- 房间收益
def _fs(E, c, lr):
    m, v = c.m, c.v
    info = c.ROWS['fs']
    tr_, r0, show = info['tot'], info['r0'], info['show']
    n = N_FJ
    items = [(i, d['ok'], n + 1 - i) for i, d in enumerate(v.fjd, 1)]
    order = ordered(items)

    def row(i):
        d = v.fjd[i - 1]
        rm = m.room[i - 1]
        o = {'A': tr_raw(rm['no']), 'B': seg_name(rm['seg_i']), 'C': tr_raw(rm['type']), 'D': d['avm'], 'E': d['nm'], 'F': d['ldm'],
             'H': d['fm'], 'I': d['lrm'], 'M': d['avy'], 'N': d['ny'] + d['ldy'], 'P': d['fy'] + d['lry']}
        o['G'] = div(o['E'] + o['F'], o['D'])
        o['J'] = o['H'] + o['I']
        o['K'] = div(o['H'], o['E'])
        o['L'] = div(o['J'], o['D'])
        o['O'] = div(o['N'], o['M'])
        return o
    vis_rows(E, FS, r0, show, order, row, 'ABCDEFGHIJKLMNOP')
    fl = [i for i, f, _ in items if f]
    T = lambda key: sum(v.fjd[i - 1][key] for i in fl)
    t = {'D': T('avm'), 'E': T('nm'), 'F': T('ldm'), 'H': T('fm'), 'I': T('lrm'), 'M': T('avy'), 'N': T('ny') + T('ldy'), 'P': T('fy') + T('lry')}
    t['G'] = div(t['E'] + t['F'], t['D'])
    t['J'] = t['H'] + t['I']
    t['K'] = div(t['H'], t['E'])
    t['L'] = div(t['J'], t['D'])
    t['O'] = div(t['N'], t['M'])
    for col, val in t.items():
        E[(FS, f'{col}{tr_}')] = val
    x = info['none']
    zs0 = [r for r in m.zs if r['r'] == 0 and r['ok'] == 1]
    E[(FS, f'E{x}')] = sum(r['ntm'] for r in zs0)
    E[(FS, f'H{x}')] = sum(r['rvm'] for r in zs0)
    E[(FS, f'J{x}')] = sum(r['rvm'] for r in zs0)
    E[(FS, f'N{x}')] = sum(r['nty'] for r in zs0)
    E[(FS, f'P{x}')] = sum(r['rvy'] for r in zs0)
    xc = info['chk']
    E[(FS, f'J{xc}')] = xround(t['J'] + sum(r['rvm'] for r in zs0) - (lr['m'][2] + lr['m'][3] + lr['m'][4]))
    E[(FS, f'P{xc}')] = xround(t['P'] + sum(r['rvy'] for r in zs0) - (lr['y'][2] + lr['y'][3] + lr['y'][4]))


# ---------------------------------------------------------------- 渠道分析
def _qd(E, c):
    m, v = c.m, c.v
    info = c.ROWS['qd']
    tr_, r0, show = info['tot'], info['r0'], info['show']
    items, data = [], {}
    for i, u in enumerate(m.unit, 1):
        zs = [r for r in m.zs if r['p'] == i]
        d = dict(name=tr_raw(u['name']), type=DW_TYPES[max(1, u['type_i']) - 1])
        d['ocm'] = 0 if v.cur < 1 else sum(1 for r in zs if r['ok'] == 1 and r['mi1'] == v.cur)
        d['ocy'] = 0 if v.t1 < 1 else sum(1 for r in zs if r['ok'] == 1 and v.ys <= r['mi1'] <= v.t1)
        for key, src in (('nm', 'ntm'), ('fm', 'rvm'), ('om', 'othm'), ('cm', 'commm'), ('ny', 'nty'), ('fy', 'rvy'), ('oy', 'othy'),
                         ('cy', 'commy')):
            d[key] = sum(r[src] for r in zs)
        d['h'] = v.wl[i]['h_m1']
        d['rc'] = -v.wl[i]['cm']
        nz = any(abs(d[k]) > 0.005 for k in ('ocm', 'nm', 'fm', 'om', 'cm', 'ocy', 'fy', 'oy', 'cy', 'h', 'rc'))
        flag = 1 if (u['ok'] == 1 and u['type_i'] <= 2 and nz) else 0
        items.append((i, flag, xround(d['fy'] + d['oy'] - d['cy']) + i / 1000000))
        data[i] = d
    order = ordered(items)

    def row(i):
        d = data[i]
        o = {'A': d['name'], 'B': d['type'], 'C': d['ocm'], 'D': d['nm'], 'E': d['fm'], 'F': d['om'], 'G': d['cm'], 'J': d['ocy'],
             'K': d['ny'], 'L': d['fy'], 'M': d['cy'], 'O': d['h'], 'P': d['rc']}
        o['H'] = o['E'] + o['F'] - o['G']
        o['I'] = div(o['G'], o['E'])
        o['N'] = o['L'] + d['oy'] - o['M']
        return o
    vis_rows(E, QD, r0, show, order, row, 'ABCDEFGHIJKLMNOP')
    fl = [i for i, f, _ in items if f]
    T = lambda key: sum(data[i][key] for i in fl)
    t = {'C': T('ocm'), 'D': T('nm'), 'E': T('fm'), 'F': T('om'), 'G': T('cm'), 'J': T('ocy'), 'K': T('ny'), 'L': T('fy'), 'M': T('cy'),
         'O': T('h'), 'P': T('rc')}
    t['H'] = t['E'] + t['F'] - t['G']
    t['I'] = div(t['G'], t['E'])
    t['N'] = t['L'] + T('oy') - t['M']
    for col, val in t.items():
        E[(QD, f'{col}{tr_}')] = val


# ---------------------------------------------------------------- 住宿订单
def _dd(E, c):
    m, v = c.m, c.v
    info = c.ROWS['dd']
    tr_, r0, n = info['tot'], info['r0'], info['n']
    A = m.asof
    rows = [r for r in m.zs[:CAP[ZS]] if r['lf'] == 1]
    nlist = 0 if v.cur < 1 else (rows[-1]['lc'] if rows else 0)
    E[(DD, 'A3')] = f'{m.name}　{v.pname}　订单 {nlist} 个'
    E[(DD, 'H3')] = f'这个月有 {nlist} 个订单，只列了前 {RB.N_DD} 个（上面合计是全部的）' if nlist > RB.N_DD else ''

    def state(r):
        if r['d1'] > A:
            return '预订'
        if r['d2'] > A:
            return '在住'
        if r['od'] == 1:
            return '已离店，超过账期没收清'
        if r['unpaid'] > 0.005:
            return '已离店，没收清'
        if r['dep'] > 0.005:
            return '已离店，押金没退'
        return '已离店'
    for k in range(1, n + 1):
        x = r0 + k - 1
        if k <= len(rows):
            r = rows[k - 1]
            o = {'A': tr_raw(r['no']), 'B': r['d1'], 'C': r['d2'], 'D': room_name(m, r['r']), 'E': seg_name(r['seg_i']), 'F': r['q'],
                 'G': r['n'], 'H': unit_name(m, r['p']), 'I': tr_raw(r.get('guest')), 'J': r['feeu'], 'K': r['othu'], 'L': r['commu'],
                 'M': r['rvm'], 'N': r['due'], 'O': r['paid'], 'P': r['unpaid'], 'Q': r['dep'], 'R': state(r)}
        else:
            o = {col: '' for col in 'ABCDEFGHIJKLMNOPQR'}
        for col, val in o.items():
            E[(DD, f'{col}{x}')] = val
    T = lambda key: sum(r[key] for r in rows)
    for col, key in (('F', 'q'), ('J', 'feeu'), ('K', 'othu'), ('L', 'commu'), ('M', 'rvm'), ('N', 'due'), ('O', 'paid'), ('P', 'unpaid'),
                     ('Q', 'dep')):
        E[(DD, f'{col}{tr_}')] = T(key)


def lease_state(m, r):
    A = m.asof
    if A < r['s']:
        return '未开始'
    if A > r['e']:
        return '已退租' if (r['o'] > 0 and r['o'] < r['t']) else '已到期'
    if r['e'] - A < SOON:
        return f'快到期（还有{r["e"] - A}天）'
    return '在租'


# ---------------------------------------------------------------- 公寓租金
def _gyz(E, c):
    m, v = c.m, c.v
    info = c.ROWS['gyz']
    tr_, r0, n = info['tot'], info['r0'], info['n']
    E[(GYZ, 'A3')] = f'{m.name}　{v.pname}　看到：{"%04d-%02d-%02d" % ymd(m.asof)}'
    rows = [r for r in m.gy[:CAP[GY]] if r['lf'] == 1]
    for k in range(1, n + 1):
        x = r0 + k - 1
        if k <= len(rows):
            r = rows[k - 1]
            o = {'A': tr_raw(r['no']), 'B': unit_name(m, r['p']), 'C': room_name(m, r['r']), 'D': r['s'], 'E': r['t'],
                 'F': r['o'] if r['o'] > 0 else '', 'G': r['rentu'], 'H': CYCLES[max(1, CYCLE_M.index(r['k']) + 1) - 1],
                 'I': r['rvm'], 'J': r['rvy'], 'K': r['rec'], 'L': r['due'], 'M': r['paid'], 'N': r['owe'], 'O': r['adv'],
                 'P': r['nx'] if r['nx'] > 0 else '', 'Q': r['dep'], 'R': lease_state(m, r)}
        else:
            o = {col: '' for col in 'ABCDEFGHIJKLMNOPQR'}
        for col, val in o.items():
            E[(GYZ, f'{col}{x}')] = val
    T = lambda key: sum(r[key] for r in rows)
    for col, key in (('G', 'rentu'), ('I', 'rvm'), ('J', 'rvy'), ('K', 'rec'), ('L', 'due'), ('M', 'paid'), ('N', 'owe'), ('O', 'adv'),
                     ('Q', 'dep')):
        E[(GYZ, f'{col}{tr_}')] = T(key)


# ---------------------------------------------------------------- 押金台账
def _yjt(E, c, bs):
    m, v = c.m, c.v
    info = c.ROWS['yjt']
    tr_, r0, show, d0, e0 = info['tot'], info['r0'], info['show'], info['d0'], info['e0']
    items, data = [], {}
    for i, u in enumerate(m.unit, 1):
        key = K['dep'] * E4 + i
        w = v.wl[i]
        d = dict(name=tr_raw(u['name']), type=DW_TYPES[max(1, u['type_i']) - 1], y0=-w['d_y0'], m0=-w['d_m0'], m1=-w['d_m1'])
        if v.vm:
            d['rc'] = -v.lsum({key}, months=lambda mo: mo == v.vm, slots={('zj', 'B')}, sign='<0')
            d['rf'] = v.lsum({key}, months=lambda mo: mo == v.vm, slots={('zj', 'B')}, sign='>0')
            d['wt'] = v.lsum({key}, months=lambda mo: mo == v.vm, slots={('wt', 'A')})
        else:
            d['rc'] = d['rf'] = d['wt'] = 0.0
        d['ry'] = -v.lsum({key}, months=lambda mo: v.ys <= mo <= v.t1, slots={('zj', 'B')}, sign='<0') if v.t1 >= 1 else 0.0
        nz = any(abs(d[k]) > 0.005 for k in ('y0', 'm0', 'rc', 'rf', 'wt', 'm1', 'ry'))
        items.append((i, 1 if (u['ok'] == 1 and nz) else 0, N_DW + 1 - i))
        data[i] = d
    order = ordered(items)

    def row(i):
        d = data[i]
        return {'A': d['name'], 'B': d['type'], 'C': d['y0'], 'D': d['m0'], 'E': d['rc'], 'F': d['rf'], 'G': d['wt'], 'H': d['m1'], 'I': d['ry']}
    vis_rows(E, YJT, r0, show, order, row, 'ABCDEFGHI')
    fl = [i for i, f, _ in items if f]
    for col, key in zip('CDEFGHI', ('y0', 'm0', 'rc', 'rf', 'wt', 'm1', 'ry')):
        E[(YJT, f'{col}{tr_}')] = sum(data[i][key] for i in fl)
    E[(YJT, f'H{c.ROWS["yjt_chk"]}')] = xround(sum(data[i]['m1'] for i in fl if data[i]['m1'] > 0) - bs['m1']['dep'])
    A = m.asof
    zrows = [r for r in m.zs[:CAP[ZS]] if r['df'] == 1]
    E[(YJT, f'C{d0 - 2}')] = f'有 {len(zrows)} 个，只列了前 {RB.N_DEPO} 个' if len(zrows) > RB.N_DEPO else ''
    for k in range(1, RB.N_DEPO + 1):
        x = d0 + k - 1
        if k <= len(zrows):
            r = zrows[k - 1]
            st = '退多了' if r['dep'] < 0 else ('已离店，押金没退' if r['d2'] <= A else '在住、预订')
            o = {'A': tr_raw(r['no']), 'B': unit_name(m, r['p']), 'C': tr_raw(r.get('guest')), 'D': room_name(m, r['r']), 'E': r['d1'],
                 'F': r['d2'], 'G': r['dep'], 'H': st}
        else:
            o = {col: '' for col in 'ABCDEFGH'}
        for col, val in o.items():
            E[(YJT, f'{col}{x}')] = val
    grows = [r for r in m.gy[:CAP[GY]] if r['df'] == 1]
    for k in range(1, CAP[GY] + 1):
        x = e0 + k - 1
        if k <= len(grows):
            r = grows[k - 1]
            st = '退多了' if r['dep'] < 0 else ('已退租或到期，押金没退' if r['e'] < A else lease_state(m, r))
            o = {'A': tr_raw(r['no']), 'B': unit_name(m, r['p']), 'C': room_name(m, r['r']), 'D': r['s'], 'E': r['e'], 'F': r['dep'], 'G': st}
        else:
            o = {col: '' for col in 'ABCDEFG'}
        for col, val in o.items():
            E[(YJT, f'{col}{x}')] = val


# ---------------------------------------------------------------- 往来余额
def _wlr(E, c, bs):
    m, v = c.m, c.v
    info = c.ROWS['wl']
    tr_, r0, show = info['tot'], info['r0'], info['show']
    n = N_DW + 1
    items, data = [], {}
    for i in range(1, n + 1):
        w = v.wl[i - 1]
        u = m.unit[i - 2] if i >= 2 else None
        d = dict(name='（没有往来单位的）' if i == 1 else tr_raw(u['name']), type='' if i == 1 else DW_TYPES[max(1, u['type_i']) - 1],
                 hy0=w['h_y0'], biz=w['by'], cm=-w['cm'], ar=w['ar_m1'], adv=w['adv_m1'], ap=w['ap_m1'], pre=w['pre_m1'],
                 dep=-w['d_m1'], o=w['o_m1'], ln=-w['l_m1'])
        if i == 1:
            d['days'], d['od'], d['last'] = 0, 0.0, 0
        else:
            dw = u['days']
            d['days'] = N(dw) if N(dw) > 0 else m.days
            recent = sum(r['due'] for r in m.zs if r['p'] == i - 1 and r['ok'] == 1 and v.eod - d['days'] < r['d2'] <= v.eod)
            d['od'] = 0.0 if (w['ti'] > 2 or d['ar'] <= 0) else max(0.0, d['ar'] - recent)
            a = [r['d2'] for r in m.zs if r['p'] == i - 1 and r['ok'] == 1 and r['d2'] <= v.eod]
            b = [r['s'] for r in m.gy if r['p'] == i - 1 and r['ok'] == 1 and r['s'] <= v.eod]
            d['last'] = max(max(a) if a else 0, max(b) if b else 0)
        nz = any(abs(d[k]) > 0.005 for k in ('hy0', 'biz', 'cm', 'ar', 'adv', 'ap', 'pre', 'dep', 'o', 'ln'))
        flag = (1 if nz else 0) if i == 1 else (1 if (u['ok'] == 1 and nz) else 0)
        items.append((i, flag, n + 1 - i))
        data[i] = d
    order = ordered(items)

    def row(i):
        d = data[i]
        return {'A': d['name'], 'B': d['type'], 'C': d['hy0'], 'D': d['biz'], 'E': d['cm'], 'F': d['ar'], 'G': d['adv'], 'H': d['ap'],
                'I': d['pre'], 'J': d['dep'], 'K': d['o'], 'L': d['ln'], 'M': d['days'], 'N': d['od'], 'O': d['last'] if d['last'] else ''}
    vis_rows(E, WL, r0, show, order, row, 'ABCDEFGHIJKLMNO')
    fl = [i for i, f, _ in items if f]
    T = lambda key: sum(data[i][key] for i in fl)
    t = {}
    for col, key in zip('CDEFGHIJKL', ('hy0', 'biz', 'cm', 'ar', 'adv', 'ap', 'pre', 'dep', 'o', 'ln')):
        t[col] = T(key)
        E[(WL, f'{col}{tr_}')] = t[col]
    E[(WL, f'N{tr_}')] = T('od')
    E[(WL, f'F{c.ROWS["wl_chk"]}')] = xround(t['F'] - t['G'] - t['H'] + t['I'] - (bs['m1']['ar'] + bs['m1']['pre'] - bs['m1']['ap'] - bs['m1']['adv']))


# ---------------------------------------------------------------- 资金汇总
def _zjh(E, c, xl):
    m, v = c.m, c.v
    info = c.ROWS['zjh']
    tr_, r0, show = info['tot'], info['r0'], info['show']
    items = [(i, a['ok'], N_ACC + 1 - i) for i, a in enumerate(m.acc, 1)]
    order = ordered(items)

    def row(i):
        a, z = m.acc[i - 1], v.zh[i - 1]
        return {'A': tr_raw(a['name']), 'B': ACC_TYPES[max(1, a['t']) - 1], 'C': z['b_y0'], 'D': z['b_m0'], 'E': z['im'], 'F': z['om'],
                'G': z['b_m1'], 'H': z['iy'], 'I': z['oy']}
    vis_rows(E, ZJH, r0, show, order, row, 'ABCDEFGHI')
    fl = [i for i, f, _ in items if f]
    for col, key in zip('CDEFGHI', ('b_y0', 'b_m0', 'im', 'om', 'b_m1', 'iy', 'oy')):
        E[(ZJH, f'{col}{tr_}')] = sum(v.zh[i - 1][key] for i in fl)
    gtot = sum(v.zh[i - 1]['b_m1'] for i in fl)
    E[(ZJH, f'G{c.ROWS["zjh_chk"]}')] = xround(gtot - xl['m']['end'])
    x = c.ROWS['zjh_sel']
    if v.zjh_acc:
        A_ = next((i for i, a in enumerate(m.acc, 1) if isinstance(a['name'], str) and a['name'].lower() == tr(v.zjh_acc).lower()), 0)
    else:
        A_ = order[0] if order else 0
    E[(ZJH, f'L{x}')] = A_
    E[(ZJH, f'C{x}')] = '没有这个账户' if A_ == 0 else f'{tr_raw(m.acc[A_ - 1]["name"])}　{v.pname}　月初余额 {fmt_money(v.zh[A_ - 1]["b_m0"])}'
    d0 = c.ROWS['zjh_list']
    lst = []
    if A_ and v.vm:
        lst = [(j, r) for j, r in enumerate(m.zj[:CAP[ZJ]]) if r['ok'] == 1 and r['mi'] == v.vm and (r['acc_i'] == A_ or r['pe'] == A_)]
    bal = v.zh[A_ - 1]['b_m0'] if A_ else 0.0
    for k in range(1, RB.N_DET + 1):
        y = d0 + k - 1
        if k <= len(lst):
            j, r = lst[k - 1]
            amt = r['net'] if r['acc_i'] == A_ else -r['net']
            if r['p'] > 0:
                who = tr_raw(m.unit[r['p'] - 1]['name'])
            elif r['e'] > 0:
                who = tr_raw(m.emp[r['e'] - 1]['name'])
            elif r['pe'] > 0:
                who = '转' + ('出到 ' + tr_raw(m.acc[r['pe'] - 1]['name']) if r['acc_i'] == A_ else '入自 ' + tr_raw(m.acc[r['acc_i'] - 1]['name']))
            else:
                who = ''
            vr = v.rank['zj'][j][2]
            F, G = max(0.0, amt), max(0.0, -amt)
            bal = bal + F - G
            o = {'A': r['du'], 'B': f'记-{vr:03d}', 'C': tr_raw(r.get('memo')), 'D': tr_raw(m.cat[r['cat_i'] - 1]['name']) if r['cat_i'] > 0 else '',
                 'E': who, 'F': F, 'G': G, 'H': bal}
        else:
            o = {col: '' for col in 'ABCDEFGH'}
        for col, val in o.items():
            E[(ZJH, f'{col}{y}')] = val
    return gtot


def fmt_money(x):
    s = f'{abs(x):,.2f}'
    return ('-' if x < 0 and round(abs(x), 2) != 0 else '') + s


# ---------------------------------------------------------------- 费用明细
def _fym(E, c):
    m, v = c.m, c.v
    info = c.ROWS['fym']
    tr_, r0, show, fx = info['tot'], info['r0'], info['show'], info['fixed']
    items, data = [], {}
    for i, cat in enumerate(m.cat, 1):
        d = dict(name=tr_raw(cat['name']), ct=cat['ct'], pl=PL_ITEMS[cat['plc'] - 1] if cat['plc'] > 0 else '')
        for k in range(1, 13):
            mo = v.base + k
            if mo < 1 or mo > N_MON:
                d[f'm{k}'] = 0.0
                continue
            s = sum(-r['net'] for r in m.zj if r['fk'] == i * 1000 + mo)
            s += sum(N(r['amt']) for r in m.fy if r.get('nm1') == i * 1000 + mo)
            s += sum(r[f'am{k}'] for r in m.fy if r['cat_i'] == i and r['ok'] == 1)
            d[f'm{k}'] = (-1 if cat['ct'] == CT['收入'] else 1) * s
        flag = 1 if (cat['ok'] == 1 and cat['ct'] in (CT['费用'], CT['收入'])) else 0
        items.append((i, flag, N_CAT + 1 - i))
        data[i] = d
    order = ordered(items)
    cols = [CL(3 + k) for k in range(1, 13)]

    def row(i):
        d = data[i]
        o = {'A': d['name'], 'B': CAT_TYPES[max(1, d['ct']) - 1], 'C': d['pl']}
        for k in range(1, 13):
            o[cols[k - 1]] = d[f'm{k}']
        o['P'] = sum(d[f'm{k}'] for k in range(1, 13) if k <= v.mo)
        o['Q'] = sum(d[f'm{k}'] for k in range(1, 13))
        return o
    vis_rows(E, FYM, r0, show, order, row, ['A', 'B', 'C'] + cols + ['P', 'Q'])
    fl = [i for i, f, _ in items if f and data[i]['ct'] == CT['费用']]
    tot = {k: sum(data[i][f'm{k}'] for i in fl) for k in range(1, 13)}
    for k in range(1, 13):
        E[(FYM, f'{cols[k - 1]}{tr_}')] = tot[k]
    E[(FYM, f'P{tr_}')] = sum(tot[k] for k in range(1, 13) if k <= v.mo)
    E[(FYM, f'Q{tr_}')] = sum(tot.values())
    fixed = [lambda k: sum(x[4] for x in m.lines if x[0] == 'gz' and x[2] == 'A' and x[5] == v.base + k),
             lambda k: sum(r['commu'] for r in m.zs if r['mo'] == v.base + k),
             lambda k: sum(r[f'dp{k}'] for r in m.zc)]
    for j, fn in enumerate(fixed):
        x = fx + j
        vals = {}
        for k in range(1, 13):
            mo = v.base + k
            vals[k] = 0.0 if (mo < 1 or mo > N_MON) else xround(fn(k))
            E[(FYM, f'{cols[k - 1]}{x}')] = vals[k]
        E[(FYM, f'P{x}')] = sum(vals[k] for k in range(1, 13) if k <= v.mo)
        E[(FYM, f'Q{x}')] = sum(vals.values())


# ---------------------------------------------------------------- 工资汇总
def _gzh(E, c, bs):
    m, v = c.m, c.v
    info = c.ROWS['gzh']
    tr_, r0, show = info['tot'], info['r0'], info['show']
    items, data = [], {}
    for i, e in enumerate(m.emp, 1):
        d = dict(name=tr_raw(e['name']), seg=seg_name(e['seg_i']))
        gzr = [r for r in m.gz if r['ok'] == 1 and r['e'] == i and r['mi'] == v.vm] if v.vm else []
        for k in ('base', 'allow', 'bonus', 'ded', 'gross', 'ssp', 'tax', 'net', 'ssc'):
            d[k] = sum(N(r.get(k)) for r in gzr)
        key = K['pay'] * E4 + i
        d['paid'] = v.lsum({key}, months=lambda mo: mo == v.vm, slots={('zj', 'B')}) if v.vm else 0.0
        paid_sum = v.lsum({key}, months=lambda mo: 1 <= mo <= v.t1, slots={('zj', 'B'), ('gz', 'B')}) if v.t1 >= 1 else 0.0
        d['owe'] = N(e['w0']) - paid_sum
        flag = 1 if (e['ok'] == 1 and (d['gross'] != 0 or d['paid'] != 0 or abs(d['owe']) > 0.005)) else 0
        items.append((i, flag, N_YG + 1 - i))
        data[i] = d
    order = ordered(items)

    def row(i):
        d = data[i]
        o = {'A': d['name'], 'B': d['seg'], 'C': d['base'], 'D': d['allow'], 'E': d['bonus'], 'F': d['ded'], 'G': d['gross'], 'H': d['ssp'],
             'I': d['tax'], 'J': d['net'], 'K': d['ssc'], 'M': d['paid'], 'N': d['owe']}
        o['L'] = o['G'] + o['K']
        return o
    vis_rows(E, GZH, r0, show, order, row, 'ABCDEFGHIJKLMN')
    fl = [i for i, f, _ in items if f]
    for col, key in zip('CDEFGHIJK', ('base', 'allow', 'bonus', 'ded', 'gross', 'ssp', 'tax', 'net', 'ssc')):
        E[(GZH, f'{col}{tr_}')] = sum(data[i][key] for i in fl)
    E[(GZH, f'L{tr_}')] = sum(data[i]['gross'] + data[i]['ssc'] for i in fl)
    E[(GZH, f'M{tr_}')] = sum(data[i]['paid'] for i in fl)
    ntot = sum(data[i]['owe'] for i in fl)
    E[(GZH, f'N{tr_}')] = ntot
    E[(GZH, f'N{c.ROWS["gzh_chk"]}')] = xround(ntot - bs['m1']['pay'])


# ---------------------------------------------------------------- 科目余额表
def _kmb(E, c):
    m, v = c.m, c.v
    r0 = 7
    keys = [k for k, *_x in KM]
    acc_kinds = {'cash': [1], 'bank': [2], 'ocash': [3, 4, 5, 6]}
    lst = []
    for i, k in enumerate(keys):
        lst.append((i + 1, 0))
        if k in acc_kinds:
            for a in range(1, N_ACC + 1):
                ac = m.acc[a - 1]
                if ac['ok'] and ac['t'] in acc_kinds[k]:
                    lst.append((i + 1, a))
    n_rows = len(KM) + N_ACC
    tot = {col: 0.0 for col in 'CDEFGHIJ'}
    for j in range(n_rows):
        y = r0 + j
        if j < len(lst):
            ki, a = lst[j]
            code, name = KM[ki - 1][1], KM[ki - 1][2]
            if a == 0:
                d = v.kmd[keys[ki - 1]]
                o = {'A': code, 'B': name, 'C': max(0.0, d['b_m0']), 'D': max(0.0, -d['b_m0']), 'E': d['dm'], 'F': d['cm'], 'G': d['dy'],
                     'H': d['cy'], 'I': max(0.0, d['b_m1']), 'J': max(0.0, -d['b_m1'])}
                for col in 'CDEFGHIJ':
                    tot[col] += o[col]
            else:
                z = v.zh[a - 1]
                o = {'A': '　' + code, 'B': '　　' + tr_raw(m.acc[a - 1]['name']), 'C': max(0.0, z['b_m0']), 'D': max(0.0, -z['b_m0']),
                     'E': z['im'], 'F': z['om'], 'G': z['iy'], 'H': z['oy'], 'I': max(0.0, z['b_m1']), 'J': max(0.0, -z['b_m1'])}
        else:
            o = {col: '' for col in 'ABCDEFGHIJ'}
        for col, val in o.items():
            E[(KMB, f'{col}{y}')] = val
    for col in 'CDEFGHIJ':
        E[(KMB, f'{col}6')] = tot[col]
    E[(KMB, 'E4')] = xround(tot['I'] - tot['J'])
    ok = (abs(xround(tot['I'] - tot['J'])) < 0.005 and abs(tot['C'] - tot['D']) < 0.005 and abs(tot['E'] - tot['F']) < 0.005
          and abs(tot['G'] - tot['H']) < 0.005)
    E[(KMB, 'F4')] = '✓ 平衡' if ok else '✗ 不平'
    return xround(tot['I'] - tot['J'])


# ---------------------------------------------------------------- 凭证列表、记账凭证
def memo_of(c, x):
    m, v = c.m, c.v
    if x['zi'] == 1:
        r = m.zj[x['j'] - 1]
        mm = tr(r.get('memo'))
        if mm != '':
            return mm
        s = tr_raw(m.cat[r['cat_i'] - 1]['name']) if r['cat_i'] > 0 else '待查'
        if r['p'] > 0:
            s += ' ' + tr_raw(m.unit[r['p'] - 1]['name'])
        if tr(r.get('ref')) != '':
            s += ' ' + _str(r['ref'])
        return s
    T, j = x['T'], x['j']
    if T == 1:
        return '资产增加 ' + tr_raw(m.zc[j - 1].get('name'))
    if T == 2:
        return '资产处置 ' + tr_raw(m.zc[j - 1].get('name'))
    if T == 3:
        r = m.fy[j - 1]
        s = '费用登记 ' + tr_raw(m.cat[max(1, r['cat_i']) - 1]['name'])
        if r['p'] > 0:
            s += '（' + tr_raw(m.unit[r['p'] - 1]['name']) + '）'
        return s
    if T == 4:
        r = m.wt[j - 1]
        s = WT_KINDS[max(1, r['kind_i']) - 1]
        if r['p'] > 0:
            s += ' ' + tr_raw(m.unit[r['p'] - 1]['name'])
        return s
    if T == 5:
        r = m.gz[j - 1]
        return '计提工资 ' + tr_raw(m.emp[max(1, r['e']) - 1]['name']) + ' ' + v.pname
    if T == 6:
        return tr(m.sg[j - 1].get('memo'))
    return ['确认本月住宿收入（按晚分到本月的房费、本月离店的其他消费）', '本月离店订单的渠道佣金', '确认本月公寓租金',
            '计提本月折旧', '待摊费用本月摊销', '结转本月损益', '年末结转本年利润、股东取款'][T - 7]


def _pzl(E, c):
    v = c.v
    r0 = c.ROWS['pzl']
    names = [t[3] for t in SRC_T] + SYS_T
    bad = 0
    for h in range(1, N_VL + 1):
        y = r0 + h - 1
        if h <= len(v.vouchers):
            x = v.vouchers[h - 1]
            ok = abs(x['dr'] - x['cr']) < 0.005
            bad += 0 if ok else 1
            o = {'A': x['vno'], 'B': x['dt'], 'C': '记账' if x['zi'] == 1 else names[x['T'] - 1], 'D': memo_of(c, x), 'E': x['dr'],
                 'F': x['cr'], 'G': '✓' if ok else '✗ 不平'}
        else:
            o = {col: '' for col in 'ABCDEFG'}
        for col, val in o.items():
            E[(PZL, f'{col}{y}')] = val
    E[(PZL, 'A3')] = f'{c.m.name}　{v.pname}　记账凭证 {v.nji} 张，转账凭证 {v.nzh} 张'
    E[(PZL, 'E3')] = bad
    E[(PZL, 'H4')] = f'这个月有 {v.nji + v.nzh} 张，只列了前 {N_VL} 张' if v.nji + v.nzh > N_VL else ''
    return bad


def kname(m, k):
    if k <= 0:
        return ''
    ki, a = k // E4, k - (k // E4) * E4
    key, code, name, aux, side = KM[ki - 1]
    ax = {'': 0, 'acc': 1, 'unit': 2, 'emp': 3, 'cls': 5, 'seg': 6}[aux]
    if ax == 0 or (a == 0 and ax != 2):
        return name
    if ax == 1:
        s = tr_raw(m.acc[max(1, a) - 1]['name'])
    elif ax == 2:
        s = '（没有往来单位）' if a == 0 else tr_raw(m.unit[a - 1]['name'])
    elif ax == 3:
        s = tr_raw(m.emp[max(1, a) - 1]['name'])
    elif ax == 5:
        s = ASSET_CLS[max(1, a) - 1]
    else:
        s = SEGS[max(1, a) - 1]
    return name + '—' + s


def _pz(E, c):
    m, v = c.m, c.v
    NC, r0 = c.ROWS['pz']['nc'], c.ROWS['pz']['r0']
    vno = tr(v.pz_vno) if v.pz_vno else ''
    n_all = len(v.vouchers)
    if vno == '':
        q = 1 if n_all > 0 else 0
    else:
        q = next((h for h, x in enumerate(v.vouchers, 1) if x['vno'].lower() == vno.lower()), 0)
        if q == 0 and vno:
            # MATCH also looks at the empty rows of pzh_vno ("") — never equal to a typed vno
            q = 0
    E[(PZ, 'Q3')] = q
    if q == 0:
        E[(PZ, 'C3')] = '这个月没有凭证（或者没有这个凭证号）'
        E[(PZ, 'D4')] = ''
        lines = []
        x = None
    else:
        x = v.vouchers[q - 1]
        y, mo, d = ymd(x['dt'])
        E[(PZ, 'C3')] = f'{x["vno"]}　日期 {y:04d}-{mo:02d}-{d:02d}　附件 ___ 张'
        E[(PZ, 'D4')] = '借贷平衡 ✓' if abs(x['dr'] - x['cr']) < 0.005 else '借贷不平 ✗'
        if x['zi'] == 1:
            r = m.zj[x['j'] - 1]
            lines = [(r['kA'], r['aA']), (r['kB'], r['aB'])]
        elif x['T'] <= len(SRC_T):
            T, j = x['T'], x['j']
            if T == 6:
                gk = m.sg[j - 1]['gk']
                lines = [(r['kA'], r['amt']) for r in sorted([r for r in m.sg if r['gk'] == gk and r['ok'] == 1], key=lambda r: r['ln'])]
            else:
                src = {1: 'zc', 2: 'zc', 3: 'fy', 4: 'wt', 5: 'gz'}[T]
                sl = SRC_T[T - 1][4]
                got = {X: (key, amt) for s_, i, X, key, amt, mo_ in m.lines if s_ == src and i == j - 1}
                lines = [got.get(X, (0, 0.0)) for X in sl]
        else:
            st = x['T'] - len(SRC_T)
            lines = [(s_['k'], s_['amt']) for s_ in sorted([s_ for s_ in v.sys if s_['t'] == st and s_['nz']], key=lambda s_: s_['ln'])]
    cand = [(k, a) for k, a in lines[:NC] if k > 0]
    debits = [(k, a) for k, a in cand if a > 0.005]
    credits = [(k, a) for k, a in cand if a < -0.005]
    nsys = 0
    if x is not None and x['zi'] == 2 and x['T'] > len(SRC_T):
        nsys = sum(1 for s_ in v.sys if s_['t'] == x['T'] - len(SRC_T) and s_['nz'])
    E[(PZ, 'A4')] = f'这张凭证有 {nsys} 行分录，下面只列了前 {NC} 行（合计是全部的）' if nsys > NC else ''
    memo = memo_of(c, x) if x is not None else ''
    nl = len(debits) + len(credits)
    shown = debits + credits
    for rr in range(1, NC + 3):
        y = r0 + rr - 1
        if rr <= nl:
            k, a = shown[rr - 1]
            o = {'A': memo, 'B': KM[k // E4 - 1][1], 'C': kname(m, k), 'D': a if a > 0 else '', 'E': -a if a < 0 else ''}
        elif rr == nl + 1:
            o = {'A': '合　计', 'B': '', 'C': ''}
            if x:
                o.update(D=x['dr'], E=x['cr'])
        elif rr == nl + 2:
            o = {'A': '' if q == 0 else '制单：　　　审核：　　　记账：', 'B': '', 'C': '', 'D': '', 'E': ''}
        else:
            o = {col: '' for col in 'ABCDE'}
        for col, val in o.items():
            E[(PZ, f'{col}{y}')] = val


# ---------------------------------------------------------------- 首页
def _home(E, c, lr, yt, bs, xl, kmb, pzl):
    m, v, ROWS = c.m, c.v, c.ROWS
    E[(HOME, 'A2')] = m.name
    E[(HOME, 'E4')] = f' 看：{v.pname}（空着＝最后记账的那个月）'
    x = ROWS['home_kpi']
    kp = [(lr['m'][1], lr['y'][1], bs['m1']['cash']), (lr['m'][2], lr['y'][2], bs['m1']['ar']),
          (lr['m'][3] + lr['m'][4], lr['y'][3] + lr['y'][4], bs['m1']['adv']), (yt[('m', 4)]['gp'], yt[('y', 4)]['gp'], bs['m1']['dep']),
          (lr['m'][9], lr['y'][9], bs['m1']['ap']), (lr['m'][RA.NP], lr['y'][RA.NP], bs['m1']['re'])]
    for i, (b_, c_, f_) in enumerate(kp):
        E[(HOME, f'B{x + i}')] = b_
        E[(HOME, f'C{x + i}')] = c_
        E[(HOME, f'F{x + i}')] = f_
    x = ROWS['home_kp']
    for i, k in enumerate(['av', 'sn', 'ld', 'occ', 'adr', 'revpar']):
        E[(HOME, f'B{x + i}')] = yt[('m', 1)][k]
        E[(HOME, f'C{x + i}')] = yt[('m', 2)][k]
        E[(HOME, f'D{x + i}')] = yt[('m', 4)][k]
    cnt = counts(m)
    r_a, r_b = ROWS['home_chk']
    mirrors = {ZJ: m.zj, ZS: m.zs, GY: m.gy, ZC: m.zc, FY: m.fy, WT: m.wt, GZ: m.gz, SG: m.sg}
    for i, sh in enumerate(COUNT_SHEETS):
        y = r_a + i
        E[(HOME, f'B{y}')] = cnt[f'红字_{sh}']
        E[(HOME, f'C{y}')] = cnt[f'注意_{sh}']
        if sh in LIGHT:
            rows = mirrors[sh]
            over = max(0, cnt[f'已用_{sh}'] - sum(r['flag'] for r in rows[:CAP[sh]]))
            E[(HOME, f'D{y}')] = 0
            E[(HOME, f'E{y}')] = over
            E[(HOME, f'F{y}')] = f'录入本有 {over} 行报表本读不到：照使用说明把「{MIRROR[sh]}」加长' if over > 0 else ''
        else:
            E[(HOME, f'D{y}')] = 0
            E[(HOME, f'E{y}')] = 0
            E[(HOME, f'F{y}')] = ''
    A = m.asof
    r1, _r2 = ROWS['home_rem']
    zs = m.zs[:CAP[ZS]]
    gy = m.gy[:CAP[GY]]
    rem = [xround(sum(r['owe'] for r in gy)), sum(1 for r in gy if r['owe'] > 0.005),
           sum(1 for r in gy if r['lf'] == 1 and A <= r['e'] < A + SOON),
           sum(1 for r in zs if r['df'] == 1 and r['dep'] > 0.005 and r['d2'] <= A), sum(r['od'] for r in zs),
           xround(sum(r['unpaid'] for r in zs if r['od'] == 1))]
    for i, val in enumerate(rem):
        E[(HOME, f'B{r1 + i}')] = val
    c1, _c2 = ROWS['home_checks']
    chk = [bs['m1']['ta'] - bs['m1']['tle'], kmb, pzl, xl['m']['chk'], yt[('m', 4)]['np'] - lr['m'][RA.NP], v.kmd['susp']['b_m1']]
    for i, val in enumerate(chk):
        E[(HOME, f'B{c1 + i}')] = xround(val)
