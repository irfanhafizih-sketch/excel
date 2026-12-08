"""Expected values of the A115 additions, put on their cells: the order book (平台基础资料, 平台统计, 订单汇总), the report's 订单镜像 and
售电底稿, and the four new reports (峰平谷月度分析, 客户分析, 充电枪分析, 微信对账). checks(wb, M) returns (label, got, want, tol) like tview115."""
import calendar
import datetime as dt
from layout115 import *
from rbase115 import (ROWS, OBM, OBMc, OBM_MIRROR, OBM_MKEYS, SDD, SDDc, SDD_KEYS, FPG, KHF, QGF, WXD, D0, N_SDD, OB_ND)
import order115 as OBK
import report115e as RE
from tmodel115 import rnd, div, serial, N, tr, isnum, eomonth
from tview115 import Checker, val, same, name_ref

FPG_T = RE.FPG_T


def dser(d):
    return serial(d) if isinstance(d, dt.date) else (d or 0)


def ifz(a, b):
    """IFERROR(a/b,"")"""
    return '' if abs(b) < 1e-12 else a / b


def round_err(a, b, nd=2):
    """IFERROR(ROUND(a/b,nd),0) style: 0 when b is 0"""
    return 0 if abs(b) < 1e-12 else rnd(a / b, nd)


# ===================================================================== 订单本
def order_checks(C, M):
    ob = M.ob
    J = OBc
    for b in ob.B:
        r = OB0 + b['b'] - 1
        C.eq(f'绑定提示 {b["b"]}', OJ, f'{J["btip"]}{r}', b['tip'])
        C.eq(f'绑定 first {b["b"]}', OJ, f'{J["bfirst"]}{r}', b['first'])
        C.eq(f'绑定 ok {b["b"]}', OJ, f'{J["bok"]}{r}', b['ok'])
        C.eq(f'绑定 授信 {b["b"]}', OJ, f'{J["bsx"]}{r}', rnd(b['sx']) if b['first'] else '')
        C.eq(f'绑定 微信 {b["b"]}', OJ, f'{J["bwx"]}{r}', rnd(b['wx']) if b['first'] else '')
    for g in ob.G:
        r = OB0 + g['g'] - 1
        C.eq(f'枪提示 {g["g"]}', OJ, f'{J["gtip"]}{r}', g['tip'])
        C.eq(f'枪 first {g["g"]}', OJ, f'{J["gfirst"]}{r}', g['first'])
        C.eq(f'枪 电量 {g["g"]}', OJ, f'{J["gkwh"]}{r}', g['kwh'] if g['first'] else '', tol=0.0006)
    # 平台统计
    S = OBK.STc
    tots = {}
    ntips = 0
    for x in ob.M:
        r = OB0 + x['i'] - 1
        st = ob.stats(x)
        C.eq(f'平台统计 月份 {x["i"]}', OT, f'{S["md"]}{r}', serial(x['md']))
        for k in ('n', 'kj', 'kp', 'kf', 'kv', 'kd', 'kwh', 'fe', 'fs', 'disc', 'amt', 'sx', 'wx', 'paid', 'fee', 'net', 'dif', 'ub', 'tip'):
            C.eq(f'平台统计 {k} {x["ym"]}', OT, f'{S[k]}{r}', st[k], tol=0.0006 if k.startswith('k') else 0.005)
            if k != 'tip':
                tots[k] = tots.get(k, 0) + (st[k] if isnum(st[k]) else 0)
        chk = ob.chk.get(x['ym'])
        tots['chk'] = tots.get('chk', 0) + (chk if isnum(chk) else 0)
        ntips += 1 if st['tip'] else 0
    rt = OB0 + len(ob.M)
    for k, v in tots.items():
        C.eq(f'平台统计 合计 {k}', OT, f'{S[k]}{rt}', v, tol=0.0006 if k.startswith('k') else 0.005)
    C.eq('平台统计 合计提示', OT, f'{S["tip"]}{rt}', '' if ntips == 0 else f'有 {ntips} 个月有提示')
    # 订单汇总 ① 月表
    MC = OBK.MC
    for x in ob.M:
        rr = OBK.m_row(x['i'])
        lab = f'{x["ym"]}'
        for r_ in range(1, OB_HMAX + 1):
            want = sum(1 for (r, c), v in x['cells'].items() if r == r_ and v == OB_ANCHOR)
            C.eq(f'汇总 h{r_} {lab}', OH, f'{MC["h" + str(r_)]}{rr}', want)
        C.eq(f'汇总 hr {lab}', OH, f'{MC["hr"]}{rr}', x['hr'])
        for k in OBF:
            C.eq(f'汇总 p_{k} {lab}', OH, f'{MC["p_" + k]}{rr}', x['p'][k])
        for k in ('ok', 'hn', 'over', 'nall', 'nsx', 'nwx', 'inm', 'other', 'amt', 'disc', 'fe', 'fs', 'kwh', 'kj', 'kp', 'kf', 'kv', 'kd', 'mins',
                  'amt_sx', 'disc_sx', 'fe_sx', 'fs_sx', 'kwh_sx', 'amt_wx', 'disc_wx', 'fe_wx', 'fs_wx', 'kwh_wx', 'paid_wx', 'fee',
                  'b_n', 'b_amt', 'b_disc', 'b_fe', 'b_fs', 'b_kwh', 'ub_n', 'ub_amt', 'ub_disc', 'ub_fe', 'ub_fs', 'ub_kwh',
                  'g_n', 'g_kwh', 'g_amt', 'ug_n', 'ug_kwh', 'ug_amt', 'oth_n', 'oth_amt', 'has'):
            C.eq(f'汇总 {k} {lab}', OH, f'{MC[k]}{rr}', x[k], tol=0.0006 if 'kwh' in k or k[0] == 'k' else 0.005)
    # ② 日表（有订单的月份 + 前后各一天）
    DC = OBK.DC
    for k_, d in enumerate(ob.days):
        if not ob.M[d['i'] - 1]['has']:
            continue
        rr = D0 + k_
        for key in ('i', 'g', 'wx', 'nwx', 'fee'):
            C.eq(f'日表 {key} {d["d"]}', OH, f'{DC[key]}{rr}', d[key])
    # ⑤ 客户长表 ⑥ 充电枪长表
    CLC, GLC = OBK.CLC, OBK.GLC
    for k_ in range(1, min(N_CL, len(ob.CL) + 2) + 1):
        rr = D0 + k_ - 1
        e = ob.CL[k_ - 1] if k_ <= len(ob.CL) else None
        C.eq(f'客户长表 b {k_}', OH, f'{CLC["b"]}{rr}', e['b'] if e else 0)
        C.eq(f'客户长表 i {k_}', OH, f'{CLC["i"]}{rr}', e['i'] if e else 0)
        C.eq(f'客户长表 md {k_}', OH, f'{CLC["md"]}{rr}', serial(e['md']) if e else '')
        C.eq(f'客户长表 name {k_}', OH, f'{CLC["name"]}{rr}', e['name'] if e else '')
        for key in OBK.BMEAS:
            C.eq(f'客户长表 {key} {k_}', OH, f'{CLC[key]}{rr}', e[key] if e else 0, tol=0.0006 if 'kwh' in key else 0.005)
    C.eq('客户长表 need', OH, f'{CLC["k"]}3', ob.cl_need)
    for k_ in range(1, min(N_GL, len(ob.GL) + 2) + 1):
        rr = D0 + k_ - 1
        e = ob.GL[k_ - 1] if k_ <= len(ob.GL) else None
        C.eq(f'枪长表 gi {k_}', OH, f'{GLC["gi"]}{rr}', e['gi'] if e else 0)
        C.eq(f'枪长表 i {k_}', OH, f'{GLC["i"]}{rr}', e['i'] if e else 0)
        C.eq(f'枪长表 no {k_}', OH, f'{GLC["no"]}{rr}', e['no'] if e else '')
        for key in OBK.GMEAS:
            C.eq(f'枪长表 {key} {k_}', OH, f'{GLC[key]}{rr}', e[key] if e else 0, tol=0.0006 if key == 'kwh' else 0.005)
    C.eq('枪长表 need', OH, f'{GLC["k"]}3', ob.gl_need)


# ===================================================================== 订单镜像、售电底稿
def obm_checks(C, M, wb):
    ob = M.ob
    c = OBMc
    for pm in M.pt:
        x = pm['x']
        rr = D0 + pm['i'] - 1
        for k in OBM_MIRROR:
            want = serial(x['md']) if k == 'md' else x[k]
            C.eq(f'镜像 o_{k} {x["ym"]}', OBM, f'{c["o_" + k]}{rr}', want, tol=0.0006 if 'kwh' in k or k[0] == 'k' else 0.005)
        C.eq(f'镜像 me {x["ym"]}', OBM, f'{c["me"]}{rr}', serial(x['me']))
        C.eq(f'镜像 mi {x["ym"]}', OBM, f'{c["mi"]}{rr}', pm['mi'])
        C.eq(f'镜像 ok {x["ym"]}', OBM, f'{c["ok"]}{rr}', pm['ok'])
        for k, src in (('kj', 'kj'), ('kp', 'kp'), ('kf', 'kf'), ('kv', 'kv'), ('kwh', 'kwh'), ('fee_e', 'fe'), ('fee_s', 'fs'),
                       ('coupon', 'cp'), ('dother', 'do'), ('paid', 'paid')):
            C.eq(f'镜像 {k} {x["ym"]}', OBM, f'{c[k]}{rr}', pm[src], tol=0.0006 if k.startswith('k') else 0.005)
    for b in M.ob.B:
        rr = D0 + b['b'] - 1
        C.eq(f'镜像 绑定名称 {b["b"]}', OBM, f'{c["bname"]}{rr}', b['name'])
        C.eq(f'镜像 绑定单位 {b["b"]}', OBM, f'{c["bunit"]}{rr}', b['unit'])
        C.eq(f'镜像 绑定 ok {b["b"]}', OBM, f'{c["bok"]}{rr}', b['ok'])
        C.eq(f'镜像 绑定 p {b["b"]}', OBM, f'{c["bp"]}{rr}', b['p'])
    for g in M.ob.G:
        rr = D0 + g['g'] - 1
        C.eq(f'镜像 枪 {g["g"]}', OBM, f'{c["gno"]}{rr}', g['no'])
        C.eq(f'镜像 枪名 {g["g"]}', OBM, f'{c["gname"]}{rr}', g['name'])
        C.eq(f'镜像 枪类型 {g["g"]}', OBM, f'{c["gtype"]}{rr}', g['type'])
        C.eq(f'镜像 枪功率 {g["g"]}', OBM, f'{c["gkw"]}{rr}', g['kw'])
        C.eq(f'镜像 枪 ok {g["g"]}', OBM, f'{c["gok"]}{rr}', g['ok'])
    for k_, d in enumerate(ob.days):
        if not ob.M[d['i'] - 1]['has']:
            continue
        rr = D0 + k_
        C.eq(f'镜像 日 {d["d"]}', OBM, f'{c["d_d"]}{rr}', serial(d['d']))
        for key in ('wx', 'nwx', 'fee'):
            C.eq(f'镜像 日 {key} {d["d"]}', OBM, f'{c["d_" + key]}{rr}', d[key])
        C.eq(f'镜像 日 mi {d["d"]}', OBM, f'{c["d_mi"]}{rr}', M.mon(d['d']))
    for k_ in range(1, min(N_GL, len(ob.GL) + 2) + 1):
        rr = D0 + k_ - 1
        e = ob.GL[k_ - 1] if k_ <= len(ob.GL) else None
        C.eq(f'镜像 枪长表 gi {k_}', OBM, f'{c["l_gi"]}{rr}', e['gi'] if e else 0)
        C.eq(f'镜像 枪长表 mi {k_}', OBM, f'{c["l_mi"]}{rr}', M.mon(e['md']) if e else 0)
        for key in OBK.GMEAS:
            C.eq(f'镜像 枪长表 {key} {k_}', OBM, f'{c["l_" + key]}{rr}', e[key] if e else 0, tol=0.0006 if key == 'kwh' else 0.005)
    sets = {'obm_rate': M.orate, 'obm_wxunit': M.wxunit, 'obm_start': serial(dt.date(*OB_START, 1)), 'obm_wxp': M.wxp,
            'obm_feecat': M.feecat, 'obm_clneed': ob.cl_need, 'obm_glneed': ob.gl_need, 'obm_last': M.obm_last}
    for name, want in sets.items():
        sh, ref = name_ref(wb, name)
        C.eq(f'镜像 {name}', sh, ref, want, tol=0.0000001 if name == 'obm_rate' else 0.005)


def sdd_checks(C, M):
    c = SDDc
    for r in M.sd:
        rr = D0 + r['i'] - 1
        lab = f'售电底稿 {r["i"]}'
        want = {'src': r['src'], 'b': r['b'], 'bname': r['bname'], 'md': dser(r['md']), 'mr': r['mr'], 'party': r['party'],
                'period': r['period'], 'memo': r['memo'], 'kwh': r['kwh'], 'order': r['order'], 'fee_e': r['fe'], 'fee_s': r['fs'],
                'disc': r['disc'], 'ae': r['ae'], 'as_': r['as_'], 'bnow': r['bnow'], 'du': r['du'], 'mi': r['mi'], 'p_i': r['p'],
                'ok': r['ok'], 'sk': r['sk'], 'pk': r['pk'], 'bk': r['bk'], 'vk': r['vk'], 'wk': r['wk'], 'wfee': r['wfee'], 'ck': r['ck'],
                'amt': r['amt'], 'rv': r['rv']}
        for s_ in SD_SLOTS:
            k, m, v = r['sl'][s_]
            want['k' + s_], want['m' + s_], want['v' + s_] = k, m, v
        for k in ('n_sx', 'n_wx', 'amt_wx', 'kwh_wx', 'fs_wx', 'paid_wx', 'kwh_sx', 'fs_sx'):
            want[k] = r[k]
        assert set(want) == set(SDD_KEYS), set(SDD_KEYS) ^ set(want)
        for k, w in want.items():
            C.eq(f'{lab} {k}', SDD, f'{c[k]}{rr}', w, tol=0.0006 if k.startswith('kwh') else 0.005)


# ===================================================================== 峰平谷月度分析
def fpg_checks(C, M):
    Y, y0 = M.Y, M.y
    D_, T_ = ROWS['fpg_m'], ROWS['fpg_t']
    H = []
    for i in range(1, 13):
        m = (y0 - M.open.year) * 12 + i - M.open.month + 1
        g = lambda k: Y[m][k] if 1 <= m <= N_MON else 0
        h = dict(P=m, Q=serial(dt.date(y0, i, 1)), R=g('kpt'), S=g('kout'), U=g('kpf'), V=g('kpv'), W=g('re') + g('rs'), X=g('ce'),
                 Y=g('cb'), Z=g('cd') + g('co'), AB=g('kbuy'), AC=g('kbp'), AD=g('kbf'), AE=g('kbv'))
        h['T'] = max(0, h['R'] - h['U'] - h['V'])
        h['AA'] = h['T'] + h['U'] + h['V']
        h['AF'] = h['X'] + h['Y'] + h['Z']
        H.append(h)
        x = D_ + i - 1
        for k in ('P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC', 'AD', 'AE', 'AF'):
            C.eq(f'峰平谷 {k} {i}', FPG, f'{k}{x}', h[k], tol=0.0006 if k in ('R', 'S', 'T', 'U', 'V', 'AA', 'AB', 'AC', 'AD', 'AE') else 0.005)
    # 分时明细
    det = {}
    for i, h in enumerate(H, 1):
        rows = []
        bsum = h['AC'] + h['AD'] + h['AE']
        for k, lab in enumerate(FPG_T):
            q, bq = (h['T'], h['U'], h['V'])[k], (h['AC'], h['AD'], h['AE'])[k]
            if k < 2:
                e = round_err(h['W'] * q, h['AA'])
                gg = round_err(h['X'] * bq, bsum)
                hh = round_err(h['Y'] * q, h['AA'])
                ii = round_err(h['Z'] * q, h['AA'])
            else:
                e = 0 if h['AA'] == 0 else h['W'] - rows[0]['E'] - rows[1]['E']
                gg = 0 if bsum == 0 else h['X'] - rows[0]['G'] - rows[1]['G']
                hh = 0 if h['AA'] == 0 else h['Y'] - rows[0]['H'] - rows[1]['H']
                ii = 0 if h['AA'] == 0 else h['Z'] - rows[0]['I'] - rows[1]['I']
            r = dict(B=h['Q'], C=lab, D=q, E=e, F=ifz(e, h['W']), G=gg, H=hh, I=ii)
            r['J'] = r['E'] - r['G'] - r['H'] - r['I']
            r['K'] = ifz(r['J'], r['E'])
            r['L'] = ifz(r['J'], r['D'])
            r['M'] = '' if h['W'] == 0 else ('无分时电量' if h['AA'] == 0 else '售电量占比')
            r['N'] = '' if h['X'] == 0 else ('无分时电量' if bsum == 0 else '购电量占比')
            rows.append(r)
            x = T_ + 3 * (i - 1) + k
            for col_, w in r.items():
                C.eq(f'峰平谷明细 {col_} {i}{lab}', FPG, f'{col_}{x}', w, tol=0.0006 if col_ == 'D' else 0.000002 if col_ in 'FKL' else 0.005)
        det[i] = rows
    # 月度经营分析
    for i, h in enumerate(H, 1):
        x = D_ + i - 1
        cc, dd = h['W'], h['AF']
        e = cc - dd
        prev = H[i - 2]['W'] if i > 1 else 0
        bsum = h['AC'] + h['AD'] + h['AE']
        jtxt = ('无记录' if cc + dd == 0 else '无分时售电量，金额列入未分配' if h['AA'] == 0 else
                '无分时购电量，电度成本未分配' if bsum == 0 else '本月毛利为负' if e < 0 else '按电量占比分配')
        want = dict(B=h['Q'], C=cc, D=dd, E=e, F=ifz(e, cc), G=('' if i == 1 or cc == 0 or prev == 0 else cc / prev - 1),
                    H=det[i][2]['F'], I=('' if h['AB'] == 0 else 1 - h['S'] / h['AB']), J=jtxt)
        for col_, w in want.items():
            C.eq(f'峰平谷月度 {col_} {i}', FPG, f'{col_}{x}', w, tol=0.000002 if col_ in 'FGHI' else 0.005)
    # 年度累计
    tot = dict(C=sum(h['S'] for h in H), D=sum(h['W'] for h in H), F=sum(h['X'] for h in H), G=sum(h['Y'] for h in H),
               H=sum(h['Z'] for h in H))
    yr = {}
    for k, lab in enumerate(FPG_T):
        yr[lab] = {col_: sum(det[i][k][src] for i in range(1, 13)) for col_, src in (('C', 'D'), ('D', 'E'), ('F', 'G'), ('G', 'H'), ('H', 'I'))}
    yr['未分配'] = {col_: tot[col_] - sum(yr[lab][col_] for lab in FPG_T) for col_ in 'CDFGH'}
    yr['合计'] = tot
    for k, lab in enumerate(FPG_T + ['未分配', '合计']):
        x = 11 + k
        v = dict(yr[lab])
        v['E'] = ifz(v['D'], tot['D'])
        v['I'] = v['F'] + v['G'] + v['H']
        v['J'] = v['D'] - v['I']
        v['K'] = ifz(v['J'], v['D'])
        v['L'] = ifz(v['J'], v['C'])
        for col_, w in v.items():
            C.eq(f'峰平谷年度 {col_} {lab}', FPG, f'{col_}{x}', w, tol=0.0006 if col_ == 'C' else 0.000002 if col_ in 'EKL' else 0.006)


# ===================================================================== 客户分析
def khf_rows(M):
    cur, ys, e = M.cur, M.ys, M.e
    ins = lambda m, y: (m == cur) if y == 'm' else (ys <= m <= e)
    rows1 = [r for r in M.sd if r['src'] == 1]
    out = []
    for j in range(1, RE.N_KH + 1):
        z = dict(j=j)
        if j <= N_BIND + 1:
            b = j
            rs = [r for r in rows1 if r['b'] == b]
            if j <= N_BIND:
                bb = M.ob.B[j - 1]
                z['name'] = bb['name']
                z['unit'] = bb['unit'] if bb['name'] else ''
                for sfx in ('m', 'y'):
                    rr = [r for r in rs if ins(r['mr'], sfx)]
                    z['n' + sfx] = sum(r['n_sx'] + r['n_wx'] for r in rr)
                    z['k' + sfx] = sum(r['kwh_sx'] + r['kwh_wx'] for r in rr)
                    z['rv' + sfx] = sum(r['order'] + r['paid_wx'] for r in rr)
                    z['fs' + sfx] = sum(r['fs_sx'] + r['fs_wx'] for r in rr)
                rm = [r for r in rs if ins(r['mr'], 'm')]
                z['sxm'] = sum(r['order'] for r in rm)
                z['wxm'] = sum(r['paid_wx'] for r in rm)
            else:
                z['name'] = '散客（没有集团名称）'
                z['unit'] = M.wxunit if M.wxp > 0 else ''
                for sfx in ('m', 'y'):
                    rr = [r for r in rs if ins(r['mr'], sfx)]
                    z['n' + sfx] = sum(r['n_wx'] for r in rr)
                    z['k' + sfx] = sum(r['kwh_wx'] for r in rr)
                    z['rv' + sfx] = sum(r['paid_wx'] for r in rr)
                    z['fs' + sfx] = sum(r['fs_wx'] for r in rr)
                z['sxm'] = 0
                z['wxm'] = sum(r['paid_wx'] for r in rs if ins(r['mr'], 'm'))
        else:
            z['name'] = '其他（没绑定的集团、别的支付方式）'
            z['unit'] = '待查'
            pts = lambda sfx: [p for p in M.pt if p['ok'] and ins(p['mi'], sfx)]
            sdr = lambda sfx: [r for r in M.sd if r['src'] < 5 and r['mi'] > 0 and ins(r['mi'], sfx)]
            tot = {'nm': sum(p['x']['nall'] for p in pts('m')), 'ny': sum(p['x']['nall'] for p in pts('y')),
                   'km': sum(p['kwh'] for p in M.pt if ins(p['mi'], 'm')), 'ky': sum(p['kwh'] for p in M.pt if ins(p['mi'], 'y')),
                   'rvm': sum(r['rv'] for r in sdr('m')), 'rvy': sum(r['rv'] for r in sdr('y')),
                   'fsm': sum(p['fs'] for p in M.pt if ins(p['mi'], 'm')), 'fsy': sum(p['fs'] for p in M.pt if ins(p['mi'], 'y'))}
            for k, v in tot.items():
                z[k] = rnd(v - sum(o[k] for o in out), 4)
            z['sxm'] = sum(r['order'] for r in M.sd if r['src'] == 4 and r['mi'] == cur and cur > 0)
            z['wxm'] = z['rvm'] - z['sxm']
        act = z['ny'] != 0 or abs(z['rvy']) > 0.005 or abs(z['ky']) > 0.0001 or z['nm'] != 0
        z['f'] = 1 if z['name'] != '' and act else 0
        out.append(z)
    c = 0
    for z in out:
        c += z['f']
        z['cum'] = c
    return out


def khf_checks(C, M):
    K = khf_rows(M)
    c = RE.KHc
    for z in K:
        x = RE.KH0 + z['j'] - 1
        for k in RE.KH_KEYS:
            C.eq(f'客户分析辅助 {k} {z["j"]}', KHF, f'{c[k]}{x}', z[k], tol=0.0006 if k in ('km', 'ky') else 0.005)
    first = ROWS['khf_first']
    lst = [z for z in K if z['f']]
    srv = sum(z['rvm'] for z in K)
    sry = sum(z['rvy'] for z in K)
    tot = {}
    for k_, z in enumerate(lst):
        y = first + k_
        row = dict(A=z['name'], B=z['unit'], C=z['nm'], D=z['km'], E=z['sxm'], F=z['wxm'], G=z['rvm'], H=z['fsm'],
                   I=('' if abs(srv) < 0.005 else z['rvm'] / srv), J=z['ny'], K=z['ky'], L=z['rvy'],
                   M=('' if abs(sry) < 0.005 else z['rvy'] / sry), N=div(z['rvy'], z['ky']))
        for col_, w in row.items():
            C.eq(f'客户分析 {col_} {z["name"]}', KHF, f'{col_}{y}', w, tol=0.0006 if col_ in 'DK' else 0.000002 if col_ in 'IMN' else 0.005)
            if col_ in 'CDEFGHJKL':
                tot[col_] = tot.get(col_, 0) + w
    C.eq('客户分析 空行', KHF, f'A{first + len(lst)}', '')
    for col_, w in tot.items():
        C.eq(f'客户分析 合计 {col_}', KHF, f'{col_}{first - 1}', w, tol=0.0006 if col_ in 'DK' else 0.005)
    C.eq('客户分析 合计 I', KHF, f'I{first - 1}', '' if tot.get('G', 0) == 0 else 1)
    C.eq('客户分析 合计 N', KHF, f'N{first - 1}', div(tot.get('L', 0), tot.get('K', 0)), tol=0.000002)
    # ② 选一个客户（黄格空＝第一个）
    xs = ROWS['khf_sel']
    jj = lst[0]['j'] if lst else 0
    C.eq('客户分析② 第几个', KHF, f'C{xs}', jj)
    if jj == 0:
        dtxt = '（没有这个客户）'
    elif jj > N_BIND + 1:
        dtxt = '「其他」没有按月的明细'
    else:
        dtxt = K[jj - 1]['name'] + '：' + K[jj - 1]['unit']
    C.eq('客户分析② 名称', KHF, f'D{xs}', dtxt)
    ok_ = 0 < jj <= N_BIND + 1
    bsel = jj if jj <= N_BIND else N_BIND + 1
    tt = dict(B=0, C=0, D=0, E=0, F=0, G=0)
    for i in range(1, 13):
        y = xs + 1 + i
        m = M.ym(i)
        rs = [r for r in M.sd if r['src'] == 1 and r['b'] == bsel and r['mr'] == m] if ok_ else []
        sx_on = jj <= N_BIND
        v = dict(B=sum((r['n_sx'] if sx_on else 0) + r['n_wx'] for r in rs), C=sum((r['kwh_sx'] if sx_on else 0) + r['kwh_wx'] for r in rs),
                 D=sum(r['order'] for r in rs) if sx_on else 0, E=sum(r['paid_wx'] for r in rs),
                 G=sum((r['fs_sx'] if sx_on else 0) + r['fs_wx'] for r in rs))
        v['F'] = v['D'] + v['E']
        v['H'] = div(v['F'], v['C'])
        for col_, w in v.items():
            C.eq(f'客户分析② {col_} {i}月', KHF, f'{col_}{y}', w, tol=0.0006 if col_ == 'C' else 0.000002 if col_ == 'H' else 0.005)
            if col_ in tt:
                tt[col_] += w
    y = xs + 14
    for col_, w in tt.items():
        C.eq(f'客户分析② 全年 {col_}', KHF, f'{col_}{y}', w, tol=0.0006 if col_ == 'C' else 0.005)
    C.eq('客户分析② 全年每度', KHF, f'H{y}', div(tt['F'], tt['C']), tol=0.000002)


# ===================================================================== 充电枪分析
def qgf_checks(C, M):
    cur, ys, e = M.cur, M.ys, M.e
    ins = lambda m, y: (m == cur) if y == 'm' else (ys <= m <= e)
    GL = M.ob.GL
    out = []
    for g in range(1, RE.N_QG + 1):
        z = dict(g=g)
        if g <= N_GUN:
            gg = M.ob.G[g - 1]
            z['no'] = gg['no']
            z['name'] = gg['name']
            z['type'] = '' if not gg['no'] else (gg['type'] if gg['type'] else '没填类型')
            z['kw'] = gg['kw']
            z['ok'] = gg['ok']
            for sfx in ('m', 'y'):
                rs = [r for r in GL if r['gi'] == g and ins(M.mon(r['md']), sfx)] if gg['ok'] else []
                for k, src in (('n', 'n'), ('k', 'kwh'), ('a', 'amt'), ('f', 'fs')):
                    z[k + sfx] = sum(r[src] for r in rs)
            z['f'] = 1 if gg['ok'] and gg['no'] else 0
        else:
            z.update(no='（没登记的枪）', name='', type='没登记的枪', kw=0, ok=1)
            for sfx in ('m', 'y'):
                pts = [p for p in M.pt if p['ok'] and ins(p['mi'], sfx)]
                for k, src in (('n', 'nall'), ('k', 'kwh'), ('a', 'amt'), ('f', 'fs')):
                    tot = sum((p['kwh'] if src == 'kwh' else p['x'][src]) for p in pts)
                    z[k + sfx] = rnd(tot - sum(o[k + sfx] for o in out), 4)
            z['f'] = 1 if z['ny'] != 0 or abs(z['ky']) > 0.0001 else 0
        out.append(z)
    c = 0
    for z in out:
        c += z['f']
        z['cum'] = c
    cc = RE.QGc
    for z in out:
        x = 6 + z['g'] - 1
        for k in RE.QG_KEYS:
            C.eq(f'充电枪辅助 {k} {z["g"]}', QGF, f'{cc[k]}{x}', z[k], tol=0.0006 if k in ('km', 'ky') else 0.005)
    days_y = max(1, serial(M.month_end) - max(serial(dt.date(M.y, 1, 1)), serial(M.open)) + 1)
    C.eq('充电枪 本年天数', QGF, 'Z2', days_y)
    first = ROWS['qgf_first']
    lst = [z for z in out if z['f']]
    sky = sum(z['ky'] for z in out)
    tot = {}
    for k_, z in enumerate(lst):
        y = first + k_
        kw = z['kw']
        row = dict(A=z['no'], B=z['name'], C=z['type'], D=('' if kw == 0 else kw), E=z['nm'], F=z['km'], G=z['am'], H=z['fm'],
                   I=('' if kw <= 0 else z['km'] / (kw * 24 * M.days_in)), J=z['ny'], K=z['ky'], L=z['ay'], M=z['fy'],
                   N=('' if kw <= 0 else z['ky'] / (kw * 24 * days_y)), O=('' if abs(sky) < 0.0001 else z['ky'] / sky))
        for col_, w in row.items():
            C.eq(f'充电枪 {col_} {z["no"]}', QGF, f'{col_}{y}', w, tol=0.0006 if col_ in 'FK' else 0.000002 if col_ in 'INO' else 0.005)
            if col_ in 'DEFGHJKLM':
                tot[col_] = tot.get(col_, 0) + (w if isnum(w) else 0)
    for col_, w in tot.items():
        C.eq(f'充电枪 合计 {col_}', QGF, f'{col_}{first - 1}', w, tol=0.0006 if col_ in 'FK' else 0.005)
    d5 = tot.get('D', 0)
    C.eq('充电枪 合计 I', QGF, f'I{first - 1}', '' if d5 <= 0 else tot.get('F', 0) / (d5 * 24 * M.days_in), tol=0.000002)
    C.eq('充电枪 合计 N', QGF, f'N{first - 1}', '' if d5 <= 0 else tot.get('K', 0) / (d5 * 24 * days_y), tol=0.000002)
    # ② 按类型
    x0 = ROWS['qgf_type']
    tt = {}
    for k_, t in enumerate(RE.QG_TYPES):
        y = x0 + k_
        zs = [z for z in out if z['type'] == t and z['f'] == 1]
        v = dict(B=(len(zs) if t != '没登记的枪' else ''), C=sum(z['kw'] for z in zs))
        for c_, key in zip('DEFG', ('nm', 'km', 'am', 'fm')):
            v[c_] = sum(z[key] for z in zs)
        for c_, key in zip('IJKL', ('ny', 'ky', 'ay', 'fy')):
            v[c_] = sum(z[key] for z in zs)
        v['H'] = '' if v['C'] <= 0 else v['E'] / (v['C'] * 24 * M.days_in)
        v['M'] = '' if v['C'] <= 0 else v['J'] / (v['C'] * 24 * days_y)
        v['N'] = '' if abs(sky) < 0.0001 else v['J'] / sky
        for col_, w in v.items():
            C.eq(f'充电枪② {col_} {t}', QGF, f'{col_}{y}', w, tol=0.0006 if col_ in 'EJ' else 0.000002 if col_ in 'HMN' else 0.005)
            if col_ in 'BCDEFGIJKL':
                tt[col_] = tt.get(col_, 0) + (w if isnum(w) else 0)
    y = x0 + len(RE.QG_TYPES)
    for col_, w in tt.items():
        C.eq(f'充电枪② 合计 {col_}', QGF, f'{col_}{y}', w, tol=0.0006 if col_ in 'EJ' else 0.005)
    C.eq('充电枪② 合计 H', QGF, f'H{y}', '' if tt['C'] <= 0 else tt['E'] / (tt['C'] * 24 * M.days_in), tol=0.000002)
    C.eq('充电枪② 合计 M', QGF, f'M{y}', '' if tt['C'] <= 0 else tt['J'] / (tt['C'] * 24 * days_y), tol=0.000002)
    C.eq('充电枪② 合计 N', QGF, f'N{y}', '' if tt['J'] == 0 else 1)


# ===================================================================== 微信对账
def wxd_checks(C, M):
    wxp = M.wxp
    W = (M.W[wxp - 1] if wxp > 0 else None)
    w = lambda k: W[k] if W else 0
    cur = M.cur
    s6 = sum(r['order'] for r in M.sd if r['src'] == 2 and r['mi'] == cur and cur > 0)
    s7 = sum(r['wfee'] for r in M.sd if r['src'] == 3 and r['mi'] == cur and cur > 0)
    items = [M.wxunit if wxp > 0 else f'没找到「{M.wxunit}」（录入本【往来单位】要有这个名称）', w('hb'), s6, s7, w('rcvm'), w('he')]
    items.append(rnd(items[1] + items[2] - items[3] - items[4] - items[5]))
    items.append(M.orate)
    for k, want in enumerate(items):
        C.eq(f'微信对账① {k}', WXD, f'B{ROWS["wxd_sum"] + k}', want, tol=0.0000001 if k == 7 else 0.005)
    # ② 每天
    d1 = ROWS['wxd_day']
    days = {d['d']: d for d in M.ob.days}
    zj_net = lambda dd: sum(r['net'] for r in M.zj if wxp > 0 and r['pk'] == 1000 + wxp and r['du'] == serial(dd))
    cum = 0
    tot = dict(B=0, C=0, D=0, E=0, G=0, H=0)
    first_day = dt.date(M.y, M.mo, 1)
    for k in range(1, 32):
        y = d1 + k - 1
        if k > M.days_in:
            for col_ in 'ABCDEFGHIJ':
                C.eq(f'微信对账② {col_} 空{k}', WXD, f'{col_}{y}', '')
            continue
        dd = first_day + dt.timedelta(days=k - 1)
        e_ = days.get(dd)
        b_ = e_['nwx'] if e_ else 0
        c_ = e_['wx'] if e_ else 0
        dfee = e_['fee'] if e_ else 0
        ee = rnd(c_ - dfee)
        ff = dd + dt.timedelta(days=1)
        gg = zj_net(ff) if wxp > 0 else 0
        hh = rnd(gg - ee)
        cum = rnd(cum + hh)
        jtxt = ('' if abs(hh) < 1 else '没到账（或者到账没记、记了别的日期）' if ee > 0 and gg == 0 else
                '没有微信订单，公户却有到账' if ee == 0 and gg != 0 else '累计对上了（结算时间跨零点）' if abs(cum) < 0.005 else '到账跟应到账不一样')
        row = dict(A=serial(dd), B=b_, C=c_, D=dfee, E=ee, F=serial(ff), G=gg, H=hh, I=cum, J=jtxt)
        for col_, want in row.items():
            C.eq(f'微信对账② {col_} {dd}', WXD, f'{col_}{y}', want)
            if col_ in tot:
                tot[col_] += want
    y = d1 + 31
    for col_, want in tot.items():
        C.eq(f'微信对账② 合计 {col_}', WXD, f'{col_}{y}', want)
    # ③ 本年每个月
    m1 = ROWS['wxd_mon']
    h0 = w('h0')
    tt = dict(B=0, C=0, D=0, E=0, F=0)
    for i in range(1, 13):
        y = m1 + i - 1
        m = M.ym(i)
        inb = 1 <= m <= N_MON
        b_ = sum(p['x']['nwx'] for p in M.pt if p['ok'] and p['mi'] == m) if inb else 0
        c_ = sum(r['order'] for r in M.sd if r['src'] == 2 and r['mi'] == m) if inb else 0
        d_ = sum(r['wfee'] for r in M.sd if r['src'] == 3 and r['mi'] == m) if inb else 0
        e_ = rnd(c_ - d_)
        f_ = sum(r['net'] for r in M.zj if r['pk'] == 1000 + wxp and r['mi'] == m) if wxp > 0 and inb else 0
        if m < 1 or m > M.last_m:
            g_ = ''
        else:
            g_ = 0 if wxp == 0 else rnd(h0 + sum(r['order'] for r in M.sd if r['src'] == 2 and 0 < r['mi'] <= m)
                                         - sum(r['wfee'] for r in M.sd if r['src'] == 3 and 0 < r['mi'] <= m)
                                         - sum(r['net'] for r in M.zj if r['pk'] == 1000 + wxp and 0 < r['mi'] <= m))
        if g_ == '':
            h_ = i_ = jtxt = ''
        else:
            dl = dt.date(M.y, i, calendar.monthrange(M.y, i)[1])          # 这个月最后一天
            e_l = days.get(dl)
            h_ = rnd((e_l['wx'] if e_l else 0) - (e_l['fee'] if e_l else 0))
            i_ = rnd(g_ - h_)
            if abs(i_) > RE.WX_GAP:
                jtxt = ('注意：月末没到的多 ' if i_ > 0 else '注意：月末没到的少 ') + f'{abs(i_):,.2f}' + '（看 ② 每天）'
            else:
                jtxt = '最后一天的钱下个月 1 号才到' if h_ > 0 else ''
        row = dict(B=b_, C=c_, D=d_, E=e_, F=f_, G=g_, H=h_, I=i_, J=jtxt)
        for col_, want in row.items():
            C.eq(f'微信对账③ {col_} {i}月', WXD, f'{col_}{y}', want)
            if col_ in tt:
                tt[col_] += want
    y = m1 + 12
    for col_, want in tt.items():
        C.eq(f'微信对账③ 全年 {col_}', WXD, f'{col_}{y}', want)


def checks(wb, M):
    C = Checker(wb)
    order_checks(C, M)
    obm_checks(C, M, wb)
    sdd_checks(C, M)
    fpg_checks(C, M)
    khf_checks(C, M)
    qgf_checks(C, M)
    wxd_checks(C, M)
    return C.out
