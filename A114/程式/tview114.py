"""Compare a recalculated merged test book with tmodel114, cell by cell: 月度底稿, 站点矩阵, 站点底稿, 站点利润表, 利润表, 资产负债表,
往来底稿, 账户底稿, 资金台帐 (running balance, red rows), 平台对账, 场地租金分成, the 首页 names."""
import datetime as dt
from openpyxl.utils import get_column_letter as CL
from layout114 import *
from rbase114 import (HOME, ZLR, LR, ZCB, PTD, CDZ, JY, QS, DF, ZL, ZJH, ZJM, ZDM, ZDD, YDD, WLG, ZHD, D0 as RD0, PL_LINES, NAMES, ROWS)
import ledger114 as LG
import ledger114b as LB
import report114a as RA
import tmodel114 as M

TOL = 0.006


def num(v):
    if v is None or v == '':
        return 0.0
    if isinstance(v, (dt.datetime, dt.date)):
        return v
    return float(v)


def eq(a, b, tol=TOL):
    if isinstance(b, str) and b != '':
        return (a or '') == b
    if isinstance(a, (dt.datetime, dt.date)) or isinstance(b, (dt.datetime, dt.date)):
        a = a.date() if isinstance(a, dt.datetime) else a
        b = b.date() if isinstance(b, dt.datetime) else b
        return a == b
    return abs(num(a) - num(b)) <= tol


def name_cell(wb, name):
    ref = NAMES[name]
    sh, cell = ref.split('!')
    return wb[sh.strip("'")][cell.replace('$', '')].value


def compare(wb, m, view):
    out = []

    def chk(what, got, want, tol=TOL):
        out.append((what, got, want, eq(got, want, tol)))
    v = m.view(view[0], view[1], view[2])
    bss = m.balance_sheets(v)
    # ---------------------------------------------------------------- 首页 names
    chk('最后记录日期', name_cell(wb, '最后记录日期'), m.last_date)
    for k, want in (('选年', v['year']), ('选月', v['month']), ('本月序', v['now']), ('末序', v['end']), ('初序', v['init']),
                    ('年起序', v['ys']), ('段起', v['lo']), ('段止', v['hi'])):
        chk(k, name_cell(wb, k), want)
    # ---------------------------------------------------------------- 月度底稿
    y = wb[YDD]
    for mm in range(1, N_MON + 1):
        rr = RD0 + mm - 1
        for k in ('re', 'rs', 'ro', 'rev', 'ce', 'kb', 'rent', 'shr', 'cd', 'co', 'cogs', 'gp', 'et', 'es', 'ea', 'ef', 'op', 'o1', 'o2', 'o3',
                  'o5', 'pbt', 'it', 'np', 'cnp', 'kwh', 'ord', 'tot', 'ptot', 'cptot', 'utot'):
            chk(f'月度底稿 m{mm} {k}', y[f'{LG.YC[k]}{rr}'].value, m.yd[mm][k])
    # ---------------------------------------------------------------- 站点矩阵
    zm = wb[ZDM]
    for k in range(1, N_ST + 1):
        for i in range(1, N_MON + 1):
            rr = LG.mrow(k, i)
            mv = m.mx[(k, i)]
            for key in ('okwh', 'oord', 'ore', 'ors', 'otot', 'kwh', 'ord', 'kb', 're', 'rs', 'tot', 'ce', 'rent', 'shr', 'd1', 'd2', 'd3',
                        'gain', 'zn', 'np'):
                chk(f'站点矩阵 k{k} i{i} {key}', zm[f'{LG.MXC[key]}{rr}'].value, mv[key])
    # ---------------------------------------------------------------- 站点底稿
    zd = wb[ZDD]
    sp = {}
    for k in range(1, N_ST + 1):
        rr = RD0 + k - 1
        p = m.station_period(k, v)
        sp[k] = p
        for line, _lab in PL_LINES:
            chk(f'站点底稿 k{k} p_{line}', zd[f'{LG.DC_["p_" + line]}{rr}'].value, p[line])
        for key in ('kwh', 'ord', 'kb'):
            chk(f'站点底稿 k{k} p_{key}', zd[f'{LG.DC_["p_" + key]}{rr}'].value, p[key])
        for key in ('c_np', 'c_kwh', 'c_lease', 'c_paid', 'inv', 'ab'):
            chk(f'站点底稿 k{k} {key}', zd[f'{LG.DC_[key]}{rr}'].value, p[key])
    # ---------------------------------------------------------------- 站点利润表
    z = wb[ZLR]
    rows = ROWS['zlr_rows']
    keys = [k for k, _ in PL_LINES] + ['kwh', 'ord', 'kb']
    comp = m.company_period(v, keys)
    allst = {k: sum(sp[s][k] for s in sp) for k in keys}
    listed = [s for s in range(1, N_SHOW + 1)]
    for key in keys:
        rr = rows[key]
        chk(f'站点利润表 合计 {key}', z[f'B{rr}'].value, comp[key])
        chk(f'站点利润表 公共 {key}', z[f'C{rr}'].value, comp[key] - allst[key])
        chk(f'站点利润表 没列出 {key}', z[f'D{rr}'].value, allst[key] - sum(sp[s][key] for s in listed))
        for j, s in enumerate(listed):
            chk(f'站点利润表 站{s} {key}', z[f'{CL(RA.SC0 + j)}{rr}'].value, sp[s][key])
    pub_np = comp['np'] - allst['np']
    sab = sum(sp[s]['ab'] for s in sp)
    for j, s in enumerate(listed):
        al = sp[s]['ab'] / sab * pub_np if sab > 0 else 0
        chk(f'站点利润表 站{s} 分摊', z[f'{CL(RA.SC0 + j)}{rows["al"]}'].value, al)
        chk(f'站点利润表 站{s} 分摊后', z[f'{CL(RA.SC0 + j)}{rows["npa"]}'].value, sp[s]['np'] + al)
    chk('站点利润表 公共 分摊', z[f'C{rows["al"]}'].value, -pub_np if sab > 0 else 0)
    # ---------------------------------------------------------------- 利润表
    lr = wb[LR]
    for key, _lab in PL_LINES:
        rr = ROWS[f'lr_{key}']
        now = m.yd[v['now']][key] if v['now'] >= 1 else 0
        yr = sum(m.yd[i][key] for i in range(v['ys'], v['end'] + 1))
        cum = sum(m.yd[i][key] for i in range(1, v['end'] + 1))
        chk(f'利润表 {key} 本月', lr[f'B{rr}'].value, now)
        chk(f'利润表 {key} 本年', lr[f'C{rr}'].value, yr)
        chk(f'利润表 {key} 开账以来', lr[f'D{rr}'].value, cum)
        for j in range(12):
            mi = v['y0'] + j
            want = m.yd[mi][key] if 1 <= mi <= N_MON else 0
            chk(f'利润表 {key} {j + 1}月', lr[f'{CL(5 + j)}{rr}'].value, want)
    # ---------------------------------------------------------------- 资产负债表
    zb = wb[ZCB]
    for k, _lab in RA.BS_ROWS:
        if k in ('h', 'h2', 'h3'):
            continue
        rr = ROWS[f'zc_{k}']
        chk(f'资产负债表 {k} 期末', zb[f'B{rr}'].value, bss['e'][k])
        chk(f'资产负债表 {k} 年初', zb[f'C{rr}'].value, bss['s'][k])
        chk(f'资产负债表 {k} 开账', zb[f'D{rr}'].value, bss['0'][k])
    # ---------------------------------------------------------------- 往来底稿
    w = wb[WLG]
    for j in m.pt:
        rr = RD0 + j - 1
        for key, n in (('h0', 0), ('hs', v['init']), ('hb', v['beg']), ('he', v['end'])):
            chk(f'往来 {m.pt[j]["name"]} {key}', w[f'{LB.WC[key]}{rr}'].value, m.h(j, n))
        for key, n in (('o0', 0), ('oe', v['end'])):
            chk(f'往来 {m.pt[j]["name"]} {key}', w[f'{LB.WC[key]}{rr}'].value, m.o(j, n))
        for key, n in (('l0', 0), ('le', v['end'])):
            chk(f'往来 {m.pt[j]["name"]} {key}', w[f'{LB.WC[key]}{rr}'].value, m.l(j, n))
    # ---------------------------------------------------------------- 账户底稿
    a = wb[ZHD]
    for i in m.acc:
        rr = RD0 + i - 1
        for key, n in (('b0', 0), ('bs', v['init']), ('bb', v['beg']), ('be', v['end'])):
            chk(f'账户 {m.acc[i]["name"]} {key}', a[f'{LB.AC_[key]}{rr}'].value, m.bal(i, n))
    # ---------------------------------------------------------------- 资金台帐：余额、红字
    zj = wb[ZJ]
    run = {i: m.acc[i]['open'] for i in m.acc}
    for idx_, zrow in enumerate(m.zj):
        r = R0 + idx_
        tip = zj[f'{ZJc["tip"]}{r}'].value or ''
        red = bool(tip) and not str(tip).startswith('注意') and not str(tip).startswith('（')
        chk(f'资金台帐第 {r} 行红字', red, zrow['red'], 0)
        if zrow['ok']:
            run[zrow['acc']] = run[zrow['acc']] + zrow['net']
            chk(f'资金台帐第 {r} 行余额', zj[f'{ZJc["bal"]}{r}'].value, run[zrow['acc']])
            if zrow['eff'] == CT['内部转账']:
                run[zrow['peer']] -= zrow['net']
    # ---------------------------------------------------------------- 平台对账
    pt = wb[PTD]
    hs = m.h(m.plat, v['init'])
    chk('平台对账 年初', pt['I5'].value, hs)
    acc_ = hs
    for j in range(12):
        mi = v['y0'] + j
        rr = 6 + j
        if not (1 <= mi <= N_MON and mi <= v['end']):
            chk(f'平台对账 {j + 1}月 空', pt[f'D{rr}'].value in (None, ''), True, 0)
            continue
        ptot = m.yd[mi]['ptot']
        sd = sum(x['amt'] for x in m.sd if x['p'] == m.plat and x['mi'] == mi)
        rcv = sum(z['net'] for z in m.zj if z['eff'] in (CT['收款'], CT['付款']) and z['p'] == m.plat and z['mi'] == mi)
        acc_ += ptot + sd - rcv
        chk(f'平台对账 {j + 1}月 收入', pt[f'D{rr}'].value, ptot)
        chk(f'平台对账 {j + 1}月 结算', pt[f'G{rr}'].value, rcv)
        chk(f'平台对账 {j + 1}月 余额', pt[f'I{rr}'].value, acc_)
    chk('平台对账 月末待结算＝往来', pt['I18'].value, m.h(m.plat, v['end']))
    # ---------------------------------------------------------------- 场地租金分成（每个站点）
    cz = wb[CDZ]
    first = ROWS['cdz_first']
    for n_, k in enumerate(m.okst):
        rr = first + n_
        p = sp[k]
        chk(f'场地租金分成 {k} 本期计提', cz[f'I{rr}'].value, p['rent'] + p['shr'])
        chk(f'场地租金分成 {k} 开账以来计提', cz[f'J{rr}'].value, p['c_lease'])
        chk(f'场地租金分成 {k} 已付', cz[f'K{rr}'].value, p['c_paid'])
    # 每个房东：年初余额－本年计提－本年电费账单＋本年付的＝月末余额
    owners = sorted({m.st[k]['own'] for k in m.okst if m.st[k]['own']})
    yr = range(v['ys'], v['end'] + 1)
    for n_, j in enumerate(owners):
        rr = ROWS['cdz_first2'] + n_
        name = m.pt[j]['name']
        lease = sum(m.mx[(k, i)]['lease'] for k in m.okst if m.st[k]['own'] == j for i in yr)
        bills = sum(b['amt'] for b in m.gj if b['ok'] and b['p'] == j and b['mi'] in yr)
        paid = -sum(z['net'] for z in m.zj if z['eff'] in (CT['收款'], CT['付款']) and z['p'] == j and z['mi'] in yr)
        chk(f'场地租金分成 房东 {name}', cz[f'B{rr}'].value, name, 0)
        chk(f'场地租金分成 房东 {name} 年初', cz[f'D{rr}'].value, m.h(j, v['init']))
        chk(f'场地租金分成 房东 {name} 本年计提', cz[f'E{rr}'].value, lease)
        chk(f'场地租金分成 房东 {name} 本年电费账单', cz[f'F{rr}'].value, bills)
        chk(f'场地租金分成 房东 {name} 本年付的', cz[f'G{rr}'].value, paid)
        chk(f'场地租金分成 房东 {name} 月末', cz[f'H{rr}'].value, m.h(j, v['end']))
    rr = ROWS['cdz_first2'] + len(owners)
    chk('场地租金分成 房东清单到此为止', cz[f'B{rr}'].value in (None, ''), True, 0)
    # ---------------------------------------------------------------- 站点经营分析、电费分析（每个有效站点一行，按序号）
    jy, df = wb[JY], wb[DF]
    f1, f2 = ROWS['jy_first'], ROWS['df_first']
    for n_, k in enumerate(m.okst):
        p = sp[k]
        r1, r2 = f1 + n_, f2 + n_
        chk(f'站点经营分析 {k} 序号', jy[f'A{r1}'].value, k)
        for col_, want in (('E', p['ord']), ('F', p['kwh']), ('G', p['re'] + p['rs']), ('J', p['ce']), ('L', p['rent'] + p['shr']),
                           ('M', p['gp']), ('O', p['np']), ('P', p['inv']), ('Q', p['c_np'])):
            chk(f'站点经营分析 {k} {col_}', jy[f'{col_}{r1}'].value, want)
        for col_, want in (('C', p['kwh']), ('D', p['kb']), ('E', p['kb'] - p['kwh']), ('G', p['ce'])):
            chk(f'电费分析 {k} {col_}', df[f'{col_}{r2}'].value, want)
    # ---------------------------------------------------------------- 站点月度趋势（三块：售电收入、充电量、净利润）
    qs = wb[QS]
    for bi, key in enumerate(('sal', 'kwh', 'np')):
        first = ROWS[f'qs_first{bi}']
        for n_, k in enumerate(m.okst):
            rr = first + n_
            for j in range(12):
                mi = v['y0'] + j
                if not 1 <= mi <= N_MON:
                    continue
                mv = m.mx[(k, mi)]
                want = mv['re'] + mv['rs'] if key == 'sal' else mv[key]
                chk(f'站点月度趋势 {key} {k} {j + 1}月', qs[f'{CL(3 + j)}{rr}'].value, want)
    # ---------------------------------------------------------------- 往来账龄（应收、应付）
    zl = wb[ZL]
    for blk, sign, cond in (('zl_ar', 1, lambda p, he: p['t'] in (1, 2) and he > 0.005),
                            ('zl_ap', -1, lambda p, he: 3 <= p['t'] <= 7 and he < -0.005)):
        rr = ROWS[blk]
        for j in sorted(m.pt):
            p = m.pt[j]
            he = m.h(j, v['end'])
            if not p.get('ok', True):
                continue
            if not cond(p, he):
                continue
            bal = sign * he
            mn = lambda d: min(bal, m.new(j, v['end'] - d + 1, v['end']))
            chk(f'往来账龄 {p["name"]} 余额', zl[f'C{rr}'].value, bal)
            chk(f'往来账龄 {p["name"]} 本月', zl[f'D{rr}'].value, mn(1))
            chk(f'往来账龄 {p["name"]} 1～3', zl[f'E{rr}'].value, mn(3) - mn(1))
            chk(f'往来账龄 {p["name"]} 12个月以上', zl[f'H{rr}'].value, bal - mn(12))
            rr += 1
    # ---------------------------------------------------------------- 资金汇总
    zh = wb[ZJH]
    rr = ROWS['zjh_first']
    for i in sorted(m.acc):
        be, bs = m.bal(i, v['end']), m.bal(i, v['init'])
        flows = [z for z in m.zj if z['ok']]
        act = abs(be) > 0.005 or abs(bs) > 0.005 or any(
            (z['acc'] == i or (z['peer'] == i and z['eff'] == CT['内部转账'])) and v['ys'] <= z['mi'] <= v['end'] for z in flows)
        if not act:
            continue
        chk(f'资金汇总 {m.acc[i]["name"]} 年初', zh[f'C{rr}'].value, bs)
        chk(f'资金汇总 {m.acc[i]["name"]} 月初', zh[f'D{rr}'].value, m.bal(i, v['beg']))
        chk(f'资金汇总 {m.acc[i]["name"]} 月末', zh[f'G{rr}'].value, be)
        rr += 1
    # ---------------------------------------------------------------- 折旧摊销（每项资产）
    zm_ = wb[ZJM]
    rr = ROWS['zjm_first']
    for a in m.zc:
        ine = a['bi'] <= v['end'] and a['di'] > v['end']
        ins = a['bi'] <= v['init'] and a['di'] > v['init']
        cae, cas, cab = m.accd(a, v['end']) - a['base'], m.accd(a, v['init']) - a['base'], m.accd(a, v['beg']) - a['base']
        gy = a['gain'] if v['ys'] <= a['di'] <= v['end'] else 0
        if not (ine or ins or abs(cae - cas) > 0.005 or abs(gy) > 0.005):
            continue
        chk(f'折旧摊销 {a["no"]} 本月', zm_[f'H{rr}'].value, cae - cab)
        chk(f'折旧摊销 {a["no"]} 本年', zm_[f'I{rr}'].value, cae - cas)
        chk(f'折旧摊销 {a["no"]} 月末累计', zm_[f'J{rr}'].value, m.accd(a, v['end']))
        rr += 1
    # ---------------------------------------------------------------- 订单本平台统计
    from order114 import STc
    ot = wb[OT]
    for i in range(1, N_MON + 1):
        rr = OB0 + i - 1
        pm = m.pm.get(i)
        if not pm or not m.has.get(i):
            chk(f'平台统计 {i} 空', ot[f'{STc["tot"]}{rr}'].value in (None, ''), True, 0)
            continue
        u = m.pu.get(i, {})
        for k, want in (('rows', pm['rows']), ('n', pm['n']), ('kwh', pm['kwh']), ('tot', pm['tot']), ('utot', u.get('tot') or '')):
            chk(f'平台统计 {i} {k}', ot[f'{STc[k]}{rr}'].value, want)
    return out
