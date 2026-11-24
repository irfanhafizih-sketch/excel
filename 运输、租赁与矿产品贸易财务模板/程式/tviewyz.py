"""Expected values of the report book (from tmodelyz.Model) put on the cells they belong to: checks(wb, model, rows) yields
(label, got, want) for every report cell the tests compare."""
import datetime as dt
from openpyxl.utils import get_column_letter as CL
from layoutyz import *
from rbaseyz import PLK
import reportyz as RP
import ledgeryz2 as LB_

EPOCH = dt.datetime(1899, 12, 30)


def val(ws, ref):
    v = ws[ref].value
    if isinstance(v, dt.datetime):
        return (v - EPOCH).days + (v - EPOCH).seconds / 86400
    if isinstance(v, dt.date):
        return (dt.datetime(v.year, v.month, v.day) - EPOCH).days
    return v


def serial(d):
    return (dt.datetime(d.year, d.month, d.day) - EPOCH).days


class Checker:
    def __init__(self, wb):
        self.wb = wb
        self.out = []

    def eq(self, label, sheet, ref, want, tol=0.005):
        got = val(self.wb[sheet], ref)
        self.out.append((f'{sheet}!{ref} {label}', got, want, tol))

    def blank(self, label, sheet, ref):
        self.eq(label, sheet, ref, '')


def same(got, want, tol=0.005):
    if isinstance(want, (int, float)) and not isinstance(want, bool):
        if got in (None, ''):
            return abs(want) < tol
        if isinstance(got, bool):
            got = int(got)
        try:
            return abs(float(got) - want) < tol
        except (TypeError, ValueError):
            return False
    return (got if got is not None else '') == (want if want is not None else '')


def checks(wb, M, ROWS):
    C = Checker(wb)
    ms = {'M': M.months_of('M'), 'Y': M.months_of('Y')}
    # ---------------------------------------------------------------- 利润表
    for k in PLK:
        rr = ROWS[f'lr_{k}']
        C.eq(f'{k} 本月', '利润表', f'B{rr}', M.pl_line(k, ms['M']))
        C.eq(f'{k} 本年', '利润表', f'C{rr}', M.pl_line(k, ms['Y']))
        for j in range(12):
            m = M.ym(j + 1)
            C.eq(f'{k} {j + 1}月', '利润表', f'{CL(4 + j)}{rr}', M.pl_line(k, [m]) if 1 <= m <= N_MON else 0)
    # ---------------------------------------------------------------- 资产负债表
    for col_, n in (('B', M.e), ('C', M.s), ('D', 0)):
        v = M.bs(n)
        for k, _ in RP.BS_ROWS:
            if k in v:
                C.eq(f'{k} n={n}', '资产负债表', f'{col_}{ROWS["zc_" + k]}', v[k])
    # ---------------------------------------------------------------- 版块利润
    for blk, c0 in (('M', 2), ('Y', 8)):
        tot = {}
        for i, b in enumerate(range(1, PUB + 1)):
            o = M.seg_period(b, ms[blk])
            for k, _ in RP.BK_LINES:
                if k == 'gpr':
                    want = o['gpb'] / o['rvt'] if abs(o['rvt']) > 1e-6 else ''
                else:
                    want = o[k]
                    tot[k] = tot.get(k, 0) + o[k]
                C.eq(f'版块{b} {k} {blk}', '版块利润', f'{CL(c0 + i)}{ROWS["bkl_" + k]}', want)
        for k, _ in RP.BK_LINES:
            want = (tot['gpb'] / tot['rvt'] if abs(tot['rvt']) > 1e-6 else '') if k == 'gpr' else tot[k]
            C.eq(f'合计 {k} {blk}', '版块利润', f'{CL(c0 + PUB)}{ROWS["bkl_" + k]}', want)
    for b in list(range(1, PUB + 1)) + ['T']:
        for nm_, key in (('rv', 'rvt'), ('np', 'npa')):
            rr = ROWS[f'bkm_{b}_{nm_}']
            ysum = 0
            for j in range(12):
                m = M.ym(j + 1)
                if 1 <= m <= N_MON:
                    bs_ = range(1, PUB + 1) if b == 'T' else [b]
                    want = sum(M.seg_period(bb, [m])[key] for bb in bs_)
                else:
                    want = 0
                ysum += want
                C.eq(f'② {b} {nm_} {j + 1}月', '版块利润', f'{CL(2 + j)}{rr}', want)
            C.eq(f'② {b} {nm_} 本年', '版块利润', f'N{rr}', ysum)
    # ---------------------------------------------------------------- 项目利润
    pcol = {k: CL(1 + i) for i, (k, _, _) in enumerate(RP.XP_COLS)}
    periods = {'M': M.months_of('M'), 'Y': M.months_of('Y'), 'C': M.months_of('C')}
    for b in range(1, PUB + 1):
        for kind in ('all', 'none'):
            rr = ROWS['xml_seg'][(b, kind)]
            for p, mm in periods.items():
                o = M.seg_period(b, mm)
                rv, gc = o['rvt'], o['cgt']
                if kind == 'none':
                    for pr in M.projects:
                        if pr['ok'] and pr['bk'] == b:
                            q = M.project(pr['i'], mm)
                            rv -= q['rev']
                            gc -= q['cost']
                C.eq(f'版块{b} {kind} 收入{p}', '项目利润', f'{pcol["rev" + p]}{rr}', rv)
                C.eq(f'版块{b} {kind} 成本{p}', '项目利润', f'{pcol["cost" + p]}{rr}', gc)
                C.eq(f'版块{b} {kind} 毛利{p}', '项目利润', f'{pcol["gp" + p]}{rr}', rv - gc)
    lst = sorted([p for p in M.projects if p['ok']], key=lambda p: (p['bk'], p['i']))
    L0 = ROWS['xml_L0']
    for k, p in enumerate(lst):
        rr = L0 + k
        C.eq('项目', '项目利润', f'A{rr}', p['name'])
        C.eq('版块', '项目利润', f'B{rr}', M.bkn[p['bk'] - 1])
        C.eq('客户', '项目利润', f'C{rr}', p['cust'] or '')
        for pp, mm in periods.items():
            q = M.project(p['i'], mm)
            for kk in ('rev', 'cost', 'gp'):
                C.eq(f'{p["name"]} {kk}{pp}', '项目利润', f'{pcol[kk + pp]}{rr}', q[kk])
        qy = M.project(p['i'], periods['Y'])
        C.eq(f'{p["name"]} 内部收入', '项目利润', f'{pcol["rinY"]}{rr}', qy['rin'])
        C.eq(f'{p["name"]} 内部成本', '项目利润', f'{pcol["cinY"]}{rr}', qy['cin'])
        C.eq(f'{p["name"]} 合同', '项目利润', f'{pcol["cont"]}{rr}', p['cont'])
    C.blank('项目利润 清单后面', '项目利润', f'A{L0 + len(lst)}')
    # ---------------------------------------------------------------- 车辆设备分析
    vk = ('货车', '挂车', '装载机', '挖掘机', '其他机械')
    rr = 6
    for a in M.vehicles:
        if not a['ok']:
            continue
        mo, yr = M.vehicle(a['i'], ms['M']), M.vehicle(a['i'], ms['Y'])
        if not (a['kind'] in vk or abs(yr['inc']) > 0.005 or abs(yr['cost']) > 0.005):
            continue
        C.eq('编号', '车辆设备分析', f'A{rr}', a['no'])
        C.eq(f'{a["no"]} 本月收入', '车辆设备分析', f'F{rr}', mo['inc'])
        C.eq(f'{a["no"]} 本月数量', '车辆设备分析', f'G{rr}', mo['qty'])
        for g in range(1, len(VG_NAMES) + 1):
            C.eq(f'{a["no"]} 本月组{g}', '车辆设备分析', f'{CL(7 + g)}{rr}', mo['g'][g])
        C.eq(f'{a["no"]} 本月成本', '车辆设备分析', f'O{rr}', mo['cost'])
        C.eq(f'{a["no"]} 本月利润', '车辆设备分析', f'P{rr}', mo['pf'])
        C.eq(f'{a["no"]} 本年收入', '车辆设备分析', f'Q{rr}', yr['inc'])
        C.eq(f'{a["no"]} 本年成本', '车辆设备分析', f'R{rr}', yr['cost'])
        C.eq(f'{a["no"]} 本年利润', '车辆设备分析', f'S{rr}', yr['pf'])
        rr += 1
    C.blank('车辆设备分析 清单后面', '车辆设备分析', f'A{rr}')
    # ---------------------------------------------------------------- 应收账款、应付账款
    ys, yf = 6, 6
    for j, u in enumerate(M.units, 1):
        if not u['ok']:
            continue
        hs, he = M.h_at(j, M.s), M.h_at(j, M.e)
        oY = M.unit_delta(j, M.y1, M.e)
        oM = M.unit_delta(j, M.cur, M.cur) if M.cur >= 1 else M.unit_delta(j, 0, -1)
        nz = lambda *vs: any(abs(v) > 0.005 for v in vs)
        if u['t'] in (1, 3) and nz(hs, he, oY['bill'], oY['cash'], oY['pin'], oY['adj']):
            ag = M.aging(j)
            vals = [u['name'], None, u['days'], hs, oY['bill'], oY['cash'] + oY['pin'], he - hs - oY['bill'] + oY['cash'] + oY['pin'], he,
                    oM['bill'], oM['cash'] + oM['pin']] + ag
            for i, w in enumerate(vals):
                if w is not None:
                    C.eq(f'{u["name"]} 应收{i}', '应收账款', f'{CL(1 + i)}{ys}', w)
            ys += 1
        if u['t'] != 1 and nz(hs, he, oY['buy'], oY['cash'], oY['pout'], oY['adj']):
            pay = lambda o: -o['cash'] + o['pout']
            vals = [u['name'], None, -hs, oY['buy'], pay(oY), hs - he - oY['buy'] + pay(oY), -he, oM['buy'], pay(oM), M.o_at(j, M.e)]
            for i, w in enumerate(vals):
                if w is not None:
                    C.eq(f'{u["name"]} 应付{i}', '应付账款', f'{CL(1 + i)}{yf}', w)
            yf += 1
    C.blank('应收 清单后面', '应收账款', f'A{ys}')
    C.blank('应付 清单后面', '应付账款', f'A{yf}')
    # ---------------------------------------------------------------- 资金汇总
    rr = 6
    for a in M.accounts:
        C.eq('账户', '资金汇总', f'A{rr}', a['name'])
        C.eq(f'{a["name"]} 年初', '资金汇总', f'C{rr}', M.acc_bal(a['i'], M.s))
        C.eq(f'{a["name"]} 月初', '资金汇总', f'D{rr}', M.acc_bal(a['i'], M.b))
        C.eq(f'{a["name"]} 月末', '资金汇总', f'I{rr}', M.acc_bal(a['i'], M.e))
        rr += 1
    L2 = ROWS['zjh_L2']
    k = 0
    from presetsyz import CATEGORIES
    for c in CATEGORIES:
        name = c[0]
        iy, oy = M.cash_by_cat(name, ms['Y'], 1), M.cash_by_cat(name, ms['Y'], -1)
        if abs(iy) > 0.005 or abs(oy) > 0.005:
            C.eq('类别', '资金汇总', f'A{L2 + k}', name)
            C.eq(f'{name} 本月收入', '资金汇总', f'C{L2 + k}', M.cash_by_cat(name, ms['M'], 1))
            C.eq(f'{name} 本月支出', '资金汇总', f'D{L2 + k}', M.cash_by_cat(name, ms['M'], -1))
            C.eq(f'{name} 本年收入', '资金汇总', f'E{L2 + k}', iy)
            C.eq(f'{name} 本年支出', '资金汇总', f'F{L2 + k}', oy)
            k += 1
    C.blank('资金汇总② 清单后面', '资金汇总', f'A{L2 + k}')
    m0 = ROWS['zjh_M0']
    for j in range(12):
        m = M.ym(j + 1)
        inn = sum(r['net'] for r in M.zj if r['cnt'] and r['net'] > 0 and r['ct'] != CT['内部转账'] and r['m'] == m)
        out = -sum(r['net'] for r in M.zj if r['cnt'] and r['net'] < 0 and r['ct'] != CT['内部转账'] and r['m'] == m)
        C.eq(f'③ 收入 {j + 1}月', '资金汇总', f'{CL(2 + j)}{m0}', inn)
        C.eq(f'③ 支出 {j + 1}月', '资金汇总', f'{CL(2 + j)}{m0 + 1}', out)
        if m >= 0:
            mm = max(0, min(N_MON, m))
            C.eq(f'③ 余额 {j + 1}月', '资金汇总', f'{CL(2 + j)}{m0 + 3}', sum(M.acc_bal(a['i'], mm) for a in M.accounts))
    # ---------------------------------------------------------------- 费用明细
    L1 = ROWS['fym_L1']
    k = 0
    for c in CATEGORIES:
        name = c[0]
        cat = M.cats[name]
        if cat['ct'] != CT['费用']:
            continue
        mv_ = M.category(name, ms['M'])
        yv = M.category(name, ms['Y'])
        mons = [M.category(name, [M.ym(j + 1)]) if 1 <= M.ym(j + 1) <= N_MON else 0 for j in range(12)]
        if not any(abs(v) > 0.005 for v in [mv_, yv] + mons):
            continue
        rr = L1 + k
        C.eq('类别', '费用明细', f'A{rr}', name)
        C.eq(f'{name} 本月', '费用明细', f'C{rr}', mv_)
        C.eq(f'{name} 本年', '费用明细', f'D{rr}', yv)
        for b in range(1, PUB + 1):
            C.eq(f'{name} 本年版块{b}', '费用明细', f'{CL(4 + b)}{rr}', M.category(name, ms['Y'], bk=b))
        rr2 = ROWS['fym_L2'] + k
        for j in range(12):
            C.eq(f'{name} {j + 1}月', '费用明细', f'{CL(2 + j)}{rr2}', mons[j])
        k += 1
    dep = ROWS['fym_dep']
    C.eq('折旧 本月', '费用明细', f'C{dep}', sum(M.dep_month(a, m) for a in M.vehicles for m in ms['M']))
    C.eq('折旧 本年', '费用明细', f'D{dep}', sum(M.dep_month(a, m) for a in M.vehicles for m in ms['Y']))
    for b in range(1, PUB + 1):
        C.eq(f'折旧 本年版块{b}', '费用明细', f'{CL(4 + b)}{dep}',
             sum(M.dep_month(a, m) for a in M.vehicles if a['bk'] == b for m in ms['Y']))
    # ---------------------------------------------------------------- 进销存
    rr = 6
    for it in M.items:
        if not it['ok']:
            continue
        rows = M.inv[it['i']]
        at = lambda n, k_: (it['q0'] if k_ == 'q' else it['a0']) if n == 0 else rows[n - 1]['q1' if k_ == 'q' else 'a1']
        qs, as_, qe, ae = at(M.s, 'q'), at(M.s, 'a'), at(M.e, 'q'), at(M.e, 'a')
        Y = [x for x in rows if M.y1 <= x['m'] <= M.e]
        sy = lambda k_: sum(x[k_] for x in Y)
        if not any(abs(v) > 1e-6 for v in (qs, as_, qe, ae, sy('qp'), sy('ap'), sy('qs'), sy('ql'))):
            continue
        cur = rows[M.cur - 1] if M.cur >= 1 else None
        g = lambda k_: cur[k_] if cur else 0
        rvm = sum(r['amt'] for r in M.xs if r['ok'] and r['j'] == it['i'] and r['m'] == M.cur)
        rvy = sum(r['amt'] for r in M.xs if r['ok'] and r['j'] == it['i'] and M.y1 <= r['m'] <= M.e)
        vals = {'A': it['name'], 'C': at(M.b, 'q'), 'D': at(M.b, 'a'), 'E': g('qp'), 'F': g('ap'), 'G': g('qs'), 'H': g('cs'), 'I': g('ql'),
                'J': g('cl'), 'K': qe, 'L': ae, 'N': rvm, 'O': rvm - g('cs'), 'P': sy('qs'), 'Q': sy('cs'), 'R': rvy, 'S': rvy - sy('cs')}
        for col_, w in vals.items():
            C.eq(f'{it["name"]} {col_}', '进销存', f'{col_}{rr}', w, tol=0.01)
        rr += 1
    C.blank('进销存 清单后面', '进销存', f'A{rr}')
    # ---------------------------------------------------------------- 折旧明细
    rr = 6
    for a in M.vehicles:
        if not a['ok']:
            continue
        inb = lambda n: a['fa'] and a['acq'] <= n and a['di'] > n
        depy = sum(M.dep_month(a, m) for m in ms['Y'])
        gy = a['gain'] if M.y1 <= a['di'] <= M.e else 0
        if not (inb(M.e) or inb(M.s) or abs(depy) > 0.005 or abs(gy) > 0.005 or (not a['fa'] and a['di'] > M.e)):
            continue
        acce = a['base'] + M._cum_after(a, M.e)
        C.eq('编号', '折旧明细', f'A{rr}', a['no'])
        C.eq(f'{a["no"]} 本月折旧', '折旧明细', f'G{rr}', sum(M.dep_month(a, m) for m in ms['M']))
        C.eq(f'{a["no"]} 本年折旧', '折旧明细', f'H{rr}', depy)
        C.eq(f'{a["no"]} 累计折旧', '折旧明细', f'I{rr}', acce if inb(M.e) else 0)
        C.eq(f'{a["no"]} 净值', '折旧明细', f'J{rr}', a['cost'] - acce if inb(M.e) else 0)
        C.eq(f'{a["no"]} 处置损益', '折旧明细', f'K{rr}', gy)
        rr += 1
    C.blank('折旧明细 清单后面', '折旧明细', f'A{rr}')
    # ---------------------------------------------------------------- 承兑汇票
    sumb = lambda f, n: sum(f(b, n) for b in M.pj)
    rows_ = ROWS
    pj_ms = {'B': (M.cur, M.cur), 'C': (M.y1, M.e)}

    def per(fn):
        return {col_: fn(lo, hi) for col_, (lo, hi) in pj_ms.items()}
    inr = lambda m, lo, hi: lo <= m <= hi and m >= 1
    got = per(lambda lo, hi: sum(b['amt'] for b in M.pj if b['ok'] and b['dir'] == 1 and not b['open'] and inr(b['mg'], lo, hi)))
    outs = {o: per(lambda lo, hi, o=o: sum(b['amt'] for b in M.pj if b['ok'] and b['out'] == o and inr(b['mo'], lo, hi))) for o in (1, 2, 3, 4)}
    iss = per(lambda lo, hi: sum(b['amt'] for b in M.pj if b['ok'] and b['dir'] == 2 and not b['open'] and inr(b['mg'], lo, hi)))
    paid = per(lambda lo, hi: -sum(r['net'] for r in M.zj if r['ct'] == CT['票据兑付'] and inr(r['m'], lo, hi)))
    cash = per(lambda lo, hi: sum(r['net'] for r in M.zj if r['ct'] == CT['票据兑现'] and inr(r['m'], lo, hi)))
    trn = per(lambda lo, hi: sum(b['tr'] for b in M.pj if b['ok'] and inr(b['mo'], lo, hi)))
    fee = per(lambda lo, hi: sum(b['fee'] for b in M.pj if b['ok'] and b['out'] == 2 and inr(b['mo'], lo, hi)))
    exp = {'收到的票：期初在手': {'B': sumb(M.bill_hand, M.b), 'C': sumb(M.bill_hand, M.s)}, '本期收到': got, '本期背书转让': outs[1],
           '本期贴现': outs[2], '本期托收': outs[3], '本期退回': outs[4], '期末在手': {'B': sumb(M.bill_hand, M.e), 'C': sumb(M.bill_hand, M.e)},
           '开出的票：期初未兑付': {'B': sumb(M.bill_iss, M.b), 'C': sumb(M.bill_iss, M.s)}, '本期开出': iss, '本期兑付': paid,
           '期末未兑付': {'B': sumb(M.bill_iss, M.e), 'C': sumb(M.bill_iss, M.e)},
           '贴现、托收：期初在途': {'B': sumb(M.bill_tr, M.b), 'C': sumb(M.bill_tr, M.s)}, '本期贴现托收（票面－利息）': trn,
           '本期到账': cash, '期末在途': {'B': sumb(M.bill_tr, M.e), 'C': sumb(M.bill_tr, M.e)}, '贴现利息（财务费用）': fee}
    for lab, v in exp.items():
        for col_, w in v.items():
            C.eq(f'票据① {lab}', '承兑汇票', f'{col_}{rows_["pjh_" + lab]}', w)
    P = rows_['pjh']
    me = M.month_end
    hand = sorted([b for b in M.pj if M.bill_hand(b, M.e) > 0], key=lambda b: (b['due'], b['i']))
    for k, b in enumerate(hand):
        rr = P['L2'] + k
        C.eq('在手票号', '承兑汇票', f'A{rr}', b['no'])
        C.eq(f'{b["no"]} 金额', '承兑汇票', f'B{rr}', b['amt'])
        C.eq(f'{b["no"]} 到期日', '承兑汇票', f'C{rr}', serial(b['due']))
        C.eq(f'{b["no"]} 天数', '承兑汇票', f'D{rr}', (b['due'] - me).days)
        C.eq(f'{b["no"]} 出票人', '承兑汇票', f'E{rr}', b['drawer'])
        C.eq(f'{b["no"]} 承兑人', '承兑汇票', f'F{rr}', b['acceptor'])
        C.eq(f'{b["no"]} 收到日', '承兑汇票', f'G{rr}', serial(b['got']))
        C.eq(f'{b["no"]} 从谁收到', '承兑汇票', f'H{rr}', b['from'])
    C.blank('在手 清单后面', '承兑汇票', f'A{P["L2"] + len(hand)}')
    isl = sorted([b for b in M.pj if abs(M.bill_iss(b, M.e)) > 0.005], key=lambda b: (b['due'], b['i']))
    for k, b in enumerate(isl):
        rr = P['L3'] + k
        C.eq('开出票号', '承兑汇票', f'A{rr}', b['no'])
        C.eq(f'{b["no"]} 金额', '承兑汇票', f'B{rr}', b['amt'])
        C.eq(f'{b["no"]} 到期日', '承兑汇票', f'C{rr}', serial(b['due']))
        C.eq(f'{b["no"]} 已兑付', '承兑汇票', f'E{rr}', M.bill_paid(b, M.e))
        C.eq(f'{b["no"]} 没兑付', '承兑汇票', f'F{rr}', M.bill_iss(b, M.e))
        C.eq(f'{b["no"]} 开给谁', '承兑汇票', f'G{rr}', b['from'])
        C.eq(f'{b["no"]} 开出日', '承兑汇票', f'H{rr}', serial(b['got']))
    C.blank('开出 清单后面', '承兑汇票', f'A{P["L3"] + len(isl)}')
    trl = sorted([b for b in M.pj if abs(M.bill_tr(b, M.e)) > 0.005], key=lambda b: (b['due'], b['i']))
    for k, b in enumerate(trl):
        rr = P['L4'] + k
        C.eq('在途票号', '承兑汇票', f'A{rr}', b['no'])
        C.eq(f'{b["no"]} 去向', '承兑汇票', f'B{rr}', PJ_OUTS[b['out'] - 1])
        C.eq(f'{b["no"]} 去向日', '承兑汇票', f'C{rr}', serial(b['out_d']))
        C.eq(f'{b["no"]} 金额', '承兑汇票', f'D{rr}', b['amt'])
        C.eq(f'{b["no"]} 贴现利息', '承兑汇票', f'E{rr}', b['fee'] if b['out'] == 2 else 0)
        C.eq(f'{b["no"]} 应到账', '承兑汇票', f'F{rr}', b['tr'])
        C.eq(f'{b["no"]} 已到账', '承兑汇票', f'G{rr}', M.bill_cash(b, M.e))
        C.eq(f'{b["no"]} 还没到', '承兑汇票', f'H{rr}', M.bill_tr(b, M.e))
    C.blank('在途 清单后面', '承兑汇票', f'A{P["L4"] + len(trl)}')
    got_f = lambda lo, hi: sum(b['amt'] for b in M.pj if b['ok'] and b['dir'] == 1 and not b['open'] and inr(b['mg'], lo, hi))
    fns = [got_f] + [(lambda lo, hi, o=o: sum(b['amt'] for b in M.pj if b['ok'] and b['out'] == o and inr(b['mo'], lo, hi))) for o in (1, 2, 3, 4)]
    fns += [lambda lo, hi: sum(r['net'] for r in M.zj if r['ct'] == CT['票据兑现'] and inr(r['m'], lo, hi)),
            lambda lo, hi: sum(b['amt'] for b in M.pj if b['ok'] and b['dir'] == 2 and not b['open'] and inr(b['mg'], lo, hi)),
            lambda lo, hi: -sum(r['net'] for r in M.zj if r['ct'] == CT['票据兑付'] and inr(r['m'], lo, hi))]
    for i, fn in enumerate(fns):
        rr = P['M0'] + i
        tot = 0
        for j in range(12):
            m = M.ym(j + 1)
            w = fn(m, m)
            tot += w
            C.eq(f'票据⑤ {i} {j + 1}月', '承兑汇票', f'{CL(2 + j)}{rr}', w)
        C.eq(f'票据⑤ {i} 本年', '承兑汇票', f'N{rr}', tot)
    # ---------------------------------------------------------------- 往来对账单
    dz_checks(C, M, ROWS)
    mx_checks(C, M, ROWS)
    home_checks(C, M, ROWS)
    return C.out


def dz_checks(C, M, ROWS):
    u, start, end, view = M.dz
    j = M.uidx.get(u, 0) if u else next((jj for jj, uu in enumerate(M.units, 1) if uu['ok']), 0)
    start = start or M.year_start
    end = end or M.month_end
    t = M.units[j - 1]['t'] if j else 0
    v = 1 if view == '应收' else 2 if view == '应付' else (1 if t in (1, 3) else 2)
    sg = 1 if v == 1 else -1
    rows = []                                 # (date, order, src, dh)
    for r in M.sr:
        if r['ok'] and not r['isin'] and r['p'] == j:
            rows.append((r['date'], SK_OFF['sr'] + r['i'], 1, r['amt']))
    for r in M.xs:
        if r['ok']:
            if r['p'] == j:
                rows.append((r['date'], SK_OFF['xs'] + r['i'], 2, r['amt']))
            if r['fee'] and r['fp'] == j:
                rows.append((r['date'], SK_OFF['xsf'] + r['i'], 3, -r['fee']))
    for r in M.cg:
        if r['ok']:
            if r['p'] == j:
                rows.append((r['date'], SK_OFF['cg'] + r['i'], 4, -(r['amt'] + (r['fee'] if r['fp'] == r['p'] else 0))))
            if r['fee'] and r['fp'] == j and r['fp'] != r['p']:
                rows.append((r['date'], SK_OFF['cgf'] + r['i'], 5, -r['fee']))
    for r in M.fy:
        if r['ok'] and not r['ispre'] and r['p'] == j:
            rows.append((r['date'], SK_OFF['fy'] + r['i'], 6, -r['tot']))
    for r in M.tz:
        if r['ok']:
            if r['p'] == j:
                rows.append((r['date'], SK_OFF['tz'] + r['i'], 7, r['dh']))
            if r['t'] == 4 and r['q'] == j:
                rows.append((r['date'], SK_OFF['tzq'] + r['i'], 8, r['dq']))
    for b in M.pj:
        if b['ok']:
            if b['f'] == j and not b['open']:
                rows.append((b['got'], SK_OFF['pjg'] + b['i'], 9, -b['amt'] if b['dir'] == 1 else b['amt']))
            ho = b['t'] if b['out'] == 1 else b['f'] if b['out'] == 4 else 0
            if ho == j and ho:
                rows.append((b['out_d'], SK_OFF['pjo'] + b['i'], 10, b['amt']))
    for r in M.zj:
        if r['ct'] in (CT['收款'], CT['付款']) and r['p'] == j:
            rows.append((r['date'], SK_OFF['zj'] + r['i'], 11, -r['net']))
    rows.sort()
    before = [x for x in rows if x[0] < start]
    inside = [x for x in rows if start <= x[0] <= end]
    h0 = M.units[j - 1]['h0'] if j else 0
    open_ = h0 + sum(x[3] for x in before)
    L0 = ROWS['dz_L0']
    C.eq('期初', '往来对账单', 'B4', sg * open_)
    bal = open_
    inc = dec = 0
    for k, (d_, o_, src, dh) in enumerate(inside[:LB_.N_DZ]):
        rr = L0 + k
        bal += dh
        C.eq('日期', '往来对账单', f'A{rr}', serial(d_))
        if src <= 6:
            C.eq('增加', '往来对账单', f'G{rr}', sg * dh)
            inc += sg * dh
        else:
            C.eq('减少', '往来对账单', f'H{rr}', -sg * dh)
            dec += -sg * dh
        C.eq('余额', '往来对账单', f'I{rr}', sg * bal)
    C.blank('对账单 清单后面', '往来对账单', f'A{L0 + len(inside)}')
    C.eq('本期增加', '往来对账单', 'D4', inc)
    C.eq('本期减少', '往来对账单', 'F4', dec)
    C.eq('期末', '往来对账单', 'H4', sg * bal)


def mx_checks(C, M, ROWS):
    p, start, end = M.mx
    x = M.pidx.get(p, 0) if p else next((pp['i'] for pp in M.projects if pp['ok']), 0)
    start = start or M.year_start
    end = end or M.month_end
    rows = []
    for r in M.sr:
        if r['ok']:
            if r['x'] == x:
                rows.append((r['date'], SK_OFF['sr'] + r['i'], r['amt'], 0))
            elif r['isin'] and r['ix'] == x:
                rows.append((r['date'], SK_OFF['sr'] + r['i'], 0, r['amt']))
    for r in M.xs:
        if r['ok'] and r['x'] == x:
            rows.append((r['date'], SK_OFF['xs'] + r['i'], r['amt'], r['cost'] + r['fee']))
    for r in M.zj:
        if r['ct'] == CT['费用'] and r['x'] == x and r['c']['gs'] == 1:
            rows.append((r['date'], SK_OFF['zj'] + r['i'], 0, r['amt']))
    for r in M.fy:
        if r['ok'] and r['x'] == x and r['c']['gs'] == 1 and r['n'] == 1:
            rows.append((r['date'], SK_OFF['fy'] + r['i'], 0, r['tot']))
    for r in M.tz:
        if r['ok'] and r['x'] == x and r['t'] <= 2:
            rows.append((r['date'], SK_OFF['tz'] + r['i'], r['kamt'] if r['t'] == 1 else 0, r['kamt'] if r['t'] == 2 else 0))
    rows.sort()
    inside = [r for r in rows if start <= r[0] <= end]
    L0 = ROWS['xmx_L0']
    cum = rv = cs = 0
    for k, (d_, o_, a, b) in enumerate(inside[:LB_.N_MX]):
        rr = L0 + k
        cum += a - b
        rv += a
        cs += b
        C.eq('日期', '项目明细', f'A{rr}', serial(d_))
        C.eq('收入', '项目明细', f'G{rr}', a)
        C.eq('成本', '项目明细', f'H{rr}', b)
        C.eq('累计', '项目明细', f'I{rr}', cum)
    C.blank('明细 清单后面', '项目明细', f'A{L0 + len(inside)}')
    C.eq('本期收入', '项目明细', 'G4', rv)
    C.eq('本期成本', '项目明细', 'H4', cs)


def home_checks(C, M, ROWS):
    ms = {'M': M.months_of('M'), 'Y': M.months_of('Y')}
    for k in ('rev', 'cogs', 'gp', 'op', 'np'):
        rr = ROWS[f'home_{k}']
        C.eq(f'首页 {k} 本月', '首页', f'B{rr}', M.pl_line(k, ms['M']))
        C.eq(f'首页 {k} 本年', '首页', f'C{rr}', M.pl_line(k, ms['Y']))
    v = M.bs(M.e)
    for k in ('cash', 'bill', 'ar', 'inv', 'ap', 'npay', 'loan', 'chk'):
        C.eq(f'首页 {k}', '首页', f'B{ROWS["home_bs_" + k]}', v[k])
    tot = {}
    for b in list(range(1, PUB + 1)):
        o = M.seg_period(b, ms['Y'])
        for i, k in enumerate(('rvt', 'cgt', 'gpb', 'opb', 'npa')):
            C.eq(f'首页 版块{b} {k}', '首页', f'{CL(2 + i)}{ROWS[f"home_bk_{b}"]}', o[k])
            tot[k] = tot.get(k, 0) + o[k]
    for i, k in enumerate(('rvt', 'cgt', 'gpb', 'opb', 'npa')):
        C.eq(f'首页 合计 {k}', '首页', f'{CL(2 + i)}{ROWS["home_bk_T"]}', tot[k])
    d = M.d
    q0 = ROWS['home_q0']
    sheets = [None, 'dw', 'xm', 'cl', 'ml', 'sr', 'xs', 'cg', 'pd', 'zj', 'fy', 'tz', 'pj', None]
    from tmodelyz import red
    for i, key in enumerate(sheets):
        rows = d[key] if key else []
        reds = sum(1 for x in rows if red(x.get('tip', '')))
        notes = sum(1 for x in rows if (x.get('tip') or '').startswith('注意'))
        C.eq(f'首页 红字 {key}', '首页', f'B{q0 + i}', reds)
        C.eq(f'首页 注意 {key}', '首页', f'C{q0 + i}', notes)
    c0 = ROWS['home_c0']
    C.eq('首页 待查', '首页', f'B{c0}', v['chk_a'] + v['chk_l'])
    C.eq('首页 营业成本公共', '首页', f'B{c0 + 1}', M.pl_line('cpub', ms['Y']))
    neg = sum(1 for j, rows in M.inv.items() if M.e >= 1 and rows[M.e - 1]['q1'] < -0.0001)
    C.eq('首页 负库存', '首页', f'B{c0 + 2}', neg)
    nc = sum(x['nc'] for rows in M.inv.values() for x in rows if x['m'] <= M.e)
    C.eq('首页 没单价', '首页', f'B{c0 + 3}', nc)
    soon = sum(1 for b in M.pj if (M.bill_hand(b, M.e) > 0 or M.bill_iss(b, M.e) > 0.005) and (b['due'] - M.month_end).days <= 30)
    C.eq('首页 快到期', '首页', f'B{c0 + 4}', soon)
    C.eq('首页 在途', '首页', f'B{c0 + 5}', sum(M.bill_tr(b, M.e) for b in M.pj))
    C.eq('首页 超期', '首页', f'B{c0 + 6}', sum(M.aging(j)[5] for j in range(1, len(M.units) + 1)))
