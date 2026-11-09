"""Synthetic test of A105 (医药 CSO): the made-up books of tdata105.py (开账 2025-10-01, 录入本截止日期 2026-03-31) are recalculated
in LibreOffice as a merged copy, and every auto column of the entry book (服务合同、委托方、供应商、账户余额、费率表、流向、结算、活动、成本、
资金台帐、提成、工资、发票识别、提示) and every report sheet (首页、利润表、资产负债表、项目利润、服务费结算汇总、合规检查、应收／应付账款、
两张对账单、工资佣金汇总、资金汇总、发票汇总) are compared with the independent Python model of tmodel105.py, for three looks of the 首页:
empty (= 2026年3月), 2025年12月 and 2026年4月 (later than the entry book's 截止日期), each with other 对账单 selections.
usage: test105.py <recalc.py> <输出资料夹> [--reuse] [--clean]
       test105.py <recalc.py> <输出资料夹> --pair [--clean]   the two linked books with these data (--clean: no rows typed wrong; = 示范)"""
import datetime as dt
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as cl
from layout105 import *
import tdata105 as T
import tmodel105
from tmodel105 import xr, tx, isnum, N
import report105
import stmt105
from rbase105 import (ROWS, HOME, LR, ZC, XL, JH, HG, YS, DZK, YF, DZG, GZH, ZB, FPH, N_HT, N_KH, N_GY, N_YG, N_CP, N_AT)
import build105

D = dt.date


# ============================================================================= read the recalculated book
def grab(path, sheets):
    wb = load_workbook(path, data_only=True, read_only=True)
    out = {}
    for n in sheets:
        out[n] = {r: row for r, row in enumerate(wb[n].iter_rows(values_only=True), 1)}
    wb.close()
    return out


class Book:
    def __init__(self, data_):
        self.data = data_

    def v(self, sheet, ref, row=None):
        if row is None:
            col = ''.join(ch for ch in ref if ch.isalpha())
            row = int(ref[len(col):])
        else:
            col = ref
        r = self.data[sheet].get(row) or ()
        c = ci(col) - 1
        x = r[c] if c < len(r) else None
        if isinstance(x, dt.datetime):
            x = x.date()
        return x


class Check:
    def __init__(self):
        self.n = 0
        self.bad = []

    def eq(self, what, got, want, tol=0.006):
        self.n += 1
        if isinstance(want, D) and isnum(got):
            got = D(1899, 12, 30) + dt.timedelta(days=int(got))
        if isinstance(want, D) and isinstance(got, D):
            if got == want:
                return True
        if want in (None, '') and got in (None, ''):
            return True
        if isnum(want) and want == 0 and got in (None, ''):
            got = 0
        if isnum(want) and isnum(got):
            if abs(got - want) <= tol:
                return True
        elif not isinstance(want, D) and tx(got) == tx(want):
            return True
        self.bad.append(f'{what}: got {got!r}, want {want!r}')
        return False

    def true(self, what, cond):
        self.n += 1
        if not cond:
            self.bad.append(what)

    def report(self, label):
        print(f'{label}: {self.n - len(self.bad)}/{self.n} ok')
        for b in self.bad[:80]:
            print('  ✘', b)
        if len(self.bad) > 80:
            print(f'  … {len(self.bad) - 80} more')


def red(t):
    t = tx(t)
    return bool(t) and not t.startswith('注意') and not t.startswith('（')


def hint_check(ck, what, tip, hint):
    if hint:
        ck.true(f'{what} 提示应有「{hint}」，是「{tip}」', hint in tx(tip))
    else:
        ck.true(f'{what} 提示不该是红字：「{tip}」', not red(tip))


# ============================================================================= entry book
def check_entry(M, B, ck):
    for j, want in enumerate(M.entry_accounts()):
        if want is not None:
            ck.eq(f'账户余额 {M.acc[j]}', B.v(JC, ACCc['bal'], ACC0 + j), want)
            ck.true(f'账户 {M.acc[j]} 提示不该是红字', not red(B.v(JC, ACCc['tip'], ACC0 + j)))
    for side, sh, C, plist in ((1, KH, KHc, M.kh), (2, GY, GYc, M.gy)):
        for p in plist:
            e = M.entry_party(side, p)
            if not e:
                continue
            x = R0 + p['i'] - 1
            for k in ('bal', 'od', 'ninv') + (('pend',) if side == 1 else ()):
                ck.eq(f'{sh} {p["name"]} {k}', B.v(sh, C[k], x), e[k])
            ck.true(f'{sh} {p["name"]} 提示不该是红字', not red(B.v(sh, C['tip'], x)))
    for e in M.emp:
        if e['name']:
            ck.true(f'员工 {e["name"]} 提示不该是红字', not red(B.v(YG, YGc['tip'], R0 + e['i'] - 1)))
    # 服务合同
    for h in M.ht:
        x = R0 + h['i'] - 1
        hint_check(ck, f'服务合同 {h.get("no")}', B.v(HT, HTc['tip'], x), h.get('hint'))
        if not h['ok']:
            ck.eq(f'服务合同 {h.get("no")} 已结算空着', B.v(HT, HTc['settled'], x), '')
            continue
        ck.eq(f'服务合同 {h["no"]} 税率', B.v(HT, HTc['rate'], x), h['rate_v'])
        for k in ('settled', 'pend', 'recv', 'bal', 'od', 'inv', 'uninv', 'nact', 'rev', 'cost', 'comm', 'gp', 'state'):
            ck.eq(f'服务合同 {h["no"]} {k}', B.v(HT, HTc[k], x), h[k])
    # 费率表
    for f in M.fl:
        x = R0 + f['i'] - 1
        hint_check(ck, f'费率表 第{x}行', B.v(FL, FLc['tip'], x), f.get('hint'))
        ck.eq(f'费率表 第{x}行 委托方', B.v(FL, FLc['cus'], x), M.ht[M.ck_of(f['key'], False) - 1]['cus_t'] if M.ck_of(f['key'], False) else '')
        ck.eq(f'费率表 第{x}行 适用到', B.v(FL, FLc['until'], x), f['until'])
    # 流向明细
    for f in M.lx:
        x = R0 + f['i'] - 1
        what = f'流向 第{x}行'
        hint_check(ck, what, B.v(LX, LXc['tip'], x), f.get('hint'))
        ck.eq(f'{what} 合同号', B.v(LX, LXc['con'], x), f['con_v'])
        ck.eq(f'{what} 计费方式', B.v(LX, LXc['mode'], x), f['mode'])
        ck.eq(f'{what} 单价', B.v(LX, LXc['price'], x), f['price'])
        ck.eq(f'{what} 服务费', B.v(LX, LXc['fee'], x), f['fee_v'])
        ck.eq(f'{what} 结算', B.v(LX, LXc['sett'], x), f['sett'])
    # 服务费结算
    for j in M.js:
        x = R0 + j['i'] - 1
        what = f'结算 第{x}行 {j.get("con")}'
        hint_check(ck, what, B.v(JS, JSc['tip'], x), j.get('hint'))
        ck.eq(f'{what} 结算单号', B.v(JS, JSc['no'], x), j['no_v'])
        ck.eq(f'{what} 委托方', B.v(JS, JSc['cus'], x), j['cus'])
        for k in ('f_flow', 'f_act', 'f_fix', 'calc'):
            ck.eq(f'{what} {k}', B.v(JS, JSc[k], x), j[k])
        ck.eq(f'{what} 确认金额', B.v(JS, JSc['amt'], x), j['amt_v'])
        ck.eq(f'{what} 活动次数', B.v(JS, JSc['nact'], x), j['nact'])
        if j['ok']:
            for k, want in (('rate', j['rate_u']), ('net', j['net_u']), ('tax', j['tax_u']), ('recv', j['recv_v']), ('inv', j['inv_v']),
                            ('bal', j['bal_v'])):
                ck.eq(f'{what} {k}', B.v(JS, JSc[k], x), want)
        else:
            ck.eq(f'{what} 不含税空着', B.v(JS, JSc['net'], x), '')
    # 推广活动
    for a in M.hd:
        x = R0 + a['i'] - 1
        what = f'活动 第{x}行 {a.get("no") or ""}'
        hint_check(ck, what, B.v(HD, HDc['tip'], x), a.get('hint'))
        ck.eq(f'{what} 委托方', B.v(HD, HDc['cus'], x), a['cus'])
        ck.eq(f'{what} 活动费用', B.v(HD, HDc['cost'], x), a['cost'])
        ck.eq(f'{what} 按活动服务费', B.v(HD, HDc['fee'], x), a['fee'])
        ck.eq(f'{what} 缺的资料', B.v(HD, HDc['miss'], x), a['miss'])
    # 成本登记
    for c in M.cb:
        x = R0 + c['i'] - 1
        what = f'成本 第{x}行 {c.get("memo") or ""}'
        hint_check(ck, what, B.v(CB, CBc['tip'], x), c.get('hint'))
        ck.eq(f'{what} 合同号', B.v(CB, CBc['con'], x), c['con_v'])
        ck.eq(f'{what} 委托方', B.v(CB, CBc['cus'], x), c['cus'])
        ck.eq(f'{what} 计入', B.v(CB, CBc['item'], x), c['item'])
    # 资金台帐
    for z in M.zj:
        x = z['row']
        what = f'资金台帐 第{x}行 {z["memo"]}'
        hint_check(ck, what, B.v(ZJ, ZJc['tip'], x), z.get('hint'))
        ck.eq(f'{what} 余额', B.v(ZJ, ZJc['bal'], x), z['bal'])
        ck.eq(f'{what} 收支类别', B.v(ZJ, ZJc['cat'], x), z['cat_v'])
        ck.eq(f'{what} 合同号', B.v(ZJ, ZJc['con'], x), z['con_v'])
    # 佣金提成、工资表
    for t in M.tc:
        x = R0 + t['i'] - 1
        what = f'佣金提成 第{x}行 {t.get("emp")}'
        hint_check(ck, what, B.v(TC, TCc['tip'], x), t.get('hint'))
        ck.eq(f'{what} 基数', B.v(TC, TCc['base'], x), t['base_v'])
        ck.eq(f'{what} 金额', B.v(TC, TCc['amt'], x), t['amt_v'])
        ck.eq(f'{what} 委托方', B.v(TC, TCc['cus'], x), t['cus'])
    for g in M.gz:
        x = R0 + g['i'] - 1
        what = f'工资表 第{x}行 {g.get("emp")}'
        hint_check(ck, what, B.v(GZ, GZc['tip'], x), g.get('hint'))
        for k, want in (('dept', g['dept']), ('base', g['base_v']), ('comm', g['comm']), ('gross', g['gross']), ('net', g['net'])):
            ck.eq(f'{what} {k}', B.v(GZ, GZc[k], x), want)
    # 发票
    for sh, C, lst, names in ((XX, XXc, M.xx, M.kh_names), (JX, JXc, M.jx, M.gy_names)):
        for i, v in enumerate(lst):
            x = R0 + i
            what = f'{sh} 第{x}行 {v.get("no") or ""}'
            hint_check(ck, what, B.v(sh, C['tip'], x), v.get('hint'))
            if not v['data']:
                continue
            ck.eq(f'{what} 对应单位', B.v(sh, C['party'], x), names[v['party_i'] - 1] if v['party_i'] else '')
            ck.eq(f'{what} 开票日期', B.v(sh, C['date_u'], x), v['date_u'])
            for k in ('amt', 'tax', 'total'):
                ck.eq(f'{what} {k}', B.v(sh, C[k], x), v[k])
            ck.eq(f'{what} 税率', B.v(sh, C['rate'], x), v['rate_u'])
            ck.eq(f'{what} 计入', B.v(sh, C['use'], x), v['use'])
            if sh == XX:
                ck.eq(f'{what} 对应合同', B.v(sh, C['ref'], x), v['ref_v'])
            else:
                ck.eq(f'{what} 可抵扣', B.v(sh, C['ded'], x), v['ded_v'])
                ck.eq(f'{what} 可抵扣税额', B.v(sh, C['dtax'], x), v['dtax'])
    # every sheet: the rows typed wrong are the only red ones
    d = M.d
    want_red = {HT: d['ht'], FL: d['fl'], LX: d['lx'], JS: d['js'], HD: d['hd'], CB: d['cb'], ZJ: d['zj'], TC: d['tc'], GZ: d['gz'],
                XX: d['xx'], JX: d['jx']}
    cmap = {HT: HTc, FL: FLc, LX: LXc, JS: JSc, HD: HDc, CB: CBc, ZJ: ZJc, TC: TCc, GZ: GZc, XX: XXc, JX: JXc}
    for sh, rows in want_red.items():
        n = sum(1 for r in rows if red(r.get('hint')))
        got = sum(1 for r in B.data[sh] if r >= R0 and red(B.v(sh, cmap[sh]['tip'], r)))
        ck.eq(f'{sh} 红字行数', got, n)
    n_cat_red = 0 if T.CLEAN else 1
    got = sum(1 for r in range(CAT0, CAT1 + 1) if red(B.v(JC, CATc['tip'], r)))
    ck.eq('收支类别 红字行数', got, n_cat_red)
    ck.eq('设置检查', B.v(JC, 'B', report105.SET_TIP_ROW), '')


# ============================================================================= report book
def check_list(ck, B, sh, label, x0, rows, wants, end_col='B'):
    """rows listed from x0; wants(q) = {col: value}; the row after the last must be empty"""
    for n, q in enumerate(rows):
        for col_, v in wants(q).items():
            ck.eq(f'{label} 第{n + 1}行 {col_}', B.v(sh, col_, x0 + n), v)
    ck.eq(f'{label} 列完了', B.v(sh, end_col, x0 + len(rows)), '')


def check_view(M, V, B, ck, label, view):
    Y, Mo = V['Y'], V['M']
    yd, ysum = V['yd'], V['ysum']
    ck.eq(f'{label} 期间', B.v(HOME, 'E4'), f'期间：{Y}年{Mo}月（月底 {V["m1"]:%Y-%m-%d}）')
    # ---- 利润表
    pos = ROWS['lr']
    for lab_, key, bold, _ in report105.LR_LINES:
        if lab_ is None:
            continue
        x = pos[lab_]
        if key == 'RATE':
            for m in range(1, 13):
                rv = yd[m]['rev']
                ck.eq(f'{label} 利润表 {lab_} {m}月', B.v(LR, cl(1 + m), x), '' if abs(rv) < 1e-9 else yd[m]['gross'] / rv, tol=1e-6)
            continue
        val = lambda q: sum(q[k] for k in key.split('+'))
        for m in range(1, 13):
            ck.eq(f'{label} 利润表 {lab_} {m}月', B.v(LR, cl(1 + m), x), val(yd[m]))
        ck.eq(f'{label} 利润表 {lab_} 本年', B.v(LR, 'N', x), sum(val(yd[m]) for m in range(1, Mo + 1)))
    # ---- 资产负债表
    zc = ROWS['zc']
    for col_, key_ in (('B', '月末'), ('C', '年初')):
        bs = V['bs'][key_]
        for lab_, v in bs.items():
            ck.eq(f'{label} 资产负债表 {key_} {lab_}', B.v(ZC, col_, zc[lab_]), v)
        ck.eq(f'{label} 资产负债表 {key_} 核对是 0', B.v(ZC, col_, zc['核对（资产－负债－权益，应为 0）']), 0)
    # ---- 项目利润
    htd = [q for q in V['htd'] if q['ok']]
    tot = {k: sum(q[k] for q in htd) for k in ('y_rev', 'y_pr', 'y_act', 'y_oth', 'y_comm')}
    pl = {'y_rev': ysum('rev'), 'y_pr': ysum('c_pr'), 'y_act': ysum('c_act'), 'y_oth': ysum('c_oth'), 'y_comm': ysum('c_comm')}
    for colx, k in zip('EFGHI', ('y_rev', 'y_pr', 'y_act', 'y_oth', 'y_comm')):
        ck.eq(f'{label} 项目利润 合计 {colx}', B.v(XL, colx, 6), tot[k])
        ck.eq(f'{label} 项目利润 利润表 {colx}', B.v(XL, colx, 8), pl[k])
        ck.eq(f'{label} 项目利润 公共 {colx}', B.v(XL, colx, 7), xr(pl[k] - tot[k]))
    ck.eq(f'{label} 项目利润 利润表 毛利', B.v(XL, 'J', 8), xr(pl['y_rev'] - pl['y_pr'] - pl['y_act'] - pl['y_oth'] - pl['y_comm']))
    lst = [q for q in htd if q['act_xl']]
    m1 = V['m1']
    check_list(ck, B, XL, f'{label} 项目利润', ROWS['xl']['list0'], lst, lambda q: dict(
        B=q['h']['no'], C=q['h']['cus_t'], D=tx(q['h'].get('region')), E=q['y_rev'], F=q['y_pr'], G=q['y_act'], H=q['y_oth'], I=q['y_comm'],
        J=q['y_gp'], K='' if q['y_rev'] == 0 else q['y_gp'] / q['y_rev'], L=q['c_rev'], M=q['c_cost'], N=q['c_comm'], O=q['c_gp'],
        P='未开始' if q['h']['S'] > m1 else '已到期' if q['h']['E'] < m1 else '执行中'))
    # ---- 服务费结算汇总
    J = ROWS['jh']
    sel = [q for q in V['jd'] if q['act_m']]
    check_list(ck, B, JH, f'{label} 结算汇总①', J['s1']['list0'], sel, lambda q: dict(
        B=q['j']['no_v'], C=tx(q['j'].get('con')), D=q['j']['cus'], E=q['j']['f_flow'], F=q['j']['f_act'], G=q['j']['f_fix'],
        H=N(q['j'].get('adj')), I=q['j']['amt_u'], J=tx(q['j'].get('status')) or '待确认', K=q['j']['net_u'], L=q['j']['tax_u'],
        M='不要票' if q['j']['need_u'] == 0 else q['inv'], N=q['recv'], O=xr(q['j']['amt_u'] - q['recv']), P=q['j']['nact']))
    ck.eq(f'{label} 结算汇总① 合计确认', B.v(JH, 'I', J['s1']['tot']), sum(q['j']['amt_u'] for q in sel))
    ck.eq(f'{label} 结算汇总① 合计已收', B.v(JH, 'N', J['s1']['tot']), sum(q['recv'] for q in sel))
    kl = [q for q in V['khd'] if q['name'] and q['act_s']]
    check_list(ck, B, JH, f'{label} 结算汇总②', J['s2']['list0'], kl, lambda q: dict(
        B=q['name'], **{cl(2 + m): q['s'][m - 1] for m in range(1, 13)}, O=q['s_y'], P=q['s_pend']))
    ck.eq(f'{label} 结算汇总② 全年合计', B.v(JH, 'O', J['s2']['tot']), sum(q['s_y'] for q in kl))
    pl_ = [q for q in V['cpd'] if q['act']]
    check_list(ck, B, JH, f'{label} 结算汇总③', J['s3']['list0'], pl_, lambda q: dict(
        B=q['p']['name'], C=q['p']['spec'], **{cl(3 + m): q['f'][m - 1] for m in range(1, 13)}, P=q['y_fee'], Q=q['y_qty'], R=q['y_amt']))
    ul = [q for q in htd if q['act_un']]
    check_list(ck, B, JH, f'{label} 结算汇总④', J['s4']['list0'], ul, lambda q: dict(B=q['h']['no'], C=q['h']['cus_t'], D=q['utext'],
                                                                                       E=q['n_un']))
    # ---- 合规检查
    H = ROWS['hg']
    for j in range(N_AT):
        x = H['t0'] + j
        name = M.at_names[j]
        if not name:
            ck.eq(f'{label} 合规① 第{j + 1}行空着', B.v(HG, 'A', x), '')
            continue
        ai = j + 1
        mo = [a for a in M.hd if a['ok'] and a['ai'] == ai and a['mi'] == Y * 12 + Mo]
        yr = [a for a in M.hd if a['ok'] and a['ai'] == ai and Y * 12 + 1 <= a['mi'] <= Y * 12 + Mo]
        want = dict(A=name, B=len(mo), C=sum(N(a.get('people')) for a in mo), D=sum(a['cost'] for a in mo),
                    E=sum(1 for a in mo if a['nmiss'] > 0), F=len(yr), G=sum(N(a.get('people')) for a in yr), H=sum(a['cost'] for a in yr),
                    I=sum(1 for a in yr if a['nmiss'] > 0))
        for col_, v in want.items():
            ck.eq(f'{label} 合规① {name} {col_}', B.v(HG, col_, x), v)
    hl = [q for q in htd if q['act_hg']]

    def hstat(q):
        if q['y_noact'] > 0:
            return f'✘ 有服务费没有活动记录（{q["y_noact"]} 个月）'
        return f'注意：资料不全 {q["y_miss"]} 次' if q['y_miss'] > 0 else '✔'
    check_list(ck, B, HG, f'{label} 合规②', H['s2']['list0'], hl, lambda q: dict(
        B=q['h']['no'], C=q['h']['cus_t'], D=q['m_amt'], E=q['m_nact'], F=q['m_acost'], G=q['m_miss'], H=q['y_amt'], I=q['y_nact'],
        J=q['y_acost'], K=q['y_miss'], L=q['y_noact'], M=hstat(q)))
    na = [q for q in V['jd'] if q['act_na']]
    check_list(ck, B, HG, f'{label} 合规③', H['s3']['list0'], na, lambda q: dict(
        B=q['j']['no_v'], C=tx(q['j'].get('con')), D=q['j']['cus'], E=q['j']['rd'], F=q['j']['amt_u'],
        G=tx(q['j'].get('status')) or '待确认'))
    hd_ = V['hdd'][:report105.HD_LIST]
    check_list(ck, B, HG, f'{label} 合规④', H['s4']['list0'], hd_, lambda a: dict(
        B=tx(a.get('no')), C=a['date_u'], D=tx(a.get('con')), E=a['cus'], F=tx(a.get('atype')), G=tx(a.get('topic')), H=a['miss'],
        I=a['cost']))
    # ---- 应收账款 / 应付账款
    for sh, key_, kind in ((YS, 'khd', 'kh'), (YF, 'gyd', 'gy')):
        rows = [q for q in V[key_] if q['name'] and q['act']]
        L = ROWS[f'party_{kind}']
        check_list(ck, B, sh, f'{label} {sh}', L['list0'], rows, lambda q: dict(
            B=q['name'], C=q['b_m0'], D=q['m_bill'], E=q['m_cash'], F=q['b_m1'], G=q['nd'], H=q['u0'] - q['u3'], I=q['u3'] - q['u6'],
            J=q['u6'] - q['u12'], K=q['u12'], L=q['pend'] if kind == 'kh' else q['type'], M=q['last'], N=q['contact']))
        allq = [q for q in V[key_] if q['name']]
        for col_, k in (('C', 'b_m0'), ('D', 'm_bill'), ('E', 'm_cash'), ('F', 'b_m1'), ('G', 'nd'), ('K', 'u12')):
            ck.eq(f'{label} {sh} 合计 {col_}', B.v(sh, col_, L['tot']), sum(q[k] for q in allq))
    # ---- 对账单
    for kind, sh in (('kh', DZK), ('gy', DZG)):
        st = M.statement(V, kind, view[kind], view[kind + '0'], view[kind + '1'])
        names = ROWS[f'st_{kind}']
        cols = ROWS[f'st_{kind}_cols']
        val = lambda nm_: B.v(sh, cols['val'], names[nm_])
        who = '委托方' if kind == 'kh' else '供应商'
        ck.eq(f'{label} {sh} 选的', val(f'选{who}序'), st['sel'])
        ck.eq(f'{label} {sh} 起', val(f'{who}对账起'), st['d0'])
        ck.eq(f'{label} {sh} 止', val(f'{who}对账止'), st['d1'])
        if not st['sel']:
            continue
        ck.eq(f'{label} {sh} 期初', val(f'{who}期初'), st['open'])
        ck.eq(f'{label} {sh} 本期交易', val(f'{who}本期交易'), st['trade'])
        ck.eq(f'{label} {sh} 本期收付', val(f'{who}本期收付'), st['cash'])
        ck.eq(f'{label} {sh} 期末', val(f'{who}期末'), st['close'])
        ck.eq(f'{label} {sh} 上期结转', B.v(sh, 'H', 12), st['open'])
        x0 = stmt105.LINE0
        for n, l_ in enumerate(st['lines']):
            x = x0 + n
            r = l_['r']
            w = f'{label} {sh} 第{n + 1}行'
            want = dict(A=n + 1, B=l_['date'], F=l_['inc'] if l_['src'] == 1 else '', G=l_['dec'] if l_['src'] == 2 else '', H=l_['bal'])
            if kind == 'kh':
                if l_['src'] == 1:
                    want.update(C=r['no_v'], D=tx(r.get('con')), I=tx(r.get('status')) or '待确认', J=tx(r.get('note')))
                else:
                    want.update(C=('退款' if r['recv'] < 0 else '收款') + (('：' + tx(r.get('memo'))) if tx(r.get('memo')) else ''), D=r['con_v'])
            else:
                if l_['src'] == 1:
                    want.update(C=tx(r.get('memo')), D=tx(r.get('cat')), E=r['con_v'] + ((' ' + tx(r.get('act'))) if tx(r.get('act')) else ''),
                                I='是' if r['need_u'] == 1 else '否', J=tx(r.get('note')))
                else:
                    want.update(C=('退款' if r['paid'] < 0 else '付款') + (('：' + tx(r.get('memo'))) if tx(r.get('memo')) else ''))
            for col_, v in want.items():
                ck.eq(f'{w} {col_}', B.v(sh, col_, x), v)
        xt = x0 + len(st['lines'])
        ck.eq(f'{label} {sh} 本期合计行', B.v(sh, 'B', xt), '本期合计')
        ck.eq(f'{label} {sh} 本期合计 F', B.v(sh, 'F', xt), st['trade'])
        ck.eq(f'{label} {sh} 本期合计 G', B.v(sh, 'G', xt), st['cash'])
        ck.eq(f'{label} {sh} 本期合计 H', B.v(sh, 'H', xt), st['close'])
        ck.eq(f'{label} {sh} 签章行', B.v(sh, 'B', xt + 2), f'{who}签章：')
        ck.eq(f'{label} {sh} 后面空着', B.v(sh, 'B', xt + 4), '')
    # ---- 工资佣金汇总
    G = ROWS['gzh']
    yg = V['ygd']
    mlist = [q for q in yg if q['act_m']]
    t0 = ROWS['gzh_top']
    m0d, m1_ = V['m0d'], V['m1']
    inm = lambda d_: bool(d_) and m0d < d_ <= m1_
    tops = [sum(q['m_gross'] for q in yg), sum(q['m_net'] for q in yg), sum(z['wage'] for z in M.zj if inm(z['date_u'])),
            V['bs']['月末']['应付职工薪酬'], sum(q['m_socp'] + q['m_tax'] + q['m_socc'] for q in yg),
            sum(z['whp'] for z in M.zj if inm(z['date_u'])), V['bs']['月末']['其他应付款（代扣代缴社保公积金个税）'], ysum('c_comm')]
    for k, v in enumerate(tops):
        ck.eq(f'{label} 工资佣金 上面第{k + 1}项', B.v(GZH, 'D' if k % 2 == 0 else 'I', t0 + k // 2), v)
    check_list(ck, B, GZH, f'{label} 工资①', G['s1']['list0'], mlist, lambda q: dict(
        B=q['e']['name'], C=q['e']['dept'], D=WAGE_LINES[q['e']['line_i'] - 1], E=q['m_base'], F=q['m_perf'], G=q['m_allow'],
        H=q['m_comm'], I=q['m_gross'], J=q['m_socp'], K=q['m_tax'], L=q['m_net'], M=q['m_socc']))
    ylist = [q for q in yg if q['act_y']]
    check_list(ck, B, GZH, f'{label} 工资②', G['s2']['list0'], ylist, lambda q: dict(
        B=q['e']['name'], **{cl(2 + m): q['g'][m - 1] for m in range(1, 13)}, O=q['y_gross'], P=q['y_comm'], Q=q['y_net'], R=q['y_out']))
    cm = [q for q in htd if q['act_cm']]
    check_list(ck, B, GZH, f'{label} 工资③', G['s3']['list0'], cm, lambda q: dict(
        B=q['h']['no'], C=q['h']['cus_t'], D=q['y_amt'], E=q['y_comm'], F='' if q['y_amt'] == 0 else q['y_comm'] / q['y_amt']))
    # ---- 资金汇总
    Z = ROWS['zb']
    accs = []
    for j, a in enumerate(V['zb']):
        x = Z['a0'] + j
        if a is None:
            ck.eq(f'{label} 资金汇总 第{x}行空着', B.v(ZB, 'A', x), '')
            continue
        accs.append(a)
        for col_, k in zip('ABCDEFGH', ('name', 'type', 'c', 'd', 'e', 'f', 'g', 'h')):
            ck.eq(f'{label} 资金汇总 {a["name"]} {col_}', B.v(ZB, col_, x), a[k])
    for col_, k in zip('CDEFGH', 'cdefgh'):
        ck.eq(f'{label} 资金汇总 合计 {col_}', B.v(ZB, col_, Z['at']), sum(a[k] for a in accs))
    for n, c in enumerate(V['cats']):
        x = Z['cat0'] + n
        for col_, v in dict(A=c['name'], B=c['type'], C=c['inc'], D=c['out'], E=xr(c['inc'] - c['out']), F=c['n']).items():
            ck.eq(f'{label} 资金汇总② {c["name"]} {col_}', B.v(ZB, col_, x), v)
    ck.eq(f'{label} 资金汇总② 列完了', B.v(ZB, 'A', Z['cat0'] + len(V['cats'])), '')
    for m, q in enumerate(V['zb_months']):
        x = Z['m0'] + m
        for col_, v in dict(B=q['inc'], C=q['out'], D=xr(q['inc'] - q['out']), E=q['bal']).items():
            ck.eq(f'{label} 资金汇总③ {m + 1}月 {col_}', B.v(ZB, col_, x), v)
    # ---- 发票汇总
    F = ROWS['fph']
    for m in range(1, 13):
        x = F['m0'] + m - 1
        a, b = D(Y, m, 1), tmodel105.eom(D(Y, m, 1))
        inm2 = lambda v: v['data'] and isinstance(v['date_u'], D) and a <= v['date_u'] <= b
        xs = [v for v in M.xx if inm2(v)]
        js_ = [v for v in M.jx if inm2(v)]
        dtax = sum(v['dtax'] for v in js_)
        tax = sum(v['tax'] for v in xs if v['use'])
        want = dict(B=sum(1 for v in xs if v['first']), C=sum(v['amt'] for v in xs if v['use']), D=tax,
                    E=sum(v['total'] for v in xs if v['use']), F=sum(1 for v in js_ if v['first']), G=sum(v['total'] for v in js_ if v['use']),
                    H=sum(v['tax'] for v in js_ if v['use']), I=dtax, J=xr(tax - dtax), K=xr(xr(tax - dtax) * M.sur), L=yd[m]['vat'])
        for col_, v in want.items():
            ck.eq(f'{label} 发票汇总① {m}月 {col_}', B.v(FPH, col_, x), v)
    for k_, key_, verb in ((0, 'khd', '开'), (1, 'gyd', '收')):
        rows = [q for q in V[key_] if q['name'] and q['act_i']]

        def status(q, verb=verb):
            n1 = q['n_m1']
            return f'已{verb}齐' if abs(n1) < 0.005 else (f'还要{verb} {n1:,.2f}' if n1 > 0 else f'多{verb}了 {-n1:,.2f}')
        check_list(ck, B, FPH, f'{label} 发票汇总{"②" if k_ == 0 else "③"}', F['sec'][k_]['list0'], rows, lambda q: dict(
            B=q['name'], C=q['n_y0'], D=q['y_need'], E=q['y_inv'], F=q['n_m1'], G=status(q)))
    # ---- 首页
    xl = ROWS['home_left']
    left = ['rev', 'cogs', 'gross', 'e_sell+e_admin+e_fin', 'net', 'recv', 'paid', 'n_act']
    for k, key in enumerate(left):
        val = lambda q: sum(q[k_] for k_ in key.split('+'))
        ck.eq(f'{label} 首页① {key} 本月', B.v(HOME, 'B', xl + k), val(yd[Mo]))
        ck.eq(f'{label} 首页① {key} 本年', B.v(HOME, 'C', xl + k), sum(val(yd[m]) for m in range(1, Mo + 1)))
    kh_, gy_ = [q for q in V['khd'] if q['name']], [q for q in V['gyd'] if q['name']]
    bsm = V['bs']['月末']
    right = [sum(q['b_m1'] for q in kh_ if q['b_m1'] > 0), sum(q['u0'] for q in kh_), sum(q['pend'] for q in kh_),
             -sum(q['b_m1'] for q in kh_ if q['b_m1'] < 0), sum(q['b_m1'] for q in gy_ if q['b_m1'] > 0), sum(q['u0'] for q in gy_),
             sum(a['h'] for a in accs), bsm['应交税费（增值税及附加）'], bsm['应付职工薪酬'], sum(q['n_m1'] for q in kh_ if q['n_m1'] > 0),
             sum(q['n_m1'] for q in gy_ if q['n_m1'] > 0), 0]
    for k, v in enumerate(right):
        ck.eq(f'{label} 首页② 第{k + 1}项', B.v(HOME, 'G', ROWS['home_right'] + k), v)
    comp = [sum(q['act_na'] for q in V['jd']), sum(q['m_noact'] for q in htd), len(V['hdd']), sum(q['act_un'] for q in htd),
            sum(q['pend'] for q in kh_)]
    for k, v in enumerate(comp):
        ck.eq(f'{label} 首页③ 第{k + 1}项', B.v(HOME, 'B', ROWS['home_comp'] + k), v)
    for i, (lab, sh, col_, r0, r1) in enumerate(report105.ENTRY_TIPS):
        tips = [B.v(sh, col_, r) for r in range(r0, r1 + 1)]
        ck.eq(f'{label} 首页④ {lab} 红字', B.v(HOME, 'G', ROWS['home_tips'] + i), sum(1 for t in tips if red(t)))
        ck.eq(f'{label} 首页④ {lab} 注意', B.v(HOME, 'H', ROWS['home_tips'] + i), sum(1 for t in tips if tx(t).startswith('注意')))
    for j, a in enumerate(V['zb']):
        ck.eq(f'{label} 首页⑤ 第{j + 1}个账户', B.v(HOME, 'B', ROWS['home_acc'] + j), a['h'] if a else '')


# ============================================================================= run
def fill_report_for(view):
    def f(wb):
        ws = wb[HOME]
        ws['B4'] = view['year']
        ws['D4'] = view['month']
        for kind, sh in (('kh', DZK), ('gy', DZG)):
            s = wb[sh]
            s['B3'] = view[kind]
            s['E3'] = view[kind + '0']
            s['G3'] = view[kind + '1']
    return f


def main():
    recalc, outdir = sys.argv[1], sys.argv[2]
    T.CLEAN = '--clean' in sys.argv
    xgs = '--xgs' in sys.argv              # 小规模纳税人 variant (the template's default): one look of the 首页
    if xgs:
        T.SETTINGS['ttype'] = '小规模纳税人'
    views = T.VIEWS[:1] if xgs else T.VIEWS
    stem = 'test105x' if xgs else 'test105'
    os.makedirs(outdir, exist_ok=True)
    if '--pair' in sys.argv:
        info = build105.main(outdir, recalc, fill=T.fill, fill_report=fill_report_for(dict(year=None, month=None, kh=None, kh0=None,
                                                                                            kh1=None, gy=None, gy0=None, gy1=None)))
        print('pair built:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas', 'time_texts')})
        return 0 if (info.get('total_errors') == 0 and info.get('time_texts') == 0) else 1
    ck = Check()
    if '--reuse' not in sys.argv:
        for k, view in enumerate(views):
            path = os.path.join(outdir, f'{stem}_v{k + 1}.xlsx')
            info = build105.recalc_merged(path, recalc, T.fill, fill_report_for(view))
            print(view['label'], {k_: info.get(k_) for k_ in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '',
                  flush=True)
            ck.eq(f'{view["label"]} 公式错误', info.get('total_errors'), 0)
    wb = Workbook()
    report105.build_report(wb, ext=False)              # ROWS
    M = tmodel105.Model()
    sheets = ENTRY_SHEETS[:-1] + [HOME, LR, ZC, XL, JH, HG, YS, DZK, YF, DZG, GZH, ZB, FPH]
    for k, view in enumerate(views):
        B = Book(grab(os.path.join(outdir, f'{stem}_v{k + 1}.xlsx'), sheets))
        if k == 0:
            check_entry(M, B, ck)
        V = M.view(view['year'], view['month'])
        check_view(M, V, B, ck, view['label'], view)
    ck.report('A105 test' + (' (--clean)' if T.CLEAN else '') + (' (小规模纳税人)' if xgs else ''))
    return 0 if not ck.bad else 1


if __name__ == '__main__':
    sys.exit(main())
