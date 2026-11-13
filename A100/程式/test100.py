"""Synthetic test of A100 (电梯公司：销售安装、维修保养、配件): 开账 2025-10-01, 录入本截止日期 2026-03-31 (the data: tdata100.py).
Every auto column of the entry book (合同表右边、客户供应商、账户余额、收费单配件单合计和提成、检验检测费、发票识别、提示) and every cell of the
report sheets are compared with an independent Python model (tmodel100.py for the entry book, tview100.py for the report book), for
three looks of the 首页: empty (2026-01-01..2026-03-31), 2025-10-01..2025-12-31 and 2026-02-01..2026-06-30 (later than the entry
book's 截止日期), each with other picks on 项目明细、合同对账单、维保分户账、维保人提成、资金日记账、往来款; the 资产负债表 must balance (期末、年初).
usage: test100.py <recalc.py> <输出资料夹> [--reuse] [--clean]
       test100.py <recalc.py> <输出资料夹> --pair [--clean]   the two linked books with these data (--clean: no rows typed wrong; = 示范)"""
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string as ci, get_column_letter as CL
import tdata100 as T
from tmodel100 import *
from tview100 import view
from common import MONEY, INT, PCT, DATE
import report100
import report100b as RB
from rbase100 import (ROWS, HOME, YS, YF, HT, ZBJ, FPG, FPH, WBG, MK, ZB, PLS, BSS, XMS, XDS, DZS, WFS, TCS, RJS, CDS, WLS, N_PRJ)
import build100


# ============================================================================= read the recalculated book
def grab(path, sheets):
    wb = load_workbook(path, data_only=True, read_only=True)
    out = {}
    for n in sheets:
        ws = wb[n]
        out[n] = {}
        for r, row in enumerate(ws.iter_rows(values_only=True), 1):
            out[n][r] = row
    wb.close()
    return out


class Book:
    def __init__(self, data_):
        self.data = data_

    def v(self, sheet, ref, row=None):
        """v(sheet, 'B7') or v(sheet, 'B', 7)"""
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
        if isinstance(want, D) and isinstance(got, (int, float)) and not isinstance(got, bool):
            got = D(1899, 12, 30) + dt.timedelta(days=int(got))
        if want in (None, '') and got in (None, ''):
            return True
        if isnum(want) and want == 0 and got in (None, ''):
            got = 0
        if isnum(want) and isnum(got):
            if abs(got - want) <= tol:
                return True
        elif tx(got) == tx(want):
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


def hint_check(ck, what, hint, tip):
    if hint:
        ck.true(f'{what} 提示应有「{hint}」，是「{tip}」', hint in tx(tip))
    else:
        ck.true(f'{what} 提示不该是红字：「{tip}」', not red(tip))


# ============================================================================= compare: entry book
def check_entry(M, B, ck):
    for j, want in enumerate(M.entry_accounts()):
        if want is not None:
            ck.eq(f'账户余额 {M.acc[j]}', B.v(JC, ACCc['bal'], ACC0 + j), want)
    for side, sh, plist in ((1, KH, M.kh), (2, GY, M.gy)):
        for p in plist:
            e = M.entry_party(side, p)
            if not e:
                continue
            x = R0 + p['i'] - 1
            for k in ('bal', 'od', 'ret', 'ninv'):
                ck.eq(f'{sh} {p["name"]} {k}', B.v(sh, PTc[k], x), e[k])
            ck.eq(f'{sh} {p["name"]} 提示', red(B.v(sh, PTc['tip'], x)), False)
    for sh, C, lst, money in ((XA, XAc, M.xa, 'recv'), (WB, WBc, M.wb, 'recv'), (CA, CAc, M.ca, 'paid')):
        for r in lst:
            x = R0 + r['i'] - 1
            hint_check(ck, f'{sh} {r["no"]}', r.get('hint'), B.v(sh, C['tip'], x))
            if sh != WB and tx(r.get('no')):
                ps = r['ps']
                for j, p in enumerate(('p1', 'p2', 'p3', 'p4', 'p5')):
                    ck.eq(f'{sh} {r["no"]} {p}', B.v(sh, C[p], x), ps[j] if ps[j] is not None else '')
                if sh == XA:
                    ck.eq(f'{sh} {r["no"]} 收入确认日期', B.v(sh, C['conf'], x), r['conf_v'])
            e = M.entry_contract(r)
            if e is None:
                ck.eq(f'{sh} {r["no"]} 应收空着', B.v(sh, C['billed'], x), '')
                continue
            ck.eq(f'{sh} {r["no"]} 应收', B.v(sh, C['billed'], x), e['billed'])
            ck.eq(f'{sh} {r["no"]} 已收付', B.v(sh, C[money], x), e['got'])
            for k in ('bal', 'od', 'inv', 'uninv'):
                ck.eq(f'{sh} {r["no"]} {k}', B.v(sh, C[k], x), e[k])
            ck.eq(f'{sh} {r["no"]} 最近开票', B.v(sh, C['lastinv'], x), e['lastinv'])
            ck.eq(f'{sh} {r["no"]} 最近收付', B.v(sh, C['lastpay' if sh == CA else 'lastrec'], x), e['lastmoney'])
            ck.eq(f'{sh} {r["no"]} 税率', B.v(sh, C['rate'], x), r['rate_u'])
            if sh != WB:
                for k in ('ret', 'retl', 'left', 'rd'):
                    ck.eq(f'{sh} {r["no"]} {k}', B.v(sh, C[k], x), e[k])
                if sh == XA:
                    for k in ('cost', 'gp', 'pcd', 'rin', 'rcost'):
                        ck.eq(f'{sh} {r["no"]} {k}', B.v(sh, C[k], x), e[k])
            else:
                for k in ('months', 'total', 'per', 'nb', 'next', 'state', 'cnt', 'cost', 'recog'):
                    ck.eq(f'{sh} {r["no"]} {k}', B.v(sh, C[k], x), e[k])
                ck.eq(f'{sh} {r["no"]} 月费合计', B.v(sh, C['fee'], x), r['fee'])
    for side, sh, C, lst in ((1, SF, SFc, M.sf), (2, PJ, PJc, M.pj)):
        es = M.entry_slips(side)
        sgot = 'srecv' if side == 1 else 'spaid'
        for s, e in zip(lst, es):
            x = s['row']
            what = f'{sh} 第{x}行 {s.get("no") or ""}'
            hint_check(ck, what, s.get('hint'), B.v(sh, C['tip'], x))
            ck.eq(f'{what} 金额', B.v(sh, C['amt'], x), e['amt'])
            ck.eq(f'{what} 本单合计', B.v(sh, C['stot'], x), e.get('stot', ''))
            ck.eq(f'{what} 本单已收付', B.v(sh, C[sgot], x), e.get('got', ''))
            ck.eq(f'{what} 本单未收付', B.v(sh, C['sbal'], x), e.get('sbal', ''))
            if side == 1:
                for k, want in (('cost', s['cost_v']), ('trate', s['trate_v']), ('tcr', s['tcr_v']), ('tax', s['tax']),
                                ('profit', s['profit']), ('tc', s['tc']), ('lastrec', s.get('lastrec', ''))):
                    ck.eq(f'{what} {k}', B.v(sh, C[k], x), want)
    for r in M.jy:
        x = r['row']
        what = f'检验检测费 第{x}行'
        hint_check(ck, what, r.get('hint'), B.v(JY, JYc['tip'], x))
        ck.eq(f'{what} 单号', B.v(JY, JYc['no'], x), r['no_v'])
        ck.eq(f'{what} 维保合同号', B.v(JY, JYc['wb'], x), r['wb_v'])
        ck.eq(f'{what} 应收金额', B.v(JY, JYc['rec'], x), r['rec_v'])
        e = M.entry_jy(r)
        for k in ('paid', 'lastpay', 'upaid', 'got', 'lastrec', 'ugot', 'state'):
            ck.eq(f'{what} {k}', B.v(JY, JYc[k], x), e[k] if e else '')
    for t in M.tz:
        hint_check(ck, f'调整 第{t["row"]}行', t.get('hint'), B.v(TZ, TZc['tip'], t['row']))
    for z_ in M.zj:
        x = z_['row']
        what = f'资金台帐 第{x}行 {z_["memo"]}'
        hint_check(ck, what, z_.get('hint'), B.v(ZJ, ZJc['tip'], x))
        ck.eq(f'{what} 余额', B.v(ZJ, ZJc['bal'], x), z_['bal'])
        ck.eq(f'{what} 收支类别', B.v(ZJ, ZJc['cat'], x), z_['cat_v'])
        ck.eq(f'{what} 关联单号', B.v(ZJ, ZJc['ref'], x), z_['ref_v'])
        ck.eq(f'{what} 业务模块', B.v(ZJ, ZJc['mod'], x), z_['mod_v'])
    for i, e in enumerate(M.dt):
        x = R0 + i
        hint_check(ck, f'电梯台账 {e["no"]}', e.get('hint'), B.v(DT, DTc['tip'], x))
        ck.eq(f'电梯台账 {e["no"]} 客户', B.v(DT, DTc['cus'], x), e['cus'])
        ck.eq(f'电梯台账 {e["no"]} 合同终止日期', B.v(DT, DTc['cend'], x), e['cend'])
        ck.eq(f'电梯台账 {e["no"]} 维保人', B.v(DT, DTc['wr'], x), e['wr_v'])
    for sh, lst in ((XX, M.xx), (JX, M.jx)):
        for v_ in lst:
            x = v_['row']
            what = f'{sh} 第{x}行 {v_.get("no") or ""}'
            hint_check(ck, what, v_.get('hint'), B.v(sh, FPc['tip'], x))
            if not v_['data']:
                continue
            party_name = (M.kh_names if sh == XX else M.gy_names)[v_['party_i'] - 1] if v_['party_i'] else ''
            ck.eq(f'{what} 对应单位', B.v(sh, FPc['party'], x), party_name)
            ck.eq(f'{what} 我方公司', B.v(sh, FPc['co'], x), tx(M.co[v_['co_i'] - 1]) if v_['co_i'] else '')
            ck.eq(f'{what} 开票日期', B.v(sh, FPc['date_u'], x), v_['date_u'])
            for k in ('amt', 'tax', 'total'):
                ck.eq(f'{what} {k}', B.v(sh, FPc[k], x), v_[k])
            ck.eq(f'{what} 税率', B.v(sh, FPc['rate'], x), v_['rate_u'])
            ck.eq(f'{what} 计入', B.v(sh, FPc['use'], x), v_['use'])
            ck.eq(f'{what} 业务模块', B.v(sh, FPc['mod'], x), mod_name(v_['mod_i']))
            ck.eq(f'{what} 对应合同', B.v(sh, FPc['ref'], x), v_['ref_v'])
    d = M.d
    want_red = {XA: sum(1 for r in d['xa'] if red(r.get('hint'))), WB: sum(1 for r in d['wb'] if red(r.get('hint'))),
                CA: sum(1 for r in d['ca'] if red(r.get('hint'))), SF: sum(1 for r in d['sf'] if red(r.get('hint'))),
                PJ: sum(1 for r in d['pj'] if red(r.get('hint'))), JY: sum(1 for r in d['jy'] if red(r.get('hint'))),
                TZ: sum(1 for r in d['tz'] if red(r.get('hint'))), ZJ: sum(1 for r in d['zj'] if red(r.get('hint'))),
                DT: sum(1 for r in d['dt'] if red(r.get('hint'))), XX: sum(1 for r in d['xx'] if red(r.get('hint'))),
                JX: sum(1 for r in d['jx'] if red(r.get('hint')))}
    Cs = {XA: XAc, WB: WBc, CA: CAc, SF: SFc, PJ: PJc, JY: JYc, TZ: TZc, ZJ: ZJc, DT: DTc, XX: FPc, JX: FPc}
    for sh, n in want_red.items():
        got = sum(1 for r in B.data[sh] if r >= R0 and red(B.v(sh, Cs[sh]['tip'], r)))
        ck.eq(f'{sh} 红字行数', got, n)
    for sh, col_, r0, r1 in ((JC, COc['tip'], CO0, CO1), (JC, ACCc['tip'], ACC0, ACC1), (JC, RYc['tip'], RY0, RY1),
                             (JC, CATc['tip'], CAT0, CAT1)):
        got = sum(1 for r in range(r0, r1 + 1) if red(B.v(sh, col_, r)))
        ck.eq(f'{sh} {col_} 红字行数', got, 0)


# ============================================================================= compare: the old report sheets
def check_old(M, V, B, ck, label):
    S, E = V['start'], V['stop']
    ck.eq(f'{label} 首页期间', B.v(HOME, 'E4'), f'期间：{S.year}年{S.month}月{S.day}日 至 {E.year}年{E.month}月{E.day}日')
    for sh, key_ in ((YS, 'khd'), (YF, 'gyd')):
        rows = [q for q in V[key_] if q['act']]
        L = ROWS['party_kh' if sh == YS else 'party_gy']
        x0 = L['list0']
        for n, q in enumerate(rows):
            x = x0 + n
            w = f'{label} {sh} {q["name"]}'
            ck.eq(f'{w} 名称', B.v(sh, 'B', x), q['name'])
            want = dict(C=q['bal0'], D=q['bill'], E=q['cash'], F=q['bal1'], G=q['nd'], H=q['u0'] - q['u3'], I=q['u3'] - q['u6'],
                        J=q['u6'] - q['u12'], K=q['u12'], L=q['hret'], M=q['last_cash'], N=q['contact'])
            for col_, v_ in want.items():
                ck.eq(f'{w} {col_}', B.v(sh, col_, x), v_)
        ck.eq(f'{label} {sh} 列完了', B.v(sh, 'B', x0 + len(rows)), '')
        for col_, k in (('C', 'bal0'), ('D', 'bill'), ('E', 'cash'), ('F', 'bal1'), ('G', 'nd'), ('K', 'u12'), ('L', 'hret')):
            ck.eq(f'{label} {sh} 合计 {col_}', B.v(sh, col_, 6), sum(q[k] for q in V[key_]))
    rows = [h for h in V['hd'] if h['act_c']]
    x0 = ROWS['ht']['list0']
    tname = {1: '销售安装', 2: '维保', 3: '采购'}
    for n, h in enumerate(rows):
        x = x0 + n
        r = h['r']
        w = f'{label} 合同执行 {r["no"]}'
        want = dict(B=tname[h['typ']], C=r['no'], D=h['party'], E=mod_name(h['mod_i']), F=h['co'], G=h['sdate'] or '', H=h['total'],
                    I=h['b1'] - h['b0'], J=h['b1'], K=h['r1'], L=h['bal1'], M=h['od'], N=h['inv1'], O=h['uninv'] if h['need'] else '不要票',
                    P=h['retl'] if h['ret'] else '', Q=h['left'], R=h['state'])
        for col_, v_ in want.items():
            ck.eq(f'{w} {col_}', B.v(HT, col_, x), v_)
    ck.eq(f'{label} 合同执行 列完了', B.v(HT, 'C', x0 + len(rows)), '')
    for k_, typ in ((0, 1), (1, 3)):
        rows = [h for h in V['hd'] if h['typ'] == typ and h['act_r']]
        x0 = ROWS['zbj'][k_]['list0']
        for n, h in enumerate(rows):
            x = x0 + n
            r = h['r']
            want = dict(B=r['no'], C=h['party'], D=r['d4'] or '', E=r['d5'] or '', F=h['ret'], G=h['retr'], H=h['retl'], I=h['rstat'],
                        J=h['rdays'])
            for col_, v_ in want.items():
                ck.eq(f'{label} 质保金 {r["no"]} {col_}', B.v(ZBJ, col_, x), v_)
        ck.eq(f'{label} 质保金 {typ} 列完了', B.v(ZBJ, 'B', x0 + len(rows)), '')
    for k_, side in ((0, 1), (1, 2)):
        rows = [h for h in V['hd'] if h['side'] == side and h['act_i']]
        x0 = ROWS['fpg'][k_]['list0']
        for n, h in enumerate(rows):
            x = x0 + n
            r = h['r']
            want = dict(B=tname[h['typ']], C=r['no'], D=h['party'], E=h['co'], F=h['rate'], G=h['nb1'], H=h['inv1'], I=h['uninv'],
                        J=h['nb1'] - h['nb0'], K=h['inv1'] - h['inv0'])
            for col_, v_ in want.items():
                ck.eq(f'{label} 发票跟踪 {r["no"]} {col_}', B.v(FPG, col_, x), v_)
        ck.eq(f'{label} 发票跟踪 {side} 列完了', B.v(FPG, 'C', x0 + len(rows)), '')
    F = ROWS['fph']
    rows = [f for f in V['fd'] if f['act']]
    for n, f in enumerate(rows):
        x = F['list1'] + n
        want = dict(A=f['co'], B=f['rl'], C=f['xn'], D=f['xa'], E=f['xt'], F=f['xs'], G=f['jn'], H=f['ja'], I=f['jt'], J=f['js'],
                    K=f['xt'] - f['jt'])
        for col_, v_ in want.items():
            ck.eq(f'{label} 发票汇总 {f["co"]} {f["rl"]} {col_}', B.v(FPH, col_, x), v_)
    ck.eq(f'{label} 发票汇总① 列完了', B.v(FPH, 'A', F['list1'] + len(rows)), '')
    for col_, k in (('C', 'xn'), ('D', 'xa'), ('E', 'xt'), ('F', 'xs'), ('G', 'jn'), ('H', 'ja'), ('I', 'jt'), ('J', 'js')):
        ck.eq(f'{label} 发票汇总① 合计 {col_}', B.v(FPH, col_, F['tot']), sum(f[k] for f in V['fd']))
    for m, row in enumerate(V['months']):
        x = F['m0'] + m
        want = dict(B=row['xs'], C=row['xt'], D=row['js'], E=row['jt'], F=xr(row['xt'] - row['jt']), G=row['xn'], H=row['jn'])
        for col_, v_ in want.items():
            ck.eq(f'{label} 发票汇总② {m + 1}月 {col_}', B.v(FPH, col_, x), v_)
    for k_, key_, verb in ((0, 'khd', '开'), (1, 'gyd', '收')):
        rows = [q for q in V[key_] if q['act_i']]
        x0 = F['sec'][k_]['list0']
        for n, q in enumerate(rows):
            x = x0 + n
            n1 = q['ninv1']
            status = f'已{verb}齐' if abs(n1) < 0.005 else (f'还要{verb} {n1:,.2f}' if n1 > 0 else f'多{verb}了 {-n1:,.2f}')
            want = dict(B=q['name'], C=q['ninv0'], D=q['needp'], E=q['invd'], F=q['ninv1'], G=status)
            for col_, v_ in want.items():
                ck.eq(f'{label} 发票汇总{"③" if k_ == 0 else "④"} {q["name"]} {col_}', B.v(FPH, col_, x), v_)
        ck.eq(f'{label} 发票汇总{"③" if k_ == 0 else "④"} 列完了', B.v(FPH, 'B', x0 + len(rows)), '')
    t0 = ROWS['wbg_top']
    wbh = [h for h in V['hd'] if h['typ'] == 2]
    top = [sum(1 for h in wbh if h['r']['S'] <= E <= h['r']['E']), sum(N(h['r'].get('units')) for h in wbh if h['r']['S'] <= E <= h['r']['E']),
           sum(t['inb'] for t in V['td']), sum(h['billm'] for h in wbh), sum(h['bal1'] for h in wbh if h['bal1'] > 0), sum(h['od'] for h in wbh),
           sum(h['act_e'] for h in wbh), sum(t['alert'] for t in V['td'])]
    for k, v_ in enumerate(top):
        ck.eq(f'{label} 维保管理① 第{k + 1}项', B.v(WBG, 'F', t0 + k), v_)
    W = ROWS['wbg']
    rows = [h for h in wbh if h['act_b']]
    for n, h in enumerate(rows):
        x = W['bill']['list0'] + n
        want = dict(B=h['r']['no'], C=h['party'], D=h['proj'], E=N(h['r'].get('units')), F=h['billm'], G='要' if h['need'] else '不要',
                    H=h['bal1'], I=h['nextd'])
        for col_, v_ in want.items():
            ck.eq(f'{label} 维保管理② {h["r"]["no"]} {col_}', B.v(WBG, col_, x), v_)
    ck.eq(f'{label} 维保管理② 列完了', B.v(WBG, 'B', W['bill']['list0'] + len(rows)), '')
    rows = [h for h in wbh if h['act_e']]
    for n, h in enumerate(rows):
        x = W['exp']['list0'] + n
        want = dict(B=h['r']['no'], C=h['party'], D=h['proj'], E=N(h['r'].get('units')), F=h['r']['E'], G=h['days'], H=h['state'],
                    I=h['bal1'])
        for col_, v_ in want.items():
            ck.eq(f'{label} 维保管理③ {h["r"]["no"]} {col_}', B.v(WBG, col_, x), v_)
    ck.eq(f'{label} 维保管理③ 列完了', B.v(WBG, 'B', W['exp']['list0'] + len(rows)), '')
    rows = [t for t in V['td'] if t['alert']]
    for n, t in enumerate(rows):
        x = W['insp']['list0'] + n
        e = t['e']
        want = dict(B=e['no'], C=tx(e.get('user')), D=tx(e.get('area')), E=e['wr_v'], F=t['insp'], G=t['days'],
                    H='已经过期' if t['days'] < 0 else '快到了', I=tx(e.get('con')))
        for col_, v_ in want.items():
            ck.eq(f'{label} 维保管理④ {e["no"]} {col_}', B.v(WBG, col_, x), v_)
    ck.eq(f'{label} 维保管理④ 列完了', B.v(WBG, 'B', W['insp']['list0'] + len(rows)), '')
    K = ROWS['mk']
    tot = {k: 0 for k in ('new', 'ar', 'recv', 'ap', 'paid', 'exp', 'oth', 'cash')}
    for n, row in enumerate(V['mk']):
        x = K['r0'] + n
        for col_, k in zip('BCDEFGHI', ('new', 'ar', 'recv', 'ap', 'paid', 'exp', 'oth', 'cash')):
            ck.eq(f'{label} 业务模块 第{n + 1}行 {col_}', B.v(MK, col_, x), row[k])
            tot[k] += row[k]
    for col_, k in zip('BCDEFGHI', ('new', 'ar', 'recv', 'ap', 'paid', 'exp', 'oth', 'cash')):
        ck.eq(f'{label} 业务模块 合计 {col_}', B.v(MK, col_, K['tot']), tot[k])
    for m, row in enumerate(V['months']):
        x = K['m0'] + m
        for col_, k in zip('BCDEFGHI', ('recv', 'paid', 'exp', 'oth', 'cash', 'm1', 'm2', 'm3')):
            ck.eq(f'{label} 业务模块② {m + 1}月 {col_}', B.v(MK, col_, x), row[k])
    Z = ROWS['zb']
    for j, a in enumerate(V['zb']):
        x = Z['a0'] + j
        if a is None:
            ck.eq(f'{label} 资金汇总 第{x}行空着', B.v(ZB, 'A', x), '')
            continue
        for col_, k in zip('ABCDEFGHI', ('name', 'co', 'c', 'd', 'e', 'f', 'g', 'h', 'no')):
            ck.eq(f'{label} 资金汇总 {a["name"]} {col_}', B.v(ZB, col_, x), a[k])
    accs = [a for a in V['zb'] if a]
    for col_, k in zip('CDEFGH', 'cdefgh'):
        ck.eq(f'{label} 资金汇总 合计 {col_}', B.v(ZB, col_, Z['at']), sum(a[k] for a in accs))
    for k_, cname in enumerate(M.co):
        if not cname:
            continue
        sel = [a for a in accs if a['co'] == cname]
        for col_, k in zip('BCDE', 'cdeh'):
            ck.eq(f'{label} 资金汇总 按公司 {cname} {col_}', B.v(ZB, col_, Z['c0'] + k_), sum(a[k] for a in sel))
    sel = [a for a in accs if a['co'] not in M.co]
    for col_, k in zip('BCDE', 'cdeh'):
        ck.eq(f'{label} 资金汇总 个人/其他 {col_}', B.v(ZB, col_, Z['c0'] + N_CO), sum(a[k] for a in sel))
    for n, c in enumerate(V['cats']):
        x = Z['cat0'] + n
        want = dict(A=c['name'], B=c['type'], C=c['inc'], D=c['out'], E=xr(c['inc'] - c['out']), F=c['n'])
        for col_, v_ in want.items():
            ck.eq(f'{label} 资金汇总② {c["name"]} {col_}', B.v(ZB, col_, x), v_)
    ck.eq(f'{label} 资金汇总② 列完了', B.v(ZB, 'A', Z['cat0'] + len(V['cats'])), '')
    mk_tot = {k: sum(r[k] for r in V['mk']) for k in ('new', 'ar', 'recv', 'ap', 'paid', 'exp')}
    left = [mk_tot['ar'], mk_tot['recv'], mk_tot['ap'], mk_tot['paid'], mk_tot['exp'], mk_tot['new'], sum(f['xs'] for f in V['fd']),
            sum(f['js'] for f in V['fd'])]
    for k, v_ in enumerate(left):
        ck.eq(f'{label} 首页① 第{k + 1}项', B.v(HOME, 'B', ROWS['home_left'] + k), v_)
    kh_, gy_ = V['khd'], V['gyd']
    right = [sum(q['bal1'] for q in kh_ if q['bal1'] > 0), -sum(q['bal1'] for q in kh_ if q['bal1'] < 0), sum(q['u0'] for q in kh_),
             sum(q['u3'] for q in kh_), sum(q['hretd'] for q in kh_), sum(q['hret'] - q['hretd'] for q in kh_),
             sum(q['bal1'] for q in gy_ if q['bal1'] > 0), sum(q['u0'] for q in gy_), sum(q['hret'] for q in gy_), sum(a['h'] for a in accs),
             sum(q['ninv1'] for q in kh_ if q['ninv1'] > 0), sum(q['ninv1'] for q in gy_ if q['ninv1'] > 0)]
    for k, v_ in enumerate(right):
        ck.eq(f'{label} 首页② 第{k + 1}项', B.v(HOME, 'G', ROWS['home_right'] + k), v_)
    for k, v_ in enumerate(top):
        ck.eq(f'{label} 首页③ 第{k + 1}项', B.v(HOME, 'B', ROWS['home_wb'] + k), v_)
    for i, (lab, sh, cl, r0, r1) in enumerate(report100.ENTRY_TIPS):
        tips = [B.v(sh, cl, r) for r in range(r0, r1 + 1)]
        ck.eq(f'{label} 首页④ {lab} 红字', B.v(HOME, 'G', ROWS['home_tips'] + i), sum(1 for t in tips if red(t)))
        ck.eq(f'{label} 首页④ {lab} 注意', B.v(HOME, 'H', ROWS['home_tips'] + i), sum(1 for t in tips if tx(t).startswith('注意')))
    for j, a in enumerate(V['zb']):
        ck.eq(f'{label} 首页⑤ 第{j + 1}个账户', B.v(HOME, 'B', ROWS['home_acc'] + j), a['h'] if a else '')
    pl, bs = V['pl']['p'], V['bs']['E']
    for k, v_ in enumerate([pl['rev'], pl['cost'], pl['gp'], pl['np'], V['pl']['y']['np'], bs['wip'], bs['adv'], bs['tc']]):
        ck.eq(f'{label} 首页⑦ 第{k + 1}项', B.v(HOME, 'B', ROWS['home_pl'] + k), v_)
    ck.true(f'{label} 首页 资产负债表核对', tx(B.v(HOME, 'A', ROWS['home_bschk'])).startswith('✔'))


# ============================================================================= compare: the new report sheets
def money_cols(B, sh, x, want, what, ck):
    for col_, v_ in want.items():
        ck.eq(f'{what} {col_}', B.v(sh, col_, x), v_)


def check_new(M, V, B, ck, label, v):
    yr, mo = V['yr'], V['mo']
    stop_, start = V['stop'], V['start']
    # ---- 利润表
    P = ROWS['pl']
    for n, (lab, kind, ref) in enumerate(RB.PL_ROWS):
        x = P['x0'] + n
        ck.eq(f'{label} 利润表 第{x}行 项目', B.v(PLS, 'A', x), lab)
        for key, colx in RB.PL_COLS:
            if key.startswith('m') and int(key[1:]) > mo:
                ck.eq(f'{label} 利润表 {lab} {key}', B.v(PLS, colx, x), '')
                continue
            if kind == 'line':
                want = V['pd'][(ref, key)]
            else:
                p_ = V['pl'][key]
                want = {'tot': p_['rev'] if ref == REV_LINES else p_['cost'], 'gp': p_['gp'], 'gm': p_['gm'], 'op': p_['op'], 'pt': p_['pt'],
                        'np': p_['np']}[kind]
            ck.eq(f'{label} 利润表 {lab} {key}', B.v(PLS, colx, x), want, tol=0.006 if kind != 'gm' else 1e-9)
    # ---- 资产负债表
    R = ROWS['bs']['rows']
    for key, x in R.items():
        if key == 'sec':
            continue
        ck.eq(f'{label} 资产负债表 {key} 期末', B.v(BSS, 'B', x), V['bs']['E'][key])
        ck.eq(f'{label} 资产负债表 {key} 年初', B.v(BSS, 'C', x), V['bs']['Y'][key])
    ck.eq(f'{label} 资产负债表 核对 期末', V['bs']['E']['chk'], 0)
    ck.eq(f'{label} 资产负债表 核对 年初', V['bs']['Y']['chk'], 0)
    # ---- 项目损益
    X = ROWS['xm']
    xd = V['xd']
    for sec, typ, spec in (('s', 1, RB.XM_S), ('w', 2, RB.XM_W)):
        rows = [x_ for x_ in xd if x_['typ'] == typ and x_['on'] and x_['act']]
        x0 = X[sec]['list0']
        for n, x_ in enumerate(rows):
            row = x0 + n
            for colx, _, _, fm, key in spec:
                want = n + 1 if key is None else x_[key]
                if key == 'gm':
                    ck.eq(f'{label} 项目损益{sec} {x_["name"]} {key}', B.v(XMS, colx, row), want, tol=1e-9)
                else:
                    ck.eq(f'{label} 项目损益{sec} {x_["name"]} {key}', B.v(XMS, colx, row), want)
        ck.eq(f'{label} 项目损益{sec} 列完了', B.v(XMS, 'B', x0 + len(rows)), '')
        for colx, _, _, fm, key in spec[2:]:
            if key == 'units' and typ == 2:
                ck.eq(f'{label} 项目损益{sec} 合计 {key}', B.v(XMS, colx, X[sec]['tot']), sum(N(x_.get('units')) for x_ in xd
                                                                                         if x_['typ'] == 2 and x_['on'] and x_['act']))
            elif fm == MONEY:
                ck.eq(f'{label} 项目损益{sec} 合计 {key}', B.v(XMS, colx, X[sec]['tot']), sum(N(x_.get(key)) for x_ in xd
                                                                                         if x_['typ'] == typ and x_['on']))
    gp3 = 0
    for L, x in X['n']['rows'].items():
        val = V['pd'][(L, 'p0')]
        ck.eq(f'{label} 项目损益③ 第{L}行', B.v(XMS, 'H' if L <= 7 else 'I', x), val)
        gp3 += val if L <= 7 else -val
    ck.eq(f'{label} 项目损益③ 毛利', B.v(XMS, 'J', X['n']['tot']), xr(gp3))
    gp_all = sum(x_['gp_p'] for x_ in xd if x_['on']) + gp3
    ck.eq(f'{label} 项目损益 核对（模型）', xr(gp_all - V['pl']['p']['gp']), 0)
    ck.eq(f'{label} 项目损益 核对（表）', B.v(XMS, 'J', X['n']['chk']), 0)
    # ---- 项目明细
    sales = [x_ for x_ in xd if x_['typ'] == 1 and x_['on']]
    pick = v.get('xdt')
    if pick:
        s = next((x_['s'] for x_ in sales if x_['name'] == pick), 0)
    else:
        s = next((x_['s'] for x_ in sales if x_['act']), 0)
    xs = next((x_ for x_ in xd if x_['s'] == s), None)
    hdr = [xs['name'], xs['party'], xs['xtypes'], xs['total'], xs['stat'], xs['pc'] if xs['pc'] else '还没确认'] if xs else [''] * 6
    for k, want in enumerate(hdr):
        ck.eq(f'{label} 项目明细 表头{k + 1}', B.v(XDS, CL(2 + (k % 3) * 3), 6 + k // 3), want)
    TS = ROWS['xdt']
    hs = sorted([h for h in V['hd'] if h['slot'] == s and s], key=lambda h: h['gi'])
    blocks = {
        's': [[h['xtype'], h['no'], h['sdate'], h['total'], h['b1'], h['r1'], h['bal1'], h['inv1'], h['state']] for h in hs if h['typ'] == 1],
        'c': [[h['party'], h['no'], h['sdate'], h['total'], h['b1'], h['r1'], h['bal1'], h['inv1'], h['state']] for h in hs if h['typ'] == 3],
        'sf': [[o['date_u'], tx(o.get('no')), tx(o.get('cus')), tx(o.get('item')), o['amt_u'], o['rd'] or '还没确认'] for o in M.sf
               if s and o['rn'] and o['slot'] == s],
        'pj': [[o['date_u'], tx(o.get('no')), tx(o.get('sup')), tx(o.get('item')), o['amt_u'], o['rd'] or '还没确认'] for o in M.pj
               if s and o['rn'] and o['slot'] == s],
        'tz': [[o['date_u'], tx(o.get('side')), tx(o.get('party')), tx(o.get('kind')), o['amt_u'], o['rd'] or '还没确认'] for o in M.tz
               if s and o['rn'] and o['slot'] == s],
        'zj': [[o['date_u'], M.acc[max(1, o['acct_i']) - 1], tx(o.get('memo')), max(0, o['net']), max(0, -o['net']), tx(o['cat_v']),
                tx(o.get('cus')) + tx(o.get('sup')), tx(o.get('hand'))] for o in M.zj if s and o['rn'] and o['slot'] == s],
    }
    for tag, rows in blocks.items():
        b = TS[tag]
        ck.true(f'{label} 项目明细 {tag} 行数够', len(rows) <= b['n'])
        for n, row in enumerate(rows[:b['n']]):
            for k, want in enumerate(row):
                ck.eq(f'{label} 项目明细 {tag} 第{n + 1}行 {k + 1}', B.v(XDS, CL(1 + k), b['list0'] + n), want)
        if len(rows) < b['n']:
            ck.eq(f'{label} 项目明细 {tag} 列完了', B.v(XDS, 'A', b['list0'] + len(rows)), '')
    for k, (lab, key) in enumerate(RB.XDT_SUMM):
        ck.eq(f'{label} 项目明细 小结 {lab}', B.v(XDS, CL(2 + (k % 3) * 3), TS['summ']['list0'] + k // 3), xs[key] if xs else '')
    # ---- 合同对账单, 维保分户账, 维保人提成, 资金日记账, 承兑汇票, 往来款
    check_dz(M, V, B, ck, label, v)
    check_wf(M, V, B, ck, label, v)
    check_tc(M, V, B, ck, label, v)
    check_rj(M, V, B, ck, label, v)
    check_cd(M, V, B, ck, label)
    check_wl(M, V, B, ck, label, v)


PAY = {1: '转账', 2: '私户', 3: '现金', 4: '微信', 5: '支付宝', 6: '承兑汇票', 7: '员工代收', 8: '其他', 0: '转账'}


def check_dz(M, V, B, ck, label, v):
    names = [(1, i, tx(p['name'])) for i, p in enumerate(M.kh, 1)] + [(2, i, tx(p['name'])) for i, p in enumerate(M.gy, 1)]
    names = [n for n in names if n[2]]
    pick = v.get('dz')
    hit = next((n for n in names if n[2] == pick), None) if pick else (names[0] if names else None)
    a = v.get('dz_b') or V['start']
    b = v.get('dz_e') or V['stop']
    inp_ = lambda d_: isinstance(d_, D) and a <= d_ <= b
    upto = lambda d_: isinstance(d_, D) and d_ <= b
    side, pi = (hit[0], hit[1]) if hit else (0, 0)
    who = '客户：' if side == 1 else '供应商：'
    ck.eq(f'{label} 合同对账单 抬头', B.v(DZS, 'A4'),
          f'{who}{hit[2]}　　期间：{a.year}年{a.month}月{a.day}日 至 {b.year}年{b.month}月{b.day}日' if hit else '（在黄格选客户或供应商）')
    hdm = V['hd_by_gi']
    rows = []
    if hit:
        cands = sorted([h for h in V['hd'] if h['pi'] == pi and h['side'] == side and h['sdate'] <= b], key=lambda h: h['gi'])
        money = 'recv' if side == 1 else 'paid'
        for h in cands:
            g = h['gi']
            r_ = sum(z_[money] for z_ in M.zj if z_['islot'] == g and upto(z_['date_u']))
            sl = M.sf if side == 1 else M.pj
            sfl = sum(o['amt_u'] for o in sl if o['cslot'] == g and o['ok'] and upto(o['date_u']))
            if side == 1:
                ea = [o for o in M.xx if o['islot'] == g and o['use'] and upto(o['date_u'])]
                eb = [o for o in M.zj if o['islot'] == g and o['recv'] != 0 and upto(o['date_u'])]
                evp = sum(1 for o in ea if inp_(o['date_u'])) + sum(1 for o in eb if inp_(o['date_u']))
            else:
                ea = [o for o in M.zj if o['islot'] == g and o['paid'] != 0 and upto(o['date_u'])]
                eb = [o for o in M.jx if o['islot'] == g and o['use'] and upto(o['date_u'])]
                evp = sum(1 for o in ea if inp_(o['date_u'])) + sum(1 for o in eb if inp_(o['date_u']))
            if not (h['sdate'] >= a or abs(h['total'] + sfl - r_) > 0.005 or evp > 0):
                continue
            r = h['r']
            typ = h['typ']
            if typ == 1:
                content = r['no'] + '　' + h['xtype'] + ('　' + h['proj'] if h['proj'] else '')
            elif typ == 2:
                content = r['no'] + '　维保' + ('　' + h['proj'] if h['proj'] else '')
            else:
                content = r['no'] + ('　' + h['proj'] if h['proj'] else '')
            chg = N(r.get('chg')) if typ in (1, 3) else 0
            rem = h['state']
            if typ == 3:
                nodes = ''.join(f'{round(pct(p) * 100)}%{nm_}' for p, nm_ in zip(r['ps'], ('定金', '排产款', '货款', '验收款', '质保金'))
                                if isnum(p) and pct(p) > 0)
                rem += '；' + nodes
            if abs(chg) > 0.005:
                rem += f'；含变更 {chg:,.2f}'
            if abs(sfl) > 0.005:
                rem += f'；含挂合同的{"收费单" if side == 1 else "配件单"} {sfl:,.2f}'
            n_ = max(1, len(ea), len(eb))
            blk = len([1 for row in rows if row.get('first')]) + 1
            for k in range(n_):
                row = dict(first=k == 0, blk=blk)
                if k == 0:
                    row.update(A=blk, B=h['sdate'], C=content, D=h['total'], J=xr(h['total'] + sfl - r_), K=rem)
                if k < len(ea):
                    o = ea[k]
                    row.update(E=o['date_u'], F=o['total'] if side == 1 else o['paid'])
                    if side == 2:
                        row['I'] = PAY[o['atp']]
                if k < len(eb):
                    o = eb[k]
                    row.update(G=o['date_u'], H=o['recv'] if side == 1 else o['total'])
                    if side == 1:
                        row['I'] = PAY[o['atp']]
                rows.append(row)
        # 没挂合同的
        if side == 1:
            it = [o for o in M.sf if o['pi'] == pi and not o['lt'] and o['rn'] and inp_(o['date_u'])]
            it2 = [o for o in M.jy if o['cus_i'] == pi and o['rn'] and inp_(o['date_u'])]
            ua = [o for o in M.xx if o['party_i'] == pi and o['islot'] == 0 and o['use'] and inp_(o['date_u'])]
            ub = [o for o in M.zj if o['cus_i'] == pi and o['islot'] == 0 and o['recv'] != 0 and inp_(o['date_u'])]
        else:
            it = [o for o in M.pj if o['pi'] == pi and not o['lt'] and o['rn'] and inp_(o['date_u'])]
            it2 = [o for o in M.jy if o['sup_i'] == pi and o['rn'] and inp_(o['date_u'])]
            ua = [o for o in M.zj if o['sup_i'] == pi and o['islot'] == 0 and o['paid'] != 0 and inp_(o['date_u'])]
            ub = [o for o in M.jx if o['party_i'] == pi and o['islot'] == 0 and o['use'] and inp_(o['date_u'])]
        items = [('sf', o) for o in it] + [('jy', o) for o in it2]
        nU = max(len(items), len(ua), len(ub))
        if nU:
            rows.append(dict(C=f'没挂合同的（{a.year}-{a.month}-{a.day} 至 {b.year}-{b.month}-{b.day}）'))
            for k in range(nU):
                row = {}
                if k < len(items):
                    kind, o = items[k]
                    if kind == 'sf':
                        row.update(B=o['date_u'], C=('收费单 ' if side == 1 else '配件单 ') + tx(o.get('no')) + '　' + tx(o.get('item')),
                                   D=o['amt_u'])
                    else:
                        row.update(B=o['date_u'], C='检验检测费 ' + o['no_v'] + '　' + tx(o.get('item')), D=o['rec_u' if side == 1 else 'pay_u'])
                if k < len(ua):
                    o = ua[k]
                    row.update(E=o['date_u'], F=o['total'] if side == 1 else o['paid'])
                    if side == 2:
                        row['I'] = PAY[o['atp']]
                if k < len(ub):
                    o = ub[k]
                    row.update(G=o['date_u'], H=o['recv'] if side == 1 else o['total'])
                    if side == 1:
                        row['I'] = PAY[o['atp']]
                rows.append(row)
        tot = dict(A='合计', D=xr(sum(N(r_.get('D')) for r_ in rows)), F=xr(sum(N(r_.get('F')) for r_ in rows)),
                   H=xr(sum(N(r_.get('H')) for r_ in rows)), J=xr(sum(N(r_.get('J')) for r_ in rows)))
        rows.append(tot)
    Z = ROWS['dz']
    ck.true(f'{label} 合同对账单 行数够', len(rows) <= Z['n'] + 1)
    for n, row in enumerate(rows):
        x = Z['list0'] + n
        for colx in 'ABCDEFGHIJK':
            ck.eq(f'{label} 合同对账单 第{x}行 {colx}', B.v(DZS, colx, x), row.get(colx, ''))
    ck.eq(f'{label} 合同对账单 列完了', B.v(DZS, 'A', Z['list0'] + len(rows)), '')
    if hit:
        tot = rows[-1]
        for colx, x, want in (('C', 5, sum(1 for r_ in rows if r_.get('first'))), ('G', 5, tot['D']), ('K', 5, tot['F']), ('C', 6, tot['H']),
                              ('G', 6, tot['J'])):
            ck.eq(f'{label} 合同对账单 小结 {colx}{x}', B.v(DZS, colx, x), want)


def check_wf(M, V, B, ck, label, v):
    year = v.get('wf') or V['yr']
    hs = [h for h in V['hd'] if h['typ'] == 2 and h['S'] and h['S'].year == year]
    rows = []
    for m in range(1, 13):
        mine = sorted([h for h in hs if h['S'].month == m], key=lambda h: h['gi'])
        if not mine:
            continue
        rows.append(dict(A=f'{m} 月 合 同', B=f'{len(mine)} 份', D=sum(h['units'] for h in mine), E=sum(h['total'] for h in mine),
                         H=sum(h['inv1'] for h in mine), J=sum(h['r1'] for h in mine), K=sum(h['bal1'] for h in mine)))
        for k, h in enumerate(mine, 1):
            g = h['gi']
            inv = [o['date_u'] for o in M.xx if o['islot'] == g and o['use'] and le(o['date_u'], V['stop'])]
            rec = [o['date_u'] for o in M.zj if o['islot'] == g and o['recv'] != 0 and le(o['date_u'], V['stop'])]
            end = h['end0'] or h['E']
            rows.append(dict(A=k, B=h['party'], C=h['wr'], D=h['units'], E=h['total'],
                             F=f'{h["S"]:%y}.{h["S"].month}.{h["S"].day}-{end:%y}.{end.month}.{end.day}', G=max(inv) if inv else '',
                             H=h['inv1'], I=max(rec) if rec else '', J=h['r1'], K=h['bal1'], L=h['no'] + '　' + h['state']))
    W = ROWS['wf']
    for n, row in enumerate(rows):
        x = W['list0'] + n
        for colx in 'ABCDEFGHIJKL':
            ck.eq(f'{label} 维保分户账 第{x}行 {colx}', B.v(WFS, colx, x), row.get(colx, ''))
    ck.eq(f'{label} 维保分户账 列完了', B.v(WFS, 'A', W['list0'] + len(rows)), '')
    ck.eq(f'{label} 维保分户账 合计份数', B.v(WFS, 'B', W['tot']), f'合计（{len(hs)} 份）')
    for colx, k in (('D', 'units'), ('E', 'total'), ('H', 'inv1'), ('J', 'r1'), ('K', 'bal1')):
        ck.eq(f'{label} 维保分户账 合计 {colx}', B.v(WFS, colx, W['tot']), sum(h[k] for h in hs))


def check_tc(M, V, B, ck, label, v):
    T1 = ROWS['tc1']
    rows = [row for row in V['lr'] if row['act']]
    for n, row in enumerate(rows):
        x = T1['list0'] + n
        want = dict(A=n + 1, B=row['name'], C=row['amt'], D=row['cost'], E=row['tax'], F=row['profit'], G=row['tc'], H=row['paidp'],
                    I=row['acc'], J=row['paid'], K=row['un'])
        money_cols(B, TCS, x, want, f'{label} 维保人提成① {row["name"]}', ck)
    ck.eq(f'{label} 维保人提成① 列完了', B.v(TCS, 'B', T1['list0'] + len(rows)), '')
    for colx, k in zip('CDEFGHIJK', ('amt', 'cost', 'tax', 'profit', 'tc', 'paidp', 'acc', 'paid', 'un')):
        ck.eq(f'{label} 维保人提成① 合计 {colx}', B.v(TCS, colx, T1['tot']), sum(row[k] for row in V['lr']))
    ck.eq(f'{label} 维保人提成① 没填经手人 本期', B.v(TCS, 'H', T1['extra']),
          sum(z_['tp'] for z_ in M.zj if z_['hand_i'] == 0 and isinstance(z_['date_u'], D) and V['start'] <= z_['date_u'] <= V['stop']))
    ck.eq(f'{label} 维保人提成① 没填经手人 累计', B.v(TCS, 'J', T1['extra']),
          sum(z_['tp'] for z_ in M.zj if z_['hand_i'] == 0 and le(z_['date_u'], V['stop'])))
    pick = v.get('tc')
    names = [tx(n_) for n_ in M.ry]
    j = first_pos(names, pick) if pick else next((row['j'] for row in V['lr'] if row['act']), 0)
    sel = [s for s in M.sf if j and s['wr_i'] == j and s['ok'] and V['start'] <= s['date_u'] <= V['stop']]
    T2 = ROWS['tc2']
    for n, s in enumerate(sel):
        x = T2['list0'] + n
        tr_ = round(s['trate_u'], 4)
        note = tx(s.get('note')) + ('' if tr_ in (0.15, 0.1) else f'（税费率 {round(tr_ * 100)}%）')
        want = dict(A=n + 1, B=tx(s.get('cus')), C=tx(s.get('item')), D=s['cost_v'] if isnum(s['cost_v']) else '', E=s['date_u'], F=s['amt_u'],
                    G=tx(M.co[s['co_i'] - 1]) if s['co_i'] else '', H=tx(s.get('wr')), I=s['lrc'] or '',
                    J='' if tr_ == 0.1 else s['tax'], K=s['tax'] if tr_ == 0.1 else '', L=s['profit'], M=s['tc_u'], N=note)
        money_cols(B, TCS, x, want, f'{label} 维保人提成② 第{n + 1}行', ck)
    ck.eq(f'{label} 维保人提成② 列完了', B.v(TCS, 'A', T2['list0'] + len(sel)), '')
    for colx, f in (('D', lambda s: N(s['cost_v'])), ('F', lambda s: s['amt_u']), ('L', lambda s: s['profit']), ('M', lambda s: s['tc_u'])):
        ck.eq(f'{label} 维保人提成② 合计 {colx}', B.v(TCS, colx, T2['tot']), sum(f(s) for s in sel))


def check_rj(M, V, B, ck, label, v):
    pick = v.get('rj')
    accs = [tx(a) for a in M.acc]
    j = first_pos(accs, pick) if pick else (1 if accs[0] else 0)
    a = v.get('rj_b') or V['start']
    b = v.get('rj_e') or V['stop']
    opening = xr(M.acc_open[j - 1] + sum(z_['net'] for z_ in M.zj if z_['acct_i'] == j and isinstance(z_['date_u'], D) and z_['date_u'] < a)
                 - sum(z_['net'] for z_ in M.zj if z_['peer_i'] == j and isinstance(z_['date_u'], D) and z_['date_u'] < a)) if j else 0
    ck.eq(f'{label} 资金日记账 期初', B.v(RJS, 'F', 6), opening)
    rows = [z_ for z_ in M.zj if j and z_['rn'] and (z_['acct_i'] == j or z_['peer_i'] == j) and a <= z_['date_u'] <= b]
    bal = opening
    R = ROWS['rj']
    tin = tout = 0
    for n, z_ in enumerate(rows):
        x = R['list0'] + n
        src = z_['acct_i'] == j
        amt = z_['net'] if src else -z_['net']
        bal = xr(bal + amt)
        if src:
            party = tx(z_.get('cus')) or tx(z_.get('sup')) or (f'转到 {M.acc[z_["peer_i"] - 1]}' if z_['peer_i'] else tx(z_.get('memo')))
        else:
            party = f'从 {M.acc[z_["acct_i"] - 1]} 转来'
        memo = tx(z_.get('memo')) + ('' if not tx(z_.get('note')) else '；' + tx(z_.get('note')))
        want = dict(A=n + 1, B=z_['date_u'], C=party, D=amt if amt > 0 else '', E=-amt if amt < 0 else '', F=bal, G=memo,
                    H=z_.get('fdate') or '', I=tx(z_.get('hand')), J=tx(z_['cat_v']))
        money_cols(B, RJS, x, want, f'{label} 资金日记账 第{n + 1}行', ck)
        tin += max(0, amt)
        tout += max(0, -amt)
    ck.eq(f'{label} 资金日记账 列完了', B.v(RJS, 'A', R['list0'] + len(rows)), '')
    ck.eq(f'{label} 资金日记账 小结', B.v(RJS, 'A4'), f'期间：{a.year}年{a.month}月{a.day}日 至 {b.year}年{b.month}月{b.day}日；收入 {tin:,.2f}，'
                                                  f'付出 {tout:,.2f}，期末余额 {xr(opening + tin - tout):,.2f}')


def check_cd(M, V, B, ck, label):
    C = ROWS['cd']
    accs = [a for a in V['la'] if a['typ'] == 6]
    for n, a in enumerate(accs):
        x = C['acc0'] + n
        money_cols(B, CDS, x, dict(A=a['name'], B=a['co'], C=a['b'], D=a['inc'], E=a['out'], F=a['e']), f'{label} 承兑汇票① {a["name"]}', ck)
    ck.eq(f'{label} 承兑汇票① 列完了', B.v(CDS, 'A', C['acc0'] + len(accs)), '')
    stop_ = V['stop']
    bills = []
    for k in range(1, len(M.bills) + 1):
        z0 = next(z_ for z_ in M.zj if z_['bno'] == k)
        if z0['date_u'] > stop_:
            continue
        face = sum(z_['net'] for z_ in M.zj if z_['bid'] == k and z_['net'] > 0 and le(z_['date_u'], stop_))
        used = -sum(z_['net'] for z_ in M.zj if z_['bid'] == k and z_['net'] < 0 and le(z_['date_u'], stop_))
        left = xr(face - used)
        due = z0.get('bdue') if isinstance(z0.get('bdue'), D) else None
        uses = [z_['date_u'] for z_ in M.zj if z_['bid'] == k and z_['net'] < 0 and le(z_['date_u'], stop_)]
        if left <= 0.005:
            st = '已用完'
        elif not due:
            st = '没填到期日'
        elif due < stop_:
            st = '已到期没处理'
        elif (due - stop_).days <= WARN:
            st = f'快到期（{(due - stop_).days}天）'
        else:
            st = '没到期'
        bills.append(dict(A=len(bills) + 1, B=tx(z0.get('bill')), C=z0['date_u'], D=tx(z0.get('cus')) or tx(z0.get('memo')),
                          E=M.acc[z0['acct_i'] - 1], F=face, G=due or '', H=used, I=left, J=max(uses) if uses else '', K=st))
    for n, row in enumerate(bills):
        money_cols(B, CDS, C['list0'] + n, row, f'{label} 承兑汇票② 第{n + 1}张', ck)
    ck.eq(f'{label} 承兑汇票② 列完了', B.v(CDS, 'A', C['list0'] + len(bills)), '')
    nob = [z_ for z_ in M.zj if z_['atp'] == 6 and z_['bid'] == 0 and z_['ok'] and le(z_['date_u'], stop_)]
    ck.eq(f'{label} 承兑汇票③ 笔数', B.v(CDS, 'H', C['nobill']), len(nob))
    ck.eq(f'{label} 承兑汇票③ 金额', B.v(CDS, 'I', C['nobill']), sum(z_['net'] for z_ in nob))


def check_wl(M, V, B, ck, label, v):
    W1 = ROWS['wl1']
    rows = [row for row in V['lk'] if row['act']]
    for n, row in enumerate(rows):
        x = W1['list0'] + n
        where = ('短期借款' if row['ic'] == 23 else '实收资本' if row['ic'] == 24 else '其他应收款' if row['e'] > 0.005 else
                 '其他应付款' if row['e'] < -0.005 else '')
        money_cols(B, WLS, x, dict(A=n + 1, B=row['name'], C=row['item'], D=row['b'], E=row['inc'], F=row['out'], G=row['e'], H=where),
                   f'{label} 往来款① {row["name"]}', ck)
    ck.eq(f'{label} 往来款① 列完了', B.v(WLS, 'B', W1['list0'] + len(rows)), '')
    for colx, k in (('D', 'b'), ('E', 'inc'), ('F', 'out'), ('G', 'e')):
        ck.eq(f'{label} 往来款① 合计 {colx}', B.v(WLS, colx, W1['tot']), sum(row[k] for row in V['lk'] if row['ct'] == 6))
    pick = v.get('wl')
    j = first_pos([tx(c) for c in M.cat], pick) if pick else (rows[0]['j'] if rows else 0)
    row0 = V['lk'][j - 1] if j else None
    W2 = ROWS['wl2']
    ck.eq(f'{label} 往来款② 期初', B.v(WLS, 'G', W2['open']), row0['b'] if row0 else 0)
    bal = row0['b'] if row0 else 0
    sel = [z_ for z_ in M.zj if j and z_['cat_i'] == j and z_['ct'] == 6 and not z_['peer_i'] and z_['rn']
           and V['start'] <= z_['date_u'] <= V['stop']]
    for n, z_ in enumerate(sel):
        bal = xr(bal - z_['net'])
        memo = tx(z_.get('memo')) + ('' if not tx(z_.get('note')) else '；' + tx(z_.get('note')))
        want = dict(A=n + 1, B=z_['date_u'], C=M.acc[z_['acct_i'] - 1], D=memo, E=z_['net'] if z_['net'] > 0 else '',
                    F=-z_['net'] if z_['net'] < 0 else '', G=bal, H=tx(z_.get('hand')))
        money_cols(B, WLS, W2['list0'] + n, want, f'{label} 往来款② 第{n + 1}行', ck)
    ck.eq(f'{label} 往来款② 列完了', B.v(WLS, 'A', W2['list0'] + len(sel)), '')


# ============================================================================= run
def main():
    recalc, outdir = sys.argv[1], sys.argv[2]
    T.FLAGS['clean'] = '--clean' in sys.argv
    os.makedirs(outdir, exist_ok=True)
    if '--pair' in sys.argv:
        merged = None
        if '--merged' in sys.argv:
            merged = sys.argv[sys.argv.index('--merged') + 1]
        info = build100.main(outdir, recalc, fill=T.fill, merged_path=merged)
        print('pair built:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')})
        return 0
    M = Model()
    ck = Check()
    views = [int(x) for x in os.environ.get('A100_VIEWS', '1,2,3').split(',')]
    if '--reuse' not in sys.argv:
        for k in views:
            v = T.VIEWS[k - 1]
            path = os.path.join(outdir, f'test100_v{k}.xlsx')
            info = build100.recalc_merged(path, recalc, T.fill, T.fill_report_for(v))
            print(v['label'], {k_: info.get(k_) for k_ in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '')
            ck.eq(f'{v["label"]} 公式错误', info.get('total_errors'), 0)
    else:
        wb = Workbook()
        report100.build_report(wb, ext=False)              # ROWS
    sheets = ENTRY_SHEETS[:-1] + [HOME, YS, YF, HT, ZBJ, FPG, FPH, WBG, MK, ZB, PLS, BSS, XMS, XDS, DZS, WFS, TCS, RJS, CDS, WLS]
    for n, k in enumerate(views):
        v = T.VIEWS[k - 1]
        B = Book(grab(os.path.join(outdir, f'test100_v{k}.xlsx'), sheets))
        if n == 0:
            check_entry(M, B, ck)
        V = view(M, v)
        check_old(M, V, B, ck, v['label'])
        check_new(M, V, B, ck, v['label'], v)
    ck.report('A100 test')
    return 0 if not ck.bad else 1


if __name__ == '__main__':
    sys.exit(main())
