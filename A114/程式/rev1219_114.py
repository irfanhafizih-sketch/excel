"""2026-12-19 那次修改（只适用那次上传：她 12-18 传来、已经在用的三本，表名、表头、行数有 assert；那三本跟 12-17 交付的一样，WPS 重存）。
照新的栏位（layout114）重新产生三本：
  录入本  她每一格自己填的（输入栏，和她盖掉的淡绿默认）照栏位 key 搬过去（layout1217_114 是她那本的栏位）；新的栏（电费账单的开票金额、开票日期、
          发票号码，资金台帐的电费账单月份）空着＝淡绿默认（没有逐笔的开票资料，不推填）。
  订单本  【平台基础资料】她填的（站点对照、平台名称）照搬；每个月的表照搬（从第 2 行起原样）。
  报表本  首页的年月、站点报表期间照她选的。
要她确认的写进录入本【填写说明】最后一段：她那本第五段原来的（12-09、12-17 写的）照抄，前面加这次的（付电费分到账单的结果）。
usage: python3 -I -B rev1219_114.py <她传的资料夹（三本）> <输出资料夹> <recalc.py> [--merged <合并验算档>] [--plan]
  --plan 只读她的档、印出要搬的、付款分到账单的结果和要确认的，不产生。"""
import datetime as dt
import os
import sys
import warnings

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
warnings.filterwarnings('ignore')
import openpyxl
from openpyxl.utils import column_index_from_string as CI
from openpyxl.utils.datetime import from_excel
from openpyxl.worksheet.formula import ArrayFormula
import layout1217_114 as O
import layout114 as N
import guide114

ENTRY_IN, ORDER_IN, REPORT_IN = 'A114-2_录入本.xlsx', 'A114-1_平台导出订单.xlsx', 'A114-3_报表本.xlsx'
SHEETS = [('ZD', O.ZD), ('DW', O.DW), ('ZJ', O.ZJ), ('GJ', O.GJ), ('SD', O.SD), ('YW', O.YW), ('ZC', O.ZC), ('QC', O.QC)]
OPEN = dt.date(2025, 6, 1)
CONFIRM_HEAD = '五、要确认的'


def is_formula(v):
    return isinstance(v, ArrayFormula) or (isinstance(v, str) and v.startswith('='))


def as_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool) and v > 20000:
        return from_excel(v).date()
    return None


def num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0


def r2(x):
    return round(x + 0.0, 2)


# ===================================================================== 读她的档
def collect(src_dir):
    out = {}
    wb = openpyxl.load_workbook(os.path.join(src_dir, ENTRY_IN))
    wv = openpyxl.load_workbook(os.path.join(src_dir, ENTRY_IN), data_only=True)
    for k, sh in SHEETS:
        ws = wb[sh]
        spec = getattr(O, f'{k}_SPEC')
        cols = O.cols_of(spec)
        allow = list(getattr(O, f'{k}_INPUT')) + list(getattr(O, f'{k}_CALC', []) or [])
        new_cols = getattr(N, f'{k}c')
        assert all(key in new_cols for key in allow), (k, [key for key in allow if key not in new_cols])
        heads = {key: ws[f'{cols[key]}3'].value for key, _ in spec}
        assert all(heads[key] == h for key, h in spec), (k, [key for key, h in spec if heads[key] != h])
        last = getattr(O, f'{k}1')
        rows = {}
        for r in range(O.R0, last + 1):
            row = {}
            for key, _ in spec:
                v = ws[f'{cols[key]}{r}'].value
                if v is None or is_formula(v) or (isinstance(v, str) and not v.strip()):
                    continue
                if key in allow:
                    row[key] = v
                elif k == 'ZD' and key == 'no':
                    assert v == r - O.R0 + 1, (r, v)
                else:
                    raise AssertionError(('她在自动栏填了数', sh, key, r, v))
            if row:
                rows[r] = row
        assert max(rows or [0]) <= getattr(N, f'{k}1'), k
        out[k] = rows
    # 她那本算好的值（类别、站点是淡绿默认的，要用算出来的）
    out['zj_val'] = {}
    ws = wv[O.ZJ]
    for r in out['ZJ']:
        out['zj_val'][r] = {key: ws[f'{O.ZJc[key]}{r}'].value for key in ('cat', 'st', 'bal')}
    out['gj_val'] = {}
    ws = wv[O.GJ]
    for r in out['GJ']:
        out['gj_val'][r] = {key: ws[f'{O.GJc[key]}{r}'].value for key in ('amt', 'mon', 'party', 'ok', 'st_i', 'gk')}
    out['zd_val'] = {}
    ws = wv[O.ZD]
    for r in range(O.R0, O.ZD1 + 1):
        out['zd_val'][r] = {key: ws[f'{O.ZDc[key]}{r}'].value for key in ('ok', 'grpf')}
    # 基础资料
    ws = wb[O.JC]
    out['SET'] = {key: ws[f'B{row}'].value for key, row in O.SET.items() if ws[f'B{row}'].value is not None
                  and not is_formula(ws[f'B{row}'].value)}
    for blk, r0, r1, C in (('ACC', O.ACC0, O.ACC1, O.ACCc), ('CAT', O.CAT0, O.CAT1, O.CATc)):
        rows = {}
        for r in range(r0, r1 + 1):
            row = {key: ws[f'{col}{r}'].value for key, col in C.items() if key not in ('bal', 'tip')
                   and ws[f'{col}{r}'].value is not None and not is_formula(ws[f'{col}{r}'].value)}
            if row:
                rows[r] = row
        out[blk] = rows
    assert out['SET'].get('name') == '江西蔚嘉数字科技有限公司'
    assert as_date(out['SET'].get('open')) == OPEN, out['SET'].get('open')
    assert [out['ACC'][r]['name'] for r in sorted(out['ACC'])] == ['工商银行', '赣州银行', '现金']
    assert len(out['ZD']) == 27 and len(out['ZJ']) == 172 and len(out['GJ']) == 35 and len(out['ZC']) == 20, \
        (len(out['ZD']), len(out['ZJ']), len(out['GJ']), len(out['ZC']))
    # 填写说明第五段（要确认的）：原来写的照抄（前三条是范本自己的，在 guide114 里）
    ws = wb[O.GD]
    lines, inside = [], False
    for r in range(1, ws.max_row + 1):
        a, b = ws.cell(r, 1).value, ws.cell(r, 2).value
        if a:
            inside = str(a).startswith(CONFIRM_HEAD)
            continue
        if inside and b:
            lines.append(str(b))
    base = guide114.ENTRY_GUIDE[-1][1]
    assert lines[:len(base)] == list(base), lines[:3]
    out['old_confirm'] = lines[len(base):]
    assert len(out['old_confirm']) == 14, len(out['old_confirm'])
    # ---------------------------------------------------------------- 订单本
    wo = openpyxl.load_workbook(os.path.join(src_dir, ORDER_IN))
    ws = wo[O.OJ]
    v = ws[f'B{O.OSET["plat"]}'].value
    out['plat'] = v if v is not None and not is_formula(v) else None
    smap = {}
    for i in range(O.N_ST):
        r = O.OB0 + i
        assert ws[f'{O.OBc["sno"]}{r}'].value in (i + 1, None), (r, ws[f'{O.OBc["sno"]}{r}'].value)
        row = {key: ws[f'{O.OBc[key]}{r}'].value for key in ('sname', 'sa1', 'sa2', 'snote')
               if ws[f'{O.OBc[key]}{r}'].value is not None and not is_formula(ws[f'{O.OBc[key]}{r}'].value)}
        if row:
            smap[i + 1] = row
    out['smap'] = smap
    for r, row in out['ZD'].items():
        assert smap.get(r - O.R0 + 1, {}).get('sname') == row.get('name'), (r, row.get('name'))
    months = {}
    for y, m in O.ob_months():
        sh = wo[O.ob_sheet(y, m)]
        rows = []
        for r in range(2, sh.max_row + 1):
            vals = [sh.cell(r, c).value for c in range(1, CI(O.OB_C1) + 1)]
            if any(x is not None for x in vals):
                assert not any(is_formula(x) for x in vals), (y, m, r)
                rows.append((r, vals))
        if rows:
            months[(y, m)] = rows
    assert sorted(months) == [(2025, 9), (2025, 10), (2025, 11), (2025, 12)] + [(2026, k) for k in range(1, 12)], sorted(months)
    n_rows = sum(len(x) - 1 for x in months.values())
    assert n_rows == 80, n_rows
    out['months'] = months
    # ---------------------------------------------------------------- 报表本：首页选的
    wr = openpyxl.load_workbook(os.path.join(src_dir, REPORT_IN))
    ws = wr['首页']
    out['home'] = (ws['B4'].value, ws['D4'].value, ws['F4'].value)
    assert out['home'][:2] == (2026, 11), out['home']
    return out


# ===================================================================== 付电费分到电费账单（照规则另外算一次：验算、写要确认的）
def allocate(her):
    """bills: [dict(r, st, mon, amt, gp, paid, unpaid, e, fifo)], payments: [dict(r, d, st, amt, eg, bm, pm)]"""
    zd = {r - O.R0 + 1: row for r, row in her['ZD'].items()}
    zd_val = {r - O.R0 + 1: v for r, v in her['zd_val'].items()}
    names = {row['name']: no for no, row in zd.items() if row.get('name')}
    groups = {}
    for no in sorted(zd):
        g = zd[no].get('group')
        if g and zd_val[no].get('ok') == 1:
            groups.setdefault(g, no)

    def grp_of(no):
        g = zd[no].get('group') if no in zd else None
        return groups.get(g, no) if g else no
    bills = []
    for r in sorted(her['GJ']):
        row, val = her['GJ'][r], her['gj_val'][r]
        st = str(row.get('st', '')).strip()
        if val.get('ok') != 1:
            continue
        mu = as_date(val['mon'])
        mu = dt.date(mu.year, mu.month, 1)
        gp = grp_of(names[st]) if st in names else groups.get(st, 0)
        assert gp, (r, st)
        bills.append(dict(r=r, st=st, mu=mu, amt=num(val['amt']), amt2=r2(num(val['amt'])), gp=gp, d1=as_date(row.get('d1'))))
    pays = []
    for r in sorted(her['ZJ']):
        row, val = her['ZJ'][r], her['zj_val'][r]
        cat = str(val.get('cat') or '')
        if '电费' not in cat:
            continue
        st = str(val.get('st') or '').strip()
        amt = r2(num(row.get('out')) - num(row.get('inc')))
        eg = grp_of(names[st]) if st in names else 0
        bm = None
        if eg:
            hit = [b for b in bills if b['gp'] == eg and b['amt2'] == r2(abs(amt))]
            if len(hit) == 1:
                bm = hit[0]['mu']
        pm = bm if (bm and any(b['gp'] == eg and b['mu'] == bm for b in bills)) else None
        pays.append(dict(r=r, d=as_date(row.get('date')), st=st, amt=amt, eg=eg, bm=bm, pm=pm, party=row.get('party'), memo=row.get('memo')))
    for b in bills:
        same = [x for x in bills if x['gp'] == b['gp'] and x['mu'] == b['mu']]
        pp = sum(p['amt'] for p in pays if p['eg'] == b['gp'] and p['pm'] == b['mu'])
        ap = sum(x['amt2'] for x in same if x['r'] < b['r'])
        last = not any(x['r'] > b['r'] for x in same)
        left = max(0, pp - ap)
        b['e'] = left if last else min(b['amt2'], left)
        b['rem'] = max(0, b['amt2'] - b['e'])
    for b in bills:
        grp = [x for x in bills if x['gp'] == b['gp']]
        ff = sum(p['amt'] for p in pays if p['eg'] == b['gp'] and p['pm'] is None)
        fp = sum(x['rem'] for x in grp if (x['mu'], x['r']) < (b['mu'], b['r']))
        last = not any((x['mu'], x['r']) > (b['mu'], b['r']) for x in grp)
        left = max(0, ff - fp)
        b['fifo'] = left if last else min(b['rem'], left)
        b['paid'] = r2(b['e'] + b['fifo'])
        b['unpaid'] = r2(b['amt2'] - b['paid'])
    return bills, pays


def confirm_lines(her):
    bills, pays = allocate(her)
    lines = []
    exact = [p for p in pays if p['pm']]
    if exact:
        txt = '、'.join(f'{p["d"]:%m-%d} {p["st"]} {p["amt"]:,.2f}（{p["pm"]:%Y-%m}）' for p in exact)
        lines.append(f'【电费账单】加了开票金额、开票日期、发票号码、未开票金额、已付款、未付款。资金台帐的付电费（要填站点）自动分到那个站点的电费账单：'
                     f'金额跟某一张账单一样的，资金台帐的「电费账单月份」（淡绿）自动带那张的月份，只付那一张：{txt}。')
    nost = [p for p in pays if not p['eg']]
    if nost:
        txt = '、'.join(f'{p["d"]:%m-%d} {"收" if p["amt"] < 0 else "付"} {abs(p["amt"]):,.2f}' for p in nost)
        lines.append(f'付电费没填站点的 {len(nost)} 行（{txt}）分不到电费账单（资金台帐有橙色提示）；一出一进是冲正的，可以不管。')
    fifo_groups = {}
    for p in pays:
        if p['eg'] and not p['pm']:
            fifo_groups.setdefault(p['eg'], []).append(p)
    zd = {r - O.R0 + 1: row for r, row in her['ZD'].items()}
    for g, ps in sorted(fifo_groups.items()):
        gb = [b for b in bills if b['gp'] == g]
        if not gb:
            continue
        name = zd[g].get('group') or zd[g]['name']
        gb = sorted(gb, key=lambda b: (b['mu'], b['r']))
        paid_all = [b for b in gb if b['unpaid'] <= 0.005 and b['fifo'] > 0]
        part = [b for b in gb if b['fifo'] > 0.005 and b['unpaid'] > 0.005]
        txt = '、'.join(f'{p["d"]:%m-%d} {p["amt"]:,.2f}' for p in ps)
        s = f'{name}的付电费（{txt}）金额对不上哪一张账单，按先欠先还分：'
        if paid_all:
            s += f'{paid_all[0]["mu"]:%Y-%m}～{paid_all[-1]["mu"]:%Y-%m} 的账单付清'
        if part:
            b = part[0]
            s += f'{"，" if paid_all else ""}{b["mu"]:%Y-%m} 那张（{b["amt2"]:,.2f}）付了 {b["paid"]:,.2f}、还欠 {b["unpaid"]:,.2f}'
        over = [b for b in gb if b['unpaid'] < -0.005]
        if over:
            b = over[0]
            s += f'，比账单多付 {-b["unpaid"]:,.2f}（算在 {b["mu"]:%Y-%m} 那张）'
        s += '。是预存或一次付几个月的就不用管；是付哪个月的，在资金台帐那一行填「电费账单月份」。'
        lines.append(s)
    unpaid = [b for b in bills if b['paid'] <= 0.005 and b['amt2'] > 0]
    if unpaid:
        tot = sum(b['amt2'] for b in unpaid)
        lines.append(f'资金台帐还没有付款的电费账单 {len(unpaid)} 张、{tot:,.2f} 元（多半是付房东、物业的，或者还没付），【电费账单】的未付款看得到；'
                     '付了的在资金台帐记付电费、填站点。')
    lines.append('电费发票：她给的资料没有逐张的开票金额，开票金额都空着（未开票＝本期电费），收到发票再填开票金额、开票日期、发票号码（分几次开的填加起来的）。')
    lines.append('【电费分析】【站点经营分析】第 3 行可以选月度、年度、累计（空着＝首页 F4 的）；电费分析的售电收入＝电费收入＋服务费收入'
                 '（照调整事项的截图：上犹阳明温泉伏垇站 11 月 2,097.70＋587.36＝2,685.06，扣电费 2,212.79 是售电利润 472.27，÷充电量 3,777.795＝每度 0.1250），'
                 '站点经营分析的售电收入、服务费收入照样分开两栏。')
    return lines + list(her['old_confirm'])


# ===================================================================== 写进新的三本
def _set(ws, r, col, v, fmt=None):
    c = ws.cell(r, CI(col))
    c.value = v
    if fmt:
        c.number_format = fmt
    return c


TEXT_KEYS = {'ZD': ('pile', 'meter'), 'DW': ('acno', 'phone'), 'ZJ': ('asset',), 'GJ': ('hh',), 'ZC': ('no',)}


def fill(wb, her):
    ws = wb[N.JC]
    for key, v in her['SET'].items():
        _set(ws, N.SET[key], 'B', v)
    for blk, C in (('ACC', N.ACCc), ('CAT', N.CATc)):
        for r, row in her[blk].items():
            for key, v in row.items():
                _set(ws, r, C[key], v)
    for k, sh in SHEETS:
        ws = wb[sh]
        C = getattr(N, f'{k}c')
        for r, row in her[k].items():
            for key, v in row.items():
                _set(ws, r, C[key], v, '@' if key in TEXT_KEYS.get(k, ()) and isinstance(v, str) else None)


def fill_order(wb, her):
    ws = wb[N.OJ]
    if her['plat']:
        _set(ws, N.OSET['plat'], 'B', her['plat'])
    for no, row in her['smap'].items():
        r = N.OB0 + no - 1
        for key, v in row.items():
            _set(ws, r, N.OBc[key], v)
    for (y, m), rows in her['months'].items():
        sh = wb[N.ob_sheet(y, m)]
        for r, vals in rows:
            for j, v in enumerate(vals):
                if v is not None:
                    sh.cell(r, 1 + j).value = v


def make_fill_report(her):
    y, m, per = her['home']

    def fill_report(wb):
        ws = wb['首页']
        ws['B4'].value = y
        ws['D4'].value = m
        if per:
            ws['F4'].value = per
    return fill_report


# ===================================================================== 验算
def verify(src, her):
    """[(what, got, want)]"""
    from rbase114 import ROWS, ZCB
    out = []
    bills, pays = allocate(her)
    gj = src[N.GJ]
    for b in bills:
        r = b['r']
        out.append((f'电费账单第 {r} 行（{b["st"]} {b["mu"]:%Y-%m}）已付款', gj[f'{N.GJc["paid"]}{r}'].value or 0, b['paid']))
        out.append((f'电费账单第 {r} 行未付款', gj[f'{N.GJc["unpaid"]}{r}'].value or 0, b['unpaid']))
        out.append((f'电费账单第 {r} 行未开票', gj[f'{N.GJc["uninv"]}{r}'].value or 0, b['amt2']))
    zj = src[N.ZJ]
    for p in pays:
        v = zj[f'{N.ZJc["bm"]}{p["r"]}'].value
        got = as_date(v) if v not in (None, '') else None
        out.append((f'资金台帐第 {p["r"]} 行电费账单月份', str(got), str(p['bm'])))
    # 调整事项的两笔：12-08 付的跟 11 月账单一样
    for st_, amt in (('上犹东高速路口站', 4850.39), ('上犹阳明温泉伏垇站', 2212.79)):
        b = [x for x in bills if x['st'] == st_ and x['mu'] == dt.date(2026, 11, 1)][0]
        out.append((f'{st_} 11 月账单已付款', gj[f'{N.GJc["paid"]}{b["r"]}'].value or 0, amt))
        b10 = [x for x in bills if x['st'] == st_ and x['mu'] == dt.date(2026, 10, 1)][0]
        out.append((f'{st_} 10 月账单未付款', gj[f'{N.GJc["unpaid"]}{b10["r"]}'].value or 0, b10['amt2']))
    # 资金台帐每一行的余额跟她存的一样（12-18 那本是 12-17 交付的，已经是对的）
    for r in sorted(her['ZJ']):
        out.append((f'资金台帐第 {r} 行余额', round(zj[f'{N.ZJc["bal"]}{r}'].value or 0, 2), round(her['zj_val'][r]['bal'] or 0, 2)))
    zb = src[ZCB]
    out.append(('资产负债表核对（期末）', zb[f'B{ROWS["zc_chk"]}'].value or 0, 0))
    out.append(('资产负债表核对（年初）', zb[f'C{ROWS["zc_chk"]}'].value or 0, 0))
    for sh, colk, r1 in ((N.ZJ, N.ZJc['tip'], N.ZJ1), (N.GJ, N.GJc['tip'], N.GJ1), (N.ZC, N.ZCc['tip'], N.ZC1), (N.ZD, N.ZDc['tip'], N.ZD1),
                         (N.DW, N.DWc['tip'], N.DW1), (N.YW, N.YWc['tip'], N.YW1)):
        ws = src[sh]
        red = [ws[f'{colk}{r}'].value for r in range(N.R0, r1 + 1)]
        red = [t for t in red if t and not str(t).startswith('注意') and not str(t).startswith('（')]
        out.append((f'{sh} 红字行数', len(red), 0))
    return out


def compare_old(src, old_dir):
    """the 12-17 deliverable's report (WPS cached values in her 12-18 book) against the new one: 利润表, 资产负债表, 站点利润表"""
    from rbase114 import LR, ZCB, ZLR
    old = openpyxl.load_workbook(os.path.join(old_dir, REPORT_IN), data_only=True)
    diffs = []
    for sh, cols, r1 in ((LR, 'BCDEFGHIJKLMNOP', 80), (ZCB, 'BC', 80), (ZLR, 'BCDEFGHIJKLMNOPQRSTUVWXYZ', 60)):
        a, b = old[sh], src[sh]
        for r in range(4, r1):
            for c in cols:
                va, vb = a[f'{c}{r}'].value, b[f'{c}{r}'].value
                if isinstance(va, (int, float)) or isinstance(vb, (int, float)):
                    if abs(num(va) - num(vb)) > 0.005:
                        diffs.append((sh, f'{c}{r}', va, vb))
    return diffs


def main(src_dir, outdir, recalc, merged_path=None, plan=False):
    her = collect(src_dir)
    lines = confirm_lines(her)
    if plan:
        for k, _ in SHEETS:
            print(k, len(her[k]), 'rows')
        print('home', her['home'], 'plat', her['plat'], 'months', len(her['months']))
        bills, pays = allocate(her)
        for b in bills:
            print(f'  账单 {b["r"]} {b["st"]} {b["mu"]:%Y-%m} {b["amt2"]:,.2f} 已付 {b["paid"]:,.2f} 未付 {b["unpaid"]:,.2f}')
        for p in pays:
            print(f'  付款 {p["r"]} {p["d"]} {p["st"] or "（没填站点）"} {p["amt"]:,.2f} 月份 {p["bm"]}')
        for line in lines:
            print('-', line)
        return None
    guide114.CONFIRM_EXTRA[:] = lines
    import build114
    info = build114.main(outdir, recalc, lambda wb: fill(wb, her), make_fill_report(her), lambda wb: fill_order(wb, her),
                         merged_path=merged_path)
    res = verify(info['src'], her)
    bad = [(a, g, w) for a, g, w in res if (g != w if isinstance(w, str) else (g is None or abs((g or 0) - (w or 0)) > 0.005))]
    print('verify', len(res) - len(bad), '/', len(res), 'ok')
    for a, g, w in bad[:60]:
        print('   ', a, 'got', g, 'want', w)
    diffs = compare_old(info['src'], src_dir)
    print('12-17 交付的报表 vs 新的（利润表、资产负债表、站点利润表）:', len(diffs), 'cells differ')
    for d in diffs[:40]:
        print('   ', d)
    return info


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
    if mp in args:
        args.remove(mp)
    if '--plan' in sys.argv:
        main(args[0], None, None, plan=True)
    else:
        main(args[0], args[1], args[2], merged_path=mp)
