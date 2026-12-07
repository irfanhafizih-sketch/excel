"""A112 用她的真实样表验算：把 2026-12-07 传的车队工作簿（四标、道创拉运、加气、修车、费用）和煤炭记账表（宏顺、阿瓦提的煤款，煤炭进货表第一块）
一行一行填进新帐套（基础资料用 migrate112 搬的，开账 2025-12-01），LibreOffice 算一次，比她表上的数：四标运费 106,452、料款 31,600.8，道创每一车的
应收运费，加气、修车、费用每台车的合计，五团签字挂账 4,030，煤款应收、进货应付和运费。这本只用来验算，不放进最新版。
usage: python3 -I samples112.py <原版资料夹> <recalc.py> <输出资料夹> [--reuse]   （--reuse：不重算，只重看上次算好的档）"""
import collections
import datetime as dt
import os
import re
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout112 import *
import build112
import migrate112 as MG
import rbase112 as RB

D = dt.date
GAS_DATE_FIX = {}          # filled while reading: row -> (her value, date used)


def day(v, row=None, sheet=''):
    """her dates: datetime, serial, '2026.3.10', '1月20', or a 1900 date that was typed as a day number"""
    if isinstance(v, dt.datetime):
        if v.year == 1900:
            d = D(2026, 1, v.day)
            GAS_DATE_FIX[(sheet, row)] = (str(v), d)
            return d
        return v.date()
    if isinstance(v, (int, float)) and 40000 < v < 60000:
        return D(1899, 12, 30) + dt.timedelta(days=int(v))
    s = str(v or '').strip()
    m = re.match(r'(\d{4})\.(\d{1,2})\.(\d{1,2})$', s)
    if m:
        return D(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = re.match(r'(\d{1,2})月(\d{1,2})', s)
    if m:
        d = D(2026, int(m.group(1)), int(m.group(2)))
        GAS_DATE_FIX[(sheet, row)] = (s, d)
        return d
    return None


def r2(x):
    from tmodel112 import rnd
    return rnd(x)


def load_rows(src):
    fl = load_workbook(os.path.join(src, MG.FLEET), data_only=True)
    ff = load_workbook(os.path.join(src, MG.FLEET), data_only=False)
    co = load_workbook(os.path.join(src, MG.COAL), data_only=True)
    cf = load_workbook(os.path.join(src, MG.COAL), data_only=False)
    ly, fy, cg, xs, exp = [], [], [], [], collections.defaultdict(float)
    want_ly = []                                            # (row index in ly, expected fee, expected mat)
    # ------------------------------------------------------------ 四标
    w = fl['四标-']
    for r in range(3, w.max_row + 1):
        if not isinstance(w[f'A{r}'].value, (int, float)):
            continue
        goods = MG.txt(w[f'E{r}'].value)
        price = w[f'N{r}'].value
        route = '四标 千泉-碎石' if (goods == '碎石' or (goods is None and price == 105)) else '四标 黄羊滩-沙子'
        row = dict(date=day(w[f'B{r}'].value), veh=MG.plate(w[f'D{r}'].value), route=route, no=MG.txt(w[f'K{r}'].value),
                   _typed=dict(vol=w[f'J{r}'].value, net=w[f'H{r}'].value))
        if MG.txt(w[f'C{r}'].value):
            row['_typed']['drv'] = MG.txt(w[f'C{r}'].value)
        want_ly.append((len(ly), r2(w[f'O{r}'].value or 0), r2(w[f'Q{r}'].value or 0), f'四标-!{r}'))
        ly.append(row)
        exp['四标 运费'] += w[f'O{r}'].value or 0
        exp['四标 料款'] += w[f'Q{r}'].value or 0
    assert round(exp['四标 运费'], 2) == round(w['O34'].value, 2) and round(exp['四标 料款'], 2) == round(w['Q34'].value, 2)
    # ------------------------------------------------------------ 道创
    w, wf = fl['五团到阿拉尔-道创'], ff['五团到阿拉尔-道创']
    for r in range(3, w.max_row + 1):
        if not isinstance(w[f'A{r}'].value, (int, float)) or not MG.plate(w[f'D{r}'].value):
            continue
        frm, to = MG.txt(w[f'F{r}'].value), MG.txt(w[f'G{r}'].value)
        if frm == '鸿盛达':
            route = '道创 鸿盛达-K1'
        elif to and to.startswith('K7'):
            route = '道创 金坤-K7'
        else:
            route = '道创 金坤-K1'
        h, i, j, m, n = (w[f'{c}{r}'].value for c in 'HIJMN')
        typed = {}
        net = h / 1000 if isinstance(h, (int, float)) and h > 200 else h
        typed['net'] = net
        if isinstance(i, (int, float)):
            typed['coef'] = i
        jf = wf[f'J{r}'].value
        if not (isinstance(jf, str) and jf.startswith('=')):
            typed['vol'] = j                               # typed 方数 (or none)
        if to and '阿图一' in to:
            typed['vol'] = h                               # 阿图一：净重那一栏填的是方数（运费＝它×单价）
            typed['net'] = None
            typed['to'] = to
        if frm == '金坤砂石厂':
            typed['from'] = frm
        typed['price'] = m                                 # her price (None ＝ 没填单价，运费空着)
        if MG.txt(w[f'C{r}'].value):
            typed['drv'] = MG.txt(w[f'C{r}'].value).rstrip('.')
        row = dict(date=day(w[f'B{r}'].value), veh=MG.plate(w[f'D{r}'].value), route=route, no=MG.txt(w[f'K{r}'].value), _typed=typed)
        want_ly.append((len(ly), r2(n) if isinstance(n, (int, float)) else None, 0, f'道创!{r}'))
        ly.append(row)
        if isinstance(n, (int, float)):
            exp['道创 运费'] += n
    # ------------------------------------------------------------ 加气
    w, wf = fl['加气支出'], ff['加气支出']
    gas = collections.defaultdict(float)
    for r in range(3, w.max_row + 1):
        no = MG.plate(w[f'C{r}'].value)
        if not isinstance(w[f'H{r}'].value, (int, float)) or not no:       # 第 49 行是合计
            continue
        amt = w[f'J{r}'].value
        jf = wf[f'J{r}'].value
        typed = {}
        if not (isinstance(jf, str) and jf.startswith('=')):
            typed['amt'] = amt
        pay = MG.txt(w[f'K{r}'].value)
        row = dict(date=day(w[f'A{r}'].value, r, '加气支出'), veh=no, cat='加气', qty=w[f'H{r}'].value, uprice=w[f'I{r}'].value,
                   km=w[f'M{r}'].value, _typed=typed)
        if pay == '签字':
            row['unit'] = MG.txt(w[f'G{r}'].value)
        else:
            row['memo'] = MG.txt(w[f'G{r}'].value)
            typed['drv'] = MG.txt(w[f'B{r}'].value)
        fy.append(row)
        gas[no] += amt
    exp['加气'] = sum(gas.values())
    exp_gas = dict(gas)
    her_gas = {MG.plate(w[f'Q{r}'].value): w[f'R{r}'].value for r in range(3, 7)}
    # ------------------------------------------------------------ 费用
    w = fl['费用支出']
    cost = collections.defaultdict(float)
    for r in range(4, 10):
        no = MG.plate(w[f'C{r}'].value)
        name = MG.txt(w[f'D{r}'].value)
        cat = {'信息费': '信息费过磅费', '罚款': '罚款'}[name]
        fy.append(dict(date=day(w[f'A{r}'].value), veh=no, cat=cat, memo=MG.txt(w[f'E{r}'].value), _typed=dict(amt=w[f'F{r}'].value,
                                                                                                         drv=MG.txt(w[f'B{r}'].value))))
        cost[no] += w[f'F{r}'].value
    exp['费用'] = sum(cost.values())
    assert exp['费用'] == w['F10'].value
    # ------------------------------------------------------------ 修车
    w = fl['修车费']
    rep = collections.defaultdict(float)
    sign = collections.defaultdict(float)
    cmap = {'轮胎': '轮胎', '采暖': '采暖', '电焊': '电焊', '修车': '修车', '工具': '工具配件', '保养': '保养'}
    for r in range(3, w.max_row + 1):
        no = MG.plate(w[f'A{r}'].value)
        if not no or not isinstance(w[f'G{r}'].value, (int, float)):
            continue
        shop, pay = MG.txt(w[f'C{r}'].value), MG.txt(w[f'H{r}'].value)
        row = dict(date=day(w[f'B{r}'].value), veh=no, cat=cmap[MG.txt(w[f'E{r}'].value)], memo=MG.txt(w[f'F{r}'].value),
                   _typed=dict(amt=w[f'G{r}'].value))
        if pay == '签字':
            row['unit'] = shop
            sign[shop] += w[f'G{r}'].value
        else:
            row['_typed']['drv'] = MG.txt(w[f'D{r}'].value)
            if shop:
                row['memo'] = f'{shop} {row["memo"]}'
        fy.append(row)
        rep[no] += w[f'G{r}'].value
    exp['修车'] = sum(rep.values())
    her_rep = {MG.plate(w[f'A{r - 1}'].value): w[f'H{r}'].value for r in (8, 15, 23, 32)}
    her_rep_total = w['G33'].value
    # ------------------------------------------------------------ 煤款（宏顺、阿瓦提）
    sales = collections.defaultdict(float)
    for sh, cust, rows in (('辛总宏顺', '乌什县宏顺建材', list(range(4, 20)) + [21, 22]), ('阿瓦提刘总', '阿瓦提华腾水泥', range(4, 8))):
        w = co[sh]
        for r in rows:
            g = w[f'G{r}'].value
            if not isinstance(g, (int, float)):
                continue
            xs.append(dict(date=day(w[f'A{r}'].value), party=cust, goods='煤', veh=MG.plate(w[f'B{r}'].value), gross=w[f'C{r}'].value,
                           tare=w[f'D{r}'].value, price=w[f'F{r}'].value, _typed=dict(net=w[f'E{r}'].value, amt=g)))
            sales[cust] += g
    exp_sales = dict(sales)
    # ------------------------------------------------------------ 煤炭进货表第一块（第 4～13 行）
    w, wf = co['煤炭进货表'], cf['煤炭进货表']
    sup = None
    buy = collections.defaultdict(float)
    fee = 0
    bmap = {'图木舒克': '图木舒克', '别跌里': '别迭里项目部', '阿瓦提刘总': '阿瓦提华腾水泥', '辛总-宏顺': '乌什县宏顺建材'}
    buyer = None
    for r in range(4, 14):
        if w[f'A{r}'].value:
            sup = {'天池-张旭萍': '天池张旭萍', '佘总': '佘总'}[MG.txt(w[f'A{r}'].value)]
        if w[f'B{r}'].value:
            buyer = bmap[MG.txt(w[f'B{r}'].value)]
        i_ = w[f'I{r}'].value
        n_ = w[f'N{r}'].value
        row = dict(date=day(w[f'C{r}'].value) or day(w['C4'].value), party=sup, goods='煤', veh=MG.plate(w[f'D{r}'].value),
                   gross=w[f'E{r}'].value, tare=w[f'F{r}'].value, price=w[f'H{r}'].value, buyer=buyer, _typed=dict(net=w[f'G{r}'].value, amt=i_))
        if isinstance(n_, (int, float)):
            row['fee'] = n_
            row['fpay'] = '煤炭运费（外雇车）'
            fee += n_
        cg.append(row)
        buy[sup] += i_
    assert round(sum(buy.values()), 2) == round(w['I14'].value, 2) and round(fee, 2) == round(w['N14'].value, 2)
    exp_buy = dict(buy)
    return dict(ly=ly, fy=fy, cg=cg, xs=xs, want_ly=want_ly, exp=dict(exp), exp_gas=exp_gas, her_gas=her_gas, exp_rep=dict(rep), her_rep=her_rep,
                her_rep_total=her_rep_total,
                exp_cost=dict(cost), sign=dict(sign), exp_sales=exp_sales, exp_buy=exp_buy, fee=fee)


EXT_OWNER = '外部车主（验算用）'


def fill(wb, master, S):
    MG.apply(wb, master)
    jc = wb[JC]
    jc[f'B{SET["open"]}'] = D(2025, 12, 1)
    jc[f'B{SET["remind"]}'] = D(2026, 12, 7)
    dw = wb[DW]
    n = len(master['units'])
    dw[f'{DWc["name"]}{R0 + n}'] = '煤炭运费（外雇车）'
    dw[f'{DWc["type"]}{R0 + n}'] = '其他'
    dw[f'{DWc["name"]}{R0 + n + 1}'] = EXT_OWNER          # 外部车的结算单位（她的表没有车主，验算用一个）
    dw[f'{DWc["type"]}{R0 + n + 1}'] = '外部车主'
    cl = wb[CLV]
    for i, v in enumerate(master['vehicles']):
        if v['own'] == '外部':
            cl[f'{CLc["settle"]}{R0 + i}'] = EXT_OWNER
    for key, sheet, cmap in (('ly', LY, LYc), ('fy', FY, FYc), ('cg', CG, CGc), ('xs', XS, XSc)):
        ws = wb[sheet]
        for i, row in enumerate(S[key]):
            r = R0 + i
            for k, v in row.items():
                if k.startswith('_') or v is None:
                    continue
                ws[f'{cmap[k]}{r}'] = v
            for k, v in row.get('_typed', {}).items():
                ws[f'{cmap[k]}{r}'] = v


def main(src, recalc, outdir, reuse=False):
    os.makedirs(outdir, exist_ok=True)
    master = MG.load(src)
    S = load_rows(src)
    path = os.path.join(outdir, 'samples112_merged.xlsx')

    def fr(wb):
        wb[RB.HOME]['B4'], wb[RB.HOME]['D4'], wb[RB.HOME]['F4'] = 2026, 1, '开账以来'
    if not reuse:
        info = build112.recalc_merged(path, recalc, lambda wb: fill(wb, master, S), fr)
        print('recalc', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '', flush=True)
    wb = load_workbook(path, data_only=True)
    ok, bad = 0, []

    def chk(what, got, want, tol=0.005):
        nonlocal ok
        g = got if isinstance(got, (int, float)) else 0
        if abs(g - want) <= tol:
            ok += 1
        else:
            bad.append((what, got, want))
    ws = wb[LY]
    fee_sum = collections.defaultdict(float)
    for i, want_fee, want_mat, src_ in S['want_ly']:
        r = R0 + i
        fee = ws[f'{LYc["fee"]}{r}'].value
        mat = ws[f'{LYc["mat"]}{r}'].value
        if want_fee is None:                               # 她没算运费：没单价（新帐套也空着），或有单价没填系数、方数（新帐套算成 0，有橙字）
            if fee not in (None, '', 0):
                bad.append((f'{src_} fee (her: no fee)', fee, None))
            else:
                ok += 1
        else:
            chk(f'{src_} fee', fee, want_fee)
        chk(f'{src_} mat', mat or 0, want_mat)
        tip = ws[f'{LYc["tip"]}{r}'].value
        if tip and not tip.startswith('注意'):
            bad.append((f'{src_} red tip', tip, ''))
        fee_sum[src_.split('!')[0]] += fee if isinstance(fee, (int, float)) else 0
    chk('四标 运费合计（每车四舍五入到分）', fee_sum['四标-'], S['exp']['四标 运费'], tol=0.005 * 31)
    chk('道创 运费合计（每车四舍五入到分）', fee_sum['道创'], S['exp']['道创 运费'], tol=0.005 * len(S['want_ly']))
    print('四标 运费', round(fee_sum['四标-'], 2), '料款', round(sum((ws[f'{LYc["mat"]}{R0 + i}'].value or 0) for i, *_ in S['want_ly'][:31]), 2),
          '| 道创 运费', round(fee_sum['道创'], 2), '她的', round(S['exp']['道创 运费'], 2))
    # 车辆费用：每台车、每一类
    wf = wb[FY]
    per = collections.defaultdict(float)
    for i, row in enumerate(S['fy']):
        r = R0 + i
        amt = wf[f'{FYc["amt"]}{r}'].value
        tip = wf[f'{FYc["tip"]}{r}'].value
        if tip and not tip.startswith('注意') and not tip.startswith('（'):
            bad.append((f'车辆费用!{r} red tip', tip, ''))
        per[(row['cat'] == '加气', row['cat'] in ('信息费过磅费', '罚款'), row['veh'])] += amt if isinstance(amt, (int, float)) else 0
    ngas = collections.Counter(row['veh'] for row in S['fy'] if row['cat'] == '加气')
    for no, v in S['exp_gas'].items():                     # 她的金额＝气量×单价不四舍五入，新帐套每一笔四舍五入到分
        chk(f'加气 {no}', per[(True, False, no)], r2(v), tol=0.005 * ngas[no] + 0.005)
    for no, v in S['exp_cost'].items():
        chk(f'费用 {no}', per[(False, True, no)], v)
    notes = []
    for no, v in S['exp_rep'].items():
        chk(f'修车 {no}', per[(False, False, no)], v)
        if abs(S['her_rep'][no] - v) > 0.005:
            notes.append(f'修车费 {no}：她的小计 {S["her_rep"][no]:,.2f}，那几行加起来 {v:,.2f}（新帐套按每一行算，差 {v - S["her_rep"][no]:,.2f}）')
    if abs(S['her_rep_total'] - S['exp']['修车']) > 0.005:
        notes.append(f'修车费 1月份总计：她写 {S["her_rep_total"]:,.2f}，每一行加起来 {S["exp"]["修车"]:,.2f}')
    for no, v in S['exp_gas'].items():
        if abs(S['her_gas'][no] - v) > 0.5:
            notes.append(f'加气 {no}：她汇总表写 {S["her_gas"][no]:,.2f}，每一行加起来 {v:,.2f}')
    # 往来：五团签字挂账、煤款应收、进货应付（往来底稿 月末余额 he：首页选 2026年1月、开账以来）
    import ledger112b as LB
    wl = wb[RB.WLD]
    names = {wl[f'{LB.WLc["name"]}{r}'].value: r for r in range(LB.D0, LB.D0 + N_DW)}
    he = lambda n: wl[f'{LB.WLc["he"]}{names[n]}'].value
    chk('五团 应付（签字挂账 2026.1.29 对账 4030）', -he('五团'), S['sign']['五团'])
    chk('五团 4030', -he('五团'), 4030)
    for shop in ('阿克苏老杨', '阿克苏小松电器'):
        chk(f'{shop} 应付', -he(shop), S['sign'][shop])
    gas_sign = sum(r['qty'] * r['uprice'] if 'amt' not in r['_typed'] else r['_typed']['amt'] for r in S['fy'] if r.get('unit') == '阿拉尔捷威能源')
    chk('阿拉尔捷威能源 应付（加气签字）', -he('阿拉尔捷威能源'), r2(gas_sign), tol=0.02)
    # 煤款：利润表的商贸销售、往来（看开账以来、到 2026年1月不够：另外从录入本加）
    wx = wb[XS]
    rv = collections.defaultdict(float)
    for i, row in enumerate(S['xs']):
        r = R0 + i
        rv[row['party']] += wx[f'{XSc["rv"]}{r}'].value or 0
    for c, v in S['exp_sales'].items():
        chk(f'煤款 {c}', rv[c], v)
    wc = wb[CG]
    sa = collections.defaultdict(float)
    fee_tot = 0
    for i, row in enumerate(S['cg']):
        r = R0 + i
        sa[row['party']] += wc[f'{CGc["amt"]}{r}'].value or 0
        fee_tot += wc[f'{CGc["fee"]}{r}'].value or 0
        tip = wc[f'{CGc["tip"]}{r}'].value
        if tip and not tip.startswith('注意'):
            bad.append((f'商贸进货!{r} red tip', tip, ''))
    for s_, v in S['exp_buy'].items():
        chk(f'进货 {s_}', sa[s_], v)
    chk('进货运费合计', fee_tot, S['fee'])
    tot = lambda f: sum(v for k_, v in per.items() if f(k_))
    print('合计（新帐套／她的每一行加起来）：加气', round(tot(lambda k_: k_[0]), 2), '/', round(S['exp']['加气'], 2),
          '| 费用', round(tot(lambda k_: k_[1]), 2), '/', S['exp']['费用'], '| 修车', round(tot(lambda k_: not k_[0] and not k_[1]), 2), '/',
          S['exp']['修车'], '| 五团', -he('五团'), '| 煤款', {c: round(rv[c], 2) for c in rv}, '| 进货', {k_: round(v, 2) for k_, v in sa.items()},
          '| 进货运费', round(fee_tot, 2))
    print('ok', ok, 'bad', len(bad))
    for n_ in notes:
        print('  她的表：', n_)
    kinds = collections.Counter(re.sub(r'!\d+', '!*', b[0]) + (' | ' + str(b[1]) if 'tip' in b[0] else '') for b in bad)
    for k_, n_ in kinds.most_common():
        print(f'  BAD x{n_}: {k_}')
    for b in [b for b in bad if 'tip' not in b[0] and 'no price' not in b[0]][:60]:
        print('  BAD', b)
    if GAS_DATE_FIX:
        print('日期改的：', GAS_DATE_FIX)
    return bad


if __name__ == '__main__':
    bad = main(sys.argv[1], sys.argv[2], sys.argv[3], reuse='--reuse' in sys.argv)
    sys.exit(1 if bad else 0)
