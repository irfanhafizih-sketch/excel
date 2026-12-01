"""Read her 2026-11-20 upload (A089/原版/2026-11-20/) into plain Python data for migrate89.

Only for that upload: sheet names, header rows and a few totals are asserted, so a changed file stops here instead of being
read wrongly. `python3 -I extract89.py <上传资料夹>` prints what was read and the checks.

What each file gives (the checks are against her own totals):
- 11月商业销售流向: per 商业 sheet (沧县药材、承德润华、沧州冀德) the 11/1 opening quantity of every item (L 期初数量) and every
  入库／出库 row of 11/1–11/20 (日期、品名、数量、备注＝业务员 or 客户＋业务员 or 公司入库／调货／退货…).
- 采购往来明细: every supplier sheet, the 2026 rows (日期、品名、规格、件装、下游、件数、数量、金额、区域、结款方式、备注、发票).
- 现金日记账: every month, every row (日期 "m.d" text → 2026 date, 事项、收入、支出、事业部、账户＝备注 银行卡／微信).
- 未回款-发: the open items at 10/31 (公司、业务、非药 blocks; 以上暂时忽略 and 调拨未平账 kept apart).
- 上下游保证金、26年年度进度情况、直营连锁返利红包、沧县／冀德进销项发票明细表: as they are.
"""
import datetime as dt
import os
import re
import sys
from collections import defaultdict, OrderedDict

import openpyxl

Y = 2026
D = dt.datetime
OPEN_DAY = D(2026, 11, 1)

F_FLOW = '11月商业销售流向11.20.xlsx'
F_BUY = '采购往来明细11.20.xlsx'
F_CASH = '现金日记账—江明生物2026.xlsx'
F_AR = '未回款-发.xlsx'
F_DEP = '上下游保证金11.20.xlsx'
F_PROG = '26年年度进度情况11.20.xlsx'
F_HB = '直营连锁返利红包11.20.xlsx'
F_KH = '客户表格.xlsx'
F_INV_CX = '沧县进销项发票明细表9.20.xls'
F_INV_JD = '冀德进销项发票明细表9.20.xls'


def load(folder, name, formulas=False):
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter('ignore')
        return openpyxl.load_workbook(os.path.join(folder, name), data_only=not formulas)


def as_date(v, year=Y):
    """datetime, Excel serial, '2026-10-02', '2026.8.24', '2026/8/24', '10.5' (m.d of `year`) → datetime or None"""
    if isinstance(v, dt.datetime):
        return D(v.year, v.month, v.day)
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if 30000 < v < 60000:
            return D(1899, 12, 30) + dt.timedelta(days=int(v))
        return None
    if not isinstance(v, str):
        return None
    s = v.strip().replace('／', '/').replace('－', '-')
    m = re.match(r'^(\d{4})[-./年](\d{1,2})[-./月](\d{1,2})', s)
    if m:
        y_, mo, d_ = map(int, m.groups())
        if y_ == 2029:                       # 冀德 9月 "2029.9.20" is a typo of 2026
            y_ = 2026
        try:
            return D(y_, mo, d_)
        except ValueError:
            return None
    s = re.sub(r'[.。．、,，]+', '.', s).strip('.')
    m = re.match(r'^(\d{1,2})\.(\d{1,2})$', s)
    if m:
        mo, d_ = map(int, m.groups())
        try:
            return D(year, mo, d_)
        except ValueError:
            return None
    return None


def num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace(',', '')
        try:
            return float(s)
        except ValueError:
            return None
    return None


def clean(s):
    return re.sub(r'\s+', '', str(s)) if s is not None else ''


# ===================================================================================== 11月商业销售流向
FLOW_SHEETS = {'沧县药材': '沧县药材', '承德润华': '承德润华', '沧州冀德': '冀德'}


def read_flow(folder):
    wb = load(folder, F_FLOW)
    assert [ws.title for ws in wb.worksheets] == list(FLOW_SHEETS), [ws.title for ws in wb.worksheets]
    out = {}
    for title, biz in FLOW_SHEETS.items():
        ws = wb[title]
        assert ws.cell(3, 1).value == '日期' and ws.cell(3, 12).value == '期初数量', title
        codes = OrderedDict()          # code → (name, opening qty, 安全库存)
        moves = []
        for r in range(4, ws.max_row + 1):
            code = ws.cell(r, 10).value
            if isinstance(code, (int, float)) and ws.cell(r, 11).value:
                codes[int(code)] = (clean(ws.cell(r, 11).value), num(ws.cell(r, 12).value) or 0.0, num(ws.cell(r, 16).value))
            d_ = ws.cell(r, 1).value
            qty = num(ws.cell(r, 6).value)
            io = ws.cell(r, 5).value
            if d_ is None and qty is None:
                continue
            moves.append(dict(row=r, date=as_date(d_), code=int(ws.cell(r, 2).value), name=clean(ws.cell(r, 3).value),
                              io=io, qty=qty, remark=clean(ws.cell(r, 8).value)))
        for m in moves:
            assert m['date'] and D(2026, 11, 1) <= m['date'] <= D(2026, 11, 30), (title, m)
            assert m['io'] in ('入库', '出库') and m['qty'] and m['qty'] > 0, (title, m)
            assert m['code'] in codes and codes[m['code']][0] == m['name'], (title, m)
        out[biz] = dict(codes=codes, moves=moves)
    # her own totals (the product table N/M columns are SUMIFS of these rows)
    cx = out['沧县药材']['moves']
    assert len(cx) == 404 and sum(m['qty'] for m in cx if m['io'] == '入库') == 23521, len(cx)
    assert len(out['承德润华']['moves']) == 80 and len(out['冀德']['moves']) == 1
    return out


# ===================================================================================== 采购往来明细
# header names → our keys (each sheet has its own column order)
BUY_KEYS = {'日期': 'date', '药品名称': 'name', '名称': 'name', '规格': 'spec', '件装': 'pack', '件装 ': 'pack', '进货价': 'price',
            '下游名称': 'down', '客户名称': 'down', '下游客户': 'down', '件数': 'pieces', '数量': 'qty', '金额': 'amt',
            '老品金额': 'amt', '新品金额': 'amt2', '合计金额': 'amt', '进货金额': 'amt_in', '区域': 'region', '结款方式': 'terms',
            '下游结款方式': 'terms', '备注': 'note', '发票': 'inv', '上游发票': 'inv', '上游 ': 'up', '上游': 'up',
            '上游回款情况': 'paid', '连锁返点': 'rebate', '返点': 'rebate'}
BUY_SHEETS = ['张恒春', '力健能', '今增药业', '涿州康泰', '山东联合众生＋达康', '力健能 (钙)', '浙江康盛', '北京兰沙燕', '济南益生菌',
              '大海阳光(现款)', '湖南文华帐期', '青岛集盈（灵芝）', '华源帐期', '积盛和(现款)', '华润帐期', '江西隆圣医药现款',
              '和治现款', '赛灵现款 ', 'Sheet4', 'Sheet1']


def read_purchases(folder):
    wb = load(folder, F_BUY)
    assert [ws.title for ws in wb.worksheets] == BUY_SHEETS, [ws.title for ws in wb.worksheets]
    out = defaultdict(list)
    for ws in wb.worksheets:
        hdr = None
        for r in range(1, ws.max_row + 1):
            vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
            if '日期' in [v for v in vals[:2]]:
                hdr = {}
                for c, h in enumerate(vals):
                    if h is None:
                        continue
                    k = BUY_KEYS.get(str(h)) or BUY_KEYS.get(str(h).strip())
                    if k and k not in hdr:
                        hdr[k] = c
                continue
            if hdr is None or 'date' not in hdr:
                continue
            d_ = as_date(vals[hdr['date']])
            if not d_ or d_.year != Y:
                continue
            row = {k: vals[c] for k, c in hdr.items() if c < len(vals)}
            row['date'] = d_
            row['row'] = r
            row['sheet'] = ws.title
            out[ws.title].append(row)
    return dict(out)


# ===================================================================================== 现金日记账
BAD_DATES = []


def read_cash(folder):
    wb = load(folder, F_CASH)
    months = [f'{m}月' for m in range(1, 12)]
    assert [ws.title for ws in wb.worksheets] == months, [ws.title for ws in wb.worksheets]
    rows, opening = [], None
    ends = {}
    for mi, ws in enumerate(wb.worksheets, 1):
        assert [ws.cell(2, c).value for c in range(1, 8)] == ['日期', '事项', '收入金额', '支出金额', '余额', '事业部', '备注'], ws.title
        for r in range(3, ws.max_row + 1):
            a, b, c, d_, e, f, g = [ws.cell(r, k).value for k in range(1, 8)]
            if b == '期初余额':
                if mi == 1:
                    opening = e
                continue
            if all(v is None for v in (a, b, c, d_)):
                continue
            day = as_date(a)
            if not day or day.month != mi:
                BAD_DATES.append((ws.title, r, a))
                day = day if day and day.month == mi else None
            if day is None:
                # the day is unreadable: take the previous row's (the rows are in date order)
                day = rows[-1]['date'] if rows and rows[-1]['month'] == mi else D(Y, mi, 1)
            rows.append(dict(month=mi, row=r, date=day, memo=clean(b), inc=num(c), out=num(d_), bal=num(e),
                             dept=clean(f), acct=clean(g)))
        # month-end split by account (H/I) and her 未登记零钱通收益
        hv = {}
        for r in range(1, ws.max_row + 1):
            lab = ws.cell(r, 9).value
            if lab in ('银行卡', '微信', '未登记零钱通收益'):
                hv[lab] = num(ws.cell(r, 8).value) or 0.0
        ends[mi] = hv
    assert abs(opening - 27135.17) < 0.005 and len(rows) == 1694, (opening, len(rows))
    return dict(opening=opening, rows=rows, ends=ends)


# ===================================================================================== 未回款-发 (open items at 10/31)
def read_unpaid(folder):
    wb = load(folder, F_AR)
    assert [ws.title for ws in wb.worksheets] == ['公司', '业务', '非药', '盛航未开发票']
    items = []
    for ws in wb.worksheets[:3]:
        hdr = None
        block = 0
        ignored = True if ws.title == '公司' else False
        for r in range(1, ws.max_row + 1):
            v = [ws.cell(r, c).value for c in range(1, 11)]
            if v[0] in ('日期', '单据日期'):
                hdr = {str(h).replace('|', '').strip(): i for i, h in enumerate(v) if h}
                block += 1
                continue
            if v[0] == '以上暂时忽略':
                ignored = False
                continue
            d_ = as_date(v[0])
            if not d_ or hdr is None:
                continue
            g = lambda *names: next((v[hdr[n]] for n in names if n in hdr), None)
            it = dict(sheet=ws.title, row=r, block=block, date=d_,
                      cus=clean(g('单位名称', '客户名称', '客户')),
                      prod=clean(g('商品名', '商品名称', '通用名称', '存货')),
                      spec=clean(g('规格', '商品规格')),
                      qty=num(g('数量', '销售数量')), price=num(g('含税价', '开票单价', '销售单价', '单价')),
                      amt=num(g('含税金额', '开票金额', '销售金额', '金额')),
                      biz=clean(g('商业')), sp=clean(g('业务员')), note=clean(v[9] if ws.title == '业务' else v[8]))
            if ws.title == '公司' and it['cus'] and it['prod'] and '公司' in str(ws.cell(1, 4).value):
                pass
            # 公司 sheet: B=商品, D=单位名称 in the first blocks and B=商品名称/D=单位名称 later — the header names cover both
            it['ignored'] = ignored
            it['transfer'] = it['note'] == '调拨未平账'
            items.append(it)
    # her 10/31 资金状况 by 商业 = these open items (调拨未平账 and the two ignored rows are not in it)
    s = defaultdict(float)
    for it in items:
        if it['ignored'] or it['transfer']:
            continue
        s[it['biz'] or '江明生物'] += it['amt'] or 0.0
    return items, dict(s)


# ===================================================================================== 上下游保证金
def read_deposits(folder):
    wb = load(folder, F_DEP)
    up, down = [], []
    ws = wb['厂家保证金']
    assert ws.cell(2, 2).value == '厂家' and ws.cell(2, 3).value == '保证金'
    for r in range(3, ws.max_row + 1):
        if ws.cell(r, 2).value:
            up.append(dict(name=clean(ws.cell(r, 2).value), amt=num(ws.cell(r, 3).value), receipt=clean(ws.cell(r, 4).value),
                           note=clean(ws.cell(r, 5).value)))
    ws = wb['代理保证金']
    assert ws.cell(2, 2).value == '代理' and ws.cell(2, 3).value == '保证金'
    for r in range(3, ws.max_row + 1):
        if ws.cell(r, 2).value:
            down.append(dict(name=clean(ws.cell(r, 2).value), amt=num(ws.cell(r, 3).value), prod=clean(ws.cell(r, 4).value),
                             person=clean(ws.cell(r, 5).value), receipt=clean(ws.cell(r, 6).value), note=clean(ws.cell(r, 9).value)))
    # still held at 10/31 (her 资金状况: 应收保证金 140,000、应付保证金 15,000)
    held_up = sum(x['amt'] for x in up if '已退' not in x['note'])
    held_down = sum(x['amt'] for x in down if '已退' not in x['note'] and '已退' not in x['receipt'])
    assert held_up == 140000 and held_down == 15000, (held_up, held_down)
    return up, down


# ===================================================================================== 26年年度进度情况
def read_progress(folder):
    wb = load(folder, F_PROG)
    assert [ws.title for ws in wb.worksheets] == ['厂家完成率', '唐山完成率', '祝君康完成率', 'KA代理销售情况', '非药销售情况']
    ws = wb['厂家完成率']
    zhc = [(clean(ws.cell(r, 1).value), num(ws.cell(r, 2).value), num(ws.cell(r, 3).value)) for r in range(3, 7)]
    assert [z[0] for z in zhc] == ['承德', '天津沧州', '石家庄', '秦皇岛'] and sum(z[2] for z in zhc) == 1490194.5
    ljn = (num(ws.cell(10, 2).value), num(ws.cell(10, 3).value))
    jz = (num(ws.cell(14, 2).value), num(ws.cell(14, 3).value))
    assert ljn == (30000, 12576) and jz == (1180000, 354642), (ljn, jz)
    ws = wb['唐山完成率']
    ts = []
    for r0, who in ((3, '王爱华'), (5, '马骏')):
        ts.append(dict(who=who, target=num(ws.cell(r0, 18).value), done=num(ws.cell(r0, 17).value), policy=clean(ws.cell(r0, 20).value)))
    assert [t['target'] for t in ts] == [6000, 6000] and [t['done'] for t in ts] == [3200, 2688], ts
    ws = wb['祝君康完成率']
    zjk = [dict(prod=clean(ws.cell(r, 2).value), done=num(ws.cell(r, 15).value), base=num(ws.cell(r, 16).value),
                policy=clean(ws.cell(r, 18).value)) for r in (3, 4)]
    assert [z['done'] for z in zjk] == [672, 7020] and [z['base'] for z in zjk] == [2173, 13599], zjk
    # KA、代理: every customer row × month (1月..12月 in F..Q)
    ka = []
    ws = wb['KA代理销售情况']
    group = region = None
    for r in range(2, ws.max_row + 1):
        a, b, c, d_, e = [ws.cell(r, k).value for k in range(1, 6)]
        if a == '序号':
            group = clean(b)               # 地区直营 / 地区姓名 / 地区姓名 (代理)
            region = None
            continue
        if not c or a == '合计：':
            continue
        if b:
            region = clean(b)
        months = {m: num(ws.cell(r, 5 + m).value) for m in range(1, 13) if num(ws.cell(r, 5 + m).value)}
        ka.append(dict(row=r, group=group, region=region, cus=clean(c), terms=clean(d_), prices=clean(e), months=months))
    return dict(zhc=zhc, ljn=ljn, jz=jz, ts=ts, zjk=zjk, ka=ka)


# ===================================================================================== 客户表格
def read_customers(folder):
    wb = load(folder, F_KH)
    ws = wb['1052']
    assert ws.cell(1, 1).value == '单位名称' and ws.cell(1, 2).value == '业务员'
    out = []
    for r in range(2, ws.max_row + 1):
        n = clean(ws.cell(r, 1).value)
        if n:
            out.append((n, clean(ws.cell(r, 2).value)))
    assert len(out) == 453, len(out)
    return out


# ===================================================================================== 进销项发票明细表 (xls)
INV_DIFF = []          # (商业, 月, 进/销, her 合计, sum of the rows): 沧县 7月 销项 合计 leaves out her first 12 rows (6月的)


def read_invoices(folder):
    import xlrd
    out = []
    for fname, biz in ((F_INV_CX, '沧县药材'), (F_INV_JD, '冀德')):
        wb = xlrd.open_workbook(os.path.join(folder, fname))
        for sh in wb.sheets():
            assert sh.cell_value(4, 0) == '日期' and sh.cell_value(4, 3) == '金额' and sh.cell_value(4, 7) == '金额', (fname, sh.name)
            last = {'in': None, 'out': None}
            tot = {'in': 0.0, 'out': 0.0}
            for r in range(5, sh.nrows):
                for side, c0 in (('in', 0), ('out', 4)):
                    d_, party, no, amt = [sh.cell_value(r, c0 + k) for k in range(4)]
                    if str(d_).strip() == '合计':
                        if abs(num(amt) - tot[side]) >= 0.01:
                            INV_DIFF.append((biz, sh.name, '进项' if side == 'in' else '销项', num(amt), round(tot[side], 2)))
                        continue
                    if not isinstance(amt, float) or (not party and not no):
                        continue
                    day = as_date(d_) if not isinstance(d_, float) else (D(1899, 12, 30) + dt.timedelta(days=int(d_)) if d_ else None)
                    if day:
                        last[side] = day
                    tot[side] += amt
                    no_s = str(int(no)) if isinstance(no, float) else str(no).strip()
                    out.append(dict(biz=biz, side=side, month=sh.name, date=day or last[side], party=clean(party), no=no_s, amt=amt,
                                    sheet=sh.name, row=r + 1, dated=bool(day)))
    return out


def main(folder):
    flow = read_flow(folder)
    for b, f in flow.items():
        print(b, 'items', len(f['codes']), 'moves', len(f['moves']))
    buys = read_purchases(folder)
    for k, v in buys.items():
        print('购进', k, len(v), round(sum(num(x.get('amt')) or 0 for x in v), 2))
    cash = read_cash(folder)
    print('cash rows', len(cash['rows']), cash['ends'][10], cash['ends'][11], 'bad dates', BAD_DATES)
    items, s = read_unpaid(folder)
    print('未回款 items', len(items), {k: round(v, 2) for k, v in s.items()})
    up, down = read_deposits(folder)
    print('保证金', up, down)
    pg = read_progress(folder)
    print('KA rows', len(pg['ka']), sum(sum(x['months'].values()) for x in pg['ka']))
    print('客户', len(read_customers(folder)))
    inv = read_invoices(folder)
    print('发票差', INV_DIFF)
    print('发票', len(inv), {(b, s_): round(sum(x['amt'] for x in inv if x['biz'] == b and x['side'] == s_), 2)
                             for b in ('沧县药材', '冀德') for s_ in ('in', 'out')})


if __name__ == '__main__':
    main(sys.argv[1])
