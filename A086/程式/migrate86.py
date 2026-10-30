"""Move her data (2026-10-30 upload) into the A086 entry book:
  车辆运输统计表（截止10.27 911车）→ 车辆运输统计表 (same rows, same order; P～Z become formulas; her 15 settled batches
      (merged cells P～Z) → 结算批次 on the trips + one 实收登记 row each);
  每日流水明细 (2026-10) → 司机工资、装车费、卸车费 on the matching trips (route defaults in 月度单价, the rest typed on the trip)
      and 每日费用登记 (one row per daily row with 能源、过路、停车、维修、罚款、杂费 or a note);
  the 发货地＋收货地 combinations → 线路 (names from her 每日流水 where she named them), 运价 → 月度单价 (one row per route
      per month, a second row when the price changes in the month).
Only for that upload (sheet names, rows and texts are checked with assert).
usage: python3 -I migrate86.py <车辆运输统计表.xlsx> <每日流水明细.xlsx>   (prints what it would do)"""
import datetime as dt
import os
import re
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from collections import Counter, defaultdict
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as CI
from layout86 import *
from presets86 import VEHICLES, PAYS, SETTINGS

DEFAULT_PAY = SETTINGS['pay']
OWN = {v[0] for v in VEHICLES if v[2] == '自有'}
MAIN_DRIVER = {v[0]: v[3] for v in VEHICLES}

# 商户 (who pays the freight offline) — from the names of her route sub-tables (燕家河-西平物流、胡家河-西平物流、
# 碾子沟（国电）-西安泽成（西平物流）、火石咀-安华秦陇煤场)
MERCHANT = {('燕家河煤矿', '新乡百和能源贸易有限公司'): '西平物流',
            ('胡家河洗煤厂', '西安泽成科工贸易有限公司'): '西平物流',
            ('碾子沟煤矿（国电永寿）', '西安泽成科工贸易有限公司（西平物流）'): '西平物流',
            ('火石咀煤矿', '陕西长武新源洗煤'): '安华秦陇煤场'}
# 计费吨位: her settled batches on these routes were paid on 净重 (卸货净重), not the smaller of the two
RULE = {('胡家河', '佰子沟'): '卸货净重', ('水帘煤场', '乾通源煤场'): '卸货净重', ('香花矸石场', '乾通源5号鹏'): '卸货净重'}
# route names: her 每日流水 names; this one she wrote 崔木煤矿-陕西鸿海物流 (another route), so it gets its own name
NAME_FIX = {('碾子沟煤矿（国电永寿）', '陕西鸿海物流有限公司'): '碾子沟煤矿（国电永寿）-陕西鸿海物流'}
# her 15 settled batches (first row of the merged P～Z cells) -> 结算批次 code
BATCH = {313: '9.25富华', 329: '9.26富华', 345: '10.11佰子沟', 368: '9.28富华', 392: '10.3正宁', 406: '10.16乾通源',
         470: '10.8永寿-1', 476: '10.5正宁', 488: '10.8永寿-2', 529: '10.8永寿-3', 544: '10.6誉峰', 555: '10.8永寿-4',
         566: '10.8永寿-5', 573: '10.16乾通源5号鹏', 635: '10.13泽成'}
# her 差额 (W−X) split into the 实收登记 columns: (损耗, 抹零, 其他扣款, 加价) — from 差额说明 (Z) and the numbers
SPLIT = {313: (0, 0, 1200, 0), 329: (0, 0, 1600.2, 0), 345: (0, 0.28, 0, 0), 368: (0, 0, 1200.8, 0), 392: (0, 0.8, 0, 0),
         406: (0, 0, 0, 49.4), 470: (0, 0.2, 900, 0), 476: (0, 0.52, 0, 0), 488: (0, 0.37, 1200, 0), 529: (0, 0.56, 1200, 0),
         544: (0, 0, 0, 0), 555: (0, 0.29, 1200, 0), 566: (0, 0.9, 1050, 0), 573: (23.86, 0, 0, 0), 635: (0, 0, 50.3, 0)}
YUAN = '袁军辉5车工资已结清，自行从运费中扣除'


def _num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def ymd(text):
    """26.10.3 -> date"""
    y, m, d = (int(x) for x in str(text).split('.'))
    return dt.date(2000 + y, m, d)


def short_name(src, dst):
    cut = lambda x: x.replace('运销有限公司', '').replace('有限责任公司', '').replace('有限公司', '')
    return f'{cut(src)}-{cut(dst)}'


def read(yunshu, liushui):
    wf = load_workbook(yunshu)
    names = [n for n in wf.sheetnames if n.startswith('车辆运输统计表')]
    assert len(names) == 1, wf.sheetnames
    ws = wf[names[0]]
    wv = load_workbook(yunshu, data_only=True)[names[0]]
    assert ws.max_row == 912 and [ws.cell(1, c).value for c in range(1, 27)][:16] == [
        '序号', '日期', '车牌号', '毛重', '皮重', '净重（吨）', '装货净重', '磅差', '运价（元/吨）', '金额', '司机', '发货地', '收货地', '物料',
        '备注', '结算方式'], [ws.cell(1, c).value for c in range(1, 27)]
    batches = {}
    for m in ws.merged_cells.ranges:
        if m.min_col == CI('T'):
            g = lambda c: wv[f'{c}{m.min_row}'].value
            img = lambda c: 'DISPIMG' in str(ws[f'{c}{m.min_row}'].value or '')
            batches[m.min_row] = dict(r0=m.min_row, r1=m.max_row, pay=g('P'), sdate=g('R'), img=img('S'),
                                      trips=g('T'), tons=g('U'), srate=g('V'), due=g('W'), got=g('X'), gap=g('Y'),
                                      note=None if img('Z') else g('Z'), note_img=img('Z'))
    assert sorted(batches) == sorted(BATCH), sorted(batches)
    in_batch = {r: b0 for b0, b in batches.items() for r in range(b['r0'], b['r1'] + 1)}
    trips = []
    for r in range(2, 913):
        g = lambda c: wv[f'{c}{r}'].value
        f_raw, g_raw = ws[f'F{r}'].value, ws[f'G{r}'].value
        t = dict(row=r, date=g('B'), plate=str(g('C')), gross=_num(g('D')), tare=_num(g('E')), net=_num(g('F')),
                 net_typed=not (isinstance(f_raw, str) and f_raw.startswith('=')), load=g_raw, load_v=_num(g('G')), rate=_num(g('I')),
                 amt=_num(g('J')), amt_typed=not isinstance(ws[f'J{r}'].value, str), driver=str(g('K')).strip(), src=str(g('L')).strip(),
                 dst=str(g('M')).strip(), mat=g('N'), note=g('O'), q=g('Q'), pay=g('P'), batch=in_batch.get(r))
        assert isinstance(t['date'], str) and re.fullmatch(r'26\.\d{1,2}\.\d{1,2}', t['date']), (r, t['date'])
        t['d'] = ymd(t['date'])
        if t['batch'] and not t['pay']:
            t['pay'] = batches[t['batch']]['pay']                # 合并单元格／一批只写在第一行
        trips.append(t)
    assert len(trips) == 911 and sum(1 for t in trips if t['q'] == YUAN) == 5
    wl = load_workbook(liushui, data_only=True)
    wd = wl['每日流水明细']
    assert [wd.cell(2, c).value for c in range(1, 25)][:9] == ['日期', '车辆号牌', '司机姓名', '运输线路', '运货品类', '趟次',
                                                               '载重吨数（净重）', '运输单价', '营业收入（元）']
    daily = []
    for r in range(3, 488):
        g = lambda c: wd[f'{c}{r}'].value
        daily.append(dict(row=r, date=g('A'), plate=str(g('B')), driver=g('C'), route=g('D'), mat=g('E'), net=_num(g('G')),
                          rate=_num(g('H')), inc=_num(g('I')), wage=_num(g('K')) or 0, loadfee=_num(g('L')) or 0,
                          unload=_num(g('M')) or 0, fuel=_num(g('N')), toll=_num(g('O')), park=_num(g('P')), repair=_num(g('Q')),
                          fine=_num(g('R')), misc=_num(g('S')), km=_num(g('V')), state=g('W'), note=g('X')))
    assert wd['A488'].value is None and len(daily) == 485
    di = wl['司机信息']
    drivers = {str(r[1]): r[2] for r in di.iter_rows(min_row=2, values_only=True) if r[1]}
    assert all(MAIN_DRIVER.get(k) == v for k, v in drivers.items()), drivers
    data = dict(trips=trips, batches=batches, daily=daily)
    _match(data)
    _routes(data)
    _rates(data)
    _overrides(data)
    _costs(data)
    _receipts(data)
    return data


def _match(data):
    """每日流水 rows -> 统计表 trips: same date and plate, closest 净重 (her 每日流水 is in the same order)"""
    by_vd = defaultdict(list)
    for t in data['trips']:
        by_vd[(t['date'], t['plate'])].append(t)
    unmatched = []
    for d in data['daily']:
        cands = [t for t in by_vd.get((d['date'], d['plate']), []) if 'daily' not in t]
        if not cands:
            unmatched.append(d)
            continue
        best = min(cands, key=lambda t: (abs((t['net'] or 0) - (d['net'] or 0)), t['row']))
        best['daily'] = d
        d['trip'] = best
    assert not unmatched, [(d['row'], d['date'], d['plate']) for d in unmatched]
    data['net_diff'] = [(d['row'], d['trip']['row'], d['date'], d['plate'], d['net'], d['trip']['net']) for d in data['daily']
                        if abs((d['net'] or 0) - (d['trip']['net'] or 0)) > 0.0001]
    oct_own = [t for t in data['trips'] if t['d'].month == 10 and t['plate'] in OWN]
    assert all('daily' in t for t in oct_own) and len(oct_own) == len(data['daily'])


def _routes(data):
    combos = []
    for t in data['trips']:
        k = (t['src'], t['dst'])
        if k not in combos:
            combos.append(k)
    dn = defaultdict(Counter)
    for d in data['daily']:
        t = d['trip']
        dn[(t['src'], t['dst'])][d['route']] += 1
    name = {}
    for k in combos:
        name[k] = NAME_FIX.get(k) or (dn[k].most_common(1)[0][0] if dn[k] else short_name(*k))
    by_name = defaultdict(list)
    for k in combos:
        by_name[name[k]].append(k)
    aliases = {n: ks for n, ks in by_name.items() if len(ks) > 1}
    assert list(aliases) == ['碾子沟煤矿-陕西宸丰铁路（彬州西站）'], aliases      # 碾子沟煤矿国电永寿）少了括号，是同一条
    routes, seen = [], set()
    for k in combos:
        n = name[k]
        ts = [t for t in data['trips'] if name[(t['src'], t['dst'])] == n]
        if n not in seen:
            pays = Counter(t['pay'] for t in ts if t['pay'])
            mats = Counter(t['mat'] for t in ts if t['mat'])
            routes.append(dict(name=n, src=k[0], dst=k[1], obj=MERCHANT.get(k, ''), pay=pays.most_common(1)[0][0] if pays else '',
                               mat=mats.most_common(1)[0][0] if mats else '', rule=RULE.get(k, ''), first=True,
                               note='' if pays else '原表没写结算方式（按默认的线下结算）'))
            seen.add(n)
        else:
            routes.append(dict(name=n, src=k[0], dst=k[1], obj='', pay='', mat='', rule='', first=False,
                               note='同一条线路的另一种写法（原表少了括号）'))
    for t in data['trips']:
        t['route'] = name[(t['src'], t['dst'])]
    data['routes'] = routes
    data['route_of'] = {r['name']: r for r in routes if r['first']}


def _segments(ts):
    """rates of one route in one month: [(start date, rate)] when each price covers whole days in a row, else None"""
    ts = sorted(ts, key=lambda t: (t['d'], t['row']))
    by_day = defaultdict(set)
    for t in ts:
        by_day[t['d']].add(t['rate'])
    if any(len(v) > 1 for v in by_day.values()):
        return None
    segs = []
    for t in ts:
        if not segs or segs[-1][1] != t['rate']:
            segs.append((t['d'], t['rate']))
    return segs if len({s[1] for s in segs}) == len(segs) else None


def _mode(values):
    c = Counter(values)
    best = max(c.values())
    return [v for v in values if c[v] == best][0]          # the first of the most common


def _rates(data):
    """月度单价: one row per route per month (起用日期 = the 1st), plus a row on the day the price changes"""
    rows = []
    for rt in data['routes']:
        if not rt['first']:
            continue
        ts = [t for t in data['trips'] if t['route'] == rt['name']]
        months = sorted({(t['d'].year, t['d'].month) for t in ts})
        for y, m in months:
            mt = [t for t in ts if (t['d'].year, t['d'].month) == (y, m)]
            segs = _segments(mt)
            if segs is None:
                segs = [(None, _mode([t['rate'] for t in sorted(mt, key=lambda t: (t['d'], t['row']))]))]
            dl = [t['daily'] for t in mt if 'daily' in t]
            items = {k: (_mode([d[k] for d in dl]) if dl else None) for k in ('wage', 'loadfee', 'unload')}
            for n_, (d0, rate) in enumerate(segs):
                start = dt.date(y, m, 1) if n_ == 0 else d0
                row = dict(date=start, route=rt['name'], rate=rate, wage=None, load=None, unload=None, note='')
                if n_ == 0:
                    row.update(wage=items['wage'] or None, load=items['loadfee'] or None, unload=items['unload'] or None)
                else:
                    row['note'] = '月中改价'
                rows.append(row)
    data['rates'] = rows


def _price(data, route, d, item):
    """what the 月度单价 table gives for this trip (latest 起用日期 ≤ the date with this item filled)"""
    best = None
    for r in data['rates']:
        if r['route'] == route and r['date'] <= d and r[item] is not None:
            if best is None or r['date'] >= best['date']:
                best = r
    return best[item] if best else None


def _overrides(data):
    """per trip: what has to be typed because it is not what the defaults give"""
    for t in data['trips']:
        rt = data['route_of'][t['route']]
        t['x_rate'] = t['rate'] if _price(data, t['route'], t['d'], 'rate') != t['rate'] else None
        t['x_mat'] = t['mat'] if (t['mat'] or '') != (rt['mat'] or '') else None
        default_pay = rt['pay'] or DEFAULT_PAY
        t['x_pay'] = t['pay'] if t['pay'] and t['pay'] != default_pay else None
        own = t['plate'] in OWN
        for item, key in (('wage', 'wage'), ('load', 'loadfee'), ('unload', 'unload')):
            t['x_' + key] = None
            if own and 'daily' in t:
                want = t['daily'][key] or 0
                got = _price(data, t['route'], t['d'], item) or 0
                if abs(want - got) > 0.0001:
                    t['x_' + key] = want
        t['x_note'] = '；'.join(x for x in [t['note'], t['q'] if t['q'] == YUAN else None] if x) or None


def _costs(data):
    """每日费用登记: one row per 每日流水 row with a cost, a note or a 里程／车辆状态 other than 正常"""
    first_driver = {}
    for t in data['trips']:
        first_driver.setdefault((t['date'], t['plate']), t['driver'])
    rows = []
    for d in data['daily']:
        costs = {k: d[k] for k in ('fuel', 'toll', 'park', 'repair', 'fine', 'misc') if d[k]}
        if not costs and not d['note'] and d['km'] is None and (d['state'] or '正常') == '正常':
            continue
        drv = (d['driver'] or '').strip()
        rows.append(dict(date=d['date'], plate=d['plate'], driver=drv if drv != first_driver.get((d['date'], d['plate'])) else None,
                         km=d['km'], state=d['state'] if (d['state'] or '正常') != '正常' else None, note=d['note'], src=d['row'], **costs))
    data['costs'] = rows


def _receipts(data):
    rows = []
    for b0 in sorted(data['batches'], key=lambda b: (ymd('26.' + str(data['batches'][b]['sdate'])), b)):
        b = data['batches'][b0]
        loss, rnd, other, plus = SPLIT[b0]
        gross, cash = round(b['due'], 2), round(b['got'], 2)
        assert abs(gross - loss - rnd - other + plus - cash) < 0.006, (b0, gross, cash, SPLIT[b0])
        md = str(b['sdate'])
        m_, d_ = md.split('.')
        d_ = d_.ljust(1, '0')
        note = b['note'] or ''
        if b['note_img']:
            note = '差额说明原表是截图'
        if b0 == 566:
            note += '（原表车次写 8，这一批 7 车）'
        rows.append(dict(date=dt.date(2026, int(m_), int(d_)), b0=b0, code=BATCH[b0], trips=b['trips'], tons=b['tons'],
                         gross=gross, loss=loss or None, round=rnd or None, other=other or None, plus=plus or None, cash=cash,
                         voucher='原表是截图' if b['img'] else None, note=note or None,
                         obj=_obj(data, data['trips'][b0 - 2])))
    data['receipts'] = rows


def _obj(data, t):
    rt = data['route_of'][t['route']]
    online = dict((p[0], p[1]) for p in PAYS).get(t['pay'] or rt['pay'] or DEFAULT_PAY) == '线上'
    return (t['pay'] or rt['pay']) if online else (rt['obj'] or rt['name'])


def apply(wb, data):
    """write her data into a freshly built entry book"""
    note_sheet(wb, data)
    J = wb[JC]
    for i, rt in enumerate(data['routes']):
        x = XL0 + i
        for k in ('name', 'src', 'dst', 'obj', 'pay', 'mat', 'rule', 'note'):
            if rt[k]:
                J[f'{XLc[k]}{x}'] = rt[k]
    assert len(data['routes']) <= XL1 - XL0 + 1
    for i, rr in enumerate(data['rates']):
        x = DJ0 + i
        J[f'{DJc["date"]}{x}'] = dt.datetime.combine(rr['date'], dt.time())
        J[f'{DJc["route"]}{x}'] = rr['route']
        for k in ('rate', 'wage', 'load', 'unload', 'note'):
            if rr[k] not in (None, ''):
                J[f'{DJc[k]}{x}'] = rr[k]
    Y = wb[YS]
    for i, t in enumerate(data['trips']):
        r = YS0 + i
        assert r == t['row']
        c = lambda k: f'{YSc[k]}{r}'
        Y[c('date')] = t['date']
        Y[c('plate')] = t['plate']
        for k in ('gross', 'tare'):
            if t[k] is not None:
                Y[c(k)] = t[k]
        if t['net_typed']:
            Y[c('net')] = t['net']
        if t['load'] not in (None, ''):
            Y[c('load')] = t['load']
        Y[c('driver')] = t['driver']
        Y[c('src')] = t['src']
        Y[c('dst')] = t['dst']
        if t['x_note']:
            Y[c('note')] = t['x_note']
        for k, col_ in (('x_rate', 'rate'), ('x_mat', 'mat'), ('x_pay', 'pay'), ('x_wage', 'wage'), ('x_loadfee', 'loadfee'),
                        ('x_unload', 'unload')):
            if t[k] is not None:
                Y[c(col_)] = t[k]
        if t['batch']:
            Y[c('batch')] = BATCH[t['batch']]
    F = wb[FY]
    for i, row in enumerate(data['costs']):
        x = R0 + i
        c = lambda k: f'{FYc[k]}{x}'
        F[c('date')] = row['date']
        F[c('plate')] = row['plate']
        for k in ('driver', 'fuel', 'toll', 'park', 'repair', 'fine', 'misc', 'km', 'state', 'note'):
            if row.get(k) not in (None, ''):
                F[c(k)] = row[k]
    S = wb[SS]
    for i, rc in enumerate(data['receipts']):
        x = R0 + i
        c = lambda k: f'{SSc[k]}{x}'
        S[c('date')] = dt.datetime.combine(rc['date'], dt.time())
        S[c('obj')] = rc['obj']
        S[c('waybill')] = rc['code']
        for k in ('trips', 'tons', 'gross', 'loss', 'round', 'other', 'plus', 'cash', 'voucher', 'note'):
            if rc[k] not in (None, ''):
                S[c(k)] = rc[k]


NOTE = '搬资料说明'


def note_sheet(wb, data):
    """first sheet after 使用说明: what was moved from her two files, and what she should look at"""
    from common import title, section, F_PLAIN, A_WRAP, TAB_GREEN
    ws = wb.create_sheet(NOTE, 1)
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, f'{CO} · 搬资料说明（2026-10-30 上传的车辆运输统计表、每日流水明细）', 'B')
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 120
    t = data['trips']
    n_sep, n_oct = sum(1 for x in t if x['d'].month == 9), sum(1 for x in t if x['d'].month == 10)
    nroute = sum(1 for r in data['routes'] if r['first'])
    nopay = [r['name'] for r in data['routes'] if r['first'] and not r['pay']]
    yuan = [x for x in t if x['q'] == YUAN]
    plat = sum(1 for x in t if (x['pay'] or data['route_of'][x['route']]['pay']) in ('智通三千APP', '卡一车APP', '运销宝APP', '成丰司机平台'))
    blocks = [
        ('搬了什么', [
            f'车辆运输统计表 {len(t)} 车（9 月 {n_sep}、10 月 {n_oct}）照原来的行序搬过来：A～O 照抄（日期还是 26.10.3 这种写法），'
            f'P～Z 原来标色的结算栏改成公式；司机都照原表填（以后新的一车不填就默认这辆车上一趟的司机）。',
            f'线路 {nroute} 条：发货地＋收货地每种组合一条，名称用每日流水明细里的写法（没有的用发货地-收货地，去掉「有限公司」）；'
            f'「碾子沟煤矿国电永寿）」少了括号，跟「碾子沟煤矿（国电永寿）」算同一条（④线路写两行）。',
            f'月度单价 {len(data["rates"])} 行：每条线路每个月一行（9 月只有运价；10 月加每日流水的司机工资、装车费、卸车费，取最常见的那个）；'
            f'太峪-永寿槐树林 10/2 那批 30 元、10/3 起 31 元，多一行「月中改价」。跟默认不一样的车次直接填在统计表'
            f'（运价 {sum(1 for x in t if x["x_rate"] is not None)} 车、司机工资 {sum(1 for x in t if x["x_wage"] is not None)} 车、'
            f'装车费 {sum(1 for x in t if x["x_loadfee"] is not None)} 车、卸车费 {sum(1 for x in t if x["x_unload"] is not None)} 车）。',
            f'每日流水明细的能源、过路、停车、维修、罚款、杂费和备注 → 每日费用登记 {len(data["costs"])} 行（一行流水一行；报表的每日流水明细'
            f'把这些费用放在那辆车那一天的第一趟）。',
            f'原表 15 批线下结算（P～Z 合并的格子）→ 实收登记 15 行，结算批次写在那几车的「结算批次」：运费金额＝原表应收金额（W），'
            f'现金实收＝实收金额（X），差额（Y）按差额说明记成抹零、其他扣款（代办费）、损耗（少1.4吨）或加价（多给的 49.4）。',
        ]),
        ('跟原表核对的结果', [
            '911 车每一车的净重、运价、司机、线路跟原表一样；金额只有第 682 行不一样：原表填成 32.65（装货净重），现在按净重×运价＝976.80。',
            '15 批线下结算：每批的实收合计跟原表一样，那几车都是「是」（已结算）。9.26 富华那批商户按净重算（254.6 吨），我们按较小的吨位算'
            '（254.5 吨），差 2.2 元；10.6 誉峰那批商户按 164.56 吨算（净重合计 164.12），多收 11 元，统计表差额显示负数。',
            '10 月每日流水：司机工资 78,360、装车费 97,970、卸车费 2,860、能源 13,205.46、过路 1,410、停车 2,765、维修 1,930、罚款 800、'
            '杂费 3,360 都跟原表一样；营业收入多 7.88，是 14 车每日流水的净重跟统计表不一样（按统计表）。',
        ]),
        ('要你确认、补的', [
            f'这 {len(nopay)} 条线路原表没写结算方式，先按线下结算：' + '、'.join(nopay) + '。是平台的话在④线路改默认结算方式。',
            '商户：只有线路子表名字看得出来的 4 条线路填了商户（燕家河煤矿、胡家河洗煤厂、碾子沟煤矿（国电永寿）→西平物流，火石咀→安华秦陇煤场），'
            '其他线路按线路自己对账。同一个商户付钱的线路，④线路的商户填一样，运费结算表就合在一起。',
            '计费吨位：胡家河-佰子沟、水帘煤场-乾通源煤场、香花矸石场-乾通源5号鹏 这 3 条你的结算是按净重（卸货）算的，设成「卸货净重」；'
            '其他按「较小」。各线路的允许短少、磅差扣款单价原表没有，都还没设（现在不扣）。',
            f'平台的收款原表没有记，所以 {plat} 车平台的车次现在都是未结（过了 T＋10 的显示逾期未结）；哪个平台能下载对账单写在③结算方式的对账方式，'
            '收到的钱记【实收登记】（一张运单或一次结算一行，扣款照运单详情填）。',
            f'袁军辉 {len(yuan)} 车（9.17–9.19，03887，智通三千APP）原表写「工资已结清，自行从运费中扣除」：写进备注了，没有记收款。',
            '外协车（王建红车队 00082、07656）只算运费结算，不算每日流水、单车汇总、司机工资；付给车队的运费要不要另外记，告诉我。',
            '9 月没有每日流水，所以 9 月的司机工资、装卸车费、油费这些是空的。',
            '10 月有一车「碾子沟煤矿（国电永寿）→陕西鸿海物流有限公司」，每日流水写成「崔木煤矿-陕西鸿海物流」，按统计表算成单独一条线路。',
            '收款凭证、差额说明原表是截图（WPS 图片），没有搬过来：收款凭证写「原表是截图」；9.25、9.26、9.28 富华三批的差额 1,200、1,600.20、'
            '1,200.80 先记「其他扣款」，原因要补在实收登记的备注。',
        ]),
    ]
    r = 3
    for head_, items in blocks:
        section(ws, r, head_)
        r += 1
        for i, txt in enumerate(items, 1):
            ws.cell(r, 1, f'{i}.').font = F_PLAIN
            c = ws.cell(r, 2, txt)
            c.font, c.alignment = F_PLAIN, A_WRAP
            ws.row_dimensions[r].height = 15 * max(1, (len(txt) + 69) // 70)
            r += 1
        r += 1


def report(data):
    """what was moved, and the special cases"""
    t, d = data['trips'], data['daily']
    lines = [f'车次 {len(t)}（9月 {sum(1 for x in t if x["d"].month == 9)}、10月 {sum(1 for x in t if x["d"].month == 10)}）；'
             f'线路 {sum(1 for r in data["routes"] if r["first"])} 条（另 {sum(1 for r in data["routes"] if not r["first"])} 种写法）；'
             f'月度单价 {len(data["rates"])} 行；每日费用登记 {len(data["costs"])} 行；实收登记 {len(data["receipts"])} 行（她的 15 批线下结算）']
    n = lambda k: sum(1 for x in t if x[k] is not None)
    lines.append(f'统计表要直接填（跟默认不一样）的：运价 {n("x_rate")}、物料 {n("x_mat")}、结算方式 {n("x_pay")}、司机工资 {n("x_wage")}、'
                 f'装车费 {n("x_loadfee")}、卸车费 {n("x_unload")}；净重直接填的 {sum(1 for x in t if x["net_typed"])}')
    lines.append(f'每日流水跟统计表净重不一样的 {len(data["net_diff"])} 车：' +
                 '，'.join(f'流水第{a}行/统计表第{b}行 {p} {dd} {x}→{y}' for a, b, dd, p, x, y in data['net_diff']))
    bad_amt = [x for x in t if x['amt_typed']]
    lines.append('金额（J）原表直接填的：' + '，'.join(f'第{x["row"]}行 {x["amt"]}（应该是 {round(x["net"] * x["rate"], 2)}）' for x in bad_amt))
    nopay = [r['name'] for r in data['routes'] if r['first'] and not r['pay']]
    lines.append('原表没写结算方式的线路（先按线下结算）：' + '、'.join(nopay))
    return '\n'.join(lines)


def verify(m, data, show=12):
    """compare the recalculated merged copy with her numbers; returns the number of differences"""
    bad = 0
    Y = m[YS]
    for t in data['trips']:
        r = t['row']
        v = lambda k: Y[f'{YSc[k]}{r}'].value
        for k, want in (('net', t['net']), ('rate', t['rate']), ('driver', t['driver']), ('route', t['route'])):
            got = v(k)
            ok = (abs((got or 0) - (want or 0)) < 0.0051) if isinstance(want, (int, float)) else (str(got or '') == str(want or ''))
            if not ok:
                bad += 1
                if bad <= show:
                    print('  统计表', r, k, '新', got, '原', want)
        if not t['amt_typed'] and abs((v('amt') or 0) - (t['amt'] or 0)) > 0.0051:
            bad += 1
            print('  统计表金额', r, v('amt'), t['amt'])
        if 'daily' in t:
            dd = t['daily']
            for k, want in (('wage', dd['wage']), ('loadfee', dd['loadfee']), ('unload', dd['unload'])):
                if abs((_num(v(k)) or 0) - (want or 0)) > 0.0051:
                    bad += 1
                    if bad <= show:
                        print('  统计表', r, k, '新', v(k), '原（每日流水）', want)
        if t['batch'] and v('done') != '是':
            bad += 1
            print('  统计表', r, '批次', BATCH[t['batch']], '是否结算', v('done'))
        if not t['batch'] and v('done') == '是':
            bad += 1
            print('  统计表', r, '没批次却结清了')
    # batches: 实收 and 差额 per batch
    print('批次：应收（新）/商户算的（原 W）/ 实收（新 X 合计）/ 原 X / 差额（新）/ 原 Y')
    for rc in data['receipts']:
        b = data['batches'][rc['b0']]
        rows = range(b['r0'], b['r1'] + 1)
        due = sum(Y[f'{YSc["due"]}{r}'].value or 0 for r in rows)
        got = sum(_num(Y[f'{YSc["got"]}{r}'].value) or 0 for r in rows)
        gap = sum(_num(Y[f'{YSc["gap"]}{r}'].value) or 0 for r in rows)
        flag = '' if abs(got - b['got']) < 0.05 else '  ✘ 实收对不上'
        bad += bool(flag)
        print(f'  {rc["code"]:12s} {due:10.2f} / {b["due"]:10.2f} / {got:10.2f} / {b["got"]:10.2f} / {gap:8.2f} / {b["gap"]:8.2f}{flag}')
    # 每日流水明细 (report book, 2026-10) totals vs her 每日流水
    if '每日流水明细' in m.sheetnames:
        L = m['每日流水明细']
        her = Counter()
        for dd in data['daily']:
            for k in ('inc', 'wage', 'loadfee', 'unload', 'fuel', 'toll', 'park', 'repair', 'fine', 'misc'):
                her[k] += dd[k] or 0
        new = {k: L[f'{c}4'].value for k, c in (('inc', 'I'), ('wage', 'K'), ('loadfee', 'L'), ('unload', 'M'), ('fuel', 'N'),
                                                 ('toll', 'O'), ('park', 'P'), ('repair', 'Q'), ('fine', 'R'), ('misc', 'S'))}
        print('每日流水明细 2026-10（新／原）：' + '，'.join(f'{k} {new[k]:.2f}/{her[k]:.2f}' for k in new))
        diff_inc = round(new['inc'] - her['inc'], 2)
        expl = round(sum((dd['trip']['net'] - dd['net']) * dd['rate'] for dd in data['daily']), 2)
        print(f'  营业收入差 {diff_inc}（统计表跟每日流水净重不一样的车次 {expl}）')
        for k in new:
            if k != 'inc' and abs(new[k] - her[k]) > 0.005:
                bad += 1
                print('  ✘', k)
        if abs(diff_inc - expl) > 0.005:
            bad += 1
    for sh, col_ in ((YS, YSc['err']), (FY, FYc['err']), (SS, SSc['err'])):
        ws = m[sh]
        r0 = YS0 if sh == YS else R0
        errs = [r for r in range(r0, ws.max_row + 1) if ws[f'{col_}{r}'].value == 1]
        print(f'{sh} 红字 {len(errs)} 行', errs[:20])
    return bad


if __name__ == '__main__':
    data = read(sys.argv[1], sys.argv[2])
    print(report(data))
    for r in data['routes']:
        print('  线路', r['name'], '|', r['src'], '→', r['dst'], '|', r['obj'], r['pay'], r['mat'], r['rule'], r['note'])
    for r in data['rates']:
        print('  单价', r['date'], r['route'], r['rate'], r['wage'], r['load'], r['unload'], r['note'])
    for r in data['receipts']:
        print('  实收', r)
