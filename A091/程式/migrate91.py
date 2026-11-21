"""Move her 2026-11-21 upload (杨虎台-到场数据(已更新至11月18日)新.xlsx, read by extract91) into book 1 (进销存). Only for that upload.
  开账 2026-10-20 (the 出库 sheet starts that day; the 10-01 … 10-19 trucks stay in 入库明细 as 开账以前 = only 供应商对账).
  期初库存 10-20: worked out so that the stock of 11-18 is what her 进销存汇总表 shows (冯小云汽化渣 350, 宏达3300卡 100, 升富煤矿 950,
  塔湾煤厂 48.72, everything else 0): 期初＝期末＋出库－入库 (10-20 … 11-18); valued at the last trucks that came in before 10-20
  (or the 单价 of her 出库 rows for the ones with no trucks in the file).
  入库明细: her 1,318 + 455 trucks (sorted by 过毛时间) and the 184 trucks of 秦晋汇能 her 出库 used (借秦晋汇能赵石畔: 11-10, 11-11, 11-13,
  11-14; from the pivot cache, the sheet itself was deleted). 出库: her 41 rows in 15 列次. 销售管理: her 12 rows.
usage: python3 -I migrate91.py <原版资料夹>  (prints what would be moved)"""
import collections
import datetime as dt
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import extract91 as E
from layout91 import *

OPEN = dt.date(2026, 10, 20)
COMPANY = '横山县凯瑞物流运销有限公司'
SAMPLE_END = {'冯小云汽化渣': 350.0, '宏达3300卡': 100.0, '升富煤矿': 950.0, '塔湾煤厂': 48.72}
# 出库 rows of 白家海则 (her name for 景川白家海则 ＋ 华恒白家海则) are split by what came in
BJH_SPLIT = {('2026-11-08', 500.0): [('景川白家海则', 500.0)],
             ('2026-11-09', 1653.72): [('景川白家海则', 859.42), ('华恒白家海则', 794.3)]}
QJ_NAME = '借秦晋汇能赵石畔'
QJ_DAYS = ['2026-11-10', '2026-11-11', '2026-11-13', '2026-11-14']
CUS_OF = {'闸河': '华电', '长沙北': '华电长沙'}
PICKUP_CUS = {'杨总公司拉走': '杨总公司', '杨虎台2号拉走': '杨虎台2号'}
NO_PRICE = {'宏达3000卡'}            # 期初 with no price anywhere


def r2(x):
    return round(x + 0.0, 2)


def platform(text):
    t = (text or '').strip()
    if t.startswith('卡一车'):
        return '卡一车', t[3:]
    return None, t


def load(folder):
    d = E.extract(folder)
    arr = []
    for r in d['arrivals']:
        arr.append(dict(r, _src=f'{r["_sheet"]}第{r["_row"]}行'))
    qj = [r for r in d['qjhn'] if r['供应商'] == '秦晋汇能赵石畔' and str(r['time'])[:10] in QJ_DAYS]
    assert len(qj) == 184, len(qj)
    for r in qj:
        arr.append(dict(r, 供应商=QJ_NAME, 收货方=r['收货方'], _src='秦晋汇能透视表快取', 运费单价=None, 运输平台=None, 含税总运费=0,
                        备注='借秦晋汇能的煤（出库用了）', _qj=True, 结算金额=None))
    arr.sort(key=lambda r: (r['time'], r['_src']))
    # 出库 rows -> per block
    blocks = []
    for b in d['blocks']:
        rows = []
        for x in b['rows']:
            key = (str(b['out_date']), x['qty'])
            if x['sup'] == '白家海则':
                for sup, qty in BJH_SPLIT[key]:
                    rows.append(dict(x, sup=sup, qty=qty, split=True))
            else:
                rows.append(x)
        lie = b['lie']
        cus = None
        typ = None
        for k, v in CUS_OF.items():
            if lie.startswith(k):
                cus = v
        if lie in PICKUP_CUS:
            cus = PICKUP_CUS[lie]
        if lie == '前期已用':
            typ = '损耗'
        ctr = r2(b['contract'] * 1.13) if b['contract'] else None
        blocks.append(dict(b, rows=rows, cus=cus, typ=typ, ctr=ctr))
    # 销售管理 rows -> the block they belong to
    sales = []
    used = set()
    for s in d['sales']:
        cands = [k for k, b in enumerate(blocks) if b['lie'] == s['lie'] and k not in used]
        k = cands[0]
        used.add(k)
        sales.append(dict(s, block=k))
    data = dict(arr=arr, blocks=blocks, sales=sales, ext=d)
    data['opening'] = opening(data)
    data['suppliers'] = suppliers(data)
    return data


def opening(data):
    """期初库存 of 10-20 per 供应商: 期末(11-18, her sample) ＋ 出库 − 入库 (10-20 … 11-18), valued at the last trucks before 10-20"""
    inq = collections.defaultdict(float)
    for r in data['arr']:
        if r['time'].date() >= OPEN:
            inq[r['供应商']] += E.num(r['站收净重']) if E.num(r['站收净重']) is not None else E.num(r['矿发净重'])
    outq = collections.defaultdict(float)
    price = {}
    frt = {}
    heat = {}
    for b in data['blocks']:
        for x in b['rows']:
            outq[x['sup']] += x['qty']
            price.setdefault(x['sup'], x['price'])
            frt.setdefault(x['sup'], x['frt'])
            if x['heat']:
                heat.setdefault(x['sup'], (x['heat'], x['s']))
    out = []
    names = sorted(set(outq) | set(SAMPLE_END), key=lambda n: (-outq.get(n, 0), n))
    sample = {s['name']: s for s in data['ext']['sample']['期末']}
    for n in names:
        q = r2(SAMPLE_END.get(n, 0.0) + outq.get(n, 0.0) - inq.get(n, 0.0))
        if q <= 0.005:
            continue
        pre = [r for r in data['arr'] if r['供应商'] == n and r['time'].date() < OPEN]
        row = dict(name=n, qty=q)
        if pre:
            # the last trucks before 10-20 that make up the quantity
            pre.sort(key=lambda r: r['time'], reverse=True)
            need, amt, used = q, 0.0, 0.0
            for r in pre:
                g = E.num(r['站收净重']) or E.num(r['矿发净重'])
                f = E.num(r['矿发净重'])
                p = E.num(r['结算单价']) or 0
                ct = r['结算单价类别'] or '含税'
                a = f * p * (1.13 if ct.startswith('不含税') else 1)
                take = min(g, need)
                amt += a * take / g
                need -= take
                if need <= 1e-9:
                    break
            row['price'] = round(amt / q, 4)
            # her 10 月 运费 is one total per batch (often not on these trucks): 运费单价 of the last truck ×(1＋7.3% 平台服务费)
            fp = next((E.num(r['运费单价']) for r in pre if E.num(r['运费单价'])), 0) or 0
            row['fprice'] = round(fp * 1.073, 4)
            row['note'] = (f'推算：11-18 的库存 {SAMPLE_END.get(n, 0):g} 吨倒推；单价按 10-20 以前最后到的车，'
                           f'运费按运费单价 {fp:g}×1.073')
        else:
            row['price'] = None if n in NO_PRICE else price.get(n)
            row['fprice'] = frt.get(n) or 0
            row['note'] = (f'推算：11-18 的库存 {SAMPLE_END.get(n, 0):g} 吨倒推；单价按她出库表的单价'
                           + ('（她的表没有单价，要补）' if n in NO_PRICE else ''))
        if n in sample:
            s = sample[n]
            if row.get('price') is None and n not in NO_PRICE:
                row['price'] = s['price']
            if not row.get('fprice'):
                row['fprice'] = s['frt'] or 0
            row['heat'], row['s'] = s['heat'], s['s']
        elif n in heat:
            row['heat'], row['s'] = heat[n]
        out.append(row)
    return out


def suppliers(data):
    """供应商 table: every 供应商 of 入库明细 and 出库 / 期初"""
    info = collections.OrderedDict()
    for r in data['arr']:
        n = r['供应商']
        s = info.setdefault(n, dict(name=n, kinds=collections.Counter(), cts=collections.Counter(), place=None, heat=collections.Counter(),
                                    sulf=collections.Counter()))
        s['kinds'][r['产品']] += 1
        s['cts'][r['结算单价类别'] or ''] += 1
        if r.get('装货地'):
            s['place'] = r['装货地']
        if E.num(r['发热量']):
            s['heat'][E.num(r['发热量'])] += 1
        if E.num(r['硫']):
            s['sulf'][E.num(r['硫'])] += 1
    for b in data['blocks']:
        for x in b['rows']:
            s = info.setdefault(x['sup'], dict(name=x['sup'], kinds=collections.Counter(), cts=collections.Counter(), place=None,
                                               heat=collections.Counter(), sulf=collections.Counter()))
            s['kinds'][x['kind']] += 1
    for o in data['opening']:
        info.setdefault(o['name'], dict(name=o['name'], kinds=collections.Counter(['面煤']), cts=collections.Counter(), place=None,
                                         heat=collections.Counter(), sulf=collections.Counter()))
    out = []
    for n, s in info.items():
        ct = s['cts'].most_common(1)[0][0] if s['cts'] else ''
        ct = {'到场': '不含税到场'}.get(ct, ct)
        out.append(dict(name=n, kind=s['kinds'].most_common(1)[0][0] if s['kinds'] else None,
                        party='秦晋汇能' if n == QJ_NAME else None, place=s['place'],
                        ct=None if ct in ('', '含税') else ct,
                        heat=s['heat'].most_common(1)[0][0] if s['heat'] else None,
                        s=s['sulf'].most_common(1)[0][0] if s['sulf'] else None))
    return out


def arrival_rows(data):
    out = []
    for r in data['arr']:
        plat, state = platform(r.get('运输平台'))
        g = E.num(r['站收净重'])
        note = r.get('备注') or ''
        fw = E.num(r['矿发净重'])
        if g is None and fw is not None:
            g = fw
            note = (note + '；' if note else '') + f'站收净重原表是「{r["站收净重"]}」，按矿发净重'
        frt = r.get('含税总运费')
        if r.get('_qj'):
            frt = None
        elif r['_sheet'] == '2026-10月份' and (frt is None or frt == ''):
            frt = 0                      # 10 月份的运费是一批记在一行（这一车算在那一行里）
        else:
            frt = E.num(frt)
        if r.get('_qj'):
            frt = 0
        rec = dict(no=r['运单编号'], sup=r['供应商'], recv=r['收货方'], kind=r['产品'], plate=r['车牌号'], fw=fw, gw=g,
                   diff=E.num(r['亏/涨吨']), time=r['过毛时间'], s=E.num(r['硫']), heat=E.num(r['发热量']),
                   ct={'到场': '不含税到场'}.get(r['结算单价类别'], r['结算单价类别']), price=E.num(r['结算单价']),
                   fprice=E.num(r.get('运费单价')), plat=plat, frt=frt, note=note or None,
                   fstate=state or None, place=r.get('装货地'))
        out.append(rec)
    return out


def apply(wb, data):
    """write her data into the 进销存 sheets of wb (the merged copy or book 1)"""
    from openpyxl.comments import Comment
    if JC not in wb.sheetnames:          # book 2 / book 3: nothing of hers goes there
        return
    ws = wb[JC]
    ws[f'B{SET["open"]}'] = dt.datetime(OPEN.year, OPEN.month, OPEN.day)
    ws[f'B{SET["name"]}'] = COMPANY
    sup = data['suppliers']
    g = wb[GY]
    for i, s in enumerate(sup):
        r = R0 + i
        for k in ('name', 'kind', 'party', 'place', 'ct', 'heat', 's'):
            if s.get(k) not in (None, ''):
                g[f'{GYc[k]}{r}'] = s[k]
    w = wb[WL]
    parties = [p for p in [s['party'] or s['name'] for s in sup]]
    seen = set(w.cell(R0 + i, 1).value for i in range(5))
    r = R0
    while w.cell(r, 1).value:
        r += 1
    for n, t in [(p, '供应商') for p in parties] + [('华电', '客户'), ('华电长沙', '客户'), ('杨总公司', '客户'), ('杨虎台2号', '客户')]:
        if n in seen:
            continue
        seen.add(n)
        w[f'A{r}'] = n
        w[f'B{r}'] = t
        r += 1
    qk = wb[QK]
    for i, o in enumerate(data['opening']):
        r = R0 + i
        for k in ('name', 'qty', 'price', 'fprice', 'heat', 's', 'note'):
            if o.get(k) not in (None, ''):
                qk[f'{QKc[k]}{r}'] = o[k]
    rk = wb[RK]
    for i, rec in enumerate(arrival_rows(data)):
        r = R0 + i
        for k, v in rec.items():
            if v is not None and v != '':
                rk[f'{RKc[k]}{r}'] = v
    ck = wb[CK]
    r = R0
    for b in data['blocks']:
        first = True
        for x in b['rows']:
            if first:
                ck[f'{CKc["date"]}{r}'] = dt.datetime.combine(b['out_date'], dt.time())
                ck[f'{CKc["date"]}{r}'].number_format = 'yyyy"年"m"月"d"日"'
                if b['ship_date']:
                    ck[f'{CKc["ship"]}{r}'] = dt.datetime.combine(b['ship_date'], dt.time())
                    ck[f'{CKc["ship"]}{r}'].number_format = 'yyyy"年"m"月"d"日"'
                if b['cus']:
                    ck[f'{CKc["cus"]}{r}'] = b['cus']
                ck[f'{CKc["lie"]}{r}'] = b['lie']
                if b['ctr']:
                    ck[f'{CKc["ctr"]}{r}'] = b['ctr']
                if b['typ']:
                    ck[f'{CKc["typ"]}{r}'] = b['typ']
                first = False
            ck[f'{CKc["sup"]}{r}'] = x['sup']
            if not x.get('split'):
                ck[f'{CKc["kind"]}{r}'] = x['kind']
            ck[f'{CKc["qty"]}{r}'] = x['qty']
            if x['heat']:
                ck[f'{CKc["heat"]}{r}'] = x['heat']
            if x['s']:
                ck[f'{CKc["s"]}{r}'] = x['s']
            if x.get('split'):
                ck[f'{CKc["note"]}{r}'] = '原表写「白家海则」，按到场的分成景川、华恒'
            r += 1
    xg = wb[XG]
    for j, s in enumerate(data['sales']):
        r = R0 + j
        b = data['blocks'][s['block']]
        xg[f'{XGc["batch"]}{r}'] = f'{b["out_date"]:%Y-%m-%d} {b["lie"]}'
        if s['cars']:
            xg[f'{XGc["cars"]}{r}'] = s['cars']
        if s['rail_w']:
            xg[f'{XGc["rail_w"]}{r}'] = s['rail_w']
        if s['ticket']:
            xg[f'{XGc["ticket"]}{r}'] = s['ticket']
        if s['contract']:
            xg[f'{XGc["ctr"]}{r}'] = r2(s['contract'] * 1.13)
        if s['note']:
            xg[f'{XGc["note"]}{r}'] = s['note'].replace('845.79', '845.79（不含税）').replace('865.26', '865.26（不含税）')


def summary(data):
    print('入库明细', len(data['arr']), '车；', collections.Counter(r['_src'].split('第')[0] for r in data['arr']))
    print('期初库存')
    for o in data['opening']:
        print('  ', o)
    print('供应商', len(data['suppliers']))
    for b in data['blocks']:
        print('  ', b['out_date'], b['lie'], b['cus'], b['typ'], b['ctr'], [(x['sup'], x['qty']) for x in b['rows']])


if __name__ == '__main__':
    summary(load(sys.argv[1]))


def fill_report(wb):
    """the report book opens on the last month; the two statements show 华电 and 塔湾煤厂 from 开账"""
    for sh, who in ((KDZ, '华电'), (GDZ, '塔湾煤厂')):
        if sh not in wb.sheetnames:
            continue
        wb[sh]['B3'] = who
        wb[sh]['D3'] = dt.datetime(OPEN.year, OPEN.month, OPEN.day)


NOTE_TITLE = '搬资料说明（2026-11-21 从「杨虎台-到场数据(已更新至11月18日)新.xlsx」搬过来）'


def note_lines(data):
    arr = data['arr']
    pre = sum(1 for r in arr if r['time'].date() < OPEN)
    oct_ = sum(1 for r in arr if r['_src'].startswith('2026-10月份'))
    nov = sum(1 for r in arr if r['_src'].startswith('2026-11月份'))
    qj = sum(1 for r in arr if r.get('_qj'))
    op = '、'.join(f'{o["name"]} {o["qty"]:,.2f} 吨' for o in data['opening'])
    return [
        ('一、搬了什么', [
            f'开账日期 2026-10-20（出库表从这一天开始才完整）。入库明细 {len(arr):,} 车：2026-10月份 {oct_:,} 车、2026-11月份 {nov:,} 车，'
            f'另外秦晋汇能 {qj} 车（见下面）；按过毛时间排好。其中 10-20 以前的 {pre:,} 车是「开账以前」：只算供应商对账，不算库存和应付。',
            f'出库：她出库表的 {sum(len(b["rows"]) for b in data["ext"]["blocks"])} 行（白家海则 11-09 那行拆成两行，新的表 '
            f'{sum(len(b["rows"]) for b in data["blocks"])} 行），{len(data["blocks"])} 块（12 列火车、杨总公司拉走、杨虎台2号拉走、前期已用）。'
            f'销售管理：她的 {len(data["sales"])} 行。',
            f'期初库存（2026-10-20）：{op}。',
            f'供应商 {len(data["suppliers"])} 个（入库、出库里出现的每个名字一个，结算单位都先跟名字一样；几个煤源是同一家的话改结算单位），'
            '往来单位：每个供应商一个，客户华电、华电长沙、杨总公司、杨虎台2号，平台卡一车，铁路运费、杨虎台站台。资金台帐、发票、期初往来没有资料，空着。',
        ]),
        ('二、怎么搬的', [
            '期初库存是倒推的：她进销存汇总表写的 11-18 库存（冯小云汽化渣 350、宏达3300卡 100、升富煤矿 950、塔湾煤厂 48.72，别的都是 0）'
            '＋10-20 以后的出库－10-20 以后的入库（站收净重）。单价：10-20 以前有到场的，按最后到的那几车（含税）；运费按运费单价×1.073（10 月的'
            '运费是一批记在一行，对不到每一车）；没有到场记录的（源源北聚3200、宏达3300卡、宏达3000卡、陶忽图、冯小云汽化渣）按她出库表的单价。'
            '宏达3000卡 她的表没有单价，金额是 0（要补）。',
            '10 月份的含税总运费：她是一批记在一行（例如 10-01 那 42 车的 38,945.42 记在一车上），别的车空着；搬的时候空着的填 0，'
            '每个供应商的运费合计跟她的一样。第 664 行的 1418.34 是文字（她的透视表没算到），搬成数字。',
            '「运输平台」她写的「卡一车凯瑞已支付11.2」拆成：运输平台＝卡一车，运费状态＝凯瑞已支付11.2；「无」「无运费」「无运输数据」＝没有平台。',
            '结算数量、结算金额、到场日期她是公式（＝矿发净重、＝单价×数量、＝过毛时间的日期），新的表空着自动算，一样。站收净重写「-」的 '
            '2 车按矿发净重。曹宏瑞庙渠没写结算单价类别，按含税。',
            '出库表的「白家海则」是景川白家海则（面煤）和华恒白家海则（混煤）一起：11-08 的 500 吨算景川，11-09 的 1,653.72 吨拆成景川 859.42、'
            '华恒 794.3（跟到场的站收净重一样）。',
            '「借秦晋汇能赵石畔」：秦晋汇能那张表她删掉了，透视表的快取还在（432 车）。她出库用的 5,910.15 吨就是 11-10、11-11、11-13 到的 106 车'
            '（737、748.48）和 11-14 的 78 车（748）里的 2,500 吨：这 184 车搬进入库明细，供应商「借秦晋汇能赵石畔」，结算单位秦晋汇能，'
            '含税到场（她透视表那 106 车的结算金额其实是吨数，欄位錯位）。11-15 以后的 209 车和秦晋汇能塔湾煤厂 39 车没有出库，当作秦晋汇能自己的煤，没搬。',
            '出库的合同单价、销售管理的合同单价她是不含税（845.79、865.26），新的表全部含税：×1.13＝955.74、977.74。出库的单价、金额、运费现在'
            '是自动的（移动加权平均，含税；运费按平台收的含税总运费），跟她原来手填的（不含税、按运费单价）不一样。',
            '收货单位：闸河的列＝华电、长沙北的＝华电长沙（她销售管理写的）；11 月的闸河第一、二列她没写，先填华电（要确认）。前期已用（升富煤矿'
            ' 150.86 吨）出库类型＝损耗。闸河第四列的发运日期出库表是 10-26、销售管理是 10-27，用出库表的。',
        ]),
        ('三、对过的数', [
            '入库：10 月 1,318 车矿发 43,406.32、站收 43,406.15，11 月 455 车矿发 14,884.58、站收 14,877.10，跟她的透视表一样；每个供应商的车数、'
            '吨数、运费也一样（煤款不一样的只有不含税的塔湾煤厂、李文明塔湾煤泥：新的表×1.13 换成含税）。',
            '出库：41 行 43,968.58 吨；12 列火车每一列的出库吨位跟她销售管理的一样。',
            '库存：11-17（最后一笔）的库存跟她进销存汇总表一样：冯小云汽化渣 350、宏达3300卡 100、升富煤矿 950、塔湾煤厂 48.72；另外借秦晋汇能赵石畔'
            '还剩 10.28 吨（11-14 那批 78 车站收 2,510.28，出库 2,500）。',
        ]),
        ('四、没搬的', [
            '进销存汇总表、入库（透视表）：新的表自动出（【进销存汇总表】【供应商对账】）。秦晋汇能 11-15 以后的 248 车（见上面）。',
            '10 月以前的库存、10-01～10-19 的出库：她的档案里没有，所以开账从 10-20 开始。',
        ]),
        ('五、要确认的', [
            '1. 公司名称（先填收货方写的「横山县凯瑞物流运销有限公司」）。',
            '2. 期初库存（10-20）是倒推的，请核对数量和单价；宏达3000卡的单价。10-20 闸河第二列的赵石畔华恒、10-21 闸河第三列的'
            '高兴庄华恒出库的时候库存不够（后面到的车才补上，出库表的问题提示有写）：倒推的期初可能少了，或者有几车的到场日期比出库晚。',
            '3. 10-23 赵石畔华恒有一车（YD2026-10-2300214，入库明细第 1129 行）她的表没有结算单价，煤款先是 0。',
            '4. 秦晋汇能的煤：借用的当作向秦晋汇能买的（应付秦晋汇能），没借的不算我们的库存，对不对？借的煤是要还煤还是付钱？',
            '5. 收货方「泽北」的 81 车（10-04～10-06，开账以前）：是我们的煤吗？',
            '6. 每个供应商的结算单位（付款、开发票的公司），几个煤源是同一家的（例如赵石畔华恒、高兴庄华恒、华恒白家海则是不是都是华恒）。',
            '7. 结算数量按矿发净重（她原来的公式），有没有按站收结算的供应商。',
            '8. 平台服务费率：卡一车先按 7.3%（只用来估算没填含税总运费的车）；别的平台的费率。',
            '9. 11 月的 7 列火车还没有合同单价、结算单价（现在是未定价，成本在发出商品，没算进利润）；10 月的 5 列先按合同单价暂估。',
            '10. 杨总公司拉走、杨虎台2号拉走是卖的（要单价）还是调走的（出库类型改调出）。',
            '11. 火车运费、站台服务费付给谁（先建了「铁路运费」「杨虎台站台」两个往来单位）。她的表没有火车运费的数：10 月 5 列的毛利还没'
            '扣火车运费（在销售管理「火车运费金额」补）；站台服务费按起票吨位（没有按出库吨位）×18 元算。',
            '12. 资金账户的期初、开账那天的应收应付（期初往来）、发票。',
        ]),
    ]


def note_sheet(wb, data):
    from common import title, section, F_PLAIN, A_WRAP, widths
    ws = wb.create_sheet(NOTE_SHEET_NAME, 1)
    ws.sheet_properties.tabColor = '00C00000'
    title(ws, NOTE_TITLE, 'B')
    r = 3
    for head_, lines in note_lines(data):
        section(ws, r, head_, 2)
        r += 1
        for t in lines:
            c = ws.cell(r, 2, t)
            c.font = F_PLAIN
            c.alignment = A_WRAP
            ws.row_dimensions[r].height = max(18, 15 * (len(t) // 55 + 1))
            r += 1
        r += 1
    widths(ws, {'A': 4, 'B': 110})


NOTE_SHEET_NAME = '搬资料说明'


def named(wb, name):
    """values of a defined name in a (recalculated) workbook: a list for a range, a value for one cell"""
    dn = wb.defined_names[name]
    (sheet, ref), = list(dn.destinations)
    cells = wb[sheet][ref.replace('$', '')]
    if not isinstance(cells, tuple):
        return cells.value
    return [c.value for row in cells for c in (row if isinstance(row, tuple) else (row,))]


def verify(src, data):
    """the checks against her own tables (printed); src = the recalculated merged copy (all three books)"""
    ok = bad = 0

    def eq(what, got, want, tol=0.005):
        nonlocal ok, bad
        g = got if isinstance(got, (int, float)) else 0
        if abs(g - want) <= tol:
            ok += 1
        else:
            bad += 1
            print('  ✘', what, 'got', got, 'want', want)
    pc = named(src, 'rk_pc')
    eq('入库明细 红字行', sum(1 for v in pc if isinstance(v, (int, float)) and 0 < v < 50), 0)
    eq('入库明细 开账以前', sum(1 for v in pc if v == -1), sum(1 for r in data['arr'] if r['time'].date() < OPEN))
    ds = named(src, 'rk_d')
    eq('入库明细 车数', sum(1 for v in ds if isinstance(v, (int, float)) and v > 0), len(data['arr']))
    # per supplier: trucks, 站收, 运费 vs the rows moved (her pivots are asserted in extract91)
    from layout91 import RK, RKc
    ws = src[RK]
    gwc, supc = RKc['gw'], RKc['sup']
    ks, fr = named(src, 'rk_k'), named(src, 'rk_fr')
    names = named(src, 'kc_name')
    by = {}
    for j, (k, f) in enumerate(zip(ks, fr)):
        if isinstance(k, (int, float)) and k > 0:
            t = by.setdefault(names[int(k) - 1], [0, 0.0, 0.0])
            t[0] += 1
            t[1] += ws[f'{gwc}{R0 + j}'].value or 0
            t[2] += f or 0
    want = {}
    for r in arrival_rows(data):
        t = want.setdefault(r['sup'], [0, 0.0, 0.0])
        t[0] += 1
        t[1] += r['gw'] or 0
        t[2] += r['frt'] or 0
    for n, (c, g_, f) in sorted(want.items()):
        g = by.get(n, [0, 0, 0])
        eq(f'车数 {n}', g[0], c)
        eq(f'站收净重 {n}', g[1], g_, 0.006)
        if f:
            eq(f'含税总运费 {n}', g[2], f, 0.011)
    # stock at the last record (her 进销存汇总表 on 11-18)
    eqs = named(src, 'kc_eq')
    want = dict(SAMPLE_END)
    want[QJ_NAME] = 10.28
    for n, v in zip(names, eqs):
        if n:
            eq(f'最后一天的库存 {n}', v or 0, want.get(n, 0.0), 0.006)
    # each 列次: 出库吨位 vs 销售管理
    qty = named(src, '批次_qty')
    for s_ in data['sales']:
        b = data['blocks'][s_['block']]
        eq(f'出库吨位 {b["out_date"]} {b["lie"]}', qty[s_['block']], s_['out_qty'])
    print('进销存汇总表的截止日（库存比的是这一天）:', named(src, '汇总止'))
    eq('资产负债表核对（月末）', named(src, '资产核对月末') or 0, 0)
    eq('资产负债表核对（年初）', named(src, '资产核对年初') or 0, 0)
    print(f'verify: {ok} ok, {bad} differ')
    return bad
