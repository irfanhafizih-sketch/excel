"""Move her two 2026 ledgers (酒源物流经营台账、锦程物流经营台账, uploaded 2026-11-04) into the merged entry book.
Only for that upload: row numbers, texts and amounts are asserted.
read(jy, jc) -> data; report(data) -> text; apply(wb, data) writes the rows and the 搬资料说明 sheet; verify(merged_values, data)
compares the recalculated book with her own totals."""
import datetime
import warnings
from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font
from openpyxl.utils import column_index_from_string as CI
from layoutwl import *
import presetswl

warnings.filterwarnings('ignore')
JY, JC_ = '酒源物流', '锦程物流'
CUS = {'茅台物流(贵友）': '茅台物流（贵友）', '茅台物流（贵友）': '茅台物流（贵友）', '茅台物流(晶广禾)': '茅台物流（晶广禾）',
       '优立': '遵义优立商贸有限公司（苟江红樱子）', '修文': '（修文）修文县粮食储备管理有限公司', '苟江红缨子（平 正）': '平正'}
DRV = {'余万昌': '余昌万'}
PLATE = {f'川R8289{i}': '川R82983' for i in range(3, 8)}
FYK = [k for k, _ in FY_COSTS]                 # her F..Q are the same twelve columns in the same order
D = lambda m, d: datetime.datetime(2026, m, d)

# 酒源 司机费用 rows the company paid (no driver): the same money is in 备用金 -> kept only in 资金台帐 (row there, amount)
JY_DUP = {7: (15, 760), 50: (67, 469), 51: (73, 240), 60: (81, 1079), 66: (85, 190), 67: (95, 3008), 94: (124, 345.11),
          100: (128, 2100), 101: (129, 415), 102: (130, 40), 103: (131, 90), 107: (132, 580.77), 118: ((138, 139), 2042.04),
          123: (142, 175), 133: (146, 1090), 134: (147, 540)}
JY_UNPAID = {116: '修理厂（待确认）'}                                       # 原表单独列在下面的维修费（月结）
JY_UNPAID.update({r: '修理厂（待确认）' for r in (110, 111, 112, 113, 114)})
JY_INSURANCE = 122                                                          # 车辆保险费 16000，备用金没有付款
JC_UNPAID = {35: '修理厂（待确认）', 36: '修理厂（待确认）', 37: '修理厂（待确认）'}  # 摘要「未支付」
# 酒源 备用金 rows that are not a driver advance or a top-up: (类别, 车牌, 摘要, 往来单位, 金额)
JY_CASH = {
    15: ('GPS监控', None, '3台车GPS续费（钟总）', None, 760),
    67: ('其他费用', None, '没写用途（司机费用里记在其他支出 469）', None, 469),
    73: ('报销费用', None, '钟总报销费用', None, 240),
    81: ('报销费用', None, '钟总报销费用', None, 1079),
    85: ('GPS监控', None, 'GPS续费（司机费用里写「购买监控」）', None, 190),
    92: ('往来款', None, '钟总', '钟总', 10000),
    95: ('维修保养', '渝DS3760', '购买轮胎', None, 3008),
    104: ('外协车运费', None, '白超军3俩车运费结算（钟总经手）', None, 5370),
    105: ('往来款', None, '钟总预支', '钟总', 9039.76),
    124: ('税费', None, '山仁源3季度税款', None, 345.11),
    128: ('办公费用', None, '广告+材料费用', None, 2100),
    129: ('办公费用', None, '购买反光背心', None, 415),
    130: ('办公费用', None, '带银行变更资料费用', None, 40),
    131: ('办公费用', None, '刻法人章', None, 90),
    132: ('燃油费', '贵C212PG', '钟总报销皮卡车油费', None, 580.77),
    138: ('税费', None, '2个个体户缴纳税款', None, 1021.02),
    139: ('税费', None, '2个个体户缴纳税款', None, 1021.02),
    142: ('办公费用', None, '登报纸挂失公章', None, 175),
    146: ('维修保养', '贵C212PG', '保养皮卡', None, 1090),
    147: ('年审审车', '贵C212PG', '皮卡车审车费用', None, 540),
    150: ('往来款', None, '钟总', '钟总', 10000),
}
JY_TRANSFER = (113, 114, 4477)                  # 10-19 建行3733 转到 微信 4477（原表记了两行）
# 客户付的运费：原表记在运费明细的「已收金额」（第 106、127 行），没写账户；对账单算在遵义优立
RECEIPTS = [(106, 100000, D(10, 27)), (127, 50000, D(10, 25))]
DRIVERS = {d[0] for d in presetswl.DRIVERS}


def xround(x, n=2):
    """ROUND the way Excel / LibreOffice do it (half away from zero on the decimal digits)"""
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(format(x, '.15g')).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        t = v.strip().replace(',', '')
        try:
            return float(t)
        except ValueError:
            return None
    return None


def txt(v):
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


def _load(path):
    wf = load_workbook(path, read_only=True)
    wv = load_workbook(path, read_only=True, data_only=True)
    return wf, wv


def _rows(wf, wv, sheet, r0, r1):
    out = {}
    for r, (rf, rv) in enumerate(zip(wf[sheet].iter_rows(min_row=r0, max_row=r1),
                                     wv[sheet].iter_rows(min_row=r0, max_row=r1, values_only=True)), start=r0):
        out[r] = ([c.value for c in rf], list(rv))
    return out


def _trips(co, rows, notes):
    trips, receipts = [], []
    for r, (f, v) in rows.items():
        v = v + [None] * (24 - len(v))
        f = f + [None] * (24 - len(f))
        is_trip = r <= 1001 and (txt(v[2]) or txt(v[18]) or any(num(v[i]) is not None for i in (5, 6, 7, 8, 9, 10)))
        if not is_trip:
            junk = [x for x in v[1:] if x not in (None, '', 0)]
            if junk:
                notes.append(f'{co}运费明细第 {r} 行只有零散的数（{junk}），不是车次，没搬')
            continue
        isf = lambda i: isinstance(f[i], str) and f[i].startswith('=')
        plate0, drv0, cus0 = txt(v[2]), txt(v[3]), txt(v[18])
        t = dict(co=co, row=r, date=v[1], plate=PLATE.get(plate0, plate0), driver=DRV.get(drv0, drv0), goods=txt(v[4]),
                 sg=num(v[5]), st=num(v[6]), rg=num(v[8]), rt=num(v[9]),
                 sn=None if isf(7) else num(v[7]), rn=None if isf(10) else num(v[10]),
                 sn_v=num(v[7]), rn_v=num(v[10]), price=num(v[11]), basis=txt(v[12]), amt=num(v[13]),
                 wage=num(v[14]) if not (isinstance(v[14], str) and v[14].startswith('#')) else None,
                 cus=CUS.get(cus0, cus0), src=txt(v[16]), dst=txt(v[17]), got=num(v[19]), note=txt(v[22]), rb=num(v[23]),
                 memo=[])
        if t['plate'] != plate0:
            t['memo'].append(f'原表车牌写 {plate0}')
        if t['driver'] != drv0:
            t['memo'].append(f'原表驾驶员写 {drv0}')
        if t['cus'] != cus0:
            t['memo'].append(f'原表客户写 {cus0}')
        if isf(14) and t['wage'] is None and v[14] is not None:
            t['memo'].append(f'原表这一格是公式算出来的 {v[14]}，不是工资，没搬')
        b = t['basis']
        qty = num(b) if num(b) is not None else (t['sn_v'] if b == '发货量' else t['rn_v'] if b == '收货量' else None)
        t['qty'] = qty
        if t['amt'] is not None:
            assert qty is not None and t['price'] is not None and abs(xround(qty * t['price']) - t['amt']) < 0.006, (co, r, t)
        t['rbr'] = None
        if t['rb'] is not None:
            assert qty, (co, r)
            rate = round(t['rb'] / qty, 2)
            assert abs(xround(qty * rate) - t['rb']) < 0.006, (co, r, t['rb'], qty)
            t['rbr'] = rate
        if t['got']:
            receipts.append((r, t['got'], num(v[21]), t['cus']))
        trips.append(t)
    return trips, receipts


def _costs(co, rows, notes, moved):
    out = []
    for r, (f, v) in rows.items():
        v = v + [None] * (23 - len(v))
        amounts = [num(x) for x in v[5:17]]
        if v[0] is None and v[1] is None and not any(a for a in amounts if a):
            junk = [x for x in v if x not in (None, '', 0)]
            if junk:
                notes.append(f'{co}司机费用第 {r} 行只有「{junk}」，不是费用，没搬')
            continue
        e = v[4]
        c = dict(co=co, row=r, date=v[0], driver=DRV.get(txt(v[1]), txt(v[1])), plate=PLATE.get(txt(v[2]), txt(v[2])) or None,
                 summ=txt(v[3]), desc=txt(e) if num(e) is None else None, note=txt(v[22]), unpaid=None, payee=None,
                 total=sum(a for a in amounts if a), memo=[])
        for k, a in zip(FYK, amounts):
            c[k] = a
        if num(e) is not None:
            c['other'] = (c['other'] or 0) + num(e)
            c['total'] += num(e)
            c['memo'].append(f'原表把 {num(e)} 记在「个人报销充电费/加水费」，搬到其他支出')
        for k, x in zip(FYK, v[5:17]):
            if isinstance(x, str) and num(x) is not None:
                c['memo'].append(f'原表{dict(FY_COSTS)[k]}是文字「{x}」，当数字')
        if not any(a for a in amounts if a) and num(e) is None:
            notes.append(f'{co}司机费用第 {r} 行（{c["driver"]} {c["plate"]}）没有费用金额（原表预支款栏 {v[20]}），没搬')
            continue
        if co == JY and r in JY_DUP:
            zr, amt = JY_DUP[r]
            assert abs(c['total'] - amt) < 0.5 and not c['driver'], (r, c)
            moved.append(c['total'])
            continue
        if co == JY and r == JY_INSURANCE:
            assert c['total'] == 16000 and c['plate'] == '渝DS3760' and not c['driver']
            c['unpaid'], c['payee'] = 16000, '车辆保险（待确认）'
            c['memo'].append('备用金里没有付这笔保险费：先记未付（欠车辆保险），付了在资金台帐记「付欠款」')
        unpaid = (JY_UNPAID if co == JY else JC_UNPAID).get(r)
        if unpaid:
            assert c['repair'] and c['total'] == c['repair'], (co, r, c)
            if co == JY:
                assert c['summ'] == '维修费', (r, c['summ'])
            else:
                assert c['summ'] == '未支付', (r, c['summ'])
            c['unpaid'], c['payee'] = c['total'], unpaid
            c['memo'].append('原表单独列在下面的维修费（月结或写「未支付」），记成未付修理厂；修理厂名称要改成实际的')
        out.append(c)
    return out


def _cash(co, rows, notes):
    out = []
    acct_of = {(JY, '建行3733'): '建行3733', (JY, '微信'): '微信（酒源）', (JC_, '微信'): '微信（锦程）'}
    for r, (f, v) in rows.items():
        v = v + [None] * (10 - len(v))
        date, summ, acct, ei, fi, inc, exp, note = v[1], txt(v[2]), v[3], txt(v[4]), txt(v[5]), num(v[6]), num(v[7]), txt(v[9])
        if r > 1000 or (date is None and inc is None and exp is None):
            junk = [x for x in v[1:10] if x not in (None, '', 0)]
            if junk:
                notes.append(f'{co}备用金第 {r} 行只有「{junk}」（在表格范围外），没搬')
            continue
        z = dict(co=co, row=r, date=date, summ=summ, acct=acct_of.get((co, acct)), inc=inc, exp=exp, cat=None, cus=None, sup=None,
                 drv=None, plate=None, opp=None, note=note, memo=[])
        if co == JY and r == JY_TRANSFER[0]:
            assert acct == '微信' and inc == JY_TRANSFER[2]
            continue
        if co == JY and r == JY_TRANSFER[1]:
            assert acct == '建行3733' and exp == JY_TRANSFER[2]
            z.update(cat='内部转账', opp='微信（酒源）', summ='建行3733 转到微信')
            z['memo'].append('原表记了两行（微信收入、建行支出），合成一行内部转账')
            out.append(z)
            continue
        if acct in (0, None):
            assert co == JY and (fi in ('钟总支付预支款', '前会计支付预支款') or note == '钟总付'), (r, v)
            z['acct'] = '前会计代付' if fi == '前会计支付预支款' else '钟总代付'
            z['memo'].append(f'原表账户写「{acct if acct is not None else "（空）"}」，{fi or note}：记在「{z["acct"]}」')
        if ei == '备用金':
            assert inc and not exp
            z['cat'] = '备用金拨入'
            z['summ'] = summ if summ and summ != '备用金' else '备用金'
        elif co == JY and r in JY_CASH:
            cat, plate, s, sup, amt = JY_CASH[r]
            assert abs((exp or 0) - amt) < 0.006 and not inc, (r, exp, amt)
            z.update(cat=cat, plate=plate, summ=s, sup=sup)
            if fi:
                z['memo'].append(f'原表支出项目「{fi}」')
        elif summ in DRIVERS:
            assert exp and not inc, (co, r)
            z['drv'] = summ
            z['cat'] = '发工资' if fi == '发放9月工资' else '司机预支'
            z['summ'] = fi or ('预支工资' if note == '预支工资' else '预支')
            if fi is None:
                z['memo'].append('原表没写支出项目，摘要是司机，记成司机预支')
        else:
            raise AssertionError(f'{co} 备用金第 {r} 行没对上：{v}')
        assert z['acct'], (co, r, acct)
        out.append(z)
    return out


def read(jy_path, jc_path):
    data = dict(trips=[], costs=[], cash=[], notes=[], orig={}, moved=[])
    for co, path in ((JY, jy_path), (JC_, jc_path)):
        wf, wv = _load(path)
        rows = _rows(wf, wv, '运费明细表', 4, 1003)
        hdr = [c for c in list(wv['运费明细表'].iter_rows(min_row=3, max_row=3, values_only=True))[0]][:24]
        assert hdr[1] == '日期' and hdr[13] == '运费' and hdr[18] == '客户' and hdr[23] == '回扣', hdr
        trips, rec = _trips(co, rows, data['notes'])
        data['trips'] += trips
        tot = list(wv['运费明细表'].iter_rows(min_row=2, max_row=2, values_only=True))[0]
        wages = [t['wage'] for t in trips if t['wage'] is not None]
        data['orig'][co] = dict(amt=tot[12], wage=round(sum(wages), 2), wage_tot=tot[15], rb=tot[23], got=tot[18], rec=rec)
        hdr = list(wv['司机费用明细'].iter_rows(min_row=3, max_row=3, values_only=True))[0]
        assert hdr[5] == '过磅费' and hdr[16] == '业务招待费' and hdr[17] == '费用合计', hdr
        data['costs'] += _costs(co, _rows(wf, wv, '司机费用明细', 4, 1010), data['notes'], data['moved'])
        frow = list(wv['司机费用明细'].iter_rows(min_row=4, max_row=1000, values_only=True))
        data['orig'][co]['fy'] = round(sum(num(x[17]) or 0 for x in frow), 2)
        hdr = list(wv['备用金'].iter_rows(min_row=4, max_row=4, values_only=True))[0]
        assert hdr[1] == '日期' and hdr[3] == '收支账户' and hdr[6] == '收入金额' and hdr[7] == '支出金额', hdr
        data['cash'] += _cash(co, _rows(wf, wv, '备用金', 5, 2002), data['notes'])
        bal = {}
        for row in wv['备用金'].iter_rows(min_row=5, max_row=1000, values_only=True):
            a = row[3]
            bal[a] = round(bal.get(a, 0) + (num(row[6]) or 0) - (num(row[7]) or 0), 2)
        data['orig'][co]['bal'] = bal
    # 客户付的运费（原表在运费明细的已收金额）
    rec = {r: (amt, cus) for r, amt, _, cus in data['orig'][JY]['rec']}
    assert set(rec) == {r for r, _, _ in RECEIPTS} and not data['orig'][JC_]['rec'], (rec, data['orig'][JC_]['rec'])
    for r, amt, date in RECEIPTS:
        assert rec[r][0] == amt
        data['cash'].append(dict(co=JY, row=f'运费明细{r}', date=date, summ='收运费', acct='酒源公户（待确认）', inc=amt, exp=None,
                                 cat='收运费', cus=rec[r][1], sup=None, drv=None, plate=None, opp=None,
                                 note='原表记在运费明细「已收金额」',
                                 memo=[f'原表运费明细第 {r} 行已收金额 {amt:,.0f}（客户 {rec[r][1]}）；日期按滑县亿华两行备注的收款日期，账户没写，先记酒源公户（待确认）']))
    return data


def report(data):
    t = data['trips']
    lines = [f'运费明细 {len(t)} 趟（酒源 {sum(1 for x in t if x["co"] == JY)}、锦程 {sum(1 for x in t if x["co"] == JC_)}），'
             f'司机费用 {len(data["costs"])} 行，资金台帐 {len(data["cash"])} 行']
    for co in (JY, JC_):
        o = data['orig'][co]
        lines.append(f'  {co} 原表：运费 {o["amt"]}、工资 {o["wage"]}、回扣 {o["rb"]}、已收 {o["got"]}、司机费用合计 {o["fy"]}、备用金结余 {o["bal"]}')
    lines += ['  ' + n for n in data['notes']]
    return '\n'.join(lines)


def _put(ws, cmap, r, k, v, fmt=None):
    c = ws[f'{cmap[k]}{r}']
    c.value = v
    if fmt:
        c.number_format = fmt


def _memo(ws, cmap, r, k, memo):
    if memo:
        ws[f'{cmap[k]}{r}'].comment = Comment('搬资料：' + '；'.join(memo), '搬资料')


def apply(wb, data):
    ys, fy, zj = wb[YS], wb[FY], wb[ZJ]
    r = R0
    for t in data['trips']:
        for k in ('date', 'plate', 'driver', 'goods', 'sg', 'st', 'rg', 'rt', 'cus', 'src', 'dst', 'note'):
            _put(ys, YSc, r, k, t[k])
        for k in ('sn', 'rn'):
            if t[k] is not None:
                _put(ys, YSc, r, k, t[k])
            elif (t['sg' if k == 'sn' else 'rg'] is None or t['st' if k == 'sn' else 'rt'] is None):
                _put(ys, YSc, r, k, None)          # her cell was empty (no 毛重/皮重): keep it empty
        for k in ('price', 'basis', 'wage', 'rbr'):
            _put(ys, YSc, r, k, t[k])              # her own value (blank stays blank, no default formula)
        _put(ys, YSc, r, 'co', t['co'])
        _memo(ys, YSc, r, 'note', t['memo'] + [f'原{t["co"]}运费明细第 {t["row"]} 行'])
        r += 1
    assert r - 1 <= YS1
    r = R0
    for c in data['costs']:
        for k in ['date', 'driver', 'plate', 'summ', 'desc'] + FYK + ['unpaid', 'payee', 'note']:
            _put(fy, FYc, r, k, c[k])
        _put(fy, FYc, r, 'co', c['co'])
        _memo(fy, FYc, r, 'note', c['memo'] + [f'原{c["co"]}司机费用明细第 {c["row"]} 行'])
        r += 1
    assert r - 1 <= FY1
    r = R0
    for z in data['cash']:
        for k in ('date', 'summ', 'acct', 'inc', 'exp', 'cat', 'cus', 'sup', 'drv', 'plate', 'opp', 'note'):
            _put(zj, ZJc, r, k, z[k])
        _memo(zj, ZJc, r, 'note', z['memo'] + ([f'原{z["co"]}备用金第 {z["row"]} 行'] if isinstance(z['row'], int) else []))
        r += 1
    assert r - 1 <= ZJ1
    note_sheet(wb, data)


def note_sheet(wb, data):
    ws = wb.create_sheet(BZ, 1)
    ws.sheet_properties.tabColor = '00C00000'
    ws.column_dimensions['A'].width = 120
    t = data['trips']
    o = data['orig']
    n_jy, n_jc = sum(1 for x in t if x['co'] == JY), sum(1 for x in t if x['co'] == JC_)
    nopr = sum(1 for x in t if x['amt'] is None)
    nfy_dup = len(JY_DUP)
    text = [
        ('搬资料说明（2026-11-04 搬的；搬过来的每一行在备注格有批注写原表第几行）', 'h'),
        ('一、搬了什么', 's'),
        (f'1. 运费明细：酒源 {n_jy} 趟、锦程 {n_jc} 趟（原表每一行都搬了，按原来的顺序，酒源在前、锦程在后；「公司」栏写原来是哪一本）。'
         f'运价、运费重量、司机工资、回扣按原表每一行的数写进去（原表空着的就空着）；运费、回扣是公式：数量×单价，跟原表一样。', None),
        (f'   原表运费合计：酒源 {o[JY]["amt"]:,.2f}、锦程 {o[JC_]["amt"]:,.2f}；回扣合计：酒源 {o[JY]["rb"]:,.2f}、锦程 {o[JC_]["rb"] or 0:,.2f}；'
         f'司机工资：酒源 {o[JY]["wage"]:,.2f}、锦程 {o[JC_]["wage"] or 0:,.2f}。新帐的合计跟这个一样。', None),
        (f'2. 司机费用：{len(data["costs"])} 行（原表司机费用明细每一张单）。原表右边的工资、总合计、预支款、剩余金额是算出来的，没搬：'
         f'预支在资金台帐、工资在运费明细，司机欠多少由【基础资料】④驾驶员自动算。', None),
        (f'3. 资金台帐：原来的备用金表（酒源 建行3733、微信；锦程 微信）每一行，加上客户付的运费 2 笔，共 {len(data["cash"])} 行。'
         f'备用金表的结余：酒源 建行3733 {o[JY]["bal"].get("建行3733", 0):,.2f}、微信 {o[JY]["bal"].get("微信", 0):,.2f}；锦程 微信 '
         f'{o[JC_]["bal"].get("微信", 0):,.2f}，新帐一样。', None),
        ('二、怎么搬的', 's'),
        ('1. 客户名称合成一个：茅台物流(贵友）→茅台物流（贵友）；茅台物流(晶广禾)→茅台物流（晶广禾）；优立→遵义优立商贸有限公司（苟江红樱子）；'
         '修文→（修文）修文县粮食储备管理有限公司；苟江红缨子（平 正）→平正。驾驶员「余万昌」（酒源表）→「余昌万」（锦程表）。', None),
        ('2. 锦程表的车牌「川R82893」（田少波 4–10 月，后面接着下拉成 川R82894～川R82897）都当成 川R82983（锦程的车，数字前后颠倒），'
         '批注有原来的写法。', None),
        (f'3. 酒源司机费用里没写驾驶员的 {nfy_dup} 行（GPS 续费、报销、轮胎、税款、广告、反光背心、刻章、挂失、皮卡保养审车油费）跟备用金的付款是同一笔钱，'
         f'只记在资金台帐（按原来写的用途选了收支类别，轮胎记渝DS3760、皮卡的记贵C212PG），不然会算两次。皮卡油费司机费用写 581、备用金付 580.77，按 580.77。', None),
        ('4. 修车没付的：锦程表摘要写「未支付」的 3 行（380、1,680、3,420）和酒源表最下面单独列的 6 行维修费（530、1,200、80、150、400、320）'
         '记成「其中未付金额」、未付给「修理厂（待确认）」，在【报表本】应付对账单看得到；付钱时资金台帐记「付欠款」。'
         '渝DS3760 车辆保险费 16,000 备用金里没有付款，也先记未付（车辆保险（待确认））。', None),
        ('5. 备用金表：收入项目「备用金」→备用金拨入；支出项目「预支款」、或摘要写司机名字的（包括 10/28 预支工资 5,000 那几笔）→司机预支；'
         '「发放9月工资」→发工资；钟总的 10,000 两笔、9,039.76 →往来款（钟总）；「钟总 预支款 5,370 白超军3俩车运费结算」→外协车运费；'
         '账户写 0 或空着的 3 笔（钟总支付预支款 2,000、前会计支付预支款 3,000、祁登华 1,000 钟总付）→钟总代付、前会计代付账户（负数＝欠他们）；'
         '10/19 微信收 4,477、建行付 4,477 →一行内部转账；没写用途的 469 →其他费用。', None),
        ('6. 客户付的运费：原表记在运费明细第 106 行（100,000）、第 127 行（50,000），她的对账单算遵义优立已收 150,000。'
         '日期按滑县亿华那两行（电梯装卸、新车间装卸）备注写的 10/27、10/25；没写进哪个账户，先记「酒源公户（待确认）」。', None),
        ('三、要媽媽确认的', 's'),
        ('1. 客户代号（档名先叫「酒源锦程物流」）；锦程物流的全称（运费结算单的承运方）；渝D62807（钟方勇 3/17）是哪家的车。', None),
        (f'2. 运费明细有 {nopr} 趟没有运费（红谷科技、泸州济垄、茅台物流等的运价没填，或运费重量没选）：在【基础资料】⑤线路运价设好运价，'
         '再到这些行填上运费单价、运费重量（新的车次会自动带）。', None),
        ('3. 原表的线路运价：终点含 201 的都按 110 元、回扣 10（裕仁、修文去 201 的也是），301 按 110、回扣 20；原表基础数据另有「裕仁 100」「修文 110」'
         '但公式没用到。回扣是给谁、什么时候付（付了在资金台帐记「支付回扣」）。', None),
        ('4. 10 月以后很多趟没填司机工资（原表也没有），司机现在的欠款会偏高；要按保底＋超趟算的司机在【基础资料】④或【工资子表】设。'
         '欠款额度先设 5,000（【基础资料】①设置；每个司机也可以在④单独设），请改成实际的。', None),
        ('5. 收 150,000 是遵义优立还是滑县亿华付的、进了哪个账户；备用金是谁拨的（老板还是公司账户）。', None),
        ('6. 酒源表最下面那 6 行维修费是不是月结没付（现在当没付）；第 87 行程超 10/21 维修 400 备注「320元未付」，跟下面 10/19 的 320 是不是同一笔。', None),
        ('7. 白超军那 3 台外协车：原表运费 2,080×3 记在白超军（客户），工资 100×3，钟总付了 5,370；外协车的运费以后在资金台帐记「外协车运费」。', None),
        ('8. 酒源运费明细原表第 21 行（9/7 渝D82195 程超 苟江红樱子到 201，运费 4,259.20）没写客户，新帐是红字，请补上。', None),
        ('9. 钟总的往来：拿走的 10,000、10,000、9,039.76 记在往来款（钟总），现在显示钟总欠公司 29,039.76；备用金拨入没写是谁拨的。'
         '如果备用金都是钟总拨的，在资金台帐「备用金拨入」那几行的「供应商／收款单位」填钟总，就会变成公司欠钟总。', None),
    ]
    for i, (s, kind) in enumerate(text):
        c = ws.cell(1 + i, 1, s)
        c.alignment = Alignment(wrap_text=True, vertical='top')
        c.font = Font(bold=True, size=14) if kind == 'h' else Font(bold=True, size=11, color='FF1F4E79') if kind == 's' else Font(size=10)
    for extra in data['notes']:
        i += 1
        ws.cell(1 + i, 1, '没搬的：' + extra).font = Font(size=9, color='FF7F7F7F')


def verify(src, data):
    """recalculated merged book (values) against her own totals"""
    out = []
    ys, fy, zj, jc = src[YS], src[FY], src[ZJ], src[JC]
    sums = {}
    for r in range(R0, YS1 + 1):
        co = ys[f'{YSc["co"]}{r}'].value
        if not co:
            continue
        s = sums.setdefault(co, dict(amt=0, wage=0, rb=0, n=0))
        s['n'] += 1
        for k in ('amt', 'wage', 'rb'):
            v = ys[f'{YSc[k]}{r}'].value
            s[k] += v if isinstance(v, (int, float)) else 0
    for co in (JY, JC_):
        o = data['orig'][co]
        for k in ('amt', 'wage', 'rb'):
            want = o[k] or 0
            if abs(sums[co][k] - want) > 0.005:
                out.append(f'{co} {k}: 新帐 {sums[co][k]:.2f} 原表 {want:.2f}')
    fysum = {}
    for r in range(R0, FY1 + 1):
        co = fy[f'{FYc["co"]}{r}'].value
        v = fy[f'{FYc["total"]}{r}'].value
        if co and isinstance(v, (int, float)):
            fysum[co] = fysum.get(co, 0) + v
    moved = sum(data['moved'])
    for co in (JY, JC_):
        want = data['orig'][co]['fy'] - (moved if co == JY else 0)
        if abs(fysum.get(co, 0) - want) > 0.02:
            out.append(f'{co} 司机费用合计: 新帐 {fysum.get(co, 0):.2f} 原表（减掉搬到资金台帐的） {want:.2f}')
    acc = {jc[f'{ZHc["name"]}{i}'].value: jc[f'{ZHc["now"]}{i}'].value for i in range(ZH0, ZH1 + 1) if jc[f'{ZHc["name"]}{i}'].value}
    want = {'建行3733': data['orig'][JY]['bal'].get('建行3733'), '微信（酒源）': data['orig'][JY]['bal'].get('微信'),
            '微信（锦程）': data['orig'][JC_]['bal'].get('微信'), '钟总代付': -3000, '前会计代付': -3000, '酒源公户（待确认）': 150000}
    for k, v in want.items():
        if abs((acc.get(k) or 0) - v) > 0.005:
            out.append(f'账户 {k}: 新帐 {acc.get(k)} 原表 {v}')
    errs = {}
    for sh, cmap, r1 in ((YS, YSc, YS1), (FY, FYc, FY1), (ZJ, ZJc, ZJ1)):
        n = sum(1 for r in range(R0, r1 + 1) if src[sh][f'{cmap["err"]}{r}'].value == 1)
        errs[sh] = n
    out.append(f'红字行数：{errs}')
    return out


def fill_report(wb):
    """运费结算单 opens with the selection her 酒源 file had (遵义优立, 2026-08-31～2026-09-30)"""
    ws = wb['运费结算单']
    ws['H2'] = '遵义优立商贸有限公司（苟江红樱子）'
    ws['B2'] = datetime.datetime(2026, 8, 31)
    ws['E2'] = datetime.datetime(2026, 9, 30)
