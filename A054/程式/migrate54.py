"""Move the real data of the uploads into a freshly built A054 entry book:
《出纳日记账》三矿现金／六矿现金 → 资金流水，3矿物资／6矿物资 → 物资出库（整张原样粘贴），
原《嘉禾矿业财务》铜精矿出口／应收预付款 → 铜精矿批次、铜精矿化验，销售收入 → 黄金销售.
Uploaded workbooks are only read as data (openpyxl, values only)."""
import datetime
from openpyxl import load_workbook
from layout54 import *
from presets54 import OLD_CATS, INJURY_WORDS

D = datetime.datetime


def _cash_rows(path):
    wb = load_workbook(path, data_only=True)
    rows = []
    for sheet in ('三矿现金', '六矿现金'):
        ws = wb[sheet]
        for seq, r in enumerate(ws.iter_rows(min_row=4, values_only=True)):
            if not isinstance(r[1], D):
                continue
            rows.append((r[1], sheet, seq, r))
    rows.sort(key=lambda t: (t[0], t[1] != '三矿现金', t[2]))
    out = []
    for date, sheet, _seq, r in rows:
        _no, _d, acct, old, memo, inc, out_, *_rest = r
        memo = (memo or '').strip()
        cat, party, nt = None, None, None
        if old in (0, None, ''):
            if '投资款' in memo:
                cat, party = '股东投入', memo.split('投资款')[0] or None
            elif '借给矿上' in memo:
                cat, party = '借入款', '武总'
        else:
            cat = OLD_CATS.get(old, old)
            if cat != old:
                nt = f'原类别：{old}'
            if old == '医疗费用' and any(w in memo for w in INJURY_WORDS):
                cat, nt = '工伤费用', '原类别：医疗费用（摘要是工伤、意外，改记工伤费用）'
        out.append(dict(date=date.date(), acct=acct, inc=inc or None, out=out_ or None, cat=cat, party=party, memo=memo, note=nt))
    return out


def _material_sheets(path):
    wb = load_workbook(path, data_only=True)
    blocks = []
    for sheet in ('3矿物资', '6矿物资'):
        ws = wb[sheet]
        rows = [list(r[:16]) for r in ws.iter_rows(values_only=True)]
        while rows and all(v in (None, 0, '') for v in rows[-1]):
            rows.pop()
        blocks.append((sheet, rows))
    return blocks


def _old_fin(path):
    wb = load_workbook(path, data_only=True, read_only=True)
    assays = []
    for r in wb['铜精矿出口'].iter_rows(min_row=4, values_only=True):
        if isinstance(r[1], D) and r[2] in ('第一批', '第二批'):
            assays.append(r)
    gold = [r for r in wb['销售收入'].iter_rows(min_row=4, values_only=True) if isinstance(r[1], D)]
    adv = {r[2]: r for r in wb['应收预付款'].iter_rows(min_row=4, values_only=True) if r[2] in ('第1批', '第2批', '第3批')}
    return assays, gold, adv


def _money(v):
    return f'{v:,.2f}'.rstrip('0').rstrip('.') if v else ''


def fill_real(wb, journal_path, fin_path):
    """write the migrated rows into the entry workbook `wb` (built by entry54.build_entry)."""
    zj = wb[ZJ]
    rows = _cash_rows(journal_path)
    for i, d in enumerate(rows):
        r = R0 + i
        zj[f'{ZJc["date"]}{r}'] = d['date']
        zj[f'{ZJc["acct"]}{r}'] = d['acct']
        zj[f'{ZJc["inc"]}{r}'] = d['inc']
        zj[f'{ZJc["out"]}{r}'] = d['out']
        zj[f'{ZJc["cat"]}{r}'] = d['cat']
        zj[f'{ZJc["party"]}{r}'] = d['party']
        zj[f'{ZJc["memo"]}{r}'] = d['memo']
        zj[f'{ZJc["note"]}{r}'] = d['note']
    # -- materials: both sheets pasted as they are (title, header, 合计 rows included), one 批次 label per paste
    wz = wb[WZ]
    r = R0
    for sheet, rows_ in _material_sheets(journal_path):
        wz[f'{WZc["batch"]}{r}'] = f'{sheet} 2026-09'
        for row in rows_:
            for j, v in enumerate(row):
                if v is not None:
                    wz.cell(r, 1 + j, v)
            r += 1
    # -- copper batches and assays
    assays, gold, adv = _old_fin(fin_path)
    tp, th = wb[TP], wb[TH]
    batches = [
        dict(id='第1批', name='第一批', export=D(2026, 9, 22).date(), trucks=5, wet=115.69, adv=adv.get('第1批'),
             note='原《应收预付款》：出口金额（发票）＝当地计税货值；开票 2026-09-24。这一批已付的费用请在资金流水按实际付款账户记、「批次/单号」填第1批：'
                  '交税 73,810,003.27（2026-09-23）、出口许可申请费 265,500（2026-09-22）、达市检测费 440,000（2026-08-27，开账以前）、'
                  '多多马检测费 814,200（2026-08-26，开账以前）。85% 预付款收到时记「收货款」。'),
        dict(id='第2批', name='第二批', export=D(2026, 10, 7).date(), trucks=10, wet=235.23, adv=adv.get('第2批'),
             note='化验表 10 行照原表每车按 24 吨（共 240 吨）估预计货款（85%＝546,197.52 美元）；实际过磅 235.23 吨（23.23、23.6、23.24、23.74、23.17、'
                  '23.96、23.29、23.71、23.86、23.43）。请在资金流水记：交税 179,760,674.72（2026-10-07）、申请费 264,868（2026-10-07）、'
                  '多多马检测费 162,840（2026-09-28）。'),
        dict(id='第3批', name=None, export=None, trucks=10, wet=None, adv=adv.get('第3批'),
             note='原表只有车数和检测费：达市检测费 880,000、多多马检测费 1,628,400（2026-10-12）请在资金流水记（批次/单号填第3批）。'),
    ]
    th_row = R0
    for i, b in enumerate(batches):
        r = R0 + i
        put = lambda k, v: tp.__setitem__(f'{TPc[k]}{r}', v)
        put('id', b['id']); put('co', '嘉禾'); put('cust', '王润泽'); put('trucks', b['trucks']); put('note', b['note'])
        if b['export']:
            put('export', b['export'])
        if b['wet']:
            put('wet', b['wet'])
        a = b['adv']
        if a and a[10]:
            put('taxval', a[10])
        lines = [x for x in assays if x[2] == b['name']]
        if lines:
            first = lines[0]
            put('p_au', first[12]); put('p_ag', first[13]); put('p_cu', first[14])
            put('k_au', first[18]); put('k_ag', first[19]); put('k_cu', first[20])
        for x in lines:
            w = lambda k, v: th.__setitem__(f'{THc[k]}{th_row}', v)
            w('batch', b['id']); w('place', '当地1'); w('date', x[1].date()); w('sample', x[3])
            w('truck', ' / '.join(str(v) for v in x[26:29] if v)); w('wet', x[4]); w('water', x[5])
            w('cu', x[9]); w('au', x[7]); w('ag', x[8])
            if x[20] != first[20]:
                w('k_cu', x[20])
            if x[18] != first[18]:
                w('k_au', x[18])
            if x[19] != first[19]:
                w('k_ag', x[19])
            w('note', '原《铜精矿出口》出口前化验（当地1、用于预估）')
            th_row += 1
    # -- gold
    hj = wb[HJ]
    for i, g in enumerate(gold):
        r = R0 + i
        put = lambda k, v: hj.__setitem__(f'{HJc[k]}{r}', v)
        put('date', g[1].date()); put('co', '嘉禾'); put('mine', '一矿区' if g[2] == '一矿' else None); put('cust', g[3])
        put('weight', g[5]); put('purity', g[15]); put('price', g[6]); put('cur', 'USD'); put('amount', round(g[7], 2))
        put('note', f'原《销售收入》：{g[2]}，单价 {g[6]} 美元/克')
    return dict(journal=len(rows), batches=len(batches), assays=th_row - R0, gold=len(gold))
