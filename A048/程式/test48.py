"""Synthetic test of the A048 pair: fills the entry book with a small construction company's year (contracts, 产值确认, 购销
with stock, cash rows that use every default, pasted 电子税务局 invoices in both export formats, a 索赔扣款), recalculates the
merged copy in LibreOffice and checks the defaults, hints and reports against an independent Python model; two views
(全部 2026 年; 项目 P2挂靠 2026-02-01～03-31).
usage: test48.py <recalc.py> <输出资料夹> [--reuse] [--pair [--clean]]
--pair 产生假资料的两本（--clean 不放故意填错的行，就是 A048/示范/）"""
import datetime
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout48 import *
from presets48 import *
import build48
import mid48
from mid48 import SRc, CBc, KCc

D = datetime.datetime
CLEAN = '--clean' in sys.argv

# ------------------------------------------------------------------ data
UNITS_EXTRA = [('甲公司', '客户', '', '', '', '', '', ''), ('乙公司', '客户', '', '', '', '', '', ''),
               ('钢材公司', '供应商', '', '', '材料费', '', '', ''), ('劳务队', '供应商', '', '', '人工费', '', '', ''),
               ('某银行', '其他', '', '', '', '', '', '')]
UNIT_SET = {'员工A': {'dept': '工程部'}}
HT_ROWS = [dict(name='P1工地', cus='甲公司', sign=D(2026, 1, 2), amt=1090000),
           dict(name='P2挂靠', cus='乙公司', btype='工程施工', nature='挂靠', sign=D(2025, 11, 1), syear=2026, amt=545000, final=550000,
                mfee=0.05, wr=0.03, wm=24, acc=D(2026, 3, 31), mgr='员工B'),
           dict(name='P3销售', cus='乙公司', btype='材料销售', amt=113000),
           dict(name='P4停用', cus='丙公司', on='停用', amt=0)]
HT_ERR = [dict(name='P3销售', cus='乙公司', amt=1)]
QC_ROWS = [dict(type='资金账户', obj='兴业4486', amt=100000), dict(type='资金账户', obj='现金', amt=5000),
           dict(type='应收账款', obj='乙公司', proj='P2挂靠', amt=50000), dict(type='应付账款', obj='钢材公司', amt=20000),
           dict(type='存货', item='钢筋', qty=10, amt=40000)]
CZ_ROWS = [dict(date=D(2026, 1, 31), proj='P1工地', amt=300000, basis='1月计量单'),
           dict(date=D(2026, 2, 28), proj='P1工地', amt=200000, basis='2月计量单'),
           dict(date=D(2026, 3, 31), proj='P2挂靠', amt=550000, basis='结算')]
GX_ROWS = [dict(date=D(2026, 1, 10), proj='P1工地', unit='钢材公司', goods='钢筋', spec='Φ12', uom='吨', qty=20, price=4500),
           dict(date=D(2026, 1, 12), proj='P1工地', unit='钢材公司', goods='钢筋', uom='吨', qty=10, price=4200, dest='采购入库'),
           dict(date=D(2026, 1, 20), btype='库存调拨', proj='P1工地', goods='钢筋', uom='吨', qty=15),
           dict(date=D(2026, 2, 5), btype='服务/分包采购', proj='P2挂靠', unit='劳务队', goods='劳务分包', amt=100000),
           dict(date=D(2026, 2, 15), btype='材料销售', proj='P3销售', unit='乙公司', goods='钢筋', uom='吨', qty=3, price=5650),
           dict(date=D(2026, 3, 1), btype='退货', proj='P1工地', unit='钢材公司', goods='钢筋', uom='吨', qty=1, price=4200)]
GX_ERR = [dict(date=D(2026, 3, 25), btype='材料采购', proj='P9不存在', unit='钢材公司', goods='水泥', qty='abc', price=500)]
TAX_UNIT = '国家税务总局福州高新技术产业开发区税务局'
ZJ_ROWS = [dict(date=D(2026, 1, 5), unit='甲公司', memo='收工程款', inc=200000),
           dict(date=D(2026, 1, 8), acct='现金', unit='员工A', memo='报销打印费', out=500, l3='打印复印费'),
           dict(date=D(2026, 1, 9), unit='员工A', memo='项目招待', out=800, l3='业务招待费', proj='P1工地'),
           dict(date=D(2026, 1, 25), unit='钢材公司', memo='付钢筋款', out=50000),
           dict(date=D(2026, 1, 31), unit='福州住房公积金中心', memo='1月公积金', out=1200),
           dict(date=D(2026, 2, 1), unit=TAX_UNIT, memo='增值税', out=3000, l3='增值税'),
           dict(date=D(2026, 2, 2), unit=TAX_UNIT, memo='所得税', out=500, l3='企业所得税'),
           dict(date=D(2026, 2, 3), unit='某银行', memo='利息', inc=120, l3='利息收入'),
           dict(date=D(2026, 2, 4), unit='某银行', memo='手续费', out=30, l3='手续费'),
           dict(date=D(2026, 2, 10), unit='某银行', memo='贷款', inc=300000, biz='银行贷款'),
           dict(date=D(2026, 2, 20), unit='某银行', memo='还贷', out=100000, cat='非成本(往来/资金)', biz='还款'),
           dict(date=D(2026, 2, 25), unit='乙公司', memo='收工程款', inc=400000, proj='P2挂靠'),
           dict(date=D(2026, 3, 5), unit='乙公司', memo='保修金', out=2000, proj='P2挂靠', cat='非成本(往来/资金)', biz='保证金'),
           dict(date=D(2026, 3, 6), unit='劳务队', memo='付劳务费', out=60000, proj='P2挂靠'),
           dict(date=D(2025, 12, 20), unit='员工B', memo='开账前', out=1000, l3='办公用品'),
           dict(date=D(2026, 3, 10), acct='华夏5517', unit='员工C', memo='差旅', out=2500, l3='差旅交通费', proj='P1工地'),
           dict(date=D(2026, 3, 15), unit='XX', memo='设备维修', out=9000, l3='设备维修费', proj='公司运营成本')]
ZJ_ERR = [dict(date=D(2026, 3, 20), unit='某银行', memo='错：收支都填', inc=50, out=50),
          dict(date=D(2026, 3, 21), memo='错：没分类', out=100),
          dict(date=D(2026, 3, 22), unit='甲公司', memo='错：收入选了管理费用', inc=1000, biz='管理费用')]
SP_ROWS = [dict(date=D(2026, 3, 10), proj='P2挂靠', no='SP-01', type='索赔/罚款', amt=5000, state='已扣款')]
MX_HEADER = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '税收分类编码',
             '特定业务类型', '货物或应税劳务名称', '规格型号', '单位', '数量', '单价', '金额', '税率', '税额', '价税合计', '发票来源', '发票票种',
             '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']
ZP, PP = '数电发票（增值税专用发票）', '数电发票（普通发票）'


def basic(no, sell, buy, date, amt, tax, total, kind, status='正常'):
    v = {'数电发票号码': no, '销方名称': sell, '购买方名称': buy, '开票日期': date, '金额': amt, '税额': tax, '价税合计': total,
         '发票票种': kind, '发票状态': status, '是否正数发票': '是'}
    return [v.get(h) for h in FP_HEADER]


def detail(no, sell, buy, date, goods, amt, rate, tax, kind):
    v = {'数电发票号码': no, '销方名称': sell, '购买方名称': buy, '开票日期': date, '货物或应税劳务名称': goods, '金额': amt, '税率': rate,
         '税额': tax, '价税合计': round(amt + tax, 2), '发票票种': kind, '发票状态': '正常', '是否正数发票': '是'}
    return [v.get(h) for h in MX_HEADER]


XX_PASTE = [(FP_HEADER, None),
            (basic('2644000000001', '本公司', '甲公司', '2026-01-31 10:00:00', '275,229.36', 24770.64, 300000, ZP), None),
            (basic('2644000000002', '本公司', '乙公司', '2026-02-28', 500000, 45000, 545000, PP), 'P2挂靠'),
            (basic('2644000000003', '本公司', '甲公司', '2026-03-05', 1000, 90, 1090, ZP, '作废'), None),
            (basic('2644000000001', '本公司', '甲公司', '2026-01-31 10:00:00', '275,229.36', 24770.64, 300000, ZP), None),
            (MX_HEADER, None),
            (detail('2644000000004', '本公司', '江苏乙公司建设有限公司', '2026-02-15', '钢筋', 10000, 0.13, 1300, ZP), 'P3销售'),
            (detail('2644000000004', '本公司', '江苏乙公司建设有限公司', '2026-02-15', '运输', 5000, 0.13, 650, ZP), 'P3销售')]
JX_PASTE = [(FP_HEADER, None, None, None),
            (basic('2644000000101', '钢材公司', '本公司', '2026-01-10', 79646.02, 10353.98, 90000, ZP), 'P1工地', None, None),
            (basic('2644000000102', '劳务队', '本公司', '2026-02-05', 97087.38, 2912.62, 100000, PP), 'P2挂靠', None, None),
            (basic('2644000000103', '某某五金店', '本公司', '2026-03-02', 884.96, 115.04, 1000, ZP), None, '钢材公司', '否')]

VIEWS = {'a': dict(start=D(2026, 1, 1), end=D(2026, 12, 31), year=2026, proj='全部'),
         'b': dict(start=D(2026, 2, 1), end=D(2026, 3, 31), year=2026, proj='P2挂靠')}
VIEW = {}


def fill_entry(wb, clean=CLEAN):
    ws = wb[JC]
    names = [u[0] for u in UNITS]
    for i, u in enumerate(UNITS_EXTRA):
        r = DW0 + len(UNITS) + i
        for k, v in zip(['name', 'type', 'inv', 'proj', 'cat', 'l3', 'dept', 'note'], u):
            ws[f'{DWc[k]}{r}'] = v or None
    for n, d in UNIT_SET.items():
        r = DW0 + names.index(n)
        for k, v in d.items():
            ws[f'{DWc[k]}{r}'] = v
    put_rows(wb[HT], HTc, HT_ROWS + ([] if clean else HT_ERR))
    put_rows(wb[QC], QCc, QC_ROWS)
    put_rows(wb[CZ], CZc, CZ_ROWS)
    put_rows(wb[GX], GXc, GX_ROWS + ([] if clean else GX_ERR))
    put_rows(wb[ZJ], ZJc, ZJ_ROWS + ([] if clean else ZJ_ERR))
    put_rows(wb[SP], SPc, SP_ROWS)
    ws = wb[XX]
    for i, (vals, proj) in enumerate(XX_PASTE):
        r = R0 + i
        for j, v in enumerate(vals):
            if v is not None:
                ws.cell(r, 1 + j, v)
        if proj:
            ws[f'{XXc["proj"]}{r}'] = proj
    ws = wb[JX]
    for i, (vals, proj, pick, ded) in enumerate(JX_PASTE):
        r = R0 + i
        for j, v in enumerate(vals):
            if v is not None:
                ws.cell(r, 1 + j, v)
        if proj:
            ws[f'{JXc["proj"]}{r}'] = proj
        if pick:
            ws[f'{JXc["pick"]}{r}'] = pick
        if ded:
            ws[f'{JXc["ded"]}{r}'] = ded


def put_rows(ws, cmap, rows):
    for i, row in enumerate(rows):
        for k, v in row.items():
            ws[f'{cmap[k]}{R0 + i}'] = v


def fill_report(wb):
    ws = wb['首页']
    ws['C4'], ws['C5'], ws['C6'], ws['C7'] = VIEW['start'], VIEW['end'], VIEW['year'], VIEW['proj']


# ------------------------------------------------------------------ independent model
def r2(x):
    return float(f'{x + (1e-9 if x >= 0 else -1e-9):.2f}')


def model(clean=CLEAN):
    M = {}
    units = {u[0]: dict(zip(['name', 'type', 'inv', 'proj', 'cat', 'l3', 'dept', 'note'], u)) for u in UNITS + UNITS_EXTRA}
    for n, d in UNIT_SET.items():
        units[n].update(d)
    bt = {b[0]: dict(zip(['name', 'use', 'rate', 'rmode', 'ptype', 'dest', 'cat', 'l3', 'rev', 'note'], b)) for b in BTYPES}
    l3t = {t[0]: dict(zip(['name', 'proj', 'co', 'rep', 'biz', 'note'], t)) for t in LEVEL3}
    cct = {c[0]: c[1] for c in COST_CATS}
    bzt = {b[0]: dict(zip(['name', 'dir', 'link', 'cost', 'inv', 'note'], b)) for b in BIZ}
    # 合同台账 defaults
    hts = []
    for h in HT_ROWS + ([] if clean else HT_ERR):
        b = h.get('btype', SETTINGS['ht_bt'])
        hts.append(dict(name=h['name'], cus=h['cus'], btype=b, nature=h.get('nature', SETTINGS['nature']),
                        status=h.get('status', SETTINGS['status']), rate=bt[b]['rate'], rmode=bt[b]['rmode'], ptype=bt[b]['ptype'],
                        amt=h.get('amt', 0), final=h.get('final', 0), mfee=h.get('mfee', 0), wr=h.get('wr', 0),
                        syear=h.get('syear', h['acc'].year if 'acc' in h else None), on=h.get('on', '启用'), acc=h.get('acc'),
                        wm=h.get('wm')))
    M['ht'] = hts
    first = {}
    for h in hts:
        first.setdefault(h['name'], h)
    proj_list = [h['name'] for h in first.values() if h['on'] != '停用'] + LIST_VALUES['其他核算项目']
    M['proj_list'] = proj_list
    # 购销
    gxs = []
    for g in GX_ROWS + ([] if clean else GX_ERR):
        b = g.get('btype', SETTINGS['gx_bt'])
        t = bt[b]
        q, p = g.get('qty'), g.get('price')
        amt = g.get('amt', r2(q * p) if isinstance(q, (int, float)) and isinstance(p, (int, float)) else None)
        rate = t['rate']
        dest = g.get('dest', t['dest'])
        svc = dest == '' and t['dest'] == '' and t['rev'] == '' and '购销' in t['use']
        cost = '是' if dest in ('直送现场', '项目领用', '销售出库') or svc else '否'
        a = amt or 0
        ap = a if dest in ('采购入库', '直送现场') else (-a if dest == '不合格退回供应商' else (a if svc else 0))
        rev = t['rev'] or ('材料销售收入' if dest == '销售出库' else '')
        gxs.append(dict(g, btype=b, amt=amt, rate=rate, dest=dest, cat=g.get('cat', t['cat']), l3=g.get('l3', t['l3']), cost=cost,
                        ap=ap, rev=rev, net=r2(a / (1 + rate)) if amt is not None else None))
    # 库存收发 (her formula: average of in-period receipts up to the row)
    qc_qty = {q['item']: q.get('qty', 0) for q in QC_ROWS if q['type'] == '存货'}
    qc_amt = {q['item']: q['amt'] for q in QC_ROWS if q['type'] == '存货'}
    seen = []
    for g in gxs:
        d = g['dest']
        qty = g['qty'] if isinstance(g.get('qty'), (int, float)) else 0
        g['in_q'] = qty if d in ('采购入库', '项目退库', '盘盈') else 0
        g['out_q'] = qty if d in ('项目领用', '销售出库', '不合格退回供应商', '盘亏') else 0
        g['in_a'] = (g['amt'] or 0) if g['in_q'] else 0
        same = [x for x in seen if x['goods'] == g['goods']] + [g]
        sa, sq = sum(x['in_a'] for x in same), sum(x['in_q'] for x in same)
        avg = sa / sq if sq else 0
        g['out_a'] = r2(g['out_q'] * (avg if avg > 0 else (g.get('price') or 0))) if g['out_q'] else 0
        g['bal_q'] = qc_qty.get(g['goods'], 0) + sum(x['in_q'] - x['out_q'] for x in same)
        g['bal_a'] = r2(qc_amt.get(g['goods'], 0) + sum(x['in_a'] - x['out_a'] for x in same))
        g['cb'] = 0 if g['cost'] != '是' else (g['out_a'] if g['out_q'] > 0 else (g['amt'] or 0))
        seen.append(g)
    M['gx'] = gxs
    ap_units = {g['unit'] for g in gxs if g.get('unit') and g['ap'] != 0}
    # 资金流水 defaults
    zjs = []
    for z in ZJ_ROWS + ([] if clean else ZJ_ERR):
        u = units.get(z.get('unit'))
        isin = 'inc' in z and 'out' not in z
        proj = z.get('proj')
        if proj is None:
            proj = ''
            if u:
                proj = u['proj'] or ''
                if not proj:
                    cl = [h['name'] for h in hts if h['cus'] == u['name']]
                    proj = cl[0] if len(cl) == 1 else ''
        co = proj == '' or proj in LIST_VALUES['其他核算项目']
        l3 = z.get('l3', (u['l3'] if u else '') or '')
        t3 = l3t.get(l3)
        if 'cat' in z:
            cat = z['cat']
        elif t3:
            cat = t3['co'] if co and t3['co'] else t3['proj']
        elif u and u['cat']:
            cat = u['cat']
        else:
            cat = '非成本(往来/资金)' if isin else ''
        if 'biz' in z:
            biz = z['biz']
        elif t3 and t3['biz']:
            biz = t3['biz']
        elif isin:
            biz = SETTINGS['inc_biz']
        else:
            biz = cct.get(cat, '')
        b = bzt.get(biz)
        link = '' if not b else ('冲应付' if not isin and u and u['name'] in ap_units and b['cost'] == '是' else b['link'])
        cost = '否' if link == '冲应付' else (b['cost'] if b else '')
        inv = b['inv'] if b else ''
        dept = (u['dept'] if u and u['dept'] else SETTINGS['dept'])
        rep = (t3['rep'] or t3['name']) if t3 else ''
        zjs.append(dict(z, acct=z.get('acct', SETTINGS['acct']), proj=proj, l3=l3, cat=cat, biz=biz, link=link, cost=cost, inv=inv,
                        dept=dept, rep=rep, isin=isin, inc=z.get('inc', 0), out=z.get('out', 0)))
    open_bal = {q['obj']: q['amt'] for q in QC_ROWS if q['type'] == '资金账户'}
    run = dict(open_bal)
    for z in zjs:
        if z['date'] >= OPEN_DATE:
            run[z['acct']] = run.get(z['acct'], 0) + z['inc'] - z['out']
            z['bal'] = r2(run[z['acct']])
        else:
            z['bal'] = None
    M['zj'] = zjs
    M['units'] = units
    return M


# ------------------------------------------------------------------ checks
OK, BAD = [], []


def chk(label, got, want, tol=0.006):
    if isinstance(want, (int, float)) and not isinstance(want, bool):
        g = got if isinstance(got, (int, float)) else (0.0 if got in (None, '') else None)
        ok = g is not None and abs(g - want) <= tol
    elif isinstance(want, D):
        ok = isinstance(got, D) and got.date() == want.date()
    else:
        ok = (got if got is not None else '') == want
    (OK if ok else BAD).append(f'{label}: got {got!r} want {want!r}')


def in_period(d, lo, hi):
    return d is not None and lo <= d <= hi


def check_entry(v, M):
    C = ZJc
    ws = v[ZJ]
    for i, z in enumerate(M['zj']):
        r = R0 + i
        for k in ('acct', 'proj', 'l3', 'cat', 'dept', 'biz', 'cost', 'link', 'inv'):
            chk(f'资金流水{r} {k}', ws[f'{C[k]}{r}'].value, z[k])
        if z['bal'] is not None and z['acct'] in ('兴业4486', '现金', '华夏5517'):
            chk(f'资金流水{r} 余额', ws[f'{C["bal"]}{r}'].value, z['bal'])
        chk(f'资金流水{r} 报表明细', ws[f'{C["rep"]}{r}'].value or '', z['rep'])
    tips = {r: ws[f'{C["tip"]}{r}'].value for r in range(R0, R0 + len(M['zj']))}
    n = len(ZJ_ROWS)
    for i in range(n):
        r = R0 + i
        t = tips[r] or ''
        if ZJ_ROWS[i]['date'] < OPEN_DATE:
            chk(f'资金流水{r} 提示', t, '（开账日以前的流水：不算余额）')
        elif ZJ_ROWS[i].get('unit') == '某银行':
            chk(f'资金流水{r} 提示', t, '')
        else:
            chk(f'资金流水{r} 提示', t, '')
    if not CLEAN:
        chk('资金流水 错1', tips[R0 + n], '收入、支出只能填一个（分两行记）')
        chk('资金流水 错2', tips[R0 + n + 1], '成本分类没选（报表归不进去）')
        chk('资金流水 错3', (tips[R0 + n + 2] or '')[:12], '收入的业务性质要选工程款'[:12])
    # 合同台账 defaults
    ws = v[HT]
    for i, h in enumerate(M['ht']):
        r = R0 + i
        for k in ('btype', 'nature', 'status', 'rate', 'rmode', 'ptype', 'on'):
            chk(f'合同台账{r} {k}', ws[f'{HTc[k]}{r}'].value, h[k])
        chk(f'合同台账{r} 不含税', ws[f'{HTc["net"]}{r}'].value, r2(h['amt'] / (1 + h['rate'])))
    if not CLEAN:
        chk('合同台账 重复', ws[f'{HTc["tip"]}{R0 + len(HT_ROWS)}'].value, '项目名称重复（报表只认第一行）')
    chk('合同台账 P4 客户不在单位表', ws[f'{HTc["tip"]}{R0 + 3}'].value, '注意：客户/业主不在【基础资料】往来单位')
    jc = v[JC]
    got = [jc[f'{JHc["proj"]}{r}'].value for r in range(HP0, HP0 + len(M['proj_list']) + 1)]
    chk('项目下拉', got, M['proj_list'] + [None])
    # 购销
    ws = v[GX]
    for i, g in enumerate(M['gx']):
        r = R0 + i
        for k in ('btype', 'rate', 'dest', 'cat', 'cost'):
            chk(f'购销{r} {k}', ws[f'{GXc[k]}{r}'].value, g[k])
        chk(f'购销{r} l3', ws[f'{GXc["l3"]}{r}'].value or '', g['l3'] or '')
        if g['amt'] is not None:
            chk(f'购销{r} 含税金额', ws[f'{GXc["amt"]}{r}'].value, g['amt'])
            chk(f'购销{r} 不含税', ws[f'{GXc["net"]}{r}'].value, g['net'])
        chk(f'购销{r} 形成应付', ws[f'{GXc["ap"]}{r}'].value, g['ap'])
        chk(f'购销{r} 收入类别', ws[f'{GXc["rev"]}{r}'].value or '', g['rev'])
    for i in range(len(GX_ROWS)):
        chk(f'购销{R0 + i} 提示', ws[f'{GXc["tip"]}{R0 + i}'].value or '', '')
    if not CLEAN:
        chk('购销 错', ws[f'{GXc["tip"]}{R0 + len(GX_ROWS)}'].value, '项目不在【合同台账】')
    # 往来单位：有应付、唯一项目、应付表
    ws = v[JC]
    rows = {ws[f'{DWc["name"]}{r}'].value: r for r in range(DW0, DW1 + 1) if ws[f'{DWc["name"]}{r}'].value}
    chk('钢材公司 有应付', ws[f'{DWc["ap"]}{rows["钢材公司"]}'].value, 1)
    chk('劳务队 有应付', ws[f'{DWc["ap"]}{rows["劳务队"]}'].value, 1)
    chk('甲公司 项目预设', ws[f'{DWc["pdef"]}{rows["甲公司"]}'].value, 'P1工地')
    chk('乙公司 项目预设', ws[f'{DWc["pdef"]}{rows["乙公司"]}'].value or '', '')
    # 发票
    ws = v[XX]
    want = [(None, 0), ('P1工地', 1), ('P2挂靠', 1), ('P1工地', 0), ('P1工地', 0), (None, 0), ('P3销售', 1), ('P3销售', 1)]
    for i, (p, use) in enumerate(want):
        r = R0 + i
        chk(f'销项{r} 计入', ws[f'{XXc["use"]}{r}'].value, use)
        if p:
            chk(f'销项{r} 项目', ws[f'{XXc["proj"]}{r}'].value, p)
    chk('销项5 提示', ws[f'{XXc["tip"]}{R0 + 3}'].value, '（作废的票，不算）')
    chk('销项6 提示', ws[f'{XXc["tip"]}{R0 + 4}'].value, '（重复贴的，不算）')
    chk('销项5 价税合计', ws[f'{XXc["total"]}{R0 + 1}'].value, 300000)
    chk('销项5 不含税', ws[f'{XXc["amt_u"]}{R0 + 1}'].value, 275229.36)
    chk('销项5 日期', ws[f'{XXc["date_u"]}{R0 + 1}'].value, D(2026, 1, 31))
    chk('销项6 发票类型', ws[f'{XXc["kind_u"]}{R0 + 2}'].value, '增值税普通发票')
    chk('销项 明细行', ws[f'{XXc["total"]}{R0 + 7}'].value, 5650)
    ws = v[JX]
    for i, (party, ded, kind) in enumerate([('钢材公司', '是', '增值税专用发票'), ('劳务队', '否', '增值税普通发票'),
                                            ('钢材公司', '否', '增值税专用发票')]):
        r = R0 + 1 + i
        chk(f'进项{r} 对应供应商', ws[f'{JXc["party"]}{r}'].value, party)
        chk(f'进项{r} 认证', ws[f'{JXc["ded"]}{r}'].value, ded)
        chk(f'进项{r} 发票类型', ws[f'{JXc["kind_u"]}{r}'].value, kind)
    chk('进项 五金店提示', ws[f'{JXc["tip"]}{R0 + 3}'].value, '注意：没填项目（项目税负算不到这张票）')
    ws = v[SP]
    chk('索赔 对方单位', ws[f'{SPc["party"]}{R0}'].value, '乙公司')


def check_reports(v, M, view):
    lo, hi, yr, pf = VIEW['start'], VIEW['end'], VIEW['year'], VIEW['proj']
    allp = pf == '全部'
    pin = lambda p: allp or p == pf
    zjs = [z for z in M['zj']]
    gxs = M['gx']
    hts = M['ht']
    # CB rows (accrual cost) and SR rows (revenue)
    cb = [dict(date=g['date'], proj=g['proj'], cat=g['cat'], rep='', l3=g['l3'] or '', unit=g.get('unit', ''), cost=g['cb'],
               net=r2(g['cb'] / (1 + g['rate'])), ap=g['ap'], dept='') for g in gxs if isinstance(g.get('date'), D)]
    cb += [dict(date=z['date'], proj=z['proj'], cat=z['cat'], rep=z['rep'], l3=z['l3'], unit=z.get('unit', ''),
                cost=z['out'] if z['cost'] == '是' else 0, net=z['out'] if z['cost'] == '是' else 0, ap=0, dept=z['dept']) for z in zjs]
    sr = [dict(date=c['date'], proj=c['proj'], amt=c['amt']) for c in CZ_ROWS]
    sr += [dict(date=g['date'], proj=g['proj'], amt=g['amt']) for g in gxs if g['rev']]
    # 经营报表
    ws = v['经营报表']
    def mon(rows, m, key='cost', f=lambda x: True):
        a, b = D(yr, m, 1), (D(yr, m + 1, 1) if m < 12 else D(yr + 1, 1, 1))
        return r2(sum(x[key] for x in rows if a <= x['date'] < b and pin(x['proj']) and f(x)))
    cols = 'HIJKLMNOPQRS'
    for m in range(1, 13):
        c = cols[m - 1]
        chk(f'经营报表{view} 工程款{m}月', ws[f'{c}6'].value, mon(sr, m, 'amt'))
        chk(f'经营报表{view} 银行贷款{m}月', ws[f'{c}7'].value,
            mon([z for z in zjs if z['biz'] == '银行贷款'], m, 'inc'))
        for row, cat in ((14, '人工费'), (15, '材料费'), (18, '间接费用'), (36, '管理费用')):
            chk(f'经营报表{view} {cat}{m}月', ws[f'{c}{row}'].value, mon(cb, m, f=lambda x, cat=cat: x['cat'] == cat))
        chk(f'经营报表{view} 增值税{m}月', ws[f'{c}25'].value, mon(cb, m, f=lambda x: x['l3'] == '增值税'))
        chk(f'经营报表{view} 所得税{m}月', ws[f'{c}75'].value, mon(cb, m, f=lambda x: x['l3'] == CIT))
        for row, rep in ((40, '办公费'), (44, '差旅交通费'), (45, '业务招待费'), (48, '公积金'), (59, '设备维修费')):
            chk(f'经营报表{view} {rep}{m}月', ws[f'{c}{row}'].value, mon(cb, m, f=lambda x, rep=rep: x['rep'] == rep))
        chk(f'经营报表{view} 利息收入{m}月', ws[f'{c}66'].value,
            mon([z for z in zjs if z['rep'] == INTEREST], m, 'inc'))
        fin = mon(cb, m, f=lambda x: x['cat'] == '财务费用') - mon([z for z in zjs if z['rep'] == INTEREST], m, 'inc')
        chk(f'经营报表{view} 财务费用{m}月', ws[f'{c}65'].value, r2(fin))
    # 本月账号汇总（不按项目）
    ws = v['本月账号汇总']
    accs = [ws.cell(4, 5 + i).value for i in range(12)]
    for i, acc in enumerate(accs):
        if not acc:
            continue
        c = 'EFGHIJKLMNOP'[i]
        rows = [z for z in zjs if z['acct'] == acc and in_period(z['date'], lo, hi)]
        inc_cap = sum(z['inc'] for z in rows if z['biz'] in INC_BIZ) + sum(z['inc'] for z in rows if z['rep'] == INTEREST)
        out = lambda f: sum(z['out'] for z in rows if f(z))
        exp = (out(lambda z: z['cat'] in EXP_ROWS) + out(lambda z: z['cat'] == TAX_CAT and z['l3'] != CIT)
               + out(lambda z: z['l3'] == CIT) + out(lambda z: z['biz'] in OUT_BIZ))
        op = sum(q['amt'] for q in QC_ROWS if q['type'] == '资金账户' and q['obj'] == acc)
        flow = op + sum(z['inc'] - z['out'] for z in rows)
        chk(f'账号汇总{view} {acc} 期初', ws[f'{c}81'].value, op)
        chk(f'账号汇总{view} {acc} 收入合计', ws[f'{c}82'].value, r2(inc_cap - sum(z['inc'] for z in rows if z['rep'] == INTEREST)))
        chk(f'账号汇总{view} {acc} 账户余额', ws[f'{c}85'].value, r2(flow))
        chk(f'账号汇总{view} {acc} 差异', ws[f'{c}86'].value, r2(op + inc_cap - exp - flow))
    # 项目一览表、应收账款、挂靠项目、项目成本、项目税负（按合同台账行）
    xx = [(R0 + i, p) for i, (vals, p) in enumerate(XX_PASTE)]
    inv_rows = [dict(proj='P1工地', date=D(2026, 1, 31), amt=275229.36, tax=24770.64, total=300000),
                dict(proj='P2挂靠', date=D(2026, 2, 28), amt=500000, tax=45000, total=545000),
                dict(proj='P3销售', date=D(2026, 2, 15), amt=10000, tax=1300, total=11300),
                dict(proj='P3销售', date=D(2026, 2, 15), amt=5000, tax=650, total=5650)]
    jx_rows = [dict(proj='P1工地', party='钢材公司', date=D(2026, 1, 10), amt=79646.02, tax=10353.98, total=90000, zp=True, ded=True),
               dict(proj='P2挂靠', party='劳务队', date=D(2026, 2, 5), amt=97087.38, tax=2912.62, total=100000, zp=False, ded=False),
               dict(proj='', party='钢材公司', date=D(2026, 3, 2), amt=884.96, tax=115.04, total=1000, zp=True, ded=False)]
    yl, ys, gk, xc, sf = v['项目一览表'], v['应收账款'], v['挂靠项目'], v['项目成本'], v['项目税负']
    for i, h in enumerate(M['ht'][:len(HT_ROWS)]):
        r = 4 + i
        p = h['name']
        price = h['final'] if h['final'] > 0 else h['amt']
        inv = r2(sum(x['total'] for x in inv_rows if x['proj'] == p and x['date'] <= hi))
        ded_ = sum(s['amt'] for s in SP_ROWS if s['proj'] == p and s['date'] <= hi)
        rec = sum(z['inc'] for z in zjs if z['proj'] == p and z['biz'] == '工程款' and z['date'] <= hi)
        fee = r2(price * h['mfee'])
        tax = sum(z['out'] for z in zjs if z['proj'] == p and z['cat'] == '税金及附加' and z['date'] <= hi)
        chk(f'项目一览表{view} {p} 已开票', yl[f'K{r}'].value, inv)
        chk(f'项目一览表{view} {p} 甲方扣款', yl[f'L{r}'].value, ded_)
        chk(f'项目一览表{view} {p} 已收工程款', yl[f'N{r}'].value, rec)
        chk(f'项目一览表{view} {p} 管理费', yl[f'O{r}'].value, fee)
        chk(f'项目一览表{view} {p} 实收款', yl[f'Q{r}'].value, r2(rec - fee - tax))
        chk(f'项目一览表{view} {p} 项目总未付款', yl[f'S{r}'].value, r2(h['final'] - (rec - fee - tax)))
        chk(f'项目一览表{view} {p} 保修款', yl[f'X{r}'].value, r2(price * h['wr']))
        chk(f'项目一览表{view} {p} 验收时间', yl[f'W{r}'].value or '', h['acc'] or '')
        # 应收账款
        op = sum(q['amt'] for q in QC_ROWS if q['type'] == '应收账款' and q.get('proj') == p)
        pre = sum(s['amt'] for s in sr if s['proj'] == p and s['date'] < lo) - sum(s['amt'] for s in SP_ROWS if s['proj'] == p and s['date'] < lo)
        cur = sum(s['amt'] for s in sr if s['proj'] == p and lo <= s['date'] <= hi)
        fine = sum(s['amt'] for s in SP_ROWS if s['proj'] == p and lo <= s['date'] <= hi)
        r0 = sum(z['inc'] for z in zjs if z['proj'] == p and z['biz'] == '工程款' and z['date'] < lo)
        r1 = sum(z['inc'] for z in zjs if z['proj'] == p and z['biz'] == '工程款' and lo <= z['date'] <= hi)
        chk(f'应收账款{view} {p} 期初', ys[f'I{r}'].value, r2(op + pre))
        chk(f'应收账款{view} {p} 本期', ys[f'J{r}'].value, r2(cur))
        chk(f'应收账款{view} {p} 罚款', ys[f'K{r}'].value, fine)
        chk(f'应收账款{view} {p} 未收', ys[f'P{r}'].value, r2(op + pre + cur - fine - r0 - r1))
        # 挂靠项目
        if h['nature'] == '挂靠':
            o = sum(z['out'] for z in zjs if z['proj'] == p and z['link'] == '冲应付' and z['date'] <= hi)
            j = rec
            l_ = sum(s['amt'] for s in SP_ROWS if s['proj'] == p and s['type'] == '索赔/罚款' and s['date'] <= hi)
            m_ = sum(z['out'] for z in zjs if z['proj'] == p and z['rep'] == INTEREST and z['date'] <= hi)
            u = r2(h['final'] * h['mfee'])
            vv = r2(sum(c['cost'] for c in cb if c['proj'] == p and c['date'] <= hi))
            x = r2(sum(c['ap'] for c in cb if c['proj'] == p and c['date'] <= hi) - o)
            s_ = sum(z['out'] for z in zjs if z['proj'] == p and z['biz'] == '保证金' and z['date'] <= hi)
            chk(f'挂靠{view} {p} 付乙方', gk[f'O{r}'].value, o)
            chk(f'挂靠{view} {p} 罚款', gk[f'L{r}'].value, l_)
            chk(f'挂靠{view} {p} 未付乙方', gk[f'P{r}'].value, r2(j - l_ - m_ - o - u))
            chk(f'挂靠{view} {p} 保修款付款', gk[f'S{r}'].value, s_)
            chk(f'挂靠{view} {p} 已付项目支出', gk[f'V{r}'].value, vv)
            chk(f'挂靠{view} {p} 未付支出', gk[f'X{r}'].value, x)
            chk(f'挂靠{view} {p} 毛利', gk[f'Y{r}'].value, r2(u - vv - 0 - x))
        else:
            chk(f'挂靠{view} {p} 不列', gk[f'C{r}'].value or '', '')
        # 项目成本
        rr = 23 + i
        for col_, cat in (('N', '人工费'), ('O', '材料费'), ('R', '间接费用')):
            chk(f'项目成本{view} {p} {cat}', xc[f'{col_}{rr}'].value,
                r2(sum(c['cost'] for c in cb if c['proj'] == p and c['cat'] == cat and c['date'] <= hi)))
        # 项目税负
        L_ = r2(sum(x['amt'] for x in inv_rows if x['proj'] == p and x['date'] <= hi))
        O_ = r2(sum(x['tax'] for x in inv_rows if x['proj'] == p and x['date'] <= hi))
        M_ = r2(sum(x['amt'] for x in jx_rows if x['proj'] == p and x['zp'] and x['date'] <= hi))
        N_ = r2(sum(x['total'] for x in jx_rows if x['proj'] == p and not x['zp'] and x['date'] <= hi))
        P_ = r2(sum(x['tax'] for x in jx_rows if x['proj'] == p and x['zp'] and x['ded'] and x['date'] <= hi))
        Q_ = max(r2(O_ - P_), 0)
        chk(f'项目税负{view} {p} 不含税收入', sf[f'L{r}'].value, L_)
        chk(f'项目税负{view} {p} 专票成本', sf[f'M{r}'].value, M_)
        chk(f'项目税负{view} {p} 普票成本', sf[f'N{r}'].value, N_)
        chk(f'项目税负{view} {p} 进项税额', sf[f'P{r}'].value, P_)
        chk(f'项目税负{view} {p} 应交增值税', sf[f'Q{r}'].value, Q_)
        chk(f'项目税负{view} {p} 附加税', sf[f'R{r}'].value, r2(Q_ * SETTINGS['add']))
        chk(f'项目税负{view} {p} 印花税', sf[f'S{r}'].value, r2(price * SETTINGS['stamp']))
        chk(f'项目税负{view} {p} 所得税', sf[f'U{r}'].value, max(r2((L_ - M_ - N_) * SETTINGS['cit']), 0))
    # 应付账款
    ws = v['应付账款']
    names = {ws[f'B{r}'].value: r for r in range(4, 204) if ws[f'B{r}'].value}
    for unit in ('钢材公司', '劳务队'):
        r = names[unit]
        op = sum(q['amt'] for q in QC_ROWS if q['type'] == '应付账款' and q['obj'] == unit)
        pre = sum(c['ap'] for c in cb if c['unit'] == unit and c['date'] < lo)
        cur = sum(c['ap'] for c in cb if c['unit'] == unit and lo <= c['date'] <= hi)
        p0 = sum(z['out'] for z in zjs if z.get('unit') == unit and z['link'] == '冲应付' and z['date'] < lo)
        p1 = sum(z['out'] for z in zjs if z.get('unit') == unit and z['link'] == '冲应付' and lo <= z['date'] <= hi)
        jx = r2(sum(x['total'] for x in jx_rows if x['party'] == unit and x['date'] <= hi))
        chk(f'应付账款{view} {unit} 期初', ws[f'D{r}'].value, r2(op + pre))
        chk(f'应付账款{view} {unit} 本期', ws[f'E{r}'].value, r2(cur))
        chk(f'应付账款{view} {unit} 期初付款', ws[f'G{r}'].value, p0)
        chk(f'应付账款{view} {unit} 本期付款', ws[f'H{r}'].value, p1)
        chk(f'应付账款{view} {unit} 未付', ws[f'J{r}'].value, r2(op + pre + cur - p0 - p1))
        chk(f'应付账款{view} {unit} 累计进项', ws[f'N{r}'].value, jx)
        chk(f'应付账款{view} {unit} 未取票', ws[f'P{r}'].value, r2(op + pre + cur - jx))
    # 部门费用
    ws = v['部门费用']
    per = [c for c in cb if in_period(c['date'], lo, hi) and pin(c['proj'])]
    depts = {ws[f'B{r}'].value: r for r in range(7, 19) if ws[f'B{r}'].value}
    for d_, r in depts.items():
        chk(f'部门费用{view} {d_} 合计', ws[f'H{r}'].value, r2(sum(c['cost'] for c in per if c['dept'] == d_)))
        chk(f'部门费用{view} {d_} 管理费用', ws[f'D{r}'].value, r2(sum(c['cost'] for c in per if c['dept'] == d_ and c['cat'] == '管理费用')))
    chk(f'部门费用{view} 未填部门', ws['H19'].value, r2(sum(c['cost'] for c in per if c['dept'] not in depts)))
    chk(f'部门费用{view} 合计', ws['H20'].value, r2(sum(c['cost'] for c in per)))
    # 库存收发
    ws = v['库存收发']
    for i, g in enumerate(gxs):
        r = 4 + i
        if g.get('goods') == '钢筋':
            chk(f'库存{r} 出库金额', ws[f'{KCc["出库金额"]}{r}'].value, g['out_a'])
            chk(f'库存{r} 结存数量', ws[f'{KCc["结存数量"]}{r}'].value, g['bal_q'])
            chk(f'库存{r} 结存金额', ws[f'{KCc["结存金额"]}{r}'].value, g['bal_a'])
    # 本年现金流量表 期末余额 = 账户实际余额（全部账户）
    ws = v['本年现金流量表']
    op = sum(q['amt'] for q in QC_ROWS if q['type'] == '资金账户')
    for m in range(1, 13):
        a = D(yr, m + 1, 1) if m < 12 else D(yr + 1, 1, 1)
        want = op + sum(z['inc'] - z['out'] for z in zjs if D(yr, 1, 1) <= z['date'] < a)
        if CLEAN:
            chk(f'现金流量表{view} {m}月末', ws.cell(33, 3 + m).value, r2(want))
    # 利润表
    ws = v['利润表']
    jy = v['经营报表']
    chk(f'利润表{view} 挂靠费收入', ws['E7'].value,
        r2(sum(h['final'] * h['mfee'] for h in M['ht'][:len(HT_ROWS)] if h['nature'] == '挂靠' and h['syear'] == yr and pin(h['name']))))
    chk(f'利润表{view} 净利润', ws['E71'].value, r2((jy['D6'].value or 0) + (ws['E7'].value or 0) + (jy['D10'].value or 0)
                                                   + (jy['D12'].value or 0) - sum((jy[f'D{r}'].value or 0) for r in range(14, 24))
                                                   - (jy['D24'].value or 0) - (jy['D35'].value or 0) - (jy['D36'].value or 0)
                                                   - (jy['D65'].value or 0) - (jy['D73'].value or 0) - (jy['D75'].value or 0)))
    # 首页检查
    ws = v['首页']
    chk(f'首页{view} 资金流水红字', ws['C16'].value, 0 if CLEAN else 3)


def run(recalc, outdir, reuse=False):
    M = model()
    for view in ('a', 'b'):
        VIEW.clear()
        VIEW.update(VIEWS[view])
        path = os.path.join(outdir, f'_test_{view}.xlsx')
        if not reuse:
            info = build48.recalc_merged(path, recalc, fill_entry, fill_report)
            print(view, 'recalc:', {k: info.get(k) for k in ('status', 'total_errors')}, info.get('error_summary'))
            chk(f'{view} 公式错误', info.get('total_errors'), 0)
        v = load_workbook(path, data_only=True)
        if view == 'a':
            check_entry(v, M)
        check_reports(v, M, view)
    for b in BAD:
        print('BAD', b)
    print(f'{len(OK)}/{len(OK) + len(BAD)} ok')
    return not BAD


if __name__ == '__main__':
    recalc, outdir = sys.argv[1], sys.argv[2]
    os.makedirs(outdir, exist_ok=True)
    if '--pair' in sys.argv:
        VIEW.clear()
        VIEW.update(VIEWS['a'])
        build48.main(outdir, recalc, fill=fill_entry, fill_report=fill_report)
    else:
        sys.exit(0 if run(recalc, outdir, '--reuse' in sys.argv) else 1)
