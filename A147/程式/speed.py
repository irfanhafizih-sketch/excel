"""接近上限时改一格要等多久：python3 speed.py <暂存夹> build｜entry｜report（LibreOffice，要 uno）"""
import sys, time
from ekit import *


def data():
    """销售、采购、资金、手工发票、税局发票都接近上限，14 个月"""
    import demo
    d = demo.make(D(2026, 1, 1), 14, (23.5, 10.9, 14.6), 11); T = d['表']; lim = {XS: 5950, CG: 3950, ZJ: 5950}
    for k, n in lim.items():
        T[k] = T[k][:n]
    for sh, p in ((XP, '31'), (JP, '32')):
        T[sh] = [dict(q, 号=f'{p}{i:018d}') for i, q in enumerate((T[sh] * 60)[:1480])]
    N_ = [q[0] for q in demo.KHS if q[1]]; F = {q[0]: q[1] for q in demo.KHS}; day = lambda i: D(2026, 1, 3) + dt.timedelta(i * 400 // 2900)
    T[SJ] = demo.paste(demo.invoice_rows([(day(i), f'33{i:018d}', F[N_[i % len(N_)]], 1000.0 + i, 130.0, '正常', None) for i in range(2950)], 1)); return d


def full(doc):
    """每张表的值都读一遍，没算的也会被逼着算"""
    doc.calculate()
    for n in doc.Sheets.ElementNames:
        ws = doc.Sheets.getByName(n); cur = ws.createCursor(); cur.gotoEndOfUsedArea(False); a = cur.RangeAddress; ws.getCellRangeByPosition(0, 0, a.EndColumn, a.EndRow).getDataArray()


def tick(doc, t, sh, a, v, n=2):
    c = doc.Sheets.getByName(sh).getCellRangeByName(a); old = c.getFormula(); q = []
    for k in range(n):
        s = time.time(); c.setString(v) if isinstance(v, str) else c.setValue(v + k); full(doc); q.append(time.time() - s)
    s = time.time(); c.setFormula(old); full(doc); q.append(time.time() - s); print(f'  {t}：' + '、'.join(f'{x:.1f}' for x in q), '秒', flush=True)


W = os.path.abspath(sys.argv[1]) + '/'; what = sys.argv[2]
if what == 'build':
    import build
    from dat import write
    d = data(); print({k: len(v) for k, v in d['表'].items()}); build.build(W, lambda wb: write(wb, d), None, {k: len(v) + 30 for k, v in d['表'].items()}, None, W + 't'); sys.exit()
o = __import__('linktest').Office(trusted=(W,))
try:
    if what == 'entry':
        s = time.time(); e = o.open(W + ENTRY_FILE, False); print(f'录入本打开 {time.time() - s:.1f} 秒', flush=True); e.enableAutomaticCalculation(True); full(e); s = time.time(); full(e); print(f'  （光读一遍 {time.time() - s:.1f} 秒）')
        last = lambda sh: 4 + int(e.Sheets.getByName(LK).getCellRangeByName(f'B{5 + LEDGERS.index(sh)}').Value)
        for sh, k, v in ((XS, '数量', 333.0), (XS, '日期', 46400.0), (XS, '单位名', '明辉灯饰'), (CG, '单价', 7.7), (ZJ, '收入', 88.0), (ZJ, '客户', '明辉灯饰'), (XP, '合计', 99.0), (SJ, 'p10', 99.0)):
            tick(e, f'{sh} 改最后一行「{k}」', sh, f'{C[sh][k]}{last(sh)}', v, 1)
        for sh, k, v in ((XS, '数量', 333.0), (ZJ, '支出', 88.0), (KH, '期初', 88.0)):
            tick(e, f'{sh} 改第 10 行「{k}」', sh, f'{C[sh][k]}14', v, 1)
        ws = e.Sheets.getByName(XS); s = time.time(); copy_row(ws, end_row(ws, CI(C[XS]['有']) - 1), end_row(ws, CI(C[XS]['有']) - 1) + 1, 20); full(e); print(f'  销售明细 往下复制 20 行 {time.time() - s:.1f} 秒')
    else:
        s = time.time(); r = o.open(W + REPORT_FILE); print(f'报表本打开（更新链接） {time.time() - s:.1f} 秒', flush=True); s = time.time(); r.calculateAll(); print(f'  全部重算一次 {time.time() - s:.1f} 秒', flush=True); r.enableAutomaticCalculation(True); full(r); s = time.time(); full(r); print(f'  （光读一遍 {time.time() - s:.1f} 秒）')
        for t, sh, a, v in (('首页 换年度', HOME, 'C4', 2026.0), ('首页 换截止日期', HOME, 'C6', 46360.0), ('账户明细 换账户', ZH, 'B3', '工行'), ('客户对账单 换客户', DK, 'B3', '新锐电子'), ('汇报表 换日期', RB, 'B3', 46300.0), ('任意时间段 换日期', RY, 'B3', 46300.0), ('月度汇报表 换月份', YB, 'B20', 46300.0)):
            tick(r, t, sh, a, v, 1)
finally:
    o.close()
