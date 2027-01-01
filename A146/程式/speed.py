"""接近上限时改一格要等多久：python3 speed.py <放两本的夹>（LibreOffice，要 uno）"""
import sys, time
from ekit import *
W = os.path.abspath(sys.argv[1]) + '/'; o = __import__('linktest').Office(trusted=(W,))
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
try:
    if 'report' not in sys.argv:
        s = time.time(); e = o.open(W + ENTRY_FILE, False); print(f'录入本打开 {time.time() - s:.1f} 秒', flush=True); e.enableAutomaticCalculation(True)
        L = lambda sh: 4 + int(e.Sheets.getByName(LK).getCellRangeByName(f'B{5 + LEDGERS.index(sh)}').Value)
        for sh, k, v in ((WX, 'p13', 333.0), (WX, '师傅', '李师傅'), (CG, 'p8', 77.0), (CG, 'p3', '刹车片'), (ZJ, '收入', 88.0), (FY, '金额', 99.0), (GZ, '补贴', 10.0), (DZ, '进名', '后刹车鼓')):
            tick(e, f'{sh} 改最后一行「{k}」', sh, f'{C[sh][k]}{L(sh)}', v)
        tick(e, '维修单 改第 10 行「p13」', WX, f'{C[WX]["p13"]}14', 333.0); tick(e, '采购明细 改第 10 行「p3」', CG, f'{C[CG]["p3"]}14', '刹车片'); ws = e.Sheets.getByName(WX); s = time.time(); copy_row(ws, end_row(ws, CI(C[WX]['有']) - 1), end_row(ws, CI(C[WX]['有']) - 1) + 1, 60); e.calculate(); print(f'  维修单 往下复制 60 行 {time.time() - s:.1f} 秒'); s = time.time(); ws.Rows.insertByIndex(200, 1); copy_row(ws, 300, 201); e.calculate(); print(f'  维修单 中间插一行 {time.time() - s:.1f} 秒'); e.close(True)
    if 'entry' not in sys.argv:
        s = time.time(); r = o.open(W + REPORT_FILE); print(f'报表本打开（更新链接） {time.time() - s:.1f} 秒', flush=True); s = time.time(); r.calculateAll(); print(f'  全部重算一次 {time.time() - s:.1f} 秒'); r.enableAutomaticCalculation(True); s = time.time(); full(r); print(f'  （光是读一遍 {time.time() - s:.1f} 秒，下面的秒数都包含这个）')
        tick(r, '首页 换月份', '首页', 'C5', 3.0); tick(r, '利润表 换公司', '利润表', 'B3', '公司', 1); tick(r, '经营分析 换公司', '经营分析', 'B3', '公司', 1); tick(r, '经营分析 排名换期间', '经营分析', 'B63', '本年累计', 1); tick(r, '工单毛利 换期间', '工单毛利', 'D3', '本年累计', 1); tick(r, '对账单 换单位', '对账单', 'E3', '物流B公司', 1); tick(r, '账户明细 换账户', '账户明细', 'B3', '公司-公户1', 1); tick(r, '配件核对 换公司', '配件核对', 'B3', '公司', 1); tick(r, '记账凭证 换公司', '记账凭证', 'B3', '个体户', 1); r.close(True)
finally:
    o.close()
