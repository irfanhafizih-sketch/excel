"""哪一栏慢：go <套> prof.py <录入本.xlsx> 表!格 表:栏键[,栏键…] …　一组一组换成数值，看改一格快了多少（库存计算表的键看 KU_COLS）"""
import sys, time
from ekit import *
from linktest import Office
p, cell, *G = sys.argv[1:]; sh, a = cell.split('!'); o = Office(trusted=())
try:
    d = o.open(p, False); c = d.Sheets.getByName(sh).getCellRangeByName(a)
    def t_():
        v = c.Value; t = time.time(); c.setValue(v + 1); d.calculate(); t = time.time() - t; c.setValue(v); d.calculate(); return round(t, 2)
    print('原来', t_(), t_(), flush=True)
    for g in G:
        s, ks = g.split(':'); ws = d.Sheets.getByName(s); cur = ws.createCursor(); cur.gotoEndOfUsedArea(False); n = cur.RangeAddress.EndRow
        for k in ks.split(','):
            i = KU_COLS.index(k) if s == KU else CI(C[s][k]) - 1; r = ws.getCellRangeByPosition(i, 4, i, n); r.setDataArray(r.getDataArray())
        d.calculate(); print('换掉', g, t_(), flush=True)
finally:
    o.close()
