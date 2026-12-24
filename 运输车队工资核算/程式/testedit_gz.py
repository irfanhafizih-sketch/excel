"""在 LibreOffice 里照使用者的做法改：插入复制的整行、删整行、复制最后一行往下扩展、跨年接着录、加单价；改完把表里的资料读回来，用独立模型对工资表。"""
import datetime as dt, os, sys, time
import lay_gz as Z
import data_gz as G
from openpyxl.utils import get_column_letter as L

HEADROW = {Z.S_TS: Z.T_HEAD, Z.S_YK: Z.Y_HEAD, Z.S_DJ: Z.D_BLANK}
LASTCOL = {Z.S_TS: Z.TS_END, Z.S_YK: Z.YK['只序'], Z.S_DJ: Z.DJ['键']}


def end(ws):                                               # 铺了公式的最后一行（A 栏是序号公式）
    a = ws.getCellRangeByPosition(0, 0, 0, 20000).getFormulaArray(); n = len(a)
    while n and not str(a[n - 1][0]).startswith('='): n -= 1
    return n


def used(ws, col, head):
    a = ws.getCellRangeByPosition(col - 1, 0, col - 1, 20000).getDataArray(); n = len(a)
    while n > head and a[n - 1][0] == '': n -= 1
    return n


def copy_row(ws, s, src, dst, n=1):
    a = ws.getCellRangeByPosition(0, src - 1, LASTCOL[s] - 1, src - 1).RangeAddress
    for k in range(n): ws.copyRange(ws.getCellByPosition(0, dst - 1 + k).CellAddress, a)


def put(ws, r, vals):
    for c, v in vals.items():
        if v in (None, ''): continue
        x = ws.getCellByPosition(c - 1, r - 1)
        if isinstance(v, dt.datetime): v = (v - dt.datetime(1899, 12, 30)).days
        x.setString(v) if isinstance(v, str) else x.setValue(v)


def ins(ws, s, r, vals):                                   # 复制最后一行空白整行 → 在 r 行插入复制的单元格
    e = end(ws); ws.Rows.insertByIndex(r - 1, 1); copy_row(ws, s, e + 1, r); put(ws, r, vals)


def add(ws, s, col, rows):                                 # 接着往下录，公式行不够就先扩展，留一行空白
    n = used(ws, col, HEADROW[s]); e = end(ws); need = n + len(rows) + 1 - e
    if need > 0: copy_row(ws, s, e, e + 1, need)
    for i, v in enumerate(rows): put(ws, n + 1 + i, v)


def tv(m, g, n, p, trips, **k):
    v = {Z.TS['月']: m, Z.TS['组']: g, Z.TS['名']: n, Z.TS['牌']: p}
    v.update({Z.TS_P0 + Z.PROJ.index(a): b for a, b in trips.items()}); v.update({Z.TS[a]: b for a, b in k.items()}); return v


def yv(d, n, p, l, u, u2=None, to=None):
    return {Z.YK['日期']: d, Z.YK['姓名']: n, Z.YK['牌']: p, Z.YK['升']: l, Z.YK['单价']: u, Z.YK['单价2']: u2, Z.YK['改归']: to}


def dv(m, who, way, p):
    v = {Z.DJ['月']: m, Z.DJ['对象']: who, Z.DJ['方式']: way}; v.update({Z.DJ_P0 + Z.PROJ.index(a): b for a, b in p.items()}); return v


def back(doc, alias):
    """把三张录入表现在的内容读回来"""
    def grid(s, n): ws = doc.Sheets.getByName(s); h = HEADROW[s]; return ws.getCellRangeByPosition(0, h, n - 1, max(h, end(ws) - 1)).getDataArray()
    d = dict(trips=[], cards=[], prices=[], alias=alias)
    for r in grid(Z.S_TS, Z.TS['备注']):
        if r[Z.TS['名'] - 1] == '': continue
        g = lambda k: r[Z.TS[k] - 1]
        d['trips'].append(dict(月=int(g('月')), 组=g('组'), 名=g('名'), 牌=g('牌'), 身份=g('身份'), p={p: r[Z.TS_P0 - 1 + j] for j, p in enumerate(Z.PROJ) if r[Z.TS_P0 - 1 + j] != ''}, **{k: g(k) or 0 for k in ('拼货', '高速', '其他加', '焊退', '预支', '其他扣')}, 不结=g('不结')))
    for r in grid(Z.S_YK, Z.YK['改归']):
        g = lambda k: r[Z.YK[k] - 1]
        if g('升') == '': continue
        d['cards'].append(dict(日期=dt.datetime(1899, 12, 30) + dt.timedelta(days=g('日期')), 姓名=g('姓名'), 牌=g('牌'), 升=g('升'), 单价=g('单价') or 0, 单价2=g('单价2') or None, 改归=g('改归')))
    for r in grid(Z.S_DJ, Z.DJ['备注'] - 1):
        if r[2] == '': continue
        d['prices'].append((int(r[1]), r[2], r[3] or '往返', {p: r[Z.DJ_P0 - 1 + j] for j, p in enumerate(Z.PROJ) if r[Z.DJ_P0 - 1 + j] != ''}))
    return d


def t_edit(U, tmp):
    import build_gz as B
    from lo import Office
    from test_gz import model, compare
    d = B.data(U); d['extra_month'] = None
    os.makedirs(tmp, exist_ok=True); p = os.path.join(tmp, 'edit.xlsx')
    Z.T_LAID = B.T_LAID = len(d['trips']) + 5; Z.Y_LAID = B.Y_LAID = len(d['cards']) + 5; Z.D_LAID = B.D_LAID = len(d['prices']) + 3
    wb = B.make(d); wb.save(p)
    o = Office(trusted=[tmp]); bad = 0
    try:
        doc = o.open(p); doc.calculateAll()
        ts, yk, dj, gz = (doc.Sheets.getByName(x) for x in (Z.S_TS, Z.S_YK, Z.S_DJ, Z.S_GZ))
        t = time.time(); ts.getCellByPosition(Z.TS_P0, Z.T0 + 2).setValue(3); print('改一格重算', round(time.time() - t, 2), '秒'); ts.getCellByPosition(Z.TS_P0, Z.T0 + 2).setString('')
        doc.enableAutomaticCalculation(False)
        # 趟数：第一行上面、中间、最后插；中间插的一行空着；删第一行、中间、两行一起
        ins(ts, Z.S_TS, Z.T0, tv(202609, G.G1, '新人甲', '皖B00001', {G.WS: 3, '高普': '2往返1单程'}, 拼货=60, 高速=12.5)); ins(ts, Z.S_TS, 40, tv(202609, G.G3, '许豪', '皖B99999', {G.WS: 1})); ins(ts, Z.S_TS, 60, {})
        ins(ts, Z.S_TS, 70, tv(202610, G.G2, '陶志宝', '皖B88888', {'成飞': 2})); ts.Rows.removeByIndex(Z.T0, 1); ts.Rows.removeByIndex(99, 2); ts.Rows.removeByIndex(end(ts) - 2, 1)
        # 单价：插一行个人价、删一行、接着录 11 月和明年 1 月（只录变了的车组）
        ins(dj, Z.S_DJ, Z.D0 + 5, dv(202609, '新人甲', '往返', {G.WS: 1111})); dj.Rows.removeByIndex(Z.D0 + 12, 1)
        add(dj, Z.S_DJ, 2, [dv(202611, G.G2, '往返', {'一体化': 1410, '成飞': 1360, '金美加返器具(没分地点)': 200}), dv(202611, G.G2, '单程', {'一体化': 700}), dv(202611, '许豪', '往返', {'成飞': 2000}), dv(202701, G.G3, '往返', {'一体化': 1950, '成飞': 1950}), dv(202701, '许豪', '往返', {}), dv(202701, '沪ED1150', '往返', {'成飞': 1600})])
        # 11 月、跨年 1 月：超过铺好的行数
        more = []
        for m in (202611, 202612, 202701):
            for i in range(25):
                g, n, pl = [(G.G2, '吴冬冬', '皖B69868'), (G.G3, '许豪', '皖B55768'), (G.G4, '李强', '沪ED1150'), (G.G5, '桂华', '皖B65795'), (G.G2, f'人{i}', f'皖C{i:05d}')][min(i, 4)]
                more.append(tv(m, g, n, pl, {'一体化': f'{i + 1}往返{i % 3 + 1}单程' if i % 4 == 0 else i + 1, '成飞': 2, **({G.JM: 5} if i % 5 == 0 else {})}, 拼货=60 * (i % 3), 焊退=500 if i % 7 == 0 else None, 不结='是' if i == 9 else None))
        add(ts, Z.S_TS, Z.TS['名'], more)
        ins(yk, Z.S_YK, Z.Y0, yv(dt.datetime(2026, 9, 1), '新人甲', '皖B00001', 100, 6.9)); ins(yk, Z.S_YK, 100, yv(dt.datetime(2026, 9, 2), '不认识的人', '皖B0', 10, 7)); ins(yk, Z.S_YK, 200, {}); yk.Rows.removeByIndex(Z.Y0 + 3, 2); yk.Rows.removeByIndex(400, 1)
        cards = [yv(dt.datetime(m // 100, m % 100, 5 + i % 20), *[('吴冬冬', '皖B69868'), ('许豪', '皖B55768'), ('李强', '皖X'), ('桂华', '皖B65795'), (f'人{i}', f'皖C{i:05d}')][min(i, 4)], 200 + i, 7.8, 7 if i == 1 else None) for m in (202611, 202612, 202701) for i in range(25)]
        add(yk, Z.S_YK, Z.YK['升'], cards)
        doc.calculateAll()
        d2 = back(doc, d['alias'])
        want, left, only = model(d2); print('改完', len(d2['trips']), '行趟数', len(d2['cards']), '行油卡', len(d2['prices']), '行单价；没对上的油卡', {k: round(v, 2) for k, v in left.items()})
        for m in (202609, 202610, 202611, 202612, 202701):
            gz.getCellRangeByName('C2').setValue(m); doc.calculateAll()
            a = gz.getCellRangeByPosition(0, Z.G0 - 1, 23, Z.G0 + Z.G_N - 2).getDataArray(); got = {}
            for r in a:
                if r[0] == '': break
                got[(m, r[1], r[2])] = dict(往返=r[4], 单程=r[5], 运费=r[6], 油费=r[10], 应发=r[14], 暂算=r[15], 状态=r[16], 缺=r[18])
            bad += compare(f'改完看 {m}', got, {k: v for k, v in want.items() if k[0] == m})
            hd = doc.Sheets.getByName(Z.S_HD); hz = doc.Sheets.getByName(Z.S_HZ)
            v = lambda ws, ref: ws.getCellRangeByName(ref).getValue()
            tot = sum(x['发'] for k, x in want.items() if k[0] == m and not x['缺'] and x['往返'] + x['单程'])
            assert abs(v(hz, 'J6') - tot) < 0.02 and abs(v(hd, 'D21')) < 1 and abs(v(hd, 'D20') - left[m]) < 0.02, (m, v(hz, 'J6'), tot, v(hd, 'D21'), v(hd, 'D20'))
        err = {s: doc.Sheets.getByName(s).queryContentCells(16).queryFormulaCells(4).Count for s in doc.Sheets.ElementNames}
        assert not any(err.values()), err
        for ws, s in ((ts, Z.S_TS), (yk, Z.S_YK), (dj, Z.S_DJ)): print(s, '公式铺到', end(ws), '行；', ws.getCellRangeByName('A3').getString()[:40])
        assert [doc.Sheets.getByName(Z.S_HD).getCellRangeByName(f'C{r}').getString() for r in (5, 6, 8)] == ['通过', '通过', '通过']
        assert doc.Sheets.getByName(Z.S_HD).getCellRangeByName('D7').getValue() == model.n                    # 不认识的人那一笔，跟删掉的人的油卡
        doc.close(True)
    finally:
        o.close()
    return bad
