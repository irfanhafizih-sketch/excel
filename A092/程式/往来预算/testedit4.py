"""真的两个文件、真的插行删行：在 LibreOffice 里照使用者的做法改录入本（插入复制的空白整行、删整行、复制最后一行往下扩展、
跨年接着录、录到超过报表上限），存档，再单独打开第 4 本更新链接；结果跟「照最后的资料重新做一套」的合并验算逐格比。
usage: python3 testedit4.py <用户的 A092-1> <暂存资料夹>（要用有 uno 的 python3，不能加 -I）"""
import datetime as dt
import os
import re
import shutil
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import demo4
from build4 import ENTRY_FILE, REPORT_FILE, VIEWS, build, merged, together
from lay4 import *

LAID = {DA: 80, AR: 120, AP: 160, FY: 220, LN: 20, JH: 50}
CAPS = {**LAID, 'zj': 200, 'pj': 100}
CAPS2 = {**CAPS, AR: 180, FY: 320}
D = dt.datetime
SHEETS = [ZJ, PJ, DA, AR, AP, FY, LN, JH]
HAS = {ZJ: 'B', PJ: 'B'}                                   # 有没有资料看这一栏


def inputs(ws):
    """要填的栏：第 5 行以下空白行里不是公式的栏"""
    r = ws.max_row
    while ws.cell(r, 1).value is None:
        r -= 1
    first = next(i for i in range(1, ws.max_column + 1) if str(ws.cell(4, i).value or '').strip())
    return [i for i in range(first, ws.max_column + 1) if ws.cell(4, i).value and not str(ws.cell(r, i).value or '').startswith('=')], r


def rows_of(ws):
    cols, last = inputs(ws)
    out = [{i: ws.cell(r, i).value for i in cols} for r in range(5, last + 1)]
    while out and all(v is None for v in out[-1].values()):
        out.pop()
    return cols, last, out


def col_ix(s, key):
    from openpyxl.utils import column_index_from_string as X
    return X(COL[s][key])


def ops_for(s, rows, big):
    """回传动作：('ins', 位置, 行数, [资料])、('del', 位置)、('add', [资料])；位置＝当时的第几行（0 起）"""
    def like(k, **kw):
        x = dict(rows[k])
        for a, v in kw.items():
            x[col_ix(s, a) if s in COL and a in COL[s] else ' ABCDEFGHIJKLMNOPQRSTUVWXYZ'.index(a)] = v
        return x
    if s == ZJ:
        a = next(i for i, x in enumerate(rows) if x.get(10) and x.get(7))             # 有客户的收款
        b = next(i for i, x in enumerate(rows) if x.get(11) and x.get(8))             # 有供应商的付款
        return [('ins', 6, 2, [like(a, B=D(2026, 1, 9), G=1234.56, L=202601), None]), ('ins', 0, 1, [like(b, B=D(2026, 1, 2), H=88.8)]), ('del', 9), ('del', 0),
                ('add', [like(a, B=D(2026, 6, 30), G=3000), like(b, B=D(2026, 12, 31), H=4567.89), like(a, B=D(2027, 1, 5), G=5000.01), like(b, B=D(2027, 1, 6), H=700),
                         like(b, B=D(2027, 1, 20), H=1)])]
    if s == PJ:
        return [('ins', 3, 1, [like(2, K=5000.5)]), ('ins', 5, 1, [None]), ('del', 1), ('add', [like(0, D=D(2026, 12, 20), I=D(2027, 3, 20), K=6000), like(4, D=D(2027, 1, 3), I=D(2027, 6, 3), K=7000)])]
    if s == DA:                                            # 档案中间插、删：编号都要跟着变
        return [('ins', 3, 2, [like(0, nm='新客户A', days=45), None]), ('del', 8), ('add', [like(-1, nm='新供应商B', days=10), like(1, nm='新客户C', bu='LED')])]
    if s == AR:
        nm = [like(k, tb=202612, hm=m, amt=v, due=d, exp=None, dh=f'X{k}{m}') for k, m, v, d in ((0, 202611, 900.1, 202612), (2, 202612, 800.2, D(2027, 1, 20)), (4, 202612, 700.3, None), (6, 202701, 600.4, 202702))]
        nm += [like(1, lx='预估', tb=202701, hm=202701 + j, amt=5000 + j, due=202702 + j, exp=None, dh=None) for j in range(3)]
        more = [like(j % 60, tb=202701, hm=202612, amt=100 + j, due=202701 + j % 3, exp=None, dh=f'Y{j}') for j in range(30)]
        extra = [like(j % 60, tb=202701, hm=202701, amt=200 + j, due=202702, exp=None, dh=f'Z{j}') for j in range(30)] if big else []
        return [('ins', 10, 3, [like(9, amt=321.09, dh='插1'), None, like(12, amt=-50, dh='插2')]), ('del', 0), ('del', 20), ('add', nm + more + extra)]
    if s == AP:
        nm = [like(k, tb=202612, hm=m, amt=v, due=d, exp=None, dh=f'P{k}{m}') for k, m, v, d in ((0, 202611, 910, 202612), (1, 202612, 820.5, 202701), (3, 202612, 730, D(2027, 1, 15)), (5, 202701, 640, 202703))]
        return [('ins', 5, 1, [like(4, amt=99.99, exp=None, dh='插3')]), ('ins', 0, 2, [None, like(1, amt=10.01, dh='插4')]), ('del', 7), ('add', nm)]
    if s == FY:
        nm = [like(j, tb=202612 if j % 2 else 202701, qj=202701 + j % 4, amt=1000 + j, pay=None) for j in range(70)]                  # 超过铺好的行数
        return [('ins', 30, 2, [like(29, amt=777), None]), ('del', 40), ('del', 0), ('add', nm)]
    if s == LN:                                            # 贷款台账中间插一笔、删一笔：流水、计划要跟着编号走
        return [('ins', 1, 1, [like(0, bh='DK009', amt=300000, bal=300000, d0=D(2026, 1, 1), d1=D(2027, 6, 30))]), ('del', 4), ('add', [like(0, bh='DK010', amt=90000, bal=None, d0=D(2026, 12, 5), d1=D(2027, 12, 5))])]
    if s == JH:
        return [('ins', 2, 1, [None]), ('del', 5), ('add', [like(0, bh='DK002', rq=D(2028, 6, 20), bj=1000)])]


def apply(rows, ops):
    """资料层面照做一遍"""
    rows = [dict(x) for x in rows]
    for o in ops:
        if o[0] == 'ins':
            rows[o[1]:o[1]] = [dict(x) if x else {} for x in o[3]]
        elif o[0] == 'del':
            del rows[o[1]]
        else:
            rows += [dict(x) for x in o[1]]
    return rows


def all_ops(wb, big):
    res = {}
    for s in SHEETS:
        cols, last, rows = rows_of(wb[s])
        res[s] = (cols, last, rows, ops_for(s, rows, big))
    return res


def fill_after(big):
    def f(wb):
        fill0(wb)
        for s, (cols, last, rows, ops) in all_ops(wb, big).items():
            ws = wb[s]
            new = apply(rows, ops)
            for i in range(last - 4):
                x = new[i] if i < len(new) else {}
                for c_ in cols:
                    if x.get(c_) is not None or ws.cell(5 + i, c_).value is not None:
                        ws.cell(5 + i, c_).value = x.get(c_)
            assert len(new) <= last - 4, (s, len(new), last)
        if big:
            wb[SM][f'B{cap_row(wb, AR)}'].value = CAPS2[AR]
    return f


def cap_row(wb, s):
    return int(re.search(r'\$B\$(\d+)', wb[LK][f'E{LK_ROW[s]}'].value).group(1))


# 重新做一套时要铺多一点行，动作里扩展出来的才放得下
LAID2 = {**LAID, AR: 220, FY: 320}


def clean(src, path, big):
    i = merged(src, path, fill_after(big), pick, LAID2, CAPS2 if big else {**CAPS, FY: 320})
    assert i.get('status') == 'success', i


def fill0(wb):                                             # 录入本的上限写成测试用的小上限
    demo4.fill(wb)
    wb[SM][f'B{cap_row(wb, AR)}'].value = CAPS[AR]


def pick(wb):
    demo4.pick(wb)
    wb['首页']['C5'].value = 202701


# ---------- LibreOffice ----------
def serial(v):
    return (v - dt.datetime(1899, 12, 30)).days if isinstance(v, dt.datetime) else v


def put(ws, r, vals):
    for c_, v in vals.items():
        x = ws.getCellByPosition(c_ - 1, r - 1)
        if v is None:
            x.setString('')
        elif isinstance(v, str):
            x.setString(v)
        else:
            x.setValue(serial(v))


def used_last(ws, c_=0):
    cur = ws.createCursor(); cur.gotoEndOfUsedArea(False)
    n = cur.RangeAddress.EndRow
    a = ws.getCellRangeByPosition(c_, 0, c_, n).getFormulaArray()
    while n and not a[n][0]:
        n -= 1
    return n + 1


def copy_row(ws, src, dst, n=1):
    """复制整行 src（1 起）到 dst 起 n 行"""
    a = ws.getCellRangeByPosition(0, src - 1, 60, src - 1).RangeAddress
    for k in range(n):
        ws.copyRange(ws.getCellByPosition(0, dst - 1 + k).CellAddress, a)


def act(doc, plan):
    for s, (cols, last, rows, ops) in plan.items():
        ws = doc.Sheets.getByName(s)
        n = len(rows)
        for o in ops:
            end = used_last(ws)                            # 铺了公式的最后一行（空白行）
            if o[0] == 'ins':
                ws.Rows.insertByIndex(4 + o[1], o[2])      # 复制最后一行空白整行 → 插入复制的单元格
                copy_row(ws, end + o[2], 5 + o[1], o[2])
                for k, x in enumerate(o[3]):
                    if x:
                        put(ws, 5 + o[1] + k, {a: v for a, v in x.items() if v is not None})
                n += o[2]
            elif o[0] == 'del':
                ws.Rows.removeByIndex(4 + o[1], 1); n -= 1
            else:
                need = 4 + n + len(o[1]) + 1 - end         # 留一行空白
                if need > 0:
                    copy_row(ws, end, end + 1, need)
                for x in o[1]:
                    n += 1
                    put(ws, 4 + n, {a: v for a, v in x.items() if v is not None})
    doc.calculateAll()


def area(doc, s, last=None):
    ws = doc.Sheets.getByName(s)
    cur = ws.createCursor(); cur.gotoEndOfUsedArea(False)
    e = cur.RangeAddress
    return ws.getCellRangeByPosition(0, 0, e.EndColumn, min(e.EndRow, last - 1) if last else e.EndRow)


def same(a, b):
    a, b = ('' if v is None else v for v in (a, b))
    if isinstance(a, float) and isinstance(b, float):
        return abs(a - b) < 0.005
    if '' in (a, b) and 0.0 in (a, b):
        return True
    return a == b


def diff(d1, d2, names, last=None, skip=()):
    bad, n = [], 0
    for s in names:
        A, B = area(d1, s, last), area(d2, s, last)
        x, y = A.getDataArray(), B.getDataArray()
        for r in range(max(len(x), len(y))):
            p, q = (x[r] if r < len(x) else ()), (y[r] if r < len(y) else ())
            for c_ in range(max(len(p), len(q))):
                u, v = (p[c_] if c_ < len(p) else ''), (q[c_] if c_ < len(q) else '')
                if u == '' and v == '':
                    continue
                n += 1
                if not same(u, v) and (s, r + 1, c_ + 1) not in skip and (s, None, c_ + 1) not in skip:
                    bad.append((s, r + 1, c_ + 1, u, v))
        err = A.queryFormulaCells(4).Count
        if err:
            bad.append((s, '错误值', err))
    return bad, n


def settle(o, doc):
    from linktest import refresh
    prev = None
    for k in range(8):
        refresh(o, doc)
        cur = tuple(area(doc, s).getDataArray() for s in VIEWS)
        if cur == prev and k >= 2:
            return
        prev = cur


def save(doc, path):
    import uno
    from linktest import _pv
    doc.storeToURL(uno.systemPathToFileUrl(os.path.abspath(path)), (_pv('FilterName', 'Calc MS Excel 2007 XML'),))


def view(docs, m):
    for d in docs:
        d.Sheets.getByName('首页').getCellRangeByName('C5').setValue(m)
        d.calculateAll()


class Say:
    bad = 0

    def __call__(self, t, ok, more=''):
        print('✓' if ok else '✗', t, more if not ok or isinstance(more, str) and more.startswith('（') else '', flush=True)
        Say.bad += not ok


def main(src, tmp):
    t0 = time.time()
    shutil.rmtree(tmp, ignore_errors=True)
    os.makedirs(tmp)
    src = os.path.abspath(src)
    pair = tmp + '/pair'
    jobs = [(build, src, pair, fill0, demo4.pick, LAID, CAPS, tmp + '/pt'), (clean, src, tmp + '/c1.xlsx', False), (clean, src, tmp + '/c2.xlsx', True)]
    together(*jobs)
    print('三套做好', round(time.time() - t0), '秒', flush=True)
    together((part1, tmp), (part2, tmp))
    print('全部对；', round(time.time() - t0), '秒')


def start(tmp, name):
    from linktest import Office
    pair, W = tmp + '/pair', f'{tmp}/{name}/'               # 换一个资料夹（含空格、中文）
    os.makedirs(W)
    for f in (ENTRY_FILE, REPORT_FILE):
        shutil.copy(f'{pair}/{f}', W + f)
    from openpyxl import load_workbook
    return Say(), pair, W, load_workbook(W + ENTRY_FILE), Office(trusted=(W,))


def home(d):
    return {x[9]: (x[10], x[11]) for x in d.Sheets.getByName('首页').getCellRangeByName('A1:L45').getDataArray() if x[9]}


def part1(tmp):
    L = home
    say, pair, W, base, o = start(tmp, '搬过来 的文件夹')
    plan1 = all_ops(base, False)
    try:
        # 1. 换文件夹、两个文件分开开：跟合并验算一样
        m = o.open(pair + '/../pt/_merged.xlsx', False)
        r = o.open(W + REPORT_FILE); settle(o, r)
        b, n = diff(r, m, VIEWS); say(f'搬到别的文件夹，单独打开第 4 本更新链接：{n} 格跟合并验算一样', not b, b[:6]); m.close(True); r.close(True)

        # 2. 录入本插行、删行、扩展、跨年
        e = o.open(W + ENTRY_FILE, False); act(e, plan1)
        c1 = o.open(tmp + '/c1.xlsx', False)
        last = {s: 4 + len(apply(v[2], v[3])) for s, v in plan1.items()}
        for s in SHEETS:
            b, n = diff(e, c1, [s], last[s], {(s, 3, k) for k in range(1, 60)}); say(f'【{s}】插行、删行、复制扩展以后，每一格（含隐藏栏）跟重新录的一样：{n} 格', not b, b[:6])
        a = e.Sheets.getByName(AR).getCellRangeByPosition(0, 4, 0, last[AR] - 1).getDataArray()
        say('应收登记序号从 1 接着编', [x[0] for x in a if x[0] != ''] == [float(i) for i in range(1, sum(x[0] != '' for x in a) + 1)], a[:5])
        save(e, W + ENTRY_FILE); e.close(True)
        r = o.open(W + REPORT_FILE)
        settle(o, r)                                       # 费用录了 230 多行，取数表 220 行：先看提醒，再照说明扩充
        h = L(r)
        k = next(x for x in h if x.startswith('费用预算　')); say('费用超过取数上限：首页提醒', h[k][0] < 0 and '超过上限' in h[k][1] and h['取数漏行（行）'][0] > 0, (k, h[k], h['取数漏行（行）']))
        ws = r.Sheets.getByName('取_费用'); end = used_last(ws); copy_row(ws, end, end + 1, 100)
        settle(o, r)
        for month in (202701, 202601, 202612):
            view((r, c1), month)
            b, n = diff(r, c1, VIEWS); say(f'看 {month}：扩充以后第 4 本 {n} 格跟重新做的一样', not b, b[:8])
        h = L(r); say('扩充以后首页：漏行 0、勾稽差额 0', all(h[x][0] == 0 for x in ('取数漏行（行）', '资金勾稽差额', '应收勾稽差额', '应付勾稽差额')), h)
        c1.close(True)

        # 3. 两本同时开着插行（Excel 会让取数表错位）：提醒、照说明修好
        view((r,), 202701)
        ws = r.Sheets.getByName('取_应收'); end = used_last(ws)
        good = {s: area(r, s).getDataArray() for s in VIEWS}
        cur = area(r, '取_应收').RangeAddress
        rg = ws.getCellRangeByPosition(0, 9, cur.EndColumn, end - 1)
        rg.setFormulaArray(tuple(tuple(re.sub(r"(应收登记'?\.\$?[A-Z]+\$?)(\d+)", lambda z: z.group(1) + str(int(z.group(2)) + 1), x) if '应收登记' in x else x for x in row) for row in rg.getFormulaArray()))
        r.calculateAll(); h = L(r); say('取数表错位一行：首页「取数漏行」提醒', h['取数漏行（行）'][0] == 1, h['取数漏行（行）'])
        a = ws.getCellRangeByPosition(0, 4, cur.EndColumn, 4).RangeAddress
        for q in range(6, end + 1):
            ws.copyRange(ws.getCellByPosition(0, q - 1).CellAddress, a)
        r.calculateAll()
        say('第 5 行整行往下盖：恢复原样', all(area(r, s).getDataArray() == good[s] for s in VIEWS) and L(r)['取数漏行（行）'][0] == 0)
        r.close(True)
    finally:
        o.close()
    sys.exit(1 if Say.bad else 0)


def part2(tmp):
    """录到超过报表上限：提醒；照说明扩充以后跟重新做的一样"""
    L = home
    say, pair, W, base, o = start(tmp, '另一台电脑')
    plan2, ar_cap = all_ops(base, True), cap_row(base, AR)
    try:
        e = o.open(W + ENTRY_FILE, False); act(e, plan2)
        t = ' '.join(str(x) for x in e.Sheets.getByName(AR).getCellRangeByName('A3:V3').getDataArray()[0]); say('录入本第 3 行提醒超限', '超限' in t, t)
        save(e, W + ENTRY_FILE)
        r = o.open(W + REPORT_FILE); settle(o, r); h = L(r)
        k = next(x for x in h if x.startswith('应收登记　')); say('首页提醒应收登记超过上限', h[k][0] < 0 and '超过上限' in h[k][1], (k, h[k]))
        e.Sheets.getByName(SM).getCellRangeByName(f'B{ar_cap}').setValue(CAPS2[AR]); e.calculateAll(); save(e, W + ENTRY_FILE)
        t = ' '.join(str(x) for x in e.Sheets.getByName(AR).getCellRangeByName('A3:V3').getDataArray()[0]); say('改了上限，录入本不再说超限', '超限' not in t, t)
        e.close(True)
        for s, k in (('取_应收', CAPS2[AR] - CAPS[AR]), ('取_费用', 100)):
            ws = r.Sheets.getByName(s); end = used_last(ws); copy_row(ws, end, end + 1, k)
        settle(o, r)
        c2 = o.open(tmp + '/c2.xlsx', False)
        for month in (202701, 202612):
            view((r, c2), month)
            b, n = diff(r, c2, [s for s in VIEWS if s != '预算说明'], None, {('首页', q, k) for q in range(29, 45) for k in (10, 11)}); say(f'看 {month}：应收扩充到 {CAPS2[AR]} 行，{n} 格一样', not b, b[:8])
        r.close(True); c2.close(True)
    finally:
        o.close()
    sys.exit(1 if Say.bad else 0)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
