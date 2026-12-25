"""真的两个文件、真的插行删行：在 LibreOffice 里照使用者的做法改录入本（9 张表都做：插入复制的空白整行、删整行、复制最后一行往下扩展、跨年接着录），
存档关掉，再单独打开报表本更新链接，结果跟独立算法（check_wg）逐项比。也测：搬文件夹、超过取数上限的提醒和扩充、开着报表本插行造成的错位提醒、漏了公式的行。
usage: python3 testedit_wg.py <暂存夹>（要用有 uno 的 python3，不能加 -I）"""
import datetime as dt, os, re, shutil, sys, time
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
import build_wg, check_wg, demo_wg
from lay_wg import *
from openpyxl.utils import column_index_from_string as CI
D = dt.date
from test_wg import S1, S2, S3


def after(dat):
    """回传（动作、改完的资料）"""
    T = dat['表']; z, c, x, j, g, a, f, ji, xi = (T[k] for k in (ZJ, CG, XS, JG, GZ, GD, FL, JX, XX))
    rc = next(k for k in z if k['类别'] == '销售收款' and k['日期'] >= dat['启用']); py = next(k for k in z if k['类别'] == '付供应商货款' and k.get('单位')); b0 = next(k for k in c if k['公司'] == '回收站' and k['货品'] == '废旧机械' and k['日期'] >= dat['启用']); s0 = next(k for k in x if k['客户'] == '广东厂' and k['货品'] == '拆解铜')
    wk = lambda d, n, s: [d + dt.timedelta(s * k) for k in range(n)]
    ju = lambda d, n, h, q: [dict(日期=d, 公司='回收站', 单号=n, 类型='拆解', 领货='废旧机械', 领数=q, 产货='拆解铁', 产数=round(q * .7, 3)), dict(日期=d, 公司='回收站', 单号=n, 类型='拆解', 产货='拆解铜', 产数=round(q * .05, 3), 系数=18)]
    iv = lambda r, k, d, m: dict(r, 数电发票号码=f'77{k:018d}', 开票日期=f'{d:%Y-%m-%d} 09:00:00', 价税合计=m, 税额=round(m / 1.13 * .13, 2))
    ops = {ZJ: [('ins', 0, [dict(rc, 日期=D(2026, 11, 2), 收入=11.11)]), ('ins', 40, [dict(py, 日期=D(2026, 12, 1), 支出=22.22), None]), ('del', 60), ('del', 1),
                ('add', [dict(rc, 日期=d, 收入=1000.0 + k) for k, d in enumerate(wk(D(2027, 3, 1), 40, 7))] + [dict(py, 日期=D(2027, 12, 31), 支出=456.78), dict(日期=D(2028, 1, 3), 账户='回收站-基本户', 类别='内部转账', 支出=3000.0, 对方='综合利用-基本户'), dict(日期=D(2028, 1, 3), 账户='综合利用-基本户', 类别='内部转账', 收入=3000.0, 对方='回收站-基本户'), dict(日期=D(2028, 1, 9), 账户='社区食堂-现金', 类别='办公费', 支出=99.9)])],
           CG: [('ins', 0, [None]), ('ins', 20, [dict(b0, 日期=D(2026, 12, 2), 数量=3.3)]), ('del', 5), ('add', [dict(b0, 日期=d, 数量=2 + k / 10, 发票=['专票', '普票', '无票'][k % 3]) for k, d in enumerate(wk(D(2027, 3, 2), 34, 9))])],
           XS: [('ins', 10, [dict(s0, 日期=D(2026, 12, 5), 数量=.05), None]), ('ins', 0, [dict(x[0], 日期=D(2026, 11, 5), 数量=.1)]), ('del', 3), ('del', 0), ('add', [dict(s0, 日期=d, 数量=.02, 客户=['广东厂', '铜业公司', '综合利用'][k % 3]) for k, d in enumerate(wk(D(2027, 3, 4), 33, 9))])],
           JG: [('ins', 10, ju(D(2026, 12, 3), '插入单', 0, 1.5) + [None]), ('del', 30), ('ins', 0, ju(D(2026, 11, 6), '最上面', 0, 1.0)), ('add', [q for k, d in enumerate(wk(D(2027, 3, 3), 20, 16)) for q in ju(d, f'新{k:02d}', 0, 1 + k / 10)])],
           GZ: [('ins', 3, [dict(g[2], 姓名='插入的人')]), ('del', 7), ('add', [dict(g[k % len(g)], 月份=m, 姓名=f'新人{k}') for k in range(5) for m in (202703, 202712, 202801)])],
           GD: [('ins', 1, [dict(公司='综合利用', 名称='插入的机器', 日期=D(2026, 12, 8), 原值=33000, 进项=4290, 供应商='设备供应商', 残值=.05, 月数=36, 用途='生产')]), ('del', 3), ('add', [dict(公司='回收站', 名称='新机器', 日期=D(2027, 6, 30), 原值=50000, 残值=.05, 月数=60, 用途='管理', 供应商='设备供应商'), dict(公司='社区食堂', 名称='蒸柜', 日期=D(2028, 1, 2), 原值=8000, 残值=0, 月数=24, 用途='生产')])],
           FL: [('ins', 2, [dict(f[0], 日期=D(2026, 12, 9), 金额=12.34)]), ('del', 0), ('add', [dict(f[1], 日期=d, 金额=100.0 + k) for k, d in enumerate(wk(D(2027, 3, 31), 9, 30))])],
           JX: [('ins', 4, [iv(ji[4], 1, D(2026, 12, 20), 5650.0)]), ('del', 9), ('add', [iv(ji[4], 10 + k, d, 1130.0 + k) for k, d in enumerate(wk(D(2027, 3, 5), 25, 12))])],
           XX: [('del', 0), ('ins', 6, [iv(xi[6], 2, D(2026, 12, 21), 2260.0), None]), ('add', [iv(xi[6], 50 + k, d, 565.0 + k) for k, d in enumerate(wk(D(2027, 3, 6), 25, 12))])]}
    out = dict(dat, 表={})
    for sh in LEDGERS:
        rows = list(T[sh])
        for o in ops[sh]:
            if o[0] == 'ins':
                rows[o[1]:o[1]] = o[2]
            elif o[0] == 'del':
                del rows[o[1]]
            else:
                rows += o[1]
        out['表'][sh] = [q for q in rows if q]
    return ops, out


def put(ws, r, sh, row):
    for k, v in row.items():
        if v is None or k[0] == '_':
            continue
        c = ws.getCellByPosition((PASTE + BASIC.index(k) if sh in (JX, XX) else CI(C[sh][k])) - 1, r - 1)
        if isinstance(v, dt.date):
            c.setValue((v - D(1899, 12, 30)).days)
        elif isinstance(v, str):
            c.setString(v)
        else:
            c.setValue(v)


def end_row(ws, col):
    """铺了公式的最后一行"""
    cur = ws.createCursor(); cur.gotoEndOfUsedArea(False); n = cur.RangeAddress.EndRow
    a = ws.getCellRangeByPosition(col, 0, col, n).getFormulaArray()
    while n and not str(a[n][0]).startswith('='):
        n -= 1
    return n + 1


def copy_row(ws, src, dst, n=1):
    a = ws.getCellRangeByPosition(0, src - 1, 60, src - 1).RangeAddress
    for k in range(n):
        ws.copyRange(ws.getCellByPosition(0, dst - 1 + k).CellAddress, a)


def act(doc, ops, dat):
    for sh in LEDGERS:
        ws, hc, n = doc.Sheets.getByName(sh), CI(HAS[sh]) - 1, len(dat['表'][sh])
        for o in ops[sh]:
            end = end_row(ws, hc)
            if o[0] == 'ins':
                k = len(o[2]); ws.Rows.insertByIndex(4 + o[1], k); copy_row(ws, end + k, 5 + o[1], k)
                for j, x in enumerate(o[2]):
                    x and put(ws, 5 + o[1] + j, sh, x)
                n += k
            elif o[0] == 'del':
                ws.Rows.removeByIndex(4 + o[1], 1); n -= 1
            else:
                need = 4 + n + len(o[1]) + 1 - end
                need > 0 and copy_row(ws, end, end + 1, need)
                for x in o[1]:
                    n += 1; put(ws, 4 + n, sh, x)
    doc.calculateAll()


def getter(doc):
    K = {}
    def get(s, row, c):
        if s not in K:
            ws = doc.Sheets.getByName(s); cur = ws.createCursor(); cur.gotoEndOfUsedArea(False); a = cur.RangeAddress
            K[s] = ws.getCellRangeByPosition(0, 0, a.EndColumn, a.EndRow).getDataArray()
        g = K[s]
        return g[row - 1][c - 1] if row <= len(g) and c <= len(g[row - 1]) else None
    return get


def errors(doc):
    return {s: k for s in doc.Sheets.ElementNames if (k := doc.Sheets.getByName(s).queryFormulaCells(4).Count)}


def settle(o, doc):
    from linktest import refresh
    prev = None
    for k in range(8):
        refresh(o, doc); g = getter(doc); cur = tuple(g(s, r, c) for s in ('首页', '资产负债表', '资金汇总', '应收应付') for r in range(1, 41) for c in range(1, 14))
        if cur == prev and k >= 2:
            return
        prev = cur


def save(doc, path):
    import uno
    from linktest import _pv
    doc.storeToURL(uno.systemPathToFileUrl(os.path.abspath(path)), (_pv('FilterName', 'Calc MS Excel 2007 XML'),))


class Say:
    bad = 0

    def __call__(self, t, ok, more=''):
        print('✓' if ok else '✗', t, '' if ok else str(more)[:900], flush=True); Say.bad += not ok


def see(doc, y, m, sel):
    ws = doc.Sheets.getByName('首页')
    for a, v in (('C4', y), ('C5', m)):
        ws.getCellRangeByName(a).setValue(v) if v else ws.getCellRangeByName(a).setString('')
    for a, v in sel.items():
        s, k = a.split('!'); c = doc.Sheets.getByName(s).getCellRangeByName(k)
        c.setString(v) if isinstance(v, str) else c.setValue((v.date() - D(1899, 12, 30)).days if v else 0)
        v is None and c.setString('')
    doc.calculateAll()


def home(r):
    return {x[1]: x for x in r.Sheets.getByName('首页').getCellRangeByName('A1:L44').getDataArray() if x[1]}


def cmp(say, t, r, dat, y, m, sel):
    see(r, y, m, sel); c = check_wg.compare(getter(r), dat, y, m); er = errors(r); say(f'{t}：{c.n:,} 项跟独立算法一样，没有错误值', not c.bad and not er, (len(c.bad), c.bad[:8], er))


def start(tmp, name):
    from linktest import Office
    W = f'{tmp}/{name}/'; os.makedirs(W)
    for f in (ENTRY_FILE, REPORT_FILE):
        shutil.copy(f'{tmp}/pair/{f}', W + f)
    return Say(), W, Office(trusted=(W,))


def part1(tmp, dat):
    say, W, o = start(tmp, '搬过来 的文件夹')
    try:
        r = o.open(W + REPORT_FILE); settle(o, r)
        cmp(say, '换文件夹、录入本没开，单独打开报表本更新链接', r, dat, 2027, 2, S1)
        ws = r.Sheets.getByName('取_销售'); end = end_row(ws, 0)                 # 两本同时开着插行：引用整片往下挪一行
        cur = ws.createCursor(); cur.gotoEndOfUsedArea(False); w = cur.RangeAddress.EndColumn; rg = ws.getCellRangeByPosition(0, 19, w, end - 1); hit = [0]
        def mv(x):
            q = re.sub(r"(销售出库'?\.\$?[A-Z]+\$?)(\d+)", lambda z: z.group(1) + str(int(z.group(2)) + 1), x) if isinstance(x, str) else x; hit[0] += q != x; return q
        rg.setFormulaArray(tuple(tuple(mv(x) for x in row) for row in rg.getFormulaArray()))
        r.calculateAll(); k = home(r)['取数对不对得上'][4]; say(f'报表本开着时插行（{hit[0]:,} 格引用错位一行）：首页变红', hit[0] > 100 and k.startswith('※'), k)
        r.close(True)
        e = o.open(W + ENTRY_FILE, False); ws = e.Sheets.getByName(CG); end = end_row(ws, CI(HAS[CG]) - 1)            # 没复制公式，直接在下面打字
        put(ws, end + 1, CG, dat['表'][CG][0]); e.calculateAll(); t = ws.getCellRangeByName('A3').String; say('录入本：没有公式的行，第 3 行提醒', '没有公式' in t, t); save(e, W + ENTRY_FILE); e.close(True)
        r = o.open(W + REPORT_FILE); settle(o, r); k = home(r)['录入本有没有要改的行'][4]; say('报表本：没有公式的行，首页变红', k == '※ 有 1 行没公式', k); r.close(True)
    finally:
        o.close()
    sys.exit(1 if Say.bad else 0)


def part2(tmp, dat):
    say, W, o = start(tmp, '另一台电脑'); ops, new = after(dat)
    try:
        e = o.open(W + ENTRY_FILE, False); act(e, ops, dat); say('录入本 9 张表改完没有错误值', not errors(e), errors(e))
        g = getter(e); say('录入本：没有「有资料但没公式」的行', all(g(LK, 5 + k, 7) == 0 for k in range(9)), [g(LK, 5 + k, c) for k in range(9) for c in (1, 2, 3, 7)])
        n = {sh: g(LK, 5 + k, 3) for k, sh in enumerate(LEDGERS)}; save(e, W + ENTRY_FILE); e.close(True)
        r = o.open(W + REPORT_FILE); settle(o, r); see(r, None, None, {}); h = home(r); short = [sh for sh in LEDGERS if h[sh][4] < 0]
        say(f'超过上限的 {len(short)} 张：首页提醒', len(short) >= 6 and all(h[s][5].startswith('※ 超过了') for s in short) and h['取数对不对得上'][4].startswith('※'), {s: h[s] for s in LEDGERS})
        for s in ('取_资金', '取_采购', '取_销售', '取_加工', '取_工资', '取_固资', '取_分录', '取_进项', '取_销项', '_库存'):              # 照说明：最后一整行往下复制
            if s not in r.Sheets.ElementNames:
                say('找不到 ' + s, False, r.Sheets.ElementNames); continue
            ws = r.Sheets.getByName(s); end = end_row(ws, 1); copy_row(ws, end, end + 1, 260 if s == '_库存' else 60)
        settle(o, r)
        for y, m, sel in ((None, None, S1), (2027, 12, S2), (2027, 3, S3), (2026, 12, S1)):
            cmp(say, f'插行、删行、扩展、跨年以后，看 {y or "最近"} 年 {m or ""} 月', r, new, y, m, {**sel, '对账单!J3': None, '对账单!J4': None})
        r.close(True)
    finally:
        o.close()
    sys.exit(1 if Say.bad else 0)


if __name__ == '__main__':
    tmp = os.path.abspath(sys.argv[1]); t = time.time()
    shutil.rmtree(tmp, ignore_errors=True); os.makedirs(tmp)
    dat = demo_wg.make(hard=True); T = dat['表']; n = {k: len(T[k]) + 6 for k in LEDGERS}
    caps = {k: v + 4 for k, v in n.items()}; caps['库'] = len(T[CG]) + 2 * len(T[XS]) + 2 * len(T[JG]) + 20
    build_wg.build(tmp + '/pair', lambda wb: demo_wg.write(wb, dat), None, n, caps, tmp + '/t'); print('两本做好', round(time.time() - t), '秒', flush=True)
    build_wg.together((part1, tmp, dat), (part2, tmp, dat)); print('全部对；', round(time.time() - t), '秒')
