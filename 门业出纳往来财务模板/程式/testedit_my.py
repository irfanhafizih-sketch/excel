"""真的两个文件、真的插行删行：在 LibreOffice 里照使用者的做法改录入本（插入复制的空白整行、删整行、复制最后一行往下扩展、跨年接着录），
存档关掉，再单独打开报表本更新链接，结果跟独立算法（check_my）逐项比。也测：搬文件夹、超过取数上限的提醒和扩充、开着报表本插行造成的错位提醒。
usage: python3 testedit_my.py <她的 资金台帐.xlsx> <暂存夹>（要用有 uno 的 python3，不能加 -I）"""
import datetime as dt, os, re, shutil, sys, time
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
import build_my, check_my, demo_my
from lay_my import *
from openpyxl.utils import column_index_from_string as CI
D = dt.date
STMT = ('客户', '恒信工程')


def after(dat):
    """回传（动作、改完的资料）"""
    f, s, i = dat['流水'], dat['销售'], dat['入库']
    rc = next(k for k, x in enumerate(f) if x.get('客户') and x['类别'] == '销售收款'); py = next(k for k, x in enumerate(f) if x.get('供应商') and x['类别'] == '应付账款')
    nf = [dict(f[rc], 日期=D(2027, 2, 1) + dt.timedelta(9 * k), 单号=None, 收入=1000.0 + k, 所属=202702) for k in range(40)] + [dict(f[py], 日期=D(2027, 12, 31), 支出=456.78, 单号=None), dict(日期=D(2028, 1, 3), 账户='农业信', 类别='内部转账', 支出=3000.0, 对方='现金'), dict(日期=D(2028, 1, 3), 账户='现金', 类别='内部转账', 收入=3000.0, 对方='农业信'),
                                                                                                                                 dict(日期=D(2028, 1, 9), 账户='现金', 类别='水电费', 支出=99.9)]
    so = lambda d, n, ship, amt, kh: dict(下单=d, 订单=f'{d:%y%m%d}{n:02d}', 客户=kh, 数量=1, 总额=amt, 业务='B', 出货=ship, 收款=amt if ship else None, 送货=f'S{n}' if ship else None, 备注=None)
    ns = [so(D(2027, 12, 20), 1, D(2028, 1, 5), 2000.5, '杜'), so(D(2027, 12, 28), 2, D(2028, 1, 9), 1800.0, '新来的客户'), so(D(2028, 1, 2), 3, None, 900.0, '杜')] + [so(D(2027, 3, 1) + dt.timedelta(k * 5), 10 + k, D(2027, 3, 4) + dt.timedelta(k * 5), 500.0 + k, demo_my.KH[k % 9]) for k in range(30)]
    ni = [dict(日期=D(2027, 2, 3) + dt.timedelta(k * 8), 类型=['配件', '玻璃'][k % 2], 供应商=['五金', '旭'][k % 2], 送货=f'N{k // 3}', 材质='x', 宽=500 if k % 2 else None, 长=800 if k % 2 else None, 回=2, 单价=30.5) for k in range(44)]
    ops = {LS: [('ins', 0, [dict(f[rc], 日期=D(2026, 9, 1), 收入=11.11, 单号=None)]), ('ins', 40, [dict(f[py], 日期=D(2026, 10, 1), 支出=22.22, 单号=None), None]), ('del', 60), ('del', 1), ('add', nf)],
           XS: [('ins', 0, [None]), ('ins', 20, [so(D(2026, 9, 9), 77, D(2026, 10, 1), 3333.0, '恒信工程')]), ('del', 5), ('add', ns)],
           RK: [('ins', 10, [dict(i[8], 送货='插入单', 回=7), None]), ('ins', 0, [dict(i[0], 送货='最上面')]), ('del', 0), ('del', 3), ('add', ni)]}
    out = dict(dat)
    for sh, key in ((LS, '流水'), (XS, '销售'), (RK, '入库')):
        rows = list(dat[key])
        for o in ops[sh]:
            if o[0] == 'ins':
                rows[o[1]:o[1]] = o[2]
            elif o[0] == 'del':
                del rows[o[1]]
            else:
                rows += o[1]
        out[key] = rows
    return ops, out


COLS = {LS: L, XS: X, RK: R}


def put(ws, r, sh, row):
    for k, v in row.items():
        if v is None:
            continue
        c = ws.getCellByPosition(CI(COLS[sh][k]) - 1, r - 1)
        if sh == XS and isinstance(v, dt.date):
            c.setString(f'{v:%m}月{v:%d}日')
        elif isinstance(v, dt.date):
            c.setValue((v - D(1899, 12, 30)).days)
        elif isinstance(v, str):
            c.setString(v)
        else:
            c.setValue(v)


def end_row(ws, col):
    """铺了公式的最后一行"""
    cur = ws.createCursor(); cur.gotoEndOfUsedArea(False); n = cur.RangeAddress.EndRow
    a = ws.getCellRangeByPosition(col, 0, col, n).getFormulaArray()
    while n and not a[n][0]:
        n -= 1
    return n + 1


def copy_row(ws, src, dst, n=1):
    a = ws.getCellRangeByPosition(0, src - 1, 105, src - 1).RangeAddress
    for k in range(n):
        ws.copyRange(ws.getCellByPosition(0, dst - 1 + k).CellAddress, a)


def act(doc, ops, dat):
    for sh, key in ((LS, '流水'), (XS, '销售'), (RK, '入库')):
        ws, hc, n = doc.Sheets.getByName(sh), CI(COLS[sh]['有']) - 1, len(dat[key])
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


def getter(e, r):
    K = {}
    def get(s, row, c):
        if s not in K:
            ws = (e if s in ENTRY_SHEETS else r).Sheets.getByName(s); cur = ws.createCursor(); cur.gotoEndOfUsedArea(False); a = cur.RangeAddress
            K[s] = ws.getCellRangeByPosition(0, 0, a.EndColumn, a.EndRow).getDataArray()
        g = K[s]
        return g[row - 1][c - 1] if row <= len(g) and c <= len(g[row - 1]) else None
    return get


def errors(doc):
    return {s: k for s in doc.Sheets.ElementNames if (k := doc.Sheets.getByName(s).queryContentCells(16).queryFormulaCells(4).Count)}


def settle(o, doc):
    from linktest import refresh
    prev = None
    for k in range(8):
        refresh(o, doc); g = getter(None, doc); cur = tuple(g(s, r, c) for s in ('首页', '应收汇总', '应付汇总', '月度汇报表') for r in range(1, 41) for c in range(1, 17))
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
        print('✓' if ok else '✗', t, '' if ok else more, flush=True); Say.bad += not ok


def see(doc, y, m):
    ws = doc.Sheets.getByName('首页')
    for a, v in (('C4', y), ('C5', m)):
        ws.getCellRangeByName(a).setValue(v) if v else ws.getCellRangeByName(a).setString('')
    ws = doc.Sheets.getByName('对账单'); ws.getCellRangeByName('B3').setString(STMT[0]); ws.getCellRangeByName('B4').setString(STMT[1])
    doc.calculateAll()


def checks(r):
    return {x[1]: (x[4], x[5]) for x in r.Sheets.getByName('首页').getCellRangeByName('A1:I32').getDataArray() if x[1]}


def cmp(say, t, e, r, dat, y, m):
    see(r, y, m); c = check_my.compare(getter(e, r), dat, y, m, STMT); er = errors(r); say(f'{t}：{c.n:,} 项跟独立算法一样，没有错误值', not c.bad and not er, (len(c.bad), c.bad[:8], er))


def start(tmp, name):
    from linktest import Office
    W = f'{tmp}/{name}/'; os.makedirs(W)
    for f in (ENTRY_FILE, REPORT_FILE):
        shutil.copy(f'{tmp}/pair/{f}', W + f)
    return Say(), W, Office(trusted=(W,))


def part1(tmp, dat):
    say, W, o = start(tmp, '搬过来 的文件夹')
    try:
        r = o.open(W + REPORT_FILE); settle(o, r); e = o.open(W + ENTRY_FILE, False)
        cmp(say, '换文件夹、录入本没开，单独打开报表本更新链接', e, r, dat, None, None)
        e.close(True)
        ws = r.Sheets.getByName('取_销售'); end = end_row(ws, 0)                 # 两本同时开着插行：引用整片往下挪一行
        rg = ws.getCellRangeByPosition(0, 19, 11, end - 1)
        rg.setFormulaArray(tuple(tuple(re.sub(r"(销售出货'?\.\$?[A-Z]+\$?)(\d+)", lambda z: z.group(1) + str(int(z.group(2)) + 1), x) for x in row) for row in rg.getFormulaArray()))
        r.calculateAll(); h = checks(r); k = next(x for x in h if x.startswith('取数对不对得上')); say('报表本开着时插行（取数错位一行）：首页变红', h[k][0].startswith('※') and h[k][1] >= 1, h[k])
        r.close(True)
    finally:
        o.close()
    sys.exit(1 if Say.bad else 0)


def part2(tmp, dat):
    say, W, o = start(tmp, '另一台电脑'); ops, new = after(dat)
    try:
        e = o.open(W + ENTRY_FILE, False); act(e, ops, dat); say('录入本改完没有错误值', not errors(e), errors(e))
        g = getter(e, None); say('录入本：没有「有资料但没公式」的行', all(g(LK, k, 7) == 0 for k in (5, 6, 7)), [g(LK, k, c) for k in (5, 6, 7) for c in range(2, 9)])
        save(e, W + ENTRY_FILE)
        r = o.open(W + REPORT_FILE); settle(o, r); see(r, None, None); h = checks(r)
        for sh in (LS, XS, RK):
            k = f'【{sh}】离取数上限还有几行'; say(f'【{sh}】超过上限：首页提醒', h[k][0] == '※超过了' and h[k][1] < 0, h[k])
        for s in ('取_流水', '取_销售', '取_入库'):                              # 照说明：最后一整行往下复制
            ws = r.Sheets.getByName(s); end = end_row(ws, 0); copy_row(ws, end, end + 1, 80)
        settle(o, r); r.calculateAll()
        for y, m in ((None, None), (2027, 12), (2027, 3), (2026, 10)):
            cmp(say, f'插行、删行、扩展、跨年以后，看 {y or "最近"} 年 {m or ""} 月', e, r, new, y, m)
        r.close(True); e.close(True)
    finally:
        o.close()
    sys.exit(1 if Say.bad else 0)


if __name__ == '__main__':
    src, tmp = map(os.path.abspath, sys.argv[1:3]); t = time.time()
    shutil.rmtree(tmp, ignore_errors=True); os.makedirs(tmp)
    dat = demo_my.make(hard=True); n = {LS: len(dat['流水']) + 6, XS: len(dat['销售']) + 6, RK: len(dat['入库']) + 6}
    build_my.build(src, tmp + '/pair', lambda wb: demo_my.write(wb, dat), None, n, {LS: n[LS] + 4, XS: n[XS] + 4, RK: n[RK] + 4}, tmp + '/t'); print('两本做好', round(time.time() - t), '秒', flush=True)
    build_my.together((part1, tmp, dat), (part2, tmp, dat)); print('全部对；', round(time.time() - t), '秒')
