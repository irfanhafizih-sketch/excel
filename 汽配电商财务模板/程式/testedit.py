"""真的两个文件、照使用者的做法改：go <套> testedit.py <暂存夹> [link edit cap warn] [--kind nice]（要 slot）
link 两本分开开、更新链接后跟模型一样；整个文件夹换位置、改了资料也对
edit 每张录入表：第一行上面插行、中间插两行（一行空的）、删一行、最后一行复制扩展录明年后年的 → 存档关掉 → 单独开报表本更新，逐格比
cap  超过取数上限要提醒，照提示把「取_…」最后一行往下复制以后又对
warn 只插空白行（没公式）要提醒；两本同时开着插行（取数错位）要提醒
要改的行自动从 demo 的资料复制改日期；行业要自己指定就在 demo.py 写 OPS＝{表: [('ins', 第几行, [行…]), ('del', 第几行), ('add', [行…])]}"""
import warnings; warnings.filterwarnings("ignore", message="Print area")
import copy, os, re, shutil, sys, time
import build, demo, model, tkit
from dk import write
from ekit import *
from ekit import put as put_row
from linktest import Office, refresh
from test import run
D = dt.date


def later(sh, x, k, no=0):
    """同一行改成 k 年以后"""
    y = {}
    for a, v in x.items():
        if isinstance(v, D):
            v = D(v.year + k, v.month, min(v.day, 28))
        elif a == '月份' and isinstance(v, (int, float)):
            v += 100 * k
        elif sh in (XP, JP) and isinstance(v, str) and re.match(r'20\d\d[-/]\d', v):
            v = str(int(v[:4]) + k) + v[4:]
        elif sh in (XP, JP) and isinstance(v, str) and re.fullmatch(r'\d{20}', v):
            v = str(int(v) + 7 * 10 ** 6 * k + no)
        y[a] = v
    return y


def auto_ops(T, add=6):
    ops = {}
    for sh in LEDGERS:
        L = T[sh]; n = len(L)
        if n < 4:
            continue
        tail = L[-add:] if sh not in (XP, JP) else [next(x for x in L if 'p3' in x)] + [x for x in L[-3:]]
        ops[sh] = [('ins', 0, [dict(L[n // 2])]), ('ins', n // 2, [dict(L[n // 3]), None]), ('del', n // 3), ('add', [later(sh, x, k, i) for k in (1, 2) for i, x in enumerate(tail)])]
    return ops


def pair(tmp, dat, spare, extra):
    """spare：上限＝资料行数＋几行；extra：铺的公式＝资料行数＋几行"""
    out = fresh(f'{tmp}/pair'); caps = {k: len(dat['表'][k]) + spare for k in LEDGERS}; build.build(out, lambda wb: write(wb, dat), None, {k: len(dat['表'][k]) + extra for k in LEDGERS}, caps, tmp=out + 'm'); build.report(False, caps); return out


def report(o, W, dat, tag, only=None, m=None):
    doc = o.open(W + REPORT_FILE); settle(o, doc, ('首页', '利润表', '资产负债表')); r = run(doc, dat, tag, build.report.bk, m, only, False); return doc, r


def looks(doc, sh):
    """复制扩展以后的最后几行：公式（含隐藏栏）、底色、下拉都在"""
    ws = doc.Sheets.getByName(sh); e = end_row(ws, CI(C[sh]['有']) - 1); bad = []
    for x in LED[sh]:
        if x[0] == '-':
            continue
        c = CI(C[sh][x[0]]) - 1; a, b = ws.getCellByPosition(c, T0 - 1), ws.getCellByPosition(c, e - 1)
        x[3] in 'ah' and a.Formula.startswith('=') and not b.Formula.startswith('=') and bad.append((x[0], '没公式')); x[3] != 'h' and a.CellBackColor != b.CellBackColor and bad.append((x[0], '底色')); len(x) > 6 and b.Validation.Type.value == 'ANY' and bad.append((x[0], '下拉'))
    ws.getCellByPosition(CI(C[sh]['有']) - 1, e - 1).Value and bad.append('最后一行不是空白的'); return bad


def main(tmp, what, kind):
    say = Say(); dat = demo.make(*tkit.kind_(kind)); T = dat['表']; os.makedirs(tmp, exist_ok=True); ops = getattr(demo, 'OPS', None) or auto_ops(T); d2 = {**dat, '表': edit(ops, T)}; tot = [0, 0]; t0 = time.time()
    def count(r):
        tot[0] += r[0]; tot[1] += len(r[1]); return not r[1]
    if {'link', 'edit', 'warn'} & set(what):
        P = pair(tmp, dat, 60, 3); bk = build.report.bk; W = fresh(f'{tmp}/搬到 这里'); copy_pair(P, W); o = Office(trusted=(W,))
        try:
            if 'link' in what:
                doc, r = report(o, W, dat, '两本分开开'); say('两本分开开、更新链接后跟模型一样', count(r)); doc.close(True)
            if 'edit' in what:
                e = o.open(W + ENTRY_FILE); act(e, ops, T); bad = {sh: b for sh in LEDGERS if (b := looks(e, sh))}; say('复制扩展以后公式、隐藏栏、下拉、底色都在', not bad, bad); er = errors(e); say('录入本改完没有错误值', not er, er); m = model.Model(d2); c = tkit.Cmp(Live(e), '录入'); tkit.entry(c, m); hasattr(model, 'entry') and model.entry(c, m); say(f'录入本公式栏跟模型一样（{c.n} 格）', count((c.n, c.bad)), c.bad[:5]); save(e, W + '改.xlsx'); e.close(True); os.replace(W + '改.xlsx', W + ENTRY_FILE)
                doc, r = report(o, W, d2, '插行、删行、复制扩展、跨年以后', m=m); say('改了以后报表跟模型一样', count(r)); doc.close(True)
            if 'warn' in what:
                copy_pair(P, W); e = o.open(W + ENTRY_FILE); miss = []
                for sh in LEDGERS:
                    if len(T[sh]) < 3:
                        continue
                    ws = e.Sheets.getByName(sh); ws.Rows.insertByIndex(5, 1); ws.getCellRangeByPosition(0, 5, 120, 5).clearContents(1 | 2 | 4 | 16); put_row(ws, 6, sh, {KEYCOL[sh]: T[sh][1].get(KEYCOL[sh]) or 1})
                e.calculateAll()
                for sh in LEDGERS:
                    if len(T[sh]) >= 3 and '没有公式' not in e.Sheets.getByName(sh).getCellRangeByName('A3').String:
                        miss.append((sh, e.Sheets.getByName(sh).getCellRangeByName('A3').String))
                say('只插空白行（没公式）：每张表第 3 行都会提醒', not miss, miss); save(e, W + '改.xlsx'); e.close(True); os.replace(W + '改.xlsx', W + ENTRY_FILE); doc = o.open(W + REPORT_FILE); settle(o, doc, ('首页',)); h = home(doc); say('首页也提醒「没公式」', '没公式' in str(h['录入本有没有要改的行'][3]), h['录入本有没有要改的行'][3]); doc.close(True)
                copy_pair(P, W); doc = o.open(W + REPORT_FILE); settle(o, doc, ('首页',)); sh = next(s for s in LEDGERS if len(T[s]) > 5); ws = doc.Sheets.getByName(bk.mir[sh]); k = shift_links(ws, sh, 6); doc.calculateAll(); h = home(doc); say(f'取数错位（{sh} 挪了 {k} 格）：首页会变红', k > 0 and h['取数对不对得上'][3].startswith('※'), h['取数对不对得上'][3]); doc.close(True)
        finally:
            o.close()
    if 'cap' in what:
        P = pair(tmp, dat, 4, 3); bk = build.report.bk; W = fresh(f'{tmp}/超过上限'); copy_pair(P, W); o = Office(trusted=(W,)); big = {sh: [('add', [later(sh, x, 1, i) for i, x in enumerate(L[-10:])])] for sh, L in T.items() if len(L) >= 10}
        try:
            e = o.open(W + ENTRY_FILE); act(e, big, T); save(e, W + '改.xlsx'); e.close(True); os.replace(W + '改.xlsx', W + ENTRY_FILE); doc = o.open(W + REPORT_FILE); settle(o, doc, ('首页',)); h = home(doc); miss = [sh for sh in big if '超过了' not in str(h[sh][5])]; say(f'超过取数上限：首页每张都提醒（{"、".join(big)}）', not miss and h['取数对不对得上'][3].startswith('※'), (miss, h['取数对不对得上'][3]))
            for sh in big:
                ws = doc.Sheets.getByName(bk.mir[sh]); end = end_row(ws, 0); copy_row(ws, end, end + 1, 30)
            settle(o, doc, ('首页', '利润表')); d3 = {**dat, '表': edit(big, T)}; r = run(doc, d3, '扩了取数表以后', bk, None, None, False); h = home(doc); say('照提示扩展取数表以后又对了', count(r) and h['取数对不对得上'][3].startswith('✔'), h['取数对不对得上'][3]); doc.close(True)
        finally:
            o.close()
    print('合计比了', tot[0], '格，不同', tot[1], '｜没过的', Say.bad, '项｜', round(time.time() - t0), '秒'); return Say.bad


if __name__ == '__main__':
    a = sys.argv[2:]; kind = a[a.index('--kind') + 1] if '--kind' in a else 'nice'; w = [x for x in a if x in ('link', 'edit', 'cap', 'warn')] or ['link', 'edit', 'warn', 'cap']; sys.exit(main(os.path.abspath(sys.argv[1]), w, kind) > 0)
