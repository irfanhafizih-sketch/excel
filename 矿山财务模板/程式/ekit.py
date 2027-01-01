"""测试用：真的两个文件、真的插行删行（LibreOffice 里照使用者的做法改录入本，存档关掉，再单独打开报表本更新链接）"""
import datetime as dt, os, re, shutil, sys, time
from types import SimpleNamespace as NS
from openpyxl.utils import column_index_from_string as CI
from openpyxl.utils.cell import coordinate_from_string
from lay import *
D = dt.date; ZERO = D(1899, 12, 30)


def edit(ops, T):
    """照 ops 改资料：('ins', 第几行, [行…])、('del', 第几行)、('add', [行…])；None＝插了空白行"""
    out = {}
    for sh in LEDGERS:
        rows = list(T[sh])
        for o in ops.get(sh, []):
            if o[0] == 'ins':
                rows[o[1]:o[1]] = [x or {} for x in o[2]]
            elif o[0] == 'del':
                del rows[o[1]]
            else:
                rows += o[1]
        out[sh] = rows
    return out


def put(ws, r, sh, row):
    for k, v in row.items():
        if v is None or k[0] == '_':
            continue
        c = ws.getCellByPosition(CI(C[sh][k]) - 1, r - 1)
        c.setValue((v - ZERO).days) if isinstance(v, D) else c.setString(v) if isinstance(v, str) else c.setValue(float(v))


def end_row(ws, col):
    """铺了公式的最后一行"""
    cur = ws.createCursor(); cur.gotoEndOfUsedArea(False); n = cur.RangeAddress.EndRow; a = ws.getCellRangeByPosition(col, 0, col, n).getFormulaArray()
    while n and not str(a[n][0]).startswith('='):
        n -= 1
    return n + 1


def copy_row(ws, src, dst, n=1):
    a = ws.getCellRangeByPosition(0, src - 1, 120, src - 1).RangeAddress
    for k in range(n):
        ws.copyRange(ws.getCellByPosition(0, dst - 1 + k).CellAddress, a)


def act(doc, ops, T):
    for sh in LEDGERS:
        ws, hc, n = doc.Sheets.getByName(sh), CI(C[sh]['有']) - 1, len(T[sh])
        for o in ops.get(sh, []):
            end = end_row(ws, hc)
            if o[0] == 'ins':
                k = len(o[2]); ws.Rows.insertByIndex(4 + o[1], k); copy_row(ws, end + k, 5 + o[1], k); n += k
                for j, x in enumerate(o[2]):
                    x and put(ws, 5 + o[1] + j, sh, x)
            elif o[0] == 'del':
                ws.Rows.removeByIndex(4 + o[1], 1); n -= 1
            else:
                need = 4 + n + len(o[1]) + 1 - end
                need > 0 and copy_row(ws, end, end + 1, need)
                for x in o[1]:
                    n += 1; put(ws, 4 + n, sh, x)
    doc.calculateAll()


DAYCOL = {('账户明细', 'B'), ('对账单', 'B'), ('记账凭证', 'A')} | {(p, C[p]['日期']) for p in (XP, JP) if INV}


class Live:
    """把开着的文件当 openpyxl 的活页簿读：wb[表][格].value"""
    def __init__(s, doc):
        s.doc, s.k = doc, {}

    def __getitem__(s, sh):
        if sh not in s.k:
            ws = s.doc.Sheets.getByName(sh); cur = ws.createCursor(); cur.gotoEndOfUsedArea(False); a = cur.RangeAddress; g = ws.getCellRangeByPosition(0, 0, a.EndColumn, a.EndRow).getDataArray()
            def get(ref):
                c, r = coordinate_from_string(ref); i = CI(c); v = g[r - 1][i - 1] if r <= len(g) and i <= len(g[0]) else None
                return NS(value=ZERO + dt.timedelta(int(v)) if (sh, c) in DAYCOL and isinstance(v, float) and v > 40000 else v)
            s.k[sh] = NS(get=get)
        return _S(s.k[sh].get)


class _S:
    def __init__(s, get):
        s.get = get

    def __getitem__(s, ref):
        return s.get(ref)


def errors(doc):
    return {s: k for s in doc.Sheets.ElementNames if (k := doc.Sheets.getByName(s).queryFormulaCells(4).Count)}


def settle(o, doc, watch):
    """LibreOffice 的连结快取是慢慢填的：读到两次一样（至少三次）才算好"""
    from linktest import refresh
    prev = None
    for k in range(9):
        refresh(o, doc); time.sleep(2); doc.calculateAll(); g = Live(doc); cur = tuple(g[s][f'{CL(c)}{r}'].value for s in watch for r in range(1, 41) for c in range(1, 14))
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


def pick(doc, sel):
    """sel：{(表, 格): 值}；None＝清空"""
    for (sh, a), v in sel.items():
        c = doc.Sheets.getByName(sh).getCellRangeByName(a)
        c.setString(v or '') if v is None or isinstance(v, str) else c.setValue((v - ZERO).days if isinstance(v, D) else v)
    doc.calculateAll()


def home(doc):
    return {x[1]: x for x in doc.Sheets.getByName('首页').getCellRangeByName('A1:L90').getDataArray() if x[1]}


def fresh(base):
    """没用过的暂存夹（不删旧的，换个新名字）"""
    k = 1
    while os.path.exists(f'{base}{k}'):
        k += 1
    os.makedirs(f'{base}{k}'); return f'{base}{k}/'


def copy_pair(src, dst):
    for f in (ENTRY_FILE, REPORT_FILE):
        shutil.copy(os.path.join(src, f), os.path.join(dst, f))


def shift_links(ws, sheet, r0):
    """两本同时开着、在录入本插行：报表本的引用整片往下挪一行"""
    end = end_row(ws, 0); cur = ws.createCursor(); cur.gotoEndOfUsedArea(False); w = cur.RangeAddress.EndColumn; rg = ws.getCellRangeByPosition(0, r0, w, end - 1); hit = [0]
    def mv(x):
        q = re.sub(rf"({sheet}'?\.\$?[A-Z]+\$?)(\d+)", lambda z: z.group(1) + str(int(z.group(2)) + 1), x) if isinstance(x, str) else x; hit[0] += q != x; return q
    rg.setFormulaArray(tuple(tuple(mv(x) for x in row) for row in rg.getFormulaArray())); return hit[0]
