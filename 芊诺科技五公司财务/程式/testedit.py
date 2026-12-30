"""真的两个文件：插行、删行、复制扩展、跨年、换文件夹、大量数据、超过上限
   python3 testedit.py 1|2|3 成品夹 暂存夹（要有 uno 的 python3，不能加 -I）"""
import sys, os, shutil, time, json, random, datetime as dt
from linktest import Office, _pv, refresh
import uno, check
from cfg import *
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
D = dt.datetime; E0 = D(1899, 12, 30); ser = lambda d: (d - E0).days
BAD = 0; T00 = time.time()
def say(t, ok, more=''):
    global BAD; BAD += not ok; print(f'{time.time() - T00:4.0f}', '✓' if ok else '✗', t, '' if ok else str(more)[:700], flush=True)
SH = lambda doc, s: doc.Sheets.getByName(s)
def cell(ws, a): return ws.getCellRangeByName(a)
def put(ws, r, row):
    for c, v in row.items():
        x = cell(ws, f'{c}{r}')
        if v is None: x.String = ''
        elif isinstance(v, dt.datetime): x.Value = ser(v)
        elif isinstance(v, (int, float)): x.Value = v
        else: x.String = v
def endf(ws, col):
    """最后一行有公式的行号"""
    c = ws.createCursor(); c.gotoEndOfUsedArea(False); n = c.RangeAddress.EndRow; k = CI(col) - 1; a = ws.getCellRangeByPosition(k, 0, k, n).getFormulaArray()
    while not str(a[n][0]).startswith('='): n -= 1
    return n + 1
def extend(ws, src, n, w=60):
    """选中最后一行空行，复制，往下贴 n 行"""
    done = 1
    while done < n + 1:
        k = min(done, n + 1 - done); a = ws.getCellRangeByPosition(0, src - 1, w, src - 1 + k - 1).RangeAddress; ws.copyRange(ws.getCellByPosition(0, src - 1 + done).CellAddress, a); done += k
def insert(ws, at, blank, row):
    ws.Rows.insertByIndex(at - 1, 1); b = blank + 1 if at <= blank else blank; ws.copyRange(ws.getCellByPosition(0, at - 1).CellAddress, ws.getCellRangeByPosition(0, b - 1, 60, b - 1).RangeAddress); put(ws, at, row)
def first(ws, col, top=4):
    """有内容＝1 的最后一行的下一行"""
    e = endf(ws, col); k = CI(col) - 1; a = ws.getCellRangeByPosition(k, top - 1, k, e - 1).getDataArray(); u = [i for i, x in enumerate(a) if x[0] == 1]; return top + (u[-1] + 1 if u else 0), e
def add(ws, col, rows):
    f, e = first(ws, col); need = f + len(rows) - e            # 最后始终留一行空的
    if need > 0: extend(ws, e, need)
    cols = sorted({c for r in rows for c in r}, key=CI)
    for c in cols:                                               # 一栏一栏贴（没填的格子保留公式）
        i = 0
        while i < len(rows):
            if c not in rows[i]: i += 1; continue
            j = i
            while j < len(rows) and c in rows[j]: j += 1
            v = lambda q: ser(q) if isinstance(q, dt.datetime) else '' if q is None else q
            k = CI(c) - 1; ws.getCellRangeByPosition(k, f - 1 + i, k, f - 1 + j - 1).setDataArray(tuple((v(rows[q][c]),) for q in range(i, j))); i = j
    return f
def errs(doc): return {s: k for s in doc.Sheets.ElementNames if (k := SH(doc, s).queryFormulaCells(4).Count)}
def save(doc, p): doc.storeToURL(uno.systemPathToFileUrl(os.path.abspath(p)), (_pv('FilterName', 'Calc MS Excel 2007 XML'),))
def live(doc):
    m = {}
    def g(s):
        if s not in m:
            ws = SH(doc, s); a = ws.getCellRangeByPosition(0, 0, 46, 700).getDataArray(); m[s] = {(i, j): v for i, r in enumerate(a, 1) for j, v in enumerate(r, 1) if v != ''}
        return m[s]
    return g
def settle(o, r):
    """LibreOffice 的连结快取是慢慢填的：更新到两次读到一样（至少三次）才算好。先 calculate 再整本硬算，不然表「脏」的时候会退回单线程，慢十倍"""
    prev = None
    for k in range(8):
        if k:
            time.sleep(.6); r.calculate(); r.updateLinks() if hasattr(r, 'updateLinks') else 0
            o.ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.DispatchHelper', o.ctx).executeDispatch(r.CurrentController.Frame, '.uno:UpdateAllLinks', '', 0, ()); r.calculate(); r.calculateAll()
        else: refresh(o, r)
        cur = repr([SH(r, s).getCellRangeByName('A1:P60').getDataArray() for s in ('首页', '分公司利润表', '资产负债表', '发票跟进')])
        if cur == prev and k >= 2: return k + 1
        prev = cur
    return 99
def view(o, r, entry, y, m, sel=None):
    h = SH(r, '首页'); put(h, 4, {'B': y, 'D': m}); 
    if sel: put(SH(r, '分公司利润表'), 56, {'B': sel})
    t0 = time.time(); r.calculate(); tt = time.time() - t0; md = check.Model(entry, y, m); n, bad = check.compare(md, live(r)); g = live(r)('首页')
    say(f'{y}年{m}月：{n} 个数跟独立算法一样（换月份 {tt:.1f} 秒）', not bad, (len(bad), bad[:8])); hd = {g.get((q, 1)): g.get((q, 2)) for q in range(37, 48)}
    say(f'{y}年{m}月：首页核对全是 0', all(abs(v) < .006 for k, v in hd.items() if isinstance(v, (int, float)) and '租出去' not in str(k)), hd); return g

IN = lambda c: {'资金台账': 'P', '销售单': 'M', '租赁单': 'S', '费用登记': 'L', '工资表': 'Q', '手工凭证': 'L', '往来调整': 'J', '销项发票': 'W', '进项发票': 'W'}[c]
CO = ['芊诺科技', '千依文化', '知依科技', '芊壹科技', '之壹科技']; AC = ['芊诺民生银行', '千依文化工商银行', '知依工商银行', '芊壹工商银行', '之壹工商银行']
CU = ['上海肯索廷贸易有限公司', '润星（南京）文化娱乐传媒有限公司', '杭州昊元羽瑞科技有限公司', '江油市中巨广告有限公司']; SU = ['深圳市耐科森电源科技有限公司', '深圳市博奥光电科技有限公司', '深圳市跨越速运有限公司']; PE = ['李俊锦', '叶文通', '潘启英']

def gen(R, a, n, m0=0, months=14, y=2027):
    """n 笔随机资料，从 y 年 1 月起 months 个月"""
    d = lambda: D(y, 1, 1) + dt.timedelta(days=R.randrange(months * 30))
    def zj():
        k = R.randrange(9); ac = R.choice(AC); x = {'A': d(), 'I': ac, 'C': '测试'}; v = round(R.uniform(10, 9000), 2)
        if k == 0: x.update(D='收租金', E=R.choice(CU), J=v)
        elif k == 1: x.update(D='付供应商货款', E=R.choice(SU), K=v)
        elif k == 2: x.update(D='税费', K=v)
        elif k == 3: x.update(D='办公费', K=v, H=R.choice(CO), G=R.choice(['销售', '租赁', '公共']))
        elif k == 4: x.update(D='发工资', F=R.choice(PE), K=v)
        elif k == 5: x.update(D='内部转账', K=v, M=R.choice([q for q in AC if q != ac]))
        elif k == 6: x.update(D='材料货款', K=v)
        elif k == 7: x.update(D='其他收入', J=v, H=R.choice(CO))
        else: x.update(D='员工借支', E='李喜元（往来）', K=v)
        return x
    f = {'资金台账': zj, '销售单': lambda: {'A': d(), 'C': R.choice(CO + ['共用']), 'D': R.choice(CU), 'E': '测试场', 'F': R.choice(PE), 'G': '荧光棒（出售）', 'H': R.choice([100, 2500, -30]), 'I': R.choice([4.6, 8.333])},
         '租赁单': lambda: (lambda q: {'A': q, 'C': R.choice(CO), 'D': R.choice(CU), 'E': '测试场', 'G': '荧光棒（租赁）', 'H': 100, 'J': round(R.uniform(100, 9999), 2), 'K': q + dt.timedelta(days=R.choice([3, 40])), 'L': 90, 'M': 10, 'N': 55.5})(d()),
         '费用登记': lambda: {'A': d(), 'C': R.choice(SU), 'D': R.choice(['材料货款', '房租', '加工费']), 'F': R.choice(CO + ['共用', '共用']), 'G': round(R.uniform(50, 20000), 2), 'H': R.choice([1, 1, 1, 3, 12]), 'I': '测试'},
         '销项发票': lambda: inv(R, d(), True), '进项发票': lambda: inv(R, d(), False)}[a]
    return sorted((f() for _ in range(n)), key=lambda x: x['A'] if isinstance(x['A'], dt.datetime) else x.get('I', ''))
NO = [0]
def inv(R, d, out):
    NO[0] += 1; c = R.randrange(5); full = ['深圳芊诺科技有限公司', '深圳宝安区千依文化传媒工作室(个体工商户)', '东莞知依科技有限公司', '东莞市芊壹科技有限公司', '深圳之壹科技有限公司'][c]; v = round(R.uniform(10, 5000), 2); tx = round(v * .13, 2)
    oth = R.choice(CU + ['没登记的公司']) if out else R.choice(SU + ['深圳市博奥创新技术有限公司', '某某酒店'])
    return {'A': NO[0], 'D': f'9{NO[0]:019d}', 'F': full if out else oth, 'H': oth if out else full, 'I': f'{d:%Y-%m-%d} 10:00:00', 'J': v, 'K': tx, 'L': round(v + tx, 2), 'O': '已作废' if NO[0] % 50 == 0 else '正常', 'P': '是'}

def start(src, tmp, name):
    W = f'{tmp}/{name}/'; shutil.rmtree(W, ignore_errors=True); os.makedirs(W)
    for f in (F1, F2): shutil.copy(f'{src}/{f}', W + f)
    return W, Office(trusted=(W,))

def part0(src, tmp):
    W, o = start(src, tmp, '另一台电脑 D盘_芊诺 账套')
    try:
        r = o.open(W + F2); k = settle(o, r); say(f'换文件夹、录入本没开：报表本更新链接（{k} 次读稳）', not errs(r), errs(r)); view(o, r, W + F1, 2026, 11); view(o, r, W + F1, 2026, 4, '之壹科技'); r.close(True)
    finally: o.close()

def part1(src, tmp):
    R = random.Random(5); W, o = start(src, tmp, '改过')
    try:
        e = o.open(W + F1, False); s = {n: SH(e, n) for n in ('资金台账', '销售单', '租赁单', '费用登记', '工资表', '手工凭证', '往来调整', '销项发票', '进项发票', '往来单位', '基础资料')}
        put(s['基础资料'], 19, {'A': '新加公司', 'B': '新加（深圳）有限公司', 'C': '91440300TEST00001X'}); put(s['基础资料'], 11, {'D': '新加公司银行', 'E': '银行', 'F': '新加公司'}); put(s['往来单位'], 4 + 228 + 1, {'A': '测试新客户', 'B': '客户'})
        z = s['资金台账']; b = endf(z, 'P'); insert(z, 4, b, {'A': D(2026, 1, 1), 'C': '插在最上面', 'D': '办公费', 'I': AC[0], 'K': 11.11}); insert(z, 900, b + 1, {'A': D(2026, 6, 2), 'C': '插在中间', 'D': '税费', 'I': '新加公司银行', 'K': 22.22}); insert(z, 901, b + 2, {}); z.Rows.removeByIndex(1499, 1); z.Rows.removeByIndex(9, 1)
        add(z, 'P', gen(R, '资金台账', 700)); x = s['销售单']; b = endf(x, 'M'); insert(x, 50, b, {'A': D(2026, 6, 9), 'C': '新加公司', 'D': '测试新客户', 'G': '手环', 'H': 10, 'J': 999.99}); x.Rows.removeByIndex(6, 1); add(x, 'M', gen(R, '销售单', 60))
        x = s['租赁单']; insert(x, 4, endf(x, 'S'), {'A': D(2026, 1, 2), 'C': '芊壹科技', 'D': CU[0], 'G': '荧光棒（租赁）', 'H': 1, 'J': 1234.5}); x.Rows.removeByIndex(99, 1); add(x, 'S', gen(R, '租赁单', 70))
        x = s['费用登记']; insert(x, 200, endf(x, 'L'), {'A': D(2026, 7, 31), 'C': SU[2], 'D': '房租', 'F': '知依科技', 'G': 12000, 'H': 12}); x.Rows.removeByIndex(29, 1); add(x, 'L', gen(R, '费用登记', 150))
        x = s['工资表']; x.Rows.removeByIndex(19, 1); add(x, 'Q', [{'A': D(2026 + (m > 12), (m - 1) % 12 + 1, 1), 'C': c, 'D': n, 'E': 5000 + m, 'I': 33.3, 'K': 400, 'L': 12.5, 'N': 900} for m in (12, 13, 14, 15) for n in PE for c in CO[:2] + ['新加公司']])
        add(s['往来调整'], 'J', [{'A': D(2026, 11, 5), 'C': '销售折让', 'D': CU[1], 'E': 1000, 'F': '租赁', 'G': '千依文化'}, {'A': D(2027, 2, 5), 'C': '坏账核销', 'D': CU[2], 'E': 555.55, 'G': '芊诺科技'}] * 8)
        add(s['手工凭证'], 'L', [{'A': D(2027, 1, 31), 'B': 7, 'C': '测试', 'D': '5602 管理费用', 'F': '公共', 'G': '之壹科技', 'H': 321.5}, {'A': D(2027, 1, 31), 'B': 7, 'C': '测试', 'D': '1122/2202 往来单位货款', 'E': SU[0], 'I': 321.5}])
        p = gen(R, '进项发票', 600); add(s['进项发票'], 'W', [{'A': '序号', 'F': '销方名称', 'H': '购买方名称', 'I': '开票日期', 'L': '价税合计'}] + p + p[:20] + [{'A': '合计', 'J': 1, 'K': 1, 'L': 99999}]); add(s['销项发票'], 'W', gen(R, '销项发票', 80))
        e.calculateAll(); say('录入本改完没有错误值', not errs(e), errs(e)); g = SH(e, '提示文字').getCellRangeByName('C2:D140').getDataArray(); red = {a: v for a, v in g if str(a).startswith(('红字_', '没公式_')) and v}
        say('没有红字、没有「没公式」的行', not red, red); save(e, W + 'x.xlsx'); e.close(True); os.replace(W + 'x.xlsx', W + F1)
        r = o.open(W + F2); settle(o, r); say('报表本更新后没有错误值', not errs(r), errs(r))
        for y, m, c in ((2026, 12, '知依科技'), (2027, 3, '新加公司'), (2028, 2, None)): g = view(o, r, W + F1, y, m, c)
        r.close(True)
    finally: o.close()

def part2(src, tmp):
    R = random.Random(9); W, o = start(src, tmp, '大量')
    try:
        e = o.open(W + F1, False)
        for n, c in (('资金台账', 4950), ('销售单', 1480), ('租赁单', 1480), ('费用登记', 1980), ('销项发票', 1480), ('进项发票', 5900)):
            ws = SH(e, n); f, _ = first(ws, IN(n)); add(ws, IN(n), gen(R, n, c - (f - 4), months=20))
        t0 = time.time(); e.calculateAll(); print('  录入本接近上限：整本重算', round(time.time() - t0, 1), '秒'); z = SH(e, '资金台账'); t0 = time.time()
        for r_ in (30, 2500, 4900): cell(z, f'N{r_}').String = '改'; 
        put(z, 2500, {'K': 5}); print('  改 1 格金额', round(time.time() - t0, 2), '秒'); g = SH(e, '提示文字').getCellRangeByName('C2:D140').getDataArray(); red = {a: v for a, v in g if str(a).startswith(('红字_', '没公式_')) and v}; say('大量数据没有红字', not red, red)
        save(e, W + 'x.xlsx'); e.close(True); os.replace(W + 'x.xlsx', W + F1); print('  录入本', round(os.path.getsize(W + F1) / 1e6, 1), 'MB')
        t0 = time.time(); r = o.open(W + F2); print('  报表本打开', round(time.time() - t0, 1), '秒'); settle(o, r); say('没有错误值', not errs(r), errs(r)); g = view(o, r, W + F1, 2027, 9, '芊壹科技')
        tx = {g.get((q, 1)): g.get((q, 6)) for q in range(23, 35)}; say('快到上限的表首页都提示了', all('快到取数上限' in str(tx[s]) for s in ('资金台账', '销售单', '租赁单', '费用登记', '销项发票', '进项发票')), tx); view(o, r, W + F1, 2028, 6)
        t0 = time.time(); put(SH(r, '首页'), 4, {'D': 5}); r.calculate(); print('  换月份', round(time.time() - t0, 1), '秒'); r.close(True)
    finally: o.close()

def part3(src, tmp):
    """超过上限 → 提示 → 照说明加长镜像；没公式的行；开着报表本插行"""
    R = random.Random(3); W, o = start(src, tmp, '超过上限')
    try:
        e = o.open(W + F1, False)
        for n, c in (('手工凭证', 0), ('往来调整', 430), ('销项发票', 1530)):
            if not c: continue
            ws = SH(e, n); f, _ = first(ws, IN(n)); add(ws, IN(n), gen(R, n, c - (f - 4)) if n != '往来调整' else [{'A': D(2027, 1 + q % 12, 5), 'C': '坏账核销', 'D': CU[2], 'E': 1.25, 'G': '芊诺科技'} for q in range(c)])
        ws = SH(e, '费用登记'); q = endf(ws, 'L'); put(ws, q + 1, {'A': D(2027, 1, 3), 'C': SU[0], 'D': '房租', 'G': 100}); e.calculateAll(); save(e, W + 'x.xlsx'); e.close(True); os.replace(W + 'x.xlsx', W + F1)
        r = o.open(W + F2); settle(o, r); g = live(r)('首页'); tx = {g.get((q, 1)): (g.get((q, 4)), g.get((q, 5)), g.get((q, 6))) for q in range(23, 35)}
        say('超过上限的提示了几行', tx['往来调整'][1] == 30 and tx['销项发票'][1] == 30 and '读不到' in tx['往来调整'][2], tx); say('没公式的行提示了', tx['费用登记'][0] == 1 and '没公式' in tx['费用登记'][2], tx['费用登记'])
        for m, cap in (('往来调整镜像', 400), ('销项镜像', 1500)):
            w = SH(r, m); a = w.getCellRangeByPosition(0, cap, 60, cap).RangeAddress; w.Rows.insertByIndex(cap + 1, 60); extend(w, cap + 1, 60)
        settle(o, r); g = live(r)('首页'); say('镜像加长 60 行以后不再提示', all(not g.get((q, 5)) for q in range(23, 35)), [g.get((q, 5)) for q in range(23, 35)])
        e = o.open(W + F1, False); ws = SH(e, '费用登记'); ws.Rows.removeByIndex(q, 1); save(e, W + 'x.xlsx'); e.close(True); os.replace(W + 'x.xlsx', W + F1); settle(o, r); view(o, r, W + F1, 2027, 12); r.close(True)
    finally: o.close()

if __name__ == '__main__':
    t0 = time.time(); os.makedirs(sys.argv[3], exist_ok=True); globals()['part' + sys.argv[1]](sys.argv[2], sys.argv[3]); print('第', sys.argv[1], '部分', round(time.time() - t0), '秒；不通过', BAD); sys.exit(1 if BAD else 0)
