"""scenario66v3.py <recalculated xlsx>: third revision, tried the way the client will use it — open once in
LibreOffice, type into the yellow cells, recalculate, and check the numbers:
1 one worker on 5 sites with 加班项目 and 扣款 (工资表 shows the 5 sites, overtime goes to that project, 扣款 is
  营业外收入); 2 加班项目 not among the row's sites (goes into an empty project slot); 3 all 8 slots taken (✗, spread by
  days); 4 欠薪抹零 0 / 1; 5 应付账款 本期起; 6 资金报表 月报 for 中国农业银行 (the bounced 2,992); 7 账户明细."""
import datetime
import os
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from linktest import Office, cell

path = sys.argv[1]
ROW = 404                   # first empty row of 考勤工资 in the 10.24 upload
K = ROW - 3                 # its row on _考 (n = ROW - 4, row = n + 1)
o = Office(trusted=[os.path.dirname(os.path.abspath(path))])
d = None
t0 = time.time()
bad = []


def log(*a):
    print(f'[{time.time() - t0:6.1f}s]', *a, flush=True)


def serial(y, m, dd):
    return (datetime.date(y, m, dd) - datetime.date(1899, 12, 30)).days


def errs(doc):
    out = {}
    for name in doc.Sheets.ElementNames:
        q = doc.Sheets.getByName(name).queryFormulaCells(4)
        if q.getCount():
            out[name] = q.RangeAddressesAsString[:300]
    return out


def setv(sheet, ref, v):
    c = d.Sheets.getByName(sheet).getCellRangeByName(ref)
    if v is None:
        c.setString('')
    elif isinstance(v, str):
        c.setString(v)
    else:
        c.setValue(v)


def g(sheet, ref):
    return cell(d, sheet, ref)


def calc(tag):
    t = time.time()
    d.calculateAll()
    e = errs(d)
    log(tag, 'calculateAll', round(time.time() - t, 1), 's; errors:', e or 'none')
    if e:
        bad.append((tag, 'errors', e))
    for ref in ('B23', 'C23'):
        if abs(g('资产负债表', ref) or 0) > 0.005:
            bad.append((tag, '资产负债表', ref, g('资产负债表', ref)))
    for ref in ('B28', 'C28'):
        if abs(g('利润表', ref) or 0) > 0.005:
            bad.append((tag, '利润表', ref, g('利润表', ref)))


def check(tag, got, want, tol=0.005):
    ok = abs((got or 0) - want) < tol if isinstance(want, (int, float)) else got == want
    print('   ', 'ok ' if ok else 'BAD', tag, got, '应为', want)
    if not ok:
        bad.append((tag, got, want))


def find(sheet, col, text, r0, r1):
    for r in range(r0, r1 + 1):
        if str(g(sheet, f'{col}{r}') or '').startswith(text):
            return r
    return None


SITES = [('德安养老中心', 3), ('九安架空层', 2), ('科创中心', 4), ('数字产业园', 1), ('邹桥派出所', 5)]
PCOL = ['D', 'F', 'H', 'J', 'L', 'N', 'P', 'R']
DCOL = ['E', 'G', 'I', 'K', 'M', 'O', 'Q', 'S']
AMT = ['R', 'U', 'X', 'AA', 'AD', 'AG', 'AJ', 'AM']
try:
    d = o.open(path, update=False)
    log('opened')
    calc('baseline')
    base = {'营业外': g('利润表', 'C9'), '人工': g('利润表', 'C14'), '管理': g('利润表', 'C20'), '净利润': g('利润表', 'C24')}
    pr = find('项目利润表', 'B', '邹桥派出所', 8, 67)
    base['邹桥人工'] = g('项目利润表', f'O{pr}')
    print('   baseline', base, '| 抹零合计', sum(g('_考', f'BL{r}') or 0 for r in range(2, 2002)))

    # 1) 5 sites, 加班项目 = the 5th, 扣款 50
    setv('考勤工资', f'A{ROW}', serial(2026, 9, 1))
    setv('考勤工资', f'B{ROW}', '金南水')
    for (p, n), pc, dc in zip(SITES, PCOL, DCOL):
        setv('考勤工资', f'{pc}{ROW}', p)
        setv('考勤工资', f'{dc}{ROW}', n)
    setv('考勤工资', f'U{ROW}', 500)
    setv('考勤工资', f'V{ROW}', '邹桥派出所')
    setv('考勤工资', f'W{ROW}', 50)
    setv('工资表', 'C3', serial(2026, 9, 1))
    calc('5 个工地＋加班项目＋扣款')
    days, price, cost, due = g('_考', f'G{K}'), g('_考', f'I{K}'), g('_考', f'BJ{K}'), g('_考', f'J{K}')
    print('   _考', K, '天数', days, '单价', price, '计成本', cost, '应发', due, '加班槽', g('_考', f'BI{K}'),
          '金额', [round(g('_考', f'{a}{K}') or 0, 2) for a in AMT], '未分摊', g('_考', f'L{K}'), '校验', g('_考', f'M{K}'))
    check('总天数', days, 15)
    check('加班槽', g('_考', f'BI{K}'), 5)
    check('计成本＝单价×天数＋加班', cost, round(price * 15 + 500, 2))
    check('应发＝计成本−扣款', due, round(cost - 50, 2))
    for i, (p, n) in enumerate(SITES):
        want = (cost - 500) * n / 15 + (500 if i == 4 else 0)
        check(f'金额{i + 1} {p}', g('_考', f'{AMT[i]}{K}'), want)
    check('未分摊', g('_考', f'L{K}'), 0)
    tr = None
    for r in range(7, 157):
        if g('工资表', f'B{r}') == '金南水' and abs((g('工资表', f'T{r}') or 0) - 15) < 0.01:
            tr = r
    print('   工资表 行', tr, [g('工资表', f'{c}{tr}') for c in 'DEFGHIJKLM'], '| 备注', g('工资表', f'AA{tr}'))
    check('工资表 第5个工地', g('工资表', f'L{tr}'), '邹桥派出所')
    check('工资表 第5个工地天数', g('工资表', f'M{tr}'), 5)
    check('利润表 本年营业外收入 +50', g('利润表', 'C9') - base['营业外'], 50)
    check('利润表 本年人工 +计成本', g('利润表', 'C14') - base['人工'], cost)
    check('利润表 本年净利润 −应发', g('利润表', 'C24') - base['净利润'], -due)
    check('项目利润表 邹桥派出所人工 +金额5', g('项目利润表', f'O{pr}') - base['邹桥人工'], g('_考', f'AD{K}'))

    # 2) 加班项目 not among the 5 sites -> the first empty slot (6)
    setv('考勤工资', f'V{ROW}', '抚州1号楼')
    calc('加班项目不在这一行')
    check('加班槽', g('_考', f'BI{K}'), 6)
    check('项目6 自动补上', g('_考', f'AE{K}'), '抚州1号楼')
    check('金额6＝加班', g('_考', f'AG{K}'), 500)
    check('金额5 只剩按天数', g('_考', f'AD{K}'), (cost - 500) * 5 / 15)
    print('   工资表', [g('工资表', f'{c}{tr}') for c in 'LMNO'], '| 备注', g('工资表', f'AA{tr}'))

    # 3) all 8 slots taken
    for i, p in enumerate(['抚州8号楼', '抚州2号楼', '星辰宾馆']):
        setv('考勤工资', f'{PCOL[5 + i]}{ROW}', p)
        setv('考勤工资', f'{DCOL[5 + i]}{ROW}', 1)
    setv('考勤工资', f'V{ROW}', '恒科华府')
    calc('8 个栏都满了')
    check('加班槽 -1', g('_考', f'BI{K}'), -1)
    print('   校验', g('_考', f'M{K}'), '| 数据校验 C4', g('数据校验', 'C4'))
    check('校验 ✗', str(g('_考', f'M{K}'))[:1], '✗')
    cost8 = g('_考', f'BJ{K}')
    check('按天数分（18 天）', g('_考', f'R{K}'), cost8 * 3 / 18)
    for c in PCOL[5:] + DCOL[5:] + ['A', 'B', 'U', 'V', 'W'] + PCOL[:5] + DCOL[:5]:
        setv('考勤工资', f'{c}{ROW}', None)
    calc('清掉测试行')
    check('净利润回到原来', g('利润表', 'C24'), base['净利润'])

    # 4) 欠薪抹零
    mo = sum(g('_考', f'BL{r}') or 0 for r in range(2, 2002))
    h7 = g('工资汇总', 'H7')
    setv('基本信息', 'B18', 0)
    calc('欠薪抹零 = 0')
    check('抹零合计 0', sum(g('_考', f'BL{r}') or 0 for r in range(2, 2002)), 0)
    print('   工资汇总 期末欠薪', h7, '->', g('工资汇总', 'H7'), '（差', round(g('工资汇总', 'H7') - h7, 2), '，抹零', round(mo, 2), '）')
    setv('基本信息', 'B18', 1)
    calc('欠薪抹零 = 1')
    check('工资汇总 期末欠薪回来', g('工资汇总', 'H7'), h7)

    # 5) 应付账款 本期起
    r = find('应付账款', 'B', '四川久远', 19, 168)
    for h3 in (serial(2025, 12, 1), serial(2023, 5, 1)):
        setv('应付账款', 'H3', h3)
        calc(f'应付账款 本期起 {h3}')
        print('   四川久远', {c: g('应付账款', f'{c}{r}') for c in 'DEFGTU'}, '| A15', str(g('应付账款', 'A15'))[:60])
        check('期末＝期初＋本期应付−本期已付', g('应付账款', f'G{r}'),
              g('应付账款', f'D{r}') + g('应付账款', f'E{r}') - g('应付账款', f'F{r}'))
        check('期末＝累计应付−累计已付', g('应付账款', f'G{r}'), g('应付账款', f'T{r}') - g('应付账款', f'U{r}'))
    setv('应付账款', 'H3', serial(2025, 12, 1))

    # 6) 资金报表 月报 2026-03 (农行 got the loan and a bounced 2,992)
    setv('资金报表', 'B3', '月报')
    setv('资金报表', 'D3', serial(2026, 3, 1))
    calc('资金报表 月报 2026-03')
    r = find('资金报表', 'A', '中国农业银行', 9, 14)
    print('   农行 3 月', {c: g('资金报表', f'{c}{r}') for c in 'DEFGHIJ'}, '|', g('资金报表', 'E89'))
    check('期末＝期初＋收入＋其他＋转入−支出−转出', g('资金报表', f'J{r}'),
          g('资金报表', f'D{r}') + g('资金报表', f'E{r}') + g('资金报表', f'F{r}') + g('资金报表', f'G{r}')
          - g('资金报表', f'H{r}') - g('资金报表', f'I{r}'))
    check('② 核对', str(g('资金报表', 'E89'))[:1], '✓')
    setv('资金报表', 'B3', '自定义')
    setv('资金报表', 'D3', serial(2026, 9, 1))

    # 7) 账户明细
    for acc in ('中国农业银行', '张滨微信', ''):
        setv('账户明细', 'B3', acc or None)
        calc(f'账户明细 {acc or "全部"}')
        print('   ', acc or '全部', {c: g('账户明细', f'{c}6') for c in 'DEFGHIJK'}, '|', g('账户明细', 'A7'))
        check('最后一笔余额＝期末', ('✓' in str(g('账户明细', 'A7'))), True)
    setv('账户明细', 'B3', '九江银行')
    calc('back')
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
print('ALL OK' if not bad else f'{len(bad)} BAD: {bad[:10]}')
sys.exit(1 if bad else 0)
