"""scenario66.py <recalculated xlsx>: open once in LibreOffice, then try the things the user types (search box, periods,
tax mode, a year after 2030), recalculating after each and checking errors / balances."""
import os, sys, time, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from linktest import Office, cell

path = sys.argv[1]
o = Office(trusted=[os.path.dirname(os.path.abspath(path))])
d = None
t0 = time.time()
def log(*a):
    print(f'[{time.time() - t0:6.1f}s]', *a, flush=True)

def serial(y, m, dd):
    return (datetime.date(y, m, dd) - datetime.date(1899, 12, 30)).days

def errs(doc):
    out = {}
    for name in doc.Sheets.ElementNames:
        sh = doc.Sheets.getByName(name)
        q = sh.queryFormulaCells(4)       # FormulaResult.ERROR
        n = q.getCount()
        if n:
            out[name] = q.RangeAddressesAsString[:300]
    return out

def show(doc, sheet, refs):
    return ' | '.join(f'{r}={cell(doc, sheet, r)!s:.60}' for r in refs)

def block(doc, sheet, r0, r1, cols):
    for r in range(r0, r1 + 1):
        vals = []
        for c in cols:
            v = cell(doc, sheet, f'{c}{r}')
            if v not in (None, '', 0, 0.0):
                vals.append(f'{c}{r}={str(round(v, 2) if isinstance(v, float) else v)[:40]}')
        if vals:
            print('   ', ' | '.join(vals))

def setv(doc, sheet, ref, v):
    c = doc.Sheets.getByName(sheet).getCellRangeByName(ref)
    if v is None:
        c.setString('')
    elif isinstance(v, str):
        c.setString(v)
    else:
        c.setValue(v)

def calc(doc, tag):
    t = time.time(); doc.calculateAll(); log(tag, 'calculateAll', round(time.time() - t, 1), 's; errors:', errs(doc) or 'none')

try:
    d = o.open(path, update=False)
    log('opened')
    calc(d, 'baseline')
    print(' 利润表 (实缴)'); block(d, '利润表', 3, 40, 'ABC')
    print(' 资负', show(d, '资产负债表', ['B23', 'C23', 'C24']), '| 校验', show(d, '数据校验', ['C4', 'F4']))

    # 1) 工资汇总 search box
    for key in ('梅', '梅秀刚', '不存在的人'):
        setv(d, '工资汇总', 'L3', key)
        calc(d, f'工资汇总 L3={key}')
        print('   ', show(d, '工资汇总', ['A5', 'A7', 'F7', 'G7', 'H7', 'B8', 'B9', 'B10', 'B11', 'B12', 'K29', 'N31']))
        block(d, '工资汇总', 26, 34, 'KLMNOPQ')
    setv(d, '工资汇总', 'L3', None)

    # 2) 项目利润表 with a period
    for (a, b) in (((2026, 1, 1), (2026, 9, 30)), ((2023, 1, 1), None), ((2025, 7, 1), (2025, 12, 31))):
        setv(d, '项目利润表', 'C3', serial(*a))
        setv(d, '项目利润表', 'F3', serial(*b) if b else None)
        calc(d, f'项目利润表 起={a} 止={b}')
        print('   ', show(d, '项目利润表', ['G3', 'G5', 'G7', 'O7', 'Q7']))
        block(d, '项目利润表', 72, 81, 'BF')
    setv(d, '项目利润表', 'C3', None); setv(d, '项目利润表', 'F3', None)

    # 3) 费用分摊 after 2030
    setv(d, '费用分摊', 'C3', 2032)
    calc(d, '费用分摊 C3=2032')
    block(d, '费用分摊', 1, 13, 'ABCDEFGHIJKLMNOP')
    setv(d, '费用分摊', 'C3', 2025)

    # 4) 税金口径 = 估算
    setv(d, '基本信息', 'B17', '估算')
    setv(d, '项目利润表', 'C3', serial(2026, 1, 1)); setv(d, '项目利润表', 'F3', serial(2026, 9, 30))
    calc(d, '税金口径=估算')
    print(' 资负', show(d, '资产负债表', ['B23', 'C23', 'C24', 'D14', 'E14', 'F14', 'B15', 'C15']))
    print(' 校验', show(d, '数据校验', ['C4', 'F4', 'C40']))
    block(d, '项目利润表', 72, 81, 'BF')
    print(' 利润表 (估算)'); block(d, '利润表', 3, 40, 'ABC')
    setv(d, '基本信息', 'B17', '实缴')
    setv(d, '项目利润表', 'C3', None); setv(d, '项目利润表', 'F3', None)
    calc(d, 'back to 实缴')
    print(' 资负', show(d, '资产负债表', ['B23', 'C23', 'C24']))
finally:
    if d is not None:
        try: d.close(True)
        except Exception: pass
    o.close()
