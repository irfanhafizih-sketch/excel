"""scenario69b.py <recalculated xlsx>: the 2026-11-08 revision (销售合同登记) tried the way she will use it — open once in
LibreOffice, type contracts, shipments, receipts and invoices for two new test customers, recalculate, and check:
1 a contract of three lines (two specs of one product, one product without spec), a one-line contract, a contract that is
  only prepaid; 销售登记 rows that only name the 合同号 (+ product / spec where the contract has several) and the quantity:
  客户、产品、规格、单位、单价 come from the contract; 已发货 / 未发货 per line; 合同合计、已发货、已收（含预付）、欠款、
  已开票、完成情况; the prepayment named to a contract stays with it (a shipment without contract is not paid with it);
  invoices by 合同号 and by 出库单号; the dropdown lists (open contracts, the contract's products and specs);
  the contract rows' checks; 数据校验 counts and list; 首页 reminder;
2 合同 结束 / 作废, an over-shipment, a row of another customer naming the contract, a product not in the contract,
  a product with several specs where the spec was not picked."""
import datetime
import os
import re
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from linktest import Office, cell
import r69b

path = sys.argv[1]
o = Office(trusted=[os.path.dirname(os.path.abspath(path))])
d = None
t0 = time.time()
bad = []
CON, L = r69b.CON, r69b.L


def log(*a):
    print(f'[{time.time() - t0:6.1f}s]', *a, flush=True)


def serial(m, dd):
    return (datetime.date(2026, m, dd) - datetime.date(1899, 12, 30)).days


def setv(sheet, ref, v):
    c = d.Sheets.getByName(sheet).getCellRangeByName(ref)
    if v is None:
        c.setString('')
    elif isinstance(v, str) and v.startswith('='):
        c.setFormula(v)
    elif isinstance(v, str):
        c.setString(v)
    else:
        c.setValue(v)


def row(sheet, r, values):
    for col, v in values.items():
        setv(sheet, f'{col}{r}', v)


def g(sheet, ref):
    return cell(d, sheet, ref)


def errs():
    out = {}
    for name in d.Sheets.ElementNames:
        q = d.Sheets.getByName(name).queryFormulaCells(4)
        if q.getCount():
            out[name] = q.RangeAddressesAsString[:300]
    return out


def calc(tag):
    t = time.time()
    d.calculateAll()
    e = errs()
    log(tag, 'calculateAll', round(time.time() - t, 1), 's; errors:', e or 'none')
    if e:
        bad.append((tag, 'errors', e))


def check(tag, got, want, tol=0.005):
    if isinstance(want, (int, float)) and not isinstance(want, bool):
        ok = isinstance(got, (int, float)) and abs(got - want) < tol
    elif isinstance(want, str) and want.endswith('*'):
        ok = isinstance(got, str) and got.startswith(want[:-1])
    elif isinstance(want, list):
        ok = [(x if x != '' else None) for x in got] == want
    else:
        ok = (got if got != '' else None) == want
    print('   ', 'ok ' if ok else 'BAD', tag, repr(got), '应为', repr(want))
    if not ok:
        bad.append((tag, got, want))


def unit_row(name):
    for r in range(2, 302):
        if g('_位', f'B{r}') == name:
            return r
    return None


try:
    d = o.open(path, update=False)
    calc('as delivered')
    print('-- as delivered: her contract BF261103-099 (prefilled from 销售登记 row 5)')
    check('合同 5 已发货数量', g(CON, 'N5'), 2800)
    check('合同 5 合同合计', g(CON, 'P5'), 36400)
    check('合同 5 已发货金额', g(CON, 'Q5'), 36400)
    check('合同 5 问题', g(CON, 'V5'), '✓')
    check('销售登记 5 合同总金额（按合同）', g('销售登记', 'P5'), 36400)
    check('销售登记 5 已收款（Q5 补回公式）', isinstance(g('销售登记', 'Q5'), (int, float)), True)
    print('    her contract 5 status:', g(CON, 'R5'), g(CON, 'S5'), g(CON, 'T5'), g(CON, 'U5'))
    x_before = g('数据校验', 'C4')
    b39_before = int(re.search(r'(\d+) 行要改', g('首页', 'B39')).group(1))

    # ---- 1
    row('往来单位', 63, {'A': '测试客户丙', 'B': '客户'})
    row('往来单位', 64, {'A': '测试客户丁', 'B': '客户'})
    contracts = {
        6: {'A': serial(10, 10), 'B': '测试客户丙', 'C': 'HT-T1', 'D': '产品A', 'E': '58-19', 'F': 100, 'G': '件', 'H': 40,
            'J': '含税', 'K': '15天'},
        7: {'C': 'HT-T1', 'D': '产品A', 'E': '58-22', 'F': 50, 'G': '件', 'H': 42},
        8: {'C': 'HT-T1', 'D': '产品B', 'F': 10, 'G': '套', 'H': 100},
        9: {'A': serial(10, 12), 'B': '测试客户丙', 'C': 'HT-T2', 'D': '产品C', 'F': 20, 'G': '件', 'H': 50},
        10: {'A': serial(10, 25), 'B': '测试客户丙', 'C': 'HT-T3', 'D': '产品D', 'F': 100, 'G': '件', 'H': 10},
        11: {'A': serial(10, 26), 'B': '测试客户丙', 'D': '产品E', 'F': 5, 'H': 1},
        12: {'C': 'HT-T4', 'D': '产品F', 'F': 1, 'H': 1},
        13: {'A': serial(10, 27), 'B': '不存在的客户', 'C': 'HT-T5', 'D': '产品G', 'F': 1, 'H': 1},
        14: {'A': serial(10, 28), 'B': '测试客户丙', 'C': 'HT-T6', 'D': '产品H', 'E': 'X1', 'F': 1, 'H': 1},
        15: {'C': 'HT-T6', 'D': '产品H', 'E': 'X1', 'F': 2, 'H': 1},
        16: {'A': serial(10, 28), 'B': '测试客户丙', 'C': 'HT-T7', 'D': '产品I', 'F': 1, 'H': 1, 'M': '暂停'},
    }
    for r, vals in contracts.items():
        row(CON, r, vals)
    cash = [(43, 10, 11, '预付 HT-T1', 3000, 'HT-T1'), (44, 10, 21, '货款', 1500, None),
            (45, 10, 26, '预付 HT-T3', 800, 'HT-T3'), (46, 10, 27, '写错合同号', 50, 'HT-XX')]
    for r, m, dd, memo, inc, ref in cash:
        row('资金台帐', r, {'A': serial(m, dd), 'B': '工行公户', 'C': '收客户货款', 'D': '测试客户丙', 'E': memo, 'F': inc,
                          'H': ref})
    # shipments: only what she types; 客户 / 产品 / 规格 / 单位 / 单价 stay the light-green defaults
    row('销售登记', 9, {'A': serial(10, 15), 'C': 'HT-T1', 'D': '产品A', 'E': '58-19', 'F': 60, 'L': 'CK-1'})
    row('销售登记', 10, {'A': serial(10, 16), 'C': 'HT-T2', 'F': 20, 'L': 'CK-2'})
    row('销售登记', 11, {'A': serial(10, 20), 'C': 'HT-T1', 'D': '产品B', 'F': 10, 'L': 'CK-3'})
    row('销售登记', 12, {'A': serial(10, 24), 'B': '测试客户丙', 'D': '产品W', 'F': 10, 'H': 100})
    row('发票登记', 10, {'A': serial(10, 22), 'B': '开出', 'C': '测试客户丙', 'G': 3400, 'I': 'HT-T1'})
    row('发票登记', 11, {'A': serial(10, 23), 'B': '开出', 'C': '测试客户丙', 'G': 1000, 'I': 'CK-2'})
    calc('scenario 1')

    print('-- 1a 销售登记 takes the contract data')
    exp = {'B9': '测试客户丙', 'G9': '件', 'H9': 40, 'I9': 2400, 'P9': 7100, 'Q9': 2400, 'R9': 0, 'S9': '已开立', 'T9': '✓',
           'B10': '测试客户丙', 'D10': '产品C', 'E10': None, 'G10': '件', 'H10': 50, 'I10': 1000, 'P10': 1000, 'Q10': 1000,
           'R10': 0, 'S10': '已开立', 'T10': '✓',
           'B11': '测试客户丙', 'E11': None, 'G11': '套', 'H11': 100, 'I11': 1000, 'Q11': 1000, 'R11': 0, 'T11': '✓',
           'I12': 1000, 'P12': None, 'Q12': 150, 'R12': 850, 'S12': '未开立', 'T12': '✓'}
    for ref, want in exp.items():
        check(f'销售登记 {ref}', g('销售登记', ref), want)
    print('-- 1b 销售合同登记 follows shipments, money, invoices')
    exp = {'I6': 4000, 'I7': 2100, 'I8': 1000,
           'N6': 60, 'O6': 40, 'N7': 0, 'O7': 50, 'N8': 10, 'O8': 0, 'N9': 20, 'O9': 0, 'N10': 0, 'O10': 100,
           'P6': 7100, 'Q6': 3400, 'R6': 3400, 'S6': 3700, 'T6': 3400, 'U6': '部分发货、部分付款、部分开票',
           'P7': None, 'S7': None, 'U7': None,
           'P9': 1000, 'Q9': 1000, 'R9': 1000, 'S9': 0, 'T9': 1000, 'U9': '✓ 已完成（已发货、已付款、已开票）',
           'P10': 1000, 'Q10': 0, 'R10': 800, 'S10': 200, 'T10': 0, 'U10': '未发货、已预付、未开票',
           'V6': '✓', 'V7': '✓', 'V8': '✓', 'V9': '✓', 'V10': '✓',
           'V11': '✗ 没填合同号*', 'V12': '✗ 合同第一行要填合同日期', 'V13': '✗ 「不存在的客户」不在【往来单位】里*',
           'V14': '⚠ 同一个合同里产品、规格一样的有两行*', 'V15': '⚠ 同一个合同里产品、规格一样的有两行*',
           'V16': '⚠ 合同状态只填作废、结束*'}
    for ref, want in exp.items():
        check(f'{CON} {ref}', g(CON, ref), want)
    print('-- 1c money named to a contract')
    check('资金台帐 46 写错合同号', g('资金台帐', 'N46'), '⚠ 关联单号「HT-XX」在【销售合同登记】【销售登记】里都没有*')
    for r in (43, 45):
        n = g('资金台帐', f'N{r}') or ''
        check(f'资金台帐 {r} 合同号认得', n.startswith('⚠ 关联单号') or n.startswith('✗'), False)
    u = unit_row('测试客户丙')
    check('_位 合同预留（HT-T3 的预付）', g('_位', f'BA{u}'), 800)
    check('_位 收款池（不含预留）', g('_位', f'AW{u}'), 1550)
    check('_位 应收', g('_位', f'Y{u}'), 50)
    left = sum(g('销售登记', f'R{r}') or 0 for r in range(9, 13))
    check('未收合计－合同预留＝应收', round(left - 800, 2), 50)
    print('-- 1d dropdown lists')
    check('合同下拉（没发完的）', [g('_合', f'{L["olist"]}{r}') for r in range(2, 7)], ['HT-T1', 'HT-T3', 'HT-T6', 'HT-T7', None])
    check('产品清单', [g('_合', f'{L["plist"]}{r}') for r in range(2, 10)],
          ['抽油杆接箍', '产品A', '产品B', '产品C', '产品D', '产品H', '产品I', None])
    check('规格清单', [g('_合', f'{L["slist"]}{r}') for r in range(2, 11)],
          ['1-1/16-10UN', '58-19', '58-22', None, None, None, 'X1', 'X1', None])
    check('销售登记 9 的产品下拉（几个、从第几个）', [g('_销', 'AV6'), g('_销', 'AW6')], [2, 2])
    check('销售登记 9 的规格下拉（几个、从第几个）', [g('_销', 'AZ6'), g('_销', 'BA6')], [2, 2])
    pl, sl = L['plist'], L['slist']
    # the 销售登记 row 9 dropdown formulas (UNO formulas: ; between arguments, $'表'.A1 references)
    setv('_合', 'CA1', f"=ROWS(IF($'_销'.$AV6>0;OFFSET($'_合'.${pl}$2;$'_销'.$AW6-1;0;$'_销'.$AV6;1);$'_合'.${pl}$1505))")
    setv('_合', 'CA2', f"=INDEX(IF($'_销'.$AV6>0;OFFSET($'_合'.${pl}$2;$'_销'.$AW6-1;0;$'_销'.$AV6;1);$'_合'.${pl}$1505);2)")
    setv('_合', 'CA3', f"=INDEX(IF($'_销'.$AZ6>0;OFFSET($'_合'.${sl}$2;$'_销'.$BA6-1;0;$'_销'.$AZ6;1);$'_合'.${sl}$1505);2)")
    setv('_合', 'CA4', '=ROWS(合同列表)')
    calc('dropdown formulas')
    check('产品下拉 行数', g('_合', 'CA1'), 2)
    check('产品下拉 第 2 个', g('_合', 'CA2'), '产品B')
    check('规格下拉 第 2 个', g('_合', 'CA3'), '58-22')
    check('合同列表 个数', g('_合', 'CA4'), 4)
    for ref in ('CA1', 'CA2', 'CA3', 'CA4'):
        setv('_合', ref, None)
    print('-- 1e 数据校验 and 首页')
    check('数据校验 合同 ✗', g('数据校验', 'C9'), 3)
    check('数据校验 合同 ⚠', g('数据校验', 'E9'), 3)
    check('数据校验 合同 右边没公式', g('数据校验', 'F9'), 0)
    check('数据校验 ✗ 合计多了 3', g('数据校验', 'C4'), x_before + 3)
    check('数据校验 ④ 标题', g('数据校验', 'B459'), '销售合同登记：共 6 行有问题')
    check('数据校验 ④ 行号', [g('数据校验', f'D{r}') for r in range(460, 467)], [11, 12, 13, 14, 15, 16, None])
    check('数据校验 ④ 表名', g('数据校验', 'C460'), CON)
    check('数据校验 ④ 内容', g('数据校验', 'G465'), 'HT-T7｜测试客户丙｜产品I')
    check('数据校验 打印到', g('数据校验', 'AZ1'), 465)
    check('首页 登记表要改的含合同', g('首页', 'B39'), f'登记表有 {b39_before + 3} 行要改*')
    check('首页 合同提醒', g('首页', 'B47'), '销售合同：还没发完 4 个*')

    # ---- 2
    row(CON, 6, {'M': '结束'})
    row(CON, 10, {'M': '作废'})
    row('销售登记', 13, {'A': serial(10, 28), 'C': 'HT-T2', 'F': 5, 'L': 'CK-4'})
    row('销售登记', 14, {'A': serial(10, 28), 'B': '测试客户丁', 'C': 'HT-T6', 'D': '产品H', 'E': 'X1', 'F': 1, 'H': 1})
    row('销售登记', 15, {'A': serial(10, 28), 'C': 'HT-T7', 'D': '产品Z', 'F': 1, 'H': 5})
    row('销售登记', 16, {'A': serial(10, 28), 'C': 'HT-T6', 'D': '产品H', 'F': 1})
    calc('scenario 2')
    print('-- 2 结束、作废、超发、别家客户、合同没有的产品、没选规格')
    exp = {'P6': 7100, 'Q6': 3400, 'R6': 3400, 'S6': 0, 'T6': 3400, 'U6': '✓ 已完成（已发货、已付款、已开票）（已结束）',
           'N10': None, 'O10': None, 'P10': None, 'R10': None, 'S10': None, 'U10': '作废', 'V10': 'ℹ 作废',
           'N9': 25, 'O9': -5, 'P9': 1000, 'Q9': 1250, 'R9': 1000, 'S9': 250, 'T9': 1000, 'U9': '已发货、部分付款、部分开票',
           'V9': '⚠ 发货超过合同数量（合同 20，已发 25）', 'N14': 0, 'O14': 1}
    for ref, want in exp.items():
        check(f'{CON} {ref}', g(CON, ref), want)
    exp = {'I13': 250, 'P13': 1000, 'Q12': 950, 'R12': 50, 'Q13': 0, 'R13': 250,
           'T13': '⚠ 这一项发货超过合同数量（合同 20，已发 25）', 'T10': '⚠ 这一项发货超过合同数量*',
           'T14': '✗ 合同「HT-T6」在【销售合同登记】是「测试客户丙」的，这一行的客户不一样',
           'B15': '测试客户丙', 'T15': '⚠ 合同「HT-T7」里没有这个产品*',
           'E16': None, 'H16': None, 'T16': '⚠ 这个产品合同里有几个规格*'}
    for ref, want in exp.items():
        check(f'销售登记 {ref}', g('销售登记', ref), want)
    check('_位 合同预留（作废后放回）', g('_位', f'BA{u}'), 0)
    check('合同下拉', [g('_合', f'{L["olist"]}{r}') for r in range(2, 4)], ['HT-T6', None])
    check('数据校验 合同 ✗', g('数据校验', 'C9'), 3)
    check('数据校验 合同 ⚠', g('数据校验', 'E9'), 4)
    check('首页 合同提醒', g('首页', 'B47'), '销售合同：还没发完 1 个，发完了还没收清*')
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
print('ALL OK' if not bad else f'{len(bad)} BAD: {bad}')
sys.exit(1 if bad else 0)
