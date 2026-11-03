"""scenario69.py <recalculated xlsx>: the 2026-11-03 revision tried the way she will use it — open once in LibreOffice,
type rows into the input sheets (after the example rows), recalculate, and check the numbers against what they must be:
1 two credit cards: swipe 6000 from card A into 工行 (fee 36), pay card B off from 工行, spend 300 on card A, pay card A
  2000 — card balances, 首页 信用卡还欠, 可用资金 without the cards, 资金日报 / 资金月报 信用卡 lines, 资金计划;
2 a customer with three contracts: a receipt naming contract HT-B, an unnamed one, one naming a contract that does not
  exist, a 待定价 row, a 扣款 row — 合同总金额, 已收 / 未收 per row (they add up to his 应收), 发票状态 (by hand, from
  发票登记 by 合同号 and by 出库单号, 不开票);
3 a supplier with an opening balance, a 退货 row, a 待定价 row and one payment — 已付 / 未付, 发票状态 by 入库单号;
  a supplier set to 不要 invoices — 不开票;
4 the example rows (as delivered) and a 合同号 used by two customers (⚠)."""
import datetime
import os
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from linktest import Office, cell

path = sys.argv[1]
o = Office(trusted=[os.path.dirname(os.path.abspath(path))])
d = None
t0 = time.time()
bad = []


def log(*a):
    print(f'[{time.time() - t0:6.1f}s]', *a, flush=True)


def serial(m, dd):
    return (datetime.date(2026, m, dd) - datetime.date(1899, 12, 30)).days


def setv(sheet, ref, v):
    c = d.Sheets.getByName(sheet).getCellRangeByName(ref)
    if v is None:
        c.setString('')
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
    else:
        ok = (got if got != '' else None) == want
    print('   ', 'ok ' if ok else 'BAD', tag, repr(got), '应为', repr(want))
    if not ok:
        bad.append((tag, got, want))


def find(sheet, col, text, r0, r1):
    for r in range(r0, r1 + 1):
        if str(g(sheet, f'{col}{r}') or '').startswith(text):
            return r
    return None


try:
    d = o.open(path, update=False)
    calc('as delivered')
    print('-- example rows as delivered')
    exp = {('销售登记', 'P5'): 77500, ('销售登记', 'Q5'): 18500, ('销售登记', 'R5'): 59500, ('销售登记', 'S5'): '已开立',
           ('销售登记', 'P7'): 12000, ('销售登记', 'Q7'): 12000, ('销售登记', 'R7'): 0, ('销售登记', 'S7'): '未开立',
           ('销售登记', 'Q6'): None, ('销售登记', 'S6'): '已开立', ('销售登记', 'Q8'): None, ('销售登记', 'S8'): '已开立',
           ('销售登记', 'Q3'): 30500, ('销售登记', 'R3'): 59500,
           ('采购登记', 'N5'): 0, ('采购登记', 'O5'): 1360, ('采购登记', 'P5'): '不开票',
           ('采购登记', 'N6'): 5000, ('采购登记', 'O6'): 5500, ('采购登记', 'P6'): '已开立',
           ('采购登记', 'N7'): None, ('采购登记', 'P7'): '未开立', ('采购登记', 'N8'): 0, ('采购登记', 'O8'): 8500,
           ('采购登记', 'P8'): '未开立', ('资金台帐', 'N5'): '✓'}
    for (sh, ref), want in exp.items():
        check(f'{sh}!{ref}', g(sh, ref), want)
    x_before, neg_before = g('数据校验', 'C4'), g('数据校验', 'C33')
    avail_before = g('首页', 'C8')

    # ---- 1 credit cards
    row('基础资料', 20, {'A': '测试信用卡A', 'B': '信用卡', 'C': -1000})
    row('基础资料', 21, {'A': '测试信用卡B', 'B': '信用卡', 'C': -5000})
    cards = [(10, 20, '测试信用卡A', '内部转账', None, '刷卡转到工行公户', None, 6000),
            (10, 20, '工行公户', '内部转账', None, '信用卡A刷卡到账', 6000, None),
            (10, 20, '工行公户', '手续费', None, '刷卡手续费', None, 36),
            (10, 21, '工行公户', '内部转账', None, '还信用卡B', None, 5000),
            (10, 21, '测试信用卡B', '内部转账', None, '工行还款', 5000, None),
            (10, 22, '测试信用卡A', '办公费', None, '刷卡买打印纸', None, 300),
            (10, 25, '工行公户', '内部转账', None, '还信用卡A 第一笔', None, 2000),
            (10, 25, '测试信用卡A', '内部转账', None, '工行还款', 2000, None)]
    # ---- 2 / 3 customers and suppliers
    row('往来单位', 70, {'A': '测试客户甲', 'B': '客户', 'H': 1000})
    row('往来单位', 71, {'A': '测试供应商乙', 'B': '供应商', 'I': 500})
    row('往来单位', 72, {'A': '测试供应商丙', 'B': '供应商', 'L': '不要'})
    sales = [(20, 10, 10, 'HT-A', '产品X', 10, 100, None, None, None),
             (21, 10, 11, 'HT-A', '产品Y', None, None, 2000, None, 'CK-21'),
             (22, 10, 12, 'HT-B', '产品Z', None, None, 3000, '已开立', None),
             (23, 10, 13, 'HT-B', '产品W', 5, None, None, None, None),
             (24, 10, 14, 'HT-A', '质量扣款', None, None, -200, None, None),
             (25, 10, 15, 'HT-C', '产品V', None, None, 1500, '不开票', None),
             (26, 10, 16, None, '产品U', None, None, 800, None, 'CK-26')]
    for r, m, dd, ht, prod, qty, price, amt, inv, ck in sales:
        row('销售登记', r, {'A': serial(m, dd), 'B': '测试客户甲', 'C': ht, 'D': prod, 'F': qty, 'H': price, 'I': amt,
                          'K': inv, 'L': ck})
    cash = [(10, 16, '工行公户', '收客户货款', '测试客户甲', '付 HT-B', 2500, None, 'HT-B'),
             (10, 17, '工行公户', '收客户货款', '测试客户甲', '货款', 1500, None, None),
             (10, 17, '工行公户', '收客户货款', '测试客户甲', '写错合同号', 100, None, 'HT-X'),
             (10, 18, '工行公户', '付供应商货款', '测试供应商乙', '货款', None, 1000, None)] + cards
    for i, c in enumerate(cash):
        m, dd, acct, cat, unit, memo, inc, out = c[:8]
        row('资金台帐', 30 + i, {'A': serial(m, dd), 'B': acct, 'C': cat, 'D': unit, 'E': memo, 'F': inc, 'G': out,
                               'H': c[8] if len(c) > 8 else None})
    purchases = [(20, 10, 10, '测试供应商乙', 'RK-1', '物料A', 2, 300, None, None),
                 (21, 10, 11, '测试供应商乙', 'RK-2', '物料B', None, None, 900, '已开立'),
                 (22, 10, 12, '测试供应商乙', 'RK-3', '退货', None, None, -100, None),
                 (23, 10, 13, '测试供应商乙', 'RK-4', '物料C', 3, None, None, None),
                 (24, 10, 14, '测试供应商乙', 'RK-5', '物料D', None, None, 400, None),
                 (25, 10, 14, '测试供应商丙', 'RK-9', '物料E', None, None, 50, None)]
    for r, m, dd, unit, rk, name, qty, price, amt, inv in purchases:
        row('采购登记', r, {'A': serial(m, dd), 'B': unit, 'C': rk, 'D': name, 'F': qty, 'H': price, 'I': amt, 'K': inv})
    row('发票登记', 20, {'A': serial(10, 18), 'B': '开出', 'C': '测试客户甲', 'G': 3000, 'I': 'HT-A'})
    row('发票登记', 21, {'A': serial(10, 18), 'B': '开出', 'C': '测试客户甲', 'G': 800, 'I': 'CK-26'})
    row('发票登记', 22, {'A': serial(10, 19), 'B': '收到', 'C': '测试供应商乙', 'G': 400, 'I': 'RK-5'})
    calc('scenario')

    print('-- 1 credit cards')
    a_last = 34 + 7          # the last row of card A
    check('资金台帐 信用卡A 最后余额', g('资金台帐', f'K{a_last}'), -5300)
    check('资金台帐 信用卡B 还清', g('资金台帐', 'K38'), 0)
    check('资金台帐 刷卡、还款行没问题', [g('资金台帐', f'N{r}') for r in range(34, 42)], ['✓'] * 8)
    check('首页 信用卡还欠', g('首页', 'C10'), 5300)
    check('首页 可用资金不含信用卡', g('首页', 'C8'), round(avail_before + 6000 - 36 - 5000 - 2000 - 1000 + 2500 + 1500 + 100, 2))
    check('首页 手上承兑不含信用卡', g('首页', 'G8'), 15000)
    labels = [g('首页', f'{c}{r}') for r in range(11, 16) for c in 'BFJ']
    check('首页 账户名后面写（信用卡）', [x for x in labels if x and '信用卡' in x], ['测试信用卡A（信用卡）', '测试信用卡B（信用卡）'])
    r = find('资金日报', 'B', '信用卡合计', 7, 24)
    check('资金日报 有信用卡合计行', bool(r), True)
    if r:
        check('资金日报 信用卡 昨日余额', g('资金日报', f'D{r}'), -7300)
        check('资金日报 信用卡 今日收入（还款）', g('资金日报', f'E{r}'), 2000)
        check('资金日报 信用卡 今日余额', g('资金日报', f'G{r}'), -5300)
        check('资金日报 信用卡 本月支出', g('资金日报', f'I{r}'), 6300)
        check('资金日报 信用卡合计在全公司之前', g('资金日报', f'B{r + 1}'), '全公司实际收支')
    rp = find('资金日报', 'B', '手上票据', 7, 24)
    check('资金日报 手上票据不含信用卡', g('资金日报', f'G{rp}'), 15000)
    r = find('资金月报', 'A', '信用卡合计', 7, 23)
    check('资金月报 有信用卡合计行', bool(r), True)
    if r:
        check('资金月报 信用卡 月初', g('资金月报', f'D{r}'), -6000)
        check('资金月报 信用卡 本月收入（还款）', g('资金月报', f'E{r}'), 7000)
        check('资金月报 信用卡 本月支出（刷卡、消费）', g('资金月报', f'F{r}'), 6300)
        check('资金月报 信用卡 月末', g('资金月报', f'G{r}'), -5300)
        check('资金月报 信用卡合计 说明', g('资金月报', f'H{r}'), '还欠 5,300.00')
    ra = find('资金月报', 'A', '测试信用卡A', 7, 23)
    rb = find('资金月报', 'A', '测试信用卡B', 7, 23)
    check('资金月报 信用卡A 说明', g('资金月报', f'H{ra}'), '还欠 5,300.00')
    check('资金月报 信用卡B 说明', g('资金月报', f'H{rb}'), '还清了')
    rp = find('资金月报', 'A', '手上票据', 7, 23)
    check('资金月报 手上票据不含信用卡', g('资金月报', f'G{rp}'), 15000)
    check('资金计划 手上票据不含信用卡', g('资金计划', 'C11'), 15000)
    check('资金计划 可用资金不含信用卡', g('资金计划', 'C5'), g('首页', 'C8'))
    check('数据校验 负数余额的账户不算信用卡', g('数据校验', 'C33'), neg_before)

    print('-- 2 customer: contracts, receipts spread over the rows, invoices')
    exp_s = {20: (2800, 800, 200, '已开立'), 21: (2800, 0, 2000, '已开立'), 22: (3000, 2500, 500, '已开立'),
             23: (3000, None, None, '未开立'), 24: (2800, None, None, '已开立'), 25: (1500, 0, 1500, '不开票'),
             26: (None, 0, 800, '已开立')}
    for r, (tot, got, left, inv) in exp_s.items():
        check(f'销售登记 {r} 合同总金额', g('销售登记', f'P{r}'), tot)
        check(f'销售登记 {r} 已收', g('销售登记', f'Q{r}'), got)
        check(f'销售登记 {r} 未收', g('销售登记', f'R{r}'), left)
        check(f'销售登记 {r} 发票状态', g('销售登记', f'S{r}'), inv)
    check('销售登记 23 问题：还没定价', g('销售登记', 'T23'), '⚠ 还没定价*')
    u = find('客户往来', 'B', '测试客户甲', 7, 308)
    total_left = sum(v[2] or 0 for v in exp_s.values())
    check('未收加起来＝这家的应收（5000）', total_left, 5000)
    ar = [g('_位', f'Y{r}') for r in range(2, 302) if g('_位', f'B{r}') == '测试客户甲'][0]
    check('_位 应收', ar, 5000)
    check('资金台帐 收货款填 HT-B 没问题', g('资金台帐', 'N30'), '✓')
    check('资金台帐 填了找不到的合同号', g('资金台帐', 'N32'), '⚠ 关联单号「HT-X」在【销售登记】里没有这家客户的这个合同号*')

    print('-- 3 suppliers')
    exp_p = {20: (600, 0, '未开立'), 21: (0, 900, '已开立'), 22: (None, None, '未开立'), 23: (None, None, '未开立'),
             24: (0, 400, '已开立'), 25: (0, 50, '不开票')}
    for r, (paid, left, inv) in exp_p.items():
        check(f'采购登记 {r} 已付', g('采购登记', f'N{r}'), paid)
        check(f'采购登记 {r} 未付', g('采购登记', f'O{r}'), left)
        check(f'采购登记 {r} 发票状态', g('采购登记', f'P{r}'), inv)
    ap = [g('_位', f'Z{r}') for r in range(2, 302) if g('_位', f'B{r}') == '测试供应商乙'][0]
    check('_位 应付（乙）＝未付加起来', ap, 1300)
    check('数据校验 ✗ 没有多出来', g('数据校验', 'C4'), x_before)

    print('-- 4 a 合同号 used by two customers')
    row('销售登记', 27, {'A': serial(10, 19), 'B': '示例客户', 'C': 'HT-A', 'D': '产品T', 'I': 100})
    calc('two customers on HT-A')
    check('销售登记 27 问题：合同号两家客户', g('销售登记', 'T27'), '⚠ 合同号「HT-A」还有别的客户的行*')
    check('销售登记 20 问题：合同号两家客户', g('销售登记', 'T20'), '⚠ 合同号「HT-A」还有别的客户的行*')
    check('合同总金额 两家一起算', g('销售登记', 'P20'), 2900)
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
print('ALL OK' if not bad else f'{len(bad)} BAD: {bad}')
sys.exit(1 if bad else 0)
