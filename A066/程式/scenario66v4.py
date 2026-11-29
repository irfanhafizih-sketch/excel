"""scenario66v4.py <recalculated xlsx>: the fourth revision tried the way the client uses it — open once in LibreOffice,
type into the yellow cells, recalculate, check the numbers:
1 止 = month end: 利润表 E3 / 资产负债表 C3 / 账户明细 G3 filled with the 1st of a month mean that month's last day;
2 利润表 2026-02: 管理费用 10,000.16 and the 管理费用明细 adds up to it;
5 工资汇总 / 工资表: 张滨 期末欠薪 46,085.50 (2024-02 ~ 2026-10);
7 资产负债表 2026-09-30: 预付账款 5,766 and the 预付明细 adds up to it;
3/4 税金口径＝估算: 项目账 印花税、企业所得税、异地预缴; 利润表 税金 = old estimate + 印花 + 预缴; 资产负债表 平;
    项目利润表 对账差额 0 (both 口径);
6 月报打印 with 首页截止日 2026-1: 本月 = 利润表 1 月, 资产负债表 at 2026-01-31;
  a new 收支登记 row 「异地预缴税款」 with / without a project."""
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
n_ok = 0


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
    """a value, or a formula in LibreOffice's API grammar (arguments separated by ';')"""
    c = d.Sheets.getByName(sheet).getCellRangeByName(ref)
    if v is None:
        c.setString('')
    elif isinstance(v, str) and v.startswith('='):
        c.setFormula(v)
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


def check(tag, got, want, tol=0.005):
    global n_ok
    if isinstance(want, str):
        good = isinstance(got, str) and got.startswith(want)
    else:
        good = isinstance(got, (int, float)) and abs(got - want) < tol
    if good:
        n_ok += 1
    else:
        bad.append((tag, got, want))
    print('  ', 'ok ' if good else 'BAD', tag, got, '应为' if not good else '', '' if good else want)


def find(sheet, col, text, r0, r1):
    ws = d.Sheets.getByName(sheet)
    for r in range(r0, r1 + 1):
        v = ws.getCellRangeByName(f'{col}{r}').String
        if v == text:
            return r
    return None


try:
    d = o.open(path, update=False)
    calc('打开')
    # ---------------------------------------------------------------- 5 张滨
    r = find('工资汇总', 'B', '张滨', 8, 307)
    check('工资汇总 张滨 应发', g('工资汇总', f'F{r}'), 223000)
    check('工资汇总 张滨 已发', g('工资汇总', f'G{r}'), 176914.5)
    check('工资汇总 张滨 期末欠薪', g('工资汇总', f'H{r}'), 46085.5)
    setv('工资汇总', 'C4', serial(2026, 10, 1))
    setv('工资表', 'C3', serial(2026, 10, 15))
    calc('工资 2026-10')
    check('工资汇总 实际期间', g('工资汇总', 'E3'), '实际：2024年2月1日 ～ 2026年10月31日')
    r = find('工资汇总', 'B', '张滨', 8, 307)
    check('工资汇总 张滨 期末欠薪（到 10 月）', g('工资汇总', f'H{r}'), 46085.5)
    r = find('工资表', 'B', '张滨', 7, 156)
    check('工资表 2026-10 张滨 累计欠薪', g('工资表', f'Z{r}'), 46085.5)
    check('工资表 实际', g('工资表', 'E3'), '实际：2026年10月1日～10月31日')
    check('资产负债表 平（年初）', g('资产负债表', 'B23'), 0)
    check('资产负债表 平（期末）', g('资产负债表', 'C23'), 0)
    # ---------------------------------------------------------------- 1, 2 利润表 2026-02
    setv('利润表', 'C3', serial(2026, 2, 1))
    setv('利润表', 'E3', serial(2026, 2, 1))
    calc('利润表 2026-02')
    check('利润表 本期止＝2/28', g('_汇', 'B32'), serial(2026, 2, 28))
    check('利润表 本期 管理费用', g('利润表', 'B20'), 10000.16)
    check('利润表 本期＝2 月那一列（净利润）', g('利润表', 'B24'), g('利润表', 'E24'))
    r = find('利润表', 'A', '合计（＝上面管理费用本期）', 42, 120)
    check('管理费用明细 合计', g('利润表', f'B{r}'), 10000.16)
    check('管理费用明细 核对', g('利润表', f'C{r}'), '✓')
    check('管理费用明细 第一行（考勤工资）', g('利润表', 'B44'), 8000)
    rows = {g('利润表', f'A{k}'): g('利润表', f'B{k}') for k in range(45, 85) if g('利润表', f'A{k}')}
    print('    明细', rows)
    check('管理费用明细 办公费', rows.get('办公室-办公费'), 1386.16)
    check('管理费用明细 业务招待费', rows.get('业务招待费'), 614)
    setv('利润表', 'C3', None)
    setv('利润表', 'E3', None)
    # ---------------------------------------------------------------- 7 资产负债表 2026-09
    setv('资产负债表', 'C3', serial(2026, 9, 1))
    setv('账户明细', 'G3', serial(2026, 2, 1))
    calc('资产负债表 2026-09')
    check('资产负债表日＝9/30', g('_汇', 'B33'), serial(2026, 9, 30))
    check('资产负债表 预付账款', g('资产负债表', 'C8'), 5766)
    r = find('资产负债表', 'A', '合计（＝上面预付账款）', 69, 120)
    check('预付明细 合计', g('资产负债表', f'B{r}'), 5766)
    check('预付明细 核对', g('资产负债表', f'E{r}'), '✓')
    print('    预付明细', [(g('资产负债表', f'A{k}'), g('资产负债表', f'B{k}'), g('资产负债表', f'C{k}'),
                         g('资产负债表', f'D{k}'), g('资产负债表', f'E{k}')) for k in range(71, 101) if g('资产负债表', f'A{k}')])
    check('账户明细 止＝2/28', g('账户明细', 'G4'), serial(2026, 2, 28))
    check('资产负债表 平（期末 9/30）', g('资产负债表', 'C23'), 0)
    setv('资产负债表', 'C3', None)
    setv('账户明细', 'G3', None)
    # ---------------------------------------------------------------- 3/4 项目账、项目利润表（实缴）
    setv('项目账', 'B3', '赣粤高速')
    setv('项目利润表', 'C3', serial(2026, 1, 1))
    setv('项目利润表', 'F3', serial(2026, 10, 1))
    calc('实缴：项目账 赣粤高速、项目利润表 2026-01～10')
    sj = {k: g('项目账', f'D{k}') for k in range(21, 30)}
    print('    项目账（实缴）', sj)
    check('实缴 异地预缴（赣粤高速 开工至今）', sj[22], 14051.66 + 12286.05)
    check('实缴 印花税＝0', sj[24], 0)
    check('实缴 企业所得税＝0', sj[27], 0)
    check('实缴 税金＝三行', sj[21], sj[22] + sj[23] + sj[24])
    check('项目利润表 对账差额（实缴）', g('项目利润表', 'F81'), 0)
    # ③ 进项: the 合计 = 应付登记 已开票 of this project in the period
    tot = g('项目账', 'R15')
    check('进项 合计＝分档＋其他', g('项目账', 'R15'), sum(g('项目账', f'R{k}') for k in range(9, 15)))
    setv('项目账', 'B3', '德安养老中心')
    calc('项目账 德安养老中心')
    jx = {g('项目账', f'N{k}'): (g('项目账', f'R{k}'), g('项目账', f'S{k}')) for k in range(9, 16)}
    print('    德安养老中心 进项', jx)
    check('进项 专票 13% 税额', jx['专票 13%'][1], round(jx['专票 13%'][0] * 0.13 / 1.13, 2), tol=0.5)
    check('进项 合计＝应付账款里的已开票（项目账 L 列清单合计）', g('项目账', 'R15'), g('项目账', 'L34'), tol=0.005)
    # ---------------------------------------------------------------- 估算
    setv('基本信息', 'B17', '估算')
    setv('项目账', 'B3', '赣粤高速')
    calc('估算')
    gs = {k: g('项目账', f'D{k}') for k in range(14, 30)}
    print('    项目账（估算）', gs)
    check('估算 异地预缴照算', gs[22], 14051.66 + 12286.05)
    check('估算 税金＝三行', gs[21], gs[22] + gs[23] + gs[24])
    check('估算 毛利', gs[25], gs[14] - gs[20] - gs[21])
    check('估算 企业所得税', gs[27], round(max(0, gs[25] - gs[26]) * 0.05, 2))
    check('估算 净利', gs[28], gs[25] - gs[26] - gs[27])
    check('估算 资产负债表 平（年初）', g('资产负债表', 'B23'), 0)
    check('估算 资产负债表 平（期末）', g('资产负债表', 'C23'), 0)
    check('估算 项目利润表 对账差额', g('项目利润表', 'F81'), 0)
    # 利润表 税金（估算） = old estimate + 印花 + 预缴 (本年累计 column)
    setv('利润表', 'S200', '=(SUMIFS(应_销项税;应_日期;">"&汇_日年初前;应_日期;"<="&汇_日12月)-SUMIFS(付_进项税;付_开票日期;">"&汇_日年初前;付_开票日期;"<="&汇_日12月))*(1+P_附加税率)')
    setv('利润表', 'T200', '=(SUMIFS(应_开票额;应_日期;">"&汇_日年初前;应_日期;"<="&汇_日12月)-SUMIFS(应_销项税;应_日期;">"&汇_日年初前;应_日期;"<="&汇_日12月))*P_印花税率')
    setv('利润表', 'U200', '=SUMIFS(收_异地税;收_日期;">"&汇_日年初前;收_日期;"<="&汇_日12月)')
    calc('估算 利润表')
    check('估算 利润表 本年税金＝增值税附加＋印花＋预缴', g('利润表', 'C18'),
          g('利润表', 'S200') + g('利润表', 'T200') + g('利润表', 'U200'))
    print('    本年：增值税附加', g('利润表', 'S200'), '印花', g('利润表', 'T200'), '预缴', g('利润表', 'U200'))
    for ref in ('S200', 'T200', 'U200'):
        setv('利润表', ref, None)
    setv('基本信息', 'B17', '实缴')
    setv('项目利润表', 'C3', None)
    setv('项目利润表', 'F3', None)
    # ---------------------------------------------------------------- 6 月报打印
    setv('首页', 'F4', serial(2026, 1, 1))
    calc('首页截止 2026-1')
    check('截止＝1/31', g('_参数', 'B3'), serial(2026, 1, 31))
    check('月报打印 期间', g('月报打印', 'C2'), '所属期间：2026 年 1 月')
    check('月报打印 提示', g('月报打印', 'H9'), '✓')
    for pr, lr in ((4, 6), (7, 9), (8, 10), (18, 20), (22, 24)):
        check(f'月报打印 本月 第{pr}行＝利润表 1 月', g('月报打印', f'E{pr}'), g('利润表', f'D{lr}'))
        check(f'月报打印 本年累计 第{pr}行', g('月报打印', f'F{pr}'), g('利润表', f'C{lr}'))
    check('月报打印 日期', g('月报打印', 'C28'), '日期：2026 年 1 月 31 日')
    check('月报打印 资产合计 期末', g('月报打印', 'B45'), g('资产负债表', 'C21'))
    check('月报打印 核对', g('月报打印', 'B46'), 0)
    setv('首页', 'F4', None)
    # ---------------------------------------------------------------- 异地预缴税款
    ws = d.Sheets.getByName('收支登记')
    last = max(r for r in range(8, 5018) if ws.getCellRangeByName(f'A{r}').String)
    r1, r2 = last + 1, last + 2
    for r, proj in ((r1, '赣粤高速'), (r2, None)):
        setv('收支登记', f'A{r}', serial(2026, 10, 20))
        setv('收支登记', f'B{r}', '支出')
        setv('收支登记', f'C{r}', '九江银行')
        setv('收支登记', f'D{r}', '异地预缴税款')
        setv('收支登记', f'E{r}', '测试')
        setv('收支登记', f'G{r}', 100)
        setv('收支登记', f'I{r}', proj)
    setv('项目账', 'B3', '赣粤高速')
    calc('加两行异地预缴税款')
    check('异地预缴税款 选了项目＝那个项目的异地预缴', g('项目账', 'D22'), 14051.66 + 12286.05 + 100)
    check('异地预缴税款 没选项目 数据校验', g('数据校验', 'C42'), 1)
    check('资产负债表 平', g('资产负债表', 'C23'), 0)
finally:
    o.close()
print(f'{n_ok} ok, {len(bad)} bad')
for b in bad:
    print('BAD', b)
sys.exit(1 if bad else 0)
