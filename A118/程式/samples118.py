"""A118 样表核对（2026-12-17 上传的「结算单系统导出」）：正式版的往来单位、员工、客户来源（migrate118），开账改成 2026-11-01（样表是 11 月开的单），
把样表 108 行（第 1 行表头、106 行明细、第 108 行没写「合计」的合计行）原样贴进【汽修_结算单导入】，LibreOffice 算两次：
① 收入按开单日期（默认）：106 张都算，应收合计 351,898.12、成本 71,374.53（合计行不重复算）；没写接车人的 35 张有注意、不算提成；
   两个人的（周/蒋、周/范）各一半；同一辆车同一天几张单有注意（两张都算）；利润表 11 月营业收入、配件材料跟样表一样。
② 收入按结算日期（没结算的先不算）：只算已结算的 8 张。
每一次再用独立的 Python 模型逐格比（test118.model_check）。
usage: A118_SMALL=1 python3 -I -B samples118.py <原版资料夹 A118/原版> <recalc.py> <工作资料夹> [--reuse]"""
import datetime as dt
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout118 import *
import build118
import fill118
import migrate118
import test118
import treport118
import rbase118 as RB

D = dt.date
K_TOTAL, L_TOTAL, Y_TOTAL = 351898.12, 700.00, 71374.53


def sample_book(folder, rdate=None):
    rows = migrate118.sample_rows(os.path.join(folder, '2026-12-17', migrate118.SAMPLE))
    from openpyxl import load_workbook as lw
    ws = lw(os.path.join(folder, '2026-12-17', migrate118.SAMPLE), data_only=True)['结算单系统导出']
    allrows = [list(r) for r in ws.iter_rows(values_only=True)]
    b = migrate118.book()
    b['settings'] = dict(open=D(2026, 11, 1), **({'rdate': rdate} if rdate else {}))
    b['cash'] = []
    b['js'] = [dict(v=r) for r in allrows]                 # 表头、106 行明细、合计行原样贴
    return b, rows


def num(x):
    try:
        return float(str(x).replace(',', ''))
    except ValueError:
        return 0.0


def check(src, rows, settled_only):
    out = []
    ws = src[JS]
    n = len(rows) + 2
    get = lambda k, r: ws[f'{JSc[k]}{r}'].value
    dat = [r for r in range(R0, R0 + n) if get('dat', r) == 1]
    cnt = [r for r in dat if get('cnt', r) == 1]
    out.append(('明细行', 106, len(dat)))
    out.append(('明细应收合计（K）', K_TOTAL, round(sum(num(get('amt', r)) for r in dat), 2)))
    out.append(('明细成本合计（Y）', Y_TOTAL, round(sum(num(get('cost', r)) for r in dat), 2)))
    out.append(('明细已收合计（L，不用）', L_TOTAL, round(sum(num(x[11]) for x in rows), 2)))
    settled = [x for x in rows if x[8] == '已结算']
    if settled_only:
        exp_n, exp_amt, exp_cost = len(settled), sum(num(x[10]) for x in settled), sum(num(x[24]) for x in settled)
    else:
        exp_n, exp_amt, exp_cost = 106, K_TOTAL, Y_TOTAL
    out.append(('计入的单', exp_n, len(cnt)))
    out.append(('计入的应收', round(exp_amt, 2), round(sum(num(get('amt', r)) for r in cnt), 2)))
    out.append(('计入的成本', round(exp_cost, 2), round(sum(num(get('cost', r)) for r in cnt), 2)))
    no_emp = [x for x in rows if not x[7]] if not settled_only else [x for x in settled if not x[7]]
    out.append(('没写接车人（计入的）', len(no_emp), sum(1 for r in cnt if get('e1', r) == 0)))
    two = [x for x in rows if '/' in (x[7] or '')] if not settled_only else [x for x in settled if '/' in (x[7] or '')]
    out.append(('两个人的单', len(two), sum(1 for r in cnt if (get('e2', r) or 0) > 0)))
    same_day = [(get('plate', r), get('tip', r)) for r in dat if '同一天' in str(get('tip', r) or '') or '同一进厂时间' in str(get('tip', r) or '')]
    print('   同一辆车同一天还有别的单（注意）:', same_day)
    lr = src['利润表']
    out.append(('利润表 11 月营业收入', round(exp_amt, 2), lr[f'B{RB.ROWS["lr_rev"]}'].value))
    out.append(('利润表 11 月配件材料（结算单成本）', round(exp_cost, 2), lr[f'B{RB.ROWS["lr_parts"]}'].value))
    hp = src['首页']
    for r in range(1, 80):
        lab = hp[f'F{r}'].value
        if lab in ('资产负债表核对（0 才对）', '收支明细表核对（0 才对）'):
            out.append((lab, 0, hp[f'H{r}'].value))
        if lab == '本月结算单没写接车人（不算提成）':
            out.append(('首页 没写接车人', len(no_emp), hp[f'G{r}'].value))
    bad = [x for x in out if not isinstance(x[2], (int, float)) or abs(x[2] - x[1]) > 0.005]
    for x in out:
        print('  ok ' if x not in bad else '  BAD', x)
    return bad


def main(folder, recalc, work, reuse=False):
    os.makedirs(work, exist_ok=True)
    treport118.ensure_rows()
    total_bad = 0
    for tag, rdate in (('开单日期', None), ('结算日期（没结算的先不算）', '结算日期（没结算的先不算）')):
        book, rows = sample_book(folder, rdate)
        path = os.path.join(work, f'sample_{"a" if rdate is None else "b"}.xlsx')
        if not (reuse and os.path.exists(path)):
            info = build118.recalc_merged(path, recalc, lambda wb, book=book: fill118.fill(wb, book), None, fill118.sizes(book))
            print(tag, 'recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, flush=True)
        src = load_workbook(path, data_only=True)
        print('==', tag)
        bad = check(src, rows, rdate is not None)
        c = test118.model_check(src, book)
        total_bad += len(bad) + len(c.bad)
    print('samples:', 'all ok' if total_bad == 0 else f'{total_bad} wrong')
    return total_bad


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    main(args[0], args[1], args[2], reuse='--reuse' in sys.argv)
