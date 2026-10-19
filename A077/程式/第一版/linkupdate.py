"""Update test: change the entry book, then refresh the open report book and watch its numbers move."""
import os
import sys
import time
import uno
from com.sun.star.beans import PropertyValue
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from linktest import Office, cell, refresh


def store(doc):
    p = PropertyValue(); p.Name = 'FilterName'; p.Value = 'Calc MS Excel 2007 XML'
    doc.storeToURL(doc.URL, (p,))


def put(doc, sheet, ref, value):
    c = doc.Sheets.getByName(sheet).getCellRangeByName(ref)
    if isinstance(value, str) and value.startswith('='):
        c.Formula = value
    elif isinstance(value, str):
        c.String = value
    else:
        c.Value = value


if __name__ == '__main__':
    entry, report, row = sys.argv[1], sys.argv[2], int(sys.argv[3])
    watch = [a.split('!') for a in sys.argv[4:]]
    o = Office(trusted=[os.path.dirname(os.path.abspath(report))])
    e = d = None
    try:
        e = o.open(entry)
        d = o.open(report)
        refresh(o, d)
        before = {f'{s}!{r}': cell(d, s, r) for s, r in watch}
        print('before:', before)
        # one new bank row: 新晨 pays 1,000 into 台州行 (a receivable collected)
        for col, v in zip('ACDEFGH', ('=DATE(2026;10;25)', '台州行', '应收账款', '新晨', '客户货款', '连动测试：新晨货款', 1000)):
            put(e, '资金台帐', f'{col}{row}', v)
        e.calculateAll()
        print('entry row', row, '本账户余额 =', cell(e, '资金台帐', f'M{row}'), '| 问题提示 =', repr(cell(e, '资金台帐', f'N{row}')))
        refresh(o, d)
        mid = {f'{s}!{r}': cell(d, s, r) for s, r in watch}
        print('after edit (entry open, not saved):', mid)
        store(e)
        print('entry saved')
        refresh(o, d)
        after = {f'{s}!{r}': cell(d, s, r) for s, r in watch}
        print('after save + update links:', after)
        print('changes:', {k: (round(after[k] - before[k], 2) if isinstance(after[k], float) and isinstance(before[k], float) else (before[k], after[k])) for k in after})
    finally:
        for doc in (d, e):
            try:
                doc.close(True)
            except Exception:
                pass
        o.close()
