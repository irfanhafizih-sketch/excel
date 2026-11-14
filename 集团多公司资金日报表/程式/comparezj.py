"""comparezj.py <她传的檔> <改好的檔（--no-extra 产生、LibreOffice 验算过的）>

「全部公司」时，改好的檔每一格的数要跟她原来的檔一样（原檔的缓存值是她那边的 LibreOffice 算的）。
插了欄、插了行的表按新位置比；改过的说明文字、表头、核对表的新项目列出来，不算错。"""
import datetime
import sys

from openpyxl import load_workbook

SUBS = ['现金', '微信', '工行', '民生', '建行', '农行', '中行', '支付宝', '农商行', '备用', '备用1', '备用2', '备用3', '备用4']


def col_map(sheet, r, c):
    """原檔 (r, c) -> 新檔 (r, c)。"""
    if sheet == '基础资料':
        return r, (c if c < 3 else c + 1 if c <= 7 else c + 12)
    if sheet == '数据录入':
        return r, (c if c < 3 else c + 1)
    if sheet in SUBS:
        if r == 2 and c >= 3:
            return r, c + 2
        return r, (c if c < 3 else c + 1)
    if sheet in ('月度汇报表', '收支报表'):
        return (r if r < 3 else r + 1), c
    if sheet == '核对表':
        m = {r: r for r in range(1, 12)}
        m.update({12: 13, 13: 14, 14: 15, 15: 19})
        m.update({r: r + 5 for r in range(16, 26)})
        m.update({26: 32, 27: 33})
        return m.get(r, r), c
    return r, c


def same(a, b):
    if isinstance(a, datetime.datetime) and isinstance(b, (int, float)) or isinstance(b, datetime.datetime) and isinstance(a, (int, float)):
        return True                        # 日期格式不同时读成数字，不比
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) < 1e-6
    if a in (None, '') and b in (None, ''):
        return True
    return str(a) == str(b)


def main(orig, new):
    o = load_workbook(orig, data_only=True)
    n = load_workbook(new, data_only=True)
    total, diffs = 0, {}
    for ws in o.worksheets:
        if ws.title in ('说明', '使用说明'):
            continue
        w2 = n[ws.title]
        for row in ws.iter_rows():
            for c in row:
                if c.value is None:
                    continue
                r2, c2 = col_map(ws.title, c.row, c.column)
                v2 = w2.cell(r2, c2).value
                total += 1
                if not same(c.value, v2):
                    diffs.setdefault(ws.title, []).append((c.coordinate, w2.cell(r2, c2).coordinate, c.value, v2))
    print(f'比了 {total} 格（原檔有值的），不一样的：')
    for t, lst in diffs.items():
        print(f'  {t}: {len(lst)}')
        for a, b, x, y in lst[:40]:
            print(f'     {a}->{b}: {str(x)[:70]!r} / {str(y)[:70]!r}')


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
