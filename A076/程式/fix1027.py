"""fix1027.py <her entry book (2026-10-27 upload)> <her report book> <output folder>

The 14,881.94 August difference: the August 账务明细 of 炫舞数码 has six deposit transfers (code 0070002 −15,000
货款充值活动保证金 on 8/18, code 0070001 +118.06 店铺保证金转入货款账户 in five small amounts on 8/3–8/7). They are
money moving between the store's 货款 balance and its deposits, so (as the guide says) they belong in 资金台帐 with
the store as the account and 店铺保证金 / 活动保证金 as the category — not in 保证金台账 (there they were 其他增加 and
扣款, and 扣款 put 118.06 into the P&L as penalties). And the two codes were both named 「转账」 in the 账务类型 table,
which made the report add them twice.

This applies to that one upload only (it checks the rows it changes are the ones it expects):
  录入本   基础资料: 0070001 → 转账-店铺保证金, 0070002 → 转账-活动保证金
           资金台帐: the six transfers put in by date among her rows (account and store 炫舞数码,
                     店铺保证金 收入 / 活动保证金 支出)
           保证金台账: her six rows of the same transfers cleared
  报表本   拼多多对账「一」: a 账务类型 name that appears again further down counts once (two codes can share a name)
then computes every value with LibreOffice and writes it into both books (and the report's link cache).
"""
import datetime as dt
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import extlink76
from calc76 import LO, merge_external, read_sheet
from inject76 import inject
from layout import BZ, ENTRY_FILE, JC, MAP0, MAP1, REPORT_FILE, ZJ, ZJ1, ZW
from openpyxl import load_workbook
from xml76 import SST, Pkg, cell_text, edit_cells

STORE = '炫舞数码'
NAMES = {'0070001': '转账-店铺保证金', '0070002': '转账-活动保证金'}
KIND = {'0070001': '店铺保证金', '0070002': '活动保证金'}
EPOCH = dt.datetime(1899, 12, 30)
ZJ_IN = 'ABCDEFGHIJK'       # 资金台帐 input columns


def serial(t):
    return (t - EPOCH).total_seconds() / 86400


def transfers(path):
    """the deposit transfers of the store in her 账务明细: [(time, code, amount, remark, description)]"""
    wb = load_workbook(path, read_only=True, data_only=True)
    out = []
    for r in wb[ZW].iter_rows(min_row=4, max_col=9, values_only=True):
        code = str(r[6] or '')[:7]
        if code in KIND and r[8] == STORE:
            amt = round(float(r[2] or 0) + float(r[3] or 0), 2)
            out.append((r[1], code, amt, r[5], r[6]))
    wb.close()
    return sorted(out)


def fix_entry(pkg, rows):
    sst = SST(pkg)
    # 基础资料: one name per code
    x = pkg.sheet_xml(JC)
    e = {}
    for r in range(MAP0, MAP1 + 1):
        code = cell_text(x, f'A{r}', sst)
        if code in NAMES:
            assert cell_text(x, f'B{r}', sst) in ('转账', NAMES[code]), (r, cell_text(x, f'B{r}', sst))
            e[f'B{r}'] = dict(text=NAMES[code])
    assert len(e) == 2, e
    pkg.set_sheet_xml(JC, edit_cells(x, e, sst))
    # 资金台帐: the transfers go in by date among her rows (the balance column adds up row by row)
    x = pkg.sheet_xml(ZJ)
    old = []
    have = input_rows(x, ZJ_IN, sst)
    for r in range(4, ZJ1 + 1):
        row = {c: have.get(r, {}).get(c) for c in ZJ_IN}
        if any(row.values()):
            assert r == 4 + len(old), f'资金台帐: blank row before row {r}'
            assert row['A'] and 'num' in row['A'], f'资金台帐 row {r}: no date'
            assert not (row['B'] == dict(text=STORE) and row['C'] in [dict(text=k) for k in KIND.values()]), \
                f'资金台帐 row {r} already has a deposit transfer of {STORE}'
            old.append(row)
    when = lambda row: float(row['A']['num'])
    assert [when(a) for a in old] == sorted(when(a) for a in old), '资金台帐: her rows are not in date order'
    new = []
    for t, code, amt, remark, desc in rows:
        new.append({'A': dict(num=serial(t)), 'B': dict(text=STORE), 'C': dict(text=KIND[code]),
                    'F': dict(text=STORE), 'G': dict(text=remark), ('H' if amt > 0 else 'I'): dict(num=abs(amt)),
                    'K': dict(text=f'账务明细 {t.year}-{t.month}-{t.day} {t:%H:%M:%S} {desc.split("|")[-1]}')})
    e = {}
    placed = []
    for i, row in enumerate(sorted(old + new, key=when)):
        r = 4 + i
        if any(row is n for n in new):
            placed.append(r)
        for c in ZJ_IN:
            e[f'{c}{r}'] = row.get(c) or dict(clear=True)
    pkg.set_sheet_xml(ZJ, edit_cells(x, e, sst))
    # 保证金台账: her copies of the same transfers
    x = pkg.sheet_xml(BZ)
    want = {(round(serial(t), 3), abs(amt)) for t, code, amt, remark, desc in rows}
    e, hit = {}, 0
    for r, row in sorted(input_rows(x, 'ABCDEFGH', sst).items()):
        if 'num' not in row.get('A', {}) or row.get('B') != dict(text=STORE):
            continue
        key = (round(float(row['A']['num']), 3), round(float(row.get('E', {}).get('num', 0)), 2))
        near = [k for k in want if abs(k[0] - key[0]) < 2 / 86400 + 1e-3 and k[1] == key[1]]
        if near and row.get('H', {}).get('text') in ('店铺保证金转入货款账户', '货款充值活动保证金'):
            hit += 1
            for c in 'ABCDEFGH':
                e[f'{c}{r}'] = dict(clear=True)
    assert hit == len(rows), f'保证金台账: found {hit} of {len(rows)} rows'
    pkg.set_sheet_xml(BZ, edit_cells(x, e, sst))
    sst.save()
    return placed


def input_rows(x, cols, sst):
    """{row: {col: spec}} of the filled input cells in cols: text, or the number as written"""
    out = {}
    for m in re.finditer(r'<row r="(\d+)"[^>]*?(?:/>|>(.*?)</row>)', x, re.S):
        for cm in re.finditer(r'<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(.*?)</c>)', m.group(2) or '', re.S):
            c, attrs, inner = cm.groups()
            if c not in cols or not inner:
                continue
            assert '<f' not in inner, f'{c}{m.group(1)} has a formula'
            v = re.search(r'<v>(.*?)</v>', inner, re.S)
            if v is None:
                continue
            if 't="s"' in attrs:
                spec = dict(text=sst.text(int(v.group(1))))
            else:
                assert ' t=' not in attrs, (c, m.group(1), attrs)
                spec = dict(num=v.group(1))
            out.setdefault(int(m.group(1)), {})[c] = spec
    return out


GUARD = re.compile(r'IF\(\$A(\d+)="",0,SUMIFS\(')


def fix_report(pkg):
    """拼多多对账「一」 rows 6..45: a name already used above counts 0 (otherwise two codes with one name add twice)"""
    x = pkg.sheet_xml('拼多多对账')
    n = 0

    def one(m):
        nonlocal n
        r = int(m.group(1))
        if not 6 <= r <= 6 + (MAP1 - MAP0):
            return m.group(0)
        n += 1
        return f'IF(OR($A{r}="",COUNTIF($A$5:$A{r - 1},$A{r})&gt;0),0,SUMIFS('
    x = GUARD.sub(one, x)
    assert n == 40 * 12, n
    pkg.set_sheet_xml('拼多多对账', x)


def all_values(doc):
    allv, fv = {}, {}
    for sh in doc.Sheets.ElementNames:
        s = doc.Sheets.getByName(sh)
        allv[sh] = read_sheet(s, formulas_only=False)
        fv[sh] = read_sheet(s)
        for k, v in fv[sh].items():
            if v != '':
                allv[sh][k] = v
    return allv, fv


def main(entry_in, report_in, out):
    os.makedirs(os.path.join(out, '_work'), exist_ok=True)
    rows = transfers(entry_in)
    print('deposit transfers in 账务明细:', len(rows), 'net', round(sum(r[2] for r in rows), 2))
    for r in rows:
        print('   ', r[0], r[1], r[2], r[3])
    entry = Pkg(entry_in)
    placed = fix_entry(entry, rows)
    print('资金台帐 rows', placed, 'are the transfers; 保证金台账 rows cleared; 账务类型 names set')
    report = Pkg(report_in)
    fix_report(report)
    work = os.path.join(out, '_work')
    entry.save(os.path.join(work, ENTRY_FILE))
    report.save(os.path.join(work, REPORT_FILE))
    lo = LO()
    try:
        doc, _ = lo.open(os.path.join(work, ENTRY_FILE))
        doc.calculateAll()
        e_all, e_f = all_values(doc)
        sheets = list(doc.Sheets.ElementNames)
        doc.close(True)
        m = Pkg(os.path.join(work, REPORT_FILE))
        merge_external(m, {1: e_all})
        m.save(os.path.join(work, 'merged_report.xlsx'))
        doc, _ = lo.open(os.path.join(work, 'merged_report.xlsx'))
        doc.calculateAll()
        r_f = {sh: read_sheet(doc.Sheets.getByName(sh)) for sh in doc.Sheets.ElementNames if sh in report.sheets}
        doc.close(True)
    finally:
        lo.close()
    st = inject(entry, e_f)
    print('entry formulas filled', sum(b for a, b in st.values()), 'of', sum(a for a, b in st.values()))
    st = inject(report, r_f)
    print('report formulas filled', sum(b for a, b in st.values()), 'of', sum(a for a, b in st.values()))
    extlink76.write_cache(report, 1, sheets, e_all, extlink76.referenced(report, 1))
    entry.save(os.path.join(out, ENTRY_FILE))
    report.save(os.path.join(out, REPORT_FILE))
    import pickle
    pickle.dump(dict(entry=e_f, report=r_f), open(os.path.join(work, 'values.pkl'), 'wb'))
    dz = r_f['拼多多对账']
    for r, lab in ((20, '转账-店铺保证金'), (21, '转账-活动保证金'), (47, '本月净额'), (48, '#总计'), (49, '差异'),
                   (51, '月末店铺余额'), (52, '台帐提现'), (53, '提现差异'), (54, '台帐保证金'), (55, '保证金差异')):
        print(f'   拼多多对账 {lab:8s} 8月 {dz.get((r, 10))!s:>14}  9月 {dz.get((r, 11))!s:>14}')


if __name__ == '__main__':
    main(*sys.argv[1:4])
