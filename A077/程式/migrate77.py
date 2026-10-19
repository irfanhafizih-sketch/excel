"""Move the real data of 媽媽 2026-10 上传的录入本 into a freshly built A077 第二版 entry book:
「工资表明细」(2026年7月) → 员工名册 + 工资明细（原表右边的申报工资／泰隆发和发放备注也搬过来），
「系统导出的产值表格」(2026年9月) → 销售对账（整张原样粘贴），新出现的客户加进往来单位。
The uploaded workbook is only read as data (openpyxl, cached values)."""
import datetime
import re
from openpyxl import load_workbook
from layout77 import *
from presets77 import EXPORT_HINTS

PAY_RE = re.compile(r'(?:(\d{2})\.)?(\d{1,2})[./](\d{1,2})泰发([\d.]+)')
GZ_COLS = 'BCDEFGHIJKLMNOPQRTUVY'          # input columns copied as values (S, W, X stay formulas)


def _payroll(wb_up):
    ws = wb_up['工资表明细']
    rows = []
    for r in ws.iter_rows(min_row=6, max_row=ws.max_row, max_col=29, values_only=True):
        if isinstance(r[0], int) and r[3]:
            rows.append(r)
    checks = {}
    for r in ws.iter_rows(min_row=6, max_row=ws.max_row, max_col=29, values_only=True):
        if isinstance(r[25], str) and '/' in r[25] and r[25].split('/')[0].replace('.', '').isdigit():
            checks['decl'] = float(r[25].split('/')[0])
            checks['tax'] = r[21]
            checks['ref'] = r[23]
    return rows, checks


def _pay_note(note, wage_ym):
    """'26.9.19泰发4300' / '9/25泰发4558.62' / '10/17泰发5000未完' → (date, amount); other notes → None."""
    m = PAY_RE.search(note or '')
    if not m:
        return None
    yy, mm, dd, amt = m.groups()
    year = 2000 + int(yy) if yy else wage_ym // 100
    return datetime.date(year, int(mm), int(dd)), float(amt)


def fill_real(wb, upload_path):
    up = load_workbook(upload_path, data_only=True)
    stats = {}
    # ---- 工资表明细 → 员工名册 + 工资明细
    rows, checks = _payroll(up)
    yg, gz = wb[YG], wb[GZ]
    names = []
    for i, r in enumerate(rows):
        g = G0 + i
        vals = dict(zip('ABCDEFGHIJKLMNOPQRSTUVWXYZ', r[:26]))
        vals['AA'] = r[26]
        gz[f'A{g}'] = r[0]
        for c in GZ_COLS:
            v = vals.get(c)
            if v not in (None, ''):
                gz[f'{c}{g}'] = v
        if vals.get('Z') not in (None, ''):
            gz[f'Z{g}'] = vals['Z']
        note = r[28]
        pay = _pay_note(note, r[0])
        if pay:
            gz[f'AD{g}'], gz[f'AE{g}'] = pay
        if note:
            gz[f'AF{g}'] = note
        if r[3] not in [n[0] for n in names]:
            names.append((r[3], r[1], r[2]))
    for i, (name, no, dept) in enumerate(names):
        y = R0 + i
        yg[f'A{y}'], yg[f'B{y}'] = name, no
        if dept:
            yg[f'C{y}'] = dept
        yg[f'I{y}'] = '2026年7月工资表'
    extra = R0 + len(names)
    yg[f'A{extra}'] = '侯紫英'
    yg[f'I{extra}'] = '7月工资表里没有她（原表备注：从7月开始侯紫英不吃食堂，按每餐7元补；26年结转里有她），请确认'
    if checks:
        yg[f'M{R0}'] = rows[0][0]
        yg[f'N{R0}'] = checks.get('decl')
        yg[f'O{R0}'] = checks.get('tax')
        yg[f'Q{R0}'] = checks.get('ref')
        yg[f'R{R0}'] = '原工资表下面的核对数（申报 19552.00/07月、个税、实发合计）'
    stats['工资明细'] = len(rows)
    stats['员工'] = len(names) + 1
    # ---- 系统导出的产值表 → 销售对账（整张原样，表头、合计行一起）
    ws = up['系统导出的产值表格-重新设置销售对帐界面']
    xs = wb[XS]
    data = [list(r[:25]) for r in ws.iter_rows(values_only=True)]
    while data and all(v in (None, '') for v in data[-1]):
        data.pop()
    for i, row in enumerate(data):
        for j, v in enumerate(row):
            if v not in (None, ''):
                xs.cell(R0 + i, 1 + j, v)
    customers = []
    for row in data[1:]:
        c = row[1]
        if c and c != '客户' and c not in customers:
            customers.append(c)
    stats['销售对账'] = sum(1 for row in data[1:] if row[1])
    # ---- 新客户加进往来单位
    jc = wb[JC]
    P = PTYc
    existing = {jc[f'{P["name"]}{r}'].value: r for r in range(PTY0, PTY1 + 1) if jc[f'{P["name"]}{r}'].value}
    nxt = max(existing.values()) + 1
    added = []
    for c in customers:
        if c in existing:
            continue
        jc[f'{P["name"]}{nxt}'] = c
        jc[f'{P["type"]}{nxt}'] = '客户'
        jc[f'{P["note"]}{nxt}'] = '2026-09 产值表（系统导出）新出现的客户' + ('；' + EXPORT_HINTS[c] if c in EXPORT_HINTS else '')
        added.append(c)
        nxt += 1
    stats['新客户'] = len(added)
    return stats
