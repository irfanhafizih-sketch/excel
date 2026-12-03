"""A096 2026-12-03 revision: her two books (the 12-02 delivery she has been using, uploaded 2026-12-03) → the new structure
(会计科目, 贷款登记, 手工凭证; vouchers, 科目余额表, 明细账, 贷款明细 in the report book; 收入、成本含税, 交的增值税记费用).
The books are generated again by the program and everything she typed is copied cell by cell from her entry book by column key
(old columns: layout1202_96), with her comments; her 资料说明 sheet is copied as it is and a 2026-12-03 section is added. Then:
  ① 收支类别: hers are the 12-02 presets (asserted) → the new list (缴增值税 → 增值税 记税金及附加; 股东借款、其他借款 填贷款编号;
     new: 银行借款、借款利息、企业所得税、缴已计提的所得税);
  ② 贷款登记: DK001 安徽锦润公司、DK002 河北贺波公司 (股东借款, no interest); her 16 资金台帐 rows with 股东借款 get the 贷款编号;
  ③ 基础资料: the three tax rates are gone (含税); her settings, accounts, autofilter kept;
  ④ report book: her 首页 picks (B4 2026).
Only for that upload: the sheets, headers, rows and values touched are asserted first.
usage: python3 -I rev1203_96.py <her 录入本> <her 报表本> <输出资料夹> <recalc.py> [--merged <合并验算档>]
       python3 -I rev1203_96.py <her 录入本> <her 报表本> --plan   (only the checks and the list of changes)"""
import copy
import datetime as dt
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
sys.dont_write_bytecode = True
import openpyxl
from openpyxl.comments import Comment
import layout1202_96 as O
from layout96 import *
import presets96 as P

AUTHOR = '2026-12-03 修改'
NOTE_SHEET = '搬资料说明'
LOANS = [('DK001', '安徽锦润公司'), ('DK002', '河北贺波公司')]
CAT_RENAME = {'缴增值税': '增值税'}


def _tables():
    """(id, old sheet, old columns, new columns, keys, first row, last row (old capacity))"""
    return [
        ('dw', O.DW, O.DWc, DWc, [k for k in O.DW_INPUT if k != 'l0'], R0, O.DW1),
        ('zj', O.ZJ, O.ZJc, ZJc, O.ZJ_INPUT + ['cat'], R0, O.ZJ1),
        ('sd', O.SD, O.SDc, SDc, O.SD_INPUT + O.SD_CALC, R0, O.SD1),
        ('pt', O.PT, O.PTc, PTc, O.PT_INPUT + O.PT_CALC, R0, O.PT1),
        ('gj', O.GJ, O.GJc, GJc, O.GJ_INPUT + O.GJ_CALC, R0, O.GJ1),
        ('dj', O.DJ, O.DJc, DJc, O.DJ_INPUT, R0, O.DJ1),
        ('zc', O.ZC, O.ZCc, ZCc, [k for k in O.ZC_INPUT if k != 'tax'] + O.ZC_CALC, R0, O.ZC1),
        ('ht', O.HT, O.HTc, HTc, O.HT_INPUT, R0, O.HT1),
    ]


CALC = {'sd': O.SD_CALC, 'pt': O.PT_CALC, 'gj': O.GJ_CALC, 'zc': O.ZC_CALC}
DATE_KEYS = {'zj': ('date', 'gm'), 'sd': ('d1', 'd2'), 'pt': ('month',), 'gj': ('month', 'd1', 'd2'), 'dj': ('month',),
             'zc': ('buy', 'book', 'start', 'disp'), 'ht': ('date',)}


def as_date(v):
    """WPS keeps some yyyy年m月d日 cells as plain serial numbers"""
    if isinstance(v, dt.datetime):
        return v.date() if (v.hour, v.minute, v.second) == (0, 0, 0) else v
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 20000 < v < 80000 and v == int(v):
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    return v


def s_(v):
    return str(v).strip() if v is not None else ''


class Her:
    def __init__(self, entry_path, report_path):
        wb = openpyxl.load_workbook(entry_path, data_only=False)
        assert wb.sheetnames == [O.GD, NOTE_SHEET, O.JC, O.DW, O.ZJ, O.SD, O.PT, O.GJ, O.DJ, O.ZC, O.HT, O.QC, O.MSG], wb.sheetnames
        self.wb = wb
        self.vals, self.comments, self.typed_over = {}, {}, []
        for tid, sheet, oc, nc, keys, r0, r1 in _tables():
            ws = wb[sheet]
            visible = [k for k, _ in getattr(O, f'{tid.upper()}_SPEC')][:[k for k, _ in getattr(O, f'{tid.upper()}_SPEC')].index('tip') + 1]
            for k in visible:
                for r in range(r0, r1 + 1):
                    cell = ws[f'{oc[k]}{r}']
                    v = cell.value
                    if cell.comment is not None:
                        assert k in keys, (tid, r, k)
                        self.comments[(tid, r, k)] = (cell.comment.text, cell.comment.author)
                    if v is None or v == '':
                        continue
                    if isinstance(v, str) and v.startswith('='):
                        assert k not in keys or k in CALC.get(tid, []), (tid, r, k, v)
                        continue
                    if k not in keys:
                        self.typed_over.append((tid, r, k, v))
                        continue
                    self.vals[(tid, r, k)] = as_date(v) if k in DATE_KEYS.get(tid, ()) else v
            for k in [x for x in ('l0', 'tax') if x in oc]:
                assert not any(ws[f'{oc[k]}{r}'].value not in (None, '') for r in range(r0, r1 + 1)), (tid, k)
        assert not self.typed_over, self.typed_over[:10]
        ws = wb[O.QC]
        assert not any(ws[f'{O.QCc[k]}{r}'].value not in (None, '') for k in O.QC_INPUT for r in range(R0, O.QC1 + 1))
        ws = wb[O.JC]
        self.settings = {}
        for k, r in O.SET.items():
            v = ws[f'B{r}'].value
            if k in ('tax_e', 'tax_s', 'tax_p'):
                assert v == {'tax_e': 0.13, 'tax_s': 0.06, 'tax_p': 0.13}[k], (k, v)
                continue
            if v is not None and not (isinstance(v, str) and v.startswith('=')):
                self.settings[k] = as_date(v) if k == 'open' else v
        self.accounts = [[ws[f'{O.ACCc[k]}{r}'].value for k in ('name', 'type', 'open', 'note')] for r in range(O.ACC0, O.ACC1 + 1)
                         if s_(ws[f'{O.ACCc["name"]}{r}'].value)]
        self.cats = [[ws[f'{O.CATc[k]}{r}'].value for k in ('name', 'type', 'gs', 'cg', 'note')] for r in range(O.CAT0, O.CAT1 + 1)
                     if s_(ws[f'{O.CATc["name"]}{r}'].value)]
        self.autofilter = ws.auto_filter.ref
        self.note_ws = wb[NOTE_SHEET]
        rb = openpyxl.load_workbook(report_path)
        self.report_sel = {'首页': {ref: rb['首页'][ref].value for ref in ('B4', 'D4')}}

    def get(self, tid, r, k):
        return self.vals.get((tid, r, k))

    def rows(self, tid):
        return sorted({r for (t, r, _k) in self.vals if t == tid})


def plan(h):
    put, notes, log = {}, {}, []
    # ① 收支类别
    names = [s_(c[0]) for c in h.cats]
    assert names == P.CATEGORIES_1202_NAMES, names
    new_names = [c[0] for c in P.CATEGORIES]
    for r in h.rows('zj'):
        cat = s_(h.get('zj', r, 'cat'))
        if cat in CAT_RENAME:
            put[('zj', r, 'cat')] = CAT_RENAME[cat]
            log.append(f'资金台帐第 {r} 行 收支类别 {cat} → {CAT_RENAME[cat]}')
        else:
            assert cat in new_names, (r, cat)
    log.append(f'收支类别换成新的 {len(P.CATEGORIES)} 个（她的 48 个跟 12-02 交付的一样；缴增值税改名增值税，'
               f'新加 {"、".join(n for n in new_names if n not in names and n not in CAT_RENAME.values())}）')
    # ② 贷款编号
    units = {s_(h.get('dw', r, 'name')): r for r in h.rows('dw')}
    loan_of = {}
    for no, party in LOANS:
        assert party in units and s_(h.get('dw', units[party], 'type')) == '股东', party
        loan_of[party] = no
    first = {}
    n_rows = {no: 0 for no, _ in LOANS}
    for r in h.rows('zj'):
        cat = s_(h.get('zj', r, 'cat'))
        if P.CATEGORIES[new_names.index(CAT_RENAME.get(cat, cat))][1] not in ('借款', '借款利息'):
            continue
        party = s_(h.get('zj', r, 'party'))
        assert cat == '股东借款' and party in loan_of, (r, cat, party)
        no = loan_of[party]
        put[('zj', r, 'loan')] = no
        n_rows[no] += 1
        first.setdefault(no, h.get('zj', r, 'date'))
    assert sum(n_rows.values()) == 16, n_rows
    for no, party in LOANS:
        log.append(f'贷款登记 {no} {party}（股东借款，不计息）；资金台帐 {n_rows[no]} 行股东借款填了 {no}')
    loans = [dict(no=no, party=party, type='股东借款', d1=first[no],
                  note=f'{AUTHOR}加的：资金台帐 {n_rows[no]} 行「股东借款」填了这个编号；没有约定利息')
             for no, party in LOANS]
    return dict(put=put, notes=notes, loans=loans, log=log, n_rows=n_rows)


# ===================================================================================== writing the new entry book
def comment(cell, text, author=AUTHOR):
    lines = text.count('\n') + 1 + len(text) // 28
    c = Comment(text, author)
    c.width, c.height = 260, min(400, 20 + 16 * lines)
    cell.comment = c


def new_notes(Pn):
    return [(hd, [x.format(**Pn['n_rows']) if '{' in x else x for x in body]) for hd, body in NEW_NOTES_T]


def copy_note_sheet(wb, h, Pn):
    """her 资料说明 sheet as it is (values, styles, widths, heights, merges), then the 2026-12-03 section"""
    src = h.note_ws
    ws = wb.create_sheet(NOTE_SHEET, 1)
    ws.sheet_properties.tabColor = src.sheet_properties.tabColor
    for row in src.iter_rows():
        for c in row:
            d = ws.cell(c.row, c.column, c.value)
            if c.has_style:
                d.font, d.fill, d.border = copy.copy(c.font), copy.copy(c.fill), copy.copy(c.border)
                d.alignment, d.number_format = copy.copy(c.alignment), c.number_format
    for k, cd in src.column_dimensions.items():
        ws.column_dimensions[k].width = cd.width
    for k, rd in src.row_dimensions.items():
        if rd.height:
            ws.row_dimensions[k].height = rd.height
    for m in src.merged_cells.ranges:
        ws.merge_cells(str(m))
    last = max(r for r in range(1, src.max_row + 1) if any(src.cell(r, c).value is not None for c in (1, 2)))
    head_cell = next(src.cell(r, 1) for r in range(2, last + 1) if src.cell(r, 1).value)
    body_cell = next(src.cell(r, 2) for r in range(2, last + 1) if src.cell(r, 2).value)
    x = last + 2
    for head_, body in new_notes(Pn):
        c = ws.cell(x, 1, head_)
        c.font, c.fill, c.alignment = copy.copy(head_cell.font), copy.copy(head_cell.fill), copy.copy(head_cell.alignment)
        x += 1
        for line in body:
            c = ws.cell(x, 2, line)
            c.font, c.alignment = copy.copy(body_cell.font), copy.copy(body_cell.alignment)
            units = sum(2 if ord(ch) > 255 else 1 for ch in line)
            ws.row_dimensions[x].height = 16 * (-(-units // 100)) + 4
            x += 1
        x += 1
    return ws


NEW_NOTES_T = [
    ('五、2026-12-03 改了什么', [
        '会计科目：新加【会计科目】表（系统科目在前面，自己可以加明细科目，例如 222106 应交税费—应交企业所得税）。每一行资金台帐、售电、购电、'
        '资产的借贷都自动记到科目上；报表本新加科目余额表、明细账（选科目、起止日期查）、凭证列表、记账凭证（资金台帐一行一张记账凭证，'
        '售电、购电、资产、跨月费用、手工凭证、计提折旧摊销、计提利息、结转损益是转账凭证）。每个月底自动结转损益到本年利润，12 月转未分配利润。',
        '收入、成本都按含税金额（第二部分最后一条「收入、成本不含税」不再适用）：售电收入＝订单总额（拆成电费实收、服务费实收），购电成本＝电费账单'
        '的电度电费、基本电费；交的增值税记税金及附加，不冲应交税费。基础资料里原来的三个税率（电费 13%、服务费 6%、购电 13%）拿掉了。',
        '收支类别换成新的清单：「缴增值税」改名「增值税」（费用，记税金及附加）；新加「银行借款」、「借款利息」（付贷款利息，填贷款编号）、'
        '「企业所得税」（没计提的，交了就记所得税费用）、「缴已计提的所得税」（交手工凭证计提过的企业所得税，冲应交税费）。',
        '贷款：新加【贷款登记】，DK001 安徽锦润公司、DK002 河北贺波公司（股东借款，没有约定利息）；资金台帐 16 行「股东借款」都填了贷款编号'
        '（锦润 {DK001} 行、贺波 {DK002} 行）。报表本【贷款明细】看每笔贷款的年初本金、借入、还本、月末本金、利息。以后的银行贷款在贷款登记加一行，'
        '借钱、还本金记「银行借款」，付利息记「借款利息」，都填贷款编号；按月计提的报表本自动计提利息。',
        '手工凭证：新加【手工凭证】表，系统不会自动做的分录（计提企业所得税、更正、重分类）一行一个分录，同一个月、同一个凭证号的几行是一张凭证，'
        '借贷要平。企业所得税两种记法：① 交了才记：资金台帐选「企业所得税」；② 先计提：手工凭证借 5801 所得税费用、贷 222106 应交税费—'
        '应交企业所得税，交的时候资金台帐选「缴已计提的所得税」。',
        '期初余额改成按科目填（科目、往来单位、借方、贷方），开账那天的余额都是 0，没有要填的。',
    ]),
]


def apply(wb, h, Pn):
    put = Pn['put']
    tabs = {t[0]: t for t in _tables()}
    # 基础资料: settings, her accounts, the new 收支类别, her autofilter
    ws = wb[JC]
    for k, v in h.settings.items():
        ws[f'B{SET[k]}'] = v
    for r in range(ACC0, ACC1 + 1):
        for k in ('name', 'type', 'open', 'note'):
            ws[f'{ACCc[k]}{r}'] = None
    for n, (name, typ, opn, note) in enumerate(h.accounts):
        for k, v in zip(('name', 'type', 'open', 'note'), (name, typ, opn, note)):
            if v is not None:
                ws[f'{ACCc[k]}{ACC0 + n}'] = v
    for r in range(CAT0, CAT1 + 1):
        for k in ('name', 'type', 'gs', 'cg', 'km', 'note'):
            ws[f'{CATc[k]}{r}'] = None
    for n, c in enumerate(P.CATEGORIES):
        for k, v in zip(('name', 'type', 'gs', 'cg', 'km', 'note'), c):
            if v not in (None, ''):
                ws[f'{CATc[k]}{CAT0 + n}'] = v
    ws.auto_filter.ref = f'A4:{CATc["tip"]}{CAT1}'
    # the tables, row for row
    for tid, (_t, _osh, oc, nc, keys, r0, r1) in tabs.items():
        sheet = {'dw': DW, 'zj': ZJ, 'sd': SD, 'pt': PT, 'gj': GJ, 'dj': DJ, 'zc': ZC, 'ht': HT}[tid]
        ws = wb[sheet]
        for k in keys:
            for r in range(r0, r1 + 1):
                key = (tid, r, k)
                v = put[key] if key in put else h.get(tid, r, k)
                if v is not None:
                    ws[f'{nc[k]}{r}'] = v
                cmt = h.comments.get(key)
                if cmt:
                    comment(ws[f'{nc[k]}{r}'], cmt[0], cmt[1] or '搬资料')
        if tid == 'zj':
            for (t, r, k), v in put.items():
                if t == 'zj' and k == 'loan':
                    ws[f'{ZJc["loan"]}{r}'] = v
    # 贷款登记
    ws = wb[LN]
    for n, x in enumerate(Pn['loans']):
        rr = R0 + n
        for k in ('no', 'party', 'type', 'd1', 'note'):
            ws[f'{LNc[k]}{rr}'] = x[k]
    copy_note_sheet(wb, h, Pn)
    return wb


def fill_report(h):
    def f(wb):
        for sh, cells in h.report_sel.items():
            for ref, v in cells.items():
                wb[sh][ref] = v
    return f


# ===================================================================================== checks after the recalculation
def verify(src, h, Pn):
    bad = []

    def chk(name, got, exp, tol=0.006):
        ok = (abs((got or 0) - exp) <= tol) if isinstance(exp, (int, float)) else got == exp
        print(('  ✓ ' if ok else '  ✗ ') + f'{name}: {got!r}（应为 {exp!r}）')
        if not ok:
            bad.append(name)

    print('== 提示（红字＝要改，注意＝看一下）')
    for name, sheet, letter, r0, r1 in [('基础资料·账户', JC, ACCc['tip'], ACC0, ACC1), ('基础资料·收支类别', JC, CATc['tip'], CAT0, CAT1),
                                        ('会计科目', KM, KMc['tip'], R0, KM1), ('往来单位', DW, DWc['tip'], R0, DW1),
                                        ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1), ('售电登记', SD, SDc['tip'], R0, SD1),
                                        ('平台统计', PT, PTc['tip'], R0, PT1), ('购电登记', GJ, GJc['tip'], R0, GJ1),
                                        ('电价表', DJ, DJc['tip'], R0, DJ1), ('资产登记', ZC, ZCc['tip'], R0, ZC1),
                                        ('贷款登记', LN, LNc['tip'], R0, LN1), ('手工凭证', SG, SGc['tip'], R0, SG1),
                                        ('合同台账', HT, HTc['tip'], R0, HT1), ('期初余额', QC, QCc['tip'], R0, QC1)]:
        ws = src[sheet]
        tips = [(r, s_(ws[f'{letter}{r}'].value)) for r in range(r0, r1 + 1) if s_(ws[f'{letter}{r}'].value)]
        red = [t for t in tips if not t[1].startswith('注意') and not t[1].startswith('（')]
        orange = [t for t in tips if t[1].startswith('注意')]
        print(f'   {name}: 红字 {len(red)}，注意 {len(orange)}' + (f'，例如 {red[:3]}' if red else '') + (f'，{orange[:3]}' if orange else ''))
        if red:
            bad.append(f'{name} 红字')
    print('== 资金台帐、贷款')
    ws = src[JC]
    bal = {s_(ws[f'{ACCc["name"]}{r}'].value): ws[f'{ACCc["bal"]}{r}'].value for r in range(ACC0, ACC1 + 1) if s_(ws[f'{ACCc["name"]}{r}'].value)}
    chk('公户 余额（记到最后：11-22 359,772.28，11-24 转备用金 2,000 以后）', bal.get('公户'), 357772.28)
    chk('备用金 余额', bal.get('备用金（现金）'), 1696.58)
    chk('承兑汇票 余额', bal.get('承兑汇票'), 0)
    ws = src[LN]
    for i, (no, party, want) in enumerate((('DK001', '安徽锦润公司', 1134522.78), ('DK002', '河北贺波公司', 1560816))):
        rr = R0 + i
        chk(f'{no} {party} 本金余额', ws[f'{LNc["bal"]}{rr}'].value, want)
        chk(f'{no} 状态', ws[f'{LNc["state"]}{rr}'].value, '正常')
    print('== 报表')
    rows = {}
    from rbase96 import ROWS
    ws = src['资产负债表']
    for k in ('loan_h', 'cap', 'chk', 'cash', 'adv', 'fa_n', 'ap', 'ta', 're'):
        rows[k] = ws[f'B{ROWS["zc_" + k]}'].value
    chk('股东借款（资产负债表）', rows['loan_h'], 1134522.78 + 1560816)
    chk('实收资本', rows['cap'], 3490000)
    for col in 'BCD':
        chk(f'资产负债表核对 {col}', ws[f'{col}{ROWS["zc_chk"]}'].value, 0)
    print('   货币资金', rows['cash'], '车队预存', rows['adv'], '固定资产净值', rows['fa_n'], '应付', rows['ap'], '资产合计', rows['ta'],
          '未分配利润', rows['re'])
    ws = src['科目余额表']
    chk('科目余额表 借贷平衡', s_(ws['A3'].value)[:4], '借贷平衡')
    ws = src['首页']
    chk('结转损益核对', ws[f'B{ROWS["home_rem0"] + 6}'].value, 0)
    ws = src['利润表']
    for k in ('rev', 'cogs', 'gp', 'np'):
        print(f'   利润表 {k}: 本月 {ws["B" + str(ROWS["lr_" + k])].value}，本年 {ws["C" + str(ROWS["lr_" + k])].value}，'
              f'开账以来 {ws["D" + str(ROWS["lr_" + k])].value}')
    print('verify ok' if not bad else f'verify: {len(bad)} 项不对 {bad}')
    return not bad


def main():
    args = sys.argv[1:]
    merged = None
    if '--merged' in args:
        k = args.index('--merged')
        merged = args[k + 1]
        del args[k:k + 2]
    dry = '--plan' in args
    args = [a for a in args if a != '--plan']
    entry_path, report_path = args[:2]
    h = Her(entry_path, report_path)
    print('her book:', len(h.vals), 'values,', len(h.comments), 'comments; settings', h.settings, 'accounts', h.accounts,
          'autofilter', h.autofilter, 'report picks', h.report_sel)
    Pn = plan(h)
    for line in Pn['log']:
        print('·', line)
    if dry:
        return
    outdir, recalc = args[2:4]
    import build96
    info = build96.main(outdir, recalc, lambda wb: apply(wb, h, Pn), fill_report(h), merged_path=merged)
    ok = verify(info['src'], h, Pn)
    sys.exit(0 if ok else 1)


if __name__ == '__main__':
    main()
