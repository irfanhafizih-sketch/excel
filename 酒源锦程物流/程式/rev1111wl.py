"""rev1111wl.py <她的录入本> <她的报表本> <输出资料夹> <xlsx skill 的 recalc.py>
2026-11-11 那次修改（只适用那次上传：表头、旧公式、文字都有 assert 检查）：工资照她的 10 月工资表。
录入本直接改她传来的那一本（她的资料、格式、筛选、批注都保留）；报表本用程式重新产生（选项照她的报表本）。
  1. 【工资子表】换成 10 月工资表的格式：一个司机一个工资月份一行（预支款、费用、剩余款项、预支工资、趟数、补贴工资、扣款、保底工资、
     应发工资、个税、实发工资、备注、起止日期、工资合计、帐上还欠他），淡绿的从帐上带；原来那几行（10、11 月的保底+超趟）拿掉，
     换成她 10 月工资表的 6 个人。
  2. 【基础资料】①第 11 行加「工资月份截止日」＝9（10 月工资＝10 月 10 日～11 月 9 日）；④万远浪、李雷、程超保底 9000，
     王超、余昌万、田少波保底 10000，保底 20 趟、超出每趟 300（计薪方式还是按趟：没填工资子表的月份照样按趟）。
  3. 隐藏的【工资计算】按工资月份重算（工资子表的月份按那一行，没填的按④）；运费明细「工资计算行」按工资月份，
     「自有车没填这一趟的司机工资」只在按趟的月份提示。
  4. 报表本：司机工资汇总、司机工资年度汇总跟新的工资子表一样的栏位；运费结算单、应付对账单的大写金额不用
     TEXT(…,"[DBNum2]…")（WPS 一个字一个字写：272,788.91 写成「贰柒贰柒捌捌元玖角壹分」），改成按每一位数字拼。
  5. 【资金台帐】：她排序时筛选范围是 A3:AM5003（连隐藏的结余计算 AI～AM 一起排），每个账户一行的那一块跟着资料行错开了
     （第 13、23 行排进了别的资料，账户 10 以后往下错一、两行，D2、G2 还是看第 4～33 行）：整块清掉，照新位置（跟资料隔一个空栏，
     AJ～AN）重写，筛选范围改回 A3:P5003（以后 WPS 自动选范围也只到 AH）。
合并验算：改过的录入本＋报表本（本地参照）一起用 LibreOffice 算，0 个公式错误；录入本每个算出来的数跟她上传时 WPS 算的比，
列出不一样的（只应该是工资有关的）。"""
import datetime
import os
import re
import sys
import time
import warnings

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
warnings.filterwarnings('ignore')
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.workbook.external_link.external import ExternalLink, ExternalBook, ExternalSheetNames
from openpyxl.packaging.relationship import Relationship
from openpyxl.utils import column_index_from_string as CI, get_column_letter as CL
from openpyxl.worksheet.dimensions import ColumnDimension
from copy import copy
import entrywl
import guidewl
from common import plain, inp
from layoutwl import *
from reportwl import build_report
from rbasewl import REPORT_SHEETS, PRINT, HOME, JSD, YFD
from buildwl import run_recalc, write_print_areas, calc_settings
from inject import inject
from shared import share

CUT = 9
# her 10月工资表 (原版/2026-11-11_酒源物流工资统计表-10月工资表.xls, 10月工资 表): 姓名、预支款、费用、预支工资、趟数、补贴工资（她的公式）、保底工资、备注
OCT = [('万远浪', 21200, 19526.82, 5000, 23, '=3*300', 9000, '截止9号'),
       ('李雷', 23800, 23666.42, 6000, 25, '=5*300', 9000, '截止9号'),
       ('程超', 25500, 24771.59, 7000, 25, '=5*300', 9000, '截止9号'),
       ('王超', 18500, 18248.13, 5000, 25, '=5*300', 10000, '截止9号'),
       ('余昌万', None, None, None, None, None, 10000, None),
       ('田少波', None, None, None, None, None, 10000, None)]
OCT_WANT = {'万远浪': 3226.82, '李雷': 4366.42, '程超': 2771.59, '王超': 6248.13}     # her 应发＝实发
BASES = {'万远浪': 9000, '李雷': 9000, '程超': 9000, '王超': 10000, '余昌万': 10000, '田少波': 10000}
QUOTA, EXTRA = 20, 300
# 她的录入本（2026-11-11）：驾驶员在④的哪一行
DRV_ROW = {'万远浪': 5, '程超': 7, '王超': 8, '田少波': 10, '余昌万': 11, '李雷': 12}
OLD_GZ_HEAD = ['序号', '月份（填那个月任何一天）', '驾驶员', '计薪方式', '保底工资', '保底趟数（含几趟）', '超出每趟补贴',
               '其他加减（奖励＋、扣款－）', '加减说明', '本月趟数', '本月运费', '按趟工资合计', '应发工资', '个税', '实发工资', '问题提示']
OLD_GJ_HEAD = ['驾驶员序', '第几个月', '月份', '年月', '驾驶员', '工资子表行', '趟数', '按趟工资', '运费', '计薪方式', '保底工资',
               '保底趟数', '超趟补贴', '其他加减', '应发工资', '个税', '实发工资', '每趟分摊', '没有趟次的工资']
OLD_GZ_KEY = "工资子表!$U$4:$U$1203"
OLD_DR_NETW = "=IF(TRIM(T{i}&\"\")=\"\",0,SUMIFS(工资计算!$Q$4:$Q$2403,工资计算!$A$4:$A$2403,{k}))"
GUIDE_ROWS = {12: (guidewl.G_SET_OLD, guidewl.G_SET), 15: (guidewl.G_DRV_OLD, guidewl.G_DRV), 31: (guidewl.G_ZJ3_OLD, guidewl.G_ZJ3),
              **{36 + j: (guidewl.G_WAGE_OLD[j], guidewl.G_WAGE[j]) for j in range(4)}}
NEW_NAMES = ('工资子表键', '工资截止日', '最后记录日', '驾驶员期初', '工资方式', '工资月初欠款', '工资月末欠款')


def norm(f):
    """WPS drops the quotes around sheet names"""
    return (f or '').replace("'", '') if isinstance(f, str) else f


def her_msgs(wb):
    ws = wb[MSG]
    out = [ws.cell(r, 1).value for r in range(2, ws.max_row + 1)]
    while out and out[-1] is None:
        out.pop()
    return ['' if v is None else v for v in out]


def fix_entry(wb, log=print):
    """change her entry book in place; returns the rows of the old 工资子表 that were taken out"""
    ys_, jc, sm = wb[YS], wb[JC], wb[SM]
    # 0. the tip texts: her list stays (the codes in her other sheets point at it); new texts go at the end
    msgs = her_msgs(wb)
    assert len(msgs) == 78 and msgs[0] == '' and msgs[-1] == '类别名称重复（只认第一个）', len(msgs)
    entrywl.MSGS[:] = msgs

    # 1. 工资子表: the old rows (printed), then a new sheet in the same place
    old = wb[GZB]
    assert [old.cell(3, c).value for c in range(1, 17)] == OLD_GZ_HEAD, [old.cell(3, c).value for c in range(1, 17)]
    dropped = []
    for r in range(R0, GZ1 + 1):
        month, drv = old.cell(r, 2).value, old.cell(r, 3).value
        if month in (None, '') and drv in (None, ''):
            continue
        typed = {OLD_GZ_HEAD[c - 1]: old.cell(r, c).value for c in range(4, 10)
                 if old.cell(r, c).value not in (None, '') and not str(old.cell(r, c).value).startswith('=')}
        dropped.append((r, [month, drv, typed]))
    gj_old = wb[GJ]
    assert [gj_old.cell(3, c).value for c in range(1, 20)] == OLD_GJ_HEAD
    assert norm(wb.defined_names['工资子表键'].attr_text) == OLD_GZ_KEY, wb.defined_names['工资子表键'].attr_text
    i_gz, i_gj = wb.sheetnames.index(GZB), wb.sheetnames.index(GJ)
    del wb[GZB]
    ws = wb.create_sheet(GZB, i_gz)
    entrywl._gz(ws)
    for j, (name, adv, fee, sadv, n, bonus, base, note) in enumerate(OCT):
        r = R0 + j
        C = GZc
        ws[f'{C["month"]}{r}'] = datetime.datetime(2026, 10, 1)
        ws[f'{C["drv"]}{r}'] = name
        for k, v in (('adv', adv), ('fee', fee), ('sadv', sadv), ('n', n), ('bonus', bonus), ('base', base), ('note', note)):
            if v is not None:
                ws[f'{C[k]}{r}'] = v                  # typed over the light-green default (the cell stays light green)
    # 2. 工资计算: rebuilt (hidden)
    del wb[GJ]
    ws = wb.create_sheet(GJ, i_gj)
    entrywl._gj(ws)
    ws.sheet_state = 'hidden'

    # 3. 基础资料: ① 工资月份截止日, the note, ④ 保底 / 保底趟数 / 超趟补贴, the drivers' 实发工资合计 (new 工资计算 columns)
    row = SET['cut']
    assert jc[f'A{row}'].value is None and jc[f'B{row}'].value is None
    plain(jc, row, 'A', SET_LABELS['cut'], wrap=True)
    c = inp(jc, row, 'B', CUT)
    c.number_format = '0'
    jc.row_dimensions[row].height = 30
    entrywl.cut_validation(jc)
    assert jc['A2'].value == entrywl.JC_NOTE_OLD, jc['A2'].value[:80]
    jc['A2'].value = entrywl.JC_NOTE
    assert norm(jc['A15'].value) == norm(entrywl.codechain([(f'NOT(ISNUMBER(B{SET["open"]}))', '①开账日期要填（工资、余额都从开账日算）')])), \
        jc['A15'].value
    jc['A15'].value = entrywl.jc_tip()
    for name, x in DRV_ROW.items():
        assert jc[f'{DRc["name"]}{x}'].value == name, (x, jc[f'{DRc["name"]}{x}'].value)
        assert jc[f'{DRc["method"]}{x}'].value == '按趟'
        for k in ('base', 'quota', 'extra'):
            assert jc[f'{DRc[k]}{x}'].value is None, (name, k, jc[f'{DRc[k]}{x}'].value)
        jc[f'{DRc["base"]}{x}'] = BASES[name]
        jc[f'{DRc["quota"]}{x}'] = QUOTA
        jc[f'{DRc["extra"]}{x}'] = EXTRA
    for x in range(DR0, DR1 + 1):
        k = x - DR0 + 1
        cell = jc[f'{DRc["netw"]}{x}']
        assert norm(cell.value) == OLD_DR_NETW.format(i=x, k=k), (x, cell.value)
        cell.value = f'=IF({entrywl.tr(DRc["name"] + str(x))}="",0,SUMIFS({entrywl.gj("netw")},{entrywl.gj("drv_i")},{k}))'

    # 4. 运费明细: 工资计算行 by salary month, the 自有车 wage tip by the month's 计薪方式 (only where her rows have the formulas)
    n_rows = 0
    for r in range(R0, YS1 + 1):
        gm, tip = ys_[f'{YSc["gm"]}{r}'], ys_[f'{YSc["tip"]}{r}']
        if gm.value is None and tip.value is None:
            continue
        assert norm(gm.value) == norm(entrywl.gm_formula(r, before_1111=True)), (r, gm.value)
        assert norm(tip.value) == norm(entrywl.ys_tip(r, before_1111=True)), (r, tip.value[:120])
        gm.value = entrywl.gm_formula(r)
        tip.value = entrywl.ys_tip(r)
        n_rows += 1
    log(f'  运费明细：改了 {n_rows} 行的工资计算行、问题提示')

    # 5. names, tip texts, 使用说明
    for k in NEW_NAMES:
        assert k == '工资子表键' or k not in wb.defined_names, k
    names = {'工资子表键': entrywl.gz('gk'), '工资截止日': f"{entrywl.q(JC)}$B${SET['cut']}", '最后记录日': f"{entrywl.q(JC)}$B$13",
             '驾驶员期初': f"{entrywl.q(JC)}${DRc['open']}${DR0}:${DRc['open']}${DR1}", '工资方式': entrywl.gj('mode'),
             '工资月初欠款': entrywl.gj('b0'), '工资月末欠款': entrywl.gj('b1')}
    for k, v in names.items():
        if k in wb.defined_names:
            del wb.defined_names[k]
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    assert len(entrywl.MSGS) < 399
    m = wb[MSG]
    for i, t in enumerate(entrywl.MSGS):
        m.cell(2 + i, 1, t if t else None)
    log(f'  提示文字：{len(msgs)} 条 → {len(entrywl.MSGS)} 条（新的接在后面）')
    for r, (old_t, new_t) in GUIDE_ROWS.items():
        assert sm[f'B{r}'].value == old_t, (r, sm[f'B{r}'].value)
        sm[f'B{r}'].value = new_t
        sm.row_dimensions[r].height = 15 * max(1, (len(new_t) + 69) // 70)
    # 6. 资金台帐 per-account block
    fix_zj_block(wb, log)
    return dropped


def split_cols(ws, lo, hi):
    """<col> groups that overlap columns lo..hi become one column each there (same width, hidden, style), so that setting one
    column's width or hidden flag doesn't write two overlapping <col> ranges (WPS saved her 资金台帐 Q～AM as one group)"""
    for key, d in list(ws.column_dimensions.items()):
        a, b = d.min, d.max
        if a is None or b is None or b < lo or a > hi or a == b:
            continue
        del ws.column_dimensions[key]
        parts = (([(a, lo - 1)] if a < lo else []) + [(x, x) for x in range(max(a, lo), min(b, hi) + 1)] +
                 ([(hi + 1, b)] if b > hi else []))
        for p_, q_ in parts:
            nd = ColumnDimension(ws, index=CL(p_), width=d.width, bestFit=d.bestFit, hidden=d.hidden, outlineLevel=d.outlineLevel,
                                 collapsed=d.collapsed, min=p_, max=q_)
            nd._style = copy(d._style)
            ws.column_dimensions[CL(p_)] = nd


OLD_ACC = ['AI', 'AJ', 'AK', 'AL', 'AM']           # where the per-account block was (2026-11-06 layout, no empty column)
OLD_ACC_HEAD = ['账户：看得见的行', '账户：全部的行', '算这个账户', '结余（到截止那一行）', '截止']


def fix_zj_block(wb, log=print):
    """资金台帐: the per-account block moved with her sort; clear it wherever it is and write it again in the new place"""
    zj = wb[ZJ]
    assert zj.auto_filter.ref == f'A3:AM{ZJ1}', zj.auto_filter.ref
    assert [zj[f'{c}3'].value for c in OLD_ACC] == OLD_ACC_HEAD, [zj[f'{c}3'].value for c in OLD_ACC]
    assert '$AK$4:$AK$33' in zj['D2'].value and '$AL$4:$AL$33' in zj['G2'].value, (zj['D2'].value, zj['G2'].value)
    assert all(zj.cell(r, c).value is None for r in range(1, zj.max_row + 1) for c in (CI('AN'), CI('AO')))
    where = {}
    for r in range(R0, zj.max_row + 1):
        m = re.match(r'=IF\(INDEX\(账户,(\d+)\)&""="",0,COUNTIF\(', str(zj[f'AJ{r}'].value or ''))
        if m:
            where[int(m.group(1))] = r
    assert sorted(where) == list(range(1, entrywl.N_ZH_ + 1)), sorted(where)
    moved = {k: r for k, r in where.items() if r != R0 + k - 1}
    n_acc = sum(1 for x in range(ZH0, ZH1 + 1) if str(wb[JC][f'{ZHc["name"]}{x}'].value or '').strip())
    log(f'  资金台帐：结余计算那一块有 {len(moved)} 个账户错开了（账户序→行 {moved}），她现在有 {n_acc} 个账户；'
        f'清掉重写在 {ZJ_ACC["nvis"]}～{ZJ_ACC["misc"]}（{ZJ_GAP} 空着），筛选改回 A3:{ZJc["tip"]}{ZJ1}')
    for r in range(1, zj.max_row + 1):
        for c in range(CI(OLD_ACC[0]), CI(OLD_ACC[-1]) + 1):
            zj._cells.pop((r, c), None)
    split_cols(zj, CI(ZJ_GAP), CI(ZJ_ACC['misc']))
    entrywl.zj_balance(zj)
    zj.auto_filter.ref = f'A3:{ZJc["tip"]}{ZJ1}'
    zj.auto_filter.sortState = None
    return moved


def her_selections(report_path):
    """the selector cells of her report book (首页, 运费结算单, 应付对账单; 2026-11-06 layout)"""
    wb = load_workbook(report_path)
    return {HOME: {c: wb[HOME][c].value for c in ('B4', 'D4', 'F4')},
            JSD: {c: wb[JSD][c].value for c in ('B2', 'E2', 'H2', 'Q3', 'Q4', 'Q5', 'Q6')},
            YFD: {c: wb[YFD][c].value for c in ('B2', 'E2', 'G2')}}


def fill_report_from(sel):
    def f(wb):
        for sh, cells in sel.items():
            for c, v in cells.items():
                if v is not None:
                    wb[sh][c] = v
    return f


def cached(path, sheets):
    """values WPS computed when she saved (formula cells only), per entry sheet"""
    wbf = load_workbook(path, read_only=True)
    wbv = load_workbook(path, read_only=True, data_only=True)
    out = {}
    for sh in sheets:
        d = {}
        for rf, rv in zip(wbf[sh].iter_rows(), wbv[sh].iter_rows()):
            for cf, cv in zip(rf, rv):
                if isinstance(cf.value, str) and cf.value.startswith('='):
                    d[cf.coordinate] = cv.value
        out[sh] = d
    return out


def _norm(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, bool):
        return int(v)
    return '' if v is None else v


def same(a, b):
    a, b = _norm(a), _norm(b)
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) < 0.005
    if isinstance(a, datetime.date) and isinstance(b, (int, float)) or isinstance(b, datetime.date) and isinstance(a, (int, float)):
        d, n = (a, b) if isinstance(a, datetime.date) else (b, a)
        return (d - datetime.date(1899, 12, 30)).days == int(n)
    return a == b


def report_numbers(src, log=print):
    """her October rows, the ledger balance next to them, and the trip wages before 8/31 (her 9月 sheet paid trips from 8/31)"""
    gz, ys = src[GZB], src[YS]
    C = GZc
    log('  她 10 月工资表的 6 行（新工资子表算的）：')
    out = {}
    for j in range(len(OCT)):
        r = R0 + j
        v = {k: gz[f'{C[k]}{r}'].value for k in ('drv', 'adv', 'fee', 'left', 'sadv', 'n', 'bonus', 'ded', 'base', 'due', 'tax', 'netw',
                                                  'wage', 'book', 'start', 'end', 'tip')}
        out[v['drv']] = v
        want = OCT_WANT.get(v['drv'])
        chk = '' if want is None else ('  ✔ 跟她的一样' if abs((v['netw'] or 0) - want) < 0.005 and abs((v['due'] or 0) - want) < 0.005
                                       else f'  ✘ 她的是 {want}')
        log(f"    {v['drv']}: 预支款 {v['adv']} 费用 {v['fee']} 剩余 {v['left']} 预支工资 {v['sadv']} 趟数 {v['n']} 补贴 {v['bonus']} "
            f"保底 {v['base']} 应发 {v['due']} 实发 {v['netw']} 工资合计 {v['wage']} 帐上还欠他 {v['book']} "
            f"（差 {round((v['book'] or 0) - (v['netw'] or 0), 2)}）{chk} | {v['start']}～{v['end']} | {v['tip']}")
    early = {}
    for r in range(R0, YS1 + 1):
        d, drv, w = ys[f'{YSc["date"]}{r}'].value, ys[f'{YSc["driver"]}{r}'].value, ys[f'{YSc["wage"]}{r}'].value
        if isinstance(d, datetime.datetime) and d < datetime.datetime(2026, 8, 31) and drv in out and isinstance(w, (int, float)):
            early[drv] = early.get(drv, 0) + w
    log('  8/31 以前的车次工资（她 9 月工资表的工资只算 8/31 以后的车次）：' + str({k: round(v, 2) for k, v in early.items()}))
    return out, early


def main(her_entry, her_report, outdir, recalc):
    os.makedirs(outdir, exist_ok=True)
    t0 = time.time()
    sel = her_selections(her_report)
    print('她的选项：', sel)
    fill_report = fill_report_from(sel)
    before = cached(her_entry, (YS, FY, ZJ, JC))
    print('读了她的录入本', round(time.time() - t0), 's')

    # ---- merged copy: her (changed) entry sheets + report sheets with local refs, recalculated in LibreOffice
    work = os.path.join(os.path.dirname(os.path.abspath(outdir)), '_work_rev1111')
    os.makedirs(work, exist_ok=True)
    merged = os.path.join(work, '_merged_recalc.xlsx')
    wb = load_workbook(her_entry)
    dropped = fix_entry(wb)
    print(f'  原来工资子表的 {len(dropped)} 行（拿掉了，换成 10 月工资表）：')
    for r, vals in dropped:
        print('   ', r, [v.date().isoformat() if isinstance(v, datetime.datetime) else v for v in vals])
    build_report(wb, ext=False)
    fill_report(wb)
    for ws in wb.worksheets:
        for cd in ws.column_dimensions.values():
            cd.hidden = False
    wb.save(merged)
    print('合并档存好', round(time.time() - t0), 's')
    info = run_recalc(merged, recalc)
    print('recalc:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or info.get('raw'))
    src = load_workbook(merged, data_only=True)

    # ---- the entry book's numbers against what WPS had (only salary-related ones should change)
    diff = {}
    for sh, d in before.items():
        ws = src[sh]
        for ref, v in d.items():
            w = ws[ref].value
            if not same(v, w):
                diff.setdefault(sh, []).append((ref, v, w))
    for sh, lst in diff.items():
        cols = {}
        for ref, v, w in lst:
            col = re.match(r'[A-Z]+', ref).group(0)
            cols.setdefault(col, []).append((ref, v, w))
        print(f'  跟她上传时算的不一样 {sh}: {len(lst)} 格；按栏：' +
              '；'.join(f'{c} {len(x)} 格 例 {x[0]}' for c, x in sorted(cols.items(), key=lambda t: (len(t[0]), t[0]))))
    numbers = report_numbers(src)

    # ---- deliverables
    entry_path = os.path.join(outdir, ENTRY_FILE)
    wb = load_workbook(her_entry)
    fix_entry(wb, log=lambda *a: None)
    entry_sheets = list(wb.sheetnames)
    calc_settings(wb)
    wb.save(entry_path)
    print('entry injected:', inject(entry_path, src, [n for n in wb.sheetnames]))
    share(entry_path)

    report_path = os.path.join(outdir, REPORT_FILE)
    wb = Workbook()
    wb.remove(wb.active)
    build_report(wb, ext=True)
    fill_report(wb)
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=entry_sheets), id='rId1'))
    el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath',
                                Target=ENTRY_FILE, TargetMode='External', Id='rId1')
    wb._external_links.append(el)
    calc_settings(wb)
    wb.save(report_path)
    write_print_areas(report_path, PRINT)
    print('report injected:', inject(report_path, src, REPORT_SHEETS))
    share(report_path)
    print('sizes:', {os.path.basename(p): round(os.path.getsize(p) / 1e6, 1) for p in (entry_path, report_path)}, 'MB')
    print('合并验算档（连动测试用，不放进储存库）：', merged)
    print('done', round(time.time() - t0), 's')
    return info, src, diff, numbers


if __name__ == '__main__':
    main(*sys.argv[1:5])
