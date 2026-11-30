"""A066 分冊（2026-11-30）：把 11-29 交付的單本（錄入表和報表在同一本）拆成同一個資料夾裡的兩本。

- A066-1_录入本.xlsx：首页（兩本怎麼一起用、各張表的連結、常見情況怎麼記）＋八張錄入表（项目档案、基本信息、收支登记、应收登记、
  应付登记、考勤工资、发票登记、期初余额），她的資料、格式、下拉、篩選原樣。錄入表自己的公式照舊（收支登记：账户结余、人员自动带出、
  收入支出合计、客户/供应商查询；考勤工资：总天数、单价、应发）；隱藏的 _表 只留下拉清單和這些公式要用的欄（项目、甲方、供应商、
  人员、账户、收支项目、工资标准）。平時只開這一本記帳：改一格只算這一本的幾個公式。
- A066-2_报表本.xlsx：所有報表和輔助表（_参数 _收 _应 _付 _考 _票 _表 _汇）原封不動，八張錄入表換成同名的隱藏「影子表」：每一格用
  外部連結讀錄入本同一個位置，INDEX('[1]表'!整欄, ROW()+表頭位移)：
  · 錄入本插行、刪行時（報表本開著，Excel／WPS 會把範圍跟著撐大縮小；報表本關著，範圍不變），位置都對得上，跟單本裡輔助表按位置讀一樣；
  · 表頭上面插行、刪行：A1 用表頭文字找表頭在第幾行（找不到就當沒動），算出位移；
  · 基本信息① 參數（B6:B20）按 A 欄的名稱找（參數那幾行插了行也讀得對），找不到再按位置；
  · 輔助表的「录入行」（收_录入行等，報表上顯示「第几行」）＝影子表的列號＋表頭位移，指到錄入本真正的那一行。
  空格讀成空字串 ""：報表、輔助表讀錄入表的公式都是 TRIM(…&"")、N(…)、ISNUMBER(…)、…=""、SUMIFS 的文字條件這種，空格和空字串
  算出來一樣（LibreOffice 試過：只有 "<>" 條件不一樣，報表沒有用在錄入表上），所以報表的公式都沒改（只有輔助表的录入行加了位移）。
- 單本先取消隱藏、用 LibreOffice 算一次當標準：錄入本自己算的、報表本寫進去的值都從這裡來（錄入本另外自己算一次，跟標準逐格比）。
  報表本的外部連結快取（extlink.py）寫錄入本每一格要讀的值：WPS／Excel 沒更新連結、找不到錄入本時也有數。

usage: split66.py <11-29 交付的單本.xlsx> <輸出資料夾> <xlsx skill 的 recalc.py> [--truth <單本取消隱藏後算好的檔>]
（單本在 A066/原版/2026-11-30/A066_竣辉建筑安装财务模板-2026.11.29.xlsx；輸出資料夾的 _work/ 是驗算檔，不用放進儲存庫）
只適用 11-29 那一版的結構（表名、表頭、參數名稱都有 assert）。"""
import os
import re
import sys
import time
import warnings
from collections import defaultdict
from copy import copy

warnings.filterwarnings('ignore')
here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.packaging.relationship import Relationship
from openpyxl.utils import column_index_from_string as CI, get_column_letter as CL
from openpyxl.utils.cell import range_boundaries
from openpyxl.workbook.external_link.external import ExternalLink, ExternalBook, ExternalSheetNames
from openpyxl.worksheet.cell_range import MultiCellRange
from openpyxl.worksheet.hyperlink import Hyperlink

import xlmod
from build66 import run_recalc
from r66v3 import restore_print_areas
from unhide import unhide
from inject import inject
from shared import share
from extlink import write_cache

ENTRY_FILE = 'A066-1_录入本.xlsx'
REPORT_FILE = 'A066-2_报表本.xlsx'
INPUT = ['项目档案', '基本信息', '收支登记', '应收登记', '应付登记', '考勤工资', '发票登记', '期初余额']
HELPERS = ['_参数', '_收', '_应', '_付', '_考', '_票', '_表', '_汇']
# the header cell that marks where each input table starts: (column, row, text). The report book looks for it again in 录入本
# (rows 1 .. row+100) so rows inserted or deleted above it do not shift what it reads.
HEAD = {'项目档案': ('D', 4, '合同金额（含税）'), '基本信息': ('D', 5, '账户名称'), '收支登记': ('A', 7, '日期'),
        '应收登记': ('A', 4, '日期'), '应付登记': ('A', 4, '日期'), '考勤工资': ('A', 4, '月份'), '发票登记': ('A', 4, '序号'),
        '期初余额': ('A', 4, '类型')}
PARAM_ROWS = range(6, 21)                  # 基本信息 ① 参数: name in A, value in B
SLACK = 400                                # rows the external ranges reach below the last row read (rows inserted above a header)
# _表 columns 录入本 keeps: what the input sheets' formulas and drop-downs use (names 账户_名称 账户_期初 收入项目_* 支出项目_*
# 人员_姓名 人员_计薪 标准_*, lists 账户列表 项目列表 甲方列表 供应商列表 人员列表 and the columns those are built from)
TABLE_KEEP = ['A', 'O', 'T', 'V', 'Z', 'AC', 'AE', 'AG', 'AH', 'AJ', 'AK', 'AN', 'AO', 'AP', 'AQ', 'AR'] + \
             [CL(c) for c in range(CI('BA'), CI('BJ') + 1)]
# helper sheet -> input sheet it reads row by row with INDEX(input range, $A{r}+1) ($A = 1, 2, ...)
ROW_HELPERS = {'_收': '收支登记', '_应': '应收登记', '_付': '应付登记', '_考': '考勤工资', '_票': '发票登记'}
LINK_ROWS_HOME = range(24, 32)             # 首页: links to the input sheets (平时录、基本信息)
LINK_ROWS_CHECK = range(8, 12)             # 数据校验 B8:B11: links to the input sheets

CELLISH = re.compile(r'\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+')
SHEET_REF = re.compile(r"(?:'((?:[^']|'')+)'|([^\s'!(),=+\-*/&<>:;{}\"^%]+))!")


def log_to(t0):
    return lambda *a: print(f'[{time.time() - t0:7.1f}s]', *a, flush=True)


# ------------------------------------------------------------------------------------------------ what the report book reads
def _target(v):
    m = re.match(r"^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$", v)
    return ((m.group(1) or m.group(2)).replace("''", "'"), m.group(3)) if m else (None, None)


def _bounds(rng):
    rng = rng.replace('$', '')
    if ':' not in rng:
        rng = rng + ':' + rng
    return range_boundaries(rng)


def coverage(wb):
    """{input sheet: {column: (first row, last row)}}: every cell of an input sheet a formula or a name outside the input sheets
    can read. Ranges like 收支登记!$A$7:$A$20010 are read with INDEX(range, $A2+1) by the helpers: they reach as far as the
    helper has rows; other long ranges reach as far as the input sheet has anything (values, drop-downs, formats) in that column;
    short ranges (lists, a VLOOKUP table, names) are covered whole."""
    reach = {}
    for h, s in ROW_HELPERS.items():
        ws = wb[h]
        n = max(v for (r, c), cell in ws._cells.items() if c == 1 and r >= 2 and isinstance(cell.value, (int, float))
                for v in [cell.value])
        reach[s] = n + 1                     # INDEX position reached: $A + 1
    ext = {}
    for s in INPUT:
        ws = wb[s]
        col = defaultdict(int)
        for (r, c), cell in ws._cells.items():
            if cell.value is not None:
                col[c] = max(col[c], r)
        for dv in ws.data_validations.dataValidation:
            for cr in dv.sqref.ranges:
                for c in range(cr.min_col, cr.max_col + 1):
                    col[c] = max(col[c], cr.max_row)
        for cf in ws.conditional_formatting:
            for cr in cf.sqref.ranges:
                for c in range(cr.min_col, cr.max_col + 1):
                    col[c] = max(col[c], cr.max_row)
        ext[s] = col
    cover = {s: {} for s in INPUT}

    def add(s, rng, pos=None):
        c1, r1, c2, r2 = _bounds(rng)
        for c in range(c1, c2 + 1):
            if r2 - r1 < 3000:
                hi = r2
            else:
                hi = max(ext[s][c], r1 + pos - 1 if pos else 0)
                hi = min(hi, r2)
            lo0, hi0 = cover[s].get(c, (r1, hi))
            cover[s][c] = (min(lo0, r1), max(hi0, hi))
    for name, dn in wb.defined_names.items():
        s, rng = _target(dn.attr_text or '')
        if s in INPUT:
            add(s, rng)
    for ws in wb.worksheets:
        if ws.title in INPUT:
            continue
        for (r, c), cell in ws._cells.items():
            f = cell.value
            if cell.data_type != 'f' or not isinstance(f, str) or not any(s in f for s in INPUT):
                continue
            items = [t for t in Tokenizer(f).items if t.type != 'WSPACE']
            for i, t in enumerate(items):
                if t.type != 'OPERAND' or t.subtype != 'RANGE':
                    continue
                s, rng = _target(t.value)
                if s not in INPUT:
                    continue
                pos = None
                if i >= 1 and items[i - 1].type == 'FUNC' and items[i - 1].value.upper() == 'INDEX(' and ws.title in ROW_HELPERS \
                        and ROW_HELPERS[ws.title] == s and i + 4 < len(items) and items[i + 1].type == 'SEP' \
                        and re.fullmatch(r'\$?A\d+', items[i + 2].value) and items[i + 3].value == '+' \
                        and items[i + 4].value == '1':
                    pos = reach[s]
                add(s, rng, pos)
    return cover


# ------------------------------------------------------------------------------------------------------------------- 录入本
def _style(ws, ref):
    return copy(ws[ref]._style)


def _put(ws, ref, value, style):
    ws[ref].value = value
    ws[ref]._style = copy(style)


def entry_home(wb):
    """首页 of 录入本: the old 首页 without the report parts (年度/截止日、关键数、提醒、查看/项目/报表的连结), with a block on how
    the two books work together and a link to 报表本."""
    ws = wb['首页']
    assert str(ws['B22'].value).startswith('各张表') and ws['B32'].value == '查看（绿）' and ws['B46'].value.startswith('常见情况')
    assert ws['B63'].value == '注意' and ws['B65'].value.startswith('② 录入表哪里都可以插行') and ws['B66'].value.startswith('③ 记错了')
    s_head, s_green = _style(ws, 'B22'), _style(ws, 'B32')
    s_note, s_link, s_desc = _style(ws, 'B64'), _style(ws, 'B24'), _style(ws, 'C24')
    h_note = 30
    xlmod.delete_rows(wb, ws, 32, 45)          # 查看（绿）、项目（橙）、报表（深红） -> they are in 报表本
    xlmod.delete_rows(wb, ws, 4, 20)           # 报表年度、截止日期、关键数、提醒
    # now: 4 blank, 5 各张表, 6 平时录, 7-9 links, 10 基本信息, 11-14 links, 15 常见情况…, 32 注意, 33-36 ①-④
    assert str(ws['B5'].value).startswith('各张表') and ws['B6'].value == '平时录（蓝）' and ws['B10'].value == '基本信息（灰）'
    assert ws['B14'].value == '期初余额' and str(ws['B15'].value).startswith('常见情况') and ws['B32'].value == '注意'
    xlmod.insert_rows(wb, ws, 15, 3)           # 看报表 block after the 基本信息 links: 15 header, 16 link, 17 space
    _put(ws, 'B15', '看报表（在报表本：同一个文件夹的「A066-2_报表本.xlsx」）', s_green)
    ws.merged_cells.add('B15:L15')
    ws.row_dimensions[15].height = 16.5
    _put(ws, 'B16', '打开报表本', s_link)
    ws['B16'].hyperlink = Hyperlink(ref='B16', target=REPORT_FILE, display='打开报表本')
    _put(ws, 'C16', '资金报表、账户明细、应收应付、个人往来、工资表、工资汇总、项目账、费用分摊、利润表、资产负债表、月报打印、'
                    '数据校验都在报表本（这一本开着再打开它）', s_desc)
    ws.merged_cells.add('C16:L16')
    ws.row_dimensions[16].height = 14.5
    ws.row_dimensions[17].height = 8
    lines = ['① 两个文件放在同一个文件夹，文件名都不要改（报表本按「A066-1_录入本.xlsx」这个名字找录入本）；要换文件夹就两个一起搬。',
             '② 平时只开这一本记账：这里只有几个录入时要的公式（账户结余、人员自动带出、考勤单价和应发、下拉清单），改一格马上就好，不会卡。',
             '③ 要看报表：这一本开着（记完先保存），再打开报表本，报表就用这一本的数重算（数多的时候要等一下）；上面出现「安全警告／是否更新链接」'
             '时选「启用」或「更新」。报表本首页「最后一笔记录」的日期就是读到的最新一笔。',
             '④ 看完报表先把报表本关掉，再接着记账：两本都开着时，这一本每改一格报表本也跟着重算，又会变慢。关报表本时问要不要保存，选哪个都可以。',
             '⑤ 录入表照样可以插行、删行（表头上面插行也可以），报表本会按位置、按表头找回来；不要插列、删列，也不要改表名（报表本按表名和列读数）。',
             '⑥【数据校验】（哪里录错了）在报表本：录完一批到报表本看一眼，要改的回这一本改。']
    add = len(lines) + 1                       # header + lines; the blank row 4 that is there already stays below them
    xlmod.insert_rows(wb, ws, 4, add)
    _put(ws, 'B4', '录入本、报表本怎么一起用', s_head)
    ws.merged_cells.add('B4:L4')
    ws.row_dimensions[4].height = 16.5
    for k, text in enumerate(lines):
        r = 5 + k
        _put(ws, f'B{r}', text, s_note)
        ws.merged_cells.add(f'B{r}:L{r}')
        ws.row_dimensions[r].height = h_note if len(text) > 70 else 18     # B:L is about 145 wide: 70 characters a line
    r_tables = 5 + add                         # 各张表
    assert str(ws[f'B{r_tables}'].value).startswith('各张表'), ws[f'B{r_tables}'].value
    ws[f'B{r_tables}'].value = '各张表（点名字跳过去）'
    rz = 32 + 3 + add                          # 注意
    assert ws[f'B{rz}'].value == '注意', ws[f'B{rz}'].value
    assert ws[f'B{rz + 2}'].value.startswith('② 录入表哪里都可以插行') and ws[f'B{rz + 3}'].value.startswith('③ 记错了')
    ws[f'B{rz + 2}'].value = '② 录入表哪里都可以插行、删行（表头上面也可以）；不要插列、删列，不要改表名和文件名（报表本按表名、文件名读数）。'
    ws[f'B{rz + 3}'].value = '③ 记错了直接改或删整行都行；改完保存，到报表本看一眼【数据校验】。'
    fix_tall_rows(ws)
    ws['A1'].value = '=IF(TRIM(基本信息!$B$6&"")="","",TRIM(基本信息!$B$6&"")&" · ")&"建筑安装财务模板 · 录入本"'
    ws['A2'].value = ('💡 这一本是「录入本」：平时只开这一本记账（收支登记、应收登记、应付登记、考勤工资，发票登记核对用），记完保存就行；'
                      '所有表都可以插行、删行。要看利润表、资产负债表、应收应付、工资、项目账、数据校验，打开同一个文件夹里的「A066-2_报表本.xlsx」。')
    return ws


def fix_tall_rows(ws):
    """常见情况怎么记: the 个税、社保 row was one line high in the 11-29 book and its two-line text was cut off"""
    hit = [r for (r, c), cell in ws._cells.items() if c == 2 and cell.value == '个税、社保合计交的一笔']
    assert len(hit) == 1, hit
    ws.row_dimensions[hit[0]].height = 32


def trim_table(ws):
    keep = {CI(c) for c in TABLE_KEEP}
    for key in [k for k in ws._cells if k[1] not in keep]:
        del ws._cells[key]


def _sheets_in(text):
    return {(a or b).replace("''", "'") for a, b in SHEET_REF.findall(text or '')}


def prune_names(wb, keep_sheets):
    """drop the names that point at a sheet that is gone, or at a column of _表 that was emptied"""
    keep_cols = {CI(c) for c in TABLE_KEEP}
    dropped = []
    for name in list(wb.defined_names):
        t = wb.defined_names[name].attr_text or ''
        sh = _sheets_in(t)
        bad = any(s not in keep_sheets for s in sh)
        if not bad and '_表' in sh:
            for m in re.finditer(r"_表!\$?([A-Z]+)\$?\d*(?::\$?([A-Z]+)\$?\d*)?", t):
                if any(CI(x) not in keep_cols for x in (m.group(1), m.group(2) or m.group(1))):
                    bad = True
        if bad:
            del wb.defined_names[name]
            dropped.append(name)
    return dropped


def names_used(wb):
    """every defined name the formulas, drop-downs and conditional formats of the book use"""
    names = set(wb.defined_names)
    used = set()

    def scan(f):
        if not f or not isinstance(f, str):
            return
        if not f.startswith('='):
            f = '=' + f
        try:
            items = Tokenizer(f).items
        except Exception:
            return
        for t in items:
            if t.type == 'OPERAND' and t.subtype == 'RANGE' and '!' not in t.value and not CELLISH.fullmatch(t.value):
                used.add(t.value)
            if t.type == 'FUNC' and t.value.upper() == 'INDIRECT(':
                used.add('INDIRECT')
    for ws in wb.worksheets:
        for cell in ws._cells.values():
            if cell.data_type == 'f':
                scan(cell.value)
        for dv in ws.data_validations.dataValidation:
            scan(dv.formula1)
        for cf in ws.conditional_formatting:
            for rule in cf.rules:
                for f in rule.formula or []:
                    scan(f)
    for n in list(used):
        if n in names:
            scan(wb.defined_names[n].attr_text)
    return used, names


def select_first(wb):
    wb.active = 0
    for i, ws in enumerate(wb.worksheets):
        ws.sheet_view.tabSelected = (i == 0)
    home = wb.worksheets[0].sheet_view                 # 首页 opens at the top (the 11-29 book was saved scrolled to row 4)
    home.topLeftCell = 'A1'
    for sel in home.selection:
        sel.activeCell = 'A1'
        sel.sqref = 'A1'
    for v in wb.views:
        v.activeTab = 0
        v.firstSheet = 0


def calc_settings(wb):
    wb.calculation.calcId = 191029
    wb.calculation.fullCalcOnLoad = False


def build_entry(base, path, log):
    wb = load_workbook(base)
    log('录入本: loaded')
    keep = set(INPUT) | {'首页', '_表'}
    for s in [s for s in wb.sheetnames if s not in keep]:
        wb.remove(wb[s])
    trim_table(wb['_表'])
    dropped = prune_names(wb, keep)
    entry_home(wb)
    used, names = names_used(wb)
    missing = sorted(n for n in used if n not in names and n != 'INDIRECT')
    # INDIRECT(TRIM($B8)) in 收支登记's drop-down picks the names 收入 / 支出
    assert '收入' in names and '支出' in names
    assert not missing, ('录入本 uses names it does not have', missing)
    select_first(wb)
    calc_settings(wb)
    wb.save(path)
    log('录入本: saved', len(wb.sheetnames), 'sheets,', len(names), 'names (dropped', len(dropped), ')')
    return wb.sheetnames


# ------------------------------------------------------------------------------------------------------------------- 报表本
def mirror(ws, cols, labels):
    """turn an input sheet of the report book into its hidden shadow: every cell of `cols` reads the same position of the
    sheet of the same name in 录入本"""
    title = ws.title
    hcol, hrow, htext = HEAD[title]
    q = f"'[1]{title}'!"
    ws.merged_cells = MultiCellRange()
    ws._cells = {}
    ws._hyperlinks = []
    ws.data_validations.dataValidation = []
    ws.conditional_formatting = ConditionalFormattingList()
    ws.auto_filter.ref = None
    ws.print_title_rows = None
    ws.print_title_cols = None
    ws.freeze_panes = None
    ws.sheet_state = 'hidden'
    ws.protection.sheet = True
    for c, (lo, hi) in cols.items():
        assert lo > 2 or c > 1, (title, c, lo)            # A1 (offset) and A2 (note) stay free
    ws['A1'] = f'=IFERROR(MATCH("{htext}",{q}${hcol}$1:${hcol}${hrow + 100},0),{hrow})-{hrow}'
    ws['A2'] = f'这张是录入本「{title}」的影子：自动读录入本同一个位置的数，不要在这里改，改数到录入本。'
    n = 0
    for c, (lo, hi) in sorted(cols.items()):
        L = CL(c)
        rng = f'{q}${L}$1:${L}${hi + SLACK}'
        by_pos = f'IF(INDEX({rng},ROW()+$A$1)="","",INDEX({rng},ROW()+$A$1))'
        for r in range(lo, hi + 1):
            if title == '基本信息' and L == 'B' and r in PARAM_ROWS:
                at = f'MATCH("{labels[r]}",{q}$A$1:$A${hi + SLACK},0)'
                ws.cell(r, c).value = f'=IFERROR(IF(INDEX({rng},{at})="","",INDEX({rng},{at})),IFERROR({by_pos},""))'
            else:
                ws.cell(r, c).value = f'=IFERROR({by_pos},"")'
            n += 1
    return n


ROW_NUMBER_COLS = {'_收': 'AE', '_应': 'O', '_付': 'P', '_考': 'N', '_票': 'L'}     # 收_录入行 应_录入行 付_录入行 考_录入行 票_录入行


def row_numbers(wb):
    """the helpers' 录入行 (the row of each record in its input sheet, shown in 账户明细, 个人往来, 应收对账, 数据校验 as
    「第几行」): ROW() of the shadow sheet + its header offset = the row in 录入本 (the same until rows are inserted above
    a header in 录入本)"""
    n = 0
    for h, col in ROW_NUMBER_COLS.items():
        ws = wb[h]
        src = ROW_HELPERS[h]
        pat = re.compile(rf'=ROW\(INDEX\({src}!\$A\$\d+:\$A\$\d+,\$A(\d+)\+1\)\)')
        for r in range(2, ws.max_row + 1):
            c = ws[f'{col}{r}']
            if c.value is None:
                continue
            m = pat.fullmatch(c.value)
            assert m and int(m.group(1)) == r, (h, c.coordinate, c.value)
            c.value = c.value + f'+{src}!$A$1'
            n += 1
    return n


def report_home(wb):
    ws = wb['首页']
    assert ws['B23'].value == '平时录（蓝）' and ws['B27'].value == '基本信息（灰）'
    assert ws['B65'].value.startswith('② 录入表哪里都可以插行') and ws['B66'].value.startswith('③ 记错了')
    for r in LINK_ROWS_HOME:
        for col in 'BH':
            c = ws[f'{col}{r}']
            if c.hyperlink is not None and c.hyperlink.location:
                sh, _ = _target(c.hyperlink.location)
                assert sh in INPUT, (c.coordinate, c.hyperlink.location)
                c.hyperlink = Hyperlink(ref=c.coordinate, target=ENTRY_FILE, location=c.hyperlink.location,
                                        display=c.hyperlink.display)
    # every other link of 首页 points into this book
    for (r, c), cell in ws._cells.items():
        h = cell.hyperlink
        if h is not None and h.location and not h.target:
            assert _target(h.location)[0] not in INPUT, cell.coordinate
    ws['A2'].value = ('💡 这一本是「报表本」：数从同一个文件夹的「A066-1_录入本.xlsx」读，这里不用录。先开录入本再开这一本（录入本关着也行，'
                      '打开时选「更新」），数多的时候要等一下；看完关掉这一本再接着记账。下面「最后一笔记录」的日期就是读到的最新一笔。黄格子选报表年度和'
                      '截止日期（空着＝最后一笔记录那天：收支、应收、应付、考勤里最晚的日期），各报表没单独选日期时就按这个算。')
    fix_tall_rows(ws)
    ws.row_dimensions[2].height = 50            # the 💡 text is three lines now
    ws['B23'].value = '平时录（蓝，在录入本：点名字打开录入本那张表）'
    ws['B27'].value = '基本信息（灰，在录入本）'
    ws['B65'].value = ('② 这一本的表都是自动的，有保护（没有密码），只有黄格子能选。录入表在录入本，哪里都可以插行、删行；不要插列、删列，'
                       '不要改表名和两个文件的文件名。')
    ws['B66'].value = ('③ 记错了到录入本改、保存，这一本跟着变（录入本没开着就：数据 → 编辑链接 → 更新值，或者关掉这一本再打开），再看一眼【数据校验】。')
    chk = wb['数据校验']
    for r in LINK_ROWS_CHECK:
        c = chk[f'B{r}']
        assert c.hyperlink is not None and _target(c.hyperlink.location)[0] in INPUT, c.coordinate
        c.hyperlink = Hyperlink(ref=c.coordinate, target=ENTRY_FILE, location=c.hyperlink.location, display=c.hyperlink.display)
    for w in wb.worksheets:
        if w.title in INPUT:
            continue
        for (r, c), cell in w._cells.items():
            h = cell.hyperlink
            if h is not None and h.location and not h.target:
                assert _target(h.location)[0] not in INPUT, f'{w.title}!{cell.coordinate} -> {h.location}'


def build_report(base, path, entry_sheets, log):
    wb = load_workbook(base)
    log('报表本: loaded')
    cover = coverage(wb)
    labels = {r: wb['基本信息'][f'A{r}'].value for r in PARAM_ROWS}
    want = ['公司名称', '公司税号（发票登记分销项/进项用）', '建账日期', '纳税人类型', '销项税率（默认）', '小规模征收率',
            '附加税费率（城建＋教育）', '收入确认口径', '人工成本口径', '管理费分摊依据', '考勤起算月份', '税金口径', '欠薪抹零（元）',
            '印花税率（估算用）', '企业所得税率（估算用）']
    assert [labels[r] for r in PARAM_ROWS] == want, labels
    assert len(set(want)) == len(want)
    for s, (hcol, hrow, htext) in HEAD.items():
        assert wb[s][f'{hcol}{hrow}'].value == htext, (s, wb[s][f'{hcol}{hrow}'].value)
        col = wb[s][f'{hcol}1':f'{hcol}{hrow + 100}']
        assert sum(1 for (c,) in col if c.value == htext) == 1, s
    n = 0
    sizes = {}
    for s in INPUT:
        k = mirror(wb[s], cover[s], labels)
        sizes[s] = k
        n += k
    log('报表本: shadow sheets', n, 'cells', sizes)
    log('报表本: row numbers shifted by the header offset:', row_numbers(wb))
    report_home(wb)
    el = ExternalLink(externalBook=ExternalBook(sheetNames=ExternalSheetNames(sheetName=list(entry_sheets)), id='rId1'))
    el.file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath',
                                Target=ENTRY_FILE, TargetMode='External', Id='rId1')
    wb._external_links.append(el)
    select_first(wb)
    calc_settings(wb)
    wb.save(path)
    restore_print_areas(path)
    log('报表本: saved')
    return wb.sheetnames, cover


# -------------------------------------------------------------------------------------------------------------------- checks
def check_cached(path):
    """the cached values written into a book: no error values, no 00:00:00 kept as text"""
    import zipfile
    bad = {'err': 0, 'time_txt': 0}
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith('xl/worksheets/sheet') and n.endswith('.xml'):
                t = z.read(n).decode('utf-8')
                bad['err'] += len(re.findall(r'<c [^>]*t="e"', t))
                bad['time_txt'] += len(re.findall(r't="str"[^>]*>(?:<f[^<]*</f>|<f[^>]*/>)?<v>00:00:00</v>', t))
    return bad


def _same(a, b):
    if isinstance(a, bool) or isinstance(b, bool):
        return a == b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) < 1e-6 * max(1, abs(a), abs(b))
    return (a if a is not None else '') == (b if b is not None else '')


def sheet_values(path, sheets, max_col=None, narrow=()):
    """{sheet: {coordinate: value}} of the non-empty cells (read-only: the big book is not held in memory); the sheets in
    `narrow` (the input sheets: 发票登记 has formats out to column XFD) are read up to column 80 only"""
    wb = load_workbook(path, read_only=True, data_only=True)
    letters = [CL(c) for c in range(1, 16385)]
    out = {}
    for s in sheets:
        vals = {}
        mc = 80 if s in narrow else max_col
        for r, row in enumerate(wb[s].iter_rows(values_only=True, max_col=mc), 1):
            for c, v in enumerate(row):
                if v is not None:
                    vals[f'{letters[c]}{r}'] = v
        out[s] = vals
    wb.close()
    return out


class _Cell:
    __slots__ = ('coordinate', 'value')

    def __init__(self, coordinate, value):
        self.coordinate, self.value = coordinate, value


class _Sheet:
    """what inject() needs from a sheet: iter_rows() of cells with .coordinate and .value"""
    def __init__(self, vals):
        self.vals = vals

    def iter_rows(self):
        yield [_Cell(k, v) for k, v in self.vals.items()]


def formula_coords(path, sheets):
    """{sheet: [coordinate]} of the formula cells (read from the sheet XML)"""
    import zipfile
    out = {}
    with zipfile.ZipFile(path) as z:
        wbx = z.read('xl/workbook.xml').decode('utf-8')
        rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
        rid = {i: t for t, i in re.findall(r'<Relationship[^>]*?Target="([^"]+)"[^>]*?Id="([^"]+)"', rels)}
        for name, r in re.findall(r'<sheet [^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', wbx):
            if name in sheets:
                p = rid[r].lstrip('/')
                p = p if p.startswith('xl/') else 'xl/' + p
                x = z.read(p).decode('utf-8')
                out[name] = re.findall(r'<c r="([A-Z]+\d+)"[^>]*><f[ >/]', x)
    return out


def compare_formula_values(calc_path, truth, sheets):
    """values of every formula cell of `sheets` in the recalculated `calc_path` against the truth values (same positions)"""
    fc = formula_coords(calc_path, sheets)
    got = sheet_values(calc_path, sheets, max_col=80)
    n = bad = 0
    shown = []
    for s in sheets:
        for coord in fc[s]:
            n += 1
            a, b = got[s].get(coord), truth[s].get(coord)
            if not _same(a, b):
                bad += 1
                if len(shown) < 12:
                    shown.append((s, coord, a, b))
    return n, bad, shown


def main(base, outdir, recalc, truth_path=None):
    import gc
    t0 = time.time()
    log = log_to(t0)
    os.makedirs(outdir, exist_ok=True)
    work = os.path.join(outdir, '_work')
    os.makedirs(work, exist_ok=True)
    if not truth_path:
        truth_path = os.path.join(work, 'single_recalc.xlsx')
        unhide(base, truth_path)
        info = run_recalc(truth_path, recalc)
        log('single book recalculated:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')})
        assert info.get('total_errors') == 0, info

    entry_path = os.path.join(outdir, ENTRY_FILE)
    entry_sheets = build_entry(base, entry_path, log)
    calc = os.path.join(work, 'entry_recalc.xlsx')
    unhide(entry_path, calc)
    info = run_recalc(calc, recalc)
    log('录入本 recalculated:', {k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')})
    assert info.get('total_errors') == 0, info
    # 首页 is new (its title formula is shown below); every other formula cell must give what the single book gives
    others = [s for s in entry_sheets if s != '首页']
    truth = sheet_values(truth_path, others, max_col=80)
    n, bad, shown = compare_formula_values(calc, truth, others)
    log(f'录入本 formula cells against the single book: {n} compared, {bad} different', shown)
    assert bad == 0
    ev = sheet_values(calc, entry_sheets, max_col=80)
    log('录入本 首页 title:', ev['首页'].get('A1'))
    stats = inject(entry_path, {s: _Sheet(ev[s]) for s in entry_sheets}, entry_sheets)
    log('录入本 values written:', sum(a for a, _ in stats.values()))
    del truth, ev
    gc.collect()

    report_path = os.path.join(outdir, REPORT_FILE)
    report_sheets, cover = build_report(base, report_path, entry_sheets, log)
    gc.collect()
    truth = sheet_values(truth_path, report_sheets, narrow=INPUT)
    log('truth values read:', sum(len(v) for v in truth.values()))
    for s in INPUT:                             # the shadow's A1 holds the header offset (0 as built)
        truth[s]['A1'] = 0
    stats = inject(report_path, {s: _Sheet(truth[s]) for s in report_sheets}, report_sheets)
    log('报表本 values written:', sum(a for a, _ in stats.values()))
    del truth
    gc.collect()
    log('link cache (cells read, cached values):', write_cache(report_path, entry_path, entry_sheets))
    share(entry_path)
    share(report_path)
    for p in (entry_path, report_path):
        log('cached values', os.path.basename(p), check_cached(p), round(os.path.getsize(p) / 1e6, 2), 'MB')
    log('done')
    return entry_path, report_path, truth_path


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    tp = sys.argv[sys.argv.index('--truth') + 1] if '--truth' in sys.argv else None
    if tp in args:
        args.remove(tp)
    main(args[0], args[1], args[2], tp)
