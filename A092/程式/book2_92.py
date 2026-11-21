"""A092-2_账户明细.xlsx：每个账户一张明细（首页索引、返回首页、空白模板），从 A092-1_资金日报表 读数（外部链接 [1]）。

结构：
  首页      账户索引：每个账户一行（点账户名跳到那张明细），期初、收入、支出、内部转入、内部转出、当前余额、笔数。
  账户明细   每个账户一张（工作表名＝账户名称）：A1「← 返回首页」，B2 账户名称（这张表按它拆），第 3 行汇总和核对，
            第 5 行起一条 FILTER 公式（WPS、Excel 2021 以上），列出这个账户的每一笔。
  空白模板   同上，B2 空着：加账户时复制这一张、改名、B2 填账户名称。
  _账户、_流水（隐藏）资金日报表【基础资料】账户档案、【数据录入】的镜像（一格一个外部引用：资金日报表关着也能更新）。
明细、汇总都只读本机的镜像，所以打开这一本时只要更新一次链接；平常录数据只开资金日报表，不会因为明细卡。

build(wb_style_src, accounts, ext) 回传 workbook：
  wb_style_src  她的檔（借【现金】那张旧子表的格式）
  accounts      要预先建好的账户名称（＝工作表名）
  ext           True：镜像写 '[1]表'!格（交付）；False：写本机的 表!格（合并验算用）
"""
from copy import copy

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.hyperlink import Hyperlink

from layout92 import *

HOME, TPL, MACC, MFLOW = '首页', '空白模板', '_账户', '_流水'
NOT_FOUND = '这个账户还没有流水'
# 明细的列（跟旧的账户子表一样，去掉月份、核对两个自动列）：(表头, 数据录入的列)
COLS = [('序号', 'A'), ('日期', 'B'), ('公司', 'C'), ('公司账户', 'D'), ('收/支类别', 'E'), ('摘要内容', 'F'), ('收入', 'G'),
        ('支出', 'H'), ('账户余额', 'I'), ('客户', 'J'), ('供应商', 'K'), ('类别属性', 'M'), ('对方账户', 'N'),
        ('项目/部门', 'O'), ('备注', 'P')]
NC = len(COLS)
LASTC = CL(NC)
ACC_SRC = [('账户名称', 'B'), ('所属公司', 'C'), ('账户类型', 'D'), ('期初余额', 'E'), ('启用日期', 'F')]
BAD_CH = set('/\\?*[]:')


def sheet_ok(name):
    return bool(name) and len(name) <= 31 and not (set(name) & BAD_CH) and name not in (HOME, TPL, MACC, MFLOW)


def _ref(sheet, cell, ext):
    return f"'[1]{sheet}'!{cell}" if ext else f'{sheet}!{cell}'


def mirror(wb, ext):
    """_账户（5..104）、_流水（5..R2）：IF(源="","",源)，空格不会变成 0"""
    wa = wb.create_sheet(MACC)
    wa['A1'] = '资金日报表【基础资料】账户档案的镜像（隐藏，别改）'
    for j, (h, c) in enumerate(ACC_SRC):
        wa.cell(4, 2 + j, h)
    for r in range(ACC1, ACC2 + 1):
        wa[f'A{r}'] = r - ACC1 + 1
        for j, (h, c) in enumerate(ACC_SRC):
            src = _ref('基础资料', f'{c}{r}', ext)
            wa.cell(r, 2 + j, f'=IF({src}="","",{src})')
    # 账户汇总（首页用）：G 收入 H 支出 I 内部转入 J 内部转出 K 当前余额 L 笔数
    for j, h in enumerate(['收入合计', '支出合计', '内部转入', '内部转出', '当前余额', '笔数']):
        wa.cell(4, 7 + j, h)
    fl = lambda c: f"{MFLOW}!${c}${R1}:${c}${R2}"
    for r in range(ACC1, ACC2 + 1):
        g = f'$B{r}=""'
        wa[f'G{r}'] = f'=IF({g},"",ROUND(SUMIFS({fl("G")},{fl("D")},$B{r},{fl("L")},"<>内部转账"),2))'
        wa[f'H{r}'] = f'=IF({g},"",ROUND(SUMIFS({fl("H")},{fl("D")},$B{r},{fl("L")},"<>内部转账"),2))'
        wa[f'I{r}'] = f'=IF({g},"",ROUND(SUMIFS({fl("G")},{fl("D")},$B{r},{fl("L")},"内部转账"),2))'
        wa[f'J{r}'] = f'=IF({g},"",ROUND(SUMIFS({fl("H")},{fl("D")},$B{r},{fl("L")},"内部转账"),2))'
        wa[f'K{r}'] = f'=IF({g},"",ROUND(N($E{r})+SUMIF({fl("D")},$B{r},{fl("G")})-SUMIF({fl("D")},$B{r},{fl("H")}),2))'
        wa[f'L{r}'] = f'=IF({g},"",COUNTIF({fl("D")},$B{r}))'
    wa.sheet_state = 'hidden'
    wf = wb.create_sheet(MFLOW)
    wf['A1'] = '资金日报表【数据录入】的镜像（隐藏，别改）'
    for j, (h, c) in enumerate(COLS):
        wf.cell(4, 1 + j, h)
    for r in range(R1, R2 + 1):
        for j, (h, c) in enumerate(COLS):
            src = _ref('数据录入', f'{c}{r}', ext)
            wf.cell(r, 1 + j, f'=IF({src}="","",{src})')
    wf.sheet_state = 'hidden'
    for c in ('B',):
        wf.column_dimensions[c].number_format = 'yyyy/mm/dd'


def detail(wb, tpl, title, acc):
    """复制旧子表的格式做一张明细；acc 空着＝空白模板"""
    ws = wb.copy_worksheet(tpl)
    ws.title = title
    fl = lambda c: f"{MFLOW}!${c}${R1}:${c}${R2}"
    ac = lambda c: f"{MACC}!${c}${ACC1}:${c}${ACC2}"
    ws['A1'] = '← 返回首页'
    ws['A1'].hyperlink = Hyperlink(ref='A1', location=f"'{HOME}'!A1", display='← 返回首页')
    for c in ('A1', 'B1'):                       # 浅色底：不管哪个软件把链接染成蓝色都看得清楚
        ws[c].fill = PatternFill('solid', fgColor='FFFFF2CC')
    ws['A1'].font = Font(name='微软雅黑', sz=11, b=True, color='FF1F3864', u='single')
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws['C1'] = (f'=IF($B$2="","【空白模板】加账户时复制这一张，工作表改成账户名称，B2 填账户名称",'
                f'"【"&IF(OR($D$2="",LEFT($D$2,1)="※"),"",$D$2&" · ")&$B$2&"】账户流水明细 · 从【资金日报表】的数据录入读过来，不用填")')
    ws['B2'] = acc or None
    ws['D2'] = f'=IF($B$2="","",IFERROR(INDEX({ac("C")},MATCH($B$2,{ac("B")},0))&"","※不在账户档案"))'
    ws['E2'] = ('← B2 是这张表的账户（要跟【资金日报表】基础资料里的账户名称一模一样，工作表名也用它，首页才跳得过来）。'
                '下面整块是一条公式的结果，在里面打字会把公式顶掉；要改数据去【资金日报表】的数据录入改。')
    g = '$B$2=""'
    ws['B3'] = f'=IF({g},"",ROUND(SUMIF({ac("B")},$B$2,{ac("E")}),2))'
    ws['E3'] = f'=IF({g},"",ROUND(SUMIFS({fl("G")},{fl("D")},$B$2,{fl("L")},"<>内部转账"),2))'
    ws['G3'] = f'=IF({g},"",ROUND(SUMIFS({fl("H")},{fl("D")},$B$2,{fl("L")},"<>内部转账"),2))'
    ws['I3'] = f'=IF({g},"",ROUND(SUMIFS({fl("G")},{fl("D")},$B$2,{fl("L")},"内部转账"),2))'
    ws['K3'] = f'=IF({g},"",ROUND(SUMIFS({fl("H")},{fl("D")},$B$2,{fl("L")},"内部转账"),2))'
    ws['M3'] = f'=IF({g},"",ROUND(N($B$3)+N($E$3)-N($G$3)+N($I$3)-N($K$3),2))'
    ws['O3'] = (f'=IF({g},"",IF(LEFT($D$2,1)="※","※B2 的账户不在【资金日报表】基础资料的账户档案里（名称要一模一样）",'
                f'IFERROR(IF(OR(ROUND(SUM($G$5:$G${R2})-$E$3-$I$3,2)<>0,ROUND(SUM($H$5:$H${R2})-$G$3-$K$3,2)<>0),'
                f'"※下面明细的合计跟上面汇总对不上（明细里打了字？）","✓ 明细合计＝汇总"),'
                f'"※下面的明细没算出来（FILTER 函数要 WPS 或 Excel 2021 以上）")))')
    for j, (h, c) in enumerate(COLS):
        ws.cell(4, 1 + j, h)
    ws['A5'] = ArrayFormula('A5:A5', f'=_xlfn._xlws.FILTER({MFLOW}!$A${R1}:${LASTC}${R2},{MFLOW}!$D${R1}:$D${R2}=$B$2,"{NOT_FOUND}")')
    return ws


def build(src_path, accounts, ext):
    wb = load_workbook(src_path, rich_text=True)
    tpl = wb['现金']
    keep = {'现金'}
    for n in list(wb.sheetnames):
        if n not in keep:
            del wb[n]
    for n in list(wb.defined_names):
        del wb.defined_names[n]
    tpl.title = '_旧子表'
    # 旧子表 → 新的样子：17 列变 15 列（月份、核对拿掉），表头照 COLS
    _reshape(tpl)
    home = wb.create_sheet(HOME, 0)
    mirror(wb, ext)
    detail(wb, tpl, TPL, None)
    for a in accounts:
        assert sheet_ok(a), a
        detail(wb, tpl, a, a)
    del wb['_旧子表']
    _home(wb, home)
    wb.active = 0
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == HOME
    return wb


def _reshape(ws):
    """旧子表 A..Q → A..O：第 5 行以下清空，表头、第 2、3 行留格式；L（月份）、Q（核对）两列拿掉"""
    from openpyxl.worksheet.cell_range import CellRange
    for m in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(m))
    hdr = [copy(ws.cell(4, c)._style) for c in range(1, 18)]
    body = [copy(ws.cell(5, c)._style) for c in range(1, 18)]
    widths = {CL(c): ws.column_dimensions[CL(c)].width for c in range(1, 18)}
    src_cols = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 14, 15, 16]
    for r in range(4, ws.max_row + 1):
        for c in range(1, 18):
            ws.cell(r, c).value = None
    for j, sc in enumerate(src_cols):
        ws.cell(4, 1 + j)._style = copy(hdr[sc - 1])
        cd = ws.column_dimensions[CL(1 + j)]
        cd.width = widths.get(CL(sc)) or 12
        st = body[sc - 1]
        ws.cell(5, 1 + j)._style = copy(st)
    for c in (16, 17):
        ws.cell(4, c)._style = copy(ws.cell(1, 30)._style)
        ws.column_dimensions[CL(c)].width = 10
    for r in range(6, ws.max_row + 1):
        for c in range(1, 18):
            ws.cell(r, c)._style = copy(ws.cell(6, 30)._style)
    # 明细的格式放在整列上（不然每张表要几万个有格式的格子）
    for j, sc in enumerate(src_cols):
        cd = ws.column_dimensions[CL(1 + j)]
        nf = ws.cell(5, 1 + j).number_format
        cd.number_format = nf
        cd.font = Font(name='微软雅黑', sz=10, color='FF404040')
        ws.cell(5, 1 + j)._style = copy(ws.cell(6, 30)._style)
        ws.cell(5, 1 + j).number_format = nf
        ws.cell(5, 1 + j).font = Font(name='微软雅黑', sz=10, color='FF404040')
    for r in (2, 3):
        for c in range(16, 18):
            ws.cell(r, c)._style = copy(ws.cell(1, 30)._style)
    title = copy(ws['A1']._style)
    for c in range(1, NC + 1):
        ws.cell(1, c)._style = copy(title)
    ws.merge_cells('A1:B1')
    ws.merge_cells(f'C1:{LASTC}1')
    ws.merge_cells(f'E2:{LASTC}2')
    ws.merge_cells('B3:C3')
    ws['N3'], ws['O3'] = '核对', None
    ws.column_dimensions['O'].width = 36
    ws.freeze_panes = 'E5'
    ws.row_dimensions[1].height = 30
    ws.sheet_view.showGridLines = True


def _home(wb, ws):
    ws['A1'] = '账户明细 · 首页（点账户名称跳到那张明细；每张明细左上角有「← 返回首页」）'
    ws['A2'] = ('这一本的数都是从【A092-1_资金日报表】读过来的，两个檔要放在同一个文件夹：先打开资金日报表、再打开这一本，'
                '提示更新链接时选「更新」。平常录数据只开资金日报表就行，要查账户明细再开这一本。'
                '加账户：资金日报表【基础资料】账户档案加一行；再在这一本右键「空白模板」标签→移动或复制→勾「建立副本」，'
                '把新表改成账户名称、B2 填账户名称，下面这张索引会自动多一行。')
    heads = ['序号', '账户名称（点击跳转）', '所属公司', '账户类型', '期初余额', '收入合计', '支出合计', '内部转入', '内部转出',
             '当前余额', '笔数']
    for j, h in enumerate(heads):
        ws.cell(4, 1 + j, h)
    ma = lambda c, r: f"{MACC}!${c}${r}"
    for r in range(ACC1, ACC2 + 1):
        nm = ma('B', r)
        ws[f'A{r}'] = f'=IF({nm}="","",{r - ACC1 + 1})'
        ws[f'B{r}'] = f'=IF({nm}="","",HYPERLINK("#\'"&{nm}&"\'!A1",{nm}))'
        for col, src in (('C', 'C'), ('D', 'D'), ('E', 'E'), ('F', 'G'), ('G', 'H'), ('H', 'I'), ('I', 'J'), ('J', 'K'), ('K', 'L')):
            ws[f'{col}{r}'] = f'=IF({nm}="","",{ma(src, r)})'
    t = ACC2 + 1
    ws[f'A{t}'] = '合计'
    for col in 'EFGHIJK':
        ws[f'{col}{t}'] = f'=ROUND(SUM({col}{ACC1}:{col}{ACC2}),2)'
    _home_style(ws, t)


def _home_style(ws, t):
    thin = Side(style='thin', color='FFBFBFBF')
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws['A1'].font = Font(name='Noto Sans', sz=15, b=True, color='FFFFFFFF')
    ws['A1'].fill = PatternFill('solid', fgColor='FF1F3864')
    ws['A1'].alignment = Alignment(vertical='center')
    ws.merge_cells('A1:K1')
    ws['A2'].font = Font(name='微软雅黑', sz=9, color='FF8B5E00')
    ws['A2'].fill = PatternFill('solid', fgColor='FFFFF7E6')
    ws['A2'].alignment = Alignment(wrap_text=True, vertical='center')
    ws.merge_cells('A2:K2')
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 48
    ws.row_dimensions[4].height = 30
    for c in range(1, 12):
        h = ws.cell(4, c)
        h.font = Font(name='Noto Sans', sz=10, b=True, color='FFFFFFFF')
        h.fill = PatternFill('solid', fgColor='FF806000')
        h.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        h.border = bd
        for r in range(ACC1, t + 1):
            x = ws.cell(r, c)
            x.border = bd
            x.font = Font(name='微软雅黑', sz=10, b=(r == t), color='FF0563C1' if (c == 2 and r < t) else None,
                          u='single' if (c == 2 and r < t) else None)
            if c >= 5:
                x.number_format = '#,##0.00' if c < 11 else '#,##0'
        ws.cell(t, c).fill = PatternFill('solid', fgColor='FFF2F2F2')
    for col, w in zip('ABCDEFGHIJK', (6, 24, 14, 10, 14, 14, 14, 13, 13, 14, 8)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'C5'
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = '1F4E79'
