"""A066 second revision, part 1: master data.
- data fixes the client's notes call for (爱思强 back as a 个人户, a 个税社保代缴户 专户, 办公室-社保费 item);
- 项目档案 gets 经营方式 (自营 / 挂靠);
- 甲方信息, 供应商信息, 人员信息, 工资标准 and 基本信息 become one sheet 「基本信息」 with blocks ①～⑨ side by side."""
from copy import copy

from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.merge import MergedCellRange

import xlmod
from r66common import (setc, copy_style, list_dv, link, add_name, F_IN, F_AUTO, F_HEAD, F_NOTE, F_GRAY, F_LINK,
                       F_BOLD, FILL_HEAD_GRAY, FILL_INPUT, FILL_NOTE, A_C, A_CW, A_L, A_LW, BORDER, MONEY)

NEW = '基本信息'          # final name of the merged sheet
TMP = '基本信息_合并'


def _row_style(ws, src_row, dst_row, c1, c2):
    for c in range(c1, c2 + 1):
        copy_style(ws.cell(src_row, c), ws.cell(dst_row, c))


def fix_master_data(wb):
    """Old layout (before merging). Returns notes for the reply."""
    ws = wb['基本信息']
    notes = []
    # ② 账户: A26 was emptied by the client (温州爱思强), leaving its 2 收支 rows invalid
    assert ws['A26'].value in (None, '') and '第三方代付户' in (ws['E26'].value or ''), ws['E26'].value
    ws['A26'] = '温州爱思强贸易有限公司'
    ws['B26'] = '个人户'
    ws['C26'] = '温州爱思强贸易有限公司'
    ws['E26'] = ('不是公司的账户：老板让爱思强 2025-12-30 替公司付筑强 280,000，2026-02-14 筑强退回爱思强，一付一退余额 0。'
                 '类型选「个人户」＝别人的账户替公司收付（不算公司的货币资金）。另有同名材料供应商「温州爱思强贸易」（博河科创中心应付 11,100）')
    notes.append('爱思强账户放回②账户，类型改「个人户」')
    # ② 账户: 张滨建行卡's note describes the old booking; its four rows become 内部转账 (r66input.fix_rows)
    r = next(r for r in range(19, 59) if ws.cell(r, 1).value == '张滨建行卡')
    assert '个人借款-张滨' in (ws.cell(r, 5).value or ''), ws.cell(r, 5).value
    ws.cell(r, 5).value = ('张滨个人卡：2026-06～09 由此卡转农行公户还贷款利息 3,800（钱是聂辉微信先转给张滨微信的），'
                           '记「内部转账」张滨建行卡→中国农业银行（二次修改前在农行记「个人借款-张滨」）')
    # ② 账户: 个税社保代缴户 (专户) in the first empty row
    r = next(r for r in range(19, 59) if not ws.cell(r, 1).value)
    _row_style(ws, 25, r, 1, 5)
    ws.cell(r, 1).value = '个税社保代缴户'
    ws.cell(r, 2).value = '专户'
    ws.cell(r, 4).value = 0
    ws.cell(r, 5).value = ('个税、社保合计交的过渡户：银行交税局那一笔记「内部转账」转进来（跟银行流水一致），再在这个户里按人拆：'
                           '员工个税、社保个人部分记工资（劳务费/办公室-工资，人员选他），公司部分记「办公室-社保费」，'
                           '过账人员的记「其他应收款-代扣社保」。拆完余额应为 0。')
    notes.append(f'②账户加「个税社保代缴户」（专户，第 {r} 行）')
    # ④ 支出项目: 办公室-社保费 (公司交的社保，管理费用、待摊)
    r = next(r for r in range(19, 119) if not ws.cell(r, 10).value)
    _row_style(ws, 25, r, 10, 12)
    ws.cell(r, 10).value = '办公室-社保费'
    ws.cell(r, 11).value = '管理费用'
    ws.cell(r, 12).value = '待摊费用'
    notes.append('④支出项目加「办公室-社保费」（管理费用，默认待摊）')
    return notes


def add_project_mode(wb):
    """项目档案: insert 经营方式 after 类型 (col M); 挂靠 projects only pay a management fee: no 待摊 allocation."""
    ws = wb['项目档案']
    assert ws['L4'].value == '类型' and ws['M4'].value == '负责人'
    xlmod.insert_cols(wb, ws, 13, 1, style_from=12)
    ws['M4'] = '经营方式\n（空＝自营）'
    list_dv(ws, 'M5:M204', '"自营,挂靠"', msg='选 自营 或 挂靠（挂靠＝借我们资质、我们只抽管理费：不分摊公司的待摊费用）')
    ws.column_dimensions['M'].width = 9
    names = {}
    for r in range(5, 205):
        n = ws.cell(r, 1).value
        if n:
            names[str(n).strip()] = r
    done = []
    for p in ('赣粤高速', '吴山政府项目', '中国联通项目'):
        r = names[p]
        ws.cell(r, 13).value = '挂靠'
        done.append(p)
    a2 = ws['A2'].value or ''
    ws['A2'] = a2 + ('「经营方式」选「挂靠」的项目（借我们资质，我们只抽管理费）不分摊公司的待摊费用，'
                     '但收入、成本照样进【项目账】【项目利润表】。')
    return done


def merge_master(wb):
    old = wb['基本信息']
    idx = wb.sheetnames.index('甲方信息')
    new = wb.create_sheet(TMP, idx)
    new.sheet_properties.tabColor = old.sheet_properties.tabColor
    MAXR = 1048575
    blocks = [
        # ① 参数: old B5:C15 -> A6:B16
        ('基本信息', 5, 2, 15, 3, TMP, 1, -1),
        # ② 账户: old A17:E58 -> D4:H45
        ('基本信息', 17, 1, 58, 5, TMP, -13, 3),
        # ③ 收入项目: old G17:H58 -> J4:K45
        ('基本信息', 17, 7, 58, 8, TMP, -13, 3),
        # ④ 支出项目: old J17:L118 -> M4:O105
        ('基本信息', 17, 10, 118, 12, TMP, -13, 3),
        # ⑤ 归类: hidden helper M122:N142 (归类, 默认归属) -> Q6:R26, then the visible table on top
        ('基本信息', 122, 13, 142, 14, TMP, -116, 4),
        ('基本信息', 120, 1, 142, 1, TMP, -116, 16),
        ('基本信息', 121, 2, 142, 2, TMP, -116, 17),
        ('基本信息', 121, 3, 142, 3, TMP, -116, 17),
        # ⑥～⑨: whole sheets from the header row down
        ('甲方信息', 4, 1, MAXR, 7, TMP, 1, 21),       # -> V5
        ('供应商信息', 4, 1, MAXR, 10, TMP, 1, 29),    # -> AD5
        ('人员信息', 4, 1, MAXR, 10, TMP, 1, 40),      # -> AO5
        ('工资标准', 4, 1, MAXR, 5, TMP, 1, 51),       # -> AZ5
    ]
    anchors = {'基本信息': (TMP, 1, 1), '甲方信息': (TMP, 4, 22), '供应商信息': (TMP, 4, 30),
               '人员信息': (TMP, 4, 41), '工资标准': (TMP, 4, 52)}
    # the titles / notes of the old sheets are rewritten below, so drop the ① 参数 merged title A4:C4 etc.
    xlmod.move_blocks(wb, blocks, anchors)

    hdr = old['A18']            # gray header style
    data = old['A19']           # bordered input style
    title = old['A17']          # gray block title
    big = old['A1']
    note = old['A2']
    yellow = old['C5']

    # ---- row 1 / 2: title and note
    setc(new, 'A1', '基本信息（参数、账户、收支项目、归类、甲方、供应商、人员、工资标准 都在这一张：①～⑨ 从左往右排）', style_of=big)
    new.merge_cells('A1:T1')
    setc(new, 'A2', '💡 原来的「甲方信息、供应商信息、人员信息、工资标准、基本信息」五张表合成了这一张，分 ①～⑨ 九块、从左往右排：'
                    '点第 3 行蓝字跳到那一块，「← 回最左边」跳回来。每一块各自往下加行就行；要在中间插行，只选那一块的几格，'
                    '右键「插入 → 活动单元格下移」（不要整行插入，不然别的块也会多出空行）。各表的下拉、报表都自动认。',
         style_of=note)
    new.merge_cells('A2:T2')
    new.row_dimensions[1].height = 30
    new.row_dimensions[2].height = 48
    # ---- row 3: navigation
    nav = [('A3', '① 参数', 'A4'), ('B3', '② 账户', 'D4'), ('D3', '③ 收入项目', 'J4'), ('E3', '④ 支出项目', 'M4'),
           ('F3', '⑤ 归类是什么', 'Q4'), ('G3', '⑥ 甲方', 'V4'), ('H3', '⑦ 供应商', 'AD4'), ('J3', '⑧ 人员', 'AO4'),
           ('K3', '⑨ 工资标准', 'AZ4')]
    for ref, text, tgt in nav:
        link(new, ref, text, TMP, tgt)
    for col in ('Q', 'V', 'AD', 'AO', 'AZ'):
        link(new, f'{col}3', '← 回最左边', TMP, 'A1')
    new.row_dimensions[3].height = 20

    # ---- ① 参数 (A4:B17)
    setc(new, 'A4', '① 参数（黄格改）', style_of=title)
    new.merge_cells('A4:B4')
    copy_style(title, new['B4'])
    setc(new, 'A5', '参数', style_of=hdr)
    setc(new, 'B5', '设置', style_of=hdr)
    setc(new, 'A17', '税金口径', style_of=new['A16'])
    setc(new, 'B17', '实缴', style_of=new['B9'])
    list_dv(new, 'B17', '"实缴,估算"', msg='实缴＝交了多少税算多少（异地预缴进那个项目，本地税按开票额分摊到项目）；估算＝按发票销项−进项估')
    setc(new, 'A18', '税金口径：实缴＝【收支登记】「税款」交了多少算多少——选了项目的（异地预缴）直接进那个项目的税金，'
                     '没选项目的（本地交的）按当年各项目的开票额分摊；估算＝按开票的销项税−收到的专票进项税估算（原来的算法）。',
         font=F_GRAY, align=A_LW)
    new.merge_cells('A18:B22')

    # ---- ② ～ ④ titles: keep the moved titles, add the explanations
    setc(new, 'D4', '② 账户（银行、现金、专户、个人户。个人户＝老板/员工或别人的微信、银行卡替公司收付的，所属人选他；'
                    '专户＝一进一出余额为 0 的过渡户）', style_of=title)
    setc(new, 'J4', '③ 收入类收支项目（收支登记的下拉）', style_of=title)
    setc(new, 'M4', '④ 支出类收支项目（收支登记的下拉；每个都要选归类）', style_of=title)
    for rng in ('D4:H4', 'J4:K4', 'M4:O4'):
        if rng not in [str(m) for m in new.merged_cells.ranges]:
            new.merge_cells(rng)
    # ---- ⑤ 归类 (Q:T)
    setc(new, 'Q4', '⑤ 归类是什么意思（系统固定，别改；③④ 的「归类」从这里选）', style_of=title)
    new.merge_cells('Q4:T4')
    for c in ('R4', 'S4', 'T4'):
        copy_style(title, new[c])
    setc(new, 'Q5', '归类', style_of=hdr)
    setc(new, 'R5', '默认费用归属', style_of=hdr)
    setc(new, 'S5', '方向', style_of=hdr)
    setc(new, 'T5', '进报表哪里（意思）', style_of=hdr)
    for r in range(6, 27):
        copy_style(new.cell(r, 19), new.cell(r, 18))      # R like S (it came from a hidden helper)
        new.cell(r, 20).alignment = A_LW
    # ---- ⑥ ～ ⑨ titles (the old sheets' notes)
    titles = {
        'V': ('⑥ 甲方（客户）：甲方、总包一家一行，名称用全称（别名写第二列）。收支登记客户、项目档案甲方、应收登记都从这里下拉。', 'AB'),
        'AD': ('⑦ 供应商：材料商、分包、机械（运输）一家一行，类型选好（应付、成本按类型分）。个人做分包没有公司的也登在这里。', 'AM'),
        'AO': ('⑧ 人员：工人、班组长、管理人员、老板一人一行。计薪方式日薪或月薪。「过账人员」＝工资、社保只在公司账上过一下、'
               '以后要退回的人：选「是」以后他的考勤不算工资成本，公司替他付的、他退回的都在【个人往来】「代收代付」。', 'AX'),
        'AZ': ('⑨ 工资标准：涨工资不改原来那行，加一行「从哪天起、新单价」；考勤按那个月最后一天有效的单价算。', 'BD'),
    }
    for col, (text, last) in titles.items():
        setc(new, f'{col}4', text, style_of=title)
        new.cell(4, CI(col)).alignment = A_LW
        for c in range(CI(col) + 1, CI(last) + 1):
            copy_style(title, new.cell(4, c))
        new.merge_cells(f'{col}4:{last}4')
    for col in ('A', 'D', 'J', 'M', 'Q'):
        new[f'{col}4'].alignment = A_LW
    new.row_dimensions[4].height = 58
    new.row_dimensions[5].height = 34

    # ---- widths
    widths = {'A': 30, 'B': 16, 'C': 2, 'I': 2, 'L': 2, 'P': 2, 'Q': 12, 'R': 12, 'S': 6, 'T': 46, 'U': 2, 'AC': 2,
              'AN': 2, 'AY': 2, 'D': 22, 'E': 8, 'F': 14, 'G': 13, 'H': 40, 'J': 16, 'K': 12, 'M': 18, 'N': 12, 'O': 12}
    for k, v in widths.items():
        cd = new.column_dimensions[k]
        cd.width = v
        cd.hidden = False
    new.freeze_panes = 'A6'

    # ---- drop the old sheets, give the new one the old name
    for t in ('甲方信息', '供应商信息', '人员信息', '工资标准', '基本信息'):
        xlmod.delete_sheet(wb, t)
    xlmod.rename_sheet(wb, TMP, NEW)
    return new
