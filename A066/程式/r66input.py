"""A066 second revision, part 2: the input sheets.
- data rows the client's notes are about (朱博文's 社保 and the two 6/5 wage payments, 张滨建行卡 → 农行);
- 收支登记: 人员 fills itself in when left blank (still typable), 收入 rows light orange, one set of formatting rules
  instead of hundreds of per-row ones;
- every input sheet: rows below the data already carry the format, and the grid lines appear by themselves as soon
  as a row gets data."""
from copy import copy

from openpyxl.styles import Font, Border

from r66common import (expr_rule, clear_cf, setc, F_IN, FILL_ORANGE, A_CW, MONEY)

LAST = {'收支登记': 5007, '应收登记': 1004, '应付登记': 4004, '考勤工资': 2010, '发票登记': 2004, '项目档案': 204,
        '期初余额': 304}


def _expect(ws, r, **cols):
    for col, val in cols.items():
        got = ws[f'{col}{r}'].value
        if isinstance(val, float):
            assert abs((got or 0) - val) < 0.005, (ws.title, r, col, got, val)
        else:
            assert got == val, (ws.title, r, col, got, val)


def _note(ws, r, text):
    old = ws[f'R{r}'].value
    ws[f'R{r}'].value = (str(old) + '；' if old else '') + text


def fix_rows(wb):
    """Returns the list of changed rows (for the reply). Row numbers are 收支登记 rows of the uploaded file."""
    ws = wb['收支登记']
    out = []
    # 朱博文 social insurance: a company expense (contract), was booked as 税款 (would cut 应交税费 / be spread as tax)
    for r in (853, 854, 875, 952, 1021, 1074, 1101, 1148):
        _expect(ws, r, D='税款')
        assert '社保' in ws[f'E{r}'].value and '朱博文' in ws[f'E{r}'].value
        ws[f'D{r}'] = '办公室-社保费'
        _note(ws, r, '原收支项目「税款」：朱博文社保是公司出的费用（管理费用、待摊），不是税（二次修改）')
        out.append((r, ws[f'A{r}'].value, ws[f'E{r}'].value, ws[f'G{r}'].value, '税款 → 办公室-社保费'))
    # the two wage payments of 2026-06-05 only pass through the books and come back: 往来款 with 朱博文
    for r, amt in ((966, 2000.0), (967, 3500.0)):
        _expect(ws, r, D='办公室-工资', M='朱博文', G=amt)
        ws[f'D{r}'] = '往来款'
        _note(ws, r, '原「办公室-工资」：只是过账、会退回，改记往来款（朱博文欠公司）；退回时记收入、往来款、人员朱博文（二次修改）')
        out.append((r, ws[f'A{r}'].value, ws[f'E{r}'].value, amt, '办公室-工资 → 往来款（人员 朱博文）'))
    # 张滨建行卡 → 农行 to pay the loan interest: the money came from 聂辉 (聂辉微信 → 张滨微信 the same day);
    # booked on 农行 as 个人借款-张滨 with a negative 支出, 张滨建行卡 never showed it
    for r, amt in ((1007, -500.0), (1069, -1100.0), (1094, -1100.0), (1143, -1100.0)):
        _expect(ws, r, C='中国农业银行', D='个人借款-张滨', G=amt, N='张滨建行卡')
        ws[f'C{r}'] = '张滨建行卡'
        ws[f'D{r}'] = '内部转账'
        ws[f'E{r}'] = '张滨建行卡转农行付贷款利息'
        ws[f'G{r}'] = -amt
        ws[f'N{r}'] = '中国农业银行'
        ws[f'M{r}'] = None
        _note(ws, r, f'原记「中国农业银行 支出 {amt:g} 个人借款-张滨」：这钱是聂辉转给张滨（同一天聂辉微信→张滨微信）、'
                     f'张滨从建行卡转进农行的，改成内部转账：张滨建行卡转出、农行转入（二次修改）')
        out.append((r, ws[f'A{r}'].value, '张滨建行卡转农行付贷款利息', -amt,
                    '农行「个人借款-张滨」支出负数 → 内部转账（张滨建行卡→中国农业银行）'))
    return out


PERSON_CLASSES = '{"工资发放","备用金","报销还款","代收代付","个人借款"}'


def person_formula(r):
    cls = (f'IFERROR(INDEX(支出项目_归类,MATCH($D{r},支出项目_名称,0)),'
           f'IFERROR(INDEX(收入项目_归类,MATCH($D{r},收入项目_名称,0)),""))')
    return (f'=IF(OR($A{r}="",$D{r}=""),"",IF(LEFT($D{r},5)="个人借款-",TRIM(MID($D{r},6,50)),'
            f'IF(AND($L{r}="",ISNUMBER(MATCH({cls},{PERSON_CLASSES},0))),'
            f'IFERROR(LOOKUP(2,1/((人员_姓名<>"")*ISNUMBER(FIND(人员_姓名,$E{r}))),人员_姓名),""),"")))')


def balance_formula(r):
    return (f'=IF(OR($A{r}="",$C{r}=""),"",ROUND(SUMIF(账户_名称,$C{r},账户_期初)+SUMIF($C$8:$C{r},$C{r},$F$8:$F{r})'
            f'-SUMIF($C$8:$C{r},$C{r},$G$8:$G{r})+SUMIF($N$8:$N{r},$C{r},$G$8:$G{r})-SUMIF($N$8:$N{r},$C{r},$F$8:$F{r}),2))')


def _strip_border(c):
    c.border = Border()


def _template(ws, row, c1, c2):
    """per column: style of `row` without borders"""
    out = {}
    for c in range(c1, c2 + 1):
        src = ws.cell(row, c)
        t = copy(src._style)
        out[c] = t
    return out


def _apply(ws, tmpl, r1, r2, keep_existing_values=True):
    for r in range(r1, r2 + 1):
        for c, st in tmpl.items():
            cell = ws.cell(r, c)
            cell._style = copy(st)
            cell.border = Border()


def shouzhi(wb):
    """收支登记: 人员 auto, 余额 formula to the last row, formats, conditional formats."""
    ws = wb['收支登记']
    last = LAST['收支登记']
    assert ws['M7'].value.startswith('人员')
    tmpl = _template(ws, 8, 1, 18)
    _apply(ws, tmpl, 8, last)
    filled = 0
    for r in range(8, last + 1):
        v = ws.cell(r, 13).value
        if v in (None, ''):
            ws.cell(r, 13).value = person_formula(r)
            filled += 1
        ws.cell(r, 8).value = balance_formula(r)
    ws['M7'] = '人员（工资/借款/垫付给谁）\n空着自动带出，可以手改'
    ws.column_dimensions['M'].width = 13
    ws.row_dimensions[7].height = 44
    clear_cf(ws)
    rng = f'A8:R{last}'
    any_data = 'OR($A8<>"",$B8<>"",$C8<>"",$D8<>"",$E8<>"",$F8<>"",$G8<>"")'
    ws.conditional_formatting.add(rng, expr_rule('$B8="收入"', fill_rgb=FILL_ORANGE))
    ws.conditional_formatting.add(f'M8:M{last}', expr_rule('_xlfn.ISFORMULA($M8)', font=Font(color='FF808080', italic=True)))
    ws.conditional_formatting.add(rng, expr_rule(any_data, border=True))
    a2 = ws['A2'].value
    a2 = a2.replace('只是插进来的行「账户结余」那格没公式，从上一行往下拉一下就有了。', '')
    ws['A2'] = a2 + ('类别选「收入」的整行自动变淡橙色；新录的行自动有格子线和格式（不用自己画）。'
                     '「人员」空着会自动带出（灰色斜体＝自动的）：收支项目是「个人借款-XX」就是 XX，工资、备用金、报销还款、'
                     '代收代付按摘要里写的人名找【基本信息】⑧人员（填了供应商的行不带）；带错了直接在格子里改成对的人'
                     '（改了就不再自动），这一行不要人员就在人员格打一个空格。'
                     '账户结余每一行都有公式（到第 5007 行）。')
    return filled


def other_inputs(wb):
    """应收登记 / 应付登记 / 考勤工资 / 发票登记 / 项目档案 / 期初余额: formats down to the last row, grid lines by rule."""
    specs = {
        '应收登记': (5, 'A', 'H', 'OR($A5<>"",$B5<>"",$D5<>"",$E5<>"")'),
        '应付登记': (5, 'A', 'M', 'OR($A5<>"",$B5<>"",$C5<>"",$H5<>"",$I5<>"")'),
        '考勤工资': (5, 'A', 'Z', 'OR($A5<>"",$B5<>"")'),
        '发票登记': (5, 'A', 'T', 'OR($A5<>"",$C5<>"",$D5<>"",$F5<>"",$J5<>"")'),
        '项目档案': (5, 'A', 'P', '$A5<>""'),
        '期初余额': (5, 'A', 'E', 'OR($A5<>"",$B5<>"",$D5<>"")'),
    }
    from openpyxl.utils import column_index_from_string as CI
    for name, (r0, c1, c2, cond) in specs.items():
        ws = wb[name]
        last = LAST[name]
        tmpl = _template(ws, r0, CI(c1), CI(c2))
        if name == '发票登记':
            # no data yet: take the header row's font and give plain input cells
            for c in tmpl:
                cell = ws.cell(r0, c)
                cell.font = F_IN
            tmpl = _template(ws, r0, CI(c1), CI(c2))
        _apply(ws, tmpl, r0, last)
        clear_cf(ws)
        ws.conditional_formatting.add(f'{c1}{r0}:{c2}{last}', expr_rule(cond, border=True))
    # 考勤工资: the three auto columns stopped at row 810; carry them (and their ranges) to the last row
    ws = wb['考勤工资']
    x, y, z = ws['X5'].value, ws['Y5'].value, ws['Z5'].value
    from openpyxl.formula.translate import Translator
    for r in range(5, LAST['考勤工资'] + 1):
        ws[f'X{r}'] = Translator(x, 'X5').translate_formula(f'X{r}')
        ws[f'Y{r}'] = Translator(y, 'Y5').translate_formula(f'Y{r}')
        ws[f'Z{r}'] = Translator(z.replace('$810', '$2010'), 'Z5').translate_formula(f'Z{r}')
    a2 = ws['A2'].value
    ws['A2'] = a2.replace('右边三列只是显示，插进来的', '右边三列只是显示（公式到第 2010 行），插进来的')


def master_blocks(wb):
    """基本信息 ②～⑨: same treatment (formats down, grid lines when a row has a name)."""
    ws = wb['基本信息']
    from openpyxl.utils import column_index_from_string as CI
    blocks = [('D', 'H', 45), ('J', 'K', 45), ('M', 'O', 105), ('V', 'AB', 205), ('AD', 'AM', 505), ('AO', 'AX', 505),
              ('AZ', 'BD', 1005)]
    for c1, c2, last in blocks:
        tmpl = _template(ws, 6, CI(c1), CI(c2))
        _apply(ws, tmpl, 6, last)
        ws.conditional_formatting.add(f'{c1}6:{c2}{last}', expr_rule(f'${c1}6<>""', border=True))
