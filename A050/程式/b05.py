"""05_财务录入表.xlsx : the entry sheets of the old 03 - journal, expenses, reconciliation lines, prices, vouchers, openings, chart of accounts. No external links."""
import copy, re, os, sys
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from xl import *
from text import help_sheet, T05
from vals import vals

J, F, B, P, V = '资金日记账', '成本费用登记表', '对账补充行', '原料入库计价', '手工凭证'
S = '库存单价与设置'
ROWS = {J: 2700, F: 300, B: 300, P: 300, V: 300, S: 300}
CAP = {J: 7000, F: 600, B: 400, P: 600, V: 600, S: 600}
KEY = {J: 'C', F: 'C', B: 'C', P: 'B', V: 'E', S: 'B'}
USE = {J: '出纳每天的收付款', F: '工资、水电、装卸费等还没付清的费用（应付）', B: '借款、抹零、优惠、期初欠款等单据里没有的往来',
       P: '仓储、周转打冷、装卸费的单价', V: '计提税费、调整等要手工做的凭证', S: '库存估值单价、成品单价、单箱净重；净毛比、年度截止月份'}
GREY = PatternFill('solid', fgColor='FFD9D9D9')
END = '▲ 到底了：复制上面任意一行空白行，整行「插入复制的单元格」到这一行上方，就能继续录。这一行请保留。'
NOTE2 = '　★ 可以在中间插行、删行（整行操作）；空白行快用完时，复制最后一行空白行，整行插入到最下面灰色行的上方。'
# lists of 科目表: column, helper column holding the row number of filled cells
LISTS = {'科目名称表': 'B', '往来单位表': 'I', '业务类型表': 'J', '资金账户表': 'K', '收入项目表': 'L', '费用项目表': 'M', '结算方式表': 'N', '是否表': 'P', '记账类别表': 'Q',
         '科目类别表': 'C', '报表项目表': 'E', '损益性质表': 'F'}


def pick(ws, cols, last, like=None):
    """keep the listed columns [(new, old)], rows up to last"""
    old = dict(ws._cells); dims = {}
    for k, d in list(ws.column_dimensions.items()):
        for i in range(d.min or CI(k), (d.max or CI(k)) + 1):
            dims[i] = (d.width, d.hidden)
    ws._cells = {}
    for new, o in cols:
        for r in range(1, last + 1):
            c = old.get((r, CI(o)))
            if c is None:
                continue
            n = Cell(ws, r, CI(new)) if not isinstance(c, MergedCell) else Cell(ws, r, CI(new))
            n._style = copy.copy(c._style)
            if not isinstance(c, MergedCell):
                n._value = c._value; n.data_type = c.data_type
                if c.comment:
                    k = Comment(c.comment.text, c.comment.author or ''); k.width, k.height = c.comment.width, c.comment.height
                    n.comment = k
            ws._cells[(r, CI(new))] = n
    ws.merged_cells.ranges = set()
    for k in list(ws.column_dimensions):
        del ws.column_dimensions[k]
    for new, o in cols:
        ws.column_dimensions[new].width = dims.get(CI(o), (12, 0))[0]
    for k in [k for k in ws.row_dimensions if k > last]:
        del ws.row_dimensions[k]
    ws.conditional_formatting = type(ws.conditional_formatting)()
    ws.data_validations.dataValidation = []
    ws.auto_filter.ref = None
    ws.freeze_panes = None


def frame(ws, ncol, last, title=None, note=None, freeze='A4'):
    e = last + 1
    for c in range(1, ncol + 1):
        x = ws.cell(e, c); x.value = None
        x._style = copy.copy(ws.cell(last, c)._style); x.fill = GREY
        x.font = Font(name='微软雅黑', size=9, color='FF595959'); x.alignment = Alignment(horizontal='left', vertical='center')
    ws.cell(e, 1).value = END
    ws.row_dimensions[e].height = 18
    if title: ws['A1'] = title
    if note: ws['A2'] = note
    w = sum((ws.column_dimensions[CL(c)].width or 10) for c in range(1, ncol + 1))
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    n = sum(2 if ord(x) > 255 else 1 for x in str(ws['A2'].value))
    ws['A2'].alignment = Alignment(wrap_text=True, vertical='center')
    ws.row_dimensions[2].height = max(20, 16 * (1 + int(n / (w * 0.92))))
    ws.auto_filter.ref = f'A3:{CL(ncol)}{last}'
    ws.sheet_view.showGridLines = False
    reset_view(ws, freeze)


def extend(ws, ncol, frm, last, model):
    """rows frm..last get the look of row `model`"""
    for r in range(frm, last + 1):
        for c in range(1, ncol + 1):
            x = ws.cell(r, c); x._style = copy.copy(ws.cell(model, c)._style)
        ws.row_dimensions[r].height = ws.row_dimensions[model].height


KJ = ('=IF($C{r}="","",IF($M{r}<>"",$M{r},IF($F{r}="账户互转","其他货币资金",IF($F{r}="借款",IF(N($H{r})>0,"短期借款","其他应收款"),'
      'IF(OR($F{r}="租库定金收取",$F{r}="租库定金退回",$F{r}="押金收取",$F{r}="押金退还"),"其他应付款",'
      'IF(OR($N{r}="是",$F{r}="水果采购",$F{r}="包装物料采购",$F{r}="周转筐采购"),"应付账款",'
      'IF(AND(N($I{r})>0,$G{r}<>""),IFERROR(INDEX(科目表!$W$4:$W$203,MATCH($G{r},科目表!$M$4:$M$203,0)),"管理费用"),'
      'IF(N($H{r})>0,IFERROR(INDEX(自动规则!$F$4:$F$143,MATCH($F{r},自动规则!$B$4:$B$143,0)),"其他应收款"),'
      'IFERROR(INDEX(自动规则!$G$4:$G$143,MATCH($F{r},自动规则!$B$4:$B$143,0)),"其他应付款")))))))))')
WARN = ('=IF($C{r}="",IF(OR($D{r}<>"",N($H{r})<>0,N($I{r})<>0),"★ 没选资金账户",""),IF(NOT(ISNUMBER($B{r})),"★ 没写日期",IF(AND(N($H{r})<>0,N($I{r})<>0),"★ 收入、支出只能填一个",'
        'IF(AND(N($H{r})=0,N($I{r})=0),"★ 没填金额",IF(COUNTIF(科目表!$K$4:$K$203,$C{r})=0,"★ 科目表里没有这个账户",IF($F{r}="","没选业务类型",'
        'IF(AND($G{r}<>"",COUNTIF(科目表!$M$4:$M$203,$G{r})=0),"费用项目不在科目表，按管理费用记","")))))))')


def main():
    wb = load_old('03'); one = load_old('01')
    old = vals(__import__('os').environ.get('A050_TMP','/tmp/a050')+'/ov/03_财务账套与报表模板.xlsx')
    sm = Styles(one, wb)
    st = {k: sm(one['主页'][a]._style) for k, a in dict(title='A1', note='A2', sec='A4', head='A5', body='A6', bodyl='C6').items()}
    loan_style = {a: copy.copy(wb['借款汇总'][a]._style) for a in ('A78', 'A79', 'B79', 'C79', 'D79', 'A80', 'B80', 'C80', 'D80')}
    prices = wb['库存价值与欠款比对']; typed = {}
    ov = old['库存价值与欠款比对']
    for r in range(210, 610):
        t = [prices[f'{c}{r}'].value for c in 'ILP']
        if any(isinstance(x, (int, float)) for x in t):
            typed[r] = [ov.get((r, c)) for c in (2, 3, 4, 5)] + t
    fee = []
    pw, pv = wb['原料入库计价'], old['原料入库计价']
    for r in range(5, 905):
        t = [pw[f'{c}{r}'].value for c in 'HILMN']
        if any(x is not None and not str(x).startswith('=') for x in t):
            fee.append([pv.get((r, c)) for c in (2, 3, 4)] + [None if str(x).startswith('=') else x for x in t])
    look1 = wb['原料入库计价']
    keep = {J, F, B, '记账凭证', '科目表', '期初余额', '自动规则', '收入成本映射', '杨洋欠款', '支付宝', '常用分录参考', '原料入库计价'}
    for n in list(wb.sheetnames):
        if n not in keep:
            del wb[n]
    for n in list(wb.defined_names):
        del wb.defined_names[n]

    # ---- chart of accounts: lists, with helpers for the dropdowns and the two default accounts
    k = wb['科目表']
    trim(k, 203)
    k.data_validations.dataValidation = []
    k['W3'] = '费用科目（自动）'
    for r in range(4, 204):
        k[f'W{r}'] = f'=IF($M{r}="","",IF($U{r}="","管理费用",$U{r}))'
    hc = 25     # Y..
    for n, c in LISTS.items():
        h = CL(hc); hc += 1
        k[f'{h}3'] = '末行' + c
        for r in range(4, 204):
            k[f'{h}{r}'] = f'=IF({c}{r}="",0,ROW()-3)'
        k[f'{h}2'] = f'=MAX({h}$4:{h}$203,1)'
        wb.defined_names[n] = DefinedName(n, attr_text=f'科目表!${c}$4:INDEX(科目表!${c}$4:${c}$203,科目表!${h}$2)')
    for i in range(23, hc):
        k.column_dimensions[CL(i)].hidden = True
    for cols, f in (('T U', '=科目名称表'),):
        for c in cols.split():
            d = DataValidation(type='list', formula1=f, allow_blank=True, showErrorMessage=False); d.add(f'{c}4:{c}203'); k.add_data_validation(d)
    for c, f in (('C', '"资产,负债,权益,成本,损益"'), ('F', '"收入,费用"')):
        d = DataValidation(type='list', formula1=f, allow_blank=True, showErrorMessage=False); d.add(f'{c}4:{c}203'); k.add_data_validation(d)
    k['A2'] = str(k['A2'].value).replace('各列都可以录到第 203 行（中间空了行也认）。', '新增的接在每列最后一个下面写，每列最多 200 项（第 4～203 行）。')
    reset_view(k, 'A4')

    # ---- journal
    ws = wb[J]; last = 3 + ROWS[J]
    pick(ws, [(c, c) for c in 'ABCDEFGHIJKL'] + [('M', 'T'), ('N', 'U'), ('O', 'AF'), ('P', 'L')], last)
    for r in range(4, last + 1):
        ws[f'A{r}'] = f'=IF($C{r}="","",ROW()-3)'
        ws[f'J{r}'] = f'=IF($C{r}="","",ROUND(IFERROR(INDEX(期初余额!$I$4:$I$203,MATCH($C{r},期初余额!$H$4:$H$203,0)),0)+SUMIFS($H$3:$H{r},$C$3:$C{r},$C{r})-SUMIFS($I$3:$I{r},$C$3:$C{r},$C{r}),2))'
        ws[f'K{r}'] = KJ.format(r=r)
        ws[f'P{r}'] = WARN.format(r=r)
        for a, b in (('O', 'D'), ('P', 'M')):
            ws[f'{a}{r}']._style = copy.copy(ws[f'{b}{max(r, 4)}']._style)
        ws[f'K{r}'].number_format = 'General'; ws[f'N{r}'].number_format = 'General'
        ws[f'P{r}'].font = Font(name='微软雅黑', size=10, color='FFC00000')
        ws[f'P{r}'].fill = PatternFill('solid', fgColor='FFF2F2F2')
    ws['O3']._style = copy.copy(ws['N3']._style); ws['P3']._style = copy.copy(ws['N3']._style)
    ws['M3'] = '科目手工指定\n（留空＝自动）'; ws['N3'] = '已在费用登记表\n登记过填「是」'; ws['O3'] = '实际收付款人\n（可选）'; ws['P3'] = '录入提醒\n（自动）'
    ws.column_dimensions['M'].width = 16; ws.column_dimensions['N'].width = 16; ws.column_dimensions['O'].width = 16; ws.column_dimensions['P'].width = 26
    ws.row_dimensions[3].height = 33
    frame(ws, 16, last, '资 金 日 记 账（出纳每天记，凭证、往来、汇总都在《03》自动出）',
          '★ 一行一笔，收入、支出只填一个。互转记两行：转出填支出、转入填收入，业务类型都选「账户互转」。借款：收到钱＝借入，付出钱＝借出。公司费用的往来单位填「果然鲜」；实际收付款人填在 O 列。灰色列自动算。' + NOTE2, 'E4')
    set_dv(ws, [('C', '=资金账户表'), ('E', '=往来单位表'), ('F', '=业务类型表'), ('G', '=费用项目表'), ('M', '=科目名称表'), ('N', '"是"')], 4, last)

    # ---- expenses
    ws = wb[F]; last = 3 + ROWS[F]
    pick(ws, list(zip('ABCDEFGHIJKLMNO', 'A B C D E F G H L M N Z AA AB P'.split())), last)
    for r in range(4, last + 1):
        ws[f'A{r}'] = f'=IF($C{r}="","",ROW()-3)'
        ws[f'H{r}'] = f'=IF(OR($C{r}="",AND($F{r}="",$G{r}="")),"",ROUND(N($F{r})*N($G{r}),2))'
        ws[f'L{r}'] = f'=IF($C{r}="","",IF(N($N{r})=0,"已付清",IF(N($M{r})=0,"未付","部分付")))'
        ws[f'N{r}'] = f'=IF($C{r}="","",ROUND(N($H{r})-N($M{r}),2))'
        ws[f'L{r}']._style = copy.copy(ws[f'N{r}']._style)
    for a, t in (('H3', '金额（含税）\n可直接填'), ('I3', '对应科目'), ('L3', '付款状态\n（自动）'), ('M3', '本单已付金额'), ('N3', '应付余额\n（自动）')):
        ws[a] = t
    ws.row_dimensions[3].height = 33
    frame(ws, 15, last, '成 本 费 用 登 记 表（工资、水电、折旧、租金等没有业务单据的支出）',
          '★ 只登记「先欠着、以后付」的费用：金额＝本次发生额，本单已付＝当场付掉的，差额就是应付。例：电费 10000 元先付 5000，金额填 10000，已付填 5000。付的那 5000 照样在【资金日记账】记一笔，并在 N 列填「是」，免得重复算费用。当场付清的费用只记【资金日记账】就行。' + NOTE2, 'D4')
    set_dv(ws, [('C', '=往来单位表'), ('D', '=费用项目表'), ('I', '=科目名称表'), ('J', '=结算方式表')], 4, last)

    # ---- reconciliation lines
    ws = wb[B]; last = 3 + ROWS[B]
    pick(ws, [(c, c) for c in 'ABCDEFGHIJKL'], last)
    for r in range(4, last + 1):
        ws[f'A{r}'] = f'=IF($C{r}="","",ROW()-3)'
        if r > 4:
            ws[f'H{r}'] = f'=IF($C{r}="","",IF($K{r}<>"",ROUND(N($K{r}),2),IF(AND(N($F{r})<>0,N($G{r})<>0),ROUND(N($F{r})*N($G{r}),2),"")))'
        ws[f'L{r}']._style = copy.copy(ws[f'D{r}']._style)
    ws['L3']._style = copy.copy(ws['K3']._style); ws.column_dimensions['L'].width = 14
    frame(ws, 12, last, None, str(ws['A2'].value).replace('请在记账凭证手工区补一笔', '请在【手工凭证】补一笔') + NOTE2, 'D4')
    set_dv(ws, [('C', '=往来单位表'), ('L', '"应收,应付"')], 4, last)

    # ---- storage prices, one line per client + variety + service
    ws = wb.create_sheet(P + '_'); last = 3 + ROWS[P]
    heads = [('序号', 6, 'A'), ('货主/客户', 15, 'B'), ('品种', 11, 'C'), ('项目类别', 13, 'D'), ('计价方式', 16, 'H'), ('单价（元）', 11, 'I'), ('收付方向\n（空＝应收）', 12, 'L'), ('计价日期\n（记账日期）', 13, 'M'),
             ('只算入库月份\n从（可空）', 14, 'M'), ('只算入库月份\n到（可空）', 14, 'M'), ('备注', 22, 'N'), ('录入提醒\n（自动）', 30, 'E')]
    for i, (h, w, s) in enumerate(heads, 1):
        c = ws.cell(3, i, h); c._style = copy.copy(look1[f'{s}4']._style)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.column_dimensions[CL(i)].width = w
        for r in range(4, last + 1):
            ws.cell(r, i)._style = copy.copy(look1[f'{s}6']._style)
    for r in range(4, last + 1):
        ws[f'A{r}'] = f'=IF($B{r}="","",ROW()-3)'
        ws[f'L{r}'] = (f'=IF($B{r}="","",IF(OR($C{r}="",$D{r}=""),"★ 品种、项目类别要填",IF(AND(N($F{r})<>0,$E{r}=""),"★ 没选计价方式",IF(AND($E{r}<>"",$F{r}=""),"还没填单价",'
                       f'IF(SUMIFS($M$3:$M${last+1},$B$3:$B${last+1},$B{r},$C$3:$C${last+1},$C{r},$D$3:$D${last+1},$D{r},$N$3:$N${last+1},"<="&$O{r},$O$3:$O${last+1},">="&$N{r})>1,"★ 重复了：同一项目月份重叠，会算两遍",IF($H{r}="","没填计价日期，不进总账",""))))))')
        ws[f'M{r}'] = f'=IF($B{r}="",0,1)'
        ws[f'N{r}'] = f'=IF($B{r}="",0,IF(N($I{r})=0,0,YEAR($I{r})*12+MONTH($I{r})))'
        ws[f'O{r}'] = f'=IF($B{r}="",0,IF(N($J{r})=0,999999,YEAR($J{r})*12+MONTH($J{r})))'
        for c in 'IJ':
            ws[f'{c}{r}'].number_format = 'yyyy"年"m"月"'
        ws[f'H{r}'].number_format = 'yyyy-mm-dd'
        ws[f'L{r}'].font = Font(name='微软雅黑', size=10, color='FFC00000')
        ws[f'L{r}'].number_format = 'General'
        ws.row_dimensions[r].height = 18
    for i, (b, c, d, h, i_, l, m, n) in enumerate(fee):
        for a, v in zip('BCDEFGHK', (b, c, d, h, i_, l, m, n)):
            ws[f'{a}{4+i}'] = v
    for c, t in zip('MNO', ('有效', '起', '止')):
        ws[f'{c}3'] = t; ws.column_dimensions[c].hidden = True
    ws['A1']._style = copy.copy(look1['A1']._style); ws['A2']._style = copy.copy(look1['A2']._style)
    ws.row_dimensions[1].height = 30; ws.row_dimensions[3].height = 33
    frame(ws, 12, last, '原 料 入 库 计 价（仓储加工 / 周转打冷 / 装卸费的单价，一种一行）',
          '★ 按「货主＋品种＋项目类别」填一行单价，筐数、吨位、金额在《03》【原料入库计价】自动算，《03》那张表右边会列出还没填单价的。单价中途变了：旧价那行写「到」哪个月，再加一行新价写「从」哪个月。下一季重新计价也这样分段。月份随便填那个月的哪一天都行。' + NOTE2, 'E4')
    del wb[P]; ws.title = P
    set_dv(ws, [('B', '=往来单位表'), ('C', '=品种表'), ('D', '"周转打冷,仓储加工,装卸费"'), ('E', '"按筐数×单价,按总重KG×单价,按吨位×单价"'), ('G', '"应收,应付"')], 4, last)
    ws.freeze_panes = 'E4'

    # ---- manual vouchers
    old_v = wb['记账凭证']; ws = wb.create_sheet(V); last = 3 + ROWS[V]
    cols = list(zip('ABCDEFGHIJKLM', 'ABCDEHIJKLMNP'))
    for a, b in cols:
        ws.column_dimensions[a].width = {'A': 6, 'B': 12, 'C': 16, 'D': 34, 'E': 26, 'F': 14, 'G': 14, 'M': 22}.get(a, 13)
        ws[f'{a}3'] = old_v[f'{b}3'].value; ws[f'{a}3']._style = copy.copy(old_v[f'{b}3']._style)
        ws[f'{a}1']._style = copy.copy(old_v['A1']._style); ws[f'{a}2']._style = copy.copy(old_v['A2']._style)
        for r in range(4, last + 1):
            ws[f'{a}{r}']._style = copy.copy(old_v[f'{b}3010']._style)
    for r in range(4, last + 1):
        ws[f'A{r}'] = f'=IF($E{r}="","",ROW()-3)'
        ws[f'N{r}'] = f'=IF($E{r}="","",IF(NOT(ISNUMBER($B{r})),"★ 没写日期",IF(COUNTIF(科目表!$B$4:$B$203,$E{r})=0,"★ 科目表里没有这个科目",IF(AND($C{r}<>"",ROUND(SUMIFS($F$3:$F${last+1},$C$3:$C${last+1},$C{r})-SUMIFS($G$3:$G${last+1},$C$3:$C${last+1},$C{r}),2)<>0),"★ 这张凭证借贷不平",""))))'
        ws[f'N{r}']._style = copy.copy(old_v['A3010']._style); ws[f'N{r}'].font = Font(name='微软雅黑', size=10, color='FFC00000')
        ws[f'N{r}'].alignment = Alignment(horizontal='left', vertical='center')
        ws.row_dimensions[r].height = 18
    ws['N3'] = '录入提醒\n（自动）'; ws['N3']._style = copy.copy(ws['M3']._style); ws.column_dimensions['N'].width = 24
    ws['N1']._style = copy.copy(old_v['A1']._style); ws['N2']._style = copy.copy(old_v['A2']._style)
    ws.row_dimensions[1].height = 30; ws.row_dimensions[3].height = 33
    frame(ws, 14, last, '手 工 凭 证（计提税费、盘盈盘亏、调整分录）',
          '★ 大部分凭证《03》自动生成，这里只录自动出不来的，怎么做分录看【常用分录参考】。同一张凭证几行写同一个凭证字号，借贷要相等。每月结转损益、年末把本年利润转到未分配利润都不用做，《03》自动结转。' + NOTE2, 'E4')
    set_dv(ws, [('E', '=科目名称表'), ('H', '=往来单位表')], 4, last)
    del wb['记账凭证']

    # ---- openings
    ws = wb['期初余额']
    for c in ws._cells.values():
        if isinstance(c.value, str) and '科目表!$K' in c.value:
            pass
    ws['J15'].value = None
    for r in range(4, 204):
        if (r, 8) not in ws._cells:
            for c in 'HI':
                ws[f'{c}{r}']._style = copy.copy(ws[f'{c}20']._style)
        ws[f'H{r}'] = f'=IF(科目表!$K{r}="","",科目表!$K{r})'
    loan = wb['期初余额']
    for a, t, s, w in (('K', '记账前的借款：往来单位', 'A79', 20), ('L', '方向\n（借入/借出）', 'B79', 12), ('M', '金额', 'C79', 14), ('N', '备注', 'D79', 22)):
        loan[f'{a}3'] = t; loan[f'{a}3']._style = copy.copy(ws['H3']._style)
        loan[f'{a}3'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.column_dimensions[a].width = w
        for r in range(4, 24):
            loan[f'{a}{r}']._style = copy.copy(loan_style[s[0] + '80'])
    ws.column_dimensions['G'].width = 3; ws.column_dimensions['J'].width = 3
    ws['A2'] = '★ 只填 D、E 两列、右边 I 列（资金账户期初）和 K～N 列（记账以前就有的借款，最多 20 笔）。资产/成本类填借方，负债/权益类填贷方。'
    ws.data_validations.dataValidation = []
    set_dv(ws, [('B', '=科目名称表')], 4, 153)
    for c, f in (('K', '=往来单位表'), ('L', '"借入,借出"')):
        d = DataValidation(type='list', formula1=f, allow_blank=True, showErrorMessage=False); d.add(f'{c}4:{c}23'); ws.add_data_validation(d)
    ws['H2'] = '=IF(ROUND($D$5+$D$4+$D$6-SUM($I$4:$I$203),2)=0,"","提醒：各账户期初合计 "&TEXT(SUM($I$4:$I$203),"#,##0.00")&"，跟左边资金科目期初 "&TEXT($D$4+$D$5+$D$6,"#,##0.00")&" 对不上")'
    ws['H2'].font = Font(name='微软雅黑', size=9, color='FFC00000')
    reset_view(ws, 'A4')

    # ---- rules
    ws = wb['自动规则']
    ws.data_validations.dataValidation = []
    ws['F3'] = '收款科目'; ws['G3'] = '付款科目'
    for r in range(4, 144):
        ws[f'F{r}'] = f'=IF($C{r}="","其他应收款",$C{r})'; ws[f'G{r}'] = f'=IF($D{r}="","其他应付款",$D{r})'
    if str(ws['D22'].value).startswith('='):
        ws['D22'] = '其他应收款'
    ws.column_dimensions['F'].hidden = ws.column_dimensions['G'].hidden = True
    set_dv(ws, [('B', '=业务类型表'), ('C D', '=科目名称表')], 4, 143)
    ws['A144'] = '提示：新增业务类型先写进【科目表】J 列，再在本表最后一行下面补上它对应的两个科目，最多到第 143 行。'
    reset_view(ws, 'A4')
    ws = wb['收入成本映射']
    set_dv(ws, [('C', '=记账类别表'), ('E F', '=科目名称表')], 4, 83)
    reset_view(ws, 'A4')

    # ---- stock prices + settings
    ws = wb.create_sheet(S); last = 3 + ROWS[S]; m = wb[P]
    heads = [('序号', 6, 'A'), ('客户/货主', 15, 'B'), ('品种', 11, 'C'), ('等级', 14, 'D'), ('单位', 9, 'G'), ('原料单价\n（元/KG）', 12, 'F'), ('成品单价\n（元/KG）', 12, 'F'), ('单箱净重\n（KG/件）', 12, 'F'), ('备注', 20, 'K'), ('录入提醒\n（自动）', 24, 'L')]
    for i, (h, w, s) in enumerate(heads, 1):
        c = ws.cell(3, i, h); c._style = copy.copy(m[f'{s}3']._style); ws.column_dimensions[CL(i)].width = w
        for r in range(4, last + 1):
            ws.cell(r, i)._style = copy.copy(m[f'{s}6']._style); ws.row_dimensions[r].height = 18
    for r in range(4, last + 1):
        ws[f'A{r}'] = f'=IF($B{r}="","",ROW()-3)'
        ws[f'J{r}'] = f'=IF($B{r}="","",IF(OR($C{r}="",$D{r}="",$E{r}=""),"★ 品种、等级、单位要填全",IF(COUNTIFS($B$3:$B${last+1},$B{r},$C$3:$C${last+1},$C{r},$D$3:$D${last+1},$D{r},$E$3:$E${last+1},$E{r})>1,"★ 重复了，只认第一行","")))'
    for i, r in enumerate(sorted(typed)):
        for a, v in zip('BCDEFGH', typed[r]):
            ws[f'{a}{4+i}'] = v
    ws['A1']._style = copy.copy(m['A1']._style); ws['A2']._style = copy.copy(m['A2']._style)
    ws.row_dimensions[1].height = 30; ws.row_dimensions[3].height = 33
    frame(ws, 10, last, '库 存 单 价 与 设 置', '★ 左边：给库存估值用，按「客户＋品种＋等级＋单位」填，《03》【库存价值与欠款比对】自动取，客户、等级的写法要跟《01》一样。同一货主同一品种的成品单价请填一样。右边：几个设置。' + NOTE2, 'C4')
    set_dv(ws, [('B', '=往来单位表'), ('C', '=品种表'), ('D', '=等级表')], 4, last)
    b1 = one['基础资料']
    ws.column_dimensions['K'].width = 3
    for i, (h, w) in enumerate((('设置项目', 22), ('填这里', 14), ('说明', 56))):
        c = ws.cell(3, 12 + i, h); c._style = copy.copy(m['B3']._style); ws.column_dimensions[CL(12 + i)].width = w
    sets = [('净毛比', 0.87, '没填单箱净重时，净重＝平均重量×净毛比'),
            ('年度截止月份', 7, '填 1～12。填 7＝每年 8 月到次年 7 月算一个年度，7 月结完自动把本年利润转到未分配利润；按日历年就填 12'),
            ('发泡网品名 1', '香梨网', '《03》【果然鲜总表】「发泡网」一栏统计的品名'), ('发泡网品名 2', '苹果网', '同上，没有就留空'), ('发泡网品名 3', None, '同上，没有就留空')]
    for i, (a, v, t) in enumerate(sets):
        for j, x in enumerate((a, v, t)):
            c = ws.cell(4 + i, 12 + j, x); c._style = copy.copy(m[('A6', 'F6', 'K6')[j]]._style)
            c.alignment = Alignment(horizontal='center' if j < 2 else 'left', vertical='center', wrap_text=True)
        ws.cell(4 + i, 13).number_format = 'General'
        ws.cell(4 + i, 14).fill = copy.copy(m['A6'].fill)
    ws['N5'].alignment = Alignment(wrap_text=True, vertical='center')
    d = DataValidation(type='whole', operator='between', formula1='1', formula2='12', allow_blank=False, showErrorMessage=True, errorTitle='年度截止月份', error='请填 1 到 12'); d.add('M5'); ws.add_data_validation(d)
    # variety and grade lists for the dropdowns (copied from 01, new ones can simply be typed)
    for c, s, t in (('P', 'A', '品种'), ('Q', 'B', '等级')):
        ws[f'{c}3'] = t + '（下拉用）'; ws[f'{c}3']._style = copy.copy(m['B3']._style); ws.column_dimensions[c].width = 14
        for r in range(4, 204):
            v = b1[f'{s}{r}'].value
            ws[f'{c}{r}'] = v; ws[f'{c}{r}']._style = copy.copy(m['B6']._style)
        wb.defined_names[t + '表'] = DefinedName(t + '表', attr_text=f'{S}!${c}$4:INDEX({S}!${c}$4:${c}$203,MAX(1,COUNTA({S}!${c}$4:${c}$203)))')
    ws.column_dimensions['O'].width = 3

    # ---- personal notes, reference
    for n in ('杨洋欠款', '支付宝', '常用分录参考'):
        reset_view(wb[n])
    ws = wb['常用分录参考']
    for r in range(4, 23):
        for c in 'BE':
            v = ws[f'{c}{r}'].value
            if isinstance(v, str):
                ws[f'{c}{r}'] = v.replace('（做完请把资产负债表开关改“是”）', '').replace('手工区（一年一次）', '√ 自动（《03》每月、年末自动结转）')
    ws['A2'] = '打 √ 的《03》自动生成，不用手工做；其余的在本册【手工凭证】录。'

    # ---- home
    h = wb.create_sheet('主页', 0)
    h.sheet_view.showGridLines = False
    for i, w in enumerate([6, 24, 44, 11, 17, 12, 12, 13, 40], 1):
        h.column_dimensions[CL(i)].width = w

    def put(r, v, style, height=None):
        for i in range(1, 10):
            c = h.cell(r, i, v[i - 1] if i <= len(v) else None); c._style = copy.copy(st[style])
            if style in ('body', 'head'):
                c.alignment = Alignment(horizontal='left' if (style == 'body' and i in (2, 3, 9)) else 'center', vertical='center', wrap_text=True)
        h.row_dimensions[r].height = height or 21
    put(1, ['05　财 务 录 入 表（只录入，不做汇总）'], 'title', 34); put(2, ['财务要手工录的都在这本。录完保存、关掉，再打开《03》看凭证、往来、报表。点蓝色表名或「去录入」直接跳转。'], 'note', 24)
    h.merge_cells('A1:I1'); h.merge_cells('A2:I2')
    put(4, ['一、录入表'], 'sec', 22); h.merge_cells('A4:I4')
    put(5, ['序号', '表名', '录什么', '已录行数', '接着录', '已铺公式\n（行）', '剩余空行', '《03》取数\n上限（行）', '提醒'], 'head', 32)
    blue = Font(name=h['A5'].font.name, size=10.5, color='FF0563C1', underline='single')
    warn = {J: 'P', P: 'L', V: 'N', S: 'J'}
    names = list(ROWS)
    for i, n in enumerate(names):
        r = 6 + i; e = 4 + ROWS[n]; rng = f'{q(n)}!$A$3:$A${e}'
        w = f'COUNTIF({q(n)}!${warn[n]}$4:${warn[n]}${e},"★*")' if n in warn else '0'
        put(r, [i + 1, f'=HYPERLINK("#{q(n)}!A1","{n}")', USE[n], f'=COUNT({rng})', f'=HYPERLINK("#{q(n)}!B"&(MAX({rng})+4),"第 "&(MAX({rng})+4)&" 行 →")',
                f'=ROWS({rng})-2', f'=F{r}-MAX({rng})', CAP[n],
                f'=IF({w}>0,"★ 有 "&{w}&" 行录入有问题，看那张表的「录入提醒」",IF(D{r}=0,"还没录",IF(MAX({rng})>=H{r},"★ 已到《03》上限，后面的行取不到，先扩容《03》",IF(MAX({rng})>=H{r}*0.9,"快到《03》上限，还能取 "&(H{r}-MAX({rng}))&" 行，扩容见使用说明",IF(G{r}<=50,"空行快用完：复制空白行往下扩","正常")))))'], 'body')
        h.cell(r, 2).font = blue; h.cell(r, 5).font = blue
        for c in (4, 6, 7, 8):
            h.cell(r, c).number_format = '#,##0'
    put(13, ['二、基础资料和参考'], 'sec', 22); h.merge_cells('A13:I13')
    put(14, ['序号', '表名', '内容', '项数', None, None, None, None, '提醒'], 'head', 22)
    misc = [('科目表', '会计科目、往来单位、业务类型、资金账户、费用项目等下拉选项', '=MAX(科目表!$Y$2:$AJ$2)', '=IF(D15>=190,"★ 有一列快满 200 项了","正常（每列最多 200 项）")'),
            ('期初余额', '建账时各科目、各资金账户的期初，记账前的借款', '=COUNT(期初余额!$D$4:$E$153)+COUNT(期初余额!$I$4:$I$203)', '=IF(期初余额!$H$2="","正常","资金科目期初跟各账户期初合计对不上，见那张表")'),
            ('自动规则', '业务类型对应哪个科目', '=COUNTA(自动规则!$B$4:$B$143)', '一般不用动'), ('收入成本映射', '业务单据的收入、成本记哪个科目', '=COUNTA(收入成本映射!$B$4:$B$83)', '一般不用动'),
            ('常用分录参考', '要手工做凭证时照着做', None, None), ('杨洋欠款', '原来 03 里的个人备忘，原样搬过来', None, '不参与任何计算'), ('支付宝', '原来 03 里的个人备忘，原样搬过来', None, '不参与任何计算'),
            ('使用说明', '每张表的预留行数、上限、扩展方法、注意事项', None, None)]
    for i, (n, u, f, t) in enumerate(misc):
        r = 15 + i
        put(r, [i + 1, f'=HYPERLINK("#{q(n)}!A1","{n}")', u, f, None, None, None, None, t], 'body'); h.cell(r, 2).font = blue
    for rg in ('I6:I11', 'I15:I16'):
        a = rg.split(':')[0]
        h.conditional_formatting.add(rg, FormulaRule(formula=[f'OR(LEFT({a},1)="★",ISNUMBER(SEARCH("快",{a})),ISNUMBER(SEARCH("对不上",{a})))'], font=Font(color='FFC00000', bold=True)))
    h.freeze_panes = 'A4'; h.sheet_properties.tabColor = 'FF1F4E79'
    caps = [['录入表', '扩展方法', '《03》里对应的取数表', '已铺行数', '《03》上限']] + [[f'=主页!$B${6+i}', '复制空白行，插入到灰色行上方', '取_…（隐藏，扩容见《03》说明）', f'=主页!$F${6+i}', f'=主页!$H${6+i}'] for i in range(len(names))]
    help_sheet(wb, '05', st, 1, caps=caps, lines=T05)
    order = ['主页', '使用说明'] + names + ['期初余额', '科目表', '自动规则', '收入成本映射', '常用分录参考', '杨洋欠款', '支付宝']
    wb._sheets = [wb[n] for n in order]
    tab = {J: 'FF2E75B6', F: 'FF2E75B6', B: 'FF2E75B6', P: 'FF2E75B6', V: 'FF2E75B6', S: 'FF2E75B6'}
    wb.active = 0
    for ws in wb:
        ws.sheet_state = 'visible'
        ws.sheet_view.tabSelected = ws.title == '主页'
        if ws.title in tab:
            ws.sheet_properties.tabColor = tab[ws.title]
        for c in ws._cells.values():
            if getattr(c, '_hyperlink', None):
                c._hyperlink = None
    wb._external_links = []
    wb.calculation.fullCalcOnLoad = True; wb.calculation.calcMode = 'auto'
    wb.properties.creator = ''; wb.properties.lastModifiedBy = ''
    wb.save(OUT + F05)
    print('05 saved', sum(1 for ws in wb for c in ws._cells.values() if isinstance(c.value, str) and c.value.startswith('=')), 'formulas; prices', len(fee), 'stock prices', len(typed))


if __name__ == '__main__':
    main()
