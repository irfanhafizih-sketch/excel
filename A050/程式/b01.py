"""01_业务录入表.xlsx : entry only - 4 fruit details + 4 material details + base lists, no external links, light row formulas."""
import copy, re, sys, os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from xl import *
from text import help_sheet, LIMITS

# sheet: (rows laid for typing, 02 mirror capacity)
ROWS = {'原料入库明细': 3600, '原料出库明细': 1000, '成品出库明细': 1500, '其他代存明细': 100,
        '周转筐出入库明细': 1800, '包装物料出入库明细': 1100, '客户自备加工筐明细': 150, '次果筐+原料筐+托盘明细': 150}
CAP = {'原料入库明细': 5000, '原料出库明细': 2000, '成品出库明细': 3000, '其他代存明细': 300,
       '周转筐出入库明细': 3000, '包装物料出入库明细': 2000, '客户自备加工筐明细': 400, '次果筐+原料筐+托盘明细': 400}
USE = {'原料入库明细': '水果原料进冷库', '原料出库明细': '原料出冷库：去车间、原筐直发、公司购买', '成品出库明细': '成品发货：左边采购（应付）、右边销售（应收）',
       '其他代存明细': '外单位寄存的礼品果', '周转筐出入库明细': '公司筐的采购、发出、退回、卖断', '包装物料出入库明细': '包装物料的采购、领用、销售、退回',
       '客户自备加工筐明细': '客户自己带来的筐', '次果筐+原料筐+托盘明细': '次果筐、原料筐、托盘的借出和退回'}

# base list columns: new letter -> (old book, old letter, new header or None)
BASE = [('A', '01', 'A', None), ('B', '01', 'B', None), ('C', '01', 'C', '客户/货主'), ('D', '01', 'D', None), ('E', '02', 'E', None),
        ('F', '01', 'F', None), ('G', '01', 'G', None), ('H', '01', 'H', '筐子类型\n（水果单用）'), ('I', '01', 'I', None), ('J', '01', 'J', None),
        ('K', '01', 'K', None), ('L', '01', 'L', None), ('M', '01', 'M', None), ('N', '01', 'N', None), ('O', '01', 'O', None), ('P', '01', 'P', None),
        ('Q', '02', 'A', None), ('R', '02', 'B', '筐子类型\n（筐子单用）'), ('S', '02', 'C', None), ('T', '02', 'F', None), ('U', '02', 'G', None),
        ('V', '02', 'K', None), ('W', '02', 'L', None), ('Y', '02', 'N', None), ('Z', '02', 'O', None), ('AA', '02', 'P', None),
        ('AC', '01', 'U', '水果库存阈值'), ('AD', '01', 'V', None), ('AF', '02', 'R', '物料库存阈值'), ('AG', '02', 'S', None),
        ('AI', '02', 'U', None), ('AJ', '02', 'V', None), ('AK', '02', 'W', None), ('AM', '01', 'R', None), ('AN', '01', 'S', None)]
LIST = {'品种表': 'A', '等级表': 'B', '客户表': 'C', '购买方表': 'D', '供应商表': 'E', '货权属性表': 'F', '单位规格表': 'G', '水果筐子类型表': 'H',
        '出库原因表': 'I', '销售类型表': 'J', '装卸方式表': 'K', '核查结果表': 'L', '结算方式表': 'M', '收款状态表': 'N', '出入方向表': 'O', '业务类别表': 'P',
        '物料种类表': 'Q', '筐子类型表': 'R', '托盘类型表': 'S', '物料业务类型表': 'T', '筐子业务类型表': 'U', '收付款状态表': 'V', '筐子用途表': 'W'}
BLAST = 203     # last row of every base list

DV = {'原料入库明细': [('D', '=品种表'), ('E', '=等级表'), ('F', '=客户表'), ('G', '=货权属性表'), ('I', '=单位规格表'), ('L', '=水果筐子类型表'), ('O', '=装卸方式表'), ('P', '=核查结果表')],
      '原料出库明细': [('D', '=品种表'), ('E', '=等级表'), ('F', '=客户表'), ('G', '=货权属性表'), ('I', '=单位规格表'), ('L', '=水果筐子类型表'), ('N', '=出库原因表'), ('P', '=装卸方式表'),
                 ('S', '=核查结果表'), ('W', '"已付清,部分付款,未付款,无需付款"'), ('X', '=购买方表')],
      '成品出库明细': [('D', '=品种表'), ('E', '=等级表'), ('F G', '=客户表'), ('H', '=购买方表'), ('I', '=销售类型表'), ('K', '=单位规格表'), ('O', '=水果筐子类型表'), ('S', '=装卸方式表'),
                 ('W AC', '=结算方式表'), ('X', '"已付清,部分付款,未付款,无需付款"'), ('AD', '=收款状态表'), ('AE', '=核查结果表')],
      '其他代存明细': [('D', '=出入方向表'), ('E', '=品种表'), ('F', '=等级表'), ('G', '=客户表'), ('I', '=单位规格表'), ('M', '=核查结果表')],
      '周转筐出入库明细': [('C', '=客户供应商表'), ('D', '=筐子类型表'), ('F', '=筐子业务类型表'), ('N', '=装卸方式表'), ('R', '=收付款状态表'), ('S', '=结算方式表'), ('V', '"是,否,部分"'), ('W', '=核查结果表')],
      '包装物料出入库明细': [('D', '=客户供应商表'), ('E', '=物料种类表'), ('H', '=物料业务类型表'), ('P', '=收付款状态表'), ('Q', '=核查结果表')],
      '客户自备加工筐明细': [('C', '=筐子类型表'), ('E', '=客户供应商表'), ('I', '=装卸方式表'), ('J', '=筐子用途表'), ('K', '=核查结果表')],
      '次果筐+原料筐+托盘明细': [('C', '=客户供应商表'), ('D', '=筐子类型表'), ('F', '=筐子业务类型表'), ('I', '=装卸方式表'), ('M', '=收付款状态表'), ('N', '=筐子用途表'), ('O', '=核查结果表')]}

FEE = ('IF(SUMIFS(基础资料!$AJ$6:$AJ$15,基础资料!$AI$6:$AI$15,$D{r})>0,SUMIFS(基础资料!$AJ$6:$AJ$15,基础资料!$AI$6:$AI$15,$D{r}),N(基础资料!$AJ$4))')
ROWF = {
    '原料入库明细': {'A': '=IF($B{r}="","",ROW()-3)', 'K': '=IF(OR($H{r}="",$J{r}=""),"",ROUND($H{r}*$J{r},2))', 'M': '=IF(OR($L{r}="",$H{r}=""),"",$H{r})'},
    '原料出库明细': {'A': '=IF($B{r}="","",ROW()-3)', 'K': '=IF(OR($H{r}="",$J{r}=""),"",ROUND($H{r}*$J{r},2))', 'V': '=IF(OR($B{r}="",N($U{r})=0),"",ROUND(N($H{r})*N($U{r}),2))'},
    '成品出库明细': {'A': '=IF($B{r}="","",ROW()-3)', 'M': '=IF(OR($J{r}="",$L{r}=""),"",ROUND($J{r}*$L{r},2))',
               'V': '=IF($B{r}="","",IF(N($T{r})=0,"",ROUND(N($AH{r}),2)))', 'AB': '=IF($B{r}="","",IF(N($Y{r})=0,"",ROUND(N($AG{r}),2)))',
               'AG': '=IF($B{r}="","",ROUND(N($J{r})*N($Y{r}),2))', 'AH': '=IF($B{r}="","",ROUND(N($J{r})*N($T{r}),2))',
               'AI': '=IF($B{r}="","",IF(AND(N($AB{r})=0,N($Z{r})=0,N($AA{r})=0),"",ROUND(N($AB{r})+N($Z{r})+N($AA{r}),2)))',
               'AJ': '=IF($B{r}="","",IF(AND(N($V{r})=0,N($U{r})=0),"",ROUND(N($V{r})+N($U{r}),2)))', 'AK': '=IF($B{r}="","",IF($H{r}<>"",$H{r},$G{r}))'},
    '其他代存明细': {'A': '=IF($B{r}="","",ROW()-3)', 'K': '=IF(OR($H{r}="",$J{r}=""),"",ROUND($H{r}*$J{r},2))'},
    '周转筐出入库明细': {'A': '=IF($D{r}="","",ROW()-3)', 'G': '=IF($D{r}="","",N($L{r})-N($H{r})-N($I{r})+N($J{r})+N($K{r}))',
                  'L': '=IF($D{r}="","",SUMIFS($H$3:$H{r},$D$3:$D{r},$D{r})+SUMIFS($I$3:$I{r},$D$3:$D{r},$D{r})-SUMIFS($J$3:$J{r},$D$3:$D{r},$D{r})-SUMIFS($K$3:$K{r},$D$3:$D{r},$D{r}))',
                  'O': '=IF(OR($D{r}="",$F{r}="期初库存",$N{r}="",COUNTIF(基础资料!$AI$18:$AI$23,$N{r})>0,N($H{r})+ABS(N($I{r}))=0),"",IF(' + FEE + '=0,"",ROUND((N($H{r})+ABS(N($I{r})))*' + FEE + ',2)))',
                  'Q': '=IF($D{r}="","",ROUND((N($H{r})+N($K{r}))*N($P{r}),2))'},
    '包装物料出入库明细': {'A': '=IF($E{r}="","",ROW()-3)', 'F': '=IF($E{r}="","",IFERROR(INDEX(基础资料!$Z$4:$Z$203,MATCH($E{r},基础资料!$Y$4:$Y$203,0))&"",""))',
                   'G': '=IF($E{r}="","",IFERROR(INDEX(基础资料!$AA$4:$AA$203,MATCH($E{r},基础资料!$Y$4:$Y$203,0))&"",""))',
                   'L': '=IF($E{r}="","",N($I{r})+N($J{r})-N($K{r}))', 'N': '=IF($E{r}="","",ROUND(N($L{r})*N($M{r}),2))'},
    '客户自备加工筐明细': {'A': '=IF($E{r}="","",ROW()-3)'},
    '次果筐+原料筐+托盘明细': {'A': '=IF($D{r}="","",ROW()-3)'},
}
KEYCOL = {'客户自备加工筐明细': 'E', '次果筐+原料筐+托盘明细': 'D'}
NOTE2 = '　★ 可以在中间插行、删行（整行操作）；空白行快用完时，复制最后一行空白行，整行插入到最下面灰色行的上方。'
fixes = []          # (sheet, cell, what) corrected formulas, for the change log


def norm(f, r):
    return re.sub(r'\s', '', f or '').replace(f'${r}', '${r}')


def detail(wb, sws, name, base):
    n = ROWS[name]
    last = 3 + n
    if base:
        ws = sws
        trim(ws, last)
    else:
        ws = copy_ws(sws, wb, name, max_row=last, dv=False)
    pat = ROWF[name]
    # look of an unused row, for rows the original left odd
    for r in range(4, last + 1):
        for c, f in pat.items():
            cell = ws[f'{c}{r}']
            v = cell.value
            want = f.format(r=r)
            if v is None or (isinstance(v, str) and v.startswith('=') and re.search(r'[A-Z]\$?\d', v)):
                cell.value = want
            # typed numbers and sums like =16000-6780 stay: they are the user's own figures
    # last row = grey end mark; every count in this book includes it, so rows inserted above it are always covered
    e = last + 1
    ncol = max(c for (r, c) in ws._cells if r == 3)
    for c in range(1, ncol + 1):
        x = ws.cell(e, c)
        x.value = None
        x._style = copy.copy(ws.cell(last, c)._style)
        x.fill = PatternFill('solid', fgColor='FFD9D9D9')
        x.font = Font(name=ws['A3'].font.name, size=9, color='FF595959')
        x.alignment = Alignment(horizontal='left', vertical='center')
    ws.cell(e, 1).value = '▲ 到底了：复制上面任意一行空白行，整行「插入复制的单元格」到这一行上方，就能继续录。这一行请保留。'
    ws.row_dimensions[e].height = 18
    set_dv(ws, DV[name], 4, last)
    ws.auto_filter.ref = f'A3:{CL(ncol)}{last}'
    reset_view(ws, 'D4' if name != '周转筐出入库明细' else 'E4')
    return ws


def main():
    src1 = load_old('01')
    src2 = load_old('02')
    wb = src1
    b1, b2 = wb['基础资料'], src2['基础资料']
    st = {k: copy.copy(wb['主页'][a]._style) for k, a in dict(title='A1', note='A2', sec='A4', head='A5', body='A6', bodyl='C6').items()}

    # ---- base lists (both books in one sheet)
    base = wb.create_sheet('基础资料_新')
    sm = Styles(src2, wb)
    for new, bk, old, head in BASE:
        s = b1 if bk == '01' else b2
        lastr = 203 if bk == '01' else 103
        for r in range(1, BLAST + 1):
            a = s[f'{old}{min(r, lastr)}']
            c = base[f'{new}{r}']
            c._style = copy.copy(a._style or StyleArray()) if bk == '01' else sm(a._style)
            if r > 2 and r <= lastr and not isinstance(a, MergedCell):
                c.value = a.value
        if head:
            base[f'{new}3'] = head
        base.column_dimensions[new].width = max(s.column_dimensions[old].width or 10, 10)
    # union of the two client lists and the two supplier lists (supplier list of 02 already contains the one of 01)
    have = [b1[f'C{r}'].value for r in range(4, 204) if b1[f'C{r}'].value]
    extra = [v for v in (b2[f'D{r}'].value for r in range(4, 104)) if v and v not in have]
    for i, v in enumerate(have + extra):
        base[f'C{4 + i}'] = v
    sup = [b2[f'E{r}'].value for r in range(4, 104) if b2[f'E{r}'].value]
    miss = [v for v in (b1[f'E{r}'].value for r in range(4, 204)) if v and v not in sup]
    for i, v in enumerate(sup + miss):
        base[f'E{4 + i}'] = v
    for c in 'X AB AE AH AL'.split():
        base.column_dimensions[c].width = 2.5
    # client + supplier list for the material details, no array formulas
    base['AP3'] = '客户＋供应商（自动）'
    base['AP3']._style = copy.copy(base['C3']._style)
    base['AP2'] = '=COUNTA($C$4:$C$203)'
    base['AQ2'] = '=COUNTA($E$4:$E$203)'
    for r in range(4, 404):
        base[f'AP{r}'] = f'=IF(ROW()-3<=$AP$2,INDEX($C$4:$C$203,ROW()-3),IF(ROW()-3<=$AP$2+$AQ$2,INDEX($E$4:$E$203,ROW()-3-$AP$2),""))'
    for c in ('AP', 'AQ'):
        base.column_dimensions[c].hidden = True
        base.column_dimensions[c].width = 16
    base['A1'] = '基 础 资 料（所有下拉选项都在这里，01～04 四张水果单和四张筐子物料单共用）'
    base['A1']._style = copy.copy(b1['A1']._style)
    base['A2'] = ('★ 新增客户、品种、等级、筐型、物料，接在对应列最后一个下面写就行（中间不要留空），每列最多 200 项，下拉会自动带出。'
                  'Y～AA 列是物料的规格和单位；AI～AJ 列是装筐费单价（留空＝不计费）。')
    base['A2']._style = copy.copy(b1['A2']._style)
    base['AK4'] = '★ 装筐费＝（入库数量＋退回数量）×单价，自动算在【周转筐出入库明细】O 列，付给「装卸」列的装卸方，《03》自动挂应付。'
    for r in (1, 2):
        base.row_dimensions[r].height = b1.row_dimensions[r].height or 24
    base.row_dimensions[2].height = 30
    base.row_dimensions[3].height = 33
    for r in range(3, 4):
        for c in range(1, 43):
            x = base.cell(r, c)
            if x.value:
                x.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    base.merge_cells('A1:P1'); base.merge_cells('A2:P2')
    base['A2'].alignment = Alignment(wrap_text=True, vertical='center')
    base.sheet_view.showGridLines = False
    base.freeze_panes = 'A4'
    base.sheet_properties.tabColor = 'FFBF8F00'

    # ---- names: dropdown lists that grow with the list, no OFFSET / INDIRECT
    for n in list(wb.defined_names):
        del wb.defined_names[n]
    for n, c in LIST.items():
        wb.defined_names[n] = DefinedName(n, attr_text=f'基础资料!${c}$4:INDEX(基础资料!${c}$4:${c}$203,MAX(1,COUNTA(基础资料!${c}$4:${c}$203)))')
    wb.defined_names['客户供应商表'] = DefinedName('客户供应商表', attr_text='基础资料!$AP$4:INDEX(基础资料!$AP$4:$AP$403,MAX(1,基础资料!$AP$2+基础资料!$AQ$2))')

    # ---- details
    for n in ('原料入库明细', '原料出库明细', '成品出库明细', '其他代存明细'):
        detail(wb, wb[n], n, True)
    for n in ('周转筐出入库明细', '包装物料出入库明细', '客户自备加工筐明细', '次果筐+原料筐+托盘明细'):
        detail(wb, src2[n], n, False)
    z = wb['周转筐出入库明细']
    if isinstance(z['B983'].value, str) and not z['B983'].value.strip():
        z['B983'].value = None
    # notes on top of the sheets
    z['A2'] = ('★「剩余库存」按筐子类型分别滚动结存＝期初＋采购入库＋客户退回 − 发出 − 销售。押金按实收实退填，余额看《02》【押金汇总】。'
               'O 列「装筐费」＝（入库＋退回）×单价，单价在【基础资料】AI～AJ 列填（留空＝不计费）；期初、装卸方式空着或属于【基础资料】AI18～AI23 的不计。' + NOTE2)
    wb['客户自备加工筐明细']['A2'] = '客户自己带来的筐子，表外备查，不进公司资产。随成品出库带走的自备筐在《02》【自备筐汇总】里自动并进来。' + NOTE2
    for n in ('原料入库明细', '原料出库明细', '成品出库明细', '其他代存明细', '包装物料出入库明细', '次果筐+原料筐+托盘明细'):
        wb[n]['A2'] = str(wb[n]['A2'].value) + NOTE2
    for n in ROWS:
        wb[n]['A2'].alignment = Alignment(wrap_text=True, vertical='center')
        ln = len(str(wb[n]['A2'].value))
        wb[n].row_dimensions[2].height = max(wb[n].row_dimensions[2].height or 15, 16 * (1 + ln // 95))

    fee = wb['计费规则']
    fee['A2'] = str(fee['A2'].value).replace('E7 采购税率、E8 自购水果采购单价只用于公司自购自销的成本核算。', 'E8 自购水果采购单价只用于公司自购自销的成本核算（含税金额，不拆税；E7 税率不参与计算）。')
    fee['C7'] = '备查，不参与计算（成本按含税金额）'; fee['D7'] = '可以不填'                    # 她 2026-12-25 说的：账套一律用含税金额
    fee.data_validations.dataValidation = []
    set_dv(fee, [('B', '=客户表')], 11, 79)
    fee['A2'] = str(fee['A2'].value).replace('《03 财务账套》的【原料入库计价】表', '《05》的【原料入库计价】表')
    fee['D8'] = str(fee['D8'].value).replace('《03 财务账套》的【原料入库计价】表', '《05》的【原料入库计价】表')
    # first month of the finance interfaces (02 and 03 follow it)
    fee.column_dimensions['G'].width = 3; fee.column_dimensions['H'].width = 16; fee.column_dimensions['I'].width = 46
    for a, v, like in (('H3', '账套起始年月', 'E3'), ('H4', dt.datetime(2026, 8, 1), 'E4'), ('I3', '说明', 'F3'), ('I4', '填那个月的 1 日。《02》《03》从这个月起连续排 36 个月，满了再往后改。', 'F4')):
        fee[a] = v; fee[a]._style = copy.copy(fee[like]._style)
    fee['H4'].number_format = 'yyyy"年"m"月"'
    reset_view(fee, 'A4')

    # ---- stock-take entry
    p = wb.create_sheet('实盘录入')
    heads = [('序号', 6), ('盘点日期', 12), ('类别', 13), ('货主\n（水果才填）', 15), ('品种 / 物料名称 / 筐型', 24), ('等级\n（水果才填）', 14), ('实盘数量', 12), ('备注', 28)]
    hs = wb['其他代存明细']
    p['A1'] = '实 盘 录 入（盘点后把实际数量填在这里，《02》自动跟账面比，算盘盈盘亏）'
    p['A1']._style = copy.copy(hs['A1']._style)
    p['A2'] = '★ 名称要跟《02》盘点表上的一致，从下拉选最稳。同一天盘的填同一个日期；《02》默认取最近一次盘点日期的数。' + NOTE2
    p['A2']._style = copy.copy(hs['A2']._style)
    p['A2'].alignment = Alignment(wrap_text=True, vertical='center')
    p.row_dimensions[1].height = hs.row_dimensions[1].height
    p.row_dimensions[2].height = 34; p.row_dimensions[3].height = 33.75
    p.merge_cells('A1:H1'); p.merge_cells('A2:H2')
    src = {1: 'A', 2: 'B', 3: 'D', 4: 'G', 5: 'E', 6: 'F', 7: 'H', 8: 'N'}
    for i, (h, w) in enumerate(heads, 1):
        c = p.cell(3, i, h); c._style = copy.copy(hs[f'{src[i]}3']._style)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        p.column_dimensions[CL(i)].width = w
        for r in range(4, 304):
            x = p.cell(r, i); x._style = copy.copy(hs[f'{src[i]}100']._style)
            if i == 1:
                x.value = f'=IF($G{r}="","",ROW()-3)'
        x = p.cell(304, i); x.fill = PatternFill('solid', fgColor='FFD9D9D9'); x.font = Font(size=9, color='FF595959')
    p['A304'] = '▲ 到底了：复制上面任意一行空白行，整行「插入复制的单元格」到这一行上方，就能继续录。这一行请保留。'
    d = [('C', '"水果,包装物料,筐子托盘"'), ('D', '=客户表'), ('F', '=等级表')]
    set_dv(p, d, 4, 303)
    k = DataValidation(type='list', formula1='=IF($C4="水果",品种表,IF($C4="包装物料",物料种类表,筐子类型表))', allow_blank=True, showErrorMessage=False)
    k.add('E4:E303'); p.add_data_validation(k)
    p.freeze_panes = 'A4'; p.sheet_view.showGridLines = False
    p.sheet_properties.tabColor = 'FF548235'

    # ---- home
    for n in list(wb.sheetnames):
        if n not in list(ROWS) + ['基础资料_新', '计费规则', '实盘录入']:
            del wb[n]
    base.title = '基础资料'
    h = wb.create_sheet('主页', 0)
    h.sheet_view.showGridLines = False
    cols = [6, 27, 40, 11, 17, 12, 12, 13, 38]
    for i, w in enumerate(cols, 1):
        h.column_dimensions[CL(i)].width = w

    def put(r, vals, style, height=None, colors=None):
        for i, v in enumerate(vals, 1):
            c = h.cell(r, i, v); c._style = copy.copy(st[style])
            if style in ('body', 'head'):
                c.alignment = Alignment(horizontal='left' if (style == 'body' and i in (2, 3, 9)) else 'center', vertical='center', wrap_text=True)
        if height:
            h.row_dimensions[r].height = height
    put(1, ['01　业 务 录 入 表（只录入，不做汇总）'] + [None] * 8, 'title', 34)
    put(2, ['日常只在这本里录。录完保存、关掉，再打开《02_业务查询表》看库存和汇总，《03》《04》也从《02》取数。点蓝色表名或「去录入」直接跳转。'] + [None] * 8, 'note', 24)
    h.merge_cells('A1:I1'); h.merge_cells('A2:I2')
    put(4, ['一、录入表'] + [None] * 8, 'sec', 22); h.merge_cells('A4:I4')
    put(5, ['序号', '表名', '录什么', '已录行数', '接着录', '已铺公式\n（行）', '剩余空行', '《02》取数\n上限（行）', '提醒'], 'head', 32)
    blue = Font(name=h['A5'].font.name, size=10.5, color='FF0563C1', underline='single')
    names = list(ROWS)
    for i, n in enumerate(names):
        r = 6 + i
        qn = q(n); e = 3 + ROWS[n] + 1
        rng = f'{qn}!$A$3:$A${e}'
        put(r, [i + 1, f'=HYPERLINK("#{qn}!A1","{n}")', USE[n], f'=COUNT({rng})',
                f'=HYPERLINK("#{qn}!B"&(MAX({rng})+4),"第 "&(MAX({rng})+4)&" 行 →")', f'=ROWS({rng})-2', f'=F{r}-MAX({rng})', CAP[n],
                f'=IF(D{r}=0,"还没录",IF(MAX({rng})>=H{r},"★ 已到《02》上限，后面的行取不到，先扩容《02》",IF(MAX({rng})>=H{r}*0.9,"快到《02》上限，还能取 "&(H{r}-MAX({rng}))&" 行，扩容见使用说明",'
                f'IF(G{r}<=50,"空行快用完：复制空白行往下扩","正常"))))'], 'body', 21)
        h.cell(r, 2).font = blue; h.cell(r, 5).font = blue
        for c in (4, 6, 7, 8):
            h.cell(r, c).number_format = '#,##0'
    put(15, ['二、基础资料和设置'] + [None] * 8, 'sec', 22); h.merge_cells('A15:I15')
    put(16, ['序号', '表名', '内容', '项数', None, None, None, None, '提醒'], 'head', 22)
    misc = [('基础资料', '客户、品种、等级、筐型、物料、供应商等全部下拉选项', '=MAX(COUNTA(基础资料!$B$4:$B$203),COUNTA(基础资料!$C$4:$C$203),COUNTA(基础资料!$D$4:$D$203),COUNTA(基础资料!$Q$4:$Q$203),COUNTA(基础资料!$Y$4:$Y$203))',
             '=IF(D17>=190,"有一列快满 200 项了","正常（每列最多 200 项）")'),
            ('计费规则', '仓储费、周转费、装卸费的通用单价', '=COUNT(计费规则!$E$4:$E$6)', '=IF(D18=0,"三项服务费单价都没填，《02》《03》的服务费收入为 0","正常")'),
            ('实盘录入', '盘点后填实际数量，《02》自动算盘盈盘亏', '=COUNT(实盘录入!$A$3:$A$304)', '不盘点可以不填'),
            ('使用说明', '每张表的预留行数、上限、扩展方法、注意事项', None, None)]
    for i, (n, u, f, t) in enumerate(misc):
        r = 17 + i
        put(r, [i + 1, f'=HYPERLINK("#{q(n)}!A1","{n}")', u, f, None, None, None, None, t], 'body', 21)
        h.cell(r, 2).font = blue
    red = DifferentialFmt()
    for rg in ('I6:I13', 'I17:I18'):
        a = rg.split(':')[0]
        h.conditional_formatting.add(rg, FormulaRule(formula=[f'OR(ISNUMBER(SEARCH("上限",{a})),ISNUMBER(SEARCH("快",{a})),ISNUMBER(SEARCH("没填",{a})))'], font=Font(color='FFC00000', bold=True)))
    h.freeze_panes = 'A4'
    h.sheet_properties.tabColor = 'FF1F4E79'

    s = help_sheet(wb, '01', st, 1)
    order = ['主页', '使用说明'] + names + ['实盘录入', '计费规则', '基础资料']
    wb._sheets = [wb[n] for n in order]
    wb.active = 0
    for ws in wb:
        ws.sheet_view.tabSelected = ws.title == '主页'
        if ws.title in ('主页', '使用说明', '基础资料', '实盘录入'):
            reset_view(ws)
    wb['主页'].sheet_view.tabSelected = True
    wb._external_links = []
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.calcMode = 'auto'
    wb.properties.creator = ''; wb.properties.lastModifiedBy = ''
    os.makedirs(OUT, exist_ok=True)
    wb.save(OUT + F01)
    print('01 saved', sum(1 for ws in wb for c in ws._cells.values() if isinstance(c.value, str) and c.value.startswith('=')), 'formulas')


def DifferentialFmt():
    return None


if __name__ == '__main__':
    main()
