"""02_业务查询表.xlsx : read only. Hidden 取_ sheets mirror the entry book cell by cell, every report calculates inside this book."""
import copy, re, sys, os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formula.translate import Translator
from openpyxl.worksheet.datavalidation import DataValidation
from xl import *
from b01 import CAP, ROWS, BASE, USE

MON = 36                        # months in the two finance interfaces
LEDGER = 4000                   # rows of 往来取数接口
IF1, IF2 = 7000, 4000           # rows the statement book 04 reads
IN, OU, PR, DC, ZZ, BZ, ZB, CG = ('原料入库明细', '原料出库明细', '成品出库明细', '其他代存明细', '周转筐出入库明细', '包装物料出入库明细', '客户自备加工筐明细', '次果筐+原料筐+托盘明细')
MN = {IN: '取_原料入库', OU: '取_原料出库', PR: '取_成品出库', DC: '取_其他代存', ZZ: '取_周转筐', BZ: '取_包装物料', ZB: '取_自备筐', CG: '取_次果筐'}
END = {k: 4 + CAP[k] for k in MN}          # guard row under the last data row, part of every range
WIDTH = {IN: 'Q', OU: 'X', PR: 'AK', DC: 'N', ZZ: 'X', BZ: 'R', ZB: 'L', CG: 'P'}
KEYC = {IN: 'F', OU: 'F', PR: 'G', DC: 'G', ZZ: 'D', BZ: 'E', ZB: 'E', CG: 'D'}


def R(sheet, col, col2=None):
    """whole data range of a mirror column"""
    return f'{q(MN[sheet])}!${col}$4:${col2 or col}${END[sheet]}'


def first(keyexpr, col, e, r):
    """1 on the first row a value shows up"""
    return f'IF({keyexpr}="",0,IF(MATCH({keyexpr},${col}$4:${col}${e},0)=ROW()-3,1,0))'


# ---------------------------------------------------------------- helper columns right of the mirrored data
# label, column, start number (row 3), formula of a row ({r} row, {p} row above, {e} guard row)
def helpers():
    e1, e2, e3 = END[IN], END[OU], END[PR]
    k1 = f'取_原料入库!$S$4:$S${e1}'; k2 = f'取_原料出库!$Z$4:$Z${e2}'
    b1 = f'取_原料入库!$W$4:$W${e1}'; b2 = f'取_原料出库!$AB$4:$AB${e2}'
    three = '=IF(${a}{r}="","",${a}{r}&"|"&${b}{r}&"|"&${c}{r})'
    return {
        IN: [('货主品种等级', 'S', None, '=IF($F{r}="","",$F{r}&"|"&$D{r}&"|"&$E{r})'),
             ('累计', 'T', '0', '=N(T{p})+IF(S{r}="",0,IF(MATCH(S{r},$S$4:$S${e},0)=ROW()-3,1,0))'),
             ('货主品种', 'U', None, '=IF($F{r}="","",$F{r}&"|"&$D{r})'),
             ('累计', 'V', '0', '=N(V{p})+IF(U{r}="",0,IF(MATCH(U{r},$U$4:$U${e},0)=ROW()-3,1,0))'),
             ('筐客户类型', 'W', None, '=IF(OR($L{r}="",$F{r}=""),"",$F{r}&"|"&$L{r})'),
             ('累计', 'X', '0', '=N(X{p})+IF(W{r}="",0,IF(MATCH(W{r},$W$4:$W${e},0)=ROW()-3,1,0))'),
             ('对账累计', 'Y', '0', '=N(Y{p})+IF($F{r}="",0,1)'),
             ('货主品种月份', 'Z', None, '=IF($F{r}="","",$U{r}&"|"&IF(N($B{r})=0,0,YEAR($B{r})*12+MONTH($B{r})))'),
             ('累计', 'AA', '0', '=N(AA{p})+IF(Z{r}="",0,IF(MATCH(Z{r},$Z$4:$Z${e},0)=ROW()-3,1,0))')],
        OU: [('货主品种等级', 'Z', None, '=IF($F{r}="","",$F{r}&"|"&$D{r}&"|"&$E{r})'),
             ('累计', 'AA', '=取_原料入库!$T$1', f'=N(AA{{p}})+IF(Z{{r}}="",0,IF(ISNUMBER(MATCH(Z{{r}},{k1},0)),0,IF(MATCH(Z{{r}},$Z$4:$Z${{e}},0)=ROW()-3,1,0)))'),
             ('筐客户类型', 'AB', None, '=IF(OR($L{r}="",$F{r}=""),"",$F{r}&"|"&$L{r})'),
             ('累计', 'AC', '=取_原料入库!$X$1', f'=N(AC{{p}})+IF(AB{{r}}="",0,IF(ISNUMBER(MATCH(AB{{r}},{b1},0)),0,IF(MATCH(AB{{r}},$AB$4:$AB${{e}},0)=ROW()-3,1,0)))'),
             ('对账累计', 'AD', '=取_原料入库!$Y$1', '=N(AD{p})+IF($F{r}="",0,1)'),
             ('公司购买累计', 'AE', '0', '=N(AE{p})+IF($F{r}="",0,IF($N{r}="公司购买",1,0))'),
             ('时段内购买累计', 'AF', '0', '=N(AF{p})+IF(AE{r}=N(AE{p}),0,IF(AND(N($B{r})>=果然鲜采购明细!$Q$1,N($B{r})<=果然鲜采购明细!$Q$2),1,0))'),
             ('估算出库重量', 'AG', None, '=IF($F{r}="","",N($H{r})*N(IFERROR(INDEX(库存结余!$I$4:$I$403,MATCH($Z{r},_水果清单!$K$4:$K$403,0)),0)))'),
             ('公司购买金额', 'AH', None, '=IF(AE{r}=N(AE{p}),0,N($V{r}))'),
             ('加工类估算重量', 'AI', None, '=IF($F{r}="",0,IF(OR($N{r}="出库加工",$N{r}="二次加工"),N($AG{r}),0))'),
             ('报损估算重量', 'AJ', None, '=IF($F{r}="",0,IF($N{r}="报损",N($AG{r}),0))'),
             ('购买付款状态', 'AK', None, '=IF(AE{r}=N(AE{p}),"",$W{r})'),
             ('购买方', 'AL', None, '=IF(AF{r}=N(AF{p}),"",$X{r})'),
             ('累计', 'AM', '=取_成品出库!$AX$1', f'=N(AM{{p}})+IF(AL{{r}}="",0,IF(ISNUMBER(MATCH(AL{{r}},取_成品出库!$AW$4:$AW${e3},0)),0,IF(MATCH(AL{{r}},$AL$4:$AL${{e}},0)=ROW()-3,1,0)))'),
             ('往来笔数', 'AN', '=取_成品出库!$AZ$1', '=N(AN{p})+IF(N($AH{r})=0,0,1)')],
        PR: [('货主品种等级', 'AM', None, '=IF($F{r}="","",$F{r}&"|"&$D{r}&"|"&$E{r})'),
             ('累计', 'AN', '=取_原料出库!$AA$1', f'=N(AN{{p}})+IF(AM{{r}}="",0,IF(OR(ISNUMBER(MATCH(AM{{r}},{k1},0)),ISNUMBER(MATCH(AM{{r}},{k2},0))),0,IF(MATCH(AM{{r}},$AM$4:$AM${{e}},0)=ROW()-3,1,0)))'),
             ('货主品种', 'AO', None, '=IF($F{r}="","",$F{r}&"|"&$D{r})'),
             ('累计', 'AP', '0', '=N(AP{p})+IF(AO{r}="",0,IF(MATCH(AO{r},$AO$4:$AO${e},0)=ROW()-3,1,0))'),
             ('筐客户类型', 'AQ', None, '=IF(OR($O{r}="",$G{r}=""),"",$G{r}&"|"&$O{r})'),
             ('累计', 'AR', '=取_原料出库!$AC$1', f'=N(AR{{p}})+IF(AQ{{r}}="",0,IF(OR(ISNUMBER(MATCH(AQ{{r}},{b1},0)),ISNUMBER(MATCH(AQ{{r}},{b2},0))),0,IF(MATCH(AQ{{r}},$AQ$4:$AQ${{e}},0)=ROW()-3,1,0)))'),
             ('对账累计', 'AS', '=取_原料出库!$AD$1', '=N(AS{p})+IF($G{r}="",0,1)'),
             ('果然鲜销售累计', 'AT', '0', '=N(AT{p})+IF($B{r}="",0,IF(AND(OR(LEFT(TRIM($I{r}),3)="果然鲜",N($Y{r})<>0,N($AB{r})<>0),$B{r}>=果然鲜销售明细!$X$1,$B{r}<=果然鲜销售明细!$X$2),1,0))'),
             ('果然鲜采购累计', 'AU', '0', '=N(AU{p})+IF($B{r}="",0,IF(AND(OR(N($T{r})<>0,N($V{r})<>0),$B{r}>=果然鲜采购明细!$Q$1,$B{r}<=果然鲜采购明细!$Q$2),1,0))'),
             ('购买方', 'AW', None, '=IF(AND(AT{r}=N(AT{p}),AU{r}=N(AU{p})),"",IF($H{r}<>"",$H{r},$G{r}))'),
             ('累计', 'AX', '0', '=N(AX{p})+IF(AW{r}="",0,IF(MATCH(AW{r},$AW$4:$AW${e},0)=ROW()-3,1,0))'),
             ('往来销售笔数', 'AY', '=取_次果筐!$U$1', '=N(AY{p})+IF(OR(N($Y{r})=0,N($AI{r})=0),0,1)'),
             ('往来采购笔数', 'AZ', '=取_成品出库!$AY$1', '=N(AZ{p})+IF(OR(N($T{r})=0,N($AJ{r})=0),0,1)')],
        DC: [('客户品种等级', 'P', None, '=IF($G{r}="","",$G{r}&"|"&$E{r}&"|"&$F{r})'),
             ('累计', 'Q', '0', '=N(Q{p})+IF(P{r}="",0,IF(MATCH(P{r},$P$4:$P${e},0)=ROW()-3,1,0))'),
             ('对账累计', 'R', '=取_成品出库!$AS$1', '=N(R{p})+IF($G{r}="",0,1)')],
        ZZ: [('筐型累计', 'Z', '0', '=N(Z{p})+IF($D{r}="",0,IF(MATCH($D{r},$D$4:$D${e},0)=ROW()-3,1,0))'),
             ('对方累计', 'AA', '0', '=N(AA{p})+IF($C{r}="",0,IF(MATCH($C{r},$C$4:$C${e},0)=ROW()-3,1,0))'),
             ('采购供应商', 'AB', None, '=IF($F{r}="采购入库",$C{r},"")'),
             ('累计', 'AC', '0', '=N(AC{p})+IF(AB{r}="",0,IF(MATCH(AB{r},$AB$4:$AB${e},0)=ROW()-3,1,0))'),
             ('对账累计', 'AD', '=取_包装物料!$AJ$1', '=N(AD{p})+IF($C{r}="",0,1)'),
             ('往来数量', 'AE', None, '=IF($F{r}="采购入库",N($H{r}),IF($F{r}="采购退货",-N($H{r}),IF($F{r}="销售出库",N($K{r}),IF($F{r}="销售退回",-N($I{r}),0))))'),
             ('往来笔数', 'AF', '=取_包装物料!$AL$1', '=N(AF{p})+IF(ROUND($AE{r}*N($P{r}),2)=0,0,1)'),
             ('装筐费笔数', 'AG', '=取_原料出库!$AN$1', '=N(AG{p})+IF(N($O{r})>0,1,0)')],
        BZ: [('物料累计', 'T', '0', '=N(T{p})+IF($E{r}="",0,IF(MATCH($E{r},$E$4:$E${e},0)=ROW()-3,1,0))'),
             ('对方累计', 'U', '0', '=N(U{p})+IF($D{r}="",0,IF(MATCH($D{r},$D$4:$D${e},0)=ROW()-3,1,0))'),
             ('销售类', 'V', None, '=IF(OR($H{r}="领用出库",$H{r}="销售出库",$H{r}="退回入库"),1,0)'),
             ('物料类别', 'W', None, f'=IF($E{{r}}="","",IF(COUNTIF(发泡网销售汇总!$C$12:$E$12,$E{{r}})>0,"发泡网",IF(OR(COUNTIF(取_基础资料!$R$4:$R$203,$E{{r}})>0,COUNTIF(取_基础资料!$S$4:$S$203,$E{{r}})>0,RIGHT($E{{r}},1)="筐"),"筐","其他")))'),
             ('领用+销售出库数', 'X', None, '=IF(OR($H{r}="领用出库",$H{r}="销售出库"),N($J{r}),0)'),
             ('退回入库数', 'Y', None, '=IF($H{r}="退回入库",N($K{r}),0)'),
             ('销售金额', 'Z', None, '=IF($V{r}=1,N($N{r}),0)'),
             ('其中已收讫', 'AA', None, '=IF(AND($V{r}=1,$P{r}="已收讫"),N($N{r}),0)'),
             ('领用客户', 'AB', None, '=IF($V{r}=1,$D{r},"")'),
             ('累计', 'AC', '0', '=N(AC{p})+IF(AB{r}="",0,IF(MATCH(AB{r},$AB$4:$AB${e},0)=ROW()-3,1,0))'),
             ('发泡网客户', 'AD', None, '=IF(AND($V{r}=1,$W{r}="发泡网"),$D{r},"")'),
             ('累计', 'AE', '0', '=N(AE{p})+IF(AD{r}="",0,IF(MATCH(AD{r},$AD$4:$AD${e},0)=ROW()-3,1,0))'),
             ('其他物料客户', 'AF', None, '=IF(AND($V{r}=1,$W{r}="其他"),$D{r},"")'),
             ('累计', 'AG', '0', '=N(AG{p})+IF(AF{r}="",0,IF(MATCH(AF{r},$AF$4:$AF${e},0)=ROW()-3,1,0))'),
             ('采购供应商', 'AH', None, '=IF($H{r}="采购入库",$D{r},"")'),
             ('累计', 'AI', '0', '=N(AI{p})+IF(AH{r}="",0,IF(MATCH(AH{r},$AH$4:$AH${e},0)=ROW()-3,1,0))'),
             ('对账累计', 'AJ', '0', '=N(AJ{p})+IF($D{r}="",0,1)'),
             ('往来数量', 'AK', None, '=IF($H{r}="采购入库",N($I{r}),IF($H{r}="采购退货",-N($K{r}),IF(OR($H{r}="销售出库",$H{r}="领用出库",$H{r}="退回入库",$H{r}="销售退回"),N($J{r})-N($K{r}),0)))'),
             ('往来笔数', 'AL', '0', '=N(AL{p})+IF(ROUND($AK{r}*N($M{r}),2)=0,0,1)')],
        ZB: [('筐型累计', 'N', '0', '=N(N{p})+IF($C{r}="",0,IF(MATCH($C{r},$C$4:$C${e},0)=ROW()-3,1,0))'),
             ('客户累计', 'O', '0', '=N(O{p})+IF($E{r}="",0,IF(MATCH($E{r},$E$4:$E${e},0)=ROW()-3,1,0))'),
             ('对账累计', 'P', '=取_周转筐!$AD$1', '=N(P{p})+IF($E{r}="",0,1)')],
        CG: [('筐型累计', 'R', '0', '=N(R{p})+IF($D{r}="",0,IF(MATCH($D{r},$D$4:$D${e},0)=ROW()-3,1,0))'),
             ('客户累计', 'S', '0', '=N(S{p})+IF($C{r}="",0,IF(MATCH($C{r},$C$4:$C${e},0)=ROW()-3,1,0))'),
             ('对账累计', 'T', '=取_自备筐!$P$1', '=N(T{p})+IF($C{r}="",0,1)'),
             ('往来笔数', 'U', '=取_周转筐!$AF$1', '=N(U{p})+IF(N($L{r})=0,0,1)')],
    }


H = helpers()

# ---------------------------------------------------------------- where the old engine columns went
E1 = {'CB': (PR, 'AT'), 'CK': (PR, 'AU'), 'CQ': (OU, 'AE'), 'CS': (OU, 'AF'), 'CT': (OU, 'AG'), 'CX': (OU, 'AH'), 'CZ': (OU, 'AI'), 'DA': (OU, 'AJ'),
      'CY': (OU, 'AK'), 'CU': (OU, 'B'), 'CV': (OU, 'F'), 'CW': (OU, 'D')}
E2 = {'CZ': (BZ, 'W'), 'DA': (BZ, 'X'), 'DB': (BZ, 'Y'), 'DC': (BZ, 'Z'), 'DD': (BZ, 'AA')}
B1 = {old: new for new, bk, old, _ in BASE if bk == '01'}
B2 = {old: new for new, bk, old, _ in BASE if bk == '02'}
B2['D'] = 'C'
N1 = {'实盘库存盘点': '水果实盘盘点', '收入结算汇总': '水果收入结算汇总', '财务取数接口': '水果财务取数接口', '对账明细接口': '水果对账明细接口', '字段对照': '水果字段对照'}
N2 = {'实盘库存盘点': '物料实盘盘点', '收入结算汇总': '物料收入结算汇总', '财务取数接口': '物料财务取数接口', '对账明细接口': '物料对账明细接口', '字段对照': '物料字段对照'}
bad = []


def fold(f):
    """INDEX on a mirror already gives "" for an empty cell"""
    f = re.sub(r'IF\((INDEX\([^()]*\))=0,"",\1\)', r'\1', f)
    f = re.sub(r'(?<!N\()(INDEX\(取_[^()]*\))(=|<>)0(?![.\d])', r'\1\2""', f)
    return f


def m1(f):
    def fn(ext, sh, c1, r1, c2, r2, d):
        if sh in MN:
            if not c2:
                bad.append((sh, c1, r1)); return None
            return f'{q(MN[sh])}!${c1}$4:${c2}${END[sh]}'
        if sh == '_自动清单':
            if c2 and c1 in E1:
                s, c = E1[c1]; return R(s, c)
            if c2 and c1 == 'S':
                return R(IN, 'U')
            return ref('_水果清单', c1, r1, c2, r2, d)
        if sh == '基础资料':
            return ref('取_基础资料', B1[c1], r1, B1[c2] if c2 else None, r2, d)
        if sh == '计费规则':
            return ref('取_计费规则', c1, r1, c2, r2, d)
        if sh in N1:
            return ref(N1[sh], c1, r1, c2, r2, d)
        return None
    return fold(refs(f, fn))


def m2(f):
    def fn(ext, sh, c1, r1, c2, r2, d):
        if sh in MN:
            if not c2:
                bad.append((sh, c1, r1)); return None
            return f'{q(MN[sh])}!${c1}$4:${c2}${END[sh]}'
        if sh == '_自动清单':
            if c2 and c1 in E2:
                s, c = E2[c1]; return R(s, c)
            return ref('_物料清单', c1, r1, c2, r2, d)
        if sh == '基础资料':
            return ref('取_基础资料', B2[c1], r1, B2[c2] if c2 else None, 203 if r2 == 103 else r2, d)
        if sh == '对接源_01水果筐数':
            return ref('取_水果筐数', c1, r1, c2, r2, d)
        if sh in N2:
            return ref(N2[sh], c1, r1, c2, r2, d)
        return None
    return fold(refs(f, fn))


def remap(ws, f):
    for c in ws._cells.values():
        v = getattr(c, 'value', None)
        if isinstance(v, str) and v.startswith('='):
            c._value = f(v)
    new = ConditionalFormattingList()
    for cf in ws.conditional_formatting:
        for rule in cf.rules:
            rule.formula = [f(x) for x in (rule.formula or [])]
            new.add(str(cf.sqref), rule)
    ws.conditional_formatting = new


def new_sheet(wb, title, hidden=True):
    ws = wb.create_sheet(title)
    if hidden:
        ws.sheet_state = 'hidden'
    ws.sheet_view.showGridLines = True
    return ws


def label(ws, cells, st):
    for a, v in cells.items():
        ws[a] = v
        ws[a].font = Font(bold=True, size=9)
        ws[a].fill = PatternFill('solid', fgColor='FFDDEBF7')


GREY = PatternFill('solid', fgColor='FFD9D9D9')


def mirrors(wb, used):
    """used: {sheet: set of letters really read by a report}"""
    heads = load_old('01'), load_old('02')
    for n, mn in MN.items():
        src = heads[0][n] if n in heads[0].sheetnames else heads[1][n]
        ws = new_sheet(wb, mn)
        e = END[n]
        qn = "'[1]" + n + "'" if '+' in n else '[1]' + n
        cols = [c for c in (CL(i) for i in range(1, CI(WIDTH[n]) + 1)) if c in used[n]]
        ws['A1'] = '本表逐格引用《01》，自动更新，请勿改动。加行：在最下面灰色行上方插入行，再把上一行整行往下拖。'
        for c in cols:
            ws[f'{c}3'] = str(src[f'{c}3'].value or '').replace('\n', '')
            for r in range(4, e):
                a = f'{qn}!{c}{r}'
                if c == 'B':
                    ws[f'{c}{r}'] = f'=IF(ISNUMBER({a}),{a},IFERROR(DATEVALUE(SUBSTITUTE({a},".","-")),""))'
                    ws[f'{c}{r}'].number_format = 'yyyy-mm-dd'
                else:
                    ws[f'{c}{r}'] = f'=IF({a}=0,"",{a})'
        for lab, c, start, f in H[n]:
            ws[f'{c}2'] = lab
            if start is not None:
                ws[f'{c}3'] = start if start.startswith('=') else int(start)
                ws[f'{c}1'] = f'=MAX({c}$3:{c}${e})'
            for r in range(4, e):
                ws[f'{c}{r}'] = f.format(r=r, p=r - 1, e=e)
        ws['BA2'] = '有内容的行'; ws['BA3'] = 0
        ws['BA1'] = f'=MIN(ROWS(BA$4:BA${e}),MAX(1,MAX(BA$3:BA${e})-2))'
        five = '&'.join(f'${c}{{r}}' for c in cols if 2 <= CI(c) <= 6)
        for r in range(4, e):
            ws[f'BA{r}'] = f'=IF({five}="",0,ROW())'.format(r=r)
        for i in range(1, CI(H[n][-1][1]) + 1):
            ws.cell(e, i).fill = GREY
        ws.cell(e, 1).value = '▲ 加行请插在这一行上方'
        ws.freeze_panes = 'A4'
    # base lists, fee rules, stock-take
    b = new_sheet(wb, '取_基础资料')
    b['A1'] = '本表逐格引用《01》基础资料，请勿改动。'
    for new, _, _, _ in BASE:
        for r in range(3, 204):
            b[f'{new}{r}'] = f'=IF([1]基础资料!{new}{r}=0,"",[1]基础资料!{new}{r})'
    g = new_sheet(wb, '取_计费规则')
    for c in 'BCDEF':
        for r in range(3, 212):
            g[f'{c}{r}'] = f'=IF([1]计费规则!{c}{r}=0,"",[1]计费规则!{c}{r})'
    p = new_sheet(wb, '取_实盘录入')
    p['A1'] = '本表逐格引用《01》实盘录入，请勿改动。'
    for i, t in enumerate('序号 盘点日期 类别 货主 品名 等级 实盘数量 备注 对照键'.split(), 1):
        p.cell(3, i, t)
    for r in range(4, 1004):
        for c in 'ACDEFGH':
            p[f'{c}{r}'] = f'=[1]实盘录入!{c}{r}' if c == 'G' else f'=IF([1]实盘录入!{c}{r}=0,"",[1]实盘录入!{c}{r})'
        p[f'G{r}'] = f'=IF(ISNUMBER([1]实盘录入!A{r}),[1]实盘录入!G{r},"")'
        p[f'B{r}'] = f'=IF(ISNUMBER([1]实盘录入!B{r}),[1]实盘录入!B{r},"")'
        p[f'B{r}'].number_format = 'yyyy-mm-dd'
        p[f'I{r}'] = f'=IF($A{r}="","",IF($C{r}="水果",$C{r}&"|"&$D{r}&"|"&$E{r}&"|"&$F{r},$C{r}&"|"&$E{r}))'
    for i in range(1, 10):
        p.cell(1004, i).fill = GREY


def pick(k, parts):
    """value of the k-th item: parts = [(total cell, sheet, cum col, value col)], in order"""
    out = '""'
    for tot, s, cum, val in reversed(parts):
        v = f'INDEX({R(s, val)},MATCH({k},{R(s, cum)},0))'
        out = v if out == '""' else f'IF({k}<={tot},{v},{out})'
    return out


def engine(wb):
    """compact lists, same cells as in the former hidden engines"""
    a = new_sheet(wb, '_水果清单')
    b = new_sheet(wb, '_物料清单')
    for w in (a, b):
        w['A2'] = '本表由公式自动维护，供各汇总表取数，请勿改动。'
    k = 'ROW()-3'
    t1, t2, t3 = '取_原料入库!$T$1', '取_原料出库!$AA$1', '取_成品出库!$AN$1'
    f1, f2, f3 = '取_原料入库!$X$1', '取_原料出库!$AC$1', '取_成品出库!$AR$1'

    def col(ws, c, head, n, f, top=None, r0=4):
        ws[f'{c}3'] = head
        if top:
            ws[f'{c}1'] = top
        for r in range(r0, r0 + n):
            ws[f'{c}{r}'] = f.replace('{r}', str(r)).replace('{p}', str(r - 1))
    # client | product | grade
    col(a, 'I', '来源', 400, f'=IF({k}>$A$1,"",IF({k}<={t1},1,IF({k}<={t2},2,3)))')
    a['A1'] = f'={t3}'
    a['A3'] = '货主品种等级'
    col(a, 'J', '位置', 400, f'=IF($I{{r}}="","",IF($I{{r}}=1,MATCH({k},{R(IN,"T")},0),IF($I{{r}}=2,MATCH({k},{R(OU,"AA")},0),MATCH({k},{R(PR,"AN")},0))))')
    for c, h, x in (('K', '货主品种等级', ('S', 'Z', 'AM')), ('L', '货主', 'FFF'), ('M', '品种', 'DDD'), ('N', '等级', 'EEE'), ('Q', '单位', 'IIK')):
        col(a, c, h, 400, f'=IF($I{{r}}="","",IF($I{{r}}=1,INDEX({R(IN,x[0])},$J{{r}}),IF($I{{r}}=2,INDEX({R(OU,x[1])},$J{{r}}),INDEX({R(PR,x[2])},$J{{r}}))))')
    col(a, 'P', '货权', 400, f'=IF($I{{r}}="","",IF($I{{r}}=1,INDEX({R(IN,"G")},$J{{r}}),IF($I{{r}}=2,INDEX({R(OU,"G")},$J{{r}}),"")))')
    # client | product of the arrivals / of the shipments
    col(a, 'X', '位置', 300, f'=IF({k}>$S$1,"",MATCH({k},{R(IN,"V")},0))'); a['S1'] = '=取_原料入库!$V$1'
    for c, h, x in (('Y', '入库货主品种', 'U'), ('Z', '货主', 'F'), ('AA', '品种', 'D')):
        col(a, c, h, 300, f'=IF($X{{r}}="","",INDEX({R(IN,x)},$X{{r}}))')
    col(a, 'AH', '位置', 300, f'=IF({k}>$AC$1,"",MATCH({k},{R(PR,"AP")},0))'); a['AC1'] = '=取_成品出库!$AP$1'
    for c, h, x in (('AI', '成品货主品种', 'AO'), ('AJ', '货主', 'F'), ('AK', '品种', 'D')):
        col(a, c, h, 300, f'=IF($AH{{r}}="","",INDEX({R(PR,x)},$AH{{r}}))')
    col(a, 'AT', '位置', 200, f'=IF({k}>$AM$1,"",MATCH({k},{R(DC,"Q")},0))'); a['AM1'] = '=取_其他代存!$Q$1'
    for c, h, x in (('AU', '代存键', 'P'), ('AV', '客户', 'G'), ('AW', '品种', 'E'), ('AX', '等级', 'F'), ('AY', '单位', 'I')):
        col(a, c, h, 200, f'=IF($AT{{r}}="","",INDEX({R(DC,x)},$AT{{r}}))')
    # client | basket type
    a['BA1'] = f'={f3}'
    col(a, 'BE', '来源', 300, f'=IF({k}>$BA$1,"",IF({k}<={f1},1,IF({k}<={f2},2,3)))')
    col(a, 'BF', '位置', 300, f'=IF($BE{{r}}="","",IF($BE{{r}}=1,MATCH({k},{R(IN,"X")},0),IF($BE{{r}}=2,MATCH({k},{R(OU,"AC")},0),MATCH({k},{R(PR,"AR")},0))))')
    for c, h, x in (('BH', '客户', ('F', 'F', 'G')), ('BI', '筐型', ('L', 'L', 'O'))):
        col(a, c, h, 300, f'=IF($BE{{r}}="","",IF($BE{{r}}=1,INDEX({R(IN,x[0])},$BF{{r}}),IF($BE{{r}}=2,INDEX({R(OU,x[1])},$BF{{r}}),INDEX({R(PR,x[2])},$BF{{r}}))))')
    # all partners
    a['BK3'] = '往来单位'; a['BK1'] = '=MAX($BM$4:$BM$1203)'
    for r in range(4, 1204):
        s = f'$L{r}' if r < 404 else f'$AJ{r-400}' if r < 704 else f'$BH{r-700}' if r < 1004 else f'$AV{r-1000}'
        a[f'BK{r}'] = f'={s}'
    col(a, 'BL', '首次', 1200, '=IF(BK{r}="",0,IF(MATCH(BK{r},$BK$4:$BK$1203,0)=ROW()-3,1,0))')
    col(a, 'BM', '累计', 1200, '=N(BM{p})+BL{r}')
    col(a, 'BN', '位置', 250, f'=IF({k}>$BK$1,"",MATCH({k},$BM$4:$BM$1203,0))')
    col(a, 'BO', '往来单位', 250, '=IF($BN{r}="","",INDEX($BK$4:$BK$1203,$BN{r}))')
    a['BQ1'] = '=IF(MAX($BR$4:$BR$203)=0,"筐",INDEX($BQ$4:$BQ$203,MATCH(MAX($BR$4:$BR$203),$BR$4:$BR$203,0)))'
    a['BR1'] = '=IF(MAX($BS$4:$BS$203)=0,"箱",INDEX($BQ$4:$BQ$203,MATCH(MAX($BS$4:$BS$203),$BS$4:$BS$203,0)))'
    col(a, 'BQ', '单位', 200, '=取_基础资料!$G{r}')
    col(a, 'BR', '入库次数', 200, f'=IF(BQ{{r}}="",0,COUNTIF({R(IN,"I")},BQ{{r}}))')
    col(a, 'BS', '成品次数', 200, f'=IF(BQ{{r}}="",0,COUNTIF({R(PR,"K")},BQ{{r}}))')
    a['BX1'] = '=取_其他代存!$R$1'; a['BX3'] = '对账笔数'
    a['CA1'] = '=取_成品出库!$AT$1'; a['CA3'] = '果然鲜销售笔数'
    a['CJ1'] = '=取_成品出库!$AU$1'; a['CJ3'] = '成品采购笔数'
    a['CP1'] = '=取_原料出库!$AE$1'; a['CP3'] = '公司购买笔数'
    a['CR1'] = '=取_原料出库!$AF$1'; a['CR3'] = '时段内公司购买笔数'
    a['CD1'] = '=取_原料出库!$AM$1'; a['CD3'] = '购买方数'
    col(a, 'CH', '购买方', 120, f'=IF({k}>$CD$1,"",IF({k}<=取_成品出库!$AX$1,INDEX({R(PR,"AW")},MATCH({k},{R(PR,"AX")},0)),INDEX({R(OU,"AL")},MATCH({k},{R(OU,"AM")},0))))')

    # ---- materials
    def compact(c, head, n, tot, s, cum, val):
        col(b, c, head, n, f'=IF({k}>N({tot}),"",INDEX({R(s,val)},MATCH({k},{R(s,cum)},0)))')
    b['A1'] = '=取_包装物料!$T$1'; b['A3'] = '物料种数'
    for c, h, x in (('G', '物料种类', 'E'), ('H', '规格', 'F'), ('I', '单位', 'G')):
        compact(c, h, 60, '$A$1', BZ, 'T', x)
    b['K1'] = '=取_包装物料!$U$1'; compact('O', '物料对方', 200, '$K$1', BZ, 'U', 'D')
    b['Q1'] = '=取_周转筐!$Z$1'; compact('U', '周转筐类型', 40, '$Q$1', ZZ, 'Z', 'D')
    b['W1'] = '=取_周转筐!$AA$1'; compact('AA', '周转筐对方', 200, '$W$1', ZZ, 'AA', 'C')
    b['AC1'] = '=取_自备筐!$N$1'; compact('AG', '自备筐类型', 40, '$AC$1', ZB, 'N', 'C')
    zc = R(ZB, 'E')
    col(b, 'AI', '自备筐客户(01)', 300, '=IF(LEFT(取_水果筐数!$C{x},2)="自备",取_水果筐数!$B{x},"")')
    for r in range(4, 304):
        b[f'AI{r}'] = b[f'AI{r}'].value.replace('{x}', str(r + 1))
    b['AK3'] = '=取_自备筐!$O$1'
    b['AI1'] = '=MAX($AK$3:$AK$303)'
    for r in range(4, 304):
        b[f'AK{r}'] = f'=N(AK{r-1})+IF(AI{r}="",0,IF(ISNUMBER(MATCH(AI{r},{zc},0)),0,IF(MATCH(AI{r},$AI$4:$AI$303,0)=ROW()-3,1,0)))'
    col(b, 'AM', '自备筐客户', 200, f'=IF({k}>N($AI$1),"",IF({k}<=$AK$3,INDEX({zc},MATCH({k},{R(ZB,"O")},0)),INDEX($AI$4:$AI$303,MATCH({k},$AK$4:$AK$303,0))))')
    b['AO1'] = '=取_次果筐!$R$1'; compact('AS', '次果筐类型', 40, '$AO$1', CG, 'R', 'D')
    b['AU1'] = '=取_次果筐!$S$1'; compact('AY', '次果筐客户', 200, '$AU$1', CG, 'S', 'C')
    b['CP1'] = '=取_次果筐!$T$1'; b['CP3'] = '对账笔数'
    b['CS1'] = '=取_周转筐!$AC$1'; compact('CW', '采购供应商', 200, '$CS$1', ZZ, 'AC', 'AB')
    b['DF1'] = '=取_包装物料!$AC$1'; compact('DJ', '领用客户', 200, '$DF$1', BZ, 'AC', 'AB')
    b['DL1'] = '=取_包装物料!$AE$1'; compact('DP', '发泡网客户', 200, '$DL$1', BZ, 'AE', 'AD')
    b['DR1'] = '=取_包装物料!$AG$1'; compact('DV', '其他物料客户', 200, '$DR$1', BZ, 'AG', 'AF')
    b['DX1'] = '=取_包装物料!$AI$1'; compact('EB', '包装采购供应商', 200, '$DX$1', BZ, 'AI', 'AH')

    def distinct(kc, fc, cc, oc, head, rows, n):
        """rows: list of source cells; kc key, fc first flag, cc cumulative, oc compact"""
        last = 3 + len(rows)
        b[f'{kc}3'] = head; b[f'{oc}3'] = head + '(紧凑)'
        b[f'{kc}1'] = f'=MAX(${cc}$4:${cc}${last})'
        for i, s in enumerate(rows):
            r = 4 + i
            b[f'{kc}{r}'] = f'={s}'
            b[f'{fc}{r}'] = f'=IF({kc}{r}="",0,IF(MATCH({kc}{r},${kc}$4:${kc}${last},0)=ROW()-3,1,0))'
            b[f'{cc}{r}'] = f'=N({cc}{r-1})+{fc}{r}'
        for r in range(4, 4 + n):
            b[f'{oc}{r}'] = f'=IF({k}>N(${kc}$1),"",INDEX(${kc}$4:${kc}${last},MATCH({k},${cc}$4:${cc}${last},0)))'
    sp = lambda c, n, r0=4: [f'${c}{r}' for r in range(r0, r0 + n)]
    distinct('BA', 'BB', 'BC', 'BE', '01筐客户', [f'取_水果筐数!$B{r}' for r in range(5, 305)], 300)
    distinct('BG', 'BH', 'BI', 'BK', '01筐型', [f'取_水果筐数!$C{r}' for r in range(5, 305)], 60)
    distinct('BM', 'BN', 'BO', 'BQ', '全部筐型', sp('U', 40) + sp('AG', 40) + sp('AS', 40) + sp('BK', 60), 60)
    distinct('BS', 'BT', 'BU', 'BW', '往来单位', sp('O', 200) + sp('AA', 200) + sp('AM', 200) + sp('AY', 200) + sp('BE', 300), 250)
    distinct('BY', 'BZ', 'CA', 'CC', '筐子往来客户', sp('AA', 200) + sp('BE', 300) + sp('AY', 200), 250)
    distinct('CI', 'CJ', 'CK', 'CL', '客户或供应商', [f'取_基础资料!$C{r}' for r in range(4, 204)] + [f'取_基础资料!$E{r}' for r in range(4, 204)], 300)
    b['CE1'] = '=IF(MAX($CF$4:$CF$203)=0,"件",INDEX($CE$4:$CE$203,MATCH(MAX($CF$4:$CF$203),$CF$4:$CF$203,0)))'
    col(b, 'CE', '单位', 200, '=取_基础资料!$AA{r}')
    col(b, 'CF', '物料次数', 200, f'=IF(CE{{r}}="",0,COUNTIF({R(BZ,"G")},CE{{r}}))')
    oth = 'IF($G{r}="","",IF(COUNTIF(发泡网销售汇总!$C$12:$E$12,$G{r})>0,"",IF(OR(COUNTIF(取_基础资料!$R$4:$R$203,$G{r})>0,COUNTIF(取_基础资料!$S$4:$S$203,$G{r})>0,RIGHT($G{r},1)="筐"),"",$G{r})))'
    distinct('EG', 'EH', 'EI', 'EK', '其他物料', [oth.replace('{r}', str(r)) for r in range(4, 64)], 60)

    # ---- baskets that travelled with the fruit (all dates)
    s = new_sheet(wb, '取_水果筐数')
    s['A1'] = '水果进出带的筐数（全部日期），供筐子汇总表取数'
    for c, h in zip('ABCDEFGH', '序号 客户/货主 筐子类型 原料入库带回筐数 原料出库带走筐数 成品出库带走筐数 发出合计 收回合计'.split()):
        s[f'{c}4'] = h
    for r in range(5, 305):
        s[f'A{r}'] = f'=IF($B{r}="","",ROW()-4)'
        s[f'B{r}'] = f'=_水果清单!$BH{r-1}'
        s[f'C{r}'] = f'=_水果清单!$BI{r-1}'
        for c, (sh, v, cc, tc) in {'D': (IN, 'M', 'F', 'L'), 'E': (OU, 'M', 'F', 'L'), 'F': (PR, 'P', 'G', 'O')}.items():
            s[f'{c}{r}'] = f'=IF($B{r}="","",SUMIFS({R(sh,v)},{R(sh,cc)},$B{r},{R(sh,tc)},$C{r}))'
        s[f'G{r}'] = f'=IF($B{r}="","",N($E{r})+N($F{r}))'
        s[f'H{r}'] = f'=IF($B{r}="","",N($D{r}))'
    s['R1'] = '有效行数'; s['S1'] = '=COUNTIF($B$5:$B$304,"?*")'


# ---------------------------------------------------------------- interfaces for 04 and 03
def x(s, c, k='$Z{r}'):
    return f'INDEX({R(s,c)},{k})'


def nz(e):
    return f'IF(N({e})=0,"",N({e}))'


def iface1(ws):
    """水果对账明细接口: same columns as before, rows picked by source and position"""
    trim(ws, IF1 + 3)
    A, B, C, D = IN, OU, PR, DC
    buy = lambda v: f'IF({x(B,"N")}<>"公司购买","",{v})'
    spec = {'B': [x(A, 'B'), x(B, 'B'), x(C, 'B'), x(D, 'B')], 'C': [x(A, 'F'), x(B, 'F'), x(C, 'F'), x(D, 'G')],
            'D': ['"原料入库"', '"原料出库－"&' + x(B, 'N'), '"成品出库－"&' + x(C, 'I'), '"其他代存－"&' + x(D, 'D')],
            'E': [x(A, 'C'), x(B, 'C'), x(C, 'C'), x(D, 'C')], 'F': [x(A, 'D'), x(B, 'D'), x(C, 'D'), x(D, 'E')],
            'G': [x(A, 'E'), x(B, 'E'), x(C, 'E'), x(D, 'F')], 'H': [x(A, 'H'), x(B, 'H'), x(C, 'J'), x(D, 'H')],
            'I': [x(A, 'I'), x(B, 'I'), x(C, 'K'), x(D, 'I')],
            'J': [x(A, 'K'), f'IF(N({x(B,"K")})<>0,N({x(B,"K")}),IF(N({x(B,"AG")})=0,"",ROUND(N({x(B,"AG")}),2)))', x(C, 'M'), x(D, 'K')],
            'K': ['""', '""', x(C, 'AI'), '""'], 'L': ['""', '""', x(C, 'AD'), '""'],
            'M': [x(A, 'Q'), x(B, 'T'), x(C, 'AF'), x(D, 'N')], 'N': [x(A, 'L'), x(B, 'L'), x(C, 'O'), '""'],
            'O': ['""', nz(x(B, 'M')), nz(x(C, 'P')), '""'], 'Q': [nz(x(A, 'M')), '""', '""', '""'],
            'R': [x(A, 'N'), x(B, 'Q'), x(C, 'Q'), '""'], 'T': ['""', buy(x(B, 'F')), x(C, 'F'), '""'],
            'U': ['""', buy(nz(x(B, 'U'))), x(C, 'T'), '""'], 'V': ['""', buy(nz(x(B, 'AH'))), x(C, 'V'), '""'],
            'W': ['""', buy(x(B, 'W')), x(C, 'X'), '""'], 'X': ['""', buy(x(B, 'X')), f'IF({x(C,"H")}<>"",{x(C,"H")},{x(C,"G")})', '""'],
            'Y': ['""', '""', nz(x(C, 'Y')), '""'], 'AA': ['""', '""', nz(x(C, 'Z')), '""'], 'AB': ['""', '""', nz(x(C, 'AA')), '""'],
            'AC': ['""', '""', nz(x(C, 'U')), '""'], 'AD': ['""', '""', x(C, 'I'), '""'], 'AE': ['""', '""', nz(x(C, 'AB')), '""'],
            'AF': ['""', buy(nz(x(B, 'AH'))), nz(x(C, 'AJ')), '""']}
    k = 'ROW()-3'
    t = ['取_原料入库!$Y$1', '取_原料出库!$AD$1', '取_成品出库!$AS$1', '取_其他代存!$R$1']
    ws['Z3'] = '位置'; ws['AH3'] = '来源'
    for r in range(4, IF1 + 4):
        ws[f'A{r}'] = f'=IF($AH{r}="","",ROW()-3)'
        ws[f'AH{r}'] = f'=IF({k}>{t[3]},"",IF({k}<={t[0]},1,IF({k}<={t[1]},2,IF({k}<={t[2]},3,4))))'
        ws[f'Z{r}'] = (f'=IF($AH{r}="","",IF($AH{r}=1,MATCH({k},{R(A,"Y")},0),IF($AH{r}=2,MATCH({k},{R(B,"AD")},0),'
                       f'IF($AH{r}=3,MATCH({k},{R(C,"AS")},0),MATCH({k},{R(D,"R")},0)))))')
        for c, p in spec.items():
            ws[f'{c}{r}'] = choose(r, 'AH', p)
        ws[f'P{r}'] = None
        ws[f'S{r}'] = f'=IF($N{r}="","",IF(LEFT($N{r},2)="自备","自备筐","公司筐"))'
    ws['A2'] = f'=IF(N($P$1)>{IF1},"★★ 笔数已有 "&N($P$1)&"，超过《04》能读的 {IF1} 笔，后面的对账单里看不到，请扩容","★《04》按固定位置读这张表，请勿增删行列、改表名。已用 "&N($P$1)&" / {IF1} 笔。")'
    ws['P1'] = '=_水果清单!$BX$1'


def choose(r, src, parts):
    """IF chain over the source number; equal neighbours are merged"""
    parts = [p.replace('{r}', str(r)) for p in parts]
    out = parts[-1]
    for i in range(len(parts) - 2, -1, -1):
        if parts[i] == out and i == len(parts) - 2:
            continue
        out = f'IF(${src}{r}={i+1},{parts[i]},{out})'
    return f'=IF(${src}{r}="","",{out})'


def iface2(ws):
    trim(ws, IF2 + 3)
    A, B, C, D = BZ, ZZ, ZB, CG
    back = f'ISNUMBER(SEARCH("退",{x(D,"F")}))'
    e = '""'
    spec = {'B': [x(A, 'B'), x(B, 'B'), x(C, 'B'), x(D, 'B')], 'C': [x(A, 'D'), x(B, 'C'), x(C, 'E'), x(D, 'C')],
            'D': ['"包装物料－"&' + x(A, 'H'), '"周转筐－"&' + x(B, 'F'), '"客户自备筐－"&' + x(C, 'J'), '"次果筐/托盘－"&' + x(D, 'F')],
            'E': [x(A, 'C'), x(B, 'E'), x(C, 'D'), x(D, 'E')], 'F': [x(A, 'E'), x(B, 'D'), x(C, 'C'), x(D, 'D')], 'G': [x(A, 'F'), e, e, e],
            'H': [x(A, 'L'), f'N({x(B,"H")})+N({x(B,"I")})+N({x(B,"J")})+N({x(B,"K")})', f'N({x(C,"F")})+N({x(C,"G")})', x(D, 'G')],
            'I': [x(A, 'G'), '"个"', '"个"', '"个"'], 'K': [x(A, 'N'), x(B, 'Q'), e, f'N({x(D,"L")})'], 'L': [x(A, 'P'), x(B, 'R'), e, x(D, 'M')],
            'M': [x(A, 'R'), x(B, 'X'), x(C, 'L'), x(D, 'P')], 'N': [e, x(B, 'D'), x(C, 'C'), x(D, 'D')],
            'O': [e, nz(x(B, 'J')), nz(x(C, 'G')), f'IF({back},"",{nz(x(D,"G"))})'], 'P': [e, nz(x(B, 'I')), e, f'IF({back},{nz(x(D,"G"))},"")'],
            'Q': [e, nz(x(B, 'H')), nz(x(C, 'F')), e], 'R': [x(A, 'O'), x(B, 'M'), x(C, 'H'), x(D, 'H')]}
    k = 'ROW()-3'
    t = ['取_包装物料!$AJ$1', '取_周转筐!$AD$1', '取_自备筐!$P$1', '取_次果筐!$T$1']
    ws['Z3'] = '位置'; ws['AH3'] = '来源'
    for r in range(4, IF2 + 4):
        ws[f'A{r}'] = f'=IF($AH{r}="","",ROW()-3)'
        ws[f'AH{r}'] = f'=IF({k}>{t[3]},"",IF({k}<={t[0]},1,IF({k}<={t[1]},2,IF({k}<={t[2]},3,4))))'
        ws[f'Z{r}'] = (f'=IF($AH{r}="","",IF($AH{r}=1,MATCH({k},{R(A,"AJ")},0),IF($AH{r}=2,MATCH({k},{R(B,"AD")},0),'
                       f'IF($AH{r}=3,MATCH({k},{R(C,"P")},0),MATCH({k},{R(D,"T")},0)))))')
        for c, p in spec.items():
            ws[f'{c}{r}'] = choose(r, 'AH', p)
        ws[f'J{r}'] = None
        ws[f'S{r}'] = f'=IF($N{r}="","",IF(OR(LEFT($N{r},2)="自备",$AH{r}=3),"自备筐","公司筐"))'
    ws['A2'] = (f'=IF(N($P$1)>{IF2},"★★ 笔数已有 "&N($P$1)&"，超过《04》能读的 {IF2} 笔，后面的对账单里看不到，请扩容","★《04》按固定位置读这张表，请勿增删行列、改表名。'
                f'「发出筐数」只取周转筐「出库数量」，不含卖断的「销售数量」。已用 "&N($P$1)&" / {IF2} 笔。")')
    ws['P1'] = '=_物料清单!$CP$1'


def ledger(wb):
    """往来取数接口: every line that creates a receivable or payable, compact, for 03"""
    ws = new_sheet(wb, '往来取数接口')
    ws['A1'] = '往 来 取 数 接 口（应收、应付逐笔，供《03》往来业务明细取数，请勿改动）'
    ws['A2'] = f'=IF($R$1>{LEDGER},"★★ 往来笔数已有 "&$R$1&"，超过 {LEDGER} 笔，后面的《03》取不到，请扩容","已用 "&$R$1&" / {LEDGER} 笔")'
    for i, h in enumerate('来源 源行 日期 往来单位 方向 摘要 品名 单位 数量 单价 发生额 备注 单据号 位置 块号'.split(), 1):
        ws.cell(3, i, h)
    B, Z, G, P, O = BZ, ZZ, CG, PR, OU
    k = 'ROW()-3'
    tot = ['取_包装物料!$AL$1', '取_周转筐!$AF$1', '取_次果筐!$U$1', '取_成品出库!$AY$1', '取_成品出库!$AZ$1', '取_原料出库!$AN$1', '取_周转筐!$AG$1']
    cum = [(B, 'AL'), (Z, 'AF'), (G, 'U'), (P, 'AY'), (P, 'AZ'), (O, 'AN'), (Z, 'AG')]
    ws['Q1'] = '笔数'; ws['R1'] = f'={tot[-1]}'
    X = lambda s, c: x(s, c, '$N{r}')
    buy = f'OR({X(B,"H")}="采购入库",{X(B,"H")}="采购退货")'
    buz = f'OR({X(Z,"F")}="采购入库",{X(Z,"F")}="采购退货")'
    fr = lambda *c: '"运费 "&TEXT(' + '+'.join(f'N({X(P,i)})' for i in c) + f',"0.00")&"；"&{X(P,"AF")}'
    fq = f'N({X(Z,"H")})+ABS(N({X(Z,"I")}))'
    spec = {'A': ['"02包装"', '"02筐子"', '"02使用费"', '"01果品"', '"01果品"', '"01果品"', '"02装筐费"'],
            'C': [f'N({X(s,"B")})' for s in (B, Z, G, P, P, O, Z)],
            'D': [X(B, 'D'), X(Z, 'C'), X(G, 'C'), f'IF({X(P,"H")}<>"",{X(P,"H")},{X(P,"G")})', X(P, 'F'), X(O, 'F'), X(Z, 'N')],
            'E': [f'IF({buy},"应付","应收")', f'IF({buz},"应付","应收")', '"应收"', '"应收"', '"应付"', '"应付"', '"应付"'],
            'F': [f'IF({buy},"包装物料采购","包装物料销售")', f'IF({buz},"筐子托盘采购","筐子销售")', '"筐子托盘使用费"', '"果品销售（含运费）"', '"果品采购（含运费）"', '"果品采购（原料公司购买）"', '"装筐费"'],
            'G': [X(B, 'E'), X(Z, 'D'), X(G, 'D'), X(P, 'D'), X(P, 'D'), X(O, 'D'), X(Z, 'D')],
            'H': [X(B, 'G'), '"个"', '"次"', X(P, 'K'), X(P, 'K'), X(O, 'I'), '"个"'],
            'I': [X(B, 'AK'), X(Z, 'AE'), '1', f'N({X(P,"J")})', f'N({X(P,"J")})', f'N({X(O,"H")})', fq],
            'J': [f'N({X(B,"M")})', f'N({X(Z,"P")})', f'N({X(G,"L")})', f'N({X(P,"Y")})', f'N({X(P,"T")})', f'N({X(O,"U")})', f'IF({fq}=0,0,ROUND(N({X(Z,"O")})/({fq}),4))'],
            'K': ['ROUND($I{r}*$J{r},2)', 'ROUND($I{r}*$J{r},2)', f'ROUND(N({X(G,"L")}),2)', f'ROUND(N({X(P,"AI")}),2)', f'ROUND(N({X(P,"AJ")}),2)', f'ROUND(N({X(O,"AH")}),2)', f'ROUND(N({X(Z,"O")}),2)'],
            'L': [X(B, 'R'), X(Z, 'X'), X(G, 'P'), fr('Z', 'AA'), fr('U'),
                  f'"原料出库公司购买 "&{X(O,"E")}&IF({X(O,"X")}="","","；去向 "&{X(O,"X")})&IF({X(O,"W")}="","","；"&{X(O,"W")})&IF({X(O,"T")}="","","；"&{X(O,"T")})',
                  f'"装筐费 "&{X(Z,"F")}&" "&{X(Z,"C")}&" "&$G{{r}}&" "&$I{{r}}&"个"&IF({X(Z,"E")}="",""," "&{X(Z,"E")})'],
            'M': [X(B, 'C'), X(Z, 'E'), X(G, 'E'), X(P, 'C'), X(P, 'C'), X(O, 'C'), '"周转筐第"&$B{r}&"行"']}
    for r in range(4, LEDGER + 4):
        o = f'IF({k}<={tot[5]},6,7)'
        for i in range(4, -1, -1):
            o = f'IF({k}<={tot[i]},{i+1},{o})'
        ws[f'O{r}'] = f'=IF({k}>$R$1,"",{o})'
        m = f'MATCH({k},{R(*cum[6])},0)'
        for i in range(5, -1, -1):
            m = f'IF($O{r}={i+1},MATCH({k},{R(*cum[i])},0),{m})'
        ws[f'N{r}'] = f'=IF($O{r}="","",{m})'
        ws[f'B{r}'] = f'=IF($O{r}="","",$N{r}+3)'
        for c, p in spec.items():
            ws[f'{c}{r}'] = choose(r, 'O', p)
        ws[f'C{r}'].number_format = 'yyyy-mm-dd'
    ws.freeze_panes = 'A4'


PRICE = 1500                    # owner + variety + month combinations


def pricing(wb):
    """入库计价接口: arrivals per owner, variety and month (left) and per owner and variety (right); 03 multiplies them by the prices of 05"""
    ws = new_sheet(wb, '入库计价接口')
    ws['A1'] = '入 库 计 价 接 口（货主＋品种＋月份的入库筐数、重量，供《03》原料入库计价取数，请勿改动）'
    ws['A2'] = f'=IF($R$1>{PRICE},"★★ 组合已有 "&$R$1&"，超过 {PRICE}，后面的《03》取不到，请扩容","已用 "&$R$1&" / {PRICE}")'
    for i, h in enumerate('位置 货主 品种 年月号 周转打冷筐数 仓储加工筐数 周转打冷KG 仓储加工KG'.split(), 1):
        ws.cell(3, i, h)
    for i, h in enumerate('货主 品种 周转打冷筐数 仓储加工筐数 周转打冷KG 仓储加工KG'.split(), 11):
        ws.cell(3, i, h)
    ws['Q1'] = '组合数'; ws['R1'] = f"={q(MN[IN])}!$AA$1"
    ws['Q2'] = '物料期初金额'; ws['R2'] = f'=ROUND(SUMIFS(物料成本接口!$Q$4:$Q${3+60*MON},物料成本接口!$L$4:$L${3+60*MON},0),2)'
    X = lambda c: x(IN, c, '$A{r}')
    kind = {'E': ('H', '周转打冷'), 'F': ('H', '客户仓储加工'), 'G': ('K', '周转打冷'), 'H': ('K', '客户仓储加工')}
    for r in range(4, 4 + PRICE):
        ws[f'A{r}'] = f'=IF(ROW()-3>$R$1,"",MATCH(ROW()-3,{R(IN,"AA")},0))'
        ws[f'B{r}'] = f'=IF($A{r}="","",{X("F")})'.format(r=r)
        ws[f'C{r}'] = f'=IF($A{r}="","",{X("D")})'.format(r=r)
        ws[f'D{r}'] = f'=IF($A{r}="","",IF(N({X("B")})=0,0,YEAR({X("B")})*12+MONTH({X("B")})))'.format(r=r)
        for c, (v, t) in kind.items():
            ws[f'{c}{r}'] = f'=IF($A{r}="",0,ROUND(SUMIFS({R(IN,v)},{R(IN,"Z")},{X("Z")},{R(IN,"G")},"{t}"),2))'.format(r=r)
    e = 3 + PRICE
    for r in range(4, 304):
        ws[f'K{r}'] = f'=_水果清单!$Z{r}'; ws[f'L{r}'] = f'=_水果清单!$AA{r}'
        for c, v in zip('MNOP', 'EFGH'):
            ws[f'{c}{r}'] = f'=IF($K{r}="",0,ROUND(SUMIFS(${v}$4:${v}${e},$B$4:$B${e},$K{r},$C$4:$C${e},$L{r}),2))'
    ws.freeze_panes = 'A4'


def month(i, last=''):
    return f'DATE(YEAR(主页!$C$5),MONTH(主页!$C$5)+{i},1)'


FIN = {}                        # rows of the fruit finance interface, used by 03


def finance1(wb, ws):
    """水果财务取数接口: MON months of every income and cost item, then partners"""
    keep = {c: copy.copy(ws[f'{c}4']._style) for c in 'ABCDEFGHI'}
    hs = {c: copy.copy(ws[f'{c}3']._style) for c in 'ABCDEFGHI'}
    heads = {c: ws[f'{c}3'].value for c in 'ABCDEFGHI'}
    partner = {c: ws[f'{c}206'].value for c in 'ABCDEFGHI'}
    t = copy.copy(ws['A149']._style)
    ws.merged_cells.ranges = {m for m in ws.merged_cells.ranges if m.max_row <= 2}
    trim(ws, 3)
    B, D = '取_成品出库', None

    def sm(s, v, *crit):
        a = f'SUMIFS({R(s,v)}'
        for c, z in crit:
            a += f',{R(s,c)},{z}'
        return a + f',{R(s,"B")},">="&$B{{r}},{R(s,"B")},"<"&$K{{r}})'
    own = ('"公司自购自销"', '"果然鲜销售"')
    fee = '=IFERROR(N(INDEX(取_计费规则!$E$4:$E$6,MATCH($C{r},取_计费规则!$B$4:$B$6,0))),0)'
    items = [('仓储费', sm(IN, 'H', ('G', '"客户仓储加工"')), '_水果清单!$BQ$1', fee, 'ROUND(N($D{r})*N($F{r}),2)', '0'),
             ('周转费', sm(IN, 'H', ('G', '"周转打冷"')), '_水果清单!$BQ$1', fee, 'ROUND(N($D{r})*N($F{r}),2)', '0'),
             ('装卸费', sm(IN, 'H') + '+' + sm(PR, 'J'), '_水果清单!$BQ$1', fee, 'ROUND(N($D{r})*N($F{r}),2)', '0'),
             ('水果销售', '+'.join(sm(PR, 'J', ('I', o)) for o in own), '_水果清单!$BR$1', None, 'ROUND(' + '+'.join(sm(PR, 'AG', ('I', o)) for o in own) + ',2)',
              'ROUND(' + '+'.join(sm(PR, 'AG', ('I', o), ('AD', '"已收讫"')) for o in own) + ',2)'),
             ('运费', '0', '"元"', None, f'ROUND({sm(PR,"Z")}+{sm(PR,"AA")},2)', '0'),
             ('其他服务费', None, '"元"', None, None, None)]
    cost = [('自购水果采购入库', sm(IN, 'H', ('G', '"公司自购自销"')), '_水果清单!$BQ$1', None, 'ROUND(N($D{r})*N(取_计费规则!$E$8),2)', '0'),
            ('自购水果销售成本', sm(OU, 'H', ('G', '"公司自购自销"')), '_水果清单!$BQ$1', None, 'ROUND(N($D{r})*N($F${avg}),2)', '0')]
    r = 4
    n1 = len(items) * MON
    sec2 = 4 + n1 + 1                       # title of part two
    c0 = sec2 + 2
    tot = c0 + len(cost) * MON + 1          # totals of own fruit
    avg = tot + 2

    def put(r, vals):
        for c, v in vals.items():
            ws[f'{c}{r}'] = v
            ws[f'{c}{r}']._style = copy.copy(keep[c]) if c in keep else copy.copy(keep['B'])

    def block(r0, L):
        r = r0
        for name, d, u, f, g, h in L:
            FIN[name] = r
            for i in range(MON):
                fx = lambda z: None if z is None else ('=' + z if not z.startswith('=') else z).replace('{r}', str(r)).replace('{avg}', str(avg))
                put(r, {'A': f'=IF($B{r}="","",ROW()-3)', 'B': '=' + month(i), 'C': name, 'D': fx(d), 'E': fx(u), 'F': fx(f), 'G': fx(g), 'H': fx(h), 'I': None, 'K': '=' + month(i + 1)})
                r += 1
        return r

    def heading(r, text, h):
        ws[f'A{r}'] = text; ws[f'A{r}']._style = copy.copy(t)
        for c in 'ABCDEFGHI':
            ws[f'{c}{r+1}'] = h[c]; ws[f'{c}{r+1}']._style = copy.copy(hs[c])
    block(4, items)
    heading(sec2, '二、成 本 与 存 货（自购水果）', heads)
    block(c0, cost)
    a1, a2 = c0, c0 + MON - 1
    b1, b2 = c0 + MON, c0 + 2 * MON - 1
    u = '=_水果清单!$BQ$1'
    put(tot, {'A': f'=ROW()-3', 'B': None, 'C': '自购水果累计入库', 'D': f'=ROUND(SUM($D${a1}:$D${a2}),0)', 'E': u, 'F': None, 'G': f'=ROUND(SUM($G${a1}:$G${a2}),2)', 'H': None, 'I': None})
    put(tot + 1, {'A': f'=ROW()-3', 'B': None, 'C': '自购水果累计出库', 'D': f'=ROUND(SUM($D${b1}:$D${b2}),0)', 'E': u, 'F': None, 'G': None, 'H': None, 'I': None})
    put(avg, {'A': f'=ROW()-3', 'B': None, 'C': '加权平均单价（元/筐件）', 'D': None, 'E': '="元/"&_水果清单!$BQ$1', 'F': f'=IF(N($D${tot})=0,0,ROUND(N($G${tot})/N($D${tot}),4))', 'G': None, 'H': None, 'I': None})
    put(tot + 3, {'A': f'=ROW()-3', 'B': None, 'C': '期末结存', 'D': f'=ROUND(N($D${tot})-N($D${tot+1}),0)', 'E': u, 'F': None, 'G': f'=ROUND(N($D${tot+3})*N($F${avg}),2)', 'H': None, 'I': None})
    ph = tot + 5
    heading(ph, '三、按 客 户 往 来（每家两行：成品销售款、公司购买果品款）', partner)
    p0 = ph + 2
    FIN['partner'] = p0
    for i in range(400):
        r = p0 + i
        sale = i % 2 == 0
        o = {'A': f'=IF($B{r}="","",ROW()-{p0-1})', 'B': f'=INDEX(_水果清单!$BO$4:$BO$253,{i//2+1})', 'C': f'=IF($B{r}="","","{"成品销售款" if sale else "公司购买果品款"}")',
             'E': '元', 'F': None, 'G': f'=IF($B{r}="","",ROUND(N($D{r})-N($E{r}),2))', 'I': None}
        if sale:
            o['D'] = f'=IF($B{r}="",0,ROUND(SUMIFS({R(PR,"AI")},{R(PR,"AK")},$B{r}),2))'
            o['E'] = 0
            o['H'] = f'=IF($B{r}="","",ROUND(SUMIFS({R(PR,"AI")},{R(PR,"AK")},$B{r},{R(PR,"AD")},"已收讫"),2))'
        else:
            o['D'] = 0
            o['E'] = f'=IF($B{r}="",0,ROUND(SUMIFS({R(PR,"AJ")},{R(PR,"F")},$B{r})+SUMIFS({R(OU,"AH")},{R(OU,"F")},$B{r}),2))'
            o['H'] = f'=IF($B{r}="","",ROUND(SUMIFS({R(PR,"AJ")},{R(PR,"F")},$B{r},{R(PR,"X")},"已付清")+SUMIFS({R(OU,"AH")},{R(OU,"F")},$B{r},{R(OU,"AK")},"已付清"),2))'
        put(r, o)
    FIN['last'] = p0 + 399
    ws['A1'] = f'水 果 财 务 取 数 接 口（全自动 · {MON} 个月 · 供《03》取数，请勿改动）'
    ws['A2'] = f'从【主页】的「账套起始年月」起自动排 {MON} 个月。'
    ws['D2'] = None; ws['E2'] = '=主页!$C$5'
    ws['F2'] = None; ws['G2'] = None
    ws['K1'] = '=_水果清单!$BK$1'
    ws.conditional_formatting = ConditionalFormattingList()
    ws.auto_filter.ref = None


def cost_iface(ws):
    """物料成本接口: weighted average cost per item and month"""
    n = 60 * MON
    last = 3 + n
    row = {c: ws[f'{c}5'].value for c in (CL(i) for i in range(1, 27))}
    sty = {c: copy.copy(ws[f'{c}5']._style) for c in row}
    s28 = {c: copy.copy(ws[f'{c}28']._style) for c in 'ABCDEFG'}
    v28 = {c: ws[f'{c}28'].value for c in 'ABCDEFG'}
    trim(ws, 3)
    fix = lambda f: re.sub(r'(?<=\d)\$1443|\$1443', f'${last}', f) if isinstance(f, str) else f
    base = {}
    for c, f in row.items():
        if isinstance(f, str) and f.startswith('='):
            f = f.replace('$1443', f'${last}')
            base[c] = f
    for r in range(4, last + 1):
        for c, f in base.items():
            if CI(c) >= CI('K'):
                g = Translator(f, f'{c}5').translate_formula(f'{c}{r}')
                cell = ws[f'{c}{r}']; cell.value = g; cell._style = copy.copy(sty[c])
            elif r < 4 + MON:
                cell = ws[f'{c}{r}']
                cell.value = '=' + month(r - 4) if c == 'A' else Translator(f, f'{c}5').translate_formula(f'{c}{r}')
                cell._style = copy.copy(sty[c])
        ws[f'K{r}'] = f'=INDEX(_物料清单!$G$4:$G$63,INT((ROW()-4)/{MON})+1)'
        ws[f'L{r}'] = f'=MOD(ROW()-4,{MON})'
        ws[f'M{r}'] = f'=IF($K{r}="","",DATE(YEAR($B$2),MONTH($B$2)+$L{r},1))'
        ws[f'N{r}'] = f'=IF($K{r}="","",DATE(YEAR($B$2),MONTH($B$2)+$L{r}+1,1))'
    e = 4 + MON
    for c in 'ABCDEFG':
        ws[f'{c}{e}']._style = s28[c]
        ws[f'{c}{e}'] = '合计' if c == 'A' else f'=ROUND(SUM({c}4:{c}{e-1}),2)' if v28[c] else None
    ws['B2'] = '=主页!$C$5'
    ws['A1'] = f'物 料 成 本 接 口（全自动 · {MON} 个月 · 供《03》按月结转物料销售成本，请勿改动）'
    ws['C2'] = ('成本按「月末一次加权平均」：每种物料 当月单价＝(月初结存金额＋本月采购金额)÷(月初结存数量＋本月采购数量)，销售成本＝本月净销售数量(领用＋销售−客户退回)×当月单价；'
                '建账期初按其金额进第一个月的月初结存。「哪些算发泡网」看【发泡网销售汇总】第 12 行。')


def shift(f, at, n):
    """move every unqualified reference at or below row `at` down by n rows"""
    out = re.split(r'("(?:[^"]|"")*")', f)
    for i in range(0, len(out), 2):
        out[i] = re.sub(r"(?<![\w!:$'\]])(\$?[A-Z]{1,3}\$?)(\d+)(?::(\$?[A-Z]{1,3}\$?)(\d+))?(?![\w(!])",
                        lambda m: m[1] + str(int(m[2]) + (n if int(m[2]) >= at else 0)) + (f':{m[3]}{int(m[4]) + (n if int(m[4]) >= at else 0)}' if m[3] else ''), out[i])
    return ''.join(out)


def more_items(ws, at=25, n=20):
    """其他包装物料汇总: 20 item lines -> 40 (24 items are already in use)"""
    cells = dict(ws._cells)
    hs = {r: d.height for r, d in ws.row_dimensions.items() if d.height}
    ms = [m for m in list(ws.merged_cells.ranges) if m.min_row >= at]
    for m in ms:
        ws.merged_cells.remove(m); m.shift(row_shift=n); ws.merged_cells.add(m)
    ws._cells = type(ws._cells)()
    line = {c: cells[(at - 1, c)] for (r, c) in cells if r == at - 1}
    for (r, c), x_ in sorted(cells.items()):
        nr = r + n if r >= at else r
        x_.row = nr
        v = getattr(x_, '_value', None)
        if isinstance(v, str) and v.startswith('='):
            v = shift(v, at, n)
            if nr >= 31 + n:
                v = v.replace('ROW()-30', f'ROW()-{30 + n}')
            x_._value = v
        ws._cells[(nr, c)] = x_
    for r in range(at, at + n):
        for c, a in line.items():
            k = Cell(ws, r, c); k._style = copy.copy(a._style)
            v = a._value
            k.value = Translator(v, f'{CL(c)}{at-1}').translate_formula(f'{CL(c)}{r}') if isinstance(v, str) and v.startswith('=') else None
            ws._cells[(r, c)] = k
    for r in list(ws.row_dimensions):
        ws.row_dimensions[r].height = None
    for r, h in hs.items():
        ws.row_dimensions[r + n if r >= at else r].height = h
    for r in range(at, at + n):
        ws.row_dimensions[r].height = hs.get(at - 1)
    new = ConditionalFormattingList()
    for cf in ws.conditional_formatting:
        for rule in cf.rules:
            rule.formula = [shift(x_, at, n) for x_ in rule.formula]
            new.add(re.sub(r'\d+', lambda m: str(int(m[0]) + (n if int(m[0]) >= at else 0)), str(cf.sqref)), rule)
    ws.conditional_formatting = new
    for d in ws.data_validations.dataValidation:
        d.sqref = openpyxl.worksheet.cell_range.MultiCellRange(re.sub(r'\d+', lambda m: str(int(m[0]) + (n if int(m[0]) >= at else 0)), str(d.sqref)))


# ---------------------------------------------------------------- texts that spoke about the former files
TX = [('《01 水果进销存台账模板》', '《01》'), ('《01 水果进销存台账》', '《01》'), ('《02 物料与周转物台账》取数，请勿改动结构', '筐子汇总表取数'), ('《02 物料与周转物台账》', '本册'),
      ('来自本册【', '来自《01》【'), ('来自《01 水果台账》的【筐子进出接口】（区间在 01 册里设）', '来自《01》三张水果单里随货的筐，同样按右边起止日期统计'),
      ('来自《01 水果台账》按筐子类型精确对应', '来自《01》三张水果单，按筐子类型精确对应'), ('原料入库计价」已移到《03 财务账套》', '原料入库计价」在《05》录、《03》算'),
      ('《03 财务账套与报表》', '《03》'), ('《03 财务账套》', '《03》'), ('《04 综合查询对账单》', '《04》'), ('01水果册', '水果单'), ('(本册)', '(周转筐)'),
      ('《03 财务账套》的【原料入库计价】', '《05》的【原料入库计价】'), ('来自本册', '来自《01》'), ('在本册【押金汇总】看', '在【押金汇总】看')]


def retext(ws):
    for c in ws._cells.values():
        v = getattr(c, '_value', None)
        if isinstance(v, str) and '《' in v or isinstance(v, str) and '册' in v:
            for a, b in TX:
                v = v.replace(a, b)
            c._value = v


OLD1 = ['库存结余', '库存总结余', '入库吨位汇总', '成品出库吨位汇总', '果然鲜采购明细', '果然鲜销售明细', '其他代存汇总', '实盘库存盘点', '收入结算汇总', '筐子进出接口',
        '库存等级接口', '对账明细接口', '财务取数接口', '字段对照']
OLD2 = ['物料库存结余', '筐子库存汇总', '筐子往来汇总', '筐子采购汇总', '筐子销售汇总', '自备筐汇总', '次果筐汇总', '押金汇总', '客户领用物料汇总', '发泡网销售汇总', '其他包装物料汇总',
        '包装物料采购汇总', '实盘库存盘点', '收入结算汇总', '对账明细接口', '物料成本接口', '财务取数接口', '字段对照']
VIEW = [('水果', [('库存结余', '按货主＋品种＋等级：入库、出库、结余、在库成品、损耗'), ('库存总结余', '按货主＋品种，不分等级；看损耗以这张为准'),
               ('入库吨位汇总', '周转打冷 / 仓储加工的筐数、总重、吨位'), ('成品出库吨位汇总', '按货主＋品种的出库数量和吨位'),
               ('果然鲜采购明细', '公司买下客户果品的逐笔明细＋按货主汇总'), ('果然鲜销售明细', '果然鲜销售逐笔＋按类型、货主、购买方汇总'),
               ('其他代存汇总', '寄存果品的入库、出库、结余'), ('水果收入结算汇总', '按销售类型、货权汇总数量、重量、应收应付'), ('水果实盘盘点', '账面跟《01》实盘录入自动比，算盘盈盘亏')]),
        ('筐子和物料', [('物料库存结余', '期初、采购、退回、领用、销售、剩余库存和金额'), ('筐子库存汇总', '每种筐在库多少、客户手上多少'), ('筐子往来汇总', '按客户看发出、退回、采购、未回库'),
                  ('筐子采购汇总', '按供应商：数量、金额、已付未付'), ('筐子销售汇总', '卖断给客户的筐：数量、金额、已收未收'), ('自备筐汇总', '客户自备筐进出与结存'),
                  ('次果筐汇总', '次果筐、托盘的出库、退回、未回、押金'), ('押金汇总', '每家收了多少、退了多少、还欠多少押金'), ('客户领用物料汇总', '按客户看各物料领用、退回、应收已收'),
                  ('发泡网销售汇总', '香梨网、苹果网：库存成本＋按客户销售'), ('其他包装物料汇总', '其他包装物料：库存成本＋按客户销售'), ('包装物料采购汇总', '按供应商：采购数量、金额、已付未付'),
                  ('物料收入结算汇总', '筐子销售、物料销售、押金、期末存货'), ('物料实盘盘点', '账面跟《01》实盘录入自动比，算盘盈盘亏'), ('筐子进出接口', '水果进出时随货的筐，按客户＋筐型')])]
IFACE = ['水果对账明细接口', '物料对账明细接口', '往来取数接口', '入库计价接口', '水果财务取数接口', '物料财务取数接口', '库存等级接口', '物料成本接口', '水果字段对照', '物料字段对照']


def stocktake(wb):
    p = wb['取_实盘录入']
    a, b = wb['水果实盘盘点'], wb['物料实盘盘点']
    lo = 'IF($C{r}="水果",水果实盘盘点!$Q$1,0)'
    hi = 'IF($C{r}="水果",水果实盘盘点!$Q$2,2958465)'
    p['J3'] = '采用'; p['K3'] = '采用键'
    for r in range(4, 1004):
        l, h = lo.replace('{r}', str(r)), hi.replace('{r}', str(r))
        p[f'J{r}'] = f'=IF($I{r}="",0,IF(OR(N($B{r})<{l},N($B{r})>{h}),0,IF(COUNTIFS($I$4:$I$1004,$I{r},$B$4:$B$1004,">"&N($B{r}),$B$4:$B$1004,"<="&{h})=0,1,0)))'
        p[f'K{r}'] = f'=IF($J{r}=1,$I{r},"")'
    qty = 'SUMIFS(取_实盘录入!$G$4:$G$1004,取_实盘录入!$K$4:$K$1004,{k})'
    rem = 'IFERROR(TEXT(INDEX(取_实盘录入!$B$4:$B$1004,MATCH({k},取_实盘录入!$K$4:$K$1004,0)),"yyyy-m-d")&" "&INDEX(取_实盘录入!$H$4:$H$1004,MATCH({k},取_实盘录入!$K$4:$K$1004,0)),"")'
    for r in range(5, 405):
        k = f'"水果|"&$B{r}&"|"&$C{r}&"|"&$D{r}'
        a[f'I{r}'] = f'=IF($B{r}="","",IF(COUNTIF(取_实盘录入!$K$4:$K$1004,{k})=0,"未盘点",{qty.format(k=k)}))'
        a[f'M{r}'] = f'=IF($B{r}="","",{rem.format(k=k)})'
    for r in range(5, 185):
        k = f'IF($B{r}="包装物料","包装物料|","筐子托盘|")&$C{r}'
        b[f'G{r}'] = f'=IF($B{r}="","",IF(COUNTIF(取_实盘录入!$K$4:$K$1004,{k})=0,"未盘点",{qty.format(k=k)}))'
        b[f'K{r}'] = f'=IF($B{r}="","",{rem.format(k=k)})'
    a['A2'] = '★ 全自动。实盘数量在《01》【实盘录入】里填，这里取所选日期内最近一次盘点的数。右边填【开始日期／结束日期】可按区间看（留空＝全部）。'
    b['A2'] = '★ 全自动。实盘数量在《01》【实盘录入】里填，这里取最近一次盘点的数，自动算盘盈、盘亏、盘平。'
    for w in (a, b):
        w.data_validations.dataValidation = []


CAPS = [('水果对账笔数（《04》水果对账单）', '_水果清单!$BX$1', IF1), ('物料筐子对账笔数（《04》物料对账单）', '_物料清单!$CP$1', IF2), ('往来取数笔数（《03》应收应付）', '往来取数接口!$R$1', LEDGER),
        ('入库计价组合（《03》原料入库计价，货主＋品种＋月份）', '入库计价接口!$R$1', PRICE), ('货主＋品种＋等级组合', '_水果清单!$A$1', 400), ('货主＋品种组合（入库）', '_水果清单!$S$1', 300), ('货主＋品种组合（成品）', '_水果清单!$AC$1', 300), ('代存客户＋品种＋等级组合', '_水果清单!$AM$1', 200),
        ('客户＋筐型组合', '_水果清单!$BA$1', 300), ('水果往来单位', '_水果清单!$BK$1', 200), ('果然鲜采购笔数（所选日期）', '_水果清单!$CJ$1+_水果清单!$CR$1', 400), ('果然鲜销售笔数（所选日期）', '_水果清单!$CA$1', 400),
        ('果然鲜购买方', '_水果清单!$CD$1', 120), ('物料种类', '_物料清单!$A$1', 50), ('筐子类型', '_物料清单!$BM$1', 60), ('筐子往来客户', '_物料清单!$BY$1', 250), ('筐子对方单位', '_物料清单!$W$1', 200),
        ('押金往来单位', '_物料清单!$BS$1', 200), ('领用物料客户', '_物料清单!$DF$1', 200), ('其他包装物料种类', '_物料清单!$EG$1', 40)]


def home(wb, st):
    h = wb.create_sheet('主页', 0)
    h.sheet_view.showGridLines = False
    for i, w in enumerate([6, 32, 46, 13, 13, 13, 13, 40], 1):
        h.column_dimensions[CL(i)].width = w
    blue = Font(name='微软雅黑', size=10.5, color='FF0563C1', underline='single')

    def put(r, vals, style, height=None):
        for i in range(1, 9):
            c = h.cell(r, i, vals[i - 1] if i <= len(vals) else None); c._style = copy.copy(st[style])
            if style in ('body', 'head'):
                c.alignment = Alignment(horizontal='left' if (style == 'body' and i in (2, 3, 8)) else 'center', vertical='center', wrap_text=True)
                c.number_format = '#,##0' if i in (4, 5, 6, 7) else c.number_format
        h.row_dimensions[r].height = height or (22 if style == 'sec' else 21)

    def sec(r, t):
        put(r, [t], 'sec'); h.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    put(1, ['02　业 务 查 询 表（全自动，不用录入）'], 'title', 34); h.merge_cells('A1:H1')
    put(2, ['数据全部来自《01_业务录入表》。《01》保存关闭后打开本册，提示更新链接时点「更新」，看完按保存，《03》《04》才取得到新数。'], 'note', 24); h.merge_cells('A2:H2')
    sec(4, '一、取数检查')
    names = list(MN)
    put(5, [None, '账套起始年月', '=IF(N(取_计费规则!$H$4)=0,DATE(2026,8,1),DATE(YEAR(取_计费规则!$H$4),MONTH(取_计费规则!$H$4),1))', None, None, None, None, f'在《01》【计费规则】H4 改；财务接口从这个月起排 {MON} 个月'], 'body')
    h['C5'].number_format = 'yyyy"年"m"月"'
    put(6, [None, '总检查', f'=IF(SUM($D$9:$D$16)=0,"★ 没取到《01》的数：两本放同一个文件夹，再点「更新链接」",IF(SUM($G$9:$G$16)>0,"★ 有漏取的行，看下面红字",IF(COUNTIF($H$9:$H$16,"★*")+COUNTIF($H$20:$H${19+len(CAPS)},"★*")>0,"★ 有要注意的地方，看下面红字","✔ 已跟《01》对上，全部取到")))'], 'body')
    put(8, ['序号', '录入表', '最近一笔日期', '《01》行数', '已取行数', '上限（行）', '漏取行数', '提醒'], 'head', 24)
    for i, n in enumerate(names):
        r = 9 + i; e = END[n]; m = MN[n]; k = KEYC[n]
        a = f'[1]主页!$D${6 + i}'
        nod = f'COUNTIF({m}!${k}$4:${k}${e},"?*")-COUNTIFS({m}!${k}$4:${k}${e},"?*",{m}!$B$4:$B${e},">0")'
        put(r, [i + 1, n, f'=IF(MAX({m}!$B$4:$B${e})=0,"",MAX({m}!$B$4:$B${e}))', f'=N({a})', f'=COUNT({m}!$A$4:$A${e})', f'=ROWS({m}!$A$4:$A${e})-1', f'=MAX(0,$D{r}-$E{r})',
                f'=IF($G{r}>0,"★ 少取了 "&$G{r}&" 行：在取数表灰色行上方插行，把上一行整行往下拖（见使用说明）",IF($D{r}>=$F{r}*0.9,"★ 快到上限，还能取 "&($F{r}-$D{r})&" 行，请先扩容",IF({nod}>0,{nod}&" 行没写日期，按日期统计时不算进去","正常")))'], 'body')
        h.cell(r, 3).number_format = 'yyyy-m-d'
    sec(18, '二、容量（到 90% 会变红）')
    put(19, ['序号', '项目', None, '已用', '上限', '还剩', None, '提醒'], 'head', 24)
    for i, (t, f, c) in enumerate(CAPS):
        r = 20 + i
        put(r, [i + 1, t, None, f'=N({f})' if '+' not in f else f'={f}', c, f'=$E{r}-$D{r}', None, f'=IF($D{r}>$E{r},"★ 已超过，后面的没显示，请扩容",IF($D{r}>=$E{r}*0.9,"★ 快满了，请扩容","正常"))'], 'body')
    r = 21 + len(CAPS)
    for t, L in VIEW:
        sec(r, ('三、' if t == '水果' else '四、') + t + '查询表（点蓝色表名跳转）'); r += 1
        put(r, ['序号', '表名', '看什么'], 'head', 24); r += 1
        for i, (n, u) in enumerate(L, 1):
            put(r, [i, f'=HYPERLINK("#{q(n)}!A1","{n}")', u], 'body'); h.cell(r, 2).font = blue
            h.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8); r += 1
        r += 1
    red = Font(color='FFC00000', bold=True)
    for rg, a in ((f'H9:H{19+len(CAPS)}', 'H9'), ('C6', 'C6')):
        h.conditional_formatting.add(rg, FormulaRule(formula=[f'LEFT({a},1)="★"'], font=red))
    h.freeze_panes = 'A4'; h.sheet_properties.tabColor = 'FF1F4E79'


def notes02():
    from text import FLOW
    rows = [['《01》录入表', '取数表（隐藏）', '取数上限（行）', '现在已取']]
    for i, (n, m) in enumerate(MN.items()):
        rows.append([n, m, f'=主页!$F${9 + i}', f'=主页!$E${9 + i}'])
    return FLOW + [
        ('h', '三、怎么查'),
        ('p', '每张表右上角的【开始日期】【结束日期】可以填，留空＝全部时间；跨年直接填起止日期就行，不用换表。'),
        ('p', '蓝色的表头格可以改：比如【客户领用物料汇总】第 3 行的物料名，改成别的物料就统计别的。其余格子都是公式，不要手工改。'),
        ('p', '实盘数量不在这里填，到《01》【实盘录入】填。'),
        ('h', '四、取数上限和扩容'),
        ('t', rows),
        ('p', '扩容方法（以原料入库为例）：① 先把《01》关掉或保持打开都行，在本册工作表标签上右键「取消隐藏」，选【取_原料入库】；② 拉到最下面的灰色行，在灰色行上方插入要加的行数；③ 选中灰色行上面原来的最后一行，整行往下拖满新插的行；④ 隐藏回去。本册【主页】的上限会自动变，《01》主页 H 列的上限改成一样的数字。'),
        ('p', '★ 一定要插在灰色行上方，各汇总表的范围会自动跟着变大；直接接在灰色行下面写是取不到的。'),
        ('p', '对账接口、往来取数接口是给《04》《03》按固定位置读的，【主页】提示快满时要几本一起扩，请联系维护人员。'),
        ('h', '五、注意'),
        ('p', '★ 在《01》插行、删行时，先把本册关掉。两本同时开着插行，会漏掉新插的行；【主页】会显示「少取了几行」。万一出现，把【取_…】表第 4 行整行往下拖满一次就恢复。'),
        ('p', '打开时提示「更新链接」一定点更新；点了「不更新」看到的是上次的数。'),
        ('p', '加权单价的口径：物料库存、发泡网、其他包装物料汇总按所选期间整体加权；《03》记账用【物料成本接口】按月加权，两者会差几元，记账以后者为准。'),
        ('p', '成品库存只看吨位：在库成品（含损耗）＝加工出库重量−成品出库重量；原料没出完时损耗留空。')]


def main():
    wb, one = load_old('02'), load_old('01')
    h0 = wb['主页']
    st = {k: copy.copy(h0[a]._style) for k, a in dict(title='A1', note='A2', sec='A5', head='A6', body='A7', bodyl='C7').items()}
    for n in ('主页', '使用说明', '基础资料', '对接源_01水果筐数', ZZ, BZ, ZB, CG, '装筐费接口', '_自动清单'):
        del wb[n]
    for n in list(wb.defined_names):
        del wb.defined_names[n]
    for n in OLD2:
        ws = wb[n]
        remap(ws, m2)
        ws.title = N2.get(n, n)
    for n in OLD1:
        copy_ws(one[n], wb, N1.get(n, n), f=m1, dv=n not in ('对账明细接口', '财务取数接口'))
    for ws in wb:
        retext(ws)
        for c in ws._cells.values():
            if getattr(c, '_hyperlink', None):
                c._hyperlink = None
    # the basket columns that travelled with the fruit follow the date range of the sheet itself
    for n, cs in (('筐子往来汇总', 'IJK'), ('自备筐汇总', 'LMN')):
        for c in wb[n]._cells.values():
            v = getattr(c, '_value', None)
            if isinstance(v, str) and '取_水果筐数!' in v:
                for a, b in zip('DEF', cs):
                    v = v.replace(f'取_水果筐数!${a}$5:${a}$304', f'取_水果筐数!${b}$5:${b}$304')
                c._value = v
    # ---- corrected formulas
    f = wb['发泡网销售汇总']; o = wb['其他包装物料汇总']
    more_items(o)
    fix_reports(wb)
    iface1(wb['水果对账明细接口']); iface2(wb['物料对账明细接口'])
    finance1(wb, wb['水果财务取数接口'])
    cost_iface(wb['物料成本接口'])
    ledger(wb)
    pricing(wb)
    engine(wb)
    s = wb['取_水果筐数']
    for (cs, w, c1, c2) in (('IJK', '筐子往来汇总', '$BC$1', '$BC$2'), ('LMN', '自备筐汇总', '$T$1', '$T$2')):
        for c, (sh, v, cc, tc) in zip(cs, ((IN, 'M', 'F', 'L'), (OU, 'M', 'F', 'L'), (PR, 'P', 'G', 'O'))):
            s[f'{c}4'] = f'{w}日期内'
            for r in range(5, 305):
                s[f'{c}{r}'] = f'=IF($B{r}="","",SUMIFS({R(sh,v)},{R(sh,cc)},$B{r},{R(sh,tc)},$C{r},{R(sh,"B")},">="&{w}!{c1},{R(sh,"B")},"<="&{w}!{c2}))'
    k = wb['物料财务取数接口']
    k['A2'] = '跟【主页】的账套起始年月一致。《03》不从这张表取数，留作备查。'
    k['D2'] = None; k['E2'] = '=主页!$C$5'; k['M2'] = '=$E$2'
    home(wb, st)
    # ---- mirrors last: only the columns something really reads
    used = {n: {'A', 'B', KEYC[n]} for n in MN}
    rx = {n: re.compile(re.escape(q(m)) + r'!\$?([A-Z]{1,2})\$?\d+(?::\$?([A-Z]{1,2})\$?\d+)?') for n, m in MN.items()}
    for ws in wb:
        for c in ws._cells.values():
            v = getattr(c, '_value', None)
            if isinstance(v, str) and '取_' in v:
                for n, m in MN.items():
                    if m in v:
                        for a, b in rx[n].findall(v):
                            used[n].add(a)
    for n, L in H.items():
        for _, _, start, g in L:
            for a in re.findall(r"(?<![!A-Z'])\$?([A-Z]{1,2})\{r\}", g):
                used[n].add(a)
            for n2 in MN:
                for a, b in rx[n2].findall(g):
                    used[n2].add(a)
    mirrors(wb, used)
    g = wb['取_计费规则']
    g['H3'] = '=[1]计费规则!H3&""'; g['H4'] = '=IF([1]计费规则!H4=0,"",[1]计费规则!H4)'; g['H4'].number_format = 'yyyy-mm-dd'
    stocktake(wb)
    wb.defined_names['筐子类型表'] = DefinedName('筐子类型表', attr_text='取_基础资料!$R$4:INDEX(取_基础资料!$R$4:$R$203,MAX(1,COUNTIF(取_基础资料!$R$4:$R$203,"?*")))')
    wb.defined_names['物料种类表'] = DefinedName('物料种类表', attr_text='取_基础资料!$Q$4:INDEX(取_基础资料!$Q$4:$Q$203,MAX(1,COUNTIF(取_基础资料!$Q$4:$Q$203,"?*")))')
    from text import help_sheet
    help_sheet(wb, '02', st, 1, lines=notes02())
    if 'Sheet1' in wb.sheetnames:
        del wb['Sheet1']
    order = ['主页', '使用说明'] + [n for _, L in VIEW for n, _ in L] + IFACE + ['_水果清单', '_物料清单', '取_水果筐数'] + list(MN.values()) + ['取_基础资料', '取_计费规则', '取_实盘录入']
    assert set(order) == set(wb.sheetnames), set(order) ^ set(wb.sheetnames)
    wb._sheets = [wb[n] for n in order]
    for ws in wb:
        reset_view(ws)
        if ws.title in order[order.index('水果对账明细接口'):]:
            ws.sheet_state = 'hidden'
        else:
            ws.sheet_state = 'visible'
    wb.active = 0
    wb['主页'].sheet_view.tabSelected = True
    wb._external_links = []
    short = {IN: '入库', OU: '出库', PR: '成品', DC: '代存', ZZ: '周转筐', BZ: '包装', ZB: '自备筐', CG: '次果筐'}
    print('names', len(shorten(wb, {MN[n]: (short[n], END[n], f'{MN[n]}!$BA$1') for n in MN}, {'水果对账明细接口', '物料对账明细接口', '往来取数接口', '主页'})))
    link(wb, F01, ['主页'] + list(MN) + ['基础资料', '计费规则', '实盘录入'])
    wb.calculation.fullCalcOnLoad = True; wb.calculation.calcMode = 'auto'
    wb.properties.creator = ''; wb.properties.lastModifiedBy = ''
    nf = {ws.title: sum(1 for c in ws._cells.values() if isinstance(getattr(c, '_value', None), str) and c._value.startswith('=')) for ws in wb}
    os.makedirs(OUT, exist_ok=True)
    wb.save(OUT + F02)
    print('02 saved', sum(nf.values()), 'formulas; single refs to details:', bad[:10])
    print(sorted(nf.items(), key=lambda t: -t[1])[:14])
    import json
    json.dump(FIN, open(__import__('os').environ.get('A050_TMP','/tmp/a050')+'/fin.json', 'w'), ensure_ascii=False)


def fix_reports(wb):
    """formula errors found in the original report sheets: cells that ignored the date range their neighbours use"""
    a = wb['水果收入结算汇总']
    for r in range(6, 15):
        a[f'J{r}'] = (f'=IF($B{r}="","",ROUND(SUMIFS({R(PR,"V")},{R(PR,"I")},$B{r},{R(PR,"B")},">="&$M$1,{R(PR,"B")},"<="&$M$2),2))')
    m = wb['物料收入结算汇总']
    m['C6'] = f'=SUMIFS({R(ZZ,"K")},{R(ZZ,"F")},"销售出库",{R(ZZ,"B")},">="&$K$1,{R(ZZ,"B")},"<="&$K$2)'
    # deposits: taken and returned in the period, balance up to the end date
    for r, s, a, b in ((12, ZZ, 'T', 'U'), (13, CG, 'J', 'K')):
        p = lambda c: f'IF(AND($E$2="",$G$2=""),SUM({R(s,c)}),SUMIFS({R(s,c)},{R(s,"B")},">="&$K$1,{R(s,"B")},"<="&$K$2))'
        t = lambda c: f'IF($G$2="",SUM({R(s,c)}),SUMIFS({R(s,c)},{R(s,"B")},"<="&$K$2))'
        m[f'D{r}'] = f'=ROUND({p(a)},2)'; m[f'E{r}'] = f'=ROUND({p(b)},2)'; m[f'F{r}'] = f'=ROUND({t(a)}-{t(b)},2)'
    m['F11'] = '截止日押金余额(应退)'


if __name__ == '__main__':
    main()
