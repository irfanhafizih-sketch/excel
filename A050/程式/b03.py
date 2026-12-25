"""03_财务账套与报表模板.xlsx : read only. Links to 02 (business) and 05 (entries) are single cells in hidden sheets; everything else calculates here."""
import copy, re, sys, os
import openpyxl
from openpyxl.cell.cell import Cell
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.worksheet.datavalidation import DataValidation, DataValidationList
from xl import *

FONT = '微软雅黑'
MON = 36                                   # months the closing engine covers
JCAP, FCAP, BCAP, PCAP, MCAP, SCAP = 7000, 600, 400, 600, 600, 600     # rows taken from the entry sheets of 05
JN, FN, BN, PN, MN, OPN, KN, YN, SN = ('取_资金日记账', '取_成本费用登记表', '取_对账补充行', '取_原料入库计价', '取_手工凭证', '取_期初余额', '取_科目表', '取_收入成本映射', '取_库存单价')
JE, FE, BE, PE, ME, SE = (4 + n for n in (JCAP, FCAP, BCAP, PCAP, MCAP, SCAP))
OE = KE = 204
YE = 84
IFN, IFE = '取_入库计价接口', 1504
S1N, S1E = '对接源_01水果', 704            # rows 5..703 <- 水果财务取数接口 4..702
S2N, S2E = '对接源_02物料', 5 + MON * 7
IVN, IVE = '对接源_01库存', 404
XN, XCAP = '进销存对接', 900
XE = 4 + XCAP
LN = '往来业务明细'
BUS = 4000                                 # business lines the ledger can take from 02
LCAP = 8600
LE = 4 + LCAP
VN, VCAP = '记账凭证', 16500
VE = 4 + VCAP
CN, CE, ACC = '_结转分录', 4 + MON * 44, 40
EN = '_结转引擎'
PR = '_参数'
UL, UMAX, UOPEN, IMAX = '_资金清单', 500, 20, 400
UE, ILE = 4 + UMAX + UOPEN, 4 + IMAX
KEY = '_资金排序'
UNITS = 300                                # units in the balance reports


def B(c, s=4): return f'{BN}!${c}${s}:${c}${BE}'
def J(c, s=4): return f'{JN}!${c}${s}:${c}${JE}'
def F(c, s=4): return f'{FN}!${c}${s}:${c}${FE}'
def P(c, s=4): return f'{PN}!${c}${s}:${c}${PE}'
def M(c, s=4): return f'{MN}!${c}${s}:${c}${ME}'
def K(c, s=4): return f'{KN}!${c}${s}:${c}${KE}'
def O(c, s=4): return f'{OPN}!${c}${s}:${c}${OE}'
def Y(c, s=4): return f'{YN}!${c}${s}:${c}${YE}'
def X(c, s=4): return f'{XN}!${c}${s}:${c}${XE}'
def L(c, s=4): return f'{LN}!${c}${s}:${c}${LE}'
def V(c, s=4): return f'{VN}!${c}${s}:${c}${VE}'
def C(c, s=4): return f'{CN}!${c}${s}:${c}${CE}'
def I(c, s=4): return f'{IFN}!${c}${s}:${c}${IFE}'
def S(c, s=4): return f'{SN}!${c}${s}:${c}${SE}'
def T2(c, s=4): return f'{S2N}!${c}${s}:${c}${4 + MON}'
def U(c, s=4): return f'{UL}!${c}${s}:${c}${UE}'


HEAD = dict(font=Font(name=FONT, size=9, bold=True), fill=PatternFill('solid', fgColor='FFD9D9D9'))
BODY = Font(name=FONT, size=9)


def put(ws, r, c, v, style=None):
    """fast cell write that shares one style array"""
    if isinstance(c, str):
        c = CI(c)
    x = Cell(ws, r, c)
    x._value = v
    x.data_type = 'f' if isinstance(v, str) and v.startswith('=') else ('n' if isinstance(v, (int, float)) else 's')
    if style is not None:
        x._style = style
    ws._cells[(r, c)] = x
    return x


def fill(ws, c, r1, r2, tpl, style=None):
    """formula in every row of a column; {r} = row, {p} = row above, {q} = row below"""
    for r in range(r1, r2 + 1):
        put(ws, r, c, tpl.format(r=r, p=r - 1, q=r + 1) if '{' in tpl else tpl, style)


def wipe(ws, r1, r2=None, c1=1, c2=None):
    for k in [k for k in ws._cells if k[0] >= r1 and (r2 is None or k[0] <= r2) and k[1] >= c1 and (c2 is None or k[1] <= c2)]:
        del ws._cells[k]


class Mirror:
    """hidden sheet: row 2 labels, row 3 start values, data from row 4, guard row at the end"""
    def __init__(self, wb, title, end, note):
        ws = self.ws = wb.create_sheet(title)
        self.end = end
        ws['A1'] = note
        ws['A1'].font = Font(name=FONT, size=9, color='FF7F7F7F')
        d = ws.cell(1, 60); d.font = BODY; self.st = d._style
        d.number_format = 'yyyy-mm-dd'; self.dt = copy.copy(d._style)
        del ws._cells[(1, 60)]
        self.first = {}
        ws.freeze_panes = 'A4'
        ws.sheet_state = 'hidden'

    def col(self, c, label, tpl, start=None, date=False, top=None, last=None):
        ws = self.ws
        h = ws[f'{c}2']; h.value = label; h.font = HEAD['font']; h.fill = HEAD['fill']
        if start is not None:
            ws[f'{c}3'] = start; ws[f'{c}3'].font = BODY
        fill(ws, c, 4, last or self.end - 1, tpl, self.dt if date else self.st)
        if top:
            ws[f'{c}1'] = f'=MAX({c}$3:{c}${self.end})'; ws[f'{c}1'].font = BODY

    def guard(self, ncol):
        for c in range(1, ncol + 1):
            x = self.ws.cell(self.end, c); x.fill = PatternFill('solid', fgColor='FFBFBFBF')
        self.ws.cell(self.end, 1).value = '↑ 扩容时在这一行上方插行，再把上一行往下拖满'
        self.ws.cell(self.end, 1).font = Font(name=FONT, size=9, color='FF595959')


def date_of(x):
    return f'=IF(ISNUMBER({x}),{x},IFERROR(DATEVALUE(SUBSTITUTE({x},".","-")),""))'


def month_no(d):
    return f'=IF(N({d})=0,0,YEAR({d})*12+MONTH({d}))'


def pick(k, cum, s=3):
    """position (row 4 = 1) of the k-th hit in a running count column whose start value stands in row 3"""
    return f'MATCH({k},{cum},1)'


# ------------------------------------------------------------------ 05 -> hidden sheets
def entries(wb):
    m = Mirror(wb, JN, JE, '自动取《05》资金日记账，一行对一行。不要手工改；扩容方法见【使用说明】。')
    j = '[2]资金日记账!'
    m.col('A', '序号', f'=N({j}A{{r}})')
    m.col('B', '日期', date_of(j + 'B{r}'), date=True)
    for c, t in zip('CDEFG', ('资金账户', '摘要', '往来单位', '业务类型', '费用项目')):
        m.col(c, t, f'={j}{c}{{r}}&""')
    m.col('H', '收入', f'=N({j}H{{r}})'); m.col('I', '支出', f'=N({j}I{{r}})')
    m.col('K', '对应科目', f'={j}K{{r}}&""'); m.col('L', '备注', f'={j}L{{r}}&""')
    m.col('M', '账户科目', f'=IF($C{{r}}="","",IF(IFERROR(INDEX({K("T")},MATCH($C{{r}},{K("K")},0)),"")="","其他货币资金",INDEX({K("T")},MATCH($C{{r}},{K("K")},0))))')
    m.col('O', '金额', '=ROUND(IF($H{r}<>0,$H{r}-$I{r},$I{r}),2)')
    m.col('N', '借方科目', '=IF(OR($C{r}="",$O{r}=0),"",IF($H{r}<>0,$M{r},$K{r}))')
    m.col('Q', '贷方科目', '=IF($N{r}="","",IF($H{r}<>0,$K{r},$M{r}))')
    m.col('V', '月号', month_no('$B{r}'))
    m.col('W', '往来分类', '=IF($K{r}="","",IF($F{r}="账户互转","内部互转",IF(OR($K{r}="应收账款",$K{r}="其他应收款",$K{r}="预付账款"),"应收",'
                         'IF(OR($K{r}="应付账款",$K{r}="其他应付款",$K{r}="短期借款",$K{r}="长期借款",$K{r}="预收账款"),"应付","非往来"))))')
    m.col('Y', '汇总项目', '=IF($G{r}<>"",$G{r},IF($F{r}<>"",$F{r},$K{r}))')
    m.col('Z', '公司费用', '=IF(AND($E{r}="果然鲜",$F{r}<>"账户互转"),1,0)')
    m.col('AG', '费用科目', '=IF($Z{r}=0,0,IF(OR($K{r}="管理费用",$K{r}="销售费用",$K{r}="财务费用",$K{r}="主营业务成本",$K{r}="其他业务成本"),1,0))')
    m.col('AH', '单位累计', f'=N(AH{{p}})+IF($E{{r}}="",0,IF(MATCH($E{{r}},$E$4:$E${JE},0)=ROW()-3,1,0))', 0, top=1)
    m.col('AI', '项目累计', f'=N(AI{{p}})+IF($Y{{r}}="",0,IF(MATCH($Y{{r}},$Y$4:$Y${JE},0)=ROW()-3,1,0))', 0, top=1)
    m.col('AJ', '往来行累计', '=N(AJ{p})+IF(AND(OR($W{r}="应收",$W{r}="应付"),$O{r}<>0),1,0)', 0, top=1)
    m.col('AK', '凭证行累计', '=N(AK{p})+IF($N{r}="",0,1)', 0, top=1)
    m.col('AM', '借还款', '=IF(OR($F{r}="借款",$F{r}="还款",$G{r}="借款",$G{r}="还款"),IF(OR($F{r}="家用",$F{r}="国外",$G{r}="家用",$G{r}="国外",$C{r}=""),"",'
                        'IF(OR($F{r}="借款",$G{r}="借款"),IF($H{r}>0,"借入",IF($I{r}>0,"借出","")),IF($I{r}>0,"我方还款",IF($H{r}>0,"对方还款","")))),"")')
    m.col('AN', '日期数', '=N($B{r})')
    m.col('AS', '有内容的行', '=IF($C{r}&$D{r}&$E{r}&$F{r}&$G{r}="",IF($O{r}=0,0,ROW()),ROW())', 0, top=1)
    key = lambda cond, sh, a, b: f'=IF({cond},IF(AND($AN{{r}}>={sh}!{a},$AN{{r}}<={sh}!{b}),INT($AN{{r}})*10000+ROW(),""),"")'
    m.col('AO', '费用明细排序', key('AND($Z{r}=1,$I{r}<>0)', '费用月度明细汇总', '$J$2', '$L$2'))
    m.col('AP', '家用明细排序', key('AND($F{r}="家用",$O{r}<>0)', '家用月度明细汇总', '$J$2', '$L$2'))
    m.col('AQ', '国外明细排序', key('AND($F{r}="国外",$O{r}<>0)', '国外费用汇总', '$H$2', '$J$2'))
    m.col('AR', '借款明细排序', key('$AM{r}<>""', '借款汇总', '$H$2', '$J$2'))
    m.guard(45)

    m = Mirror(wb, FN, FE, '自动取《05》成本费用登记表。')
    f = '[2]成本费用登记表!'
    m.col('A', '序号', f'=N({f}A{{r}})')
    m.col('B', '日期', date_of(f + 'B{r}'), date=True)
    for c, s, t in (('C', 'C', '供应商'), ('D', 'D', '费用类别'), ('E', 'E', '摘要'), ('L', 'I', '对应科目'), ('N', 'K', '票据')):
        m.col(c, t, f'={f}{s}{{r}}&""')
    for c, s, t in (('F', 'F', '数量'), ('G', 'G', '单价'), ('H', 'H', '金额')):
        m.col(c, t, f'=N({f}{s}{{r}})')
    m.col('J', '记账金额', '=IF($C{r}="",0,ROUND($H{r},2))')
    m.col('Q', '借方科目', f'=IF($J{{r}}=0,"",IF($L{{r}}<>"",$L{{r}},IF(IFERROR(INDEX({K("W")},MATCH($D{{r}},{K("M")},0)),"")="","管理费用",INDEX({K("W")},MATCH($D{{r}},{K("M")},0)))))')
    m.col('V', '月号', month_no('$B{r}'))
    m.col('X', '凭证累计', '=N(X{p})+IF($Q{r}="",0,1)', 0, top=1)
    m.guard(24)

    m = Mirror(wb, BN, BE, '自动取《05》对账补充行。')
    b = '[2]对账补充行!'
    m.col('A', '序号', f'=N({b}A{{r}})')
    m.col('B', '日期', date_of(b + 'B{r}'), date=True)
    for c, t in (('C', '往来单位'), ('D', '摘要'), ('E', '单位'), ('J', '备注'), ('L', '方向')):
        m.col(c, t, f'={b}{c}{{r}}&""')
    for c, t in (('F', '数量'), ('G', '单价'), ('I', '收付冲减')):
        m.col(c, t, f'=N({b}{c}{{r}})')
    for c, t in (('H', '金额'), ('K', '金额覆盖')):
        m.col(c, t, f'=IF(ISNUMBER({b}{c}{{r}}),{b}{c}{{r}},"")')
    m.col('M', '入账金额', '=IF($C{r}="",0,ROUND(IF($K{r}<>"",$K{r},IF($H{r}<>"",$H{r},$F{r}*$G{r})),2))')
    m.col('X', '往来累计', '=N(X{p})+IF(AND($M{r}=0,$I{r}=0),0,IF($C{r}="",0,1))', 0, top=1)
    m.guard(24)

    m = Mirror(wb, PN, PE, '自动取《05》原料入库计价，并按《02》入库计价接口算出基数和金额。')
    p = '[2]原料入库计价!'
    m.col('A', '序号', f'=N({p}A{{r}})')
    for c, t in (('B', '货主'), ('C', '品种'), ('D', '项目类别'), ('E', '计价方式'), ('G', '方向'), ('K', '备注')):
        m.col(c, t, f'={p}{c}{{r}}&""')
    m.col('F', '单价', f'=N({p}F{{r}})')
    m.col('H', '计价日期', date_of(p + 'H{r}'), date=True)
    for c, t in (('M', '有效'), ('N', '从月号'), ('O', '到月号')):
        m.col(c, t, f'=N({p}{c}{{r}})')
    two = lambda a, b: (f'=IF($M{{r}}<>1,0,IF($D{{r}}="仓储加工",0,SUMIFS({I(a)},{I("B")},$B{{r}},{I("C")},$C{{r}},{I("D")},">="&$N{{r}},{I("D")},"<="&$O{{r}}))'
                        f'+IF($D{{r}}="周转打冷",0,SUMIFS({I(b)},{I("B")},$B{{r}},{I("C")},$C{{r}},{I("D")},">="&$N{{r}},{I("D")},"<="&$O{{r}})))')
    m.col('P', '筐数', two('E', 'F')); m.col('Q', '总重KG', two('G', 'H'))
    m.col('R', '计价基数', '=IF($E{r}="按筐数×单价",$P{r},IF($E{r}="按总重KG×单价",ROUND($Q{r},2),IF($E{r}="按吨位×单价",ROUND(ROUND($Q{r},2)/1000,3),0)))')
    m.col('S', '金额', '=ROUND($R{r}*$F{r},2)')
    item = 'IF($D{r}="仓储加工","仓储费",IF($D{r}="周转打冷","周转费","装卸费"))'
    m.col('T', '借方科目', f'=IF(OR($S{{r}}=0,N($H{{r}})=0),"",IF($G{{r}}="应付","主营业务成本",IFERROR(INDEX({Y("E")},MATCH({item},{Y("B")},0)),"应收账款")))')
    m.col('U', '贷方科目', f'=IF($T{{r}}="","",IF($G{{r}}="应付","应付账款",IFERROR(INDEX({Y("F")},MATCH({item},{Y("B")},0)),"主营业务收入—"&{item})))')
    m.col('V', '月号', month_no('$H{r}'))
    m.col('W', '键', '=IF($M{r}<>1,"",$B{r}&"|"&$C{r}&"|"&$D{r})')
    m.col('X', '凭证累计', '=N(X{p})+IF($T{r}="",0,1)', 0, top=1)
    m.col('Y', '往来累计', '=N(Y{p})+IF($S{r}=0,0,1)', 0, top=1)
    m.guard(25)

    m = Mirror(wb, MN, ME, '自动取《05》手工凭证。')
    h = '[2]手工凭证!'
    m.col('A', '序号', f'=N({h}A{{r}})')
    m.col('B', '日期', date_of(h + 'B{r}'), date=True)
    for c, t in (('C', '凭证字号'), ('D', '摘要'), ('E', '科目'), ('H', '往来单位'), ('I', '业务类型'), ('J', '票据'), ('K', '附单'), ('L', '制单'), ('M', '备注')):
        m.col(c, t, f'={h}{c}{{r}}&""')
    m.col('F', '借方', f'=ROUND(N({h}F{{r}}),2)'); m.col('G', '贷方', f'=ROUND(N({h}G{{r}}),2)')
    m.col('V', '月号', month_no('$B{r}'))
    m.col('X', '凭证累计', '=N(X{p})+IF($E{r}="",0,IF(AND($F{r}=0,$G{r}=0),0,1))', 0, top=1)
    m.guard(24)

    m = Mirror(wb, OPN, OE, '自动取《05》期初余额。')
    o = '[2]期初余额!'
    m.col('B', '科目', f'={o}B{{r}}&""', last=153)
    m.col('D', '期初借方', f'=N({o}D{{r}})', last=153); m.col('E', '期初贷方', f'=N({o}E{{r}})', last=153)
    m.col('H', '资金账户', f'={o}H{{r}}&""'); m.col('I', '期初', f'=N({o}I{{r}})')
    m.col('K', '借款单位', f'={o}K{{r}}&""', last=23); m.col('L', '方向', f'={o}L{{r}}&""', last=23)
    m.col('M', '金额', f'=N({o}M{{r}})', last=23); m.col('N', '备注', f'={o}N{{r}}&""', last=23)
    m.guard(14)

    m = Mirror(wb, KN, KE, '自动取《05》科目表。')
    k = '[2]科目表!'
    for c, t in (('A', '编码'), ('B', '科目名称'), ('C', '类别'), ('D', '方向'), ('E', '报表项目'), ('F', '损益性质'), ('K', '资金账户'), ('M', '费用项目'), ('T', '账户科目'), ('W', '费用科目')):
        m.col(c, t, f'={k}{c}{{r}}&""')
    m.col('X', '损益科目累计', '=N(X{p})+IF($C{r}="损益",1,0)', 0, top=1)
    m.guard(24)

    m = Mirror(wb, YN, YE, '自动取《05》收入成本映射。')
    y = '[2]收入成本映射!'
    for c, t in (('B', '项目'), ('C', '记账类别'), ('E', '借方科目'), ('F', '贷方科目')):
        m.col(c, t, f'={y}{c}{{r}}&""')
    m.guard(6)

    m = Mirror(wb, SN, SE, '自动取《05》库存单价与设置。')
    s = '[2]库存单价与设置!'
    m.col('A', '序号', f'=N({s}A{{r}})')
    m.col('B', '键', f'=IF({s}B{{r}}=0,"",{s}B{{r}}&"|"&{s}C{{r}}&"|"&{s}D{{r}}&"|"&{s}E{{r}})')
    m.col('F', '原料单价', f'=N({s}F{{r}})'); m.col('G', '成品单价', f'=N({s}G{{r}})')
    m.col('H', '单箱净重', f'=IF(ISNUMBER({s}H{{r}}),{s}H{{r}},"")')
    m.guard(8)


# ------------------------------------------------------------------ 02 -> hidden sheets
def business(wb, fin):
    m = Mirror(wb, IFN, IFE, '自动取《02》入库计价接口：每个货主、品种、月份的筐数和重量。')
    a = '[1]入库计价接口!'
    m.col('B', '货主', f'={a}B{{r}}&""'); m.col('C', '品种', f'={a}C{{r}}&""'); m.col('D', '月号', f'=N({a}D{{r}})')
    for c, t in zip('EFGH', ('周转打冷筐', '仓储加工筐', '周转打冷KG', '仓储加工KG')):
        m.col(c, t, f'=N({a}{c}{{r}})')
    m.col('K', '货主', f'={a}K{{r}}&""', last=303); m.col('L', '品种', f'={a}L{{r}}&""', last=303)
    for c, t in zip('MNOP', ('周转筐', '仓储筐', '周转KG', '仓储KG')):
        m.col(c, t, f'=N({a}{c}{{r}})', last=303)
    m.ws['R1'] = f'=N({a}R1)'; m.ws['R2'] = f'=N({a}R2)'; m.ws['S1'] = '组合数'; m.ws['S2'] = '期初物料金额'
    m.guard(16)

    m = Mirror(wb, S1N, S1E, '自动取《02》水果财务取数接口。')
    z = '[1]水果财务取数接口!'
    ws = m.ws
    for c, t in zip('BCDEFGHPQ', ('年月/往来单位', '项目', '数量/应收', '单位/应付', '价税合计', '已收', '备注', '有效', '累计')):
        h = ws[f'{c}4']; h.value = t; h.font = HEAD['font']; h.fill = HEAD['fill']
    ws['Q4'] = 0; ws['Q1'] = f'=MAX($Q$4:$Q${S1E})'
    for r in range(5, S1E):
        s = r - 1
        put(ws, r, 'B', f'=IF({z}B{s}=0,"",{z}B{s})', m.dt); put(ws, r, 'C', f'={z}C{s}&""', m.st)
        for c, sc in (('D', 'D'), ('E', 'E'), ('F', 'G'), ('G', 'H'), ('H', 'I')):
            put(ws, r, c, f'=IF({z}{sc}{s}=0,"",{z}{sc}{s})', m.st)
        put(ws, r, 'P', f'=IF(OR($C{r}="",$C{r}="项目"),0,IF(AND(N($D{r})=0,N($E{r})=0,N($F{r})=0),0,1))', m.st)
        put(ws, r, 'Q', f'=N(Q{r-1})+$P{r}', m.st)
    m.guard(17)

    m = Mirror(wb, S2N, S2E, '按月汇总【往来业务明细】里《02》来的物料、筐子业务；右边是物料销售成本。')
    ws = m.ws
    items = [('物料销售', '02包装', '应收', None, '包/件'), ('筐子销售', '02筐子', '应收', None, '个'), ('包装物料采购入库', '02包装', '应付', None, '包/件'),
             ('周转筐托盘采购入库', '02筐子', '应付', None, '个'), ('装筐费', '02装筐费', '应付', None, '筐'),
             ('筐子租赁费', '02使用费', '应收', '<>*托盘*', '个'), ('托盘租赁费', '02使用费', '应收', '*托盘*', '个')]
    for c, t in zip('BCDEFGHPQ', ('年月', '项目', '数量', '单位', '价税合计', '已收', '备注', '有效', '累计')):
        h = ws[f'{c}4']; h.value = t; h.font = HEAD['font']; h.fill = HEAD['fill']
    ws['Q4'] = 0; ws['Q1'] = f'=MAX($Q$4:$Q${S2E})'
    b = L
    r = 5
    for t, src, way, extra, unit in items:
        for i in range(MON):
            w = f'{b("A")},"{src}",{b("E")},"{way}",' + (f'{b("G")},"{extra}",' if extra else '') + f'{b("C")},">="&$B{r},{b("C")},"<="&EOMONTH($B{r},0)'
            put(ws, r, 'B', f'=EDATE({PR}!$B$2,{i})' if i else f'={PR}!$B$2', m.dt); put(ws, r, 'C', t, m.st)
            put(ws, r, 'D', f'=SUMIFS({b("I")},{w})', m.st); put(ws, r, 'E', unit, m.st)
            put(ws, r, 'F', f'=ROUND(SUMIFS({b("K")},{w}),2)', m.st); put(ws, r, 'H', '收付款看资金日记账', m.st)
            put(ws, r, 'P', f'=IF(AND($D{r}=0,$F{r}=0),0,1)', m.st); put(ws, r, 'Q', f'=N(Q{r-1})+$P{r}', m.st)
            r += 1
    assert r == S2E
    d = '[1]物料成本接口!'
    for c, sc, t in (('W', 'A', '月份'), ('Y', 'C', '发泡网成本'), ('AA', 'E', '其他物料成本'), ('AB', 'F', '合计')):
        h = ws[f'{c}2']; h.value = t; h.font = HEAD['font']; h.fill = HEAD['fill']
        fill(ws, c, 4, 3 + MON, f'=IF({d}{sc}{{r}}=0,"",{d}{sc}{{r}})' if c == 'W' else f'=N({d}{sc}{{r}})', m.dt if c == 'W' else m.st)
    ws['AC2'] = '凭证累计'; ws['AC3'] = 0; ws['AC1'] = f'=MAX($AC$3:$AC${4 + MON})'
    fill(ws, 'AC', 4, 3 + MON, '=N(AC{p})+IF(OR(N($W{r})=0,ROUND($AB{r},2)=0),0,1)', m.st)
    ws['AD2'] = '月号'
    fill(ws, 'AD', 4, 3 + MON, '=IF(N($AC{r})=N($AC{p}),0,YEAR($W{r})*12+MONTH($W{r}))', m.st)
    m.guard(17)

    m = Mirror(wb, IVN, IVE, '自动取《02》库存等级接口。')
    v = '[1]库存等级接口!'
    for c, sc, t in (('B', 'B', '货主'), ('C', 'C', '品种'), ('D', 'D', '等级'), ('E', 'E', '单位'), ('H', 'H', '状态')):
        m.col(c, t, f'={v}{sc}{{r}}&""')
    for c, sc, t in (('F', 'F', '结余数量'), ('K', 'I', '平均重量'), ('L', 'J', '在库成品KG'), ('M', 'K', '成品出库KG'), ('N', 'L', '损耗KG')):
        m.col(c, t, f'=IF({v}{sc}{{r}}="","",{v}{sc}{{r}})')
    m.col('J', '货主累计', f'=N(J{{p}})+IF($B{{r}}="",0,IF(MATCH($B{{r}},$B$4:$B${IVE},0)=ROW()-3,1,0))', 0, top=1)
    m.ws['S1'] = f'=N({v}S1)'
    m.guard(14)


# ------------------------------------------------------------------ settings, voucher directory
BLK = [('进销存', X('Y', 3), '自动A', '进销存', 2), ('资金', J('AK', 3), '自动B', '资金', 2), ('费用', F('X', 3), '自动C', '费用', 2), ('计价', P('X', 3), '自动E', '计价', 2),
       ('手工', M('X', 3), '手工', '手工', 1), ('物料成本', T2('AC', 3), '自动D', '物料成本', 2), ('结转', C('I', 3), '结转', '结转', 1)]


def params(wb):
    ws = wb.create_sheet(PR); ws.sheet_state = 'hidden'
    a = [('起始月', '=IF(N([1]主页!$C$5)=0,DATE(2026,8,1),[1]主页!$C$5)'), ('起始月号', '=YEAR($B$2)*12+MONTH($B$2)'),
         ('年度截止月份', '=IF(AND(N([2]库存单价与设置!$M$5)>=1,N([2]库存单价与设置!$M$5)<=12),INT([2]库存单价与设置!$M$5),12)'),
         ('物料成本借方', f'=IF(IFERROR(INDEX({Y("E")},MATCH("物料销售成本",{Y("B")},0)),"")="","其他业务成本",INDEX({Y("E")},MATCH("物料销售成本",{Y("B")},0)))'),
         ('物料成本贷方', f'=IF(IFERROR(INDEX({Y("F")},MATCH("物料销售成本",{Y("B")},0)),"")="","原材料—包装物料",INDEX({Y("F")},MATCH("物料销售成本",{Y("B")},0)))'),
         ('计价没填日期行数', f'=SUMPRODUCT(({P("S")}<>0)*({P("V")}=0))'),
         ('计价没填日期金额', f'=ROUND(SUMIFS({P("S")},{P("V")},0),2)'),
         ('有计价金额', f'=IF(COUNTIF({P("S")},"<>0")-COUNTBLANK({P("S")})>0,1,0)')]
    ws['A1'] = '全套公用参数（自动）'
    for i, (t, f) in enumerate(a, 2):
        ws.cell(i, 1, t); ws.cell(i, 2, f)
    ws['B2'].number_format = 'yyyy-mm-dd'
    for i, t in enumerate(('凭证来源', '来源行数', '每行分录', '前面累计', '标签', '字号'), 1):
        ws.cell(11, i, t)
    for i, (t, cum, lab, no, n) in enumerate(BLK):
        r = 12 + i
        ws.cell(r, 1, t); ws.cell(r, 2, f'=MAX({cum})'); ws.cell(r, 3, n)
        ws.cell(r, 4, 0 if i == 0 else f'=D{r-1}+B{r-1}*C{r-1}'); ws.cell(r, 5, lab); ws.cell(r, 6, no)
    ws['A19'] = '合计'; ws['D19'] = '=D18+B18*C18'
    for i, t in enumerate(('往来来源', '来源行数', '', '前面累计'), 1):
        ws.cell(21, i, t)
    for i, (t, x) in enumerate((('业务', 'MIN(N([1]往来取数接口!$R$1),%d)' % BUS), ('计价', f'{PN}!$Y$1'), ('资金', f'{JN}!$AJ$1'), ('费用', f'{FN}!$X$1'), ('补充', f'{BN}!$X$1'))):
        r = 22 + i
        ws.cell(r, 1, t); ws.cell(r, 2, '=' + x); ws.cell(r, 4, 0 if i == 0 else f'=D{r-1}+B{r-1}')
    ws['A27'] = '合计'; ws['D27'] = '=D26+B26'
    ws['A30'] = '用到第几行（各报表只扫到这里）'
    for i, (t, x) in enumerate((('资金日记账', f'MIN(ROWS({J("B")}),MAX(1,{JN}!$AS$1-2))'), ('往来业务明细', f'MIN(ROWS({L("B")}),$D$27+1)'), ('记账凭证', f'MIN(ROWS({V("B")}),$D$19+1)')), 31):
        ws.cell(i, 1, t); ws.cell(i, 2, '=' + x)
    ws.column_dimensions['A'].width = 20; ws.column_dimensions['B'].width = 24
    for row in ws.iter_rows():
        for c in row: c.font = BODY
    return ws


# ------------------------------------------------------------------ 进销存对接
def bridge(wb):
    ws = wb[XN]
    st = {c: ws.cell(4, c)._style for c in range(1, 23)}
    tot = {c: ws.cell(306, c)._style for c in range(1, 23)}
    h = ws.row_dimensions[4].height
    wipe(ws, 4)
    for k in [k for k in ws.row_dimensions if k > 306]: del ws.row_dimensions[k]
    ws['A2'] = ('★ 全部按【含税金额】记账。分录①＝借方科目，分录②＝贷方科目。科目由《05》【收入成本映射】按项目自动指定。'
                '仓储费、周转费、装卸费：《05》【原料入库计价】填了单价就按那边记账，这里自动改成「不记账」，不会重复。')
    n1, n2 = f'{S1N}!$Q$1', f'{S2N}!$Q$1'
    q1, q2 = f'{S1N}!$Q$4:$Q${S1E}', f'{S2N}!$Q$4:$Q${S2E}'
    g = lambda c: f'=IF($B{{r}}="","",IF($B{{r}}="01水果",INDEX({S1N}!${c}$5:${c}${S1E},$W{{r}}),INDEX({S2N}!${c}$5:${c}${S2E},$W{{r}})))'
    f = {'A': '=IF($B{r}="","",ROW()-3)',
         'B': f'=IF(ROW()-3<={n1},"01水果",IF(ROW()-3<={n1}+{n2},"02物料",""))',
         'C': g('B'), 'D': g('C'), 'E': g('D'), 'F': g('E'), 'G': g('F'), 'H': g('G'), 'V': g('H'),
         'I': (f'=IF($B{{r}}="","",IF(OR($D{{r}}="客户应收",$D{{r}}="成品销售款",$D{{r}}="公司购买果品款",$D{{r}}="筐子销售款",$D{{r}}="物料销售款"),"客户往来",'
               f'IF(AND({PR}!$B$9=1,OR($D{{r}}="仓储费",$D{{r}}="周转费",$D{{r}}="装卸费")),"不记账",IFERROR(INDEX({Y("C")},MATCH($D{{r}},{Y("B")},0)),"不记账"))))'),
         'K': '=IF(OR($B{r}="",$I{r}="不记账",$I{r}="客户往来"),0,ROUND(N($G{r}),2))',
         'M': (f'=IF($K{{r}}=0,"",IF(IFERROR(INDEX({Y("F")},MATCH($D{{r}},{Y("B")},0)),"")="","",INDEX({Y("E")},MATCH($D{{r}},{Y("B")},0))))'),
         'N': '=IF($M{r}="","",$K{r})',
         'P': f'=IF($M{{r}}="","",INDEX({Y("F")},MATCH($D{{r}},{Y("B")},0)))',
         'R': '=IF($P{r}="","",$K{r})',
         'W': f'=IF($B{{r}}="","",IF($B{{r}}="01水果",MATCH(ROW()-4,{q1},1),MATCH(ROW()-4-{n1},{q2},1)))',
         'X': '=IF($M{r}="",0,YEAR($C{r})*12+MONTH($C{r}))',
         'Y': '=N(Y{p})+IF($M{r}="",0,1)'}
    for r in range(4, XE):
        for c in range(1, 23):
            k = CL(c)
            put(ws, r, c, f[k].format(r=r, p=r - 1) if k in f else None, st[c])
        for k in 'WXY':
            put(ws, r, k, f[k].format(r=r, p=r - 1))
        if h: ws.row_dimensions[r].height = h
    for i, t in (('W', '位置'), ('X', '月号')): ws[f'{i}3'] = t
    ws['Y2'] = '凭证累计'; ws['Y3'] = 0; ws['Y1'] = f'=MAX($Y$3:$Y${XE})'
    for c in range(1, 23): put(ws, XE, c, None, tot[c])
    ws[f'D{XE}'] = '合计'
    for c in 'GHKNR':
        ws[f'{c}{XE}'] = f'=ROUND(SUM({c}4:{c}{XE - 1}),2)'
    for c in ('J', 'L', 'O', 'Q', 'S', 'T', 'U', 'W', 'X', 'Y'):
        ws.column_dimensions[c].hidden = True
    ws.auto_filter.ref = f'A3:V{XE - 1}'
    ws.conditional_formatting = ConditionalFormattingList()
    ws.data_validations = DataValidationList()


# ------------------------------------------------------------------ 往来业务明细
def ledger(wb):
    ws = wb[LN]
    st = {c: copy.copy(ws.cell(5, c)._style) for c in range(1, 25)}
    d0 = ws['C5'].number_format
    h = ws.row_dimensions[5].height
    wipe(ws, 4)
    for k in [k for k in ws.row_dimensions if k > 3]: del ws.row_dimensions[k]
    a = '[1]往来取数接口!'
    p = lambda c: f'INDEX({P(c)},$AC{{r}})'
    j = lambda c: f'INDEX({J(c)},$AC{{r}})'
    e = lambda c: f'INDEX({F(c)},$AC{{r}})'
    b = lambda c: f'INDEX({B(c)},$AC{{r}})'
    # column: (business line from 02, price line, cash line, expense line, extra line)
    src = {'A': (f'{a}A{{r}}&""', '"03计价"', '"03资金"', '"03费用应计"', '"03补充"'),
           'B': (f'{a}B{{r}}', '$AC{r}+3', '$AC{r}+3', '$AC{r}+3', '$AC{r}+3'),
           'C': (f'N({a}C{{r}})', f'N({p("H")})', f'N({j("B")})', f'N({e("B")})', f'N({b("B")})'),
           'D': (f'{a}D{{r}}&""', p('B'), j('E'), e('C'), b('C')),
           'E': (f'{a}E{{r}}&""', f'IF({p("G")}="应付","应付","应收")', j('W'), '"应付"', f'IF({b("L")}="应付","应付","应收")'),
           'F': (f'{a}F{{r}}&""', p('D'), j('F'), e('D'), b('D')),
           'G': (f'{a}G{{r}}&""', p('C'), j('D'), e('E'), '""'),
           'H': (f'{a}H{{r}}&""', f'IF({p("E")}="按筐数×单价","筐",IF({p("E")}="按总重KG×单价","KG","吨"))', '""', '""', b('E')),
           'I': (f'N({a}I{{r}})', p('R'), '""', e('F'), b('F')),
           'J': (f'N({a}J{{r}})', p('F'), '""', e('G'), b('G')),
           'K': (f'ROUND(N({a}K{{r}}),2)', p('S'), f'IF($E{{r}}="应收",{j("I")},{j("H")})', e('J'), b('M')),
           'L': ('""', '""', f'-IF($E{{r}}="应收",{j("H")},{j("I")})', '""', f'-{b("I")}'),
           'N': (f'{a}L{{r}}&""', f'IF($C{{r}}=0,"计价日期未填；筛选时保留此项",{p("K")})', j('L'), '"实际付款以资金日记账为准，不重复使用本单已付金额"', b('J')),
           'O': (f'{a}M{{r}}&""', '""', '"资金日记账第"&$B{r}&"行"', e('N'), '""'),
           'P': ('""', '""', j('C'), '""', '""')}
    cum = f'CHOOSE($AB{{r}}-1,{P("Y", 3)},{J("AJ", 3)},{F("X", 3)},{B("X", 3)})'
    tpl = {}
    for k, (one, *four) in src.items():
        rest = f'CHOOSE($AB{{r}}-1,{",".join(four)})'
        tpl[k] = (f'=IF($AB{{r}}="","",IF($AB{{r}}=1,{one},{rest}))', f'=IF($AB{{r}}="","",{rest})')
    same = lambda t: (t, t)
    tpl['M'] = same('=IF($AB{r}="","",ROUND(N($K{r})+N($L{r}),2))')
    tpl['V'] = same('=IF($AB{r}="","",IF($AB{r}=3,"",IF($E{r}="应付",-$K{r},$K{r})))')
    tpl['W'] = same('=IF($AB{r}="","",IF($AB{r}=3,IF($E{r}="应收",-$M{r},$M{r}),IF($AB{r}=5,IF($E{r}="应付",$L{r},-$L{r}),"")))')
    tpl['Y'] = same(f'=IF($AB{{r}}="","",IF($A{{r}}<>"02筐子","",IF($E{{r}}<>"应收",0,ROUND($I{{r}}*IFERROR(SUMIFS({L("K")},{L("A")},"02筐子",{L("E")},"应付",{L("G")},$G{{r}})'
                    f'/SUMIFS({L("I")},{L("A")},"02筐子",{L("E")},"应付",{L("G")},$G{{r}}),0),2))))')
    tpl['AB'] = same(f'=IF(ROW()-3>{PR}!$D$27,"",MATCH(ROW()-4,{PR}!$D$22:$D$26,1))')
    tpl['AC'] = same(f'=IF($AB{{r}}="","",IF($AB{{r}}=1,ROW()-3,MATCH(ROW()-4-INDEX({PR}!$D$22:$D$26,$AB{{r}}),{cum},1)))')
    st1 = {'往': '往来对账单', '收': '应收账款对账单', '付': '应付账款对账单'}
    rng = lambda n: f'OR($C{{r}}=0,AND($C{{r}}>={n}!$M$2,$C{{r}}<={n}!$M$3))'
    day = 'IF($C{r}>0,$C{r},2958465)*100000+ROW()'
    com = {'Q': f'=N(Q{{p}})+IF($D{{r}}="",0,IF(MATCH($D{{r}},$D$4:$D${LE},0)=ROW()-3,1,0))',
           'R': f'=IF($D{{r}}="","",IF($D{{r}}<>往来对账单!$B$2,"",IF({rng("往来对账单")},IF($A{{r}}="03资金","资金|"&$B{{r}},$E{{r}}&"|"&$F{{r}}&"|"&$G{{r}}&"|"&$H{{r}}&"|"&TEXT($J{{r}},"0.########")),"")))',
           'AA': f'=IF($R{{r}}="","",IF(往来对账单!$M$5=0,"",MAX($C{{r}},IFERROR(N(INDEX($AA{{q}}:$AA${LE},MATCH($R{{r}},$R{{q}}:$R${LE},0))),0))))',
           'S': f'=IF($R{{r}}="","",IF(往来对账单!$M$5=0,{day},IF(MATCH($R{{r}},$R$4:$R${LE},0)<>ROW()-3,"",IF($AA{{r}}>0,$AA{{r}},2958465)*100000+ROW())))',
           'X': f'=IF($R{{r}}="","",IF(往来对账单!$M$5=0,$S{{r}},INDEX($S$4:$S${LE},MATCH($R{{r}},$R$4:$R${LE},0))))',
           'T': f'=IF($D{{r}}="","",IF(OR($D{{r}}<>应收账款对账单!$B$2,$E{{r}}<>"应收"),"",IF({rng("应收账款对账单")},{day},"")))',
           'U': f'=IF($D{{r}}="","",IF(OR($D{{r}}<>应付账款对账单!$B$2,$E{{r}}<>"应付"),"",IF({rng("应付账款对账单")},{day},"")))'}
    hid = ws['Q3']._style
    for r in range(4, LE):
        z = 0 if r < 4 + BUS else 1
        for c in range(1, 17):
            put(ws, r, c, tpl[CL(c)][z].format(r=r), st[c])
        for k in ('V', 'W', 'Y', 'AB', 'AC'):
            put(ws, r, k, tpl[k][z].format(r=r))
        for k, t in com.items():
            put(ws, r, k, t.format(r=r, p=r - 1, q=r + 1))
    for c in range(1, 17):
        ws.cell(LE, c).fill = PatternFill('solid', fgColor='FFBFBFBF')
    ws.cell(LE, 1).value = '↑ 扩容时在这一行上方插行，再把上一行往下拖满'
    ws['A1'] = '往来业务明细 · 每笔往来业务可追溯（全部自动，勿手工改）'
    ws['A2'] = (f'销售、有价领用、仓储/装卸/周转费计应收；采购、费用应计计应付；收付款只取《05》资金日记账里往来分类为应收/应付的行（定金、押金、借款、货款）。K 发生额＋L 收付冲减＝M 本笔增减。'
                '一笔接一笔连着排：先业务单据，再仓储计价、资金收付、费用登记、对账补充；点表头筛选可以只看某一家。')
    ws['Q1'] = f'=MAX($Q$4:$Q${LE})'
    ws['Q3'] = 0                       # numeric start of the running count (hidden column)
    for k, t in (('Y', '筐子成本'), ('AB', '来源号'), ('AC', '源位置'), ('AA', '合并最后日期')):
        ws[f'{k}3'] = t; ws[f'{k}3']._style = copy.copy(hid)
    for c in ['Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC']:
        ws.column_dimensions[c].hidden = True
    ws.auto_filter.ref = f'A3:P{LE - 1}'
    ws.conditional_formatting = ConditionalFormattingList()
    ws.data_validations = DataValidationList()


# ------------------------------------------------------------------ 记账凭证
def vouchers(wb):
    ws = wb[VN]
    st = {c: copy.copy(ws.cell(4, c)._style) for c in range(1, 17)}
    tot = {c: copy.copy(ws.cell(10842, c)._style) for c in range(1, 17)}
    wipe(ws, 4)
    for k in [k for k in ws.row_dimensions if k > 3]: del ws.row_dimensions[k]
    ws['A1'] = '记 账 凭 证（全部自动生成）'
    ws['A2'] = ('自动A＝业务单据按月汇总，自动B＝资金日记账，自动C＝费用登记，自动E＝仓储/周转/装卸计价，手工＝《05》【手工凭证】，自动D＝物料销售成本，结转＝每月、每年自动结转损益。'
                '一笔接一笔连着排，点表头筛选就能只看某个月、某个科目。要手工做的凭证请到《05》【手工凭证】录，不要在这里改。')
    ch = lambda *a: '=IF($Q{r}="","",CHOOSE($Q{r},' + ','.join(a) + '))'
    ix = lambda rng: f'INDEX({rng},$R{{r}})'
    side = lambda a, b: f'IF($S{{r}}=0,{a},{b})'
    seven = ','.join(b[1] for b in BLK)
    f = {'A': f'=IF(ROW()-3>{PR}!$D$19,"",ROW()-3)',
         'Q': f'=IF($A{{r}}="","",MATCH($A{{r}}-1,{PR}!$D$12:$D$18,1))',
         'S': f'=IF($Q{{r}}="","",MOD($A{{r}}-1-INDEX({PR}!$D$12:$D$18,$Q{{r}}),INDEX({PR}!$C$12:$C$18,$Q{{r}})))',
         'R': f'=IF($Q{{r}}="","",MATCH(INT(($A{{r}}-1-INDEX({PR}!$D$12:$D$18,$Q{{r}}))/INDEX({PR}!$C$12:$C$18,$Q{{r}})),CHOOSE($Q{{r}},{seven}),1))',
         'B': ch(ix(X('C')), ix(J('B')), ix(F('B')), ix(P('H')), ix(M('B')), f'EOMONTH({ix(T2("W"))},0)', ix(C('F'))),
         'C': f'=IF($Q{{r}}="","",IF(AND($Q{{r}}=5,INDEX({M("C")},MIN($R{{r}},{MCAP}))<>""),INDEX({M("C")},MIN($R{{r}},{MCAP})),"记-"&TEXT($B{{r}},"YYYYMM")&"-"&INDEX({PR}!$F$12:$F$18,$Q{{r}})))',
         'D': ch(f'{ix(X("D"))}&" "&TEXT($B{{r}},"YYYY年M月")&" 自动结转"', ix(J('D')), ix(F('E')), f'{ix(P("B"))}&" "&{ix(P("C"))}&" "&{ix(P("D"))}', ix(M('D')),
                 '"结转物料销售成本 "&TEXT($B{r},"YYYY年M月")', ix(C('G'))),
         'E': ch(side(ix(X('M')), ix(X('P'))), side(ix(J('N')), ix(J('Q'))), side(ix(F('Q')), '"应付账款"'), side(ix(P('T')), ix(P('U'))), ix(M('E')),
                 side(f'{PR}!$B$5', f'{PR}!$B$6'), ix(C('C'))),
         'T': f'=IF($Q{{r}}="","",IFERROR(MATCH($E{{r}},{K("B")},0),0))',
         'F': f'=IF(N($T{{r}})=0,"",INDEX({K("A")},$T{{r}}))', 'G': f'=IF(N($T{{r}})=0,"",INDEX({K("E")},$T{{r}}))',
         'H': ch(side(ix(X('K')), '0'), side(ix(J('O')), '0'), side(ix(F('J')), '0'), side(ix(P('S')), '0'), ix(M('F')), side(f'ROUND({ix(T2("AB"))},2)', '0'), ix(C('D'))),
         'I': ch(side('0', ix(X('K'))), side('0', ix(J('O'))), side('0', ix(F('J'))), side('0', ix(P('S'))), ix(M('G')), side('0', f'ROUND({ix(T2("AB"))},2)'), ix(C('E'))),
         'J': ch('""', ix(J('E')), ix(F('C')), ix(P('B')), ix(M('H')), '""', '""'),
         'K': ch(ix(X('D')), ix(J('F')), ix(F('D')), ix(P('D')), ix(M('I')), '"物料销售成本"', '"结转损益"'),
         'L': f'=IF($Q{{r}}=3,INDEX({F("N")},$R{{r}}),IF($Q{{r}}=5,INDEX({M("J")},$R{{r}}),""))',
         'M': f'=IF($Q{{r}}=5,INDEX({M("K")},$R{{r}}),"")',
         'N': f'=IF($Q{{r}}="","",IF($Q{{r}}=5,INDEX({M("L")},$R{{r}}),"系统"))',
         'O': f'=IF($Q{{r}}="","",INDEX({PR}!$E$12:$E$18,$Q{{r}}))',
         'P': f'=IF($Q{{r}}=5,INDEX({M("M")},$R{{r}}),"")'}
    cols = [CL(c) for c in range(1, 21)]
    for r in range(4, VE):
        for i, k in enumerate(cols, 1):
            put(ws, r, i, f[k].format(r=r), st.get(i))
    hd = ws['P3']._style
    for k, t in (('Q', '来源号'), ('R', '源位置'), ('S', '借贷'), ('T', '科目位置')):
        ws[f'{k}3'] = t; ws[f'{k}3']._style = copy.copy(hd); ws.column_dimensions[k].hidden = True
    for c in range(1, 17): put(ws, VE, c, None, tot[c])
    # totals stand on top, out of the way of filters and of later expansion
    for m in [m for m in ws.merged_cells.ranges if m.min_row == 1]:
        ws.merged_cells.remove(m)
    ws.merge_cells('A1:F1')
    for c in range(7, 17): put(ws, 1, c, None, copy.copy(tot[c]))
    ws['G1'] = '合计（跟着筛选变）'
    ws['H1'] = f'=ROUND(SUBTOTAL(109,H$4:H${VE - 1}),2)'; ws['I1'] = f'=ROUND(SUBTOTAL(109,I$4:I${VE - 1}),2)'
    ws['J1'] = f'=IF(ROUND(SUM(H$4:H${VE - 1})-SUM(I$4:I${VE - 1}),2)=0,"✔ 借贷平衡","✘ 借贷差 "&TEXT(SUM(H$4:H${VE - 1})-SUM(I$4:I${VE - 1}),"#,##0.00"))'
    ws[f'A{VE}'] = '↑ 扩容时在这一行上方插行，再把上一行往下拖满'
    ws.auto_filter.ref = f'A3:P{VE - 1}'
    ws.conditional_formatting = ConditionalFormattingList()
    ws.data_validations = DataValidationList()


# ------------------------------------------------------------------ monthly / yearly closing
def closing(wb):
    """net amount of every profit-and-loss account per month from the source blocks (not from the voucher list, so nothing is circular)"""
    ws = wb.create_sheet(EN); ws.sheet_state = 'hidden'
    a1, a2 = 5, 4 + ACC
    ry, ri, rc, rp, rb, rk, ra, rm = a2 + 1, a2 + 2, a2 + 3, a2 + 4, a2 + 5, a2 + 6, a2 + 7, a2 + 8     # 45.. 52
    last = CL(3 + MON)
    ws['A1'] = '每月损益自动结转的底表（自动）'
    ws['A2'] = '最后有业务的月号'
    ws['B2'] = f'=MAX(MAX({J("V")}),MAX({X("X")}),MAX({F("V")}),MAX({P("V")}),MAX({M("V")}),MAX({T2("AD")}))'
    ws['C2'] = '月号'; ws['C3'] = '月份'; ws['C4'] = '要不要算'
    for i in range(MON):
        c = CL(4 + i)
        ws[f'{c}2'] = f'={PR}!$B$3+{i}'; ws[f'{c}3'] = f'=EDATE({PR}!$B$2,{i})'; ws[f'{c}3'].number_format = 'yyyy-mm'
        ws[f'{c}4'] = f'=IF({c}$2<=$B$2,1,0)'
    for r in range(a1, a2 + 1):
        k = r - a1 + 1
        ws[f'A{r}'] = k
        ws[f'B{r}'] = f'=IF($A{r}>{KN}!$X$1,"",INDEX({K("B")},MATCH($A{r}-1,{K("X", 3)},1)))'
        at = lambda col: f'INDEX({K(col)},MATCH($A{r}-1,{K("X", 3)},1))'
        ws[f'C{r}'] = f'=IF($B{r}="","",IF({at("F")}="收入","收入",IF({at("F")}="费用","费用",IF({at("D")}="贷","收入","费用"))))'
    ws[f'B{ry}'] = '本年利润'; ws[f'C{ry}'] = '直接记到本年利润的'

    def two(amt_c, acc_c, amt_d, acc_d, v, r, c):
        return f'SUMIFS({amt_c},{acc_c},$B{r},{v},{c}$2)-SUMIFS({amt_d},{acc_d},$B{r},{v},{c}$2)'
    for r in range(a1, ry + 1):
        for i in range(MON):
            c = CL(4 + i)
            ws[f'{c}{r}'] = (f'=IF(OR($B{r}="",{c}$4=0),0,ROUND({two(J("O"), J("Q"), J("O"), J("N"), J("V"), r, c)}+{two(X("K"), X("P"), X("K"), X("M"), X("X"), r, c)}'
                             f'-SUMIFS({F("J")},{F("Q")},$B{r},{F("V")},{c}$2)+{two(P("S"), P("U"), P("S"), P("T"), P("V"), r, c)}'
                             f'+{two(M("G"), M("E"), M("F"), M("E"), M("V"), r, c)}+IF($B{r}={PR}!$B$6,{c}${rm},0)-IF($B{r}={PR}!$B$5,{c}${rm},0),2))')
    for t, r in (('收入类合计', ri), ('成本费用类合计', rc), ('本月利润', rp), ('年结前本年利润余额', rb), ('年度结转额', rk), ('年结后余额', ra), ('物料销售成本', rm)):
        ws[f'B{r}'] = t
    ws[f'C{ra}'] = f'=ROUND(SUMIFS({O("E")},{O("B")},"本年利润")-SUMIFS({O("D")},{O("B")},"本年利润"),2)'
    for i in range(MON):
        c, p = CL(4 + i), CL(3 + i)
        ws[f'{c}{ri}'] = f'=ROUND(SUMIF($C${a1}:$C${a2},"收入",{c}${a1}:{c}${a2}),2)'
        ws[f'{c}{rc}'] = f'=ROUND(-SUMIF($C${a1}:$C${a2},"费用",{c}${a1}:{c}${a2}),2)'
        ws[f'{c}{rp}'] = f'=ROUND({c}{ri}-{c}{rc},2)'
        ws[f'{c}{rb}'] = f'=ROUND({p}{ra}+{c}{rp}+{c}{ry},2)'
        ws[f'{c}{rk}'] = f'=IF(AND({c}$4=1,MONTH({c}$3)={PR}!$B$4),{c}{rb},0)'
        ws[f'{c}{ra}'] = f'=ROUND({c}{rb}-{c}{rk},2)'
        ws[f'{c}{rm}'] = f'=ROUND(SUMIFS({T2("AB")},{T2("W")},{c}$3),2)'
    # what is left on the profit-and-loss accounts in the finished voucher list
    z = CL(4 + MON)
    ws[f'{z}4'] = '结转后余额（应为 0）'
    for r in range(a1, a2 + 1):
        ws[f'{z}{r}'] = f'=IF($B{r}="",0,ABS(ROUND(SUMIFS({V("I")},{V("E")},$B{r})-SUMIFS({V("H")},{V("E")},$B{r}),2)))'
    ws[f'{z}{ry}'] = f'=ROUND(SUM({z}{a1}:{z}{a2}),2)'
    ws.column_dimensions['B'].width = 26
    m = Mirror(wb, CN, CE, '结转分录清单（自动）：每个月 40 个损益科目＋本年利润 2 行＋年度结转 2 行，金额为 0 的不出凭证。')
    c = m.ws
    grid = f'{EN}!$D${a1}:${last}${rk}'
    m.col('A', '月序', '=INT((ROW()-4)/44)+1'); m.col('B', '行序', '=MOD(ROW()-4,44)+1')
    m.col('J', '净额(贷正)', (f'=IF($B{{r}}<=40,INDEX({grid},$B{{r}},$A{{r}}),IF($B{{r}}=41,INDEX({grid},{ri - a1 + 1},$A{{r}}),IF($B{{r}}=42,INDEX({grid},{rc - a1 + 1},$A{{r}}),INDEX({grid},{rk - a1 + 1},$A{{r}}))))'))
    m.col('C', '科目', f'=IF($J{{r}}=0,"",IF($B{{r}}<=40,INDEX({EN}!$B${a1}:$B${a2},$B{{r}}),IF($B{{r}}=44,"利润分配—未分配利润","本年利润")))')
    # accounts: turn the balance round; 41 income -> credit, 42 costs -> debit, 43 debit 本年利润, 44 credit 未分配利润
    m.col('D', '借方', '=IF($J{r}=0,0,IF(OR($B{r}=41,$B{r}=44),MAX(-$J{r},0),MAX($J{r},0)))')
    m.col('E', '贷方', '=IF($J{r}=0,0,IF(OR($B{r}=41,$B{r}=44),MAX($J{r},0),MAX(-$J{r},0)))')
    m.col('F', '日期', f'=IF($J{{r}}=0,"",EOMONTH(INDEX({EN}!$D$3:${last}$3,$A{{r}}),0))', date=True)
    m.col('G', '摘要', '=IF($J{r}=0,"",IF($B{r}>=43,"年度结转本年利润 ","结转 ")&TEXT($F{r},"YYYY年M月")&IF($B{r}>=43,""," 损益"))')
    m.col('I', '累计', '=N(I{p})+IF($J{r}=0,0,1)', 0, top=1)
    m.guard(10)
    return dict(a1=a1, a2=a2, ry=ry, ri=ri, rc=rc, rp=rp, rb=rb, rk=rk, ra=ra, rm=rm, last=last, left=f'{EN}!${CL(4 + MON)}${ry}')


# ------------------------------------------------------------------ ranges of sheets that keep their formulas
def remap(ws, extra=None):
    whole = {'资金日记账': (JN, 4003, JE), '往来业务明细': (LN, 19003, LE), '记账凭证': (VN, 10841, VE), '科目表': (KN, 203, KE), '收入成本映射': (YN, 83, YE),
             '成本费用登记表': (FN, 303, FE), '科目余额表': ('科目余额表', 153, 204)}

    def fn(ext, sh, c1, r1, c2, r2, d):
        if sh in whole:
            n, o, e = whole[sh]
            if c2 and r2 == o:
                return ref(n, c1, r1, c2, e, d)
            if sh == '往来业务明细' and c1 == 'Q' and r1 == 19003 and not c2:
                return f'{LN}!$Q$1'
            if n != sh:
                return ref(n, c1, r1, c2, r2, d)
        if sh == '期初余额':
            return ref(OPN, c1, r1, c2, OE if c2 else None, d)
        if sh == '对接源_02物料' and c1 in ('W', 'Y', 'AA', 'AB') and r2 == 27:
            return ref(S2N, c1, r1, c2, 4 + MON, d)
        return None
    for x in ws._cells.values():
        v = getattr(x, '_value', None)
        if isinstance(v, str) and v.startswith('='):
            v = refs(v, fn)
            x._value = extra(v) if extra else v


# ------------------------------------------------------------------ cash reports
def lists(wb):
    """units / expense items that occur in each cash report, as running counts"""
    ws = wb.create_sheet(UL); ws.sheet_state = 'hidden'; ws.freeze_panes = 'B4'
    ws['A1'] = '资金报表用的单位、项目清单（自动）'
    def head(c, t):
        ws[f'{c}2'] = t; ws[f'{c}2'].font = HEAD['font']; ws[f'{c}2'].fill = HEAD['fill']; ws[f'{c}3'] = 0
    n = 3 + UMAX
    ws['A2'] = '往来单位'; ws['A2'].font = HEAD['font']; ws['A2'].fill = HEAD['fill']
    for r in range(4, n + 1):
        put(ws, r, 1, f'=IF(ROW()-3>{JN}!$AH$1,"",INDEX({J("E")},MATCH(ROW()-4,{J("AH", 3)},1)))')
    for i in range(UOPEN):
        o = f'{OPN}!$K${4 + i}'
        put(ws, n + 1 + i, 1, f'=IF(OR({o}="",N({OPN}!$M${4 + i})=0),"",IF(COUNTIF({J("E")},{o})+COUNTIF({OPN}!$K$3:$K${3 + i},{o})>0,"",{o}))')
    d = lambda sh, a, b: f'{J("B")},">="&{sh}!{a},{J("B")},"<="&{sh}!{b}'
    e = f'{J("E")},$A{{r}}'
    late = f'{J("AN")},"<="&借款汇总!$J$2'
    U_ = {'B': ('收入', f'COUNTIFS({e},{J("F")},"<>账户互转",{J("H")},"<>0",{d("收入月度汇总", "$H$2", "$J$2")})'),
          'C': ('支出', f'COUNTIFS({e},{J("F")},"<>账户互转",{J("I")},"<>0",{d("支出月度汇总", "$H$2", "$J$2")})'),
          'D': ('家用支出', f'COUNTIFS({e},{J("F")},"家用",{J("I")},"<>0",{d("家用月度支出汇总", "$H$2", "$J$2")})'),
          'E': ('家用明细', f'COUNTIFS({e},{J("F")},"家用",{J("O")},"<>0",{d("家用月度明细汇总", "$J$2", "$L$2")})'),
          'F': ('国外', f'COUNTIFS({e},{J("F")},"国外",{J("O")},"<>0",{d("国外费用汇总", "$H$2", "$J$2")})'),
          'G': ('借入', f'COUNTIFS({e},{J("AM")},"借入",{late})+COUNTIFS({e},{J("AM")},"我方还款",{late})+COUNTIFS({OPN}!$K$4:$K$23,$A{{r}},{OPN}!$L$4:$L$23,"<>借出",{OPN}!$M$4:$M$23,"<>0")'),
          'H': ('借出', f'COUNTIFS({e},{J("AM")},"借出",{late})+COUNTIFS({e},{J("AM")},"对方还款",{late})+COUNTIFS({OPN}!$K$4:$K$23,$A{{r}},{OPN}!$L$4:$L$23,"借出",{OPN}!$M$4:$M$23,"<>0")'),
          'I': ('有收入但不在往来明细', f'IF(COUNTIF({L("D")},$A{{r}})>0,0,COUNTIFS({e},{J("H")},"<>0"))')}
    for c, (t, f) in U_.items():
        head(c, t); ws[f'{c}1'] = f'=MAX({c}$3:{c}${UE})'
        for r in range(4, UE):
            put(ws, r, c, (f'=N({c}{{p}})+IF($A{{r}}="",0,IF({f}>0,1,0))').format(r=r, p=r - 1))
    ws['M2'] = '费用项目'; ws['M2'].font = HEAD['font']; ws['M2'].fill = HEAD['fill']
    for r in range(4, ILE):
        put(ws, r, 'M', f'=IF(ROW()-3>{JN}!$AI$1,"",INDEX({J("Y")},MATCH(ROW()-4,{J("AI", 3)},1)))')
    y = f'{J("Y")},$M{{r}}'
    I_ = {'N': ('费用支出', f'COUNTIFS({y},{J("Z")},1,{J("I")},"<>0",{d("费用月度支出汇总", "$H$2", "$J$2")})'),
          'O': ('费用明细', f'COUNTIFS({y},{J("Z")},1,{J("I")},"<>0",{d("费用月度明细汇总", "$J$2", "$L$2")})'),
          'P': ('家用支出', f'COUNTIFS({y},{J("F")},"家用",{J("I")},"<>0",{d("家用月度支出汇总", "$H$2", "$J$2")})'),
          'Q': ('家用明细', f'COUNTIFS({y},{J("F")},"家用",{J("O")},"<>0",{d("家用月度明细汇总", "$J$2", "$L$2")})')}
    for c, (t, f) in I_.items():
        head(c, t); ws[f'{c}1'] = f'=MAX({c}$3:{c}${ILE})'
        for r in range(4, ILE):
            put(ws, r, c, (f'=N({c}{{p}})+IF($M{{r}}="",0,IF({f}>0,1,0))').format(r=r, p=r - 1))
    ws.cell(UE, 1, '↑ 扩容时在这一行上方插行'); ws.cell(ILE, 13, '↑')


def unit_list(c, k):
    """k-th unit of report column c; k is an expression"""
    return f'=IF({k}>{UL}!${c}$1,"",INDEX({UL}!$A$4:$A${UE},MATCH({k}-1,{UL}!${c}$3:${c}${UE},1)))'


def item_list(c, k):
    return f'=IF({k}>{UL}!${c}$1,"",INDEX({UL}!$M$4:$M${ILE},MATCH({k}-1,{UL}!${c}$3:${c}${ILE},1)))'


def setf(ws, c, r1, r2, tpl):
    """replace a formula column and keep the look"""
    for r in range(r1, r2 + 1):
        ws[f'{c}{r}'].value = tpl.format(r=r) if '{r}' in tpl else tpl


def swap(ws, a, b, c1=1, c2=99, r1=1, r2=99999):
    for (r, c), x in ws._cells.items():
        if r1 <= r <= r2 and c1 <= c <= c2 and isinstance(getattr(x, '_value', None), str) and a in x._value:
            x._value = x._value.replace(a, b)


YEARS = '"' + ','.join(str(y) for y in range(2024, 2036)) + '"'


def cash(wb):
    a, b, f = wb['收入月度汇总'], wb['支出月度汇总'], wb['费用月度支出汇总']
    b['J2'].value = a['J2'].value
    b['J2'].number_format = a['J2'].number_format
    for ws, c, last in ((a, 'B', 306), (b, 'C', 306)):
        wipe(ws, 1, None, 23); trim(ws, 307)
        setf(ws, 'A', 7, last, unit_list(c, 'ROW()-6'))
    wipe(f, 1, None, 23); trim(f, 207)
    setf(f, 'A', 7, 206, item_list('N', 'ROW()-6'))
    # expense detail
    d = wb['费用月度明细汇总']
    keep = {k: v for k, v in d._cells.items() if k[1] == 19}
    wipe(d, 1, None, 15); d._cells.update(keep); trim(d, 2006)
    setf(d, 'A', 7, 206, item_list('O', 'ROW()-6'))
    d['S5'].value = f'=COUNT({J("AO")})'
    pos = lambda c, n: f'=IF(ROW()-{n}>{{}},"",MOD(SMALL({J(c)},ROW()-{n}),10000))'
    setf(d, 'S', 7, 2006, pos('AO', 6).replace('{}', '$S$5'))
    swap(d, '">0"', '"<>0"', c1=2, c2=2)
    d.column_dimensions['S'].hidden = True
    # household
    h = wb['家用月度支出汇总']
    wipe(h, 1, None, 16); trim(h, 264)
    setf(h, 'A', 9, 58, unit_list('D', 'ROW()-8')); setf(h, 'A', 64, 263, item_list('P', 'ROW()-63'))
    g = wb['家用月度明细汇总']
    keep = {k: v for k, v in g._cells.items() if k[1] == 24}
    wipe(g, 1, None, 17); g._cells.update(keep); trim(g, 2006)
    setf(g, 'A', 7, 56, unit_list('E', 'ROW()-6')); setf(g, 'A', 60, 259, item_list('Q', 'ROW()-59'))
    g['X5'].value = f'=COUNT({J("AP")})'
    setf(g, 'X', 7, 2006, pos('AP', 6).replace('{}', '$X$5')); g.column_dimensions['X'].hidden = True
    # abroad
    w = wb['国外费用汇总']
    keep = {k: v for k, v in w._cells.items() if k[1] == 21}
    wipe(w, 1, None, 17); w._cells.update(keep); trim(w, 606)
    setf(w, 'A', 7, 36, unit_list('F', 'ROW()-6'))
    w['U5'] = f'=COUNT({J("AQ")})'; setf(w, 'U', 7, 606, pos('AQ', 6).replace('{}', '$U$5')); w.column_dimensions['U'].hidden = True
    loans(wb['借款汇总'])
    # money and balances
    m = wb['资金与往来余额表']
    yr = f'IF(N($B$2)>0,$B$2,YEAR(MAX({J("B")})))'
    m['J2'].value = f'=IF(N($F$2)>0,$F$2,IF(N($D$2)>0,DATE({yr},$D$2,1),DATE({yr},1,1)))'
    m['L2'].value = f'=IF(N($H$2)>0,$H$2,IF(N($D$2)>0,DATE({yr},$D$2+1,0),DATE({yr},12,31)))'
    op = '+'.join(f'SUMIFS({O("D")},{O("B")},"{x}")-SUMIFS({O("E")},{O("B")},"{x}")' for x in ('库存现金', '银行存款', '其他货币资金'))
    m['E27'].value = (f'=ROUND({op}+SUMIFS({V("H")},{V("G")},"货币资金",{V("B")},"<="&$L$2)-SUMIFS({V("I")},{V("G")},"货币资金",{V("B")},"<="&$L$2),2)')
    m['F27'].value = m['F27'].value.replace('（多半是【期初余额】右侧资金账户期初没同步到左侧科目期初）', '（多半是《05》【期初余额】右边资金账户的期初没填到左边的科目期初）')
    for ws in wb:
        for v in ws.data_validations.dataValidation:
            if v.formula1 and v.formula1.startswith('"2024,'):
                v.formula1 = YEARS


def loans(ws):
    old = {k: copy.copy(v._style) for k, v in ws._cells.items()}
    val = {k: v.value for k, v in ws._cells.items() if k[1] <= 15 and k[0] <= 100}
    ht = {r: ws.row_dimensions[r].height for r in list(ws.row_dimensions) if r <= 110}
    for m in [m for m in ws.merged_cells.ranges if m.min_row >= 6]:
        ws.merged_cells.remove(m)
    wipe(ws, 5); wipe(ws, 1, 4, 16)
    for k in [k for k in ws.row_dimensions if k > 5]: del ws.row_dimensions[k]

    def row(new, src, c1=1, c2=7, vals=None):
        for c in range(c1, c2 + 1):
            put(ws, new, c, (vals or {}).get(CL(c)), copy.copy(old.get((src, c), old[(8, min(c, 15))])))
    e = f'{J("E")},$A{{r}}'
    ok = f'{OPN}!$K$4:$K$23,$A{{r}},{OPN}!$L$4:$L$23,'; om = f'{OPN}!$M$4:$M$23'

    def block(col, top, title, hdr, src_title, src_hdr, src_body, src_tot, up, uc, dn, dc, opn, tip):
        row(top, src_title, vals={'A': title}); ws.merge_cells(start_row=top, start_column=1, end_row=top, end_column=7)
        row(top + 1, src_hdr, vals=hdr)
        h, b, t = top + 1, top + 2, top + 52
        for i in range(50):
            r = b + i
            f = {'A': unit_list(col, f'ROW()-{b - 1}'),
                 'B': f'=IF($A{{r}}="","",COUNTIFS({e},{J("AM")},"{up}",{J("AN")},"<="&$J$2)+COUNTIFS({e},{J("AM")},"{dn}",{J("AN")},"<="&$J$2)+COUNTIFS({ok}"{opn}",{om},"<>0"))',
                 'C': f'=IF($A{{r}}="","",ROUND(SUMIFS({om},{ok}"{opn}")+SUMIFS({J(uc)},{e},{J("AM")},"{up}",{J("AN")},"<"&$H$2)-SUMIFS({J(dc)},{e},{J("AM")},"{dn}",{J("AN")},"<"&$H$2),2))',
                 'D': f'=IF($A{{r}}="","",ROUND(SUMIFS({J(uc)},{e},{J("AM")},"{up}",{J("AN")},">="&$H$2,{J("AN")},"<="&$J$2),2))',
                 'E': f'=IF($A{{r}}="","",ROUND(SUMIFS({J(dc)},{e},{J("AM")},"{dn}",{J("AN")},">="&$H$2,{J("AN")},"<="&$J$2),2))',
                 'F': '=IF($A{r}="","",ROUND(C{r}+D{r}-E{r},2))', 'G': f'=IF($A{{r}}="","",IF(F{{r}}<0,"{tip}",""))'}
            row(r, src_body + i % 30, vals={k: v.format(r=r) for k, v in f.items()})
        row(t, src_tot, vals={'A': '合　计', **{c: f'=ROUND(SUM({c}{b}:{c}{t - 1}),2)' for c in 'BCDEF'}})
        return t
    hd = lambda r: {CL(c): val.get((r, c)) for c in range(1, 8)}
    tip = '有还款、没有借款记录：到《05》【期初余额】补记账前的借款'
    t1 = block('G', 6, '一、我方借入（向别人借的钱）', hd(7), 6, 7, 8, 38, '借入', 'H', '我方还款', 'I', '<>借出', tip)
    t2 = block('H', 60, '二、我方借出（借给别人的钱）', hd(41), 40, 41, 42, 72, '借出', 'I', '对方还款', 'H', '借出', tip)
    row(t2 + 3, 78, c2=6, vals={'A': '三、记账以前就有的借款（自动取《05》【期初余额】，要改到那边改）'}); ws.merge_cells(start_row=t2 + 3, start_column=1, end_row=t2 + 3, end_column=6)
    row(t2 + 4, 79, c2=4, vals={CL(c): val.get((79, c)) for c in range(1, 5)})
    for i in range(20):
        r = t2 + 5 + i
        for c, s in zip('ABCD', 'KLMN'):
            put(ws, r, c, f'=IF({OPN}!$K{4 + i}="","",{OPN}!${s}{4 + i})', copy.copy(old[(8, CI(c) if c != 'C' else 3)]))
    # line by line
    for c in range(8, 16):
        put(ws, 7, c, val.get((7, c)), copy.copy(old[(7, c)]))
    ix = lambda c: f'INDEX({JN}!${c}$1:${c}${JE},$AC{{r}})'
    f = {'H': ix('B'), 'I': ix('C'), 'J': ix('E'), 'K': ix('D'), 'L': ix('F') + f'&IF({ix("G")}="","","/"&{ix("G")})', 'M': ix('AM'), 'N': f'{ix("H")}+{ix("I")}', 'O': '$AC{r}'}
    ws['AC5'] = f'=COUNT({J("AR")})'
    for r in range(8, 608):
        put(ws, r, 'AC', f'=IF(ROW()-7>$AC$5,"",MOD(SMALL({J("AR")},ROW()-7),10000))')
        for c, v in f.items():
            put(ws, r, c, f'=IF($AC{r}="","",{v.format(r=r)})', copy.copy(old[(8 + (r - 8) % 300, CI(c))]))
    ws['B4'] = f'=D{t1}'; ws['D4'] = f'=E{t1}'; ws['F4'] = f'=F{t1}'; ws['H4'] = f'=F{t2}'; ws['J4'] = f'=ROUND(F{t1}-F{t2},2)'
    ws['A3'] = ws['A3'].value.replace('记账以前就有的借款填在下面第三段（只填一次）', '记账以前就有的借款到《05》【期初余额】右边填（只填一次）')
    ws.data_validations.dataValidation = [v for v in ws.data_validations.dataValidation if str(v.sqref)[0] not in 'A' and 'B80' not in str(v.sqref)]
    for r in (6, 7): ws.row_dimensions[r].height = ht.get(r)
    ws.row_dimensions[60].height = ht.get(40); ws.row_dimensions[61].height = ht.get(41)
    for c in range(18, 30): ws.column_dimensions[CL(c)].hidden = True


# ------------------------------------------------------------------ balances, statements
def balances(wb):
    p = wb['应付账款明细']
    setf(p, 'B', 7, 206, '=IF(ROW()-6>$N$306,"",INDEX($L$7:$L$306,MATCH(ROW()-7,$N$6:$N$306,1)))')
    for r in range(7, 307):
        p[f'L{r}'].value = f'=IF(ROW()-6>{LN}!$Q$1,"",INDEX({L("D")},MATCH(ROW()-7,{L("Q", 3)},1)))'
        p[f'N{r}'].value = f'=N(N{r-1})+M{r}'
    p['N6'] = 0
    for n, c in (('应收应付汇总表', 'B'), ('往来对账单明细', 'B')):
        setf(wb[n], c, 7, 306, f'=IF(ROW()-6>{LN}!$Q$1,"",INDEX({L("D")},MATCH(ROW()-7,{L("Q", 3)},1)))')
    setf(wb['资金与往来余额表'], 'A', 33, 332, f'=IF(ROW()-32>{LN}!$Q$1,"",INDEX({L("D")},MATCH(ROW()-33,{L("Q", 3)},1)))')
    d = wb['往来对账单明细']
    d['K6'] = 0; d['K1'] = '=MAX(K6:K306)'; d['K5'] = '有余额的单位（辅助）'
    for r in range(7, 307):
        d[f'K{r}'] = f'=N(K{r-1})+IF($B{r}="",0,IF(ROUND(N($F{r}),2)=0,0,IF(COUNTIF({IVN}!$B$4:$B${IVE},$B{r})>0,0,1)))'
    d.column_dimensions['K'].hidden = True
    for n in ('往来对账单', '应收账款对账单', '应付账款对账单'):
        wb[n]['I3'] = '含税'                                                       # 金额本来就是含税的
        for v in wb[n].data_validations.dataValidation:
            if v.formula1 and 'INDIRECT' in v.formula1:
                v.formula1 = '往来对账单明细!$B$7:$B$306'


def account_table(wb):
    ws = wb['科目余额表']
    st = {(r, c): copy.copy(ws.cell(r, c)._style) for r in (4, 5, 154) for c in range(1, 14)}
    wipe(ws, 4)
    net = (f'SUMIFS({O("D")},{O("B")},$B{{r}})-SUMIFS({O("E")},{O("B")},$B{{r}})+SUMIFS({V("H")},{V("E")},$B{{r}},{V("B")},"<"&$M$1)-SUMIFS({V("I")},{V("E")},$B{{r}},{V("B")},"<"&$M$1)')
    f = {'A': f'={KN}!$A{{r}}', 'B': f'={KN}!$B{{r}}', 'C': f'=IF($B{{r}}="","",{KN}!$C{{r}})', 'D': f'=IF($B{{r}}="","",{KN}!$E{{r}})',
         'E': '=IF($B{r}="","",MAX(0,$K{r}))', 'F': '=IF($B{r}="","",MAX(0,-$K{r}))',
         'G': f'=IF($B{{r}}="","",ROUND(SUMIFS({V("H")},{V("E")},$B{{r}},{V("B")},">="&$M$1,{V("B")},"<="&$M$2),2))',
         'H': f'=IF($B{{r}}="","",ROUND(SUMIFS({V("I")},{V("E")},$B{{r}},{V("B")},">="&$M$1,{V("B")},"<="&$M$2),2))',
         'I': '=IF($B{r}="","",MAX(0,ROUND($E{r}-$F{r}+$G{r}-$H{r},2)))', 'J': '=IF($B{r}="","",MAX(0,ROUND($F{r}-$E{r}-$G{r}+$H{r},2)))',
         'K': f'=IF($B{{r}}="",0,ROUND({net},2))'}
    for r in range(4, 204):
        for k, t in f.items():
            c = CI(k)
            put(ws, r, c, t.format(r=r), copy.copy(st[(4 + r % 2, c)]) if c <= 10 else None)
    for c in range(1, 11): put(ws, 204, c, None, copy.copy(st[(154, c)]))
    ws['A204'] = '合计'
    for c in 'EFGHIJ': ws[f'{c}204'] = f'=ROUND(SUM({c}4:{c}203),2)'
    ws['K3'] = '期初净额（辅助）'; ws.column_dimensions['K'].hidden = True
    ws.data_validations.dataValidation = [v for v in ws.data_validations.dataValidation if '科目表' not in (v.formula1 or '')]
    trim(ws, 204)
    for k in [k for k in ws.row_dimensions if k > 4]: ws.row_dimensions[k].height = ws.row_dimensions[4].height
    if ws.auto_filter.ref: ws.auto_filter.ref = 'A3:J203'
    for n in ('科目余额表', '资产负债表', '利润表'):
        wb[n].conditional_formatting = ConditionalFormattingList()
    b = wb['资产负债表']
    b['A3'] = '损益结转（自动，看【结转损益】）：'; b['B3'] = '=结转损益!$C$18'


def closing_view(wb, g):
    ws = wb['结转损益']
    old = {k: copy.copy(v._style) for k, v in ws._cells.items() if k[0] <= 56}
    for m in [m for m in ws.merged_cells.ranges if m.min_row in (1, 2, 3, 55)]:
        ws.merged_cells.remove(m)
    wipe(ws, 22); wipe(ws, 1, 21, 17)
    ws.data_validations.dataValidation = []
    ws.conditional_formatting = ConditionalFormattingList()
    ws.merge_cells('A1:O1'); ws.merge_cells('G2:O2'); ws.merge_cells('A3:O3'); ws.merge_cells('A65:O65')
    ws['A1'] = '结 转 损 益（每月、每年自动结转，不用操作）'
    ws['A2'] = '从哪个月看起'
    ws['B2'] = f'=EDATE({PR}!$B$2,12*MAX(0,INT(({EN}!$B$2-{PR}!$B$3)/12)))'; ws['B2'].number_format = 'yyyy"年"m"月"'
    ws['D2'] = f'={PR}!$B$5'; ws['F2'] = f'={PR}!$B$6'
    ws['G2'] = ('← 自动显示最近一个年度的 12 个月。想看以前的年度，直接在这格填那年的起始月（如 2026-8-1）。'
                '物料成本的科目在《05》【收入成本映射】「物料销售成本」一行改；年度截止月份在《05》【库存单价与设置】M5 改（现在是 "&{PR}!$B$4&" 月）。')
    ws['G2'] = '="' + ws['G2'].value.replace('{PR}', PR) + '"'
    ws['A3'] = ('怎么结转：什么都不用点。每个月只要有业务，【记账凭证】最后就自动生成「记-年月-结转」凭证：各收入科目转进本年利润，各成本费用科目转进本年利润，损益科目当月清零。'
                '到了年度截止月份，再自动把本年利润全部转到「利润分配—未分配利润」。以后补录、修改以前月份的数，结转凭证跟着变，不用反结账。利润表自动不算结转凭证，所以结转前后利润表一样。看到 ⚠ 的提示，先处理再看报表。')
    ws['A4'] = '一、每月利润和结转情况'
    for c, t in zip('ABCDEFGHI', ('月份', '月末日期', '结转情况', '收入类合计', '成本费用类合计', '本月利润', '其中：物料销售成本', '年度结转到\n未分配利润', '提示')):
        ws[f'{c}5'].value = t
    e = lambda r_, col: f'INDEX({EN}!$D${r_}:${g["last"]}${r_},{col})'
    base = 'IF(N($B$2)>0,$B$2,DATE(2026,8,1))'
    ws['P5'] = '月序'
    for i in range(12):
        r = 6 + i; c = CL(3 + i)
        ws[f'A{r}'].value = f'=DATE(YEAR({base}),MONTH({base})+{i},1)'
        ws[f'B{r}'].value = f'=EOMONTH($A{r},0)'
        ws[f'P{r}'] = f'=IFERROR(MATCH($A{r},{EN}!$D$3:${g["last"]}$3,0),0)'
        n = f'(YEAR($A{r})*12+MONTH($A{r}))'
        ws[f'C{r}'].value = f'=IF($P{r}=0,"不在结转范围",IF(AND($D{r}=0,$E{r}=0),"没有业务","✔ 已自动结转"))'
        for k, x in (('D', 'ri'), ('E', 'rc'), ('G', 'rm'), ('H', 'rk')):
            ws[f'{k}{r}'].value = f'=IF($P{r}=0,0,{e(g[x], f"$P{r}")})'
            ws[f'{k}{r}'].number_format = ws['D6'].number_format
        ws[f'H{r}']._style = copy.copy(ws[f'G{r}']._style)
        ws[f'F{r}'].value = f'=ROUND(D{r}-E{r},2)'
        amt = lambda a: f'N(SUMIF($A$22:$A$61,"{a}",{c}$22:{c}$61))'
        fam = '+'.join(f'COUNTIFS({J("F")},"家用",{J("V")},{n},{J("K")},"{x}")' for x in ('管理费用', '销售费用', '主营业务成本'))
        ws[f'I{r}'].value = (
            f'=IF(AND(D{r}=0,E{r}=0),"",MID('
            f'IF({fam}>0,CHAR(10)&"⚠ 本月有 "&({fam})&" 笔「家用」记进了费用/成本，会拉低利润（要不要改走其他应收款请定）。","")'
            f'&IF(AND({amt("其他业务收入—物料销售")}>0,N(G{r})=0),CHAR(10)&"⚠ 本月有物料销售收入、没有物料销售成本：看《02》【物料成本接口】。","")'
            f'&IF(AND({amt("主营业务收入—水果销售")}>0,SUMIFS({X("K")},{X("D")},"自购水果销售成本",{X("X")},{n})=0),CHAR(10)&"⚠ 本月有水果销售收入 "&TEXT({amt("主营业务收入—水果销售")},"#,##0.00")&"，采购果品的成本还没进总账（金额看【果然鲜总表】块三「采购果品」）。","")'
            f'&IF(AND({amt("其他业务收入—筐子租售")}>0,SUMIFS({M("G")},{M("E")},"周转材料—周转筐托盘",{M("V")},{n})=0),CHAR(10)&"⚠ 本月有筐子销售收入 "&TEXT({amt("其他业务收入—筐子租售")},"#,##0.00")&"，筐子成本还没结转：在《05》【手工凭证】补「借 其他业务成本、贷 周转材料—周转筐托盘」（金额看【果然鲜总表】块三「筐子成本」）。","")'
            f',2,2000))')
        ws.row_dimensions[r].height = 46
        ws[f'A{r}'].number_format = 'yyyy"年"m"月"'; ws[f'B{r}'].number_format = 'yyyy-mm-dd'
    ws['C18'].value = '=COUNTIF(C6:C17,"✔*")&" 个月已结转"'
    for c in 'DEFGH': ws[f'{c}18'].value = f'=ROUND(SUM({c}6:{c}17),2)'
    ws['H18']._style = copy.copy(ws['G18']._style)
    ws['I18'].value = f'=IF({g["left"]}=0,"✔ 结转后各损益科目余额都是 0","⚠ 结转后损益科目还有余额 "&TEXT({g["left"]},"#,##0.00")&"：有凭证没写日期、早于起始年月，或超出 {MON} 个月，请核对")'
    ws['A20'] = '二、各损益科目每月净发生额（收入类＝贷方−借方，成本费用类＝借方−贷方；不含结转凭证本身）'
    for i in range(12):
        ws[f'{CL(3 + i)}21'].value = f'=$A${6 + i}'
        ws[f'{CL(3 + i)}21'].number_format = 'yyyy"年"m"月"'
    ws.merge_cells('A19:O19')
    ws['A19'] = (f'=MID(IF({PR}!$B$7>0,CHAR(10)&"⚠ 《05》【原料入库计价】有 "&{PR}!$B$7&" 行没填计价日期（"&TEXT({PR}!$B$8,"#,##0.00")&" 元），仓储/周转/装卸费还没进总账。","")'
                 f'&IF(AND({IFN}!$R$2>0,SUMIFS({O("D")},{O("B")},{PR}!$B$6)-SUMIFS({O("E")},{O("B")},{PR}!$B$6)=0),CHAR(10)&"⚠ 物料有建账期初库存 "&TEXT({IFN}!$R$2,"#,##0")&" 元，《05》【期初余额】"&{PR}!$B$6&" 还没填，资产负债表的原材料会偏低。",""),2,500)')
    ws['A19']._style = copy.copy(ws['I6']._style); ws['A19'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    ws.row_dimensions[19].height = 34
    for i in range(ACC):
        r = 22 + i; er = g['a1'] + i; src = 22 + i % 30
        put(ws, r, 1, f'={EN}!$B{er}', copy.copy(old[(src, 1)])); put(ws, r, 2, f'={EN}!$C{er}', copy.copy(old[(src, 2)]))
        for k in range(12):
            put(ws, r, 3 + k, f'=IF($A{r}="","",IF($P${6 + k}=0,0,IF($B{r}="收入",1,-1)*INDEX({EN}!$D{er}:${g["last"]}{er},$P${6 + k})))', copy.copy(old[(src, 3 + k)]))
        put(ws, r, 15, f'=IF($A{r}="","",ROUND(SUM(C{r}:N{r}),2))', copy.copy(old[(src, 15)]))
    for r, src, t, k in ((62, 52, '收入类合计', '收入'), (63, 53, '成本费用类合计', '费用')):
        for c in range(1, 16): put(ws, r, c, None, copy.copy(old[(src, c)]))
        ws[f'A{r}'] = t
        for c in range(3, 16):
            x = CL(c); ws[f'{x}{r}'] = f'=ROUND(SUMIF($B$22:$B$61,"{k}",{x}$22:{x}$61),2)'
    put(ws, 65, 1, f'科目清单自动取《05》【科目表】里类别＝损益的科目，最多 {ACC} 个。上面的数直接从业务来源算，跟【记账凭证】互相核对：结转后损益科目余额应该是 0（见第 18 行）。一共能连续结转 {MON} 个月。', copy.copy(old[(55, 1)]))
    ws.row_dimensions[65].height = 40
    ws.column_dimensions['P'].hidden = True
    for c in ('Q', 'R', 'S', 'T'): ws.column_dimensions[c].hidden = False
    ws.conditional_formatting.add('C6:C17', FormulaRule(formula=['LEFT($C6,1)="✔"'], font=Font(color='FF00803C', bold=True)))
    ws.conditional_formatting.add('I18', FormulaRule(formula=['LEFT($I18,1)="✔"'], font=Font(color='FF00803C')))
    ws.conditional_formatting.add('A19', FormulaRule(formula=['LEN($A19)>0'], font=Font(color='FFC00000')))
    ws.conditional_formatting.add('I6:I18', FormulaRule(formula=['ISNUMBER(FIND("⚠",$I6))'], font=Font(color='FFC00000')))


# ------------------------------------------------------------------ pricing overview, stock value, summary of the company
def pricing_view(wb):
    ws = wb['原料入库计价']
    ws.data_validations.dataValidation = []
    g = 'INT((ROW()-5)/3)+1'
    i_ = lambda c: f'INDEX({IFN}!${c}$4:${c}$303,{g})'
    px = lambda c: f'INDEX({P(c)},MATCH($V{{r}},{P("W")},0))'
    auto = {c: copy.copy(ws[f'{c}5']._style) for c in 'EGK'}
    f = {'B': f'=IF({g}>{IFN}!$R$1,"",{i_("K")})', 'C': f'=IF($B{{r}}="","",{i_("L")})',
         'E': f'=IF($B{{r}}="","",IF($D{{r}}="仓储加工",0,{i_("M")})+IF($D{{r}}="周转打冷",0,{i_("N")}))',
         'F': f'=IF($B{{r}}="","",ROUND(IF($D{{r}}="仓储加工",0,{i_("O")})+IF($D{{r}}="周转打冷",0,{i_("P")}),2))',
         'V': '=IF($B{r}="","",$B{r}&"|"&$C{r}&"|"&$D{r})', 'W': f'=IF($B{{r}}="",0,COUNTIF({P("W")},$V{{r}}))',
         'H': f'=IF(N($W{{r}})=0,"",IF($W{{r}}>1,"分时段定价",{px("E")}))', 'I': f'=IF(N($W{{r}})<>1,"",{px("F")})',
         'J': f'=IF($B{{r}}="","",SUMIFS({P("R")},{P("W")},$V{{r}}))', 'K': f'=IF($B{{r}}="","",ROUND(SUMIFS({P("S")},{P("W")},$V{{r}}),2))',
         'L': f'=IF(N($W{{r}})=0,"",IF({px("G")}="应付","应付","应收"))', 'M': f'=IF(N($W{{r}})=0,"",{px("H")})',
         'N': f'=IF($B{{r}}="","",IF($W{{r}}=0,IF(N($E{{r}})=0,"","没定价（没有这项收费就不用管）"),IF($K{{r}}=0,IF({px("K")}="","金额是 0，看单价和月份",{px("K")}),IF(ROUND(SUMIFS({P("S")},{P("W")},$V{{r}},{P("V")},0),2)<>0,"★ 没填计价日期，还没进总账","✔ 已进总账"))))'}
    sty = {'H': 'G', 'I': 'K', 'L': 'G', 'M': 'G', 'N': 'G'}
    df = ws['M5'].number_format
    for r in range(5, 905):
        for c, t in f.items():
            x = ws[f'{c}{r}']; x.value = t.format(r=r)
            if c in sty:
                x._style = copy.copy(ws[f'{sty[c]}{r}']._style)
        ws[f'I{r}'].number_format = '#,##0.00##'; ws[f'M{r}'].number_format = 'yyyy-mm-dd'
        ws[f'H{r}'].alignment = copy.copy(ws[f'D{r}'].alignment); ws[f'L{r}'].alignment = copy.copy(ws[f'D{r}'].alignment); ws[f'M{r}'].alignment = copy.copy(ws[f'D{r}'].alignment)
        ws[f'N{r}'].alignment = Alignment(horizontal='left', vertical='center')
        for c in 'OPQ':
            if (r, CI(c)) in ws._cells: ws[f'{c}{r}'].value = None
    for r in range(909, 1029):
        ws[f'K{r}'].value = f'=IF($B{r}="","",COUNTIFS($B$5:$B$904,$B{r},$W$5:$W$904,0,$E$5:$E$904,"<>0"))'
        ws[f'L{r}'].value = f'=IF($B{r}="","",IF(N($K{r})>0,"有 "&$K{r}&" 项没定价","✔ 已全部定价"))'
    ws['A1'] = '原 料 入 库 计 价（自动汇总 · 每个「货主＋品种」分 周转打冷 / 仓储加工 / 装卸费 三行）'
    ws['A2'] = '★ 本表只看不填。单价、计价方式、计价日期到《05》【原料入库计价】填；筐数、重量自动从《02》来。单价中途变了，在《05》同一个货主再填一行、写上从几月起。'
    ws['A3'] = '=IF(' + PR + '!$B$7>0,"★ 有 "&' + PR + '!$B$7&" 行（"&TEXT(' + PR + '!$B$8,"#,##0.00")&" 元）还没填计价日期，这些钱在往来对账单里有，但还没进总账和利润表。","✔ 已定价的都填了计价日期")'
    ws['A907'] = '按 货 主 / 客 户 汇 总'
    for c in ('R', 'S', 'T', 'U', 'V', 'W'): ws.column_dimensions[c].hidden = True
    ws.column_dimensions['N'].width = 36


def stock_value(wb):
    ws = wb['库存价值与欠款比对']
    for a in ('N16', 'O16', 'P16'): ws[a].value = None
    n1, n2 = f'{IVN}!$J$1', '往来对账单明细!$K$1'
    setf(ws, 'B', 6, 205, f'=IF(ROW()-5<={n1},INDEX({IVN}!$B$4:$B${IVE},MATCH(ROW()-6,{IVN}!$J$3:$J${IVE},1)),IF(ROW()-5<={n1}+{n2},INDEX(往来对账单明细!$B$7:$B$306,MATCH(ROW()-6-{n1},往来对账单明细!$K$6:$K$306,1)),""))')
    ws['D3'].value = '=IF(N([2]库存单价与设置!$M$4)=0,0.87,[2]库存单价与设置!$M$4)'
    ws['D3']._style = copy.copy(ws['D3']._style)
    auto = ws['H210'].fill.copy()
    ws['D3'].fill = auto
    for r in range(210, 610):
        ws[f'R{r}'] = f'=IF($B{r}="",0,IFERROR(MATCH($B{r}&"|"&$C{r}&"|"&$D{r}&"|"&$E{r},{S("B")},0),0))'
        for c, s in (('I', 'F'), ('L', 'G'), ('P', 'H')):
            x = ws[f'{c}{r}']
            v = f'INDEX({S(s)},$R{r})'
            x.value = f'=IF($R{r}=0,"",IF({v}=0,"",{v}))' if c != 'P' else f'=IF($R{r}=0,"",{v})'
            x.fill = auto
    ws['R209'] = '单价行（辅助）'; ws.column_dimensions['R'].hidden = True
    for a, b in (('（手工填）', '（取《05》）'), ('（手工填', '（取《05》'), ('← 有在库成品，没填成品单价', '← 有在库成品，《05》没填成品单价'), ('没填单价', '《05》没填单价')):
        swap(ws, a, b, r1=208)
    ws['A208'] = '二、按 客 户 ＋ 等 级 明 细（全部自动；I 单价、L 成品单价、P 单箱净重到《05》【库存单价与设置】填）'
    ws['N4'] = '=HYPERLINK("#\'库存价值与欠款比对\'!A208","↓ 二表（客户＋等级明细）在第 208 行")'
    ws['A2'] = ('★ 本表只看不填。单价、成品单价、单箱净重、净毛比都到《05》【库存单价与设置】填，按「客户＋品种＋等级＋单位」对应，删行、换顺序也不会错位。'
                '下半段每行：结余净重＝结余数量×单箱净重（没填就用 平均重量×净毛比），库存价值＝结余净重×单价；在库成品毛重＝加工出库的原料重－成品已发出的重量（含损耗），估算在库净重＝毛重×净毛比（净毛比＝单箱净重÷平均重量，没填单箱净重用 D3），未发成品价值＝估算净重×成品单价。'
                '同一货主同一品种的各等级请填同一个成品单价，重新分级造成的正负才抵得掉。上半段按客户合计：差额＝库存价值＋未发成品价值－应收款（取【往来对账单明细】期末余额）；应收款为负的单位（借款人、出借方、押金等我方欠对方的）差额留空，合计行的应收款也不含它们。')
    ws['A3'] = '净毛比（没填单箱净重时用）'
    ws['E3'] = (f'=IF(AND(N({IVN}!$S$1)>0,COUNT({IVN}!$K$4:$K${IVE})=0),"⚠ 没取到《02》的平均重量/在库成品：几本放同一个文件夹，打开时选「更新链接」","← 净毛比＝净重÷毛重，在《05》【库存单价与设置】改")')


def company(wb):
    ws = wb['果然鲜总表']
    ws.data_validations.dataValidation = [v for v in ws.data_validations.dataValidation]
    # longer candidate list: 300 ledger units + 200 units that only occur as cash income
    pat = [(k, {'V': (210, 310, 410, 510), 'W': (210, 310, 0, 0), 'X': (210, 310, 0, 0), 'Y': (0, 0, 410, 510), 'Z': (0, 0, 410, 510)}[k]) for k in 'VWXYZ']
    w, y = ws['W11'].value, ws['Y11'].value
    for x in ws._cells.values():
        v = getattr(x, '_value', None)
        if isinstance(v, str) and v.startswith('='):
            for k, (a, b, c, d) in pat:
                if a: v = re.sub(rf'(?<![A-Z!])\${k}\${a}(?!\d)', f'${k}${b}', v)
                if c: v = re.sub(rf'(?<![A-Z!])\${k}\${c}(?!\d)', f'${k}${d}', v)
            x._value = v
    for r in range(11, 511):
        if r <= 310:
            ws[f'V{r}'] = f'=IF(ROW()-10>$T$3,"",INDEX({L("D")},MATCH(ROW()-11,{L("Q", 3)},1)))'
            ws[f'W{r}'] = w.replace('$V11', f'$V{r}'); ws[f'X{r}'] = f'=N(X{r-1})+W{r}'
        else:
            ws[f'V{r}'] = unit_list('I', 'ROW()-310')
            ws[f'W{r}'] = None; ws[f'X{r}'] = None
        ws[f'Y{r}'] = y.replace('$V11', f'$V{r}'); ws[f'Z{r}'] = f'=N(Z{r-1})+Y{r}'
    ws['X10'] = 0; ws['Z10'] = 0; ws['X9'] = '块一累计'; ws['Z9'] = '块二累计'
    ws['T3'] = f'={LN}!$Q$1'
    setf(ws, 'A', 11, 110, '=IF(ROW()-10>$X$310,"",INDEX($V$11:$V$310,MATCH(ROW()-11,$X$10:$X$310,1)))')
    setf(ws, 'A', 118, 177, '=IF(ROW()-117>$Z$510,"",INDEX($V$11:$V$510,MATCH(ROW()-118,$Z$10:$Z$510,1)))')
    setf(ws, 'G', 185, 197, f'=IF($T{{r}}>$U{{r}},0,ROUND(SUMIFS({L("Y")},{L("A")},"02筐子",{L("E")},"应收",{L("C")},">="&$T{{r}},{L("C")},"<="&$U{{r}}),2))')
    wipe(ws, 1, None, 28)
    for c, s in zip('BCD', (6, 7, 8)):
        x = ws[f'{c}4']; x.value = f'=IF([2]库存单价与设置!$M${s}=0,"",[2]库存单价与设置!$M${s})'
        x.fill = PatternFill('solid', fgColor='FFE2EFDA')
    ws['E4'] = '← 块一「发泡网」＝这几个品名卖出去的；其余包装物料算「包装物料」。要加新的发泡网品名，到《05》【库存单价与设置】M6～M8 填。'
    swap(ws, '单位超过 200 家', '单位超过 500 家')
    trim(ws, 510)
    for c in range(28, 31): ws.column_dimensions[CL(c)].hidden = False


# ------------------------------------------------------------------ home, help
ENTRY = [('资金日记账', JN, JCAP, JE), ('成本费用登记表', FN, FCAP, FE), ('对账补充行', BN, BCAP, BE), ('原料入库计价', PN, PCAP, PE), ('手工凭证', MN, MCAP, ME), ('库存单价与设置', SN, SCAP, SE)]
VIEW = [('资金', [('资金与往来余额表', '每个资金账户的期初、收、支、余额；下半段是每家单位的应收应付余额'),
                ('收入月度汇总', '往来单位 × 12 个月，看每月收了多少钱'), ('支出月度汇总', '往来单位 × 12 个月，看每月付了多少钱'),
                ('费用月度支出汇总', '果然鲜公司费用：费用项目 × 12 个月'), ('费用月度明细汇总', '果然鲜公司费用：选月份，左边按项目，右边逐笔'),
                ('家用月度支出汇总', '家用：按往来单位 × 月、按费用项目 × 月'), ('家用月度明细汇总', '家用：选月份看收支和逐笔明细'),
                ('国外费用汇总', '业务类型「国外」：转出多少，逐笔明细'), ('借款汇总', '借入、借出、还款、余额，逐笔明细')]),
        ('往来', [('往来对账单', '选单位，收付款、定金、物料、筐子、仓储费全在一张单上'), ('应收账款对账单', '同一版式，只看应收'), ('应付账款对账单', '同一版式，只看应付'),
                ('应收应付汇总表', '每家单位应收、应付分开看，带净往来'), ('往来对账单明细', '每家单位一行：期初、本期金额、已付款、期末余额'),
                ('应付账款明细', '只列有应付的单位'), ('往来业务明细', '所有往来的逐笔底表，对账单都从这里取')]),
        ('凭证和报表', [('记账凭证', '全部自动生成，可以按月份、科目筛选'), ('结转损益', '每月、每年自动结转的结果和提示'), ('科目余额表', '填起止日期；资产负债表跟着变'),
                   ('资产负债表', '跟【科目余额表】的日期走'), ('利润表', '本期和本年累计两套日期')]),
        ('综合', [('果然鲜总表', '按客户的收入、其他收入、按月成本、各条线利润'), ('库存价值与欠款比对', '客户库里的货值不值得抵欠款'),
                ('原料入库计价', '每个货主、品种的筐数、重量、单价、金额，哪些没定价'), ('进销存对接', '业务单据按月汇总成分录的底表')])]
CAPS = [('往来业务单据（行）', '=N([1]往来取数接口!$R$1)', BUS), ('往来业务明细合计（行）', f'={PR}!$D$27', f'=ROWS({L("B")})-1'), ('记账凭证（行）', f'={PR}!$D$19', f'=ROWS({V("B")})-1'),
        ('进销存对接（行）', f'={S1N}!$Q$1+{S2N}!$Q$1', XCAP), ('往来单位（家）', f'={LN}!$Q$1', UNITS), ('有应付的单位（家）', '=N(应付账款明细!$N$306)', 200),
        ('日记账里的单位（家）', f'={JN}!$AH$1', UMAX), ('日记账里的费用项目（个）', f'={JN}!$AI$1', IMAX), ('资金账户（个）', f'=COUNTIF({K("K")},"?*")', 20),
        ('收入月度汇总：单位', f'={UL}!$B$1', 300), ('支出月度汇总：单位', f'={UL}!$C$1', 300), ('费用汇总：费用项目', f'=MAX({UL}!$N$1:$O$1)', 200), ('费用逐笔明细（笔）', '=费用月度明细汇总!$S$5', 2000),
        ('家用逐笔明细（笔）', '=家用月度明细汇总!$X$5', 2000), ('家用往来单位（家）', f'=MAX({UL}!$D$1:$E$1)', 50), ('国外逐笔明细（笔）', '=国外费用汇总!$U$5', 600), ('借款逐笔明细（笔）', '=借款汇总!$AC$5', 600),
        ('借入／借出单位（家）', f'=MAX({UL}!$G$1:$H$1)', 50), ('入库货主＋品种（组）', f'={IFN}!$R$1', 300), ('库存客户＋等级（行）', f'={IVN}!$S$1', 400),
        ('损益科目（个）', f'={KN}!$X$1', ACC), ('连续记账月数（从起始年月算）', f'=MAX(0,{EN}!$B$2-{PR}!$B$3+1)', MON)]


def home(wb, st):
    h = wb.create_sheet('主页', 0)
    h.sheet_view.showGridLines = False
    for i, w in enumerate([6, 32, 46, 13, 13, 13, 13, 44], 1):
        h.column_dimensions[CL(i)].width = w
    blue = Font(name=FONT, size=10.5, color='FF0563C1', underline='single')

    def row(r, vals, style, height=None):
        for i in range(1, 9):
            c = h.cell(r, i, vals[i - 1] if i <= len(vals) else None); c._style = copy.copy(st[style])
            if style in ('body', 'head'):
                c.alignment = Alignment(horizontal='left' if (style == 'body' and i in (2, 3, 8)) else 'center', vertical='center', wrap_text=True)
                c.number_format = '#,##0' if i in (4, 5, 6, 7) else c.number_format
        h.row_dimensions[r].height = height or (22 if style == 'sec' else 21)

    def sec(r, t):
        row(r, [t], 'sec'); h.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    row(1, ['03　财 务 账 套 与 报 表（全自动，不用录入）'], 'title', 34); h.merge_cells('A1:H1')
    row(2, ['先更新《02》并保存，再打开本册，提示更新链接时点「更新」。要录的都在《05_财务录入表》，本册只填日期、单位这些查询条件。'], 'note', 24); h.merge_cells('A2:H2')
    sec(4, '一、取数检查')
    row(5, [None, '账套起始年月', f'={PR}!$B$2', None, None, None, None, f'在《01》【计费规则】H4 改；从这个月起能连续记 {MON} 个月'], 'body')
    h['C5'].number_format = 'yyyy"年"m"月"'
    c1, n1 = 19, 9
    k1 = c1 + n1 + 3
    row(6, [None, '总检查', f'=IF(LEFT($H$15,1)="★",$H$15,IF(SUM($D$9:$D$14)=0,"★ 没取到《05》的数：放同一个文件夹，再点「更新链接」",IF(SUM($G$9:$G$14)>0,"★ 有漏取的行，看下面红字",IF(COUNTIF($H$9:$H$14,"★*")+COUNTIF($C${c1}:$C${c1+n1-1},"✘*")+COUNTIF($C${c1}:$C${c1+n1-1},"★*")+COUNTIF($H${k1}:$H${k1+len(CAPS)-1},"★*")>0,"★ 有要注意的地方，看下面红字","✔ 数据取齐，核对通过"))))'], 'body')
    row(8, ['序号', '录入表', '最近一笔日期', '《05》行数', '已取行数', '上限（行）', '漏取行数', '提醒'], 'head', 24)
    for i, (n, m, cap, e) in enumerate(ENTRY):
        r = 9 + i
        dc = {'资金日记账': 'B', '成本费用登记表': 'B', '对账补充行': 'B', '原料入库计价': 'H', '手工凭证': 'B'}.get(n)
        nod = {'资金日记账': f'COUNTIFS({J("O")},"<>0",{J("V")},0)-COUNTIFS({J("A")},"",{J("V")},0)', '成本费用登记表': f'COUNTIFS({F("J")},"<>0",{F("V")},0)', '手工凭证': f'COUNTIFS({M("E")},"?*",{M("V")},0)'}.get(n, '0')
        if n == '资金日记账': nod = f'COUNTIFS({J("O")},"<>0",{J("V")},0)'
        row(r, [i + 1, n, f'=IF(MAX({m}!${dc}$4:${dc}${e})=0,"",MAX({m}!${dc}$4:${dc}${e}))' if dc else None, f'=N([2]主页!$D${6 + i})', f'=COUNTIF({m}!$A$4:$A${e},">0")', f'=ROWS({m}!$A$4:$A${e})-1', f'=MAX(0,$D{r}-$E{r})',
                f'=IF($G{r}>0,"★ 少取了 "&$G{r}&" 行：看使用说明第五段",IF($D{r}>=$F{r}*0.9,"★ 快到上限，还能取 "&($F{r}-$D{r})&" 行，请先扩容",IF({nod}>0,"★ 有 "&{nod}&" 行有金额没写日期，没进报表","正常")))'], 'body')
        h.cell(r, 3).number_format = 'yyyy-m-d'
    row(15, [7, '02_业务查询表', '=IF(MAX(' + ','.join(f'N([1]主页!$C${r})' for r in range(9, 17)) + ')=0,"",MAX(' + ','.join(f'N([1]主页!$C${r})' for r in range(9, 17)) + '))', None, None, None, None,
             '=IF(N([1]主页!$C$5)=0,"★ 没取到《02》的数：先打开《02》更新并保存，再更新本册","《02》："&[1]主页!$C$6)'], 'body')
    h['C15'].number_format = 'yyyy-m-d'
    row(16, [None, '看日期：上面「最近一笔日期」比你刚录的早，就是还没更新到最新，按 ①《01》《05》保存 ②《02》更新保存 ③本册更新 再来一次。'], 'body', 24); h.merge_cells('B16:H16')
    sec(17, '二、自动核对')
    row(18, ['序号', '核对项目', '结果'], 'head', 24); h.merge_cells('C18:H18')
    chk = [('凭证借方＝贷方', f'={VN}!$J$1'), ('资产＝负债＋所有者权益', '=资产负债表!$A$37'), ('损益结转后余额为 0', '=结转损益!$I$18'),
           ('账面货币资金＝日记账余额', '=资金与往来余额表!$F$27'), ('账户互转 转入＝转出', '=资金与往来余额表!$F$29'),
           ('收入、支出汇总跟日记账一致', '=IF(AND(LEFT(收入月度汇总!$D$4,1)="✔",LEFT(支出月度汇总!$D$4,1)="✔",LEFT(费用月度支出汇总!$D$4,1)="✔"),"✔ 一致","✘ 收入："&收入月度汇总!$D$4&"；支出："&支出月度汇总!$D$4&"；费用："&费用月度支出汇总!$D$4)'),
           ('往来余额＝应收－应付', '=IF(COUNTIF(往来对账单明细!$J$7:$J$306,"✘*")=0,"✔ 每家单位都对得上","✘ 有 "&COUNTIF(往来对账单明细!$J$7:$J$306,"✘*")&" 家对不上")'),
           ('仓储、周转、装卸费计价日期', '=原料入库计价!$A$3'), ('科目都在科目表里', f'=IF(COUNTIFS({V("T")},0,{V("E")},"?*")=0,"✔ 都能找到","✘ 有 "&COUNTIFS({V("T")},0,{V("E")},"?*")&" 行凭证的科目不在《05》【科目表】里")')]
    assert len(chk) == n1
    for i, (t, f) in enumerate(chk):
        r = c1 + i
        row(r, [i + 1, t, f], 'body'); h.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
    sec(k1 - 2, '三、容量（到 90% 会变红）')
    row(k1 - 1, ['序号', '项目', None, '已用', '上限', '还剩', None, '提醒'], 'head', 24)
    for i, (t, f, c) in enumerate(CAPS):
        r = k1 + i
        row(r, [i + 1, t, None, f, c, f'=$E{r}-$D{r}', None, f'=IF($D{r}>$E{r},"★ 已超过，后面的没算进来，请扩容",IF($D{r}>=$E{r}*0.9,"★ 快满了，请扩容","正常"))'], 'body')
    r = k1 + len(CAPS) + 1
    for no, (t, L_) in zip('四五六七', VIEW):
        sec(r, f'{no}、{t}（点蓝色表名跳转）'); r += 1
        row(r, ['序号', '表名', '看什么'], 'head', 24); h.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8); r += 1
        for i, (n, u) in enumerate(L_, 1):
            row(r, [i, f'=HYPERLINK("#{q(n)}!A1","{n}")', u], 'body'); h.cell(r, 2).font = blue
            h.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8); r += 1
        r += 1
    red = Font(color='FFC00000', bold=True)
    for rg, a in ((f'H9:H{k1 + len(CAPS)}', 'H9'), ('C6', 'C6'), (f'C{c1}:C{c1 + n1 - 1}', f'C{c1}')):
        h.conditional_formatting.add(rg, FormulaRule(formula=[f'OR(LEFT({a},1)="★",LEFT({a},1)="✘",LEFT({a},1)="⚠")'], font=red))
    h.freeze_panes = 'A4'; h.sheet_properties.tabColor = 'FF1F4E79'


def notes03():
    from text import FLOW
    rows = [['《05》录入表', '取数表（隐藏）', '取数上限（行）', '现在已取']]
    for i, (n, m, cap, e) in enumerate(ENTRY):
        rows.append([n, m, f'=主页!$F${9 + i}', f'=主页!$E${9 + i}'])
    return FLOW + [
        ('h', '三、怎么查'),
        ('p', '每张报表第 2 行填年份、月份或起止日期。跨年直接填起止日期就行，不用换表、不用每年重新建账。'),
        ('p', '对账单选单位和日期；一页 50 笔，笔数多的改「页码」。'),
        ('p', '资产负债表的日期在【科目余额表】H2、J2 填；利润表自己有一套日期，留空就跟科目余额表一样。'),
        ('h', '四、自动结转'),
        ('p', '月度：每个月只要有业务，就自动生成「记-年月-结转」凭证，把收入、成本费用转进本年利润。物料销售成本也是每月自动结转。'),
        ('p', '年度：到年度截止月份（《05》【库存单价与设置】M5，现在按果季填的 7 月），自动把本年利润转到「利润分配—未分配利润」。'),
        ('p', '补录、修改以前月份的数，结转凭证自动跟着变，不用反结账。'),
        ('p', '要手工做的凭证（计提税费、折旧、筐子成本等）到《05》【手工凭证】录，不要在本册改。'),
        ('h', '五、取数上限和扩容'),
        ('t', rows),
        ('p', '扩容方法（以资金日记账为例）：① 在本册工作表标签上右键「取消隐藏」，选【取_资金日记账】；② 拉到最下面的灰色行，在灰色行上方插入要加的行数；③ 选中灰色行上面原来的最后一行，整行往下拖满新插的行；④ 隐藏回去。本册【主页】的上限会自动变，《05》主页 H 列的上限改成一样的数字。'),
        ('p', '★ 一定要插在灰色行上方，各报表的范围会自动跟着变大；直接接在灰色行下面写是取不到的。'),
        ('p', '【记账凭证】【往来业务明细】不够时用同样的方法扩：在最下面灰色行上方插行，把灰色行上面那一行往下拖满。'),
        ('h', '六、注意'),
        ('p', '★ 在《05》插行、删行时，先把本册关掉。两本同时开着插行，会漏掉新插的行；【主页】会显示「少取了几行」。万一出现，把【取_…】表第 4 行整行往下拖满一次就恢复。'),
        ('p', '打开时提示「更新链接」一定点更新；点了「不更新」看到的是上次的数。'),
        ('p', '「家用」记进管理费用的支出会算进公司费用、拉低利润，【结转损益】会提醒；要不要改走其他应收款由你决定，在《05》日记账 M 列「科目手工指定」改。')]


DYN = {JN: ('日记账', JE, f'{PR}!$B$31'), LN: ('往来', LE, f'{PR}!$B$32'), VN: ('凭证', VE, f'{PR}!$B$33')}


def retext(wb, skip):
    """guidance texts: the entry sheets now live in 05"""
    pat = re.compile(r'(?<!》)【(资金日记账|成本费用登记表|对账补充行|手工凭证|期初余额|科目表|收入成本映射)】')
    fix = [('⚠ 【原料入库计价】有', '⚠ 《05》【原料入库计价】有'), ('取【原料入库计价】（往来业务明细「03计价」段）。计价日期（M 列）现在全空', '取《05》【原料入库计价】（往来业务明细「03计价」段）。计价日期（《05》H 列）现在全空'),
           ('请在【原料入库计价】填计价日期', '请在《05》【原料入库计价】H 列填计价日期'), ('请填【原料入库计价】M 列计价日期', '请填《05》【原料入库计价】H 列计价日期'),
           ('《02》装筐费单价设了以后', '《01》【基础资料】的装筐费单价设了以后'), ('《02》写「依力」', '《01》写「依力」')]
    for ws in wb:
        if ws.title in skip: continue
        for x in ws._cells.values():
            v = getattr(x, '_value', None)
            if isinstance(v, str) and ('【' in v or '《' in v):
                for a, b in fix: v = v.replace(a, b)
                x._value = pat.sub(r'《05》【\1】', v)


def main():
    wb = load_old('03')
    h0 = wb['主页']
    st = {k: copy.copy(h0[a]._style) for k, a in dict(title='A1', note='A2', sec='A5', head='A6', body='A7', bodyl='C7').items()}
    for n in ('主页', '使用说明', '对接源_01水果', '对接源_02物料', '对接源_01入库吨位', '对接源_01库存', '收入成本映射', '自动规则', '科目表', '期初余额', '资金日记账', '成本费用登记表',
              '对账补充行', '常用分录参考', '_自动清单', '杨洋欠款', '支付宝'):
        del wb[n]
    for n in list(wb.defined_names):
        del wb.defined_names[n]
    for ws in wb:
        for c in ws._cells.values():
            if getattr(c, '_hyperlink', None): c._hyperlink = None
        if ws.title not in (XN, LN, VN, '结转损益', '借款汇总', '科目余额表'):
            remap(ws)
    params(wb); entries(wb); business(wb, None); bridge(wb); ledger(wb); vouchers(wb)
    g = closing(wb)
    lists(wb); cash(wb); balances(wb); account_table(wb); closing_view(wb, g); pricing_view(wb); stock_value(wb); company(wb)
    retext(wb, set())
    home(wb, st)
    from text import help_sheet
    help_sheet(wb, '03', st, 1, lines=notes03())
    hidden = [PR, EN, CN, UL, S1N, S2N, IVN, IFN, JN, FN, BN, PN, MN, OPN, KN, YN, SN]
    order = ['主页', '使用说明'] + [n for _, L_ in VIEW for n, _ in L_] + hidden
    assert set(order) == set(wb.sheetnames), set(order) ^ set(wb.sheetnames)
    wb._sheets = [wb[n] for n in order]
    for ws in wb:
        reset_view(ws)
        ws.sheet_state = 'hidden' if ws.title in hidden else 'visible'
    wb.active = 0
    wb['主页'].sheet_view.tabSelected = True
    wb._external_links = []
    link(wb, F02, ['主页', '水果财务取数接口', '往来取数接口', '库存等级接口', '物料成本接口', '入库计价接口'])
    link(wb, F05, ['主页', '资金日记账', '成本费用登记表', '对账补充行', '原料入库计价', '手工凭证', '库存单价与设置', '期初余额', '科目表', '收入成本映射'])
    used = shorten(wb, DYN, {LN, VN, JN, FN, BN, PN, MN, PR, CN}); print('names', len(used))
    # nothing may point at a sheet that is gone, or at the outside from anywhere but a hidden sheet, the home page or a setting cell
    names = set(wb.sheetnames); bad = {}
    for ws in wb:
        for (r, c), x in ws._cells.items():
            v = getattr(x, '_value', None)
            if isinstance(v, str) and v.startswith('=') and '!' in v:
                def chk(ext, sh, *a):
                    if not ext and sh not in names: bad.setdefault((ws.title, sh), f'{CL(c)}{r}')
                    if ext and ws.title not in hidden + ['主页']: bad.setdefault((ws.title, ext), f'{CL(c)}{r}')
                refs(v, chk)
                if '#REF' in v: bad.setdefault((ws.title, '#REF'), f'{CL(c)}{r}')
            if isinstance(v, str) and len(v) > 8000: bad.setdefault((ws.title, 'long'), (f'{CL(c)}{r}', len(v)))
    wb.calculation.fullCalcOnLoad = True; wb.calculation.calcMode = 'auto'
    wb.properties.creator = ''; wb.properties.lastModifiedBy = ''
    nf = {ws.title: sum(1 for c in ws._cells.values() if isinstance(getattr(c, '_value', None), str) and c._value.startswith('=')) for ws in wb}
    os.makedirs(OUT, exist_ok=True)
    wb.save(OUT + F03)
    print('03 saved', sum(nf.values()), 'formulas'); print('problems', bad)
    print(sorted(nf.items(), key=lambda t: -t[1])[:20])


if __name__ == '__main__':
    main()
