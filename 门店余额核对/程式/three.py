"""重做 余额核对 / 差额明细 / 月度差额追查 三张表＋一张隐藏辅助表 核对辅助。算法只有一句：
门店余额（上月末）＋本月收款－本月付款 ±跨期 ＝ 应有余额，直接减银行余额；差额一分不差地等于列出来的那些流水。"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink
from copy import copy

LAST = 30204                       # 数据录入 其他子表统一取到这一行
HN = LAST - 4 + 1                  # 数据录入 第 4 行（表头）起的行数
EXTRA = 4000                       # 在 数据录入 中间插行，最多还能多这么多行
HE = HN + 2 + EXTRA                # 核对辅助 最后一行（第 3 行对表头那一行）
NAMES = {'B': '流水日期', 'C': '流水账户', 'D': '流水类别', 'E': '流水摘要', 'F': '流水收入', 'G': '流水支出', 'I': '流水归属', 'J': '流水平台', 'L': '流水所属月'}   # 工作簿名称 → 数据录入 该列第 4 行到 LAST
LIST = 3000                        # 差额明细 最多列多少条
LR0, LR1 = 9, 8 + LIST
STAT = '门店月度收支统计'
S0, S1 = 5, 684                    # 统计表每店每月的行（含已关门店）
FN = '微软雅黑'
WHY = ['归属没填', '归属名称不认识', '所属月份没填', '公司账户没填']
VIEW = ['全部差额'] + WHY + ['跨期（正常，不算差额）']
SCOPE = ['截至本月累计', '只看本月新增']
HOW = ['I 列补上归属。整笔收款还没分到门店的，先填「明细表」',
       'I 列改成【基础资料】F 列里的名称（「-」也不行）',
       'L 列补上所属月份，例如 202601',
       'C 列补上公司账户；分配行的收支要正好冲平']

NAVY, TEAL, HEAD, PALE, YEL, WHITE, GREY = '154682', '126B65', '1F4E79', 'EAF2F8', 'FFF2CC', 'FFFFFF', 'F5F7F9'
fill = lambda c: PatternFill('solid', fgColor='FF' + c)
_s = Side(style='thin', color='FFC9D3DC'); BOX = Border(left=_s, right=_s, top=_s, bottom=_s)
MON = '#,##0.00_ ;[Red]-#,##0.00_ ;"-"_ '; CNT = '#,##0_ ;-#,##0_ ;"-"_ '; DAY = 'yyyy/mm/dd;;'
_c = {}


def put(ws, a, v=None, size=10, bold=False, color='1F2D3A', bg=None, h='left', fmt=None, box=True, wrap=False, u=None, pad=False):
    c = ws[a] if isinstance(a, str) else ws.cell(*a)
    if v is not None:
        c.value = v
    k = (size, bold, color, bg, h, fmt, box, wrap, u, pad)
    if k in _c and _c[k].parent is ws:
        c._style = copy(_c[k]._style); return c
    c.font = Font(name=FN, size=size, bold=bold, color='FF' + color, underline=u)
    c.alignment = Alignment(horizontal=h, vertical='center', wrap_text=wrap, indent=1 if h == 'left' and (box or pad) else 0)
    if bg: c.fill = fill(bg)
    if fmt: c.number_format = fmt
    if box: c.border = BOX
    _c[k] = c
    return c


def head(ws, a, v, bg=HEAD): return put(ws, a, v, bold=True, color=WHITE, bg=bg, h='center', wrap=True)
def band(ws, r, c0, c1, text, bg=NAVY):
    for c in range(c0, c1 + 1): put(ws, (r, c), bg=bg, box=False)
    put(ws, (r, c0), text, size=11, bold=True, color=WHITE, bg=bg, box=False); ws.row_dimensions[r].height = 24
def merge(ws, r, c0, c1, v, **k):
    for c in range(c0, c1 + 1): put(ws, (r, c), **k)
    put(ws, (r, c0), v, **k); ws.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c1)
def go(ws, a, sheet, ref, text, **k):
    c = put(ws, a, text, bold=True, color='086BB9', u='single', h='center', **k)
    c.hyperlink = Hyperlink(ref=c.coordinate, location=f"'{sheet}'!{ref}", display=text); return c
def dv(ws, a, src, title, text):
    d = DataValidation(type='list', formula1=src, allow_blank=False, showErrorMessage=True, errorTitle='请从下拉里选', error='请点右边的小箭头选一个',
                       showInputMessage=True, promptTitle=title, prompt=text); d.add(a); ws.add_data_validation(d)
def page(ws, freeze, zoom=90):
    ws.sheet_view.showGridLines = False; ws.sheet_view.zoomScale = zoom; ws.sheet_view.zoomScaleNormal = zoom; ws.freeze_panes = freeze
    ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_margins.left = ws.page_margins.right = 0.4


def build(month=202601, cuts=()):
    wb = Workbook(); a = wb.active; a.title = '余额核对'; b = wb.create_sheet('差额明细'); m = wb.create_sheet('月度差额追查'); k = wb.create_sheet('核对辅助')
    helper(k); main(a, month, cuts); detail(b); trace(m)
    return wb


# ---------------------------------------------------------------- 隐藏辅助表：每行流水 8 格，空行直接跳过
def rng(c): return f'核对辅助!${c}$3:${c}${HE}'
def helper(k):
    I = lambda c: f'INDEX({NAMES[c]},ROW()-2)'
    for c, t in zip('ABCDEFGHI', ('净额', '日期', '所属月', '原因', '账户', '影响差额', '平台', '列表序号', '分配没冲平')): k[f'{c}1'] = t
    k['H2'] = 0
    for r in range(3, HE + 1):
        k[f'A{r}'] = f'=IF(ROW()-2>ROWS(流水收入),0,N({I("F")})-N({I("G")}))'
        k[f'B{r}'] = f'=IF(A{r}=0,0,INT(N({I("B")})))'
        k[f'C{r}'] = f'=IF(A{r}=0,0,IFERROR(IF((ABS(MOD({I("L")}*1,100)-6.5)<6)*({I("L")}*1>190000),{I("L")}*1,0),0))'
        k[f'E{r}'] = f'=IF(A{r}=0,0,IFERROR(MATCH({I("C")},数据录入!$C$5:$C$18,0),0))'
        k[f'I{r}'] = f'=IF($L$9*(A{r}<>0)*(E{r}=0)=0,0,IF(ABS(SUMIFS($A$3:$A${HE},$B$3:$B${HE},B{r},$E$3:$E${HE},0))>0.004,1,0))'
        k[f'D{r}'] = (f'=IF(A{r}=0,0,IF((C{r}>0)*(C{r}<$L$3),I{r}*4,IF({I("I")}&""="",1,IF(ISNA(MATCH({I("I")},基础资料!$F$2:$F$200,0)),2,IF(C{r}=0,3,I{r}*4)))))')
        k[f'F{r}'] = f'=IF(D{r}=0,0,IF(D{r}=4,A{r},IF(I{r}=1,0,-A{r})))'
        k[f'G{r}'] = f'=IF(F{r}=0,"",IF({I("J")}&""="","没写平台",{I("J")}))'
        k[f'H{r}'] = (f'=H{r-1}+IF(A{r}=0,0,IF($L$8=5,(D{r}=0)*((C{r}>$L$4)*(B{r}<=$L$6)+(C{r}<=$L$4)*(B{r}>$L$6))*(B{r}>$L$7),'
                      f'(F{r}<>0)*(B{r}<=$L$6)*(B{r}>$L$7)*(($L$8=0)+(D{r}=$L$8)>0)))')
    P = [('统计年份', f'={STAT}!$B$2'), ('本年 1 月', '=L2*100+1'), ('所选月份', '=余额核对!$C$5'), ('第几个月', '=IFERROR(MATCH(L4,$N$3:$N$14,0),1)'),
         ('银行核对日', '=INDEX($O$3:$O$14,L5)'), ('只看此日以后', f'=IF(差额明细!$F$5="{SCOPE[1]}",IF(L5=1,-1,INDEX($O$3:$O$14,L5-1)),-1)'),
         ('看哪一类', '=IFERROR(MATCH(差额明细!$D$5,$K$20:$K$25,0)-1,0)'),
         ('没账户的行有没有不平', '=IF(SUMPRODUCT((ABS($Y$3:$Y$14)>0.004)*1)+(ABS(SUMIFS($A$3:$A$%d,$E$3:$E$%d,0))>0.004)>0,1,0)' % (HE, HE)),
         ('银行年初余额', '=SUM(数据录入!$H$5:$H$18)'), ('上年业务合计', f'=SUMIFS($A$3:$A${HE},$C$3:$C${HE},"<"&L3,$C$3:$C${HE},">0")'),
         ('流水录到', f'=MAX($B$3:$B${HE})'), ('门店年初余额', f'={STAT}!$G$689'), ('年初差', '=ROUND(L13-L11-L10,2)'),
         ('数据录入最后用到的行', '=IFERROR(MATCH(9E+307,数据录入!$B$4:$B$60000,1)+3,0)'), ('公式算到第几行', f'=MIN(ROWS(流水日期),ROWS($A$3:$A${HE}))+3')]
    k['K1'], k['L1'] = '参数', '值'
    for i, (t, f) in enumerate(P, 2): k[f'K{i}'], k[f'L{i}'] = t, f   # L2..L16
    for i, t in enumerate(VIEW): k[f'K{20+i}'] = t
    for i, t in enumerate(SCOPE): k[f'K{27+i}'] = t
    for i, t in enumerate(WHY): k[f'K{30+i}'], k[f'L{30+i}'] = t, HOW[i]
    # 十二个月
    for c, t in zip('NOPQRSTUVWXY', ('月份', '银行核对日', '统计表收入', '统计表支出', '不在统计表的收入', '不在统计表的支出', '流水净额', '银行先收付', '银行后收付', '银行余额', '累计手工数', '没账户净额')): k[f'{c}1'] = t
    A, B, C, D, E = (f'${c}$3:${c}${HE}' for c in 'ABCDE')
    for i in range(12):
        r = 3 + i
        k[f'N{r}'] = f'=$L$2*100+{i+1}'; k[f'O{r}'] = f'=余额核对!$C${30+i}'
        for c, s in (('P', 'D'), ('Q', 'E')): k[f'{c}{r}'] = f'=SUMIFS({STAT}!${s}${S0}:${s}${S1},{STAT}!$C${S0}:$C${S1},N{r})'
        for c, s in (('R', 'F'), ('S', 'G')): k[f'{c}{r}'] = f'=SUMPRODUCT(SUMIFS(数据录入!${s}$5:${s}${LAST},数据录入!$I$5:$I${LAST},$AC$3:$AC$17,数据录入!$L$5:$L${LAST},N{r}))'
        k[f'T{r}'] = f'=SUMIFS({A},{D},0,{C},N{r})+SUMIFS({A},{D},4,{C},N{r})'
        k[f'U{r}'] = f'=SUMIFS({A},{D},0,{C},">"&N{r},{B},"<="&O{r})+SUMIFS({A},{D},4,{C},">"&N{r},{B},"<="&O{r})'
        k[f'V{r}'] = f'=SUMIFS({A},{D},0,{C},"<="&N{r},{B},">"&O{r})+SUMIFS({A},{D},4,{C},"<="&N{r},{B},">"&O{r})'
        k[f'W{r}'] = f'=$L$10+SUMIFS({A},{E},">0",{B},"<="&O{r})'
        k[f'X{r}'] = f'=ROUND(SUM(P$3:P{r})-SUM(Q$3:Q{r})+SUM(R$3:R{r})-SUM(S$3:S{r})-SUM(T$3:T{r}),2)'
        k[f'Y{r}'] = f'=ROUND(SUMIFS({A},{E},0,{B},"<="&O{r}),2)'
    # 基础资料有、统计表没有的归属（预收、明细表、股东借款、内部转款……）
    k['AA1'], k['AC1'] = '归属不在统计表', '名单'; k['AA2'] = 0
    for i in range(199):
        r = 3 + i; n = f'INDEX(基础资料!$F$2:$F$200,ROW()-2)'
        k[f'AA{r}'] = f'=AA{r-1}+IF({n}&""="",0,IF(COUNTIF({STAT}!$B${S0}:$B${S1},{n})=0,1,0))'
    for i in range(15):
        k[f'AC{3+i}'] = f'=IF(ROW()-2>$AA$201,"（没有）",INDEX(基础资料!$F$2:$F$200,MATCH(ROW()-3,$AA$2:$AA$201,1)))'
    k.sheet_state = 'hidden'


# ---------------------------------------------------------------- 余额核对
COLS = ['月份', '银行核对日', '门店余额\n（上月末）', '＋ 本月收款', '－ 本月付款', '＝ 门店余额\n（本月末）', '± 跨期', '＝ 应有余额', '银行余额', '差额\n（应有－银行）', '结果']
def main(a, month, cuts):
    page(a, 'A10')
    for c, w in zip('ABCDEFGHIJKL', (2, 13, 14, 18, 18, 18, 18, 18, 18, 18, 19, 20)): a.column_dimensions[c].width = w
    for c in range(1, 13): put(a, (2, c), bg=NAVY, box=False)
    put(a, 'B2', '余额核对', size=18, bold=True, color=WHITE, bg=NAVY, box=False); a.row_dimensions[2].height = 36
    put(a, 'D2', '门店余额 ＋ 收款 － 付款，直接跟银行余额比。对不上就是差额，不做任何冲抵。', size=11, color=WHITE, bg=NAVY, box=False)
    a.row_dimensions[1].height = 6; a.row_dimensions[3].height = 6; a.row_dimensions[4].height = 6
    put(a, 'B5', '选择月份', size=11, bold=True, h='center', bg=PALE); put(a, 'C5', month, size=14, bold=True, h='center', bg=YEL, color='C00000', fmt='0')
    dv(a, 'C5', '$B$30:$B$41', '① 点这里', '选要核对的月份，三张表一起换。')
    put(a, 'D5', '← ① 点这里选月份', color='C00000', bold=True, box=False)
    merge(a, 5, 7, 12, '=IF(核对辅助!$L$15>核对辅助!$L$16-1500,"※ 【数据录入】已用到第 "&TEXT(核对辅助!$L$15,"#,##0")&" 行，公式只算到第 "&TEXT(核对辅助!$L$16,"#,##0")&" 行，快满了：在中间插入空行再录，最多到第 "&TEXT(ROWS(核对辅助!$A$3:$A$%d)+3,"#,##0")&" 行"' % HE + ',"流水录到 "&TEXT(核对辅助!$L$12,"yyyy/mm/dd")&"（第 "&TEXT(核对辅助!$L$15,"#,##0")&" 行），公式算到第 "&TEXT(核对辅助!$L$16,"#,##0")&" 行")', size=9, color='5B6B79', box=False, h='right')
    a.conditional_formatting.add('G5:L5', FormulaRule(formula=['LEFT($G$5,1)="※"'], font=Font(name=FN, bold=True, color='FFC00000')))
    a.row_dimensions[5].height = 28; a.row_dimensions[6].height = 8
    for i, t in enumerate(COLS): head(a, (7, 2 + i), t, NAVY if i in (7, 8, 9) else HEAD)
    a.row_dimensions[7].height = 34; a.row_dimensions[8].height = 40
    for i, c in enumerate('BCDEFGHIJKL'):
        put(a, f'{c}8', f'=INDEX({c}30:{c}41,核对辅助!$L$5)', size=13 if c in 'IJK' else 11, bold=True, h='center' if c in 'BCL' else 'right',
            fmt={'B': '0', 'C': DAY, 'L': None}.get(c, MON), bg=PALE if c in 'IJ' else (YEL if c == 'K' else WHITE))
    e = '$L$28'          # 最大的原因排第几
    merge(a, 9, 2, 12, f'=IF(ABS(K8)<0.005,"✔ "&B8&" 对上了：门店余额和银行余额一致。","✘ "&B8&" 没对上：银行比门店"&IF(K8<0,"多 ","少 ")&TEXT(ABS(K8),"#,##0.00")&" 元。最大的一项是「"&INDEX(B19:B24,{e})&"」，影响 "&TEXT(INDEX(F19:F24,{e}),"#,##0.00")&" 元"&IF(INDEX(E19:E24,{e})>0,"（"&INDEX(E19:E24,{e})&" 笔）","")&"。")',
          size=12, bold=True, color='1F2D3A', bg=GREY, h='left')
    a.row_dimensions[9].height = 34; a.row_dimensions[10].height = 8
    band(a, 11, 2, 12, '三步操作', TEAL)
    for i, (t, x) in enumerate((('① 点哪里', '点上面黄色的 C5，选月份。'), ('② 看哪列', '看 K 列「差额」。0 就是对上；不是 0，再看下面「差在哪里」，金额最大的先查。'),
                                ('③ 查哪里', '点「看明细」，在【差额明细】逐笔看；点蓝色行号，就跳到【数据录入】那一行，改完差额马上变。'))):
        merge(a, 12 + i, 2, 3, t, size=11, bold=True, color=TEAL, h='center', bg=PALE); merge(a, 12 + i, 4, 12, x, size=11)
        a.row_dimensions[12 + i].height = 24
    a.row_dimensions[15].height = 8
    band(a, 16, 2, 12, '差在哪里（所选月份，累计）'); a.row_dimensions[17].height = 4; a.row_dimensions[18].height = 22
    merge(a, 18, 2, 4, '原因', bold=True, color=WHITE, bg=HEAD, h='center'); head(a, 'E18', '笔数'); head(a, 'F18', '影响差额')
    merge(a, 18, 7, 11, '怎么改', bold=True, color=WHITE, bg=HEAD, h='center'); head(a, 'L18', '查明细')
    A, B, C, D, E, F = (rng(c) for c in 'ABCDEF')
    fix = [('年初余额两边不一致', '=核对辅助!$L$14', '【数据录入】H5:H18 银行年初合计，跟【门店月度收支统计】G691 对一下'),
           ('统计表被手工加过数', '=INDEX(核对辅助!$X$3:$X$14,核对辅助!$L$5)', '【门店月度收支统计】D、E 列有公式被加了数字，流水里没有这笔')]
    for i in range(6):
        r = 19 + i; a.row_dimensions[r].height = 22
        if i < 4:
            merge(a, r, 2, 4, WHY[i], bold=True)
            put(a, f'E{r}', f'=COUNTIFS({D},{i+1},{F},"<>0",{B},"<="&核对辅助!$L$6)', h='right', fmt=CNT); put(a, f'F{r}', f'=ROUND(SUMIFS({F},{D},{i+1},{B},"<="&核对辅助!$L$6),2)', h='right', fmt=MON, bold=True)
            merge(a, r, 7, 11, HOW[i]); go(a, f'L{r}', '差额明细', 'A1', '看明细 →')
        else:
            t, f, h = fix[i - 4]
            merge(a, r, 2, 4, t, bold=True); put(a, f'E{r}', 0, h='right', fmt=CNT); put(a, f'F{r}', f, h='right', fmt=MON, bold=True); merge(a, r, 7, 11, h)
            go(a, f'L{r}', STAT, 'G691' if i == 4 else 'D5', '去看 →')
    merge(a, 25, 2, 4, '合计', bold=True, bg=PALE, h='center'); put(a, 'E25', '=SUM(E19:E24)', bold=True, bg=PALE, h='right', fmt=CNT); put(a, 'F25', '=SUM(F19:F24)', bold=True, bg=PALE, h='right', fmt=MON)
    merge(a, 25, 7, 12, '=IF(ABS(F25-K8)<0.005,"✔ 跟上面的差额一分不差，差额全部找到出处","※ 跟上面的差额不一样，请查【月度差额追查】")', bold=True, bg=PALE, color=TEAL)
    a.row_dimensions[25].height = 24; a.row_dimensions[26].height = 8
    band(a, 27, 2, 12, '全年一览（C 列的银行核对日可以改）')
    # L28：最大的一项排第几（白字小格，不占版面）
    put(a, 'L28', '=IF(MAX(F19:F24)>=-MIN(F19:F24),MATCH(MAX(F19:F24),F19:F24,0),MATCH(MIN(F19:F24),F19:F24,0))', size=8, color=WHITE, box=False, h='right')
    a.row_dimensions[28].height = 4
    for i, t in enumerate(COLS): head(a, (29, 2 + i), t)
    a.row_dimensions[29].height = 34
    for i in range(12):
        r = 30 + i; h = f'核对辅助!${{}}${3+i}'; a.row_dimensions[r].height = 21
        put(a, f'B{r}', f'={STAT}!$B$2*100+{i+1}', h='center', bold=True, fmt='0')
        put(a, f'C{r}', cuts[i], h='center', fmt='yyyy/mm/dd', bg=YEL)
        put(a, f'D{r}', f'={STAT}!$G$689' if i == 0 else f'=G{r-1}', h='right', fmt=MON)
        put(a, f'E{r}', f'=ROUND({h.format("P")}+{h.format("R")},2)', h='right', fmt=MON); put(a, f'F{r}', f'=ROUND({h.format("Q")}+{h.format("S")},2)', h='right', fmt=MON)
        put(a, f'G{r}', f'=ROUND(D{r}+E{r}-F{r},2)', h='right', fmt=MON)
        put(a, f'H{r}', f'=ROUND({h.format("U")}-{h.format("V")},2)', h='right', fmt=MON)
        put(a, f'I{r}', f'=ROUND(G{r}+H{r},2)', h='right', fmt=MON); put(a, f'J{r}', f'=ROUND({h.format("W")},2)', h='right', fmt=MON)
        put(a, f'K{r}', f'=ROUND(I{r}-J{r},2)', h='right', fmt=MON, bold=True)
        put(a, f'L{r}', f'=IF(ABS(K{r})<0.005,"✔ 对上","✘ 没对上")', h='center', bold=True)
    merge(a, 42, 2, 12, '跨期：钱已经进出银行、归属以后月份的加上；归属本月或以前、银行核对日以后才收付的减去。两种都是正常的，不算差额。', color='5B6B79', size=9)
    a.row_dimensions[42].height = 20
    red, grn = Font(name=FN, bold=True, color='FFC00000'), Font(name=FN, bold=True, color='FF1B7F3B')
    for rg, c in (('L8', 'L8'), ('L30:L41', 'L30'), ('B9:L9', '$B$9'), ('G25:L25', '$G$25')):
        a.conditional_formatting.add(rg, FormulaRule(formula=[f'LEFT({c},1)="✔"'], font=grn)); a.conditional_formatting.add(rg, FormulaRule(formula=[f'LEFT({c},1)<>"✔"'], font=red))
    a.conditional_formatting.add('B30:K41', FormulaRule(formula=['$B30=$C$5'], fill=PatternFill(bgColor='FFDDEBF7')))
    a.conditional_formatting.add('B19:L24', FormulaRule(formula=['AND(ROW()-18=$L$28,$F19<>0)'], fill=PatternFill(bgColor='FFFDE9E7')))
    a.print_area = 'A1:L42'


# ---------------------------------------------------------------- 差额明细
DC = ['序号', '流水行号', '日期', '公司账户', '摘要', '收入', '支出', '归属', '电商平台', '所属月份', '原因', '影响差额', '怎么改']
def detail(b):
    page(b, 'D9')
    for c, w in zip('ABCDEFGHIJKLMN', (2, 8, 11, 20, 16, 36, 16, 16, 24, 20, 12, 20, 17, 50)): b.column_dimensions[c].width = w
    for c in range(1, 15): put(b, (2, c), bg=NAVY, box=False)
    put(b, 'B2', '差额明细', size=18, bold=True, color=WHITE, bg=NAVY, box=False); b.row_dimensions[2].height = 36; b.row_dimensions[1].height = b.row_dimensions[3].height = 6
    put(b, 'E2', '这里列的每一笔，加起来就是差额。点蓝色行号，跳到【数据录入】那一行去改。', size=11, color=WHITE, bg=NAVY, box=False)
    go(b, 'N2', '余额核对', 'C5', '← 返回余额核对', bg=PALE)
    for c, t in zip('BCDEFGHIJKLMN', ('月份', None, '看哪一类', None, '看多久', '笔数', '列出金额', '核对')):
        if t: head(b, f'{c}4', t, TEAL)
    b.merge_cells('B4:C4'); b.merge_cells('D4:E4'); b.merge_cells('I4:N4'); [head(b, f'{c}4', None, TEAL) for c in 'CEJKLMN']
    put(b, 'C5', bg=PALE); put(b, 'B5', '=余额核对!$C$5', size=12, bold=True, h='center', bg=PALE, fmt='0'); b.merge_cells('B5:C5')
    put(b, 'E5', bg=YEL); put(b, 'D5', VIEW[0], size=11, bold=True, h='center', bg=YEL, color='C00000'); b.merge_cells('D5:E5')
    put(b, 'F5', SCOPE[0], size=11, bold=True, h='center', bg=YEL, color='C00000')
    dv(b, 'D5', '核对辅助!$K$20:$K$25', '看哪一类', '选「全部差额」，或只看一种原因。'); dv(b, 'F5', '核对辅助!$K$27:$K$28', '看多久', '累计，或只看这个月新出现的。')
    put(b, 'G5', f'=核对辅助!$H${HE}', size=12, bold=True, h='center', fmt='#,##0')
    put(b, 'H5', f'=ROUND(SUM($M${LR0}:$M${LR1}),2)', size=12, bold=True, h='right', fmt=MON)
    A, B, D, F = (rng(c) for c in 'ABDF')
    msg = (f'=IF($G$5>{LIST},"※ 超过 {LIST:,} 笔，只列出前 {LIST:,} 笔。先改掉一些，或只选一种原因、只看本月新增。",'
           f'IF(核对辅助!$L$8=5,"跨期是正常的：银行先收付的加上，后收付的减去，不算差额。",IF($G$5=0,"✔ 没有这一类的流水。",'
           f'IF((核对辅助!$L$8=0)*(核对辅助!$L$7<0),"✔ 列出 "&TEXT($H$5,"#,##0.00")&" ＋ 年初和统计表手工数 "&TEXT(SUM(余额核对!$F$23:$F$24),"#,##0.00")&" ＝ 差额 "&TEXT(余额核对!$K$8,"#,##0.00"),"影响差额：负数＝银行有、门店没有；正数＝门店有、银行没有。"))))')
    for c in 'JKLMN': put(b, f'{c}5')
    put(b, 'I5', msg, size=10, bold=True, wrap=True); b.merge_cells('I5:N5'); b.row_dimensions[4].height = 20; b.row_dimensions[5].height = 30
    put(b, 'B6', '黄色两格可以选；月份回【余额核对】C5 选。可以用第 8 行的筛选按钮再细分。', color='5B6B79', size=9, box=False); b.row_dimensions[7].height = 4
    for i, t in enumerate(DC): head(b, (8, 2 + i), t)
    put(b, 'M8', '=IF(核对辅助!$L$8=5,"跨期调整","影响差额")', bold=True, color=WHITE, bg=HEAD, h='center')
    b.row_dimensions[8].height = 24; b.auto_filter.ref = f'B8:N{LR1}'
    L = lambda c: f'INDEX({NAMES[c]},$A{{0}})'
    H = lambda c: f'INDEX(核对辅助!${c}$3:${c}${HE},$A{{0}})'
    spec = [('B', '=IF($A{0}="","",ROW()-8)', 'center', '0'), ('C', '=IF($A{0}="","",HYPERLINK("#\'数据录入\'!B"&($A{0}+ROW(数据录入!$B$4)-1),$A{0}+ROW(数据录入!$B$4)-1))', 'center', None),
            ('D', f'=IF($A{{0}}="","",{L("B")})', 'center', 'yyyy/mm/dd'), ('E', f'=IF($A{{0}}="","",{L("C")}&"")', 'left', None), ('F', f'=IF($A{{0}}="","",IF({L("E")}&""="",{L("D")}&"",{L("E")}&""))', 'left', None),
            ('G', f'=IF($A{{0}}="","",N({L("F")}))', 'right', MON), ('H', f'=IF($A{{0}}="","",N({L("G")}))', 'right', MON), ('I', f'=IF($A{{0}}="","",{L("I")}&"")', 'left', None),
            ('J', f'=IF($A{{0}}="","",{L("J")}&"")', 'left', None), ('K', f'=IF($A{{0}}="","",{L("L")}&"")', 'center', None),
            ('L', f'=IF($A{{0}}="","",IF(核对辅助!$L$8=5,IF({H("B")}>核对辅助!$L$6,"跨期：银行后收付","跨期：银行先收付"),INDEX(核对辅助!$K$30:$K$33,{H("D")})))', 'left', None),
            ('M', f'=IF($A{{0}}="","",IF(核对辅助!$L$8=5,IF({H("B")}>核对辅助!$L$6,-1,1)*{H("A")},{H("F")}))', 'right', MON),
            ('N', f'=IF($A{{0}}="","",IF(核对辅助!$L$8=5,"正常，不用改",INDEX(核对辅助!$L$30:$L$33,{H("D")})))', 'left', None)]
    for r in range(LR0, LR1 + 1):
        b[f'A{r}'] = f'=IF(ROW()-8>$G$5,"",MATCH(ROW()-9,核对辅助!$H$2:$H${HE},1))'
        b[f'A{r}'].font = Font(name=FN, size=8, color='FFFFFFFF')
        for c, f, h, fmt in spec:
            put(b, f'{c}{r}', f.format(r), h=h, fmt=fmt, box=False, pad=True, **({'color': '086BB9', 'u': 'single', 'bold': True} if c == 'C' else {'bold': True} if c == 'M' else {}))
    rg = f'${{}}${LR0}:${{}}${LR1}'; pink = PatternFill(bgColor='FFFBD5D5')
    line = Border(left=_s, right=_s, top=_s, bottom=_s)
    for c, n in (('I', (1, 2)), ('K', (3,)), ('E', (4,))):
        cond = '+'.join(f'($L9="{WHY[i-1]}")' for i in n)
        b.conditional_formatting.add(rg.format(c, c).replace('$', ''), FormulaRule(formula=[f'({cond})>0'], fill=pink))
    b.conditional_formatting.add(f'B{LR0}:N{LR1}', FormulaRule(formula=['$A9<>""'], border=line))
    for c, p in (('$I$5', 'I5:N5'),): b.conditional_formatting.add(p, FormulaRule(formula=[f'LEFT({c},1)="※"'], font=Font(name=FN, bold=True, color='FFC00000')))
    b.print_area = f'B2:N60'; b.print_title_rows = '8:8'


# ---------------------------------------------------------------- 月度差额追查
PLAT = ['聚合', '健E卡', '福建星驿支付科技有限公司', '美团提现', '美团', '饿了么', '24小时微信', '24小时微信回款', '企健网', '医卡通', '医保', '自助药机', '京东秒送']
def trace(m):
    page(m, 'A4')
    for c, w in zip('ABCDEFGHIJK', (2, 27, 17, 17, 17, 17, 25, 17, 17, 17, 23)): m.column_dimensions[c].width = w
    for c in range(1, 12): put(m, (2, c), bg=NAVY, box=False)
    put(m, 'B2', '月度差额追查', size=18, bold=True, color=WHITE, bg=NAVY, box=False); m.row_dimensions[2].height = 36; m.row_dimensions[1].height = m.row_dimensions[3].height = 6
    put(m, 'D2', '看差额从哪个月、哪个平台、哪个账户、哪家门店来的。这张表不用填。', size=11, color=WHITE, bg=NAVY, box=False); go(m, 'K2', '余额核对', 'C5', '← 返回余额核对', bg=PALE); put(m, 'J2', '=余额核对!$C$5', size=11, bold=True, color=WHITE, bg=NAVY, box=False, h='right', fmt='"所选月份 "0')
    band(m, 4, 2, 11, '一、差额是哪个月来的（全年）')
    for i, t in enumerate(['月份', '上月累计差额', '归属没填', '归属名称不认识', '所属月份没填', '公司账户没填', '年初及手工数', '本月新增差额', '累计差额', '提示']): head(m, (5, 2 + i), t)
    m.row_dimensions[5].height = 24
    B, D, F, E = (rng(c) for c in 'BDFE')
    for i in range(12):
        r = 6 + i; q = 30 + i; lo = '-1' if i == 0 else f'余额核对!$C${q-1}'; m.row_dimensions[r].height = 20
        put(m, f'B{r}', f'=余额核对!$B${q}', h='center', bold=True, fmt='0'); put(m, f'C{r}', 0 if i == 0 else f'=J{r-1}', h='right', fmt=MON)
        for j, c in enumerate('DEFG'): put(m, f'{c}{r}', f'=ROUND(SUMIFS({F},{D},{j+1},{B},"<="&余额核对!$C${q},{B},">"&{lo}),2)', h='right', fmt=MON)
        put(m, f'H{r}', f'=核对辅助!$L$14+核对辅助!$X$3' if i == 0 else f'=ROUND(核对辅助!$X${3+i}-核对辅助!$X${2+i},2)', h='right', fmt=MON)
        put(m, f'I{r}', f'=ROUND(SUM(D{r}:H{r}),2)', h='right', fmt=MON, bold=True); put(m, f'J{r}', f'=ROUND(C{r}+I{r},2)', h='right', fmt=MON, bold=True)
        put(m, f'K{r}', f'=IF(ABS(J{r}-余额核对!$K${q})>0.004,"※ 跟余额核对不一致",IF(I{r}=0,"没有新增",IF(ABS(I{r})>=MAX(MAX($I$6:$I$17),-MIN($I$6:$I$17)),"★ 这个月新增最多，先查","有新增")))', bold=True)
    m.conditional_formatting.add('B6:K17', FormulaRule(formula=['LEFT($K6,1)="★"'], fill=PatternFill(bgColor='FFFDE9E7')))
    m.conditional_formatting.add('B6:B17', FormulaRule(formula=['$B6=$J$2'], fill=PatternFill(bgColor='FFFFE699')))
    m.conditional_formatting.add('K6:K17', FormulaRule(formula=['OR(LEFT(K6,1)="★",LEFT(K6,1)="※")'], font=Font(name=FN, bold=True, color='FFC00000')))
    merge(m, 18, 2, 11, '="另外看一下：内部转款进出合计 "&TEXT(SUMIFS(数据录入!$F$5:$F$%d,数据录入!$I$5:$I$%d,"内部转款",数据录入!$B$5:$B$%d,"<="&核对辅助!$L$6)-SUMIFS(数据录入!$G$5:$G$%d,数据录入!$I$5:$I$%d,"内部转款",数据录入!$B$5:$B$%d,"<="&核对辅助!$L$6),"#,##0.00")&" 元（截至所选月份），转出转入都录全了应该是 0。它两边都算了，不影响上面的差额。"' % ((LAST,) * 6), color='5B6B79')
    m.row_dimensions[18].height = 22; m.row_dimensions[19].height = 8
    band(m, 20, 2, 5, '二、是哪个平台（所选月份，累计）'); band(m, 20, 7, 11, '三、是哪个账户（所选月份，累计）')
    for c, t in zip('BCDE', ('平台', '笔数', '影响差额', '')): head(m, f'{c}21', t)
    for c, t in zip('GHIJK', ('公司账户', '笔数', '影响差额', '', '')): head(m, f'{c}21', t)
    m.merge_cells('D21:E21'); m.merge_cells('I21:K21')
    G = rng('G'); n = len(PLAT); cut = f'{B},"<="&核对辅助!$L$6'
    tot = f'SUMIFS({F},{cut})'
    for i in range(n + 3):
        r = 22 + i; m.row_dimensions[r].height = 19; last, blank = i == n + 1, i == n
        if i < n: put(m, f'B{r}', PLAT[i], bg=YEL)
        else: put(m, f'B{r}', ['没写平台', '其他平台', '合计'][i - n], bold=i == n + 2, bg=PALE if i == n + 2 else None)
        if i <= n:
            put(m, f'C{r}', f'=COUNTIFS({G},$B{r},{cut})', h='right', fmt=CNT); put(m, f'D{r}', f'=ROUND(SUMIFS({F},{G},$B{r},{cut}),2)', h='right', fmt=MON, bold=True)
        elif i == n + 1:
            put(m, f'C{r}', f'=C{r+1}-SUM(C22:C{r-1})', h='right', fmt=CNT); put(m, f'D{r}', f'=ROUND(D{r+1}-SUM(D22:D{r-1}),2)', h='right', fmt=MON, bold=True)
        else:
            put(m, f'C{r}', f'=COUNTIFS({F},"<>0",{cut})', h='right', fmt=CNT, bg=PALE, bold=True); put(m, f'D{r}', f'=ROUND({tot},2)', h='right', fmt=MON, bold=True, bg=PALE)
        put(m, f'E{r}', bg=PALE if i == n + 2 else None); m.merge_cells(f'D{r}:E{r}')
        # 账户
        if i < n + 1: put(m, f'G{r}', f'=IFERROR(INDEX(数据录入!$C$5:$C$18,{i+1})&"","")'); cr = str(i + 1)
        elif i == n + 1: put(m, f'G{r}', '没填账户（分配冲减行）'); cr = '0'
        else: put(m, f'G{r}', '合计', bold=True, bg=PALE)
        if i < n + 2:
            put(m, f'H{r}', f'=COUNTIFS({E},{cr},{F},"<>0",{cut})', h='right', fmt=CNT); put(m, f'I{r}', f'=ROUND(SUMIFS({F},{E},{cr},{cut}),2)', h='right', fmt=MON, bold=True)
        else:
            put(m, f'H{r}', f'=SUM(H22:H{r-1})', h='right', fmt=CNT, bg=PALE, bold=True); put(m, f'I{r}', f'=ROUND(SUM(I22:I{r-1}),2)', h='right', fmt=MON, bold=True, bg=PALE)
        for c in 'JK': put(m, f'{c}{r}', bg=PALE if i == n + 2 else None)
        m.merge_cells(f'I{r}:K{r}')
    big = PatternFill(bgColor='FFFDE9E7')
    m.conditional_formatting.add(f'B22:E{23+n}', FormulaRule(formula=[f'AND($D22<>0,ABS($D22)>=MAX(MAX($D$22:$D${23+n}),-MIN($D$22:$D${23+n})))'], fill=big))
    m.conditional_formatting.add(f'G22:K{23+n}', FormulaRule(formula=[f'AND($I22<>0,ABS($I22)>=MAX(MAX($I$22:$I${23+n}),-MIN($I$22:$I${23+n})))'], fill=big))
    r0 = 27 + n; m.row_dimensions[r0 - 2].height = 8
    band(m, r0 - 1, 2, 11, '四、是哪家门店（本表余额 跟 你填的「门店旧表余额」比，所选月份）')
    for c, t in zip('BCDEF', ('门店', '本表余额', '门店旧表余额', '相差', '提示')): head(m, f'{c}{r0}', t)
    m.merge_cells(f'F{r0}:G{r0}'); head(m, f'G{r0}', None)
    for i in range(56):
        r = r0 + 1 + i; p = f'{i*12}+核对辅助!$L$5'; m.row_dimensions[r].height = 19
        put(m, f'B{r}', f'=INDEX({STAT}!$B$5:$B$676,{p})&""'); put(m, f'C{r}', f'=ROUND(INDEX({STAT}!$H$5:$H$676,{p}),2)', h='right', fmt=MON)
        put(m, f'D{r}', f'=IF(INDEX({STAT}!$I$5:$I$676,{p})&""="","",INDEX({STAT}!$I$5:$I$676,{p}))', h='right', fmt=MON)
        put(m, f'E{r}', f'=IF(D{r}="","",ROUND(C{r}-D{r},2))', h='right', fmt=MON, bold=True)
        merge(m, r, 6, 7, f'=IF(D{r}="","旧表余额没填",IF(ABS(E{r})<=1,"✔ 一致",IF(ABS(E{r})<100,"尾差",IF(E{r}<0,"本表少：查平台收款分到这家店没有","本表多：查这家店的付款录全没有"))))')
    e = r0 + 57
    put(m, f'B{e}', '合计（只加填了旧表的）', bold=True, bg=PALE); put(m, f'C{e}', f'=ROUND(SUMIF(D{r0+1}:D{e-1},"<>",C{r0+1}:C{e-1})-SUMIF(D{r0+1}:D{e-1},"",C{r0+1}:C{e-1}),2)', h='right', fmt=MON, bold=True, bg=PALE)
    m[f'C{e}'] = f'=ROUND(D{e}+E{e},2)'
    put(m, f'D{e}', f'=ROUND(SUM(D{r0+1}:D{e-1}),2)', h='right', fmt=MON, bold=True, bg=PALE); put(m, f'E{e}', f'=ROUND(SUM(E{r0+1}:E{e-1}),2)', h='right', fmt=MON, bold=True, bg=PALE); merge(m, e, 6, 7, None, bg=PALE)
    m.conditional_formatting.add(f'F{r0+1}:G{e-1}', FormulaRule(formula=[f'LEFT($F{r0+1},2)="本表"'], font=Font(name=FN, color='FFC00000')))
    m.print_area = f'B2:K{e}'
