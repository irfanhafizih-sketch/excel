"""报表本看得见的表。黄色格子可以选（日期、月份、单位），其他都是公式。汇报表到任意时间段收支报表，版面照她原来的资金日报表。"""
import re
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from raw import *

CUR = 'C00000'
CNT = '#,##0;[Red]-#,##0;"-"'
RATE = '0.0%;[Red]-0.0%;"-"'
MONTH = 'yyyy"年"m"月"'
RED = Font(color='FFC00000', bold=True)
BAL = '#,##0.00;[Red]-#,##0.00;0.00'
DS = lambda x: f'YEAR({x})&"/"&MONTH({x})&"/"&DAY({x})'
WHEN = DS('期起') + '&" ～ "&' + DS('期止')


def lab(ws, a, t, bg=SUB):
    return put(ws, a, t, h='center', bold=True, bg=bg, wrap=True)


def choose(ws, a, v=None, src=None, fmt=None, show=True, h='center'):
    c = put(ws, a, v, fmt, h, True, IN, CUR, size=11)
    if src:
        dv(ws, a, src, show)
    return c


def num(ws, a, v, fmt=MON, bold=False, bg=None, color=None):
    return put(ws, a, v, fmt, 'right', bold, bg, color)


def bar(ws, r, a, b, t, bg=BLUE):
    for i in range(CI(a), CI(b) + 1):
        ws.cell(r, i).fill = bg
    put(ws, f'{a}{r}', t, bold=True, size=11, color='FFFFFF', bg=bg, box=False); ws.row_dimensions[r].height = 22


def say(ws, a, f, **kw):
    put(ws, a, f, **{**dict(bold=True, box=False, color='30561E'), **kw}); marks(ws, a)


def tip(ws, a, t):
    put(ws, a, t, size=9, color='8B5E00', box=False)


def dim(ws, rng, key):
    """没有名称的空行：横线不显示"""
    ws.conditional_formatting.add(rng, FormulaRule(formula=[key if '=' in key else f'{key}=""'], font=Font(color='FFFFFFFF'), fill=PatternFill(bgColor='FFFFFFFF', fill_type='solid')))


def total(ws, r, cols, a, b, fmt=MON):
    for c in cols:
        num(ws, f'{c}{r}', f'=ROUND(SUM({c}{a}:{c}{b}),2)', fmt, True, SUB, CUR)


def aux(ws, col, items):
    """右边藏起来的几格：[(标签, 公式)]，回传位置"""
    n = CL(CI(col) + 1); out = []
    for i, (t, f) in enumerate(items, 1):
        ws[f'{col}{i}'].value, ws[f'{n}{i}'].value = t, f; out.append(f'${n}${i}')
    hide(ws, col, n); return out


def print_to(ws, last, row, first='$A$1'):
    """打印范围只到用到的那一行：有几行印几行"""
    n = ws.title; row = re.sub(r"(?<![!:$\w'])(\$[A-Z]+\$\d+)", rf"'{n}'!\1", row); ws.defined_names['_xlnm.Print_Area'] = DefinedName('_xlnm.Print_Area', attr_text=f"'{n}'!{first}:INDEX('{n}'!${last}$1:${last}${ws.max_row},{row})")


def merge(ws, a, b):
    ws.merge_cells(f'{a}:{b}'); r = re.search(r'\d+', a)[0]
    for i in range(CI(re.match('[A-Z]+', a)[0]), CI(re.match('[A-Z]+', b)[0]) + 1):
        ws[f'{CL(i)}{r}'].border = BOX


# ---------- 资金：照原来的资金日报表 ----------
ACC = lambda i: f'INDEX(账户表,{i})'
def flow(c, i, lo, hi, kind=None):
    """第 i 个账户在 lo～hi 的收（支）。kind 3 内部转账、'<>3' 不含内部转账、None 全部"""
    d = f'资_日,{lo}' if hi is None else f'资_日,">="&{lo},资_日,"<="&{hi}'
    return f'SUMIFS(资_{c},资_户,{i},{d}' + (f',资_性,{kind}' if kind == 3 else f',资_性,"{kind}"' if kind else '') + ')'


before = lambda i, lo, hi: f'IF(INDEX(账户启用,{i})<={hi},INDEX(账户期初,{i}),0)+SUMIFS(资_收,资_户,{i},资_日,">0",资_日,"<"&{lo})-SUMIFS(资_支,资_户,{i},资_日,">0",资_日,"<"&{lo})'
BOM = 'DATE(YEAR(期止),MONTH(期止),1)'


def daily(bk):
    ws = sheet(bk.wb, RB, '汇报表 · 资金日报统计表、货币资金日报表、多帐户资金汇总表', '① 改上面两个日期，最多 31 天；② 看某一天；③ 看某个月。黄色格子都可以改。打印只印 ②③，① 太宽，要印就选起来「打印选定区域」。', [13, 16] + [13.5] * 62 + [15.5] * 3, '375623', home=False)
    c = link(ws, 'J3', HOME, '← 首页', '1F3864'); c.fill = LINK; c.border = BOX; c.alignment = al('center')
    lab(ws, 'A3', '起始日期'); choose(ws, 'B3', '=' + BOM, None, DAYIN); lab(ws, 'D3', '截止日期'); choose(ws, 'E3', '=EOMONTH(B3,0)', None, DAYIN); lab(ws, 'G3', '查询天数'); ws.row_dimensions[3].height = 30
    put(ws, 'H3', '=IF(OR($B$3="",$E$3=""),"※请填两个日期",IF($E$3<$B$3,"※截止早于起始",IF($E$3-$B$3+1>31,"※超过 31 天，请分段查",$E$3-$B$3+1)))', h='center', bold=True, bg=AUTO, color=CUR); marks(ws, 'H3'); ok = 'ISNUMBER($H$3)'
    for a, t, b, f in (('A', '公司期初余额', 'B', 'B'), ('C', '期间收款合计', 'D', 'BM'), ('E', '期间付款合计', 'F', 'BN'), ('G', '期末结余金额', 'H', 'BO')):
        head(ws, f'{a}4', t, GREEN); num(ws, f'{b}4', f'={f}38', MON, True, SUB, CUR)
    ws.row_dimensions[4].height = 30; bar(ws, 6, 'A', 'B', '① 资金日报统计表', GREEN); tip(ws, 'A5', '账户口径：账户之间互转也算在收款、付款里，因为每个账户的余额真的动了。')
    head(ws, 'A7', '账户', GREEN); head(ws, 'B7', '期初余额', GREEN); ws.row_dimensions[7].height = 26; st = Stamp(ws)
    for d in range(31):
        a, b = CL(3 + 2 * d), CL(4 + 2 * d)
        for c, t in ((a, '收款'), (b, '付款')):
            put(ws, f'{c}6', f'=IF({ok},IF({d}<$H$3,$B$3+{d},""),"")', 'yyyy/mm/dd;;;@', 'center', bg=AUTO); head(ws, f'{c}7', f'=IF({c}$6="","","{t}")', GREEN)
    for c, t in (('BM', '期间收款'), ('BN', '期间付款'), ('BO', '期末余额')):
        put(ws, f'{c}6', None, bg=AUTO); head(ws, f'{c}7', t, GREEN)
    for i in range(1, N_ACC + 1):
        r = 7 + i; st(r, 1, f'={ACC(i)}', 'a', h='center', bg=AUTO); nm = f'$A{r}=""'; st(r, 2, f'=IF(OR({nm},NOT({ok})),"",ROUND({before(i, "$B$3", "$E$3")},2))', 'm', fmt=MON, h='right')
        for d in range(31):
            for j, c in enumerate('收支'):
                q = CL(3 + 2 * d + j); st(r, 3 + 2 * d + j, f'=IF(OR({nm},{q}$6=""),"",ROUND({flow(c, i, q + "$6", None)},2))', 'm', fmt=MON, h='right')
        for c, t in ((65, '收款'), (66, '付款')):
            st(r, c, f'=IF({nm},"",ROUND(SUMIF($C$7:$BL$7,"{t}",$C{r}:$BL{r}),2))', 'b', fmt=MON, h='right', bold=True)
        st(r, 67, f'=IF({nm},"",ROUND(N($B{r})+N($BM{r})-N($BN{r}),2))', 'b', fmt=MON, h='right', bold=True)
    lab(ws, 'A38', '合计'); total(ws, 38, [CL(i) for i in range(2, 68)], 8, 37)
    bar(ws, 40, 'A', 'H', '② 货币资金日报表（内部转入、转出单列）', BLUE); bar(ws, 40, 'J', 'Q', '③ 多帐户资金汇总表 · 月度（内部转入、转出单列）', GOLD)
    lab(ws, 'A41', '日期：'); choose(ws, 'B41', '=期止', None, DAYIN); tip(ws, 'C41', '默认是最后一笔那天；要看别的天，直接改这一格'); lab(ws, 'J41', '月份：'); choose(ws, 'K41', '=' + BOM, None, MONTH); tip(ws, 'L41', '要看别的月，填那个月的 1 号，例如 2027-2-1')
    lo, hi = 'DATE(YEAR($K$41),MONTH($K$41),1)', 'EOMONTH($K$41,0)'; end = '$B$41'
    for a, hs, bg, (x, y) in (('A', ('序号', '账户', '昨日余额', '本日收入', '本日支出', '内部转入', '内部转出', '本日余额'), BLUE, (end, end)), ('J', ('序号', '账号名称', '期初余额', '本月收入', '本月支出', '内部转入', '内部转出', '结余'), GOLD, (lo, hi))):
        k = CI(a)
        for j, t in enumerate(hs):
            head(ws, (42, k + j), t, bg)
        for i in range(1, N_ACC + 1):
            r = 42 + i; n = f'${CL(k + 1)}{r}=""'; on = lambda f: f'=IF({n},"",ROUND({f},2))'; z = lambda j: f'${CL(k + j)}{r}'; st(r, k, f'=IF({n},"",{i})', 'c', fmt='0', h='center', bg=AUTO); st(r, k + 1, f'={ACC(i)}', 'a', h='center', bg=AUTO)
            for j, f in enumerate((before(i, x, y), flow('收', i, x, y, '<>3'), flow('支', i, x, y, '<>3'), flow('收', i, x, y, 3), flow('支', i, x, y, 3)), 2):
                st(r, k + j, on(f), 'm', fmt=MON, h='right')
            st(r, k + 7, on(f'{z(2)}+{z(3)}-{z(4)}+{z(5)}-{z(6)}'), 'b', fmt=MON, h='right', bold=True)
        lab(ws, (73, k), '合计'); lab(ws, (73, k + 1), None); total(ws, 73, [CL(k + j) for j in range(2, 8)], 43, 72)
    ws.row_dimensions[42].height = 26; ws.freeze_panes = 'C1'; return 'A40:Q73'


def monthly(bk):
    ws = sheet(bk.wb, YB, '月度汇报表 · 按月看，内部转入和内部转出单独两列', '收入、支出都不含内部转账。上面看哪一年在【首页】选；下面看哪个月，改黄色那一格。', [16, 16, 16, 16, 15, 15, 17, 34], '375623')
    bar(ws, 3, 'A', 'H', '="一、按月汇总："&年度&" 年"', GREEN)
    for i, t in enumerate(('月份', '收入', '支出', '净流入', '内部转入', '内部转出', '月末资金总额', '说明'), 1):
        head(ws, (4, i), t, GREEN)
    ws.row_dimensions[4].height = 26
    for m in range(1, 13):
        r = 4 + m; put(ws, f'A{r}', f'=DATE(年度,{m},1)', MONTH, 'center', bg=AUTO)
        for c, q in (('B', '收入'), ('C', '支出'), ('E', '转入'), ('F', '转出'), ('G', '资金')):
            num(ws, f'{c}{r}', f'=IF(年度*100+{m}>YEAR(末录日)*100+MONTH(末录日),0,INDEX(月_{q},{m}))' if c == 'G' else f'=INDEX(月_{q},{m})', bold=c == 'G')
        num(ws, f'D{r}', f'=ROUND($B{r}-$C{r},2)'); put(ws, f'H{r}', f'=IF(ABS($E{r}-$F{r})<0.005,"",IF($E{r}>$F{r},"※内部转入比转出多 ","※内部转出比转入多 ")&FIXED(ABS($E{r}-$F{r}),2)&"，有一边没录")', size=9)
    lab(ws, 'A17', '全年合计'); total(ws, 17, 'BCDEF', 5, 16); num(ws, 'G17', '=INDEX(月_资金,12)', MON, True, SUB, CUR); put(ws, 'H17', None, bg=SUB); marks(ws, 'H5:H16')
    bar(ws, 19, 'A', 'H', '二、指定月份 · 各账户明细'); lab(ws, 'A20', '报表月份'); choose(ws, 'B20', '=' + BOM, None, MONTH); tip(ws, 'C20', '要看别的月，填那个月的 1 号，例如 2027-2-1'); lo, hi = 'DATE(YEAR($B$20),MONTH($B$20),1)', 'EOMONTH($B$20,0)'
    for i, t in enumerate(('账户', '月初余额', '本月收入', '本月支出', '内部转入', '内部转出', '月末余额', '占资金比重'), 1):
        head(ws, (21, i), t)
    ws.row_dimensions[21].height = 26; st = Stamp(ws)
    for i in range(1, N_ACC + 1):
        r = 21 + i; on = lambda f: f'=IF($A{r}="","",ROUND({f},2))'; st(r, 1, f'={ACC(i)}', 'a', h='center', bg=AUTO)
        for j, f in enumerate((before(i, lo, hi), flow('收', i, lo, hi, '<>3'), flow('支', i, lo, hi, '<>3'), flow('收', i, lo, hi, 3), flow('支', i, lo, hi, 3)), 2):
            st(r, j, on(f), 'm', fmt=MON, h='right')
        st(r, 7, on(f'$B{r}+$C{r}-$D{r}+$E{r}-$F{r}'), 'b', fmt=MON, h='right', bold=True); st(r, 8, f'=IF(OR($A{r}="",N($G$52)=0),"",$G{r}/$G$52)', 'p', fmt=RATE, h='right')
    lab(ws, 'A52', '合计'); total(ws, 52, 'BCDEFG', 22, 51); num(ws, 'H52', '=IF(N($G$52)=0,"",SUM(H22:H51))', RATE, True, SUB, CUR); ws.freeze_panes = 'B5'; return 'A1:H52'


def by_class(bk):
    ws = sheet(bk.wb, FL, '收支分类报表 · 按收支类别 × 12 个月', '支出类别显示成正数。同一个类别里退回来的钱会减掉。看哪一年在【首页】选。', [18, 12] + [13.5] * 12 + [16, 10], '375623'); Ms = [CL(2 + m) for m in range(1, 13)]
    put(ws, 'A3', '=年度&" 年　单位：元"', bold=True, box=False)
    def heads(r, bg, last):
        for i, t in enumerate(['收/支类别', '属性'] + [f'{m}月' for m in range(1, 13)] + ['全年合计', last], 1):
            head(ws, (r, i), t, bg)
        ws.row_dimensions[r].height = 26
    heads(4, GREEN, None)
    for r, t, s, bg in ((5, '收入合计', '收入', GREEN), (6, '支出合计', '支出', GREEN), (7, '内部转账净额', '内部转账', GOLD), (8, '经营净额', '收入－支出', BLUE)):
        head(ws, f'A{r}', t, bg); head(ws, f'B{r}', s, bg)
        for c in Ms:
            num(ws, f'{c}{r}', f'=ROUND({c}5-{c}6,2)' if r == 8 else f'=ROUND(SUMIF($B$12:$B$51,"{s}",{c}$12:{c}$51),2)', MON, True, SUB, CUR)
        num(ws, f'O{r}', f'=ROUND(SUM(C{r}:N{r}),2)', MON, True, SUB, CUR); put(ws, f'P{r}', None, bg=SUB)
    gap = '(SUM(月_收入)-SUM(月_支出)-$O$8)'
    say(ws, 'A9', f'=IF(ABS($O$7)>0.004,"※ 内部转账净额不是 0，差 "&FIXED($O$7,2)&"：有一边没录，到【资金台帐】看核对栏",IF(ABS({gap})>0.004,"※ 有 "&FIXED({gap},2)&" 的收支没选类别，没算在这张表","✔ 内部转账两边对得上；收支都有类别"))&IF(ABS(SUM(月_收入)-$O$5)>0.004,"　收入合计比【收支报表】少 "&FIXED(SUM(月_收入)-$O$5,2)&"，是退款已经从类别里减掉","")')
    bar(ws, 10, 'A', 'P', '按类别明细（类别在录入本【基础资料】加，这里自动多一行）', GOLD); heads(11, GOLD, '占比'); st = Stamp(ws)
    for i in range(1, N_LB + 1):
        r = 11 + i; n = f'$A{r}=""'; st(r, 1, f'=INDEX(类别表,{i})', 'l', h='left', bg=AUTO); st(r, 2, f'=IF({n},"",INDEX(类别性,{i}))', 'c', h='center', bg=AUTO)
        for m, c in enumerate(Ms, 1):
            st(r, 2 + m, f'=IF({n},"",ROUND(IF($B{r}="支出",-1,1)*(SUMIFS(资_收,资_类,{i},资_ym,年度*100+{m})-SUMIFS(资_支,资_类,{i},资_ym,年度*100+{m})),2))', 'm', fmt=MON, h='right')
        st(r, 15, f'=IF({n},"",ROUND(SUM(C{r}:N{r}),2))', 'b', fmt=MON, h='right', bold=True); st(r, 16, f'=IF(OR({n},$B{r}="内部转账",$B{r}=""),"",IFERROR($O{r}/IF($B{r}="收入",$O$5,$O$6),""))', 'p', fmt=RATE, h='right')
    ws.freeze_panes = 'C5'; return 'A1:P51'


def block(ws, st, r0, n, rank, names, cells, n_col, j_col):
    """排名的名单：第 k 名是第几个单位（藏在 j_col），名称、序号"""
    for k in range(1, n + 1):
        r = r0 + k - 1; j = f'${j_col}{r}'; ws[f'{j_col}{r}'].value = f'=IF({k}>COUNT({rank}),0,MATCH(LARGE({rank},{k}),{rank},0))'; c = CI(n_col)
        st(r, c - 1, f'=IF({j}=0,"",{k})', 'c', fmt='0', h='center', bg=AUTO); st(r, c, f'=IF({j}=0,"",INDEX({names},{j}))', 'l', h='left', bg=AUTO); cells(r, j)


def yearly(bk):
    ws = sheet(bk.wb, SZ, '收支报表 · 收入、支出上下分开列，× 12 个月', '收入按客户；支出分两块：按收支类别、按供应商，同一笔支出两种看法，合计一样。都不含内部转账。客户、供应商照全年金额从大到小排，排不下的和没选单位的在「未列示」。看哪一年在【首页】选。', [6, 30] + [13] * 12 + [16, 10], '375623', note_h=30)
    ws['A2'].alignment = al('left', True); ws.merge_cells('A2:P2'); Ms = [CL(2 + m) for m in range(1, 13)]; st = Stamp(ws)
    def line(r, t, f, bg):
        head(ws, f'A{r}', None, bg); c = head(ws, f'B{r}', t, bg); c.alignment = al('left', indent=1)
        for m, q in enumerate(Ms, 1):
            num(ws, f'{q}{r}', f(m, q), MON, True, SUB, CUR)
        num(ws, f'O{r}', f'=ROUND(SUM(C{r}:N{r}),2)', MON, True, SUB, CUR); put(ws, f'P{r}', None, bg=SUB)
    def heads(r, t, bg):
        for i, x in enumerate(['序', t] + [f'{m}月' for m in range(1, 13)] + ['全年合计', '占比'], 1):
            head(ws, (r, i), x, bg)
        ws.row_dimensions[r].height = 26
    def rows(r, f, tot):
        for m, q in enumerate(Ms, 1):
            st(r, 2 + m, f(m, q), 'm', fmt=MON, h='right')
        st(r, 15, f'=IF($B{r}="","",ROUND(SUM(C{r}:N{r}),2))', 'b', fmt=MON, h='right', bold=True); st(r, 16, f'=IF(OR($B{r}="",N($O${tot})=0),"",$O{r}/$O${tot})', 'p', fmt=RATE, h='right')
    def rest(r, t, tot, a, b):
        put(ws, f'A{r}', None, bg=AUTO); put(ws, f'B{r}', t, bg=IN); rows(r, lambda m, q: f'=ROUND({q}${tot}-SUM({q}{a}:{q}{b}),2)', tot)
    line(3, '收支盈亏', lambda m, q: f'=ROUND({q}4-{q}49,2)', BLUE); line(4, '收入总额（不含内部转账）', lambda m, q: f'=INDEX(月_收入,{m})', GREEN); heads(5, '资金收入（按客户）', GREEN); rest(6, '未列示（没选客户的、排不下的）', 4, 7, 47)
    one = lambda c, who, tot: (lambda r, j: rows(r, lambda m, q: f'=IF({j}=0,"",ROUND(SUMIFS(资_{c},资_{who},{j},资_ym,年度*100+{m},资_性,"<>3"),2))', tot))
    block(ws, st, 7, 41, '排_客年', '应收_名', one('收', '客', 4), 'B', 'R'); line(49, '支出总额（不含内部转账）', lambda m, q: f'=INDEX(月_支出,{m})', GREEN); heads(50, '资金支出（按收支类别）', GOLD); rest(51, '未列示（没选类别的、退款）', 49, 52, 91)
    for k in range(1, 41):
        r = 51 + k; j = f'$R{r}'; ws[f'R{r}'].value = f'=IFERROR(MATCH({k},支出序,0),0)'; st(r, 1, f'=IF({j}=0,"",{k})', 'c', fmt='0', h='center', bg=AUTO); st(r, 2, f'=IF({j}=0,"",INDEX(类别表,{j}))', 'l', h='left', bg=AUTO); one('支', '类', 49)(r, j)
    line(93, '支出总额（不含内部转账）', lambda m, q: f'={q}49', GREEN); heads(94, '资金支出（按供应商）', GOLD); rest(95, '未列示（没选供应商的、排不下的）', 93, 96, 135); block(ws, st, 96, 40, '排_供年', '应付_名', one('支', '供', 93), 'B', 'R')
    hide(ws, 'R'); ws.freeze_panes = 'C4'; ws.print_title_rows = '1:2'; return 'A1:P135'


def anytime(bk):
    ws = sheet(bk.wb, RY, '任意时间段收支报表 · 改两个日期就行', '左边按客户，中间按收支类别，右边按供应商，都不含内部转账。客户、供应商照金额从大到小排，排不下的和没选单位的在「未列示」。', [12, 31, 17, 13, 6, 31, 17, 13, 6, 31, 17, 13], '375623')
    lab(ws, 'A3', '开始日期'); choose(ws, 'B3', '=期起', None, DAYIN); lab(ws, 'A4', '结束日期'); choose(ws, 'B4', '=期止', None, DAYIN); bk.name('段起', f'{RY}!$B$3'); bk.name('段止', f'{RY}!$B$4'); cd = '资_日,">="&段起,资_日,"<="&段止'
    ws.row_dimensions[3].height = ws.row_dimensions[4].height = 28
    for a, t, b, f, bg in (('C3', '收入总额', 'D3', f'=ROUND(SUMIFS(资_收,{cd},资_性,"<>3"),2)', GREEN), ('E3', '支出总额', 'G3', f'=ROUND(SUMIFS(资_支,{cd},资_性,"<>3"),2)', GREEN), ('H3', '经营盈亏', 'J3', '=ROUND($D$3-$G$3,2)', GREEN), ('C4', '内部转账净额', 'D4', f'=ROUND(SUMIFS(资_收,{cd},资_性,3)-SUMIFS(资_支,{cd},资_性,3),2)', GOLD)):
        head(ws, a, t, bg); num(ws, b, f, MON, True, SUB, CUR)
    for a, b in (('E3', 'F3'), ('H3', 'I3')):
        head(ws, b, None, GREEN); merge(ws, a, b)
    ws.column_dimensions['D'].width = 15; say(ws, 'E4', '=IF(OR(段起="",段止=""),"※请填两个日期",IF(段止<段起,"※结束日期早于开始日期","共 "&(段止-段起+1)&" 天，"&COUNTIFS(资_日,">="&段起,资_日,"<="&段止)&" 笔"))')
    st = Stamp(ws)
    for a, t, p, tot, t0 in (('A', '资金收入（按客户）', '收入占比', '$D$3', '未列示（没选客户的、排不下的）'), ('E', '资金支出（按收支类别）', '支出占比', '$G$3', '未列示（没选类别的、退款）'), ('I', '资金支出（按供应商）', '支出占比', '$G$3', '未列示（没选供应商的、排不下的）')):
        k = CI(a); S, N, M, P = (CL(k + i) for i in range(4))
        for c, x in ((S, '序'), (N, t), (M, '金额'), (P, p)):
            head(ws, f'{c}6', x, GREEN)
        put(ws, f'{S}7', None, bg=AUTO); put(ws, f'{N}7', t0, bg=IN); num(ws, f'{M}7', f'=ROUND({tot}-SUM({M}8:{M}48),2)'); num(ws, f'{P}7', f'=IF({tot}=0,"",{M}7/{tot})', RATE)
        J = CL(k // 4 + 15); c, who = {'A': ('收', '客'), 'E': ('支', '类'), 'I': ('支', '供')}[a]
        cells = lambda r, j: (st(r, k + 2, f'=IF({j}=0,"",ROUND(SUMIFS(资_{c},资_{who},{j},{cd},资_性,"<>3"),2))', 'm', fmt=MON, h='right'), st(r, k + 3, f'=IF(OR({j}=0,{tot}=0),"",{M}{r}/{tot})', 'p', fmt=RATE, h='right'))
        if a != 'E':
            block(ws, st, 8, 41, '排_客段' if a == 'A' else '排_供段', '应收_名' if a == 'A' else '应付_名', cells, N, J)
        else:
            for q in range(1, 42):
                r = 7 + q; j = f'${J}{r}'; ws[f'{J}{r}'].value = f'=IFERROR(MATCH({q},支出序,0),0)'; st(r, k, f'=IF({j}=0,"",{q})', 'c', fmt='0', h='center', bg=AUTO); st(r, k + 1, f'=IF({j}=0,"",INDEX(类别表,{j}))', 'l', h='left', bg=AUTO); cells(r, j)
        hide(ws, J)
    ws.row_dimensions[6].height = 26; ws.freeze_panes = 'A7'; return 'A1:L48'


def account(bk):
    n = N_ZM; ws = sheet(bk.wb, ZH, '账户明细 · 一个账户一笔一笔看，跟银行流水对账用', f'选账户和日期；日期空着＝首页那一段。自动从【资金台帐】拆出来，按日期排，不用填。最多列 {n:,} 笔。', [7, 14, 15, 28, 15, 15, 16, 19, 19, 16, 13, 12, 20], '806000')
    lab(ws, 'A3', '账户'); choose(ws, 'B3', '=INDEX(账户表,1)', '选账户'); ws['C3'].border = BOX; ws.merge_cells('B3:C3'); lab(ws, 'D3', '从哪天到哪天 →'); choose(ws, 'E3', None, None, DAYIN); choose(ws, 'F3', None, None, DAYIN); ws.row_dimensions[3].height = 26
    x, lo, hi, cnt, op = aux(ws, 'P', [('账户', '=IF($B$3="",0,IFERROR(MATCH($B$3,账户表,0),0))'), ('从', '=IF(N($E$3)>0,INT($E$3),期起)'), ('到', '=MAX($Q$2,IF(N($F$3)>0,INT($F$3),期止))'), ('几笔', '=COUNTIF(资_明,">0")'), ('期初', '=IF($Q$1=0,0,ROUND(' + before('$Q$1', '$Q$2', '$Q$3') + ',2))')])
    for a, b in (('明户', x), ('明起', lo), ('明止', hi)):
        bk.name(a, f'{ZH}!{b}')
    say(ws, 'G3', f'=IF({x}=0,"※ 请选账户",{DS(lo)}&" ～ "&{DS(hi)}&"　共 "&{cnt}&" 笔"&IF({cnt}>{n},"　※ 只列前 {n} 笔（合计是全部的），请把日期分短一点",""))')
    for c, t, f in (('B', '期初余额', op), ('C', '收入合计', flow('收', x, lo, hi, '<>3')), ('D', '支出合计', flow('支', x, lo, hi, '<>3')), ('E', '内部转入', flow('收', x, lo, hi, 3)), ('F', '内部转出', flow('支', x, lo, hi, 3)), ('G', '期末余额', 'B5+C5-D5+E5-F5')):
        head(ws, f'{c}4', t, GOLD); num(ws, f'{c}5', f'=ROUND({f},2)', BAL, True, SUB, CUR)
    for i, t in enumerate(('序号', '日期', '收/支类别', '摘要内容', '收入', '支出', '账户余额', '客户', '供应商', '其他往来', '对方账户', '项目/部门', '备注'), 1):
        head(ws, (6, i), t, GOLD)
    ws.row_dimensions[6].height = 26; st = Stamp(ws)
    for k in range(1, n + 1):
        r = 6 + k; j = f'$P{r}'; ws[f'P{r}'].value = f'=IF({k}>{cnt},0,MOD(LARGE(资_明,{cnt}-{k - 1}),10^5))'; g = lambda q: f'INDEX(资_{q},{j})'; nm = lambda t, q: f'IF({g(q)}<1,"",INDEX({t},{g(q)}))'; prev = f'{op}' if k == 1 else f'G{r - 1}'
        for i, (f, key, fm, h) in enumerate(((str(k), 'c', '0', 'center'), (g('日'), 'd', DAY, 'center'), (nm('类别表', '类'), 'l', None, 'center'), (g('摘'), 't', None, 'left'), (g('收'), 'm', MON, 'right'), (g('支'), 'm', MON, 'right'), (f'ROUND({prev}+E{r}-F{r},2)', 'b', BAL, 'right'), (nm('应收_名', '客'), 't', None, 'left'), (nm('应付_名', '供'), 't', None, 'left'),
                                             (nm('他表', '他'), 't', None, 'left'), (nm('账户表', '对户'), 'l', None, 'center'), (g('部'), 'l', None, 'center'), (g('备'), 't', None, 'left')), 1):
            st(r, i, f'=IF({j}=0,"",{f})', key, fmt=fm, h=h, bold=key == 'b')
    hide(ws, 'P', 'Q'); ws.freeze_panes = 'A7'; ws.print_title_rows = '3:6'; print_to(ws, 'M', f'6+MAX(1,MIN({cnt},{n}))')


# ---------- 往来 ----------
def owe(bk, side):
    ar = side == 1; p, sheet_, sh = ('应收', YS, KH) if ar else ('应付', YF, GY); n = bk.P[side][1]; more, pay = ('本期销售', '本期收款') if ar else ('本期采购', '本期付款')
    ws = sheet(bk.wb, sheet_, f'{p}账款汇总 · 每个{sh}{"欠我们多少" if ar else "我们欠多少"}、欠了多久', f'看哪一段在【首页】选日期。余额从大到小排；负数＝{"预收（他多付了）" if ar else "预付（我们多付了）"}。账龄从最近一次{"送货" if ar else "进货"}往回推：先{"收到" if ar else "付掉"}的钱先冲最早的货。', [6, 26] + [15] * 4 + [14] * 4 + [9, 15, 13, 13, 12, 16], '30561E')
    put(ws, 'A3', f'={WHEN}&"　单位：元"', bold=True, box=False); bg = GREEN
    for i, t in enumerate(('序', sh, f'期初{p}', more, pay, f'期末{p}', '30 天内', '31～60 天', '61～90 天', '90 天以上', '账期\n（天）', '超过账期', f'最近一次\n{"销售" if ar else "采购"}', f'最近一次\n{"收款" if ar else "付款"}', '联系人', '电话'), 1):
        head(ws, (4, i), t, bg)
    ws.row_dimensions[4].height = 32; cnt, = aux(ws, 'S', [('几个', f'=COUNT({p}_排)')]); lab(ws, 'A5', '合计'); lab(ws, 'B5', f'={cnt}&" 个"'); total(ws, 5, 'CDEFGHIJL', 6, 5 + n); st = Stamp(ws); mir = '客' if ar else '供'
    for c in 'KMNOP':
        put(ws, f'{c}5', None, bg=SUB)
    for k in range(1, n + 1):
        r = 5 + k; j = f'$S{r}'; ws[f'S{r}'].value = f'=IF({k}>{cnt},0,MATCH(LARGE({p}_排,{k}),{p}_排,0))'; g = lambda q: f'INDEX({p}_{q},{j})'; m = lambda q: f'IF({j}>={n},"",INDEX({mir}_{q},{j}))'
        for i, (f, key, fm, h) in enumerate([(str(k), 'c', '0', 'center'), (g('名'), 't', None, 'left')] + [(g(q), 'b' if q == '末' else 'm', MON, 'right') for q in ('初', '增', '收', '末', 'b1', 'b2', 'b3', 'b4')] + [(g('账期'), 'c', '0', 'center'), (g('超'), 'm', MON, 'right'), (g('近增'), 'd', DAY, 'center'), (g('近收'), 'd', DAY, 'center'), (m('人'), 'l', None, 'center'), (m('话'), 'l', None, 'center')], 1):
            st(r, i, f'=IF({j}=0,"",{f})', key, fmt=fm, h=h, bold=key == 'b')
    for c in 'JL':
        ws.conditional_formatting.add(f'{c}6:{c}{5 + n}', FormulaRule(formula=[f'N({c}6)>0.004'], font=RED))
    hide(ws, 'S'); ws.freeze_panes = 'C6'; ws.print_title_rows = '3:5'; print_to(ws, 'P', f'5+MAX(1,{cnt})')


def others(bk):
    ws = sheet(bk.wb, QT, '其他往来 · 借款、押金、员工借支、股东往来', '录入本【资金台帐】选了「其他往来」的都在这里。看哪一段在【首页】选日期。正数＝他欠我们，负数＝我们欠他。', [6, 26, 11, 16, 17, 17, 17, 16, 14, 26], '30561E')
    put(ws, 'A3', f'={WHEN}&"　单位：元"', bold=True, box=False)
    for i, t in enumerate(('序', '名称', '类型', '期初余额', '本期付给他\n（借出、还他）', '本期他给我们\n（收回、借入）', '期末余额', '现在谁欠谁', '最近一笔', '备注'), 1):
        head(ws, (4, i), t, GREEN)
    ws.row_dimensions[4].height = 34; lab(ws, 'A5', '合计'); lab(ws, 'B5', '="他欠我们 "&FIXED(SUMIF(G6:G65,">0"),2)'); lab(ws, 'C5', None); total(ws, 5, 'DEFG', 6, 65); ws['B5'].alignment = al('left', indent=1)
    for c in 'HIJ':
        put(ws, f'{c}5', None, bg=SUB)
    put(ws, 'H5', '="我们欠 "&FIXED(-SUMIF(G6:G65,"<0"),2)', bold=True, bg=SUB); merge(ws, 'H5', 'I5'); st = Stamp(ws)
    for i in range(1, N_QT + 1):
        r = 5 + i; on = lambda f: f'=IF($B{r}="","",{f})'; S = lambda c, cd: f'SUMIFS(资_{c},资_他,{i},{cd})'; pre, now = '资_日,"<"&期起', '资_日,">="&期起,资_日,"<="&期止'
        for j, (f, key, fm, h) in enumerate(((on(i), 'c', '0', 'center'), (f'=INDEX(他表,{i})', 't', None, 'left'), (on(f'INDEX(他类,{i})'), 'l', None, 'center'), (on(f'ROUND(INDEX(他期初,{i})+{S("支", pre)}-{S("收", pre)},2)'), 'm', MON, 'right'), (on(f'ROUND({S("支", now)},2)'), 'm', MON, 'right'), (on(f'ROUND({S("收", now)},2)'), 'm', MON, 'right'),
                                             (on(f'ROUND($D{r}+$E{r}-$F{r},2)'), 'b', MON, 'right'), (on(f'IF($G{r}>0,"他欠我们",IF($G{r}<0,"我们欠他","清了"))'), 'l', None, 'center'), (on(f'SUMPRODUCT(MAX((资_他={i})*(资_日<=期止)*资_日))'), 'd', DAY, 'center'), (on(f'INDEX(他备注,{i})'), 't', None, 'left')), 1):
            st(r, j, f, key, fmt=fm, h=h, bold=key == 'b')
    ws.freeze_panes = 'C6'; return 'A1:J65'


def upper(x):
    c = f'ROUND(ABS({x})*100,0)'; y, j, f = f'INT({c}/100)', f'INT(MOD({c},100)/10)', f'MOD({c},10)'; D = lambda v: f'TEXT({v},"[DBNum2][$-804]0")'
    return f'IF({c}=0,"零元整",IF({y}>0,{D(y)}&"元","")&IF(MOD({c},100)=0,"整",IF({j}>0,{D(j)}&"角",IF({y}>0,"零",""))&IF({f}>0,{D(f)}&"分","整")))'


def statement(bk, side):
    """八栏：日期、单号、产品名称、规格、单位、数量、单价、金额。先列货，再列收（付）款（负数），最后一行是期末欠款"""
    ar = side == 1; name, sh, k, a = (DK, KH, '销', '对客') if ar else (DG, GY, '购', '对供'); who = '应收' if ar else '应付'; goods_, pay_ = ('送货', '收款') if ar else ('进货', '付款'); plus, minus, x_ = ('支', '收', '客') if ar else ('收', '支', '供'); n = N_DZ
    ws = sheet(bk.wb, name, f'{sh}对账单 · 选{sh}和日期，可以直接打印', f'日期空着＝最近一个月。打印只印下面白色的对账单。{pay_}列成负数，从上到下加起来就是期末欠款。最多列 {n - 20} 笔。', [12, 16, 26, 19, 8, 13, 13, 16], '806000', land=False, note_h=30); ws['A2'].alignment = al('left', True); ws.merge_cells('A2:H2')
    lab(ws, 'A3', f'{sh} →'); choose(ws, 'B3', f'=INDEX(选{sh},1)', f'选{sh}', h='left'); ws['C3'].border = BOX; ws.merge_cells('B3:C3'); lab(ws, 'D3', '从哪天到哪天 →'); choose(ws, 'E3', None, None, DAYIN); ws['F3'].border = BOX; ws.merge_cells('E3:F3'); choose(ws, 'G3', None, None, DAYIN); ws.row_dimensions[3].height = 26
    pay = lambda cd: f'SUMIFS(资_{minus},资_{x_},$L$1,{cd})-SUMIFS(资_{plus},资_{x_},$L$1,{cd})'; now = lambda p: f'{p}_日,">="&$L$2,{p}_日,"<="&$L$3'; pre = lambda p: f'{p}_日,"<"&$L$2'
    i, lo, hi, n1, n2, op, add, paid, end, m1, m2, z = aux(ws, 'K', [('第几个', f'=IF($B$3="",0,IFERROR(MATCH(TRIM($B$3&""),{x_}_名,0),0))'), ('从', f'=IF(N($E$3)>0,INT($E$3),MAX(启用日,{BOM}))'), ('到', '=MAX($L$2,IF(N($G$3)>0,INT($G$3),EOMONTH(期止,0)))'), ('货几笔', f'=COUNTIF({k}_对,">0")'), ('款几笔', f'=COUNTIF(资_{a},">0")'),
        ('上期', f'=IF($L$1=0,0,ROUND(INDEX({x_}_期初,$L$1)+SUMIFS({k}_额,{k}_dx,$L$1,{pre(k)})-({pay(pre("资"))}),2))'), ('货', f'=ROUND(SUMIFS({k}_额,{k}_dx,$L$1,{now(k)}),2)'), ('款', f'=ROUND({pay(now("资"))},2)'), ('期末', '=ROUND($L$6+$L$7-$L$8,2)'), ('货列几笔', f'=MIN($L$4,{n - 20})'), ('款列几笔', f'=MIN($L$5,{n - 20}-$L$10)'), ('最后一行是第几行', '=$L$10+$L$11+7')])
    for q, c in ((a, i), (a + '起', lo), (a + '止', hi)):
        bk.name(q, f'{name}!{c}')
    say(ws, 'A4', f'=IF({i}=0,"※ 请选{sh}",IF({n1}+{n2}>{n - 20},"※ 有 "&({n1}+{n2})&" 笔，只列前 {n - 20} 笔（合计是全部的），请把日期分短一点",""))')
    put(ws, 'A5', f'=IF(司_公司="","",司_公司&"　")&"{sh}对账单"', h='center', bold=True, size=16, box=False); ws.merge_cells('A5:H5'); ws.row_dimensions[5].height = 34
    put(ws, 'A6', f'=IF({i}=0,"","{sh}："&IF(INDEX({x_}_票名,{i})="",INDEX({x_}_名,{i}),INDEX({x_}_票名,{i})))', bold=True, box=False); ws.merge_cells('A6:D6'); put(ws, 'E6', f'="期间："&{DS(lo)}&" ～ "&{DS(hi)}', h='right', bold=True, box=False); ws.merge_cells('E6:H6')
    put(ws, 'A7', f'=IF({i}=0,"","联系人："&INDEX({x_}_人,{i})&"　电话："&INDEX({x_}_话,{i}))', box=False); ws.merge_cells('A7:D7'); put(ws, 'E7', '="我方联系人："&司_联系&"　电话："&司_电话', h='right', box=False); ws.merge_cells('E7:H7')
    for (c, d), t, v in ((('A', 'B'), f'上期结欠', op), (('C', 'D'), f'本期{goods_}', add), (('E', 'F'), f'本期{pay_}', paid), (('G', 'H'), '期末欠款', end)):
        head(ws, f'{c}8', t); merge(ws, f'{c}8', f'{d}8'); put(ws, f'{c}9', f'={v}', BAL, 'center', True, SUB, CUR, size=12); merge(ws, f'{c}9', f'{d}9')
    ws.row_dimensions[9].height = 26; put(ws, 'A10', f'="期末欠款（大写）：人民币"&IF({end}<0,"负","")&{upper(end)}', bold=True); merge(ws, 'A10', 'H10'); put(ws, 'A11', '=' + ('IF(司_收款="","","收款账户："&司_收款&"　　")&' if ar else '') + '司_说明', size=9, wrap=True); merge(ws, 'A11', 'H11'); ws.row_dimensions[11].height = 34
    for c, t in enumerate(('日期', '单号', '产品名称', '规格', '单位', '数量', '单价', '金额'), 1):
        head(ws, (12, c), t)
    ws.row_dimensions[12].height = 24; st = Stamp(ws)
    for q in range(1, n + 1):
        r = 12 + q; t, j = f'$J{r}', f'$K{r}' if r > 14 else f'$M{r}'; gone = f'{q}>{z}'
        ws[f'J{r}'].value = f'=IF(OR({i}=0,{q}>{z}),0,IF({q}=1,1,IF({q}<={m1}+1,2,IF({q}={m1}+2,3,IF({q}<={m1}+{m2}+2,4,IF({q}={m1}+{m2}+3,5,IF({q}={m1}+{m2}+4,6,IF({q}={z}-1,7,IF({q}={z},8,0)))))))))'
        ws[f'M{r}'].value = f'=IF({t}=2,MOD(LARGE({k}_对,{n1}-{q - 2}),10^5),IF({t}=4,MOD(LARGE(资_{a},{n2}-({q}-{m1}-3)),10^5),0))'; j = f'$M{r}'; g = lambda c: f'INDEX({k}_{c},{j})'; w = lambda f, more='""': f'=IF({t}=2,{f},{more})'
        for c, (f, key, fm, h) in enumerate(((w(g('日'), f'IF({t}=4,INDEX(资_日,{j}),"")'), 'd', DAYIN, 'center'), (w(g('单')), 'c', None, 'center'), (w(g('品'), f'IF({t}=4,"{pay_}"&IF(INDEX(资_摘,{j})="","","："&INDEX(资_摘,{j})),IF({t}=1,"上期结欠",IF({t}=3,"本期{goods_}合计",IF({t}=5,"本期{pay_}合计",IF({t}=6,"期末欠款",IF({t}=7,"{"供货方" if ar else "我方"}（盖章）：",IF({t}=8,"日期：","")))))))'), 't', None, 'left'),
                                             (w(g('规'), f'IF({t}=4,INDEX(账户表,INDEX(资_户,{j})),"")'), 't', None, 'left'), (w(g('位')), 'c', None, 'center'), (w(g('数'), f'IF({t}=7,"{sh}（盖章）：",IF({t}=8,"日期：",""))'), 'q', QTY, 'right'), (w(g('价')), 'p', '#,##0.00####;[Red]-#,##0.00####;"-"', 'right'),
                                             (w(g('额'), f'IF({t}=4,-(INDEX(资_{minus},{j})-INDEX(资_{plus},{j})),IF({t}=1,{op},IF({t}=3,{add},IF({t}=5,-{paid},IF({t}=6,{end},"")))))'), 'm', BAL, 'right')), 1):
            st(r, c, f, key, fmt=fm, h=h, box=False)
    rng = f'A13:H{12 + n}'
    for cond, kw in ((f'OR($J13=1,$J13=3,$J13=5,$J13=6)', dict(font=Font(bold=True), fill=PatternFill(bgColor='FFFFF2CC', fill_type='solid'), border=BOX)), ('AND($J13>1,$J13<5)', dict(border=BOX))):
        ws.conditional_formatting.add(rng, FormulaRule(formula=[cond], **kw))
    hide(ws, 'J', 'K', 'L', 'M'); ws.freeze_panes = 'A5'; ws.print_title_rows = '12:12'; print_to(ws, 'H', f'12+MAX(1,{z})', '$A$5')


# ---------- 发票、购销 ----------
def invoices(bk, side):
    xs = side == 1; p, name, sh = ('应收', XF, KH) if xs else ('应付', JF, GY); n = bk.P[side][1]; v, v2, g, A, T, E_, X_, Z_, W_ = ('开', '开出', '销售', '销额', '销票', '开额', '开税', '开张', '未开') if xs else ('收', '收到', '采购', '购额', '购票', '进额', '进税', '进张', '未收')
    ws = sheet(bk.wb, name, f'{"销项" if xs else "进项"}发票汇总 · 要{v}多少、已{v}多少、还差多少', f'要{v}票＝【{g}明细】里标了「{v}票」的（空着的照【{sh}】表设置）；已{v}票＝税局发票＋手工录的，按发票号码只算一次。负数＝{v}多了。金额都是价税合计。', [6, 26] + [16] * (8 if xs else 9), '7030A0')
    last = 'J' if xs else 'K'
    bar(ws, 3, 'A', last, f'="一、每个月（"&年度&" 年）：全部{g}是内账，已{v}票是外账，可以拿来跟外包会计对"', PURPLE)
    for i, t in enumerate(('月份', None, f'全部{g}', f'其中不{v}票', f'其中要{v}票', f'已{v}票', f'要{v}－已{v}', f'月底累计未{v}票', '发票税额\n（参考）' if xs else '发票税额\n（含费用发票）', '发票张数' if xs else '发票张数\n（含费用发票）') + (() if xs else ('另有费用发票\n（没选供应商的）',)), 1):
        head(ws, (4, i), t, PURPLE)
    ws.merge_cells('A4:B4'); ws.row_dimensions[4].height = 34
    for m in range(1, 13):
        r = 4 + m; q = lambda c: f'INDEX(月_{c},{m})'; put(ws, f'A{r}', f'{m}月', h='center'); ws.merge_cells(f'A{r}:B{r}'); ws[f'B{r}'].border = BOX
        for c, f, fm in (('C', f'={q(A)}', MON), ('D', f'=ROUND({q(A)}-{q(T)},2)', MON), ('E', f'={q(T)}', MON), ('F', f'={q(E_)}', MON), ('G', f'=ROUND({q(T)}-{q(E_)},2)', MON), ('H', f'=IF(年度*100+{m}>YEAR(末录日)*100+MONTH(末录日),0,{q(W_)})', MON), ('I', f'={q(X_)}', MON), ('J', f'={q(Z_)}', CNT)):
            num(ws, f'{c}{r}', f, fm, c == 'H')
        xs or num(ws, f'K{r}', f'={q("费额")}')
    lab(ws, 'A17', '全年合计'); lab(ws, 'B17', None); ws.merge_cells('A17:B17'); total(ws, 17, 'CDEFGI', 5, 16); num(ws, 'J17', '=SUM(J5:J16)', CNT, True, SUB, CUR); put(ws, 'H17', None, bg=SUB); xs or total(ws, 17, 'K', 5, 16)
    bar(ws, 19, 'A', last, f'="二、每个{sh}（"&{WHEN}&"）"', PURPLE)
    for i, t in enumerate(('序', sh, f'期初未{v}票', f'本期要{v}票', f'本期已{v}票', f'期末未{v}票', f'本期不{v}票的{g}', '本期发票张数', '最近一张', '现在怎么样'), 1):
        head(ws, (20, i), t, PURPLE)
    ws.row_dimensions[20].height = 26; cnt, = aux(ws, 'M', [('几个', f'=COUNT({p}_票排)')]); lab(ws, 'A21', '合计'); lab(ws, 'B21', f'={cnt}&" 个"'); total(ws, 21, 'CDEFG', 22, 21 + n); num(ws, 'H21', f'=SUM(H22:H{21 + n})', CNT, True, SUB, CUR); put(ws, 'I21', None, bg=SUB); put(ws, 'J21', None, bg=SUB); st = Stamp(ws)
    if not xs:
        cd = lambda p: f'{p}_dx,0,{p}_日,">="&期起,{p}_日,"<="&期止'; fee = f'ROUND(SUMIFS(收_额,{cd("收")})+SUMIFS(税_额,{cd("税")},税_向,2),2)'; put(ws, 'J21', f'=IF({fee}=0,"","另有费用发票 "&FIXED({fee},2))', bold=True, bg=SUB)
    for k in range(1, n + 1):
        r = 21 + k; j = f'$M{r}'; ws[f'M{r}'].value = f'=IF({k}>{cnt},0,MATCH(LARGE({p}_票排,{k}),{p}_票排,0))'; z = lambda q: f'INDEX({p}_{q},{j})'
        for i, (f, key, fm, h) in enumerate([(str(k), 'c', '0', 'center'), (f'IF({j}={n},"{"※没对上客户的" if xs else "※没登记的供应商"}",{z("名")})', 't', None, 'left')] + [(z(q), 'b' if q == '票末' else 'm', MON, 'right') for q in ('票初', '票需', '票开', '票末', '不票')] + [(z('张'), 'n', CNT, 'right'), (z('近票'), 'd', DAY, 'center'), (f'IF({j}={n},"到录入本看红字",IF($F{r}>0.004,"还要{v}",IF(AND($C{r}=0,$D{r}=0,$E{r}=0),"不用{v}票",IF($F{r}<-0.004,"{"△开多了，或那几笔没标开票" if xs else "△收多了，或那几笔没标收票"}","✔ {v}齐了"))))', 's', None, 'left')], 1):
            st(r, i, f'=IF({j}=0,"",{f})', key, fmt=fm, h=h, bold=key == 'b')
    ws.column_dimensions['J'].width = 30; marks(ws, f'J22:J{21 + n}'); marks(ws, f'B22:B{21 + n}'); hide(ws, 'M'); ws.freeze_panes = 'C5'; print_to(ws, last, f'21+MAX(1,{cnt})')


def trade(bk):
    n = N_CPPH; ws = sheet(bk.wb, GX, '购销汇总 · 每个月购销多少，什么卖得多、什么买得多', '上面看哪一年、下面看哪一段，都在【首页】选。金额含税；退货已经减掉。「采购占销售」是当月进货除以当月销售，只看大概，不是成本率。', [6, 24, 18, 8, 14, 16, 12, 10, 3, 6, 24, 18, 8, 14, 16, 12, 10], '7030A0')
    bar(ws, 3, 'A', 'Q', '="一、每个月（"&年度&" 年）"', BLUE); H = [('A', 'B', '月份'), ('C', None, '销售笔数'), ('D', 'E', '销售金额'), ('F', None, '客户收款'), ('G', 'I', '采购笔数'), ('J', 'K', '采购金额'), ('L', None, '付供应商'), ('M', 'N', '销售－采购'), ('O', None, '采购占销售')]
    for a, b, t in H:
        head(ws, f'{a}4', t)
        if b:
            merge(ws, f'{a}4', f'{b}4')
    for m in range(1, 14):
        r = 4 + m; s = m == 13; bg = SUB if s else None; q = (lambda c: f'SUM(月_{c})') if s else (lambda c: f'INDEX(月_{c},{m})')
        for a, b, f, fm in (('A', 'B', '全年合计' if s else f'{m}月', None), ('C', None, '=' + q('销笔'), CNT), ('D', 'E', '=' + q('销额'), MON), ('F', None, '=' + q('客收'), MON), ('G', 'I', '=' + q('购笔'), CNT), ('J', 'K', '=' + q('购额'), MON), ('L', None, '=' + q('供付'), MON), ('M', 'N', f'=ROUND(D{r}-J{r},2)', MON), ('O', None, f'=IF(D{r}=0,"",J{r}/D{r})', RATE)):
            put(ws, f'{a}{r}', f, fm, 'center' if a == 'A' else 'right', s or a == 'D', bg, CUR if s else None)
            if b:
                merge(ws, f'{a}{r}', f'{b}{r}')
    st = Stamp(ws)
    for a, k, t, w in (('A', '销', '二、卖什么：产品排行', '客户'), ('J', '购', '三、买什么：原料、材料排行', '供应商')):
        c0 = CI(a); cs = [CL(c0 + i) for i in range(8)]; J = CL(c0 // 9 + 19); bar(ws, 20, a, cs[-1], f'="{t}（"&{WHEN}&"）"', GREEN if k == '销' else GOLD); q = f'{k}_排'
        for c, x in zip(cs, ('序', '产品名称', '规格', '单位', '数量', '金额', '平均单价', '占比')):
            head(ws, f'{c}21', x, GREEN if k == '销' else GOLD)
        cd = f'{k}_日,">="&期起,{k}_日,"<="&期止'; lab(ws, f'{cs[0]}22', '合计'); lab(ws, f'{cs[1]}22', f'=COUNT({q})&" 种"&IF(COUNT({q})>{n},"，只列前 {n} 种","")')
        for c in cs[2:]:
            put(ws, f'{c}22', None, bg=SUB)
        num(ws, f'{cs[5]}22', f'=ROUND(SUMIFS({k}_额,{cd}),2)', MON, True, SUB, CUR)
        for i in range(1, n + 1):
            r = 22 + i; j = f'${J}{r}'; ws[f'{J}{r}'].value = f'=IF({i}>COUNT({q}),0,MATCH(LARGE({q},{i}),{q},0))'; g = lambda x: f'INDEX({k}_{x},{j})'; S = lambda x: f'ROUND(SUMIFS({k}_{x},{k}_首,{j},{cd}),{2 if x == "额" else 4})'
            for d, (f, key, fm, h) in enumerate(((str(i), 'c', '0', 'center'), (g('品'), 't', None, 'left'), (g('规'), 't', None, 'left'), (g('位'), 'l', None, 'center'), (S('数'), 'q', QTY, 'right'), (S('额'), 'b', MON, 'right'), (f'IF({cs[4]}{r}=0,"",{cs[5]}{r}/{cs[4]}{r})', 'p', '#,##0.00##', 'right'), (f'IF({cs[5]}$22=0,"",{cs[5]}{r}/{cs[5]}$22)', 'r', RATE, 'right'))):
                st(r, c0 + d, f'=IF({j}=0,"",{f})', key, fmt=fm, h=h, bold=key == 'b')
        hide(ws, J)
    ws.freeze_panes = 'A5'; print_to(ws, 'Q', f'22+MAX(1,MIN({n},MAX(COUNT(销_排),COUNT(购_排))))')


# ---------- 首页、说明 ----------
def home(bk):
    ws = sheet(bk.wb, HOME, '="首页"&IF(司_公司="","","　·　"&司_公司)', '黄色格子可以选；空着＝最近一年、到最后一笔那天。每次录入本存盘关掉以后，打开这一本点「更新」。', [2.5, 17] + [14.5] * 11, '1F3864', home=False)
    for r, t, v in ((4, '看哪一年', '"' + ','.join(str(y) for y in range(2026, 2041)) + '"'), (5, '从哪天', None), (6, '到哪天', None)):
        lab(ws, f'B{r}', t); choose(ws, f'C{r}', None, v, '0' if r == 4 else DAYIN, show=False); ws.row_dimensions[r].height = 24
    put(ws, 'D4', '="现在看：资金、发票、购销每个月的表 → "&年度&" 年"', bold=True, color=CUR, box=False); put(ws, 'D5', f'="应收应付、发票、排行 → "&{WHEN}', bold=True, color=CUR, box=False); tip(ws, 'D6', f'=IF(末录日<=启用日,"录入本还没有资料","录入本最后一笔：")&IF(末录日<=启用日,"",{DS("末录日")})')
    for i, t in enumerate(VIEWS[1:]):
        c = link(ws, f'{CL(9 + i % 5)}{4 + i // 5}', t, t); c.fill = LINK; c.border = BOX; c.alignment = al('center'); c.font = ft(8 if len(t) > 8 else 9, True, '1F4E79', 'single')
    bar(ws, 8, 'B', 'M', f'="一、到 "&{DS("期止")}&" 为止（元）"'); SUMP = lambda n, o: f'SUMIF({n},"{o}0")'
    cards = [('账上的钱', '=ROUND(SUM(账户余额),2)'), ('客户欠我们', f'=ROUND({SUMP("应收_末", ">")},2)'), ('其中超过账期', '=ROUND(SUM(应收_超),2)'), ('预收\n（客户多付的）', f'=ROUND(-{SUMP("应收_末", "<")},2)'), ('我们欠供应商', f'=ROUND({SUMP("应付_末", ">")},2)'), ('其中超过账期', '=ROUND(SUM(应付_超),2)'), ('预付\n（我们多付的）', f'=ROUND(-{SUMP("应付_末", "<")},2)'),
             ('还没开的票', f'=ROUND({SUMP("应收_票末", ">")},2)'), ('还没收的票', f'=ROUND({SUMP("应付_票末", ">")},2)'), ('其他往来\n他欠我们', f'=ROUND(SUMIF({QT}!$G$6:$G$65,">0"),2)'), ('其他往来\n我们欠他', f'=ROUND(-SUMIF({QT}!$G$6:$G$65,"<0"),2)')]
    for i, (t, f) in enumerate(cards):
        c = CL(2 + i); head(ws, f'{c}9', t, GREEN if i < 4 else GOLD if i < 7 else PURPLE if i < 9 else BLUE); put(ws, f'{c}10', f, MON, 'center', True, SUB, CUR, size=11)
    ws.row_dimensions[9].height, ws.row_dimensions[10].height = 34, 30
    bar(ws, 12, 'B', 'M', '="二、"&年度&" 年每个月（元）"')
    cols = [('月份', None), ('销售', '销额'), ('客户收款', '客收'), ('月底应收', '应收'), ('采购', '购额'), ('付供应商', '供付'), ('月底应付', '应付'), ('开出发票', '开额'), ('收到发票', ('进额', '费额')), ('收入总额', '收入'), ('支出总额', '支出'), ('月底账上的钱', '资金')]
    for i, (t, _) in enumerate(cols):
        head(ws, f'{CL(2 + i)}13', t)
    ws.row_dimensions[13].height = 26
    for m in range(1, 14):
        r = 13 + m; s = m == 13; put(ws, f'B{r}', '全年' if s else f'{m}月', h='center', bold=s, bg=SUB if s else None); late = f'年度*100+{m}>YEAR(末录日)*100+MONTH(末录日)'
        for i, (t, q) in enumerate(cols[1:], 3):
            c = CL(i); stock = q in ('应收', '应付', '资金'); ix = '+'.join(f'INDEX(月_{k},{m})' for k in ((q,) if isinstance(q, str) else q)); num(ws, f'{c}{r}', (None if stock else f'=ROUND(SUM({c}14:{c}25),2)') if s else f'=IF({late},0,{ix})' if stock else f'={ix}', MON, s or stock, SUB if s else AUTO if stock else None, CUR if s else None)
    tip(ws, 'B27', '收入总额、支出总额是所有进出的钱（不含自己账户互转），包括借款、工资、费用；客户收款、付供应商是其中跟货款有关的；收到发票含费用发票。')
    r = 29; bar(ws, r, 'B', 'M', '三、检查（全部是 ✔ 就可以放心用）'); r += 1
    M3 = lambda q: [ws.merge_cells(f'{a}{q}:{b}{q}') for a, b in (('B', 'D'), ('E', 'G'), ('H', 'M'))]
    for c, t in zip('BCDEFGHIJKLM', ('检查什么', None, None, '结果', None, None, '不对的话怎么办') + (None,) * 5):
        head(ws, f'{c}{r}', t)
    M3(r); miss = '+'.join(f'ABS({m}!$E$2-{m}!$E$3)' for m in MIR.values()); xfer = 'SUMIFS(资_收,资_性,3)-SUMIFS(资_支,资_性,3)'; last = lambda p, q: f'INDEX({p}_{q},ROWS({p}_{q}))'; un = f'ABS({last("应收", "增")})+ABS({last("应收", "前增")})+ABS({last("应付", "增")})+ABS({last("应付", "前增")})'
    for t, f, h in (('取数对不对得上', f'=IF({miss}=0,"✔ 对得上","※ 差 "&({miss})&" 行")', '录入本插行、删行时这一本开着，就会错位：关掉这一本、不要存，重新打开再更新。也可能是超过取数上限，看下面第四段。'),
                    ('录入本有没有要改的行', '=IF(录_漏>0,"※ 有 "&录_漏&" 行没有公式",IF(录_错>0,"※ 有 "&录_错&" 行",IF(录_醒>0,"✔ 没有红字，△ 提醒 "&录_醒&" 行","✔ 没有")))', '到录入本看「核对」栏的 ※ 红字，照写的改。「没有公式」的行不会进报表：把上面一整行复制下来再填。'),
                    ('账户互转两边对不对得上', f'=IF(ABS({xfer})<0.005,"✔ 对得上","※ 转入、转出差 "&FIXED({xfer},2))', '自己账户之间互转要录两行：转出账户一行支出、转入账户一行收入。'),
                    ('账户余额有没有负数', '=IF(COUNTIF(账户余额,"<"&-0.004)=0,"✔ 没有","※ 有 "&COUNTIF(账户余额,"<"&-0.004)&" 个账户是负数")', '多半是漏录收款、期初没填、选错账户。到【账户明细】选那个账户，跟银行流水对一遍。'),
                    ('购销有没有没登记的单位', f'=IF({un}<0.005,"✔ 没有","※ 有没登记的单位")', '【销售明细】【采购明细】有的客户、供应商不在名单里，欠款算不到人头上。到录入本看 ※ 红字。'),
                    ('开票的客户都对上了没有', f'=IF(ABS({last("应收", "票开")})+ABS({last("应收", "前开")})<0.005,"✔ 都对上了","※ 有 "&FIXED({last("应收", "票开")}+{last("应收", "前开")},2)&" 没对上客户")', '到录入本【税局发票】在「对不上时手选」那一栏选客户，或者把开票名称填进【客户】表。')):
        r += 1; put(ws, f'B{r}', t, bold=True); put(ws, f'E{r}', f, bold=True, color='30561E'); put(ws, f'H{r}', h, size=9, wrap=True, color='8B5E00')
        for c in range(2, 14):
            ws.cell(r, c).border = BOX
        M3(r); ws.row_dimensions[r].height = 28; marks(ws, f'E{r}')
    r += 2; bar(ws, r, 'B', 'M', '四、取数还能放几行'); r += 1
    for c, t in zip('BCDEFGHIJKLM', ('录入界面', '已用到', '取数上限', '还能录', '提示') + (None,) * 7):
        head(ws, f'{c}{r}', t)
    ws.merge_cells(f'F{r}:M{r}')
    for sh in LEDGERS:
        r += 1; m = MIR[sh]; put(ws, f'B{r}', sh, bold=True); num(ws, f'C{r}', f'={m}!$B$2', '#,##0'); num(ws, f'D{r}', f'={m}!$B$3', '#,##0'); num(ws, f'E{r}', f'=D{r}-C{r}', '#,##0;[Red]-#,##0;0', True)
        how = f'"名单最多 {CAP[sh]} 个：零散的小单位可以合并登记成一个，例如「零散{sh}」"' if sh in (KH, GY) else f'"取消隐藏【{m}】，选最后一整行复制，往下粘贴几千行；再把录入本隐藏的【{LK}】H 栏上限改成一样"'
        put(ws, f'F{r}', f'=IF(E{r}<0,"※ 超过了，有 "&-E{r}&" 行没取到！",IF(E{r}<D{r}*0.1,"△ 快满了：",""))&IF(E{r}<D{r}*0.1,{how},"")', size=9)
        for c in range(6, 14):
            ws.cell(r, c).border = BOX
        ws.merge_cells(f'F{r}:M{r}'); marks(ws, f'F{r}')
    ws.freeze_panes = 'A8'; return f'A1:M{r}'


def guide(bk):
    ws = sheet(bk.wb, BS, '报表说明 · 每张表看什么、数字怎么来', '这一本不用录东西，只有黄色格子可以选。', [20, 40, 96], '1F3864'); r = 3
    def sec(t):
        nonlocal r; r += 1; bar(ws, r, 'A', 'C', t); r += 1
    def row(a, b, c):
        nonlocal r; put(ws, f'A{r}', a, bold=True, wrap=True); put(ws, f'B{r}', b, wrap=True); put(ws, f'C{r}', c, wrap=True); ws.row_dimensions[r].height = 17 * max(1, -(-len(c) * 2 // 92), -(-len(b) * 2 // 38)) + 5; r += 1
    sec('一、每次怎么用'); row('第 1 步', '录入本录完，存盘，关掉', '两本要在同一个文件夹，文件名不要改。'); row('第 2 步', '打开这一本，点「更新」', '会问要不要更新链接，点「更新」（WPS 也是「更新」）。没有跳出来的话：数据 → 编辑链接 → 更新值。')
    row('第 3 步', '看【首页】第三段', '全部是 ✔ 就可以放心用；有 ※ 照右边写的改。'); row('看别的年、别的日期', '改【首页】的黄色格子', '年度管每个月的表，日期管应收应付、发票、排行。【汇报表】【月度汇报表】【任意时间段收支报表】【账户明细】【对账单】自己还有日期可以改；改乱了，把格子清空或重新填日期。')
    sec('二、资金（资金日报表的各张汇总表）'); row(RB, '① 每天的收付，最多 31 天；② 某一天；③ 某个月', '① 是账户口径，账户互转也算进收款、付款；②③ 的收入、支出不含互转，互转单独两列。'); row(YB, '十二个月；指定月份每个账户', '月末资金总额＝期初＋全部收入－全部支出。'); row(FL, '收支类别 × 12 个月', '同一个类别里，退回来的钱从支出里减掉。')
    row(SZ, '按客户、按类别、按供应商 × 12 个月', '同一笔支出两种看法，合计一样。没选客户、供应商的在「未列示」，不是错。'); row(RY, '随便哪两天之间', '同上，只看一段。'); row(ZH, '一个账户一笔一笔', '余额跟银行流水对；日期一样的照录入的先后排。')
    sec('三、往来款'); row(YS, '每个客户欠多少、欠多久、超过账期多少', '期末应收＝期初＋本期销售－本期收款。收款＝【资金台帐】选了这个客户的收入，退给客户的支出会加回来。'); row(YF, '每个供应商我们欠多少', '期末应付＝期初＋本期采购－本期付款。')
    row('账龄、超过账期', '先冲最早的货', '比方客户欠 10 万，最近 30 天送了 6 万的货，那 30 天内是 6 万，其余 4 万往前推。超过账期＝欠款减掉最近「账期天数」内送的货；【客户】表没填账期就不算。'); row(QT, '借款、押金、员工、股东', '正数＝他欠我们，负数＝我们欠他。')
    row(DK + '、' + DG, '选单位、选日期就能打印', '固定八栏：日期、单号、产品名称、规格、单位、数量、单价、金额。货列完再列收（付）款，最后一行是期末欠款。')
    sec('四、发票、购销'); row(XF, '要开多少、已开多少、还差多少', '每个月：全部销售是内账，已开票是外账。每个客户：期末未开票＝期初未开票＋要开票－已开票。'); row(JF, '要收多少、已收多少、还差多少', '费用发票（没选供应商的）单独放一栏，不算在「已收票」里。'); row(GX, '每个月购销；产品、原料排行', '品名、规格、单位三样都一样才算同一种。')
    sec('五、行数快用完、搬文件夹'); row('取数上限', '【首页】第四段', '剩下不到一成会提醒，并写明扩哪一张。扩的时候只要复制最后一整行往下粘贴，报表会自动多取。'); row('搬文件夹、换电脑', '整个文件夹一起搬', '两本放在一起就会自动连上。如果提示找不到：数据 → 编辑链接 → 更改源，选同一个文件夹里的录入本。')
    return f'A1:C{r}'


def build_views(bk):
    area = {HOME: None}; order = []
    for n, f in ((QT, others), (RB, daily), (YB, monthly), (FL, by_class), (SZ, yearly), (RY, anytime), (ZH, account), (YS, lambda b: owe(b, 1)), (YF, lambda b: owe(b, 2)), (DK, lambda b: statement(b, 1)), (DG, lambda b: statement(b, 2)), (XF, lambda b: invoices(b, 1)), (JF, lambda b: invoices(b, 2)), (GX, trade), (HOME, home), (BS, guide)):
        area[n] = f(bk)
    for n, a in area.items():
        if a:
            bk.wb[n].print_area = a
