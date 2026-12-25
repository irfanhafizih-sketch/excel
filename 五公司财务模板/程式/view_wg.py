"""报表本看得见的 13 张表。每张表的黄色格子可以选（公司、期间……），其他都是公式。"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string as CI
from core_wg import FR, LEAF, PL, leaf
from lay_wg import *
from sty import *

N_ZM, N_JC, N_JG, N_YS, N_DZ, N_FP, N_QP = 600, 300, 500, 300, 600, 300, 500        # 各张清单列几行
RED = Font(color='FFC00000', bold=True); GRN = Font(color='FF30561E', bold=True)
YEL = 'C00000'


def lab(ws, a, t):
    return put(ws, a, t, h='center', bold=True, bg=SUB)


def choose(ws, a, v=None, src=None, fmt=None, show=True):
    c = put(ws, a, v, fmt, 'center', True, IN, YEL, size=11)
    if src:
        dv(ws, a, src, show)
    return c


def num(ws, a, v, fmt=MON, bold=False, bg=None, color=None):
    return put(ws, a, v, fmt, 'right', bold, bg, color)


def bar(ws, r, a, b, t, bg=BLUE):
    for i in range(CI(a), CI(b) + 1):
        ws.cell(r, i).fill = bg
    put(ws, f'{a}{r}', t, bold=True, size=11, color='FFFFFF', bg=bg, box=False); ws.row_dimensions[r].height = 22


def dim(ws, rng, key):
    """没有名称的空行：横线不显示"""
    ws.conditional_formatting.add(rng, FormulaRule(formula=[key if '=' in key else f'{key}=""'], font=Font(color='FFFFFFFF')))


def first_co(i=1):
    return f'=INDEX(公司表,{i})'


def idx(bk, name, sheet, a, src='公司表'):
    """选的名称是第几个；空着＝0"""
    bk.name(name, a if '!' in a else f'{sheet}!{a}')


def aux(ws, col, items):
    """右边藏起来的几格：[(标签, 公式)]，回传位置"""
    n = CL(CI(col) + 1); out = []
    for i, (t, f) in enumerate(items, 1):
        ws[f'{col}{i}'].value, ws[f'{n}{i}'].value = t, f; out.append(f'${n}${i}')
    hide(ws, col, n)
    return out


CO = lambda a: f'=IF({a}="",0,IFERROR(MATCH({a},公司表,0),0))'
LOW = lambda a: f'=IF({a}="本年累计",2,IF({a}="全部",1,3))'
PERIOD, PERIOD3 = '"本月,本年累计"', '"本月,本年累计,全部"'
ZERO = '"-"'


def balance(bk):
    at = bk.at; R = at['bs']
    ws = sheet(bk.wb, '资产负债表', '资产负债表', '黄色格子选公司。左边是这一家的表，可以直接打印；右边是五家公司放在一起看，最右一栏是合并数（内部应收应付、内部借款、没实现的内部利润已经抵销）。', [30, 16, 16, 28, 16, 16, 2.5, 30] + [14] * 8, '1F4E79')
    lab(ws, 'A3', '选公司 →'); choose(ws, 'B3', first_co(), '公司表')
    x, = aux(ws, 'R', [('公司序', CO('$B$3'))])
    put(ws, 'C3', f'="编制单位："&IF({x}=0,"※ 没选对公司",INDEX(公司全称,{x}))', bold=True, box=False); put(ws, 'F3', '=TEXT(月末,"yyyy年m月d日")&"　单位：元"', h='right', box=False, bold=True)
    for a, t in zip('ABCDEF', ('资产', '期末余额', '年初余额', '负债和所有者权益', '期末余额', '年初余额')):
        head(ws, f'{a}4', t)
    ws.row_dimensions[4].height = 24
    SUMS = {'流动资产合计', '固定资产净值', '非流动资产合计', '资产总计', '流动负债合计', '负债合计', '所有者权益合计', '负债和所有者权益总计'}
    def side(items, a, b, c, skip=0):
        for i, t in enumerate(items):
            r = 5 + i + (skip if i == len(items) - 1 else 0); s = t in SUMS; bg = SUB if s else None
            put(ws, f'{a}{r}', t, bold=s, bg=bg, indent=0 if s else 1)
            num(ws, f'{b}{r}', f'=IF({x}=0,0,INDEX(_资负!$H{R[t]}:$L{R[t]},{x}))', bold=s, bg=bg); num(ws, f'{c}{r}', f'=IF({x}=0,0,INDEX(_资负!$B{R[t]}:$F{R[t]},{x}))', bold=s, bg=bg)
    A, L_ = at['assets'], at['liab']
    side(A, 'A', 'B', 'C'); side(L_, 'D', 'E', 'F', len(A) - len(L_))
    last = 4 + len(A)
    put(ws, f'A{last + 1}', f'=IF(ROUND(B{last}-E{last},2)=0,"✔ 期末平衡","※ 期末不平衡，差 "&TEXT(B{last}-E{last},"#,##0.00"))&"　"&IF(ROUND(C{last}-F{last},2)=0,"✔ 年初平衡","※ 年初不平衡，差 "&TEXT(C{last}-F{last},"#,##0.00"))', bold=True, color='30561E', box=False)
    marks(ws, f'A{last + 1}')
    head(ws, 'H4', '五家公司对照（期末）', GREEN)
    for i in FR:
        head(ws, f'{CL(8 + i)}4', f'=INDEX(公司表,{i})&""', GREEN)
    for a, t in (('N', '合计'), ('O', '内部抵销'), ('P', '合并')):
        head(ws, f'{a}4', t, GREEN)
    for i, t in enumerate(A + L_):
        r = 5 + i; s = t in SUMS; bg = SUB if s else None
        put(ws, f'H{r}', t, bold=s, bg=bg, indent=0 if s else 1)
        for j in FR:
            num(ws, f'{CL(8 + j)}{r}', f'=_资负!{CL(7 + j)}{R[t]}', bold=s, bg=bg)
        num(ws, f'N{r}', f'=ROUND(SUM(I{r}:M{r}),2)', bold=s, bg=bg); num(ws, f'O{r}', f'=_资负!M{R[t]}', bold=s, bg=bg); num(ws, f'P{r}', f'=ROUND(N{r}+O{r},2)', bold=True, bg=bg or AUTO)
    ws.freeze_panes = 'A5'
    return f'资产负债表!$A$1:$F${last + 1}'


def pl_style(ws, r, d, a, cols, bold_to=1):
    s = isinstance(d[1], list); bg = SUB if d[2] == 1 else None
    put(ws, f'{a}{r}', d[0].strip('　') if d[2] else d[0], bold=s, bg=bg, indent=2 if d[2] == 2 else 0)
    for c in cols:
        num(ws, f'{c}{r}', ws[f'{c}{r}'].value, bold=s, bg=bg)


def income(bk):
    at = bk.at
    ws = sheet(bk.wb, '利润表', '利润表', '黄色格子选公司。右边是这一年 1～12 月每个月的数。收入、成本、费用都是含税金额，不拆税；存货成本按移动加权平均。', [34, 16, 16, 2.5] + [13] * 12, '1F4E79')
    lab(ws, 'A3', '选公司 →'); choose(ws, 'B3', first_co(), '公司表'); x, = aux(ws, 'R', [('公司序', CO('$B$3'))])
    put(ws, 'C3', f'="　编制单位："&IF({x}=0,"※ 没选对公司",INDEX(公司全称,{x}))&"　　"&年度&"年"&看月&"月　单位：元"', bold=True, box=False)
    for a, t in (('A', '项目'), ('B', '本月'), ('C', '本年累计')):
        head(ws, f'{a}4', t)
    ws.row_dimensions[4].height = 24
    top = 5
    for i, d in enumerate(PL):
        r = top + i; q = at['pl'][d[0]]
        ws[f'B{r}'].value = f'=IF({x}=0,0,INDEX(_利润!$N{q}:$R{q},{x}))'; ws[f'C{r}'].value = f'=IF({x}=0,0,INDEX(_利润!$T{q}:$X{q},{x}))'
        pl_style(ws, r, d, 'A', 'BC')
    # 12 个月：明细行放在下面藏起来
    low = top + len(PL) + 6; base = {k: low + i for i, (k, _) in enumerate(LEAF)}
    for m in range(1, 13):
        c = CL(4 + m); head(ws, f'{c}4', f'{m}月')
        cond = lambda p, m=m: f'{p}_ym,年度*100+{m}'; dep = lambda key, m=m: f'SUMIF(固_gk,{key},固_d{m})-SUMIF(固_gk,{key},固_d{m - 1})'
        for k, n in LEAF:
            ws[f'{c}{base[k]}'].value = f'=IF(OR({x}=0,{m}>看月),0,ROUND({leaf(k, x, cond, dep, f"固_zy,年度*100+{m}")},2))'; ws[f'A{base[k]}'].value = n
        for i, d in enumerate(PL):
            r = top + i
            ws[f'{c}{r}'].value = f'={c}{base[d[1]]}' if isinstance(d[1], str) else '=ROUND(' + ''.join(f'{y[0]}{c}{base[y[1:]]}' for y in d[1]).lstrip('+') + ',2)'
            pl_style(ws, r, d, 'A', [c])
    for r in range(low, low + len(LEAF)):
        ws.row_dimensions[r].hidden = True
    e = top + len(PL)
    put(ws, f'A{e}', '毛利率', bold=True); g = at['pl']
    for c in ['B', 'C'] + [CL(4 + m) for m in range(1, 13)]:
        rv, gm = top, top + [d[0] for d in PL].index('　　毛利')
        num(ws, f'{c}{e}', f'=IF({c}{rv}=0,0,{c}{gm}/{c}{rv})', '0.0%;[Red]-0.0%;"-"')
    np_ = top + len(PL) - 1
    put(ws, f'A{e + 1}', f'=IF(ABS(SUM(E{np_}:P{np_})-C{np_})<0.05,"✔ 十二个月加起来等于本年累计","※ 十二个月加起来跟本年累计差 "&TEXT(SUM(E{np_}:P{np_})-C{np_},"#,##0.00"))', bold=True, color='30561E', box=False); marks(ws, f'A{e + 1}')
    ws.freeze_panes = 'D5'
    return f'利润表!$A$1:$P${e + 1}'


def consolidated(bk):
    at = bk.at
    ws = sheet(bk.wb, '合并利润表', '五公司合并利润表', '五家的利润表加起来，减掉互相买卖的那部分。内部买来还没卖出去的货，里面没实现的利润也减掉了。', [34] + [15] * 5 + [16, 16, 17], '30561E')
    lab(ws, 'A3', '看哪一段 →'); choose(ws, 'B3', '本年累计', PERIOD); s, lo = aux(ws, 'L', [('第几段', '=IF($B$3="本月",12,18)'), ('期间起', LOW('$B$3'))])
    put(ws, 'C3', '=年度&"年"&IF($B$3="本月",看月&"月",IF(看月=1,"1月","1～"&看月&"月"))&"　单位：元"', bold=True, box=False)
    head(ws, 'A4', '项目', GREEN)
    for i in FR:
        head(ws, f'{CL(1 + i)}4', f'=INDEX(公司表,{i})&""', GREEN)
    for a, t in (('G', '五家合计'), ('H', '减：内部抵销'), ('I', '合并数')):
        head(ws, f'{a}4', t, GREEN)
    ws.row_dimensions[4].height = 24
    for i, d in enumerate(PL):
        r = 5 + i; q = at['pl'][d[0]]
        for j in FR:
            ws[f'{CL(1 + j)}{r}'].value = f'=INDEX(_利润!$B{q}:$Y{q},{s}+{j})'
        ws[f'G{r}'].value = f'=ROUND(SUM(B{r}:F{r}),2)'; ws[f'H{r}'].value = f'=INDEX(_利润!$B{q}:$Y{q},{s}+6)'; ws[f'I{r}'].value = f'=ROUND(G{r}+H{r},2)'
        pl_style(ws, r, d, 'A', 'BCDEFGHI'); ws[f'I{r}'].font = ft(10, True)
    r = 6 + len(PL)
    bar(ws, r, 'A', 'I', '内部买卖（含税）：左边卖方，上面买方', GREEN); r += 1
    head(ws, f'A{r}', '卖方 ↓　买方 →', GREEN)
    for i in FR:
        head(ws, f'{CL(1 + i)}{r}', f'=INDEX(公司表,{i})&""', GREEN)
    head(ws, f'G{r}', '合计', GREEN)
    for j in FR:
        put(ws, f'A{r + j}', f'=INDEX(公司表,{j})&""')
        for i in FR:
            num(ws, f'{CL(1 + i)}{r + j}', f'=ROUND(SUMIFS(销_je,销_co,{j},销_nb,{i},销_p,">="&{lo},销_p,"<=3"),2)')
        num(ws, f'G{r + j}', f'=ROUND(SUM(B{r + j}:F{r + j}),2)', bold=True)
    r += 7; R = at['bs']
    put(ws, f'A{r}', '期末存货里还没实现的内部利润', bold=True); num(ws, f'B{r}', f'=-_资负!M{R["存货"]}', bold=True); put(ws, f'C{r}', '互相买来、还在仓库里的货，买价比集团原来的成本多出来的钱。卖给外面之后就实现了。', size=9, color='8B5E00', box=False)
    e = next(i for i, d in enumerate(PL) if d[0] == '四、净利润')
    put(ws, f'A{r + 1}', '本段净利润抵销数', bold=True); num(ws, f'B{r + 1}', f'=H{5 + e}', bold=True); put(ws, f'C{r + 1}', '＝没实现的内部利润的变动：负数是这一段新增的，正数是以前没实现、这一段卖掉实现了的。', size=9, color='8B5E00', box=False)
    ws.freeze_panes = 'B5'
    return f'合并利润表!$A$1:$I${r + 1}'


def funds(bk):
    ws = sheet(bk.wb, '资金汇总', '资金汇总 · 经营收支、投融资、内部转账分开', '内部转账是自己账户之间（包括五家公司之间）转钱，不算收入、支出。五家合计的内部转入应该等于内部转出。', [24, 16, 16, 16, 16, 15, 15, 15, 15, 16], '806000')
    lab(ws, 'A3', '看哪一段 →'); choose(ws, 'B3', '本月', PERIOD); lab(ws, 'C3', '看哪家的账户 →'); choose(ws, 'D3', first_co(), '公司表')
    put(ws, 'E3', '=年度&"年"&看月&"月　单位：元"', bold=True, box=False)
    lo, x = aux(ws, 'L', [('期间起', LOW('$B$3')), ('公司序', CO('$D$3'))])
    H = ['', '期初余额', '经营收入', '经营支出', '经营净额', '投融资收入', '投融资支出', '内部转入', '内部转出', '期末余额']
    def heads(r, t):
        for i, h in enumerate(H, 1):
            head(ws, (r, i), h or t, GOLD)
        ws.row_dimensions[r].height = 22
    fl = lambda who, sx, k: f'(SUMIFS(资_{k},{who},资_sx,{sx},资_p,">="&{lo},资_p,"<=3"))' if sx != 1 else f'(SUMIFS(资_{k},{who},资_sx,"<=1",资_p,">="&{lo},资_p,"<=3"))'
    def line(r, who, op):
        num(ws, f'B{r}', f'=ROUND({op}+SUMIFS(资_je,{who},资_p,">=1",资_p,"<"&{lo}),2)')
        for a, sx, k in (('C', 1, 'sr'), ('D', 1, 'zc'), ('F', 2, 'sr'), ('G', 2, 'zc'), ('H', 3, 'sr'), ('I', 3, 'zc')):
            num(ws, f'{a}{r}', f'=ROUND({fl(who, sx, k)},2)')
        num(ws, f'E{r}', f'=ROUND(C{r}-D{r},2)', bold=True); num(ws, f'J{r}', f'=ROUND(B{r}+E{r}+F{r}-G{r}+H{r}-I{r},2)', bold=True)
    def total(r, a, b, t='合计'):
        put(ws, f'A{r}', t, h='center', bold=True, bg=SUB)
        for c in 'BCDEFGHIJ':
            num(ws, f'{c}{r}', f'=ROUND(SUM({c}{a}:{c}{b}),2)', bold=True, bg=SUB, color='C00000')
    heads(4, '公司')
    for i in FR:
        put(ws, f'A{4 + i}', f'=INDEX(公司表,{i})&""', bold=True); line(4 + i, f'资_co,{i}', f'SUMIF(账户公司,{i},账户期初)')
    total(10, 5, 9, '五家合计')
    put(ws, 'A11', '=IF(ROUND(H10-I10,2)=0,"✔ 内部转入＝内部转出","※ 内部转入跟内部转出差 "&TEXT(H10-I10,"#,##0.00")&"：有一头没录，看【资金明细】选内部转账")', bold=True, color='30561E', box=False); marks(ws, 'A11')
    bar(ws, 13, 'A', 'J', f'="账户余额："&IF({x}=0,"※ 没选对公司",INDEX(公司表,{x}))&"（最多 20 个）"', GOLD); heads(14, '账户')
    for k in range(1, 21):
        r = 14 + k; ws[f'O{r}'].value = f'=IFERROR(MATCH({k},汇_第几,0),0)'
        c = f'$O{r}'
        put(ws, f'A{r}', f'=IF({c}=0,"",INDEX(账户表,{c}))'); line(r, f'资_zx,{c}', f'INDEX(账户期初,{c})')
        for a in 'BCDFGHI':
            ws[f'{a}{r}'].value = f'=IF({c}=0,0,{ws[f"{a}{r}"].value[1:]})'
    total(35, 15, 34); dim(ws, 'B15:J34', '$A15'); dim(ws, 'B39:J50', 'AND($B39=0,$C39=0,$D39=0,$J39=0)')
    bar(ws, 37, 'A', 'J', f'=年度&"年每个月："&IF({x}=0,"※ 没选对公司",INDEX(公司表,{x}))', GOLD); heads(38, '月份')
    for m in range(1, 13):
        r = 38 + m; put(ws, f'A{r}', f'{m}月', h='center')
        num(ws, f'B{r}', f'=IF(OR({x}=0,{m}>看月),0,ROUND(SUMIF(账户公司,{x},账户期初)+SUMIFS(资_je,资_co,{x},资_ym,">0",资_ym,"<"&(年度*100+{m})),2))')
        for a, sx, k in (('C', 1, 'sr'), ('D', 1, 'zc'), ('F', 2, 'sr'), ('G', 2, 'zc'), ('H', 3, 'sr'), ('I', 3, 'zc')):
            num(ws, f'{a}{r}', f'=IF(OR({x}=0,{m}>看月),0,ROUND(SUMIFS(资_{k},资_co,{x},资_sx,{chr(34) + "<=1" + chr(34) if sx == 1 else sx},资_ym,年度*100+{m}),2))')
        num(ws, f'E{r}', f'=ROUND(C{r}-D{r},2)', bold=True); num(ws, f'J{r}', f'=ROUND(B{r}+E{r}+F{r}-G{r}+H{r}-I{r},2)', bold=True)
    total(51, 39, 50); num(ws, 'B51', '=B39', bold=True, bg=SUB, color='C00000'); num(ws, 'J51', f'=IF({x}=0,0,INDEX($J$39:$J$50,看月))', bold=True, bg=SUB, color='C00000')
    bar(ws, 53, 'A', 'J', '按收支类别（收入是正数，支出是红色负数）', GOLD)
    head(ws, 'A54', '收/支类别', GOLD); head(ws, 'B54', '属性', GOLD)
    for i in FR:
        head(ws, f'{CL(2 + i)}54', f'=INDEX(公司表,{i})&""', GOLD)
    head(ws, 'H54', '五家合计', GOLD)
    for k in range(1, N_LB + 1):
        r = 54 + k
        put(ws, f'A{r}', f'=INDEX(类别表,{k})&""'); put(ws, f'B{r}', f'=INDEX(类别属性,{k})&""', h='center')
        for i in FR:
            num(ws, f'{CL(2 + i)}{r}', f'=IF($A{r}="",0,ROUND(SUMIF(资_lk,{(i * 100 + k) * 10 + 3},资_je)+IF({lo}=2,SUMIF(资_lk,{(i * 100 + k) * 10 + 2},资_je),0),2))')
        num(ws, f'H{r}', f'=ROUND(SUM(C{r}:G{r}),2)', bold=True)
    r = 55 + N_LB; dim(ws, f'C55:H{r - 1}', '$A55')
    put(ws, f'A{r}', '没登记的类别', h='center', bg=SUB, bold=True); put(ws, f'B{r}', None, bg=SUB)
    for i in FR:
        num(ws, f'{CL(2 + i)}{r}', f'=ROUND(SUMIF(资_lk,{i * 1000 + 3},资_je)+IF({lo}=2,SUMIF(资_lk,{i * 1000 + 2},资_je),0),2)', bg=SUB)
    num(ws, f'H{r}', f'=ROUND(SUM(C{r}:G{r}),2)', bold=True, bg=SUB)
    ws.freeze_panes = 'B5'; hide(ws, 'O')
    b = bk.wb['取_基础']; head(b, 'I4', '第几个')
    for r in range(T0, T0 + N_ACC):
        b[f'I{r}'].value = f'=N(I{r - 1})+IF(AND(资金汇总!{x}>0,F{r}=资金汇总!{x},G{r}<>""),1,0)'
    bk.name('汇_第几', f'取_基础!$I${T0}:$I${T0 + N_ACC - 1}')
    return f'资金汇总!$A$1:$J${r}'


def cash_list(bk):
    n = N_ZM
    ws = sheet(bk.wb, '资金明细', '资金明细 · 查每一笔', f'黄色格子可以选，空着＝全部。最多列 {n} 笔，多了会提醒，把条件选细一点。', [6, 12, 11, 18, 20, 30, 14, 14, 22, 18, 13], '806000')
    for a, t in (('A3', '公司'), ('D3', '账户'), ('F3', '性质（经营／投融资／内部转账）'), ('I3', '期间')):
        lab(ws, a, t)
    ws.merge_cells('A3:B3'); choose(ws, 'C3', None, '公司表'); choose(ws, 'E3', None, '选账户'); choose(ws, 'G3', None, '"经营,投融资,内部转账"'); choose(ws, 'J3', '本月', PERIOD3)
    c, z, s, lo, cnt = aux(ws, 'M', [('公司', CO('$C$3')), ('账户', '=IF($E$3="",0,IFERROR(MATCH($E$3,账户表,0),-1))'), ('性质', '=IF($G$3="",0,IF($G$3="经营",1,IF($G$3="投融资",2,3)))'), ('期间', LOW('$J$3')), ('几笔', '=MAX(资_qn)')])
    for k, a in (('明_公司', c), ('明_户', z), ('明_性', s), ('明_低', lo)):
        bk.name(k, f'资金明细!{a}')
    for i, h in enumerate(['序', '日期', '公司', '账户', '收/支类别', '摘要', '收入', '支出', '往来单位', '对方账户', '单号'], 1):
        head(ws, (5, i), h, GOLD)
    put(ws, 'A4', f'=IF({cnt}>{n},"※ 有 "&{cnt}&" 笔，这里只列前 {n} 笔，合计是全部的","共 "&{cnt}&" 笔")', bold=True, box=False); marks(ws, 'A4')
    lab(ws, 'F4', '合计'); num(ws, 'G4', '=ROUND(SUMIF(资_qf,1,资_sr),2)', bold=True, bg=SUB, color='C00000'); num(ws, 'H4', '=ROUND(SUMIF(资_qf,1,资_zc),2)', bold=True, bg=SUB, color='C00000')
    st = Stamp(ws)
    for k in range(1, n + 1):
        r = 5 + k; j = f'$O{r}'; ws[f'O{r}'].value = f'=IF({k}>{cnt},0,MATCH({k},资_qn,0))'
        t = lambda q: f'=IF({j}=0,"",INDEX(资_{q},{j}))'
        for i, (f, fm, h) in enumerate([(f'=IF({j}=0,"",{k})', '0', 'center'), (t('rq'), DAY, 'center'), (f'=IF({j}=0,"",IFERROR(INDEX(公司表,INDEX(资_co,{j})),""))', None, 'center'), (t('zh'), None, 'left'), (t('lb'), None, 'left'), (t('zy'), None, 'left'), (t('sr'), MON, 'right'), (t('zc'), MON, 'right'), (t('dw'), None, 'left'), (t('df'), None, 'left'), (t('dh'), None, 'center')], 1):
            st(r, i, f, i, fmt=fm, h=h)
    hide(ws, 'O'); ws.freeze_panes = 'C6'; ws.print_title_rows = '5:5'


def stock_view(bk):
    n = N_JC
    ws = sheet(bk.wb, '进销存', '进销存汇总', '选公司、期间。成本按移动加权平均；期初＋入库－出库＝期末。红色的期末数量是负数＝先卖了还没入库，或漏录了。', [20, 12, 7] + [11, 14] * 7 + [12], '7030A0')
    lab(ws, 'A3', '选公司 →'); choose(ws, 'B3', first_co(), '公司表'); ws.merge_cells('B3:C3'); lab(ws, 'D3', '期间 →'); choose(ws, 'E3', '本月', PERIOD)
    x, lo, cnt = aux(ws, 'T', [('公司序', CO('$B$3')), ('期间起', LOW('$E$3')), ('几种', '=MAX(存_第几)')])
    put(ws, 'F3', f'=年度&"年"&看月&"月　"&IF({x}=0,"※ 没选对公司",IF({cnt}>{n},"※ 货品超过 {n} 种，后面的没列出来",IF(SUMIFS(库_qq,库_co,{x},库_p,"<=3")>0,"※ 有 "&SUMIFS(库_qq,库_co,{x},库_p,"<=3")&" 笔出库时库存不够，先核对这几个货品的入库日期和数量","")))', bold=True, box=False); marks(ws, 'F3')
    for a, t in (('A', '货品'), ('B', '类别'), ('C', '单位')):
        head(ws, f'{a}4', t, PURPLE); head(ws, f'{a}5', None, PURPLE); ws.merge_cells(f'{a}4:{a}5')
    G = [('期初', None), ('采购入库', (11,)), ('内部调入', (31,)), ('加工产出', (21,)), ('销售出库', (30,)), ('加工领用、耗用', (20,)), ('期末', None)]
    for i, (t, _) in enumerate(G):
        a, b = CL(4 + 2 * i), CL(5 + 2 * i)
        head(ws, f'{a}4', t, PURPLE); head(ws, f'{b}4', None, PURPLE); ws.merge_cells(f'{a}4:{b}4'); head(ws, f'{a}5', '数量', PURPLE); head(ws, f'{b}5', '金额', PURPLE)
    head(ws, 'R4', '期末均价', PURPLE); head(ws, 'R5', None, PURPLE); ws.merge_cells('R4:R5')
    lab(ws, 'A6', '合计'); put(ws, 'B6', None, bg=SUB); put(ws, 'C6', None, bg=SUB)
    for i in range(4, 19):
        c = CL(i); num(ws, f'{c}6', f'=ROUND(SUM({c}7:{c}{6 + n}),2)' if i < 18 and i % 2 else None, bold=True, bg=SUB, color='C00000')
    st = Stamp(ws)
    for k in range(1, n + 1):
        r = 6 + k; j = f'$V{r}'; ws[f'V{r}'].value = f'=IF({k}>{cnt},0,MATCH({k},存_第几,0))'; g = f'({x}*1000+{j})'
        on = lambda f, z='0': f'=IF({j}=0,{z},{f})'
        tm = f'库_p,">="&{lo},库_p,"<=3"'
        for i, q in enumerate(('货品表', '货品类', '货品单位'), 1):
            st(r, i, on(f'INDEX({q},{j})&""', '""'), i, h='left' if i == 1 else 'center')
        st(r, 4, on(f'ROUND(SUMIFS(库_dq,库_g,{g},库_p,"<"&{lo}),4)'), 'q', fmt=QTY, h='right'); st(r, 5, on(f'ROUND(SUMIFS(库_iv,库_g,{g},库_p,"<"&{lo})-SUMIFS(库_uv,库_g,{g},库_p,"<"&{lo}),2)'), 'm', fmt=MON, h='right')
        for i, (t, kinds) in enumerate(G[1:6], 1):
            z = kinds[0]; out = z in (20, 30)
            st(r, 4 + 2 * i, on(f'ROUND({"-" if out else ""}SUMIFS(库_dq,库_g,{g},库_t,{z},{tm}),4)'), 'q')
            f = f'SUMIFS(库_uv,库_g,{g},库_t,{z},{tm})' if out else f'SUMIFS(库_iv,库_g,{g},库_t,{z},{tm})'
            if z == 30:                                       # 先卖后买补的成本也放在销售这一栏
                f += f'+SUMIFS(库_uv,库_g,{g},库_t,"<>20",库_t,"<>30",{tm})'
            st(r, 5 + 2 * i, on(f'ROUND({f},2)'), 'm')
        st(r, 16, f'=ROUND(D{r}+F{r}+H{r}+J{r}-L{r}-N{r},4)', 'q'); st(r, 17, f'=ROUND(E{r}+G{r}+I{r}+K{r}-M{r}-O{r},2)', 'm'); st(r, 18, f'=IF(P{r}<=0,0,ROUND(Q{r}/P{r},2))', 'm')
    ws.conditional_formatting.add(f'P7:P{6 + n}', FormulaRule(formula=['P7<0'], font=RED, fill=PatternFill(bgColor='FFFFD7D7')))
    dim(ws, f'D7:R{6 + n}', '$A7'); hide(ws, 'V'); ws.freeze_panes = 'B7'; ws.print_title_rows = '4:5'
    b = bk.wb['取_基础']; head(b, 'T4', '第几种')
    for r in range(T0, T0 + N_HP):
        b[f'T{r}'].value = f'=N(T{r - 1})+IF(AND(P{r}<>"",进销存!{x}>0),IF(COUNTIF(库_g,进销存!{x}*1000+ROW()-4)>0,1,0),0)'
    bk.name('存_第几', f'取_基础!$T${T0}:$T${T0 + N_HP - 1}')


def process(bk):
    n = N_JG
    ws = sheet(bk.wb, '加工统计', '拆解加工统计 · 一张加工单一行', '领了多少、出了多少、损耗多少，成本多少钱。公司空着＝全部。没有产出的（食堂用料、盘亏），成本直接算营业成本，不算损耗，合计的领用数量也不加。', [6, 12, 11, 17, 11, 13, 15, 13, 13, 15, 12, 10, 14], '7030A0')
    lab(ws, 'A3', '公司'); ws.merge_cells('A3:B3'); choose(ws, 'C3', None, '公司表'); lab(ws, 'D3', '期间 →'); choose(ws, 'E3', '本月', PERIOD3)
    x, lo, cnt = aux(ws, 'O', [('公司', CO('$C$3')), ('期间', LOW('$E$3')), ('几张', '=MAX(加_qn)')]); bk.name('工_公司', f'加工统计!{x}'); bk.name('工_低', f'加工统计!{lo}')
    put(ws, 'F3', f'=年度&"年"&看月&"月　共 "&{cnt}&" 张单"&IF({cnt}>{n},"　※ 只列前 {n} 张","")', bold=True, box=False)
    for i, h in enumerate(['序', '日期', '公司', '加工单号', '类型', '领用数量', '领用成本', '计入的加工费', '产出数量', '产出成本', '损耗数量', '损耗率', '产出平均成本'], 1):
        head(ws, (4, i), h, PURPLE)
    lab(ws, 'A5', '合计')
    for a in 'BCDE':
        put(ws, f'{a}5', None, bg=SUB)
    for a in 'FGHIJK':
        num(ws, f'{a}5', f'=ROUND(SUM({a}6:{a}{5 + n}),{4 if a in "FIK" else 2})', QTY if a in 'FIK' else MON, True, SUB, 'C00000')
    num(ws, 'F5', f'=ROUND(SUMIF($I$6:$I${5 + n},">0",$F$6:$F${5 + n}),4)', QTY, True, SUB, 'C00000')      # 只加有产出的，食堂的斤不跟吨加在一起
    num(ws, 'L5', f'=IF(SUMIF($I$6:$I${5 + n},">0",$F$6:$F${5 + n})=0,0,K5/SUMIF($I$6:$I${5 + n},">0",$F$6:$F${5 + n}))', '0.0%;[Red]-0.0%;"-"', True, SUB); num(ws, 'M5', '=IF(I5=0,0,ROUND(J5/I5,2))', MON, True, SUB)
    st = Stamp(ws)
    for k in range(1, n + 1):
        r = 5 + k; j = f'$Q{r}'; ws[f'Q{r}'].value = f'=IF({k}>{cnt},0,MATCH({k},加_qn,0))'
        on = lambda f, z='0': f'=IF({j}=0,{z},{f})'
        fs = [(on(str(k), '""'), '0', 'center'), (on(f'INDEX(加_rq,{j})', '""'), DAY, 'center'), (on(f'INDEX(公司表,INDEX(加_co,{j}))', '""'), None, 'center'), (on(f'INDEX(加_dh,{j})', '""'), None, 'left'), (on(f'INDEX(加_lx,{j})', '""'), None, 'center'),
              (on(f'ROUND(-SUMIFS(库_dq,库_od,{j},库_t,20),4)'), QTY, 'right'), (on(f'ROUND(SUMIFS(库_uv,库_od,{j},库_t,20),2)'), MON, 'right'), (on(f'INDEX(加_of,{j})'), MON, 'right'), (on(f'ROUND(SUMIFS(库_dq,库_od,{j},库_t,21),4)'), QTY, 'right'), (on(f'ROUND(SUMIFS(库_iv,库_od,{j},库_t,21),2)'), MON, 'right'),
              (f'=IF(OR({j}=0,F{r}=0,I{r}=0),0,ROUND(F{r}-I{r},4))', QTY, 'right'), (f'=IF(K{r}=0,0,K{r}/F{r})', '0.0%;[Red]-0.0%;"-"', 'right'), (f'=IF(I{r}=0,0,ROUND(J{r}/I{r},2))', MON, 'right')]
        for i, (f, fm, h) in enumerate(fs, 1):
            st(r, i, f, i, fmt=fm, h=h)
    dim(ws, f'F6:M{5 + n}', '$A6'); hide(ws, 'Q'); ws.freeze_panes = 'E6'; ws.print_title_rows = '4:4'


def ar_ap(bk):
    n = N_YS
    ws = sheet(bk.wb, '应收应付', '应收应付汇总', '选公司、选应收或应付。按余额从大到小排；负数＝预收（预付）。账龄按最近的货先算（先收回最早的欠款）。', [6, 26] + [15] * 6 + [14] * 4, '1F4E79')
    lab(ws, 'A3', '公司'); choose(ws, 'B3', first_co(), '公司表'); lab(ws, 'C3', '看应收还是应付 →'); choose(ws, 'D3', '应收', '"应收,应付"')
    x, s, cnt = aux(ws, 'N', [('公司', CO('$B$3')), ('边', '=IF($D$3="应付",2,1)'), ('几个', '=COUNT(看_键)')]); bk.name('应_公司', f'应收应付!{x}'); bk.name('应_边', f'应收应付!{s}')
    put(ws, 'E3', f'=年度&"年"&看月&"月底　共 "&{cnt}&" 个单位"&IF({x}=0,"　※ 没选对公司","")&IF({cnt}>{n},"　※ 只列前 {n} 个，合计是全部的","")', bold=True, box=False)
    H = ['序', '往来单位', '年初余额', None, None, '期末余额', None, None, '账龄 30 天内', '31～60 天', '61～90 天', '90 天以上']
    for i, h in enumerate(H, 1):
        head(ws, (4, i), h)
    for a, b, c in (('D', '本年应收增加', '本年应付增加'), ('E', '本年收款', '本年付款'), ('G', '本月应收增加', '本月应付增加'), ('H', '本月收款', '本月付款')):
        head(ws, f'{a}4', f'=IF({s}=1,"{b}","{c}")')
    keys = ['初', '增', '收', '末', '月增', '月收', 'a30', 'a60', 'a90', 'a99']
    lab(ws, 'A5', '合计'); put(ws, 'B5', None, bg=SUB)
    for i, k in enumerate(keys):
        num(ws, f'{CL(3 + i)}5', f'=ROUND(SUM(看_{k}),2)', bold=True, bg=SUB, color='C00000')
    st = Stamp(ws)
    for k in range(1, n + 1):
        r = 5 + k; j = f'$P{r}'; ws[f'P{r}'].value = f'=IF({k}>{cnt},0,MATCH(LARGE(看_键,{k}),看_键,0))'
        st(r, 1, f'=IF({j}=0,"",{k})', 'a', h='center'); st(r, 2, f'=IF({j}=0,"",INDEX(往_名,{j}))', 'b')
        for i, q in enumerate(keys):
            st(r, 3 + i, f'=IF({j}=0,0,INDEX(看_{q},{j}))', 'b2' if q == '末' else 'm', fmt=MON, h='right', bold=q == '末')
    ws.conditional_formatting.add(f'L6:L{5 + n}', FormulaRule(formula=['L6>0'], font=RED)); dim(ws, f'C6:L{5 + n}', '$B6')
    hide(ws, 'P'); ws.freeze_panes = 'C6'; ws.print_title_rows = '4:4'


def statement(bk):
    n = N_DZ
    ws = sheet(bk.wb, '对账单', None, '选我方公司、对方单位、应收或应付、起止日期（日期不填＝今年 1 月 1 日到选的月底）。可以直接打印给对方盖章。', [6, 12, 26, 15, 11, 12, 9, 15, 15, 16, 20], '30561E')
    ws['A1'].value = '=IF($H$3="应付","应付账款对账单","应收账款对账单")'
    for a, t in (('A3', '我方'), ('D3', '对方'), ('G3', '应收/应付'), ('I3', '从'), ('I4', '到')):
        lab(ws, a, t)
    choose(ws, 'B3', first_co(), '公司表'); ws.merge_cells('B3:C3'); ws['C3'].border = BOX; choose(ws, 'E3', None, '选单位', show=False); ws.merge_cells('E3:F3'); ws['F3'].border = BOX; choose(ws, 'H3', '应收', '"应收,应付"'); choose(ws, 'J3', None, None, DAYIN); choose(ws, 'J4', None, None, DAYIN)
    co, dx, s, lo, hi, key, cnt, op = aux(ws, 'M', [('公司', CO('$B$3')), ('单位', '=IF($E$3="",0,IFERROR(MATCH($E$3,单位表,0),0))'), ('边', '=IF($H$3="应付",2,1)'), ('从', '=MAX(启用日,IF(N($J$3)>0,$J$3,年初))'), ('到', '=IF(N($J$4)>0,$J$4,月末)'), ('键', '=IF(OR($N$1=0,$N$2=0),-1,$N$3*10^4+$N$1*10^3+$N$2)'),
                                                 ('几笔', '=COUNTIF(销_dz,">0")+COUNTIF(采_dz,">0")+COUNTIF(固_dz,">0")+COUNTIF(资_dz,">0")+COUNTIF(分_dz,">0")'), ('期初', None)])
    b = f'"<"&{lo}'; S = lambda p, a, c, d='rq': f'SUMIFS({p}_{a},{p}_{c},{key},{p}_{d},{b})'
    ws['N8'].value = (f'=IF({key}<0,0,ROUND(IF({s}=1,SUMIF(期_ak,{key},期_ys)+{S("销", "je", "ak")}-{S("资", "je", "ak")}+{S("分", "je", "aj")}-{S("分", "je", "ad")},'
                      f'SUMIF(期_bk,{key},期_yf)+{S("采", "je", "ak")}+{S("销", "je", "bp")}+{S("固", "hj", "ak")}+{S("资", "je", "ak")}-{S("分", "je", "aj")}+{S("分", "je", "ad")}),2))')
    for k, a in (('对_键', key), ('对_起', lo), ('对_止', hi)):
        bk.name(k, f'对账单!{a}')
    put(ws, 'A4', f'=IF({co}=0,"※ 没选对公司",IF($E$3="","※ 请选对方单位",IF({dx}=0,"※ 对方没登记在【基础资料】","我方："&INDEX(公司全称,{co})&"　对方："&$E$3&"　共 "&{cnt}&" 笔"&IF({cnt}>{n},"　※ 只列前 {n} 笔，请缩短日期",""))))', bold=True, box=False); marks(ws, 'A4')
    for i, h in enumerate(['序', '日期', '货品 / 摘要', '单号', '数量', '单价(含税)', '发票', None, None, '余额', '备注'], 1):
        head(ws, (5, i), h, GREEN)
    head(ws, 'H5', f'=IF({s}=1,"货款（应收增加）","货款（应付增加）")', GREEN); head(ws, 'I5', f'=IF({s}=1,"收款","付款")', GREEN)
    put(ws, 'A6', None, bg=SUB); put(ws, 'B6', f'={lo}', DAY, 'center', bg=SUB); put(ws, 'C6', '期初余额', bold=True, bg=SUB)
    for a in 'DEFGK':
        put(ws, f'{a}6', None, bg=SUB)
    num(ws, 'H6', f'=ROUND(SUM(H7:H{6 + n}),2)', bold=True, bg=SUB, color='C00000'); num(ws, 'I6', f'=ROUND(SUM(I7:I{6 + n}),2)', bold=True, bg=SUB, color='C00000'); num(ws, 'J6', f'={op}', bold=True, bg=SUB)
    put(ws, 'K6', '← 左边两格是本段合计', size=9, color='8B5E00', bg=SUB)
    st = Stamp(ws); src = [('销', 1), ('采', 2), ('固', 3), ('资', 4), ('分', 5)]
    for i, (p, _) in enumerate(src):
        ws[f'{CL(16 + i)}4'].value = p; ws[f'{CL(16 + i)}5'].value = f'=COUNTIF({p}_dz,">0")'
    for k in range(1, n + 1):
        r = 6 + k
        for i, (p, d) in enumerate(src):                     # 五张表各自第 k 早的，再合起来排
            c = CL(16 + i); y = f'LARGE({p}_dz,{c}$5-{k - 1})'
            ws[f'{c}{r}'].value = f'=IF({k}>{c}$5,"",INT({y}/10^5)*10^6+{d * 10 ** 5}+MOD({y},10^5))'
        ws[f'U{r}'].value = f'=IF({k}>{cnt},0,SMALL($P$7:$T${6 + n},{k}))'; z = f'$U{r}'
        ws[f'V{r}'].value = f'=MOD(INT({z}/10^5),10)'; ws[f'W{r}'].value = f'=MOD({z},10^5)'; t, j = f'$V{r}', f'$W{r}'
        pickx = lambda *f: f'=IF({z}=0,"",' + ''.join(f'IF({t}={d},{q},' for d, q in enumerate(f[:-1], 1)) + f[-1] + ')' * len(f)
        ix = lambda p, q: f'INDEX({p}_{q},{j})'
        fs = [(f'=IF({z}=0,"",{k})', '0', 'center'), (f'=IF({z}=0,"",INT({z}/10^6))', DAY, 'center'), (pickx(ix('销', 'hp'), ix('采', 'hp'), '"购入固定资产"', f'{ix("资", "lb")}&IF({ix("资", "zy")}={ix("资", "lb")},""," "&{ix("资", "zy")})', ix('分', 'zy')), None, 'left'), (pickx(ix('销', 'dh'), ix('采', 'dh'), '""', ix('资', 'dh'), '""'), None, 'center'),
              (pickx(ix('销', 'sl'), ix('采', 'sl'), '""', '""', '""'), QTY, 'right'), (pickx(ix('销', 'dj'), ix('采', 'dj'), '""', '""', '""'), MON, 'right'), (pickx(ix('销', 'lx'), ix('采', 'lx'), '""', '""', '""'), None, 'center'),
              (pickx(ix('销', 'je'), ix('采', 'je'), ix('固', 'hj'), '0', f'IF({ix("分", "aj")}=IF({s}=1,{key},0),{ix("分", "je")},IF({ix("分", "ad")}=IF({s}=2,{key},0),{ix("分", "je")},0))'), MON, 'right'),
              (pickx('0', '0', '0', f'IF({s}=1,1,-1)*{ix("资", "je")}', f'IF({ix("分", "ad")}=IF({s}=1,{key},0),{ix("分", "je")},IF({ix("分", "aj")}=IF({s}=2,{key},0),{ix("分", "je")},0))'), MON, 'right'),
              (f'=IF({z}=0,"",ROUND(J{r - 1}+N(H{r})-N(I{r}),2))', '#,##0.00;[Red]-#,##0.00;0.00', 'right'), (pickx(f'IF({ix("销", "nx")}="出口","出口","")', '""', '""', '""', '""'), None, 'left')]
        for i, (f, fm, h) in enumerate(fs, 1):
            st(r, i, f, i, fmt=fm, h=h)
    hide(ws, *'PQRSTUVW'); ws.freeze_panes = 'A7'; ws.print_title_rows = '1:5'
    put(ws, 'C2', f'=IF({key}<0,"",TEXT({hi},"yyyy年m月d日")&"止，"&IF({s}=1,"对方欠我方：","我方欠对方：")&TEXT({op}+$H$6-$I$6,"#,##0.00")&" 元")', bold=True, size=11, color='C00000', box=False); ws['A2'].value = None; put(ws, 'A2', '期末余额', bold=True, box=False)


def invoices(bk):
    n, m = N_FP, N_QP
    ws = sheet(bk.wb, '发票跟进', '发票跟进 · 专票、普票、无票，谁还没开票', '台账是【采购入库】【销售出库】选的发票类型；已开、已到是从电子税务局导出来的发票。到了票先对最早的那一笔。金额都是含税的。', [12, 25] + [14] * 9 + [2.5, 12, 11, 24, 17, 12, 8, 14, 14, 8], '806000')
    r = 3
    def grid_(r, title, side, H):
        bar(ws, r, 'A', 'K', title, GOLD)
        for i, h in enumerate(H, 1):
            head(ws, (r + 1, i), h, GOLD)
        ws.row_dimensions[r + 1].height = 32
        for i in FR:
            q = r + 1 + i; ws.merge_cells(f'A{q}:B{q}'); put(ws, f'A{q}', f'=INDEX(公司表,{i})&""', bold=True); ws[f'B{q}'].border = BOX
            p, col = ('采', 'ck') if side == 2 else ('销', 'pk')
            for j, z in enumerate((1, 2, 3)):
                num(ws, f'{CL(3 + j)}{q}', f'=ROUND(SUMIF({p}_{col},{(i * 10 + z) * 10 + 3},{p}_je),2)'); num(ws, f'{CL(6 + j)}{q}', f'=ROUND(C{q}*0+SUMIF({p}_{col},{(i * 10 + z) * 10 + 2},{p}_je)+SUMIF({p}_{col},{(i * 10 + z) * 10 + 3},{p}_je),2)'.replace(f'C{q}*0+', ''))
            k = '到' if side == 2 else '开'; inv = '进' if side == 2 else '出'
            num(ws, f'I{q}', f'=ROUND(SUMIF({inv}_co,{i},{inv}_je),2)'); num(ws, f'J{q}', f'=ROUND(SUMIF(缺_{i}{k},">0"),2)', bold=True, color='C00000'); num(ws, f'K{q}', f'=ROUND(-SUMIF(缺_{i}{k},"<0"),2)')
        q = r + 7; put(ws, f'A{q}', '五家合计', h='center', bold=True, bg=SUB); ws.merge_cells(f'A{q}:B{q}')
        for c in 'CDEFGHIJK':
            num(ws, f'{c}{q}', f'=ROUND(SUM({c}{r + 2}:{c}{r + 6}),2)', bold=True, bg=SUB, color='C00000')
    grid_(3, '一、采购：供应商开给我们的（内部买卖另算在「还没到票」里）', 2, ['公司', None, '本月\n专票', '本月\n普票', '本月\n无票', '本年\n专票', '本年\n普票', '本年\n无票', '累计已到票\n(税局导出)', '还没到票', '票多了\n(没对应采购)'])
    grid_(12, '二、销售：我们开给客户的', 1, ['公司', None, '本月\n专票', '本月\n普票', '本月\n无票', '本年\n专票', '本年\n普票', '本年\n无票', '累计已开票\n(税局导出)', '还没开票', '票多了\n(没对应销售)'])
    bar(ws, 21, 'A', 'K', '三、增值税参考（税额只看税局导出的发票，不影响利润表）', GOLD)
    for i, h in enumerate(['公司', None, '本月\n已开票税额', '本月\n已到专票税额', '本月相差', '本年\n已开票税额', '本年\n已到专票税额', '本年相差', '本年记的\n税金及附加', '月底没缴的税\n(应交税费)', None], 1):
        head(ws, (22, i), h, GOLD)
    ws.row_dimensions[22].height = 32; gl = bk.at['gl']
    for i in list(FR) + [6]:
        q = 22 + i; t = i == 6; bg = SUB if t else None
        put(ws, f'A{q}', '五家合计' if t else f'=INDEX(公司表,{i})&""', h='center' if t else 'left', bold=True, bg=bg); ws.merge_cells(f'A{q}:B{q}'); ws[f'B{q}'].border = BOX
        tax = lambda pre, kinds, ps: '+'.join(f'SUMIF({pre}_sk,{(i * 10 + z) * 10 + p},{pre}_s0)' for z in kinds for p in ps)
        F = {'C': tax('出', (1, 2), (3,)), 'D': f'IF(INDEX(纳税表,{i})="一般",{tax("进", (1,), (3,))},0)', 'E': f'C{q}-D{q}', 'F': tax('出', (1, 2), (2, 3)), 'G': f'IF(INDEX(纳税表,{i})="一般",{tax("进", (1,), (2, 3))},0)', 'H': f'F{q}-G{q}', 'I': f'_利润!{CL(19 + i)}{bk.at["leaf"]["k19"]}' if i < 6 else '0',
             'J': '+'.join(f'_科目!{CL(2 + z * NC + i)}{gl["k6"]}' for z in range(4)) if i < 6 else ''}
        for c in 'CDEFGHIJ':
            num(ws, f'{c}{q}', f'=ROUND(SUM({c}23:{c}27),2)' if t else f'=ROUND({F[c]},2)', bold=t, bg=bg)
        put(ws, f'K{q}', None, bg=bg)
    bar(ws, 30, 'A', 'K', '四、谁还没开票（选公司、选采购或销售）', GOLD)
    lab(ws, 'A31', '公司'); choose(ws, 'B31', first_co(), '公司表'); lab(ws, 'C31', '采购还是销售 →'); choose(ws, 'D31', '采购', '"采购,销售"')
    x, s, c1, c2 = aux(ws, 'W', [('公司', CO('$B$31')), ('边', '=IF($D$31="销售",1,2)'), ('几个', '=COUNT(看_票键)'), ('几笔', '=IF($X$2=1,MAX(销_qn),MAX(采_qn))')]); bk.name('票_公司', f'发票跟进!{x}'); bk.name('票_边', f'发票跟进!{s}')
    put(ws, 'E31', f'=IF({x}=0,"※ 没选对公司",IF({c1}>{n},"※ 单位超过 {n} 个，只列前面的","按缺票多少排；右边是一笔一笔的明细"))', size=9, color='8B5E00', box=False); marks(ws, 'E31')
    for i, h in enumerate(['序', '往来单位', '应有票', '已有票', '还缺票'], 1):
        head(ws, (32, i), h, GOLD)
    st = Stamp(ws)
    for k in range(1, n + 1):
        r = 32 + k; j = f'$Z{r}'; ws[f'Z{r}'].value = f'=IF({k}>{c1},0,MATCH(LARGE(看_票键,{k}),看_票键,0))'
        st(r, 1, f'=IF({j}=0,"",{k})', 'a', h='center'); st(r, 2, f'=IF({j}=0,"",INDEX(往_名,{j}))', 'b')
        for i, q in enumerate(('票要', '票有', '票缺')):
            st(r, 3 + i, f'=IF({j}=0,0,INDEX(看_{q},{j}))', 'm' + str(i == 2), fmt=MON, h='right', bold=i == 2)
    bar(ws, 3, 'M', 'U', f'="五、缺票的每一笔："&IF({x}=0,"",INDEX(公司表,{x}))&IF({s}=1," 销售"," 采购")&"，共 "&{c2}&" 笔（公司、采购或销售在 B31、D31 选）"', GOLD)
    for i, h in enumerate(['日期', '公司', '往来单位', '货品', '单号', '发票', '含税金额', '其中没票', '过了\n几天'], 13):
        head(ws, (4, i), h, GOLD)
    for k in range(1, m + 1):
        r = 4 + k; j = f'$AA{r}'; ws[f'AA{r}'].value = f'=IF({k}>{c2},0,IF({s}=1,MATCH({k},销_qn,0),MATCH({k},采_qn,0)))'
        g = lambda q: f'IF({s}=1,INDEX(销_{q},{j}),INDEX(采_{q},{j}))'
        on = lambda f, z='""': f'=IF({j}=0,{z},{f})'
        for i, (f, fm, h) in enumerate([(on(g('rq')), DAY, 'center'), (on(f'INDEX(公司表,{g("co")})'), None, 'center'), (on(g('dw')), None, 'left'), (on(g('hp')), None, 'left'), (on(g('dh')), None, 'center'), (on(g('lx')), None, 'center'), (on(g('je'), '0'), MON, 'right'), (on(g('mp'), '0'), MON, 'right'), (on(f'月末-{g("rq")}'), '0', 'center')], 13):
            st(r, i, f, ('r', i), fmt=fm, h=h)
    ws.conditional_formatting.add(f'U5:U{4 + m}', FormulaRule(formula=['AND(ISNUMBER(U5),U5>$AA$1)'], font=RED, fill=PatternFill(bgColor='FFFFD7D7')))
    dim(ws, f'S5:T{4 + m}', '$M5'); dim(ws, f'C33:E{32 + n}', '$B33'); ws['Z1'].value, ws['AA1'].value = '提醒天数', '=提醒天数'; hide(ws, 'Z', 'AA'); ws.freeze_panes = 'A3'


def wages(bk):
    ws = sheet(bk.wb, '工资汇总', '工资汇总 · 每个月多少人、多少钱、付了没有', '选公司。工资录在录入本【工资表】，付款录在【资金流水】的「发放工资」「缴社保公积金」。', [12, 8] + [14] * 11, '7030A0')
    lab(ws, 'A3', '选公司 →'); choose(ws, 'B3', first_co(3), '公司表'); ws.merge_cells('B3:C3'); x, = aux(ws, 'O', [('公司', CO('$B$3'))]); put(ws, 'D3', '=年度&"年　单位：元"', bold=True, box=False)
    H = ['月份', '人数', '应发工资', '个人社保\n公积金', '个税', '实发工资', '公司承担\n社保公积金', '公司总成本', '其中：生产', '其中：销售', '其中：管理', '已付工资社保', '月底还没付']
    for i, h in enumerate(H, 1):
        head(ws, (4, i), h, PURPLE)
    ws.row_dimensions[4].height = 32
    def row(r, co, cd, upto, on):
        s = lambda k: f'SUMIFS(薪_{k},薪_co,{co},{cd("薪")})'
        F = dict(B=f'COUNTIFS(薪_co,{co},{cd("薪")})', C=s('yf'), D=s('gs'), E=s('ge'), F=s('sf'), G=s('qs'), H=s('zc'), I=f'SUMIFS(薪_zc,薪_gk,{co}*100+15,{cd("薪")})', J=f'SUMIFS(薪_zc,薪_gk,{co}*100+16,{cd("薪")})', K=f'SUMIFS(薪_zc,薪_gk,{co}*100+17,{cd("薪")})', L=f'-SUMIFS(资_je,资_gk,{co}*100+5,{cd("资")})',
                 M=f'INDEX(取_期初!$B${QR["应付职工薪酬"]}:$F${QR["应付职工薪酬"]},MAX(1,{co}))+SUMIFS(薪_zc,薪_co,{co},{upto("薪")})-SUMIFS(薪_ge,薪_co,{co},{upto("薪")})+SUMIFS(资_je,资_gk,{co}*100+5,{upto("资")})+SUMIFS(分_je,分_dk,{co}*100+5,{upto("分")})-SUMIFS(分_je,分_jk,{co}*100+5,{upto("分")})')
        for a, f in F.items():
            num(ws, f'{a}{r}', f'=IF({on},0,ROUND({f},2))', '0;-0;"-"' if a == 'B' else MON, bold=a in 'HM')
    for m in range(1, 13):
        r = 4 + m; put(ws, f'A{r}', f'{m}月', h='center')
        row(r, x, lambda p, m=m: f'{p}_ym,年度*100+{m}', lambda p, m=m: f'{p}_ym,">0",{p}_ym,"<="&(年度*100+{m})', f'OR({x}=0,{m}>看月)')
    lab(ws, 'A17', '本年合计')
    for c in 'BCDEFGHIJKL':
        num(ws, f'{c}17', f'=ROUND(SUM({c}5:{c}16),2)', '0;-0;"-"' if c == 'B' else MON, True, SUB, 'C00000')
    num(ws, 'M17', f'=IF({x}=0,0,INDEX(M5:M16,看月))', bold=True, bg=SUB, color='C00000')
    bar(ws, 19, 'A', 'M', '="五家公司本年累计（"&年度&"年 1～"&看月&"月）"', PURPLE)
    for i, h in enumerate(['公司', '人次'] + H[2:], 1):
        head(ws, (20, i), h, PURPLE)
    ws.row_dimensions[20].height = 32
    for i in FR:
        put(ws, f'A{20 + i}', f'=INDEX(公司表,{i})&""', bold=True); row(20 + i, i, lambda p: f'{p}_p,">=2",{p}_p,"<=3"', lambda p: f'{p}_p,">=1",{p}_p,"<=3"', 'FALSE')
    lab(ws, 'A26', '五家合计')
    for c in 'BCDEFGHIJKLM':
        num(ws, f'{c}26', f'=ROUND(SUM({c}21:{c}25),2)', '0;-0;"-"' if c == 'B' else MON, True, SUB, 'C00000')
    ws.freeze_panes = 'B5'


MIR = {ZJ: '取_资金', CG: '取_采购', XS: '取_销售', JG: '取_加工', GZ: '取_工资', GD: '取_固资', FL: '取_分录', JX: '取_进项', XX: '取_销项'}


def home(bk):
    at = bk.at; R, PLR, nr = at['bs'], at['pl'], at['nr']
    ws = sheet(bk.wb, '首页', '五公司财务 · 报表本', '先选年份、月份，所有报表一起变。录入本存好盘之后，点「数据 → 编辑链接 → 更新值」就是最新的数。', [3, 17] + [15] * 10, '1F3864', home=False)
    lab(ws, 'B4', '看哪一年'); choose(ws, 'C4', None, '"2026,2027,2028,2029,2030,2031,2032,2033,2034,2035,2036"', '0'); lab(ws, 'B5', '看哪个月'); choose(ws, 'C5', None, '"1,2,3,4,5,6,7,8,9,10,11,12"', '0')
    put(ws, 'D4', '="现在看："&年度&" 年 "&看月&" 月"', bold=True, size=13, color='C00000', box=False); ws.merge_cells('D4:E5'); put(ws, 'B6', '=IF(末录日<=启用日,"录入本还没有资料","空着＝最近一次录的月份；录入本最后一笔是 "&TEXT(末录日,"yyyy年m月d日"))', size=9, color='8B5E00', box=False)
    for i, t in enumerate(VIEWS[1:]):
        c = link(ws, f'{CL(6 + i % 6)}{4 + i // 6}', t, t); c.fill = LINK; c.border = BOX; c.alignment = al('center')
    bar(ws, 7, 'B', 'L', '一、五家公司一览（元）')
    for i, h in enumerate(['公司', '资金余额', '应收账款', '应付账款', '存货', '本月收入', '本月净利润', '本年收入', '本年净利润', '采购还没到票', '销售还没开票'], 2):
        head(ws, (8, i), h)
    ws.row_dimensions[8].height = 24
    inc, np_ = PLR['一、营业收入'], PLR['四、净利润']
    for i in FR:
        r = 8 + i; put(ws, f'B{r}', f'=INDEX(公司表,{i})&""', bold=True)
        e = CL(7 + i)
        for a, f in (('C', f'=_资负!{e}{R["货币资金"]}'), ('D', f'=_资负!{e}{R["应收账款"]}'), ('E', f'=_资负!{e}{R["应付账款"]}'), ('F', f'=_资负!{e}{R["存货"]}'), ('G', f'=_利润!{CL(13 + i)}{inc}'), ('H', f'=_利润!{CL(13 + i)}{np_}'), ('I', f'=_利润!{CL(19 + i)}{inc}'), ('J', f'=_利润!{CL(19 + i)}{np_}'), ('K', f'=ROUND(SUMIF(缺_{i}到,">0"),2)'), ('L', f'=ROUND(SUMIF(缺_{i}开,">0"),2)')):
            num(ws, f'{a}{r}', f)
    for r, t in ((14, '五家合计'), (15, '内部抵销'), (16, '合并数')):
        lab(ws, f'B{r}', t)
        for a, f in (('C', '0'), ('D', f'_资负!M{R["应收账款"]}'), ('E', f'_资负!M{R["应付账款"]}'), ('F', f'_资负!M{R["存货"]}'), ('G', f'_利润!S{inc}'), ('H', f'_利润!S{np_}'), ('I', f'_利润!Y{inc}'), ('J', f'_利润!Y{np_}')):
            num(ws, f'{a}{r}', f'=ROUND(SUM({a}9:{a}13),2)' if r == 14 else (f'={f}' if r == 15 else f'=ROUND({a}14+{a}15,2)'), bold=True, bg=SUB, color='C00000' if r == 16 else None)
        for a in 'KL':
            num(ws, f'{a}{r}', f'=ROUND(SUM({a}9:{a}13),2)' if r == 14 else None, bold=True, bg=SUB)
    bar(ws, 18, 'B', 'L', '二、检查（全部是 ✔ 就可以放心用）')
    head(ws, 'B19', '检查什么'); head(ws, 'E19', '结果'); head(ws, 'G19', '不对的话怎么办')
    for a in 'CDFHIJKL':
        head(ws, f'{a}19', None)
    ws.merge_cells('B19:D19'); ws.merge_cells('E19:F19'); ws.merge_cells('G19:L19')
    BS = lambda c: f'ABS(_资负!{c}{R["资产总计"]}-_资负!{c}{R["负债和所有者权益总计"]})'
    miss = '+'.join(f'ABS({m}!$E$2-{m}!$E$3)' for m in MIR.values())
    box = f'_资负!$H${nr}:$L${nr + 4}'; diag = '+'.join(f'ABS(_资负!{CL(7 + i)}{nr + i - 1})' for i in FR)
    cross = '+'.join(f'ABS(_资负!{CL(7 + i)}{nr + j - 1}+_资负!{CL(7 + j)}{nr + i - 1})' for i in FR for j in FR if i < j)
    lft = '+'.join(f'N({bk.src(LK, f"$D${5 + k}")})' for k in range(len(LEDGERS))) + f'+N({bk.src(LK, "$B$15")})'
    nof = '+'.join(f'N({bk.src(LK, f"$G${5 + k}")})' for k in range(len(LEDGERS)))
    CH = [('取数对不对得上', f'=IF({miss}=0,"✔ 对得上","※ 差 "&({miss})&" 行")', '录入本插行、删行时报表本开着，就会错位：关掉报表本不要存，重新打开再更新链接。也可能是超过取数上限，看下面第三段。'),
          ('录入本有没有要改的行', f'=IF({nof}>0,"※ 有 "&({nof})&" 行没公式",IF({lft}=0,"✔ 没有","※ 有 "&({lft})&" 行"))', '到录入本各表看「核对」栏的 ※ 红字，照写的改。「没公式」的行没进报表：把上面带公式的一整行复制下来，再填内容（那张表的第 3 行会提醒）。'),
          ('五家资产负债表平不平', f'=IF({"+".join(BS(CL(c)) for c in (2, 3, 4, 5, 6, 8, 9, 10, 11, 12))}<0.01,"✔ 年初、期末都平","※ 不平")', '公式是自动配平的，出现不平多半是取数错位，先看第一条；期初数据也要看有没有 ※。'),
          ('内部转账两头都录了', f'=IF({diag}<0.01,"✔ 都录了","※ 有一头没录，差 "&TEXT({diag},"#,##0.00"))', '到【资金明细】选「内部转账」，找只录了一头的那笔。先放在其他应收款／其他应付款里。'),
          ('公司之间借钱两边一样', f'=IF({cross}<0.01,"✔ 一样","※ 差 "&TEXT({cross},"#,##0.00"))', '甲转给乙，甲的账户录支出、乙的账户录收入，类别都选「内部转账」，对方账户互相选。'),
          ('公司之间应收＝应付', f'=IF(SUMPRODUCT(ABS(_资负!$H${nr + 7}:$L${nr + 11}))<0.01,"✔ 一样","※ 差 "&TEXT(SUMPRODUCT(ABS(_资负!$H${nr + 7}:$L${nr + 11})),"#,##0.00"))', '买卖是自动对上的，差在付款：买方录「付供应商货款」，卖方也要录「销售收款」，往来单位互相选；期初也要两边一样。'),
          ('内部抵销对不对得上', f'=IF(ABS(_利润!G{np_}+_利润!Y{np_}-_资负!M{R["存货"]})<0.05,"✔ 对得上","※ 差 "&TEXT(_利润!G{np_}+_利润!Y{np_}-_资负!M{R["存货"]},"#,##0.00"))', '公司之间互相收的服务费、利息，一边记了收入，另一边没记费用（或类别不是一对），看两边的【资金流水】。'),
          ('库存够不够出', f'=IF(SUMIF(库_p,"<=3",库_qq)=0,"✔ 够","※ 有 "&SUMIF(库_p,"<=3",库_qq)&" 笔不够")', '到【进销存】看期末数量是红字的货品：多半是入库漏录、日期晚了，或货品名称选错。补录以后成本自动重算。'),
          ('账户余额有没有负数', '=IF(COUNTIF(账_末,"<0")=0,"✔ 没有","※ 有 "&COUNTIF(账_末,"<0")&" 个账户是负数")', '到【资金汇总】看是哪个账户，多半是漏录收款或选错账户。'),
          ('发票都认得出来', f'=IF(N({bk.src(LK, "$D$12")})+N({bk.src(LK, "$D$13")})=0,"✔ 都认得","※ 有 "&(N({bk.src(LK, "$D$12")})+N({bk.src(LK, "$D$13")}))&" 张对不上")', '到录入本【进项发票】【销项发票】看核对栏：补公司全称，或在往来单位填「发票上的全称」。')]
    for i, (t, f, h) in enumerate(CH):
        r = 20 + i
        put(ws, f'B{r}', t, bold=True); put(ws, f'E{r}', f, bold=True, color='30561E'); put(ws, f'G{r}', h, size=9, wrap=True, color='8B5E00')
        for a in 'CDFHIJKL':
            ws[f'{a}{r}'].border = BOX
        ws.merge_cells(f'B{r}:D{r}'); ws.merge_cells(f'E{r}:F{r}'); ws.merge_cells(f'G{r}:L{r}'); ws.row_dimensions[r].height = 27
    marks(ws, f'E20:E{19 + len(CH)}')
    b = bk.wb['取_基础']; head(b, 'W4', '账户期末')
    for r in range(T0, T0 + N_ACC):
        b[f'W{r}'].value = f'=IF(G{r}="",0,ROUND(H{r}+SUMIFS(资_je,资_zx,ROW()-4,资_p,">=1",资_p,"<=3"),2))'
    bk.name('账_末', f'取_基础!$W${T0}:$W${T0 + N_ACC - 1}')
    r = 21 + len(CH)
    bar(ws, r, 'B', 'L', '三、取数还能放几行'); r += 1
    for i, h in enumerate(['录入界面', '已用到', '取数上限', '还能录', '提示'], 2):
        head(ws, (r, i), h)
    for a in 'GHIJKL':
        head(ws, f'{a}{r}', None)
    ws.merge_cells(f'F{r}:L{r}')
    rows = [(sh, f'{m}!$B$2', f'{m}!$B$3', m) for sh, m in MIR.items()] + [('库存流水', '_库存!$B$2', '_库存!$B$3', '_库存')]
    for sh, u, cap, m in rows:
        r += 1
        put(ws, f'B{r}', sh, bold=True); num(ws, f'C{r}', '=' + u, '#,##0'); num(ws, f'D{r}', '=' + cap, '#,##0'); num(ws, f'E{r}', f'=D{r}-C{r}', '#,##0;[Red]-#,##0;0', True)
        put(ws, f'F{r}', f'=IF(E{r}<0,"※ 超过了，有 "&-E{r}&" 行没取到！",IF(E{r}<D{r}*0.1,"△ 快满了：",""))&IF(E{r}<D{r}*0.1,"取消隐藏【{m}】，选最后一整行复制，往下粘贴几千行；' + ('' if m == '_库存' else '再把录入本隐藏的【_联动】H 栏改成新的行数，') + '然后隐藏。","够用")', size=9)
        for a in 'GHIJKL':
            ws[f'{a}{r}'].border = BOX
        ws.merge_cells(f'F{r}:L{r}'); marks(ws, f'F{r}')
    ws.freeze_panes = 'A7'
    return f'首页!$A$1:$L${r}'


def guide(bk):
    ws = sheet(bk.wb, '报表说明', '报表说明 · 每张表看什么、数字怎么来', '这一本不用录东西，只有黄色格子可以选。', [18, 40, 90], '1F3864')
    r = 3
    def sec(t):
        nonlocal r
        r += 1; bar(ws, r, 'A', 'C', t); r += 1
    def row(a, b, c):
        nonlocal r
        put(ws, f'A{r}', a, bold=True, wrap=True); put(ws, f'B{r}', b, wrap=True); put(ws, f'C{r}', c, wrap=True)
        ws.row_dimensions[r].height = 17 * max(1, -(-len(c) * 2 // 88), -(-len(b) * 2 // 38)) + 5; r += 1
    sec('一、每次怎么用')
    row('第 1 步', '录入本录完，存盘，关掉', '两本要在同一个文件夹，文件名不要改。')
    row('第 2 步', '打开报表本，点「更新」', '提示更新链接时点「更新」（WPS 点「更新」或「启用」）。没有提示：数据 → 编辑链接 → 更新值。')
    row('第 3 步', '首页选年份、月份', '空着就是最近一次录的月份。先看首页「检查」有没有 ※。')
    sec('二、每张表看什么')
    row('资产负债表', '选公司', '左边是一家公司的表，右边是五家对照和合并数。')
    row('利润表', '选公司', '本月、本年累计、1～12 月。食堂看这张：收入、食材（领用耗用）、人工水电（加工费用）、政府补贴（其他收益）。')
    row('合并利润表', '选本月或本年累计', '五家合计减内部抵销。下面列出谁卖给谁多少。')
    row('资金汇总', '选期间、公司', '经营收支、投融资、内部转账分开；五家汇总、20 个账户、12 个月、按类别。')
    row('资金明细', '选公司、账户、性质', '查每一笔。')
    row('进销存', '选公司、期间', '每个货品的期初、入库、出库、期末，数量和金额。')
    row('加工统计', '选公司、期间', '每张拆解加工单：领用、产出、损耗率、成本。')
    row('应收应付', '选公司、应收或应付', '每个单位的余额和账龄。')
    row('对账单', '选公司、对方、日期', '一笔一笔列出来，可以打印盖章。')
    row('发票跟进', '选公司、采购或销售', '专票、普票、无票各多少；谁还没开票；税局发票上的税额参考。')
    row('工资汇总', '选公司', '每月人数、应发、实发、公司成本、还没付的。')
    sec('三、数字怎么来')
    row('收入、成本、费用', '都是含税金额', '销售出库、采购入库录多少就算多少，不拆税。固定资产按含税价提折旧。专票、普票、无票算法一样。')
    row('存货成本', '移动加权平均', '每家公司每个货品分开算。出库成本＝出库前的结存金额 ÷ 结存数量 × 出库数量。先卖后入库的，入库时自动补进营业成本。')
    row('拆解、加工成本', '按产出数量 × 分摊系数分', '一张单领用的成本加上「计入成本的加工费」，按产出的数量乘系数分给每一样产出。损耗的成本由产出承担。')
    row('营业成本里的加工费用', '车间工资、水电、折旧、运费', '工资表用途选「生产」的、归到「加工费用（生产）」的支出、生产用的折旧、不管库存的采购（运费、加工服务），减掉已经摊进产品的加工费。')
    row('增值税', '实际缴多少记多少', '缴的时候录资金流水，类别选「缴增值税、附加税、印花税」，算进利润表「税金及附加」。想先计提：【其他分录】借 税金及附加、贷 应交税费，缴的时候类别选「缴个税、以前欠的税」。大概要缴多少，看【发票跟进】第三段。')
    row('内部抵销', '卖给自己公司的部分', '卖方录一次销售，买方自动入库。合并时减掉内部收入和内部成本；买方还没卖出去的，把里面的利润也减掉。公司之间的服务费、利息，两边「往来单位」都选对方，也会自动抵销。')
    row('出口', '不考虑美元汇率', '照你的要求，全部用人民币。外币金额只是备查。出口退税收到时选「出口退税收到」，算其他收益。')
    row('未分配利润', '期初倒算＋净利润－分红', '期初＝资产－负债－实收资本。第一年的「本年累计」从启用日期开始算。')
    row('没有自动做的', '', '增值税、附加税、所得税不自动计提：缴的时候录资金流水，或用【其他分录】计提。合并只做利润表（资产负债表右边的合并数给你核对用），没有做公司之间互相持股的抵销。')
    sec('四、怎么扩充')
    row('取数快满了', '首页第三段会提醒', '照提示取消隐藏那张「取_」表，选最后一整行复制，往下粘贴几千行，再隐藏。')
    row('清单只列前几百笔', '', f'资金明细 {N_ZM} 笔、对账单 {N_DZ} 笔、缺票 {N_QP} 笔、加工单 {N_JG} 张。超过会提醒，把条件选细一点；合计不受影响（加工统计的合计只算列出来的）。')


def build_views(bk):
    areas = {}
    areas['首页'] = home(bk)
    areas['资产负债表'] = balance(bk); areas['利润表'] = income(bk); areas['合并利润表'] = consolidated(bk); areas['资金汇总'] = funds(bk)
    cash_list(bk); stock_view(bk); process(bk); ar_ap(bk); statement(bk); invoices(bk); wages(bk); guide(bk)
    for n, a in areas.items():
        bk.wb[n].print_area = a.split('!')[1].replace('$', '')
    return areas
