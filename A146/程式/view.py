"""汽修厂报表本：经营分析、工单毛利、配件核对、代收代付、费用明细、发票跟进、对账单，还有把所有看得见的表拼起来。"""
from kit_v import *
from core import *
from core import isc, SHC, PLC, PKEY, C_PJ
from pz import build_pz, NV
from openpyxl.worksheet.hyperlink import Hyperlink
N_DZ, N_GD, N_WP_, N_BY, N_DD, N_MX = 600, 500, 200, 200, 300, 30         # 对账单、工单、没进价的配件、买得多的配件、代收代付、一张维修单的配件 最多列几行
PROF = [k for k in PLC if k not in INC]
Q3 = '"'


def pick_co(ws, a='B3', all_=True):
    lab(ws, 'A3', '公司' if a == 'B3' and (ws.column_dimensions['A'].width or 9) < 9 else '选公司 →'); choose(ws, a, first_co(NC + 1 if all_ else 1), '公司全' if all_ else '选公司')


def jump(ws, a, text, to):
    """同一张表里跳到下面某一段"""
    c = link(ws, a, ws.title, text, '8B5E00'); c.hyperlink = Hyperlink(ref=a, location=f"'{ws.title}'!{to}", display=text)


def chart(ws, at, title, cats, bars=(), lines=(), w=24, h=7.5, colors=('1F4E79', 'C55A11', '30561E', '7F7F7F'), fmt='#,##0'):
    """原生 Excel 图。cats、bars、lines 写 "表!$E$4:$P$4"；bars/lines：[(名称, 范围)]"""
    from openpyxl.chart import BarChart, LineChart, Series
    from openpyxl.chart.data_source import AxDataSource, StrRef
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.text import CharacterProperties, ParagraphProperties
    def ser(t, ref, c, line):
        s = Series(ref, title=t); s.cat = AxDataSource(strRef=StrRef(cats))
        if line:
            s.graphicalProperties.line.solidFill = c; s.graphicalProperties.line.width = 28000; s.smooth = False; s.marker.symbol = 'circle'; s.marker.size = 6; s.marker.graphicalProperties.solidFill = c; s.marker.graphicalProperties.line.solidFill = c
        else:
            s.graphicalProperties.solidFill = c; s.graphicalProperties.line.solidFill = c
        return s
    cs = list(colors); M = BarChart(); M.type, M.grouping, M.gapWidth, M.overlap = 'col', 'clustered', 60, -5
    for t, ref in bars:
        M.series.append(ser(t, ref, cs.pop(0), False))
    if lines:
        X = LineChart()
        for t, ref in lines:
            X.series.append(ser(t, ref, cs.pop(0), True))
        M += X
    M.title = title; big = CharacterProperties(sz=1200, b=True); M.title.tx.rich.p[0].pPr = ParagraphProperties(defRPr=big); [setattr(x, 'rPr', big) for x in M.title.tx.rich.p[0].r]
    M.width, M.height = w, h; M.roundedCorners = False; M.title.overlay = False; M.legend.position = 'b'; M.legend.overlay = False; M.y_axis.numFmt = fmt; M.y_axis.number_format = fmt; M.y_axis.majorGridlines.spPr = GraphicalProperties(ln=None); M.y_axis.majorGridlines.spPr.line.solidFill = 'E5E5E5'; M.y_axis.delete = M.x_axis.delete = False; M.x_axis.tickLblPos = 'low'; M.y_axis.title = None
    ws.add_chart(M, at)


def analysis(bk):
    """经营分析：每个月、两家对照、收入来源、保本、四个排名，都在一张表里往下看"""
    ws = sheet(bk.wb, '经营分析', '经营分析 · 收入从哪来、赚不赚钱、谁贡献最多', '第一、二段跟利润表一样；第三段和排名里的成本是按每张维修单算的，跟利润表「按采购」算的配件成本会有差别，差多少看【配件核对】。', [12] + [13.5] * 15, '30561E')
    pick_co(ws); x, who, lo = aux(ws, 'S', [('公司', CO('$B$3')), ('哪家', None), ('排名从', LOW('$B$63'))]); ws[who.replace('$', '')].value = WHO(x); say(ws, 'C3', f'={NAME_(x)}&"　"&{UNIT}'); bk.name('排_公司', f'经营分析!{x}'); bk.name('排_家', f'经营分析!{who}'); bk.name('排_起', f'经营分析!{lo}')
    H = ['月份', '营业收入\n合计', '工时收入', '配件收入', '合作、其他\n业务收入', '修了几台', '平均每台\n收入', '配件成本', '配件\n毛利率', '毛利', '毛利率', '维修人员\n工资', '房租水电', '税金、销售\n管理、财务', '净利润', '净利率']
    def heads(r, t, hs=H):
        for i, h in enumerate(hs, 1):
            head(ws, (r, i), t if i == 1 else h, GREEN)
        ws.row_dimensions[r].height = 32
    def line(r, who, cd, on, g, bold=False, bg=None):
        w = lambda c, f, fm=MON, b=False: num(ws, f'{c}{r}', f'=IF({on},0,{f})' if on else '=' + f, fm, bold or b, bg)
        for c, k in zip('CDE', (31, 32, 33)):
            w(c, f'ROUND(-{g(k)},2)')
        w('B', f'ROUND(C{r}+D{r}+E{r},2)', b=True); w('F', f'COUNTIFS(修_co,{who},{cd("修")})', CNT); w('G', f'IF(F{r}=0,0,ROUND((C{r}+D{r})/F{r},2))'); w('H', f'ROUND({g(34)},2)'); w('I', f'IF(D{r}=0,0,(D{r}-H{r})/D{r})', RATE)
        w('J', f'ROUND(B{r}-({"+".join(g(k) for k in (34, 35, 36, 47, 48, 46, 37))}),2)', b=True); w('K', f'IF(B{r}=0,0,J{r}/B{r})', RATE); w('L', f'ROUND({g(36)},2)'); w('M', f'ROUND({g(48)},2)'); w('N', f'ROUND({"+".join(g(k) for k in (38, 39, 40, 41))},2)')
        w('O', f'ROUND(-({"+".join(g(k) for k in PLC)}),2)', b=True); w('P', f'IF(B{r}=0,0,O{r}/B{r})', RATE)
    heads(4, '月份')
    for m in range(1, 13):
        r = 4 + m; put(ws, f'A{r}', f'{m}月', h='center'); line(r, who, lambda p, m=m: AT(p, m), f'OR({x}=0,{m}>看月)', lambda k, c=CL(4 + m): gx(bk, x, k, c))
    lab(ws, 'A17', '本年累计'); line(17, who, lambda p: IN_(p, '(年零+1)'), f'{x}=0', lambda k: gx(bk, x, k, 'T'), True, SUB)
    for r0, t, cd, col in ((19, '="二、两家对照：本月（"&年度&"年"&看月&"月）"', lambda p: f'{p}_ym,看年月', 'S'), (25, '="两家对照：本年累计（1～"&看月&"月）"', lambda p: IN_(p, '(年零+1)'), 'T')):
        bar(ws, r0, 'A', 'P', t, GREEN); heads(r0 + 1, '哪家')
        for i in range(1, NC + 2):
            r = r0 + 1 + i; put(ws, f'A{r}', f'=INDEX(公司全,{i})', bold=True, bg=SUB if i > NC else None); line(r, i if i <= NC else '">0"', cd, '', lambda k: gd(bk, i, k, col), i > NC, SUB if i > NC else None)
    # 三、收入来源
    bar(ws, 31, 'A', 'P', f'="三、收入从哪里来（"&{NAME_(x)}&"）"', GREEN); hs = ['客户类型', '本月几台', '本月收入', '占几成', '配件、外协\n成本', '毛利', '毛利率', '本年几台', '本年收入', '占几成', '配件、外协\n成本', '毛利', '毛利率', '平均每台\n收入', '月底还欠\n我们', None]; heads(32, '客户类型', hs); z0, LY = 33, DWL[:N_LY] + ['其他、没登记']
    for i, t in enumerate(LY + ['合作、其他业务收入']):
        r = z0 + i; put(ws, f'A{r}', t if i <= N_LY else '合作、其他业务', bold=True); ly = str(i + 1) if i < N_LY else f'{Q3}>{N_LY}{Q3}'
        two = lambda c, cd: f'SUMIFS(修_{c},修_co,{who},修_ly,{ly},{cd("修")})' + (f'+SUMIFS(修_{c},修_co,{who},修_ly,0,{cd("修")})' if i == N_LY else '')
        for c, cd in ((2, lambda p: f'{p}_ym,看年月'), (8, lambda p: IN_(p, '(年零+1)'))):
            A = [CL(c + q) for q in range(6)]; tot = f'{A[1]}${z0 + len(LY) + 1}'
            if i <= N_LY:
                num(ws, f'{A[0]}{r}', f'=IF({x}=0,0,COUNTIFS(修_co,{who},修_ly,{ly},{cd("修")})' + (f'+COUNTIFS(修_co,{who},修_ly,0,{cd("修")})' if i == N_LY else '') + ')', CNT); num(ws, f'{A[1]}{r}', f'=IF({x}=0,0,ROUND({two("je", cd)},2))', bold=True); num(ws, f'{A[3]}{r}', f'=IF({x}=0,0,ROUND({two("cc", cd)}+{two("zw", cd)},2))')
            else:
                num(ws, f'{A[0]}{r}', None); num(ws, f'{A[1]}{r}', f'=E{17 if c == 8 else 0}' if c == 8 else f'=IF({x}=0,0,INDEX(E5:E16,看月))', bold=True); num(ws, f'{A[3]}{r}', None)
            num(ws, f'{A[2]}{r}', f'=IF({tot}=0,0,{A[1]}{r}/{tot})', RATE); num(ws, f'{A[4]}{r}', f'=ROUND({A[1]}{r}-N({A[3]}{r}),2)', bold=True); num(ws, f'{A[5]}{r}', f'=IF({A[1]}{r}=0,0,{A[4]}{r}/{A[1]}{r})', RATE)
        num(ws, f'N{r}', f'=IF(N(H{r})=0,0,ROUND(I{r}/H{r},2))')
        own = lambda j: f'IF(OR({x}={j},{x}={NC + 1}),' + (f'SUMIF(单位类码,{ly},往_{j}收1)' + (f'+SUMIF(单位类码,0,往_{j}收1)+INDEX(往_{j}收1,{N_DW + 1})' if i == N_LY else '')) + ',0)'
        num(ws, f'O{r}', ('=ROUND(' + '+'.join(own(j) for j in FR) + ',2)') if i <= N_LY else None)
    q = z0 + len(LY) + 1; lab(ws, f'A{q}', '合计')
    for c in 'BCEFHIKLO':
        num(ws, f'{c}{q}', f'=ROUND(SUM({c}{z0}:{c}{q - 1}),2)', CNT if c in 'BH' else MON, True, SUB, CUR)
    for c, a, b in (('D', 'C', 'C'), ('G', 'F', 'C'), ('J', 'I', 'I'), ('M', 'L', 'I')):
        num(ws, f'{c}{q}', f'=IF({b}{q}=0,0,{a}{q}/{b}{q})', RATE, True, SUB, CUR)
    num(ws, f'N{q}', f'=IF(H{q}=0,0,ROUND(SUM(I{z0}:I{q - 2})/H{q},2))', MON, True, SUB, CUR)
    # 图
    c0 = q + 2; ws.row_breaks.append(Break(id=c0 - 1)); L = lambda c: f"'经营分析'!${c}$5:${c}$16"; chart(ws, f'A{c0}', '每个月收入、毛利、净利润（元）', L('A'), [('营业收入', L('B')), ('毛利', L('J'))], [('净利润', L('O'))], w=23, h=7.6)
    cc = lambda c: f"'经营分析'!${c}${z0}:${c}${z0 + len(LY)}"; chart(ws, f'I{c0}', '今年收入从哪里来（元）', cc('A'), [('本年收入', cc('I')), ('毛利', cc('L'))], w=21, h=7.6)
    # 四、保本
    b0 = c0 + 16; bar(ws, b0, 'A', 'P', '="四、每个月要做多少收入才不亏（按今年 1～"&看月&" 月平均）"', GREEN)
    for i, h in enumerate(['哪家', '平均每月\n收入', '平均每月\n固定开支', '每收 100 元\n剩多少毛利', '每月保本\n收入', '超过保本\n多少', '看一眼'], 1):
        head(ws, (b0 + 1, i), h, GREEN)
    ws.row_dimensions[b0 + 1].height = 32; mon = 'MAX(1,看月-IF(YEAR(启用日)=年度,MONTH(启用日)-1,0))'
    for i in range(1, NC + 2):
        r = b0 + 1 + i; g = lambda k: gd(bk, i, k, 'T'); put(ws, f'A{r}', f'=INDEX(公司全,{i})', bold=True, bg=SUB if i > NC else None); y = 27 + i - 1
        num(ws, f'B{r}', f'=ROUND(B{y}/{mon},2)'); num(ws, f'C{r}', f'=ROUND(({"+".join(g(k) for k in (36, 48, 46, 37, 38, 39, 40, 41))})/{mon},2)'); num(ws, f'D{r}', f'=IF(B{y}=0,0,ROUND(100*(B{y}-({"+".join(g(k) for k in (34, 35, 47))}))/B{y},2))')
        num(ws, f'E{r}', f'=IF(D{r}<=0,0,ROUND(C{r}/D{r}*100,2))', bold=True); num(ws, f'F{r}', f'=IF(E{r}=0,0,ROUND(B{r}-E{r},2))', bold=True); put(ws, f'G{r}', f'=IF(B{r}=0,"",IF(D{r}<=0,"※ 毛利是负的，做越多亏越多",IF(F{r}>=0,"✔ 每个月平均有赚","△ 每个月平均还差 "&FIXED(-F{r},2)&" 元收入")))', bold=True, color='30561E')
        for c in range(8, 12):
            ws.cell(r, c).border = BOX
        ws.merge_cells(f'G{r}:K{r}'); marks(ws, f'G{r}')
    ws.merge_cells(f'G{b0 + 1}:K{b0 + 1}'); assert b0 + 6 == 63, b0
    # 五、排名
    r = 63; lab(ws, f'A{r}', '排名看 →'); choose(ws, f'B{r}', '本年累计', PERIOD); put(ws, f'C{r}', f'={NAME_(x)}&"　"&{SPAN("$B$63")}&"　黄格子可以换成只看本月"', bold=True, box=False); r += 1; S = ['名次', '名称', None, '几台、几次', '工时收入', '配件收入', '收入合计', '占收入\n几成', '配件、外协\n成本', '毛利', '毛利率', None, None]
    tm = lambda p: IN_(p, lo); allin = f'SUMIFS(修_je,修_co,{who},{tm("修")})'; bk.rank = {}
    def block(title, n, last2, col, m, vals, jf=None, name=None, e1=None, e2=None, tot=True, sell='工时收入'):
        """vals：[几台, 工时, 配件, 成本] 每个对象一行的公式；jf：排名键在别的表时，第 k 名是第几行"""
        nonlocal r
        bar(ws, r, 'A', 'M', title, GREEN); hs = S[:11] + last2; bare = vals[3] is None; hs = [('工时业绩' if i == 6 else None if i in (5, 8, 9, 10) else t) if bare else t for i, t in enumerate(hs)]
        for i, h in enumerate(hs, 1):
            head(ws, (r + 1, i), h, GREEN)
        ws.merge_cells(f'B{r + 1}:C{r + 1}'); ws.row_dimensions[r + 1].height = 32; a = r + 2; J = CL(CI(col)); st = Stamp(ws); bk.rank[title[:4]] = (a, n)
        for k in range(1, n + 1):
            q = a + k - 1; j = f'${J}{q}'; ws[f'{J}{q}'].value = jf(k); on = lambda f, z='0': f'=IF({j}=0,{z},{f})'; st(q, 1, on(str(k), '""'), 'a', h='center'); st(q, 2, on(name(j), '""'), 'b'); st(q, 3, None, 'c'); ws.merge_cells(f'B{q}:C{q}')
            st(q, 4, on(vals[0](j)), 'n', fmt=QTY if sell is None else CNT, h='right')
            for c, f in ((5, vals[1]), (6, vals[2]), (9, vals[3])):
                st(q, c, on(f'ROUND({f(j)},2)') if f else None, 'm', fmt=MON, h='right')
            st(q, 7, f'=ROUND(N(E{q})+N(F{q}),2)', 'mb', fmt=MON, h='right', bold=True); st(q, 8, f'=IF({J}${a - 1}=0,0,G{q}/{J}${a - 1})', 'p', fmt=RATE, h='right'); st(q, 10, None if bare else f'=ROUND(G{q}-N(I{q}),2)', 'mb'); st(q, 11, None if bare else f'=IF(G{q}=0,0,J{q}/G{q})', 'p')
            st(q, 12, on(e1(j), '""') if e1 else None, 'x', fmt=MON, h='right'); st(q, 13, on(e2(j), '""') if e2 else None, 'y', h='center')
        ws[f'{J}{a - 1}'].value = '=' + allin; dim(ws, f'D{a}:K{a + n - 1}', f'$B{a}'); hide(ws, J); r = a + n + 1
    S1 = lambda c, k, v: f'SUMIFS(修_{c},修_{k},{v},修_co,{who},{tm("修")})'; cnt = lambda k, v: f'COUNTIFS(修_{k},{v},修_co,{who},{tm("修")})'
    K = 'W'; m = N_DW + 1                                             # 客户：每个单位一行，藏在右边
    for i in range(1, m + 1):
        ws[f'{K}{60 + i}'].value = f'=IF({x}=0,"",IF({f"INDEX(单位表,{i})={Q3}{Q3}" if i < m else "FALSE"},"",IF({cnt("dx", i if i < m else 0)}=0,"",ROUND({S1("je", "dx", i if i < m else 0)},2)-{i}/10^6)))'
    kr = f'${K}$61:${K}${60 + m}'; hide(ws, K); big = lambda rg, k: f'=IF({k}>COUNT({rg}),0,MATCH(LARGE({rg},{k}),{rg},0))'; u = lambda j: f'IF({j}={m},0,{j})'
    block('="五、客户排名（前 15 名）"', 15, ['月底还欠\n我们', '类型'], 'U', m, [lambda j: cnt('dx', u(j)), lambda j: S1('g', 'dx', u(j)), lambda j: S1('p', 'dx', u(j)), lambda j: f'{S1("cc", "dx", u(j))}+{S1("zw", "dx", u(j))}'], lambda k: big(kr, k), lambda j: f'IF({j}={m},"（没登记的）",INDEX(单位表,MIN({N_DW},{j})))',
          lambda j: 'ROUND(' + '+'.join(f'IF(OR({x}={i},{x}={NC + 1}),INDEX(往_{i}收1,{j}),0)' for i in FR) + ',2)', lambda j: f'IF({j}={m},"",INDEX(单位类,MIN({N_DW},{j})))')
    p = lambda j: f'INDEX(修_cp,{j})'
    block('="六、车辆排名（前 15 台，花钱最多的）"', 15, ['平均每次', '客户'], 'U', 0, [lambda j: cnt('cp', p(j)), lambda j: S1('g', 'cp', p(j)), lambda j: S1('p', 'cp', p(j)), lambda j: f'{S1("cc", "cp", p(j))}+{S1("zw", "cp", p(j))}'], lambda k: f'=IF({k}>COUNTIF(修_cr,">0"),0,MATCH(LARGE(修_cr,{k}),修_cr,0))', p, lambda j: f'ROUND({S1("je", "cp", p(j))}/MAX(1,{cnt("cp", p(j))}),2)', lambda j: f'INDEX(修_kh,{j})')
    S2 = lambda c, j: f'SUMIFS(用_{c},用_nm,INDEX(用_nm,{j}),用_co,{who},{tm("用")})'
    block('="七、配件排名（前 20 样，卖得最多的）"', 20, ['平均售价', '平均进价'], 'U', 0, [lambda j: f'ROUND({S2("sl", j)},2)', None, lambda j: S2('je', j), lambda j: S2('cb', j)], lambda k: f'=IF({k}>COUNTIF(用_pm,">0"),0,MATCH(LARGE(用_pm,{k}),用_pm,0))', lambda j: f'INDEX(用_nm,{j})', lambda j: f'IF({S2("sl", j)}=0,0,ROUND({S2("je", j)}/{S2("sl", j)},2))', lambda j: f'IF({S2("sl", j)}=0,0,ROUND({S2("cb", j)}/{S2("sl", j)},2))', sell=None)
    K2 = 'Y'
    for i in range(1, N_YG + 1):
        g = f'{Q3}*、{Q3}&INDEX(员工表,{i})&{Q3}、*{Q3}'; ws[f'{K2}{60 + i}'].value = f'=IF({x}=0,"",IF(INDEX(员工表,{i})="","",IF(COUNTIFS(修_gz,{g},修_co,{who},{tm("修")})=0,"",ROUND(SUMIFS(修_rn,修_gz,{g},修_co,{who},{tm("修")}),2)-{i}/10^6)))'
    kr2 = f'${K2}$61:${K2}${60 + N_YG}'; hide(ws, K2); g = lambda j: f'{Q3}*、{Q3}&INDEX(员工表,{j})&{Q3}、*{Q3}'
    block('="八、师傅业绩（【维修单】左边填了施工人才有；两个人修的各算一半工时）"', 10, ['平均每台\n工时', '岗位'], 'U', 0, [lambda j: f'COUNTIFS(修_gz,{g(j)},修_co,{who},{tm("修")})', lambda j: f'SUMIFS(修_rn,修_gz,{g(j)},修_co,{who},{tm("修")})', None, None], lambda k: big(kr2, k), lambda j: f'INDEX(员工表,{j})', lambda j: f'ROUND(SUMIFS(修_rn,修_gz,{g(j)},修_co,{who},{tm("修")})/MAX(1,COUNTIFS(修_gz,{g(j)},修_co,{who},{tm("修")})),2)', lambda j: f'INDEX(员工岗位,{j})')
    ws.freeze_panes = 'B5'; bk.an = dict(src=z0, be=b0 + 2)
    return f'$A$1:$P${r - 1}'


def orders(bk):
    n = N_GD; ws = sheet(bk.wb, '工单毛利', '工单毛利 · 每一台车赚多少', '选公司、期间，也可以打车牌、客户、工单号的几个字来找。右边贴一个工单号，看这张单每样配件的进价是哪里来的。', [6, 12, 9, 23, 12, 18, 12, 12, 13, 12, 11, 13, 9.5, 17, 12, 13, 2.5] + [22, 9, 11, 11, 11, 15, 30], '7030A0', home=False); link(ws, 'P1', '首页', '← 首页', '1F3864').fill = LINK
    pick_co(ws); lab(ws, 'C3', '期间 →'); choose(ws, 'D3', '本月', PERIOD); lab(ws, 'E3', '找什么 →'); choose(ws, 'F3', None)
    x, lo, hi, cnt, kw = aux(ws, 'AB', [('公司', CO('$B$3')), ('从', '=IF($D$3="本年累计",年初,月初)'), ('到', '=月末'), ('几张', '=MAX(修_qn)'), ('找', '=UPPER(TRIM($F$3&""))')])
    for k, a in (('毛_公司', x), ('毛_起', lo), ('毛_止', hi), ('毛_字', kw)):
        bk.name(k, f'工单毛利!{a}')
    say(ws, 'G3', f'={NAME_(x)}&"　"&{SPAN("$D$3")}&"　共 "&{cnt}&" 张"&IF({cnt}>{n},"　※ 只列前 {n} 张（合计是全部的），请改看本月或打几个字找","")')
    for i, h in enumerate(['序', '日期', '哪家', '工单号', '车牌', '客户', '工时收入', '配件收入', '收入合计', '配件成本', '外协、\n辅料', '毛利', '毛利率', '配件成本\n怎么来的', '其中估的', '还欠多少\n(没当场收的)'], 1):
        head(ws, (4, i), h, PURPLE)
    ws.row_dimensions[4].height = 32; lab(ws, 'A5', '合'); lab(ws, 'B5', '合计')
    for c in 'CDEFN':
        put(ws, f'{c}5', None, bg=SUB)
    for c, k in zip('GHIJKLOP', ('g', 'p', 'je', 'cc', 'zw', 'ml', 'gt', 'gs')):
        num(ws, f'{c}5', f'=ROUND(SUMIFS(修_{k},修_qf,1),2)' if k != 'gt' else '=ROUND(SUMIFS(修_ge,修_qf,1,修_fs,">=4"),2)', MON, True, SUB, CUR)
    num(ws, 'M5', '=IF(I5=0,0,L5/I5)', RATE, True, SUB, CUR); st = Stamp(ws); J = 'AE'; word = lambda v: 'CHOOSE(' + v + '+1,"",' + ','.join(f'"{w}"' for w in FS) + ')'
    for k in range(1, n + 1):
        r = 5 + k; j = f'${J}{r}'; ws[f'{J}{r}'].value = f'=IF({k}>{cnt},0,MATCH({k},修_qn,0))'; I = lambda c: f'INDEX(修_{c},{j})'; on = lambda f, z='""': f'=IF({j}=0,{z},{f})'
        for i, (f, fm, h) in enumerate([(str(k), '0', 'center'), (I('rq'), DAY, 'center'), (f'INDEX(公司表,{I("co")})', None, 'center'), (I('no'), None, 'left'), (I('cp'), None, 'center'), (I('kh'), None, 'left')], 1):
            st(r, i, on(f), i, fmt=fm, h=h)
        for i, c in zip(range(7, 13), ('g', 'p', 'je', 'cc', 'zw', 'ml')):
            st(r, i, on(I(c), '0'), 'm' + str(c in ('je', 'ml')), fmt=MON, h='right', bold=c in ('je', 'ml'))
        st(r, 13, f'=IF(N(I{r})=0,0,L{r}/I{r})', 'p', fmt=RATE, h='right'); st(r, 14, on(word(I('fs'))), 't', h='center'); st(r, 15, on(f'IF({I("fs")}>=4,{I("ge")},0)', '0'), 'mFalse'); st(r, 16, on(I('gs'), '0'), 'mFalse')
    dim(ws, f'G6:P{5 + n}', '$D6'); hide(ws, J); ws.freeze_panes = 'F6'; ws.print_title_rows = '3:4'; print_to(bk, ws, 'P', f'5+MAX(3,MIN({cnt},{n}))'); ws.conditional_formatting.add(f'L6:M{5 + n}', FormulaRule(formula=['$L6<0'], font=RED, fill=WARN))
    # 右边：一张维修单的配件
    lab(ws, 'R3', '工单号贴这里 →'); choose(ws, 'S3', None); ws.merge_cells('S3:U3'); [setattr(ws[f'{c}3'], 'border', BOX) for c in 'TU']; o, = aux(ws, 'AG', [('第几张', '=IF($S$3="",0,IFERROR(MATCH(TRIM($S$3&""),修_no,0),0))')]); say(ws, 'V3', f'=IF($S$3="","← 从左边复制一个工单号",IF({o}=0,"※ 没有这个工单号",INDEX(修_cp,MAX(1,{o}))&"　"&INDEX(修_kh,MAX(1,{o}))&"　"&INDEX(修_pn,MAX(1,{o}))&" 样配件"))')
    for i, h in enumerate(['配件（维修单上的叫法）', '数量', '售价合计', '进价', '成本', '进价哪里来', '用哪一笔采购的价'], 18):
        head(ws, (4, i), h, GOLD)
    for k in range(1, N_MX + 1):
        r = 5 + k - 1; a = f'(INDEX(修_pc,{o})-INDEX(修_pn,{o})+{k})'; on = lambda f, z='""': f'=IF({o}=0,{z},IF({k}>INDEX(修_pn,{o}),{z},{f}))'; U = lambda c: f'INDEX(用_{c},{a})'
        for i, (f, fm, h) in enumerate([(U('nm'), None, 'left'), (U('sl'), QTY, 'right'), (U('je'), MON, 'right'), (U('uj'), '#,##0.00##;[Red]-#,##0.00##;"-"', 'right'), (U('cb'), MON, 'right'), (f'CHOOSE({U("fs")},"采购明细","参考进价","按售价估的","辅料，已进费用")', None, 'center'), (f'IF({U("pr")}=0,"",INDEX(采_sh,MAX(1,{U("pr")}))&"　"&INDEX(采_nm,MAX(1,{U("pr")})))', None, 'left')], 18):
            st(r, i, on(f), 'z' + str(i), fmt=fm, h=h)


def parts(bk):
    ws = sheet(bk.wb, '配件核对', '配件核对 · 买了多少、单上用了多少、还有哪些没对上', '选公司。第二段列出来的叫法，复制到录入本【配件对照】左边，右边填进货单上的叫法，以后就自动带进价。', [12, 24] + [14] * 12, '806000')
    pick_co(ws); x, who, n1, n2 = aux(ws, 'Q', [('公司', CO('$B$3')), ('哪家', None), ('没进价几样', '=COUNT(用_uw)'), ('买过几样', '=COUNTIF(采_bw,">0")')]); ws[who.replace('$', '')].value = WHO(x); bk.name('核_家', f'配件核对!{who}'); say(ws, 'C3', f'={NAME_(x)}&"　"&{UNIT}')
    bar(ws, 4, 'A', 'N', '="一、"&年度&"年每个月：买的跟维修单上用的对一对"', GOLD)
    for i, h in enumerate(['月份', '怎么算利润表的配件成本', '月初剩', '买配件', '进利润表的\n配件成本', '月底剩', '维修单算出来\n的成本', '买的比单上\n多出来', '多出来\n今年累计', '其中估的', '估的占\n几成', '辅料、工具', '外协、运费', '伙食'], 1):
        head(ws, (5, i), h, GOLD)
    ws.row_dimensions[5].height = 32; two = lambda f: f'IF({x}=1,{f(1)},IF({x}=2,{f(2)},{f(1)}+{f(2)}))'
    for m in range(1, 13):
        r = 5 + m; on = lambda f, z='0': f'=IF(OR({x}=0,{m}>看月),{z},{f})'; M = lambda k: on(f'ROUND({two(lambda i: f"SUMIFS(月_{k}{i},月_ym,年零+{m})")},2)'); put(ws, f'A{r}', f'{m}月', h='center'); ml = lambda i: f'IF(SUMIFS(月_q{i},月_ym,年零+{m})>0,"按盘点（填了月底剩余）",IF(INDEX(公司成法,{i})=2,"{CBF[1]}","{CBF[0]}"))'
        put(ws, f'B{r}', on(f'IF({x}>{NC},"两家各算各的",IF({x}=1,{ml(1)},{ml(2)}))', '""'), h='center')
        for c, k in zip('CDEFG', 'bmceu'):
            num(ws, f'{c}{r}', M(k), bold=c in 'EG')
        num(ws, f'H{r}', f'=ROUND(D{r}-G{r},2)', bold=True); num(ws, f'I{r}', f'=IF({m}>看月,0,ROUND(SUM(H$6:H{r}),2))'); num(ws, f'J{r}', on(f'ROUND(SUMIFS(修_ge,修_co,{who},修_fs,">=4",{AT("修", m)}),2)')); num(ws, f'K{r}', f'=IF(G{r}=0,0,J{r}/G{r})', RATE)
        for c, q in (('L', (2, 3)), ('M', (4,)), ('N', (5,))):
            num(ws, f'{c}{r}', on('ROUND(' + '+'.join(f'SUMIFS(采_je,采_lx,{z},采_co,{who},{AT("采", m)})' for z in q) + ',2)'))
    lab(ws, 'A18', '本年累计'); put(ws, 'B18', None, bg=SUB); num(ws, 'C18', '=C6', MON, True, SUB, CUR); total(ws, 18, 'DEGHJLMN', 6, 17); num(ws, 'F18', f'=IF({x}=0,0,INDEX(F6:F17,看月))', MON, True, SUB, CUR); num(ws, 'I18', '=H18', MON, True, SUB, CUR); num(ws, 'K18', '=IF(G18=0,0,J18/G18)', RATE, True, SUB, CUR)
    say(ws, 'A19', '=IF(G18=0,"",IF(H18>G18*0.3,"△ 今年买的比维修单上用的多 "&FIXED(H18,2)&" 元：有的单没导出来、有的配件还在库房，或者维修单漏写了配件",IF(H18<-G18*0.1,"△ 维修单上用的比买的多 "&FIXED(-H18,2)&" 元：采购可能漏贴了，或者用的是以前剩的","✔ 买的跟维修单上用的差不多")))')
    bar(ws, 21, 'A', 'H', f'="二、查不到进价、先按售价估的配件（两家所有月份，共 "&{n1}&" 样）：金额大的先对"', GOLD)
    for i, h in enumerate(['序', '维修单上的叫法（整格复制）', '用了几次', '一共几个', '卖了多少钱', '估的成本', '进货单里像的名称（自动找的，要自己看对不对）', None], 1):
        head(ws, (22, i), h, GOLD)
    ws.merge_cells('G22:H22'); ws.row_dimensions[22].height = 32; st = Stamp(ws); n = N_WP_; J, J2 = 'T', 'U'; a = 23
    for k in range(1, n + 1):
        r = a + k - 1; j = f'${J}{r}'; ws[f'{J}{r}'].value = f'=IF({k}>{n1},0,MATCH(LARGE(用_uw,{k}),用_uw,0))'; on = lambda f, z='""': f'=IF({j}=0,{z},{f})'; nm = f'INDEX(用_nm,{j})'; S_ = lambda c: f'SUMIFS(用_{c},用_nm,{nm},用_fs,3)'
        st(r, 1, on(str(k)), 'a', h='center'); st(r, 2, on(nm), 'b'); st(r, 3, on(f'COUNTIFS(用_nm,{nm},用_fs,3)', '0'), 'n', fmt=CNT, h='right'); st(r, 4, on(S_('sl'), '0'), 'q', fmt=QTY, h='right'); st(r, 5, on(f'ROUND({S_("je")},2)', '0'), 'm', fmt=MON, h='right'); st(r, 6, on(f'ROUND({S_("cb")},2)', '0'), 'm'); st(r, 7, on(f'IFERROR(INDEX(采_nm,MATCH("*"&{nm}&"*",采_nx,0)),IF(LEN({nm})>2,IFERROR(INDEX(采_nm,MATCH("*"&RIGHT({nm},2)&"*",采_nx,0)),""),""))'), 'g'); st(r, 8, None, 'h'); ws.merge_cells(f'G{r}:H{r}')
    dim(ws, f'C{a}:F{a + n - 1}', f'$B{a}'); r = a + n + 1; n = N_BY; b0 = r
    bar(ws, r, 'A', 'L', f'="三、今年买过的配件，单上用了多少（"&{NAME_(x)}&"，买得多的在前面，共 "&{n2}&" 样）"', GOLD)
    for i, h in enumerate(['序', '进货单上的叫法', '今年买\n几个', '今年买\n多少钱', '维修单上\n用几个', '单上的\n售价', '单上算的\n成本', '买的比单上\n多几个', '多出来的\n大概值', '平均进价', '看一眼', None], 1):
        head(ws, (r + 1, i), h, GOLD)
    ws.merge_cells(f'K{r + 1}:L{r + 1}'); ws.row_dimensions[r + 1].height = 32; a = r + 2; yr = lambda p: f'{p}_co,{who},{p}_ym,">"&年零,{p}_ym,"<="&看年月'
    for k in range(1, n + 1):
        r = a + k - 1; j = f'${J2}{r}'; ws[f'{J2}{r}'].value = f'=IF({k}>{n2},0,MATCH(LARGE(采_bw,{k}),采_bw,0))'; on = lambda f, z='0': f'=IF({j}=0,{z},{f})'; d = f'INDEX(采_id,{j})'
        st(r, 1, on(str(k), '""'), 'a', h='center'); st(r, 2, on(f'INDEX(采_nm,{j})', '""'), 'b'); st(r, 3, on(f'ROUND(SUMIFS(采_sl,采_id,{d},{yr("采")}),2)'), 'q', fmt=QTY, h='right'); st(r, 4, on(f'ROUND(SUMIFS(采_je,采_id,{d},{yr("采")}),2)'), 'm', fmt=MON, h='right'); st(r, 5, on(f'ROUND(SUMIFS(用_sq,用_id,{d},{yr("用")}),2)'), 'q'); st(r, 6, on(f'ROUND(SUMIFS(用_je,用_id,{d},{yr("用")}),2)'), 'm'); st(r, 7, on(f'ROUND(SUMIFS(用_cb,用_id,{d},{yr("用")}),2)'), 'm')
        st(r, 8, f'=ROUND(C{r}-E{r},2)', 'q'); st(r, 10, f'=IF(C{r}=0,0,ROUND(D{r}/C{r},2))', 'm'); st(r, 9, f'=ROUND(H{r}*J{r},2)', 'mb', fmt=MON, h='right', bold=True); st(r, 11, on(f'IF(E{r}=0,"△ 维修单上没看到",IF(H{r}<-0.004,"△ 用的比买的多",""))', '""'), 't'); st(r, 12, None, 'h'); ws.merge_cells(f'K{r}:L{r}')
    dim(ws, f'C{a}:J{a + n - 1}', f'$B{a}'); marks(ws, f'K{a}:K{a + n - 1}'); hide(ws, J, J2); ws.freeze_panes = 'C6'; bk.pt = dict(un=23, by=b0 + 2); jump(ws, 'H3', '第二段：没进价的 ↓', 'A21'); jump(ws, 'K3', '第三段：买的跟用的 ↓', f'A{b0}'); ws.merge_cells('H3:I3'); ws.merge_cells('K3:L3'); print_to(bk, ws, 'N', f'22+MAX(3,MIN({n1},{N_WP_}))'); return None


def dues(bk):
    """两家之间：代收、代付、共用分摊。全部写成「第二家欠第一家」是正数"""
    ws = sheet(bk.wb, '代收代付', '代收代付 · 两家之间谁欠谁', '钱进了哪家的账户、业务是哪家的，不一样就是代收代付；共用的费用先由付钱的那家记着，月底按比例分。这里的数不算收入，也不算费用。', [12, 14, 24, 30, 20, 13, 13, 15, 15, 15], '7030A0'); n1, n2 = 'INDEX(公司表,1)', 'INDEX(公司表,2)'
    say(ws, 'A3', f'={UNIT}&"　正数＝「"&{n2}&"」欠「"&{n1}&"」，负数＝反过来"'); bar(ws, 4, 'A', 'J', '="一、"&年度&"年每个月"', PURPLE)
    for i, h in enumerate(['月份', '月初欠', f'={n2}&"代收了"&{n1}&"的钱"', f'={n1}&"替"&{n2}&"付的"', f'="减："&{n1}&"代收了"&{n2}&"的钱"', f'="减："&{n2}&"替"&CHAR(10)&{n1}&"付的"', '两家之间\n转账', f'="共用费用"&CHAR(10)&{n1}&"多付的"', '月底欠', None], 1):
        head(ws, (5, i), h, PURPLE)
    ws.row_dimensions[5].height = 46; K = lambda p, am, key, cd: f'SUMIFS({p}_{am},{p}_pk,{key},{cd(p)})'
    for m in range(1, 13):
        r = 5 + m; cd = lambda p: AT(p, m); on = lambda f: f'=IF({m}>看月,0,ROUND({f},2))'; put(ws, f'A{r}', f'{m}月', h='center')
        cash = lambda key, c: f'SUMIFS(资_{c},资_pk,{key},资_dc,0,{cd("资")})'
        num(ws, f'B{r}', f'={bk.peer_at(1, 2, 0)}' if m == 1 else f'=IF({m}>看月,0,I{r - 1})'); num(ws, f'C{r}', on(f'{K("修", "ss", 21, cd)}+{cash(21, "sr")}')); num(ws, f'D{r}', on(f'{K("采", "je", 12, cd)}+{K("费", "je", 12, cd)}+{cash(12, "zo")}')); num(ws, f'E{r}', on(f'-({K("修", "ss", 12, cd)}+{cash(12, "sr")})')); num(ws, f'F{r}', on(f'-({K("采", "je", 21, cd)}+{K("费", "je", 21, cd)}+{cash(21, "zo")})'))
        num(ws, f'G{r}', on(f'SUMIFS(资_fj,资_pk,12,资_dc,">0",{cd("资")})-SUMIFS(资_fj,资_pk,21,资_dc,">0",{cd("资")})')); num(ws, f'H{r}', on(f'SUMIFS(采_je,采_gy,1,{cd("采")})+SUMIFS(费_je,费_gy,1,{cd("费")})+SUMIFS(薪_je,薪_gy,1,{cd("薪")})+SUMIFS(资_fj,资_gy,1,{cd("资")})-SUMIFS(月_h1,{cd("月")})')); num(ws, f'I{r}', f'=IF({m}>看月,0,ROUND(SUM(B{r}:H{r}),2))', bold=True); put(ws, f'J{r}', None)
    lab(ws, 'A18', '本年合计'); num(ws, 'B18', '=B6', MON, True, SUB, CUR); total(ws, 18, 'CDEFGH', 6, 17); num(ws, 'I18', '=INDEX(I6:I17,看月)', MON, True, SUB, CUR); put(ws, 'J18', None, bg=SUB)
    say(ws, 'A19', f'=IF(ABS(I18-{bk.peer_at(1, 2, 1)})<0.01,"✔ 跟资产负债表的「{INNER[0]}」一样","※ 跟资产负债表差 "&FIXED(I18-{bk.peer_at(1, 2, 1)},2))&IF(ABS(I18)<0.005,"　两家之间已经结清","　要结清："&IF(I18>0,{n2}&"转给"&{n1},{n1}&"转给"&{n2})&" "&FIXED(ABS(I18),2)&" 元，在【资金流水】录一笔内部转账")', color='30561E')
    bar(ws, 21, 'A', 'J', '="二、共用的费用怎么分（"&年度&"年）"', PURPLE)
    for i, h in enumerate(['月份', '共用合计', '怎么分', f'={n1}&"分几成"', f'={n1}&"分到"', f'={n2}&CHAR(10)&"分到"', None, f'={n1}&CHAR(10)&"付的、欠的"', f'={n2}&CHAR(10)&"付的、欠的"', None], 1):
        head(ws, (22, i), h, PURPLE)
    ws.row_dimensions[22].height = 32
    for m in range(1, 13):
        r = 22 + m; on = lambda f, z='0': f'=IF({m}>看月,{z},{f})'; put(ws, f'A{r}', f'{m}月', h='center'); cd = lambda p: AT(p, m); num(ws, f'B{r}', on(f'ROUND(SUMIFS(月_hz,{cd("月")}),2)'), bold=True); put(ws, f'C{r}', on(f'IF(B{r}=0,"",参_分法)', '""'), h='center'); num(ws, f'D{r}', on(f'IF(B{r}=0,0,SUMIFS(月_bl,{cd("月")}))'), '0.00%;-0.00%;"-"'); num(ws, f'E{r}', on(f'ROUND(SUMIFS(月_h1,{cd("月")}),2)')); num(ws, f'F{r}', f'=ROUND(B{r}-E{r},2)'); put(ws, f'G{r}', None); put(ws, f'J{r}', None)
        for c, i in (('H', 1), ('I', 2)):
            num(ws, f'{c}{r}', on(f'ROUND(SUMIFS(采_je,采_gy,{i},{cd("采")})+SUMIFS(费_je,费_gy,{i},{cd("费")})+SUMIFS(薪_je,薪_gy,{i},{cd("薪")})+SUMIFS(资_fj,资_gy,{i},{cd("资")}),2)'))
    lab(ws, 'A35', '本年合计'); total(ws, 35, 'BEFHI', 23, 34); [put(ws, f'{c}35', None, bg=SUB) for c in 'CGJ']; num(ws, 'D35', '=IF(B35=0,0,E35/B35)', '0.00%;-0.00%;"-"', True, SUB, CUR)
    n = N_DD; srcs = [f'{p}_dk' for p in '修采费资']; r = 37; bar(ws, r, 'A', 'J', '三、一笔一笔看（不含共用的）', PURPLE); lab(ws, 'A38', '期间 →'); choose(ws, 'B38', '本年累计', PERIOD); lo, hi, cnt = aux(ws, 'M', [('从', '=IF($B$38="本年累计",年初,月初)'), ('到', '=月末'), ('几笔', '=' + '+'.join(f'COUNTIF({q},">0")' for q in srcs))]); bk.name('代_起', f'代收代付!{lo}'); bk.name('代_止', f'代收代付!{hi}'); say(ws, 'C38', f'={SPAN("$B$38")}&"　共 "&{cnt}&" 笔"&IF({cnt}>{n},"　※ 只列前 {n} 笔，请改看本月","")')
    for i, h in enumerate(['序', '日期', '哪里来的', '摘要', '对方', '钱在哪家', '业务是哪家', '代收', '代付、转账', f'="使"&{n2}&CHAR(10)&"多欠"&{n1}'], 1):
        head(ws, (39, i), h, PURPLE)
    ws.row_dimensions[39].height = 32; a = 40; Z, T, J = merged(ws, n, a, srcs, 'P', cnt, rows=36); st = Stamp(ws)
    for k in range(1, n + 1):
        r = a + k - 1; q, t, j = f'${Z}{r}', f'${T}{r}', f'${J}{r}'; I = lambda p, c: f'INDEX({p}_{c},{j})'; pick = lambda *f: f'=IF({q}=0,"",' + ''.join(f'IF({t}={d},{y},' if d < len(f) else y for d, y in enumerate(f, 1)) + ')' * len(f); un = lambda p: f'IF({I(p, "dx")}=0,"",INDEX(单位表,MAX(1,{I(p, "dx")})))'; pk = pick(*[I(p, 'pk') for p in '修采费资'])[len(f'=IF({q}=0,"",'):-1]
        fs = [(f'=IF({q}=0,"",{k})', '0', 'center'), (f'=IF({q}=0,"",INT({q}/10^6))', DAY, 'center'), (pick('"维修单，当场收的"', '"采购明细"', '"费用登记"', f'IF({I("资", "dc")}>0,"两家之间转账",IF({I("资", "lb")}=0,"资金流水",INDEX(类别表,MAX(1,{I("资", "lb")}))))'), None, 'left'), (pick(f'{I("修", "no")}&" "&{I("修", "cp")}', I('采', 'nm'), I('费', 'zy'), I('资', 'zy')), None, 'left'), (pick(I('修', 'kh'), I('采', 'sh'), un('费'), I('资', 'dw')), None, 'left'), (f'=IF({q}=0,"",INDEX(公司表,INT({pk}/10)))', None, 'center'), (f'=IF({q}=0,"",INDEX(公司表,MOD({pk},10)))', None, 'center'),
              (pick(I('修', 'ss'), '0', '0', f'IF({I("资", "dc")}>0,0,{I("资", "sr")})'), MON, 'right'), (pick('0', I('采', 'je'), I('费', 'je'), f'IF({I("资", "dc")}>0,ABS({I("资", "je")}),{I("资", "zo")})'), MON, 'right'), (f'=IF({q}=0,"",IF(INT({pk}/10)=1,1,-1)*' + pick(f'-{I("修", "ss")}', I('采', 'je'), I('费', 'je'), f'-{I("资", "je")}')[len(f'=IF({q}=0,"",'):], MON, 'right')]
        for i, (f, fm, h) in enumerate(fs, 1):
            st(r, i, f, i, fmt=fm, h=h)
    ws.freeze_panes = 'B6'
    print_to(bk, ws, 'J', f'{a - 1}+MAX(3,MIN({cnt},{n}))'); return None


def expense(bk):
    """每一种成本、费用 × 12 个月。选一家：自己的＋分到的共用＝利润表"""
    ws = sheet(bk.wb, '费用明细', '费用明细 · 每一样钱花了多少', '选哪家，或只看共用的。选一家时，自己的＋分到的共用费用，就等于利润表的成本、费用。', [32, 15] + [13] * 12, '806000'); W = 'N'
    lab(ws, 'A3', '看哪家 →'); choose(ws, 'B3', '=INDEX(归属全,4)', '归属全'); x, who, n_ = aux(ws, 'Q', [('哪家', '=IF($B$3="",0,IFERROR(MATCH($B$3,归属全,0),0))'), ('条件', None), ('几种', f'=MAX($T$5:$T${4 + N_LB})')]); ws[who.replace('$', '')].value = f'=IF({x}=4,">0",{x})'; say(ws, 'C3', f'=IF({x}=0,"※ 没选对",$B$3)&"　"&{UNIT}')
    for i in range(1, N_LB + 1):                                             # 算成本、费用的类别，第几种
        ws[f'T{4 + i}'].value = f'=IF(INDEX(类别表,{i})="",0,IF({isc(f"INDEX(类别码,{i})")}=1,MAX(N(T{3 + i}),0)+1,0))' if i == 1 else f'=IF(INDEX(类别表,{i})="",0,IF({isc(f"INDEX(类别码,{i})")}=1,MAX($T$5:T{3 + i})+1,0))'
    for i, h in enumerate(['项目', '本年累计'] + [f'{m}月' for m in range(1, 13)], 1):
        head(ws, (4, i), h, GOLD)
    a = 9; r = a; st = Stamp(ws); M12 = [CL(i) for i in range(2, 15)]
    def row(t, f, key='n'):
        nonlocal r
        st(r, 1, t, 'a' + key); st(r, 2, f'=ROUND(SUM(C{r}:{W}{r}),2)', 'b' + key, fmt=MON, h='right', bold=True, bg=SUB)
        for m in range(1, 13):
            st(r, 2 + m, f'=IF(OR({x}=0,{m}>看月),0,ROUND({f(m)},2))', 'm' + key, fmt=MON, h='right')
        r += 1
    only = lambda i, f: f'IF(OR({x}={i},{x}=4),{f},0)'; S_ = lambda p, am, m, ex: f'SUMIFS({p}_{am},{p}_co,{who},{ex},{AT(p, m)})'; YM = lambda m: f'月_ym,年零+{m}'
    row('配件成本', lambda m: '+'.join(only(i, f'SUMIFS(月_c{i},{YM(m)})') for i in FR))
    for t, z in (('辅料（采购明细里的）', 2), ('工具（采购明细里的）', 3), ('外协、运费（采购明细里的）', 4), ('伙食（采购明细里的）', 5)):
        row(t, lambda m: S_('采', 'je', m, f'采_lx,{z}'))
    row('工资、单位社保（工资表）', lambda m: f'SUMIFS(薪_je,薪_co,{who},{AT("薪", m)})')
    row('设备折旧、装修摊销（固定资产）', lambda m: f'SUMIFS(固_d{m},固_co,{who})-SUMIFS(固_d{m - 1},固_co,{who})')
    row('卖掉、报废资产的损失', lambda m: f'SUMIFS(固_yv,固_co,{who},固_zp,年零+{m})-SUMIFS(固_zc,固_co,{who},固_zp,年零+{m})')
    row('其他分录', lambda m: f'SUMIFS(分_cj,分_co,{who},{AT("分", m)})'); row('没登记、选错的（算直接成本）', lambda m: S_('费', 'je', m, '费_l2,0'))
    for k in range(1, N_LB + 1):
        ws[f'U{r}'].value = f'=IF({k}>{n_},0,MATCH({k},$T$5:$T${4 + N_LB},0))'; q = f'$U{r}'; row(f'=IF({q}=0,"",INDEX(类别表,{q}))', lambda m: f'IF({q}=0,0,{S_("费", "je", m, f"费_lb,{q}")}+{S_("资", "fj", m, f"资_lb,{q}")})')
    z = r - 1; hide(ws, 'T', 'U'); dim(ws, f'B{a}:{W}{z}', f'$A{a}')
    cost = [k for k in SHC if k not in INC]; own = lambda m: '+'.join(f'SUMIFS(月_a{k},{YM(m)})' for k in cost); every = lambda m: '+'.join(f'SUMIFS(月_t{k},{YM(m)})' for k in cost)
    lab(ws, 'A5', f'=IF({x}=3,"共用合计",IF({x}=4,"合计（等于利润表）","自己的合计"))'); total(ws, 5, M12, a, z); r = 6; row(f'=IF({x}<3,"加：分到的共用费用","")', lambda m: f'IF({x}=1,{own(m)},IF({x}=2,{every(m)}-({own(m)}),0))'); dim(ws, f'B6:{W}6', '$A6')
    lab(ws, 'A7', f'=IF({x}<3,"跟利润表一样的合计","")'); [num(ws, f'{c}7', f'=ROUND({c}5+{c}6,2)', MON, True, SUB, CUR) for c in M12]; dim(ws, f'B7:{W}7', '$A7')
    P = lambda i: '+'.join(gd(bk, i, k, 'T') for k in PROF); chk = f'IF({x}=1,{P(1)},IF({x}=2,{P(2)},{P(3)}))'; bk.ex_ok = '费用明细!$A$8'
    say(ws, 'A8', f'=IF(OR({x}=0,{x}=3),"共用的怎么分，看【代收代付】",IF(ABS(B7-({chk}))<0.01,"✔ 等于利润表的成本、费用、税金、营业外支出加起来","※ 跟利润表差 "&FIXED(B7-({chk}),2)))', color='30561E'); ws.freeze_panes = 'C9'; ws.print_title_rows = '3:4'
    return f'$A$1:${W}${z}'


def invoices(bk):
    """应开＝维修收入（含税）；应收票＝买配件、费用、设备"""
    n = N_DW + 1; B0 = 22; ws = sheet(bk.wb, '发票跟进', '发票跟进 · 该开的开了没、该收的收了没', '发票贴在录入本【销项发票】【进项发票】。应开＝修车收入（含税），已开＝贴进来的发票。散户很多不要票，可以不管。只用来跟进，不进总账。', [6, 30] + [15] * 9, '30561E')
    lab(ws, 'A3', '公司'); choose(ws, 'B3', first_co(NC + 1), '公司全'); lab(ws, 'C3', '看哪边 →'); choose(ws, 'D3', '开给客户的', '"开给客户的,供应商给我们的"'); ws.merge_cells('D3:E3'); ws['E3'].border = BOX; R0, RZ = B0 + 1, B0 + n
    x, who, s, cnt = aux(ws, 'N', [('公司', CO('$B$3')), ('哪家', None), ('边', '=IF($D$3="供应商给我们的",2,1)'), ('几个', f'=COUNT($W${R0}:$W${RZ})')]); ws[who.replace('$', '')].value = WHO(x); say(ws, 'F3', f'={NAME_(x)}&"　"&{UNIT}')
    INV = {1: [('修', 'je', 'co')], 2: [('采', 'je', 'zc'), ('费', 'je', 'zc'), ('固', 'hj', 'co')]}; r = 4; bar(ws, r, 'A', 'K', f'="一、"&年度&"年每个月的发票："&{NAME_(x)}&"（税额只是参考，缴多少以税务机关为准）"', GREEN)
    for i, h in enumerate(['月份', None, '开出去\n不含税金额', '开出去\n税额', '开出去\n价税合计', '收进来\n不含税金额', '收进来\n税额', '收进来\n价税合计', '税额相减\n(开－收)', '应开\n(修车收入)', '应收票\n(买的、花的)'], 1):
        head(ws, (r + 1, i), h, GREEN)
    ws.merge_cells(f'A{r + 1}:B{r + 1}'); ws.row_dimensions[r + 1].height = 32; m0 = r + 2; al_ = lambda p, am, c, cd: f'SUMIFS({p}_{am},{p}_{c},{who},{cd(p)})'
    for m in range(1, 13):
        q = r + 1 + m; put(ws, f'A{q}', f'{m}月', h='center'); ws.merge_cells(f'A{q}:B{q}'); ws[f'B{q}'].border = BOX; on = lambda f: f'=IF(OR({x}=0,{m}>看月),0,ROUND({f},2))'; cd = lambda p: AT(p, m)
        for c, p in (('E', '销'), ('H', '票')):
            d = CL(CI(c) - 1); num(ws, f'{c}{q}', on(al_(p, 'je', 'co', cd)), bold=True); num(ws, f'{d}{q}', on(al_(p, 'se', 'co', cd))); num(ws, f'{CL(CI(c) - 2)}{q}', f'=ROUND({c}{q}-{d}{q},2)')
        num(ws, f'I{q}', f'=ROUND(D{q}-G{q},2)', bold=True); num(ws, f'J{q}', on('+'.join(al_(p, am, c, cd) for p, am, c in INV[1]))); num(ws, f'K{q}', on('+'.join(al_(p, am, c, cd) for p, am, c in INV[2])))
    q = r + 14; lab(ws, f'A{q}', '本年合计'); ws.merge_cells(f'A{q}:B{q}'); total(ws, q, 'CDEFGHIJK', m0, q - 1); bar(ws, B0 - 2, 'A', 'H', f'="二、"&IF({s}=1,"每个客户：该开多少、开了多少（正数＝还没开给他）","每个供应商：该收多少、收了多少（正数＝他还没给我们）")', GREEN)
    for i, h in enumerate(['序', '单位', f'=IF({s}=1,"年初没开","年初没收")', f'=IF({s}=1,"本年应开","本年应收")', f'=IF({s}=1,"本年已开","本年已收")', f'=IF({s}=1,"还没开票","还没收票")', f'=IF({s}=1,"本月应开","本月应收")', f'=IF({s}=1,"本月已开","本月已收")'], 1):
        head(ws, (B0 - 1, i), h, GREEN)
    ws.row_dimensions[B0 - 1].height = 24; lab(ws, f'A{B0}', '合'); lab(ws, f'B{B0}', '合计'); total(ws, B0, 'CDEFGH', R0, RZ); st = Stamp(ws)
    due = lambda e, u, cd: '+'.join(f'SUMIFS({p}_{am},{p}_dx,{u},{p}_{c},{who},{cd(p)})' for p, am, c in INV[e]); got = lambda e, u, cd: f'SUMIFS({"销票"[e - 1]}_je,{"销票"[e - 1]}_dx,{u},{"销票"[e - 1]}_co,{who},{cd("销票"[e - 1])})'; two = lambda f: f'IF({s}=1,{f(1)},{f(2)})'
    bf = lambda p: f'{p}_ym,">0",{p}_ym,"<"&年零'; yr = lambda p: IN_(p, '(年零+1)'); mo = lambda p: f'{p}_ym,看年月'; V = dict(zip(('初', '应', '开', '月应', '月开'), 'RSTUV'))
    for i in range(1, n + 1):
        r = B0 + i; u = i if i < n else 0; opn = lambda e: '+'.join(f'IF(OR({x}={j},{x}={NC + 1}),SUMIFS(期_{QW[e - 1]},期_dx,{u},期_co,{j}),0)' for j in FR) if u else '0'
        F = dict(初=two(lambda e: f'{opn(e)}+{due(e, u, bf)}-{got(e, u, bf)}'), 应=two(lambda e: due(e, u, yr)), 开=two(lambda e: got(e, u, yr)), 月应=two(lambda e: due(e, u, mo)), 月开=two(lambda e: got(e, u, mo))); gate = f'INDEX(单位表,{i})=""' if u else 'FALSE'
        for k, f in F.items():
            ws[f'{V[k]}{r}'].value = f'=IF(OR({x}=0,{gate}),0,ROUND({f},2))'
        ws[f'W{r}'].value = f'=IF(AND(R{r}=0,S{r}=0,T{r}=0),"",{f"ABS(R{r}+S{r}-T{r})" if u else "-1"}-{i}/10^6)'; ws[f'X{r}'].value = f'=IF({i}>{cnt},0,MATCH(LARGE($W${R0}:$W${RZ},{i}),$W${R0}:$W${RZ},0))'
        j = f'$X{r}'; st(r, 1, f'=IF({j}=0,"",{i})', 'a', h='center'); st(r, 2, f'=IF({j}=0,"",IF({j}={n},"（单位没登记）",INDEX(单位表,MIN({N_DW},{j}))))', 'b')
        for c, k in (('C', '初'), ('D', '应'), ('E', '开'), ('G', '月应'), ('H', '月开')):
            st(r, CI(c), f'=IF({j}=0,0,INDEX(${V[k]}${R0}:${V[k]}${RZ},{j}))', 'm', fmt=MON, h='right')
        st(r, 6, f'=ROUND(C{r}+D{r}-E{r},2)', 'mb', fmt=MON, h='right', bold=True)
    hide(ws, *V.values(), 'W', 'X'); dim(ws, f'C{R0}:H{RZ}', f'$B{R0}'); ws.freeze_panes = 'A4'; bk.fpm, bk.fpl = m0, R0; print_to(bk, ws, 'K', f'{B0}+MAX(3,{cnt})')
    return None


def statement(bk):
    n = N_DZ; ws = sheet(bk.wb, '对账单', None, '选我方公司、对方单位、应收或应付、起止日期（日期不填＝今年 1 月 1 日到选的月底）。可以直接打印给对方盖章。物流公司每个月对账就用这张。', [6, 12, 34, 16, 11, 12, 15, 15, 16, 20], '30561E')
    ws['A1'].value = '=IF($H$3="应付","应付账款对账单","应收账款对账单")'
    for a, t in (('A3', '我方'), ('D3', '对方'), ('G3', '应收/应付'), ('I3', '从'), ('I4', '到')):
        lab(ws, a, t)
    choose(ws, 'B3', first_co(), '选公司'); ws.merge_cells('B3:C3'); ws['C3'].border = BOX; choose(ws, 'E3', None, '选单位', show=False); ws.merge_cells('E3:F3'); ws['F3'].border = BOX; choose(ws, 'H3', '应收', '"应收,应付"'); choose(ws, 'J3', None, None, DAYIN); choose(ws, 'J4', None, None, DAYIN)
    P_S = '修采费资固分'; srcs = [f'{p}_dz' for p in P_S]
    co, dx, s, lo, hi, key, cnt, op = aux(ws, 'M', [('公司', CO('$B$3')), ('单位', '=IF($E$3="",0,IFERROR(MATCH($E$3,单位表,0),0))'), ('边', '=IF($H$3="应付",2,1)'), ('从', '=MAX(启用日,IF(N($J$3)>0,$J$3,年初))'), ('到', '=IF(N($J$4)>0,$J$4,月末)'), ('键', None), ('几笔', '=' + '+'.join(f'COUNTIF({q},">0")' for q in srcs)), ('期初', None)])
    ws[key.replace('$', '')].value = f'=IF(OR({co}=0,{co}>{NC},{dx}=0),-1,{PKEY(s, co, dx)})'; bf = lambda p: f'{p}_ym,">0",{p}_rq,"<"&{lo}'
    side = lambda d: f'SUMIF(期_{"ks" if d == 1 else "kf"},{key},期_{"应收" if d == 1 else "应付"})' + ''.join(f'{"+" if g > 0 else "-"}SUMIFS({p}_{am},{p}_{k},{key},{bf(p)})' for p, k, am, g, _ in bk.pty[d])
    ws[op.replace('$', '')].value = f'=IF({key}<0,0,ROUND(IF({s}=1,{side(1)},{side(2)}),2))'
    for k, a in (('对_键', key), ('对_起', lo), ('对_止', hi)):
        bk.name(k, f'对账单!{a}')
    say(ws, 'A4', f'=IF(OR({co}=0,{co}>{NC}),"※ 没选对公司",IF($E$3="","← 先选对方单位（可以直接打名字）",IF({dx}=0,"※ 对方没登记在【基础资料】","我方："&INDEX(公司全称,{co})&"　对方："&$E$3&"　共 "&{cnt}&" 笔"&IF({cnt}>{n},"　※ 只列前 {n} 笔（合计是全部的），要看后面的请缩短日期",""))))')
    for i, h in enumerate(['序', '日期', '摘要', '车牌', '数量', '单价', None, None, '余额', '备注（工单号）'], 1):
        head(ws, (5, i), h, GREEN)
    head(ws, 'G5', f'=IF({s}=1,"应收增加","应付增加")', GREEN); head(ws, 'H5', f'=IF({s}=1,"收款","付款")', GREEN)
    put(ws, 'A6', None, bg=SUB); put(ws, 'B6', f'={lo}', DAY, 'center', bg=SUB); put(ws, 'C6', '期初余额', bold=True, bg=SUB); put(ws, 'D6', None, bg=SUB); put(ws, 'E6', '右边两格是合计 →', size=9, color='8B5E00', bg=SUB); put(ws, 'F6', None, bg=SUB); put(ws, 'J6', None, bg=SUB)
    on = lambda p, am: f'SUMIF({p}_dz,">0",{p}_{am})'; fen = lambda a, b: f'SUMIFS(分_je,分_dz,">0",分_{a},{key})+SUMIFS(分_je,分_dz,">0",分_{b},{key})'      # 合计从取数表加，不看列出来几笔
    num(ws, 'G6', '=ROUND(' + '+'.join(on(p, am) for p, am in (('修', 'gs'), ('采', 'je'), ('费', 'je'), ('固', 'hj'))) + f'+{fen("sj", "ad")},2)', MON, True, SUB, CUR); num(ws, 'H6', f'=ROUND(IF({s}=1,1,-1)*{on("资", "je")}+{fen("sd", "aj")},2)', MON, True, SUB, CUR); num(ws, 'I6', f'={op}', BAL, True, SUB); Z, T, J = merged(ws, n, 7, srcs, 'P', cnt); st = Stamp(ws)
    for k in range(1, n + 1):
        r = 6 + k; q, t, j = f'${Z}{r}', f'${T}{r}', f'${J}{r}'; I = lambda p, c: f'INDEX({p}_{c},{j})'
        pick = lambda *f: f'=IF({q}=0,"",' + ''.join(f'IF({t}={d},{y},' if d < len(f) else y for d, y in enumerate(f, 1)) + ')' * len(f); fl = lambda a, b: f'IF({I("分", a)}={key},{I("分", "je")},0)+IF({I("分", b)}={key},{I("分", "je")},0)'; no = '""'
        fs = [(f'=IF({q}=0,"",{k})', '0', 'center'), (f'=IF({q}=0,"",INT({q}/10^6))', DAY, 'center'), (pick(f'"修车　工时 "&FIXED({I("修", "g")},2)&"　配件 "&FIXED({I("修", "p")},2)', I('采', 'nm'), f'IF({I("费", "lb")}=0,"费用",INDEX(类别表,MAX(1,{I("费", "lb")})))&" "&{I("费", "zy")}', I('资', 'zy'), f'"买设备 "&{I("固", "mc")}', I('分', 'zy')), None, 'left'),
              (pick(I('修', 'cp'), I('采', 'gc'), no, no, no, no), None, 'center'), (pick(no, I('采', 'sl'), no, no, no, no), QTY, 'right'), (pick(no, I('采', 'dj'), no, no, no, no), '#,##0.00##;[Red]-#,##0.00##;""', 'right'),
              (pick(I('修', 'gs'), I('采', 'je'), I('费', 'je'), '0', I('固', 'hj'), fl('sj', 'ad')), MON, 'right'), (pick('0', '0', '0', f'IF({s}=1,1,-1)*{I("资", "je")}', '0', fl('sd', 'aj')), MON, 'right'), (f'=IF({q}=0,"",ROUND(I{r - 1}+N(G{r})-N(H{r}),2))', BAL, 'right'), (pick(I('修', 'no'), no, no, no, no, '"其他分录"'), None, 'left')]
        for i, (f, fm, h) in enumerate(fs, 1):
            st(r, i, f, i, fmt=fm, h=h)
    ws.freeze_panes = 'A7'; ws.print_title_rows = '1:5'; print_to(bk, ws, 'I', f'6+MAX(3,MIN({cnt},{n}))')
    put(ws, 'A2', '期末余额', bold=True, box=False); put(ws, 'C2', f'=IF({key}<0,"",YEAR({hi})&"年"&MONTH({hi})&"月"&DAY({hi})&"日止，"&IF({s}=1,"对方欠我方：","我方欠对方：")&FIXED({op}+$G$6-$H$6,2)&" 元")', bold=True, size=11, color=CUR, box=False)


def build_views(bk):
    R, a = bk.bs, {}; a['利润表'] = income(bk); a['资产负债表'] = balance(bk); pza, pzc = build_pz(bk); a.update(pza); a['经营分析'] = analysis(bk); orders(bk); a['配件核对'] = parts(bk)
    party(bk, '应收应付', '应收应付 · 谁欠我们、我们欠谁', '选公司、选应收还是应付。挂账、刷卡的维修单是应收；没付钱的采购、费用是应付。收付款先抵最早的，红字是超过 90 天的。最后一行「单位没登记」要到录入本【基础资料】补。'); statement(bk); a['代收代付'] = dues(bk); a['资金汇总'] = funds(bk); I = lambda p, c, j: f'INDEX({p}_{c},{j})'
    nm = lambda p, j: f'IF({I(p, "dx", j)}=0,"",INDEX(单位表,MAX(1,{I(p, "dx", j)})))'; q = lambda k, am: f'SUMIF({k},">0",{am})'; up, dn = (lambda p, am, e=e: f'SUMIFS({p}_{am},{p}_zd,">0",{p}_{am},"{e}0")' for e in '><');        # 退款算到另一边，跟银行账单一样
    cat = lambda p, j: f'IF({I(p, "lb", j)}=0,"没选类别",INDEX(类别表,MAX(1,{I(p, "lb", j)})))'
    detail(bk, [('资_zd', lambda j: cat('资', j), lambda j: I('资', 'zy', j), lambda j: f'IF({I("资", "dh", j)}>0,INDEX(账户表,MAX(1,{I("资", "dh", j)})),{I("资", "dw", j)})', lambda j: I('资', 'sr', j), lambda j: I('资', 'zo', j)),
                ('资_ze', lambda j: '"内部转账"', lambda j: I('资', 'zy', j), lambda j: f'INDEX(账户表,MAX(1,{I("资", "zx", j)}))', lambda j: I('资', 'zo', j), lambda j: I('资', 'sr', j)),
                ('修_zd', lambda j: '"维修单当场收的"', lambda j: f'{I("修", "no", j)}&" "&{I("修", "cp", j)}', lambda j: I('修', 'kh', j), lambda j: f'MAX(0,{I("修", "ss", j)})', lambda j: f'MAX(0,-{I("修", "ss", j)})'),
                ('采_zd', lambda j: '"采购明细付的"', lambda j: I('采', 'nm', j), lambda j: I('采', 'sh', j), lambda j: f'MAX(0,-{I("采", "je", j)})', lambda j: f'MAX(0,{I("采", "je", j)})'),
                ('费_zd', lambda j: cat('费', j), lambda j: I('费', 'zy', j), lambda j: nm('费', j), lambda j: f'MAX(0,-{I("费", "je", j)})', lambda j: f'MAX(0,{I("费", "je", j)})')],
           [f'{q("资_zd", "资_sr")}+{q("资_ze", "资_zo")}+{up("修", "ss")}-{dn("采", "je")}-{dn("费", "je")}', f'{q("资_zd", "资_zo")}+{q("资_ze", "资_sr")}-{dn("修", "ss")}+{up("采", "je")}+{up("费", "je")}'])
    a['费用明细'] = expense(bk); a['工资汇总'] = wages(bk, [('底薪', 'dg'), ('工时业绩', 'yj'), ('提成', 'tc'), ('补贴、奖金', 'bt'), ('扣款', 'kk'), ('应发工资', 'yf'), ('个人社保', 'gs'), ('个税', 'ge'), ('实发工资', 'sf'), ('单位社保', 'qs'), ('总成本', 'je')], '工资录在录入本【工资表】，付工资录在【资金流水】「发放工资」。共用员工的工资先挂在【基础资料】「共用欠款先挂哪家」那一家，月底按比例分。')
    a['发票跟进'] = invoices(bk); assets_view(bk, bk.caps_gd)
    bs = lambda t, e=1: lambda i: f'_资负!{bk.bcol(i, e)}{R[t]}'; pl = lambda t, y=0: lambda i: f'利润表!{CL(4 + i + y * (NC + 1))}{bk.pl_row[t]}'; net = lambda i: f'ROUND({bs(INNER[0])(i)}-{bs(INNER[1])(i)},2)'
    over = [('银行、微信\n现金', bs('货币资金')), ('本月修了几台', lambda i: f'经营分析!F{20 + i}', CNT), ('本月收入', pl('一、营业收入')), ('本月净利润', pl('四、净利润')), ('本年收入', pl('一、营业收入', 1)), ('本年净利润', pl('四、净利润', 1)), ('客户欠我们', bs('应收账款')), ('我们欠别人', bs('应付账款')), ('另一家欠它\n(负数＝它欠)', net), ('库房配件\n(推算的)', bs('存货（配件）'))]
    st = f'_资负!{bk.bcol(1, 1)}{R["存货（配件）"]}:{bk.bcol(NC, 1)}{R["存货（配件）"]}'; sg = 'SUMIFS(修_ge,修_fs,">=4",修_ym,">"&年零,修_ym,"<="&看年月)'; sc = 'SUMIFS(修_cc,修_ym,">"&年零,修_ym,"<="&看年月)'; lost = 'COUNTIFS(采_ym,">0",采_gc,"?*",采_od,0)'
    rp = lambda c: f'N({bk.src(LK, f"${c}${5 + LEDGERS.index(CG)}")})'
    checks = [('费用明细跟利润表', f'=IF(LEFT({bk.ex_ok},1)="※","※ 对不上","✔ 对得上")', '多半是取数错位，先看第一条。'),
              ('配件成本有多少是估的', f'=IF({sc}=0,"✔ 还没有",IF({sg}>{sc}*0.3,"△ 今年 "&ROUND({sg}/{sc}*100,0)&"% 是按售价估的","✔ 今年 "&ROUND({sg}/{sc}*100,0)&"% 是估的"))', '到【配件核对】第二段，把查不到进价的叫法复制到录入本【配件对照】，填进货单上怎么叫。只影响工单毛利；利润表「按采购」算的不受影响。'),
              ('库房配件有没有变成负数', f'=IF(COUNTIF({st},"<"&-0.004)=0,"✔ 没有","※ 有一家是负数")', '用掉的比买的还多：采购漏贴了，或期初、月底剩余没填对。看【配件核对】第一段。'),
              ('采购有没有录两次', f'=IF({rp("I")}=0,"✔ 没看到","△ 有 "&{rp("I")}&" 行、"&FIXED({rp("J")},2)&" 元很像录了两次")', '同一天同样的东西记了两行，或者一张单有 3 行以上跟前面某一天的一模一样。录入本【采购明细】「核对」栏会写跟第几行一样；真的录重了，把其中一张删掉；真的买了两次就不用管。'),
              ('采购写了车牌，却找不到维修单', f'=IF({lost}=0,"✔ 没有","△ 有 "&{lost}&" 行")', '车牌写错了，或那台车的维修单还没贴。录入本【采购明细】「核对」栏会写是哪一行。')]
    a['首页'] = home(bk, '汽修厂财务 · 报表本', '先选年份、月份，所有报表一起变。录入本存好盘之后，点「数据 → 编辑链接 → 更新值」就是最新的数。', over, pzc + checks, [(s, m) for s, m in bk.mir.items()] + [('维修单拆出来的配件', '_用料')], years=range(P_['启用'][2].year - 1, P_['启用'][2].year + 11))
    a['报表说明'] = guide(bk, GUIDE)
    return finish(bk, a)


GUIDE = [USE,
    ('二、每张表看什么', [('利润表', '选公司', '本月、本年累计、两家对照、1～12 月。共用的费用已经分好。'), ('资产负债表', '选公司', '左边一家可以打印，右边两家对照；合计把两家互相欠的钱抵掉了。'), ('科目余额表', '选公司', '月初、本月借贷、本年累计借贷、月底余额。损益科目每个月底自动结转，12 月再转到利润分配。'), ('记账凭证、凭证打印', '选公司', '看的那个月所有凭证，一行一条分录，可以整块复制到财务软件。凭证打印一张 A4 印三页，公司跟着【记账凭证】选的走。'),
        ('经营分析', '选公司', '每个月收入、毛利、净利润；散户、物流、保险公司、联合站各占多少；每月保本要做多少收入；客户、车辆、配件、师傅排名。'), ('工单毛利', '选公司、期间，打字找', '每一张维修单赚多少。右边贴工单号，看每样配件的进价是哪里来的。'), ('配件核对', '选公司', '买了多少、单上用了多少；查不到进价的配件；买过的配件单上用了几个。'), ('应收应付', '选公司、应收或应付', '每个客户、供应商还欠多少，欠了多久。'), ('对账单', '选公司、对方、日期', '跟物流公司、供应商一笔一笔对账，可以打印盖章。'),
        ('代收代付', '', '两家之间谁欠谁、怎么来的；共用费用每个月怎么分；下面一笔一笔列。'), ('资金汇总、账户明细', '选期间、账户', '经营、投融资、内部转账分开；账户明细一笔一笔跟银行、微信对账。'), ('费用明细', '选哪家或共用', '每一种成本、费用 12 个月。'), ('工资汇总', '选哪家或共用', '这个月每个人的工资，每个月应发、已付、还欠。'), ('发票跟进', '选公司、开票或收票', '每个客户该开多少、开了多少；每个供应商该收多少、收了多少。'), ('资产折旧', '选公司', '举升机、四轮定位、车辆、装修的折旧摊销。')]),
    ('三、数字怎么来', [('维修收入', '维修单贴进来就算', '工时费算工时收入、配件费算配件收入。挂账、刷卡的先记客户欠款；客户后来付钱，在【资金流水】选「收维修款」，只冲欠款，不会再算一次收入。'), ('利润表的配件成本', '【基础资料】第一块选', '按采购：这个月买的＋月初剩的－月底剩的。你们缺什么买什么，用这个最省事；月底大概估一下库房剩多少，填【基础资料】第七块更准，不填就当作跟上个月底一样。按维修单：把每张单算出来的成本加起来，买多的先放在存货。'),
        ('每张维修单的配件成本', '按这个次序找', '① 左边「配件成本」自己填的；② 采购明细写了这台车牌的；③ 系统导出来有配件成本的；④ 最近一次买同样配件的单价×数量（先看修车那天以前的，没有才看以后的）；⑤ 都没有，按售价的几成估（【基础资料】「没进价时估几成」）。'), ('配件怎么跟采购对上', '名称一样，或【配件对照】登记过', '维修单跟进货单叫法大多不一样，登记一次以后都认得。'), ('代收代付', '账户是哪家的、业务是哪家的，不一样就是', '公司的户收了个体户的修车钱：收入和应收都算个体户的，公司那边记「欠个体户」。要还，就录一笔内部转账。'),
        ('共用的费用', '只录一次，选「共用」', '谁付的先记在谁那里，月底按当月收入比例（或固定比例）分到两家，分的结果在【代收代付】第二段。'), ('工资提成', '维修单左边填了施工人才有', '两个人修的，工时收入各算一半。'), ('记账凭证', '全部自动，不用另外录', '一笔一张的：资金流水、费用登记、买设备、其他分录。每月汇总一张的：维修收入、采购、配件成本、工资、折旧、共用分摊。最后自动结转本月收入、成本费用，12 月再结转本年利润。'), ('凭证号', '按日期自动排', '补录或改日期，后面的号会跟着变。所以每个月全部录完、核对好再打印。'),
        ('借方、贷方', '退款、冲减是红字', '所有金额都含税，没有进项、销项税；缴增值税时记税金及附加。')]),
    ('四、怎么扩充', [('取数快满了', '首页第三段会提醒', '照提示取消隐藏那张表，选最后一整行复制，往下粘贴几千行，再隐藏。'), ('清单只列前几百笔', '', f'工单毛利 {N_GD} 张、账户明细 {N_ZM} 笔、对账单 {N_DZ} 笔、代收代付 {N_DD} 笔、一笔一张的凭证每月 {NV} 张。超过会提醒，合计不受影响。')])]
