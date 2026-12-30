"""换电报表本给人看的表。通用的在 kit_v，凭证、科目余额表在 pz，矿山分析在 mine，这里是经营分析、站点分析、平台对账、对账单。"""
from kit_v import *
from mine import mines
from pz import NV, build_pz

N_DZ, N_ZDL = 400, N_ZD                                                      # 对账单、站点分析最多列几行
Q4 = lambda t: f'"{t}"'


def monthly(bk):
    ws = sheet(bk.wb, '经营分析', '经营分析 · 每个月换了多少次电、赚了多少', '收入＝换电收入＋套餐按天摊的收入＋其他。电费、场地费、维修这些要录进【费用登记】才会有。', [11] + [13] * 17, '30561E')
    lab(ws, 'A3', '选公司 →'); choose(ws, 'B3', first_co(NC + 1), '公司全'); x, who = aux(ws, 'T', [('公司', CO('$B$3')), ('哪家', None)]); ws[who.replace('$', '')].value = WHO(x); say(ws, 'C3', f'={NAME_(x)}&"　"&{UNIT}')
    H = ['月份', '营业收入\n合计', '换电收入', '套餐、包月\n收入', '其他收入', '换电次数', '售电量\n(度)', '平均每次\n收入', '电费', '电费占\n收入', '场地租金\n分成', '现场人员\n工资', '电池、设备\n折旧', '维修、其他\n直接成本', '毛利率', '净利润', '净利率', '月底\n用户押金']
    def heads(r, t):
        for i, h in enumerate(H, 1):
            head(ws, (r, i), t if i == 1 else h, GREEN)
        ws.row_dimensions[r].height = 32
    def line(r, who, cd, on, g, bal, bold=False, bg=None):
        w = lambda c, f, fm=MON, b=False: num(ws, f'{c}{r}', f'=IF({on},0,{f})' if on else '=' + f, fm, bold or b, bg)
        inc = '(' + ''.join(f'-{g(k)}' for k in (31, 32, 33)) + ')'; q = lambda n: f'IF(ROUND({inc},2)=0,0,{n}/{inc})'; two = lambda c: f'SUMIFS(台_{c},台_co,{who},{cd("台")})+SUMIFS(换_{c},换_co,{who},{cd("换")})'
        w('B', f'ROUND({inc},2)', b=True)
        for c, k in zip('CDE', (31, 32, 33)):
            w(c, f'ROUND(-{g(k)},2)')
        w('F', two('ci'), CNT); w('G', f'ROUND({two("du")},2)', QTY); w('H', f'IF(F{r}=0,0,ROUND((C{r}+D{r})/F{r},2))'); w('I', f'ROUND({g(34)},2)'); w('J', q(g(34)), RATE)
        for c, k in zip('KLM', (47, 36, 46)):
            w(c, f'ROUND({g(k)},2)')
        w('N', f'ROUND({g(35)}+{g(48)}+{g(49)}+{g(37)},2)'); w('O', q(f'({inc}' + ''.join(f'-{g(k)}' for k in (34, 35, 36, 37, 46, 47, 48, 49)) + ')'), RATE)
        net = f'({inc}' + ''.join(f'-{g(k)}' for k in PLC if k not in (31, 32, 33)) + ')'
        w('P', f'ROUND({net},2)', b=True); w('Q', q(net), RATE); w('R', f'ROUND(-({bal}),2)')
    heads(4, '月份')
    for m in range(1, 13):
        r = 4 + m; put(ws, f'A{r}', f'{m}月', h='center'); c = CL(4 + m); b = gx(bk, x, DEP_, 'Q') + ''.join('+' + gx(bk, x, DEP_, CL(4 + z)) for z in range(1, m + 1))
        line(r, who, lambda p, m=m: AT(p, m), f'OR({x}=0,{m}>看月)', lambda k, c=c: gx(bk, x, k, c), b)
    lab(ws, 'A17', '本年累计'); line(17, who, lambda p: IN_(p, '(年零+1)'), f'{x}=0', lambda k: gx(bk, x, k, 'T'), gx(bk, x, DEP_, 'R'), True, SUB)
    for r0, t, cd, col in ((19, '="三家对照：本月（"&年度&"年"&看月&"月）"', lambda p: f'{p}_ym,看年月', 'S'), (26, '="三家对照：本年累计（1～"&看月&"月）"', lambda p: IN_(p, '(年零+1)'), 'T')):
        bar(ws, r0, 'A', 'R', t, GREEN); heads(r0 + 1, '公司')
        for i in range(1, NC + 2):
            r = r0 + 1 + i; put(ws, f'A{r}', f'=INDEX(公司全,{i})', bold=True, bg=SUB if i > NC else None); line(r, i if i <= NC else '">0"', cd, '', lambda k: gd(bk, i, k, col), gd(bk, i, DEP_, 'R'), i > NC, SUB if i > NC else None)
    ws.freeze_panes = 'B5'
    return '$A$1:$R$31'


def ranked(ws, n, r0, m, col, vals, key, cond):
    """右边藏的算数区：m 个对象每个一行（vals：[公式(i)]），按 key 从大到小排。回传：(第 k 名是第几个的栏, 各值的栏, 几个)"""
    c0 = CI(col); V = [CL(c0 + i) for i in range(len(vals))]; K, J = CL(c0 + len(vals)), CL(c0 + len(vals) + 1); a, z = r0, r0 + m - 1
    for i in range(1, m + 1):
        r = r0 + i - 1; me = [f'${c}{r}' for c in V]
        for c, f in zip(V, vals):
            ws[f'{c}{r}'].value = f'=IF({cond(i)},0,{f(i, r, V)})'
        ws[f'{K}{r}'].value = f'=IF(OR({cond(i)},AND({",".join(q + "=0" for q in me)})),"",{key(me)}-{i}/10^6)'
    for k in range(1, n + 1):
        ws[f'{J}{r0 + k - 1}'].value = f'=IF({k}>COUNT(${K}${a}:${K}${z}),0,MATCH(LARGE(${K}${a}:${K}${z},{k}),${K}${a}:${K}${z},0))'
    hide(ws, *V, K, J)
    return J, [f'${c}${a}:${c}${z}' for c in V], f'COUNT(${K}${a}:${K}${z})'


def sites(bk):
    n = N_ZDL; ws = sheet(bk.wb, '站点分析', '站点分析 · 哪个站、哪个柜赚钱', '录的时候选了站点的才算得到。套餐收入按每个站「只记次数」的换电次数分；电损率＝（电表度数－卖出度数）÷电表度数。', [6, 20, 11, 10, 10, 12, 14, 14, 14, 12, 10, 13, 13, 13, 13, 13, 14, 10], '7030A0')
    lab(ws, 'A3', '公司'); choose(ws, 'B3', first_co(NC + 1), '公司全'); lab(ws, 'C3', '期间 →'); choose(ws, 'D3', '本月', PERIOD); ws.merge_cells('D3:E3'); ws['E3'].border = BOX
    x, lo, days = aux(ws, 'T', [('公司', CO('$B$3')), ('期间起', LOW('$D$3')), ('几天', '=MAX(1,MIN(月末,MAX(末录日,月初))-MAX(启用日,IF($D$3="本年累计",年初,月初))+1)')] )[:3]; tm = lambda p: IN_(p, lo)
    for i in FR:                                             # 每家公司：这段期间套餐一共算了多少收入、只记次数的一共几次
        ws[f'T{4 + i}'].value = f'=INDEX(_套餐!$B${4 + i}:$N${4 + i},看月+1)-INDEX(_套餐!$B${4 + i}:$N${4 + i},IF({lo}=看年月,看月,1))'; ws[f'U{4 + i}'].value = f'=SUMIFS(台_ci,台_co,{i},台_zn,">0",台_ty,6,{tm("台")})'
    H = ['名次', '站点', '公司', '换电\n次数', '平均\n每天', '卖出电量\n(度)', '换电收入', '分到的\n套餐收入', '收入合计', '电表度数', '电损率', '电费', '场地租金\n分成', '维修、人工\n其他费用', '平台\n手续费', '配件领用\n+折旧', '站点利润', '利润率']
    for i, h in enumerate(H, 1):
        head(ws, (4, i), h, PURPLE)
    ws.row_dimensions[4].height = 32; s = lambda p, c, i, ex='': f'SUMIFS({p}_{c},{p}_zn,{i},{tm(p)}{ex})'; co = lambda i: f'MAX(1,INDEX(站点公司,{i}))'
    vals = [lambda i, r, V: f'{s("台", "ci", i)}+{s("换", "ci", i)}', lambda i, r, V: f'ROUND({s("台", "du", i)}+{s("换", "du", i)},2)', lambda i, r, V: f'ROUND({s("台", "je", i, ",台_cm,31")}+{s("换", "je", i)},2)',
            lambda i, r, V: f'IF(INDEX($U$5:$U${4 + NC},{co(i)})=0,0,ROUND(INDEX($T$5:$T${4 + NC},{co(i)})*{s("台", "ci", i, ",台_ty,6")}/INDEX($U$5:$U${4 + NC},{co(i)}),2))', lambda i, r, V: f'ROUND({s("费", "du", i)},2)',
            lambda i, r, V: f'ROUND({s("费", "je", i, ",费_cm,34")},2)', lambda i, r, V: f'ROUND({s("费", "je", i, ",费_cm,47")},2)', lambda i, r, V: f'ROUND({s("费", "je", i)}-${V[5]}{r}-${V[6]}{r},2)', lambda i, r, V: f'ROUND({s("台", "fe", i)},2)',
            lambda i, r, V: f'ROUND({s("进", "uc", i)}+SUMIFS(固_j1,固_zn,{i})*IF({lo}=看年月,1,0)+SUMIFS(固_j2,固_zn,{i})*IF({lo}=看年月,0,1),2)']
    J, V, cnt = ranked(ws, n, 6, N_ZD, 'W', vals, lambda v: f'{v[2]}+{v[3]}', lambda i: f'OR({x}=0,INDEX(站点表,{i})="",AND({x}<={NC},INDEX(站点公司,{i})<>{x}))')
    say(ws, 'F3', f'={NAME_(x)}&"　"&{SPAN("$D$3")}&"　共 "&{cnt}&" 个站点"'); lab(ws, 'A5', '合'); lab(ws, 'B5', '合计'); put(ws, 'C5', None, bg=SUB); total(ws, 5, 'GHILMNOPQ', 6, 5 + n); num(ws, 'D5', f'=SUM(D6:D{5 + n})', CNT, True, SUB, CUR); num(ws, 'E5', f'=ROUND(D5/{days},1)', '0.0', True, SUB, CUR)
    for c in 'FJ':
        num(ws, f'{c}5', f'=ROUND(SUM({c}6:{c}{5 + n}),2)', QTY, True, SUB, CUR)
    loss = lambda r: f'=IF(OR(J{r}<=0,F{r}<=0),0,(J{r}-F{r})/J{r})'; num(ws, 'K5', None, bg=SUB); num(ws, 'R5', '=IF(I5=0,0,Q5/I5)', RATE, True, SUB, CUR); st = Stamp(ws)
    for k in range(1, n + 1):
        r = 5 + k; j = f'${J}{r}'; t = lambda f, z='""': f'=IF({j}=0,{z},{f})'; v = lambda i: t(f'INDEX({V[i]},{j})', '0')
        for i, f in enumerate((str(k), f'INDEX(站点表,{j})', f'INDEX(公司表,{co(j)})'), 1):
            st(r, i, t(f), i, h='left' if i == 2 else 'center')
        st(r, 4, v(0), 'n', fmt=CNT, h='right'); st(r, 5, f'=ROUND(D{r}/{days},1)', 'e', fmt='0.0;-0.0;"-"', h='right'); st(r, 6, v(1), 'q', fmt=QTY, h='right'); st(r, 10, v(4), 'q')
        for c, i in ((7, 2), (8, 3), (12, 5), (13, 6), (14, 7), (15, 8), (16, 9)):
            st(r, c, v(i), 'm', fmt=MON, h='right')
        st(r, 9, f'=ROUND(G{r}+H{r},2)', 'mb', fmt=MON, h='right', bold=True); st(r, 11, loss(r), 'p', fmt=RATE, h='right'); st(r, 17, f'=ROUND(I{r}-L{r}-M{r}-N{r}-O{r}-P{r},2)', 'mb'); st(r, 18, f'=IF(I{r}=0,0,Q{r}/I{r})', 'p')
    ws.conditional_formatting.add(f'K6:K{5 + n}', FormulaRule(formula=['AND($B6<>"",K6>参_损率)'], font=RED, fill=WARN)); dim(ws, f'D6:R{5 + n}', '$B6'); ws.freeze_panes = 'C6'; ws.print_title_rows = '3:4'


def platforms(bk):
    ws = sheet(bk.wb, '平台对账', '平台对账 · 平台该给多少、给了多少', '应结＝账单金额－手续费（【平台账单】贴进来的）；到账录在【资金流水】「收客户、平台回款」，对方单位选平台。', [18] + [14] * 13, '30561E')
    lab(ws, 'A3', '公司'); choose(ws, 'B3', first_co(NC + 1), '公司全'); lab(ws, 'C3', '期间 →'); choose(ws, 'D3', '本月', PERIOD); x, lo, who = aux(ws, 'P', [('公司', CO('$B$3')), ('期间起', LOW('$D$3')), ('哪家', None)]); ws[who.replace('$', '')].value = WHO(x); say(ws, 'E3', f'={NAME_(x)}&"　"&{SPAN("$D$3")}')
    H = ['平台', '期初\n没结', '账单金额\n(减退款)', '其中押金\n(收减退)', '手续费', '手续费率', '应结', '其他\n增减', '平台到账', '期末\n还没结', '约定几天\n到账', '超过天数\n还没到', '最近一次\n到账', '看一眼']
    for i, h in enumerate(H, 1):
        head(ws, (4, i), h, GREEN)
    ws.row_dimensions[4].height = 32
    def flow(p, cd):
        """(应结, 其他增减, 到账)"""
        a = lambda q, c, ex='': f'SUMIFS({q}_{c},{q}_dx,{p},{q}_co,{who}{ex},{cd(q)})'
        return a('台', 'jj'), f'{a("换", "je", chr(44) + "换_rk," + Q4(">0"))}+{a("分", "je", f",分_jm,{AR}")}-{a("分", "je", f",分_dm,{AR}")}', a('资', 'je', f',资_gm,{AR}')
    lab(ws, 'A5', '合计'); total(ws, 5, 'BCDEGHIJL', 6, 5 + N_PT); num(ws, 'F5', '=IF(C5-D5=0,0,E5/(C5-D5))', '0.00%', True, SUB, CUR)
    for c in 'KMN':
        put(ws, f'{c}5', None, bg=SUB)
    st = Stamp(ws)
    for k in range(1, N_PT + 1):
        r = 5 + k; p = f'$P{r}'; ws[f'P{r}'].value = f'=IF({x}=0,0,INDEX(平台号,{k}))'; t = lambda f, z='0': f'=IF({p}=0,{z},{f})'; i_ = flow(p, lambda q: IN_(q, lo)); b_ = flow(p, lambda q: BE(q, lo)); s = lambda c, ex='': f'SUMIFS(台_{c},台_dx,{p},台_co,{who}{ex},{IN_("台", lo)})'
        st(r, 1, t(f'INDEX(单位表,{p})', '""'), 'a', bold=True); st(r, 2, t(f'ROUND(SUMIFS(期_应收,期_dx,{p},期_co,{who})+{b_[0]}+{b_[1]}-{b_[2]},2)'), 'm', fmt=BAL, h='right'); st(r, 3, t(f'ROUND({s("je")},2)'), 'n', fmt=MON, h='right'); st(r, 4, t(f'ROUND({s("je", f",台_cm,{DEP_}")},2)'), 'n'); st(r, 5, t(f'ROUND({s("fe")},2)'), 'n')
        st(r, 6, f'=IF(C{r}-D{r}=0,0,E{r}/(C{r}-D{r}))', 'p', fmt='0.00%;[Red]-0.00%;"-"', h='right'); st(r, 7, f'=ROUND(C{r}-E{r},2)', 'mb', fmt=MON, h='right', bold=True); st(r, 8, t(f'ROUND({i_[1]},2)'), 'n'); st(r, 9, t(f'ROUND({i_[2]},2)'), 'mb'); st(r, 10, f'=ROUND(B{r}+G{r}+H{r}-I{r},2)', 'mb')
        st(r, 11, t(f'INDEX(单位天数,{p})'), 'd', fmt='0;-0;0', h='center'); st(r, 12, t(f'MAX(0,ROUND(J{r}-SUMIFS(台_jj,台_dx,{p},台_co,{who},台_rq,">"&(MIN(月末,末录日)-K{r}),台_ym,"<="&看年月),2))'), 'n'); st(r, 13, t(f'IF(COUNTIFS(资_dx,{p},资_co,{who},资_gm,{AR},资_ym,">0",资_ym,"<="&看年月)=0,"没有",_xlfn.MAXIFS(资_rq,资_dx,{p},资_co,{who},资_gm,{AR},资_ym,"<="&看年月))', '""'), 'y', fmt=DAY, h='center')
        st(r, 14, t(f'IF(L{r}>0.004,"※ 该到没到",IF(J{r}<-0.004,"※ 多到了",IF(J{r}<0.005,"✔ 结清","○ 在途")))', '""'), 'z', h='center')
    dim(ws, f'B6:N{5 + N_PT}', '$A6'); ws.conditional_formatting.add(f'N6:N{5 + N_PT}', FormulaRule(formula=['LEFT($N6,1)="※"'], font=RED, fill=WARN))
    r0 = 7 + N_PT; bar(ws, r0, 'A', 'N', None, GREEN); ws[f'A{r0}'].value = '一个平台，一个月一个月看'; lab(ws, f'A{r0 + 1}', '选平台 →'); choose(ws, f'B{r0 + 1}', '=INDEX(选平台,1)', '选平台'); ws.merge_cells(f'B{r0 + 1}:C{r0 + 1}'); ws[f'C{r0 + 1}'].border = BOX
    ws[f'P{r0}'].value = f'=IF($B${r0 + 1}="",0,IFERROR(MATCH($B${r0 + 1},单位表,0),0))'; p = f'$P${r0}'; say(ws, f'D{r0 + 1}', f'=IF({p}=0,"← 选一个平台",{NAME_(x)}&"　"&年度&"年")')
    for i, h in enumerate(['月份', '期初没结', '账单金额', '其中押金', '手续费', '手续费率', '应结', '其他增减', '平台到账', '期末还没结', '换电次数', '卖出电量'], 1):
        head(ws, (r0 + 2, i), h, GREEN)
    for m in range(1, 13):
        r = r0 + 2 + m; put(ws, f'A{r}', f'{m}月', h='center'); on = lambda f, m=m: f'=IF(OR({p}=0,{m}>看月),0,{f})'; f_ = flow(p, lambda q, m=m: AT(q, m)); s = lambda c, ex='', m=m: f'SUMIFS(台_{c},台_dx,{p},台_co,{who}{ex},{AT("台", m)})'
        if m == 1:
            b_ = flow(p, lambda q: BE(q, '(年零+1)')); num(ws, f'B{r}', on(f'ROUND(SUMIFS(期_应收,期_dx,{p},期_co,{who})+{b_[0]}+{b_[1]}-{b_[2]},2)'), BAL)
        else:
            num(ws, f'B{r}', on(f'J{r - 1}'), BAL)
        for c, f in (('C', f'ROUND({s("je")},2)'), ('D', f'ROUND({s("je", f",台_cm,{DEP_}")},2)'), ('E', f'ROUND({s("fe")},2)'), ('H', f'ROUND({f_[1]},2)'), ('I', f'ROUND({f_[2]},2)')):
            num(ws, f'{c}{r}', on(f), MON)
        num(ws, f'F{r}', f'=IF(C{r}-D{r}=0,0,E{r}/(C{r}-D{r}))', '0.00%;[Red]-0.00%;"-"'); num(ws, f'G{r}', f'=ROUND(C{r}-E{r},2)', MON, True); num(ws, f'J{r}', f'=ROUND(B{r}+G{r}+H{r}-I{r},2)', BAL, True); num(ws, f'K{r}', on(s('ci')), CNT); num(ws, f'L{r}', on(f'ROUND({s("du")},2)'), QTY)
    r = r0 + 15; lab(ws, f'A{r}', '本年累计'); total(ws, r, 'CDEGHI', r0 + 3, r0 + 14); num(ws, f'B{r}', f'=B{r0 + 3}', BAL, True, SUB, CUR); num(ws, f'F{r}', f'=IF(C{r}-D{r}=0,0,E{r}/(C{r}-D{r}))', '0.00%', True, SUB, CUR); num(ws, f'J{r}', f'=ROUND(B{r}+G{r}+H{r}-I{r},2)', BAL, True, SUB, CUR); num(ws, f'K{r}', f'=SUM(K{r0 + 3}:K{r0 + 14})', CNT, True, SUB, CUR); num(ws, f'L{r}', f'=ROUND(SUM(L{r0 + 3}:L{r0 + 14}),2)', QTY, True, SUB, CUR)
    ws.freeze_panes = 'B5'; bk.pt_sum = '平台对账'
    return f'$A$1:$N${r}'


def statement(bk):
    n = N_DZ; ws = sheet(bk.wb, '对账单', None, '选我方公司、对方单位、应收或应付、起止日期（日期不填＝今年 1 月 1 日到选的月底）。可以直接打印给对方盖章。平台的单子很多，看【平台对账】。', [6, 12, 34, 16, 11, 12, 15, 15, 16, 20], '30561E')
    ws['A1'].value = '=IF($H$3="应付","应付账款对账单","应收账款对账单")'
    for a, t in (('A3', '我方'), ('D3', '对方'), ('G3', '应收/应付'), ('I3', '从'), ('I4', '到')):
        lab(ws, a, t)
    choose(ws, 'B3', first_co(), '公司表'); ws.merge_cells('B3:C3'); ws['C3'].border = BOX; choose(ws, 'E3', None, '选单位', show=False); ws.merge_cells('E3:F3'); ws['F3'].border = BOX; choose(ws, 'H3', '应收', '"应收,应付"'); choose(ws, 'J3', None, None, DAYIN); choose(ws, 'J4', None, None, DAYIN)
    srcs = [(p, f'{p}_dz') for p in '台换费进固资分']
    co, dx, s, lo, hi, key, cnt, op = aux(ws, 'M', [('公司', CO('$B$3')), ('单位', '=IF($E$3="",0,IFERROR(MATCH($E$3,单位表,0),0))'), ('边', '=IF($H$3="应付",2,1)'), ('从', '=MAX(启用日,IF(N($J$3)>0,$J$3,年初))'), ('到', '=IF(N($J$4)>0,$J$4,月末)'), ('键', None), ('几笔', '=' + '+'.join(f'COUNTIF({q},">0")' for _, q in srcs)), ('期初', None)])
    ws[key.replace('$', '')].value = f'=IF(OR({co}=0,{co}>{NC},{dx}=0),-1,{PKEY(s, co, dx)})'
    bf = lambda p: f'{p}_ym,">0",{p}_rq,"<"&{lo}'
    side = lambda d: f'SUMIF(期_{"ks" if d == 1 else "kf"},{key},期_{"应收" if d == 1 else "应付"})' + ''.join(f'{"+" if g > 0 else "-"}SUMIFS({p}_{am},{p}_{k},{key},{bf(p)})' for p, k, am, g, _ in bk.pty[d])
    ws[op.replace('$', '')].value = f'=IF({key}<0,0,ROUND(IF({s}=1,{side(1)},{side(2)}),2))'
    for k, a in (('对_键', key), ('对_起', lo), ('对_止', hi)):
        bk.name(k, f'对账单!{a}')
    say(ws, 'A4', f'=IF(OR({co}=0,{co}>{NC}),"※ 没选对公司",IF($E$3="","← 先选对方单位（可以直接打名字）",IF({dx}=0,"※ 对方没登记在【基础资料】","我方："&INDEX(公司全称,{co})&"　对方："&$E$3&"　共 "&{cnt}&" 笔"&IF({cnt}>{n},"　※ 只列前 {n} 笔（合计是全部的），要看后面的请缩短日期",""))))')
    for i, h in enumerate(['序', '日期', '摘要', '车牌 / 单号', '数量', '单价', None, None, '余额', '备注'], 1):
        head(ws, (5, i), h, GREEN)
    head(ws, 'G5', f'=IF({s}=1,"应收增加","应付增加")', GREEN); head(ws, 'H5', f'=IF({s}=1,"收款","付款")', GREEN)
    put(ws, 'A6', None, bg=SUB); put(ws, 'B6', f'={lo}', DAY, 'center', bg=SUB); put(ws, 'C6', '期初余额', bold=True, bg=SUB); put(ws, 'D6', None, bg=SUB); put(ws, 'E6', '右边两格是合计 →', size=9, color='8B5E00', bg=SUB); put(ws, 'F6', None, bg=SUB); put(ws, 'J6', None, bg=SUB)
    on = lambda p, am: f'SUMIF({p}_dz,">0",{p}_{am})'; fen = lambda a, b: f'SUMIFS(分_je,分_dz,">0",分_{a},{key})+SUMIFS(分_je,分_dz,">0",分_{b},{key})'      # 合计从取数表加，不看列出来几笔
    num(ws, 'G6', '=ROUND(' + '+'.join(on(p, am) for p, am in (('台', 'jj'), ('换', 'je'), ('费', 'je'), ('进', 'je'), ('固', 'hj'))) + f'+{fen("sj", "ad")},2)', MON, True, SUB, CUR); num(ws, 'H6', f'=ROUND(IF({s}=1,1,-1)*{on("资", "je")}+{fen("sd", "aj")},2)', MON, True, SUB, CUR); num(ws, 'I6', f'={op}', BAL, True, SUB); Z, T, J = merged(ws, n, 7, [q for _, q in srcs], 'P', cnt); st = Stamp(ws)
    for k in range(1, n + 1):
        r = 6 + k; q, t, j = f'${Z}{r}', f'${T}{r}', f'${J}{r}'; I = lambda p, c: f'INDEX({p}_{c},{j})'
        pick = lambda *f: f'=IF({q}=0,"",' + ''.join(f'IF({t}={d},{y},' if d < len(f) else y for d, y in enumerate(f, 1)) + ')' * len(f)
        fl = lambda a, b: f'IF({I("分", a)}={key},{I("分", "je")},0)+IF({I("分", b)}={key},{I("分", "je")},0)'
        fs = [(f'=IF({q}=0,"",{k})', '0', 'center'), (f'=IF({q}=0,"",INT({q}/10^6))', DAY, 'center'),
              (pick('"平台账单"', f'CHOOSE(MAX(1,{I("换", "jf")}),"换电（按度）","换电（按次）","换电（按公里）","换电包月")&IF({I("换", "zn")}=0,""," "&INDEX(站点表,MAX(1,{I("换", "zn")})))', f'IF({I("费", "lb")}=0,"费用",INDEX(类别表,MAX(1,{I("费", "lb")})))&" "&{I("费", "zy")}', f'"买 "&INDEX(货品表,MAX(1,{I("进", "hx")}))', f'"买设备 "&{I("固", "mc")}', f'{I("资", "zy")}', I('分', 'zy')), None, 'left'),
              (pick('""', I('换', 'cp'), '""', I('进', 'dn'), '""', '""', '""'), None, 'center'), (pick(I('台', 'ci'), f'IF({I("换", "jf")}=1,{I("换", "du")},IF({I("换", "jf")}=2,{I("换", "ci")},{I("换", "lc")}))', I('费', 'du'), I('进', 'sl'), I('固', 'sl'), '""', '""'), QTY, 'right'), (pick('""', I('换', 'pr'), '""', '""', '""', '""', '""'), '#,##0.00##;[Red]-#,##0.00##;""', 'right'),
              (pick(I('台', 'jj'), I('换', 'je'), I('费', 'je'), I('进', 'je'), I('固', 'hj'), '0', fl('sj', 'ad')), MON, 'right'), (pick('0', '0', '0', '0', '0', f'IF({s}=1,1,-1)*{I("资", "je")}', fl('sd', 'aj')), MON, 'right'), (f'=IF({q}=0,"",ROUND(I{r - 1}+N(G{r})-N(H{r}),2))', BAL, 'right'), (pick('"金额－手续费"', '""', '""', '""', '""', '""', '"其他分录"'), None, 'left')]
        for i, (f, fm, h) in enumerate(fs, 1):
            st(r, i, f, i, fmt=fm, h=h)
    ws.freeze_panes = 'A7'; ws.print_title_rows = '1:5'
    put(ws, 'A2', '期末余额', bold=True, box=False); put(ws, 'C2', f'=IF({key}<0,"",TEXT({hi},"yyyy年m月d日")&"止，"&IF({s}=1,"对方欠我方：","我方欠对方：")&TEXT({op}+$G$6-$H$6,"#,##0.00")&" 元")', bold=True, size=11, color=CUR, box=False)


def build_views(bk):
    R, a = bk.bs, {}; a['利润表'] = income(bk); a['资产负债表'] = balance(bk); pza, pzc = build_pz(bk); a.update(pza); a['经营分析'] = monthly(bk); a['矿山分析'] = mines(bk); sites(bk); a['平台对账'] = platforms(bk)
    party(bk, '应收应付', '应收应付 · 谁欠我们、我们欠谁', '选公司、选应收还是应付。平台、客户欠的是应收；电费、场地费、供应商没付的是应付。收付款先抵最早的，红字是超过 90 天的。'); statement(bk)
    a['工资汇总'] = wages(bk, [('底薪', 'dg'), ('计件、加班', 'jj'), ('补贴', 'bt'), ('扣款', 'kk'), ('应发工资', 'yf'), ('个人社保', 'gs'), ('个税', 'ge'), ('实发工资', 'sf'), ('公司社保', 'qs'), ('公司总成本', 'zc')], '选公司。工资录在录入本【工资表】，付工资录在【资金流水】「发放工资」。')
    stock_view(bk, [('采购入库', 10), ('别家调进来', 21), ('领用、盘点、调出', 20)], what='配件'); a['资金汇总'] = funds(bk); I = lambda p, c, j: f'INDEX({p}_{c},{j})'
    nm = lambda p, j: f'IF({I(p, "dx", j)}=0,"",INDEX(单位表,MAX(1,{I(p, "dx", j)})))'; site = lambda p, j: f'IF({I(p, "zn", j)}=0,"",INDEX(站点表,MAX(1,{I(p, "zn", j)})))'
    q = lambda k, am: f'SUMIF({k},">0",{am})'
    detail(bk, [('资_zd', lambda j: f'IF({I("资", "lb", j)}=0,"没选类别",INDEX(类别表,MAX(1,{I("资", "lb", j)})))', lambda j: I('资', 'zy', j), lambda j: f'IF({I("资", "dh", j)}>0,INDEX(账户表,MAX(1,{I("资", "dh", j)})),{I("资", "dw", j)})', lambda j: I('资', 'sr', j), lambda j: I('资', 'zc', j)),
                ('资_ze', lambda j: '"内部转账"', lambda j: I('资', 'zy', j), lambda j: f'INDEX(账户表,MAX(1,{I("资", "zx", j)}))', lambda j: I('资', 'zc', j), lambda j: I('资', 'sr', j)),
                ('换_zd', lambda j: '"换电收入"', lambda j: f'{site("换", j)}&" "&{I("换", "cp", j)}', lambda j: nm('换', j), lambda j: I('换', 'je', j), lambda j: '0'),
                ('费_zd', lambda j: f'IF({I("费", "lb", j)}=0,"没选类别",INDEX(类别表,MAX(1,{I("费", "lb", j)})))', lambda j: f'{site("费", j)}&" "&{I("费", "zy", j)}', lambda j: nm('费', j), lambda j: '0', lambda j: I('费', 'je', j))],
           [f'{q("资_zd", "资_sr")}+{q("资_ze", "资_zc")}+{q("换_zd", "换_je")}', f'{q("资_zd", "资_zc")}+{q("资_ze", "资_sr")}+{q("费_zd", "费_je")}'])
    assets_view(bk, bk.caps_gd, [('数量', 'sl', '0', None), ('放在哪个站', 'zn', None, '站点表')])
    bs = lambda t, e=1: lambda i: f'_资负!{bk.bcol(i, e)}{R[t]}'; pl = lambda t, y=0: lambda i: f'利润表!{CL(4 + i + y * (NC + 1))}{bk.pl_row[t]}'; row = lambda i: 20 + i
    over = [('银行、现金', bs('货币资金')), ('本月换电次数', lambda i: f'经营分析!F{row(i)}'), ('本月收入', pl('一、营业收入')), ('本月净利润', pl('四、净利润')), ('本年收入', pl('一、营业收入', 1)), ('本年净利润', pl('四、净利润', 1)), ('平台、客户\n欠我们', bs('应收账款')), ('我们欠别人', bs('应付账款')), ('用户押金\n(要退的)', bs('用户押金')), ('预收套餐款', bs('预收套餐款'))]
    bad = '平台对账!$L$5'; lost = f'COUNTIF(站点分析!$K$6:$K${5 + N_ZDL},">"&参_损率)'
    checks = [('平台有没有该到没到的钱', f'=IF({bad}<0.005,"✔ 没有","※ 有 "&TEXT({bad},"#,##0.00")&" 元")', '看【平台对账】标「该到没到」的平台：多半是到账没录进【资金流水】，或对方单位没选平台。要先把那张表的公司选「合计」。'),
              ('用户押金有没有退多了', f'=IF(COUNTIF(_资负!${bk.bcol(1, 1)}${R["用户押金"]}:${bk.bcol(NC, 1)}${R["用户押金"]},"<-0.004")=0,"✔ 没有","※ 有公司押金是负数")', '多半是启用前收的押金没填进【期初数据】，或收押金的账单漏贴。'),
              ('有没有站点电损太高', f'=IF({lost}=0,"✔ 没有","△ 有 "&{lost}&" 个站点")', '看【站点分析】电损率红字的：查电表读数、漏贴的账单、充电柜漏电。标准在【基础资料】「电损率超过多少提醒」。'),
              ('库存够不够出', '=IF(SUMIFS(库_qq,库_ym,"<="&看年月)=0,"✔ 够","※ 有 "&SUMIFS(库_qq,库_ym,"<="&看年月)&" 笔不够")', '到【进销存】看期末数量是红字的：多半是进货漏录、日期晚了，或名称选错。补录以后成本自动重算。')]
    a['首页'] = home(bk, '换电财务 · 报表本', '先选年份、月份，所有报表一起变。录入本存好盘之后，点「数据 → 编辑链接 → 更新值」就是最新的数。', over, pzc + checks, [(s, m) for s, m in bk.mir.items()] + [('库存流水', '_库存')])
    a['报表说明'] = guide(bk, [USE,
        ('二、每张表看什么', [('利润表', '选公司', '本月、本年累计、三家对照、1～12 月。'), ('资产负债表', '选公司', '左边一家公司可以打印，右边三家对照；合计把三家互相欠的钱抵掉了。'), ('科目余额表', '选公司', '月初、本月借贷、本年累计借贷、月底余额。损益科目每个月底自动结转，12 月再转到利润分配。'), ('记账凭证', '选公司', '看的那个月所有凭证，一行一条分录，最后一栏写着是哪张表第几行来的。可以整块复制到财务软件。'), ('凭证打印', '从第几页开始', '照记账凭证的格式，一张 A4 印三页。公司跟着【记账凭证】选的走。'), ('矿山分析', '选期间、选矿山', '上面每个矿一行对照，下面选一个矿看 12 个月：次数、车辆、电量、吨数、收入、成本、利润、每度每吨多少钱、设备回本几成。'), ('经营分析', '选公司', '每个月换电次数、售电量、每次收入、电费占比、毛利率、净利润。'), ('站点分析', '选公司、期间', '每个站（柜）的次数、收入、电费、场地费、电损率、利润。'), ('平台对账', '选公司、期间、平台', '每个平台该结多少、到了多少、还没结多少、超过约定天数没到的。'), ('应收应付', '选公司、应收或应付', '每个平台、客户、供应商还欠多少，欠了多久。'), ('对账单', '选公司、对方、日期', '车队客户、供应商一笔一笔的对账单，可以打印盖章。'), ('资金汇总、账户明细', '选期间、账户', '经营、投融资、内部转账分开；账户明细一笔一笔跟银行、微信对账。'), ('进销存', '选公司、期间', '配件的进、领用、剩余，数量和金额。'), ('工资汇总', '选公司', '这个月每个人的工资；每个月应发、已付、还欠。'), ('资产折旧', '选公司', '电池、电柜、车辆的折旧，场地装修的摊销，在哪个站、有几件。')]),
        ('三、数字怎么来', [('平台账单', '一笔订单一行，按「类型」决定怎么算', '【基础资料】第九块设每一种类型：换电、充值算收入；月卡、季卡这种套餐按天摊；押金是欠用户的钱，不是收入；退款减收入；套餐用户换电「只记次数」。'), ('套餐收入', '按天摊', '例：3 月 11 日卖 30 天月卡 299 元，3 月算 21 天 209.30，4 月算 9 天 89.70。没到期的在资产负债表「预收套餐款」。启用前没用完的，按【基础资料】「期初套餐款摊几个月」平均摊。'), ('记账凭证', '全部自动，不用另外录', f'一笔一张的：资金流水、费用登记、采购入库、买设备、其他分录。每月汇总一张的：平台账单、换电收入、套餐摊收入、工资、折旧、资产处置、配件领用、公司之间调货。最后自动结转本月收入、本月成本费用，12 月再结转本年利润。'), ('凭证号', '按日期自动排', '补录或改日期，后面的号会跟着变。所以每个月全部录完、核对好再打印；打印以后那个月的资料不要再改。'), ('借方、贷方', '退款、冲减是红字', '资金流水：收入在借方、支出在贷方。其他的方向固定，退款、冲减显示红字负数。所有金额都含税，没有进项、销项税；缴增值税时记税金及附加。'), ('矿山', '照站点归', '【基础资料】第五块写站点在哪个矿、第六块写员工固定在哪个矿。车牌要填才数得出几台车；总部的费用、没选站点的费用不算进矿山。'), ('平台手续费', '账单上有就按账单，没有就按【基础资料】的费率', '算「平台手续费」成本；平台该给我们的＝金额－手续费，记应收账款，到账以后冲掉。'), ('汽车、重卡换电', '【换电业务】按度、按次、按公里、包月、按吨', '单价自动按客户、日期找【基础资料】第八块的价格；没选收款账户的记客户欠款，选了账户的当场收了。'), ('电费、场地费', '录【费用登记】', '有电表度数的一起填，才算得出电损率。没选付款账户的记应付；写了站点的才进【站点分析】。'), ('在别家公司的账户收付', '自动记三家往来', '资产负债表「应收／应付内部公司」就是这个，合计时抵掉。'), ('金额都是含税的', '不拆进项税、销项税', '录多少算多少。增值税实际缴的时候录资金流水，算「税金及附加」。')]),
        ('四、怎么扩充', [('取数快满了', '首页第三段会提醒', '照提示取消隐藏那张表，选最后一整行复制，往下粘贴几千行，再隐藏。'), ('清单只列前几百笔', '', f'账户明细 {N_ZM} 笔、对账单 {N_DZ} 笔、一笔一张的凭证每月 {NV} 张。超过会提醒，合计不受影响。')])])
    return finish(bk, a)
