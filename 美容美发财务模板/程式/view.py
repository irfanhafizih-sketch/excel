"""美容美发报表本给人看的 15 张表。通用的在 kit_v，这里是会员、员工、项目、经营分析。"""
from kit_v import *

N_HYL, N_HYD, N_XM = 1000, 400, 200                                          # 会员余额、对账单、项目分析最多列几行
FMT = '"' + '","'.join(FF) + '"'
CARDS = lambda who, cd: f'SUMIFS(卡_sr,卡_co,{who},{cd("卡")})'
USE_ = lambda who, cd, ex='': f'SUMIFS(消_sr,消_co,{who},消_fm,"<6",{cd("消")}{ex})'


def monthly(bk):
    ws = sheet(bk.wb, '经营分析', '经营分析 · 每个月做了多少、赚了多少', '现金业绩＝收到手的钱；消耗业绩＝做了服务、卖了产品才算的收入（利润表按这个算）。卡里没用完的钱是欠会员的服务，不是收入。', [11] + [13] * 17, '30561E')
    lab(ws, 'A3', '选公司 →'); choose(ws, 'B3', first_co(NC + 1), '公司全'); x, who = aux(ws, 'T', [('公司', CO('$B$3')), ('哪家', None)]); ws[who.replace('$', '')].value = WHO(x); say(ws, 'C3', f'={NAME_(x)}&"　"&{UNIT}')
    H = ['月份', '现金业绩\n合计', '开卡、充值\n实收', '到店付款\n(减退卡)', '收回\n欠款', '消耗业绩\n(收入)', '服务项目', '产品', '客次', '客单价', '人工\n(工资提成)', '人工占\n收入', '产品耗材\n占收入', '毛利率', '净利润', '净利率', '月底卡里\n还剩(预收)', '新开卡、\n充值笔数']
    def heads(r, t, bg=GREEN):
        for i, h in enumerate(H, 1):
            head(ws, (r, i), t if i == 1 else h, bg)
        ws.row_dimensions[r].height = 32
    def line(r, who, cd, on, g, bal, bold=False, bg=None):
        """g(码)＝借正贷负的发生额；bal＝预收余额"""
        w = lambda c, f, fm=MON, b=False: num(ws, f'{c}{r}', f'=IF({on},0,{f})' if on else '=' + f, fm, bold or b, bg)
        w('B', f'ROUND(C{r}+D{r}+E{r},2)', b=True); w('C', f'ROUND({CARDS(who, cd)},2)'); w('D', f'ROUND(SUMIFS(消_xj,消_co,{who},{cd("消")}),2)'); w('E', f'ROUND(SUMIFS(资_je,资_co,{who},资_gm,{AR},{cd("资")}),2)')
        w('F', f'ROUND({USE_(who, cd)},2)', b=True); w('G', f'ROUND({USE_(who, cd, ",消_ml,1")},2)'); w('H', f'ROUND(F{r}-G{r},2)'); w('I', f'SUMIFS(消_ft,消_co,{who},{cd("消")})', CNT); w('J', f'IF(I{r}=0,0,ROUND(F{r}/I{r},2))')
        inc = '(' + ''.join(f'-{g(k)}' for k in (31, 32, 33)) + ')'; q = lambda n: f'IF(ROUND({inc},2)=0,0,{n}/{inc})'
        w('K', f'ROUND({g(36)},2)'); w('L', q(g(36)), RATE); w('M', q(f'({g(34)}+{g(35)})'), RATE); w('N', q(f'({inc}-{g(34)}-{g(35)}-{g(36)}-{g(37)})'), RATE)
        net = f'({inc}' + ''.join(f'-{g(k)}' for k in (34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45)) + ')'
        w('O', f'ROUND({net},2)', b=True); w('P', q(net), RATE); w('Q', f'ROUND(-({bal}),2)'); w('R', f'COUNTIFS(卡_co,{who},卡_tp,"<=2",{cd("卡")})', CNT)
    heads(4, '月份')
    for m in range(1, 13):
        r = 4 + m; put(ws, f'A{r}', f'{m}月', h='center'); c = CL(4 + m); b = gx(bk, x, CARD, 'Q') + ''.join('+' + gx(bk, x, CARD, CL(4 + z)) for z in range(1, m + 1))
        line(r, who, lambda p, m=m: AT(p, m), f'OR({x}=0,{m}>看月)', lambda k, c=c: gx(bk, x, k, c), b)
    lab(ws, 'A17', '本年累计'); line(17, who, lambda p: IN_(p, '(年零+1)'), f'{x}=0', lambda k: gx(bk, x, k, 'T'), gx(bk, x, CARD, 'R'), True, SUB)
    for r0, t, cd, col in ((19, '="两家对照：本月（"&年度&"年"&看月&"月）"', lambda p: f'{p}_ym,看年月', 'S'), (25, '="两家对照：本年累计（1～"&看月&"月）"', lambda p: IN_(p, '(年零+1)'), 'T')):
        bar(ws, r0, 'A', 'R', t, GREEN); heads(r0 + 1, '公司')
        for i in range(1, NC + 2):
            r = r0 + 1 + i; put(ws, f'A{r}', f'=INDEX(公司全,{i})', bold=True, bg=SUB if i > NC else None); line(r, i if i <= NC else '">0"', cd, '', lambda k: gd(bk, i, k, col), gd(bk, i, CARD, 'R'), i > NC, SUB if i > NC else None)
    ws.freeze_panes = 'B5'
    return '$A$1:$R$29'


def member_list(bk):
    n = N_HYL; ws = sheet(bk.wb, '会员余额', '会员余额 · 每个会员卡里还剩多少', f'算到首页选的月底。卡里剩得多的排前面，最多列 {n} 人；余额是 0、也没有欠款的不列。没来的天数是红字＝超过【基础资料】写的天数。', [6, 20, 11, 14, 14, 14, 11, 14, 15, 13, 12, 10], '30561E')
    lab(ws, 'A3', '公司'); choose(ws, 'B3', first_co(NC + 1), '公司全'); x, cnt = aux(ws, 'O', [('公司', CO('$B$3')), ('几个', '=COUNT(会_键)')]); bk.name('会_公司', f'会员余额!{x}')
    say(ws, 'C3', f'={NAME_(x)}&"　"&TEXT(月末,"yyyy年m月d日")&"止　共 "&{cnt}&" 人"&IF({cnt}>{n},"　※ 只列前 {n} 人，合计是全部的","")')
    for i, h in enumerate(['序', '会员', '开卡公司', '手机', '储值余额\n(含赠送)', '其中实收\n(本金)', '次卡\n还剩几次', '次卡本金', '本金合计\n(预收账款)', '欠款', '最近一次\n到店', '几天\n没来了'], 1):
        head(ws, (4, i), h, GREEN)
    ws.row_dimensions[4].height = 32; lab(ws, 'A5', '合'); lab(ws, 'B5', '合计')
    for c in 'CDKL':
        put(ws, f'{c}5', None, bg=SUB)
    s = lambda k: f'IF({x}={NC + 1},SUM(会_{k}),SUMIF(会_co,{x},会_{k}))'
    for c, k in zip('EFGHJ', ('储额', '储金', '次数', '次金', '欠')):
        num(ws, f'{c}5', f'=ROUND({s(k)},2)', QTY if k == '次数' else MON, True, SUB, CUR)
    num(ws, 'I5', '=ROUND(F5+H5,2)', MON, True, SUB, CUR); st = Stamp(ws)
    for k in range(1, n + 1):
        r = 5 + k; j = f'$R{r}'; ws[f'R{r}'].value = f'=IF({k}>{cnt},0,MATCH(LARGE(会_键,{k}),会_键,0))'; t = lambda f, z='""': f'=IF({j}=0,{z},{f})'
        st(r, 1, t(str(k)), 'a', h='center'); st(r, 2, t(f'INDEX(会_名,{j})'), 'b'); st(r, 3, t(f'IF(INDEX(会_co,{j})=0,"没选公司",INDEX(公司表,INDEX(会_co,{j})))'), 'c', h='center'); st(r, 4, t(f'INDEX(员_sj,{j})'), 'c')
        for i, q in zip((5, 6, 7, 8, 10), ('储额', '储金', '次数', '次金', '欠')):
            st(r, i, t(f'INDEX(会_{q},{j})', '0'), 'q' if i == 7 else 'm', fmt=QTY if i == 7 else MON, h='right')
        st(r, 9, f'=ROUND(F{r}+H{r},2)', 'mb', fmt=MON, h='right', bold=True); st(r, 11, t(f'IF(INDEX(会_末日,{j})=0,"还没来过",INDEX(会_末日,{j}))'), 'd', fmt=DAY, h='center'); st(r, 12, t(f'IF(INDEX(会_末日,{j})=0,"",MIN(月末,末录日)-INDEX(会_末日,{j}))'), 'n', fmt='0', h='center')
    dim(ws, f'E6:J{5 + n}', '$B6'); ws.conditional_formatting.add(f'L6:L{5 + n}', FormulaRule(formula=['AND(ISNUMBER(L6),L6>参_沉睡)'], font=RED, fill=WARN)); hide(ws, 'R'); ws.freeze_panes = 'C6'; ws.print_title_rows = '3:4'


def member_statement(bk):
    n = N_HYD; ws = sheet(bk.wb, '会员对账单', '会员对账单 · 一个会员从头到尾每一笔', f'选会员（或直接打名字）。会员问「我卡里还剩多少」就看这张，可以打印。最多列 {n} 笔。', [6, 12, 34, 14, 13, 13, 14, 10, 10, 11, 12, 13, 12], '30561E')
    bk.name('选会员', bk.wb.defined_names['员_mc'].attr_text); lab(ws, 'A3', '会员'); choose(ws, 'B3', None, '选会员', show=False); ws.merge_cells('B3:C3'); ws['C3'].border = BOX; lab(ws, 'D3', '算到哪一天 →'); choose(ws, 'E3', None, None, DAYIN)
    x, hi, cnt = aux(ws, 'P', [('会员', '=IF($B$3="",0,IFERROR(MATCH($B$3,员_mc,0),0))'), ('到', '=IF(N($E$3)>0,$E$3,月末)'), ('几笔', '=' + '+'.join(f'COUNTIF({p}_dz,">0")' for p in ('卡', '消', '资', '分')))]); bk.name('会_序', f'会员对账单!{x}'); bk.name('会_止', f'会员对账单!{hi}')
    say(ws, 'F3', f'=IF($B$3="","← 先选一个会员",IF({x}=0,"※ 会员没登记","开卡公司："&INDEX(公司表,MAX(1,INDEX(员_co,{x})))&"　共 "&{cnt}&" 笔"&IF({cnt}>{n},"　※ 只列前 {n} 笔（下面的余额是全部的）","")))')
    f2 = lambda p, am, k, *v: '+'.join(f'SUMIFS({p}_{am},{p}_dz,">0",{p}_{k},{y})' for y in v); f1 = lambda p, am: f'SUMIF({p}_dz,">0",{p}_{am})'      # 余额从取数表加，不看列出来几笔
    say(ws, 'A4', f'=IF({x}=0,"",TEXT({hi},"yyyy年m月d日")&"止　储值卡还剩 "&TEXT({f2("卡", "f", "tp", 1, 3)}-({f2("消", "q", "fm", 2, 6)}),"#,##0.00")&" 元　次卡还剩 "&ROUND({f2("卡", "f", "tp", 2, 4)}-({f2("消", "q", "fm", 3, 7)}),2)&" 次　还欠我们 "&TEXT({f1("卡", "qk")}+{f1("消", "gz")}-{f1("资", "je")}+{f1("分", "rj")},"#,##0.00")&" 元")', color=CUR, size=11)
    for a, b, t in (('A', 'D', None), ('E', 'G', '储值卡（元，含赠送）'), ('H', 'J', '次卡（次）'), ('K', 'L', '欠款（元）')):
        for i in range(CI(a), CI(b) + 1):
            head(ws, (5, i), None, GREEN)
        if t:
            ws.merge_cells(f'{a}5:{b}5'); ws[f'{a}5'].value = t
    for i, h in enumerate(['序', '日期', '做了什么', '单号', '存进', '用掉', '还剩', '买了', '用掉', '还剩', '增加(减还款)', '还欠', '当场收钱'], 1):
        head(ws, (6, i), h, GREEN)
    head(ws, 'M5', None, GREEN); Z, T, J = merged(ws, n, 7, ['卡_dz', '消_dz', '资_dz', '分_dz'], 'S', cnt); st = Stamp(ws); name = lambda p, j: f'IF(INDEX({p}_px,{j})=0,"",INDEX(货品表,INDEX({p}_px,{j})))'
    ways = 'CHOOSE(INDEX(消_fm,{0}),' + ','.join(f'"{f}"' for f in FF) + ')'
    for k in range(1, n + 1):
        r = 6 + k; q, t, j = f'${Z}{r}', f'${T}{r}', f'${J}{r}'; I = lambda p, c: f'INDEX({p}_{c},{j})'
        pick = lambda a, b, c, d, z='""': f'=IF({q}=0,{z},IF({t}=1,{a},IF({t}=2,{b},IF({t}=3,{c},{d}))))'; card, times = f'OR({I("消", "fm")}=2,{I("消", "fm")}=6)', f'OR({I("消", "fm")}=3,{I("消", "fm")}=7)'; ci = f'OR({I("卡", "tp")}=2,{I("卡", "tp")}=4)'
        fs = [(f'=IF({q}=0,"",{k})', '0', 'center'), (f'=IF({q}=0,"",IF(INT({q}/10^6)=0,"期初",INT({q}/10^6)))', DAY, 'center'),
              (pick(f'CHOOSE({I("卡", "tp")},"充储值卡","买次卡：","启用前的储值","启用前的次卡：")&{name("卡", j)}', f'{name("消", j)}&IF({I("消", "sl")}=0,""," × "&{I("消", "sl")})&"（"&{ways.format(j)}&"）"', f'"还欠款　"&{I("资", "zy")}', I('分', 'zy')), None, 'left'), (pick(I('卡', 'dh'), I('消', 'dh'), '""', '""'), None, 'center'),
              (pick(f'IF({ci},0,{I("卡", "f")})', '0', '0', '0'), MON, 'right'), (pick('0', f'IF({card},{I("消", "q")},0)', '0', '0'), MON, 'right'), (f'=IF({q}=0,"",ROUND(N(G{r - 1})+E{r}-F{r},2))', BAL, 'right'),
              (pick(f'IF({ci},{I("卡", "f")},0)', '0', '0', '0'), QTY, 'right'), (pick('0', f'IF({times},{I("消", "q")},0)', '0', '0'), QTY, 'right'), (f'=IF({q}=0,"",ROUND(N(J{r - 1})+H{r}-I{r},2))', '0.##;[Red]-0.##;0', 'right'),
              (pick(I('卡', 'qk'), I('消', 'gz'), f'-{I("资", "je")}', I('分', 'rj')), MON, 'right'), (f'=IF({q}=0,"",ROUND(N(L{r - 1})+K{r},2))', BAL, 'right'), (pick(I('卡', 'sr'), I('消', 'xj'), I('资', 'je'), '0'), MON, 'right')]
        for i, (f, fm, h) in enumerate(fs, 1):
            st(r, i, f, i, fmt=fm, h=h)
    # 右边：次卡按项目还剩几次
    bar(ws, 5, 'O', 'P', None, GREEN); ws.column_dimensions['O'].width = 24; ws.column_dimensions['N'].width = 2.5
    ws.freeze_panes = 'A7'; ws.print_title_rows = '1:6'
    return None


def card_items(bk):
    """会员对账单右边：选的会员，次卡每个项目还剩几次"""
    ws = bk.wb['会员对账单']; b = bk.wb['取_基础']; c, d = CL(bk.next), CL(bk.next + 1); bk.next += 2; head(b, f'{c}4', '选的会员次卡剩'); head(b, f'{d}4', '第几个')
    for r in range(T0, T0 + N_HP):
        i = r - 4; b[f'{c}{r}'].value = f'=IF(OR(会_序=0,{bk.base["货品表"]}{r}=""),0,ROUND(SUMIFS(卡_f,卡_cm,会_序,卡_px,{i},卡_rq,"<="&会_止)-SUMIFS(消_q,消_cm,会_序,消_px,{i},消_rq,"<="&会_止),2))'; b[f'{d}{r}'].value = f'=N({d}{r - 1})+IF({c}{r}<>0,1,0)'
    bk.name('次_剩', f'取_基础!${c}${T0}:${c}${T0 + N_HP - 1}'); bk.name('次_第几', f'取_基础!${d}${T0}:${d}${T0 + N_HP - 1}')
    head(ws, 'O5', '次卡：每个项目', GREEN); head(ws, 'P5', None, GREEN); head(ws, 'O6', '项目', GREEN); head(ws, 'P6', '还剩几次', GREEN); ws.column_dimensions['P'].width = 11
    for k in range(1, 16):
        r = 6 + k; f = f'IF({k}>MAX(次_第几),"",INDEX({{}},MATCH({k},次_第几,0)))'; put(ws, f'O{r}', '=' + f.format('货品表')); num(ws, f'P{r}', '=' + f.format('次_剩'), '0.##;[Red]-0.##;0', True)


def ranked(ws, n, r0, m, col, vals, key, cond):
    """右边藏的算数区：m 个对象每个一行（vals：[公式(i)]），按 key 从大到小排。回传：(第 k 名是第几个的栏, 各值的栏, 几个)"""
    c0 = CI(col); V = [CL(c0 + i) for i in range(len(vals))]; K, J = CL(c0 + len(vals)), CL(c0 + len(vals) + 1); a, z = r0, r0 + m - 1
    for i in range(1, m + 1):
        r = r0 + i - 1; me = [f'${c}{r}' for c in V]
        for c, f in zip(V, vals):
            ws[f'{c}{r}'].value = f'=IF({cond(i)},0,{f(i)})'
        ws[f'{K}{r}'].value = f'=IF(OR({cond(i)},AND({",".join(q + "=0" for q in me)})),"",{key(me)}-{i}/10^6)'
    for k in range(1, n + 1):
        ws[f'{J}{r0 + k - 1}'].value = f'=IF({k}>COUNT(${K}${a}:${K}${z}),0,MATCH(LARGE(${K}${a}:${K}${z},{k}),${K}${a}:${K}${z},0))'
    hide(ws, *V, K, J)
    return J, [f'${c}${a}:${c}${z}' for c in V], f'COUNT(${K}${a}:${K}${z})'


def staff(bk):
    n = N_YG; ws = sheet(bk.wb, '员工业绩', '员工业绩 · 谁做了多少、提了多少', '业绩按消耗算。一单有几个人做：服务、产品业绩算给「人员 1」，提成每个人按自己的比例；开卡业绩两个人卖的各算一半。', [6, 13, 11, 12] + [14] * 5 + [9, 9] + [13] * 4 + [14], '7030A0')
    lab(ws, 'A3', '公司'); choose(ws, 'B3', first_co(NC + 1), '公司全'); lab(ws, 'C3', '期间 →'); choose(ws, 'D3', '本月', PERIOD); x, lo = aux(ws, 'S', [('公司', CO('$B$3')), ('期间起', LOW('$D$3'))])
    H = ['名次', '姓名', '公司', '岗位', '业绩合计', '服务项目', '产品', '开卡、充值', '占全店\n(服务+产品)', '主做\n客次', '参与\n单数', '项目提成', '产品提成', '开卡提成', '提成合计', '工资表里\n记的提成']
    for i, h in enumerate(H, 1):
        head(ws, (4, i), h, PURPLE)
    ws.row_dimensions[4].height = 32; tm = lambda p: IN_(p, lo); W3 = lambda k, i, ex='': '+'.join(f'SUMIFS(消_t{q},消_w{q},{i},{tm("消")}{ex})' for q in (1, 2, 3))
    GT1 = ',消_ml,">1"'
    vals = [lambda i: f'ROUND(SUMIFS(消_sr,消_w1,{i},消_fm,"<6",消_ml,1,{tm("消")}),2)', lambda i: f'ROUND(SUMIFS(消_sr,消_w1,{i},消_fm,"<6",消_ml,">1",{tm("消")}),2)', lambda i: f'ROUND(SUMIFS(卡_yj,卡_w1,{i},{tm("卡")})+SUMIFS(卡_yj,卡_w2,{i},{tm("卡")}),2)', lambda i: f'SUMIFS(消_ft,消_w1,{i},{tm("消")})', lambda i: '+'.join(f'COUNTIFS(消_w{q},{i},消_fm,"<6",{tm("消")})' for q in (1, 2, 3)),
            lambda i: f'ROUND({W3("t", i, ",消_ml,1")},2)', lambda i: f'ROUND({W3("t", i, GT1)},2)', lambda i: f'ROUND(SUMIFS(卡_t1,卡_w1,{i},{tm("卡")})+SUMIFS(卡_t2,卡_w2,{i},{tm("卡")}),2)', lambda i: f'ROUND(SUMIFS(薪_t1,薪_wx,{i},{tm("薪")})+SUMIFS(薪_t2,薪_wx,{i},{tm("薪")})+SUMIFS(薪_t3,薪_wx,{i},{tm("薪")}),2)']
    J, V, cnt = ranked(ws, n, 6, N_YG, 'W', vals, lambda v: f'{v[0]}+{v[1]}+{v[2]}', lambda i: f'OR({x}=0,INDEX(员工表,{i})="",AND({x}<={NC},INDEX(员工公司,{i})<>{x}))')
    say(ws, 'E3', f'={NAME_(x)}&"　"&{SPAN("$D$3")}&"　共 "&{cnt}&" 人"'); lab(ws, 'A5', '合'); lab(ws, 'B5', '合计'); put(ws, 'C5', None, bg=SUB); put(ws, 'D5', None, bg=SUB); total(ws, 5, 'EFGHLMNOP', 6, 5 + n); num(ws, 'I5', None, bg=SUB); num(ws, 'J5', f'=SUM(J6:J{5 + n})', CNT, True, SUB, CUR); num(ws, 'K5', f'=SUM(K6:K{5 + n})', CNT, True, SUB, CUR); st = Stamp(ws)
    for k in range(1, n + 1):
        r = 5 + k; j = f'${J}{r}'; t = lambda f, z='""': f'=IF({j}=0,{z},{f})'; v = lambda i: t(f'INDEX({V[i]},{j})', '0')
        for i, f in enumerate((str(k), f'INDEX(员工表,{j})', f'INDEX(公司表,MAX(1,INDEX(员工公司,{j})))', f'INDEX(员工岗位,{j})'), 1):
            st(r, i, t(f), i, h='center')
        st(r, 5, f'=ROUND(F{r}+G{r}+H{r},2)', 'mb', fmt=MON, h='right', bold=True)
        for c, i in ((6, 0), (7, 1), (8, 2), (12, 5), (13, 6), (14, 7), (16, 8)):
            st(r, c, v(i), 'm', fmt=MON, h='right')
        st(r, 9, f'=IF($F$5+$G$5=0,0,(F{r}+G{r})/($F$5+$G$5))', 'p', fmt=RATE, h='right'); st(r, 10, v(3), 'n', fmt=CNT, h='right'); st(r, 11, v(4), 'n'); st(r, 15, f'=ROUND(L{r}+M{r}+N{r},2)', 'mb')
    dim(ws, f'E6:P{5 + n}', '$B6'); ws.conditional_formatting.add(f'P6:P{5 + n}', FormulaRule(formula=['ABS(O6-P6)>0.05'], font=RED, fill=WARN)); ws.freeze_panes = 'C6'; ws.print_title_rows = '3:4'


def items(bk):
    n = N_XM; ws = sheet(bk.wb, '项目分析', '项目分析 · 哪个项目、产品最赚钱', '收入按消耗算；产品成本是移动加权平均。服务项目用的耗材在【利润表】「耗材领用」里，这里没有分到每个项目。', [6, 24, 9, 12, 11, 15, 10, 14, 14, 15, 11, 13, 13, 13, 13], '7030A0')
    lab(ws, 'A3', '公司'); choose(ws, 'B3', first_co(NC + 1), '公司全'); lab(ws, 'C3', '期间 →'); choose(ws, 'D3', '本月', PERIOD); x, lo, who = aux(ws, 'R', [('公司', CO('$B$3')), ('期间起', LOW('$D$3')), ('哪家', None)]); ws[who.replace('$', '')].value = WHO(x); tm = lambda p: IN_(p, lo)
    for i, h in enumerate(['名次', '项目、产品', '类型', '大类', '数量', '收入', '占比', '提成', '产品成本', '毛利\n(减提成、成本)', '毛利率', '平均单价', '收款、挂账', '扣储值、次卡', '赠送\n(数量)'], 1):
        head(ws, (4, i), h, PURPLE)
    ws.row_dimensions[4].height = 32; q = lambda c, i, ex: f'SUMIFS(消_{c},消_px,{i},消_co,{who},消_fm,{ex},{tm("消")})'
    vals = [lambda i: f'ROUND({q("sl", i, chr(34) + "<6" + chr(34))},4)', lambda i: f'ROUND({q("sr", i, chr(34) + "<6" + chr(34))},2)', lambda i: 'ROUND(' + '+'.join(q(f't{z}', i, '"<6"') for z in (1, 2, 3)) + ',2)', lambda i: 'ROUND(' + '+'.join(f'IF(AND({x}<={NC},{x}<>{z}),0,SUMIFS(库_uv,库_g,{z * 1000 + i},库_t,30,{tm("库")}))' for z in FR) + ',2)',
            lambda i: f'ROUND({q("sr", i, 1)}+{q("sr", i, 4)},2)', lambda i: f'ROUND({q("sr", i, 2)}+{q("sr", i, 3)},2)', lambda i: f'ROUND({q("sl", i, 5)},4)']
    J, V, cnt = ranked(ws, n, 6, N_HP, 'V', vals, lambda v: v[1], lambda i: f'OR({x}=0,INDEX(货品表,{i})="")')
    say(ws, 'E3', f'={NAME_(x)}&"　"&{SPAN("$D$3")}&"　共 "&{cnt}&" 种"&IF({cnt}>{n},"　※ 只列前 {n} 种","")'); lab(ws, 'A5', '合'); lab(ws, 'B5', '合计')
    for c in 'CDEGKLO':
        put(ws, f'{c}5', None, bg=SUB)
    total(ws, 5, 'FHIJMN', 6, 5 + n); num(ws, 'K5', '=IF(F5=0,0,J5/F5)', RATE, True, SUB, CUR); st = Stamp(ws)
    for k in range(1, n + 1):
        r = 5 + k; j = f'${J}{r}'; t = lambda f, z='""': f'=IF({j}=0,{z},{f})'; v = lambda i: t(f'INDEX({V[i]},{j})', '0')
        for i, f in enumerate((str(k), f'INDEX(货品表,{j})', f'INDEX(货品类,{j})', f'INDEX(货品大类,{j})'), 1):
            st(r, i, t(f), i, h='left' if i == 2 else 'center')
        for c, i, fm in ((5, 0, QTY), (6, 1, MON), (8, 2, MON), (9, 3, MON), (13, 4, MON), (14, 5, MON), (15, 6, QTY)):
            st(r, c, v(i), 'q' if fm == QTY else 'm' + str(c == 6), fmt=fm, h='right', bold=c == 6)
        st(r, 7, f'=IF($F$5=0,0,F{r}/$F$5)', 'p', fmt=RATE, h='right'); st(r, 10, f'=ROUND(F{r}-H{r}-I{r},2)', 'mTrue'); st(r, 11, f'=IF(F{r}=0,0,J{r}/F{r})', 'p'); st(r, 12, f'=IF(E{r}=0,0,ROUND(F{r}/E{r},2))', 'mFalse')
    dim(ws, f'E6:O{5 + n}', '$B6'); ws.freeze_panes = 'C6'; ws.print_title_rows = '3:4'


def build_views(bk):
    R, a = bk.bs, {}; a['利润表'] = income(bk); a['资产负债表'] = balance(bk); a['经营分析'] = monthly(bk); member_list(bk); member_statement(bk); card_items(bk); staff(bk); items(bk)
    a['工资汇总'] = wages(bk, [('底薪', 'dg'), ('项目提成', 't1'), ('产品提成', 't2'), ('开卡提成', 't3'), ('业绩奖励', 'jl'), ('保底补足', 'bb'), ('补贴', 'bt'), ('扣款', 'kk'), ('应发工资', 'yf'), ('个人社保', 'gs'), ('个税', 'ge'), ('实发工资', 'sf'), ('公司社保', 'qs'), ('公司总成本', 'zc')], '选公司。提成是录入本【工资表】按消费、开卡自动带的；付工资录在【资金流水】「发放工资提成」。')
    stock_view(bk, [('采购入库', 10), ('调进来', 21), ('卖出', 30), ('领用、盘点、调出', 20)]); party(bk, '供应商往来', '供应商往来 · 还欠谁多少钱', '选公司。进货录在【进货领用】，付款录在【资金流水】「付供应商货款」。付款先抵最早的货；红字是超过 90 天的。')
    a['资金汇总'] = funds(bk); I = lambda p, c, j: f'INDEX({p}_{c},{j})'
    q = lambda k, am: f'SUMIF({k},">0",{am})'
    detail(bk, [('资_zd', lambda j: f'IF({I("资", "lb", j)}=0,"没选类别",INDEX(类别表,{I("资", "lb", j)}))', lambda j: I('资', 'zy', j), lambda j: f'IF({I("资", "dh", j)}>0,INDEX(账户表,{I("资", "dh", j)}),IF({I("资", "mx", j)}>0,INDEX(员_mc,{I("资", "mx", j)}),{I("资", "dw", j)}))', lambda j: I('资', 'sr', j), lambda j: I('资', 'zc', j)),
                ('资_ze', lambda j: '"内部转账"', lambda j: I('资', 'zy', j), lambda j: f'INDEX(账户表,{I("资", "zx", j)})', lambda j: I('资', 'zc', j), lambda j: I('资', 'sr', j)),
                ('卡_zd', lambda j: f'IF({I("卡", "tp", j)}=1,"充储值卡","买次卡")', lambda j: f'"开卡充值 "&{I("卡", "dh", j)}', lambda j: f'IF({I("卡", "mx", j)}=0,"",INDEX(员_mc,{I("卡", "mx", j)}))', lambda j: I('卡', 'sr', j), lambda j: '0'),
                ('消_zd', lambda j: f'IF({I("消", "fm", j)}>=6,"退卡","到店消费")', lambda j: f'IF({I("消", "px", j)}=0,"退储值",INDEX(货品表,{I("消", "px", j)}))&" "&{I("消", "dh", j)}', lambda j: f'IF({I("消", "mx", j)}=0,"散客",INDEX(员_mc,{I("消", "mx", j)}))', lambda j: f'MAX(0,{I("消", "xj", j)})', lambda j: f'MAX(0,-{I("消", "xj", j)})')],
           [f'{q("资_zd", "资_sr")}+{q("资_ze", "资_zc")}+{q("卡_zd", "卡_sr")}+SUMIFS(消_xj,消_zd,">0",消_xj,">0")', f'{q("资_zd", "资_zc")}+{q("资_ze", "资_sr")}-SUMIFS(消_xj,消_zd,">0",消_xj,"<0")'])
    assets_view(bk, bk.caps_gd)
    bs = lambda t, e=1: lambda i: f'_资负!{bk.bcol(i, e)}{R[t]}'; pl = lambda t, y=0: lambda i: f'利润表!{CL(4 + i + y * (NC + 1))}{bk.pl_row[t]}'; row = lambda i: 20 + i
    over = [('资金余额', lambda i: f'ROUND({bs("货币资金")(i)}+{bs("平台待结算款")(i)},2)'), ('本月现金业绩', lambda i: f'经营分析!B{row(i)}'), ('本月收入\n(消耗业绩)', pl('一、营业收入')), ('本月净利润', pl('四、净利润')), ('本年收入', pl('一、营业收入', 1)), ('本年净利润', pl('四、净利润', 1)), ('卡里还剩\n(欠会员的)', bs('预收账款（会员卡余额）')), ('会员欠款', bs('应收账款（会员欠款）')), ('存货', bs('存货')), ('欠供应商', bs('应付账款'))]
    ti = 'ROUND(' + '+'.join([f'SUMIFS(消_t{q},消_ym,看年月)' for q in (1, 2, 3)] + [f'SUMIFS(卡_t{q},卡_ym,看年月)' for q in (1, 2)]) + '-' + '-'.join(f'SUMIFS(薪_t{q},薪_ym,看年月)' for q in (1, 2, 3)) + ',2)'
    vip = f'ABS(SUM(会_储金)+SUM(会_次金)-_资负!{bk.bcol(NC + 1, 1)}{R["预收账款（会员卡余额）"]})+ABS(SUM(会_欠)-_资负!{bk.bcol(NC + 1, 1)}{R["应收账款（会员欠款）"]})'
    checks = [('每个会员加起来等于报表', f'=IF({vip}<0.05,"✔ 对得上","※ 差 "&TEXT({vip},"#,##0.00"))', '【会员余额】的本金合计＝资产负债表「预收账款」，欠款＝「应收账款」。对不上多半是【其他分录】直接记了预收账款，或会员行被删了。'),
              ('有没有卡被扣成负数', '=IF(COUNTIF(会_储额,"<-0.004")+COUNTIF(会_次数,"<-0.004")=0,"✔ 没有","※ 有 "&(COUNTIF(会_储额,"<-0.004")+COUNTIF(会_次数,"<-0.004"))&" 张")', '到录入本【会员档案】看余额是红字的会员：多半是充值漏录，或扣错了人。'),
              ('这个月的提成都进工资表了', f'=IF(ABS({ti})<0.05,"✔ 都进了",IF({ti}>0,"△ 还有 ","※ 多了 ")&TEXT(ABS({ti}),"#,##0.00")&" 元")', '△＝这个月有提成的人，录入本【工资表】还没有他那一行。月底做工资时加上就好。'),
              ('库存够不够出', '=IF(SUMIFS(库_qq,库_ym,"<="&看年月)=0,"✔ 够","※ 有 "&SUMIFS(库_qq,库_ym,"<="&看年月)&" 笔不够")', '到【进销存】看期末数量是红字的：多半是进货漏录、日期晚了，或名称选错。补录以后成本自动重算。')]
    a['首页'] = home(bk, '美容美发财务 · 报表本', '先选年份、月份，所有报表一起变。录入本存好盘之后，点「数据 → 编辑链接 → 更新值」就是最新的数。', over, checks, [(s, m) for s, m in bk.mir.items()] + [('会员余额计算', '_会员'), ('库存流水', '_库存')])
    a['报表说明'] = guide(bk, [USE,
        ('二、每张表看什么', [('利润表', '选公司', '本月、本年累计、两家对照、1～12 月。'), ('资产负债表', '选公司', '左边一家公司可以打印，右边两家对照；合计把两家互相欠的钱抵掉了。'), ('经营分析', '选公司', '现金业绩、消耗业绩、客次、客单价、人工占比、每个月卡里还剩多少。'), ('会员余额', '选公司', '每个会员储值、次卡还剩多少，多久没来了。'), ('会员对账单', '选会员', '从头到尾每一笔充值、消费、还款，右边是每个次卡项目还剩几次。'), ('员工业绩', '选公司、期间', '服务、产品、开卡业绩和提成，按业绩排名。'), ('项目分析', '选公司、期间', '每个项目、产品的数量、收入、提成、毛利。'), ('工资汇总', '选公司', '这个月每个人的工资；每个月应发、已付、还欠。'), ('进销存', '选公司、期间', '产品、耗材的进、卖、领用、剩余，数量和金额。'), ('供应商往来', '选公司', '每个供应商欠多少、欠了多久。'), ('资金汇总、账户明细', '选期间、账户', '经营、投融资、内部转账分开；账户明细一笔一笔跟银行、微信对账。'), ('资产折旧', '选公司', '设备折旧、装修摊销。')]),
        ('三、数字怎么来', [('收入什么时候算', '做了服务、卖了产品才算', '会员充值、买次卡收的钱先记「预收账款」（欠会员的服务）；到店扣卡时才变成收入。所以现金业绩和收入不一样是正常的。'), ('扣卡算多少收入', '按这张卡实际收的钱', '例：充 1,000 送 200，卡里 1,200。扣 120 元，收入算 120 × 1000 ÷ 1200 ＝ 100。先充的先扣。次卡一样：1,000 元买 10 次，每次算 100。送的服务、产品收入是 0。'), ('提成', '【基础资料】每个项目的提成比例 × 员工系数', '比例小于 1 是百分比，1 以上是每次多少元。按确认收入算还是按卡扣金额算，在【基础资料】「提成基数」改。开卡提成按实收＋欠款 × 公司的开卡提成比例。'), ('在另一家店扣卡、收钱', '自动记两家往来', '收入算做服务的那家店；卡是另一家开的，就是那家欠这家的钱。资产负债表「应收／应付内部公司」就是这个，合计时抵掉。'), ('产品、耗材成本', '移动加权平均', '每家公司每个产品分开算。先卖后进货的，进货时自动补进成本。领用耗材、盘亏算「耗材领用、盘亏」。'), ('金额都是含税的', '不拆进项税、销项税', '录多少算多少。增值税实际缴的时候录资金流水，算「税金及附加」。'), ('未分配利润', '期初倒算＋净利润－分红', '期初＝资产－负债－实收资本。第一年的「本年累计」从启用日期开始算。')]),
        ('四、怎么扩充', [('取数快满了', '首页第三段会提醒', '照提示取消隐藏那张表，选最后一整行复制，往下粘贴几千行，再隐藏。会员档案满了要铺两张：「取_会员」和「_会员」。'), ('清单只列前几百笔', '', f'账户明细 {N_ZM} 笔、会员余额 {N_HYL} 人、会员对账单 {N_HYD} 笔、项目 {N_XM} 种。超过会提醒，合计不受影响。')])])
    return finish(bk, a)
