"""科目余额表、记账凭证、凭证打印。
_发生：每个科目的 本月、本年 借方／贷方发生额（跟 _账 用同一份 bk.gl），再加上自动结转损益。
_凭证：看的那个月，资金、费用、采购、买设备、其他分录一行一张（bk.vsrc）。_汇总凭证：业务收入、工资、折旧……每月一张（bk.sums），最后是结转损益。
两边各算各的，加起来一定要相等（首页有检查）。借贷方向：资金流水收入在借、支出在贷，汇兑损益亏的在借、赚的在贷（bk.flip）；其他的方向固定，退款、冲减就是红字（负数）。

行业加一种每月汇总的凭证：bk.sums.append((凭证摘要, [分录, …]))，分录是下面几种（都是「看的那个月」的合计，0 的不列）：
  ('码', 前缀, 科目码栏, 金额栏, 1 借/-1 贷, {科目码…})         一个科目一行
  ('单位', 前缀, 往来键栏, 金额栏, 1/-1, 第几边)                 一个单位一行（应收、应付……）
  ('账户', 前缀, 账户序栏, 金额栏, 1/-1)                         一个资金账户一行
  ('式', 科目码, 明细文字公式, 金额公式, 1/-1)                   自己写公式"""
from kit_v import *
from openpyxl.worksheet.pagebreak import Break

LP = 8                                                              # 一页凭证几行
KN = [k for k, *_ in KMB]; KP = {k: i + 1 for i, k in enumerate(KN)}
PLK = list(PLC)
LPL = [k for k in PLK if k not in INC]
AMT = '#,##0.00;[Red]-#,##0.00;'
MO = lambda p, y='ym': f'{p}_{y},看年月'
YR = lambda p, y='ym': f'{p}_{y},">"&年零,{p}_{y},"<="&看年月'
KMN = lambda x: f'INDEX(科序,{m1(x)})'                                        # 系统的码 → 【基础资料】会计科目那一块第几行


def turnover(bk):
    ws = bk.hidden('_发生', '每个科目：本月、本年的借方、贷方发生额；右边含自动结转损益'); R = {k: 4 + KP[k] for k in KN}; bk.trow = R
    for i, t in enumerate(['码', '科目', '本月借', '本月贷', '本年借', '本年贷', '本月借(结转后)', '本月贷(结转后)', '本年借(结转后)', '本年贷(结转后)', '月初', '月底', '差'], 1):
        head(ws, (4, i), t)
    s = bk.wb['取_基础']; c = CL(bk.next); bk.next += 1; head(s, f'{c}4', '科目码在第几行')
    for k in range(1, max(KN) + 1):
        s[f'{c}{4 + k}'].value = KP.get(k, 0)
    bk.name('科序', f'取_基础!${c}$5:${c}${4 + max(KN)}')
    def sides(k, cd, dep):
        D_, C_ = [], []; S = lambda p, am, key, q, ex='', y='ym': f'SUMIFS({p}_{am},' + ('' if isinstance(key, int) else f'{p}_{key},{q},') + f'{cd(p, y)}{ex})'
        for p, key, am, sg, codes in bk.gl:
            if k not in codes:
                continue
            if (p, am) in bk.flip:
                a, b = '+' + S(p, am, key, k, f',{p}_{am},">0"'), '-' + S(p, am, key, k, f',{p}_{am},"<0"'); (D_ if sg > 0 else C_).append(a); (C_ if sg > 0 else D_).append(b)
            else:
                (D_ if sg > 0 else C_).append('+' + S(p, am, key, k))
        rv = {'j1': '13+看月|12+看月', 'j2': '13+看月|13'}[dep].split('|'); hs = lambda q: f'(SUMPRODUCT((汇_码={q})*(INDEX(汇_差,0,{rv[0]})-INDEX(汇_差,0,{rv[1]}))))'      # 月底调汇：资产在借、负债在贷（少了的是红字）
        if k in REVK:
            (D_ if REVK[k] > 0 else C_).append('+' + hs(k))
        if k == 50:
            net = ''.join(('+' if s > 0 else '-') + hs(q) for q, s in REVK.items()).lstrip('+')         # 赚的在贷、亏的在借；本年＝每个月自己算（汇兑 R 栏）再加
            D_.append(f'+MAX(0,-({net}))' if dep == 'j1' else '-SUMIF(汇兑!$R$6:$R$17,"<0")'); C_.append(f'+MAX(0,{net})' if dep == 'j1' else '+SUMIF(汇兑!$R$6:$R$17,">0")')
        zp = lambda am, q: '+' + S('固', am, 'lx', q, '', 'zp') if q else f'+SUMIFS(固_{am},{cd("固", "zp")})'
        if k in (FA, *NETS):
            D_.append('+' + S('固', 'yv', 'lx', k)); C_.append(zp('yv', k))
        if k in NETS:
            C_ += ['-' + zp('zc', k)[1:], f'+SUMIF(固_lx,{k},固_{dep})']
        if k == AD:
            C_.append(f'+SUMIF(固_lx,{FA},固_{dep})'); D_.append(zp('zc', FA))
        if k in set(YT_GD.values()) | {C_ADM}:
            D_.append(f'+SUMIF(固_ut,{k},固_{dep})')
        if k == C_LOSS:
            D_ += [zp('yv', None), '-' + zp('zc', None)[1:]]
        return ['=ROUND(' + (''.join(x).lstrip('+') or '0') + ',2)' for x in (D_, C_)]
    gl = lambda k, c: gd(bk, k, c); inc = [k for k in PLK if k in INC]; sm = lambda ks, a, b: '(' + '+'.join(f'{a}{R[k]}-{b}{R[k]}' for k in ks) + ')'
    for k in KN:
        r = R[k]; ws[f'A{r}'].value, ws[f'B{r}'].value = k, CODES.get(k) or '本年利润'
        (ws[f'C{r}'].value, ws[f'D{r}'].value), (ws[f'E{r}'].value, ws[f'F{r}'].value) = sides(k, MO, 'j1'), sides(k, YR, 'j2')
        P = f'({sm(inc, "F", "E")}-{sm(LPL, "E", "F")})'; end = lambda s_: f'IF(看月=12,MAX(0,{s_}{P}),0)'           # P＝本年利润；12 月转到利润分配
        if k == 50:                                                 # 汇兑损益两边都会有：结转的是净额，赚的月份结转在借、亏的月份结转在贷
            X = dict(G=f'MAX(C{r},D{r})', H=f'MAX(C{r},D{r})', I=f'E{r}+SUMIF(汇兑!$S$6:$S$17,">0")', J=f'F{r}-SUMIF(汇兑!$S$6:$S$17,"<0")', K='0', L='0')
        elif k in PLK:
            o, w = ('D', 'F') if k in INC else ('C', 'E'); X = dict(G=o + str(r), H=o + str(r), I=w + str(r), J=w + str(r), K='0', L='0')
        elif k == BNL:
            X = dict(G=f'{sm(LPL, "C", "D")}+{end("")}', H=f'{sm(inc, "D", "C")}+{end("-")}', I=f'{sm(LPL, "E", "F")}+{end("")}', J=f'{sm(inc, "F", "E")}+{end("-")}', K='+'.join(f'{gl(q, "T")}-{gl(q, "S")}' for q in PLK), L='IF(看月=12,0,' + '+'.join(gl(q, 'T') for q in PLK) + ')')
        elif k == DIV:
            was = f'-取_期初!$B${QR["未分配利润"]}+' + '+'.join(gl(q, 'Q') for q in PLK); X = dict(G=f'C{r}+{end("-")}', H=f'D{r}+{end("")}', I=f'E{r}+{end("-")}', J=f'F{r}+{end("")}', K=f'{gl(k, "R")}-{gl(k, "S")}{was}', L=f'{gl(k, "R")}{was}+IF(看月=12,{"+".join(gl(q, "T") for q in PLK)},0)')
        else:
            X = dict(G=f'C{r}', H=f'D{r}', I=f'E{r}', J=f'F{r}', K=f'{gl(k, "R")}-{gl(k, "S")}', L=gl(k, 'R'))
        for c, f in X.items():
            ws[f'{c}{r}'].value = f'=ROUND({f},2)'
        ws[f'M{r}'].value = f'=ROUND(ABS(K{r}+G{r}-H{r}-L{r}),2)'
    bk.tcol = lambda c: f'_发生!${c}$5:${c}${4 + len(KN)}'


def trial(bk):
    ws = sheet(bk.wb, '科目余额表', '科目余额表', f'年份、月份在【首页】选。损益科目每个月底自动结转到本年利润，12 月再转到利润分配。编码和名称在录入本【基础资料】第{SECNO["科目"]}块改。', [12, 32] + [WZ] * 8, '1F4E79'); say(ws, 'A3', '="编制单位："&公司名'); put(ws, 'J3', '=' + UNIT, h='right', box=False, bold=True)
    for a, b, t in (('A', 'A', '科目编码'), ('B', 'B', '科目名称'), ('C', 'D', '月初余额'), ('E', 'F', '本月发生额'), ('G', 'H', '本年累计发生额'), ('I', 'J', '月底余额')):
        head(ws, f'{a}4', t)
        if a == b:
            head(ws, f'{a}5', None); ws.merge_cells(f'{a}4:{a}5')
        else:
            head(ws, f'{b}4', None); ws.merge_cells(f'{a}4:{b}4'); head(ws, f'{a}5', '借方'); head(ws, f'{b}5', '贷方')
    st = Stamp(ws); r = 5; cut = {SB, CAP_, REV[0]}; bk.tb = {}
    for k in KN:
        r += 1; bk.tb[k] = r; st(r, 1, f'=INDEX(科编表,{KP[k]})', 'a', h='center'); st(r, 2, f'=INDEX(科名表,{KP[k]})', 'b'); ix = lambda c: f'_发生!${c}${bk.trow[k]}'
        for j, f in enumerate((f'MAX(0,{ix("K")})', f'MAX(0,-{ix("K")})', ix('G'), ix('H'), ix('I'), ix('J'), f'MAX(0,{ix("L")})', f'MAX(0,-{ix("L")})'), 3):
            st(r, j, '=' + f, 'm' + str(j in (9, 10)), fmt=MON, h='right', bold=j in (9, 10))
        if k in cut:
            for c in range(1, 11):
                ws.cell(r, c).border = Border(left=BOX.left, right=BOX.right, bottom=BOX.bottom, top=Side(style='medium', color='FF1F4E79'))
    r += 1; lab(ws, f'A{r}', '合计'); put(ws, f'B{r}', None, bg=SUB); total(ws, r, 'CDEFGHIJ', 6, r - 1); bk.tb_tot = r; ok = lambda a, b, t: f'IF(ABS({a}{r}-{b}{r})<0.01,"","※ {t}借贷差 "&TEXT({a}{r}-{b}{r},"#,##0.00")&"　")'
    say(ws, f'A{r + 1}', f'=IF(AND(ABS(C{r}-D{r})<0.01,ABS(E{r}-F{r})<0.01,ABS(G{r}-H{r})<0.01,ABS(I{r}-J{r})<0.01),"✔ 月初、本月、本年、月底，借方都等于贷方",{ok("C", "D", "月初")}&{ok("E", "F", "本月")}&{ok("G", "H", "本年")}&{ok("I", "J", "月底")})', color='30561E')
    put(ws, f'A{r + 2}', '往来科目这里是净额；【资产负债表】把客户多付的放预收、我们多付的放预付。每个账户、每个单位的明细看【资金汇总】【应收应付】。', size=9, color='8B5E00', box=False); ws.freeze_panes = 'C6'; ws.print_title_rows = '3:5'
    return f'$A$1:$J${r + 2}'


def vouchers(bk):
    """记账凭证（清单）和它的两张底稿"""
    n, V_ = NV, bk.vsrc; ws = bk.hidden('_凭证', '逐笔的凭证：一行一张（甲＝金额是正数时的借方，乙＝贷方；「翻」＝1 时反过来）'); ws['A2'].value, ws['A3'].value = '一共几张', '列出几张'; Z, T, J = merged(ws, n, 5, [s.get('pz') or s['p'] + '_pz' for s in V_], 'K', '$B$3', 2); L = [CL(CI('K') + i) for i in range(len(V_))]; ws['B2'].value = f'=SUM({L[0]}3:{L[-1]}3)'; ws['B3'].value = f'=MIN({n},B2)'
    for i, t in enumerate(['日期', '摘要', '甲科目', '甲明细', '乙科目', '乙明细', '金额', '翻', '来源'], 1):
        head(ws, (4, i), t)
    for r in range(5, 5 + n):
        t, j = f'${T}{r}', f'${J}{r}'; pick = lambda f: f'=IF({t}=0,"",{pick_src(t, [f(s) for s in V_])})'; ws[f'A{r}'].value = f'=IF({t}=0,"",INT(${Z}{r}/10^7))'; flips = [d for d, s in enumerate(V_, 1) if (s['p'], s['am']) in bk.flip]
        for c, f in (('B', lambda s: s['zy'](j)), ('C', lambda s: s['d'][0](j)), ('D', lambda s: s['d'][1](j)), ('E', lambda s: s['c'][0](j)), ('F', lambda s: s['c'][1](j)), ('G', lambda s: f'INDEX({s["p"]}_{s["am"]},{j})'), ('I', lambda s: f'"{s["sheet"]} 第"&({j}+4)&"行"')):
            ws[f'{c}{r}'].value = pick(f)
        ws[f'H{r}'].value = f'=IF(OR({",".join(f"{t}={d}" for d in flips)}),IF(G{r}<0,1,0),0)'
    kinds(bk); ns = bk.slots; NL = 2 * n + ns; ws = sheet(bk.wb, '记账凭证', '记账凭证 · 每个月自动出，不用另外录', '年份、月份在【首页】选。资金、费用、采购、买设备、其他分录一笔一张，其他的每月汇总一张，最后自动结转损益。要打印看【凭证打印】。', [12, 10, 36, 12, 32, 30, WZ, WZ, 20], '1F4E79')
    nr, nl, nv_ = aux(ws, 'P', [('逐笔几张', '=_凭证!$B$3'), ('一共几行', f'=2*_凭证!$B$3+MAX(_汇总凭证!$H$5:$H${4 + ns})'), ('一共几张', f'=_凭证!$B$3+COUNTIF(_汇总凭证!$M$5:$M${4 + bk.nkind},">0")')]); bk.name('凭_行数', f'记账凭证!{nl}'); bk.name('凭_张数', f'记账凭证!{nv_}'); bk.name('凭_逐笔', f'记账凭证!{nr}')
    say(ws, 'A3', f'=公司名&"　"&{UNIT}&"　共 "&{nv_}&" 张凭证、"&{nl}&" 行"'); say(ws, 'G3', f'=IF(_凭证!$B$2>{n},"※ 逐笔的有 "&_凭证!$B$2&" 张，只列得下 {n} 张","")')
    a, z = 6, 5 + NL; tot = lambda c: f'=SUM({bk.tcol(c)})'; lab(ws, 'F4', '本月合计（科目余额表）'); num(ws, 'G4', tot('G'), bold=True, bg=SUB, color=CUR); num(ws, 'H4', tot('H'), bold=True, bg=SUB, color=CUR)
    say(ws, 'A4', f'=IF(AND(ABS(SUM(G{a}:G{z})-G4)<0.01,ABS(SUM(H{a}:H{z})-H4)<0.01,ABS(G4-H4)<0.01),"✔ 凭证加起来等于科目余额表的本月发生额，借贷相等","※ 凭证借方 "&TEXT(SUM(G{a}:G{z}),"#,##0.00")&"、贷方 "&TEXT(SUM(H{a}:H{z}),"#,##0.00")&"，跟右边对不上")', color='30561E'); bk.pz_ok = '记账凭证!$A$4'
    for i, t in enumerate(['日期', '凭证号', '摘要', '科目编码', '科目名称', '明细（账户、单位等）', '借方', '贷方', '从哪里来'], 1):
        head(ws, (5, i), t)
    ws.row_dimensions[5].height = 24; st = Stamp(ws); H = lambda c, i: f'INDEX(_汇总凭证!${c}$5:${c}${4 + ns},{i})'; G = lambda c, i: f'INDEX(_凭证!${c}$5:${c}${4 + n},{i})'; KD = lambda c, i: f'INDEX(_汇总凭证!${c}$5:${c}${4 + bk.nkind},{i})'
    for i in range(1, NL + 1):
        r = a + i - 1; V, M, K = f'$K{r}', f'$L{r}', f'$M{r}'; one = f'{i}<=2*{nr}'; on = lambda p, q, no='""': f'=IF({V}=0,{no},IF({one},{p},{q}))' if i <= 2 * n else f'=IF({V}=0,{no},{q})'; odd = i % 2
        ws[f'L{r}'].value = f'=IF({i}>{nl},0,' + (f'IF({one},{(i + 1) // 2},' if i <= 2 * n else '') + f'MATCH({i}-2*{nr},_汇总凭证!$H$5:$H${4 + ns},0)' + (')' if i <= 2 * n else '') + ')'
        ws[f'K{r}'].value = f'=IF({M}=0,0,' + (f'IF({one},{(i + 1) // 2},' if i <= 2 * n else '') + KD('N', H('A', M)) + (')' if i <= 2 * n else '') + ')'
        side = lambda p, q: f'IF({G("H", M)}={0 if odd else 1},{G(p, M)},{G(q, M)})'                      # 单数行是借方：没翻就用甲
        ws[f'M{r}'].value = on(side('C', 'E'), H('C', M), '0'); am = f'IF({G("H", M)}=1,-{G("G", M)},{G("G", M)})'
        for c, f, key, kw in ((1, on(G('A', M), '月末'), 'd', dict(fmt=DAY, h='center')), (2, f'=IF({V}=0,"","记-"&TEXT({V},"000"))', 'c', dict(h='center')), (3, on(G('B', M), KD('L', H('A', M))), 'l', {}), (4, f'=IF({V}=0,"",INDEX(科编表,{KMN(K)}))', 'c', dict(h='center')), (5, f'=IF({V}=0,"",INDEX(科名表,{KMN(K)}))', 'l', {}), (6, on(side('D', 'F'), H('D', M)), 'l', {}),
                              (7, on(am if odd else '0', H('E', M), '0'), 'm', dict(fmt=AMT, h='right')), (8, on('0' if odd else am, H('F', M), '0'), 'm', dict(fmt=AMT, h='right')), (9, on(G('I', M), '"每月汇总"'), 's', dict(size=9, color='7F7F7F'))):
            st(r, c, f, key, **kw)
    hide(ws, 'K', 'L', 'M'); ws.conditional_formatting.add(f'A{a}:I{z}', FormulaRule(formula=[f'AND($K{a}>0,MOD($K{a},2)=0)'], fill=PatternFill(bgColor='FFEAF1FB'))); ws.freeze_panes = 'C6'; ws.auto_filter.ref = f'A5:I{z}'; ws.print_title_rows = '3:5'; bk.pz_rows = (a, z)


def std_sums(bk):
    """标准的每月汇总：库存、工资、折旧、资产处置（业务的在前面，由行业加）"""
    L = []
    if STOCK:
        cost = {k for _, k in COSTK} | {C_ADM}; one = [('码', '进', 'ck', 'cx', 1, cost), ('码', '进', 'jk', 'cx', -1, {STK})]
        if WIPS:
            L.append(('本月加工领料、入库', [('码', '进', 'jk', 'lz', 1, {STK}), ('码', '进', 'ck', 'cx', 1, {WIP}), ('码', '进', 'jk', 'cx', -1, {STK}, ('ck', WIP)), ('码', '进', 'wk', 'lz', -1, {WIP})])); one[1] = ('码', '进', 'jk', 'cx', -1, {STK}, ('ck', f'"<>{WIP}"'))
        L.append(('本月领用、盘点的材料成本', one))
    L.append(('计提本月工资、社保', [('码', '薪', 'gk', 'zc', 1, set(YT_YG.values()) | {C_ADM}), ('码', '薪', 'wk', 'yw', -1, {WG}), ('码', '薪', 'tk', 'tu', -1, {TX})]))
    L.append(('计提本月折旧、摊销', [('式', k, '""', f'SUMIF(固_ut,{k},固_j1)', 1) for k in KN if k in set(YT_GD.values()) | {C_ADM}] + [('式', AD, '""', f'SUMIF(固_lx,{FA},固_j1)', -1), *[('式', q, '""', f'SUMIF(固_lx,{q},固_j1)', -1) for q in NETS]])); Q = lambda am, k: f'SUMIFS(固_{am},固_lx,{k},固_zp,看年月)'
    L.append(('资产处置', [('式', AD, '""', Q('zc', FA), 1), ('式', C_LOSS, '"处置损失"', 'SUMIFS(固_yv,固_zp,看年月)-SUMIFS(固_zc,固_zp,看年月)', 1), ('式', FA, '""', Q('yv', FA), -1), *[('式', q, '""', f'{Q("yv", q)}-{Q("zc", q)}', -1) for q in NETS]]))
    return L


def reval_legs(bk):
    """每个外币户一条：资产在借方、负债在贷方，全部的合计：赚的在汇兑损益贷方、亏的在借方"""
    df = lambda i: f'INDEX(汇_差,{i},13+看月)-INDEX(汇_差,{i},12+看月)'; L = []; n = bk.hu0 + N_HU
    for i in range(1, n + 1):
        kind = 1 if i <= N_ACC else -1 if i <= bk.hu0 else 0
        if kind:
            L.append(('式', f'INDEX(汇_码,{i})', f'INDEX(汇_户,{i})', df(i), kind))
        else:                                                       # 往来：哪一边要看是谁，借贷两栏都写公式
            L.append(('双', f'INDEX(汇_码,{i})', f'INDEX(汇_户,{i})', f'IF(INDEX(汇_正,{i})>0,{df(i)},0)', f'IF(INDEX(汇_正,{i})<0,{df(i)},0)'))
    x = 'SUMPRODUCT(汇_正*(INDEX(汇_差,0,13+看月)-INDEX(汇_差,0,12+看月)))'; return L + [('双', 50, '""', f'MAX(0,-{x})', f'MAX(0,{x})')]


def kinds(bk):
    """_汇总凭证：左边每一行是一条可能出现的分录（金额是 0 的不列），右边是每一种凭证几行、编几号"""
    ws = bk.hidden('_汇总凭证', '每个月汇总一张的凭证，最后三张是自动结转损益'); M = '看年月'
    for i, t in enumerate(['哪一种', '', '科目', '明细', '借方', '贷方', '列不列', '第几行'], 1):
        head(ws, (4, i), t)
    for i, t in enumerate(['第几种', '摘要', '几行', '凭证号', '几页', '前面几页', '前面几行'], 11):
        head(ws, (4, i), t)
    S = lambda p, am, *cd: f'SUMIFS({p}_{am},{p}_ym,{M}' + ''.join(f',{p}_{a},{b}' for a, b in cd) + ')'; R = []; T = []
    def add(kind, code, aux_, f, sg):
        kind in T or T.append(kind); R.append((kind, code, aux_, f if sg > 0 else '0', f if sg < 0 else '0'))
    body = list(bk.sums) + std_sums(bk) + list(getattr(bk, 'sums2', [])) + [('月底调汇（外币账户、往来、工资）', reval_legs(bk))]; bk.sum_names = [t for t, _ in body]
    for t, legs in body:
        for x in legs:
            if x[0] == '码':
                _, p, key, am, sg, codes, *cd = x
                for k in (k for k in KN if k in codes):
                    add(t, k, '""', S(p, am, (key, k), *cd), sg)
            elif x[0] == '单位':
                _, p, key, am, sg, side = x
                for u in list(range(1, N_DW + 1)) + [9999]:
                    add(t, SIDES[side]['k'], f'INDEX(单位表,{u})' if u <= N_DW else '"没登记的单位"', S(p, am, (key, side * 10 ** 6 + u)), sg)
            elif x[0] == '账户':
                _, p, key, am, sg = x
                for u in range(1, N_ACC + 1):
                    add(t, f'INDEX(账户码,{u})', f'INDEX(账户表,{u})', S(p, am, (key, u)), sg)
            elif x[0] == '双':
                t in T or T.append(t); R.append((t, *x[1:]))
            else:
                add(t, *x[1:])
    N_ = lambda k: gd(bk, k, 'S'); Y = lambda k: gd(bk, k, 'T'); inc = [k for k in KN if k in INC]; cost = [k for k in KN if k in LPL]            # 本月、本年净发生额（借正贷负）
    t = '自动结转本月收入'
    for k in inc:
        add(t, k, '""', '-' + N_(k), 1)
    add(t, BNL, '""', '-(' + '+'.join(N_(k) for k in inc) + ')', -1); t = '自动结转本月成本、费用'; add(t, BNL, '""', '+'.join(N_(k) for k in cost), 1)
    for k in cost:
        R.append((t, 50, '""', f'MAX(0,-({N_(50)}))', f'MAX(0,{N_(50)})')) if k == 50 else add(t, k, '""', N_(k), -1)
    t = '年底结转本年利润'; P = '-(' + '+'.join(Y(k) for k in PLK) + ')'; e = lambda s: f'IF(看月=12,MAX(0,{s}({P})),0)'; add(t, BNL, '""', e(''), 1); add(t, DIV, '"未分配利润"', e('-'), 1); add(t, DIV, '"未分配利润"', e(''), -1); add(t, BNL, '""', e('-'), -1); bk.slots, bk.nkind = len(R), len(T); z = 4 + len(R)
    for i, (t, code, a_, d, c) in enumerate(R, 5):
        ws[f'A{i}'].value = T.index(t) + 1; ws[f'C{i}'].value = code if isinstance(code, int) else '=' + code; ws[f'D{i}'].value = '=' + a_; ws[f'E{i}'].value = f'=ROUND({d},2)' if d != '0' else 0; ws[f'F{i}'].value = f'=ROUND({c},2)' if c != '0' else 0
        ws[f'G{i}'].value = f'=IF(AND(E{i}=0,F{i}=0),0,1)'; ws[f'H{i}'].value = f'=N(H{i - 1})+G{i}'
    for i, t in enumerate(T, 5):
        ws[f'K{i}'].value, ws[f'L{i}'].value = i - 4, t; ws[f'M{i}'].value = f'=SUMIF($A$5:$A${z},K{i},$G$5:$G${z})'; ws[f'N{i}'].value = f'=IF(M{i}=0,0,_凭证!$B$3+COUNTIF(M$5:M{i},">0"))'; ws[f'O{i}'].value = f'=ROUNDUP(M{i}/{LP},0)'
        ws[f'P{i}'].value = f'=N(P{i - 1})+N(O{i - 1})' if i > 5 else 0; ws[f'Q{i}'].value = f'=Q{i - 1}+M{i - 1}' if i > 5 else '=2*_凭证!$B$3'


def printing(bk):
    """一页（一张凭证，行数多的分几页）占 14 行，A4 一张三页"""
    B0, a, z = 14, *bk.pz_rows; nk = 4 + bk.nkind; ws = sheet(bk.wb, '凭证打印', '凭证打印 · 【首页】选的那个月', f'一张 A4 印三页，一次最多 {NP} 页。全部录完、核对好再打印：前面补录一笔，后面的凭证号会往后移。', [28, 11, 36, 19, 19], '1F4E79', land=False); lab(ws, 'A3', '从第几页开始 →'); choose(ws, 'B3', 1, None, '0'); pg, = aux(ws, 'P', [('一共几页', f'=凭_逐笔+SUM(_汇总凭证!$O$5:$O${nk})')])
    say(ws, 'C3', f'="一共 "&{pg}&" 页（凭证 "&凭_张数&" 张）　现在是第 "&N($B$3)&"～"&MIN({pg},N($B$3)+{NP - 1})&" 页"'); st = Stamp(ws); KD = lambda c, i: f'INDEX(_汇总凭证!${c}$5:${c}${nk},{i})'; PZ = lambda c, i: f'INDEX(记账凭证!${c}${a}:${c}${z},{i})'
    for k in range(NP):
        r = 5 + k * B0; p, g, q, first, cnt, no = (f'${c}${r}' for c in 'GHIJKL'); on = lambda f, x='""': f'=IF({p}=0,{x},{f})'
        ws[f'G{r}'].value = f'=IF(AND(N($B$3)>=1,N($B$3)+{k}<={pg}),INT($B$3)+{k},0)'                 # 第几页
        ws[f'H{r}'].value = f'=IF({p}<=凭_逐笔,0,MATCH({p}-凭_逐笔-1,_汇总凭证!$P$5:$P${nk},1))'      # 汇总的第几种；0＝逐笔
        ws[f'I{r}'].value = f'=IF({g}=0,1,{p}-凭_逐笔-{KD("P", m1(g))})'                              # 这张凭证的第几页
        ws[f'J{r}'].value = f'=IF({p}=0,0,IF({g}=0,2*{p}-1,{KD("Q", m1(g))}+({q}-1)*{LP}+1))'; ws[f'K{r}'].value = f'=IF({p}=0,0,IF({g}=0,2,MIN({LP},{KD("M", m1(g))}-({q}-1)*{LP})))'; ws[f'L{r}'].value = f'=IF({p}=0,0,{PZ("K", first)})'
        put(ws, f'A{r}', '记 账 凭 证', bold=True, size=14, h='center', box=False); ws.merge_cells(f'A{r}:E{r}'); ws.row_dimensions[r].height = 22
        put(ws, f'A{r + 1}', on('"单位："&公司名&"（"&参_本位币&"）"'), box=False, size=9); ws.merge_cells(f'A{r + 1}:B{r + 1}'); put(ws, f'C{r + 1}', on(PZ('A', first)), 'yyyy"年"m"月"d"日"', 'center', box=False)
        pages = f'IF({g}=0,1,{KD("O", m1(g))})'; put(ws, f'D{r + 1}', on(f'"记字第 "&TEXT({no},"000")&" 号"&IF({pages}>1,"（"&{q}&"/"&{pages}&"）","")'), h='right', bold=True, box=False); ws.merge_cells(f'D{r + 1}:E{r + 1}')
        for i, t in enumerate(['摘要', '科目编码', '科目名称 / 明细', '借方金额', '贷方金额'], 1):
            st(r + 2, i, t, 'h', h='center', bold=True, bg=AUTO)
        for t in range(1, LP + 1):
            w = r + 2 + t; i = f'{first}+{t - 1}'; o = lambda f: f'=IF({t}>{cnt},"",{f})'
            st(w, 1, o(PZ('C', i)), 'l', size=9); st(w, 2, o(PZ('D', i)), 'c', h='center', size=9); st(w, 3, o(f'{PZ("E", i)}&IF({PZ("F", i)}="","","／"&{PZ("F", i)})'), 'l'); st(w, 4, o(PZ('G', i)), 'm', fmt=AMT, h='right'); st(w, 5, o(PZ('H', i)), 'm')
        w = r + 3 + LP; st(w, 1, '附单据　　　张', 'l'); st(w, 2, '合计', 'c'); st(w, 3, on(f'IF({q}<{pages},"（接下页）","")'), 'l'); last = lambda c: on(f'IF({q}<{pages},0,SUMIF(记账凭证!$K${a}:$K${z},{no},记账凭证!${c}${a}:${c}${z}))', '0'); st(w, 4, last('G'), 'mb', fmt=AMT, h='right', bold=True); st(w, 5, last('H'), 'mb')
        put(ws, f'A{w + 1}', '会计主管：　　　　　　记账：　　　　　　复核：　　　　　　出纳：　　　　　　制单：', size=9, box=False); ws.row_dimensions[w + 2].height = 14
        for x in range(r + 1, w + 2):
            ws.row_dimensions[x].height = 18
        if k % 3 == 2:
            ws.row_breaks.append(Break(id=r + B0 - 1))
    hide(ws, 'G', 'H', 'I', 'J', 'K', 'L'); ws.sheet_properties.pageSetUpPr.fitToPage = False; ws.page_setup.scale = 82; ws.page_setup.fitToWidth = None; ws.page_setup.fitToHeight = None; ws.print_options.horizontalCentered = True; ws.freeze_panes = 'A5'
    ws.defined_names['_xlnm.Print_Area'] = DefinedName('_xlnm.Print_Area', attr_text=f"'凭证打印'!$A$5:INDEX('凭证打印'!$E$1:$E${4 + NP * B0},{4 + B0}+{B0}*MAX(0,MIN({NP - 1},{pg.replace('$P', '凭证打印!$P').replace('$Q', '凭证打印!$Q')}-N('凭证打印'!$B$3))))")


def build_pz(bk):
    turnover(bk); a = {'科目余额表': trial(bk)}; vouchers(bk); printing(bk); T = bk.tcol
    tb = '+'.join(f'ABS(SUM({T(x)})-SUM({T(y)}))' for x, y in (('G', 'H'), ('I', 'J'))) + f'+ABS(SUM({T("K")}))+ABS(SUM({T("L")}))+SUM({T("M")})'; eq = f'ABS(_发生!$L${bk.trow[BNL]}+_发生!$L${bk.trow[DIV]}+_资负!$C${bk.bs["未分配利润"]})'
    checks = [('科目余额表平不平', f'=IF({tb}<0.01,IF({eq}<0.01,"✔ 平，跟资产负债表一致","※ 未分配利润跟资产负债表不一样"),"※ 不平")', '公式自动配平，不平多半是取数错位：关掉报表本不要存，重新打开再更新链接。'), ('记账凭证跟科目余额表', f'=IF(LEFT({bk.pz_ok},1)="✔","✔ 对得上","※ 对不上")', f'看【记账凭证】第 4 行差多少。一个月逐笔的凭证超过 {NV} 张会列不下。')]
    return a, checks
