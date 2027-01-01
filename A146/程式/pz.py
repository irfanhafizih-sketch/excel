"""科目余额表、记账凭证、凭证打印。
_发生：每家公司每个科目的 本月、本年 借方／贷方发生额（跟 _账 用同一份 bk.gl），再加上自动结转损益。
_凭证：选的公司、看的那个月，资金、费用、买设备、其他分录一行一张。_汇总凭证：维修收入、采购、配件成本、工资、折旧、共用分摊……每月一张，最后是结转损益。
两边各算各的，加起来一定要相等（首页有检查）。借贷方向：资金流水收入在借、支出在贷；其他的方向固定，退款、冲减就是红字（负数）。"""
from kit_v import *
from core import SHC
from openpyxl.worksheet.pagebreak import Break

NV, NP, LP = 600, 30, 8                                                      # 逐笔凭证一个月最多几张、一次打印几页、一页几行
SRC = [('资', ZJ), ('费', FY), ('固', GD), ('分', FL)]
DAI = '"共用的，月底再分"'                                                 # 共用的费用：付钱的那家先记在两家往来
KN = [k for k, *_ in KMB]; KP = {k: i + 1 for i, k in enumerate(KN)}
PLK = list(PLC)
LPL = [k for k in PLK if k not in INC]
AMT = '#,##0.00;[Red]-#,##0.00;'
MO = lambda p, y='ym': f'{p}_{y},看年月'
YR = lambda p, y='ym': f'{p}_{y},">"&年零,{p}_{y},"<="&看年月'
KMN = lambda x: f'INDEX(科序,MAX(1,{x}))'                                     # 系统的码 → 【基础资料】第九块第几行


def turnover(bk):
    NK = len(KN); ws = bk.hidden('_发生', '每家公司每个科目：本月、本年的借方、贷方发生额；右边含自动结转损益。最后一组是合计'); bk.tpos = lambda i, k: 4 + (i - 1) * NK + KP[k]
    for i, t in enumerate(['键', '科目', '本月借', '本月贷', '本年借', '本年贷', '本月借(结转后)', '本月贷(结转后)', '本年借(结转后)', '本年贷(结转后)', '月初', '月底', '差'], 1):
        head(ws, (4, i), t)
    s = bk.wb['取_基础']; c = CL(bk.next); bk.next += 1; head(s, f'{c}4', '科目码在第几行')
    for k in range(1, max(KN) + 1):
        s[f'{c}{4 + k}'].value = KP.get(k, 0)
    bk.name('科序', f'取_基础!${c}$5:${c}${4 + max(KN)}')
    def sides(i, k, cd, dep):
        K = i * 100 + k; D_, C_ = [], []; S = lambda p, am, key, q, ex='', y='ym': f'SUMIFS({p}_{am},{p}_{key},{q}{ex},{cd(p, y)})'
        for p, key, am, sg, codes in bk.gl:
            if k not in codes:
                continue
            if p == '资':
                a, b = '+' + S(p, am, key, K, f',{p}_{am},">0"'), '-' + S(p, am, key, K, f',{p}_{am},"<0"'); (D_ if sg > 0 else C_).append(a); (C_ if sg > 0 else D_).append(b)
            else:
                (D_ if sg > 0 else C_).append('+' + S(p, am, key, K))
        fa = i * 100 + FA; zp = lambda am, key, q: '+' + S('固', am, key, q, '', 'zp')
        if k in (FA, LT):
            D_.append('+' + S('固', 'yv', 'lk', K, '', 'bp')); C_.append(zp('yv', 'lk', K))
        if k == LT:
            C_ += ['-' + zp('zc', 'lk', K)[1:], f'+SUMIF(固_lk,{K},固_{dep})']
        if k == AD:
            C_.append(f'+SUMIF(固_lk,{fa},固_{dep})'); D_.append(zp('zc', 'lk', fa))
        if k in set(YT.values()) | {40}:
            D_.append(f'+SUMIF(固_gk,{K},固_{dep})')
        if k == 44:
            D_ += [zp('yv', 'co', i), '-' + zp('zc', 'co', i)[1:]]
        mo = lambda c: f'SUMIFS(月_{c},{cd("月", "ym")})'; part = lambda a_, t_: mo(a_) if i == 1 else f'({mo(t_)}-{mo(a_)})'                  # 共用分到的
        if k in SHC:
            (C_ if k in INC else D_).append(('-' if k in INC else '+') + part(f'a{k}', f't{k}'))
        if k in (C_PJ, STK):
            (D_ if k == C_PJ else C_).append('+' + mo(f'c{i}'))
        if k == IC:                                                         # 键＝甲×10＋乙。收钱：甲（收钱的）在贷方；付钱：甲（付钱的）在借方；共用的：付钱的先记借方，月底按分到的记贷方
            for j in FR:
                if j == i:
                    continue
                me, he = i * 10 + j, j * 10 + i
                C_ += ['+' + S('修', 'ss', 'pk', me), '+' + S('采', 'je', 'pk', he), '+' + S('费', 'je', 'pk', he)]; D_ += ['+' + S('修', 'ss', 'pk', he), '+' + S('采', 'je', 'pk', me), '+' + S('费', 'je', 'pk', me)]
                for q, up, dn in ((me, C_, D_), (he, D_, C_)):
                    up.append('+' + S('资', 'je', 'pk', q, ',资_je,">0"')); dn.append('-' + S('资', 'je', 'pk', q, ',资_je,"<0"'))
            D_ += ['+' + S(p, 'je', 'gy', i) for p in '采费薪'] + ['-' + S('资', 'je', 'gy', i, ',资_je,"<0"')]; C_ += ['+' + S('资', 'je', 'gy', i, ',资_je,">0"'), '+' + part('h1', 'hz')]
        return ['=ROUND(' + (''.join(x).lstrip('+') or '0') + ',2)' for x in (D_, C_)]
    for i in range(1, NC + 2):
        R = {k: bk.tpos(i, k) for k in KN}; g = lambda k, c: f'{c}{R[k]}'; gl = lambda k, c: gd(bk, i, k, c)
        inc = [k for k in PLK if k in INC]; sm = lambda ks, a, b: '(' + '+'.join(f'{g(k, a)}-{g(k, b)}' for k in ks) + ')'
        for k in KN:
            r = R[k]; ws[f'A{r}'].value, ws[f'B{r}'].value = i * 100 + k, BSC.get(k) or PLC.get(k) or {IC: '两家往来', BNL: '本年利润'}[k]
            if i > NC:
                for c in 'CDEFGHIJKLM':
                    ws[f'{c}{r}'].value = f'=ROUND({"+".join(f"{c}{bk.tpos(j, k)}" for j in FR)},2)'
                continue
            (ws[f'C{r}'].value, ws[f'D{r}'].value), (ws[f'E{r}'].value, ws[f'F{r}'].value) = sides(i, k, MO, 'j1'), sides(i, k, YR, 'j2')
            P = f'({sm(inc, "F", "E")}-{sm(LPL, "E", "F")})'; end = lambda s_: f'IF(看月=12,MAX(0,{s_}{P}),0)'           # P＝本年利润；12 月转到利润分配
            if k in PLK:
                o, w = ('D', 'F') if k in INC else ('C', 'E'); X = dict(G=o + str(r), H=o + str(r), I=w + str(r), J=w + str(r), K='0', L='0')
            elif k == BNL:
                X = dict(G=f'{sm(LPL, "C", "D")}+{end("")}', H=f'{sm(inc, "D", "C")}+{end("-")}', I=f'{sm(LPL, "E", "F")}+{end("")}', J=f'{sm(inc, "F", "E")}+{end("-")}',
                         K='+'.join(f'{gl(q, "T")}-{gl(q, "S")}' for q in PLK), L='IF(看月=12,0,' + '+'.join(gl(q, 'T') for q in PLK) + ')')
            elif k == DIV:
                was = f'-取_期初!{CL(1 + i)}{QR["未分配利润"]}+' + '+'.join(gl(q, 'Q') for q in PLK)
                X = dict(G=f'C{r}+{end("-")}', H=f'D{r}+{end("")}', I=f'E{r}+{end("-")}', J=f'F{r}+{end("")}', K=f'{gl(k, "R")}-{gl(k, "S")}{was}', L=f'{gl(k, "R")}{was}+IF(看月=12,{"+".join(gl(q, "T") for q in PLK)},0)')
            elif k == IC:
                e = '+'.join(bk.peer_at(i, j, 1) for j in FR if j != i); X = dict(G=f'C{r}', H=f'D{r}', I=f'E{r}', J=f'F{r}', K=f'{e}-C{r}+D{r}', L=e)
            else:
                X = dict(G=f'C{r}', H=f'D{r}', I=f'E{r}', J=f'F{r}', K=f'{gl(k, "R")}-{gl(k, "S")}', L=gl(k, 'R'))
            for c, f in X.items():
                ws[f'{c}{r}'].value = f'=ROUND({f},2)'
            ws[f'M{r}'].value = f'=ROUND(ABS(K{r}+G{r}-H{r}-L{r}),2)'
    bk.tcol = lambda i, c: f'_发生!${c}${bk.tpos(i, KN[0])}:${c}${bk.tpos(i, KN[-1])}'


def trial(bk):
    n = len(KN); ws = sheet(bk.wb, '科目余额表', '科目余额表', '选公司（或合计）；年份、月份在【首页】选。损益科目每个月底自动结转到本年利润，12 月再转到利润分配。编码和名称在录入本【基础资料】第九块改。', [11, 32] + [16] * 8, '1F4E79')
    lab(ws, 'A3', '选公司 →'); choose(ws, 'B3', first_co(), '公司全'); x, = aux(ws, 'M', [('公司序', CO('$B$3'))]); say(ws, 'C3', f'="编制单位："&{NAME_(x)}&"　　"&{UNIT}')
    for a, b, t in (('A', 'A', '科目编码'), ('B', 'B', '科目名称'), ('C', 'D', '月初余额'), ('E', 'F', '本月发生额'), ('G', 'H', '本年累计发生额'), ('I', 'J', '月底余额')):
        head(ws, f'{a}4', t)
        if a == b:
            head(ws, f'{a}5', None); ws.merge_cells(f'{a}4:{a}5')
        else:
            head(ws, f'{b}4', None); ws.merge_cells(f'{a}4:{b}4'); head(ws, f'{a}5', '借方'); head(ws, f'{b}5', '贷方')
    ix = lambda c, k: f'INDEX(_发生!${c}$5:${c}${4 + (NC + 1) * n},({x}-1)*{n}+{KP[k]})'; on = lambda f: f'=IF({x}=0,0,{f})'; st = Stamp(ws); r = 5; cut = {SB: '负债', CAP_: '所有者权益', 31: '损益'}
    for k in KN:
        r += 1; st(r, 1, f'=INDEX(科编表,{KP[k]})', 'a', h='center'); st(r, 2, f'=INDEX(科名表,{KP[k]})', 'b')
        for j, f in enumerate((f'MAX(0,{ix("K", k)})', f'MAX(0,-{ix("K", k)})', ix('G', k), ix('H', k), ix('I', k), ix('J', k), f'MAX(0,{ix("L", k)})', f'MAX(0,-{ix("L", k)})'), 3):
            st(r, j, on(f), 'm' + str(j in (9, 10)), fmt=MON, h='right', bold=j in (9, 10))
        if k in cut:
            for c in range(1, 11):
                ws.cell(r, c).border = Border(left=BOX.left, right=BOX.right, bottom=BOX.bottom, top=Side(style='medium', color='FF1F4E79'))
    r += 1; lab(ws, f'A{r}', '合计'); put(ws, f'B{r}', None, bg=SUB); total(ws, r, 'CDEFGHIJ', 6, r - 1); bk.tb_tot = r
    ok = lambda a, b, t: f'IF(ABS({a}{r}-{b}{r})<0.01,"","※ {t}借贷差 "&FIXED({a}{r}-{b}{r},2)&"　")'
    say(ws, f'A{r + 1}', f'=IF({x}=0,"※ 没选对公司",IF(AND(ABS(C{r}-D{r})<0.01,ABS(E{r}-F{r})<0.01,ABS(G{r}-H{r})<0.01,ABS(I{r}-J{r})<0.01),"✔ 月初、本月、本年、月底，借方都等于贷方",{ok("C", "D", "月初")}&{ok("E", "F", "本月")}&{ok("G", "H", "本年")}&{ok("I", "J", "月底")}))', color='30561E')
    put(ws, f'A{r + 2}', '往来科目这里是净额；【资产负债表】把客户多付的放预收、我们多付的放预付。每个账户、每个单位的明细看【资金汇总】【应收应付】。', size=9, color='8B5E00', box=False)
    dim(ws, f'C6:J{r - 1}', '$A6'); ws.freeze_panes = 'C6'; ws.print_title_rows = '3:5'
    return f'$A$1:$J${r + 2}'


def vouchers(bk):
    """记账凭证（清单）和它的两张底稿"""
    n = NV; ws = bk.hidden('_凭证', '逐笔的凭证：一行一张（甲＝金额是正数时的借方，乙＝贷方；「翻」＝1 时反过来）'); ws['A2'].value, ws['A3'].value = '一共几张', '列出几张'
    Z, T, J = merged(ws, n, 5, [p + '_pz' for p, _ in SRC], 'K', '$B$3', 2); L = [CL(CI('K') + i) for i in range(len(SRC))]; ws['B2'].value = f'=SUM({L[0]}3:{L[-1]}3)'; ws['B3'].value = f'=MIN({n},B2)'
    for i, t in enumerate(['日期', '摘要', '甲科目', '甲明细', '乙科目', '乙明细', '金额', '翻', '来源'], 1):
        head(ws, (4, i), t)
    m1 = lambda x: f'MAX(1,{x})'; co = lambda x: f'"往来："&INDEX(公司表,{m1(x)})'; me = '凭_公司'
    for r in range(5, 5 + n):
        t, j = f'${T}{r}', f'${J}{r}'; I = lambda p, c: f'INDEX({p}_{c},{j})'; unit = lambda p, no='"没登记的单位"': f'IF({I(p, "dx")}=0,{no},INDEX(单位表,{m1(I(p, "dx"))}))'
        pick = lambda *f: f'=IF({t}=0,"",' + ''.join(f'IF({t}={d},{x},' if d < len(f) else x for d, x in enumerate(f, 1)) + ')' * len(f)
        acc = lambda p: (f'INDEX(账户码,{m1(I(p, "zx"))})', f'INDEX(账户表,{m1(I(p, "zx"))})'); cat = lambda p, no: f'IF({I(p, "lb")}=0,"{no}",INDEX(类别表,{m1(I(p, "lb"))}))'
        ws[f'A{r}'].value = f'=IF({t}=0,"",INT(${Z}{r}/10^6))'
        ws[f'B{r}'].value = pick(f'IF({I("资", "zy")}<>"",{I("资", "zy")},{cat("资", "没写摘要、类别")})', f'TRIM({cat("费", "费用")}&" "&{I("费", "zy")})', f'"购入 "&{I("固", "mc")}', I('分', 'zy'))
        who = lambda x: f'IF({x}={GY},{DAI},{co(x)})'
        ws[f'C{r}'].value = pick(f'IF({I("资", "zc")}={me},{acc("资")[0]},{IC})', f'IF({I("费", "co")}={me},{I("费", "cm")},{IC})', I('固', 'lx'), I('分', 'jm'))
        ws[f'D{r}'].value = pick(f'IF({I("资", "zc")}={me},{acc("资")[1]},{co(I("资", "zc"))})', f'IF({I("费", "co")}={me},"",{who(I("费", "co"))})', I('固', 'mc'), unit('分', '""'))
        ws[f'E{r}'].value = pick(f'IF({I("资", "c2")}={me},MOD({I("资", "gk")},100),{IC})', f'IF({I("费", "zc")}<>{me},{IC},IF({I("费", "zx")}=0,{AP},{acc("费")[0]}))', str(AP), I('分', 'dm'))
        ws[f'F{r}'].value = pick(f'IF({I("资", "c2")}={me},IF({I("资", "dh")}>0,INDEX(账户表,{m1(I("资", "dh"))}),{I("资", "dw")}),{who(I("资", "c2"))})', f'IF({I("费", "zc")}<>{me},{co(I("费", "zc"))},IF({I("费", "zx")}=0,{unit("费")},{acc("费")[1]}))', unit('固'), unit('分', '""'))
        ws[f'G{r}'].value = pick(*(I(p, 'hj' if p == '固' else 'je') for p, _ in SRC)); ws[f'H{r}'].value = f'=IF({t}=1,IF(G{r}<0,1,0),0)'
        ws[f'I{r}'].value = pick(*(f'"{s} 第"&({j}+4)&"行"' for _, s in SRC))
    kinds(bk)
    # 清单
    hs = bk.wb['_汇总凭证']; ns = bk.slots; NL = 2 * n + ns; ws = sheet(bk.wb, '记账凭证', '记账凭证 · 每个月自动出，不用另外录', '选公司；年份、月份在【首页】选。资金、费用、买设备、其他分录一笔一张，维修收入、采购、工资这些每月汇总一张，最后自动结转损益。要打印看【凭证打印】。', [12, 10, 36, 12, 32, 30, 16, 16, 20], '1F4E79')
    lab(ws, 'A3', '选公司 →'); choose(ws, 'B3', '=INDEX(公司表,1)', '选公司'); ws.merge_cells('B3:C3'); ws['C3'].border = BOX
    x, nr, nl, nv_ = aux(ws, 'P', [('公司序', '=IF($B$3="",9,IFERROR(MATCH($B$3,选公司,0),9))'), ('逐笔几张', '=_凭证!$B$3'), ('一共几行', f'=2*_凭证!$B$3+MAX(_汇总凭证!$H$5:$H${4 + ns})'), ('一共几张', f'=_凭证!$B$3+COUNTIF(_汇总凭证!$M$5:$M${4 + bk.nkind},">0")')])
    bk.name('凭_公司', f'记账凭证!{x}'); bk.name('凭_行数', f'记账凭证!{nl}'); bk.name('凭_张数', f'记账凭证!{nv_}'); bk.name('凭_逐笔', f'记账凭证!{nr}')
    say(ws, 'D3', f'=IF({x}=9,"※ 没选对公司",INDEX(公司全称,MIN({NC},{x}))&"　"&{UNIT}&"　共 "&{nv_}&" 张凭证、"&{nl}&" 行"&IF(_凭证!$B$2>{n},"　※ 逐笔的有 "&_凭证!$B$2&" 张，只列得下 {n} 张",""))')
    a, z = 6, 5 + NL; tot = lambda c: f'=IF({x}=9,0,CHOOSE(MIN({NC},{x}),' + ','.join(f'SUM({bk.tcol(i, c)})' for i in FR) + '))'
    lab(ws, 'F4', '本月合计（科目余额表）'); num(ws, 'G4', tot('G'), bold=True, bg=SUB, color=CUR); num(ws, 'H4', tot('H'), bold=True, bg=SUB, color=CUR)
    say(ws, 'A4', f'=IF(AND(ABS(SUM(G{a}:G{z})-G4)<0.01,ABS(SUM(H{a}:H{z})-H4)<0.01,ABS(G4-H4)<0.01),"✔ 凭证加起来等于科目余额表的本月发生额，借贷相等","※ 凭证借方 "&FIXED(SUM(G{a}:G{z}),2)&"、贷方 "&FIXED(SUM(H{a}:H{z}),2)&"，跟右边对不上")', color='30561E'); bk.pz_ok = '记账凭证!$A$4'
    for i, t in enumerate(['日期', '凭证号', '摘要', '科目编码', '科目名称', '明细（账户、单位）', '借方', '贷方', '从哪里来'], 1):
        head(ws, (5, i), t)
    ws.row_dimensions[5].height = 24; st = Stamp(ws); H = lambda c, i: f'INDEX(_汇总凭证!${c}$5:${c}${4 + ns},{i})'; G = lambda c, i: f'INDEX(_凭证!${c}$5:${c}${4 + n},{i})'; KD = lambda c, i: f'INDEX(_汇总凭证!${c}$5:${c}${4 + bk.nkind},{i})'
    for i in range(1, NL + 1):
        r = a + i - 1; V, M, K = f'$K{r}', f'$L{r}', f'$M{r}'; one = f'{i}<=2*{nr}'; on = lambda p, q, no='""': f'=IF({V}=0,{no},IF({one},{p},{q}))' if i <= 2 * n else f'=IF({V}=0,{no},{q})'; odd = i % 2
        ws[f'L{r}'].value = f'=IF({i}>{nl},0,' + (f'IF({one},{(i + 1) // 2},' if i <= 2 * n else '') + f'MATCH({i}-2*{nr},_汇总凭证!$H$5:$H${4 + ns},0)' + (')' if i <= 2 * n else '') + ')'
        ws[f'K{r}'].value = f'=IF({M}=0,0,' + (f'IF({one},{(i + 1) // 2},' if i <= 2 * n else '') + KD('N', H('A', M)) + (')' if i <= 2 * n else '') + ')'
        side = lambda p, q: f'IF({G("H", M)}={0 if odd else 1},{G(p, M)},{G(q, M)})'                      # 单数行是借方：没翻就用甲
        ws[f'M{r}'].value = on(side('C', 'E'), H('C', M), '0'); am = f'IF({G("H", M)}=1,-{G("G", M)},{G("G", M)})'
        for c, f, key, kw in ((1, on(G('A', M), '月末'), 'd', dict(fmt=DAY, h='center')), (2, f'=IF({V}=0,"","记-"&RIGHT("000"&{V},3))', 'c', dict(h='center')), (3, on(G('B', M), KD('L', H('A', M))), 'l', {}), (4, f'=IF({V}=0,"",INDEX(科编表,{KMN(K)}))', 'c', dict(h='center')), (5, f'=IF({V}=0,"",INDEX(科名表,{KMN(K)}))', 'l', {}), (6, on(side('D', 'F'), H('D', M)), 'l', {}),
                              (7, on(am if odd else '0', H('E', M), '0'), 'm', dict(fmt=AMT, h='right')), (8, on('0' if odd else am, H('F', M), '0'), 'm', dict(fmt=AMT, h='right')), (9, on(G('I', M), '"每月汇总"'), 's', dict(size=9, color='7F7F7F'))):
            st(r, c, f, key, **kw)
    hide(ws, 'K', 'L', 'M'); ws.conditional_formatting.add(f'A{a}:I{z}', FormulaRule(formula=[f'AND($K{a}>0,MOD($K{a},2)=0)'], fill=PatternFill(bgColor='FFEAF1FB'))); ws.freeze_panes = 'C6'; ws.auto_filter.ref = f'A5:I{z}'; ws.print_title_rows = '3:5'; bk.pz_rows = (a, z); print_to(bk, ws, 'I', f'{a - 1}+MAX(3,MIN({nl},{z - a + 1}))')


def kinds(bk):
    """_汇总凭证：左边每一行是一条可能出现的分录（金额是 0 的不列），右边是每一种凭证几行、编几号"""
    ws = bk.hidden('_汇总凭证', '每个月汇总一张的凭证，最后三张是自动结转损益'); me, M = '凭_公司', '看年月'; K = lambda k: f'{me}*100+{k}'
    for i, t in enumerate(['哪一种', '', '科目', '明细', '借方', '贷方', '列不列', '第几行'], 1):
        head(ws, (4, i), t)
    for i, t in enumerate(['第几种', '摘要', '几行', '凭证号', '几页', '前面几页', '前面几行'], 11):
        head(ws, (4, i), t)
    S = lambda p, am, *cd: f'SUMIFS({p}_{am},{p}_ym,{M},' + ','.join(f'{p}_{a},{b}' for a, b in cd) + ')'; R = []; co = lambda j: f'"往来："&INDEX(公司表,{j})'
    add = lambda kind, code, aux_, d='0', c='0': R.append((kind, code, aux_, d, c))
    J = lambda k: f'INDEX(_账!$S$5:$S${4 + (NC + 1) * bk.NK},(MIN({NC},{me})-1)*{bk.NK}+{bk.pos[k]})'; Y = lambda k: J(k).replace('$S$', '$T$')          # 本月、本年净发生额（借正贷负）
    one = lambda f: f'IF({me}>{NC},0,CHOOSE(MIN({NC},{me}),' + ','.join(f(i) for i in FR) + '))'; mo = lambda c: f'SUMIFS(月_{c},月_ym,{M})'; part = lambda a_, t_: one(lambda i: mo(a_) if i == 1 else f'{mo(t_)}-{mo(a_)}')
    unit = lambda k: f'INDEX(单位表,{k})' if k <= N_DW else '"没登记的单位"'; us = list(range(1, N_DW + 1)) + [9999]
    def accounts(t, p, am, side):
        for k in range(1, N_ACC + 1):
            v = f'IF(INDEX(账户公司,{k})<>{me},0,{S(p, am, ("zx", k))})'; add(t, f'INDEX(账户码,{k})', f'INDEX(账户表,{k})', *((v, '0') if side == '借' else ('0', v)))
    def cross(t, p, am, mine, side):                                       # mine：我是甲（收钱、付钱的那家）
        for j in FR:
            v = S(p, am, ('pk', f'{me}*10+{j}' if mine else f'{j}*10+{me}')); add(t, IC, co(j), *((v, '0') if side == '借' else ('0', v)))
    t1 = '本月维修收入（汇总）'; accounts(t1, '修', 'ss', '借'); cross(t1, '修', 'ss', False, '借')
    for k in us:
        add(t1, AR, unit(k), S('修', 'gs', ('ak', f'10^6+{me}*10^5+{k}')))
    cross(t1, '修', 'ss', True, '贷'); add(t1, 31, '""', '0', S('修', 'g', ('co', me))); add(t1, 32, '""', '0', S('修', 'p', ('co', me)))
    t2 = '本月采购（汇总）'
    for k, x in ((STK, '配件'), (35, '辅料、工具'), (47, '外协、运费'), (40, '伙食')):
        add(t2, k, f'"{x}"', S('采', 'je', ('gk', K(k))))
    cross(t2, '采', 'je', True, '借'); add(t2, IC, DAI, S('采', 'je', ('gy', me))); accounts(t2, '采', 'je', '贷')
    for k in us:
        add(t2, AP, unit(k), '0', S('采', 'je', ('ak', f'2*10^6+{me}*10^5+{k}')))
    cross(t2, '采', 'je', False, '贷')
    t3 = '本月用掉的配件成本'; v = one(lambda i: mo(f'c{i}')); add(t3, C_PJ, '""', v); add(t3, STK, '""', '0', v)
    t4 = '计提本月工资、社保'
    for k in (36, 39, 40):
        add(t4, k, '""', S('薪', 'je', ('gk', K(k))))
    add(t4, IC, DAI, S('薪', 'je', ('gy', me))); add(t4, WG, '""', '0', S('薪', 'yw', ('wk', K(WG)))); add(t4, TX, '"代扣个税"', '0', S('薪', 'ge', ('tk', K(TX))))
    t5 = '计提本月折旧、摊销'
    for k in sorted(set(YT.values()) | {40}):
        add(t5, k, '""', f'SUMIF(固_gk,{K(k)},固_j1)')
    for k, q in ((AD, FA), (LT, LT)):
        add(t5, k, '""', '0', f'SUMIF(固_lk,{K(q)},固_j1)')
    t6 = '资产处置'; Q = lambda am, key, q: f'SUMIFS(固_{am},固_{key},{q},固_zp,{M})'
    add(t6, AD, '""', Q('zc', 'lk', K(FA))); add(t6, 44, '"处置损失"', f'{Q("yv", "co", me)}-{Q("zc", "co", me)}'); add(t6, FA, '""', '0', Q('yv', 'lk', K(FA))); add(t6, LT, '""', '0', f'{Q("yv", "lk", K(LT))}-{Q("zc", "lk", K(LT))}')
    t7 = '分摊本月共用的费用'
    for k in sorted(SHC, key=lambda k: k in INC):
        v = part(f'a{k}', f't{k}'); add(t7, k, '"共用分到的"', *(('0', f'-({v})') if k in INC else (v, '0')))
    add(t7, IC, DAI, '0', part('h1', 'hz'))
    inc = [k for k in KN if k in INC]; cost = [k for k in KN if k in LPL]; off = lambda f: f'IF({me}>{NC},0,{f})'
    t8 = '自动结转本月收入'
    for k in inc:
        add(t8, k, '""', off('-' + J(k)))
    add(t8, BNL, '""', '0', off('-(' + '+'.join(J(k) for k in inc) + ')'))
    t9 = '自动结转本月成本、费用'; add(t9, BNL, '""', off('+'.join(J(k) for k in cost)))
    for k in cost:
        add(t9, k, '""', '0', off(J(k)))
    t10 = '年底结转本年利润'; P = '-(' + '+'.join(Y(k) for k in PLK) + ')'; e = lambda s: off(f'IF(看月=12,MAX(0,{s}({P})),0)')
    add(t10, BNL, '""', e('')); add(t10, DIV, '"未分配利润"', e('-')); add(t10, DIV, '"未分配利润"', '0', e('')); add(t10, BNL, '""', '0', e('-'))
    T = [t1, t2, t3, t4, t5, t6, t7, t8, t9, t10]; bk.slots, bk.nkind = len(R), len(T); z = 4 + len(R)
    for i, (t, code, a_, d, c) in enumerate(R, 5):
        ws[f'A{i}'].value = T.index(t) + 1; ws[f'C{i}'].value = code if isinstance(code, int) else '=' + code; ws[f'D{i}'].value = '=' + a_; ws[f'E{i}'].value = f'=ROUND({d},2)' if d != '0' else 0; ws[f'F{i}'].value = f'=ROUND({c},2)' if c != '0' else 0
        ws[f'G{i}'].value = f'=IF(AND(E{i}=0,F{i}=0),0,1)'; ws[f'H{i}'].value = f'=N(H{i - 1})+G{i}'
    for i, t in enumerate(T, 5):
        ws[f'K{i}'].value, ws[f'L{i}'].value = i - 4, t; ws[f'M{i}'].value = f'=SUMIF($A$5:$A${z},K{i},$G$5:$G${z})'; ws[f'N{i}'].value = f'=IF(M{i}=0,0,_凭证!$B$3+COUNTIF(M$5:M{i},">0"))'; ws[f'O{i}'].value = f'=ROUNDUP(M{i}/{LP},0)'
        ws[f'P{i}'].value = f'=N(P{i - 1})+N(O{i - 1})' if i > 5 else 0; ws[f'Q{i}'].value = f'=Q{i - 1}+M{i - 1}' if i > 5 else '=2*_凭证!$B$3'


def printing(bk):
    """一页（一张凭证，行数多的分几页）占 14 行，A4 一张三页"""
    B0, a, z = 14, *bk.pz_rows; nk = 4 + bk.nkind; ws = sheet(bk.wb, '凭证打印', '凭证打印 · 照【记账凭证】选的公司、【首页】选的月份', f'一张 A4 印三页，一次最多 {NP} 页。全部录完、核对好再打印：前面补录一笔，后面的凭证号会往后移。', [28, 12, 38, 15, 15], '1F4E79', land=False)
    lab(ws, 'A3', '从第几页开始 →'); choose(ws, 'B3', 1, None, '0'); pg, = aux(ws, 'P', [('一共几页', f'=凭_逐笔+SUM(_汇总凭证!$O$5:$O${nk})')])
    say(ws, 'C3', f'="一共 "&{pg}&" 页（凭证 "&凭_张数&" 张）　现在是第 "&N($B$3)&"～"&MIN({pg},N($B$3)+{NP - 1})&" 页，打印时页码填 1～"&ROUNDUP(MAX(0,MIN({NP},{pg}-N($B$3)+1))/3,0)')
    st = Stamp(ws); KD = lambda c, i: f'INDEX(_汇总凭证!${c}$5:${c}${nk},{i})'; PZ = lambda c, i: f'INDEX(记账凭证!${c}${a}:${c}${z},{i})'
    for k in range(NP):
        r = 5 + k * B0; p, g, q, first, cnt, no = (f'${c}${r}' for c in 'GHIJKL'); on = lambda f, x='""': f'=IF({p}=0,{x},{f})'
        ws[f'G{r}'].value = f'=IF(AND(N($B$3)>=1,N($B$3)+{k}<={pg}),INT($B$3)+{k},0)'                 # 第几页
        ws[f'H{r}'].value = f'=IF({p}<=凭_逐笔,0,MATCH({p}-凭_逐笔-1,_汇总凭证!$P$5:$P${nk},1))'      # 汇总的第几种；0＝逐笔
        ws[f'I{r}'].value = f'=IF({g}=0,1,{p}-凭_逐笔-{KD("P", f"MAX(1,{g})")})'                      # 这张凭证的第几页
        ws[f'J{r}'].value = f'=IF({p}=0,0,IF({g}=0,2*{p}-1,{KD("Q", f"MAX(1,{g})")}+({q}-1)*{LP}+1))'; ws[f'K{r}'].value = f'=IF({p}=0,0,IF({g}=0,2,MIN({LP},{KD("M", f"MAX(1,{g})")}-({q}-1)*{LP})))'; ws[f'L{r}'].value = f'=IF({p}=0,0,{PZ("K", first)})'
        put(ws, f'A{r}', '记 账 凭 证', bold=True, size=14, h='center', box=False); ws.merge_cells(f'A{r}:E{r}'); ws.row_dimensions[r].height = 22
        put(ws, f'A{r + 1}', on(f'"单位："&INDEX(公司全称,MIN({NC},凭_公司))'), box=False, size=9); ws.merge_cells(f'A{r + 1}:B{r + 1}'); put(ws, f'C{r + 1}', on(PZ('A', first)), 'yyyy"年"m"月"d"日"', 'center', box=False)
        pages = f'IF({g}=0,1,{KD("O", f"MAX(1,{g})")})'; put(ws, f'D{r + 1}', on(f'"记字第 "&RIGHT("000"&{no},3)&" 号"&IF({pages}>1,"（"&{q}&"/"&{pages}&"）","")'), h='right', bold=True, box=False); ws.merge_cells(f'D{r + 1}:E{r + 1}')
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
    hide(ws, 'G', 'H', 'I', 'J', 'K', 'L'); ws.sheet_properties.pageSetUpPr.fitToPage = False; ws.page_setup.scale = 88; ws.page_setup.fitToWidth = None; ws.page_setup.fitToHeight = None; ws.print_options.horizontalCentered = True; ws.freeze_panes = 'A5'
    print_to(bk, ws, 'E', f'{4 + B0}+{B0}*MAX(0,MIN({NP - 1},{pg}-N($B$3)))', '$A$5'); return None


def build_pz(bk):
    turnover(bk); a = {'科目余额表': trial(bk)}; vouchers(bk); a['凭证打印'] = printing(bk)
    allc = NC + 1; tb = '+'.join(f'ABS(SUM({bk.tcol(allc, x)})-SUM({bk.tcol(allc, y)}))' for x, y in (('G', 'H'), ('I', 'J'))) + f'+ABS(SUM({bk.tcol(allc, "K")}))+ABS(SUM({bk.tcol(allc, "L")}))+SUM({bk.tcol(allc, "M")})'
    eq = '+'.join(f'ABS(_发生!$L${bk.tpos(i, BNL)}+_发生!$L${bk.tpos(i, DIV)}+_资负!${bk.bcol(i, 1)}${bk.bs["未分配利润"]})' for i in FR)
    checks = [('科目余额表平不平', f'=IF({tb}<0.01,IF({eq}<0.01,"✔ 平，跟资产负债表一致","※ 未分配利润跟资产负债表不一样"),"※ 不平")', '公式自动配平，不平多半是取数错位：关掉报表本不要存，重新打开再更新链接。'),
              ('记账凭证跟科目余额表', f'=IF(LEFT({bk.pz_ok},1)="✔","✔ 对得上","※ 对不上")', '看【记账凭证】第 4 行差多少。一个月逐笔的凭证超过 ' + f'{NV} 张会列不下，告诉我来加。')]
    return a, checks
