"""自己的报表：订单利润（挑着列）、店铺利润（标准的店铺对照后面加每店每月）、商品利润、仓库分析、平台对账。
两层利润：订单利润＝实际收入－这一单的全部成本；扣广告后＝再减这家店自己的销售费用（广告、月租、客服工资，照实际收入摊到商品）。"""
from kit_v import *
from order import FEES, UN0
from lay import *
FULL = dict(tc='头程关税', kd='平台扣点', yj='推广佣金', yf='尾程运费', cz='仓储操作', bz='包装费')
RT = '0.0%;[Red]-0.0%;"-"'
FK = [x[3] for x in FEES]                                           # kd yj tc yf cz bz
S_ = lambda am, *cd: f'SUMIFS(单_{am},' + ','.join(cd) + ')'
low = lambda ws, rng, p, q, line: [ws.conditional_formatting.add(rng, FormulaRule(formula=[f], font=Font(color=c, bold=True), fill=PatternFill(bgColor=b))) for f, c, b in ((f'AND(ISNUMBER({p}),N({p})<0)', 'FFC00000', 'FFFFD7D7'), (f'AND(ISNUMBER({q}),{q}<{line},{p}>0)', 'FFC55A11', 'FFFCE4D6'))]
SEL0 = lambda a, n: f'IF({a}="",0,IFERROR(MATCH({a},{n},0),-1))'       # 0＝全部，-1＝选错了


def store_rate(bk):
    """_店率：每个店铺在【商品利润】选的期间，自己的销售费用 ÷ 实际收入"""
    ws = bk.hidden('_店率', '每个店铺自己的销售费用（广告、月租、客服工资……选了这家店的）÷ 实际收入，拿来摊到商品'); [head(ws, f'{a}4', t) for a, t in zip('ABCD', ('第几个', '实际收入', '销售费用', '每元收入摊多少'))]
    for o in range(1, N_OB + 1):
        r = 4 + o; dj = lambda D_: f'+IF(商_起=看年月,{D_("j1")},{D_("j2")})'; ws[f'A{r}'].value = o; ws[f'B{r}'].value = f'={S_("sr", f"单_ox,{o}", IN_("单", "商_起"))}'; ws[f'C{r}'].value = f'=ROUND({obj_sum(bk, o, C_SELL, lambda p: IN_(p, "商_起"), dj)},2)'; ws[f'D{r}'].value = f'=IF(B{r}<=0,0,C{r}/B{r})'
    bk.name('店_率', f'_店率!$D$5:$D${4 + N_OB}'); bk.name('店_费', f'_店率!$C$5:$C${4 + N_OB}')


# ---------- 订单利润
N_LS = 500
def orders(bk):
    n = N_LS; W = [6, 12, 11, 19, 20, 11, 8, 13, 13] + [11.5] * 6 + [13, 9, 10]; ws = sheet(bk.wb, '订单利润', '订单利润 · 每一单赚多少，挑着看', f'黄色格子可以选。日期空着＝首页选的那个月；填了订单号＝这个订单的所有行（几个商品、后来的退款都加起来）。最多列 {n} 行，合计是全部的。', W, 'C55A11'); X = 'T'
    for a, t in (('A3', '从'), ('D3', '到'), ('F3', '店铺'), ('I3', '仓库'), ('A4', '订单号'), ('F4', '看哪些'), ('I4', '怎么排')):
        lab(ws, a, t)
    choose(ws, 'B3', None, None, DAYIN); join(ws, 'B3', 'C3'); choose(ws, 'E3', None, None, DAYIN); choose(ws, 'G3', None, '选对象'); join(ws, 'G3', 'H3'); choose(ws, 'J3', None, '选仓库'); join(ws, 'J3', 'K3'); choose(ws, 'B4', None, None, '@'); join(ws, 'B4', 'E4'); LOOK = ['全部', '只看亏本的', '只看利润低的', '只看有退款的']; choose(ws, 'G4', LOOK[0], '"' + ','.join(LOOK) + '"'); join(ws, 'G4', 'H4'); choose(ws, 'J4', '按日期', '"按日期,亏得多的在前面"'); join(ws, 'J4', 'K4')
    no = 'TRIM($B$4&"")'; lo, hi, sh, wh, od, lk, so, cnt, ln, bad = aux(ws, X, [('从', f'=IF(N($B$3)>0,$B$3,IF({no}<>"",启用日,月初))'), ('到', f'=IF(N($E$3)>0,$E$3,IF({no}<>"",60000,MAX(月末,N($B$3))))'), ('店铺', '=IF($G$3="",0,IFERROR(MATCH($G$3,对象表,0),-1))'), ('仓库', '=IF($J$3="",0,IFERROR(MATCH($J$3,仓库表,0),-1))'), ('订单号', f'={no}'), ('看', '=' + chain([(f'$G$4="{t}"', str(i)) for i, t in enumerate(LOOK, 1) if i > 1], '1')), ('排', '=IF($J$4="按日期",1,2)'), ('几行', '=COUNTIF(单_ck,">0")'), ('低利润线', '=参_利线'), ('亏本几行', '=COUNTIFS(单_ck,">0",单_lr,"<0")')])
    for k, a in zip('起 止 店 仓 单 看 序'.split(), (lo, hi, sh, wh, od, lk, so)):
        bk.name(f'查_{k}', f'订单利润!{a}')
    say(ws, 'L3', f'=IF(OR({sh}<0,{wh}<0),"※ 店铺或仓库没登记，请从下拉里选","共 "&{cnt}&" 行，亏本的 "&{bad}&" 行"&IF({cnt}>{n},"　※ 只列前 {n} 行（合计是全部的），请缩短日期",""))'); say(ws, 'L4', f'=IF(OR({cnt}=0,N($H$7)=0),"","每卖 100 元赚 "&TEXT($P$7/$H$7*100,"0.0")&" 元，平均每行赚 "&TEXT($P$7/{cnt},"#,##0.00")&" 元")', color='30561E'); ws.row_dimensions[5].height = 6
    H = [('序', None), ('日期', 'rq'), ('店铺', 'ox'), ('订单号', 'no'), ('商品', 'hx'), ('发货仓', 'w1'), ('净数量', 'jl'), ('实际收入', 'sr'), ('商品成本', 'cb')] + [(FULL[k], k) for k in FK[2:3] + FK[:2] + FK[3:]] + [('利润', 'lr'), ('利润率', None), ('录入本\n第几行', None)]
    for i, (t, _) in enumerate(H, 1):
        head(ws, (6, i), t, GREEN if 7 < i < 18 else BLUE)
    ws.row_dimensions[6].height = 32; [put(ws, (7, i), None, bg=SUB) for i in range(1, 19)]; put(ws, 'B7', '合计', bold=True, bg=SUB)
    for i, (t, k) in enumerate(H, 1):
        if 7 <= i <= 16:
            num(ws, (7, i), f'=ROUND(SUMIF(单_ck,">0",单_{k}),{4 if k == "jl" else 2})', QTY if k == 'jl' else MON, True, SUB, CUR)
    num(ws, 'Q7', '=IF(H7<=0,0,P7/H7)', RT, True, SUB, CUR); st = Stamp(ws); J = 'W'
    for k in range(1, n + 1):
        r = 7 + k; j = f'${J}{r}'; ws[f'{J}{r}'].value = f'=IF({k}>{cnt},0,MOD(LARGE(单_ck,{cnt}-{k - 1}),10^5))'; on = lambda f: f'=IF({j}=0,"",{f})'; g = lambda q: f'INDEX(单_{q},{j})'; nm = lambda q, t: f'IF({g(q)}=0,"（没登记）",INDEX({t},{m1(g(q))}))'
        L = [(on(str(k)), '0', 'center'), (on(g('rq')), DAY, 'center'), (on(nm('ox', '对象表')), None, 'center'), (on(g('no')), '@', 'center'), (on(nm('hx', '货品表')), None, 'left'), (on(nm('w1', '仓库表')), None, 'center'), (on(g('jl')), QTY, 'right')] + [(on(g(q)), MON, 'right') for _, q in H[7:16]] + [(on(f'IF({g("sr")}<=0,"",{g("lr")}/{g("sr")})'), RT, 'right'), (on(f'{j}+4'), '0', 'center')]
        for i, (f, fm, h) in enumerate(L, 1):
            st(r, i, f, i, fmt=fm, h=h, bold=i in (8, 16), **(dict(color='7F7F7F') if i in (1, 18) else {}))
    low(ws, f'P8:Q{7 + n}', '$P8', '$Q8', ln); hide(ws, J); ws.freeze_panes = 'F8'; ws.print_title_rows = '3:6'; print_to(bk, ws, 'R', f'8+MIN({n},{cnt})'); bk.ls = dict(cnt=f'订单利润!{cnt}')


# ---------- 店铺利润：标准的店铺对照、选一个看 12 个月，后面加每店每月
def store_months(bk):
    ws = bk.wb['店铺利润']; O, r = bk.objrow, max(bk.objone[t] for t, *_ in PL) + 4; h1 = O['tot'] - 1; ws[f'{O["at"]["毛"]}{h1}'].value = '订单利润\n(毛利)'; ws[f'{O["at"]["利"]}{h1}'].value = '扣广告、月租\n以后的利润'
    ws['A2'].value = '订单利润＝收入减掉这一单的全部成本；再减掉选了这家店的广告、月租、客服工资，就是「扣广告、月租以后的利润」。没选店铺的算公共的，最后按收入分摊（可以在录入本改成不分摊）。'
    bar(ws, r - 2, 'A', CL(O['w'] if 'w' in O else 20), '="三、每个店铺每个月（"&年度&"年，元）"', GREEN); lab(ws, f'A{r - 1}', '看什么 →'); choose(ws, f'B{r - 1}', '订单利润', '"订单利润,实际收入,卖出件数"'); q = f'$B${r - 1}'
    for i, t in enumerate(['店铺', '本年合计'] + [f'{m}月' for m in range(1, 13)], 1):
        head(ws, (r, i), t, GREEN)
    st = Stamp(ws); a = r + 1; z = r + N_OB + 1; F = lambda *cd: f'IF({q}="订单利润",{S_("lr", *cd)},IF({q}="实际收入",{S_("sr", *cd)},{S_("jl", *cd)}))'
    for o in range(1, N_OB + 2):
        x = r + o; st(x, 1, f'=INDEX(对象表,{o})&""' if o <= N_OB else '没选店铺、没登记的', 'n' if o <= N_OB else 'p', bg=AUTO if o > N_OB else None); st(x, 2, f'=ROUND(SUM(C{x}:N{x}),2)', 'b', fmt=MON, h='right', bold=True); k = o if o <= N_OB else 0
        for m in range(1, 13):
            st(x, 2 + m, f'=IF({m}>看月,0,' + (f'IF($A{x}="",0,ROUND({F(f"单_ox,{k}", AT("单", m))},2))' if k else f'ROUND({F("单_ox,0", AT("单", m))},2)') + ')', 'm', fmt=MON, h='right')
    dim(ws, f'B{a}:N{z - 1}', f'$A{a}'); e = z + 1; lab(ws, f'A{e}', '合计'); total(ws, e, [CL(i) for i in range(2, 15)], a, z); gm = bk.pl_row['　　毛利']
    put(ws, f'A{e + 1}', '不在订单里的成本', size=9); put(ws, f'A{e + 2}', '公司毛利（利润表）', bold=True)
    for i in range(2, 15):
        c = CL(i); p = f'利润表!${CL(i + 2)}${gm}' if i > 2 else f'利润表!$C${gm}'; num(ws, f'{c}{e + 2}', f'=IF({q}<>"订单利润",0,{p})', bold=True); num(ws, f'{c}{e + 1}', f'=IF({q}<>"订单利润",0,ROUND({c}{e + 2}-{c}{e},2))')
    put(ws, f'A{e + 3}', '「不在订单里的成本」＝盘点少了、领用、快递账单差额、先卖后进的补差，录在【进货领用】【费用登记】的（负数＝多花了），所以上面第一段的订单利润会比这里差一点点。', size=9, color='8B5E00', box=False); bk.sm = dict(q=f'B{r - 1}', a=a, tot=e)
    return f'$A$1:$T${e + 3}'


# ---------- 商品利润
def goods(bk):
    n = N_HP; H = [('商品', 22), ('分类', 10), ('卖出', 9), ('退回\n能再卖', 8), ('退款率', 8), ('实际收入', 13), ('商品成本', 13), ('头程关税', 11), ('平台扣点\n推广佣金', 12), ('运费、操作\n包装', 12), ('订单利润', 13), ('利润率', 9), ('摊到的广告\n月租', 12), ('扣广告后\n的利润', 13), ('扣广告后\n利润率', 9), ('月底库存', 9.5), ('最近30天\n卖出', 9), ('还能卖\n几天', 8.5), ('提醒', 26)]
    ws = sheet(bk.wb, '商品利润', '商品利润 · 哪个商品赚钱、哪个亏本', '照订单利润从高到低排。「扣广告后的利润」＝再减掉店铺自己的广告、月租、客服工资（照每家店的实际收入摊）。', [w for _, w in H], 'C55A11')
    for a, t in (('A3', '期间 →'), ('F3', '店铺 →'), ('I3', '仓库 →')):
        lab(ws, a, t)
    choose(ws, 'B3', '本月', PERIOD); join(ws, 'B3', 'C3'); choose(ws, 'G3', None, '选对象'); choose(ws, 'J3', None, '选仓库')
    lo, sc, wc, line, slow = aux(ws, 'V', [('期间起', LOW('$B$3')), ('店铺', '=' + SEL0('$G$3', '对象表')), ('仓库', '=' + SEL0('$J$3', '仓库表')), ('低利润线', '=参_利线'), ('滞销', '=参_滞销')]); bk.name('商_起', f'商品利润!{lo}'); store_rate(bk)
    say(ws, 'K3', f'={SPAN("$B$3")}&IF(OR(N({sc})<0,N({wc})<0),"　※ 店铺或仓库没登记，请从下拉里选","")')
    for i, (t, _) in enumerate(H, 1):
        head(ws, (4, i), t, PURPLE if i < 3 or i > 15 else GREEN)
    ws.row_dimensions[4].height = 32; bk.name('商_店', f'商品利润!{sc}'); bk.name('商_仓', f'商品利润!{wc}'); G = [('sl', 4), ('th', 4), ('cj', 2), ('tk', 2), ('sr', 2), ('cb', 2), ('tc', 2), ('kd', 2), ('yj', 2), ('yf', 2), ('cz', 2), ('bz', 2), ('lr', 2), ('gg', 2)]
    # 取数表先把每一行归到「第几个商品」（期间、店铺、仓库不合的＝0），这里只看那一栏
    ok = lambda v, w='w1': f'OR(商_仓=0,{v[w]}=商_仓)'; shop = lambda v: f'OR(商_店=0,{v["ox"]}=商_店)'; end = lambda v: f'{v["ym"]}>0,{v["ym"]}<=看年月'
    K = bk.key('单', '商', '商品序(商品利润选的)', lambda v, r: f'IF(AND({v["ym"]}>=商_起,{v["ym"]}<=看年月,{shop(v)},{ok(v)}),{v["hx"]},0)'); Q1 = bk.total('单', 'hx', '出', '到月底卖出(选的仓库)', lambda v, r: f'IF(AND({v["hs"]}>0,{end(v)},{ok(v)}),{v["jl"]},0)'); Q2 = bk.total('单', 'hx', '三十', '最近30天卖出', lambda v, r: f'IF(AND({v["rq"]}>月末-30,{v["rq"]}<=月末,{shop(v)},{ok(v)}),{v["jl"]},0)')
    Q3 = bk.total('进', 'hx', '入', '到月底进出(选的仓库)', lambda v, r: f'IF(AND({end(v)}),IF(AND({v["w1"]}>0,{ok(v)}),{v["dq"]},0)+IF(AND({v["w2"]}>0,{ok(v, "w2")}),{v["sl"]},0),0)')
    A1, A2, A3 = 'AS', 'AT', 'AU'; hide(ws, A1, A2, A3); bk.name('商_首', f'商品利润!${A2}$6:${A2}${5 + N_HP}')               # 每个商品第一次在取数表第几行：进货、订单、订单里合条件的
    for i in range(1, N_HP + 1):
        for c, q in ((A1, '进_hx'), (A2, '单_hx'), (A3, K)):
            ws[f'{c}{5 + i}'].value = f'=IF(INDEX(货品表,{i})="",0,{first(q, i)})'
    stk = lambda r: f'ROUND({got(Q3, f"${A1}{r}")}-{got(Q1, f"${A2}{r}")},4)'; m30 = lambda r: got(Q2, f'${A2}{r}'); val = lambda k: (lambda i, r, V: f'ROUND({some(K, i, "单_sl", f"${A3}{r}") + "-" + some(K, i, "单_jl", f"${A3}{r}") if k == "th" else some(K, i, "单_" + k, f"${A3}{r}")},{dict(G)[k]})')
    J, V, cnt = ranked(ws, n, 6, n, 'Z', [val(k) for k, _ in G] + [lambda i, r, V: stk(r), lambda i, r, V: f'ROUND({m30(r)},4)'], lambda v: v[12], lambda i: f'INDEX(货品表,{i})=""'); at_ = {k: v for (k, _), v in zip(G + [('kq', 0), ('30', 0)], V)}; st = Stamp(ws)
    def line_(r, g, j=None):
        """g(键)＝公式文字"""
        t = j is None; on = (lambda f: '=' + f) if t else (lambda f: f'=IF({j}=0,"",{f})'); w = lambda i, f, fm, b=False: st(r, i, f, (i, t), fmt=fm, h='right', bold=t or b, bg=SUB if t else None, color=CUR if t else None); s = lambda *k: 'ROUND(' + '+'.join(g(x) for x in k) + ',2)'
        w(3, on(g('sl')), QTY); w(4, on(g('th')), QTY); w(5, on(f'IF({g("cj")}<=0,0,{g("tk")}/{g("cj")})'), RT); w(6, on(g('sr')), MON, True); w(7, on(g('cb')), MON); w(8, on(g('tc')), MON); w(9, on(s('kd', 'yj')), MON); w(10, on(s('yf', 'cz', 'bz')), MON); w(11, on(g('lr')), MON, True); w(12, on(f'IF({g("sr")}<=0,"",{g("lr")}/{g("sr")})'), RT, True); w(13, on(g('gg')), MON); w(14, on(s('lr') [:-3] + f'-{g("gg")},2)'), MON, True); w(15, on(f'IF({g("sr")}<=0,"",({g("lr")}-{g("gg")})/{g("sr")})'), RT)
        w(16, on(g('kq')) if not t else None, QTY); w(17, on(g('30')) if not t else None, QTY); w(18, on(f'IF(OR({g("kq")}<=0,{g("30")}<=0),"",ROUND({g("kq")}/{g("30")}*30,0))') if not t else None, '#,##0')
    lab(ws, 'A5', '合计'); put(ws, 'B5', None, bg=SUB); put(ws, 'S5', None, bg=SUB); allc = (f'单_ox,IF({sc}=0,">=0",{sc})', f'单_w1,IF({wc}=0,">=0",{wc})', IN_('单', lo)); line_(5, lambda k: f'ROUND({S_("sl", *allc) + "-" + S_("jl", *allc) if k == "th" else S_(k, *allc)},{dict(G)[k]})'); put(ws, 'P5', None, bg=SUB)
    for k in range(1, n + 1):
        r = 5 + k; j = f'${J}{r}'; st(r, 1, f'=IF({j}=0,"",INDEX(货品表,{j}))', 'n'); st(r, 2, f'=IF({j}=0,"",INDEX(货品类,{j})&"")', 'c', h='center'); line_(r, lambda q: f'INDEX({at_[q]},{j})', j)
        st(r, 19, f'=IF({j}=0,"",' + chain([(f'K{r}<0', '"※ 亏本"'), (f'AND(N(L{r})<{line},F{r}>0)', '"△ 利润低"'), (f'N{r}<0', '"△ 扣掉广告就亏本"')]) + f'&IF(P{r}<=0,"",IF(Q{r}<=0,"　△ 30 天没卖出去",IF(N(R{r})>{slow},"　△ 滞销",IF(N(R{r})<7,"　△ 快断货","")))))', 'w', size=9)
    low(ws, f'K6:L{5 + n}', '$K6', '$L6', line); ws.conditional_formatting.add(f'N6:O{5 + n}', FormulaRule(formula=['AND(ISNUMBER($N6),N($N6)<0)'], font=RED, fill=WARN)); marks(ws, f'S6:S{5 + n}'); ws.freeze_panes = 'B6'; ws.print_title_rows = '3:4'; print_to(bk, ws, 'S', f'6+{cnt}'); bk.gd = dict(J=J, cnt=cnt, V=at_)


# ---------- 仓库分析
def houses(bk):
    ws = sheet(bk.wb, '仓库分析', '仓库分析 · 自仓、海外仓、代工直发，哪种划算', '海外仓的头程、关税已经加进商品成本（调拨时录的）；「头程关税」这一栏是每件先估的。代工直发不占库存。', [18, 12] + [13] * 12, '7030A0'); lab(ws, 'A3', '期间 →'); choose(ws, 'B3', '本月', PERIOD); lo, days = aux(ws, 'P', [('期间起', LOW('$B$3')), ('几天', None)]); ws[days.replace('$', '')].value = f'=月末-DATE(INT({lo}/100),MOD({lo},100),1)+1'; say(ws, 'C3', '=' + SPAN('$B$3')); P = IN_('单', lo)
    A = [('发货单数', 'fd'), ('净数量', 'jl'), ('实际收入', 'sr'), ('收入占比', None), ('商品成本', 'cb'), ('头程关税', 'tc'), ('扣点、佣金', 'kj'), ('尾程运费', 'yf'), ('仓储操作', 'cz'), ('包装费', 'bz'), ('订单利润', 'lr'), ('利润率', None), ('每件利润', None)]; g = lambda k, *cd: f'ROUND({S_("kd", *cd)}+{S_("yj", *cd)},2)' if k == 'kj' else f'ROUND({S_(k, *cd)},{4 if k == "jl" else 2})'
    bar(ws, 5, 'A', 'N', '一、三种仓库对照', PURPLE); head(ws, 'A6', '仓库类型', PURPLE); [head(ws, (6, i), t, PURPLE) for i, (t, _) in enumerate(A, 2)]
    for i, t in enumerate(WT + ['没选仓库的', '合计'], 1):
        r = 6 + i; z = i == 5; cd = ([] if z else [f'单_lx,{i % 4}']) + [P]; put(ws, f'A{r}', t, bold=True, bg=SUB if z else None); kw = dict(bold=z, bg=SUB if z else None, color=CUR if z else None)
        for q, (t2, k) in enumerate(A, 2):
            num(ws, (r, q), '=' + g(k, *cd) if k else {'收入占比': f'=IF($D$11=0,0,D{r}/$D$11)', '利润率': f'=IF(D{r}<=0,0,L{r}/D{r})', '每件利润': f'=IF(C{r}<=0,0,ROUND(L{r}/C{r},2))'}[t2], CNT if k == 'fd' else QTY if k == 'jl' else MON if k or t2 == '每件利润' else RT, **({**kw, 'bold': True} if k in ('sr', 'lr') else kw))
    ws.conditional_formatting.add('L7:M10', FormulaRule(formula=['$L7<0'], font=RED, fill=WARN))
    bar(ws, 13, 'A', 'N', '二、每卖 100 元，钱花在哪里', PURPLE); head(ws, 'A14', '仓库类型', PURPLE); PART = [('商品成本', 'F'), ('头程关税', 'G'), ('扣点、佣金', 'H'), ('尾程运费', 'I'), ('仓储操作', 'J'), ('包装费', 'K'), ('剩下的利润', 'L')]; [head(ws, (14, i), t, PURPLE) for i, (t, _) in enumerate(PART, 2)]
    for i, t in enumerate(WT + ['全部'], 1):
        r, s = 14 + i, 6 + i if i < 4 else 11; put(ws, f'A{r}', t, bold=True, bg=SUB if i == 4 else None)
        for q, (_, c) in enumerate(PART, 2):
            num(ws, (r, q), f'=IF($D${s}<=0,0,ROUND({c}{s}/$D${s}*100,2))', '0.0;[Red]-0.0;"-"', c == 'L', SUB if i == 4 else None)
    bar(ws, 20, 'A', 'N', '三、每个仓库', PURPLE); B_ = ['仓库', '类型', '发货单数', '净数量', '实际收入', '订单利润', '利润率', '亏本的行数', '每件运费\n操作包装', '库存数量\n(月底)', '库存金额\n(月底)', '库存够卖\n几天', '欠谁']; [head(ws, (21, i), t, PURPLE) for i, t in enumerate(B_, 1)]; ws.merge_cells('M21:N21'); ws['N21'].border = BOX; ws.row_dimensions[21].height = 32; st = Stamp(ws)
    for w in range(1, N_WH + 1):
        r = 21 + w; cd = [f'单_w1,{w}', P]; on = lambda f, z='0': f'=IF($A{r}="",{z},{f})'; E = END('进'); st(r, 1, f'=INDEX(仓库表,{w})&""', 'n', bold=True); st(r, 2, on(f'CHOOSE(INDEX(仓库类,{w}),"{WT[0]}","{WT[1]}","{WT[2]}")', '""'), 'c', h='center')
        for i, (f, fm) in enumerate([(g('fd', *cd), CNT), (g('jl', *cd), QTY), (g('sr', *cd), MON), (g('lr', *cd), MON), (f'IF(E{r}<=0,0,F{r}/E{r})', RT), (f'COUNTIFS(单_w1,{w},单_lr,"<0",{P})', CNT), (f'IF(D{r}<=0,0,ROUND(({S_("yf", *cd)}+{S_("cz", *cd)}+{S_("bz", *cd)})/D{r},2))', MON), (f'ROUND(SUMIFS(进_dq,进_w1,{w},{E})+SUMIFS(进_sl,进_w2,{w},{E})-{S_("jl", f"单_w1,{w}", "单_hs,{0}".format(chr(34) + ">0" + chr(34)), END("单"))},4)', QTY),
                                    (f'ROUND(SUMIFS(进_iv,进_w1,{w},{E})+SUMIFS(进_yk,进_w2,{w},{E})-SUMIFS(进_cx,进_w2,{w},{E})+SUMIFS(进_fe,进_w2,{w},{E})-{S_("kc", f"单_w1,{w}", END("单"))},2)', MON), (f'IF(OR(K{r}<=0,{S_("kc", *cd)}<=0),0,ROUND(K{r}/{S_("kc", *cd)}*{days},0))', CNT)], 3):
            st(r, i, on(f), i, fmt=fm, h='right', bold=i in (5, 6, 11))
        st(r, 13, on(f'INDEX(仓库单,{w})&""', '""'), 'u'); st(r, 14, None, 'u'); ws.merge_cells(f'M{r}:N{r}')
    r = 22 + N_WH; lab(ws, f'A{r}', '合计'); put(ws, f'B{r}', None, bg=SUB); total(ws, r, 'CDEFHJK', 22, r - 1); ws[f'C{r}'].number_format = ws[f'H{r}'].number_format = CNT; ws[f'D{r}'].number_format = ws[f'J{r}'].number_format = QTY; num(ws, f'G{r}', f'=IF(E{r}<=0,0,F{r}/E{r})', RT, True, SUB, CUR); [put(ws, f'{c}{r}', None, bg=SUB) for c in 'ILMN']; ws.merge_cells(f'M{r}:N{r}'); dim(ws, f'C22:L{r - 1}', '$A22'); ws.freeze_panes = 'B5'
    say(ws, f'A{r + 1}', f'=IF(ABS(K{r}-{gd(bk, STK, "R")})<0.05,"✔ 各仓库存金额加起来等于资产负债表的存货","※ 各仓库存金额跟资产负债表的存货差 "&TEXT(K{r}-{gd(bk, STK, "R")},"#,##0.00"))', color='30561E'); return f'$A$1:$N${r + 1}'


# ---------- 平台对账
def platforms(bk):
    HD = ['期初没结', '成交额', '退款', '平台扣点', '推广佣金', '该结给我们', '已经到账', '其他调整', '期末没结']; ws = sheet(bk.wb, '平台对账', '平台对账 · 每个店铺该结多少、到账多少、还欠多少', '该结＝成交额－退款－扣点－佣金。到账在录入本【资金流水】选「平台结算到账」和店铺。', [14, 15] + [14.5] * 9 + [15, 22], '30561E'); lab(ws, 'A3', '期间 →'); choose(ws, 'B3', '本月', PERIOD); lo, one = aux(ws, 'Q', [('期间起', LOW('$B$3')), ('看哪个店', None)]); say(ws, 'C3', '=' + SPAN('$B$3'))
    key = lambda o: f'(3*10^6+{o})'; pay = lambda o, cd: '-(' + ''.join(('+' if g > 0 else '-') + f'SUMIFS({p}_{am},{p}_{k},{key(o)},{cd(p)})' for p, k, am, g, _ in bk.pty[3] if p == '资').lstrip('+') + ')'; adj = lambda o, cd: ''.join(('+' if g > 0 else '-') + f'SUMIFS({p}_{am},{p}_{k},{key(o)},{cd(p)})' for p, k, am, g, _ in bk.pty[3] if p == '分').lstrip('+')
    opn = lambda o, cd: f'SUMIF(期_dx,{o},期_平台货款)' + ''.join(('+' if g > 0 else '-') + f'SUMIFS({p}_{am},{p}_{k},{key(o)},{cd(p)})' for p, k, am, g, _ in bk.pty[3]); od = lambda k, o, cd: f'SUMIFS(单_{k},单_dx,{o},{cd("单")})'
    def line(r, o, cd, bf, gate, st):
        on = lambda f: f'=IF({gate},0,ROUND({f},2))'; v = dict(C=opn(o, bf), D=od('cj', o, cd), E=od('tk', o, cd), F=od('kd', o, cd), G=od('yj', o, cd), H=f'D{r}-E{r}-F{r}-G{r}', I=pay(o, cd), J=adj(o, cd), K=f'C{r}+H{r}-I{r}+J{r}')
        for c, f in v.items():
            st(r, CI(c), on(f), 'm' + str(c in 'HIK'), fmt=MON, h='right', bold=c in 'HIK')
    n = N_OB; bar(ws, 5, 'A', 'M', '一、每个店铺', GREEN); [head(ws, (6, i), t, GREEN) for i, t in enumerate(['平台', '店铺'] + HD + ['其中超过\n30 天的', '提醒'], 1)]; ws.row_dimensions[6].height = 32; lab(ws, 'A7', '合计'); put(ws, 'B7', None, bg=SUB); put(ws, 'M7', None, bg=SUB); total(ws, 7, 'CDEFGHIJKL', 8, 8 + n); st = Stamp(ws); per, bef = (lambda p: IN_(p, lo)), (lambda p: BE(p, lo))
    # 照平台排在一起：右边藏的一栏＝第几个平台 × 1000 ＋ 第几个店铺
    for o in range(1, n + 1):
        ws[f'T{7 + o}'].value = f'=IF(INDEX(对象表,{o})="","",IFERROR(MATCH(INDEX(对象台,{o}),平台表,0),99)*1000+{o})'
    for k in range(1, n + 2):
        r = 7 + k; j = f'$U{r}'; lost = k == n + 1; ws[f'U{r}'].value = f'=IF({k}>COUNT($T$8:$T${7 + n}),0,{UN0}+MOD(SMALL($T$8:$T${7 + n},{k}),1000))' if not lost else 9999
        st(r, 1, f'=IF({j}=0,"",INDEX(对象台,{j}-{UN0})&"")' if not lost else None, 'a', h='center'); st(r, 2, f'=IF({j}=0,"",INDEX(对象表,{j}-{UN0}))' if not lost else '没选店铺的', 'b', bold=True); line(r, 0 if lost else j, per, bef, f'{j}=0', st)
        if lost:                                                    # 没登记的：往来键是 9999，订单上的店铺序是 0
            for c, f in (('C', opn(9999, bef)), ('I', pay(9999, per)), ('J', adj(9999, per))):
                ws[f'{c}{r}'].value = f'=ROUND({f},2)'
        st(r, 12, f'=IF({j}=0,0,ROUND(MAX(0,K{r}-MAX(0,{od("ys", "0" if lost else j, lambda p: "单_rq," + chr(34) + ">" + chr(34) + "&(月末-30),单_rq," + chr(34) + "<=" + chr(34) + "&月末")})),2))', 'mFalse'); st(r, 13, f'=IF({j}=0,"",IF(K{r}<-0.004,"△ 到账比该结的多",IF(L{r}>0.004,"△ 有超过 30 天没结的","")))' if not lost else f'=IF(OR(K{r}<>0,D{r}<>0,I{r}<>0),"※ 有没选店铺的行","")', 'w', size=9)
    e = 8 + n; dim(ws, f'C8:L{e - 1}', '$B8'); marks(ws, f'M8:M{e}'); ws.conditional_formatting.add(f'L8:L{e}', FormulaRule(formula=['L8>0.004'], font=RED)); hide(ws, 'T', 'U')
    r = e + 1; say(ws, f'A{r}', f'=IF(ABS(K7-{gd(bk, PLA, "R")})<0.05,"✔ 期末没结等于资产负债表的平台未结货款","※ 跟资产负债表的平台未结货款差 "&TEXT(K7-{gd(bk, PLA, "R")},"#,##0.00"))', color='30561E'); bk.pf_ok = f'平台对账!$A${r}'
    r += 2; bar(ws, r, 'A', 'M', '二、每个平台', GREEN); r += 1; [head(ws, (r, i), t, GREEN) for i, t in enumerate(['平台', '几个店铺'] + HD + ['其中超过\n30 天的', '订单利润'], 1)]; ws.row_dimensions[r].height = 32; p0 = r + 1; sp = Stamp(ws)
    for i in range(1, N_PF + 1):
        r += 1; sp(r, 1, f'=INDEX(平台表,{i})&""', 'a', h='center', bold=True); sp(r, 2, f'=IF($A{r}="",0,COUNTIF($A$8:$A${e - 1},$A{r}))', 'n', fmt=CNT, h='center')
        for c in 'CDEFGHIJKL':
            sp(r, CI(c), f'=IF($A{r}="",0,ROUND(SUMIF($A$8:$A${e - 1},$A{r},{c}$8:{c}${e - 1}),2))', 'm' + str(c in 'HIK'), fmt=MON, h='right', bold=c in 'HIK')
        sp(r, 13, f'=IF($A{r}="",0,ROUND(SUMPRODUCT((对象台=$A{r})*SUMIFS(单_lr,单_ox,ROW(对象台)-4,{per("单")})),2))', 'mTrue', fmt=MON, h='right', bold=True)
    dim(ws, f'B{p0}:M{r}', f'$A{p0}'); bk.pf = dict(a=8, p=p0)
    r += 2; bar(ws, r, 'A', 'M', '="三、选一个店铺，看"&年度&"年每个月"', GREEN); r += 1; lab(ws, f'A{r}', '选店铺 →'); choose(ws, f'B{r}', '=INDEX(选对象,1)', '选对象'); ws[one.replace('$', '')].value = f'=IF($B${r}="",0,IFERROR({UN0}+MATCH($B${r},对象表,0),0))'; bk.pf['sel'] = f'B{r}'; say(ws, f'C{r}', f'=IF({one}=0,"※ 请从下拉里选店铺","")'); r += 1; [head(ws, (r, i), t, GREEN) for i, t in enumerate(['月份', None] + HD, 1)]; ws.merge_cells(f'A{r}:B{r}'); m0 = r + 1; bk.pf['m'] = m0; sm = Stamp(ws)
    for m in range(1, 13):
        r += 1; sm(r, 1, f'{m}月', 'a', h='center'); sm(r, 2, None, 'a'); ws.merge_cells(f'A{r}:B{r}'); line(r, one, lambda p: AT(p, m), lambda p: f'{p}_ym,">0",{p}_ym,"<"&(年零+{m})', f'OR({one}=0,{m}>看月)', sm)
    r += 1; lab(ws, f'A{r}', '本年合计'); join(ws, f'A{r}', f'B{r}'); total(ws, r, 'DEFGHIJ', m0, r - 1); num(ws, f'C{r}', f'=C{m0}', MON, True, SUB, CUR); num(ws, f'K{r}', f'=INDEX(K{m0}:K{r - 1},看月)', MON, True, SUB, CUR); ws.freeze_panes = 'C5'
    return f'$A$1:$M${r}'
