"""自己的报表：订单利润（挑着列）、店铺利润（标准的店铺对照后面加每店每月）、款式分析（按款号）、颜色尺码（选一个款号）、平台对账、加工单；资金汇总后面接外币货款、汇兑损益；进销存列全部 SKU。
两层利润：订单利润＝实际收入－这一单的全部成本；扣广告后＝再减这家店自己的销售费用（广告、会员费、客服工资，照实际收入摊到款式）。"""
import inspect
import re
import kit_v
from kit_v import *
from order import FEES, UN0
from lay import *
RT = '0.0%;[Red]-0.0%;"-"'
FK = [x[3] for x in FEES]                                           # kd sx fa gj yf cz bz
NAME = {'kd': '平台扣点', 'sx': '手续费', 'fa': '售后罚款', 'gj': '国际运费', 'yf': '快递运费', 'cz': '仓储操作', 'bz': '包装吊牌'}
S_ = lambda am, *cd: f'SUMIFS(单_{am},' + ','.join(cd) + ')'
low = lambda ws, rng, p, q, line: [ws.conditional_formatting.add(rng, FormulaRule(formula=[f], font=Font(color=c, bold=True), fill=PatternFill(bgColor=b))) for f, c, b in ((f'AND(ISNUMBER({p}),N({p})<0)', 'FFC00000', 'FFFFD7D7'), (f'AND(ISNUMBER({q}),{q}<{line},{p}>0)', 'FFC55A11', 'FFFCE4D6'))]
SEL = lambda a, n: f'IF({a}="",">=0",IFERROR(MATCH({a},{n},0),-1))'      # 没选＝全部；选错了＝没有
SEAS = ['春', '夏', '秋', '冬', '四季']
near = '单_rq,">"&(月末-30)', '单_rq,"<="&月末'                       # 最近 30 天


def store_rate(bk):
    """_店率：每个店铺在【款式分析】选的期间，自己的销售费用 ÷ 实际收入"""
    ws = bk.hidden('_店率', '每个店铺自己的销售费用（广告、会员费、客服工资……选了这家店的）÷ 实际收入，拿来摊到款式'); [head(ws, f'{a}4', t) for a, t in zip('ABCD', ('第几个', '实际收入', '销售费用', '每元收入摊多少'))]
    for o in range(1, N_OB + 1):
        r = 4 + o; dj = lambda D_: f'+IF(款_起=看年月,{D_("j1")},{D_("j2")})'; ws[f'A{r}'].value = o; ws[f'B{r}'].value = f'={S_("sr", f"单_ox,{o}", IN_("单", "款_起"))}'; ws[f'C{r}'].value = f'=ROUND({obj_sum(bk, o, C_SELL, lambda p: IN_(p, "款_起"), dj)},2)'; ws[f'D{r}'].value = f'=IF(B{r}<=0,0,C{r}/B{r})'
    bk.name('店_率', f'_店率!$D$5:$D${4 + N_OB}')


# ---------- 订单利润
N_LS = 500
def orders(bk):
    n = N_LS; W = [6, 12, 13, 17, 20, 11, 8.5, 13.5, 13.5] + [11.5] * 7 + [13.5, 9, 10]; ws = sheet(bk.wb, '订单利润', '订单利润 · 每一单赚多少，挑着看', f'黄色格子可以选。日期空着＝首页选的那个月；填了订单号＝这个订单的所有行（几个 SKU、后来的退款都加起来）。最多列 {n} 行，合计是全部的。', W, 'C55A11'); X = 'U'
    for a, t in (('A3', '从'), ('D3', '到'), ('F3', '店铺'), ('I3', '仓库'), ('A4', '订单号'), ('F4', '款号'), ('I4', '看哪些'), ('L4', '怎么排')):
        lab(ws, a, t)
    LOOK = ['全部', '只看亏本的', '只看利润低的', '只看有退款、罚款的']; choose(ws, 'B3', None, None, DAYIN); join(ws, 'B3', 'C3'); choose(ws, 'E3', None, None, DAYIN); choose(ws, 'G3', None, '选对象'); join(ws, 'G3', 'H3'); choose(ws, 'J3', None, '选仓库'); join(ws, 'J3', 'K3'); choose(ws, 'B4', None, None, '@'); join(ws, 'B4', 'E4'); choose(ws, 'G4', None, '选款号'); join(ws, 'G4', 'H4'); choose(ws, 'J4', LOOK[0], '"' + ','.join(LOOK) + '"'); join(ws, 'J4', 'K4'); choose(ws, 'M4', '按日期', '"按日期,亏得多的在前面"'); join(ws, 'M4', 'N4')
    no = 'TRIM($B$4&"")'; lo, hi, sh, wh, kh, od, lk, so, cnt, ln, bad = aux(ws, X, [('从', f'=IF(N($B$3)>0,$B$3,IF({no}<>"",启用日,月初))'), ('到', f'=IF(N($E$3)>0,$E$3,IF({no}<>"",60000,MAX(月末,N($B$3))))'), ('店铺', PICK2('$G$3', '对象表')), ('仓库', PICK2('$J$3', '仓库表')), ('款号', PICK2('$G$4', '货品款号')), ('订单号', f'={no}'), ('看', '=' + chain([(f'$J$4="{t}"', str(i)) for i, t in enumerate(LOOK, 1) if i > 1], '1')), ('排', '=IF($M$4="按日期",1,2)'), ('几行', '=COUNTIF(单_ck,">0")'), ('低利润线', '=参_利线'), ('亏本几行', '=COUNTIFS(单_ck,">0",单_lr,"<0")')])
    for k, a in zip('起 止 店 仓 款 单 看 序'.split(), (lo, hi, sh, wh, kh, od, lk, so)):
        bk.name(f'查_{k}', f'订单利润!{a}')
    say(ws, 'L3', f'=IF(OR({sh}<0,{wh}<0,{kh}<0),"※ 店铺、仓库、款号没登记，请从下拉里选","共 "&{cnt}&" 行，亏本的 "&{bad}&" 行"&IF({cnt}>{n},"　※ 只列前 {n} 行（合计是全部的），请缩短日期",""))'); say(ws, 'O4', f'=IF(OR({cnt}=0,N($H$7)=0),"","每卖 100 元赚 "&TEXT($Q$7/$H$7*100,"0.0")&" 元")', color='30561E'); ws.row_dimensions[5].height = 6
    H = [('序', None), ('日期', 'rq'), ('店铺', 'ox'), ('订单号', 'no'), ('SKU', 'hx'), ('发货仓', 'w1'), ('净数量', 'jl'), ('实际收入', 'sr'), ('商品成本', 'cb')] + [(NAME[k], k) for k in FK] + [('利润', 'lr'), ('利润率', None), ('录入本\n第几行', None)]; W_ = len(H)
    for i, (t, _) in enumerate(H, 1):
        head(ws, (6, i), t, GREEN if 7 < i < W_ else BLUE)
    ws.row_dimensions[6].height = 32; [put(ws, (7, i), None, bg=SUB) for i in range(1, W_ + 1)]; lab(ws, 'A7', ''); put(ws, 'B7', '合计', bold=True, bg=SUB)
    for i, (t, k) in enumerate(H, 1):
        if 7 <= i <= W_ - 2:
            num(ws, (7, i), f'=ROUND(SUMIF(单_ck,">0",单_{k}),{4 if k == "jl" else 2})', QTY if k == 'jl' else MON, True, SUB, CUR)
    num(ws, 'R7', '=IF(H7<=0,0,Q7/H7)', RT, True, SUB, CUR); st = Stamp(ws); J = 'X'
    for k in range(1, n + 1):
        r = 7 + k; j = f'${J}{r}'; ws[f'{J}{r}'].value = f'=IF({k}>{cnt},0,MOD(LARGE(单_ck,{cnt}-{k - 1}),10^5))'; on = lambda f: f'=IF({j}=0,"",{f})'; g = lambda q: f'INDEX(单_{q},{j})'; nm = lambda q, t: f'IF({g(q)}=0,"（没登记）",INDEX({t},{m1(g(q))}))'
        L = [(on(str(k)), '0', 'center'), (on(g('rq')), DAY, 'center'), (on(nm('ox', '对象表')), None, 'center'), (on(g('no')), '@', 'center'), (on(nm('hx', '货品表')), None, 'left'), (on(nm('w1', '仓库表')), None, 'center'), (on(g('jl')), QTY, 'right')] + [(on(g(q)), MON, 'right') for _, q in H[7:W_ - 2]] + [(on(f'IF({g("sr")}<=0,"",{g("lr")}/{g("sr")})'), RT, 'right'), (on(f'{j}+4'), '0', 'center')]
        for i, (f, fm, h) in enumerate(L, 1):
            st(r, i, f, i, fmt=fm, h=h, bold=i in (8, 17), **(dict(color='7F7F7F') if i in (1, W_) else {}))
    low(ws, f'Q8:R{7 + n}', '$Q8', '$R8', ln); hide(ws, J); ws.freeze_panes = 'F8'; ws.print_title_rows = '3:6'; print_to(bk, ws, 'S', f'8+MIN({n},{cnt})')


PICK2 = lambda a, names: f'=IF({a}="",0,IFERROR(MATCH({a}&"",{names},0),-1))'      # 没选＝0，选错了＝-1


# ---------- 店铺利润：标准的店铺对照、选一个看 12 个月，后面加每店每月
def store_months(bk):
    ws = bk.wb['店铺利润']; O, r = bk.objrow, max(bk.objone[t] for t, *_ in PL) + 4; h1 = O['tot'] - 1; ws[f'{O["at"]["毛"]}{h1}'].value = '订单利润\n(毛利)'; ws[f'{O["at"]["利"]}{h1}'].value = '扣广告、会员费\n以后的利润'; W = 2 + len(O['at'])
    ws['A2'].value = '订单利润＝收入减掉这一单的全部成本；再减掉选了这家店的广告、会员费、客服工资，就是「扣广告、会员费以后的利润」。没选店铺的算公共的，最后按收入分摊（可以在录入本改成不分摊）。'
    bar(ws, r - 2, 'A', CL(W), '="三、每个店铺每个月（"&年度&"年，元）"', GREEN); lab(ws, f'A{r - 1}', '看什么 →'); choose(ws, f'B{r - 1}', '订单利润', '"订单利润,实际收入,卖出件数"'); q = f'$B${r - 1}'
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
    put(ws, f'A{e + 3}', '「不在订单里的成本」＝盘点少了、领用、平台另外扣的罚款、快递账单差额、先卖后进的补差，录在【进货领用】【费用登记】【资金流水】的（负数＝多花了），所以上面第一段的订单利润会比这里差一点点。', size=9, color='8B5E00', box=False); bk.sm = dict(q=f'B{r - 1}', a=a, tot=e)
    return f'$A$1:${CL(W)}${e + 3}'


# ---------- 款式分析
G_ = [('sl', 4), ('th', 4), ('cj', 2), ('tk', 2), ('sr', 2), ('cb', 2), ('pt', 2), ('yz', 2), ('lr', 2), ('gg', 2)]
SUMK = dict(pt=('kd', 'sx', 'fa'), yz=('gj', 'yf', 'cz', 'bz'))
def _am(k, *cd):
    """一项的合计：th 退回来的件数、pt 平台扣的、yz 运费包装"""
    return f'{S_("sl", *cd)}-{S_("jl", *cd)}' if k == 'th' else '+'.join(S_(x, *cd) for x in SUMK.get(k, (k,)))


SORT = ['利润从高到低', '卖得多的在前面', '库存多的在前面', '亏得多的在前面']
def warn(kq, q30, days, slow, lr, lv, line, sr, extra=''):
    """亏本、利润低 ＋ 滞销、快断货"""
    a = chain([(f'{lr}<0', '"※ 亏本"'), (f'AND(N({lv})<{line},{sr}>0)', '"△ 利润低"')] + ([(f'{extra}<0', '"△ 扣掉广告就亏本"')] if extra else []))
    return f'TRIM({a}&IF({kq}<=0,"",IF({q30}<=0," △ 滞销，30 天没卖出去",IF(N({days})>{slow}," △ 滞销，库存太多",IF(N({days})<7," △ 快断货","")))))'


def styles(bk):
    n = N_KS; H = [('款号', 14), ('品类', 9), ('季节', 7), ('有几个\nSKU', 7), ('卖出\n(减退回)', 9.5), ('退回来\n能再卖', 8.5), ('退款率', 8), ('实际收入', 13), ('商品成本', 13), ('平台扣的\n(扣点手续\n费罚款)', 11), ('运费\n操作包装', 11), ('订单利润', 13), ('利润率', 8.5), ('摊到的广告\n会员费', 11), ('扣广告后\n的利润', 13), ('月底库存\n(件)', 9.5), ('库存金额', 13), ('动销率\n(有卖出的\nSKU 占比)', 9), ('最近30天\n卖出', 9), ('还能卖\n几天', 8.5), ('提醒', 32)]
    ws = sheet(bk.wb, '款式分析', '款式分析 · 哪个款好卖、哪个款赚钱、哪个款压货', '一行一个款号（面料辅料不算）。「扣广告后的利润」＝再减掉店铺自己的广告、会员费、客服工资（照每家店的实际收入摊）。看某一款的颜色、尺码，去【颜色尺码】。', [w for _, w in H], 'C55A11'); X = 'X'
    for a, t in (('A3', '期间 →'), ('E3', '店铺 →'), ('I3', '季节 →'), ('K3', '怎么排 →')):
        lab(ws, a, t)
    choose(ws, 'B3', '本月', PERIOD); join(ws, 'B3', 'D3'); choose(ws, 'F3', None, '选对象'); join(ws, 'F3', 'H3'); choose(ws, 'J3', None, '"' + ','.join(SEAS) + '"'); choose(ws, 'L3', SORT[0], '"' + ','.join(SORT) + '"'); join(ws, 'L3', 'M3')
    lo, sc, line, slow, so, nk = aux(ws, X, [('期间起', LOW('$B$3')), ('店铺', '=' + SEL('$F$3', '对象表')), ('低利润线', '=参_利线'), ('滞销', '=参_滞销'), ('排', '=' + chain([(f'$L$3="{t}"', str(i)) for i, t in enumerate(SORT, 1) if i > 1], '1')), ('几个款', '=COUNTIF(款_首,">0")')]); bk.name('款_起', f'款式分析!{lo}'); bk.name('款_店', f'款式分析!{sc}'); store_rate(bk)
    say(ws, 'N3', f'={SPAN("$B$3")}&IF(N({sc})<0,"　※ 店铺没登记，请从下拉里选","")&IF({nk}>{n},"　※ 款号超过 {n} 个，后面的没列出来（合计是全部的）","")')
    for i, (t, _) in enumerate(H, 1):
        head(ws, (4, i), t, PURPLE if i < 5 or i > 15 else GREEN)
    ws.row_dimensions[4].height = 46; sku = sku_sheet(bk, f'款式分析!{lo}', f'款式分析!{sc}'); E = END('进'); P0 = 30                                                    # 右边算数区从第 30 栏开始
    stq = lambda j: f'SUMIF(货品款,{j},存_量)'; stm = lambda j: f'SUMIFS(进_iv,进_ks,{j},{E})+SUMIFS(进_yk,进_ks,{j},进_w2,">0",{E})+SUMIFS(进_fe,进_ks,{j},进_w2,">0",{E})-SUMIFS(进_cx,进_ks,{j},进_w2,">0",{E})-{S_("kc", f"单_ks,{j}", END("单"))}'
    # 取数表先一笔一笔往上累计好（到月底的库存金额、最近 30 天卖出），这里每一款只拿它第一次出现的那一行；期间里的只加「kp」那一栏
    in_ = lambda v: f'{v["ym"]}>0,{v["ym"]}<=看年月'; shop = lambda v: f'IF(ISNUMBER(款_店),{v["ox"]}=款_店,TRUE)'; Q1 = bk.total('进', 'ks', '款进额', '到月底进来的金额', lambda v, r: f'IF(AND({in_(v)}),{v["iv"]}+IF({v["w2"]}>0,{v["yk"]}+{v["fe"]}-{v["cx"]},0),0)')
    Q2 = bk.total('单', 'ks', '款出额', '到月底卖出的成本', lambda v, r: f'IF(AND({in_(v)}),{v["kc"]},0)'); Q3 = bk.total('单', 'ks', '款三十', '最近30天卖出(选的店铺)', lambda v, r: f'IF(AND({v["rq"]}>月末-30,{v["rq"]}<=月末,{shop(v)}),{v["jl"]},0)')
    # 第几个款 → 款号第一行：右边第一栏
    c0 = CL(P0); a, z = 6, 5 + n
    for i in range(1, n + 1):
        ws[f'{c0}{5 + i}'].value = f'=IF({i}>{nk},0,LARGE(款_首,{nk}-{i - 1}))'
    hide(ws, c0); id_ = lambda i: f'${c0}{5 + i}'
    A1, A2, A3 = (CL(P0 + len(G_) + i) for i in (6, 7, 8)); hide(ws, A1, A2, A3); bk.name('款_单首', f'款式分析!${A2}$6:${A2}${5 + n}')      # 这个款第一次在取数表第几行：进货、订单、订单里合条件的
    for i in range(1, n + 1):
        for c, q in ((A1, '进_ks'), (A2, '单_ks'), (A3, '单_kp')):
            ws[f'{c}{5 + i}'].value = f'=IF({id_(i)}=0,0,{first(q, id_(i))})'
    val = lambda k, i, r: '+'.join(some('单_kp', id_(i), f'单_{x}', f'${A3}{r}') for x in SUMK.get(k, (k,))) if k != 'th' else f'{some("单_kp", id_(i), "单_sl", f"${A3}{r}")}-{some("单_kp", id_(i), "单_jl", f"${A3}{r}")}'
    fs = [(lambda i, r, V, k=k, d=d: f'ROUND({val(k, i, r)},{d})') for k, d in G_] + [lambda i, r, V: f'ROUND({stq(id_(i))},4)', lambda i, r, V: f'ROUND({got(Q1, f"${A1}{r}")}-{got(Q2, f"${A2}{r}")},2)', lambda i, r, V: f'ROUND({got(Q3, f"${A2}{r}")},4)']
    J, V, cnt = ranked(ws, n, 6, n, CL(P0 + 1), fs, lambda v: f'IF({so}=1,{v[8]},IF({so}=2,{v[0]},IF({so}=3,{v[10]},-{v[8]})))', lambda i: f'OR({id_(i)}=0,IF($J$3="",FALSE,INDEX(货品季,{m1(id_(i))})<>$J$3))'); at_ = dict(zip([k for k, _ in G_] + ['kq', 'je', '30'], V)); st = Stamp(ws)
    def line_(r, g, j=None):
        t = j is None; on = (lambda f: '=' + f) if t else (lambda f: f'=IF({j}=0,"",{f})'); w = lambda i, f, fm, b=False: st(r, i, f, (i, t), fmt=fm, h='right', bold=t or b, bg=SUB if t else None, color=CUR if t else None)
        w(5, on(g('sl') + f'-{g("th")}' if t else f'ROUND({g("sl")}-{g("th")},4)'), QTY, True); w(6, on(g('th')), QTY); w(7, on(f'IF({g("cj")}<=0,0,{g("tk")}/{g("cj")})'), RT); w(8, on(g('sr')), MON, True); w(9, on(g('cb')), MON); w(10, on(g('pt')), MON); w(11, on(g('yz')), MON); w(12, on(g('lr')), MON, True); w(13, on(f'IF({g("sr")}<=0,"",{g("lr")}/{g("sr")})'), RT, True); w(14, on(g('gg')), MON); w(15, on(f'ROUND({g("lr")}-{g("gg")},2)'), MON, True)
        w(16, on(g('kq')), QTY); w(17, on(g('je')), MON); w(19, on(g('30')), QTY); w(20, on(f'IF(OR({g("kq")}<=0,{g("30")}<=0),"",ROUND({g("kq")}*30/{g("30")},0))'), '#,##0')
    lab(ws, 'A5', '合计'); [put(ws, f'{c}5', None, bg=SUB) for c in 'BCDU']; ALL = {k: f'ROUND({_am(k, "单_ks," + chr(34) + ">0" + chr(34), f"单_ox,{sc}", IN_("单", lo))},{d})' for k, d in G_}; ALL.update(kq='ROUND(SUMIF(货品款,">0",存_量),4)', je=f'ROUND({stm(chr(34) + ">0" + chr(34))},2)'); ALL['30'] = f'ROUND({S_("jl", "单_ks," + chr(34) + ">0" + chr(34), f"单_ox,{sc}", *near)},4)'; line_(5, lambda k: ALL[k])
    dx = lambda cd: f'IF(COUNTIFS({sku["k"]},{cd},{sku["y"]},1)=0,0,COUNTIFS({sku["k"]},{cd},{sku["m"]},1)/COUNTIFS({sku["k"]},{cd},{sku["y"]},1))'; st(5, 18, '=' + dx('">0"'), (18, True), fmt=RT, h='right', bold=True, bg=SUB, color=CUR); ws['D5'].value = '=COUNTIF(货品款,">0")'; ws['D5'].alignment = al('center'); ws['D5'].font = ft(10, True, CUR)
    for k in range(1, n + 1):
        r = 5 + k; j = f'${J}{r}'; d = f'INDEX(${c0}${a}:${c0}${z},{j})'; on = lambda f: f'=IF({j}=0,"",{f})'; st(r, 1, on(f'INDEX(货品款号,{d})'), 'n', bold=True); st(r, 2, on(f'INDEX(货品类,{d})&""'), 'c', h='center'); st(r, 3, on(f'INDEX(货品季,{d})&""'), 'c', h='center'); st(r, 4, on(f'COUNTIF(货品款,{d})'), 'q', fmt='0', h='center'); line_(r, lambda q: f'INDEX({at_[q]},{j})', j); st(r, 18, on(dx(d)), 'd', fmt=RT, h='right'); st(r, 21, on(warn(f'P{r}', f'S{r}', f'T{r}', slow, f'L{r}', f'M{r}', line, f'H{r}', f'O{r}')), 'w', size=9)
    low(ws, f'L6:M{5 + n}', '$L6', '$M6', line); ws.conditional_formatting.add(f'O6:O{5 + n}', FormulaRule(formula=['AND(ISNUMBER($O6),N($O6)<0)'], font=RED, fill=WARN)); marks(ws, f'U6:U{5 + n}'); ws.freeze_panes = 'B6'; ws.print_title_rows = '3:4'; print_to(bk, ws, 'U', f'6+{cnt}'); bk.ks = dict(J=J, cnt=cnt, V=at_, id=c0, slow=slow)


def sku_sheet(bk, lo, sc):
    """_款：每个 SKU 在【款式分析】选的期间有没有卖、有没有货（算动销率）"""
    ws = bk.hidden('_款', '每个 SKU：选的期间卖了几件、月底有没有货（算动销率用）'); [head(ws, f'{a}4', t) for a, t in zip('ABCDE', ('款序', '期间卖出', '有卖出', '有货或有卖出', '第一次在订单第几行'))]; Q = bk.total('单', 'hx', '款卖', '款式分析选的期间卖出', lambda v, r: f'IF({v["kp"]}>0,{v["sl"]},0)')
    for j in range(1, N_HP + 1):
        r = 4 + j; ws[f'A{r}'].value = f'=INDEX(货品款,{j})'; ws[f'B{r}'].value = f'=IF(A{r}=0,0,{got(Q, f"E{r}")})'; ws[f'E{r}'].value = f'=IF(A{r}=0,0,{first("单_hx", j)})'; ws[f'C{r}'].value = f'=IF(B{r}>0,1,0)'; ws[f'D{r}'].value = f'=IF(A{r}=0,0,IF(OR(B{r}>0,INDEX(存_量,{j})>0),1,0))'
    R = lambda c: f'_款!${c}$5:${c}${4 + N_HP}'; return dict(k=R('A'), m=R('C'), y=R('D'))


# ---------- 颜色尺码：选一个款号
N_SK, N_CO, N_SZ = 80, 12, 9
def sizes(bk):
    n, a = N_SK, 22; ws = sheet(bk.wb, '颜色尺码', '颜色尺码 · 选一个款号，看哪个颜色、哪个码好卖，哪个压货', '上面是卖出和库存的颜色 × 尺码，下面是这个款每一个 SKU。补货、清仓照这张看。', [20, 10, 9] + [10] * 19, 'C55A11'); X = 'X'
    for x, t in (('A3', '选款号 →'), ('D3', '期间 →'), ('G3', '店铺 →')):
        lab(ws, x, t)
    choose(ws, 'B3', '=INDEX(选款号,1)', '选款号', show=False); join(ws, 'B3', 'C3'); choose(ws, 'E3', '本年累计', PERIOD); join(ws, 'E3', 'F3'); choose(ws, 'H3', None, '选对象'); join(ws, 'H3', 'I3')
    kh, lo, sc, cnt, line, slow, nc, nz = aux(ws, X, [('款号第一行', '=IF($B$3="",0,IFERROR(MATCH($B$3&"",货品款号,0),0))'), ('期间起', LOW('$E$3')), ('店铺', '=' + SEL('$H$3', '对象表')), ('几个 SKU', None), ('低利润线', '=参_利线'), ('滞销', '=参_滞销'), ('几个颜色', None), ('几个尺码', None)]); ws[cnt.replace('$', '')].value = f'=IF({kh}=0,0,COUNTIF(货品款,{kh}))'
    say(ws, 'J3', f'=IF({kh}=0,"※ 请从下拉里选款号",INDEX(货品类,{m1(kh)})&"　"&INDEX(货品季,{m1(kh)})&"　一共 "&{cnt}&" 个 SKU　"&{SPAN("$E$3")})&IF({cnt}>{n},"　※ 超过 {n} 个 SKU，后面的没列出来","")&IF({nc}>{N_CO},"　※ 颜色超过 {N_CO} 个，上面的表列不完","")&IF({nz}>{N_SZ},"　※ 尺码超过 {N_SZ} 个，上面的表列不完","")')
    # 右边：第 k 个 SKU 在档案第几行；颜色、尺码第几个
    J, CO, SZ, C1, Z1 = 'AA', 'AB', 'AC', 'AD', 'AE'; T = lambda c: f'${c}${a + 2}:${c}${a + 1 + n}'
    for k in range(1, n + 1):
        r = a + 1 + k; j = f'${J}{r}'; prev = f'{J}{r - 1}'
        ws[f'{J}{r}'].value = f'=IF({k}>{cnt},0,' + (f'{kh})' if k == 1 else f'IFERROR({prev}+MATCH({kh},INDEX(货品款,{prev}+1):INDEX(货品款,{N_HP}),0),0))')
        for c, nm in ((CO, '货品色'), (SZ, '货品码数')):
            ws[f'{c}{r}'].value = f'=IF({j}=0,"",IF(INDEX({nm},{j})="","（空）",INDEX({nm},{j})))'
        for c, s in ((C1, CO), (Z1, SZ)):                           # 头一次出现的编号
            ws[f'{c}{r}'].value = f'=IF({j}=0,0,IF(MATCH({s}{r},${s}${a + 2}:{s}{r},0)={k},MAX({c}${a + 1}:{c}{r - 1})+1,0))'
    ws[nc.replace('$', '')].value = f'=MAX({T(C1)})'; ws[nz.replace('$', '')].value = f'=MAX({T(Z1)})'; hide(ws, J, CO, SZ, C1, Z1); st = Stamp(ws)
    H = [('SKU', 20), ('颜色', 9), ('尺码', 8), ('卖出\n(减退回)', 9), ('退回来\n能再卖', 9), ('退款率', 9), ('实际收入', 12), ('商品成本', 12), ('订单利润', 12), ('利润率', 9), ('月底库存', 9), ('最近30天\n卖出', 9), ('还能卖\n几天', 9), ('提醒', 9)]
    bar(ws, a, 'A', 'P', '二、这个款的每一个 SKU', GREEN); [head(ws, (a + 1, i), t, GREEN) for i, (t, _) in enumerate(H, 1)]; ws.merge_cells(f'N{a + 1}:P{a + 1}'); [setattr(ws[f'{c}{a + 1}'], 'border', BOX) for c in 'OP']; ws.row_dimensions[a + 1].height = 32
    for k in range(1, n + 1):
        r = a + 1 + k; j = f'${J}{r}'; on = lambda f: f'=IF({j}=0,"",{f})'; cd = (f'单_hx,{j}', f'单_ox,{sc}', IN_('单', lo)); w = lambda i, f, fm, b=False: st(r, i, on(f), i, fmt=fm, h='right', bold=b)
        st(r, 1, on(f'INDEX(货品表,{j})'), 'n', bold=True); st(r, 2, f'={CO}{r}', 'c', h='center'); st(r, 3, f'={SZ}{r}', 'c', h='center'); w(4, f'ROUND({S_("jl", *cd)},4)', QTY, True); w(5, f'ROUND({_am("th", *cd)},4)', QTY); w(6, f'IF({S_("cj", *cd)}<=0,0,{S_("tk", *cd)}/{S_("cj", *cd)})', RT); [w(i, f'ROUND({S_(q, *cd)},2)', MON, q == 'lr') for i, q in ((7, 'sr'), (8, 'cb'), (9, 'lr'))]; w(10, f'IF(G{r}<=0,"",I{r}/G{r})', RT)
        w(11, f'INDEX(存_量,{j})', QTY, True); w(12, f'ROUND({S_("jl", f"单_hx,{j}", f"单_ox,{sc}", *near)},4)', QTY); w(13, f'IF(OR(K{r}<=0,L{r}<=0),"",ROUND(K{r}*30/L{r},0))', '#,##0'); st(r, 14, on(warn(f'K{r}', f'L{r}', f'M{r}', slow, f'I{r}', f'J{r}', line, f'G{r}')), 'w', size=9); [st(r, i, None, 'w') for i in (15, 16)]; ws.merge_cells(f'N{r}:P{r}')
    low(ws, f'I{a + 2}:J{a + 1 + n}', f'$I{a + 2}', f'$J{a + 2}', line); marks(ws, f'N{a + 2}:N{a + 1 + n}')
    # 上面的颜色 × 尺码
    bar(ws, 5, 'A', 'V', '一、颜色 × 尺码：左边卖出几件，右边月底还有几件', GREEN); L, R0 = 2, 2 + N_SZ + 1; head(ws, 'A6', '颜色', GREEN)
    for i in range(1, N_SZ + 1):
        for c in (L + i - 1, R0 + i - 1):
            head(ws, (6, c), f'=IF({i}>{nz},"",INDEX({T(SZ)},MATCH({i},{T(Z1)},0)))', GREEN if c < R0 else PURPLE)
    head(ws, (6, L + N_SZ), '卖出合计', GREEN); head(ws, (6, R0 + N_SZ), '库存合计', PURPLE)
    for q in range(1, N_CO + 1):
        r = 6 + q; st(r, 1, f'=IF({q}>{nc},"",INDEX({T(CO)},MATCH({q},{T(C1)},0)))', 'n', bold=True)
        for i in range(1, N_SZ + 1):
            for c, s in ((L + i - 1, 'D'), (R0 + i - 1, 'K')):
                st(r, c, f'=IF(OR($A{r}="",{CL(c)}$6=""),"",SUMIFS({T(s)},{T(CO)},$A{r},{T(SZ)},{CL(c)}$6))', 'm', fmt=QTY, h='right')
        for c, a1 in ((L + N_SZ, L), (R0 + N_SZ, R0)):
            st(r, c, f'=IF($A{r}="","",SUM({CL(a1)}{r}:{CL(c - 1)}{r}))', 't', fmt=QTY, h='right', bold=True, bg=SUB)
    r = 7 + N_CO; lab(ws, f'A{r}', '合计')
    for c in range(L, R0 + N_SZ + 1):
        num(ws, (r, c), f'=IF({CL(c)}$6="","",SUM({CL(c)}7:{CL(c)}{r - 1}))', QTY, True, SUB, CUR)
    ws.freeze_panes = 'B5'; bk.sz = dict(a=a + 2, L=L, R=R0); print_to(bk, ws, 'V', f'{a + 1}+MIN({n},{cnt})')


# ---------- 平台对账
def shop_sums(bk, ws, t, lo, r0, c0, ks):
    """每个店铺这段期间（lo 到首页选的那个月）的合计，一个店铺一行、一项一栏，放在 ws 右边；回传 (键, 第几个平台) → 那个平台的合计公式。取数表先归好是哪个店铺的，这里只看那一栏"""
    K = bk.key('单', '店' + lo, f'店铺序({t}选的期间)', lambda v, r: f'IF(AND({v["ym"]}>={lo},{v["ym"]}<=看年月),{v["ox"]},0)'); at_ = {k: CL(c0 + 1 + i) for i, k in enumerate(ks)}; f0 = CL(c0); head(ws, f'{f0}{r0 - 1}', '第一次在第几行'); [head(ws, f'{c}{r0 - 1}', k) for k, c in at_.items()]
    for o in range(1, N_OB + 1):
        r = r0 + o - 1; ws[f'{f0}{r}'].value = f'={first(K, o)}'
        for k, c in at_.items():
            ws[f'{c}{r}'].value = '=' + some(K, o, f'单_{k}', f'${f0}{r}')
    return lambda k, i: f'SUMIF(店_台,{i},{ws.title}!${at_[k]}${r0}:${at_[k]}${r0 + N_OB - 1})'


def platforms(bk):
    HD = ['期初没结', '成交额', '退款', '平台扣点', '手续费', '售后罚款', '该结给我们', '已经到账', '其他调整', '期末没结']; ws = sheet(bk.wb, '平台对账', '平台对账 · 每个店铺该结多少、到账多少、还欠多少', '该结＝成交额－退款－扣点－手续费－罚款，外币店铺都折成人民币，最右边是没结的原币。选了客户的外贸、批发订单由客户直接欠我们，看【应收应付】和【资金汇总】第四段。', [16, 15] + [14] * 10 + [14, 8, 14, 24], '30561E'); lab(ws, 'A3', '期间 →'); choose(ws, 'B3', '本月', PERIOD); lo, one = aux(ws, 'S', [('期间起', LOW('$B$3')), ('看哪个店', None)]); say(ws, 'C3', '=' + SPAN('$B$3'))
    key = lambda o: f'(3*10^6+{o})'; T = lambda o, cd, p0: ''.join(('+' if g > 0 else '-') + f'SUMIFS({p}_{am},{p}_{k},{key(o)},{cd(p)})' for p, k, am, g, _ in bk.pty[3] if p0 is None or p == p0).lstrip('+'); pay = lambda o, cd: f'-({T(o, cd, "资")})'; adj = lambda o, cd: T(o, cd, '分'); opn = lambda o, cd: f'SUMIF(期_dx,{o},期_平台货款)' + ('+' + T(o, cd, None)).replace('+-', '-'); od = lambda k, o, cd: f'SUMIFS(单_{k},单_dx,{o},单_ku,0,{cd("单")})'; W = 'P'
    def line(r, o, cd, bf, gate, st, lost=False):
        on = lambda f: f'=IF({gate},0,ROUND({f},2))'; q = 9999 if lost else o; v = dict(C=opn(q, bf), D=od('cj', o, cd), E=od('tk', o, cd), F=od('kd', o, cd), G=od('sx', o, cd), H=od('fa', o, cd), I=f'D{r}-E{r}-F{r}-G{r}-H{r}', J=pay(q, cd), K=adj(q, cd), L=f'C{r}+I{r}-J{r}+K{r}')
        for c, f in v.items():
            st(r, CI(c), on(f), 'm' + str(c in 'IJL'), fmt=MON, h='right', bold=c in 'IJL')
    n = N_OB; bar(ws, 5, 'A', W, '一、每个店铺', GREEN); [head(ws, (6, i), t, GREEN) for i, t in enumerate(['平台', '店铺'] + HD + ['其中超过\n30 天的', '币种', '没结的原币', '提醒'], 1)]; ws.row_dimensions[6].height = 32; lab(ws, 'A7', '合计'); [put(ws, f'{c}7', None, bg=SUB) for c in 'BNOP']; total(ws, 7, 'CDEFGHIJKLM', 8, 8 + n); st = Stamp(ws); per, bef = (lambda p: IN_(p, lo)), (lambda p: BE(p, lo))
    # 照平台排在一起：右边藏的一栏＝第几个平台 × 1000 ＋ 第几个店铺
    for o in range(1, n + 1):
        ws[f'V{7 + o}'].value = f'=IF(INDEX(对象表,{o})="","",IFERROR(MATCH(INDEX(对象台,{o}),平台表,0),99)*1000+{o})'
    for k in range(1, n + 2):
        r = 7 + k; j = f'$W{r}'; lost = k == n + 1; ws[f'W{r}'].value = f'=IF({k}>COUNT($V$8:$V${7 + n}),0,{UN0}+MOD(SMALL($V$8:$V${7 + n},{k}),1000))' if not lost else 9999; o = f'({j}-{UN0})'
        st(r, 1, f'=IF({j}=0,"",INDEX(对象台,{o})&"")' if not lost else None, 'a', h='center'); st(r, 2, f'=IF({j}=0,"",INDEX(对象表,{o}))' if not lost else '没选店铺的', 'b', bold=True); line(r, 0 if lost else j, per, bef, f'{j}=0', st, lost)
        st(r, 13, f'=IF({j}=0,0,ROUND(MAX(0,L{r}-MAX(0,{od("ys", "0" if lost else j, lambda p: ",".join(near))})),2))', 'mFalse', fmt=MON, h='right')
        cy = f'INDEX(对象币,MAX(1,{o}))'; fk = f'((2*10^5+{j})*10+{cy})'; st(r, 14, f'=IF({j}=0,"",IF({cy}=0,"{RMB}",INDEX(汇_名,MAX(1,{cy}))))' if not lost else None, 'c', h='center')
        st(r, 15, f'=IF({j}=0,0,IF({cy}=0,0,ROUND(INDEX(对象原,{o})+SUMIFS(单_yb,单_fk,{fk},{END("单")})-SUMIFS(资_fj,资_fk,{fk},{END("资")}),2)))' if not lost else None, 'mFalse', fmt=MON, h='right'); st(r, 16, f'=IF({j}=0,"",IF(L{r}<-0.004,"△ 到账比该结的多",IF(M{r}>0.004,"△ 有超过 30 天没结的","")))' if not lost else f'=IF(OR(L{r}<>0,D{r}<>0,J{r}<>0),"※ 有没选店铺的行","")', 'w', size=9)
    e = 8 + n; dim(ws, f'C8:O{e - 1}', '$B8'); marks(ws, f'P8:P{e}'); ws.conditional_formatting.add(f'M8:M{e}', FormulaRule(formula=['M8>0.004'], font=RED)); hide(ws, 'V', 'W')
    r = e + 1; say(ws, f'A{r}', f'=IF(ABS(L7-{gd(bk, PLA, "R")})<0.05,"✔ 期末没结等于资产负债表的平台未结货款","※ 跟资产负债表的平台未结货款差 "&TEXT(L7-{gd(bk, PLA, "R")},"#,##0.00"))', color='30561E'); bk.pf_ok = f'平台对账!$A${r}'
    # 每个平台：连选了客户的订单也算
    r += 2; bar(ws, r, 'A', W, '二、每个平台赚多少（连外贸、批发客户的订单都算，元）', GREEN); r += 1; PT = [('实际收入', 'sr'), ('商品成本', 'cb')] + [(NAME[k], k) for k in FK] + [('订单利润', 'lr')]; [head(ws, (r, i), t, GREEN) for i, t in enumerate(['平台', '几个店铺', '净数量'] + [t for t, _ in PT] + ['利润率', '每件赚', '每卖 100 元赚'], 1)]; ws.row_dimensions[r].height = 24; p0 = r + 1; sp = Stamp(ws)
    bk.hidden('_平台', '每一行订单属于哪个平台：店铺 → 平台'); wp = bk.wb['_平台']
    for o in range(1, n + 1):
        wp[f'A{4 + o}'].value = f'=IF(INDEX(对象表,{o})="",0,IFERROR(MATCH(INDEX(对象台,{o}),平台表,0),0))'
    bk.name('店_台', f'_平台!$A$5:$A${4 + n}'); bk.name('台_起', f'平台对账!{lo}'); mine = shop_sums(bk, wp, '平台对账', '台_起', 5, 2, ['jl'] + [k for _, k in PT])
    for i in range(1, N_PF + 1):
        r += 1; on = lambda f, z='0': f'=IF($A{r}="",{z},{f})'; sp(r, 1, f'=INDEX(平台表,{i})&""', 'a', h='center', bold=True); sp(r, 2, on(f'COUNTIF(店_台,{i})'), 'n', fmt=CNT, h='center'); sp(r, 3, on(f'ROUND({mine("jl", i)},4)'), 'q', fmt=QTY, h='right')
        for q, (t, k) in enumerate(PT, 4):
            sp(r, q, on(f'ROUND({mine(k, i)},2)'), 'm' + str(k in ('sr', 'lr')), fmt=MON, h='right', bold=k in ('sr', 'lr'))
        sp(r, 14, on(f'IF(D{r}<=0,0,M{r}/D{r})'), 'r', fmt=RT, h='right'); sp(r, 15, on(f'IF(C{r}<=0,0,ROUND(M{r}/C{r},2))'), 'm', fmt=MON, h='right'); sp(r, 16, on(f'IF(D{r}<=0,0,ROUND(M{r}/D{r}*100,2))'), 'm', fmt=MON, h='right')
    dim(ws, f'B{p0}:P{r}', f'$A{p0}'); r += 1; lab(ws, f'A{r}', '合计'); put(ws, f'B{r}', None, bg=SUB); total(ws, r, 'CDEFGHIJKLM', p0, r - 1); ws[f'C{r}'].number_format = QTY; num(ws, f'N{r}', f'=IF(D{r}<=0,0,M{r}/D{r})', RT, True, SUB, CUR); num(ws, f'O{r}', f'=IF(C{r}<=0,0,ROUND(M{r}/C{r},2))', MON, True, SUB, CUR); num(ws, f'P{r}', f'=IF(D{r}<=0,0,ROUND(M{r}/D{r}*100,2))', MON, True, SUB, CUR); bk.pf = dict(a=8, p=p0, pt=r)
    r += 2; bar(ws, r, 'A', W, '="三、选一个店铺，看"&年度&"年每个月（没选客户的订单）"', GREEN); r += 1; lab(ws, f'A{r}', '选店铺 →'); choose(ws, f'B{r}', '=INDEX(选对象,1)', '选对象'); ws[one.replace('$', '')].value = f'=IF($B${r}="",0,IFERROR({UN0}+MATCH($B${r},对象表,0),0))'; bk.pf['sel'] = f'B{r}'; say(ws, f'C{r}', f'=IF({one}=0,"※ 请从下拉里选店铺","")'); r += 1; [head(ws, (r, i), t, GREEN) for i, t in enumerate(['月份', None] + HD, 1)]; ws.merge_cells(f'A{r}:B{r}'); m0 = r + 1; bk.pf['m'] = m0; sm = Stamp(ws)
    for m in range(1, 13):
        r += 1; sm(r, 1, f'{m}月', 'a', h='center'); sm(r, 2, None, 'a'); ws.merge_cells(f'A{r}:B{r}'); line(r, one, lambda p: AT(p, m), lambda p: f'{p}_ym,">0",{p}_ym,"<"&(年零+{m})', f'OR({one}=0,{m}>看月)', sm)
    r += 1; lab(ws, f'A{r}', '本年合计'); join(ws, f'A{r}', f'B{r}'); total(ws, r, 'DEFGHIJK', m0, r - 1); num(ws, f'C{r}', f'=C{m0}', MON, True, SUB, CUR); num(ws, f'L{r}', f'=INDEX(L{m0}:L{r - 1},看月)', MON, True, SUB, CUR); ws.freeze_panes = 'C5'
    return f'$A$1:${W}${r}'


# ---------- 加工单
N_WO = 200
def works(bk):
    n = N_WO; H = [('加工单号', 15), ('加工厂', 20), ('做什么款', 18), ('领料日期', 12), ('要做几件', 9.5), ('已经入库', 9.5), ('还差几件', 9.5), ('用掉的面料\n辅料', 13), ('加工费', 12), ('入库成衣\n的成本', 13), ('每件成本', 10), ('其中面料\n每件', 10), ('其中加工费\n每件', 10), ('还在加工厂\n的面料', 13), ('最后一次\n入库', 12), ('提醒', 44)]
    ws = sheet(bk.wb, '加工单', '加工单 · 每张单领了多少料、收回几件、一件多少钱', '最近的在上面，算到首页选的那个月月底。「用掉的面料」＝已经跟着衣服进成衣库存的；「还在加工厂的面料」＝领出去、还没跟着衣服回来的，就是资产负债表的「在产品」。', [w for _, w in H], '7030A0'); LOOK = ['全部', '只看没做完的']; lab(ws, 'A3', '看哪些 →'); choose(ws, 'B3', LOOK[0], '"' + ','.join(LOOK) + '"')
    cnt, day, al_ = aux(ws, 'S', [('几张', None), ('工期', '=参_工期'), ('一共几张', f'=COUNTIFS(进_w0,1,{END("进")})')]); w = bk.hidden('_加工', '每张加工单一行（按第一次领料、入库的次序）'); E = END('进'); in_ = lambda v: f'{v["ym"]}>0,{v["ym"]}<=看年月'; tot = {k: bk.total('进', 'wo', '加' + k, t, lambda v, r, p=p, x=x: f'IF(AND({in_(v)}{"," + v["tp"] + "=" + p if p else ""}),{v[x] if x else 1},0)') for k, t, p, x in (('领', '加工领料', '8', 'cx'), ('转', '面料转进成衣', '9', 'lz'), ('费', '加工费', '9', 'fe'), ('件', '入库件数', '9', 'sl'), ('有', '有几行', '', ''))}      # 同一张加工单一笔一笔往上累计好，下面只拿第一行的
    L_ = bk.tab['进']['L']; big = bk.key('进', '加做', '加工单一共做几件', lambda v, r: f'IF({v["wo"]}=0,0,MAX(IF(AND({in_(v)}),{v["zd"]},0),IF({v["接wo"]}=0,0,INDEX(${L_["加做"]}$5:${L_["加做"]}${BOUND + 4},{v["接wo"]}))))'); K = 'A B C D E F G H'.split(); [head(w, f'{a}4', t) for a, t in zip(K, ('第几行', '单', '领料', '转进成衣', '加工费', '入库件数', '要做几件', '列出来'))]; M = 1500; w['J1'].value, w['K1'].value = '一共几张', '=COUNTIF(进_w0,1)'
    for i in range(1, M + 1):
        r = 4 + i; g = f'$B{r}'; up = f'A{r - 1}' if i > 1 else '0'; S = lambda k: got(tot[k], f'$A{r}'); on = lambda f: f'=IF({g}=0,0,{f})'
        w[f'A{r}'].value = f'=IF({i}>$K$1,0,{up}+MATCH(1,INDEX(进_w0,{up}+1):INDEX(进_w0,ROWS(进_w0)),0))'; w[f'B{r}'].value = f'=IF(A{r}=0,0,INDEX(进_wo,A{r}))'; w[f'C{r}'].value = on(f'ROUND({S("领")},2)'); w[f'D{r}'].value = on(f'ROUND({S("转")},2)'); w[f'E{r}'].value = on(f'ROUND({S("费")},2)'); w[f'F{r}'].value = on(f'ROUND({S("件")},4)'); w[f'G{r}'].value = on(got(big, f'$A{r}'))
        w[f'H{r}'].value = f'=IF({g}=0,0,IF({S("有")}=0,0,IF(加_看=1,{i},IF(ABS(C{r}-D{r})>0.05,{i},0))))'
    R = {k: f'_加工!${a}$5:${a}${4 + M}' for k, a in zip(('j', 'wo', 'uc', 'lz', 'fe', 'sl', 'zd', 'qf'), K)}; bk.name('加_看', '加工单!$T$4'); ws['S4'].value, ws['T4'].value = '看', f'=IF($B$3="{LOOK[1]}",2,1)'; ws[cnt.replace('$', '')].value = f'=COUNTIF({R["qf"]},">0")'
    say(ws, 'C3', f'={UNIT}&"　一共 "&{cnt}&" 张"&IF({cnt}>{n},"　※ 只列最近 {n} 张（合计是全部的）","")&IF(_加工!$K$1>{M},"　※ 超过 {M} 张，后面的没算","")')
    for i, (t, _) in enumerate(H, 1):
        head(ws, (4, i), t, PURPLE)
    ws.row_dimensions[4].height = 34; lab(ws, 'A5', '合计'); [put(ws, f'{c}5', None, bg=SUB) for c in 'BCDKLMOP']; T = lambda k: f'SUMIF({R["qf"]},">0",{R[k]})'
    for c, f, fm in (('E', T('zd'), QTY), ('F', T('sl'), QTY), ('H', T('lz'), MON), ('I', T('fe'), MON), ('N', f'ROUND({T("uc")}-{T("lz")},2)', MON)):
        num(ws, f'{c}5', '=' + f, fm, True, SUB, CUR)
    num(ws, 'J5', '=ROUND(H5+I5,2)', MON, True, SUB, CUR); num(ws, 'G5', None, MON, True, SUB); [num(ws, f'{c}5', f'=IF(F5<=0,0,ROUND({x}5/F5,2))', MON, True, SUB, CUR) for c, x in (('K', 'J'), ('L', 'H'), ('M', 'I'))]; st = Stamp(ws)
    for k in range(1, n + 1):
        r = 5 + k; i = f'$Q{r}'; ws[f'Q{r}'].value = f'=IF({k}>{cnt},0,LARGE({R["qf"]},{k}))'; on = lambda f, z='""': f'=IF({i}=0,{z},{f})'; X = lambda q: f'INDEX({R[q]},{i})'; g = X('wo'); d9 = f'_xlfn.MAXIFS(进_rq,进_wo,{g},进_tp,9,{E})'; d8 = f'_xlfn.MINIFS(进_rq,进_wo,{g},{E})'
        ws[f'R{r}'].value = on(f'IFERROR(MATCH(1,INDEX((进_wo={g})*(进_tp=9)*(进_ym<=看年月),0),0),0)', '0')          # 第一次入库的那一行（看加工厂、款号）
        f9 = f'$R{r}'; st(r, 1, on(f'INDEX(进_dn,{X("j")})'), 'n', bold=True); st(r, 2, on(f'IF({f9}=0,IF(INDEX(进_dx,{X("j")})=0,"",INDEX(单位表,{m1(f"INDEX(进_dx,{X(chr(106))})")})),IF(INDEX(进_d2,{f9})>0,INDEX(单位表,{m1(f"INDEX(进_d2,{f9})")}),IF(INDEX(进_dx,{f9})>0,INDEX(单位表,{m1(f"INDEX(进_dx,{f9})")}),"")))'), 'b')
        st(r, 3, on(f'IF({f9}=0,"",INDEX(货品款号,{m1(f"INDEX(进_hx,{f9})")})&IF(COUNTIFS(进_wo,{g},进_tp,9,进_ks,"<>"&INDEX(进_ks,{f9}))>0," 等",""))'), 'b'); st(r, 4, on(d8), 'd', fmt=DAY, h='center'); st(r, 5, on(X('zd')), 'q', fmt=QTY, h='right'); st(r, 6, on(X('sl')), 'q', fmt=QTY, h='right'); st(r, 7, on(f'IF({X("zd")}=0,"",MAX(0,{X("zd")}-{X("sl")}))'), 'q', fmt=QTY, h='right')
        for c, f, b in ((8, X('lz'), False), (9, X('fe'), False), (10, f'ROUND(H{r}+I{r},2)', True), (11, f'IF(F{r}<=0,0,ROUND(J{r}/F{r},2))', True), (12, f'IF(F{r}<=0,0,ROUND(H{r}/F{r},2))', False), (13, f'IF(F{r}<=0,0,ROUND(I{r}/F{r},2))', False), (14, f'ROUND({X("uc")}-{X("lz")},2)', True)):
            st(r, c, on(f), ('m', b), fmt=MON, h='right', bold=b)
        st(r, 15, on(f'IF({X("sl")}<=0,"",{d9})'), 'd', fmt=DAY, h='center'); idle = f'月末-MAX({d8},{d9})'
        st(r, 16, on(chain([(f'N{r}<-0.05', '"※ 收回来的比领出去的多，面料漏录了吗"'), (f'N{r}<=0.05', f'IF(F{r}<=0,"","✔ 做完了")'), (f'AND(N(G{r})=0,F{r}>0)', '"△ 件数收够了，面料还有没转进成衣的"'), (f'{idle}>{day}', f'"△ "&({idle})&" 天没入库：不会再来的，把「一共做几件」改成实际件数"')], f'"在做"')), 'w', size=9)
    marks(ws, f'P6:P{5 + n}'); hide(ws, 'Q', 'R'); ws.freeze_panes = 'B6'; ws.print_title_rows = '3:4'; r = 6 + n; opn = f'取_期初!$B${QR["在产品（加工中）"]}'; none = f'ROUND(SUMIFS(进_cx,进_wo,0,进_tp,8,{E}),2)'
    wip = gd(bk, WIP, 'R'); rest = f'ROUND({wip}-SUM({R["uc"]})+SUM({R["lz"]})-{opn}-{none},2)'; bk.wo = dict(chk=f'=IF(ABS({rest})<0.05,"✔ 对得上","※ 差 "&TEXT({rest},"#,##0.00"))'); say(ws, 'H3', f'="资产负债表的在产品 "&TEXT({wip},"#,##0.00")&"　＝　没做完的加工单 "&TEXT(SUM({R["uc"]})-SUM({R["lz"]}),"#,##0.00")&IF({opn}=0,"","　＋　期初填的 "&TEXT({opn},"#,##0.00"))&IF({none}=0,"","　＋　没写加工单号的 "&TEXT({none},"#,##0.00"))&IF(ABS({rest})<0.05,"　✔","　※ 差 "&TEXT({rest},"#,##0.00"))', color='30561E')
    print_to(bk, ws, 'P', f'6+MIN({n},{cnt})')


# ---------- 资金汇总后面：外币货款、每个月汇兑损益
N_FL = 60
_funds = kit_v.funds
def funds(bk):
    area = _funds(bk); ws = bk.wb['资金汇总']; r = bk.fund['end'] + 2; L = 'ABCDEFGHIJ'; bar(ws, r, 'A', 'N', f'="四、外币的货款：谁还欠多少原币（到"&年度&"年"&看月&"月底）"', GOLD); r += 1
    for i, t in enumerate(['店铺 / 客户', '币种', '该付我们\n(原币，含期初)', '已经收到\n(原币)', '还没收\n(原币)', '账上记的\n人民币', '平均入账\n汇率', '按这个月汇率\n折人民币', '跟账上差', '说明'], 1):
        head(ws, (r, i), t, GOLD)
    ws.row_dimensions[r].height = 32; w = bk.hidden('_外币货款', '外币欠款有哪几家：订单里出现过的、只在资金流水出现过的（定金）、只有期初的'); [head(w, f'{a}4', t) for a, t in zip('ABCD', ('单位期初的键', '单位只有期初', '店铺期初的键', '店铺只有期初'))]; hit = lambda k: f'COUNTIF(单_fk,{k})+COUNTIF(资_fk,{k})'
    for i in range(1, max(UN0, N_OB) + 1):
        q = 4 + i; w[f'A{q}'].value = f'=IF(OR(INDEX(单位币,{i})=0,INDEX(单位原,{i})=0),0,(10^5+{i})*10+INDEX(单位币,{i}))' if i <= UN0 else 0; w[f'B{q}'].value = f'=IF(A{q}=0,0,IF({hit(f"A{q}")}>0,0,A{q}))'
        if i <= N_OB:
            w[f'C{q}'].value = f'=IF(OR(INDEX(对象币,{i})=0,INDEX(对象原,{i})=0),0,(2*10^5+{UN0 + i})*10+INDEX(对象币,{i}))'; w[f'D{q}'].value = f'=IF(C{q}=0,0,IF({hit(f"C{q}")}>0,0,C{q}))'
    e4 = 4 + max(UN0, N_OB); src = ['单_f1', '资_f1', f'_外币货款!$B$5:$B${e4}', f'_外币货款!$D$5:$D${4 + N_OB}']
    for i, s in enumerate(src):
        w[f'G{1 + i}'].value = f'=COUNTIF({s},">0")'
    w['G5'].value = '=SUM(G1:G4)'; w['H5'].value = f'=IF(G5>{N_FL},"※","")'; r0 = r + 1; st = Stamp(ws); E = END
    for k in range(1, N_FL + 1):
        q = r + k; c = f'$X{q}'; G = lambda i: '(' + '+'.join(f'_外币货款!$G${j}' for j in range(1, i + 1)) + ')' if i else '0'
        ws[f'X{q}'].value = f'=IF({k}>_外币货款!$G$5,0,' + chain([(f'{k}<={G(i + 1)}', f'LARGE({s},{k}-{G(i)})') for i, s in enumerate(src[:-1])], f'LARGE({src[-1]},{k}-{G(3)})') + ')'
        dx, cy, sd = f'INT(MOD({c},10^6)/10)', f'MOD({c},10)', f'INT({c}/10^6)'; on = lambda f, z='0': f'=IF({c}=0,{z},{f})'; o = f'MAX(1,{dx}-{UN0})'; op = lambda a, b: f'IF({sd}=1,IF(INDEX(单位币,{m1(dx)})={cy},{a},0),IF(INDEX(对象币,{o})={cy},{b},0))'; of_, ov_ = op(f'INDEX(单位原,{m1(dx)})', f'INDEX(对象原,{o})'), op(f'SUMIF(期_dx,{dx},期_应收)', f'INDEX(对象初,{o})')
        st(q, 1, on(f'INDEX(单位表,{m1(dx)})', '""'), 'n'); st(q, 2, on(f'INDEX(汇_名,{m1(cy)})', '""'), 'c', h='center'); st(q, 3, on(f'ROUND({of_}+SUMIFS(单_yb,单_fk,{c},{E("单")}),2)'), 'm', fmt=MON, h='right'); st(q, 4, on(f'ROUND(SUMIFS(资_fj,资_fk,{c},{E("资")}),2)'), 'm', fmt=MON, h='right'); st(q, 5, on(f'ROUND(C{q}-D{q},2)'), 'mb', fmt=MON, h='right', bold=True)
        st(q, 6, on(f'ROUND(IF({of_}=0,0,{ov_})+SUMIFS(单_ys,单_fk,{c},{E("单")})-SUMIFS(资_jb,资_fk,{c},{E("资")}),2)'), 'mb', fmt=MON, h='right', bold=True); st(q, 7, on(f'IF(E{q}=0,0,ROUND(F{q}/E{q},4))'), 'x', fmt='0.0000;-0.0000;"-"', h='right'); st(q, 8, on(f'ROUND(E{q}*INDEX(汇_率,{m1(cy)}),2)'), 'm', fmt=MON, h='right'); st(q, 9, on(f'ROUND(H{q}-F{q},2)'), 'm', fmt=MON, h='right'); st(q, 10, on(f'IF(E{q}<0,"预收的定金",IF(E{q}=0,IF(ABS(F{q})>0.05,"※ 原币收完了，人民币还有差",""),""))', '""'), 'w', size=9)
    e = r + N_FL; dim(ws, f'B{r0}:I{e}', f'$A{r0}'); marks(ws, f'J{r0}:J{e}'); hide(ws, 'X'); r = e + 1; put(ws, f'A{r}', f'="「跟账上差」是汇率变动还没入账的，收到钱的时候自动进汇兑损益。"&IF(_外币货款!$G$5>{N_FL},"　※ 超过 {N_FL} 家，后面的没列出来","")', size=9, color='8B5E00', box=False)
    r += 2; bar(ws, r, 'A', 'N', '="五、"&年度&"年每个月的汇兑损益（正数＝赚）"', GOLD); r += 1; h = r; [head(ws, (r, i), t, GOLD) for i, t in enumerate(['月份', '收外币货款\n的差额', '结汇\n的差额', '汇兑损益\n调整、其他', '合计\n(利润表)'], 1)]; ws.row_dimensions[r].height = 32
    for m in range(1, 13):
        r += 1; at_ = AT('资', m); on = lambda f: f'=IF({m}>看月,0,ROUND({f},2))'; st(r, 1, f'{m}月', 'c', h='center'); st(r, 2, on(f'SUMIFS(资_hc,资_gm,"<>{XFER}",{at_})'), 'm', fmt=MON, h='right'); st(r, 3, on(f'SUMIFS(资_hc,资_gm,{XFER},{at_})'), 'm', fmt=MON, h='right'); st(r, 5, f'=IF({m}>看月,0,-{gd(bk, 50, MCOL(m))})', 'mb', fmt=MON, h='right', bold=True); st(r, 4, f'=ROUND(E{r}-B{r}-C{r},2)', 'm', fmt=MON, h='right')
    r += 1; lab(ws, f'A{r}', '本年合计'); total(ws, r, 'BCDE', h + 1, r - 1); bk.fx4 = dict(a=r0, m=h + 1); return f'$A$1:$N${r}'


# ---------- 进销存：标准的那张只列 500 种，这里照样画，列到全部 SKU
_src = inspect.getsource(kit_v.stock_view).replace('min(N_HP, 500)', 'N_HP'); assert '= N_HP;' in _src
_ns = dict(vars(kit_v)); exec(_src, _ns)
def stock_view(bk):
    _ns['stock_view'](bk); ws = bk.wb['进销存']; X = re.search(r'SUMPRODUCT\(\(货品低>0\)\*\(ROUND\(货品低-\$([A-Z]+)\$7', str([c.value for row in ws.iter_rows(max_row=6) for c in row if c.value])).group(1); bk.name('存_量', f'进销存!${X}$7:${X}${6 + N_HP}')
