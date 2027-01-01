"""矿山自己的报表：各矿对比、吨成本、产销存、销售分析、汇兑、折算报表，首页的段落、提醒，报表说明的文字。经营分析两张在 biz_a.py。"""
from kit_v import *
import kit_v
from biz_c import NB
import biz_a
from biz_a import QT2, RT, heads, safe

own_obj = lambda *a: True                                            # 不用底子的「对象损益」，用自己的【各矿对比】
LAST = N_KC                                                          # 几个矿

few = lambda x: f'IF(ROUND({x},2)=ROUND({x},4),2,IF(ROUND({x},3)=ROUND({x},4),3,4))'          # 汇率：至少 2 位、最多 4 位小数


def nav(ws, r, links, col=1, step=1):
    for i, t in enumerate(links):
        c = link(ws, f'{CL(col + i * step)}{r}', t, f'{t} →'); c.fill = LINK; c.border = BOX; c.alignment = al('center')


# ---------- 各矿对比
def mines(bk):
    """指标一行一行往下、每个矿一栏；合计＝公司利润表"""
    cols = [CL(3 + i) for i in range(1, NB + 1)]; T = 'C'; Z = cols[-1]; ws = sheet(bk.wb, '各矿对比', '各矿对比 · 每个矿赚多少、一吨赚多少', '录的时候选了矿山的才算得到那个矿；没选的在最后一栏「公共的」。公共费用怎么分在录入本【基础资料】最上面选。合计一定等于公司【利润表】。', [30, 13] + [WZ] * (NB + 1), 'C55A11')
    lab(ws, 'A3', '看哪一段 →'); choose(ws, 'B3', '本年累计', PERIOD); say(ws, 'C3', '=' + SPAN('$B$3')); nav(ws, 4, ['矿山经营分析', '成本和效率', '吨成本'], 3); lo, = aux(ws, CL(CI(Z) + 2), [('从第几个月', '=IF($B$3="本年累计",看序-看月+1,看序)')])
    head(ws, 'A5', '指标'); head(ws, 'B5', '单位'); head(ws, f'{T}5', '合计'); ws.row_dimensions[5].height = 30
    for i, c in enumerate(cols, 1):
        head(ws, f'{c}5', f'=INDEX(对象表,{i})&""' if i < NB else '公共的、不分到矿的', GREEN if i < NB else BLUE)
    S = lambda x: lambda i: f'SUMIFS(矿_{x},矿_ox,{i % NB},矿_ms,">="&{lo},矿_ms,"<="&看序)'; cat = lambda *xs: lambda i: '+'.join(S(x)(i) for x in xs); neg = lambda *xs: lambda i: '-(' + '+'.join(S(x)(i) for x in xs) + ')'; rv = f'ROUND(SUMPRODUCT(汇_正*(INDEX(汇_差,0,13+看月)-INDEX(汇_差,0,IF($B$3="本年累计",13,12+看月)))),2)'
    bk.mine = {}; r = 5; bcu = '=参_本位币'
    def sec(t):
        nonlocal r
        r += 1; bar(ws, r, 'A', Z, t, kit_v.GOLD)
    def line(k, t, u, f, fm=MON, b=False, tot='sum'):
        nonlocal r
        r += 1; bk.mine[k] = r; put(ws, f'A{r}', t, bold=b, bg=SUB if b else None); put(ws, f'B{r}', u, h='center', size=9, bg=SUB if b else None)
        for i, c in enumerate(cols, 1):
            x = f(i, c) if f.__code__.co_argcount > 1 else f(i); num(ws, f'{c}{r}', f'=ROUND({x},4)' if fm == QT2 else f'=ROUND({x},2)' if tot == 'sum' else f'={x}', fm, b, SUB if b else None)
        num(ws, f'{T}{r}', f'=ROUND(SUM({cols[0]}{r}:{Z}{r}),{4 if fm == QT2 else 2})' if tot == 'sum' else f'={f(0, T)}' if tot == 'same' else None, fm, True, SUB, CUR)
    at = lambda k, c: f'{c}{bk.mine[k]}'
    r += 1; bk.mine['矿种'] = r; put(ws, f'A{r}', '矿种、状态'); put(ws, f'B{r}', None); put(ws, f'C{r}', None, bg=SUB)
    for i, c in enumerate(cols, 1):
        put(ws, f'{c}{r}', f'=IF({c}5="","",CHOOSE(INDEX(矿种码,{i}),"煤矿","钨矿","其他")&IF(INDEX(矿态表,{i})="","","／"&INDEX(矿态表,{i})))' if i < NB else None, h='center')
    sec('产销'); line('yk', '原矿产量', '吨', S('yk'), QT2); line('rx', '入选原矿', '吨', S('rx'), QT2); line('cl', '产品产量', '吨', S('cl'), QT2); line('xl', '销量（含直接卖的原矿）', '吨', cat('xs', 'xq'), QT2)
    sec('利润'); line('sr', '收入', bcu, S('sr'), b=True); line('cb', '减：销售成本', bcu, S('cb')); line('ts', '减：停产损失', bcu, S('ts')); line('pk', '减：矿产品盘亏', bcu, S('pk')); line('ml', '毛利', bcu, lambda i, c: f'{at("sr", c)}-{at("cb", c)}-{at("ts", c)}-{at("pk", c)}', b=True)
    for k, t in ((38, '减：税金及附加'), (39, '减：销售费用'), (40, '减：管理费用'), (41, '减：财务费用（利息、手续费）')):
        line(f'f{k}', t, bcu, S(f'f{k}'))
    line('qt', '加：补贴、营业外、所得税等', bcu, S('qt')); line('own', '没分公共费用以前的利润', bcu, lambda i, c: f'{at("ml", c)}-' + '-'.join(at(f'f{k}', c) for k in (38, 39, 40, 41)) + f'+{at("qt", c)}', b=True); line('ft', '减：分来的公共费用', bcu, cat('t38', 't39', 't40', 't41')); line('hd', '加：月底调汇（不分到矿）', bcu, lambda i: rv if i == NB else '0'); line('lr', '净利润', bcu, lambda i, c: f'{at("own", c)}-{at("ft", c)}+{at("hd", c)}', b=True)
    sec('每吨'); xl = lambda c: at('xl', c); u = '=参_本位币&"/吨"'; full = lambda c: '+'.join(at(k, c) for k in ('cb', 'ts', 'pk', 'f38', 'f39', 'f40', 'f41', 'ft')); line('jj', '平均售价', u, lambda i, c: safe(at('sr', c), xl(c), '0'), tot='same'); line('dw', '每吨完全成本', u, lambda i, c: safe(f'({full(c)})', xl(c), '0'), tot='same'); line('dl', '每吨利润', u, lambda i, c: safe(at('lr', c), xl(c), '0'), tot='same'); line('mr', '毛利率', '%', lambda i, c: safe(at('ml', c), at('sr', c), '0'), RATE, tot='same')
    r += 1; pf = bk.pl_row['四、净利润']; say(ws, f'A{r}', f'=IF(ABS({at("lr", T)}-IF($B$3="本年累计",利润表!$C${pf},利润表!$B${pf}))<0.05,"✔ 合计等于公司利润表的净利润","※ 合计跟利润表差 "&FIXED({at("lr", T)}-IF($B$3="本年累计",利润表!$C${pf},利润表!$B${pf}),2))', color='30561E'); bk.obj_ok = f'各矿对比!$A${r}'
    ws.conditional_formatting.add(f'D6:{CL(3 + N_KC)}{r - 1}', FormulaRule(formula=['D$5=""'], font=Font(color='FFFFFFFF'), stopIfTrue=True)); ws.freeze_panes = 'D6'; ws.print_title_cols = 'A:B'; return f'$A$1:${Z}${r}'


# ---------- 吨成本：选的矿 12 个月
def tons(bk):
    Y = bk.yk; ws = sheet(bk.wb, '吨成本', '吨成本 · 选的矿山，这一年每个月每吨花在哪里', '矿山、年份、币种在【首页】选。金额是当月花的（进库存的），每吨＝金额÷当月产量；跟上个月、上年同月比较看【成本和效率】。', [26, 17] + [WZ] * 13, 'C55A11'); Z = CL(15); say(ws, 'A3', '="现在看："&矿叫&"　"&年度&"年　金额单位："&币叫', size=12, color=CUR); nav(ws, 4, ['成本和效率', '矿山经营分析', '产销存'], 3); r = 4; bk.tn = {}; n = len(YS)
    cel = lambda k, m: f'_经营!${CL(biz_a.P1 + 11 + m)}${Y[k]}'; tot = lambda k: bk.W(k, '年')
    for s, b, t, bn in ((1, 'yk', '一、采矿', '原矿产量'), (2, 'rx', '二、选矿（不含领用原矿的成本）', '入选原矿')):
        r += 1; bar(ws, r, 'A', Z, t); r += 1; head(ws, f'A{r}', '项目'); head(ws, f'B{r}', '单位'); head(ws, f'C{r}', '本年累计'); [head(ws, f'{CL(3 + m)}{r}', f'{m}月') for m in range(1, 13)]
        def line(tag, name, unit, f, fm=MON, bold=False):
            nonlocal r
            r += 1; bk.tn[s, tag] = r; bg = SUB if bold else None; put(ws, f'A{r}', name, bold=bold, bg=bg); put(ws, f'B{r}', unit, h='center', size=9, bg=bg); [num(ws, f'{CL(3 + m)}{r}', '=' + f(m), fm, bold, bg) for m in range(13)]
        g = lambda k: lambda m: cel(k, m) if m else tot(k); line('q', bn, '吨', g(b), QT2, True)
        for e in range(1, n + 1):
            line(e, YS[e - 1], '=币叫', g(f'e{s}_{e}'))
        line('合', '合计', '=币叫', g(f'e{s}'), bold=True); q = bk.tn[s, 'q']
        for e in list(range(1, n + 1)) + ['合']:
            line((e, '吨'), (f'每吨 {YS[e - 1]}' if e != '合' else '每吨 合计'), '=币叫&"/吨"', lambda m, e=e: safe(f'{CL(3 + m)}{bk.tn[s, e]}', f'{CL(3 + m)}{q}', '0'), bold=e == '合')
        r += 1
    r += 1; bar(ws, r, 'A', Z, '三、卖出去的一吨：售价、成本、利润'); r += 1; head(ws, f'A{r}', '项目'); head(ws, f'B{r}', '单位'); head(ws, f'C{r}', '本年累计'); [head(ws, f'{CL(3 + m)}{r}', f'{m}月') for m in range(1, 13)]; s = 3; g = lambda k: lambda m: cel(k, m) if m else tot(k); d = lambda k: lambda m: safe(g(k)(m), g('xl')(m), '0'); u = '=币叫&"/吨"'
    line('q', '销量', '吨', g('xl'), QT2, True)
    for k, t in (('csr', '平均售价'), ('ccb', '销售成本'), ('cts', '停产损失'), ('cpk', '盘亏'), ('ck38', '税金'), ('ck39', '销售费用'), ('ck40', '管理费用'), ('ck41', '财务费用'), ('cwq', '每吨完全成本'), ('cjl', '每吨利润')):
        line(k, t, u, d(k), bold=k in ('csr', 'cwq', 'cjl'))
    ws.freeze_panes = 'D5'; ws.print_title_cols = 'A:B'; return f'$A$1:${Z}${r}'


# ---------- 产销存：矿×产品
def stocks(bk):
    n = N_KC + N_ZH; H = ['矿山', '产品', '月初吨', '月初金额', '产出、出矿吨', '进库成本', '每吨成本', '入选用掉吨', '入选用掉成本', '卖出吨', '销售成本', '盘点吨', '盘点金额', '月底吨', '月底金额', '月底每吨']; ws = sheet(bk.wb, '产销存', '产销存 · 每个矿的原矿和产品：产了多少、卖了多少、还剩多少', '年份、月份在【首页】选，看全部矿山。成本照月加权平均；没有产量的月份，花的钱算停产损失，不进库存。', [18, 20] + [15, WZ, 15, WZ, 18, 15, WZ, 15, WZ, 13, WZ, 15, WZ, 18], '806000'); Z = CL(len(H))
    lab(ws, 'A3', '看哪一段 →'); choose(ws, 'B3', '本月', PERIOD); say(ws, 'C3', '=' + SPAN('$B$3')); nav(ws, 4, ['销售分析', '矿山经营分析', '吨成本'], 4); lo, cnt = aux(ws, CL(len(H) + 2), [('从第几个月', '=IF($B$3="本年累计",看序-看月+1,看序)'), ('几行', f'=MAX($AA$7:$AA${6 + n})')])
    for i, t in enumerate(H, 1):
        head(ws, (5, i), t, GREEN)
    ws.row_dimensions[5].height = 24; lab(ws, 'A6', '合计'); put(ws, 'B6', None, bg=SUB); fm = [None, None, QT2, MON, QT2, MON, MON, QT2, MON, QT2, MON, QT2, MON, QT2, MON, MON]; a = 7; hid = [CL(20 + i) for i in range(3)] + [CL(27 + i) for i in range(2)]; st = Stamp(ws)      # T 矿 U 产品 V 第几个组合 AA 有没有 AB 第几个
    for i in range(1, n + 1):
        r = 6 + i; ws[f'T{r}'].value = f'=IF({i}<={N_KC},{i},_组合!$G{4 + i - N_KC})' if i > N_KC else i; ws[f'U{r}'].value = f'=_组合!$H{4 + i - N_KC}' if i > N_KC else 0; p, k = ('品', '品_n') if i > N_KC else ('矿', '矿_ox'); j = i - N_KC if i > N_KC else i; per = f',{p}_ms,">="&{lo},{p}_ms,"<="&看序'; S = lambda c: f'SUMIFS({p}_{c},{k},{j}{per})'; at_ = lambda c, m: f'SUMIFS({p}_{c},{k},{j},{p}_ms,{m})'
        V = [at_('q0', lo), at_('v0', lo), S('yk' if i <= N_KC else 'q'), S('ci'), S('rx') if i <= N_KC else '0', S('vr') if i <= N_KC else '0', S('xs'), S('vx'), S('pd'), S('vp'), at_('q1', '看序'), at_('v1', '看序')]
        for q, f in enumerate(V):
            ws[f'{CL(30 + q)}{r}'].value = f'=IF($T{r}=0,0,ROUND({f},4))'
        ws[f'AA{r}'].value = f'=N(AA{r - 1})+IF(SUMPRODUCT(--({CL(30)}{r}:{CL(41)}{r}<>0))>0,1,0)'; J_ = f'$AB{r}'; ws[f'AB{r}'].value = f'=IF({i}>{cnt},0,MATCH({i},$AA$7:$AA${6 + n},0))'; X = lambda q: f'INDEX({CL(30 + q)}$7:{CL(30 + q)}${6 + n},{m1(J_)})'
        st(r, 1, f'=IF({J_}=0,"",INDEX(对象表,INDEX($T$7:$T${6 + n},{m1(J_)})))', 'a', h='left'); st(r, 2, f'=IF({J_}=0,"",IF(INDEX($U$7:$U${6 + n},{m1(J_)})=0,"（原矿）",INDEX(产品表,INDEX($U$7:$U${6 + n},{m1(J_)}))))', 'b', h='left')
        for c, q in ((3, 0), (4, 1), (5, 2), (6, 3), (8, 4), (9, 5), (10, 6), (11, 7), (12, 8), (13, 9), (14, 10), (15, 11)):
            st(r, c, f'=IF({J_}=0,0,{X(q)})', c, fmt=fm[c - 1], h='right', bold=c in (14, 15))
        st(r, 7, f'=IF(E{r}=0,0,F{r}/E{r})', 7, fmt=MON, h='right'); st(r, 16, f'=IF(N{r}<=0,0,O{r}/N{r})', 16, fmt=MON, h='right')
    for c in range(3, 17):
        q = CL(c); num(ws, f'{q}6', None if c in (7, 16) else f'=ROUND(SUM({q}7:{q}{6 + n}),{2 if fm[c - 1] == MON else 4})', fm[c - 1], True, SUB, CUR)
    hide(ws, *[CL(i) for i in range(20, 42)]); dim(ws, f'C7:{Z}{6 + n}', '$A7'); ws.conditional_formatting.add(f'N7:O{6 + n}', FormulaRule(formula=['$N7<-0.0001'], font=RED, fill=WARN)); say(ws, 'K3', f'=IF(ABS(O6-{gd(bk, KS_, "R")})<0.05,"✔ 月底金额等于资产负债表的矿产品库存","※ 跟资产负债表的矿产品库存差 "&FIXED(O6-{gd(bk, KS_, "R")},2))', color='30561E'); bk.ks_ok = '产销存!$K$3'; ws.freeze_panes = 'C7'; ws.print_title_rows = '3:5'; print_to(bk, ws, Z, f'6+{cnt}'); bk.cx = 7


# ---------- 销售分析
def sales(bk):
    N1, N2 = N_ZH + N_KC, 150; ws = sheet(bk.wb, '销售分析', '销售分析 · 每种货卖多少钱、赚多少，还有哪些没最终结算', '年份、月份在【首页】选，看全部矿山。按客户、按币种的占比在【矿山经营分析】。', [18, 20, 15, 15, WZ, WZ, WZ, WZ, 11, WZ], '806000'); Z = 'J'
    lab(ws, 'A3', '看哪一段 →'); choose(ws, 'B3', '本年累计', PERIOD); say(ws, 'C3', '=' + SPAN('$B$3')); nav(ws, 4, ['矿山经营分析', '产销存'], 5); nav(ws, 4, ['对账单', '应收应付'], 7); lo, cnt, nz, uz = aux(ws, 'M', [('从第几个月', '=IF($B$3="本年累计",看序-看月+1,看序)'), ('几行', f'=COUNT($AB$8:$AB${7 + N1})'), ('几笔暂估', '=COUNTIF(售_zg,1)'), ('第几种外币', '=1')]); bar(ws, 5, 'A', Z, '一、每个矿的每种产品', kit_v.GOLD)
    H = ['矿山', '产品', '发货吨', '结算吨\n(干吨)', '收入', '平均售价\n(按发货吨)', '销售成本', '毛利', '毛利率', '="平均售价折"&INDEX(汇_名,1)&"\n(照平均汇率)"']
    for i, t in enumerate(H, 1):
        head(ws, (6, i), t, kit_v.GOLD)
    ws.row_dimensions[6].height = 34; c = {k: CL(15 + i) for i, k in enumerate(['矿', '产', '发', '结', '收', '成', '美'])}; K, J_ = 'AB', 'AC'
    for i in range(1, N1 + 1):
        r = 7 + i; raw = i > N_ZH; ws[f'{c["矿"]}{r}'].value = i - N_ZH if raw else f'=_组合!$G{4 + i}'; ws[f'{c["产"]}{r}'].value = 0 if raw else f'=_组合!$H{4 + i}'; p, k = ('矿', f'矿_ox,{i - N_ZH}') if raw else ('品', f'品_n,{i}'); S = lambda x: f'SUMIFS({p}_{x},{k},{p}_ms,">="&{lo},{p}_ms,"<="&看序)'
        for q, x in (('发', 'xs'), ('结', 'xj' if raw else 'js'), ('收', 'xr' if raw else 'sr'), ('成', 'vx')):
            ws[f'{c[q]}{r}'].value = f'=IF(${c["矿"]}{r}=0,0,ROUND({S(x)},4))'
        ws[f'{c["美"]}{r}'].value = f'=IF(${c["矿"]}{r}=0,0,SUMPRODUCT(({k.split(",")[0]}={k.split(",")[1]})*({p}_ms>={lo})*({p}_ms<=看序)*{p}_{"xm" if raw else "sm"}))'
        ws[f'{K}{r}'].value = f'=IF(AND({c["发"]}{r}=0,{c["收"]}{r}=0,{c["成"]}{r}=0),"",{c["收"]}{r}-{i}/10^6)'; ws[f'{J_}{r}'].value = f'=IF({i}>{cnt},0,MATCH(LARGE(${K}$8:${K}${7 + N1},{i}),${K}$8:${K}${7 + N1},0))'; j = f'${J_}{r}'; X = lambda q: f'INDEX(${c[q]}$8:${c[q]}${7 + N1},{m1(j)})'; on = lambda f, z='0': f'=IF({j}=0,{z},{f})'
        put(ws, f'A{r}', on(f'INDEX(对象表,{m1(X("矿"))})', '""')); put(ws, f'B{r}', on(f'IF({X("产")}=0,"（原矿）",INDEX(产品表,{m1(X("产"))}))', '""')); num(ws, f'C{r}', on(X('发')), QT2); num(ws, f'D{r}', on(X('结')), QT2); num(ws, f'E{r}', on(X('收'))); num(ws, f'F{r}', f'=IF(C{r}=0,0,E{r}/C{r})'); num(ws, f'G{r}', on(X('成'))); num(ws, f'H{r}', f'=ROUND(E{r}-G{r},2)'); num(ws, f'I{r}', f'=IF(E{r}=0,0,H{r}/E{r})', RATE); num(ws, f'J{r}', on(f'IF({X("发")}=0,0,{X("美")}/{X("发")})'))
    r = 7; lab(ws, f'A{r}', '合计'); put(ws, f'B{r}', None, bg=SUB); bk.xs_tot = r; [num(ws, f'{q}{r}', f'=ROUND(SUM({q}8:{q}{7 + N1}),{4 if q in "CD" else 2})', QT2 if q in 'CD' else MON, True, SUB, CUR) for q in 'CDEGH']; num(ws, f'F{r}', f'=IF(C{r}=0,0,E{r}/C{r})', MON, True, SUB, CUR); num(ws, f'I{r}', f'=IF(E{r}=0,0,H{r}/E{r})', RATE, True, SUB, CUR); put(ws, f'J{r}', None, bg=SUB); dim(ws, f'C8:J{7 + N1}', '$A8')
    hide(ws, *c.values(), K, J_); r = 9 + N1; x = link(ws, 'I4', '销售分析', '没最终结算的 ↓'); x.hyperlink.location = f"'销售分析'!A{r}"; x.fill = LINK; x.border = BOX; x.alignment = al('center'); ws.merge_cells('I4:J4'); ws['J4'].border = BOX; bar(ws, r, 'A', Z, f'="二、还是暂估、没有最终结算的（看的那个月底，一共 "&{nz}&" 笔，最早的排前面，最多列 {N2} 笔）"', kit_v.GOLD); r += 1
    for i, t in enumerate(['发货日期', '客户', '矿山', '产品', '合同、批次', '暂估金额（原币）', '币种', '折本位币', '几天了', '录入本第几行'], 1):
        head(ws, (r, i), t, kit_v.GOLD)
    r0 = r + 1; bk.zgl = r0; ZK = 'AE'; ws[f'{ZK}{r}'].value = '第几笔'; bk.key('售', 'zgk', '暂估排序', lambda v, r: f'IF({v["zg"]}=1,{v["rq"]}*10^5+{RW},"")'); st = Stamp(ws)
    for i in range(1, N2 + 1):
        r = r0 + i - 1; ws[f'{ZK}{r}'].value = f'=IF({i}>{nz},0,MOD(SMALL(售_zgk,{i}),10^5))'; j = f'${ZK}{r}'; I = lambda k: f'INDEX(售_{k},{m1(j)})'; on = lambda f, z='""': f'=IF({j}=0,{z},{f})'; cy = I('cy')
        for q, f, fm, h in ((1, on(I('rq')), DAY, 'center'), (2, on(f'IF({I("dx")}=0,"（没登记）",INDEX(单位表,{m1(I("dx"))}))'), None, 'left'), (3, on(f'INDEX(对象表,{m1(I("ox"))})'), None, 'left'), (4, on(f'INDEX(产品表,{m1(I("hp"))})'), None, 'left'), (5, on(I('ht')), None, 'left'), (6, on(I('yj'), '0'), MON, 'right'), (7, on(f'IF({cy}=0,参_本位币,INDEX(汇_名,{m1(cy)}))'), None, 'center'), (8, on(I('je'), '0'), MON, 'right'), (9, on(f'月末-{I("rq")}', '0'), CNT, 'right'), (10, on(f'{j}+4', '0'), CNT, 'right')):
            st(r, q, f, q, fmt=fm, h=h)
    hide(ws, ZK); ws.conditional_formatting.add(f'I{r0}:I{r}', FormulaRule(formula=[f'I{r0}>参_看久'], font=RED)); dim(ws, f'F{r0}:J{r}', f'$A{r0}'); ws.freeze_panes = 'C5'; print_to(bk, ws, Z, f'{r0 - 1}+MIN({N2},{nz})')


# ---------- 汇兑
def exchange(bk):
    n = bk.hu0 + N_HU; ws = sheet(bk.wb, '汇兑', '汇兑 · 汇率变动赚了多少、亏了多少', '年份、月份在【首页】选。每个外币户月底照月底汇率重算，跟账面的差当月自动记「财务费用—汇兑损益」。负数＝我们欠的（应付、借款、工资）。汇率在录入本【基础资料】登记。', [28, 22, WZ, 17, WZ, WZ, WZ, WZ], '7030A0'); Z = 'H'; nav(ws, 3, ['资金汇总', '应收应付', '折算报表'], 3); bar(ws, 4, 'A', Z, '=年度&"年"&看月&"月　一、每种外币的汇率（1 外币等于多少"&参_本位币&"）"', PURPLE); P = '13+看月'
    for i, t in enumerate(['币种', '', '上个月底', '这个月底', '这个月平均', '比上个月底', '最近一次是哪天登记的', '提醒'], 1):
        head(ws, (5, i), t, PURPLE)
    ws.row_dimensions[5].height = 30; F4 = '#,##0.00##;[Red]-#,##0.00##;"-"'; bk.fx_a = 6
    for i in range(1, N_BZ + 1):
        r = 5 + i; put(ws, f'A{r}', f'=INDEX(币名表,{i})&""', bold=True); join(ws, f'A{r}', f'B{r}'); num(ws, f'C{r}', f'=INDEX(汇_底,{i},12+看月)', F4); num(ws, f'D{r}', f'=INDEX(汇_底,{i},{P})', F4, True); num(ws, f'E{r}', f'=IF(矿有=0,0,INDEX(汇_均,MAX(1,MIN(看序,{N_YUE})),{i}))', F4); num(ws, f'F{r}', f'=IF(OR(C{r}=0,D{r}=0),"—",D{r}/C{r}-1)', '+0.00%;-0.00%;0.00%'); key = f'LOOKUP({i}*10^6+月末,_汇率!$A$5:$A${4 + N_HL})'; put(ws, f'G{r}', f'=IF(D{r}=0,"",{key}-{i}*10^6)', DAYIN, 'center'); ac = f'COUNTIFS(汇_币,{i},汇_码,">0")'
        put(ws, f'H{r}', f'=IF(A{r}="","",IF(D{r}=0,IF({ac}>0,"※ 在用，但是没登记汇率","没登记，用到时再填"),IF(AND({ac}>0,G{r}<月初),"△ 这个月还没登记新汇率","")))', size=9); marks(ws, f'H{r}')
    dim(ws, f'C6:G{5 + N_BZ}', '$A6'); r = 7 + N_BZ; bar(ws, r, 'A', Z, f'="二、每个外币户：账面和月底汇率的差（"&参_本位币&"）"', PURPLE); r += 1
    for i, t in enumerate(['外币户', '是什么', '原币余额', '月底汇率', '照月底汇率值多少', '调汇以前的账面', '这个月调汇\n(赚＝正)', '本年调汇\n(赚＝正)'], 1):
        head(ws, (r, i), t, PURPLE)
    ws.row_dimensions[r].height = 32; t0 = r + 1; r += 1; lab(ws, f'A{r}', '合计'); [put(ws, f'{c}{r}', None, bg=SUB) for c in 'BCD']; a = r + 1; z = r + n; total(ws, r, 'EFGH', a, z); bk.fx_t, bk.fx_l = r, a; cnt, = aux(ws, 'K', [('几户', f'=MAX($M${a}:$M${z})')]); st = Stamp(ws); G = lambda t, i, p: f'INDEX(汇_{t},{i},{p})'
    for i in range(1, n + 1):
        q = a + i - 1; ws[f'M{q}'].value = f'=N(M{q - 1})+IF(INDEX(汇_码,{i})=0,0,IF(AND({G("原", i, P)}=0,{G("差", i, P)}={G("差", i, 13)},{G("差", i, P)}={G("差", i, "12+看月")}),0,1))' if i > 1 else f'=IF(INDEX(汇_码,{i})=0,0,IF(AND({G("原", i, P)}=0,{G("差", i, P)}={G("差", i, 13)},{G("差", i, P)}={G("差", i, "12+看月")}),0,1))'; ws[f'N{q}'].value = f'=IF({i}>{cnt},0,MATCH({i},$M${a}:$M${z},0))'; j = f'$N{q}'; o = m1(j); on = lambda f, x='0': f'=IF({j}=0,{x},{f})'; sg = f'INDEX(汇_正,{o})'
        st(q, 1, on(f'INDEX(汇_户,{o})', '""'), 'a'); st(q, 2, on(f'INDEX(科名表,INDEX(科序,INDEX(汇_码,{o})))&"／"&INDEX(汇_名,INDEX(汇_币,{o}))', '""'), 'b', size=9); st(q, 3, on(f'{sg}*{G("原", o, P)}'), 'm', fmt=MON, h='right'); st(q, 4, on(f'INDEX(汇_底,INDEX(汇_币,{o}),{P})'), 'r', fmt=F4, h='right'); st(q, 5, on(f'{sg}*{G("值", o, P)}'), 'm'); st(q, 6, on(f'{sg}*({G("账", o, P)}+{G("差", o, "12+看月")})'), 'm'); st(q, 7, on(f'{sg}*({G("差", o, P)}-{G("差", o, "12+看月")})'), 'mb', fmt=MON, h='right', bold=True); st(q, 8, on(f'{sg}*({G("差", o, P)}-{G("差", o, 13)})'), 'mb')
    hide(ws, 'M', 'N'); dim(ws, f'C{a}:H{z}', f'$A{a}'); bar(ws, 4, 'P', 'S', '="三、"&年度&"年每个月（"&参_本位币&"，赚＝正）"', PURPLE)
    for i, t in enumerate(['月份', '换汇、收付款\n当时的差额', '月底调汇', '合计（＝利润表的\n汇兑损益反过来）'], 16):
        head(ws, (5, i), t, PURPLE); ws.column_dimensions[CL(i)].width = WZ
    for m in range(1, 13):
        q = 5 + m; put(ws, f'P{q}', f'{m}月', h='center'); num(ws, f'Q{q}', f'=IF({m}>看月,0,ROUND(S{q}-R{q},2))'); num(ws, f'R{q}', f'=IF({m}>看月,0,ROUND(SUMPRODUCT(汇_正*(INDEX(汇_差,0,{13 + m})-INDEX(汇_差,0,{12 + m}))),2))'); num(ws, f'S{q}', f'=IF({m}>看月,0,-{gd(bk, 50, MCOL(m))})', bold=True)
    lab(ws, 'P18', '本年合计'); total(ws, 18, 'QRS', 6, 17); ws.freeze_panes = 'A6'; print_to(bk, ws, 'H', f'{a - 1}+{cnt}')


# ---------- 折算报表
def foreign(bk):
    """利润表照每个月平均汇率、资产负债照期末汇率、实收资本和分红照入账那天，差额放外币报表折算差额"""
    ws = sheet(bk.wb, '折算报表', '折算报表 · 折成美元、人民币的利润表和资产负债表', '年份、月份在【首页】选。利润表每个月照当月平均汇率折；资产、负债照月底汇率；实收资本、分红照入账那天的汇率；专项储备照当月平均。', [36, WZ, WZ, 3, 36, WZ, WZ], '7030A0'); lab(ws, 'A3', '折成哪种币 →'); choose(ws, 'B3', '=INDEX(币名表,1)', '选折'); nav(ws, 3, ['汇兑'], 7)
    z, re, r0, rp = aux(ws, 'J', [('第几种', '=IFERROR(MATCH($B$3,币名表,0),0)'), ('月底汇率', '=IF($K$1=0,0,INDEX(汇_底,$K$1,13+看月))'), ('启用日汇率', f'=IF($K$1=0,0,{bk.rate_at("$K$1", "启用日")})'), ('前年底平均', f'=IF(OR($K$1=0,年度*12-12-启序<1),0,INDEX(汇_均,MAX(1,MIN({N_YUE},年度*12-12-启序)),MAX(1,$K$1)))')]); bk.name('折_币', f'折算报表!{z}')
    # 底稿：每个月的平均汇率、公司利润、专项储备变动
    h = bk.hidden('_折报', '折算报表的底稿：每个月的利润、专项储备变动照当月平均汇率折'); dv_ = lambda x, r: f'IF({r}=0,0,ROUND(({x})/{r},2))'
    for i, t in enumerate(['第几个月', '第几格', '平均汇率', '利润（不含月底调汇）', '月底调汇', '折', '专项储备变动', '折'], 1):
        head(h, (4, i), t)
    for m in range(1, N_YUE + 1):
        q = 4 + m; sm = lambda c: f'SUM(INDEX(矿_{c},{(m - 1) * NB + 1}):INDEX(矿_{c},{m * NB}))'; h[f'A{q}'].value = m; h[f'B{q}'].value = f'={m}+启序-(年度-1)*12'; h[f'C{q}'].value = f'=IF(OR(折_币=0,{m}>看序),0,INDEX(汇_均,{m},MAX(1,折_币)))'; h[f'D{q}'].value = f'=IF(OR({m}>看序,{m}>月数),0,ROUND({sm("lr").replace("INDEX(", "INDEX(")},2))'
        h[f'E{q}'].value = f'=IF(OR({m}>看序,B{q}<1,B{q}>24),0,ROUND(SUMPRODUCT(汇_正*(INDEX(汇_差,0,MAX(1,B{q}+1))-INDEX(汇_差,0,MAX(1,B{q})))),2))'; h[f'F{q}'].value = '=' + dv_(f'D{q}+E{q}', f'C{q}'); h[f'G{q}'].value = f'=IF(OR({m}>看序,{m}>月数),0,ROUND({sm("ay")}-{sm(f"z{ZX_}")},2))'; h[f'H{q}'].value = '=' + dv_(f'G{q}', f'C{q}')
    e = 4 + N_YUE; [bk.name(n, f'_折报!${c}$5:${c}${e}') for n, c in (('折报_月', 'B'), ('折报_利', 'F'), ('折报_储', 'H'))]
    for p, ok in (('资', '{gk}=%d'), ('分', None)):
        t = {}
        for k in (CAP_, DIV):
            am = (lambda v, k=k: f'IF({v["gk"]}={k},{v["jb"]},0)') if p == '资' else (lambda v, k=k: f'IF({v["dm"]}={k},{v["je"]},0)-IF({v["jm"]}={k},{v["je"]},0)')
            bk.key(p, f'权{k}', f'权益{k}折', lambda v, r, k=k, am=am: f'IF(OR({v["ym"]}<={OPEN},{v["ym"]}>看年月,折_币=0),0,IF(' + (f'{v["gk"]}<>{k}' if p == '资' else f'AND({v["dm"]}<>{k},{v["jm"]}<>{k})') + f',0,ROUND(({am(v)})/MAX(0.000001,{bk.rate_at("折_币", v["rq"])}),2)))')
    for i, (c, t) in enumerate(zip('ABC', ('利润表项目', '=看月&"月"', '本年累计'))):
        head(ws, f'{c}4', t)
    # 利润表：12 个月放右边藏起来，本月、本年从那里来
    M = [CL(13 + m) for m in range(1, 13)]; row = {d[1]: 5 + i for i, d in enumerate(PL) if isinstance(d[1], int)}; bk.zs = dict(pl=5)
    for m, c in enumerate(M, 1):
        ws[f'{c}3'].value = f'=IF(OR({z}=0,{m}>看月,年度*12+{m}-启序<1,年度*12+{m}-启序>{N_YUE}),0,INDEX(汇_均,MAX(1,MIN({N_YUE},年度*12+{m}-启序)),MAX(1,{z})))'; ws[f'{c}4'].value = f'{m}月'
    for i, (t, d, st_) in enumerate(PL):
        r = 5 + i; s = isinstance(d, list); b = SUB if st_ == 1 else None; put(ws, f'A{r}', t.strip('　') if st_ else t, bold=s, bg=b, indent=2 if st_ == 2 else 0)
        for m, c in enumerate(M, 1):
            ws[f'{c}{r}'].value = '=ROUND(' + ''.join(f'{q[0]}{c}{row[int(q[1:])]}' for q in d).lstrip('+') + ',2)' if s else f'=IF({c}$3=0,0,ROUND(({pl_expr(d, lambda x: gd(bk, x, MCOL(m))).lstrip("+")})/{c}$3,2))'
        num(ws, f'B{r}', f'=INDEX({M[0]}{r}:{M[-1]}{r},看月)', bold=s, bg=b); num(ws, f'C{r}', f'=ROUND(SUM({M[0]}{r}:{M[-1]}{r}),2)', bold=s, bg=b)
    hide(ws, *M); r += 2; put(ws, f'A{r}', '="汇率：1 "&$B$3&"＝"&FIXED(' + re_(M, r) + ',' + few(re_(M, r)) + ')&" "&参_本位币&"（"&看月&"月平均）、"&FIXED(' + re + ',' + few(re) + ')&"（月底）"', box=False, size=9, color='8B5E00'); say(ws, f'A{r + 1}', f'=IF({z}=0,"※ 请从下拉里选一种外币",IF({re}=0,"※ 这种币没有登记汇率，折不出来",IF({r0}=0,"△ 启用日还没有这种币的汇率：期初的权益折不出来，都在折算差额里","")))')
    for c, t in zip('EFG', ('资产负债表项目', '="月底（"&参_本位币&"）"', '="折"&$B$3')):
        head(ws, f'{c}4', t, GREEN)
    R = bk.bs; q = 4; at = {}; eqs = [t for t in LIABS if t in ('实收资本', '专项储备', '未分配利润')]; op = lambda n: f'取_期初!$B${QR[n]}'; yr0 = '年度*12-启序'
    # 权益：实收资本＝期初÷启用日汇率＋每笔÷当天汇率；未分配利润＝期初÷启用日＋每个月利润折－分红
    old = f'SUM(资_权{CAP_})+SUM(分_权{CAP_})'; cap = f'IF({r0}=0,0,ROUND({op("实收资本")}/{r0},2))+{old}'; zb = f'IF({r0}=0,0,ROUND({op("专项储备")}/{r0},2))+SUM(折报_储)'; pnow = f'$C${5 + next(i for i, d in enumerate(PL) if d[0] == "四、净利润")}'; un = f'IF({r0}=0,0,ROUND({op("未分配利润")}/{r0},2))+SUMIFS(折报_利,折报_月,"<=12")+IF({rp}=0,0,ROUND(SUMPRODUCT(汇_正*INDEX(汇_差,0,1))/{rp},2))+{pnow}+SUM(资_权{DIV})+SUM(分_权{DIV})'
    for t in ASSETS_ + LIABS:
        if t == LIABS[-1]:                                          # 合计前面放折算差额
            q += 1; at['差额'] = q; put(ws, f'E{q}', '外币报表折算差额'); num(ws, f'F{q}', None)
        q += 1; at[t] = q; s = t in SUMS_; b = SUB if s else None; put(ws, f'E{q}', t, bold=s, bg=b, indent=0 if s else 1); num(ws, f'F{q}', f'=_资负!$C${R[t]}', bold=s, bg=b)
    for t in ASSETS_ + LIABS:
        s = t in SUMS_; f = {'实收资本': cap, '专项储备': zb, '未分配利润': un}.get(t)
        num(ws, f'G{at[t]}', ('=ROUND(' + SUMS_[t](lambda x: f'G{at[x]}') + (f'+G{at["差额"]}' if t == LIABS[-1] else '') + ',2)') if s else '=ROUND(' + f + ',2)' if f else f'=IF({re}=0,0,ROUND(F{at[t]}/{re},2))', bold=s, bg=SUB if s else None)
    A, L_ = at[ASSETS_[-1]], [t for t in LIABS if t not in SUMS_]; num(ws, f'G{at["差额"]}', f'=ROUND(G{A}-(' + '+'.join(f'G{at[t]}' for t in L_) + '),2)', bold=True, bg=AUTO); q += 1; bk.zs.update(at=at, end=q); put(ws, f'E{q}', '核对：资产－负债和权益（要是 0）', bold=True); num(ws, f'F{q}', f'=ROUND(F{A}-F{at[LIABS[-1]]},2)', BAL, True); num(ws, f'G{q}', f'=ROUND(G{A}-G{at[LIABS[-1]]},2)', BAL, True); bk.zs_ok = f'(ABS(折算报表!$F${q})+ABS(折算报表!$G${q}))'
    ws.freeze_panes = 'A5'; return f'$A$1:$G${q}'


def re_(M, r):
    return f'INDEX({M[0]}$3:{M[-1]}$3,看月)'


# ---------- 首页
def extra(bk):
    W = bk.W
    def f(ws, r):
        Z = 'L'; bar(ws, r, 'B', Z, '="三、"&矿叫&"（金额是百万"&币叫&"，每吨的不是）"', kit_v.GOLD); r += 1; head(ws, f'B{r}', None, kit_v.GOLD); ws.row_dimensions[r].height = 32; X = [('原矿产量\n(吨)', 'yk', CNT), ('产品产量\n(吨)', 'cl', QT2), ('销量\n(吨)', 'xl', QT2), ('收入', 'csr', MM.replace('0.0', '0.00')), ('净利润', 'cjl', MM.replace('0.0', '0.00')), ('平均售价\n(每吨)', ('csr', 'xl'), MON), ('完全成本\n(每吨)', ('cwq', 'xl'), MON), ('利润\n(每吨)', ('cjl', 'xl'), MON)]; bk.hm = r + 1
        for i, (t, k, fm) in enumerate(X):
            head(ws, f'{CL(3 + i)}{r}', t, kit_v.GOLD)
            for j, q in enumerate(('月', '上', '年'), 1):
                num(ws, f'{CL(3 + i)}{r + j}', '=' + (W(k, q) if isinstance(k, str) else safe(W(k[0], q), W(k[1], q), '0')), fm, q == '月', SUB if q == '月' else None)
        for c, t in (('K', '矿山经营分析'), ('L', '成本和效率')):
            x = link(ws, f'{c}{r + 1}', t, '详细 →' if c == 'K' else '成本 →'); x.alignment = al('center')
        for j, t in enumerate(('本月', '上个月', '本年累计'), 1):
            put(ws, f'B{r + j}', t, bold=True, h='center', bg=SUB if j == 1 else None)
        r += 5; bar(ws, r, 'B', Z, '="四、每种币手上有多少（月底）"', kit_v.GOLD); r += 1; bk.hc = r; head(ws, f'B{r}', '币种', kit_v.GOLD); put(ws, f'B{r + 1}', '原币', bold=True, h='center'); put(ws, f'B{r + 2}', '="折百万"&参_本位币', bold=True, h='center', size=9)
        for b in range(0, N_BZ + 1):
            c = CL(3 + b); head(ws, f'{c}{r}', f'={"参_本位币" if b == 0 else f"INDEX(币名表,{b})"}&""', kit_v.GOLD); num(ws, f'{c}{r + 1}', f'=SUMIFS(账_末,账户币,{b},账户表,"<>")', '#,##0.0,,"百万";[Red]-#,##0.0,,"百万";"-"' if b == 0 else MON); num(ws, f'{c}{r + 2}', f'={c}{r + 1}' if b == 0 else f'=IF(INDEX(汇_底,{b},13+看月)=0,0,ROUND({c}{r + 1}*INDEX(汇_底,{b},13+看月),2))', MM)
        ws.conditional_formatting.add(f'C{r + 1}:{CL(3 + N_BZ)}{r + 2}', FormulaRule(formula=[f'C${r}=""'], font=Font(color='FFFFFFFF'))); return r + 4
    return f


def pick(ws):
    """首页最上面另外两个选的：看哪个矿、分析用哪种币"""
    lab(ws, 'I4', '看哪个矿山'); choose(ws, 'J4', '全部矿山', '选矿'); ws.merge_cells('J4:K4'); lab(ws, 'I5', '分析用什么币'); choose(ws, 'J5', '=参_本位币', '选币'); ws.merge_cells('J5:K5'); ws['K4'].border = ws['K5'].border = BOX


def views(bk):
    A = {}; bk.home_pick = pick; A['各矿对比'] = mines(bk); A.update(biz_a.pages(bk)); A['吨成本'] = tons(bk); stocks(bk); sales(bk); exchange(bk); A['折算报表'] = foreign(bk); W = bk.W; ym = f'矿_ym,看年月'
    allm = lambda c, a, b: f'SUMIFS(矿_{c},矿_ms,">="&{a},矿_ms,"<="&{b})'; per = (('看序', '看序'), ('(看序-1)', '(看序-1)'), ('(看序-看月+1)', '看序')); q = lambda *cs: tuple('+'.join(allm(c, a, b) for c in cs) for a, b in per); dv_ = lambda x, y: tuple(f'IF({v}=0,0,({u})/({v}))' for u, v in zip(x, y)); full = q('cb', 'ts', 'pk', 'f38', 't38', 'f39', 't39', 'f40', 't40', 'f41', 't41')
    kpi = [('原矿产量\n(吨)', *q('yk'), CNT), ('销量\n(吨)', *q('xs', 'xq'), CNT), ('完全成本\n(每吨)', *dv_(full, q('xs', 'xq')), CNT)]; loan = lambda c: '-(' + '+'.join(gd(bk, x['k'], c) for x in SD) + ')'
    cards = [('矿产品库存', gd(bk, KS_, 'R'), gd(bk, KS_, 'Q'), MON), ('借款', loan('R'), loan('Q'), MON), ('专项储备、复垦', f'-{gd(bk, ZX_, "R")}-{gd(bk, YJ_, "R")}', f'-{gd(bk, ZX_, "Q")}-{gd(bk, YJ_, "Q")}', MON), ('暂估没结算的', 'SUMIFS(售_je,售_zg,1)', None, MON), ('客户过了账期', 'SUM(往_逾折)', None, MON)]
    neg = '(COUNTIFS(矿_ms,看序,矿_q1,"<"&-0.0001)+COUNTIFS(品_ms,看序,品_q1,"<"&-0.0001))'; mz = lambda c: f'SUMPRODUCT((矿_ms=看序)*(矿_yk>0)*(矿_a1+矿_a2=0))'; nr = f'SUMPRODUCT((汇_码>0)*(INDEX(汇_原,0,13+看月)<>0)*(INDEX(汇_底,IF(汇_币=0,1,汇_币),13+看月)=0))'
    nrate = '+'.join(f'IF(AND(COUNTIFS(汇_币,{b},汇_码,">0")>0,OR(INDEX(汇_底,{b},13+看月)=0,LOOKUP({b}*10^6+月末,_汇率!$A$5:$A${4 + N_HL})<{b}*10^6+月初)),1,0)' for b in range(1, N_BZ + 1)); nor = '+'.join(f'IF(AND(COUNTIFS(汇_币,{b},汇_码,">0")>0,INDEX(汇_底,{b},13+看月)=0),1,0)' for b in range(1, 8)); left = '月数-看序'
    bad25 = f'ABS({gd(bk, CK_, "R")})+ABS({gd(bk, XK_, "R")})'; notax = 'SUMPRODUCT((售_ym=看年月)*(售_zs0=1))'; bk.key('售', 'zs0', '产品没填税率', lambda v, r: f'IF({v["hp"]}=0,0,IF(INDEX(产品有税,{m1(v["hp"])})+INDEX(产品有额,{m1(v["hp"])})=0,1,0))')
    checks = [('矿产品库存跟总账', f'=IF(LEFT({bk.ks_ok},1)="✔","✔ 一致","※ 不一致")', '看【产销存】第 3 行。多半是组合太多：矿山×产品超过 ' + f'{N_ZH} 种。'), ('采矿、选矿成本结转完了没', f'=IF({bad25}<0.01,"✔ 都结转了","※ 还剩 "&FIXED({bad25},2))', f'从启用起只能算 {N_YUE} 个月。快到了照【报表说明】「要多算几个月」那一行往下复制。'), ('利润变动原因加起来对不对', f'=IF(LEFT({bk.mv_ok},1)="✔","✔ 对","※ 不对")', '看【矿山经营分析】第三段最后一行。'), ('折算报表平不平', f'=IF({bk.zs_ok}<0.01,"✔ 平","※ 不平")', '看【折算报表】最后一行。'),
              ('矿产品有没有卖超', f'=IF({neg}=0,"✔ 没有","※ 有 "&{neg}&" 种月底是负数")', '看【产销存】红字：多半是生产日报漏录、期初库存没填，或矿山、产品选错。'), ('汇率登记了没', f'=IF({nor}>0,"※ 有 "&({nor})&" 种在用的外币没有汇率",IF({nrate}>0,"△ 有 "&({nrate})&" 种外币这个月还没登记","✔ 登记了"))', '到录入本【基础资料】汇率那一块登记。月底调汇用这个月最后一次的汇率。'), ('安全费、维简费提了没', f'=IF({mz(0)}=0,"✔ 有产量的都填了","△ 有 "&{mz(0)}&" 个矿有产量，没填标准")', '到录入本【基础资料】矿山那一块填每吨提多少；确定不用提的不用管。'),
              ('资源税率填了没', f'=IF({notax}=0,"✔ 卖出的都填了","△ 这个月有 "&{notax}&" 笔卖的产品没填税率")', '到录入本【基础资料】矿产品那一块填。钨矿公开资料是销售额的 2.7%（2022 年起），请跟当地税务核对。'), ('暂估拖太久没结算', '=IF(COUNTIFS(售_zg,1,售_rq,"<"&(月末-参_看久))=0,"✔ 没有","△ 有 "&COUNTIFS(售_zg,1,售_rq,"<"&(月末-参_看久))&" 笔超过 "&参_看久&" 天")', '名单在【销售分析】第二段。收到最终结算单，回到【销售登记】那一行填。'), ('客户过了账期没付', '=IF(SUM(往_逾折)<0.01,"✔ 没有","△ 过期的有 "&COUNTIF(往_逾,">"&0.004)&" 家")', '看【应收应付】「过了账期的」那一栏。'),
              ('还能算几个月', f'=IF({left}<0,"※ 超过了，看的这个月成本没算",IF({left}<=6,"△ 只剩 "&({left})&" 个月","✔ 还有 "&({left})&" 个月"))', '照【报表说明】「要多算几个月」那一行，把几张底稿往下复制。'), ('外币户、矿×产品超过了没', f'=IF(OR(户_共>{N_HU},组合数>{N_ZH}),"※ 超过了：外币往来 "&户_共&" 户（上限 {N_HU}）、矿×产品 "&组合数&" 种（上限 {N_ZH}）",IF(OR(户_共>{N_HU - 20},组合数>{N_ZH - 5}),"△ 快满了","✔ 够用"))', '超过的不会算。不再往来的外币单位、不用的产品，新的一年换新的一本。'), ('按产量提的资产', f'=IF(MAX(固_cs)>{N_CZ},"※ 超过 {N_CZ} 件，后面的没有提折旧","✔ 够用")', f'最多 {N_CZ} 件按产量提。')]
    seen = [('矿山经营分析', '首页选矿山、币种', '先看最上面几句话；关键指标跟上个月、上年比；计划完成多少；利润为什么变；卖了什么、卖给谁；储量还能采几年、投资回本多少；12 个月走势图。'), ('成本和效率', '首页选矿山、币种', '采矿、选矿每一种成本的金额、每吨、占比；卖多少吨、卖多少钱才保本；每吨用多少炸药、柴油、电；每个人出多少矿。'), ('各矿对比', '期间', '每个矿一栏：产量、收入、成本、利润、每吨赚多少。合计等于公司利润表。'), ('吨成本', '首页选矿山、币种', '这一年 12 个月，每吨花在哪里。'), ('产销存', '期间', '每个矿的原矿、每种产品：月初、产出、入选、卖出、盘点、月底，吨数和金额。'), ('销售分析', '期间', '每种产品的平均售价、毛利；还没最终结算的清单。'), ('汇兑', '', '每个外币户月底照汇率重算差多少，每个月的汇兑损益。'), ('折算报表', '折成哪种币', '折成美元或人民币的利润表、资产负债表。')]
    how = [('原矿成本', '采矿的全部费用 → 原矿库存', '采矿环节的费用、领用、工资、折旧、承包费，加上安全费、维简费、复垦费 → 进原矿库存。每吨＝（月初金额＋本月成本）÷（月初吨＋本月产量），入选和直接卖的都照这个价转出。'), ('产品成本', '领用的原矿＋选矿费用', '照「产出吨数×成本系数」分给选出来的几种产品，再照月加权平均算销售成本。系数在录入本【基础资料】矿产品那一块。'), ('没有产量的月份', '停产损失', '那个月采矿花的钱不进库存，直接算「停产损失」，在营业成本里。选矿没有产出的月份也一样。矿山管理环节的费用都是当月费用。'), ('暂估和最终结算', '不改旧月份', '发货那个月照化验、单价先暂估收入；最终结算金额填了以后，差额记在结算日期那个月。计价方式「按吨」的不算暂估。'), ('资源税', '自动计提', '发货暂估收入×税率＋结算吨×每吨定额；最终结算的差额再补提。'), ('公共费用', '怎么分到各矿', '没选矿山的税金、销售、管理、财务费用，每个月照【基础资料】选的办法（收入、产量、手填比例）分到各矿。汇兑损益、营业外、所得税不分。选「不分摊」就都留在公共那一栏。'),
           ('月底调汇', '每个外币户', '原币余额×月底汇率－账面，跟上个月的差额记「财务费用—汇兑损益」。银行户、应收应付（含预收预付）、借款、外币工资都调；押金、员工借支照发生那天的数，不调。原币结清了，本位币也一定是 0。'), ('平均汇率', '折算、分析用', '当月登记两次以上照天数平均；只登一次就用那一次；没登记用最近一次的。'), ('折算报表', '差额放哪里', '利润照每月平均汇率、资产负债照月底汇率、实收资本照入账那天，折出来的差额放「外币报表折算差额」。两年以前的月底调汇合在一起，照前年 12 月的平均汇率折。'),
           ('利润变动怎么拆', '一种产品一种产品算', '销量影响＝（本期吨－上期吨）×上期每吨毛利；售价影响＝本期吨×（本期均价－上期均价），扣掉汇率的部分；单位成本影响＝本期吨×（上期每吨成本－本期每吨成本）；汇率影响＝外币收入×（本期实际汇率－上期）＋汇兑损益的差；税费、费用是两期相减。上期没卖过的产品全部算销量。上期没有收过那种外币的，不算汇率影响。'), ('保本', '变动、固定', '变动＝领用、承包费、计件、三项计提、按产量提的折旧、资源税、运费，和类别标「变动」的；其他都是固定。保本销量＝固定成本÷（平均售价－每吨变动成本）。'), ('折成别的币看', '首页选币种', '经营分析、成本和效率、吨成本先照苏姆算，再一个月一个月除以平均汇率；储量投资、暂估、逾期照月底汇率。'),
           ('按产量提折旧', '井巷、采矿权', '每吨提多少＝还没提的金额÷起提时还能采的吨数（资产自己填的，或矿山的可采储量减掉已经采的），乘当月原矿产量，提满为止。'), ('要多算几个月', f'现在能算 {N_YUE} 个月', f'取消隐藏【_矿月】，选最后 {NB} 行整行复制，往下一直粘贴（每贴一次多一个月）；【_品月】选最后 {N_ZH} 行、【_折】选最后 {N_CZ} 行、【_汇率】选最后一行的右边那一段，一样做。或者新的一年换新的一本，用期初接上。')]
    return dict(kpi=kpi, cards=cards, checks=checks, seen=seen, how=how, areas=A, extra=extra(bk), years=range(P_['启用'][2].year - 2, P_['启用'][2].year + 10))


