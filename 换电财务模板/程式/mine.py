"""矿山分析：上面每个矿一行对照，下面选一个矿看 12 个月。站点、员工在【基础资料】写了在哪个矿山，才归得到。"""
from kit_v import *

IND = [('业务量', None, None), ('换电次数', 'ci', CNT), ('来换电的车（台）', 'ca', '0.#;-0.#;"-"'), ('每台车一个月换几次', 'pc', '0.0;-0.0;"-"'), ('卖出电量（度）', 'du', QTY), ('电表度数', 'ds', QTY), ('电损率', 'ls', RATE), ('运量（吨）', 'tn', QTY),
       ('收入', None, None), ('换电收入', 's1', MON), ('包月收入', 's2', MON), ('收入合计', 'sr', MON),
       ('成本', None, None), ('电费', 'el', MON), ('场地租金、分成', 'ld', MON), ('现场人工', 'wg', MON), ('维修、保险、其他', 'ot', MON), ('配件领用', 'uc', MON), ('设备折旧', 'dp', MON), ('成本合计', 'cb', MON),
       ('利润', None, None), ('矿山利润', 'lr', MON), ('利润率', 'rt', RATE),
       ('平均每次、每度、每吨', None, None), ('每次换电收入', 'a1', MON), ('每度电收入', 'a2', '0.000;-0.000;"-"'), ('每度电的电费', 'a3', '0.000;-0.000;"-"'), ('每度电利润', 'a4', '0.000;[Red]-0.000;"-"'), ('每吨收入', 'a5', '0.000;-0.000;"-"'), ('每吨成本', 'a6', '0.000;-0.000;"-"'), ('每吨耗电（度）', 'a7', '0.000;-0.000;"-"'),
       ('设备回本', None, None), ('设备投入（原值）', 'iv', MON), ('启用以来收回来的钱（利润＋折旧）', 'bk', MON), ('收回来几成', 'rb', RATE)]
ADD = ('ci', 'du', 'ds', 'tn', 's1', 's2', 'el', 'ld', 'wg', 'ot', 'uc')                    # 可以直接加的
MONTHS_ = f'({IDX("月末")}-MAX({IDX("年初")},{IDX("启用日")})+1)'                         # 今年到看的那个月，一共几个月


def flows(k, tm):
    """一个矿、一段期间：每个能加的数 → 公式"""
    s = lambda p, c, ex='': f'SUMIFS({p}_{c},{p}_ks,{k},{tm(p)}{ex})'
    return dict(ci=s('换', 'ci'), ca=s('换', 'cf'), du=s('换', 'du'), ds=s('费', 'du'), tn=s('换', 'tn'), s1=s('换', 'je', ',换_cm,31'), s2=s('换', 'je', ',换_cm,32'), el=s('费', 'je', ',费_cm,34'), ld=s('费', 'je', ',费_cm,47'), wg=s('薪', 'zc'), ot=f'{s("费", "je")}-{s("费", "je", ",费_cm,34")}-{s("费", "je", ",费_cm,47")}', uc=s('进', 'uc'))


def mines(bk):
    ws = sheet(bk.wb, '矿山分析', '矿山分析 · 每个矿换了多少电、赚了多少', '站点、员工要在录入本【基础资料】写「在哪个矿山」。车牌填了才数得出几台车，吨数填了才算得出每吨多少钱。', [34] + [14] * 19, '806000')
    lab(ws, 'A3', '期间 →'); choose(ws, 'B3', '本月', PERIOD); lo, cnt, sel, op = aux(ws, 'V', [('期间起', LOW('$B$3')), ('几个矿', f'=SUMPRODUCT(--(矿山表<>""))'), ('选的矿', None), ('以前收回', None)]); mon = f'IF({lo}=看年月,1,{MONTHS_})'; tm = lambda p: IN_(p, lo)
    say(ws, 'C3', f'=IF({cnt}=0,"※ 录入本【基础资料】第十一块还没登记矿山",{SPAN("$B$3")}&"　共 "&{cnt}&" 个矿山")')
    H = ['矿山', '换电次数', '来换电的车\n(每月平均)', '每台车\n一个月几次', '卖出电量\n(度)', '运量\n(吨)', '收入', '电费', '场地租金\n分成', '现场人工', '维修、保险\n其他', '配件领用\n+折旧', '矿山利润', '利润率', '每度电\n收入', '每度电\n电费', '每度电\n利润', '每吨收入', '每吨耗电\n(度)', '电损率']
    for i, h in enumerate(H, 1):
        head(ws, (4, i), h, GOLD)
    ws.row_dimensions[4].height = 32; st = Stamp(ws); a, z = 6, 5 + N_KS; q3 = '0.000;[Red]-0.000;"-"'; div = lambda n, d: f'=IF({d}=0,0,{n}/{d})'
    def ratios(r, bold=False, bg=None):
        for c, f, fm in (('D', div(f'B{r}', f'(C{r}*{mon})'), '0.0;-0.0;"-"'), ('M', f'=ROUND(G{r}-SUM(H{r}:L{r}),2)', MON), ('N', div(f'M{r}', f'G{r}'), RATE), ('O', div(f'G{r}', f'E{r}'), q3), ('P', div(f'H{r}', f'E{r}'), q3), ('Q', div(f'M{r}', f'E{r}'), q3), ('R', div(f'G{r}', f'F{r}'), q3), ('S', div(f'E{r}', f'F{r}'), q3), ('T', f'=IF(OR(W{r}<=0,E{r}<=0),0,(W{r}-E{r})/W{r})', RATE)):
            num(ws, f'{c}{r}', f, fm, bold or c == 'M', bg, CUR if bold else None)
    for k in range(1, N_KS + 1):
        r = 5 + k; nm = f'INDEX(矿山表,{k})'; on = lambda f: f'=IF({nm}="",0,{f})'; f = flows(k, tm); st(r, 1, f'={nm}', 'a', bold=True)
        for c, x, fm in ((2, f['ci'], CNT), (3, f'{f["ca"]}/{mon}', '0.#;-0.#;"-"'), (5, f'ROUND({f["du"]},2)', QTY), (6, f'ROUND({f["tn"]},2)', QTY), (7, f'ROUND({f["s1"]}+{f["s2"]},2)', MON), (8, f'ROUND({f["el"]},2)', MON), (9, f'ROUND({f["ld"]},2)', MON), (10, f'ROUND({f["wg"]},2)', MON), (11, f'ROUND({f["ot"]},2)', MON), (12, f'ROUND({f["uc"]}+IF({lo}=看年月,SUMIF(固_ks,{k},固_j1),SUMIF(固_ks,{k},固_j2)),2)', MON)):
            st(r, c, on(x), 'n' + str(c), fmt=fm, h='right')
        ws[f'W{r}'].value = on(f['ds']); ratios(r)
    lab(ws, 'A5', '合计'); total(ws, 5, 'EFGHIJKL', a, z); num(ws, 'B5', f'=SUM(B{a}:B{z})', CNT, True, SUB, CUR); num(ws, 'C5', f'=SUM(C{a}:C{z})', '0.#;-0.#;"-"', True, SUB, CUR); ws['W5'].value = f'=SUM(W{a}:W{z})'; ratios(5, True, SUB); hide(ws, 'V', 'W')
    red = lambda rng, c: ws.conditional_formatting.add(rng, FormulaRule(formula=[c], font=RED, fill=WARN)); red(f'T{a}:T{z}', f'T{a}>参_损率'); dim(ws, f'B{a}:T{z}', f'$A{a}')
    # 选一个矿
    r0 = z + 2; bar(ws, r0, 'A', 'P', '一个矿一个月一个月看', GOLD); lab(ws, f'A{r0 + 1}', '选矿山 →'); choose(ws, f'B{r0 + 1}', '=INDEX(矿山表,1)', '选矿山'); ws.merge_cells(f'B{r0 + 1}:C{r0 + 1}'); ws[f'C{r0 + 1}'].border = BOX; k = sel; b = f'$B${r0 + 1}'
    ws[sel.replace('$', '')].value = f'=IF({b}="",0,IFERROR(MATCH({b},矿山表,0),0))'; say(ws, f'D{r0 + 1}', f'=IF({k}=0,"← 选一个矿山",{b}&"　"&年度&"年1～"&看月&"月")')
    for i, t in enumerate(['项目', '="本月（"&看月&"月）"', '本年累计', '本年\n占收入'] + [f'{m}月' for m in range(1, 13)], 1):
        head(ws, (r0 + 2, i), t, GOLD)
    ws.row_dimensions[r0 + 2].height = 28; R, r = {}, r0 + 2
    for t, key, fm in IND:
        r += 1; R[key or t] = r
    bf = lambda p: BE(p, '(年零+1)'); f = flows(k, bf); ws[op.replace('$', '')].value = f'=IF({k}=0,0,ROUND({f["s1"]}+{f["s2"]}-{f["el"]}-{f["ld"]}-{f["wg"]}-({f["ot"]})-{f["uc"]},2))'          # 今年以前收回来的（折旧没花钱，不扣）
    cols = [(CL(4 + m), m) for m in range(1, 13)]; e1, e2 = cols[0][0], cols[-1][0]
    for t, key, fm in IND:
        r = R[key or t]
        if key is None:
            for c in range(1, 17):
                put(ws, (r, c), t if c == 1 else None, bold=True, bg=SUB)
            continue
        big = key in ('sr', 'cb', 'lr'); st(r, 1, t, 'i' + str(big), bold=big, indent=0 if big else 1)
        for c, m in [('B', 0), ('C', 13)] + cols:
            g = lambda x, c=c: f'{c}{R[x]}'; on = lambda x, m=m: f'=IF(OR({k}=0,{m}>看月),0,{x})'; sm = f'=ROUND(SUM({e1}{r}:{e2}{r}),2)'; now = f'=INDEX({e1}{r}:{e2}{r},看月)'
            tie = dict(pc=div(g('ci'), g('ca')) if m < 13 else div(g('ci'), f'({g("ca")}*{MONTHS_})'), ls=f'=IF(OR({g("ds")}<=0,{g("du")}<=0),0,({g("ds")}-{g("du")})/{g("ds")})', sr=f'=ROUND({g("s1")}+{g("s2")},2)', cb=f'=ROUND(SUM({c}{R["el"]}:{c}{R["dp"]}),2)', lr=f'=ROUND({g("sr")}-{g("cb")},2)', rt=div(g('lr'), g('sr')), a1=div(g('sr'), g('ci')), a2=div(g('sr'), g('du')), a3=div(g('el'), g('du')), a4=div(g('lr'), g('du')), a5=div(g('sr'), g('tn')), a6=div(g('cb'), g('tn')), a7=div(g('du'), g('tn')), rb=div(g('bk'), g('iv')))
            if key in tie:
                x = tie[key]
            elif m == 0:
                x = now
            elif m == 13:
                x = f'=INDEX({e1}{r}:{e2}{r},看月)' if key in ('iv', 'bk') else f'=SUM({e1}{r}:{e2}{r})/{MONTHS_}' if key == 'ca' else sm
            elif key == 'iv':
                y = f'年度*100+{m}'; x = on(f'ROUND(SUMIFS(固_yv,固_ks,{k},固_bp,">0",固_bp,"<="&({y}))-SUMIFS(固_yv,固_ks,{k},固_zp,">0",固_zp,"<="&({y})),2)')
            elif key == 'bk':
                x = on(f'ROUND({op if m == 1 else CL(3 + m) + str(r)}+{g("lr")}+{g("dp")},2)')
            elif key == 'dp':
                x = on(f'ROUND(SUMIF(固_ks,{k},固_d{m})-SUMIF(固_ks,{k},固_d{m - 1}),2)')
            else:
                y = flows(k, lambda p, m=m: AT(p, m))[key]; x = on(y if key in ('ci', 'ca') else f'ROUND({y},2)')
            num(ws, f'{c}{r}', x, fm, big)
        money = key in ('s1', 's2', 'sr', 'el', 'ld', 'wg', 'ot', 'uc', 'dp', 'cb', 'lr'); num(ws, f'D{r}', f'=IF(C{R["sr"]}=0,0,C{r}/C{R["sr"]})' if money else None, RATE)
    red(f'B{R["ls"]}:P{R["ls"]}', f'AND(ISNUMBER(B{R["ls"]}),B{R["ls"]}>参_损率)'); ws.freeze_panes = 'B5'; bk.mine = (r0, R); last = max(R.values())
    put(ws, f'A{last + 1}', '一个站点的费用录在【费用登记】选那个站点；矿上公用的费用，选这个矿的任意一个站点就行。没选站点的费用、总部人员工资不算进来。', size=9, color='8B5E00', box=False)
    return f'$A$1:$P${last + 1}'
