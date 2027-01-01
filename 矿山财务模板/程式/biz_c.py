"""报表本的底稿：生产、销售的取数，成本计算（_矿月 每个矿每个月一行、_品月 每个产品每个月一行、_产折 按产量提的折旧）。
成本：采矿环节的费用＋三项计提 → 原矿库存（月加权）→ 入选的跟选矿环节的费用一起，按 产出吨×系数 分到各产品 → 产品库存（月加权）→ 销售成本。没产量（没产出）的月份进停产损失。"""
from kit_r import *

T1 = lambda s: chain([(f'{s}="{k}"', str(i)) for i, k in enumerate(KZ[:2], 1)], '3')      # 矿种 → 1 煤 2 钨 3 其他
NB = N_KC + 1                                                        # _矿月 一个月几行：每个矿一行，最后一行是公共的
PLK = [38, 39, 40, 41, 42, 43, 44, 45, 50]
MKS = [CK_, XK_, ZJG, ZX_, YJ_, 31, 32, 33, 34, 35, 36, K_TC] + PLK + [K_PK]      # _矿月 要照矿分的科目
ZJK = sorted(set(YT_GD.values()))                                    # 折旧会算到的科目
raw_ = lambda h: f'INDEX(产品原,{m1(h)})'


def bases(bk):
    ix = lambda L, d: (lambda s, at, r: f'IFERROR(MATCH({s}&"",{{{",".join(Q_ + x + Q_ for x in L)}}},0),{d})')
    return [('矿种码', '矿种', lambda s, at, r: T1(s)), ('矿储', '矿储量', 'n'), ('矿安', '矿安', 'n'), ('矿维', '矿维', 'n'), ('矿垦', '矿垦', 'n'), ('矿比', '矿比', 'n'), ('矿态表', '矿态', 't'), ('产品表', '产品', 't'), ('产品矿', '品矿', lambda s, at, r: T1(s)), ('产品原', '品原', lambda s, at, r: f'IF({s}="是",1,0)'), ('产品系', '品系键', 'n'), ('产品准', '品准', 'n'), ('产品有税', '品税', lambda s, at, r: f'IF({s}&""="",0,1)'), ('产品有额', '品额', lambda s, at, r: f'IF({s}&""="",0,1)'),
            ('期初矿', '期矿键', 'n'), ('期初品', '期品键', 'n'), ('期初吨', '期吨', 'n'), ('期初额', '期额', 'n'), ('期初原', '期品键', lambda s, at, r: f'IF(N({s})=0,0,INDEX(产品原,N({s})))'),
            ('计划键', '计键', 'n')] + [('计划' + k, '计' + k, 'n') for k in '产销收本利'] + [('类别要', '类要', ix(YS, len(YS))), ('类别变', '类变', lambda s, at, r: f'IF({s}="变动",1,0)'), ('货品要', '货要', ix(YS, 5)), ('单位期', '单期', 'n')]


def core(bk, caps):
    n, z, f, t = 'n', 'z', 'f', 't'; I = lambda p, c: lambda j: f'INDEX({p}_{c},{j})'; bk.ox |= {'产', '售'}; pair = lambda v, h: f'{v["ox"]}*100+IF({raw_(v[h])}=1,0,{v[h]})'; mn = lambda p: lambda j: f'INDEX(对象表,{m1(f"INDEX({p}_ox,{j})")})'; pn = lambda p: lambda j: f'INDEX(产品表,{m1(f"INDEX({p}_hp,{j})")})'
    mirror(bk, '取_生产', '产', SC, caps[SC], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('ox', '矿山序', z, 'ox'), ('dx', '承包队', z, 'dx'), ('bz', '班组', t, '班组'), ('jj', '计价', t, '计价')] + [(a, b, z, b) for a, b in (('yk', '原矿'), ('pw', '品位'), ('jm', '掘进'), ('bl', '剥离'), ('rx', '入选'))] + [(f'{a}{i}', b, z, f'{c}{i}') for i in '123' for a, b, c in (('h', '产品', 'h'), ('q', '吨', 'q'), ('d', '度', '度'))] + [('wt', '权重', z, 'wt'), ('hp', '盘点产品', z, 'hp'), ('pt', '盘点吨', z, '盘吨'), ('yj', '承包费原币', z, 'cj'), ('fe', '承包费', z, '费'),
        ('gy', '原矿吨×品位', f, lambda v, r: f'{v["yk"]}*{v["pw"]}'), ('gr', '入选吨×品位', f, lambda v, r: f'IF({v["pw"]}>0,{v["rx"]}*{v["pw"]},0)'), ('gs', '入选（有品位的）', f, lambda v, r: f'IF({v["pw"]}>0,{v["rx"]},0)'), ('gc', '产品吨×品位', f, lambda v, r: f'IF({v["pw"]}>0,' + '+'.join(f'{v["q" + i]}*{v["d" + i]}' for i in '123') + ',0)'), ('jf', '掘进承包费', f, lambda v, r: f'IF({v["jj"]}="{CBJ[1]}",{v["fe"]},0)'), ('jn', '掘进米(按米计价)', f, lambda v, r: f'IF({v["jf"]}=0,0,{v["jm"]})'), ('bf', '剥离承包费', f, lambda v, r: f'IF({v["jj"]}="{CBJ[2]}",{v["fe"]},0)'), ('bn', '剥离方(按方计价)', f, lambda v, r: f'IF({v["bf"]}=0,0,{v["bl"]})'), ('gk', '原矿吨(有品位)', f, lambda v, r: f'IF({v["pw"]}>0,{v["yk"]},0)')] + [
        (f'c{i}', f'矿×产品{i}', f, lambda v, r, i=i: f'IF({v["q" + i]}=0,0,{v["ox"]}*100+{v["h" + i]})') for i in '123'] + [('cp', '矿×盘点产品', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["hp"]}=0,{v["pt"]}=0),0,{pair(v, "hp")})'), ('ak', '往来键', f, lambda v, r: f'IF({v["yj"]}=0,0,{PKEY(2, v["dx"])})'), col_dz('ak')])
    bk.gl += [('产', CK_, 'fe', 1, {CK_}), ('产', AP, 'fe', -1, {AP})]; bk.pty[2].append(('产', 'ak', 'fe', 1, '增', 'yj')); bk.inv[2].append(('产', 'fe', 'dx')); bk.dz.append(dict(p='产', up='yj', zu='fe', zy=lambda j: f'"承包费 "&{mn("产")(j)}&" "&INDEX(产_bz,{j})'))
    # 销售：发货那天的暂估（售）、最终结算那天的差额（结：同一张取数表，换几栏）
    L = mirror(bk, '取_销售', '售', XS, caps[XS], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('dx', '客户序', z, 'dx'), ('ox', '矿山序', z, 'ox'), ('hp', '产品序', z, 'hp'), ('ht', '合同', t, '合同'), ('jt', '计价', t, '计价'), ('sl', '发货吨', z, '发吨'), ('js', '算吨', z, '算吨'), ('yj', '暂估原币', z, '暂估'), ('je', '暂估', z, 'zs'), ('cy', '币种', z, 'cy'), ('y2', '结算年月', z, 'y2'), ('fd', '结算日', z, 'fd'), ('dj', '差额原币', z, 'dj'), ('ds', '差额', z, 'ds'), ('d2', '车队', z, 'd2'), ('fy', '运费原币', z, '运费'), ('yf', '运费', z, 'yf'), ('s1', '资源税', z, 'sl'), ('s2', '资源税差', z, 's2'),
        ('rk', '收入码', f, lambda v, r: f'IF({v["ym"]}=0,0,30+INDEX(矿种码,{m1(v["ox"])}))'), ('ak', '往来键', f, lambda v, r: f'IF({v["ym"]}=0,0,{PKEY(1, v["dx"])})'), ('a2', '车队往来键', f, lambda v, r: f'IF({v["fy"]}=0,0,{PKEY(2, v["d2"])})'), ('b2', '结算往来键', f, lambda v, r: f'IF({v["y2"]}=0,0,{PKEY(1, v["dx"])})'), ('cp', '矿×产品', f, lambda v, r: f'IF({v["ym"]}=0,0,{pair(v, "hp")})'),
        ('zg', '还是暂估', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["rq"]}>月末,{v["jt"]}="",{v["jt"]}="{JJ[0]}"),0,IF(OR({v["y2"]}=0,{v["fd"]}>月末),1,0))'), col_dz('ak'), col_dz('a2', k='z2'), ('z3', '对账(结算)', f, lambda v, r: f'IF(OR({v["y2"]}=0,{v["ak"]}<>对_键),0,IF(AND(对_键>0,{v["fd"]}>=对_起,{v["fd"]}<=对_止),{v["fd"]}*10^5+{RW},0))'), col_pz('je')])
    al = dict(ym='y2', rq='fd', je='ds', yj='dj', ak='b2', s1='s2', ox='ox', dx='dx', hp='hp', rk='rk', cy='cy', cp='cp', dz='z3'); T = bk.tab['售']; bk.tab['结'] = dict(ws=T['ws'], L={k: L[c] for k, c in al.items()}, cap=T['cap'])
    for k, c in al.items():
        bk.name(f'结_{k}', bk.wb.defined_names[f'售_{c}'].attr_text)
    for p in ('售', '结'):
        bk.gl += [(p, 'rk', 'je', -1, {31, 32, 33}), (p, AR, 'je', 1, {AR}), (p, C_TAX, 's1', 1, {C_TAX}), (p, TX, 's1', -1, {TX})]; bk.pty[1].append((p, 'ak', 'je', 1, '增', 'yj')); bk.inv[1].append((p, 'je', 'dx'))
    bk.gl += [('售', C_SELL, 'yf', 1, {C_SELL}), ('售', AP, 'yf', -1, {AP})]; bk.pty[2].append(('售', 'a2', 'yf', 1, '增', 'fy')); bk.inv[2].append(('售', 'yf', 'd2')); bk.days = ['结_rq']; bk.vars = VARS
    zy = lambda a: lambda j: f'"{a}"&INDEX(产品表,{m1(f"INDEX(售_hp,{j})")})&" "&INDEX(售_ht,{j})'
    bk.dz += [dict(p='售', up='yj', zu='je', zy=zy(''), dh=I('售', 'ht'), sl=I('售', 'js'), dj=lambda j: f'IF(INDEX(售_js,{j})=0,0,INDEX(售_yj,{j})/INDEX(售_js,{j}))'), dict(p='结', k='结_dz', up='yj', zu='je', zy=zy('最终结算差额 ')), dict(p='售', k='售_z2', up='fy', zu='yf', zy=zy('运费 '))]


def flat(bk, name, note, keys):
    """一张「一行＝一个组合×一个月」的计算表；公式名称跟着用到的行数走，照最后一个月整块往下复制就多一个月"""
    ws = bk.hidden(name, note); L = {k: CL(i) for i, (k, _) in enumerate(keys, 1)}; ws['C1'].value, ws['D1'].value = '几行', '=COUNT($A$5:$A$30000)'
    for k, h in keys:
        head(ws, f'{L[k]}4', h); bk.name(f'{name[1]}_{k}', f'{name}!${L[k]}$5:INDEX({name}!${L[k]}$5:${L[k]}$30000,MAX(1,{name}!$D$1))')
    return ws, L


def _put(ws, L, r, step, F):
    """F: {栏: 公式文字（v 同一行、u 上一个月同一行、w 上一行）}"""
    for k, x in F.items():
        ws[f'{L[k]}{r}'].value = x if isinstance(x, (int, float)) else '=' + x


VARS = [('看矿', 'IF(OR(首页!$J$4="",首页!$J$4="全部矿山"),0,IFERROR(MATCH(首页!$J$4,对象表,0),0))'), ('看币', 'IF(OR(首页!$J$5="",首页!$J$5=参_本位币),0,IFERROR(MATCH(首页!$J$5,币名表,0),0))'), ('矿甲', 'IF(看矿=0,1,看矿)'), ('矿乙', f'IF(看矿=0,{NB},看矿)'), ('矿叫', 'IF(看矿=0,"全部矿山",INDEX(对象表,矿甲))'), ('币叫', 'IF(看币=0,参_本位币,INDEX(币名表,MAX(1,看币)))'), ('折末', 'IF(看币=0,1,INDEX(汇_底,MAX(1,看币),13+看月))'),
        ('矿有', 'IF(AND(看序>=1,看序<=月数),1,0)'), ('矿行', f'(MAX(1,MIN(看序,月数))-1)*{NB}')]      # 矿行＋第几个矿＝看的那个月在 _矿月 第几行


YMS = lambda ms: f'(INT((启序+{ms}-1)/12)*100+MOD(启序+{ms}-1,12)+1)'


def grid(bk):
    K4 = lambda v, k: f'{v["ym"]}<={OPEN}' + f',{k}=0'
    # ---- 每个来源加两种键：第几个月×矿、第几个月×矿×科目
    def mk(p):
        return bk.key(p, '矿键', '第几个月×矿', lambda v, r: f'IF({v["ym"]}<={OPEN},0,{MSQ(v["ym"])}*100+{v["ox"]})')
    def ck(p, k):
        return bk.key(p, k + '矿', '第几个月×矿×科目', lambda v, r: f'IF(OR({v["ym"]}<={OPEN},{v[k]}=0),0,{MSQ(v["ym"])}*10^4+{"0" if k == "hk" and p == "资" else v["ox"]}*100+{v[k]})')
    src = {k: [] for k in MKS}
    for p, k, am, s, codes in bk.gl:
        for q in codes & set(MKS):
            src[q].append(('+' if s > 0 else '-') + (f'SUMIF({mk(p)},{{0}},{p}_{am})' if isinstance(k, int) else f'SUMIF({ck(p, k)},{{0}}*100+{q},{p}_{am})'))
    for i in '123':
        bk.key('产', f'k{i}', '第几个月×矿×产品', lambda v, r, i=i: f'IF({v["c" + i]}=0,0,{MSQ(v["ym"])}*10^4+{v["c" + i]})')
    bk.key('产', 'kp', '第几个月×矿×盘点产品', lambda v, r: f'IF({v["cp"]}=0,0,{MSQ(v["ym"])}*10^4+{v["cp"]})'); [bk.key(p, 'kx', '第几个月×矿×产品', lambda v, r: f'IF({v["ym"]}=0,0,{MSQ(v["ym"])}*10^4+{v["cp"]})') for p in ('售', '结')]
    # ---- 出现过的 矿×产品
    ws = bk.hidden('_组合', '矿山×产品：出现过的排成一份名单（_品月 照它算）'); nq = N_KC * N_CP
    for i, h in enumerate(['矿', '产品', '出现过', '第几个', '', '名单', '矿', '产品'], 1):
        head(ws, (4, i), h)
    for i in range(nq):
        r = 5 + i; a, b = i // N_CP + 1, i % N_CP + 1; ws[f'A{r}'].value, ws[f'B{r}'].value = a, b; k = f'($A{r}*100+$B{r})'
        ws[f'C{r}'].value = f'=IF(OR(INDEX(对象表,$A{r})="",INDEX(产品表,$B{r})="",INDEX(产品原,$B{r})=1),0,IF(' + '+'.join(f'ISNUMBER(MATCH({k},{x},0))' for x in ('产_c1', '产_c2', '产_c3', '产_cp', '售_cp')) + f'+COUNTIFS(期初矿,$A{r},期初品,$B{r})>0,1,0))'; ws[f'D{r}'].value = f'=N($D{r - 1})+$C{r}'
    ws['F1'].value, ws['G1'].value = '一共几个', f'=$D${4 + nq}'; bk.name('组合数', '_组合!$G$1')
    for i in range(N_ZH):
        r = 5 + i; ws[f'F{r}'].value = i + 1; ws[f'G{r}'].value = f'=IF($F{r}>$G$1,0,INDEX($A$5:$A${4 + nq},MATCH($F{r},$D$5:$D${4 + nq},0)))'; ws[f'H{r}'].value = f'=IF($F{r}>$G$1,0,INDEX($B$5:$B${4 + nq},MATCH($F{r},$D$5:$D${4 + nq},0)))'
    # ---- 按产量提的折旧
    ks = [('ms', '第几个月'), ('ym', '年月'), ('n', '第几件'), ('j', '取_固资第几行'), ('ox', '矿'), ('ut', '用途码'), ('qs', '从第几个月后起'), ('zs', '处置第几个月'), ('jz', '还能提多少'), ('c0', '起提时累计产量'), ('rm', '还能采几吨'), ('累', '累计提了'), ('本', '这个月提'), ('mk', '第几个月×矿×科目')]
    ws, L = flat(bk, '_折', '按产量提的折旧、摊销：每件每个月一行。每吨＝（原值扣残值、扣启用前已提）÷起提时还能采的吨数', ks)
    for m in range(N_YUE):
        for i in range(N_CZ):
            r = 5 + m * N_CZ + i; u = r - N_CZ; v = {k: f'${c}{r}' for k, c in L.items()}; up = {k: f'${c}{u}' for k, c in L.items()}; G = lambda k: f'INDEX(固_{k},{m1(v["j"])})'; off = f'{v["j"]}=0'
            F = {k: (up[k] if m else x) for k, x in dict(n=i + 1, j=f'IFERROR(MATCH({v["n"]},固_cs,0),0)', ox=f'IF({off},0,{G("ox")})', ut=f'IF({off},0,{G("ut")})', qs=f'IF({off},0,{G("qi")}-启序)', zs=f'IF({off},0,IF({G("zd")}=0,10^6,{IDX(G("zd"))}-启序))', jz=f'IF({off},0,{G("ke")}-{G("yt")})',
                 c0=f'IF(OR({off},{v["qs"]}<1),0,INDEX(矿_lq,(MIN(月数,{v["qs"]})-1)*{NB}+{m1(v["ox"])}))', rm=f'IF({off},0,IF({G("cl")}>0,{G("cl")},INDEX(矿储,{m1(v["ox"])})-{v["c0"]}))').items()}
            F.update(ms=f'{up["ms"]}+1' if m else 1, ym=YMS(v['ms'])); F['累'] = f'IF(OR({off},{v["ms"]}<={v["qs"]},{v["rm"]}<=0),0,IF({v["ms"]}>{v["zs"]},{up["累"] if m else 0},MIN({v["jz"]},ROUND({v["jz"]}*(INDEX(矿_lq,({v["ms"]}-1)*{NB}+{m1(v["ox"])})-{v["c0"]})/IF({v["rm"]}<=0,1,{v["rm"]}),2))))'
            F['本'] = f'ROUND({v["累"]}-{up["累"] if m else 0},2)'; F['mk'] = f'IF({v["本"]}=0,0,{v["ms"]}*10^4+{v["ox"]}*100+{v["ut"]})'; _put(ws, L, r, 0, F)
    # ---- 每个矿每个月
    ks = [('ms', '第几个月'), ('ym', '年月'), ('ox', '矿'), ('on', '有这个矿'), ('us', '要加总'), ('mk', '键'), ('lx', '矿种'), ('yk', '原矿产量'), ('lq', '累计产量'), ('rx', '入选'), ('jm', '掘进'), ('bl', '剥离'), ('gy', '原矿吨×品位'), ('gk', '原矿吨（有品位）'), ('gr', '入选吨×品位'), ('gs', '入选（有品位）'), ('gc', '产品吨×品位'), ('cl', '产品吨'), ('wt', '权重'), ('xs', '卖原矿吨'), ('xr', '卖原矿收入'), ('xj', '卖原矿结算吨'), ('xm', '卖原矿收入折第一种外币'), ('pd', '盘原矿吨'), ('dv', '按产量提的折旧')] + \
        [(f'z{k}', f'{CODES[k]}发生') for k in MKS] + [(f'd{k}', f'折旧算{CODES[k]}') for k in ZJK] + [('a1', '安全费'), ('a2', '维简费'), ('a3', '复垦费'), ('ay', '安全＋维简'), ('cm', '采矿成本'), ('cp', '选矿成本'), ('q0', '月初原矿吨'), ('v0', '月初原矿额'), ('ci', '进原矿库存'), ('p', '原矿单价'), ('tx', '卖原矿(算)'), ('tr', '入选(算)'), ('tp', '盘点(算)'), ('q1', '月底原矿吨'), ('wc', '尾差'), ('vx', '卖原矿成本'), ('vr', '入选原矿成本'), ('vp', '盘点金额'), ('v1', '月底原矿额'), ('pl', '分给产品的'), ('tc', '停产损失'), ('kc', '成本码'),
         ('xq', '卖产品吨'), ('kx', '产品销售成本'), ('kp', '产品盘点金额'), ('sr', '收入'), ('cb', '销售成本'), ('ts', '停产损失合计'), ('pk', '盘亏'), ('fb', '分摊基数'), ('fs', '基数累计')] + [(f'f{k}', CODES[k]) for k in PLK[:4]] + [(f't{k}', f'分来的{CODES[k]}') for k in PLK[:4]] + [('qt', '其他收支'), ('wq', '完全成本'), ('lr', '利润')]
    ws, L = flat(bk, '_矿月', f'每个矿每个月一行（{N_KC} 个矿＋一行公共的），跟首页选哪个月没关系。要多算几个月：选最后 {NB} 行往下复制', ks); bk.name('月数', '_矿月!$F$1'); ws['E1'].value = '几个月'; ws['F1'].value = f'=INT(MIN($D$1/{NB},_品月!$D$1/{N_ZH},_折!$D$1/{N_CZ},COUNT(_汇率!${CL(34)}$5:${CL(34)}$3000)))'
    qk = lambda v, k: f'SUMIFS(固_yz,固_qk,{v["ox"]}*100+{k},固_s1,"<="&{v["ms"]},固_s2,">="&{v["ms"]})+SUMIFS(固_wz,固_qk,{v["ox"]}*100+{k},固_wm,{v["ms"]})+SUMIF(折_mk,{v["mk"]}*100+{k},折_本)'
    for m in range(N_YUE):
        for i in range(NB):
            r = 5 + m * NB + i; u = r - NB; v = {k: f'${c}{r}' for k, c in L.items()}; up = {k: (f'${c}{u}' if m else '0') for k, c in L.items()}; a, z = 5 + m * NB, 5 + m * NB + N_KC - 1; us = lambda f: f'IF({v["us"]}=0,0,{f})'; rd = lambda f: us(f'ROUND({f},2)'); s_ = lambda c: us(f'SUMIF(产_矿键,{v["mk"]},产_{c})'); mo = lambda f, z='0': f'IF({v["ox"]}=0,{z},{f})'
            F = dict(ms=f'{up["ms"]}+1' if m else 1, ym=YMS(v['ms']), ox=up['ox'] if m else (i + 1) % NB if i < N_KC else 0, on=f'IF({v["ox"]}=0,1,IF(INDEX(对象表,{m1(v["ox"])})="",0,1))', us=f'IF(AND({v["on"]}=1,{v["ms"]}<=末序),1,0)', mk=f'{v["ms"]}*100+{v["ox"]}', lx=mo(f'INDEX(矿种码,{m1(v["ox"])})'))
            for k in ('yk', 'rx', 'jm', 'bl', 'gy', 'gk', 'gr', 'gs', 'gc', 'wt'):
                F[k] = f'ROUND({s_(k)},6)'
            F['cl'] = us('ROUND(' + '+'.join(f'SUMIF(产_矿键,{v["mk"]},产_q{j})' for j in '123') + ',4)'); F['lq'] = f'{up["lq"]}+{v["yk"]}'; F['xs'] = us(f'ROUND(SUMIF(售_kx,{v["mk"]}*100,售_sl),4)'); F['pd'] = us(f'ROUND(SUMIF(产_kp,{v["mk"]}*100,产_pt),4)'); F['xr'] = us(f'ROUND(SUMIF(售_kx,{v["mk"]}*100,售_je)+SUMIF(结_kx,{v["mk"]}*100,结_je),2)'); F['xj'] = us(f'ROUND(SUMIF(售_kx,{v["mk"]}*100,售_js),4)'); F['xm'] = f'IF({v["xr"]}=0,0,IF(INDEX(汇_均,{v["ms"]},1)=0,0,{v["xr"]}/INDEX(汇_均,{v["ms"]},1)))'; F['dv'] = f'ROUND(SUMIF(折_mk,{v["mk"]}*100+{CK_},折_本)+SUMIF(折_mk,{v["mk"]}*100+{XK_},折_本),2)'
            F.update({f'z{k}': rd(''.join(x.format(v['mk']) for x in src[k]).lstrip('+') or '0') for k in MKS}); F[f'z{C_LOSS}'] = f'IF({v["on"]}=0,0,ROUND(' + (F[f'z{C_LOSS}'][len(f'IF({v["us"]}=0,0,ROUND('):-4] or '0') + f'+SUMIFS(固_yv,固_ox,{v["ox"]},固_zp,{v["ym"]})-SUMIFS(固_zc,固_ox,{v["ox"]},固_zp,{v["ym"]}),2))'; F.update({f'd{k}': f'IF({v["on"]}=0,0,ROUND({qk(v, k)},2))' for k in ZJK})
            F.update({x: mo(f'ROUND({v["yk"]}*INDEX({n},{m1(v["ox"])}),2)') for x, n in (('a1', '矿安'), ('a2', '矿维'), ('a3', '矿垦'))}); F['ay'] = f'{v["a1"]}+{v["a2"]}'
            F['cm'] = f'ROUND({v[f"z{CK_}"]}+{v[f"d{CK_}"]}+{v["ay"]}+{v["a3"]},2)'; F['cp'] = f'ROUND({v[f"z{XK_}"]}+{v[f"d{XK_}"]},2)'
            F['q0'] = up['q1'] if m else mo(f'SUMIFS(期初吨,期初矿,{v["ox"]},期初原,1)'); F['v0'] = up['v1'] if m else mo(f'ROUND(SUMIFS(期初额,期初矿,{v["ox"]},期初原,1),2)'); F['ci'] = f'IF({v["yk"]}>0,{v["cm"]},0)'
            F['p'] = f'IF(AND({v["q0"]}+{v["yk"]}>0,{v["v0"]}+{v["ci"]}>0),({v["v0"]}+{v["ci"]})/({v["q0"]}+{v["yk"]}),{up["p"]})'; F['tx'], F['tr'], F['tp'] = (f'ROUND({v[k]}*{v["p"]},2)' for k in ('xs', 'rx', 'pd')); F['q1'] = f'ROUND({v["q0"]}+{v["yk"]}-{v["rx"]}-{v["xs"]}+{v["pd"]},4)'
            F['wc'] = f'IF({v["q1"]}=0,ROUND({v["v0"]}+{v["ci"]}-{v["tx"]}-{v["tr"]}+{v["tp"]},2),0)'; F['vx'] = f'ROUND({v["tx"]}+IF({v["xs"]}<>0,{v["wc"]},0),2)'; F['vr'] = f'ROUND({v["tr"]}+IF(AND({v["xs"]}=0,{v["rx"]}<>0),{v["wc"]},0),2)'; F['vp'] = f'ROUND({v["tp"]}-IF(AND({v["xs"]}=0,{v["rx"]}=0),{v["wc"]},0),2)'
            F['v1'] = f'ROUND({v["v0"]}+{v["ci"]}-{v["vx"]}-{v["vr"]}+{v["vp"]},2)'; F['pl'] = f'IF({v["wt"]}>0,ROUND({v["vr"]}+{v["cp"]},2),0)'; F['tc'] = f'ROUND({v["cm"]}-{v["ci"]}+{v["vr"]}+{v["cp"]}-{v["pl"]},2)'; F['kc'] = mo(f'33+{v["lx"]}')
            F['xq'], F['kx'], F['kp'] = (f'SUMIF(品_mk,{v["mk"]},品_{x})' for x in ('xs', 'vx', 'vp')); F['sr'] = f'-({v["z31"]}+{v["z32"]}+{v["z33"]})'; F['cb'] = f'ROUND({v["vx"]}+{v["kx"]}+{v["z34"]}+{v["z35"]}+{v["z36"]},2)'; F['ts'] = f'ROUND({v["tc"]}+{v[f"z{K_TC}"]},2)'; F['pk'] = f'ROUND({v[f"z{K_PK}"]}-{v["vp"]}-{v["kp"]},2)'
            F['fb'] = mo(f'IF({v["on"]}=0,0,IF(参_分摊="{FENS[0]}",MAX(0,{v["sr"]}),IF(参_分摊="{FENS[1]}",{v["yk"]},IF(参_分摊="{FENS[2]}",MAX(0,INDEX(矿比,{m1(v["ox"])})),0))))'); F['fs'] = mo(v['fb'] + (f'+${L["fs"]}{r - 1}' if i else '')) if i < N_KC else 0
            for k in PLK[:4]:
                F[f'f{k}'] = f'ROUND({v[f"z{k}"]}' + (f'+{v[f"d{k}"]}' if k in ZJK else '') + ',2)'; pub, tot = f'${L[f"f{k}"]}{z + 1}', f'${L["fs"]}{z}'
                F[f't{k}'] = f'-SUM(${L[f"t{k}"]}{a}:${L[f"t{k}"]}{z})' if i == N_KC else f'IF({tot}<=0,0,ROUND({pub}*{v["fs"]}/{tot},2)-' + (f'ROUND({pub}*${L["fs"]}{r - 1}/{tot},2))' if i else '0)')
            F['qt'] = '-(' + '+'.join(v[f'z{k}'] for k in PLK[4:]) + ')'; F['wq'] = f'ROUND({v["cb"]}+{v["ts"]}+{v["pk"]}+' + '+'.join(v[f'{x}{k}'] for k in PLK[:4] for x in 'ft') + ',2)'; F['lr'] = f'ROUND({v["sr"]}-{v["wq"]}+{v["qt"]},2)'; _put(ws, L, r, NB, F)
    # ---- 每个产品每个月
    ks = [('ms', '第几个月'), ('ym', '年月'), ('n', '第几个'), ('ox', '矿'), ('cp', '产品'), ('mk', '月×矿'), ('k4', '月×矿×产品'), ('us', '要加总'), ('j', '_矿月第几行'), ('q', '产出吨'), ('w', '权重'), ('cw', '权重累计'), ('ci', '分到的成本'), ('q0', '月初吨'), ('v0', '月初额'), ('p', '单价'), ('xs', '卖出吨'), ('pd', '盘点吨'), ('tx', '卖出(算)'), ('tp', '盘点(算)'), ('q1', '月底吨'), ('wc', '尾差'), ('vx', '销售成本'), ('vp', '盘点金额'), ('v1', '月底额'), ('kc', '成本码'), ('sr', '收入'), ('js', '结算吨'), ('sm', '收入折第一种外币')]
    ws, L = flat(bk, '_品月', f'每个矿的每种产品每个月一行（最多 {N_ZH} 种搭配）。要多算几个月：选最后 {N_ZH} 行往下复制', ks)
    for m in range(N_YUE):
        for i in range(N_ZH):
            r = 5 + m * N_ZH + i; u = r - N_ZH; v = {k: f'${c}{r}' for k, c in L.items()}; up = {k: (f'${c}{u}' if m else '0') for k, c in L.items()}; us = lambda f: f'IF({v["us"]}=0,0,{f})'; M = lambda k: f'INDEX(矿_{k},{v["j"]})'
            F = dict(ms=f'{up["ms"]}+1' if m else 1, ym=YMS(v['ms']), n=up['n'] if m else i + 1, ox=up['ox'] if m else f'_组合!$G{r}', cp=up['cp'] if m else f'_组合!$H{r}', mk=f'IF({v["ox"]}=0,0,{v["ms"]}*100+{v["ox"]})', k4=f'IF({v["ox"]}=0,0,{v["mk"]}*100+{v["cp"]})', us=f'IF(AND({v["ox"]}>0,{v["ms"]}<=末序),1,0)', j=f'({v["ms"]}-1)*{NB}+{m1(v["ox"])}')
            F['q'] = us('ROUND(' + '+'.join(f'SUMIF(产_k{j},{v["k4"]},产_q{j})' for j in '123') + ',4)'); F['w'] = us(f'{v["q"]}*INDEX(产品系,{m1(v["cp"])})'); F['cw'] = f'{v["w"]}+IF({v["ox"]}=$' + f'{L["ox"]}{r - 1},${L["cw"]}{r - 1},0)' if i else v['w']; W, P = M('wt'), M('pl')
            F['ci'] = f'IF({v["w"]}=0,0,ROUND({P}*{v["cw"]}/{W},2)-ROUND({P}*({v["cw"]}-{v["w"]})/{W},2))'; F['q0'] = up['q1'] if m else us(f'SUMIFS(期初吨,期初矿,{v["ox"]},期初品,{v["cp"]})'); F['v0'] = up['v1'] if m else us(f'ROUND(SUMIFS(期初额,期初矿,{v["ox"]},期初品,{v["cp"]}),2)')
            F['p'] = f'IF(AND({v["q0"]}+{v["q"]}>0,{v["v0"]}+{v["ci"]}>0),({v["v0"]}+{v["ci"]})/({v["q0"]}+{v["q"]}),{up["p"]})'; F['xs'] = us(f'ROUND(SUMIF(售_kx,{v["k4"]},售_sl),4)'); F['js'] = us(f'ROUND(SUMIF(售_kx,{v["k4"]},售_js),4)'); F['pd'] = us(f'ROUND(SUMIF(产_kp,{v["k4"]},产_pt),4)'); F['sr'] = us(f'ROUND(SUMIF(售_kx,{v["k4"]},售_je)+SUMIF(结_kx,{v["k4"]},结_je),2)')
            F['tx'], F['tp'] = (f'ROUND({v[k]}*{v["p"]},2)' for k in ('xs', 'pd')); F['q1'] = f'ROUND({v["q0"]}+{v["q"]}-{v["xs"]}+{v["pd"]},4)'; F['wc'] = f'IF({v["q1"]}=0,ROUND({v["v0"]}+{v["ci"]}-{v["tx"]}+{v["tp"]},2),0)'; F['vx'] = f'ROUND({v["tx"]}+IF({v["xs"]}<>0,{v["wc"]},0),2)'; F['vp'] = f'ROUND({v["tp"]}-IF({v["xs"]}=0,{v["wc"]},0),2)'; F['v1'] = f'ROUND({v["v0"]}+{v["ci"]}-{v["vx"]}+{v["vp"]},2)'; F['sm'] = f'IF({v["sr"]}=0,0,IF(INDEX(汇_均,{v["ms"]},1)=0,0,{v["sr"]}/INDEX(汇_均,{v["ms"]},1)))'; F['kc'] = f'IF({v["ox"]}=0,0,33+INDEX(矿种码,{m1(v["ox"])}))'; _put(ws, L, r, N_ZH, F)
    # ---- 总账来源
    bk.gl += [('矿', CK_, 'ay', 1, {CK_}), ('矿', ZX_, 'ay', -1, {ZX_}), ('矿', CK_, 'a3', 1, {CK_}), ('矿', YJ_, 'a3', -1, {YJ_}), ('矿', CK_, 'cm', -1, {CK_}), ('矿', XK_, 'cp', -1, {XK_}), ('矿', KS_, 'ci', 1, {KS_}), ('矿', KS_, 'vr', -1, {KS_}), ('矿', KS_, 'pl', 1, {KS_}), ('矿', K_TC, 'tc', 1, {K_TC}),
              ('矿', KS_, 'vx', -1, {KS_}), ('矿', 'kc', 'vx', 1, {34, 35, 36}), ('矿', KS_, 'vp', 1, {KS_}), ('矿', K_PK, 'vp', -1, {K_PK}), ('品', KS_, 'vx', -1, {KS_}), ('品', 'kc', 'vx', 1, {34, 35, 36}), ('品', KS_, 'vp', 1, {KS_}), ('品', K_PK, 'vp', -1, {K_PK})]; bk.flip |= {('矿', 'vp'), ('品', 'vp')}; sums(bk)


def sums(bk):
    """每月汇总的凭证：销售、运费、资源税、承包费、计提在工资折旧前面，成本结转在后面"""
    Y = lambda p, c: f'SUMIFS({p}_{c},{p}_ym,看年月)'; rk = {31, 32, 33}; M = range(1, N_KC + 1); nm = lambda i: f'INDEX(对象表,{i})'; q = lambda c, i: f'矿有*INDEX(矿_{c},矿行+{i})'; each = lambda k, f, sg, t='': [('式', k if isinstance(k, int) else k(i), nm(i) + (f'&"{t}"' if t else ''), f(i), sg) for i in M]; kc = lambda i: f'MAX(34,INDEX(矿_kc,矿行+{i}))'
    up = '+'.join(f'SUMIFS({p}_vp,{p}_ym,看年月,{p}_vp,">0")' for p in '矿品'); dn = '-(' + '+'.join(f'SUMIFS({p}_vp,{p}_ym,看年月,{p}_vp,"<0")' for p in '矿品') + ')'; ok = lambda i, c: f'IF(INDEX(矿_wt,矿行+{i})>0,{q(c, i)},0)'; no = lambda i, c: f'IF(INDEX(矿_wt,矿行+{i})>0,0,{q(c, i)})'
    bk.sums += [('确认本月销售收入（发货，含暂估）', [('单位', '售', 'ak', 'je', 1, 1), ('码', '售', 'rk', 'je', -1, rk)]), ('最终结算跟暂估的差额', [('单位', '结', 'ak', 'je', 1, 1), ('码', '结', 'rk', 'je', -1, rk)]), ('销售运费', [('式', C_SELL, '""', Y('售', 'yf'), 1), ('单位', '售', 'a2', 'yf', -1, 2)]),
                ('计提资源税', [('式', C_TAX, '"资源税"', Y('售', 's1') + '+' + Y('结', 's1'), 1), ('式', TX, '"资源税"', Y('售', 's1') + '+' + Y('结', 's1'), -1)]), ('本月采掘承包费', each(CK_, lambda i: f'SUMIFS(产_fe,产_ym,看年月,产_ox,{i})', 1) + [('单位', '产', 'ak', 'fe', -1, 2)]),
                ('计提安全费、维简费、复垦费', each(CK_, lambda i: q('ay', i) + f'+矿有*INDEX(矿_a3,矿行+{i})', 1) + each(ZX_, lambda i: q('ay', i), -1) + each(YJ_, lambda i: q('a3', i), -1))]
    bk.sums2 = [('采矿成本转入原矿库存', each(KS_, lambda i: q('ci', i), 1) + each(CK_, lambda i: q('ci', i), -1)), ('选矿：领用原矿，产品入库', each(KS_, lambda i: q('pl', i), 1) + each(KS_, lambda i: ok(i, 'vr'), -1, ' 原矿') + each(XK_, lambda i: ok(i, 'cp'), -1)),
                ('没有产量的月份，成本转停产损失', each(K_TC, lambda i: q('tc', i), 1) + each(CK_, lambda i: f'{q("cm", i)}-{q("ci", i)}', -1) + each(KS_, lambda i: no(i, 'vr'), -1) + each(XK_, lambda i: no(i, 'cp'), -1)), ('结转本月销售成本', each(kc, lambda i: f'{q("vx", i)}+{q("kx", i)}', 1) + each(KS_, lambda i: f'{q("vx", i)}+{q("kx", i)}', -1)),
                ('矿产品盘点', [('式', KS_, '"盘盈"', up, 1), ('式', K_PK, '""', dn, 1), ('式', K_PK, '""', up, -1), ('式', KS_, '"盘亏"', dn, -1)])]
