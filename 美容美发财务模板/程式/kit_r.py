"""报表本的底稿（各套模板同一份，都隐藏）。
取_…：逐格引用录入本，报表不直接连录入本做汇总。_库存：移动加权平均。_往来：每个单位的应收应付。
_账：每一行资料都拆成「公司×100＋科目码、金额」几笔（借正贷负，加起来是 0），按 期初／以前年度／这一年 12 个月 汇总；
利润表、资产负债表都从这里拼，所以两张表一定对得上。_内部：公司之间的往来（谁欠谁）。
年月：期初的行写 190001，没资料、早于启用日期的行写 0（金额也变 0）。"""
from openpyxl.workbook.defined_name import DefinedName
from lay import *
from sty import *
from kit_e import LK, opening_cols
CASHES = globals().get('CASHES') or (CASH, PLAT)                        # 期初从【基础资料】账户来的科目
FR = range(1, NC + 1)
RW = 'ROW()-4'


class Book:
    def __init__(self, wb, ext):
        self.wb, self.ext = wb, ext; self.gl, self.peer, self.pty, self.biz, self.exp, self.mir = [], [], {1: [], 2: []}, [], [], {}

    def src(self, sheet, ref):
        return f"'[1]{sheet}'!{ref}" if self.ext else f'{sheet}!{ref}'

    def name(self, n, ref):
        assert n not in self.wb.defined_names, n
        self.wb.defined_names[n] = DefinedName(n, attr_text=ref)

    def hidden(self, name, note):
        ws = self.wb.create_sheet(name); ws.sheet_state = 'hidden'; ws['A1'].value = note
        return ws


def mirror(bk, sheet, pre, source, cap, cols):
    """cols: (键, 表头, 种类, 来源栏或公式函数)。种类 t 文字、n 数字、z 数字（ym＝0 就当 0）、f 公式。名称＝前缀_键，范围只到用到的那一行"""
    ws = bk.hidden(sheet, '算到第几行'); line = 5 + LEDGERS.index(source); bk.mir[source] = sheet
    L = {'a': 'A', **{c[0]: CL(i) for i, c in enumerate(cols, 2)}}; end = BOUND + 4
    for a, v in dict(A2='录入本已用', A3='取数上限', B1='=MIN($B$2,$B$3)', B2=f'=MAX(0,N({bk.src(LK, f"$B${line}")}))', B3=f'=COUNT($A$5:$A${end})', D2='录入本有几行', D3='这里取到几行', E2=f'=N({bk.src(LK, f"$C${line}")})', E3=f'=COUNTIF($A$5:$A${end},">0")', D1=f'取数表：逐格引用录入本【{source}】，不要在这里填东西。快满时：选最后一整行复制，往下粘贴几千行。').items():
        ws[a].value = v
    head(ws, 'A4', '有')
    for k, h, *_ in cols:
        head(ws, f'{L[k]}4', h)
    for k, c in L.items():
        bk.name(f'{pre}_{k}', f'{sheet}!${c}$5:INDEX({sheet}!${c}$5:${c}${end},MAX(1,{sheet}!$B$1))')
    has = C[source]['有']
    for r in range(5, 5 + cap):
        ws[f'A{r}'].value = f'=IF({RW}>$B$2,0,{bk.src(source, has + str(r))})'
        v = {k: f'${c}{r}' for k, c in L.items()}
        for k, _, kind, x in cols:
            if kind == 'f':
                f = '=' + x(v, r)
            else:
                s = bk.src(source, f'{C[source][x]}{r}')
                f = f'=IF($A{r}=0,"",TRIM({s}&""))' if kind == 't' else (f'=IF($A{r}=0,0,N({s}))' if kind == 'n' else f'=IF({v["ym"]}=0,0,N({s}))')
            ws[f'{L[k]}{r}'].value = f
    return L


UP = lambda v, k, r: f'{v[k][:-len(str(r))]}$5:{v[k]}'
YMOF = lambda d: f'YEAR({d})*100+MONTH({d})'
IDX = lambda d: f'(YEAR({d})*12+MONTH({d}))'
KEY = lambda d, co, stage, io='0': f'({d}-40000)*10^10+{co}*10^9+{stage}*10^8+({RW})*10^3+{io}*10^2'
PKEY = lambda side, co, dx: f'{side}*10^6+{co}*10^5+IF({dx}=0,9999,{dx})'


def ACC(k, src, cols):
    """把 cols 里先占位的累计栏（函数是 None）补上"""
    n = [x[0] for x in cols].index(k); c = CL(n + 2); cols[n] = (k, '累计', 'f', lambda v, r: f'N(${c}{r - 1})+{v[src]}')
    return cols


def bases(bk, items):
    """取_基础：items [(名称, 基础资料的键, 't'/'n'/函数(来源))]；回传栏字母"""
    ws = bk.hidden('取_基础', '取数表：基础资料（逐格引用录入本），右边是几个计数栏'); at = {}; c = 1
    head(ws, 'A4', '序')
    for i in range(max(BN.values())):
        ws[f'A{T0 + i}'].value = i + 1
    for name, k, kind in items:
        c += 1; L = at[name] = CL(c); head(ws, f'{L}4', name)
        for r in range(T0, T0 + BN[k]):
            s = bk.src(JC, f'{B[k]}{r}'); ws[f'{L}{r}'].value = f'=TRIM({s}&"")' if kind == 't' else (f'=N({s})' if kind == 'n' else '=' + kind(s, at, r))
        bk.name(name, f'取_基础!${L}${T0}:${L}${T0 + BN[k] - 1}')
    L = at['公司全'] = CL(c + 1); head(ws, f'{L}4', '公司＋合计')
    for i in FR:
        ws[f'{L}{4 + i}'].value = f'={at["公司表"]}{4 + i}'
    ws[f'{L}{T0 + NC}'].value = '合计'; bk.name('公司全', f'取_基础!${L}${T0}:${L}${T0 + NC}')
    L = at['参数'] = CL(c + 2); head(ws, f'{L}4', '参数')
    for i, (k, p) in enumerate(P_.items()):
        s = bk.src(JC, f'$C${p[0]}'); ws[f'{L}{T0 + i}'].value = f'={s}&""' if k in P_LIST else f'=N({s})'; bk.name({'启用': '启用日'}.get(k, '参_' + k), f'取_基础!${L}${T0 + i}')
    bk.base, bk.next = at, c + 3
    for n, k in (('选账户', '账户表'), ('选单位', '单位表')):
        rg = f'取_基础!${at[k]}$5:${at[k]}${4 + (N_ACC if k == "账户表" else N_DW)}'; bk.name(n, f'取_基础!${at[k]}$5:INDEX({rg},MAX(1,IFERROR(LOOKUP(1,0/({rg}<>""),ROW({rg}))-4,1)))')
    # 期初
    ws = bk.hidden('取_期初', '取数表：期初数据（逐格引用录入本【期初数据】）'); X = opening_cols(); y = lambda k, r: bk.src(QC, f'{X[k]}{r}')
    for k, *_ in QKM:
        ws[f'A{QR[k]}'].value = k
        for i in FR:
            ws.cell(QR[k], 1 + i).value = f'=N({bk.src(QC, CL(1 + i) + str(QR[k]))})'
    o = {k: CL(NC + 3 + i) for i, k in enumerate(['co', 'dx'] + QW + ['ks', 'kf', 'sc', 'hx', 'sl', 'je', 'ke'])}
    for k, c_ in o.items():
        head(ws, f'{c_}4', k)
    for r in range(T0, T0 + N_WQ):
        ws[f'{o["co"]}{r}'].value = f'=IF(N({y("单序", r)})=0,0,N({y("往序", r)}))'; ws[f'{o["dx"]}{r}'].value = f'=N({y("单序", r)})'
        for t in QW:
            ws[f'{o[t]}{r}'].value = f'=IF(${o["co"]}{r}=0,0,N({y(t, r)}))'
        for k, s in (('ks', 1), ('kf', 2)):
            ws[f'{o[k]}{r}'].value = f'=IF(${o["co"]}{r}=0,0,{s}*10^6+${o["co"]}{r}*10^5+${o["dx"]}{r})'
    for r in range(T0, T0 + N_HQ):
        for k, q in (('sc', '存序'), ('hx', '货序'), ('sl', '存数'), ('je', '存额')):
            ws[f'{o[k]}{r}'].value = f'=N({y(q, r)})'
        a = {k: f'${c_}{r}' for k, c_ in o.items()}; ws[f'{o["ke"]}{r}'].value = f'=IF(OR({a["sc"]}=0,{a["hx"]}=0,{a["sl"]}<=0),"",{a["sc"]}*10^9+({RW})*10^3)'
    for k in o:
        bk.name(f'期_{k}', f'取_期初!${o[k]}$5:${o[k]}${4 + (N_WQ if k in ("co", "dx", "ks", "kf") + tuple(QW) else N_HQ)}')


def dates(bk, pres):
    ws = bk.hidden('_算', '日期：看哪一年哪一月（首页选，空着＝最近一次录的月份）')
    S = [('末录日', f'MAX(启用日,43831,{",".join(p + "_rq" for p in pres)})'), ('年度', 'IF(N(首页!$C$4)>=2000,首页!$C$4,YEAR(末录日))'), ('看月', 'IF(AND(N(首页!$C$5)>=1,N(首页!$C$5)<=12),首页!$C$5,IF(年度=YEAR(末录日),MONTH(末录日),12))'), ('月初', 'DATE(年度,看月,1)'), ('月末', 'DATE(年度,看月+1,0)'), ('年初', 'DATE(年度,1,1)'), ('年零', '年度*100'), ('看年月', '年度*100+看月')]
    for i, (n, f) in enumerate(S, 3):
        ws[f'A{i}'].value, ws[f'B{i}'].value = n, '=' + f; bk.name(n, f'_算!$B${i}')


def assets(bk, cap, more=()):
    """取_固资：每件资产折旧到去年底、这一年每个月底"""
    c = C[GD]
    cum = lambda T: lambda v, r: f'IF({v["bp"]}=0,0,MIN({v["ke"]},{v["yt"]}+{v["yz"]}*MAX(0,MIN({T},IF({v["zd"]}=0,10^6,{IDX(v["zd"])}))-{v["qi"]})))'
    g = [('co', '公司序', 'n', 'co'), ('rq', '购入日期', 'n', '日期'), ('mc', '名称', 't', '名称'), ('lb', '类别', 't', '类别'), ('yv', '原值', 'n', '原值'), ('dx', '单位序', 'n', 'dx'), ('cz', '残值率', 'n', '残值'), ('ms', '月数', 'n', '月数'), ('y0', '已提(录)', 'n', '已提'), ('ut', '用途码', 'n', 'yt'), ('lx', '科目', 'n', 'lx'), ('zd', '处置日期', 'n', '处置'), ('yz', '月折旧', 'n', '月折')] + list(more) + [
         ('bp', '购入年月', 'f', lambda v, r: f'IF(OR({v["co"]}=0,{v["rq"]}=0,{v["yv"]}<=0),0,IF({v["rq"]}<启用日,{OPEN},{YMOF(v["rq"])}))'), ('zp', '处置年月', 'f', lambda v, r: f'IF(OR({v["bp"]}=0,{v["zd"]}=0,{v["zd"]}<启用日),0,{YMOF(v["zd"])})'),
         ('yt', '启用前已提', 'f', lambda v, r: f'IF({v["bp"]}={OPEN},{v["y0"]},0)'), ('ke', '最多提到', 'f', lambda v, r: f'IF({v["bp"]}=0,0,MAX({v["yt"]},ROUND({v["yv"]}*(1-{v["cz"]}),2)))'), ('qi', '从哪个月后起提', 'f', lambda v, r: f'IF({v["bp"]}=0,0,IF({v["bp"]}={OPEN},{IDX("启用日")}-1,{IDX(v["rq"])}))'),
         ('gk', '费用键', 'f', lambda v, r: f'IF({v["bp"]}=0,0,{v["co"]}*100+{v["ut"]})'), ('lk', '资产键', 'f', lambda v, r: f'IF({v["bp"]}=0,0,{v["co"]}*100+{v["lx"]})'), ('ym', '应付年月', 'f', lambda v, r: f'IF({v["bp"]}={OPEN},0,{v["bp"]})'),
         ('ak', '应付键', 'f', lambda v, r: f'IF({v["ym"]}=0,0,{PKEY(2, v["co"], v["dx"])})'), ('fk', '应付科目', 'f', lambda v, r: f'IF({v["ym"]}=0,0,{v["co"]}*100+{AP})'), ('hj', '应付额', 'f', lambda v, r: f'IF({v["ym"]}=0,0,ROUND({v["yv"]},2))'), ('zc', '处置时已提', 'f', lambda v, r: f'IF({v["zp"]}=0,0,{cum(IDX(v["zd"]))(v, r)})'),
         ('dz', '对账', 'f', lambda v, r: f'IF({v["ak"]}=0,0,IF(AND({v["ak"]}=对_键,{v["rq"]}>=对_起,{v["rq"]}<=对_止),{v["rq"]}*10^5+{RW},0))' if 1 in SIDES else '0')]
    g += [(f'd{m}', f'{m}月止累计', 'f', cum(f'(年度*12+{m})')) for m in range(13)]
    g += [('qf', '列出来', 'f', lambda v, r: f'IF(AND({v["bp"]}>0,{v["bp"]}<=看年月,OR({v["zp"]}=0,{v["zp"]}>年零),OR(折_公司={NC + 1},{v["co"]}=折_公司)),1,0)'), ('qn', '累计', 'f', None)]
    mirror(bk, '取_固资', '固', GD, cap, ACC('qn', 'qf', g))
    bk.pty[2].append(('固', 'ak', 'hj', 1, '增'))


KC = 'ky k t n co hx dq wl g gj pr q0 v0 iv q1 v1 uv ym ck sk pk qq'.split()
KH = dict(ky='原始键', k='排好的键', t='种类', n='来源行', co='公司序', hx='货品序', dq='数量变化', wl='外来金额', g='公司货品', gj='第几次', pr='前一次在第几行', q0='原数量', v0='原金额', iv='入库金额', q1='结存数量', v1='结存金额', uv='出去的成本', ym='年月', ck='成本键', sk='存货键', pk='调拨往来键', qq='不够')


def stock(bk, cap, sale=None):
    """种类：1 期初、10 采购、20 领用盘点调出、21 调入、30 卖出。先卖后买的，补进来时把少算的成本补进成本，结存金额不会变负数。sale＝卖出的取数表前缀"""
    ws = bk.hidden('_库存', '有几笔'); L = {k: CL(i) for i, k in enumerate(KC, 1)}; end = BOUND + 4
    ws['B1'].value = f'=COUNT($A$5:$A${end})'; ws['A2'].value, ws['B2'].value = '要几行', '=$H$2'; ws['A3'].value, ws['B3'].value = '铺了几行', f'=COUNT($D$5:$D${end})'; ws['D1'].value = '所有进出库按日期排好（同一天：采购→领用→卖出）。快满时：选最后一整行复制，往下粘贴几千行。'
    P = [('期初', 'IFERROR(MATCH(9E+15,期_ke),0)'), ('进出', '取_进货!$B$1'), ('调入', 'MAX(进_nn)'), ('卖出', f'MAX({sale}_nn)' if sale else '0')]
    for i, (t, f) in enumerate(P):
        c = CL(5 + i); ws[f'{c}3'].value = t; ws[f'{c}2'].value = '=' + f + (f'+{CL(4 + i)}$2' if i else '')
    for k in KC:
        head(ws, f'{L[k]}4', KH[k]); bk.name(f'库_{k}', f'_库存!${L[k]}$5:INDEX(_库存!${L[k]}$5:${L[k]}${end},MAX(1,_库存!$B$1))')
    for r in range(5, 5 + cap):
        v = {k: f'${c}{r}' for k, c in L.items()}; a = {k: f'${c}{r - 1}' for k, c in L.items()}; i = RW
        before = lambda k: f'INDEX(${L[k]}$4:${L[k]}{r - 1},{v["pr"]})'; on = lambda f, z=0: f'=IF({v["k"]}=0,{z},{f})'; out = f'OR({v["t"]}=20,{v["t"]}=30)'
        s30 = lambda f, z='0': f if sale else z
        F = dict(ky=f'=IF({i}>$H$2,"",IF({i}<=$E$2,INDEX(期_ke,{i}),IF({i}<=$F$2,INDEX(进_k0,{i}-$E$2),' + (f'IF({i}<=$G$2,INDEX(进_k1,MATCH({i}-$F$2,进_nn,0)),INDEX({sale}_k0,MATCH({i}-$G$2,{sale}_nn,0)))' if sale else f'INDEX(进_k1,MATCH({i}-$F$2,进_nn,0))') + ')))',
                 k=f'=IF({i}>$B$1,0,SMALL($A$5:$A${end},{i}))', t=on(f'IF({v["k"]}<10^10,1,MOD(INT({v["k"]}/10^8),10)*10+MOD(INT({v["k"]}/100),10))'), n=on(f'MOD(INT({v["k"]}/1000),10^5)'),
                 co=on(f'IF({v["t"]}=21,INDEX(进_to,{v["n"]}),MOD(INT({v["k"]}/10^9),10))'), hx=on(f'IF({v["t"]}=1,INDEX(期_hx,{v["n"]}),IF({v["t"]}=30,{s30(f"INDEX({sale}_px,{v["n"]})")},INDEX(进_hx,{v["n"]})))'),
                 dq=on(f'IF({v["t"]}=1,INDEX(期_sl,{v["n"]}),IF({v["t"]}=30,{s30(f"-INDEX({sale}_sl,{v["n"]})")},IF({v["t"]}=20,-1,1)*INDEX(进_sl,{v["n"]})))'), wl=on(f'IF({v["t"]}=1,INDEX(期_je,{v["n"]}),IF({v["t"]}=10,INDEX(进_je,{v["n"]}),0))'),
                 g=on(f'{v["co"]}*1000+{v["hx"]}'), gj=on(f'{v["g"]}*10^5+COUNTIF(${L["g"]}$5:{v["g"]},{v["g"]})'), pr=on(f'IF(MOD({v["gj"]},10^5)=1,0,MATCH({v["gj"]}-1,${L["gj"]}$4:${L["gj"]}{r - 1},0))'), q0=on(f'IF({v["pr"]}=0,0,{before("q1")})'), v0=on(f'IF({v["pr"]}=0,0,{before("v1")})'),
                 iv=on(f'IF({out},0,IF({v["t"]}=21,N({a["uv"]}),{v["wl"]}))'), q1=on(f'ROUND({v["q0"]}+{v["dq"]},4)'),
                 v1=on(f'IF({v["q1"]}<=0,0,IF({out},IF({v["q0"]}<=0,0,ROUND({v["v0"]}*{v["q1"]}/{v["q0"]},2)),IF({v["q0"]}<0,ROUND(({v["v0"]}+{v["iv"]})*{v["q1"]}/{v["dq"]},2),ROUND({v["v0"]}+{v["iv"]},2))))'), uv=on(f'ROUND({v["v0"]}+{v["iv"]}-{v["v1"]},2)'),
                 ym=on(f'IF({v["t"]}=1,{OPEN},{YMOF(f"(INT({v["k"]}/10^10)+40000)")})'), ck=on(f'{v["co"]}*100+IF({v["t"]}=20,INDEX(进_cb,{v["n"]}),{C_SALE})'), sk=on(f'{v["co"]}*100+{STK}'), pk=on(f'IF({v["t"]}=21,{v["co"]}*10+INDEX(进_co,{v["n"]}),0)'), qq=on(f'IF(AND({v["q1"]}<0,{out}),1,0)'))
        for k, f in F.items():
            ws[f'{L[k]}{r}'].value = f
    bk.gl += [('库', 'sk', 'iv', 1, {STK}), ('库', 'sk', 'uv', -1, {STK}), ('库', 'ck', 'uv', 1, {C_SALE, C_USE})]
    bk.peer.append(('库', 'pk', 'iv', -1))


def ledger_gl(bk):
    """_账：公司 × 科目码 × （期初、以前年度、12 个月、年初、期末、本月、本年）。最后一组是合计"""
    ks = list(CODES); NK = len(ks); ws = bk.hidden('_账', '每家公司每个科目：借方是正数、贷方是负数'); bk.NK, bk.pos = NK, {k: i + 1 for i, k in enumerate(ks)}
    H = ['键', '科目', '期初', '以前年度'] + [f'{m}月' for m in range(1, 13)] + ['年初', '期末', '本月', '本年']
    for i, t in enumerate(H, 1):
        head(ws, (4, i), t)
    for m in range(1, 13):
        ws.cell(3, 4 + m).value = m
    M_c = [CL(4 + m) for m in range(1, 13)]
    sign_in = {k: (1 if k == OR_ else -1) for _, kind, _, k in QKM if kind == 'in'}
    def dep(key, K, w):
        if w == 'o':
            return f'SUMIF(固_{key},{K},固_yt)'
        if w == 'p':
            return f'(SUMIF(固_{key},{K},固_d0)-SUMIF(固_{key},{K},固_yt))'
        return f'(SUMIF(固_{key},{K},固_d{w})-SUMIF(固_{key},{K},固_d{w - 1}))'
    def cond(p, w, y='ym'):
        return {'o': f'{p}_{y},{OPEN}', 'p': f'{p}_{y},">{OPEN}",{p}_{y},"<"&年零'}.get(w, f'{p}_{y},年零+{w}')
    for i in range(1, NC + 2):
        for k in ks:
            r = 4 + (i - 1) * NK + bk.pos[k]; ws[f'A{r}'].value, ws[f'B{r}'].value = i * 100 + k, CODES[k]; K = f'$A{r}'
            for c, w in [('C', 'o'), ('D', 'p')] + list(zip(M_c, range(1, 13))):
                if i > NC:
                    ws[f'{c}{r}'].value = '=' + '+'.join(f'{c}{r - z * NK}' for z in FR); continue
                t = [f'{"+" if s > 0 else "-"}SUMIFS({p}_{am},{p}_{key},{K},{cond(p, w)})' for p, key, am, s, codes in bk.gl if k in codes]
                if k in (FA, LT):
                    t += [f'+SUMIFS(固_yv,固_lk,{K},{cond("固", w, "bp")})'] + ([] if w == 'o' else [f'-SUMIFS(固_yv,固_lk,{K},{cond("固", w, "zp")})'])
                if k in (AD, LT):
                    q = f'{i * 100 + (FA if k == AD else LT)}'; t += [f'-{dep("lk", q, w)}'] + ([] if w == 'o' else [f'+SUMIFS(固_zc,固_lk,{q},{cond("固", w, "zp")})'])
                if k in set(YT.values()) | {40} and w != 'o':
                    t += [f'+{dep("gk", K, w)}']
                if k == C_LOSS and w != 'o':
                    t += [f'+SUMIFS(固_yv,固_co,{i},{cond("固", w, "zp")})-SUMIFS(固_zc,固_co,{i},{cond("固", w, "zp")})']
                t += [f(i, k, w) for f in getattr(bk, 'extra_gl', []) if f(i, k, w)]
                if w == 'o':
                    if k in CASHES:
                        t += [f'+SUMIF(账户键,{K},账户期初)']
                    if k in sign_in:
                        t += [f'{"+" if sign_in[k] > 0 else "-"}取_期初!{CL(1 + i)}{next(QR[x[0]] for x in QKM if x[3] == k and x[1] == "in")}']
                    if k == AP:
                        t += [f'-SUMIF(期_co,{i},期_应付)']
                    if k == AR and '应收' in QW:
                        t += [f'+SUMIF(期_co,{i},期_应收)']
                ws[f'{c}{r}'].value = f'=ROUND({"".join(t).lstrip("+") or "0"},2)'
            ws[f'Q{r}'].value = f'=ROUND(C{r}+D{r},2)'; ws[f'R{r}'].value = f'=ROUND(Q{r}+T{r},2)'; ws[f'S{r}'].value = f'=INDEX(E{r}:P{r},看月)'; ws[f'T{r}'].value = f'=ROUND(SUMIF($E$3:$P$3,"<="&看月,E{r}:P{r}),2)'
    # 内部往来
    wp = bk.hidden('_内部', '公司之间：行欠栏为负、栏欠行为正（年初一块、期末一块）'); bk.peer_at = lambda i, j, e: f'_内部!${CL(1 + j)}${4 + i + e * (NC + 3)}'
    for e in (0, 1):
        for i in FR:
            r = 4 + i + e * (NC + 3); wp[f'A{r}'].value = ('期末' if e else '年初') + str(i)
            for j in FR:
                f = '0'
                if i != j:
                    cd = lambda p: f'{p}_ym,"<="&看年月' if e else f'{p}_ym,"<"&年零'
                    f = ''.join(f'{"+" if s > 0 else "-"}SUMIFS({p}_{am},{p}_{key},{i * 10 + j},{cd(p)}){"-" if s > 0 else "+"}SUMIFS({p}_{am},{p}_{key},{j * 10 + i},{cd(p)})' for p, key, am, s in bk.peer).lstrip('+')
                wp[f'{CL(1 + j)}{r}'].value = f'=ROUND({f},2)'


def gx(bk, x, k, col):
    """选的公司 x（几号，NC+1＝合计）某个科目那一栏"""
    return f'INDEX(_账!${col}$5:${col}${4 + (NC + 1) * bk.NK},({x}-1)*{bk.NK}+{bk.pos[k]})'


def gd(bk, i, k, col):
    return f'_账!${col}${4 + (i - 1) * bk.NK + bk.pos[k]}'


def pl_expr(d, f):
    """利润表一行：f(码)＝借正贷负的数"""
    one = lambda s, k: ('-' if (k in INC) == (s == '+') else '+') + f(k)
    return one('+', d) if isinstance(d, int) else ''.join(one(x[0], int(x[1:])) for x in d)


def parties(bk):
    """每个往来单位 × 公司：应收（正＝对方欠我）、应付（正＝我欠对方）的年初、期末；右边是【应收应付】选的那一家"""
    ws = bk.hidden('_往来', '每个往来单位一行；最后一行是没登记的单位'); last = T0 + N_DW; head(ws, 'A4', '序'); head(ws, 'B4', '单位'); c = 3; bk.pcol = {}
    q3 = chr(34)
    for i in FR:
        for s in SIDES:
            for e in (0, 1):
                L = bk.pcol[i, s, e] = CL(c); c += 1; head(ws, f'{L}4', f'{i}{"收" if s == 1 else "付"}{"末" if e else "初"}')
                for r in range(T0, last + 1):
                    k = f'({s * 10 ** 6 + i * 10 ** 5}+$A{r})'; cd = lambda p: f'{p}_ym,"<="&看年月' if e else f'{p}_ym,"<"&年零'
                    f = f'SUMIF(期_{"ks" if s == 1 else "kf"},{k},期_{"应收" if s == 1 else "应付"})' + ''.join(f'{"+" if g > 0 else "-"}SUMIFS({p}_{am},{p}_{key},{k},{cd(p)})' for p, key, am, g, _ in bk.pty[s])
                    ws[f'{L}{r}'].value = f'=IF($B{r}="",0,ROUND({f},2))'
                bk.name(f'往_{i}{"收" if s == 1 else "付"}{e}', f'_往来!${L}${T0}:${L}${last}')
    for r in range(T0, last):
        ws[f'A{r}'].value = r - 4; ws[f'B{r}'].value = f'=INDEX(单位表,$A{r})&""'
    ws[f'A{last}'].value, ws[f'B{last}'].value = 9999, '（单位没登记）'; bk.name('往_名', f'_往来!$B${T0}:$B${last}')
    X = {k: CL(c + 1 + i) for i, k in enumerate('初 末 增 收 月增 月收 s30 s60 s90 a30 a60 a90 a99 键'.split())}
    c0 = 3
    for k, L in X.items():
        head(ws, f'{L}4', k); bk.name(f'看_{k}', f'_往来!${L}${T0}:${L}${last}')
    for r in range(T0, last + 1):
        x = {k: f'${L}{r}' for k, L in X.items()}; on = lambda f: f'=IF(OR($B{r}="",应_公司=0),0,{f})'
        pick = lambda e: f'INDEX(${CL(c0)}{r}:${CL(c0 + NC * len(SIDES) * 2 - 1)}{r},(应_公司-1)*{2 * len(SIDES)}+{"IF(应_边=1,0,2)+" if len(SIDES) > 1 else ""}{e + 1})'
        def flow(kind, cd):
            def one(s):
                return '(' + (''.join(f'{"+" if (g > 0) == (kind == "增") else "-"}SUMIFS({p}_{am},{p}_{key},{s}*10^6+应_公司*10^5+$A{r},{cd(p)})' for p, key, am, g, w in bk.pty[s] if w == kind).lstrip('+') or '0') + ')'
            return f'IF(应_边=1,{one(1)},{one(2)})' if len(SIDES) > 1 else one(2)
        yr, mo = (lambda p: f'{p}_ym,">"&年零,{p}_ym,"<="&看年月'), (lambda p: f'{p}_ym,看年月')
        for k, f in (('初', pick(0)), ('末', pick(1)), ('增', f'ROUND({flow("增", yr)},2)'), ('收', f'ROUND({x["初"]}+{x["增"]}-{x["末"]},2)'), ('月增', f'ROUND({flow("增", mo)},2)'), ('月收', f'ROUND({flow("收", mo)},2)')):
            ws[f'{X[k]}{r}'].value = on(f)
        for k, d in (('s30', 30), ('s60', 60), ('s90', 90)):
            ws[f'{X[k]}{r}'].value = on(f'IF({x["末"]}<=0,0,{flow("增", lambda p, d=d: f"{p}_ym,{q3}>0{q3},{p}_rq,{q3}>{q3}&(月末-{d}),{p}_rq,{q3}<={q3}&月末")})')
        ws[f'{X["a30"]}{r}'].value = f'=ROUND(MAX(0,MIN({x["末"]},{x["s30"]})),2)'; ws[f'{X["a60"]}{r}'].value = f'=ROUND(MAX(0,MIN({x["末"]},{x["s60"]})-{x["a30"]}),2)'; ws[f'{X["a90"]}{r}'].value = f'=ROUND(MAX(0,MIN({x["末"]},{x["s90"]})-{x["a30"]}-{x["a60"]}),2)'
        ws[f'{X["a99"]}{r}'].value = f'=ROUND(MAX(0,{x["末"]})-{x["a30"]}-{x["a60"]}-{x["a90"]},2)'; ws[f'{X["键"]}{r}'].value = f'=IF(AND({x["初"]}=0,{x["末"]}=0,{x["增"]}=0,{x["收"]}=0),"",{x["末"]}-({RW})/10^6)'


def bs_table(bk, assets_, liabs, special):
    """_资负：每家公司年初、期末。special(名称, 第几家, 0/1, bal) → 公式；最后两栏是合计（公司之间的往来互相抵掉）"""
    ws = bk.hidden('_资负', f'资产负债表项目：年初 {NC} 栏＋合计、期末 {NC} 栏＋合计'); R = {t: T0 + i for i, t in enumerate(assets_ + liabs)}; bk.bs, bk.bs_a, bk.bs_l = R, assets_, liabs
    bk.bcol = lambda i, e: CL(1 + i + e * (NC + 2))
    for t, r in R.items():
        ws[f'A{r}'].value = t
    for e in (0, 1):
        for i in range(1, NC + 2):
            c = bk.bcol(i, e); head(ws, f'{c}4', ('期末' if e else '年初') + (str(i) if i <= NC else '合计'))
            bal = lambda k: gd(bk, i, k, 'R' if e else 'Q')
            for t, r in R.items():
                if t in SUMS_:
                    f = SUMS_[t](lambda x: f'{c}{R[x]}')
                elif i > NC:
                    f = '0' if t in INNER else '+'.join(f'{bk.bcol(j, e)}{r}' for j in FR)
                elif t in INNER:
                    s = 1 if t == INNER[0] else -1; f = '+'.join(f'MAX(0,{"" if s > 0 else "-"}{bk.peer_at(i, j, e)})' for j in FR if j != i) or '0'
                elif t == '未分配利润':
                    pls = '+'.join(gd(bk, i, k, 'R' if e else 'Q') for k in PLC); f = f'取_期初!{CL(1 + i)}{QR["未分配利润"]}-({pls})-{bal(DIV)}'
                else:
                    f = special(t, i, e, bal)
                ws[f'{c}{r}'].value = f'=ROUND({f},2)'


INNER = ('应收内部公司', '应付内部公司')
SUMS_ = {}
