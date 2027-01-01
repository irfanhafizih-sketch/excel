"""报表本的底稿（都隐藏）。
取_…：逐格引用录入本，报表不直接连录入本做汇总。_算：看哪年哪月。_账：每个科目 期初／以前年度／这一年 12 个月 的净额（借正贷负）；
_往来：每个单位的应收应付。_资负：资产负债表项目。总账来源都登记在 bk.gl，利润表、资产负债表、科目余额表、凭证、对象损益都从它拼，所以一定对得上。
年月：期初的行写 190001，没资料、早于启用日期的行写 0（金额也变 0）。"""
from openpyxl.workbook.defined_name import DefinedName
from lay import *
from sty import *
from kit_e import LK, ocols, m1, CI, cell, next_same
RW = 'ROW()-4'
Q_ = chr(34)


class Book:
    """bk：报表本。行业在 biz.core(bk, caps) 里往这些清单加自己的：
    gl  总账来源 (前缀, 科目码栏（整栏都是同一个科目的直接写码）, 金额栏, 方向 1 借 -1 贷, {会用到的科目码})
    pty 往来来源 {第几边: [(前缀, 往来键栏, 本位币金额栏, 正负, '增'/'收', 原币金额栏)]}（欠多了＝正）
    biz 不经过资金流水、直接进账户的 (前缀, 金额栏（收正付负）, 说明)，那张表要有 zx 栏
    ox  有对象栏（ox）的前缀；  sums 每月汇总一张的凭证（写法看 pz.py）；  vsrc 一行一张的凭证；  dz 对账单来源；  mx 账户明细来源；  out 业务表出库；  inv 发票要跟的来源
    const {(前缀, 科目码栏): 码}：整栏都是同一个科目码的（没登记也对，只是慢一点）；  tab 每张取数表的栏（key() 用）"""
    def __init__(self, wb, ext):
        self.wb, self.ext = wb, ext; self.gl, self.pty, self.biz, self.mir, self.ox, self.sums, self.vsrc, self.dz, self.mx, self.out, self.inv = [], {s: [] for s in SIDES}, [], {}, set(), [], [], [], [], [], {1: [], 2: []}; self.opens, self.flip, self.sum_names = {'进'}, {('资', 'je'), ('资', 'hc')}, []; self.tab, self.const = {}, {}

    def key(self, p, k, h, f):
        """取数表最右边再加一栏先算好的键（同名的只加一次），报表用 SUMIF 只看这一栏，不用每一格都把好几栏条件从头比一遍。
        f(v, r) 跟 mirror 的公式栏一样写，不要的行回 0。回传公式名称 前缀_k"""
        t = self.tab[p]; L, ws = t['L'], t['ws']
        if k not in L:
            i = len(L) + 1
            while any((r, i) in ws._cells for r in range(1, 7)):     # 行业可能在右边自己加了栏，不能盖掉
                i += 1
            c = L[k] = CL(i); head(ws, f'{c}4', h); self.name(f'{p}_{k}', f'{ws.title}!${c}$5:INDEX({ws.title}!${c}$5:${c}${BOUND + 4},MAX(1,{ws.title}!$B$1))')
            for r in range(5, 5 + t['cap']):
                ws[f'{c}{r}'].value = '=' + f({q: f'${x}{r}' for q, x in L.items()}, r)
        return f'{p}_{k}'

    def total(self, p, by, k, h, f):
        """照 by 那一栏（第几种货品…，不会跟着看哪个月变的）加总，不用每一种都把整张表加一遍：取数表右边加两栏，
        一栏找下面第一个同一种的在第几行（同一个 by 只加一次），一栏从最后一行往上一笔接一笔累计（栏名 k，f(v, r)＝这一行算多少）。
        报表拿那一种第一次出现的那一行（first）就是合计：got(前缀_k, 第几行)"""
        L = self.tab[p]['L']; end = BOUND + 4; whole = lambda q: f'${L[q]}$5:${L[q]}${end}'; nx = '接' + by
        self.key(p, nx, '下一笔同一种的', lambda v, r: next_same(whole(by), v[by], 4)[1:]); return self.key(p, k, h, lambda v, r: f'IF({v[by]}=0,0,{f(v, r)}+IF({v[nx]}=0,0,INDEX({whole(k)},{v[nx]})))')

    def src(self, sheet, ref):
        return f"'[1]{sheet}'!{ref}" if self.ext else f'{sheet}!{ref}'

    def name(self, n, ref):
        assert n not in self.wb.defined_names, n
        self.wb.defined_names[n] = DefinedName(n, attr_text=ref)

    def hidden(self, name, note):
        ws = self.wb.create_sheet(name); ws.sheet_state = 'hidden'; ws['A1'].value = note
        return ws


def mirror(bk, sheet, pre, source, cap, cols):
    """取数表。cols: (键, 表头, 种类, 来源栏或公式函数)。种类 t 文字、n 数字、z 数字（ym＝0 就当 0）、f 公式 函数(v, r)：v['键']＝这一行那一栏。
    公式名称＝前缀_键（例：资_je），范围只到用到的那一行。回传栏字母"""
    ws = bk.hidden(sheet, '算到第几行'); line = 5 + LEDGERS.index(source); bk.mir[source] = sheet; ks = [c[0] for c in cols]; assert len(set(ks)) == len(ks), (sheet, '键重复', [k for k in ks if ks.count(k) > 1])
    L = {'a': 'A', **{c[0]: CL(i) for i, c in enumerate(cols, 2)}}; end = BOUND + 4
    for a, v in dict(A2='录入本已用', A3='取数上限', B1='=MIN($B$2,$B$3)', B2=f'=MAX(0,N({bk.src(LK, f"$B${line}")}))', B3=f'=COUNT($A$5:$A${end})', D2='录入本有几行', D3='这里取到几行', E2=f'=N({bk.src(LK, f"$C${line}")})', E3=f'=COUNTIF($A$5:$A${end},">0")', D1=f'取数表：逐格引用录入本【{source}】，不要在这里填东西。快满时：选最后一整行复制，往下粘贴几千行。').items():
        ws[a].value = v
    head(ws, 'A4', '有')
    for k, h, *_ in cols:
        head(ws, f'{L[k]}4', h)
    for k, c in L.items():
        bk.name(f'{pre}_{k}', f'{sheet}!${c}$5:INDEX({sheet}!${c}$5:${c}${end},MAX(1,{sheet}!$B$1))')
    has = '$' + C[source]['有']
    for r in range(5, 5 + cap):
        ws[f'A{r}'].value = f'=IF({RW}>$B$2,0,{bk.src(source, has + str(r))})'
        v = {k: f'${c}{r}' for k, c in L.items()}
        for k, _, kind, x in cols:
            if kind == 'f':
                f = '=' + x(v, r)
            else:
                s = bk.src(source, f'${C[source][x]}{r}')
                f = f'=IF($A{r}=0,"",TRIM({s}&""))' if kind == 't' else (f'=IF($A{r}=0,0,N({s}))' if kind == 'n' else f'=IF({v["ym"]}=0,0,N({s}))')
            ws[f'{L[k]}{r}'].value = f
    bk.tab[pre] = dict(ws=ws, L=L, cap=cap)
    return L


def sum1(rng, val, am):
    """只看一栏键的合计；这个键没有出现过就不用加（几百个商品、几百个单位，大部分是没有的）"""
    return f'IF(ISNA(MATCH({val},{rng},0)),0,SUMIF({rng},{val},{am}))'


first = lambda rng, val: f'IFERROR(MATCH({val},{rng},0),0)'                 # 第一次出现在第几行（没有＝0）
got = lambda rng, at: f'IF({at}=0,0,INDEX({rng},{at}))'
some = lambda rng, val, am, at: f'IF({at}=0,0,SUMIF({rng},{val},{am}))'      # 已经知道有没有（at＝first 算好的那一格）就不用再找


MSQ = lambda y: f'(INT({y}/100)*12+MOD({y},100)-启序)'                  # 年月 → 从启用算第几个月
WIN = lambda y: f'IF({y}<=年零-100,0,IF({y}<=年零,{y}-年零+100,IF({y}<=年零+12,12+{y}-年零,99)))'      # 年月 → 调汇表第几格（0＝前年底以前，1～12 去年，13～24 看的那年）
STAGE = lambda y: f'IF({y}=看年月,1,IF({y}>年零,2,3))'                  # 1 看的这个月、2 今年前几个月、3 以前年度（先挡掉 0 和以后的）


YMOF = lambda d: f'YEAR({d})*100+MONTH({d})'
IDX = lambda d: f'(YEAR({d})*12+MONTH({d}))'
PKEY = lambda side, dx: f'({side}*10^6+IF({dx}=0,9999,{dx}))'             # 往来键：第几边（1 应收 2 应付…）＋第几个单位（9999＝没登记）


# ---------- 取数表里常用的几种公式栏（行业的取数表也用）
def col_dz(*ks, k='dz'):
    """对账单要不要列这一行：ks＝这张表的往来键栏"""
    return (k, '对账', 'f', lambda v, r: 'IF(OR(' + ','.join(f'{v[x]}=对_键' for x in ks) + f'),IF(AND(对_键>0,{v["ym"]}>{OPEN},{v["rq"]}>=对_起,{v["rq"]}<=对_止),{v["rq"]}*10^5+{RW},0),0)')


def col_zd(zx='zx', k='zd'):
    """账户明细要不要列这一行（zx＝账户序）"""
    return (k, '账户明细', 'f', lambda v, r: f'IF(OR({v["ym"]}=0,{v[zx]}=0,{v[zx]}<>明_户,{v["rq"]}<明_起,{v["rq"]}>明_止),0,{v["rq"]}*10^5+{RW})')


def col_pz(am='je', on='', k='pz'):
    """一行一张凭证：看的那个月、金额不是 0（on＝另外的条件）"""
    return (k, '逐笔凭证', 'f', lambda v, r: f'IF(OR({v["ym"]}<>看年月,{v[am]}=0{"," + on.format(**v) if on else ""}),0,{v["rq"]}*10^5+{RW})')


def col_zk(zx='zx'):
    """账户的科目码"""
    return ('zk', '账户科目', 'f', lambda v, r: f'IF({v[zx]}=0,0,INDEX(账户码,{v[zx]}))')


def col_ak(side, k='ak', dx='dx', on='{zx}>0'):
    """往来键：on 成立（例如选了账户）就不进往来"""
    return (k, '往来键', 'f', lambda v, r: f'IF(OR({v["ym"]}=0{"," + on.format(**v) if on else ""}),0,{PKEY(side, v[dx])})')


ACC_ = lambda k, src, cols: [(x if x[0] != k else (k, '累计', 'f', (lambda c: lambda v, r: f'N(${c}{r - 1})+{v[src]}')(CL(i + 2)))) for i, x in enumerate(cols)]      # 累计栏


def bases(bk, more=()):
    """取_基础。more：行业自己的 [(名称, 基础资料的键, 't'/'n'/函数(来源, 栏位, 行))]"""
    ws = bk.hidden('取_基础', '取数表：基础资料（逐格引用录入本），右边是几个计数栏'); at = {}; c = 1; km = lambda s: f'IFERROR(INDEX({bk.src(LK, "$L$5:$L$" + str(4 + len(KM)))},MATCH({s}&"",{bk.src(LK, "$K$5:$K$" + str(4 + len(KM)))},0)),0)'
    head(ws, 'A4', '序')
    for i in range(max(BN.values())):
        ws[f'A{T0 + i}'].value = i + 1
    items = [('科编表', '科编', 't'), ('科名表', '科名', 't'), ('账户表', '账户', 't'), ('账户码', '账型', lambda s, at, r: chain([(f'{s}="{t}"', str(k)) for t, k in ACCODE.items()], str(CASH))), ('账户期初', '账期初', 'n'), ('账户币', '账币键', 'n'), ('账户原', '账原', 'n'), ('币名表', '币种', 't'), ('币工', '币工', 'n'), ('币折', '币折键', 'n'), ('类别表', '类别', 't'), ('类别属性', '属性', 't'), ('类别码', '类键', 'n'), ('单位表', '单位', 't'), ('单位类', '单类', 't'), ('单位币', '单币键', 'n')]
    items += ([('对象表', '对象', 't'), ('对象备', '象备', 't')] if OBJ else []) + [('员工表', '员工', 't'), ('员工岗位', '岗位', 't')] + ([('仓库表', '仓库', 't')] if N_WH else []) + ([('货品表', '货品', 't'), ('货品类', '货类', 't'), ('货品单位', '货单', 't'), ('货品低', '货低', 'n'), ('货品码', '货归键', 'n')] if STOCK else []) + list(more)
    for name, k, kind in items:
        c += 1; L = at[name] = CL(c); head(ws, f'{L}4', name)
        for r in range(T0, T0 + BN[k]):
            s = bk.src(JC, f'${B[k]}{r}'); ws[f'{L}{r}'].value = f'=TRIM({s}&"")' if kind == 't' else (f'=N({s})' if kind == 'n' else '=' + kind(s, at, r))
        bk.name(name, f'取_基础!${L}${T0}:${L}${T0 + BN[k] - 1}')
    L = at['参数'] = CL(c + 1); head(ws, f'{L}4', '参数')
    for i, (k, p) in enumerate(P_.items()):
        s = bk.src(JC, f'$B${p[0]}'); txt = k in P_LIST or isinstance(p[2], str); ws[f'{L}{T0 + i}'].value = f'={s}&""' if txt else f'=N({s})'; bk.name({'启用': '启用日', '公司': '公司名'}.get(k, '参_' + k), f'取_基础!${L}${T0 + i}')
    bk.base, bk.next = at, c + 2
    for i, (n, k, t0) in enumerate((('选矿', '对象表', '="全部矿山"'), ('选币', '币名表', '=参_本位币'), ('选折', '币名表', None))):      # 下拉名单：最上面多一个
        c = bk.next; bk.next += 1; L = CL(c); head(ws, f'{L}4', n); m = bk.wb.defined_names[k].attr_text.split('$')[-1]; q = 0
        if t0:
            ws[f'{L}{T0}'].value = t0; q = 1
        z = int(m) + q; [setattr(ws[f'{L}{T0 + j + q}'], 'value', f'={at[k]}{T0 + j}&""') for j in range(int(m) - T0 + 1)]; rg = f'取_基础!${L}$5:${L}${z}'; bk.name(n, f'取_基础!${L}$5:INDEX({rg},MAX(1,IFERROR(LOOKUP(1,0/({rg}<>""),ROW({rg}))-4,1)))')
    for n, k in [('选账户', '账户表'), ('选单位', '单位表')] + ([('选对象', '对象表')] if OBJ else []) + ([('选仓库', '仓库表')] if N_WH else []):
        pick_name(bk, n, k)
    # 汇率：左边照币种、日期排好的（录入本排的）；积分＝汇率×天数一路累计，用来算一个月的平均
    ws = bk.hidden('_汇率', '每种外币：每个月月底的汇率（看的那年和前一年）、每个月的平均汇率'); h = T0 + N_HL - 1; Kc, Rc, Sc = (f'$A${T0}:$A${h}', f'$B${T0}:$B${h}', f'$C${T0}:$C${h}')
    for i, t in enumerate(['排好的键', '汇率', '积分', '算几笔'], 1):
        head(ws, (4, i), t)
    for r in range(T0, h + 1):
        ws[f'A{r}'].value, ws[f'B{r}'].value = (f'=N({bk.src(JC, "$" + B[k] + str(r))})' for k in ('汇序键', '汇值键')); ws[f'C{r}'].value = 0 if r == T0 else f'=IF(OR(A{r}>=9E+15,INT(A{r}/10^6)<>INT(A{r - 1}/10^6)),0,C{r - 1}+B{r - 1}*(A{r}-A{r - 1}))'; ws[f'D{r}'].value = f'=IF(A{r}>=9E+15,0,1)' if r == T0 else f'=IF(OR(A{r}>=9E+15,A{r}=A{r - 1}),0,1)'
    at_ = lambda cy, d: f'IFERROR(IF(INT(LOOKUP({cy}*10^6+{d},{Kc})/10^6)={cy},LOOKUP({cy}*10^6+{d},{Kc},{Rc}),0),0)'; bk.rate_at = lambda cy, d: f'IF({cy}=0,1,' + at_(cy, d).replace('$A$', '_汇率!$A$').replace('$B$', '_汇率!$B$') + ')'
    ws['E4'].value, ws['F4'].value = '第几种', '第几格'                    # 月底汇率：第 0 格＝前年 12 月，1～12 去年，13～24 看的那年
    for p in range(25):
        c = CL(7 + p); ws[f'{c}3'].value = f'=DATE(年度-1,{p}+1,0)'; ws[f'{c}4'].value = p
    for i in range(1, 8):
        r = T0 + i - 1; ws[f'E{r}'].value = i; ws[f'F{r}'].value = f'=IF({i}>{N_BZ},"没登记的币种",INDEX(币名表,{min(i, N_BZ)}))'
        for p in range(25):
            c = CL(7 + p); ws[f'{c}{r}'].value = f'=IF({c}$3<启用日,0,{at_(f"$E{r}", f"{c}$3")})'
    bk.name('汇_底', f'_汇率!$G$5:$AE$11'); bk.name('汇_名', '_汇率!$F$5:$F$11')
    # 平均汇率：每个月一行、每种外币一栏（当月登一次就用它；两次以上照天数加权，月初到第一次之前用上个月的；没登用最近一次的）
    for i, t in enumerate(['第几个月', '月初', '下月初'] + [f'平均{i}' for i in range(1, N_BZ + 1)] + [f'月底{i}' for i in range(1, N_BZ + 1)]):
        head(ws, (4, 34 + i), t)
    M0, M1, M2 = CL(34), CL(35), CL(36)
    for m in range(1, N_YUE + 1):
        r = 4 + m; ws[f'{M0}{r}'].value = m if m == 1 else f'={M0}{r - 1}+1'; ws[f'{M1}{r}'].value = f'=DATE(INT((启序+{M0}{r}-1)/12),MOD(启序+{M0}{r}-1,12)+1,1)'; ws[f'{M2}{r}'].value = f'=DATE(YEAR({M1}{r}),MONTH({M1}{r})+1,1)'; a, z = f'${M1}{r}', f'${M2}{r}'
        for i in range(1, N_BZ + 1):
            key = lambda d: f'{i}*10^6+{d}'; n0, n1 = f'COUNTIF({Kc},"<"&{key(a)})', f'COUNTIF({Kc},"<"&{key(z)})'; I_ = lambda d: f'(LOOKUP({key(d)},{Kc},{Sc})+LOOKUP({key(d)},{Kc},{Rc})*({key(d)}-LOOKUP({key(d)},{Kc})))'
            fst = f'(INDEX({Kc},{n0}+1)-{i}*10^6)'; s0 = f'IF({at_(i, a)}>0,{a},{fst})'
            ws[f'{CL(36 + i)}{r}'].value = f'=IF(SUMIFS({Kc.replace("A", "D")},{Kc},">="&{key(a)},{Kc},"<"&{key(z)})<2,{at_(i, f"({z}-1)")},({I_(z)}-{I_(s0)})/({z}-{s0}))'; ws[f'{CL(36 + N_BZ + i)}{r}'].value = f'={at_(i, f"({z}-1)")}'
    bk.name('汇_均', f'_汇率!${CL(37)}$5:${CL(36 + N_BZ)}${4 + N_YUE}'); bk.name('汇_月底', f'_汇率!${CL(37 + N_BZ)}$5:${CL(36 + 2 * N_BZ)}${4 + N_YUE}')
    # 期初
    ws = bk.hidden('取_期初', '取数表：期初数据（逐格引用录入本【期初数据】）'); X = ocols()
    for k, *_ in QKM:
        ws[f'A{QR[k]}'].value = k; ws[f'B{QR[k]}'].value = f'=N({bk.src(QC, "$B" + str(QR[k]))})'
    for i, k in enumerate(['dx'] + QW + QF + ['折' + t for t in QW]):
        L = CL(4 + i); head(ws, f'{L}4', k); bk.name(f'期_{k}', f'取_期初!${L}$5:${L}${4 + N_WQ}')
        for r in range(T0, T0 + N_WQ):
            ws[f'{L}{r}'].value = f'=N({bk.src(QC, "$" + X["单序"] + str(r))})' if k == 'dx' else f'=IF($D{r}=0,0,N({bk.src(QC, "$" + X[k] + str(r))}))'


def pick_name(bk, n, k):
    """给下拉用：名称表里有字的那一段"""
    c = bk.base[k]; m = bk.wb.defined_names[k].attr_text.split('$')[-1]; rg = f'取_基础!${c}$5:${c}${m}'; bk.name(n, f'取_基础!${c}$5:INDEX({rg},MAX(1,IFERROR(LOOKUP(1,0/({rg}<>""),ROW({rg}))-4,1)))')


def dates(bk):
    ws = bk.hidden('_算', '日期：看哪一年哪一月（首页选，空着＝最近一次录的月份）'); pres = [PRE[s] for s in LEDGERS if s not in (XP, JP, GD)]
    S = [('末录日', f'MAX(启用日,43831,{",".join(p + "_rq" for p in pres)}{"".join("," + d for d in getattr(bk, "days", []))})'), ('年度', 'IF(N(首页!$C$4)>=2000,首页!$C$4,YEAR(末录日))'), ('看月', 'IF(AND(N(首页!$C$5)>=1,N(首页!$C$5)<=12),首页!$C$5,IF(年度=YEAR(末录日),MONTH(末录日),12))'), ('月初', 'DATE(年度,看月,1)'), ('月末', 'DATE(年度,看月+1,0)'), ('年初', 'DATE(年度,1,1)'), ('年零', '年度*100'), ('看年月', '年度*100+看月'), ('启序', 'YEAR(启用日)*12+MONTH(启用日)-1'), ('看序', '年度*12+看月-启序'), ('末序', f'MIN({N_YUE},YEAR(末录日)*12+MONTH(末录日)-启序)')] + list(getattr(bk, 'vars', []))
    for i, (n, f) in enumerate(S, 3):
        ws[f'A{i}'].value, ws[f'B{i}'].value = n, '=' + f; bk.name(n, f'_算!$B${i}')


def core_std(bk, caps):
    """标准几张表的取数、总账来源、往来来源、逐笔凭证、对账单、账户明细"""
    n, z, f, t = 'n', 'z', 'f', 't'; ym, rq = ('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'); cost = {k for k in PLC if k not in INC and k != 50}; cash = set(CASHES); allk = {k for _, k in KM} - {XFER}; ox = [('ox', '对象序', z, 'ox')]
    has = lambda sh: 'ox' in C.get(sh, {}); O = lambda sh: ox if has(sh) else []
    for sh in (FY, ZJ, JH, GZ, GD, FL):
        has(sh) and bk.ox.add(PRE[sh])
    I = lambda p, c: lambda j: f'INDEX({p}_{c},{j})'; unit = lambda p, c='dx', no='"没登记的单位"': lambda j: f'IF(INDEX({p}_{c},{j})=0,{no},INDEX(单位表,{m1(f"INDEX({p}_{c},{j})")}))'; bk.unit = unit
    cat = lambda p, no: lambda j: f'IF(INDEX({p}_lb,{j})=0,"{no}",INDEX(类别表,{m1(f"INDEX({p}_lb,{j})")}))'; objn = lambda p: (lambda j: f'IF(INDEX({p}_ox,{j})=0,"",INDEX(对象表,{m1(f"INDEX({p}_ox,{j})")}))') if p in bk.ox else (lambda j: '""'); bk.objn = objn
    acc = lambda p, c='zx': (lambda j: f'INDEX(账户码,{m1(f"INDEX({p}_{c},{j})")})', lambda j: f'INDEX(账户表,{m1(f"INDEX({p}_{c},{j})")})'); K_ = lambda k: lambda j: str(k)
    # 费用
    costf = {CK_, XK_, ZJG, ZX_, YJ_} | {x for x in cost if x not in (34, 35, 36)}
    mirror(bk, '取_费用', '费', FY, caps[FY], [ym, rq, ('zy', '摘要', t, '摘要'), ('lb', '类别序', z, 'lb'), ('cm', '费用码', z, 'gm'), ('je', '金额', z, '折'), ('yj', '原币', z, '金额'), ('sl', '数量', z, '数量'), ('dx', '单位序', z, 'dx'), ('zx', '账户序', z, 'zx')] + O(FY) + [
        ('fj', '付出去', f, lambda v, r: f'-{v["je"]}'), ('fy', '付出去原币', f, lambda v, r: f'-{v["yj"]}'), col_zk(), ('hk', '应付键', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["zx"]}>0),0,{AP})'), col_ak(2), col_zd(), col_dz('ak'), col_pz()] + getattr(bk, 'more', {}).get(FY, []))
    bk.gl += [('费', 'cm', 'je', 1, costf), ('费', 'zk', 'je', -1, cash), ('费', 'hk', 'je', -1, {AP})]; bk.pty[2].append(('费', 'ak', 'je', 1, '增', 'yj')); bk.biz.append(('费', 'fj', '费用登记付的钱', '支', 'fy')); bk.inv[2].append(('费', 'je', 'dx'))
    bk.vsrc.append(dict(p='费', sheet=FY, am='je', zy=lambda j: f'TRIM({cat("费", "费用")(j)}&" "&INDEX(费_zy,{j}))', d=(I('费', 'cm'), objn('费')), c=(lambda j: f'IF(INDEX(费_zx,{j})=0,{AP},{acc("费")[0](j)})', lambda j: f'IF(INDEX(费_zx,{j})=0,{unit("费")(j)},{acc("费")[1](j)})')))
    bk.dz.append(dict(p='费', up='yj', zu='je', zy=lambda j: f'{cat("费", "费用")(j)}&" "&INDEX(费_zy,{j})')); bk.mx.append(dict(p='费', k='费_zd', cat=cat('费', '没选类别'), zy=lambda j: f'INDEX(费_zy,{j})', who=unit('费', no='""'), dn='je', yd='yj'))
    # 资金
    fx = bool(FX); jb = 'jb' if fx else 'je'; side = lambda v, val, no='0': chain([(f'{v["gm"]}={x["k"]}', val(s, x)) for s, x in SIDES.items()], no)
    mirror(bk, '取_资金', '资', ZJ, caps[ZJ], [ym, rq, ('zy', '摘要', t, '摘要'), ('sr', '收入', z, '本收' if fx else '收入'), ('zc', '支出', z, '本支' if fx else '支出'), ('dw', '单位', t, '单位'), ('zx', '账户序', z, 'zx'), ('gm', '归码', z, 'gm'), ('sx', '属性', z, 'sx'), ('lb', '类别序', z, 'lb'), ('dx', '单位序', z, 'dx'), ('dh', '对方账户', z, 'dz')] + O(ZJ) + ([('hc', '汇兑差额', z, '汇差'), ('ys', '原币收', z, '收入'), ('yz', '原币支', z, '支出'), ('yn', '原币收减支', f, lambda v, r: f'ROUND({v["ys"]}-{v["yz"]},2)'), ('cz', '转入原币', z, 'cz'), ('pc', '冲的币种', z, 'pc'), ('wy', '冲的原币', z, 'wy')] if fx else []) + [
        ('je', '收减支', f, lambda v, r: f'ROUND({v["sr"]}-{v["zc"]},2)'), ('dj', '转进对方账户', f, lambda v, r: f'IF({v["dh"]}=0,0,-{v[jb]})')] + ([('jb', '对方科目金额', f, lambda v, r: f'ROUND({v["je"]}-{v["hc"]},2)'), ('hk', '汇兑科目', f, lambda v, r: f'IF({v["hc"]}=0,0,50)')] if fx else []) + [col_zk(), ('gk', '对方科目', f, lambda v, r: f'IF({v["ym"]}=0,0,IF({v["gm"]}={XFER},IF({v["dh"]}=0,{OP_},INDEX(账户码,{m1(v["dh"])})),IF({v["gm"]}=0,{OP_},{v["gm"]})))'),
        ('ak', '往来键', f, lambda v, r: f'IF({v["ym"]}=0,0,{side(v, lambda s, x: PKEY(s, v["dx"]))})'), ('jj', '对账单减少', f, lambda v, r: f'IF({v["ak"]}=0,0,{side(v, lambda s, x: ("" if x["s"] > 0 else "-") + v["wy"])})'), ('j2', '对账单减少折', f, lambda v, r: f'IF({v["ak"]}=0,0,{side(v, lambda s, x: ("" if x["s"] > 0 else "-") + v[jb])})'), ('gx', '工资币', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["gm"]}<>{WG},{v["pc"]}<1),0,{v["pc"]})'), col_zd(), col_zd('dh', 'ze'), col_dz('ak'), col_pz()] + ([col_pz('hc', k='ph')] if fx else []) + getattr(bk, 'more', {}).get(ZJ, []))
    bk.gl += [('资', 'zk', 'je', 1, cash), ('资', 'gk', 'je', -1, allk | cash)] + ([('资', 'gk', 'hc', 1, allk | cash), ('资', 'hk', 'hc', -1, {50})] if fx else [])
    for s, x in SIDES.items():
        bk.pty[s].append(('资', 'ak', jb, -x['s'], '收', 'wy'))
    bk.vsrc.insert(0, dict(p='资', sheet=ZJ, am='je', flip=1, zy=lambda j: f'IF(INDEX(资_zy,{j})<>"",INDEX(资_zy,{j}),{cat("资", "没写摘要、类别")(j)})', d=acc('资'), c=(I('资', 'gk'), lambda j: f'IF(INDEX(资_dh,{j})>0,INDEX(账户表,{m1(f"INDEX(资_dh,{j})")}),INDEX(资_dw,{j}))')))
    if fx:                                                          # 汇兑差额另外一张：赚＝借 对方科目 贷 汇兑损益，亏＝反过来（bk.flip）
        bk.vsrc.insert(1, dict(p='资', sheet=ZJ, am='hc', pz='资_ph', zy=lambda j: '"汇兑差额 "&' + f'INDEX(资_zy,{j})', d=(I('资', 'gk'), lambda j: f'IF(INDEX(资_dh,{j})>0,INDEX(账户表,{m1(f"INDEX(资_dh,{j})")}),INDEX(资_dw,{j}))'), c=(K_(50), lambda j: '""')))
    bk.dz.append(dict(p='资', dn='jj', zd='j2', zy=lambda j: f'IF(INDEX(资_zy,{j})<>"",INDEX(资_zy,{j}),{cat("资", "")(j)})'))
    bk.mx = [dict(p='资', k='资_zd', cat=cat('资', '没选类别'), zy=I('资', 'zy'), who=lambda j: f'IF(INDEX(资_dh,{j})>0,INDEX(账户表,{m1(f"INDEX(资_dh,{j})")}),INDEX(资_dw,{j}))', up='sr', dn='zc', **({'yu': 'ys', 'yd': 'yz'} if fx else {})), dict(p='资', k='资_ze', cat=lambda j: '"内部转账"', zy=I('资', 'zy'), who=acc('资')[1], up='dj', **({'yu': 'cz'} if fx else {}))] + bk.mx
    STOCK and core_stock(bk, caps, O(JH), unit, objn, cost)
    # 工资
    at = [('zt', WAGE['auto'].replace('\n', ''), z, '自提')] if WAGE['auto'] else []
    mirror(bk, '取_工资', '薪', GZ, caps[GZ], ACC_('qn', 'qf', [ym, rq, ('wx', '员工序', z, 'wx'), ('yt', '用途码', z, 'yt'), ('dg', '底薪', z, '底'), ('jj', '计件加班', z, '计件')] + at + [('bt', '补贴', z, '补贴'), ('kk', '扣款', z, '扣款'), ('yf', '应发', z, '应发'), ('gs', '个人社保', z, '个'), ('ge', '个税', z, '个税'), ('sf', '实发', z, '实发'), ('qs', '公司社保', z, '公'), ('zo', '总成本(工资的币种)', z, '总额'), ('zc', '总成本', z, '折'), ('cy', '币种', z, 'cy'), ('tu', '个税折', z, 'tu'), ('bu', '社保折', z, 'bu'), ('su', '实发折', z, 'su'), ('rt', '汇率', z, 'rt')] + O(GZ) + [
        ('gk', '费用码', f, lambda v, r: f'IF({v["ym"]}=0,0,IF({v["yt"]}=0,{C_ADM},{v["yt"]}))'), ('wk', '应付薪酬码', f, lambda v, r: f'IF({v["ym"]}=0,0,{WG})'), ('tk', '个税码', f, lambda v, r: f'IF({v["tu"]}=0,0,{TX})'), ('yw', '应付薪酬', f, lambda v, r: f'ROUND({v["zc"]}-{v["tu"]},2)'), ('jz', '计件折', f, lambda v, r: f'ROUND({v["jj"]}*{v["rt"]},2)'), ('qf', '本月', f, lambda v, r: f'IF({v["ym"]}=看年月,1,0)'), ('qn', '累计', f, None)]))
    yt = set(YT_YG.values()) | {C_ADM}; bk.gl += [('薪', 'gk', 'zc', 1, yt), ('薪', 'wk', 'yw', -1, {WG}), ('薪', 'tk', 'tu', -1, {TX})]
    assets(bk, caps[GD], O(GD)); bk.gl += [('固', 'fk', 'yv', -1, {AP}), ('固', 'fz', 'yv', -1, {ZJG})]; bk.pty[2].append(('固', 'ak', 'yv', 1, '增', 'yj')); bk.inv[2].append(('固', 'yv', 'dx', 'fk')); bk.dz.append(dict(p='固', up='yj', zu='yv', zy=lambda j: f'"买设备 "&INDEX(固_mc,{j})', sl=I('固', 'sl')))
    bk.vsrc.append(dict(p='固', sheet=GD, am='yv', zy=lambda j: f'"购入 "&INDEX(固_mc,{j})', d=(I('固', 'lx'), I('固', 'mc')), c=(lambda j: f'IF(INDEX(固_fk,{j})>0,{AP},{ZJG})', lambda j: f'IF(INDEX(固_fk,{j})>0,{unit("固")(j)},"")')))
    # 其他分录
    jd = lambda up, am='wy': lambda v, r: 'IF({0}=0,0,'.format(v['dz']) + '+'.join(f'IF(AND({v[a]}=对_键,{v[c]}={x["k"]}),{v[am]},0)' for x in SIDES.values() for a, c in ([('aj', 'jm')] if (x['s'] > 0) == up else [('ad', 'dm')])) + ')'
    mirror(bk, '取_分录', '分', FL, caps[FL], [ym, rq, ('zy', '摘要', t, '摘要'), ('je', '金额', z, '金额'), ('jm', '借码', z, 'jm'), ('dm', '贷码', z, 'dm'), ('dx', '单位序', z, 'dx'), ('wy', '原币', z, 'wy')] + O(FL) + [(k, '往来键', f, lambda v, r, m=m: f'IF({v["ym"]}=0,0,' + chain([(f'{v[m]}={x["k"]}', PKEY(s, v['dx'])) for s, x in SIDES.items()], '0') + ')') for k, m in (('aj', 'jm'), ('ad', 'dm'))] + [col_dz('aj', 'ad'), ('zj', '增加', f, jd(True)), ('zs', '减少', f, jd(False)), ('z1', '增加折', f, jd(True, 'je')), ('z2', '减少折', f, jd(False, 'je')), col_pz()])
    bk.gl += [('分', 'jm', 'je', 1, allk), ('分', 'dm', 'je', -1, allk)]
    for s, x in SIDES.items():
        a, b = ('aj', 'ad') if x['s'] > 0 else ('ad', 'aj'); bk.pty[s] += [('分', a, 'je', 1, '增', 'wy'), ('分', b, 'je', -1, '收', 'wy')]
    bk.dz.append(dict(p='分', up='zj', dn='zs', zu='z1', zd='z2', zy=I('分', 'zy'), bz='"其他分录"')); bk.vsrc.append(dict(p='分', sheet=FL, am='je', zy=I('分', 'zy'), d=(I('分', 'jm'), unit('分', no='""')), c=(I('分', 'dm'), unit('分', no='""'))))
    if INV:
        for sh, p in ((XP, '销'), (JP, '票')):
            mirror(bk, f'取_{sh[:2]}', p, sh, caps[sh], [ym, rq, ('dx', '单位序', z, 'dx'), ('je', '金额', z, '额'), ('se', '税额', z, '税'), ('hj', '价税合计', z, '计')])


def core_stock(bk, caps, O, unit, objn, cost):
    n, z, f, t = 'n', 'z', 'f', 't'; EX, WI, N_ = EXTRA, WIPS, bool(N_WH); I = lambda p, c: lambda j: f'INDEX({p}_{c},{j})'; hp = lambda j: f'INDEX(货品表,{m1(f"INDEX(进_hx,{j})")})'
    code = lambda v: v['cg']; cost = cost | {k for _, k in COSTK}
    mirror(bk, '取_进货', '进', JH, caps[JH], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('tp', '类型', z, 'tp'), ('dx', '单位序', z, 'dx'), ('dn', '单号', t, '单号'), ('hx', '货品序', z, 'hx')] + [('w1', '仓库序', z, 'w1')] + ([('w2', '调到仓库', z, 'w2')] if '调到' in C[JH] else []) + [('qs', '结存数量', z, '结数')] + [('sl', '数量', z, '数量'), ('je', '进货金额', z, '金额'), ('yj', '进货原币', z, 'yj'), ('cg', '用在哪里', z, 'cg'), ('cx', '出去成本', z, 'cx')] + ([('fj', '附加费原币', z, '附加'), ('fz', '附加费折', z, 'fz'), ('d2', '附加费付给谁', z, 'd2')] if EX else []) + ([('lz', '用料转入', z, 'lz'), ('wo', '加工单', z, 'wo')] if WI else []) + ([('yk', '调出成本', z, '成本')] if '调到' in C[JH] else []) + O + [
        ('dq', '数量变化', f, lambda v, r: f'IF({v["tp"]}=0,0,CHOOSE({v["tp"]},1,1,-1,-1,1,-1,0,-1,1,0)*{v["sl"]})'), ('qx', '不够', f, lambda v, r: f'IF({v["qs"]}<-0.00001,1,0)'),
        ('jk', '进货科目', f, lambda v, r: f'IF({v["ym"]}=0,0,IF({v["tp"]}=10,{code(v)},{STK}))'), ('gk', '应付码', f, lambda v, r: f'IF(OR({v["tp"]}=2,{v["tp"]}=3,{v["tp"]}=10),{AP},0)'), ('ck', '成本码', f, lambda v, r: f'IF({v["cx"]}=0,0,IF({v["tp"]}=8,{WIP if WI else 0},{code(v)}))'), ('ak', '往来键', f, lambda v, r: f'IF({v["gk"]}=0,0,{PKEY(2, v["dx"])})'), col_dz('ak'), col_pz('je', '{gk}=0')] +
        ([('fe', '附加费(算)', f, lambda v, r: v['fz']), ('fk', '附加应付码', f, lambda v, r: f'IF({v["fe"]}=0,0,{AP})'), ('a2', '附加往来键', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["fj"]}=0,{v["tp"]}=1,{v["tp"]}=4,{v["tp"]}=5,{v["tp"]}=7,{v["tp"]}=8),0,{PKEY(2, v["d2"])})'), col_dz('a2', k='z2'), col_pz('fe', k='p2')] if EX else []) + ([('wk', '在产品码', f, lambda v, r: f'IF({v["lz"]}=0,0,{WIP})')] if WI else []) + [('iv', '金额变化', f, lambda v, r: f'IF({v["tp"]}=10,0,' + (f'IF({v["tp"]}=6,-{v["yk"]},' if 'yk' in v else '') + f'ROUND({v["je"]}-{v["cx"]}' + (f'+{v["fe"]}' if EX else '') + (f'+{v["lz"]}' if WI else '') + ',2)' + (')' if 'yk' in v else '') + ')')] + getattr(bk, 'more', {}).get(JH, []))
    bk.gl += [('进', 'jk', 'je', 1, {STK} | cost), ('进', 'gk', 'je', -1, {AP}), ('进', 'jk', 'cx', -1, {STK}), ('进', 'ck', 'cx', 1, cost | ({WIP} if WI else set()))] + ([('进', 'jk', 'fe', 1, {STK} | cost), ('进', 'fk', 'fe', -1, {AP})] if EX else []) + ([('进', 'jk', 'lz', 1, {STK}), ('进', 'wk', 'lz', -1, {WIP})] if WI else [])
    bk.pty[2] += [('进', 'ak', 'je', 1, '增', 'yj')] + ([('进', 'a2', 'fe', 1, '增', 'fj')] if EX else []); bk.inv[2] += [('进', 'je', 'dx', 'gk')] + ([('进', 'fe', 'd2')] if EX else [])
    zy = lambda t: lambda j: f'IF(INDEX(进_tp,{j})=3,"退货 ","{t} ")&{hp(j)}'
    bk.vsrc.append(dict(p='进', sheet=JH, am='je', zy=zy('采购'), d=(I('进', 'jk'), lambda j: hp(j) + (f'&IF(INDEX(进_tp,{j})=10," "&{objn("进")(j)},"")' if OBJ else '')), c=(lambda j: str(AP), unit('进')))); bk.dz.append(dict(p='进', up='yj', zu='je', zy=zy('买'), dh=I('进', 'dn'), sl=lambda j: f'IF(INDEX(进_tp,{j})=3,-1,1)*INDEX(进_sl,{j})', dj=lambda j: f'IF(INDEX(进_sl,{j})=0,0,ABS(INDEX(进_yj,{j})/INDEX(进_sl,{j})))'))
    if EX:
        ft_ = lambda j: f'IF(INDEX(进_tp,{j})=9,"加工费 ","运费等 ")&{hp(j)}'; bk.vsrc.append(dict(p='进', sheet=JH, am='fe', pz='进_p2', zy=ft_, d=(I('进', 'jk'), hp), c=(lambda j: str(AP), unit('进', 'd2')))); bk.dz.append(dict(p='进', k='进_z2', up='fj', zu='fe', zy=ft_, dh=I('进', 'dn'), sl=I('进', 'sl')))


def assets(bk, cap, O=()):
    """取_固资：每件资产折旧到去年底、这一年每个月底"""
    cum = lambda T: lambda v, r: f'IF({v["ym"]}=0,0,IF({v["fa"]}=1,{v["yt"]}+IF(OR({v["cs"]}=0,{v["cs"]}>{N_CZ},{T}<=启序),0,INDEX(折_累,(MIN({N_YUE},{T}-启序)-1)*{N_CZ}+{m1(v["cs"])})),MIN({v["ke"]},{v["yt"]}+{v["yz"]}*MAX(0,MIN({T},IF({v["zd"]}=0,10^6,{IDX(v["zd"])}))-{v["qi"]}))))'; f = 'f'
    g = [('ym', '购入年月', 'n', 'ym'), ('rq', '购入日期', 'z', '日期'), ('mc', '名称', 't', '名称'), ('lb', '类别', 't', '类别'), ('sl', '数量', 'z', '数量'), ('yv', '原值折', 'z', '折'), ('yj', '原值原币', 'z', '原值'), ('fa', '按产量', 'z', 'fa'), ('ly', '在建转入', 'z', 'ly'), ('cl', '自填储量', 'z', '储量'), ('dx', '单位序', 'z', 'dx'), ('cz', '残值率', 'z', '残值'), ('ms', '月数', 'z', '月数'), ('y0', '已提(录)', 'z', '已提'), ('ut', '用途码', 'z', 'yt'), ('lx', '科目', 'z', 'lx'), ('zd', '处置日期', 'z', '处置'), ('yz', '月折旧', 'z', '月折')] + list(O) + [
         ('zp', '处置年月', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["zd"]}<启用日),0,{YMOF(v["zd"])})'), ('yt', '启用前已提', f, lambda v, r: f'IF({v["ym"]}={OPEN},{v["y0"]},0)'), ('ke', '最多提到', f, lambda v, r: f'IF({v["ym"]}=0,0,MAX({v["yt"]},ROUND({v["yv"]}*(1-{v["cz"]}),2)))'), ('qi', '从哪个月后起提', f, lambda v, r: f'IF({v["ym"]}=0,0,IF({v["ym"]}={OPEN},{IDX("启用日")}-1,{IDX(v["rq"])}))'),
         ('cs', '按产量提的第几个', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["fa"]}=0,{v["ox"]}=0),0,COUNTIFS({v["fa"].replace(str(r), "$4")}:{v["fa"]},1,{v["ym"].replace(str(r), "$4")}:{v["ym"]},">0",{v["ox"].replace(str(r), "$4")}:{v["ox"]},">0"))'), ('fk', '应付码', f, lambda v, r: f'IF(AND({v["ym"]}>{OPEN},{v["ly"]}=0),{AP},0)'), ('fz', '在建转入', f, lambda v, r: f'IF(AND({v["ym"]}>{OPEN},{v["ly"]}=1),{ZJG},0)'), ('ak', '应付键', f, lambda v, r: f'IF({v["fk"]}=0,0,{PKEY(2, v["dx"])})'), ('zc', '处置时已提', f, lambda v, r: f'IF({v["zp"]}=0,0,{cum(IDX(v["zd"]))(v, r)})'), col_dz('ak'), col_pz('yv', '{ym}={OPEN}'.replace('{OPEN}', str(OPEN)))]
    g += [('n1', '满月几个', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["fa"]}=1,{v["yz"]}<=0),0,INT(({v["ke"]}-{v["yt"]})/{v["yz"]}))'), ('s1', '第几个月起', f, lambda v, r: f'{v["qi"]}-启序+1'), ('s2', '第几个月止', f, lambda v, r: f'IF({v["n1"]}=0,-1,MIN({v["qi"]}+{v["n1"]},IF({v["zd"]}=0,10^6,{IDX(v["zd"])}))-启序)'), ('wm', '尾数第几个月', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["fa"]}=1,{v["yz"]}<=0),0,IF({v["qi"]}+{v["n1"]}+1>IF({v["zd"]}=0,10^6,{IDX(v["zd"])}),0,{v["qi"]}+{v["n1"]}+1-启序))'), ('wz', '尾数', f, lambda v, r: f'IF({v["wm"]}=0,0,ROUND({v["ke"]}-{v["yt"]}-{v["n1"]}*{v["yz"]},2))'), ('qk', '矿和用途', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["fa"]}=1),0,{v["ox"]}*100+{v["ut"]})')]
    g += [(f'd{m}', f'{m}月止累计', f, cum(f'(年度*12+{m})')) for m in range(13)]
    g += [('j1', '本月折旧', f, lambda v, r: 'CHOOSE(看月,' + ','.join(f'{v[f"d{m}"]}-{v[f"d{m - 1}"]}' for m in range(1, 13)) + ')'), ('j2', '本年折旧', f, lambda v, r: 'CHOOSE(看月,' + ','.join(f'{v[f"d{m}"]}-{v["d0"]}' for m in range(1, 13)) + ')'),
          ('qf', '列出来', f, lambda v, r: f'IF(AND({v["ym"]}>0,{v["ym"]}<=看年月,OR({v["zp"]}=0,{v["zp"]}>年零)),1,0)'), ('qn', '累计', f, None)]
    mirror(bk, '取_固资', '固', GD, cap, ACC_('qn', 'qf', g))


def cond(p, w, y='ym'):
    """SUMIFS 的期间条件：'o' 期初、'p' 以前年度、1～12 这一年的那个月"""
    return {'o': f'{p}_{y},{OPEN}', 'p': f'{p}_{y},">{OPEN}",{p}_{y},"<"&年零'}.get(w, f'{p}_{y},年零+{w}')


def ledger_gl(bk):
    """_账：科目码 × （期初、以前年度、12 个月、年初、期末、本月、本年）"""
    ks = list(CODES); ws = bk.hidden('_账', '每个科目：借方是正数、贷方是负数'); bk.NK, bk.pos = len(ks), {k: i + 5 for i, k in enumerate(ks)}
    for i, t in enumerate(['码', '科目', '期初', '以前年度'] + [f'{m}月' for m in range(1, 13)] + ['年初', '期末', '本月', '本年'], 1):
        head(ws, (4, i), t)
    for m in range(1, 13):
        ws.cell(3, 4 + m).value = m
    sign_in = [(k, n, 1 if k in (OR_, WIP) else next((x['s'] for x in XBS if x['k'] == k), -1)) for n, kind, _, k, how in QKM if kind == 'in' or how == '矿'] + [(WG, '没发的外币工资', -1)]
    hs = lambda k, p: f'SUMIF(汇_码,{k},汇_差{p})'
    def reval(k, w):
        """月底调汇：外币的户，cum 差（资产借、负债贷）；50＝反过来全部"""
        if w == 'o':
            return []
        ks_ = [q for q in REVK if q == k] if k != 50 else list(REVK); s = lambda q: ('+' if (REVK[q] > 0) == (k != 50) else '-')
        return [f'{s(q)}{hs(q, 12)}' for q in ks_] if w == 'p' else [f'{s(q)}({hs(q, 12 + w)}-{hs(q, 11 + w)})' for q in ks_]
    def dep(key, K, w):
        return f'SUMIF(固_{key},{K},固_yt)' if w == 'o' else f'(SUMIF(固_{key},{K},固_d0)-SUMIF(固_{key},{K},固_yt))' if w == 'p' else f'(SUMIF(固_{key},{K},固_d{w})-SUMIF(固_{key},{K},固_d{w - 1}))'
    for k in ks:
        r = bk.pos[k]; ws[f'A{r}'].value, ws[f'B{r}'].value = k, CODES[k]; K = f'$A{r}'
        for c, w in [('C', 'o'), ('D', 'p')] + [(CL(4 + m), m) for m in range(1, 13)]:
            t = [f'{"+" if s > 0 else "-"}SUMIFS({p}_{am},' + ('' if isinstance(key, int) else f'{p}_{key},{K},') + f'{cond(p, w)})' for p, key, am, s, codes in bk.gl if k in codes and not (w == 'o' and p not in bk.opens)]      # 期初只有进货领用的「期初库存」（行业的表有期初行就加进 bk.opens）
            t += reval(k, w)
            if k in (FA, *NETS):
                t += [f'+SUMIFS(固_yv,固_lx,{K},{cond("固", w)})'] + ([] if w == 'o' else [f'-SUMIFS(固_yv,固_lx,{K},{cond("固", w, "zp")})'])
            if k in (AD, *NETS):
                q = FA if k == AD else k; t += [f'-{dep("lx", q, w)}'] + ([] if w == 'o' else [f'+SUMIFS(固_zc,固_lx,{q},{cond("固", w, "zp")})'])
            if k in set(YT_GD.values()) | {C_ADM} and w != 'o':
                t += [f'+{dep("ut", K, w)}']
            if k == C_LOSS and w != 'o':
                t += [f'+SUMIFS(固_yv,{cond("固", w, "zp")})-SUMIFS(固_zc,{cond("固", w, "zp")})']
            if w == 'o':
                if k in CASHES:
                    t += [f'+SUMIF(账户码,{K},账户期初)']
                t += [f'{"+" if s > 0 else "-"}取_期初!$B${QR[n]}' for q, n, s in sign_in if q == k]
                t += [f'{"+" if x["s"] > 0 else "-"}SUM(期_折{x["t"]})' for x in SIDES.values() if x['k'] == k]
            ws[f'{c}{r}'].value = f'=ROUND({"".join(t).lstrip("+") or "0"},2)'
        ws[f'Q{r}'].value = f'=ROUND(C{r}+D{r},2)'; ws[f'R{r}'].value = f'=ROUND(Q{r}+T{r},2)'; ws[f'S{r}'].value = f'=INDEX(E{r}:P{r},看月)'; ws[f'T{r}'].value = f'=ROUND(SUMIF($E$3:$P$3,"<="&看月,E{r}:P{r}),2)'


def gd(bk, k, col):
    """_账 里某个科目的一格。col：C 期初 D 以前年度 E～P 1～12 月 Q 年初 R 期末 S 本月 T 本年"""
    return f'_账!${col}${bk.pos[k]}'


def pl_expr(d, f):
    """利润表一行：f(码)＝借正贷负的数"""
    one = lambda s, k: ('-' if (k in INC) == (s == '+') else '+') + f(k)
    return one('+', d) if isinstance(d, int) else ''.join(one(x[0], int(x[1:])) for x in d)


REVK = {**{k: 1 for k in CASHES}, WG: -1, **{x['k']: x['s'] for x in SIDES.values()}}      # 会有外币的科目：资产 1、负债 -1


def reval_table(bk):
    """_调汇：每个外币户一行（前面是账户，再来是各种外币的应付工资，再来是外币往来单位），25 格＝前年底、去年 12 个月、看的那年 12 个月。
    原币余额、账面（没调汇前的本位币）、差＝ROUND(原币×月底汇率,2)－账面。这个月的调汇＝这个月的差－上个月的差。没汇率、原币又不是 0 的不调。"""
    ws = bk.hidden('_调汇', '月底调汇：每个外币户的原币余额、账面、差额（25 格：前年底、去年 12 个月、看的那年 12 个月）'); n = bk.hu0 + N_HU; z = T0 + n - 1; Y0, B0_, D0, V0 = 8, 34, 60, 86
    for i, t in enumerate(['第几户', '科目码', '币种', '哪一边', '单位', '名称', '正负'], 1):
        head(ws, (4, i), t)
    for p in range(25):
        for a, t in ((Y0, '原'), (B0_, '账'), (D0, '差'), (V0, '值')):
            head(ws, (4, a + p), f'{t}{p}')
        ws.cell(3, Y0 + p).value = p; bk.name(f'汇_差{p}', f'_调汇!${CL(D0 + p)}${T0}:${CL(D0 + p)}${z}')
    bk.name('汇_码', f'_调汇!$B${T0}:$B${z}'); bk.name('汇_币', f'_调汇!$C${T0}:$C${z}'); bk.name('汇_户', f'_调汇!$F${T0}:$F${z}'); bk.name('汇_原', f'_调汇!${CL(Y0)}${T0}:${CL(Y0 + 24)}${z}'); bk.name('汇_账', f'_调汇!${CL(B0_)}${T0}:${CL(B0_ + 24)}${z}'); bk.name('汇_差', f'_调汇!${CL(D0)}${T0}:${CL(D0 + 24)}${z}'); bk.name('汇_值', f'_调汇!${CL(V0)}${T0}:${CL(V0 + 24)}${z}'); bk.name('汇_正', f'_调汇!$G${T0}:$G${z}')
    ak = lambda p, k, cy: bk.key(p, k + '窗', '哪一户×第几格', lambda v, r: f'IF(OR({v["ym"]}=0,{v[k]}=0),0,IF({cy(v)}=0,0,{v[k]}*100+{WIN(v["ym"])}))'); acy = lambda k: lambda v: f'INDEX(账户币,{m1(v[k])})'; one_ = lambda k: lambda v: v[k]; ucy = lambda k: lambda v: f'IF(MOD({v[k]},10^6)=9999,0,INDEX(单位币,MOD({v[k]},10^6)))'
    A_ = [('资', ak('资', 'zx', acy('zx')), 'yn', 'je', 1), ('资', ak('资', 'dh', acy('dh')), 'cz', 'dj', 1)] + [(p, ak(p, 'zx', acy('zx')), yj, fj, 1) for p, fj, _, _, yj in bk.biz]
    W_ = [('薪', ak('薪', 'cy', one_('cy')), 'sf', 'su', 1), ('资', ak('资', 'gx', one_('gx')), 'wy', 'jb', 1)]
    P_S = {s: [(p, ak(p, key, ucy(key)), yj, am, g, bk.pty_at1[s, p, key]) for p, key, am, g, w, yj in bk.pty[s]] for s in SIDES}
    for i in range(n):
        r = T0 + i; cell_ = lambda a, p: f'{CL(a + p)}{r}'; kind = 0 if i < N_ACC else 1 if i < bk.hu0 else 2; ws[f'A{r}'].value = i + 1
        if kind == 0:
            ws[f'B{r}'].value = f'=IF(OR(INDEX(账户表,{i + 1})="",INDEX(账户币,{i + 1})=0),0,INDEX(账户码,{i + 1}))'; ws[f'C{r}'].value = f'=IF($B{r}=0,0,INDEX(账户币,{i + 1}))'; ws[f'F{r}'].value = f'=IF($B{r}=0,"",INDEX(账户表,{i + 1}))'; ws[f'G{r}'].value = 1; K, op = f'{i + 1}*100', (f'INDEX(账户原,{i + 1})', f'INDEX(账户期初,{i + 1})'); src = [(x, '') for x in A_]
        elif kind == 1:
            j = i - N_ACC + 1; ws[f'C{r}'].value = j; ws[f'B{r}'].value = f'=IF(COUNTIF(薪_cy,{j})+COUNTIF(资_gx,{j})' + (f'+(INDEX(币工,{j})<>0)' if j <= N_BZ else '') + f'=0,0,{WG})'; ws[f'F{r}'].value = f'=IF($B{r}=0,"","应付工资（"&INDEX(汇_名,{j})&"）")'; ws[f'G{r}'].value = -1; K, op = f'{j}*100', ((f'INDEX(币工,{j})', f'INDEX(币折,{j})') if j <= N_BZ else ('0', '0')); src = [(x, '') for x in W_]
        else:
            h = i - bk.hu0 + 1; at = bk.pty_at; tot = lambda s: f'_往来!${at[s, "户"]}$3'
            ws[f'D{r}'].value = f'=IF({h}>户_共,0,' + ''.join(f'IF({h}<={tot(s)},{s},' for s in SIDES) + '0' + ')' * (len(SIDES) + 1); D_c, E_c = f'$D{r}', f'$E{r}'; ws[f'E{r}'].value = f'=IF({D_c}=0,0,' + chain([(f'{D_c}={s}', f'MATCH({h},户_{s},0)') for s in SIDES], '0') + ')'
            ws[f'B{r}'].value = f'=IF({D_c}=0,0,' + chain([(f'{D_c}={s}', str(x['k'])) for s, x in SIDES.items()], '0') + ')'; ws[f'C{r}'].value = f'=IF({D_c}=0,0,INDEX(往_币,{m1(E_c)}))'; ws[f'F{r}'].value = f'=IF({D_c}=0,"",INDEX(往_名,{m1(E_c)}))'; ws[f'G{r}'].value = f'=IF({D_c}=0,0,' + chain([(f'{D_c}={s}', str(x['s'])) for s, x in SIDES.items()], '0') + ')'
        for p in range(25):
            for a, col, o in ((Y0, 2, 0), (B0_, 3, 1)):
                if kind < 2:
                    t = ''.join(f'+SUMIF({x[1]},{K}+{CL(Y0 + p)}$3,{x[0]}_{x[col]})' for x, _ in src); f0 = op[o]
                else:
                    pick = lambda s: ''.join(f'{"+" if x[4] > 0 else "-"}IF(INDEX(_往来!${x[5]}${T0}:${x[5]}${T0 + N_DW},{E_c})=0,0,SUMIF({x[1]},({s}*10^6+{E_c})*100+{CL(Y0 + p)}$3,{x[0]}_{x[col]}))' for x in P_S[s]).lstrip('+')
                    t = '+' + chain([(f'{D_c}={s}', pick(s)) for s in SIDES], '0'); f0 = chain([(f'{D_c}={s}', f'SUMIF(期_dx,{E_c},期_{"折" if o else ""}{x["t"]})') for s, x in SIDES.items()], '0')
                ws[cell_(a, p)].value = f'=IF($B{r}=0,0,ROUND({f0 if p == 0 else cell_(a, p - 1)}{t},2))'
            y, b, d = cell_(Y0, p), cell_(B0_, p), cell_(D0, p); rt = f'INDEX(汇_底,$C{r},{p + 1})'
            ws[d].value = f'=IF($B{r}=0,0,IF({y}=0,-{b},IF({rt}<=0,0,ROUND({y}*{rt},2)-{b})))'; ws[cell_(V0, p)].value = f'=ROUND({b}+{d},2)'


def by_side(f, var='应_边'):
    """按选的是哪一边挑公式"""
    s = list(SIDES); return ''.join(f'IF({var}={i},{f(i)},' for i in s[:-1]) + f(s[-1]) + ')' * (len(s) - 1)


def parties(bk):
    """每个往来单位：每一边（应收：正＝对方欠我；应付：正＝我欠对方）的年初、期末；右边是【应收应付】选的那一边。
    来源表先把「第几边第几个单位 × 哪一段时间」算成一栏键，这里每一格只看那一栏"""
    ws = bk.hidden('_往来', '每个往来单位一行；最后一行是没登记的单位'); last = T0 + N_DW; head(ws, 'A4', '序'); head(ws, 'B4', '单位'); c = 3; at = {}; mv = {}
    when = {'期': ('{0}_ym,看年月', '{0}_ym,">"&年零,{0}_ym,"<"&看年月', '{0}_ym,">0",{0}_ym,"<="&年零'), '龄': tuple(f'{{0}}_ym,">{OPEN}",{{0}}_rq,"<="&月末{z},{{0}}_rq,">"&月末-{z_}' for z, z_ in (('', 30), ('-30', 60), ('-60', 90)))}
    per = lambda p, key: bk.key(p, key + '期', '往来键×时间', lambda v, r: f'IF(OR({v[key]}=0,{v["ym"]}<=0,{v["ym"]}>看年月),0,{v[key]}*10+{STAGE(v["ym"])})')
    age = lambda p, key: bk.key(p, key + '龄', '往来键×几天', lambda v, r: f'IF(OR({v[key]}=0,{v["ym"]}<={OPEN},{v["rq"]}>月末,{v["rq"]}<=月末-90),0,{v[key]}*10+IF({v["rq"]}>月末-30,1,IF({v["rq"]}>月末-60,2,3)))')
    at1 = {}                                                         # 每个来源：这个单位第一次出现在第几行（跟看哪个月没关系，没有的就不用加）
    am_y = lambda q: q[5]
    def one(s, i, n, by, p, key, am):
        if p not in bk.tab:                                         # 行业自己排的取数表（没用 mirror，加不了栏）：照条件加
            return f'SUMIFS({p}_{am},{p}_{key},{s}*10^6+$A{i},{when["期" if by is per else "龄"][n - 1].format(p)})'
        return some(by(p, key), f'({s}*10^6+$A{i})*10+{n}', f'{p}_{am}', f'${at1[s, p, key]}{i}')
    def part(s, i, n, kind=None, by=per):
        """第 s 边、_往来第 i 行、第 n 段时间：增（或收）的合计；kind 不写＝全部（减少的是负数）"""
        return ''.join(('+' if g > 0 else '-') + one(s, i, n, by, p, key, yj) for p, key, am, g, w, yj in bk.pty[s] if kind in (None, w)) or '+0'
    for s in SIDES:
        for e in (0, 1):
            L = at[s, e] = CL(c); c += 1; head(ws, f'{L}4', SIDES[s]['t'] + ('末' if e else '初') + '(本位币)'); bk.name(f'往_{s}_{e}', f'_往来!${L}${T0}:${L}${last}')
            L = at[s, e + 2] = CL(c); c += 1; head(ws, f'{L}4', SIDES[s]['t'] + ('末' if e else '初') + '(原币)'); bk.name(f'原_{s}_{e}', f'_往来!${L}${T0}:${L}${last}')
        L = at[s, '户'] = CL(c); c += 1; head(ws, f'{L}4', SIDES[s]['t'] + '第几户'); bk.name(f'户_{s}', f'_往来!${L}${T0}:${L}${last}')
    L = at['币'] = CL(c); c += 1; head(ws, f'{L}4', '币种'); bk.name('往_币', f'_往来!${L}${T0}:${L}${last}'); bk.pty_at = at
    X = {k: CL(c + 1 + i) for i, k in enumerate('初 末 增 收 月增 月收 s30 s60 s90 a30 a60 a90 a99 键 折初 折末'.split())}; c += 18
    for k, L in X.items():
        head(ws, f'{L}4', k); bk.name(f'看_{k}', f'_往来!${L}${T0}:${L}${last}')
    L = at['逾'] = CL(c); c += 1; head(ws, f'{L}4', '客户过了账期还欠的(原币)'); bk.name('往_逾', f'_往来!${L}${T0}:${L}${last}'); L = at['逾折'] = CL(c); c += 1; head(ws, f'{L}4', '折本位币'); bk.name('往_逾折', f'_往来!${L}${T0}:${L}${last}')
    for s in SIDES:                                                 # 每一边：这个月、今年前几个月，增、收各一栏
        for k in ('增1', '增2', '收1', '收2'):
            mv[s, k] = CL(c); head(ws, f'{CL(c)}4', SIDES[s]['t'] + k); c += 1
    for s in SIDES:
        for p, key in dict.fromkeys((x[0], x[1]) for x in bk.pty[s] if x[0] in bk.tab):
            at1[s, p, key] = CL(c); head(ws, f'{CL(c)}4', '第一次在第几行'); c += 1
            for r in range(T0, last + 1):
                ws[f'{at1[s, p, key]}{r}'].value = f'=IF($B{r}="",0,{first(f"{p}_{key}", f"{s}*10^6+$A{r}")})'
    bk.pty_at1 = at1
    for r in range(T0, last):
        ws[f'A{r}'].value = r - 4; ws[f'B{r}'].value = f'=INDEX(单位表,$A{r})&""'; ws[f'{at["币"]}{r}'].value = f'=INDEX(单位币,$A{r})'
    ws[f'A{last}'].value, ws[f'B{last}'].value = 9999, '（单位没登记）'; ws[f'{at["币"]}{last}'].value = 0; bk.hu0 = N_ACC + 7
    for s in SIDES:                                                 # 到这一边为止一共几户外币往来（放在表头上面那格，下一边接着编）
        at[s, '合'] = at[s, '户']; ws[f'{at[s, "户"]}3'].value = f'=MAX({at[s, "户"]}{T0}:{at[s, "户"]}{last}' + (f',{at[s - 1, "户"]}3)' if s > 1 else ')')
    bk.name('户_共', f'_往来!${at[max(SIDES), "户"]}$3'); bk.name('往_名', f'_往来!$B${T0}:$B${last}')
    for r in range(T0, last + 1):
        x = {k: f'${L}{r}' for k, L in X.items()}; on = lambda f: f'=IF($B{r}="",0,{f})'; m = lambda s, k: f'${mv[s, k]}{r}'
        for s in SIDES:
            for k, kind, n in (('增1', '增', 1), ('增2', '增', 2), ('收1', '收', 1), ('收2', '收', 2)):
                ws[f'{mv[s, k]}{r}'].value = on(part(s, r, n, kind).lstrip('+') if kind == '增' else '-(' + part(s, r, n, kind).lstrip('+') + ')')
            cy = f'${at["币"]}{r}'; H = f'${at[s, "户"]}{r}'; up_ = f'{at[s, "户"]}${T0 - 1}:{at[s, "户"]}{r - 1}'; 
            ws[H.replace('$', '')].value = f'=IF(OR($B{r}="",{cy}=0),0,IF(IF(SUMIF(期_dx,$A{r},期_{SIDES[s]["t"]})<>0,1,0)+{"+".join(f"${at1[s, p, key]}{r}" for p, key in dict.fromkeys((x[0], x[1]) for x in bk.pty[s]))}=0,0,MAX(0,{f"{at[s - 1, '合']}$3" if s > 1 else 0},{up_})+1))'
            for e_, p_ in ((0, '13'), (1, '13+看月')):
                ws[f'{at[s, e_]}{r}'].value = on(f'IF({cy}=0,${at[s, e_ + 2]}{r},IF(OR({H}=0,{H}>{N_HU}),0,INDEX(汇_值,{H}+{bk.hu0},{p_})))')
            ws[f'{at[s, 2]}{r}'].value = on(f'ROUND(SUMIF(期_dx,$A{r},期_{SIDES[s]["t"]}){part(s, r, 3)},2)'); ws[f'{at[s, 3]}{r}'].value = on(f'ROUND(${at[s, 2]}{r}+{m(s, "增1")}+{m(s, "增2")}-{m(s, "收1")}-{m(s, "收2")},2)')
        lt = ''.join(('+' if g > 0 else '-') + f'SUMIFS({p}_{yj},{p}_{key},10^6+$A{r},{p}_ym,">{OPEN}",{p}_rq,"<="&月末,{p}_rq,">"&月末-INDEX(单位期,$A{r}))' for p, key, am, g, w, yj in bk.pty[1] if w == '增').lstrip('+')
        ws[f'{at["逾"]}{r}'].value = '=0' if r == last else on(f'IF(OR(INDEX(单位期,$A{r})<=0,${at[1, 3]}{r}<=0),0,ROUND(MAX(0,${at[1, 3]}{r}-MAX(0,{lt})),2))')
        ws[f'{at["逾折"]}{r}'].value = f'=IF(${at["逾"]}{r}=0,0,ROUND(${at["逾"]}{r}*IF({cy}=0,1,INDEX(汇_底,{m1(cy)},13+看月)),2))'
        for k, f in (('初', by_side(lambda s: f'${at[s, 2]}{r}')), ('末', by_side(lambda s: f'${at[s, 3]}{r}')), ('折初', by_side(lambda s: f'${at[s, 0]}{r}')), ('折末', by_side(lambda s: f'${at[s, 1]}{r}')), ('增', f'ROUND({by_side(lambda s: m(s, "增1") + "+" + m(s, "增2"))},2)'), ('收', f'ROUND({x["初"]}+{x["增"]}-{x["末"]},2)'), ('月增', f'ROUND({by_side(lambda s: m(s, "增1"))},2)'), ('月收', f'ROUND({by_side(lambda s: m(s, "收1"))},2)')):
            ws[f'{X[k]}{r}'].value = on(f)
        for k, n, f in (('s30', 1, ''), ('s60', 2, x['s30'] + '+'), ('s90', 3, x['s60'] + '+')):      # 30 天内、60 天内、90 天内增加的（一段一段接着加）
            ws[f'{X[k]}{r}'].value = on(f'IF({x["末"]}<=0,0,{f}{by_side(lambda s: "(" + part(s, r, n, "增", age).lstrip("+") + ")")})')
        ws[f'{X["a30"]}{r}'].value = f'=ROUND(MAX(0,MIN({x["末"]},{x["s30"]})),2)'; ws[f'{X["a60"]}{r}'].value = f'=ROUND(MAX(0,MIN({x["末"]},{x["s60"]})-{x["a30"]}),2)'; ws[f'{X["a90"]}{r}'].value = f'=ROUND(MAX(0,MIN({x["末"]},{x["s90"]})-{x["a30"]}-{x["a60"]}),2)'
        ws[f'{X["a99"]}{r}'].value = f'=ROUND(MAX(0,{x["末"]})-{x["a30"]}-{x["a60"]}-{x["a90"]},2)'; ws[f'{X["键"]}{r}'].value = f'=IF(AND({x["初"]}=0,{x["末"]}=0,{x["增"]}=0,{x["收"]}=0),"",{x["折末"]}-({RW})/10^6)'


def bs_table(bk):
    """_资负：B 栏年初、C 栏期末"""
    ws = bk.hidden('_资负', '资产负债表项目：年初、期末'); R = {t: T0 + i for i, t in enumerate(ASSETS_ + LIABS)}; bk.bs = R; head(ws, 'B4', '年初'); head(ws, 'C4', '期末'); xb = {x['t']: x for x in XBS}
    for t, r in R.items():
        ws[f'A{r}'].value = t
    for e, c in ((0, 'B'), (1, 'C')):
        bal = lambda k: gd(bk, k, 'R' if e else 'Q')
        T = {'货币资金': lambda: '+'.join(bal(k) for k in CASHES), '其他应收款': lambda: f'MAX(0,{bal(OR_)})+MAX(0,{bal(OP_)})', '存货': lambda: bal(STK), '在产品（加工中）': lambda: bal(WIP), '其他流动资产（预缴税费）': lambda: f'MAX(0,{bal(TX)})', '固定资产原价': lambda: bal(FA), '减：累计折旧': lambda: f'-{bal(AD)}', '长期待摊费用': lambda: bal(LT), '无形资产': lambda: bal(IA),
             '短期借款': lambda: f'-{bal(SB)}', '应付职工薪酬': lambda: f'-{bal(WG)}', '应交税费': lambda: f'MAX(0,-{bal(TX)})', '其他应付款': lambda: f'MAX(0,-{bal(OP_)})+MAX(0,-{bal(OR_)})', '长期借款': lambda: f'-{bal(LB_)}', '实收资本': lambda: f'-{bal(CAP_)}',
             '未分配利润': lambda: f'取_期初!$B${QR["未分配利润"]}-({"+".join(bal(k) for k in PLC)})-{bal(DIV)}'}
        for s, x in SIDES.items():
            if x.get('neg'):
                T[x['pos']], T[x['neg']] = (lambda s=s: f'SUMIF(往_{s}_{e},">0")'), (lambda s=s: f'-SUMIF(往_{s}_{e},"<0")')
            else:
                T[x['pos']] = lambda x=x: ('' if x['s'] > 0 else '-') + bal(x['k'])
        T.update({t: (lambda x=x: ('' if x['s'] > 0 else '-') + bal(x['k'])) for t, x in xb.items()})
        for t, r in R.items():
            ws[f'{c}{r}'].value = '=ROUND(' + (SUMS_[t](lambda x: f'{c}{R[x]}') if t in SUMS_ else T[t]()) + ',2)'


def build_core(bk, biz, caps=None):
    caps = {**CAP, **(caps or {})}; bk.caps = caps; bk.more = biz.more(bk) if hook(biz, 'more') else {}
    bases(bk, biz.bases(bk) if hook(biz, 'bases') else ()); core_std(bk, caps); hook(biz, 'core') and biz.core(bk, caps)
    assert len(bk.biz) == len(CASHIN), ('bk.biz 有的（直接进账户的），lay 的 cash= 也要有，不然【资金流水】的账户余额少算', bk.biz, CASHIN); assert set(bk.mir) == set(LEDGERS), ('这几张录入表还没有取数表', set(LEDGERS) - set(bk.mir)); dates(bk); hook(biz, 'grid') and biz.grid(bk); ledger_gl(bk); parties(bk); reval_table(bk); bs_table(bk)
