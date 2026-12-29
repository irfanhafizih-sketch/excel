"""报表本看得见的表里，各套模板都一样的那几张。黄色格子可以选（公司、期间……），其他都是公式。"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string as CI
from kit_r import *
from kit_r import SUMS_
from sty import *

RED = Font(color='FFC00000', bold=True); WARN = PatternFill(bgColor='FFFFD7D7')
CUR = 'C00000'
PERIOD = '"本月,本年累计"'
BAL = '#,##0.00;[Red]-#,##0.00;0.00'
CNT = '0;[Red]-0;"-"'
RATE = '0.0%;[Red]-0.0%;"-"'
N_ZM = 600                                                                  # 账户明细最多列几笔


def lab(ws, a, t):
    return put(ws, a, t, h='center', bold=True, bg=SUB)


def choose(ws, a, v=None, src=None, fmt=None, show=True):
    c = put(ws, a, v, fmt, 'center', True, IN, CUR, size=11)
    if src:
        dv(ws, a, src, show)
    return c


def num(ws, a, v, fmt=MON, bold=False, bg=None, color=None):
    return put(ws, a, v, fmt, 'right', bold, bg, color)


def bar(ws, r, a, b, t, bg=BLUE):
    for i in range(CI(a), CI(b) + 1):
        ws.cell(r, i).fill = bg
    put(ws, f'{a}{r}', t, bold=True, size=11, color='FFFFFF', bg=bg, box=False); ws.row_dimensions[r].height = 22


def dim(ws, rng, key):
    """没有名称的空行：横线不显示"""
    ws.conditional_formatting.add(rng, FormulaRule(formula=[key if '=' in key else f'{key}=""'], font=Font(color='FFFFFFFF')))


def say(ws, a, f, **kw):
    """提示、核对那种一句话"""
    put(ws, a, f, **{**dict(bold=True, box=False), **kw}); marks(ws, a)


def first_co(i=1):
    return f'=INDEX(公司全,{i})'


def aux(ws, col, items):
    """右边藏起来的几格：[(标签, 公式)]，回传位置"""
    n = CL(CI(col) + 1); out = []
    for i, (t, f) in enumerate(items, 1):
        ws[f'{col}{i}'].value, ws[f'{n}{i}'].value = t, f; out.append(f'${n}${i}')
    hide(ws, col, n)
    return out


def total(ws, r, cols, a, b, fmt=MON):
    for c in cols:
        num(ws, f'{c}{r}', f'=ROUND(SUM({c}{a}:{c}{b}),2)', fmt, True, SUB, CUR)


CO = lambda a: f'=IF({a}="",0,IFERROR(MATCH({a},公司全,0),0))'                  # 第几家；合计＝家数＋1；没选对＝0
WHO = lambda x: f'=IF({x}={NC + 1},">0",{x})'                                # SUMIFS 的条件：选合计就是全部公司
LOW = lambda a: f'=IF({a}="本年累计",年零+1,看年月)'                             # 期间从哪个年月开始
IN_ = lambda p, lo: f'{p}_ym,">="&{lo},{p}_ym,"<="&看年月'
BE = lambda p, lo: f'{p}_ym,">0",{p}_ym,"<"&{lo}'
AT = lambda p, m: f'{p}_ym,年度*100+{m}'
UNIT = '年度&"年"&看月&"月　单位：元"'
SPAN = lambda s: f'年度&"年"&IF({s}="本月",看月&"月",IF(看月=1,"1月","1～"&看月&"月"))&"　单位：元"'
NAME_ = lambda x: f'IF({x}=0,"※ 没选对公司",IF({x}={NC + 1},"{CN}合计",INDEX(公司全称,MIN({NC},{x}))))'


def merged(ws, n, r0, srcs, col, cnt, rows=4):
    """几张取数表里挑出来的行（键＝日期×10^5＋第几行，不要的是 0）按日期合起来排。回传：第几张表、第几行 两栏"""
    c0 = CI(col); L = [CL(c0 + i) for i in range(len(srcs))]; Z, T, J = (CL(c0 + len(srcs) + i) for i in range(3))
    for c, s in zip(L, srcs):
        ws[f'{c}{rows}'].value = s; ws[f'{c}{rows + 1}'].value = f'=COUNTIF({s},">0")'
    for k in range(1, n + 1):
        r = r0 + k - 1
        for d, (c, s) in enumerate(zip(L, srcs), 1):
            y = f'LARGE({s},{c}${rows + 1}-{k - 1})'; ws[f'{c}{r}'].value = f'=IF({k}>{c}${rows + 1},"",INT({y}/10^5)*10^6+{d * 10 ** 5}+MOD({y},10^5))'
        ws[f'{Z}{r}'].value = f'=IF({k}>{cnt},0,SMALL(${L[0]}${r0}:${L[-1]}${r0 + n - 1},{k}))'; ws[f'{T}{r}'].value = f'=MOD(INT(${Z}{r}/10^5),10)'; ws[f'{J}{r}'].value = f'=MOD(${Z}{r},10^5)'
    hide(ws, *L, Z, T, J)
    return Z, T, J


def balance(bk, extra=''):
    R, A, B_ = bk.bs, bk.bs_a, bk.bs_l; c0 = 8
    ws = sheet(bk.wb, '资产负债表', '资产负债表', f'黄色格子选公司（或合计）。左边是选的那一家，可以直接打印；右边是{CN}放在一起看。{extra}', [31, 16, 16, 27, 16, 16, 2.5, 31] + [16] * (NC + 1), '1F4E79')
    lab(ws, 'A3', '选公司 →'); choose(ws, 'B3', first_co(), '公司全'); x, = aux(ws, CL(c0 + NC + 3), [('公司序', CO('$B$3'))])
    say(ws, 'C3', f'="编制单位："&{NAME_(x)}'); put(ws, 'F3', '=TEXT(月末,"yyyy年m月d日")&"　单位：元"', h='right', box=False, bold=True)
    for a, t in zip('ABCDEF', ('资产', '期末余额', '年初余额', '负债和所有者权益', '期末余额', '年初余额')):
        head(ws, f'{a}4', t)
    ws.row_dimensions[4].height = 24; last = 4 + max(len(A), len(B_))
    S = lambda t, e: f'=IF({x}=0,0,INDEX(_资负!${bk.bcol(1, e)}{R[t]}:${bk.bcol(NC + 1, e)}{R[t]},{x}))'
    for items, (a, b, c) in ((A, 'ABC'), (B_, 'DEF')):
        for i, t in enumerate(items):
            r = last if i == len(items) - 1 else 5 + i; s = t in SUMS_; bg = SUB if s else None
            put(ws, f'{a}{r}', t, bold=s, bg=bg, indent=0 if s else 1); num(ws, f'{b}{r}', S(t, 1), bold=s, bg=bg); num(ws, f'{c}{r}', S(t, 0), bold=s, bg=bg)
        for r in range(4 + len(items), last):
            for q in (a, b, c):
                put(ws, f'{q}{r}', None) if ws[f'{q}{r}'].value is None else None
    say(ws, f'A{last + 1}', f'=IF(ROUND(B{last}-E{last},2)=0,"✔ 期末平衡","※ 期末不平衡，差 "&TEXT(B{last}-E{last},"#,##0.00"))&"　"&IF(ROUND(C{last}-F{last},2)=0,"✔ 年初平衡","※ 年初不平衡，差 "&TEXT(C{last}-F{last},"#,##0.00"))', color='30561E')
    H = CL(c0); head(ws, f'{H}4', f'{CN}对照（期末）', GREEN)
    for i in range(1, NC + 2):
        head(ws, f'{CL(c0 + i)}4', f'=INDEX(公司全,{i})', GREEN)
    for k, t in enumerate(A + B_):
        r = 5 + k; s = t in SUMS_; bg = SUB if s else None; put(ws, f'{H}{r}', t, bold=s, bg=bg, indent=0 if s else 1)
        for i in range(1, NC + 2):
            num(ws, f'{CL(c0 + i)}{r}', f'=_资负!{bk.bcol(i, 1)}{R[t]}', bold=s or i > NC, bg=bg or (AUTO if i > NC else None))
    put(ws, f'{H}{5 + len(A) + len(B_)}', '合计那一栏，公司之间互相欠的钱已经抵掉。', size=9, color='8B5E00', box=False)
    ws.freeze_panes = 'A5'
    return f'$A$1:$F${last + 1}'


def income(bk):
    cmp_ = 5; m0 = cmp_ + 2 * (NC + 1) + 1                                    # 对照、12 个月从第几栏开始
    ws = sheet(bk.wb, '利润表', '利润表', f'黄色格子选公司（或合计）。中间是{CN}对照，右边是这一年每个月的数。收入、成本、费用都是含税金额。', [34, 16, 16, 2.5] + [15] * (2 * NC + 2) + [2.5] + [14] * 12, '1F4E79')
    lab(ws, 'A3', '选公司 →'); choose(ws, 'B3', first_co(), '公司全'); x, = aux(ws, CL(m0 + 13), [('公司序', CO('$B$3'))])
    put(ws, 'C3', None, box=False); say(ws, 'D3', f'={NAME_(x)}&"　"&{UNIT}')
    G = [('B', '本月', x, 'S'), ('C', '本年累计', x, 'T')] + [(CL(cmp_ + i - 1), i, i, 'S') for i in range(1, NC + 2)] + [(CL(cmp_ + NC + i), i, i, 'T') for i in range(1, NC + 2)] + [(CL(m0 + m - 1), f'{m}月', x, CL(4 + m)) for m in range(1, 13)]
    head(ws, 'A4', '项目'); ws.row_dimensions[4].height = 32
    for j, (c, t, *_) in enumerate(G):
        head(ws, f'{c}4', t if isinstance(t, str) else f'="{"本月" if j < 3 + NC else "本年"}"&CHAR(10)&INDEX(公司全,{t})', GREEN if 2 <= j < 4 + 2 * NC else BLUE)
    row = {d[1]: 5 + i for i, d in enumerate(PL) if isinstance(d[1], int)}
    for i, (t, d, st_) in enumerate(PL):
        r = 5 + i; s = isinstance(d, list); bg = SUB if st_ == 1 else None; put(ws, f'A{r}', t.strip('　') if st_ else t, bold=s, bg=bg, indent=2 if st_ == 2 else 0)
        for c, t, who, col in G:
            t = str(t)
            if s:
                f = '=ROUND(' + ''.join(f'{q[0]}{c}{row[int(q[1:])]}' for q in d).lstrip('+') + ',2)'
            elif isinstance(who, int):
                f = '=' + pl_expr(d, lambda k: gd(bk, who, k, col)).lstrip('+')
            else:
                m = f'{t[:-1]}>看月' if t.endswith('月') and t[:-1].isdigit() else ''             # 选的月份以后空着：折旧会排到年底，不算进来
                f = f'=IF({f"OR({who}=0,{m})" if m else f"{who}=0"},0,{pl_expr(d, lambda k: gx(bk, who, k, col)).lstrip("+")})'
            num(ws, f'{c}{r}', f, bold=s, bg=bg)
    e = 5 + len(PL); T_ = [d[0] for d in PL]; rv, gm, np_ = 5, 5 + T_.index('　　毛利'), 4 + len(PL)
    for k, (t, q) in enumerate((('毛利率', gm), ('净利率', np_))):
        put(ws, f'A{e + k}', t, bold=True)
        for c, *_ in G:
            num(ws, f'{c}{e + k}', f'=IF({c}{rv}=0,0,{c}{q}/{c}{rv})', RATE)
    a, z = CL(m0), CL(m0 + 11)
    say(ws, f'A{e + 2}', f'=IF(ABS(SUM({a}{np_}:{z}{np_})-C{np_})<0.05,"✔ 十二个月加起来等于本年累计","※ 十二个月加起来跟本年累计差 "&TEXT(SUM({a}{np_}:{z}{np_})-C{np_},"#,##0.00"))', color='30561E')
    ws.freeze_panes = 'D5'; bk.pl_row = {t: 5 + i for i, t in enumerate(T_)}; bk.pl_ok = f'利润表!$A${e + 2}'
    return f'$A$1:${CL(cmp_ + 2 * NC + 1)}${e + 2}'


def funds(bk):
    """bk.biz：（取数表, 金额栏, 说明）——不经过【资金流水】、直接进账户的收款；这些表都有 zx 账户序、zc 账户公司、co 哪家的业绩"""
    ws = sheet(bk.wb, '资金汇总', '资金汇总 · 经营收支、投融资、内部转账分开', '内部转账是自己账户之间转钱（银行提现、平台打款到银行），不算收入、支出。', [25, 15, 15, 15, 15, 14, 14, 14, 14, 15], '806000')
    lab(ws, 'A3', '看哪一段 →'); choose(ws, 'B3', '本月', PERIOD); lab(ws, 'C3', '看哪家 →'); choose(ws, 'D3', first_co(NC + 1), '公司全'); put(ws, 'E3', '=' + SPAN('$B$3'), bold=True, box=False)
    lo, x, who, na = aux(ws, 'L', [('期间起', LOW('$B$3')), ('公司序', CO('$D$3')), ('哪家', None), ('几个账户', f'=MAX($Q$5:$Q${4 + N_ACC})')]); ws[who.replace('$', '')].value = WHO(x)
    H = ['', '期初余额', '经营收入\n(减退款)', '经营支出', '经营净额', '投融资收入', '投融资支出', '内部转入', '内部转出', '期末余额']
    def heads(r, t):
        for i, h in enumerate(H, 1):
            head(ws, (r, i), h or t, GOLD)
        ws.row_dimensions[r].height = 30
    def line(r, k, K, op, pre='', cd=None, bf=None):
        zx, bz, dh = K; cd = cd or (lambda p: IN_(p, lo)); bf = bf or (lambda p: BE(p, lo)); on = lambda f: f'=IF({pre},0,ROUND({f},2))' if pre else f'=ROUND({f},2)'
        z = lambda col, sx, c: f'SUMIFS(资_{col},资_{zx},{k},资_sx,{sx},{c("资")})'
        F = dict(B=f'{op}+SUMIFS(资_je,资_{zx},{k},{bf("资")})-SUMIFS(资_je,资_{dh},{k},{bf("资")})' + ''.join(f'+SUMIFS({p}_{am},{p}_{bz},{k},{bf(p)})' for p, am, _ in bk.biz), C=z('sr', '"<=1"', cd) + ''.join(f'+SUMIFS({p}_{am},{p}_{bz},{k},{cd(p)})' for p, am, _ in bk.biz), D=z('zc', '"<=1"', cd),
                 F=z('sr', 2, cd), G=z('zc', 2, cd), H=z('sr', 3, cd) + f'+SUMIFS(资_zc,资_{dh},{k},{cd("资")})', I=z('zc', 3, cd) + f'+SUMIFS(资_sr,资_{dh},{k},{cd("资")})')
        for c, f in F.items():
            num(ws, f'{c}{r}', on(f))
        num(ws, f'E{r}', f'=ROUND(C{r}-D{r},2)', bold=True); num(ws, f'J{r}', f'=ROUND(B{r}+E{r}+F{r}-G{r}+H{r}-I{r},2)', bold=True)
    KC_, KA = ('zo', 'zc', 'dc'), ('zx', 'zx', 'dh'); heads(4, '公司')
    for i in FR:
        put(ws, f'A{4 + i}', f'=INDEX(公司表,{i})', bold=True); line(4 + i, i, KC_, f'SUMIF(账户公司,{i},账户期初)')
    r = 5 + NC; lab(ws, f'A{r}', '合计'); total(ws, r, 'BCDEFGHIJ', 5, r - 1)
    say(ws, f'A{r + 1}', f'=IF(ROUND(H{r}-I{r},2)=0,"✔ 内部转入＝内部转出","※ 内部转入跟内部转出差 "&TEXT(H{r}-I{r},"#,##0.00")&"：有一笔内部转账没选转到哪个账户")', color='30561E')
    r += 3; bar(ws, r, 'A', 'J', f'="一、每个账户："&{NAME_(x)}', GOLD); heads(r + 1, '账户'); a0 = r + 2
    for i in range(1, N_ACC + 1):
        ws[f'Q{4 + i}'].value = f'=N(Q{3 + i})+IF(AND(INDEX(账户表,{i})<>"",OR({x}={NC + 1},INDEX(账户公司,{i})={x}),{x}>0),1,0)' if i > 1 else f'=IF(AND(INDEX(账户表,1)<>"",OR({x}={NC + 1},INDEX(账户公司,1)={x}),{x}>0),1,0)'
        q = a0 + i - 1; c = f'$P{q}'; ws[f'P{q}'].value = f'=IF({i}>{na},0,MATCH({i},$Q$5:$Q${4 + N_ACC},0))'
        put(ws, f'A{q}', f'=IF({c}=0,"",INDEX(账户表,{c}))'); line(q, c, KA, f'INDEX(账户期初,{c})', f'{c}=0')
    r = a0 + N_ACC; lab(ws, f'A{r}', '合计'); total(ws, r, 'BCDEFGHIJ', a0, r - 1); dim(ws, f'B{a0}:J{r - 1}', f'$A{a0}'); hide(ws, 'P', 'Q')
    r += 2; bar(ws, r, 'A', 'J', f'="二、"&年度&"年每个月："&{NAME_(x)}', GOLD); heads(r + 1, '月份'); m0 = r + 2
    for m in range(1, 13):
        q = r + 1 + m; put(ws, f'A{q}', f'{m}月', h='center'); line(q, who, KC_, f'SUMIF(账户公司,{who},账户期初)', f'OR({x}=0,{m}>看月)', lambda p: AT(p, m), lambda p: f'{p}_ym,">0",{p}_ym,"<"&(年度*100+{m})')
    r += 14; lab(ws, f'A{r}', '本年合计')
    for c in 'CDEFGHI':
        total(ws, r, c, m0, r - 1)
    num(ws, f'B{r}', f'=B{m0}', MON, True, SUB, CUR); num(ws, f'J{r}', f'=IF({x}=0,0,INDEX(J{m0}:J{r - 1},看月))', MON, True, SUB, CUR)
    r += 2; bar(ws, r, 'A', 'J', '="三、钱花在哪里、从哪里来（"&$B$3&"，收入是正数、支出是负数）"', GOLD); r += 1; head(ws, f'A{r}', '收/支类别', GOLD); head(ws, f'B{r}', '属性', GOLD); T = CL(3 + NC)
    for i in FR:
        head(ws, f'{CL(2 + i)}{r}', f'=INDEX(公司表,{i})', GOLD)
    head(ws, f'{T}{r}', '合计', GOLD); s0 = r + 1
    def cat(t, sx, f):
        nonlocal r
        r += 1; put(ws, f'A{r}', t); put(ws, f'B{r}', sx, h='center')
        for i in FR:
            num(ws, f'{CL(2 + i)}{r}', f(i))
        num(ws, f'{T}{r}', f'=ROUND(SUM(C{r}:{CL(2 + NC)}{r}),2)', bold=True)
    for p, am, t in bk.biz:
        cat(t, '经营', lambda i: f'=ROUND(SUMIFS({p}_{am},{p}_co,{i},{p}_zx,">0",{IN_(p, lo)}),2)')
    for k in range(1, N_LB + 1):
        cat(f'=INDEX(类别表,{k})', f'=INDEX(类别属性,{k})', lambda i: f'=IF(OR($A{r}="",INDEX(类别码,{k})={XFER}),0,ROUND(SUMIFS(资_je,资_co,{i},资_lb,{k},{IN_("资", lo)}),2))')
    cat('没登记的类别、转账没选对方', None, lambda i: f'=ROUND(SUMIFS(资_je,资_co,{i},资_lb,0,{IN_("资", lo)})+SUMIFS(资_je,资_co,{i},资_gm,{XFER},资_dc,0,{IN_("资", lo)}),2)'); dim(ws, f'C{s0}:{T}{r}', f'$A{s0}')
    r += 1; lab(ws, f'A{r}', '合计（资金增加）'); put(ws, f'B{r}', None, bg=SUB); total(ws, r, [CL(3 + i) for i in range(NC + 1)], s0, r - 1); q = 5 + NC
    say(ws, f'{CL(4 + NC)}{r}', f'=IF(ROUND({T}{r}-J{q}+B{q},2)=0,"✔ 等于上面期末减期初","※ 跟上面期末减期初差 "&TEXT({T}{r}-J{q}+B{q},"#,##0.00"))', color='30561E')
    ws.freeze_panes = 'B5'; bk.fund = dict(end='J', first=5, tot=5 + NC)
    return f'$A$1:$J${r}'


def detail(bk, srcs, sums):
    """账户明细。srcs：[(挑行的名称, 类别文字(j), 摘要(j), 对方(j), 收入(j), 支出(j))]，j＝那张取数表第几行；sums：(收入合计, 支出合计) 的公式"""
    n = N_ZM; ws = sheet(bk.wb, '账户明细', '账户明细 · 一个账户一笔一笔看', f'选账户和日期（日期空着＝看的那个月）。跟银行、微信账单对账用。最多列 {n} 笔。', [6, 12, 26, 34, 24, 14, 14, 15], '806000')
    lab(ws, 'A3', '账户'); choose(ws, 'B3', '=INDEX(账户表,1)', '选账户'); ws.merge_cells('B3:C3'); ws['C3'].border = BOX; lab(ws, 'D3', '从哪一天到哪一天 →'); choose(ws, 'E3', None, None, DAYIN); choose(ws, 'F3', None, None, DAYIN); ws.merge_cells('F3:G3'); ws['G3'].border = BOX
    z, lo, hi, cnt, op = aux(ws, 'J', [('账户', '=IF($B$3="",0,IFERROR(MATCH($B$3,账户表,0),0))'), ('从', '=MAX(启用日,IF(N($E$3)>0,$E$3,月初))'), ('到', '=IF(N($F$3)>0,$F$3,MAX(月末,N($E$3)))'), ('几笔', '=' + '+'.join(f'COUNTIF({s[0]},">0")' for s in srcs)), ('期初', None)])
    b = lambda p: f'{p}_ym,">0",{p}_rq,"<"&{lo}'; ws['K5'].value = f'=IF({z}=0,0,ROUND(INDEX(账户期初,{z})+SUMIFS(资_je,资_zx,{z},{b("资")})-SUMIFS(资_je,资_dh,{z},{b("资")})' + ''.join(f'+SUMIFS({p}_{am},{p}_zx,{z},{b(p)})' for p, am, _ in bk.biz) + ',2))'
    for k, a in (('明_户', z), ('明_起', lo), ('明_止', hi)):
        bk.name(k, f'账户明细!{a}')
    say(ws, 'A4', f'=IF({z}=0,"※ 请选账户",TEXT({lo},"yyyy/m/d")&"～"&TEXT({hi},"yyyy/m/d")&"　共 "&{cnt}&" 笔"&IF({cnt}>{n},"　※ 只列前 {n} 笔（合计是全部的），要看后面的请缩短日期","")&"　期末余额 "&TEXT({op}+$F$6-$G$6,"#,##0.00")&" 元")')
    for i, h in enumerate(['序', '日期', '类别', '摘要', '对方', '收入', '支出', '余额'], 1):
        head(ws, (5, i), h, GOLD)
    put(ws, 'A6', None, bg=SUB); put(ws, 'B6', f'={lo}', DAY, 'center', bg=SUB); put(ws, 'C6', '期初余额', bold=True, bg=SUB); put(ws, 'D6', '右边两格是本段合计 →', size=9, color='8B5E00', bg=SUB); put(ws, 'E6', None, bg=SUB)
    for c, f in zip('FG', sums):                                                # 合计从取数表加，不看列出来几笔
        num(ws, f'{c}6', f'=ROUND({f},2)', MON, True, SUB, CUR)
    num(ws, 'H6', f'={op}', BAL, True, SUB); Z, T, J = merged(ws, n, 7, [s[0] for s in srcs], 'M', cnt); st = Stamp(ws)
    for k in range(1, n + 1):
        r = 6 + k; q, t, j = f'${Z}{r}', f'${T}{r}', f'${J}{r}'
        pick = lambda c: f'=IF({q}=0,"",' + ''.join(f'IF({t}={d},{s[c](j)},' if d < len(srcs) else s[c](j) for d, s in enumerate(srcs, 1)) + ')' * len(srcs)
        for i, (f, fm, h) in enumerate([(f'=IF({q}=0,"",{k})', '0', 'center'), (f'=IF({q}=0,"",INT({q}/10^6))', DAY, 'center'), (pick(1), None, 'left'), (pick(2), None, 'left'), (pick(3), None, 'left'), (pick(4), MON, 'right'), (pick(5), MON, 'right'), (f'=IF({q}=0,"",ROUND(H{r - 1}+N(F{r})-N(G{r}),2))', BAL, 'right')], 1):
            st(r, i, f, i, fmt=fm, h=h)
    ws.freeze_panes = 'A7'; ws.print_title_rows = '1:5'
    return None


def stock_view(bk, groups, n=300, what='产品、耗材'):
    """groups：[(标题, 种类)]，种类 10 采购、21 调入、30 卖出、20 领用盘点"""
    ws = sheet(bk.wb, '进销存', f'进销存 · {what}', '选公司、期间。成本按移动加权平均自动算；期初＋进来－出去＝期末。期末数量是红字＝先卖了还没录进货，或者漏录了。', [22, 9, 7] + [11, 14] * (len(groups) + 2) + [12], '7030A0')
    lab(ws, 'A3', '选公司 →'); choose(ws, 'B3', first_co(), '公司表'); ws.merge_cells('B3:C3'); ws['C3'].border = BOX; lab(ws, 'D3', '期间 →'); choose(ws, 'E3', '本月', PERIOD); W = 4 + 2 * (len(groups) + 2); L0 = W + 2
    x, lo, cnt, bad = aux(ws, CL(L0), [('公司序', CO('$B$3')), ('期间起', LOW('$E$3')), ('几种', f'=MAX(${CL(L0 + 3)}$5:${CL(L0 + 3)}${4 + N_HP})'), ('不够', '=SUMIFS(库_qq,库_co,$' + CL(L0 + 1) + '$1,库_ym,"<="&看年月)')]); J, Q = CL(L0 + 2), CL(L0 + 3)
    say(ws, 'F3', f'={UNIT}&IF({x}=0,"　※ 没选对公司",IF({cnt}>{n},"　※ 超过 {n} 种，后面的没列出来",IF({bad}>0,"　※ 有 "&{bad}&" 笔出库时库存不够，先核对红字的进货日期和数量","")))')
    for a, t in (('A', '名称'), ('B', '类型'), ('C', '单位')):
        head(ws, f'{a}4', t, PURPLE); head(ws, f'{a}5', None, PURPLE); ws.merge_cells(f'{a}4:{a}5')
    G = [('期初', None)] + list(groups) + [('期末', None)]
    for i, (t, _) in enumerate(G):
        a, b = CL(4 + 2 * i), CL(5 + 2 * i); head(ws, f'{a}4', t, PURPLE); head(ws, f'{b}4', None, PURPLE); ws.merge_cells(f'{a}4:{b}4'); head(ws, f'{a}5', '数量', PURPLE); head(ws, f'{b}5', '金额', PURPLE)
    w = CL(W); head(ws, f'{w}4', '期末均价', PURPLE); head(ws, f'{w}5', None, PURPLE); ws.merge_cells(f'{w}4:{w}5'); lab(ws, 'A6', '合计')
    for i in range(2, W + 1):
        c = CL(i); num(ws, f'{c}6', f'=ROUND(SUM({c}7:{c}{6 + n}),2)' if 4 <= i < W and i % 2 else None, MON, True, SUB, CUR)
    for j in range(1, N_HP + 1):
        ws[f'{Q}{4 + j}'].value = f'={"N(" + Q + str(3 + j) + ")+" if j > 1 else ""}IF(INDEX(货品表,{j})="",0,IF(COUNTIFS(库_g,{x}*1000+{j},库_ym,"<="&看年月)>0,1,0))'
    st = Stamp(ws); kinds = [k for _, k in groups]
    for k in range(1, n + 1):
        r = 6 + k; j = f'${J}{r}'; ws[f'{J}{r}'].value = f'=IF({k}>{cnt},0,MATCH({k},${Q}$5:${Q}${4 + N_HP},0))'; g = f'({x}*1000+{j})'; on = lambda f, z='0': f'=IF({j}=0,{z},{f})'; tm = IN_('库', lo); bf = BE('库', lo)
        for i, q in enumerate(('货品表', '货品类', '货品单位'), 1):
            st(r, i, on(f'INDEX({q},{j})', '""'), i, h='left' if i == 1 else 'center')
        st(r, 4, on(f'ROUND(SUMIFS(库_dq,库_g,{g},{bf}),4)'), 'q', fmt=QTY, h='right'); st(r, 5, on(f'ROUND(SUMIFS(库_iv,库_g,{g},{bf})-SUMIFS(库_uv,库_g,{g},{bf}),2)'), 'm', fmt=MON, h='right')
        for i, z in enumerate(kinds, 1):
            out = z in (20, 30); st(r, 4 + 2 * i, on(f'ROUND({"-" if out else ""}SUMIFS(库_dq,库_g,{g},库_t,{z},{tm}),4)'), 'q')
            f = f'SUMIFS(库_{"uv" if out else "iv"},库_g,{g},库_t,{z},{tm})'
            if z == (30 if 30 in kinds else 20):                                # 先出后进、进来时补的成本放在出去这一栏
                f += ''.join(f'+SUMIFS(库_uv,库_g,{g},库_t,{q},{tm})' for q in (1, 10, 21))
            st(r, 5 + 2 * i, on(f'ROUND({f},2)'), 'm')
        sg = lambda o: f'{CL(4 + o)}{r}' + ''.join(f'{"-" if z in (20, 30) else "+"}{CL(4 + 2 * i + o)}{r}' for i, z in enumerate(kinds, 1))
        e = W - 2; st(r, e, f'=ROUND({sg(0)},4)', 'q'); st(r, e + 1, f'=ROUND({sg(1)},2)', 'm'); st(r, W, f'=IF({CL(e)}{r}<=0,0,ROUND({CL(e + 1)}{r}/{CL(e)}{r},2))', 'm')
    e = CL(W - 2); ws.conditional_formatting.add(f'{e}7:{e}{6 + n}', FormulaRule(formula=[f'{e}7<0'], font=RED, fill=WARN)); dim(ws, f'D7:{w}{6 + n}', '$A7'); hide(ws, J, Q); ws.freeze_panes = 'B7'; ws.print_title_rows = '4:5'


def party(bk, name, title, note, n=N_DW + 1, tab='30561E'):
    """每个单位的应收、应付和账龄。SIDES 只有应付时没有「应收/应付」可选"""
    two = len(SIDES) > 1; ws = sheet(bk.wb, name, title, note, [6, 28] + [15] * 10, tab)
    lab(ws, 'A3', '公司'); choose(ws, 'B3', first_co(), '公司表'); items = [('公司', CO('$B$3')), ('几个', '=COUNT(看_键)')]
    if two:
        lab(ws, 'C3', '应收还是应付 →'); choose(ws, 'D3', '应收', '"应收,应付"'); items.append(('边', '=IF($D$3="应付",2,1)'))
    x, cnt, *s = aux(ws, 'N', items); bk.name('应_公司', f'{name}!{x}')
    if two:
        bk.name('应_边', f'{name}!{s[0]}')
    a = 'E3' if two else 'C3'; w = f'IF({s[0]}=1,"正数＝对方欠我们，负数＝预收","正数＝我们欠对方，负数＝预付")' if two else '"正数＝我们欠供应商，负数＝多付了（预付）"'
    say(ws, a, f'=IF({x}=0,"※ 没选对公司",{UNIT}&"　"&{w})')
    H = ['序', '单位', '年初余额', '本年增加', '=IF(' + s[0] + '=1,"本年收款","本年付款")' if two else '本年付款', '期末余额', '本月增加', '=IF(' + s[0] + '=1,"本月收款","本月付款")' if two else '本月付款', '30 天内', '31～60 天', '61～90 天', '90 天以上']
    for i, h in enumerate(H, 1):
        head(ws, (4, i), h, GREEN)
    ws.row_dimensions[4].height = 24; lab(ws, 'A5', '合'); lab(ws, 'B5', '合计'); total(ws, 5, 'CDEFGHIJKL', 6, 5 + n); st = Stamp(ws)
    for k in range(1, n + 1):
        r = 5 + k; j = f'$Q{r}'; ws[f'Q{r}'].value = f'=IF({k}>{cnt},0,MATCH(LARGE(看_键,{k}),看_键,0))'; st(r, 1, f'=IF({j}=0,"",{k})', 'a', h='center'); st(r, 2, f'=IF({j}=0,"",INDEX(往_名,{j}))', 'b')
        for i, q in enumerate(('初', '增', '收', '末', '月增', '月收', 'a30', 'a60', 'a90', 'a99'), 3):
            st(r, i, f'=IF({j}=0,0,INDEX(看_{q},{j}))', 'm' + str(q == '末'), fmt=MON, h='right', bold=q == '末')
    dim(ws, f'C6:L{5 + n}', '$B6'); ws.conditional_formatting.add(f'L6:L{5 + n}', FormulaRule(formula=['L6>0.004'], font=RED)); hide(ws, 'Q'); ws.freeze_panes = 'C6'; ws.print_title_rows = '3:4'


def wages(bk, cols, note, n=N_YG):
    """cols：[(表头, 取数栏)] 每个人一行列哪几栏"""
    ws = sheet(bk.wb, '工资汇总', '工资汇总 · 每个人、每个月', note, [6, 13, 11, 11] + [13] * len(cols), '7030A0'); W = CL(4 + len(cols))
    lab(ws, 'A3', '公司'); choose(ws, 'B3', first_co(NC + 1), '公司全'); x, who, cnt = aux(ws, CL(7 + len(cols)), [('公司', CO('$B$3')), ('哪家', None), ('几行', '=MAX(薪_qn)')]); ws[who.replace('$', '')].value = WHO(x); bk.name('薪_公司', f'工资汇总!{x}')
    say(ws, 'C3', f'={NAME_(x)}&"　"&{UNIT}'); bar(ws, 4, 'A', W, '="一、"&年度&"年"&看月&"月每个人（"&' + cnt + '&" 人）"', PURPLE)
    for i, h in enumerate(['序', '姓名', '公司', '岗位'] + [t for t, _ in cols], 1):
        head(ws, (5, i), h, PURPLE)
    ws.row_dimensions[5].height = 32; lab(ws, 'A6', '合'); lab(ws, 'B6', '合计'); put(ws, 'C6', None, bg=SUB); put(ws, 'D6', None, bg=SUB); total(ws, 6, [CL(5 + i) for i in range(len(cols))], 7, 6 + n); st = Stamp(ws); J = CL(10 + len(cols))
    for k in range(1, n + 1):
        r = 6 + k; j = f'${J}{r}'; ws[f'{J}{r}'].value = f'=IF({k}>{cnt},0,MATCH({k},薪_qn,0))'; e = f'INDEX(薪_wx,{j})'
        for i, f in enumerate((str(k), f'INDEX(员工表,{e})', f'INDEX(公司表,INDEX(薪_co,{j}))', f'INDEX(员工岗位,{e})'), 1):
            st(r, i, f'=IF({j}=0,"",{f})', i, h='center')
        for i, (t, q) in enumerate(cols, 5):
            st(r, i, f'=IF({j}=0,0,INDEX(薪_{q},{j}))', 'm' + str(q in ('yf', 'sf', 'zc')), fmt=MON, h='right', bold=q in ('yf', 'sf', 'zc'))
    dim(ws, f'E7:{W}{6 + n}', '$B7'); hide(ws, J); r = 8 + n; bar(ws, r, 'A', W, f'="二、"&年度&"年每个月："&{NAME_(x)}', PURPLE); H = ['月份', None, '人数', None, '应发工资', '个人社保', '个税', '实发工资', '公司社保', '公司总成本', '已付工资、社保', '月底还没付']
    for i, h in enumerate(H, 1):
        head(ws, (r + 1, i), h, PURPLE)
    ws.merge_cells(f'A{r + 1}:B{r + 1}'); ws.merge_cells(f'C{r + 1}:D{r + 1}'); ws.row_dimensions[r + 1].height = 32; m0 = r + 2; wg = lambda c: gx(bk, x, WG, c)
    for m in range(1, 13):
        q = r + 1 + m; put(ws, f'A{q}', f'{m}月', h='center'); ws.merge_cells(f'A{q}:B{q}'); ws[f'B{q}'].border = BOX; cd = AT('薪', m); on = lambda f: f'=IF(OR({x}=0,{m}>看月),0,ROUND({f},2))'; num(ws, f'C{q}', on(f'COUNTIFS(薪_co,{who},{cd})'), CNT); ws.merge_cells(f'C{q}:D{q}'); ws[f'D{q}'].border = BOX
        for c, k in zip('EFGHIJ', ('yf', 'gs', 'ge', 'sf', 'qs', 'zc')):
            num(ws, f'{c}{q}', on(f'SUMIFS(薪_{k},薪_co,{who},{cd})'), bold=c in 'HJ')
        num(ws, f'K{q}', on(f'{wg(CL(4 + m))}+SUMIFS(薪_yw,薪_co,{who},{cd})')); num(ws, f'L{q}', on('-(' + '+'.join([wg('Q')] + [wg(CL(4 + z)) for z in range(1, m + 1)]) + ')'), bold=True)
    q = r + 14; lab(ws, f'A{q}', '本年合计'); ws.merge_cells(f'A{q}:B{q}'); num(ws, f'C{q}', f'=SUM(C{m0}:C{q - 1})', CNT, True, SUB, CUR); ws.merge_cells(f'C{q}:D{q}'); total(ws, q, 'EFGHIJK', m0, q - 1); num(ws, f'L{q}', f'=IF({x}=0,0,INDEX(L{m0}:L{q - 1},看月))', MON, True, SUB, CUR); ws.freeze_panes = 'C7'
    return f'$A$1:${W}${q}'


def assets_view(bk, cap, extra=(), n=None):
    """extra：[(表头, 取数栏, 格式, 名单名称或 None)]"""
    n = n or cap; ws = sheet(bk.wb, '资产折旧', '资产折旧 · 设备折旧、装修摊销', '选公司。处置掉的资产，处置以后原值和折旧都减掉。', [6, 24, 11, 17, 12, 14, 13, 14, 13, 14, 14, 12] + [14] * len(extra), '806000'); W = CL(12 + len(extra)); Q = 14 + len(extra)
    lab(ws, 'A3', '公司'); choose(ws, 'B3', first_co(NC + 1), '公司全'); x, cnt = aux(ws, CL(Q), [('公司', CO('$B$3')), ('几件', '=MAX(固_qn)')]); bk.name('折_公司', f'资产折旧!{x}'); say(ws, 'C3', f'={NAME_(x)}&"　"&{UNIT}&"　共 "&{cnt}&" 件"')
    for i, h in enumerate(['序', '资产', '公司', '类别', '购入日期', '原值', '每月折旧', '年初已提', '本月折旧', '本年折旧', '累计已提', '还剩多少'] + [e[0] for e in extra], 1):
        head(ws, (4, i), h, GOLD)
    ws.row_dimensions[4].height = 24; lab(ws, 'A5', '合'); lab(ws, 'B5', '合计')
    for c in 'CDE':
        put(ws, f'{c}5', None, bg=SUB)
    total(ws, 5, 'FGHIJKL', 6, 5 + n); st = Stamp(ws); J = CL(Q + 2)
    for k in range(1, n + 1):
        r = 5 + k; j = f'${J}{r}'; ws[f'{J}{r}'].value = f'=IF({k}>{cnt},0,MATCH({k},固_qn,0))'; g = lambda q: f'INDEX(固_{q},{j})'; gone = f'AND({g("zp")}>0,{g("zp")}<=看年月)'; dm = lambda e: 'CHOOSE(看月' + ('+1' if e else '') + ',' + ','.join(g(f'd{m}') for m in range(13 if e else 12)) + ')'
        for i, (f, fm, h, key) in enumerate([(str(k), '0', 'center', 'c'), (g('mc'), None, 'left', 'l'), (f'INDEX(公司表,{g("co")})', None, 'center', 'c'), (g('lb'), None, 'center', 'c'), (g('rq'), DAY, 'center', 'd')], 1):
            st(r, i, f'=IF({j}=0,"",{f})', key + str(i == 1), fmt=fm, h=h)
        for i, f in enumerate((f'IF({gone},0,{g("yv")})', f'IF({gone},0,{g("yz")})', f'IF(AND({g("zp")}>0,{g("zp")}<年零),0,{g("d0")})', f'{dm(1)}-{dm(0)}', f'{dm(1)}-{g("d0")}', f'IF({gone},0,{dm(1)})'), 6):
            st(r, i, f'=IF({j}=0,0,ROUND({f},2))', 'm', fmt=MON, h='right')
        st(r, 12, f'=ROUND(F{r}-K{r},2)', 'mb', fmt=MON, h='right', bold=True)
        for i, (_, q, fm, lst) in enumerate(extra, 13):
            st(r, i, f'=IF({j}=0,"",IF({g(q)}=0,"",{"INDEX(" + lst + "," + g(q) + ")" if lst else g(q)}))', 'x' + q, fmt=fm, h='center')
    dim(ws, f'F6:L{5 + n}', '$B6'); hide(ws, J); ws.freeze_panes = 'C6'; ws.print_title_rows = '3:4'


def home(bk, title, note, over, checks, caps_, years=range(2027, 2039), foot=None):
    """over：[(表头, f(i)→公式, 有没有合计)]；checks：[(查什么, 公式, 怎么办)]；caps_：[(名称, 取数表)]"""
    ws = bk.wb['首页'] if '首页' in bk.wb.sheetnames else None; W = 2 + max(len(over), 9); Z = CL(W)
    ws = sheet(bk.wb, '首页', title, note, [3, 18] + [15] * (W - 2), '1F3864', home=False)
    lab(ws, 'B4', '看哪一年'); choose(ws, 'C4', None, '"' + ','.join(map(str, years)) + '"', '0'); lab(ws, 'B5', '看哪个月'); choose(ws, 'C5', None, '"1,2,3,4,5,6,7,8,9,10,11,12"', '0')
    put(ws, 'D4', '="现在看："&年度&" 年 "&看月&" 月"', bold=True, size=13, color=CUR, box=False); put(ws, 'B6', '=IF(末录日<=启用日,"录入本还没有资料（或只录到启用那一天）","空着＝最近一次录的月份；录入本最后一笔是 "&TEXT(末录日,"yyyy年m月d日"))', size=9, color='8B5E00', box=False)
    v = VIEWS[1:]; per = W - 6
    for i, t in enumerate(v):
        c = link(ws, f'{CL(7 + i % per)}{3 + i // per}', t, t); c.fill = LINK; c.border = BOX; c.alignment = al('center')
    r = 7; bar(ws, r, 'B', Z, f'="一、{CN}一览（"&年度&"年"&看月&"月，元）"'); head(ws, f'B{r + 1}', '公司')
    for j, (t, *_) in enumerate(over):
        head(ws, f'{CL(3 + j)}{r + 1}', t)
    ws.row_dimensions[r + 1].height = 32
    for i in range(1, NC + 2):
        q = r + 1 + i; s = i > NC; bg = SUB if s else None; put(ws, f'B{q}', f'=INDEX(公司全,{i})', bold=True, bg=bg, h='center' if s else 'left')
        for j, (t, f, *fm) in enumerate(over):
            num(ws, f'{CL(3 + j)}{q}', '=' + f(i), fm[0] if fm else MON, s, bg)
    r += NC + 4; bar(ws, r, 'B', Z, '二、检查（全部是 ✔ 就可以放心用）'); r += 1
    for c in range(2, W + 1):
        head(ws, (r, c), {2: '检查什么', 5: '结果', 8: '不对的话怎么办'}.get(c))
    M3 = lambda q: [ws.merge_cells(f'{a}{q}:{b}{q}') for a, b in (('B', 'D'), ('E', 'G'), ('H', Z))]; M3(r)
    miss = '+'.join(f'ABS({m}!$E$2-{m}!$E$3)' for m in bk.mir.values()); nl = len(LEDGERS)
    lft = '+'.join(f'N({bk.src(LK, f"$D${5 + k}")})' for k in range(nl)) + f'+N({bk.src(LK, "$B$15")})'; nof = '+'.join(f'N({bk.src(LK, f"$G${5 + k}")})' for k in range(nl)); fx = f'ABS(_资负!{{0}}{bk.bs[bk.bs_a[-1]]}-_资负!{{0}}{bk.bs[bk.bs_l[-1]]})'
    BASE = [('取数对不对得上', f'=IF({miss}=0,"✔ 对得上","※ 差 "&({miss})&" 行")', '录入本插行、删行时报表本开着，就会错位：关掉报表本不要存，重新打开再更新链接。也可能是超过取数上限，看下面第三段。'),
            ('录入本有没有要改的行', f'=IF({nof}>0,"※ 有 "&({nof})&" 行没公式",IF({lft}=0,"✔ 没有","※ 有 "&({lft})&" 行"))', '到录入本各表看「核对」栏的 ※ 红字，照写的改。「没公式」的行没进报表：把上面带公式的一整行复制下来，再填内容。'),
            ('资产负债表平不平', f'=IF({"+".join(fx.format(bk.bcol(i, e)) for e in (0, 1) for i in range(1, NC + 2))}<0.01,"✔ 年初、期末都平","※ 不平")', '公式是自动配平的，出现不平多半是取数错位，先看第一条；期初数据也要看有没有 ※。'),
            ('十二个月加起来等于本年', f'={bk.pl_ok}', '重新打开再更新一次链接；还是不对就告诉我。')]
    last_ = ('账户余额有没有负数', '=IF(COUNTIF(账_末,"<-0.004")=0,"✔ 没有","※ 有 "&COUNTIF(账_末,"<-0.004")&" 个账户是负数")', '到【资金汇总】看是哪个账户，多半是漏录收款、期初没填，或选错账户。')
    f0 = r + 1
    for t, f, h in BASE + list(checks) + [last_]:
        r += 1; put(ws, f'B{r}', t, bold=True); put(ws, f'E{r}', f, bold=True, color='30561E'); put(ws, f'H{r}', h, size=9, wrap=True, color='8B5E00')
        for c in range(2, W + 1):
            ws.cell(r, c).border = BOX
        M3(r); ws.row_dimensions[r].height = 27
    marks(ws, f'E{f0}:E{r}'); b = bk.wb['取_基础']; c = CL(bk.next); bk.next += 1; head(b, f'{c}4', '账户期末')
    for q in range(T0, T0 + N_ACC):
        i = q - T0 + 1; cd = lambda p: f'{p}_ym,">0",{p}_ym,"<="&看年月'; b[f'{c}{q}'].value = f'=IF({bk.base["账户表"]}{q}="",0,ROUND({bk.base["账户期初"]}{q}+SUMIFS(资_je,资_zx,{i},{cd("资")})-SUMIFS(资_je,资_dh,{i},{cd("资")})' + ''.join(f'+SUMIFS({p}_{am},{p}_zx,{i},{cd(p)})' for p, am, _ in bk.biz) + ',2))'
    bk.name('账_末', f'取_基础!${c}${T0}:${c}${T0 + N_ACC - 1}')
    r += 2; bar(ws, r, 'B', Z, '三、取数还能放几行'); r += 1
    for c in range(2, W + 1):
        head(ws, (r, c), {2: '录入界面', 3: '已用到', 4: '取数上限', 5: '还能录', 6: '提示'}.get(c))
    ws.merge_cells(f'F{r}:{Z}{r}')
    for t, m in caps_:
        r += 1; put(ws, f'B{r}', t, bold=True); num(ws, f'C{r}', f'={m}!$B$2', '#,##0'); num(ws, f'D{r}', f'={m}!$B$3', '#,##0'); num(ws, f'E{r}', f'=D{r}-C{r}', '#,##0;[Red]-#,##0;0', True)
        put(ws, f'F{r}', f'=IF(E{r}<0,"※ 超过了，有 "&-E{r}&" 行没取到！",IF(E{r}<D{r}*0.1,"△ 快满了：",""))&IF(E{r}<D{r}*0.1,"取消隐藏【{m}】，选最后一整行复制，往下粘贴几千行；' + ('' if m[0] == '_' else '再把录入本隐藏的【_联动】H 栏改成新的行数，') + '然后隐藏。","够用")', size=9)
        for c in range(7, W + 1):
            ws.cell(r, c).border = BOX
        ws.merge_cells(f'F{r}:{Z}{r}'); marks(ws, f'F{r}')
    ws.freeze_panes = 'A7'
    return f'$A$1:${Z}${r}'


def guide(bk, secs):
    """secs：[(段名, [(左, 中, 右)])]"""
    ws = sheet(bk.wb, '报表说明', '报表说明 · 每张表看什么、数字怎么来', '这一本不用录东西，只有黄色格子可以选。', [19, 40, 92], '1F3864'); r = 3
    for t, rows in secs:
        r += 1; bar(ws, r, 'A', 'C', t); r += 1
        for a, b, c in rows:
            put(ws, f'A{r}', a, bold=True, wrap=True); put(ws, f'B{r}', b, wrap=True); put(ws, f'C{r}', c, wrap=True); ws.row_dimensions[r].height = 17 * max(1, -(-len(c) * 2 // 88), -(-len(b) * 2 // 38)) + 5; r += 1
    return f'$A$1:$C${r}'


USE = ('一、每次怎么用', [('第 1 步', '录入本录完，存盘，关掉', '两本要在同一个文件夹，文件名不要改。'), ('第 2 步', '打开报表本，点「更新」', '提示更新链接时点「更新」（WPS 点「更新」或「启用」）。没有提示：数据 → 编辑链接 → 更新值。'), ('第 3 步', '首页选年份、月份', '空着就是最近一次录的月份。先看首页「检查」有没有 ※。')])


def finish(bk, areas):
    for n, a in areas.items():
        if a:
            bk.wb[n].print_area = a.replace('$', '')
    return areas
