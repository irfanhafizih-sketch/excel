"""报表本看得见的表里，各套都一样的那几张。黄色格子可以选（期间、对象……），其他都是公式。行业自己的几张写在 biz.views。
j＝取数表第几行（公式文字）；来源都从 bk 的清单拿（mx 账户明细、dz 对账单、inv 发票、out 业务出库……），行业往清单里加就会出现。"""
import re
from openpyxl.chart import BarChart, LineChart, Reference, Series
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from kit_r import *
from sty import *

RED = Font(color='FFC00000', bold=True); WARN = PatternFill(bgColor='FFFFD7D7')
CUR = 'C00000'
PERIOD = '"本月,本年累计"'
BAL = '#,##0.00;[Red]-#,##0.00;0.00'
CNT = '#,##0;[Red]-#,##0;"-"'
RATE = '0.0%;[Red]-0.0%;"-"'
MCOL = lambda m: CL(4 + m)                                          # _账 里第 m 个月在哪一栏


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


def join(ws, a, b):
    """合并一行里的几格，框线补齐"""
    ws.merge_cells(f'{a}:{b}')
    for row in ws[f'{a}:{b}']:
        for c in row:
            c.border = BOX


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


PICK = lambda a, names: f'=IF({a}="",0,IFERROR(MATCH({a},{names},0),0))'     # 第几个；没选、没选对＝0
LOW = lambda a: f'=IF({a}="本年累计",年零+1,看年月)'                             # 期间从哪个年月开始
IN_ = lambda p, lo: f'{p}_ym,">="&{lo},{p}_ym,"<="&看年月'
BE = lambda p, lo: f'{p}_ym,">0",{p}_ym,"<"&{lo}'
AT = lambda p, m: f'{p}_ym,年零+{m}'
END = lambda p: f'{p}_ym,">0",{p}_ym,"<="&看年月'
UNIT = '年度&"年"&看月&"月　单位："&参_本位币'
MM = '#,##0.0,,;[Red]-#,##0.0,,;"-"'                                   # 首页：百万
HB = lambda a, b='': f'="{a}"&参_本位币' + (f'&"{b}"' if b else '')      # 表头里带本位币名称的
SPAN = lambda s: f'年度&"年"&IF({s}="本月",看月&"月",IF(看月=1,"1月","1～"&看月&"月"))&"　单位："&参_本位币'


def merged(ws, n, r0, srcs, col, cnt, rows=4):
    """几张取数表里挑出来的行（键＝日期×10^5＋第几行，不要的是 0）按日期合起来排。回传三栏：日期×10^7＋…、第几张表、第几行"""
    c0 = CI(col); L = [CL(c0 + i) for i in range(len(srcs))]; Z, T, J = (CL(c0 + len(srcs) + i) for i in range(3))
    for c, s in zip(L, srcs):
        ws[f'{c}{rows}'].value = s; ws[f'{c}{rows + 1}'].value = f'=COUNTIF({s},">0")'
    for k in range(1, n + 1):
        r = r0 + k - 1
        for d, (c, s) in enumerate(zip(L, srcs), 1):
            y = f'LARGE({s},{c}${rows + 1}-{k - 1})'; ws[f'{c}{r}'].value = f'=IF({k}>{c}${rows + 1},"",INT({y}/10^5)*10^7+{d * 10 ** 5}+MOD({y},10^5))'
        ws[f'{Z}{r}'].value = f'=IF({k}>{cnt},0,SMALL(${L[0]}${r0}:${L[-1]}${r0 + n - 1},{k}))'; ws[f'{T}{r}'].value = f'=MOD(INT(${Z}{r}/10^5),100)'; ws[f'{J}{r}'].value = f'=MOD(${Z}{r},10^5)'
    hide(ws, *L, Z, T, J)
    return Z, T, J


def pick_src(t, fs):
    """第 t 张表就用第 t 个公式"""
    return ''.join(f'IF({t}={d},{x},' if d < len(fs) else x for d, x in enumerate(fs, 1)) + ')' * (len(fs) - 1)


def print_to(bk, ws, last, row):
    """打印范围只到用到的那一行（row＝公式）"""
    n = ws.title; row = re.sub(r"(?<![!:$\w'])(\$[A-Z]+\$\d+)", rf"'{n}'!\1", row); ws.defined_names['_xlnm.Print_Area'] = DefinedName('_xlnm.Print_Area', attr_text=f"'{n}'!$A$1:INDEX('{n}'!${last}$1:${last}${ws.max_row},{row})")


def ranked(ws, n, r0, m, col, vals, key, cond):
    """右边藏的算数区：m 个对象每个一行（vals：[公式(i, r, 栏)]），按 key 从大到小排。回传：(第 k 名是第几个的栏, 各值的范围, 几个)"""
    c0 = CI(col); V = [CL(c0 + i) for i in range(len(vals))]; K, J = CL(c0 + len(vals)), CL(c0 + len(vals) + 1); a, z = r0, r0 + m - 1
    for i in range(1, m + 1):
        r = r0 + i - 1; me = [f'${c}{r}' for c in V]
        for c, f in zip(V, vals):
            ws[f'{c}{r}'].value = f'=IF({cond(i)},0,{f(i, r, V)})'
        ws[f'{K}{r}'].value = f'=IF({cond(i)},"",IF(AND({",".join(q + "=0" for q in me)}),"",{key(me)}-{i}/10^6))'
    for k in range(1, n + 1):
        ws[f'{J}{r0 + k - 1}'].value = f'=IF({k}>COUNT(${K}${a}:${K}${z}),0,MATCH(LARGE(${K}${a}:${K}${z},{k}),${K}${a}:${K}${z},0))'
    hide(ws, *V, K, J)
    return J, [f'${c}${a}:${c}${z}' for c in V], f'COUNT(${K}${a}:${K}${z})'


# ---------- 资产负债表、利润表
def balance(bk):
    R, A, B_ = bk.bs, ASSETS_, LIABS; ws = sheet(bk.wb, '资产负债表', '资产负债表', '年份、月份在【首页】选。可以直接打印。', [34, 18, 18, 34, 18, 18], '1F4E79')
    say(ws, 'A3', '="编制单位："&公司名'); put(ws, 'F3', '=YEAR(月末)&"年"&MONTH(月末)&"月"&DAY(月末)&"日"&"　单位："&参_本位币', h='right', box=False, bold=True)
    for a, t in zip('ABCDEF', ('资产', '期末余额', '年初余额', '负债和所有者权益', '期末余额', '年初余额')):
        head(ws, f'{a}4', t)
    ws.row_dimensions[4].height = 24; last = 4 + max(len(A), len(B_))
    for items, (a, b, c) in ((A, 'ABC'), (B_, 'DEF')):
        for i, t in enumerate(items):
            r = last if i == len(items) - 1 else 5 + i; s = t in SUMS_; bg = SUB if s else None
            put(ws, f'{a}{r}', t, bold=s, bg=bg, indent=0 if s else 1); num(ws, f'{b}{r}', f'=_资负!$C${R[t]}', bold=s, bg=bg); num(ws, f'{c}{r}', f'=_资负!$B${R[t]}', bold=s, bg=bg)
        for r in range(4 + len(items), last):
            for q in (a, b, c):
                put(ws, f'{q}{r}', None)
    say(ws, f'A{last + 1}', f'=IF(ROUND(B{last}-E{last},2)=0,"✔ 期末平衡","※ 期末不平衡，差 "&FIXED(B{last}-E{last},2))&"　"&IF(ROUND(C{last}-F{last},2)=0,"✔ 年初平衡","※ 年初不平衡，差 "&FIXED(C{last}-F{last},2))', color='30561E')
    ws.freeze_panes = 'A5'
    return f'$A$1:$F${last + 1}'


def pl_block(ws, r0, cols, val, bg=BLUE):
    """利润表那几行：cols [(栏, 表头)]，val(码, 栏)＝那一格的公式（收入、费用都写正数）。回传 {行名: 行号}"""
    head(ws, f'A{r0 - 1}', '项目', bg); row = {d[1]: r0 + i for i, d in enumerate(PL) if isinstance(d[1], int)}
    for c, t in cols:
        head(ws, f'{c}{r0 - 1}', t, bg)
    for i, (t, d, st_) in enumerate(PL):
        r = r0 + i; s = isinstance(d, list); b = SUB if st_ == 1 else None; put(ws, f'A{r}', t.strip('　') if st_ else t, bold=s, bg=b, indent=2 if st_ == 2 else 0)
        for c, _ in cols:
            num(ws, f'{c}{r}', '=ROUND(' + ''.join(f'{q[0]}{c}{row[int(q[1:])]}' for q in d).lstrip('+') + ',2)' if s else val(d, c), bold=s, bg=b)
    return {t: r0 + i for i, (t, *_) in enumerate(PL)}


def income(bk):
    ws = sheet(bk.wb, '利润表', '利润表', '年份、月份在【首页】选。右边是每个月的数，金额都含税。', [36, 17, 17, 2.5] + [15] * 12, '1F4E79')
    say(ws, 'A3', '="编制单位："&公司名'); put(ws, 'C3', '=' + UNIT, h='right', box=False, bold=True); G = [('B', '本月', 'S', 0), ('C', '本年累计', 'T', 0)] + [(CL(4 + m), f'{m}月', MCOL(m), m) for m in range(1, 13)]; at = {c: (k, m) for c, _, k, m in G}
    def val(k, c):
        q, m = at[c]; f = pl_expr(k, lambda x: gd(bk, x, q)).lstrip('+'); return f'=IF({m}>看月,0,{f})' if m else '=' + f                   # 选的月份以后空着：折旧会排到年底，不算进来
    P = pl_block(ws, 5, [(c, t) for c, t, *_ in G], val); ws.row_dimensions[4].height = 24; e = 5 + len(PL); rv, gm, np_ = 5, P['　　毛利'], P['四、净利润']; bk.pl_row = P
    for k, (t, q) in enumerate((('毛利率', gm), ('净利率', np_))):
        put(ws, f'A{e + k}', t, bold=True); bk.pl_row[t] = e + k
        for c, *_ in G:
            num(ws, f'{c}{e + k}', f'=IF({c}{rv}=0,0,{c}{q}/{c}{rv})', RATE)
    say(ws, f'A{e + 2}', f'=IF(ABS(SUM(E{np_}:P{np_})-C{np_})<0.05,"✔ 十二个月加起来等于本年累计","※ 十二个月加起来跟本年累计差 "&FIXED(SUM(E{np_}:P{np_})-C{np_},2))', color='30561E')
    ws.freeze_panes = 'D5'; bk.pl_ok = f'利润表!$A${e + 2}'
    return f'$A$1:$C${e + 2}'


# ---------- 对象（项目、店铺、车辆、生产线）损益
def obj_key(bk, tag, who):
    """给 obj_sum 用：取数表先把「哪个对象（或哪个月）× 科目」算成一栏键。who(v)＝(不要的条件, 写哪个数) 的公式文字"""
    def term(p, key, am, k, o):
        c = (p, key) in bk.const; q = bk.key(p, ('' if c else key) + tag, '对象×科目' + tag, lambda v, r: f'IF({who(v)[0]},0,' + (f'{who(v)[1]})' if c else f'({who(v)[1]})*100+{v[key]})')); return sum1(q, o if c else f'{o}*100+{k}', f'{p}_{am}')
    return term


def obj_sum(bk, o, k, cd, dep, term=None, at=None):
    """对象 o 的科目 k（收入、费用都写正数）。dep：折旧用哪一栏，'j1' 本月 'j2' 本年 或月份数字。term＝obj_key(…)（快很多），at＝键里前面那个数（不写＝第几个对象）；没有 term（或者那张取数表是行业自己排的，加不了栏）就照 cd 的条件加"""
    t = [('+' if (s > 0) != (k in INC) else '-') + (term(p, key, am, k, o if at is None else at) if term and p in bk.tab else f'SUMIFS({p}_{am},{p}_{key},{k},{p}_ox,{o},{cd(p)})') for p, key, am, s, codes in bk.gl if k in codes and p in bk.ox]
    if '固' in bk.ox:                                               # 折旧、处置：固定资产只有几百行，直接加
        D_ = lambda q: f'SUMIFS(固_{q},固_ut,{k},固_ox,{o})'
        if k in set(YT_GD.values()) | {C_ADM}:
            t.append(dep(D_) if callable(dep) else (f'+{D_(f"d{dep}")}-{D_(f"d{dep - 1}")}' if isinstance(dep, int) else f'+{D_(dep)}'))
        if k == C_LOSS:
            z = cd('固').replace('固_ym', '固_zp'); t.append(f'+SUMIFS(固_yv,固_ox,{o},{z})-SUMIFS(固_zc,固_ox,{o},{z})')
    return ''.join(t).lstrip('+') or '0'


def objects(bk, note=None):
    """对象损益：每个对象一行（收入多的在上面）＋公共的＋合计；再选一个看 12 个月。合计＝公司利润表"""
    fen = '分摊' in P_; more = getattr(bk, 'obj_more', []); n = N_OB; mid = [(C_SELL, '销售费用'), (C_ADM, '管理费用')]; rest = [k for k in PLC if k not in REV + COST + [C_SELL, C_ADM]]; two = len(REV) > 1
    heads = [(k, PLC[k]) for k in REV] + ([('收', '收入合计')] if two else []) + [(k, PLC[k]) for k in COST] + [('毛', '毛利'), ('率', '毛利率')] + mid + [('他', '税金、财务\n营业外等'), ('利', '自己的利润')] + ([('摊', '分摊的\n公共费用'), ('净', '分摊以后\n的利润')] if fen else []) + [(('加', i), t[0]) for i, t in enumerate(more)]
    W = max(16, 2 + len(heads)); ws = sheet(bk.wb, OBJV, f'{OBJV} · 每个{OBJ}赚多少', note or f'录的时候选了{OBJ}的才算得到那一个；没选的算公共的。最后的合计一定等于公司【利润表】。' + ('公共费用怎么分在录入本【基础资料】最上面选。' if fen else ''), [30, 24] + [14.5] * (W - 2), '30561E')
    at = {k: CL(3 + i) for i, (k, _) in enumerate(heads)}; Z = CL(2 + len(heads)); top = n > 40; h1 = 5 + (len(PL) + 5 if top else 0); a = h1 + 2; end = a + n - 1; b0 = 5 if top else end + 5
    lo, sel = aux(ws, CL(W + 2), [('期间起', LOW(f'$B${h1 - 1}')), ('看哪一个', PICK(f'$B${b0 - 1}', '对象表'))])
    # 一、对照
    bar(ws, h1 - 2, 'A', CL(W), f'="{"二" if top else "一"}、每个{OBJ}对照（"&{SPAN(f"$B${h1 - 1}")}&"）"', GREEN); lab(ws, f'A{h1 - 1}', '看哪一段 →'); choose(ws, f'B{h1 - 1}', '本年累计', PERIOD); head(ws, f'A{h1}', OBJ, GREEN); head(ws, f'B{h1}', '备注', GREEN); ws.row_dimensions[h1].height = 34
    if N_OB > 1:
        say(ws, f'C{h1 - 1}', f'=IF(ABS({at["利"]}{h1 + 1}-IF($B${h1 - 1}="本月",利润表!$B${bk.pl_row["四、净利润"]},利润表!$C${bk.pl_row["四、净利润"]}))<0.01,"✔ 合计等于公司利润表","※ 合计跟公司利润表不一样")', color='30561E'); bk.obj_ok = f'{OBJV}!$C${h1 - 1}'
    for k, t in heads:
        head(ws, f'{at[k]}{h1}', t, GREEN)
    codes = REV + COST + [C_SELL, C_ADM] + rest; cd = lambda p: IN_(p, lo); dj = lambda D_: f'+IF({lo}=看年月,{D_("j1")},{D_("j2")})'
    bk.name('象_起', f'{OBJV}!{lo}'); bk.name('象_选', f'{OBJV}!{sel}'); T1 = obj_key(bk, '对', lambda v: (f'OR({v["ox"]}<=0,{v["ym"]}<象_起,{v["ym"]}>看年月)', v['ox'])); T2 = obj_key(bk, '选', lambda v: (f'OR({v["ox"]}<=0,{v["ox"]}<>象_选,{v["ym"]}<=年零,{v["ym"]}>看年月)', f'{v["ym"]}-年零'))
    J, V, cnt = ranked(ws, n, a, n, CL(W + 5), [(lambda i, r, V, k=k: f'ROUND({obj_sum(bk, i, k, cd, dj, T1)},2)') for k in codes] + [(lambda i, r, V, t=t: t[1](i, cd)) for t in more], lambda v: '+'.join(v[:len(REV)]) + f'+({"+".join(v[:len(REV)])}-' + '-'.join(v[len(REV):len(REV) + len(COST)]) + ')/10^4', lambda i: f'INDEX(对象表,{i})=""'); at_v = {k: V[i] for i, k in enumerate(codes)}
    st = Stamp(ws); tr, pub = h1 + 1, end + 1; NEG = [k for k in PLC if k not in INC]
    def line(r, get, kind):
        """get(码)＝公式文字（没有等号）"""
        bold = kind == 't'; bg = SUB if bold else (AUTO if kind == 'p' else None)
        w = lambda k, f, fm=MON, b=False: st(r, CI(at[k]), f, (k if fm != MON else 'm', b, kind), fmt=fm, h='right', bold=bold or b, bg=bg, color=CUR if bold else None)
        for k in REV + COST + [C_SELL, C_ADM]:
            w(k, '=' + get(k))
        R_ = '+'.join(f'{at[k]}{r}' for k in REV); two and w('收', f'=ROUND({R_},2)', MON, True); inc = f'{at["收"]}{r}' if two else R_
        w('毛', f'=ROUND({inc}-' + '-'.join(f'{at[k]}{r}' for k in COST) + ',2)', MON, True); w('率', f'=IF({inc}=0,0,{at["毛"]}{r}/{inc})', RATE); w('他', '=ROUND(' + ''.join(('-' if k in INC else '+') + get(k) for k in rest).lstrip('+') + ',2)'); w('利', f'=ROUND({at["毛"]}{r}-{at[C_SELL]}{r}-{at[C_ADM]}{r}-{at["他"]}{r},2)', MON, True)
        return inc
    for k in range(1, n + 1):
        r = a + k - 1; j = f'${J}{r}'; st(r, 1, f'=IF({j}=0,"",INDEX(对象表,{j}))', 'n'); st(r, 2, f'=IF({j}=0,"",INDEX(对象备,{j})&"")', 'b', size=9, color='7F7F7F'); inc = line(r, lambda q: f'IF({j}=0,0,INDEX({at_v[q]},{j}))', 'r')
        if fen:
            st(r, CI(at['摊']), f'=IF(OR(参_分摊<>"{FEN[0]}",SUM({at["收"] if two else at[REV[0]]}${a}:{at["收"] if two else at[REV[0]]}${end})=0),0,ROUND(-{at["利"]}${pub}*{inc}/SUM({at["收"] if two else at[REV[0]]}${a}:{at["收"] if two else at[REV[0]]}${end}),2))', ('m', False, 'r')); st(r, CI(at['净']), f'=ROUND({at["利"]}{r}-{at["摊"]}{r},2)', ('m', True, 'r'))
        for i, t in enumerate(more):
            st(r, CI(at[('加', i)]), f'=IF({j}=0,0,INDEX({V[len(codes) + i]},{j}))', ('x', i), fmt=t[2], h='right')
    st(pub, 1, '公共的（没选' + OBJ + '）', 'pn', bg=AUTO); st(pub, 2, None, 'pb', bg=AUTO); G = lambda k: f'IF($B${h1 - 1}="本月",{pl_expr(k, lambda x: gd(bk, x, "S")).lstrip("+")},{pl_expr(k, lambda x: gd(bk, x, "T")).lstrip("+")})'
    line(pub, lambda q: f'ROUND({G(q)}-SUM({at_v[q]}),2)', 'p'); lab(ws, f'A{tr}', '合计（公司）'); put(ws, f'B{tr}', None, bg=SUB); line(tr, lambda q: G(q), 't')
    if fen:
        S = lambda c: f'SUM({at[c]}{a}:{at[c]}{end})'; st(pub, CI(at['摊']), f'=ROUND(-{S("摊")},2)', ('m', False, 'p')); st(pub, CI(at['净']), f'=ROUND({at["利"]}{pub}-{at["摊"]}{pub},2)', ('m', True, 'p')); st(tr, CI(at['摊']), f'=ROUND({S("摊")}+{at["摊"]}{pub},2)', ('m', False, 't')); st(tr, CI(at['净']), f'=ROUND({S("净")}+{at["净"]}{pub},2)', ('m', True, 't'))
    for i, t in enumerate(more):
        c = at[('加', i)]; tot = t[3] if len(t) > 3 else None; st(pub, CI(c), None, ('y', i), bg=AUTO); st(tr, CI(c), '=' + tot(cd) if tot else None, ('z', i), fmt=t[2], h='right', bold=True, bg=SUB, color=CUR)
    dim(ws, f'C{a}:{Z}{end}', f'$A{a}'); bk.objrow = dict(sheet=OBJV, a=a, end=end, tot=tr, pub=pub, at=at, sel=f'B{h1 - 1}', one=f'B{b0 - 1}')
    # 二、选一个看 12 个月
    bar(ws, b0 - 2, 'A', CL(W), f'="{"一" if top else "二"}、选一个{OBJ}，看"&年度&"年每个月"', GREEN); lab(ws, f'A{b0 - 1}', f'选{OBJ} →'); choose(ws, f'B{b0 - 1}', '=INDEX(选对象,1)', '选对象'); C2 = [('B', '本年累计')] + [(CL(2 + m), f'{m}月') for m in range(1, 13)]
    say(ws, f'C{b0 - 1}', f'=IF({sel}=0,"※ 请从下拉里选{OBJ}","只算选了这个{OBJ}的，没有分摊公共费用")', color='30561E')
    def val(k, c):
        m = CI(c) - 2; return f'=ROUND(SUM(C{{r}}:N{{r}}),2)' if m == 0 else f'=IF(OR({sel}=0,{m}>看月),0,ROUND({obj_sum(bk, sel, k, lambda p: AT(p, m), m, T2, m)},2))'
    P = pl_block(ws, b0 + 1, C2, val, GREEN); ws.row_dimensions[b0].height = 24
    for r in P.values():
        c = ws[f'B{r}']; c.value = c.value.replace('{r}', str(r)) if '{r}' in str(c.value) else c.value
    ws.freeze_panes = 'C1' if top else f'C{h1 + 1}'; bk.objone = dict(P, sel=f'B{b0 - 1}')
    return f'$A$1:{CL(W)}${max(pub, b0 + len(PL) + 1)}'


# ---------- 资金
def funds(bk):
    """一、每个账户（账户的币种，最右边折本位币）；二、每个月；三、每个类别（都折本位币）。汇率变动单独一栏"""
    ws = sheet(bk.wb, '资金汇总', '资金汇总 · 经营收支、投融资、内部转账分开', '第一段是每个账户自己的币种，最右边才折本位币；第二、三段都折本位币。内部转账、换汇是自己账户之间转钱，不算收入、支出。', [27] + [WZ] * 13, '806000'); Z = 'N'
    lab(ws, 'A3', '看哪一段 →'); choose(ws, 'B3', '本月', PERIOD); put(ws, 'C3', '=' + SPAN('$B$3'), bold=True, box=False); lo, na, p0 = aux(ws, 'Q', [('期间起', LOW('$B$3')), ('几个账户', f'=MAX($V$5:$V${4 + N_ACC})'), ('期初第几格', '=IF($B$3="本年累计",13,12+看月)')]); ups, dns = [b for b in bk.biz if b[3] != '支'], [b for b in bk.biz if b[3] == '支']
    H = ['期初余额', '经营收入\n(减退款)', '经营支出', '经营净额', '投融资收入', '投融资支出', '内部转入', '内部转出']
    def line(r, k, cols, op, pre, cd, bf, kx=''):
        """cols：资金 收、支、净、转入 和业务表的第几个栏名"""
        sr, zc, je, dj, y = cols; on = lambda f: f'=IF({pre},0,ROUND({f},2))'; q = lambda p: f',{p}_zx,{k}'; z = lambda col, sx: f'SUMIFS(资_{col}{q("资")},资_sx,{sx},{cd("资")})'; dh = lambda s, c: f'SUMIFS(资_{dj},资_dh,{k},{c("资")}{s})'
        F = dict(B=op + (f'+SUMIFS(资_{je}{q("资")},{bf("资")})+{dh("", bf)}' + ''.join(f'+SUMIFS({b[0]}_{b[y]}{q(b[0])},{bf(b[0])})' for b in bk.biz) if bf else ''), C=z(sr, '"<=1"') + ''.join(f'+SUMIFS({b[0]}_{b[y]}{q(b[0])},{cd(b[0])})' for b in ups), D=z(zc, '"<=1"') + ''.join(f'-SUMIFS({b[0]}_{b[y]}{q(b[0])},{cd(b[0])})' for b in dns), F=z(sr, 2), G=z(zc, 2), H=z(sr, 3) + '+' + dh(f',资_{dj},">0"', cd), I=z(zc, 3) + '-' + dh(f',资_{dj},"<0"', cd))
        for c, f in F.items():
            num(ws, f'{c}{r}', on(f))
        num(ws, f'E{r}', f'=ROUND(C{r}-D{r},2)', bold=True); num(ws, f'J{r}', f'=ROUND(B{r}+E{r}+F{r}-G{r}+H{r}-I{r}{kx.format(r)},2)', bold=True)
    bar(ws, 4, 'A', Z, '一、每个账户（账户自己的币种）', GOLD); a0, t0 = 7, 6; lab(ws, 'A6', '合计（折本位币）')
    for i, h in enumerate(['账户'] + H + ['期末余额', '币种', '月底汇率', HB('期初折'), HB('期末折')], 1):
        head(ws, (5, i), h, GOLD)
    ws.row_dimensions[5].height = 32
    for i in range(2, 13):
        put(ws, (6, i), None, bg=SUB)
    for i in range(1, N_ACC + 1):
        ws[f'V{4 + i}'].value = f'={f"N(V{3 + i})+" if i > 1 else ""}IF(INDEX(账户表,{i})<>"",1,0)'; q = a0 + i - 1; c = f'$U{q}'; ws[f'U{q}'].value = f'=IF({i}>{na},0,MATCH({i},$V$5:$V${4 + N_ACC},0))'; cy = f'INDEX(账户币,{m1(c)})'
        put(ws, f'A{q}', f'=IF({c}=0,"",INDEX(账户表,{c}))'); line(q, c, ('ys', 'yz', 'yn', 'cz', 4), f'INDEX(账户原,{c})', f'{c}=0', lambda p: IN_(p, lo), lambda p: BE(p, lo))
        put(ws, f'K{q}', f'=IF({c}=0,"",IF({cy}=0,参_本位币,INDEX(汇_名,{m1(cy)})))', h='center'); num(ws, f'L{q}', f'=IF({c}=0,0,IF({cy}=0,1,INDEX(汇_底,{m1(cy)},13+看月)))', '#,##0.00####;[Red]-#,##0.00;"-"')
        for x, col, pos in (('M', 'B', p0), ('N', 'J', '13+看月')):
            num(ws, f'{x}{q}', f'=IF({c}=0,0,IF({cy}=0,{col}{q},INDEX(汇_值,{m1(c)},{pos})))', bold=x == 'N')
    r = a0 + N_ACC; total(ws, t0, 'MN', a0, r - 1); hide(ws, 'U', 'V'); dim(ws, f'B{a0}:{Z}{r - 1}', f'$A{a0}'); say(ws, 'F3', f'=IF(ABS(N6-{"-".join(gd(bk, k, "R") for k in CASHES)})<0.01,"✔ 期末等于资产负债表的货币资金","※ 期末跟资产负债表的货币资金不一样")', color='30561E'); bk.fund_ok = '资金汇总!$F$3'
    r += 1; bar(ws, r, 'A', Z, '="二、"&年度&"年每个月（都折"&参_本位币&"）"', GOLD); ws.row_dimensions[r + 1].height = 32
    for i, h in enumerate(['月份'] + H + ['期末余额', '月底调汇\n(汇率变动)'], 1):
        head(ws, (r + 1, i), h, GOLD)
    m0 = r + 2; W = '">0"'; rv = lambda p: f'SUM(INDEX(汇_差,1,{p}):INDEX(汇_差,{N_ACC},{p}))'
    for m in range(1, 13):
        q = r + 1 + m; put(ws, f'A{q}', f'{m}月', h='center'); line(q, W, ('sr', 'zc', 'je', 'dj', 1), 'SUM(账户期初)+' + rv(13) if m == 1 else f'J{q - 1}', f'{m}>看月', lambda p: AT(p, m), (lambda p: f'{p}_ym,">0",{p}_ym,"<"&(年零+1)') if m == 1 else None, '+K{}'); num(ws, f'K{q}', f'=IF({m}>看月,0,ROUND({rv(13 + m)}-{rv(12 + m)},2))')
    r += 14; lab(ws, f'A{r}', '本年合计')
    for c in 'CDEFGHIK':
        total(ws, r, c, m0, r - 1)
    num(ws, f'B{r}', f'=B{m0}', MON, True, SUB, CUR); num(ws, f'J{r}', f'=INDEX(J{m0}:J{r - 1},看月)', MON, True, SUB, CUR)
    r += 2; bar(ws, r, 'A', Z, '="三、钱花在哪里、从哪里来（"&$B$3&"，都折"&参_本位币&"，收入是正数、支出是负数）"', GOLD); r += 1; head(ws, f'A{r}', '收/支类别', GOLD); head(ws, f'B{r}', '属性', GOLD); head(ws, f'C{r}', '金额', GOLD); s0 = r + 1; am = 'je'
    def cat(t, sx, f):
        nonlocal r
        r += 1; put(ws, f'A{r}', t); put(ws, f'B{r}', sx, h='center'); num(ws, f'C{r}', f)
    for b in bk.biz:
        cat(b[2], '经营', f'=ROUND(SUMIFS({b[0]}_{b[1]},{b[0]}_zx,">0",{IN_(b[0], lo)}),2)')
    for k in range(1, N_LB + 1):
        cat(f'=INDEX(类别表,{k})', f'=INDEX(类别属性,{k})', f'=IF(OR($A{r + 1}="",INDEX(类别码,{k})={XFER}),0,ROUND(SUMIFS(资_{am},资_lb,{k},{IN_("资", lo)}),2))')
    cat('没登记的类别、转账没选对方', None, f'=ROUND(SUMIFS(资_{am},资_lb,0,{IN_("资", lo)})+SUMIFS(资_{am},资_gm,{XFER},资_dh,0,{IN_("资", lo)}),2)'); dim(ws, f'C{s0}:C{r}', f'$A{s0}')
    cat('换汇的差额', None, f'=ROUND(SUMIFS(资_{am},资_gm,{XFER},资_dh,">0",{IN_("资", lo)})+SUMIFS(资_dj,资_dh,">0",{IN_("资", lo)}),2)'); cat('月底调汇（外币账户的汇率变动）', None, f'=ROUND({rv("13+看月")}-{rv(p0)},2)')
    r += 1; lab(ws, f'A{r}', '合计（资金增加）'); put(ws, f'B{r}', None, bg=SUB); total(ws, r, 'C', s0, r - 1)
    say(ws, f'D{r}', f'=IF(ROUND(C{r}-N6+M6,2)=0,"✔ 等于上面期末减期初","※ 跟上面期末减期初差 "&FIXED(C{r}-N6+M6,2))', color='30561E'); ws.freeze_panes = 'B7'; bk.fund = dict(tot=6, a=a0, m=m0, cat=s0, end=r); bk.fund_ok2 = f'资金汇总!$D${r}'
    return f'$A$1:${Z}${r}'


def detail(bk):
    """账户明细：bk.mx 的每一张来源 dict(k＝挑行的名称, p, cat, zy, who, up＝收入栏, dn＝支出栏[, yu, yd 原币])"""
    n = N_ZM; S = bk.mx; ws = sheet(bk.wb, '账户明细', '账户明细 · 一个账户一笔一笔看', f'选账户和日期（日期空着＝看的那个月）。金额都是这个账户的币种，最右边折本位币。跟银行对账单对账用，最多列 {n} 笔。', [6, 12, 26, 34, 24, WZ, WZ, WZ, WZ, WZ], '806000'); X0 = CL(13); XN = CL(CI(X0) + 1)
    lab(ws, 'A3', '账户'); choose(ws, 'B3', '=INDEX(账户表,1)', '选账户'); join(ws, 'B3', 'C3'); lab(ws, 'D3', '从哪一天到哪一天 →'); choose(ws, 'E3', None, None, DAYIN); choose(ws, 'F3', None, None, DAYIN); join(ws, 'F3', 'G3')
    z, lo, hi, cnt, op, oy = aux(ws, X0, [('账户', PICK('$B$3', '账户表')), ('从', '=MAX(启用日,IF(N($E$3)>0,$E$3,月初))'), ('到', '=IF(N($F$3)>0,$F$3,MAX(月末,N($E$3)))'), ('几笔', '=' + '+'.join(f'COUNTIF({s["k"]},">0")' for s in S)), ('期初', None), ('币种', None)]); b = lambda p: f'{p}_ym,">0",{p}_rq,"<"&{lo}'
    ws[f'{XN}5'].value = f'=IF({z}=0,0,ROUND(INDEX(账户原,{m1(z)})+SUMIFS(资_yn,资_zx,{z},{b("资")})+SUMIFS(资_cz,资_dh,{z},{b("资")})' + ''.join(f'+SUMIFS({x[0]}_{x[4]},{x[0]}_zx,{z},{b(x[0])})' for x in bk.biz) + ',2))'
    ws[f'{XN}6'].value = f'=IF({z}=0,"",IF(INDEX(账户币,{m1(z)})=0,参_本位币,INDEX(汇_名,INDEX(账户币,{m1(z)}))))'
    for k, a in (('明_户', z), ('明_起', lo), ('明_止', hi)):
        bk.name(k, f'账户明细!{a}')
    say(ws, 'A4', f'=IF({z}=0,"※ 请选账户",YEAR({lo})&"/"&MONTH({lo})&"/"&DAY({lo})&"～"&YEAR({hi})&"/"&MONTH({hi})&"/"&DAY({hi})&"　共 "&{cnt}&" 笔"&IF({cnt}>{n},"　※ 只列前 {n} 笔（合计是全部的），要看后面的请缩短日期","")&"　期末余额 "&FIXED({op}+$F$6-$G$6,2)&" "&{oy})')
    for i, h in enumerate(['序', '日期', '类别', '摘要', '对方'] + [f'="{t}（"&{oy}&"）"' for t in ('收入', '支出', '余额')] + [HB('收入折'), HB('支出折')], 1):
        head(ws, (5, i), h, GOLD)
    put(ws, 'A6', None, bg=SUB); put(ws, 'B6', f'={lo}', DAY, 'center', bg=SUB); put(ws, 'C6', '期初余额', bold=True, bg=SUB); put(ws, 'D6', '右边两格是本段合计 →', size=9, color='8B5E00', bg=SUB); put(ws, 'E6', None, bg=SUB); tot = lambda q: '=ROUND(' + ('+'.join(f'SUMIF({s["k"]},">0",{s["p"]}_{s[q]})' for s in S if s.get(q)) or '0') + ',2)'
    num(ws, 'F6', tot('yu'), MON, True, SUB, CUR); num(ws, 'G6', tot('yd'), MON, True, SUB, CUR); num(ws, 'H6', f'={op}', BAL, True, SUB)              # 合计从取数表加，不看列出来几笔
    num(ws, 'I6', tot('up'), MON, True, SUB, CUR); num(ws, 'J6', tot('dn'), MON, True, SUB, CUR)
    Z, T, J = merged(ws, n, 7, [s['k'] for s in S], CL(CI(X0) + 3), cnt); st = Stamp(ws); val = lambda s, q, j: f'INDEX({s["p"]}_{s[q]},{j})' if s.get(q) else '0'
    for k in range(1, n + 1):
        r = 6 + k; q, t, j = f'${Z}{r}', f'${T}{r}', f'${J}{r}'; pick = lambda f: f'=IF({q}=0,"",{pick_src(t, [f(s) for s in S])})'
        L = [(f'=IF({q}=0,"",{k})', '0', 'center'), (f'=IF({q}=0,"",INT({q}/10^7))', DAY, 'center'), (pick(lambda s: s['cat'](j)), None, 'left'), (pick(lambda s: s['zy'](j)), None, 'left'), (pick(lambda s: s['who'](j)), None, 'left'), (pick(lambda s: val(s, 'yu', j)), MON, 'right'), (pick(lambda s: val(s, 'yd', j)), MON, 'right'), (f'=IF({q}=0,"",ROUND(H{r - 1}+N(F{r})-N(G{r}),2))', BAL, 'right'), (pick(lambda s: val(s, 'up', j)), MON, 'right'), (pick(lambda s: val(s, 'dn', j)), MON, 'right')]
        for i, (f, fm, h) in enumerate(L, 1):
            st(r, i, f, i, fmt=fm, h=h)
    ws.freeze_panes = 'A7'; ws.print_title_rows = '1:5'; print_to(bk, ws, 'J', f'7+MIN({n},{cnt})')


# ---------- 库存
def stock_view(bk):
    n = min(N_HP, 500); WHO = '仓库、' if N_WH else ''
    ins = [('采购进来\n(减退货)', 'in')] + ([('加工入库', 'mk')] if WIPS else []) + ([('从别的仓库\n调进来', 'ti')] if '调到' in C[JH] else []); outs = [('领用' + ('、加工领料' if WIPS else ''), 'use')] + ([('卖出', 'sell')] if bk.out else []) + ([('调到别的仓库', 'to')] if '调到' in C[JH] else []); G = [('期初', 'op')] + ins + outs + [('盘点、调整\n补差', 'adj'), ('期末', 'end')]; W = 3 + 2 * len(G) + 3
    ws = sheet(bk.wb, '进销存', '进销存 · 每种东西进多少、用多少、剩多少', f'选{WHO}期间。成本按移动加权平均自动算；期末数量是红字＝先用了还没录进货，或者漏录了。', [24, 9, 7] + [11, 15] * len(G) + [12, 11, 14], '7030A0'); L0 = W + 2; w0 = '">0"'
    lab(ws, 'A3', '期间 →'); choose(ws, 'B3', '本月', PERIOD); join(ws, 'B3', 'C3')
    if N_WH:
        lab(ws, 'D3', '仓库 →'); choose(ws, 'E3', None, '选仓库'); join(ws, 'E3', 'F3')
    lo, wx, cnt, neg, low = aux(ws, CL(L0), [('期间起', LOW('$B$3')), ('仓库', f'=IF($E$3="",0,IFERROR(MATCH($E$3,仓库表,0),0))' if N_WH else 0), ('几种', f'=MAX(${CL(L0 + 4)}$7:${CL(L0 + 4)}${6 + N_HP})'), ('期末负数', None), ('低于最低库存', None)]); J, Q, X = CL(L0 + 3), CL(L0 + 4), CL(L0 + 5)
    ws[neg.replace('$', '')].value = f'=COUNTIF(${X}$7:${X}${6 + N_HP},"<"&-0.00001)'; ws[low.replace('$', '')].value = f'=SUMPRODUCT((货品低>0)*(ROUND(货品低-${X}$7:${X}${6 + N_HP},4)>0))'; wc = f'IF({wx}=0,">0",{wx})'
    say(ws, 'G3' if N_WH else 'D3', f'={SPAN("$B$3")}' + (f'&IF($E$3="","　全部仓库",IF({wx}=0,"　※ 没选对仓库",""))' if N_WH else '') + f'&IF({cnt}>{n},"　※ 超过 {n} 种，后面的没列出来（合计不对）","")')
    for a, t in (('A', '名称'), ('B', '分类'), ('C', '单位')):
        head(ws, f'{a}4', t, PURPLE); head(ws, f'{a}5', None, PURPLE); ws.merge_cells(f'{a}4:{a}5')
    ws.row_dimensions[4].height = 32
    for i, (t, _) in enumerate(G):
        a, b = CL(4 + 2 * i), CL(5 + 2 * i); head(ws, f'{a}4', t, PURPLE); head(ws, f'{b}4', None, PURPLE); ws.merge_cells(f'{a}4:{b}4'); head(ws, f'{a}5', '数量', PURPLE); head(ws, f'{b}5', '金额', PURPLE)
    for i, t in enumerate(('期末均价', '最低库存', '提醒')):
        c = CL(W - 2 + i); head(ws, f'{c}4', t, PURPLE); head(ws, f'{c}5', None, PURPLE); ws.merge_cells(f'{c}4:{c}5')
    lab(ws, 'A6', '合计')
    for i in range(2, W + 1):
        c = CL(i); num(ws, f'{c}6', f'=ROUND(SUM({c}7:{c}{6 + n}),2)' if 4 <= i < W - 2 and i % 2 else None, MON, True, SUB, CUR)
    # 取数表先看每一行算不算（调出、调进各一栏：0 不算、100 选的期间以前、其他＝期间里的哪一种类型），再照货品一笔一笔往上累计；这里每一格只拿那种货品的合计，不用再把整张表加一遍
    bk.name('存_起', f'进销存!{lo}'); bk.name('存_仓', f'进销存!{wx}'); ok = lambda w: f'IF(存_仓=0,{w}>0,{w}=存_仓)' if N_WH else f'{w}>0'; D_ = '调到' in C[JH]; E_ = EXTRA; late = lambda v: f'OR({v["ym"]}<=0,{v["ym"]}>看年月)'; plus = lambda *x: '+'.join(q for q in x if q)
    bk.key('进', '存', '哪一种(选的期间)', lambda v, r: f'IF(OR({v["hx"]}=0,{late(v)}),0,IF({ok(v["w1"])},IF({v["ym"]}<存_起,100,{v["tp"]}),0))'); D_ and bk.key('进', '调', '调进来(选的期间)', lambda v, r: f'IF(OR({v["hx"]}=0,{v["tp"]}<>6,{late(v)}),0,IF({ok(v["w2"])},IF({v["ym"]}<存_起,100,6),0))')
    a_, b_ = lambda v: cell(v['存']), lambda v: cell(v['调']); fe = lambda v: f'+{v["fe"]}' if E_ else ''; is_ = lambda x, *t: f'{x}={t[0]}' if len(t) == 1 else 'OR(' + ','.join(f'{x}={i}' for i in t) + ')'; if_ = lambda c, x: f'IF({c},{x},0)'
    MV = {'op': (lambda v: plus(if_(is_(a_(v), 100), v['dq']), D_ and if_(is_(b_(v), 100), v['sl'])), lambda v: plus(if_(is_(a_(v), 100), v['iv']), D_ and if_(is_(b_(v), 100), f'{v["yk"]}-{v["cx"]}{fe(v)}'))),
          'in': (lambda v: if_(is_(a_(v), 2, 3), v['dq']), lambda v: if_(is_(a_(v), 2, 3), v['je'] + fe(v))), 'mk': (lambda v: if_(is_(a_(v), 9), v['sl']), lambda v: if_(is_(a_(v), 9), v['lz'] + fe(v))), 'ti': (lambda v: if_(is_(b_(v), 6), v['sl']), lambda v: if_(is_(b_(v), 6), v['yk'] + fe(v))),
          'use': (lambda v: if_(is_(a_(v), 4, *([8] * WIPS)), v['sl']), lambda v: if_(is_(a_(v), 4, *([8] * WIPS)), v['cx'])), 'to': (lambda v: if_(is_(a_(v), 6), v['sl']), lambda v: if_(is_(a_(v), 6), v['yk'])), 'adj': (lambda v: if_(is_(a_(v), 5), v['sl']), lambda v: '-(' + plus(if_(is_(a_(v), 2, 3, 5, 7, *([9] * WIPS)), v['cx']), D_ and if_(is_(b_(v), 6), v['cx'])) + ')')}
    name_ = {g: t.split('\n')[0] for t, g in G}; tot = {}      # {(哪一栏, 0 数量 1 金额): [(前缀, 正负, 公式名称)]}
    for g in [g for _, g in G[:-1]]:
        for i in (0, 1):
            tot[g, i] = [('进', '+', bk.total('进', 'hx', f'{g}{"数额"[i]}', name_[g] + ('数量', '金额')[i], lambda v, r, g=g, i=i: MV[g][i](v)))] if g in MV else []
    any_ = [('进', bk.total('进', 'hx', '有货', '选的仓库有动过', lambda v, r: f'IF({plus(a_(v), D_ and b_(v))}>0,1,0)'))]; end_ = [('进', '+', bk.total('进', 'hx', '月底存', '到月底一共剩几个(全部仓库)', lambda v, r: f'IF(OR({late(v)},{v["w1"]}<=0{"," + v["tp"] + "=6" if D_ else ""}),0,{v["dq"]})'))]; by = lambda o: o.get('by', o['hx'])
    for o in bk.out:                                                # 业务表卖出去的：hx＝第几种货品（不出库的＝0）；by＝用哪一栏串起来（不写＝hx）
        p = o['p']; out = lambda v, o=o: '' if by(o) == o['hx'] else f'{v[o["hx"]]}=0,'; bk.key(p, '存', '出库(选的期间)', lambda v, r, o=o: f'IF(OR({v[o["hx"]]}=0,{late(v)}),0,' + (f'IF({ok(v[o["w"]])},' if N_WH and o.get('w') else '(') + f'IF({v["ym"]}<存_起,1,2)' + (',0))' if N_WH and o.get('w') else '))'))
        for n_, g, sg in ((1, 'op', '-'), (2, 'sell', '+')):
            for i, c in enumerate(('sl', 'cb')):
                tot[g, i].append((p, sg, bk.total(p, by(o), f'{"前卖"[n_ - 1]}{"数额"[i]}', ('以前卖出', '卖出')[n_ - 1] + ('数量', '成本')[i], lambda v, r, o=o, n_=n_, c=c: f'IF({cell(v["存"])}={n_},{v[o[c]]},0)')))
        any_.append((p, bk.total(p, by(o), '有货', '选的仓库有动过', lambda v, r: f'IF({cell(v["存"])}>0,1,0)'))); end_.append((p, '-', bk.total(p, by(o), '月底卖', '到月底一共卖出(全部仓库)', lambda v, r, o=o, out=out: f'IF(OR({out(v)}{late(v)}),0,{v[o["sl"]]})')))
    src_ = ['进'] + [o['p'] for o in bk.out]; ro = {p: CL(L0 + 6 + i) for i, p in enumerate(src_)}; me = {p: CL(L0 + 6 + len(src_) + i) for i, p in enumerate(src_)}; key_ = {'进': 'hx', **{o['p']: by(o) for o in bk.out}}      # 右边藏的：每种货品（ro）、列出来的每一行（me）在取数表第几行
    st = Stamp(ws); hide(ws, *ro.values(), *me.values())
    for j in range(1, N_HP + 1):
        r = 6 + j
        for p, c in ro.items():
            ws[f'{c}{r}'].value = f'=IF(INDEX(货品表,{j})="",0,{first(f"{p}_{key_[p]}", j)})'
        ws[f'{Q}{r}'].value = f'={f"N({Q}{r - 1})+" if j > 1 else ""}IF({"+".join(got(q, f"${ro[p]}{r}") for p, q in any_)}>0,1,0)'; ws[f'{X}{r}'].value = f'=ROUND({"".join(sg + got(q, f"${ro[p]}{r}") for p, sg, q in end_).lstrip("+")},4)'
    for k in range(1, n + 1):
        r = 6 + k; j = f'${J}{r}'; ws[f'{J}{r}'].value = f'=IF({k}>{cnt},0,MATCH({k},${Q}$7:${Q}${6 + N_HP},0))'; on = lambda f, z='0': f'=IF({j}=0,{z},{f})'
        for p, c in me.items():
            ws[f'{c}{r}'].value = on(f'INDEX(${ro[p]}$7:${ro[p]}${6 + N_HP},{j})')
        for i, q in enumerate(('货品表', '货品类', '货品单位'), 1):
            st(r, i, on(f'INDEX({q},{j})', '""'), i, h='left' if i == 1 else 'center')
        for i, (_, g) in enumerate(G[:-1]):
            q, m = ('ROUND(' + ''.join(sg + got(nm, f'${me[p]}{r}') for p, sg, nm in tot[g, z]).lstrip('+') + f',{(4, 2)[z]})' for z in (0, 1)); st(r, 4 + 2 * i, on(q), 'q', fmt=QTY, h='right'); st(r, 5 + 2 * i, on(m), 'm', fmt=MON, h='right')
        sg = lambda o: f'{CL(4 + o)}{r}' + ''.join(f'{"-" if g in ("use", "sell", "to") else "+"}{CL(4 + 2 * i + o)}{r}' for i, (_, g) in enumerate(G[1:-1], 1)); e = 4 + 2 * (len(G) - 1); a, b = CL(e), CL(e + 1)
        st(r, e, f'=ROUND({sg(0)},4)', 'q'); st(r, e + 1, f'=ROUND({sg(1)},2)', 'm'); st(r, W - 2, f'=IF({a}{r}<=0,0,ROUND({b}{r}/{a}{r},4))', 'p', fmt='#,##0.00##;[Red]-#,##0.00##;"-"', h='right'); st(r, W - 1, on(f'INDEX(货品低,{j})'), 'q')
        st(r, W, on(f'IF({a}{r}<-0.00001,"※ 不够，漏录进货？",IF(AND({CL(W - 1)}{r}>0,INDEX(${X}$7:${X}${6 + N_HP},{j})<{CL(W - 1)}{r}),"△ 该补货了",IF(AND({a}{r}=0,ABS({b}{r})>1),"△ 数量 0、金额不是 0","")))', '""'), 'w', size=9)
    e = CL(4 + 2 * (len(G) - 1)); marks(ws, f'{CL(W)}7:{CL(W)}{6 + n}'); ws.conditional_formatting.add(f'{e}7:{e}{6 + n}', FormulaRule(formula=[f'{e}7<0'], font=RED, fill=WARN)); dim(ws, f'D7:{CL(W - 1)}{6 + n}', '$A7'); hide(ws, J, Q, X); ws.freeze_panes = 'B7'; ws.print_title_rows = '4:5'; print_to(bk, ws, CL(W), f'7+MIN({n},{cnt})')
    bk.stk = dict(neg=f'进销存!{neg}', low=f'进销存!{low}', G=[g for _, g in G], n=n, sel='E3'); tot = f'(SUMIFS(进_iv,进_w1,">0",{END("进")})' + (f'+SUMIFS(进_yk,进_w2,">0",{END("进")})-SUMIFS(进_cx,进_w2,">0",{END("进")})' + (f'+SUMIFS(进_fe,进_w2,">0",{END("进")})' if E_ else '') if D_ else '') + ''.join(f'-SUMIFS({o["p"]}_{o["cb"]},{o["p"]}_{o["hx"]},">0",{END(o["p"])})' for o in bk.out) + ')'; bk.stk_ok = f'ABS({tot}-{gd(bk, STK, "R")})'


# ---------- 往来、对账单
def party(bk, note='选应收还是应付。收付款先抵最早的，红字是超过 90 天、或过了账期的。'):
    n, S = N_DW + 1, SIDES; ws = sheet(bk.wb, '应收应付', '应收应付 · 谁欠我们、我们欠谁', note, [6, 30, 9] + [WZ] * 12, '30561E'); lab(ws, 'A3', '看'); choose(ws, 'B3', S[1]['t'], '"' + ','.join(x['t'] for x in S.values()) + '"')
    s, cnt = aux(ws, 'S', [('边', '=' + chain([(f'$B$3="{S[i]["t"]}"', str(i)) for i in S if i > 1], '1')), ('几个', '=COUNT(看_键)')]); bk.name('应_边', f'应收应付!{s}'); us = lambda a, b: chain([(f'{s}={i}', f'"{a if S[i]["s"] > 0 else b}"') for i in list(S)[:-1]], f'"{a if S[max(S)]["s"] > 0 else b}"')
    say(ws, 'C3', f'=年度&"年"&看月&"月　都是单位自己的结算币种，最后一栏才折"&参_本位币&"。"&{us("正数＝对方欠我们，负数＝我们预收的", "正数＝我们欠对方，负数＝我们预付的")}')
    for i, h in enumerate(['序', '单位', '币种', '年初余额', '本年增加', '=' + us('本年收款', '本年付款'), '期末余额', '本月增加', '=' + us('本月收款', '本月付款'), '30 天内', '31～60 天', '61～90 天', '90 天以上', f'=IF({s}=1,"过了账期的","")', HB('期末折')], 1):
        head(ws, (4, i), h, GREEN)
    ws.row_dimensions[4].height = 24; lab(ws, 'A5', '合'); lab(ws, 'B5', '合计（折本位币）'); [put(ws, (5, i), None, bg=SUB) for i in range(3, 15)]; total(ws, 5, 'O', 6, 5 + n); st = Stamp(ws)
    for k in range(1, n + 1):
        r = 5 + k; j = f'$V{r}'; ws[f'V{r}'].value = f'=IF({k}>{cnt},0,MATCH(LARGE(看_键,{k}),看_键,0))'; st(r, 1, f'=IF({j}=0,"",{k})', 'a', h='center'); st(r, 2, f'=IF({j}=0,"",INDEX(往_名,{j}))', 'b'); st(r, 3, f'=IF({j}=0,"",IF(INDEX(往_币,{j})=0,参_本位币,INDEX(汇_名,INDEX(往_币,{j}))))', 'c', h='center')
        for i, q in enumerate(('初', '增', '收', '末', '月增', '月收', 'a30', 'a60', 'a90', 'a99', '逾', '折末'), 4):
            st(r, i, f'=IF({j}=0,0,INDEX(看_{q},{j}))' if q != '逾' else f'=IF(OR({j}=0,{s}<>1),0,INDEX(往_逾,{j}))', 'm' + str(q in ('末', '折末')), fmt=MON, h='right', bold=q in ('末', '折末'))
    dim(ws, f'D6:O{5 + n}', '$B6'); [ws.conditional_formatting.add(f'{c}6:{c}{5 + n}', FormulaRule(formula=[f'{c}6>0.004'], font=RED)) for c in 'MN']; hide(ws, 'V'); ws.freeze_panes = 'D6'; ws.print_title_rows = '3:4'; print_to(bk, ws, 'O', f'6+{cnt}')


DZ_MID = [('单号', 'dh', None, 'center', 14), ('数量', 'sl', QTY, 'right', 11), ('单价', 'dj', '#,##0.00##;[Red]-#,##0.00##;""', 'right', 17)]


def upper_(x, d):
    """金额大写：一格一格拼（不用 DBNum2，WPS、LibreOffice 都认）。d：7 格，最后一格是结果，到 9 万亿"""
    T, D_ = f'TEXT(ROUND(ABS({x})*100,0),"000000000000000")', lambda i: f'MID("零壹贰叁肆伍陆柒捌玖",VALUE(MID({d[0]},{i},1))+1,1)'; v = lambda i: f'MID({d[0]},{i},1)'
    def grp(a, before):
        z = lambda i: f'{v(i)}="0"'; n = lambda i: f'{v(i)}<>"0"'; rest = lambda i: f'VALUE(MID({d[0]},{i},{a + 4 - i}))>0'; lead = f'IF(AND({z(a)},{before}),"零","")&' if before else ''
        return f'=IF(VALUE(MID({d[0]},{a},4))=0,"",{lead}IF({n(a)},{D_(a)}&"仟","")&IF({n(a + 1)},{D_(a + 1)}&"佰",IF(AND({n(a)},{rest(a + 2)}),"零",""))&IF({n(a + 2)},{D_(a + 2)}&"拾",IF(AND({n(a + 1)},{n(a + 3)}),"零",""))&IF({n(a + 3)},{D_(a + 3)},""))'
    hi = lambda k: f'VALUE(LEFT({d[0]},{k}))>0'; jf = f'IF(VALUE(RIGHT({d[0]},2))=0,"整",IF({v(14)}<>"0",{D_(14)}&"角",IF({hi(13)},"零",""))&IF({v(15)}<>"0",{D_(15)}&"分","整"))'
    return [f'={T}', grp(2, hi(1)), grp(6, hi(5)), grp(10, hi(9)), f'=IF({v(1)}<>"0",{D_(1)}&"万","")', f'={d[4]}&{d[1]}&IF({hi(5)},"亿","")&{d[2]}&IF({d[2]}<>"","万","")&{d[3]}&IF({hi(13)},"元","")', f'=IF({x}<0,"负","")&IF(ROUND({x},2)=0,"零元整",{d[5]}&{jf})']


def statement(bk):
    """对账单：bk.dz 的每一张来源 dict(p[, k 挑行名称], up/dn 增加、减少的栏, zy 摘要(j), bz 备注[, 中间栏的键: 函数(j)])；中间栏 bk.dz_mid"""
    n = N_DZ; mid = getattr(bk, 'dz_mid', DZ_MID); S = bk.dz; m = len(mid); U, D_, BL, ZB, BZ = (CL(4 + m + i) for i in range(5)); K0 = 4 + m + 6; ws = sheet(bk.wb, '对账单', None, None, [6, 12, 32] + [x[4] for x in mid] + [WZ, WZ, WZ, WZ, 22], '30561E'); SD = lambda a, b: chain([(f'$B$4="{x["t"]}"', f'"{a if x["s"] > 0 else b}"') for x in list(SIDES.values())[1:]], f'"{a}"')
    lab(ws, 'A3', '对方'); choose(ws, 'B3', None, '选单位', show=False); join(ws, 'B3', 'C3'); lab(ws, 'A4', '看'); choose(ws, 'B4', SIDES[1]['t'], '"' + ','.join(x['t'] for x in SIDES.values()) + '"'); lab(ws, f'{ZB}3', '从'); lab(ws, f'{ZB}4', '到'); choose(ws, f'{BZ}3', None, None, DAYIN); choose(ws, f'{BZ}4', None, None, DAYIN); kk = lambda s: s.get('k') or f'{s["p"]}_dz'
    XX = aux(ws, CL(K0), [('单位', PICK('$B$3', '单位表')), ('边', '=' + chain([(f'$B$4="{x["t"]}"', str(i)) for i, x in SIDES.items() if i > 1], '1')), ('从', f'=MAX(启用日,IF(N(${BZ}$3)>0,${BZ}$3,年初))'), ('到', f'=IF(N(${BZ}$4)>0,${BZ}$4,月末)'), ('键', None), ('几笔', '=' + '+'.join(f'COUNTIF({kk(x)},">0")' for x in S)), ('期初', None), ('币种', None), ('期末', None)] + [('大写', None)] * 7); (dx, s, lo, hi, key, cnt, op, cy, ed), dg = XX[:9], XX[9:]; X = CL(K0 + 1)
    ws[f'{X}5'].value = f'=IF({dx}=0,-1,{s}*10^6+{dx})'; bf = lambda p: f'{p}_ym,">0",{p}_rq,"<"&{lo}'; side = lambda d: f'SUMIF(期_dx,{dx},期_{SIDES[d]["t"]})' + ''.join(f'{"+" if g > 0 else "-"}SUMIFS({p}_{am},{p}_{k},{key},{bf(p)})' for p, k, _, g, _, am in bk.pty[d])
    ws[f'{X}7'].value = f'=IF({key}<0,0,ROUND({by_side(side, s)},2))'
    ws[f'{X}8'].value = f'=IF({dx}=0,"",IF(INDEX(单位币,{dx})=0,参_本位币,INDEX(汇_名,INDEX(单位币,{dx}))))'; ws[f'{X}9'].value = f'=ROUND({op}+${U}$6-${D_}$6,2)'
    [setattr(ws[a.replace('$', '')], 'value', f) for a, f in zip(dg, upper_(ed, dg))]
    for k, a in (('对_键', key), ('对_起', lo), ('对_止', hi)):
        bk.name(k, f'对账单!{a}')
    ws['A1'].value = f'=公司名&"　"&{SD("应收账款对账单", "应付账款对账单")}'; say(ws, 'D3', f'=IF($B$3="","← 先选对方单位（可以直接打名字）；日期空着＝今年 1 月 1 日到选的月底",IF({dx}=0,"※ 对方没登记在【基础资料】","共 "&{cnt}&" 笔"&IF({cnt}>{n},"　※ 只列前 {n} 笔（合计是全部的），要看后面的请缩短日期","")))', size=9)
    put(ws, 'A2', f'=IF({key}<0,"",$B$3&"："&YEAR({hi})&"年"&MONTH({hi})&"月"&DAY({hi})&"日"&"止，"&{SD("你方欠我方 ", "我方欠你方 ")}&{cy}&" "&FIXED({ed},2)&"（大写："&{cy}&{dg[-1]}&"）")', bold=True, size=11, color=CUR, box=False); ws.row_dimensions[2].height = 26
    for i, h in enumerate(['序', '日期', '摘要'] + [x[0] for x in mid] + [f'={SD("应收增加", "应付增加")}', f'={SD("收款", "付款")}', '余额', HB('这一笔折'), '备注'], 1):
        head(ws, (5, i), h, GREEN)
    ws.row_dimensions[5].height = 17 * max(1, *(x[0].count('\n') + 1 for x in mid)) + 6
    for i in range(1, 5 + m + 4):
        put(ws, (6, i), None, bg=SUB)
    put(ws, 'B6', f'={lo}', DAY, 'center', bg=SUB); put(ws, 'C6', '期初余额（增加、减少是合计）', bold=True, bg=SUB, size=9); tot = lambda q: '=ROUND(' + '+'.join(f'SUMIF({kk(x)},">0",{x["p"]}_{x[q]})' for x in S if x.get(q)) + ',2)'
    num(ws, f'{U}6', tot('up'), MON, True, SUB, CUR); num(ws, f'{D_}6', tot('dn'), MON, True, SUB, CUR); num(ws, f'{BL}6', f'={op}', BAL, True, SUB); num(ws, f'{ZB}6', '=ROUND(' + ''.join(f'{"+" if q == "zu" else "-"}SUMIF({kk(x)},">0",{x["p"]}_{x[q]})' for x in S for q in ('zu', 'zd') if x.get(q)).lstrip('+') + ',2)', MON, True, SUB, CUR)                      # 合计从取数表加，不看列出来几笔
    for i, x in enumerate(mid):                                     # 中间栏要合计的：第 6 个元素写 True，来源的那个键写栏名（不是函数）
        if len(x) > 5 and x[5]:
            num(ws, f'{CL(4 + i)}6', '=ROUND(' + ('+'.join(f'SUMIF({kk(y)},">0",{y["p"]}_{y[x[1]]})' for y in S if isinstance(y.get(x[1]), str)) or '0') + ',4)', x[2], True, SUB, CUR)
    Z, T, J = merged(ws, n, 7, [kk(x) for x in S], CL(K0 + 3), cnt); st = Stamp(ws)
    for k in range(1, n + 1):
        r = 6 + k; q, t, j = f'${Z}{r}', f'${T}{r}', f'${J}{r}'; get = lambda x, a, no='""': no if not x.get(a) else (x[a](j) if callable(x[a]) else f'INDEX({x["p"]}_{x[a]},{j})'); pick = lambda a, no='""', els='""': f'=IF({q}=0,{els},{pick_src(t, [get(x, a, no) for x in S])})'
        L = [(f'=IF({q}=0,"",{k})', '0', 'center'), (f'=IF({q}=0,"",INT({q}/10^7))', DAY, 'center'), (pick('zy', els=f'IF({cnt}=0,"",IF({k}={cnt}+2,"我方（盖章）：",""))'), None, 'left')] + [(pick(x[1]), x[2], x[3]) for x in mid]
        L += [(pick('up', '0', f'IF({cnt}=0,"",IF({k}={cnt}+2,"对方核对（盖章）：",""))'), MON, 'right'), (pick('dn', '0'), MON, 'right'), (f'=IF({q}=0,"",ROUND({BL}{r - 1}+N({U}{r})-N({D_}{r}),2))', BAL, 'right'), (f'=IF({q}=0,"",{pick_src(t, [get(x, "zu", "0") + "-" + get(x, "zd", "0") for x in S])})', MON, 'right'), (f'=IF({q}=0,"",{pick_src(t, [x.get("bz") if isinstance(x.get("bz"), str) else get(x, "bz") for x in S])})' if any(x.get('bz') for x in S) else f'=IF({q}=0,"","")', None, 'left')]
        for i, (f, fm, h) in enumerate(L, 1):
            st(r, i, f, i, fmt=fm, h=h)
    ws.freeze_panes = 'A7'; ws.print_title_rows = '1:5'; print_to(bk, ws, BZ, f'IF({cnt}=0,8,MIN({n + 6},10+{cnt}))'); bk.dzc = dict(U=U, D=D_, BL=BL, BZ=BZ, ZB=ZB, mid=[x[1] for x in mid])


# ---------- 工资、折旧
def wages(bk, cols=None):
    """cols：[(表头, 取数栏)] 每个人一行列哪几栏"""
    cols = cols or [('底薪', 'dg'), ('计件、提成\n加班', 'jj'), ('补贴', 'bt'), ('扣款', 'kk'), ('应发工资', 'yf'), ('个人社保', 'gs'), ('个税', 'ge'), ('实发工资', 'sf'), ('公司社保', 'qs'), ('公司总成本', 'zo'), ('="公司总成本折"&参_本位币', 'zc')]; UZ = ('zc',)
    n = N_YG; ws = sheet(bk.wb, '工资汇总', '工资汇总 · 每个人、每个月', '年份、月份在【首页】选。每个人是自己工资的币种，最后一栏才折本位币。工资录在录入本【工资表】，付工资录在【资金流水】。', [6, 14, 20] + [18] * max(len(cols), 11), '7030A0'); w0 = 3 + max(len(cols), 11); W = CL(w0); cnt, = aux(ws, CL(w0 + 2), [('几行', '=MAX(薪_qn)')]); J = CL(w0 + 5)
    say(ws, 'A3', '=' + UNIT); bar(ws, 4, 'A', W, '="一、"&年度&"年"&看月&"月每个人（"&' + cnt + '&" 人）"', PURPLE)
    for i, h in enumerate(['序', '姓名', '岗位／币种'] + [t for t, _ in cols], 1):
        head(ws, (5, i), h, PURPLE)
    ws.row_dimensions[5].height = 32; lab(ws, 'A6', '合'); lab(ws, 'B6', '合计'); put(ws, 'C6', None, bg=SUB); [put(ws, (6, 4 + i), None, bg=SUB) for i in range(len(cols))]; total(ws, 6, [CL(4 + i) for i, x in enumerate(cols) if x[1] in UZ], 7, 6 + n); st = Stamp(ws)
    for k in range(1, n + 1):
        r = 6 + k; j = f'${J}{r}'; ws[f'{J}{r}'].value = f'=IF({k}>{cnt},0,MATCH({k},薪_qn,0))'; e = f'INDEX(薪_wx,{j})'
        for i, f in enumerate((str(k), f'INDEX(员工表,{e})', f'INDEX(员工岗位,{e})&IF(INDEX(薪_cy,{j})=0,"","／"&INDEX(汇_名,{m1(f"INDEX(薪_cy,{j})")}))'), 1):
            st(r, i, f'=IF({j}=0,"",{f})', i, h='center')
        for i, (t, q) in enumerate(cols, 4):
            st(r, i, f'=IF({j}=0,0,INDEX(薪_{q},{j}))', 'm' + str(q in ('yf', 'sf', 'zc')), fmt=MON, h='right', bold=q in ('yf', 'sf', 'zc'))
    dim(ws, f'D7:{CL(3 + len(cols))}{6 + n}', '$B7'); hide(ws, J); r = 8 + n; bar(ws, r, 'A', W, '="二、"&年度&"年每个月（都折"&参_本位币&"）"', PURPLE)
    for i, h in enumerate(['月份', None, '人数', '实发工资', '社保\n(个人＋公司)', '个税', '公司总成本', '已付工资、社保', '月底调汇\n(外币工资)', '月底还没付'], 1):
        head(ws, (r + 1, i), h, PURPLE)
    ws.merge_cells(f'A{r + 1}:B{r + 1}'); ws.row_dimensions[r + 1].height = 32; m0 = r + 2; wg = lambda c: gd(bk, WG, c)
    for m in range(1, 13):
        q = r + 1 + m; put(ws, f'A{q}', f'{m}月', h='center'); join(ws, f'A{q}', f'B{q}'); cd = AT('薪', m); on = lambda f: f'=IF({m}>看月,0,ROUND({f},2))'; num(ws, f'C{q}', on(f'COUNTIFS({cd})'), CNT)
        for c, k in zip('DEFG', ('su', 'bu', 'tu', 'zc')):
            num(ws, f'{c}{q}', on(f'SUMIFS(薪_{k},{cd})'), bold=c == 'G')
        num(ws, f'H{q}', on(f'{wg(MCOL(m))}+SUMIFS(薪_zc,{cd})-SUMIFS(薪_tu,{cd})+I{q}')); num(ws, f'I{q}', on(f'SUMIF(汇_码,{WG},汇_差{12 + m})-SUMIF(汇_码,{WG},汇_差{11 + m})')); num(ws, f'J{q}', on('-(' + '+'.join([wg('Q')] + [wg(MCOL(z)) for z in range(1, m + 1)]) + ')'), bold=True)
    q = r + 14; lab(ws, f'A{q}', '本年合计'); join(ws, f'A{q}', f'B{q}'); num(ws, f'C{q}', f'=SUM(C{m0}:C{q - 1})', CNT, True, SUB, CUR); total(ws, q, 'DEFGHI', m0, q - 1); num(ws, f'J{q}', f'=INDEX(J{m0}:J{q - 1},看月)', MON, True, SUB, CUR); ws.freeze_panes = 'C7'; bk.wgm = m0
    return f'$A$1:${W}${q}'


def assets_view(bk, extra=()):
    """extra：[(表头, 取数栏, 格式, 名单名称或 None)]"""
    n = min(CAP[GD], 500); extra = [('数量', 'sl', '0.##', None)] + ([(OBJ, 'ox', None, '对象表')] if '固' in bk.ox else []) + list(extra); ws = sheet(bk.wb, '资产折旧', '资产折旧 · 设备、井巷、采矿权', '年份、月份在【首页】选。处置掉的，处置以后原值和折旧都减掉。按产量提的，每月折旧看当月产量，「每月折旧」那栏是 0。', [6, 26, 18, 12] + [WZ] * 7 + [14] * len(extra), '806000'); w0 = 11 + len(extra); W = CL(w0); cnt, = aux(ws, CL(w0 + 2), [('几件', '=MAX(固_qn)')]); J = CL(w0 + 4)
    say(ws, 'A3', f'={UNIT}&"　共 "&{cnt}&" 件"&IF({cnt}>{n},"　※ 只列得下 {n} 件","")')
    for i, h in enumerate(['序', '资产', '类别', '购入日期', '原值', '每月折旧', '年初已提', '本月折旧', '本年折旧', '累计已提', '还剩多少'] + [e[0] for e in extra], 1):
        head(ws, (4, i), h, GOLD)
    ws.row_dimensions[4].height = 24; lab(ws, 'A5', '合'); lab(ws, 'B5', '合计'); put(ws, 'C5', None, bg=SUB); put(ws, 'D5', None, bg=SUB); total(ws, 5, 'EFGHIJK', 6, 5 + n); st = Stamp(ws)
    for k in range(1, n + 1):
        r = 5 + k; j = f'${J}{r}'; ws[f'{J}{r}'].value = f'=IF({k}>{cnt},0,MATCH({k},固_qn,0))'; g = lambda q: f'INDEX(固_{q},{j})'; gone = f'AND({g("zp")}>0,{g("zp")}<=看年月)'; dm = lambda e: 'CHOOSE(看月' + ('+1' if e else '') + ',' + ','.join(g(f'd{m}') for m in range(13 if e else 12)) + ')'
        for i, (f, fm, h) in enumerate([(str(k), '0', 'center'), (g('mc'), None, 'left'), (g('lb'), None, 'center'), (g('rq'), DAY, 'center')], 1):
            st(r, i, f'=IF({j}=0,"",{f})', i, fmt=fm, h=h)
        for i, f in enumerate((f'IF({gone},0,{g("yv")})', f'IF({gone},0,{g("yz")})', f'IF(AND({g("zp")}>0,{g("zp")}<年零),0,{g("d0")})', f'{dm(1)}-{dm(0)}', f'{dm(1)}-{g("d0")}', f'IF({gone},0,{dm(1)})'), 5):
            st(r, i, f'=IF({j}=0,0,ROUND({f},2))', 'm', fmt=MON, h='right')
        st(r, 11, f'=ROUND(E{r}-J{r},2)', 'mb', fmt=MON, h='right', bold=True)
        for i, (_, q, fm, lst) in enumerate(extra, 12):
            st(r, i, f'=IF({j}=0,"",IF({g(q)}=0,"",{f"INDEX({lst}," + m1(g(q)) + ")" if lst else g(q)}))', 'x' + q, fmt=fm, h='center')
    dim(ws, f'E6:K{5 + n}', '$B6'); hide(ws, J); ws.freeze_panes = 'C6'; ws.print_title_rows = '3:4'; print_to(bk, ws, W, f'6+MIN({n},{cnt})')


# ---------- 发票跟进
def invoices(bk):
    """bk.inv {1: 要开票的, 2: 要收票的}：[(前缀, 金额栏, 单位序栏[, 这一栏>0 才算])]"""
    n = N_DW + 1; ws = sheet(bk.wb, '发票跟进', '发票跟进 · 该开的开了没、该收的收了没', '发票贴在录入本【销项发票】【进项发票】。应开＝卖给他的（含税），已开＝贴进来的发票；只用来跟进，不进总账。', [6, 30] + [15] * 9, '30561E'); lab(ws, 'A3', '看'); choose(ws, 'B3', '开给客户的', '"开给客户的,供应商给我们的"')
    s, cnt = aux(ws, 'N', [('边', '=IF($B$3="供应商给我们的",2,1)'), ('几个', f'=COUNT($AA$6:$AA${5 + n})')]); say(ws, 'C3', f'={UNIT}&"　正数＝"&IF({s}=1,"还没开给他","他还没给我们")&"，负数＝多"&IF({s}=1,"开","收")&"了"')
    for i, h in enumerate(['序', '单位', f'=IF({s}=1,"年初没开","年初没收")', f'=IF({s}=1,"本年应开","本年应收")', f'=IF({s}=1,"本年已开","本年已收")', f'=IF({s}=1,"还没开票","还没收票")', '本月应开、应收', '本月已开、已收'], 1):
        head(ws, (4, i), h, GREEN)
    ws.row_dimensions[4].height = 24; lab(ws, 'A5', '合'); lab(ws, 'B5', '合计'); total(ws, 5, 'CDEFGH', 6, 5 + n); st = Stamp(ws)
    ro = {(x[0], x[2]): None for e in (1, 2) for x in bk.inv[e]} | {('销', 'dx'): None, ('票', 'dx'): None}; ro = {k: CL(CI('AC') + i) for i, k in enumerate(ro)}      # 这个单位第一次出现在第几行（没有的就不用加）
    unit = lambda p, dx, on=None: bk.key(p, dx + (on or '') + '票', '单位×时间(发票跟进)', lambda v, r: f'IF(OR({v["ym"]}<=0,{v["ym"]}>看年月{"," + v[on] + "<=0" if on else ""}),0,({v[dx]}+1)*10+{STAGE(v["ym"])})')
    due1 = lambda e, u, n_, r: ''.join('+' + some(unit(x[0], x[2], x[3] if len(x) > 3 else None), (u + 1) * 10 + n_, f'{x[0]}_{x[1]}', f'${ro[x[0], x[2]]}{r}') for x in bk.inv[e]).lstrip('+') or '0'; got1 = lambda e, u, n_, r: some(unit('销票'[e - 1], 'dx'), (u + 1) * 10 + n_, f'{"销票"[e - 1]}_hj', f'${ro["销票"[e - 1], "dx"]}{r}')      # n_：1 这个月、2 今年前几个月、3 以前
    def due(e, u, cd):
        return ''.join(f'+SUMIFS({x[0]}_{x[1]},{x[0]}_{x[2]},{u}{f",{x[0]}_{x[3]},{Q_}>0{Q_}" if len(x) > 3 else ""},{cd(x[0])})' for x in bk.inv[e]).lstrip('+') or '0'
    two = lambda f: f'IF({s}=1,{f(1)},{f(2)})'
    # 右边藏的：每个单位一行（最后一行＝没写单位、没登记的）
    V = dict(初='V', 应='W', 开='X', 月应='Y', 月开='Z'); K, J = 'AA', 'AB'
    for i in range(1, n + 1):
        r = 5 + i; u = i if i < n else 0; op = f'SUMIF(期_dx,{u},期_{{}})' if u else '0*0'; F = dict(初=two(lambda e: f'{op.format(QF[e - 1])}+{due1(e, u, 3, r)}-{got1(e, u, 3, r)}'), 月应=two(lambda e: due1(e, u, 1, r)), 月开=two(lambda e: got1(e, u, 1, r)), 应=f'{V["月应"]}{r}+' + two(lambda e: due1(e, u, 2, r)), 开=f'{V["月开"]}{r}+' + two(lambda e: got1(e, u, 2, r))); gate = f'INDEX(单位表,{i})=""' if u else None
        for k, f in F.items():
            ws[f'{V[k]}{r}'].value = f'=IF({gate},0,ROUND({f},2))' if gate else f'=ROUND({f},2)'
        for (p, dx), c in ro.items():
            ws[f'{c}{r}'].value = f'=IF({gate},0,{first(f"{p}_{dx}", u)})' if gate else f'={first(f"{p}_{dx}", u)}'
        ws[f'{K}{r}'].value = f'=IF(AND(V{r}=0,W{r}=0,X{r}=0),"",{"ABS(V" + str(r) + "+W" + str(r) + "-X" + str(r) + ")" if u else "-1"}-{i}/10^6)'; ws[f'{J}{r}'].value = f'=IF({i}>{cnt},0,MATCH(LARGE(${K}$6:${K}${5 + n},{i}),${K}$6:${K}${5 + n},0))'
        j = f'${J}{r}'; st(r, 1, f'=IF({j}=0,"",{i})', 'a', h='center'); st(r, 2, f'=IF({j}=0,"",IF({j}={n},"（没写单位、没登记的）",INDEX(单位表,MIN({N_DW},{j}))))', 'b')
        for c, k in (('C', '初'), ('D', '应'), ('E', '开'), ('G', '月应'), ('H', '月开')):
            st(r, CI(c), f'=IF({j}=0,0,INDEX(${V[k]}$6:${V[k]}${5 + n},{j}))', 'm', fmt=MON, h='right')
        st(r, 6, f'=ROUND(C{r}+D{r}-E{r},2)', 'mb', fmt=MON, h='right', bold=True)
    hide(ws, *V.values(), K, J, *ro.values()); dim(ws, f'C6:H{5 + n}', '$B6'); r = 7 + n; bar(ws, r, 'A', 'K', '="二、"&年度&"年每个月的发票（税额只是参考，缴多少以税务机关为准）"', GREEN)
    H = ['月份', None, '开出去\n不含税金额', '开出去\n税额', '开出去\n价税合计', '收进来\n不含税金额', '收进来\n税额', '收进来\n价税合计', '税额相减\n(开－收)', '应开\n(卖了多少)', '应收票\n(买了多少)']
    for i, h in enumerate(H, 1):
        head(ws, (r + 1, i), h, GREEN)
    ws.merge_cells(f'A{r + 1}:B{r + 1}'); ws.row_dimensions[r + 1].height = 32; m0 = r + 2
    for m in range(1, 13):
        q = r + 1 + m; put(ws, f'A{q}', f'{m}月', h='center'); join(ws, f'A{q}', f'B{q}'); on = lambda f: f'=IF({m}>看月,0,ROUND({f},2))'; cd = lambda p: AT(p, m)
        for c, p, k in (('C', '销', 'je'), ('D', '销', 'se'), ('E', '销', 'hj'), ('F', '票', 'je'), ('G', '票', 'se'), ('H', '票', 'hj')):
            num(ws, f'{c}{q}', on(f'SUMIFS({p}_{k},{cd(p)})'))
        num(ws, f'I{q}', f'=ROUND(D{q}-G{q},2)', bold=True); num(ws, f'J{q}', on(due(1, '">=0"', cd))); num(ws, f'K{q}', on(due(2, '">=0"', cd)))
    q = r + 14; lab(ws, f'A{q}', '本年合计'); join(ws, f'A{q}', f'B{q}'); total(ws, q, 'CDEFGHIJK', m0, q - 1); ws.freeze_panes = 'C6'; bk.fpm = m0
    return f'$A$1:$K${q}'


# ---------- 首页
def chart(ws, at, title, cats, bars=(), lines=(), w=24, h=7.5, colors=('1F4E79', 'C55A11', '30561E', '7F7F7F'), fmt='#,##0'):
    """原生 Excel 图。cats、bars、lines 写 "表!$E$4:$P$4"；bars/lines：[(名称, 范围)]"""
    def ser(t, ref, c, line):
        s = Series(ref, title=t); s.cat = AxDataSource(strRef=StrRef(cats))
        if line:
            s.graphicalProperties.line.solidFill = c; s.graphicalProperties.line.width = 28000; s.smooth = False; s.marker.symbol = 'circle'; s.marker.size = 6; s.marker.graphicalProperties.solidFill = c; s.marker.graphicalProperties.line.solidFill = c
        else:
            s.graphicalProperties.solidFill = c; s.graphicalProperties.line.solidFill = c
        return s
    from openpyxl.chart.data_source import AxDataSource, StrRef
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.text import CharacterProperties, ParagraphProperties
    cs = list(colors); B_ = BarChart() if bars or not lines else None; X = None
    if B_:
        B_.type, B_.grouping, B_.gapWidth, B_.overlap = 'col', 'clustered', 60, -5
        for t, ref in bars:
            B_.series.append(ser(t, ref, cs.pop(0), False))
    if lines:
        X = LineChart()
        for t, ref in lines:
            X.series.append(ser(t, ref, cs.pop(0), True))
    M = B_ or X
    if B_ and X:
        B_ += X
    M.title = title; M.title.tx.rich.p[0].pPr = ParagraphProperties(defRPr=CharacterProperties(sz=1200, b=True)); [setattr(x, 'rPr', CharacterProperties(sz=1200, b=True)) for x in M.title.tx.rich.p[0].r]; M.width, M.height = w, h; M.legend.position = 'b'; M.y_axis.numFmt = fmt; M.y_axis.number_format = fmt; M.y_axis.majorGridlines.spPr = GraphicalProperties(ln=None); M.y_axis.majorGridlines.spPr.line.solidFill = 'E5E5E5'; M.y_axis.delete = M.x_axis.delete = False; M.x_axis.tickLblPos = 'low'; M.y_axis.title = None
    ws.add_chart(M, at)
    return M


def home(bk, kpi=(), cards=(), checks=(), note='先选年份、月份，所有报表一起变。录入本存好盘之后，点「数据 → 编辑链接 → 更新值」就是最新的数。', extra=None, years=None):
    """kpi：[(名称, 本月公式, 上月公式或 None, 本年公式, 格式)]；cards：[(名称, 月底公式, 年初公式或 None, 格式)]；checks：[(查什么, 公式, 怎么办)]；extra(ws, r)→下一行：行业自己加的一段"""
    ws = sheet(bk.wb, '首页', f'{TITLE_}财务 · 报表本', note, [3, 18] + [14.5] * 10, '1F3864', home=False); W, Z = 12, 'L'; P = bk.pl_row; y0 = P_['启用'][2].year; lab(ws, 'B4', '看哪一年'); choose(ws, 'C4', None, '"' + ','.join(map(str, years or range(y0, y0 + 12))) + '"', '0'); lab(ws, 'B5', '看哪个月'); choose(ws, 'C5', None, '"1,2,3,4,5,6,7,8,9,10,11,12"', '0')
    put(ws, 'B3', '=公司名', bold=True, size=11, box=False); put(ws, 'D4', '="现在看："&年度&" 年 "&看月&" 月"', bold=True, size=13, color=CUR, box=False); put(ws, 'D5', '=IF(末录日<=启用日,"录入本还没有资料（或只录到启用那一天）","空着＝最近一次录的月份；录入本最后一笔是 "&YEAR(末录日)&"年"&MONTH(末录日)&"月"&DAY(末录日)&"日")', size=9, color='8B5E00', box=False)
    v = VIEWS[1:]; per = 11; r = 6
    for i, t in enumerate(v):
        c = link(ws, f'{CL(2 + i % per)}{r + i // per}', t, t); c.fill = LINK; c.border = BOX; c.alignment = al('center')
    getattr(bk, 'home_pick', lambda ws: None)(ws); r += -(-len(v) // per) + 1; mon = lambda t: (f'利润表!$B${P[t]}', f'IF(看月=1,0,INDEX(利润表!$E${P[t]}:$P${P[t]},MAX(1,看月-1)))', f'利润表!$C${P[t]}')
    K = [('营业收入', *mon('一、营业收入'), MON), ('营业成本', *mon('减：营业成本'), MON), ('毛利', *mon('　　毛利'), MON), ('毛利率', *mon('毛利率'), RATE), ('净利润', *mon('四、净利润'), MON), ('净利率', *mon('净利率'), RATE)] + list(kpi); assert len(K) <= 10, '首页一排最多 10 个'
    bar(ws, r, 'B', Z, '="一、赚了多少（"&年度&"年"&看月&"月，金额是百万"&参_本位币&"）"'); head(ws, f'B{r + 1}', None)
    for j, (t, *_) in enumerate(K):
        head(ws, f'{CL(3 + j)}{r + 1}', t)
    ws.row_dimensions[r + 1].height = 32
    for q, t in enumerate(('本月', '上个月', '本年累计'), 2):
        put(ws, f'B{r + q}', t, bold=True, h='center', bg=SUB if q == 2 else None)
        for j, x in enumerate(K):
            f = x[q - 1]; num(ws, f'{CL(3 + j)}{r + q}', '=' + f if f else None, MM if x[4] == MON else x[4], q == 2, SUB if q == 2 else None)
    r += 6; bs = lambda t: (f'_资负!$C${bk.bs[t]}', f'_资负!$B${bk.bs[t]}', MON); ap = [('银行、现金', *bs('货币资金')), ('客户欠我们', *bs('应收账款')), ('我们欠供应商', *bs('应付账款'))] + ([('材料库存', *bs('存货'))] if STOCK else []) + [('没发的工资\n社保', *bs('应付职工薪酬'))]; Q2 = ap + list(cards); assert len(Q2) <= 10, '首页一排最多 10 个'
    bar(ws, r, 'B', Z, '="二、手上有多少、欠多少（百万"&参_本位币&"）"'); head(ws, f'B{r + 1}', None); ws.row_dimensions[r + 1].height = 32
    for j, (t, *_) in enumerate(Q2):
        head(ws, f'{CL(3 + j)}{r + 1}', t)
    for q, t in enumerate(('月底', '年初'), 2):
        put(ws, f'B{r + q}', t, bold=True, h='center', bg=SUB if q == 2 else None)
        for j, x in enumerate(Q2):
            num(ws, f'{CL(3 + j)}{r + q}', '=' + x[q - 1] if x[q - 1] else None, MM if x[3] == MON else x[3], q == 2, SUB if q == 2 else None)
    r += 5; R_ = lambda t: f"利润表!$E${P[t]}:$P${P[t]}"; chart(ws, f'B{r}', '每个月的营业收入和净利润（百万）', '利润表!$E$4:$P$4', [('营业收入', R_('一、营业收入')), ('净利润', R_('四、净利润'))], w=31.2, h=7.6, fmt='#,##0,,'); r += 16
    if extra:
        r = extra(ws, r)
    bar(ws, r, 'B', Z, '检查（全部是 ✔ 就可以放心用）'); r += 1
    for c in range(2, W + 1):
        head(ws, (r, c), {2: '检查什么', 4: '结果', 7: '不对的话怎么办'}.get(c))
    M3 = lambda q: [ws.merge_cells(f'{a}{q}:{b}{q}') for a, b in (('B', 'C'), ('D', 'F'), ('G', Z))]; M3(r); LS = [s for s in LEDGERS]
    miss = '+'.join(f'ABS({m}!$E$2-{m}!$E$3)' for m in bk.mir.values()); lft = '+'.join(f'N({bk.src(LK, f"$D${5 + k}")})' for k in range(len(LS))) + f'+N({bk.src(LK, "$B$30")})'; nof = '+'.join(f'N({bk.src(LK, f"$G${5 + k}")})' for k in range(len(LS))); fx = f'ABS(_资负!${{0}}${bk.bs[ASSETS_[-1]]}-_资负!${{0}}${bk.bs[LIABS[-1]]})'
    BASE = [('取数对不对得上', f'=IF({miss}=0,"✔ 对得上","※ 差 "&({miss})&" 行")', '录入本插行、删行时报表本开着，就会错位：关掉报表本不要存，重新打开再更新链接。也可能是超过取数上限，看下面一段。'),
            ('录入本有没有要改的行', f'=IF({nof}>0,"※ 有 "&({nof})&" 行没公式",IF({lft}=0,"✔ 没有","※ 有 "&({lft})&" 行"))', '到录入本各表看「核对」栏的 ※ 红字，照写的改。「没公式」的行没进报表：把上面带公式的一整行复制下来，再填内容。'),
            ('资产负债表平不平', f'=IF({fx.format("B")}+{fx.format("C")}<0.01,"✔ 年初、期末都平","※ 不平")', '公式是自动配平的，出现不平多半是取数错位，先看第一条；期初数据也要看有没有 ※。'), ('十二个月加起来等于本年', f'={bk.pl_ok}', '重新打开再更新一次链接。')]
    if getattr(bk, 'obj_ok', None):
        BASE.append((f'每个{OBJ}加起来等于公司', f'={bk.obj_ok}', f'看【{OBJV}】公共的那一行。'))
    if STOCK:
        neg = f'SUMIFS(进_qx,{END("进")})'; BASE += [('材料库存跟总账', f'=IF({bk.stk_ok}<0.01,"✔ 一致","※ 差 "&FIXED({bk.stk_ok},2))', '多半是业务表里有货品、仓库没登记的行，看录入本的「核对」栏。'), ('库存够不够', f'=IF({neg}+{bk.stk["neg"]}=0,"✔ 够","※ 有 "&({neg}+{bk.stk["neg"]})&" 处变负数")', '到【进销存】看期末数量是红字的：多半是进货漏录、日期晚了，或名称选错。补录以后成本自动重算。'), ('要不要补货', f'=IF({bk.stk["low"]}=0,"✔ 不用","△ 有 "&{bk.stk["low"]}&" 种低于最低库存")', '到【进销存】看「该补货了」的。最低库存在录入本【基础资料】填。')]
    BASE += [('资金汇总跟总账', f'=IF(AND(LEFT({bk.fund_ok},1)="✔",LEFT({bk.fund_ok2},1)="✔"),"✔ 一致","※ 不一致")', '看【资金汇总】第 3 行和最下面。多半是取数错位，重新打开再更新链接。')]
    last_ = [('账户余额有没有负数', '=IF(COUNTIF(账_末,"<"&-0.004)=0,"✔ 没有","※ 有 "&COUNTIF(账_末,"<"&-0.004)&" 个账户是负数")', '到【资金汇总】看是哪个账户，多半是漏录收款、期初没填，或选错账户。')]; f0 = r + 1
    for t, f, h in BASE + list(checks) + last_:
        r += 1; put(ws, f'B{r}', t, bold=True); put(ws, f'D{r}', f, bold=True, color='30561E'); put(ws, f'G{r}', h, size=9, wrap=True, color='8B5E00')
        for c in range(2, W + 1):
            ws.cell(r, c).border = BOX
        M3(r); ws.row_dimensions[r].height = 27
    marks(ws, f'D{f0}:D{r}'); bk.chk = (f0, r); b = bk.wb['取_基础']; c = CL(bk.next); bk.next += 1; head(b, f'{c}4', '账户期末')
    for q in range(T0, T0 + N_ACC):
        i = q - T0 + 1; b[f'{c}{q}'].value = f'=IF({bk.base["账户表"]}{q}="",0,ROUND({bk.base["账户原"]}{q}+SUMIFS(资_yn,资_zx,{i},{END("资")})+SUMIFS(资_cz,资_dh,{i},{END("资")})' + ''.join(f'+SUMIFS({x[0]}_{x[4]},{x[0]}_zx,{i},{END(x[0])})' for x in bk.biz) + ',2))'
    bk.name('账_末', f'取_基础!${c}${T0}:${c}${T0 + N_ACC - 1}'); r += 2; bar(ws, r, 'B', Z, '取数还能放几行'); r += 1
    for c in range(2, W + 1):
        head(ws, (r, c), {2: '录入界面', 3: '已用到', 4: '取数上限', 5: '还能录', 6: '提示'}.get(c))
    ws.merge_cells(f'F{r}:{Z}{r}'); bk.caprow = r + 1
    for t, m in list(bk.mir.items()) + ([('库存计算', None)] if STOCK else []):
        r += 1; put(ws, f'B{r}', t, bold=True); num(ws, f'C{r}', f'={m}!$B$2' if m else f'=N({bk.src(LK, "$B$31")})', '#,##0'); num(ws, f'D{r}', f'={m}!$B$3' if m else f'=N({bk.src(LK, "$H$31")})', '#,##0'); num(ws, f'E{r}', f'=D{r}-C{r}', '#,##0;[Red]-#,##0;0', True)
        how = f'取消隐藏【{m}】，选最后一整行复制，往下粘贴几千行；再把录入本隐藏的【_联动】H 栏改成新的行数，然后隐藏。' if m else f'在录入本取消隐藏【{KU}】，选最后一整行复制，往下粘贴几千行，再隐藏。'
        put(ws, f'F{r}', f'=IF(E{r}<0,"※ 超过了，有 "&-E{r}&" 行没算到！",IF(E{r}<D{r}*0.1,"△ 快满了：",""))&IF(E{r}<D{r}*0.1,"{how}","够用")', size=9)
        for c in range(7, W + 1):
            ws.cell(r, c).border = BOX
        ws.merge_cells(f'F{r}:{Z}{r}'); marks(ws, f'F{r}')
    ws.freeze_panes = 'A6'
    return f'$A$1:${Z}${r}'


# ---------- 报表说明
USE = ('每次怎么用', [('第 1 步', '录入本录完，存盘，关掉', '两本要在同一个文件夹，文件名不要改。'), ('第 2 步', '打开报表本，点「更新」', '提示更新链接时点「更新」（WPS 点「更新」或「启用」）。没有提示：数据 → 编辑链接 → 更新值。'), ('第 3 步', '首页选年份、月份', '空着就是最近一次录的月份。先看首页「检查」有没有 ※。')])


def guide(bk, seen=(), how=()):
    """seen：[(表名, 选什么, 看什么)] 行业自己的几张；how：[(左, 中, 右)] 数字怎么来"""
    ws = sheet(bk.wb, '报表说明', '报表说明 · 每张表看什么、数字怎么来', '这一本不用录东西，只有黄色格子可以选。', [19, 40, 92], '1F3864'); r = 3
    std = [('利润表', '', '本月、本年累计、1～12 月。'), ('资产负债表', '', '期末、年初，可以直接打印。'), ('科目余额表', '', '月初、本月借贷、本年累计借贷、月底余额。损益科目每个月底自动结转，12 月再转到利润分配。'), ('记账凭证', '', '看的那个月所有凭证，一行一条分录，最后一栏写着是哪张表第几行来的。可以整块复制到财务软件。'), ('凭证打印', '从第几页开始', '照记账凭证的格式，一张 A4 印三页。'), ('应收应付', '应收还是应付', '每个单位还欠多少，欠了多久。'), ('对账单', '对方、日期', '一笔一笔的对账单，可以直接打印盖章。'), ('资金汇总、账户明细', '期间、账户', '经营、投融资、内部转账分开；账户明细一笔一笔跟银行对账（账户自己的币种）。')] + ([('进销存', '期间' + ('、仓库' if N_WH else ''), '进、用、剩多少，数量和金额，低于最低库存会提醒。')] if STOCK else []) + [('工资汇总', '', '这个月每个人的工资；每个月应发、已付、还欠。'), ('资产折旧', '', '设备、井巷、采矿权的折旧和摊销。')] + ([('发票跟进', '开票还是收票', '每个客户该开多少、开了多少；每个供应商该给多少票、给了多少。')] if INV else [])
    if OBJ and all(x[0] != OBJV for x in seen):
        std.insert(0, (OBJV, f'期间、选一个{OBJ}', f'每个{OBJ}的收入、成本、利润；公共费用' + ('可以按收入分摊。' if '分摊' in P_ else '另外一行。')))
    bas = [('记账凭证', '全部自动，不用另外录', '一笔一张的：' + '、'.join(dict.fromkeys(s['sheet'] for s in bk.vsrc)) + '。每月汇总一张的：' + '、'.join(bk.sum_names) + '。最后自动结转本月收入、本月成本费用，12 月再结转本年利润。'), ('凭证号', '按日期自动排', '补录或改日期，后面的号会跟着变。所以每个月全部录完、核对好再打印；打印以后那个月的资料不要再改。'), ('借方、贷方', '退款、冲减是红字', '资金流水：收入在借方、支出在贷方。其他的方向固定，退款、冲减显示红字负数。')]
    if STOCK:
        bas.append(('库存成本', '移动加权平均', '每次进货重新算一次平均价，用掉的按当时的平均价算成本。先用了后来才录进货的，先用第一次进价或参考成本算，进货时自动补差价。'))
    bas += ([('发票', '不进总账', '应开＝卖给客户的含税金额；已开＝贴进来的发票（作废的不算、红字的减掉、重复贴的只算一次）。')] if INV else []) + [('金额都是含税的', '不拆进项税、销项税', '录多少算多少。增值税实际缴的时候录资金流水，算「税金及附加」。')]
    grow = [('取数快满了', '首页最下面会提醒', '照提示取消隐藏那张表，选最后一整行复制，往下粘贴几千行，再隐藏。'), ('清单只列前几百笔', '', f'账户明细 {N_ZM} 笔、对账单 {N_DZ} 笔、一笔一张的凭证每月 {NV} 张。超过会红字提醒，合计不受影响。')]
    for i, (t, rows) in enumerate([USE, ('每张表看什么', list(seen) + std), ('数字怎么来', list(how) + bas), ('怎么扩充', grow)], 1):
        r += 1; bar(ws, r, 'A', 'C', f'{cn(i)}、{t}'); r += 1
        for a, b, c in rows:
            put(ws, f'A{r}', a, bold=True, wrap=True); put(ws, f'B{r}', b, wrap=True); put(ws, f'C{r}', c, wrap=True); ws.row_dimensions[r].height = 17 * max(1, -(-len(c) * 2 // 88), -(-len(b) * 2 // 38), -(-len(a) * 2 // 18)) + 5; r += 1
    return f'$A$1:$C${r}'


def widen(wb):
    """有金额格式（两位小数）的栏，宽度至少放得下 -999,999,999,999.99"""
    for n in VIEWS:
        if n in wb.sheetnames and n != '首页':
            ws = wb[n]; seen = {c.column for row in ws.iter_rows() for c in row if c.number_format in (MON, BAL, '#,##0.00;[Red]-#,##0.00;')}
            for c in seen:
                d = ws.column_dimensions[CL(c)]; d.width = max(d.width or 0, WZ)


def build_std(bk, biz):
    """标准几张＋行业的几张。biz.views(bk) 做自己的表，回传 dict(kpi=, cards=, checks=, seen=, how=, areas={表: 打印范围}, extra=)"""
    from pz import build_pz
    a = {'利润表': income(bk), '资产负债表': balance(bk)}; pa, pc = build_pz(bk); a.update(pa)
    if OBJ and not hook(biz, 'own_obj'):
        a[OBJV] = objects(bk)
    X = (biz.views(bk) if hook(biz, 'views') else None) or {}; a.update(X.get('areas', {})); party(bk); statement(bk); a['资金汇总'] = funds(bk); detail(bk); STOCK and stock_view(bk); a['工资汇总'] = wages(bk); assets_view(bk, X.get('asset_cols', ()))
    if INV:
        a['发票跟进'] = invoices(bk)
    a['首页'] = home(bk, X.get('kpi', ()), X.get('cards', ()), list(pc) + list(X.get('checks', ())), extra=X.get('extra'), years=X.get('years')); a['报表说明'] = guide(bk, X.get('seen', ()), X.get('how', ()))
    for n, x in a.items():
        if x:
            bk.wb[n].print_area = x.replace('$', '')
    widen(bk.wb); miss = set(VIEWS) - set(bk.wb.sheetnames); assert not miss, ('这几张报表还没有做', miss)
