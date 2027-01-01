"""录入本：画法（基础资料、期初、流水表、使用说明、_联动）、标准几张表一行的公式、库存计算表 _库存。行业自己的公式在 biz.rows。
公式的范围都从表头那行（第 4 行）开始，在第一行上面插行也不会漏；累计、重复检查用「从表头到这一行」，插行、删行、复制都接得上。"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from lay import *
from sty import *

nl_ = lambda t: t.count('\n') + t.count('CHAR(10)')
BG = {'B': BLUE, 'P': PURPLE, 'G': GREEN}
Q_ = chr(34)


def span(sh, k, top=4):
    """整栏（从表头到第 EDGE 行）"""
    c = C[sh][k]
    return f'{sh}!${c}${top}:${c}${EDGE}'


def jc(k):
    return f'{JC}!${B[k]}${T0}:${B[k]}${T0 + BN[k] - 1}'


pm = lambda k: f'{JC}!$B${P_[k][0]}'                                # 参数
mt = lambda x, rng: f'IF({x}="",0,IFERROR(MATCH({x},{rng},0),0))'   # 第几个，没有＝0
at = lambda i, k: f'INDEX({jc(k)},{i})'                             # 基础资料第 i 个的某一栏
m1 = lambda x: f'MAX(1,{x})'
ym_ = lambda d: f'YEAR({d})*100+MONTH({d})'


cell = lambda x: f'SUM({x}:{x})'                                     # 同一行的一格，写成一格大的范围（为什么：看 Row.v）；不要用 N(…)，放在 MATCH(…,INDEX(…):INDEX(…)) 里面会算错


class Row:
    """一行里各栏的写法：r['日期'] → $B7；r.up('日期') → $B$4:$B7（从表头到这一行）；r.n('数量') → N($G7)"""
    def __init__(self, sh, r):
        self.sh, self.r = sh, r

    def __getitem__(self, k):
        return f'${C[self.sh][k]}{self.r}'

    def has(self, k):
        return k in C[self.sh]

    def up(self, k):
        return f'${C[self.sh][k]}$4:{self[k]}'

    def n(self, k):
        return f'N({self[k]})'

    def have(self):
        """要填的栏有没有东西（公式栏不算）"""
        seg, cur = [], None
        for x in LED[self.sh] + [('', '', 0, '-')]:
            if x[3] == 'i':
                cur = (cur[0], x[0]) if cur else (x[0], x[0])
            elif cur:
                seg.append(cur); cur = None
        return f'=IF(COUNTA({",".join(f"{self[a]}:{self[b]}" for a, b in seg)})>0,1,0)'

    def v(self, k):
        """同一行的那一格，写成 SUM($X9:$X9)：几千行一起重算的隐藏栏用这种写法。LibreOffice 是一栏一栏通知「要重算」的，
        写成 $X9 的话，两栏以上都用到同一栏时通知就变成一格一格，后面每一个看整栏的公式都要被叫几千次（几千行×几千行，一改就十几秒）"""
        return cell(self[k])

    def above(self, k):
        """上面最后一个数（k 是一路只增不减的隐藏栏，例如累计、最晚日期；中间插了空行也找得到）。看的范围写死整栏"""
        a = span(self.sh, k); x = f'INDEX({a},ROW()-4)'; return f'IF(ISNUMBER({x}),{x},IFERROR(LOOKUP(9E+15,INDEX({a},1):{x}),0))'

    def on(self, f, z='""'):
        return f'=IF({self["有"]}=0,{z},{f})'

    def ym(self, *bad):
        """年月栏：没资料、日期不对、早于启用、bad 任何一个成立 → 0（不进报表）"""
        d = self['日期']; has = [] if any(x[0] == '日期' and x[3] == 'i' for x in LED[self.sh]) else [self['有'] + '=0']      # 日期是自己填的：没填就是 0，不用再看「有」（不然改任何一格，靠年月排的全部要重算）
        return f'=IF(OR({",".join(has + [f"NOT(ISNUMBER({d}))"] + list(bad))}),0,IF(OR({d}<{pm("启用")},{d}>55153),0,{ym_(d)}))'

    def day(self, k='日期'):
        """日期的三种错"""
        d = self[k]; return [(f'{d}=""', '"※没填日期"'), (f'NOT(ISNUMBER({d}))', '"※日期是文字，请按 2027-1-5 这样填"'), (f'{d}<{pm("启用")}', '"※早于启用日期，不会算进报表"'), (f'{d}>55153', '"※日期的年份不对"')]

    def party(self, k='单位', x='dx', t='单位'):
        return [(f'AND({self[k]}<>"",{self[x]}=0)', f'"※{t}没登记，请加到【基础资料】"')]

    def obj(self):
        return [(f'AND({self["对象"]}<>"",{self["ox"]}=0)', f'"※{OBJ}没登记，请加到【基础资料】（先算公共的）"')] if self.has('ox') else []

    def acct(self):
        """不经过资金流水、直接选账户的表"""
        return [(f'AND({self["账户"]}<>"",{self["zx"]}=0)', '"※账户不在【基础资料】里"')]

    def norate(self, cy='cy', rt='rt'):
        """外币却没有汇率：折出来是 0"""
        return [(f'{self[cy]}={NOCY}', '"※币种没登记，折不出来：看【基础资料】外币那一块"'), (f'AND({self[cy]}>0,{self[rt]}<=0)', '"※没有汇率，折出来是 0：在【基础资料】汇率那一块填，或这里直接填"')]

    def ccy_text(self, cy='cy'):
        return self.on(f'IF({self[cy]}=0,{BC},IF({self[cy]}={NOCY},"?",{at(m1(self[cy]), "币种")}))')


def left_note(sh):
    k = 5 + LEDGERS.index(sh)
    full = f'IF({LK}!$B$31>{LK}!$H$31,"※ 库存计算表满了（{LK}!H31）：取消隐藏【{KU}】，选最后一整行往下复制几千行。",' if sh == JH else ''
    full = f'IF({LK}!$F${k}>{EDGE - 1000},"※ 快到这张表的底了，第 {EDGE} 行以后不会算。",' + full
    return (f'="已用 "&{LK}!$C${k}&" 行，带公式的还剩 "&MAX(0,{LK}!$F${k}-{LK}!$B${k})&" 行。"&IF({LK}!$G${k}>0,"※有 "&{LK}!$G${k}&" 行没有公式：把上面一整行复制下来再填。",{full}'
            f'IF({LK}!$F${k}-{LK}!$B${k}<=20,"△快用完了：选最后一整行（空白的）复制，往下多选几百行粘贴。",IF({LK}!$D${k}>0,"※有 "&{LK}!$D${k}&" 行要改，看「核对」栏。",""))){")" * full.count("IF(")}')


def _dv(ws, rng, src):
    if isinstance(src, (list, tuple)):
        dv(ws, rng, '"' + ','.join(src) + '"', True)
    elif src == '科目':
        dv(ws, rng, f'{LK}!$K$5:$K${4 + len(KM)}', True)
    else:
        dv(ws, rng, src.lstrip('~'), src[0] != '~')


BLK = ('核对', '应收', '收入', '应发', '实发', '余额', '金额', '成本', '计')            # 这些公式栏用黑字，其他灰字


def ledger(wb, sh, laid, f_row):
    spec = LED[sh]; t, note, frz = TITLE[sh]
    vis = [x for x in spec if x[3] in 'ia']
    ws = sheet(wb, sh, t, note, [x[2] for x in vis], '1F4E79', note_h=34)
    ws['A2'].alignment = al('left', True); ws.merge_cells(f'A2:{CL(min(len(vis), 12))}2')
    for i, x in enumerate(spec, 1):
        if x[3] == 'h':
            head(ws, (4, i), x[1]); hide(ws, CL(i))
        elif x[3] != '-':
            head(ws, (4, i), x[1], GREEN if x[3] == 'a' and x[0] not in ('序', '核对') else BLUE)
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 24, 17 * max(nl_(x[1]) + 1 for x in vis) + 10
    put(ws, 'A3', left_note(sh), size=9, color='8B5E00', box=False)
    st = Stamp(ws)
    for r in range(T0, T0 + laid):
        F = f_row(sh, r)
        for i, x in enumerate(spec, 1):
            if x[3] == '-':
                continue
            f = x[4] if len(x) > 4 else None; h = x[5] if len(x) > 5 else ('right' if f and f.startswith('#') else 'center')
            v = F.get(x[0])
            assert (x[3] == 'i') == (v is None), (sh, x[0], '要填的栏不能有公式' if v is not None else '这一栏没有公式')
            st(r, i, v, i, fmt=f, h=h, bg=IN if x[3] == 'i' else AUTO, color=None if x[3] == 'i' or x[0] in BLK else '7F7F7F')
    for x in vis:
        if len(x) > 6:
            _dv(ws, f'{C[sh][x[0]]}{T0}:{C[sh][x[0]]}{EDGE}', x[6])
    k = C[sh]['核对']; marks(ws, f'{k}{T0}:{k}{EDGE}'); marks(ws, 'A3'); ws.freeze_panes = C[sh][frz] + '5'; ws.print_title_rows = '4:4'
    return ws


BAD = lambda x: f'ISNUMBER(FIND("*",{x}))+ISNUMBER(FIND("?",{x}))+ISNUMBER(FIND("~",{x}))>0'


def std_checks():
    """基础资料标准几块的核对：{核对键: (名称键, [(条件, 文字)])}，条件写成 q→公式，q('键')＝这一行那一栏"""
    ck = {'账核': ('账户', [(lambda q: f'{q("账型")}=""', '"※没选类型"')] + [(lambda q: f'{q("账币键")}={NOCY}', '"※币种没登记（看外币那一块）"'), (lambda q: f'AND({q("账币键")}>0,N({q("账原")})<>0,N({q("账期初")})=0)', '"※启用日还没有汇率，期初折不出来"'), (lambda q: f'{q("账原")}=""', '"△期初没填（没有就填 0）"')]),
          '类核': ('类别', [(lambda q: f'OR({q("属性")}="",{q("归到")}="")', '"※属性、归到哪里都要选"'), (lambda q: f'({q("属性")}="内部转账")<>({q("归到")}="内部转账")', '"※内部转账的两栏要一致"')]),
          '单核': ('单位', [(lambda q: f'{q("单币键")}={NOCY}', '"※币种没登记（看外币那一块）"'), (lambda q: f'{q("单类")}=""', '"△没选类型"')]), '员核': ('员工', [(lambda q: f'{q("员币键")}={NOCY}', '"※币种没登记（看外币那一块）"'), (lambda q: f'{q("员用途")}=""', '"※没选工资算哪里"')] + ([(lambda q: f'AND({q("员对象")}<>"",IFERROR(MATCH({q("员对象")},{jc("对象")},0),0)=0)', f'"※{OBJ}没登记"')] if '员对象' in B else []))}
    if OBJ:
        ck['象核'] = ('对象', [])
    if STOCK:
        ck['货核'] = ('货品', [(lambda q: f'ISERROR(MATCH({q("货归")},{LK}!$N$5:$N${4 + len(COSTK)},0))', '"※没选领用算到哪个环节（先算管理费用）"')])
        if N_WH:
            ck['仓核'] = ('仓库', [])
    ck['账期初'] = lambda q: f'IF({q("账户")}="","",ROUND(N({q("账原")})*{rate(q("账币键"), pm("启用"))},2))'
    for k, x in (('账币键', '账币'), ('单币键', '单币'), ('员币键', '员币')):
        ck[k] = lambda q, x=x: ccy(q(x))
    ck['类键'] = lambda q: f'IF({q("归到")}="",0,{km_code(q("归到"))})'
    if STOCK:
        ck['货归键'] = lambda q: chain([(f'{q("货归")}="{t}"', str(k)) for t, k in HJ.items()], str(C_ADM))
    ck['币折键'] = lambda q: f'IF({q("币种")}="",0,ROUND(N({q("币工")})*{rate("(ROW()-4)", pm("启用"))},2))'
    ck['币核'] = ('币种', [(lambda q: f'{q("币种")}={BC}', '"※本位币不用登记"'), (lambda q: f'COUNTIF({jc("汇币")},{q("币种")})=0', '"△还没登记汇率"')])
    ck['汇键'] = lambda q: f'IF(COUNTA({q("汇币")}:{q("汇率")})=0,"",IF(OR({q("汇币")}="",{ccy(q("汇币"))}=0,{ccy(q("汇币"))}={NOCY},NOT(ISNUMBER({q("汇日")})),N({q("汇日")})<36526,N({q("汇日")})>55153,N({q("汇率")})<=0),"x",{ccy(q("汇币"))}*10^6+INT(N({q("汇日")}))))'
    ck['汇核'] = ('汇币', [(lambda q: f'{q("汇键")}="x"', '"※币种、日期、汇率都要填对"'), (lambda q: f'COUNTIF({jc("汇键")},{q("汇键")})>1', '"※同一天这种币登记了两次，只用上面那个"')])
    ck['汇序键'] = lambda q: f'IFERROR(SMALL({jc("汇键")},ROW()-4),9E+15)'; ck['汇值键'] = lambda q: f'IF({q("汇序键")}>=9E+15,0,N(INDEX({jc("汇率")},MATCH({q("汇序键")},{jc("汇键")},0))))'
    return ck


def ccy(x):
    """币种（文字）→ 第几种外币；空着、或写本位币的名称＝0；没登记的＝7"""
    return f'IF(OR({x}="",{x}={BC}),0,IFERROR(MATCH({x},{jc("币种")},0),{NOCY}))'


def rate(cy, day):
    """第几种外币、日期 → 那一天的汇率（用最近一次登记的；没登记＝0；本位币＝1）"""
    k = f'{cy}*10^6+INT(N({day}))'
    return f'IF({cy}=0,1,IFERROR(IF(INT(LOOKUP({k},{jc("汇序键")})/10^6)={cy},LOOKUP({k},{jc("汇序键")},{jc("汇值键")}),0),0))'


def hj_code(x):
    """环节（文字）→ 科目码；没有＝0"""
    return chain([(f'{x}="{t}"', str(k)) for t, k in HJ.items()], '0')


NEEDOB = lambda k, ox: f'AND(OR({k}=25,{k}=26),{ox}=0)'                 # 采矿、选矿成本一定要有矿山


def base(wb, ck, title, note):
    n = max(s['z'] for s in SECTIONS); W = [2.5] * n; W[:3] = [26, 28, 50]
    for s in SECTIONS:
        for i, x in enumerate(s['cols']):
            W[s['a'] - 1 + i] = x[2]
    ws = sheet(wb, JC, title, note, W, '7030A0', home=False); st = Stamp(ws); num = {id(s): sum(1 for x in s['cols'] if x[3] == 'n') for s in SECTIONS}
    for i in range(1, 4):
        head(ws, (3, i), None, BLUE)
    ws.merge_cells('A3:C3'); head(ws, 'A3', '一、公司和参数', BLUE, 11)
    for a, t in zip('ABC', ('参数', '填这里 ★', '说明')):
        head(ws, f'{a}4', t, BLUE)
    for k, (r, t, v, f, d, *_) in P_.items():
        put(ws, f'A{r}', t, bold=True, bg=AUTO); put(ws, f'B{r}', v, f, 'center', True, IN, 'C00000'); put(ws, f'C{r}', d, size=9, color='8B5E00', wrap=True)
        if k in P_LIST:
            _dv(ws, f'B{r}', P_LIST[k])
    r = max(x[0] for x in P_.values()) + 2
    for t in P_NOTES:
        put(ws, f'A{r}', t, size=9, color='8B5E00', wrap=True, box=False); ws.merge_cells(f'A{r}:C{r + 1}'); r += 2                      # 合并两行，不动行高（右边几块共用这些行）
    for s in SECTIONS:
        bg = BG[s['c']]
        for i in range(s['a'], s['z'] + 1):
            head(ws, (3, i), None, bg)
        ws.merge_cells(start_row=3, end_row=3, start_column=s['a'], end_column=s['z']); head(ws, (3, s['a']), s['t'], bg, 11)
        for i, x in enumerate(s['cols']):
            c = s['a'] + i; head(ws, (4, c), x[1], bg); k, kind = x[0], x[3]; fmt = x[4] if len(x) > 4 else None; h = x[5] if len(x) > 5 else 'center'; pos = sum(1 for y in s['cols'][:i] if y[3] == 'i'); lock = kind != 'i'
            for j in range(s['n']):
                r = T0 + j; v = None
                if kind == 'n':
                    v = j + 1
                elif kind == 'a':
                    q = lambda y, r=r: f'${B[y]}{r}'
                    if callable(ck[k]):
                        v = '=' + ck[k](q)
                    else:
                        nm, more = ck[k]; v = '=' + chain([(f'{q(nm)}=""' if nm != '汇币' else f'{q("汇键")}=""', '""')] + [(f'COUNTIF({jc(nm).split("!")[1]},{q(nm)})>1', '"※名称重复了"')] * (nm != '汇币') + ([(BAD(q(nm)), '"※名称里不要用 * ? ~"')] if nm in (x[0] for x in s['cols'] if x[3] == 'i') else []) + [(a(q) if callable(a) else a, b) for a, b in more])
                elif j < len(s.get('data', ())) and pos < len(s['data'][j]):
                    v = s['data'][j][pos]
                st(r, c, v, (k, lock), fmt=fmt, h=h, bg=AUTO if lock else IN, color='7F7F7F' if kind == 'n' else None)
            if len(x) > 6:
                _dv(ws, f'{CL(c)}{T0}:{CL(c)}{T0 + s["n"] - 1}', x[6])
            if k.endswith('核'):
                marks(ws, f'{CL(c)}{T0}:{CL(c)}{T0 + s["n"] - 1}')
            if k.endswith('键'):
                hide(ws, CL(c))
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 24, 17 * max(nl_(x[1]) + 1 for s in SECTIONS for x in s['cols']) + 10; ws.freeze_panes = 'A5'
    nm = lambda n, ref: wb.defined_names.__setitem__(n, DefinedName(n, attr_text=ref))
    for n_, k in LISTS.items():
        rg = f'{JC}!${B[k]}${T0}:${B[k]}${T0 + BN[k] - 1}'
        nm(n_, f'{JC}!${B[k]}${T0}:INDEX({rg},IFERROR(LOOKUP(1,0/({rg}<>""),ROW({rg}))-{T0 - 1},1))')
    nm('录_科目', f'{LK}!$K$5:$K${3 + len(KM)}'); STOCK and nm('录_成本', f'{LK}!$N$5:$N${4 + len(COSTK)}')
    return ws


# ---------- 期初数据：左边科目、右边往来
def ocols():
    """往来期初各栏在哪：填的是单位的币种，最右边隐藏的「折…」是折好的本位币"""
    X = {'往单位': CL(5), '往币': CL(6)}; X.update({t: CL(7 + i) for i, t in enumerate(QW + QF)}); w = 7 + len(QW + QF); X['往核'], X['单序'], X['往率'] = CL(w), CL(w + 1), CL(w + 2)
    X.update({'折' + t: CL(w + 3 + i) for i, t in enumerate(QW)})
    return X


def oq(k):
    return f'{QC}!${ocols()[k]}${T0}:${ocols()[k]}${T0 + N_WQ - 1}'


def opening(wb, note):
    X = ocols(); ws = sheet(wb, QC, '期初数据 · 启用日期那天开始时的数，只填一次', note, [26, WZ, 50, 2.5, 26, 9] + [WZ] * len(QW + QF) + [28], '7030A0'); st = Stamp(ws); last = X['往核']
    for a, z, t in (('A', 'C', '一、科目期初'), ('E', last, f'二、往来期初（{N_WQ} 行）：填这个单位的结算币种，照启用日汇率自动折（最后两栏填本位币）。客户预付的，应收填负数；我们预付的，应付填负数')):
        for i in range(CI(a), CI(z) + 1):
            head(ws, (3, i), None)
        ws.merge_cells(f'{a}3:{z}3'); head(ws, f'{a}3', t, BLUE, 11)
    for a, t in [('A', '科目'), ('B', bt('金额({B})')), ('C', '说明'), ('E', '单位名称 ★'), ('F', '币种')] + [(X[t], t + '期初') for t in QW] + [(X[t], bt({'没开票': '卖了还没\n开票给他({B})', '没收票': '买了还没\n收到票({B})'}[t])) for t in QF] + [(last, '核对')]:
        head(ws, f'{a}4', t)
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 24, 34
    g = lambda c: span(GD, c); old = f'{g("ym")},{OPEN}'; z = lambda x: f'B{QR[x]}'
    OPENS_ = BIZ.opens_auto() if hook(BIZ, 'opens_auto') else {}
    def auto(how, code):
        if isinstance(how, tuple):
            s, sg = how; t = oq('折' + SIDES[s]["t"]); return f'SUM({t})' if sg == 0 else f'{"-" if sg < 0 else ""}SUMIFS({t},{t},"{">" if sg > 0 else "<"}0")'
        return {'cash': f'SUMIFS({jc("账期初")},{jc("账户")},"<>")', 'stk': f'SUMIFS({span(JH, "金额")},{span(JH, "ym")},{OPEN})' if STOCK else '0', 'fa': f'SUMIFS({g("折")},{old},{g("lx")},{FA})', 'ad': f'SUMIFS({g("已提")},{old},{g("lx")},{FA})', 'lt': f'SUMIFS({g("折")},{old},{g("lx")},{code})-SUMIFS({g("已提")},{old},{g("lx")},{code})', 'wgx': f'SUM({jc("币折键")})', **OPENS_}[how]
    for k, kind, d, code, how in QKM:
        r = QR[k]; put(ws, f'A{r}', k, bold=kind == 'sum', bg=SUB if kind == 'sum' else AUTO); put(ws, f'C{r}', d, size=9, color='8B5E00', box=False)
        if k == '资产总计':
            f = f'=ROUND(SUM(B{T0}:B{r - 1})-2*{z("减：累计折旧")},2)'
        elif k == '负债合计':
            f = f'=ROUND(SUM(B{QR["资产总计"] + 1}:B{r - 1}),2)'
        elif k == '未分配利润':
            f = f'=ROUND({z("资产总计")}-{z("负债合计")}-{z("实收资本")}{"".join("-" + z(t) for t in EQ)},2)'
        else:
            f = f'=ROUND({auto(how, code)},2)' if kind == 'auto' else None
        put(ws, f'B{r}', f, '#,##0.00;[Red]-#,##0.00', 'right', kind == 'sum', {'in': IN, 'auto': AUTO, 'sum': SUB}[kind], None if kind != 'auto' else '7F7F7F')
    rg = lambda k: f'${X[k]}${T0}:${X[k]}${T0 + N_WQ - 1}'
    for r in range(T0, T0 + N_WQ):
        u, d, rt = f'${X["往单位"]}{r}', f'${X["单序"]}{r}', f'${X["往率"]}{r}'; st(r, 5, None, 'l', bg=IN); st(r, 6, f'=IF({d}=0,"",IF({at(m1(d), "单币")}="",{BC},{at(m1(d), "单币")}))', 'b', bg=AUTO, color='7F7F7F')
        for t in QW + QF:
            st(r, CI(X[t]), None, 'm', bg=IN, h='right', fmt='#,##0.00;[Red]-#,##0.00')
        st(r, CI(X['单序']), '=' + mt(u, jc('单位')), 's')
        st(r, CI(last), f'=IF(COUNTA({u},${X[QW[0]]}{r}:${X[(QW + QF)[-1]]}{r})=0,"",IF({d}=0,"※单位没登记，不会算，请加到【基础资料】",IF(COUNTIF({rg("单序")},{d})>1,"△这个单位有两行",IF({rt}<=0,"※启用日还没有这种币的汇率，折不出来",""))))', 'k', bg=AUTO, h='left'); st(r, CI(X['往率']), f'=IF({d}=0,1,{rate(at(m1(d), "单币键"), pm("启用"))})', 's')
        for t in QW:
            st(r, CI(X['折' + t]), f'=IF({d}=0,0,ROUND(N(${X[t]}{r})*{rt},2))', 's')
    e = T0 + N_WQ - 1; dv(ws, f'E{T0}:E{e}', '录_单位'); marks(ws, f'{last}{T0}:{last}{e}'); [hide(ws, X[k]) for k in ['单序', '往率'] + ['折' + t for t in QW]]; ws.freeze_panes = 'B5'
    return ws


def links(wb):
    ws = wb.create_sheet(LK); ws.sheet_state = 'hidden'; ws['A1'].value = '报表本来这里看录入本用到第几行；归到哪里的名单和码也在这里。不要改。'
    for i, t in enumerate(['表', '用到第几行', '有资料的行', '※ 行', '△ 行', '铺了公式的行', '没有公式的行', '报表取数上限'], 1):
        ws.cell(4, i).value = t
    for i, sh in enumerate(LEDGERS):
        r = 5 + i; h, k, c = span(sh, '有'), span(sh, '核对'), span(sh, KEYCOL[sh])
        ws[f'A{r}'].value = sh; ws[f'B{r}'].value = f'=IFERROR(LOOKUP(1,0/(ISNUMBER({h})*({h}<>0)),ROW({h}))-4,0)'; ws[f'C{r}'].value = f'=COUNTIF({h},">0")'
        ws[f'D{r}'].value = f'=COUNTIF({k},"※*")'; ws[f'E{r}'].value = f'=COUNTIF({k},"△*")'; ws[f'F{r}'].value = f'=MAX(0,IFERROR(MATCH(9E+15,{h}),1)-1)'
        ws[f'G{r}'].value = f'=MAX(0,SUMPRODUCT(({c}<>"")*NOT(ISNUMBER({h})))-1)'; ws[f'H{r}'].value = CAP[sh]
    ws['K4'].value, ws['L4'].value, ws['M4'].value, ws['N4'].value = '归到哪里', '码', '属性', '领用算到'
    for i, (g, k) in enumerate(KM):
        ws.cell(5 + i, 11).value, ws.cell(5 + i, 12).value = g, k
    for i, g in enumerate(SXS):
        ws.cell(5 + i, 13).value = g
    for i, (g, k) in enumerate(COSTK if STOCK else []):
        ws.cell(5 + i, 14).value = g
    X = ocols()
    ws['A30'].value, ws['B30'].value = '基础资料、期初 ※', '=' + '+'.join(f'COUNTIF({jc(k)},"※*")' for k in B if k.endswith('核')) + f'+COUNTIF({QC}!${X["往核"]}${T0}:${X["往核"]}${T0 + N_WQ - 1},"※*")'
    if STOCK:
        ws['A31'].value, ws['B31'].value, ws['H31'].value = '库存计算要几行', f'={KU}!$B$1', f'={KU}!$B$2'
    return ws


def km_code(x):
    """归到哪里（文字）→ 码；没有＝0"""
    return f'IFERROR(INDEX({LK}!$L$5:$L${4 + len(KM)},MATCH({x},{LK}!$K$5:$K${4 + len(KM)},0)),0)'


# ---------- 库存计算表：所有进出按日期排好，一行一笔往下算移动加权（只看上面的行）
N_MON = 240                                                         # 进货领用照月份分组排，最多几个月（再后面的都算最后一组，一样会排对）
KX = ['序货', '初价', '号'] + [f'{k}{i}' for i in range(len(OUTS)) for k in ('接', '头', '尾', '起', '止')] + ('月组 月头 月尾 月起 月止 月笔 品 下同 剩 列 品头 品尾' + ' 同单 单前 单量 领累 入累 转累' * WIPS).split()
KL = {k: CL(i) for i, k in enumerate(KU_COLS + KX, 1)}
KUZ = BOUND                                                            # 库存计算表看到第几行：往下复制扩展以后也算得到
ku = lambda k: f'{KU}!${KL[k]}$5:${KL[k]}${KUZ}'
tab = lambda k, n, top=5: f'{KU}!${KL[k]}${top}:${KL[k]}${4 + n}'      # 每种货品、每个月一行的小表；top＝4 连表头，第 i 个就变成「前一个」
FB = tab('初价', N_HP)                                               # 每种货品：还没进货时先用的价
SK = lambda w, h: f'({h}*1000+{w})'                                 # 仓库×货品（货品在前：同一种货品的排在一起）
sk_h = lambda g: f'INT({g}/1000)'                                    # 从 SK 取回第几种货品


def seek(x, rng, how=0):
    """MATCH(x,rng,how)，用在隐藏的公式栏上：先找一个一定没有的数（-9E+15），再找真的。
    为什么：LibreOffice 会记住「这一行、这个范围」第一次找的结果。只重算一部分、又一格接一格算到很深（400 层）时会停下来重来一次，
    停下来那一次找的是还没算好的格，重来时却直接拿记住的旧结果（量过：改一笔，偶尔有一格的成本是旧的，整本重算才对）。
    先找一个没有的，记住的就是那个，真的每次都重新找。LOOKUP、SUMIF、SMALL、INDEX 没有这个问题，拿得到值就用 LOOKUP，不用找位置。Excel、WPS 没有这个问题，多找一次不碍事"""
    return f'IF(ISNUMBER(MATCH(-9E+15,{rng},{how})),0,MATCH({x},{rng},{how}))'


plain = lambda x, rng: f'MATCH({x},{rng},0)'


def near(x, rng):
    """排好序的一栏里最后一个不大于 x 的在第几个"""
    return seek(x, rng, 1)


def next_same(rng, me, back, deep=False):
    """下面第一个跟自己一样的在第几行（me＝0 或没有 → 0）。rng 整栏范围；back＝ROW() 减几是在范围里第几行。
    deep＝那一栏是不是一格接一格算下来的（库存计算表的都是），是的话用 seek 找；同一行就算得出来的（第几种货品）直接 MATCH，几千行时省一半时间。
    先看下面 1000 行，没有才看到底：每行不一样的长范围，LibreOffice 光是登记这个范围就要 0.1 毫秒，几千行就是一秒"""
    see = lambda z: (seek if deep else plain)(me, f'INDEX({rng},ROW()-{back - 1}):INDEX({rng},{z})'); return f'=IF({me}=0,0,ROW()-{back}+IFERROR({see(f"MIN(ROWS({rng}),ROW()+{1000 - back})")},IFERROR({see(f"ROWS({rng})")},{back}-ROW())))'


class ByGroup:
    """照组别（货品、月份）把一张表的行排成一份名单：同组的排在一起，组里照原来的顺序。不用 SMALL、COUNTIF 把整张表看几千遍：
      下同 下一个同组的在第几行；剩 从这一行往下同组的还有几个 → 知道排在第几格；列 名单第几格是第几行（同组的跟着「下同」走，换组才查小表）
      小表每组一行：头 第一个在第几行，尾 名单排到第几格
    at(k)＝整栏范围；back＝ROW() 减几是在范围里第几行；sh＝录入表的名字，它的「格」栏写这一行是第几格（录入表中间会插空行，空行没有公式、不占格；库存计算表不会插行，不用）"""
    def __init__(self, at, head, tail, n, back, sh=None):
        self.at, self.h, self.t, self.n, self.b, self.sh, self.slot = at, tab(head, n), tab(tail, n), n, back, sh, sh and span(sh, '格'); self.a, self.z = tab(self.az(head), n) if sh else None, tab(self.az(tail), n) if sh else None; self.t4 = tab(tail, n, 4)

    @staticmethod
    def az(k):
        return k.replace('头', '起').replace('尾', '止')

    def follow(self, grp, me):
        return next_same(self.at(grp), me, self.b, not self.sh)

    def left(self, k, me, nx, one='1'):
        return f'=IF({me}=0,0,{one}+IF({nx}=0,0,INDEX({self.at(k)},{nx})))'

    def line(self, k, above, p):
        nx = f'N(INDEX({self.at(k)},MAX(1,{above})))' if self.slot else f'IF({above}=0,0,INDEX({self.at(k)},MAX(1,{above})))'
        return f'=IF({p}>INDEX({self.t},{self.n}),0,IF({nx}>0,{nx},INDEX({self.h},IFERROR({near(f"{p}-0.5", self.t)},0)+1)))'

    def top(self, g):
        """这一组前面一共几格"""
        return f'SUM(INDEX({self.t4},{g}))'

    def end(self, g):
        return f'INDEX({self.t},{g})'

    def seg(self, g):
        """这一组在名单的第几行到第几行（小表的起、止，只有录入表的名单有）"""
        return tuple(f'INDEX({x},{g})' for x in (self.a, self.z))

    def row(self, p):
        """名单第 p 格写在第几行：没有插空行就是第 p＋1 行（范围连表头），不对才去找"""
        return f'IF(INDEX({self.slot},{p}+1)={p},{p}+1,{near(p, self.slot)})' if self.slot else p

    def small(self, ws, head, tail, grp, sums):
        """小表的公式。sums：[(放哪一栏, 加哪一栏的「剩」)]"""
        ws[f'{KL[head]}4'].value = KH_[head]
        for r in range(5, 5 + self.n):
            a = f'${KL[head]}{r}'; ws[f'{KL[head]}{r}'].value = f'=IFERROR({(plain if self.sh else seek)("ROW()-4", self.at(grp))},0)'
            for t, k in sums:
                ws[f'{KL[t]}4'].value = KH_[t]; ws[f'{KL[t]}{r}'].value = f'=N(${KL[t]}{r - 1})+IF({a}=0,0,INDEX({self.at(k)},{a}))'
            if self.sh:                                             # 这一组从名单的第几行写到第几行
                t = f'${KL[tail]}'
                for k, p in ((head, f'(N({t}{r - 1})+1)'), (tail, f'{t}{r}')):
                    ws[f'{KL[self.az(k)]}4'].value = KH_[self.az(k)]; ws[f'{KL[self.az(k)]}{r}'].value = f'=IF({a}=0,0,{self.row(p)})'


def out_list(i):
    """第 i 张业务表照货品排的名单"""
    sh = OUTS[i][0]; return ByGroup(lambda k: span(sh, f'{k}{i}'), f'头{i}', f'尾{i}', N_HP, 3, sh)


KH_ = dict(号='第几笔', kk='排序', j='第几行', sl='调入', d='日期', t='类型', g='仓库货品', dq='数量变化', am='外来金额', pr='上一笔', so='已卖出', sc='卖出成本', wc='尾差', q0='原数量', pp='原单价', v0='原金额', pc='现单价', aa='进来金额', ws='用料转入', v1='结存金额', uc='出去成本', q1='结存数量', dv='补差', pj='加权单价', wo='加工单', gk='键', gs='键排好',
           序货='第几种', 初价='没进货先用的价', 月组='第几个月', 月头='每月第一笔在第几行', 月尾='照月份排到第几格', 月起='这个月从名单第几行', 月止='这个月到名单第几行', 月笔='到这个月一共几笔', 品='第几种货品', 下同='下一笔同货品', 剩='同货品还有几笔', 列='照货品排第几格是第几笔', 品头='每种第一笔', 品尾='照货品排到第几格', 同单='下一笔同加工单', 单前='上一笔同加工单', 单量='加工单一共几件', 领累='到这笔领了多少料', 入累='到这笔入库几件', 转累='到这笔转走多少料')
KH_.update({f'{k}{i}': o[0] + t for i, o in enumerate(OUTS) for k, t in (('接', '接着卖的'), ('头', '每种第一次在第几行'), ('尾', '照货品排到第几格'), ('起', '每种从名单第几行'), ('止', '每种到名单第几行'))})


def stock_grid(wb):
    """同一天先采购、退货，再领用、盘点、调拨，最后加工入库；业务表卖出去的（OUTS）算在当天进货之后。
    同一行的格都写成 SUM($X9:$X9)（为什么：看 Row.v），上一笔、上一行用 INDEX 整栏去取。
    排序：日期照月份分组（一组里面才用 SMALL），再照货品分组（gs：仓库货品×10^5＋第几笔，从小到大），做法看 ByGroup"""
    ws = wb.create_sheet(KU); ws.sheet_state = 'hidden'; S = lambda k: span(JH, k); all_ = lambda k: f'${KL[k]}$5:${KL[k]}${KUZ}'
    ws['A1'].value, ws['A2'].value, ws['A3'].value = '有几笔', '铺了几行', '库存计算表：进出按日期排好算移动加权平均，不要在这里填东西。满了就选最后一整行，往下复制几千行。'; ws['B1'].value = f'=COUNT({JH}!${C[JH]["k0"]}$4:${C[JH]["k1"]}${EDGE})'; ws['B2'].value = f'=COUNT($B$5:$B${BOUND})'
    small = {'序货', '初价', '月头', '月尾', '月起', '月止', '月笔', '品头', '品尾'} | {f'{k}{i}' for i in range(len(OUTS)) for k in '头尾起止'}
    for k, c in KL.items():
        ws[f'{c}4'].value = KH_[k]
    mon, prod = ByGroup(S, '月头', '月尾', N_MON, 3, JH), ByGroup(ku, '品头', '品尾', N_HP, 4); KK = f'{JH}!${C[JH]["列键"]}$4:${C[JH]["列键2"]}${EDGE}'
    for i in range(1, N_KU + 1):
        r = 4 + i; v = {k: cell(f'${c}{r}') for k, c in KL.items() if k not in small}; up = lambda k: f'${KL[k]}$4:${KL[k]}{r - 1}'; J = lambda k: f'INDEX({S(k)},{v["j"]})'; on = lambda f, z='0': f'=IF({v["j"]}=0,{z},{f})'; was = lambda k, z='0': f'IF({v["pr"]}=0,{z},INDEX({all_(k)},MOD({v["pr"]},10^5)))'; hx = v['品']; mo = v['月组']
        last = f'N(LOOKUP({v["g"]}*10^5+ROW()-4,{all_("gs")},${KL["gs"]}$4:${KL["gs"]}${KUZ - 1}))'      # 排好的键里自己的前一个（第二个范围往上错一行）
        out = f'AND({v["sl"]}=0,OR({v["t"]}=4,{v["t"]}=5,{v["t"]}=6,{v["t"]}=8))'; sold, paid = (was(p) + ''.join(f'+IF({v[f"接{i}"]}=0,0,INDEX({span(o[0], f"{k}{i}")},{v[f"接{i}"]}))' for i, o in enumerate(OUTS)) for p, k in (('so', '卖量'), ('sc', '卖额')))
        F = dict(kk=f'=IF({mo}=0,9E+15,SMALL(INDEX({KK},{mon.seg(mo)[0]},1):INDEX({KK},{mon.seg(mo)[1]},2),ROW()-4-SUM(INDEX({tab("月笔", N_MON, 4)},{mo}))))', j=f'=IF({v["kk"]}>=9E+15,0,INT(MOD({v["kk"]},10^7)/10))', sl=on(f'MOD({v["kk"]},10)'), d=on(f'INT({v["kk"]}/10^8)+40000'), t=on(J('tp')), g=on(f'IF({v["sl"]}=1,{J("g2")},{J("g")})'), dq=on(f'IF({v["sl"]}=1,-1,1)*{J("dq")}'), am=on(f'IF(AND({v["t"]}=6,{v["sl"]}=0),0,{J("am")})'),
                 pr=on(f'IF(INT({last}/10^5)={v["g"]},{last},0)'), so=on(f'ROUND({sold},4)') if OUTS else 0, sc=on(f'ROUND({paid},2)') if OUTS else 0, wc=on(f'ROUND(({v["so"]}-{was("so")})*{v["pp"]},2)-({v["sc"]}-{was("sc")})') if OUTS else 0, q0=on(f'ROUND({was("q1")}-{v["so"]}+{was("so")},4)'), pp=on(was('pj', f'INDEX({FB.split("!")[1]},{hx})')), v0=on(f'{was("v1")}-ROUND(({v["so"]}-{was("so")})*{v["pp"]},2)'), pc=on(f'IF({v["q0"]}<=0,{v["pp"]},IF({v["v0"]}<=0,{v["pp"]},{v["v0"]}/{v["q0"]}))'),
                 aa=on(f'{v["am"]}+IF({v["sl"]}=1,INDEX({all_("uc")},ROW()-5),{v["ws"]})'), q1=on(f'ROUND({v["q0"]}+{v["dq"]},4)'), uc=on(f'IF({out},ROUND({v["v0"]}-{v["v1"]},2),0)'), dv=on(f'IF({out},0,ROUND({v["v0"]}+{v["aa"]}-{v["v1"]},2))'),
                 v1=on(f'IF({v["q1"]}=0,0,IF({out},ROUND({v["v0"]}+{v["dq"]}*{v["pc"]},2),IF(AND({v["dq"]}>0,{v["q0"]}<0),ROUND({v["q1"]}*{v["aa"]}/MAX(0.0001,{v["dq"]}),2),IF({v["q1"]}<0,ROUND({v["q1"]}*{v["pc"]},2),MAX(0,ROUND({v["v0"]}+{v["aa"]},2))))))'))
        # 进货前是负的：进来以后就照这次的进价，pj 要用进价
        F['pj'] = on(f'IF(AND({v["sl"]}+{v["dq"]}>0,{v["q0"]}<0,{v["q1"]}<=0,NOT({out}),{v["aa"]}>0),{v["aa"]}/MAX(0.0001,{v["dq"]}),IF({v["q1"]}<=0,{v["pc"]},IF({v["v1"]}<=0,{v["pc"]},{v["v1"]}/{v["q1"]})))')
        if WIPS:                                                    # 加工单：领料转进来，按「这次入库件数 ÷ 还没入库的件数」分
            w, pv = v['wo'], v['单前']; fst = seek(w, all_('wo')); ago = lambda k: f'IF({pv}=0,0,INDEX({all_(k)},{pv}))'; j0 = seek(w, S('wo')); big = f'INDEX({S("整大")},{j0})'      # 同一张加工单的一笔接一笔往下累计，不用每一笔把上面全部加一遍
            F['wo'] = on(J('wo')); F['同单'] = next_same(ku('wo'), w, 4, True); F['单前'] = f'=IF({w}=0,0,IF({fst}=ROW()-4,0,{fst}-1+{seek("ROW()-4", f"INDEX({all_('同单')},{fst}):INDEX({all_('同单')},ROW()-5)")}))'
            F['单量'] = f'=IF({w}=0,0,IF({pv}>0,INDEX({all_("单量")},{pv}),IF({big}>0,{big},INDEX({S("入总")},{j0}))))'; F['ws'] = on(f'IF({v["t"]}<>9,0,IF({w}=0,0,ROUND(({ago("领累")}-{ago("转累")})*{v["dq"]}/MAX({v["dq"]},{v["单量"]}-{ago("入累")}),2)))')
            for k, x, t in (('领累', 'uc', 8), ('入累', 'dq', 9), ('转累', 'ws', 9)):
                F[k] = f'=IF({w}=0,0,{ago(k)}+IF({v["t"]}={t},{v[x]},0))'
        else:
            F['wo'] = F['ws'] = 0
        F['号'] = '=ROW()-4'; F['月组'] = f'=IF(ROW()-4>$B$1,0,IFERROR({near("ROW()-4.5", tab("月笔", N_MON))},0)+1)'
        F['品'] = on(sk_h(v['g'])); F['下同'] = prod.follow('品', hx); F['剩'] = prod.left('剩', hx, v['下同']); F['列'] = prod.line('下同', cell(f'${KL["列"]}{r - 1}'), '(ROW()-4)'); ls = v['列']; h = f'INDEX({all_("品")},{ls})'
        F['gk'] = f'=IF({ls}=0,9E+15,INDEX({all_("g")},{ls})*10^5+{ls})'; F['gs'] = f'=IF({ls}=0,9E+15,SMALL(INDEX({all_("gk")},{prod.top(h)}+1):INDEX({all_("gk")},{prod.end(h)}),ROW()-4-{prod.top(h)}))'
        for i, o in enumerate(OUTS):                                # 上一笔以后、这一笔以前卖的（还没进货就卖的，键是负的）：第一张在那张表的第几行
            L = out_list(i); F[f'接{i}'] = on(f'IF({L.seg(hx)[0]}=0,0,{same_lot(i, f"IF({v['pr']}=0,-{v['g']},MOD({v['pr']},10^5))", *L.seg(hx))})')
        for k, f in F.items():
            ws[f'{KL[k]}{r}'].value = f
    mon.small(ws, '月头', '月尾', '月', [('月尾', '剩'), ('月笔', '笔')]); prod.small(ws, '品头', '品尾', '品', [('品尾', '剩')])
    for i, o in enumerate(OUTS):
        out_list(i).small(ws, f'头{i}', f'尾{i}', '货', [(f'尾{i}', '剩')])
    for i in range(1, N_HP + 1):
        r = 4 + i; a = f'${KL["序货"]}{r}'; ws[a.replace('$', '')].value = i; ws[f'{KL["初价"]}{r}'].value = f'=IF({JC}!${B["货品"]}${r}="",0,IFERROR(INDEX({S("uj")},{seek(a, S("ph"))}),N({JC}!${B["货参"]}${r})))'
    return ws


def in_order(c, F, i, no, key, **vals):
    """这张表照 key（后五位留给第几行）排好的三四栏隐藏栏：排键、排序，还有要加起来的数。加的时候只加中间一段，几千行也快"""
    K, O = f'排键{i}', c[f'排序{i}']; F[K] = f'=IF({no},9E+15,{key}+ROW()-4)'; F[f'排序{i}'] = f'=SMALL({span(c.sh, K)},COUNT({c.up(K)}))'
    for k, f in vals.items():
        F[f'{k}{i}'] = f'=IF({O}>=9E+15,0,{f(f"{O}-INT({O}/10^5)*10^5+1")})'


pick_ = lambda c, k: lambda j: f'N(INDEX({span(c.sh, k)},{j}))'


def between(s, i, k, lo, hi):
    """in_order 排好的，键在 lo～hi 之间的加起来"""
    O = span(s, f'排序{i}'); a, b = (f'IFERROR(MATCH({t},{O},1),0)' for t in (lo, hi)); R = span(s, f'{k}{i}'); return f'IF({b}>{a},SUM(INDEX({R},{a}+1):INDEX({R},{b})),0)'


def sort_out(c, F, i, g, q, d, x):
    """业务表（OUTS）卖出去的怎么接到库存计算表。每一行先算接在哪一笔后面（批：库存计算表第几笔；还没进过货＝负的键），同一批的要加起来：
    先照货品排一份名单（ByGroup），找同一批的下一张（下张）只看同货品那一小段；从这一张到同一批最后一张一共卖出多少、成本多少＝卖量、卖额，
    库存那边拿同一批的第一张就好。最晚：到这一行为止最晚的日期（找同一天的订单从第几行开始看，见 same_day）；格：这一行是名单第几格"""
    a, (w, hx), v, L = c[g], getattr(c, 'at_', {}).get(g, (None, None)), c.v, out_list(i); n, all_ = (lambda k: f'{k}{i}'), lambda k: span(c.sh, f'{k}{i}')
    F['最晚'] = f'=MAX(IF(ISNUMBER({c[d]}),INT({c[d]}),0),{c.above("最晚")})'; F['格'] = f'={c.above("格")}+1'
    w = v(w) if w else last_in(a, upto(c, d))
    F[n('批')] = f'=IF(N({a})=0,0,IF(INT({w}/10^5)={a},MOD({w},10^5),-{a}))'
    F[n('货')] = '=' + (c[hx] if hx else f'IF(N({a})=0,0,{sk_h(a)})'); h, m = v(n('货')), v(n('剩'))
    F[n('下同')] = L.follow('货', h); F[n('剩')] = L.left('剩', h, v(n('下同'))); F[n('列')] = L.line('下同', c.above(n('列')), v('格')); F[n('列批')] = f'=IF({v(n("列"))}=0,0,INDEX({all_("批")},{v(n("列"))}))'
    F[n('下张')] = f'=IF(OR({m}<2,{v(n("批"))}=0),0,{same_lot(i, v(n("批")), L.row(f"({L.end(h)}-{m}+2)"), L.seg(h)[1])})'
    for k, y in (('卖量', q), ('卖额', x)):
        F[n(k)] = f'=IF({v(n("批"))}=0,0,{v(y)}+IF({v(n("下张"))}=0,0,INDEX({all_(k)},{v(n("下张"))})))'


def same_lot(i, lot, a, z):
    """业务表照货品排的名单，名单第 a 行到第 z 行里第一个是这一批的 → 在第几行（没有＝0）"""
    L = out_list(i); B_ = L.at('列批'); return f'IFERROR(INDEX({L.at("列")},{a}-1+{seek(lot, f"INDEX({B_},{a}):INDEX({B_},{z})")}),0)'


def same_day(c, k, d='日期'):
    """这一行的 k（例如「店铺＋订单号＋日期」连成的字）同一天里第一次出现在第几行。回传（从第几行后面开始看, 第几行）两条公式文字，前面那条要自己放一栏。
    同一天的不会排在「到那一行为止最晚的日期还早于这一天」的那些行里，跳过它们，不用每一行从头找"""
    return f'IFERROR({near(f"INT({c.n(d)})-0.5", span(c.sh, "最晚"))},1)', lambda s0: f'{s0}+{seek(c[k], f"INDEX({span(c.sh, k)},{s0}+1):{c[k]}")}'


def upto(c, d):
    """到那一天为止（含当天）库存计算表排到第几笔"""
    return f'IFERROR(LOOKUP((INT({c.n(d)})-39999)*10^8-0.5,{ku("kk")},{ku("号")}),0)'


def last_in(g, k):
    """库存计算表前 k 笔里，这个仓库这种货品的最后一笔：回传 仓库货品×10^5＋第几笔（没有的话是别的货品的或 0，要用 INT(…/10^5) 核对）"""
    return f'IFERROR(LOOKUP({g}*10^5+{k}+0.5,{ku("gs")}),0)'


def cost_pick(c, F, g='g', hx='hx', day='日期', m='wz'):
    """业务表取成本单价：这个仓库这种货品，到那一天为止最后一次的加权单价；还没进过货＝第一次进价或参考成本。
    g、hx、m 是这张表的隐藏栏（仓库×货品的键 SK(…)、第几种货品、那时候的最后一笔）。填好 F[m]，回传单价的公式文字"""
    a = c[g]; fb = f'INDEX({FB},{m1(c[hx])})'; w = c.v(m)
    F[m] = f'=IF({a}=0,0,{last_in(a, upto(c, day))})'; c.at_ = {g: (m, hx)}; return f'IF({a}=0,0,IF(INT({w}/10^5)={a},INDEX({ku("pj")},MOD({w},10^5)),{fb}))'


def cost_new(c, g='g', m='wz'):
    """核对用的条件：那一天以前还没进过货"""
    return f'IF({c[g]}=0,FALSE,INT({c[m]}/10^5)<>{c[g]})'


# ---------- 标准几张表一行的公式
def f_std(sh, c, F):
    """回传核对的条件"""
    n, on, up = c.n, c.on, c.up; g = span
    if c.has('dx') and sh not in (XP, JP):
        F['dx'] = '=' + mt(c['供应商' if sh == GD else '单位'], jc('单位'))
    if c.has('ox') and sh != GZ:
        F['ox'] = '=' + mt(c['对象'], jc('对象'))
    bt_ = lambda cy, day: f'IF({c["汇率"]}<>"",{n("汇率")},{rate(cy, day)})'
    if sh in (FY, ZJ):
        F['zx'] = '=' + mt(c['账户'], jc('账户')); F['lb'] = '=' + mt(c['类别'], jc('类别')); k = at(m1(c['lb']), '类键'); k0, gm = c['k0'], c['gm']; nob = [(NEEDOB(k0, c['ox']), '"※采矿、选矿的费用要选矿山（先算管理费用）"')]
    if sh == FY:
        F['k0'] = f'=IF({c["lb"]}=0,0,IF(OR({c["环节"]}="",AND({k}>=27,{k}<=29)),{k},{hj_code(c["环节"])}))'; ok = {25, 26, 27, 28, 29, C_TAX, C_SELL, C_ADM, C_FIN, C_LOSS, C_INC} | {x for x in COST if x not in (34, 35, 36)}; bad = f'AND({",".join(f"{k0}<>{x}" for x in sorted(ok))})'
        F['gm'] = f'=IF(OR({bad},{NEEDOB(k0, c["ox"])}),{C_ADM},{k0})'; F['ym'] = c.ym(); F['cy'] = f'=IF({c["zx"]}>0,{at(m1(c["zx"]), "账币键")},IF({c["dx"]}=0,0,{at(m1(c["dx"]), "单币键")}))'
        F['rt'] = f'=IF({c["ym"]}=0,0,IF({c["cy"]}=0,1,{bt_(c["cy"], c["日期"])}))'; F['币'] = c.ccy_text(); F['折'] = on(f'ROUND({n("金额")}*{c["rt"]},2)')
        return c.day() + [(f'{c["类别"]}=""', '"※没选费用项目（先算管理费用）"'), (f'{k0}=0', '"※费用项目不在【基础资料】，或没选归到哪里（先算管理费用）"'), (bad, '"※这个类别不是费用，请录到【资金流水】（先算管理费用）"')] + nob + [(f'{n("金额")}=0', '"※没填金额"')] + c.party() + [(f'AND({c["账户"]}="",{c["dx"]}=0)', '"※没选付款账户，就要选欠谁"')] + c.acct() + c.obj() + [(f'{c["ym"]}=0', '""')] + c.norate() + [(f'AND({c["环节"]}="公司管理",{c["ox"]}>0)', f'"△选了{OBJ}，会算到这个{OBJ}，不是公共的"')]
    if sh == ZJ:
        F['k0'] = f'=IF({c["lb"]}=0,0,{k})'; F['gm'] = f'=IF({NEEDOB(k0, c["ox"])},{C_ADM},{k0})'; F['sx'] = f'=IF({c["lb"]}=0,0,IFERROR(MATCH({at(c["lb"], "属性")},{LK}!$M$5:$M$7,0),0))'; F['dz'] = f'=IF({gm}<>{XFER},0,{mt(c["对方"], jc("账户"))})'; F['ym'] = c.ym(f'{c["zx"]}=0')
        biz = lambda i, s: between(s, f'钱{i}', '排额', f'{c["zx"]}*10^10-0.5', f'({c["zx"]}*10^5+INT({c["日期"]})-39999)*10^5-0.5'); own = lambda i: between(ZJ, i, '排额', f'{c["zx"]}*10^5-0.5', f'{c["zx"]}*10^5+ROW()-3.5')
        op = f'N({at(c["zx"], "账原")})'; v = {k: pick_(c, k) for k in ('收入', '支出')}; in_order(c, F, '收付', f'OR({c["ym"]}=0,{c["zx"]}=0)', f'{c["zx"]}*10^5', 排额=lambda j: f'{v["收入"](j)}-{v["支出"](j)}'); in_order(c, F, '转入', f'OR({c["ym"]}=0,{c["dz"]}=0)', f'{c["dz"]}*10^5', 排额=pick_(c, 'cz'))
        # cy rt 账户的币种、汇率；pc rp 冲的是哪种币的欠款（-1＝不是往来）、汇率；wy 冲了多少原币；dc rd 转到的账户；cz zz 转进去多少、折本位币；wc 记到对方科目的本位币（本位币的单位照冲掉的数记）
        cy, rt, pc, rp, dc, rd = (c[x] for x in ('cy', 'rt', 'pc', 'rp', 'dc', 'rd')); net, bn = f'({n("收入")}-{n("支出")})', f'({n("本收")}-{n("本支")})'; tax = f'IF({c["ym"]}=0,0,'
        F['cy'] = f'=IF({c["zx"]}=0,0,{at(m1(c["zx"]), "账币键")})'; F['rt'] = f'={tax}IF({cy}=0,1,{bt_(cy, c["日期"])}))'; F['本收'] = on(f'ROUND({n("收入")}*{rt},2)'); F['本支'] = on(f'ROUND({n("支出")}*{rt},2)')
        F['pc'] = f'=IF({c["ym"]}=0,-1,IF({gm}={WG},IF({c["薪币"]}="",{cy},{ccy(c["薪币"])}),IF(OR({",".join(f"{gm}={x['k']}" for x in SIDES.values())}),IF({c["dx"]}=0,0,{at(m1(c["dx"]), "单币键")}),-1)))'
        F['rp'] = f'=IF({pc}<=0,1,IF({pc}={cy},{rt},{rate(pc, c["日期"])}))'; F['wy'] = f'=IF({pc}<0,0,IF({c["抵原"]}<>"",SIGN({net})*{n("抵原")},IF({pc}={cy},{net},IF({pc}=0,{bn},IF({rp}<=0,0,ROUND({bn}/IF({rp}<=0,1,{rp}),2))))))'
        F['wc'] = f'=ROUND(IF({pc}=0,{c["wy"]},{bn}),2)'; F['dc'] = f'=IF({c["dz"]}=0,0,{at(m1(c["dz"]), "账币键")})'; F['rd'] = f'=IF(OR({c["ym"]}=0,{c["dz"]}=0),0,IF({dc}=0,1,IF({dc}={cy},{rt},{rate(dc, c["日期"])})))'
        F['cz'] = f'=IF({c["dz"]}=0,0,IF({c["转入"]}<>"",IF({net}>0,-1,1)*{n("转入")},IF({dc}={cy},-{net},IF({rd}<=0,0,ROUND(-{bn}/IF({rd}<=0,1,{rd}),2)))))'; F['zz'] = f'=ROUND({c["cz"]}*{rd},2)'
        F['汇差'] = f'={tax}ROUND(IF({c["dz"]}>0,{c["zz"]}+{bn},{bn}-{c["wc"]}),2))'
        F['余额'] = f'=IF({c["ym"]}=0,"",ROUND({op}+{own("收付")}+{own("转入")}' + ''.join(f'{"+" if o[2] > 0 else "-"}{biz(i, o[0])}' for i, o in enumerate(CASHIN)) + ',2))'
        need = [(f'AND({gm}={x["k"]},{c["dx"]}=0)', f'"※这个类别记在{x["pos"]}，要选单位，而且要在【基础资料】登记"') for x in SIDES.values()]
        Z = [(f'{c["ym"]}=0', '""')] + c.norate() + [(f'AND({pc}>0,{rp}<=0,{c["抵原"]}="")', '"※单位（工资）那种币没有汇率：在【基础资料】填，或直接填抵了多少"'), (f'AND({dc}>0,{rd}<=0)', '"※转到的账户那种币没有汇率：在【基础资料】填"'), (f'AND({c["转入"]}<>"",{c["dz"]}=0)', '"△不是内部转账，「转进去多少」不用填"'), (f'AND({c["抵原"]}<>"",{pc}<0)', '"△不是付欠款、发工资，「抵了多少」不会算"'), (f'AND({c["薪币"]}<>"",{gm}<>{WG})', '"△不是发工资，「哪种币的工资」不用填"'), (f'AND({c["抵原"]}<>"",{pc}={cy},ABS({n("抵原")})<>ABS({net}))', '"△币种一样，抵的数却跟收付的不一样，对一下"')]
        return [(f'{c["账户"]}=""', '"※没选账户"'), (f'{c["zx"]}=0', '"※账户不在【基础资料】里"')] + c.day() + [(f'AND({n("收入")}<>0,{n("支出")}<>0)', '"※收入和支出不能同时填"'), (f'AND({n("收入")}=0,{n("支出")}=0)', '"※收入、支出都没填"'), (f'OR({n("收入")}<0,{n("支出")}<0)', '"△金额是负数，退款请填在另一栏"'),
            (f'{c["类别"]}=""', '"※没选收支类别（先挂在其他应付款）"'), (f'OR({gm}=0,{c["sx"]}=0)', '"※类别不在【基础资料】，或没选属性、归到哪里"'), (f'AND({gm}={XFER},{c["对方"]}="")', '"※内部转账要选转到哪个账户"'), (f'AND({gm}={XFER},{c["dz"]}=0)', '"※转到的账户不在【基础资料】"'), (f'AND({gm}={XFER},{c["dz"]}={c["zx"]})', '"※转出、转入是同一个账户"'), (f'AND({gm}<>{XFER},{c["对方"]}<>"")', '"△填了转到哪个账户，类别却不是内部转账"')] + need + nob + c.obj() + Z + [(f'{n("余额")}<0', '"△账户余额变成负数"')]
    if sh == JH:
        return f_stock(c, F)
    if sh == GZ:
        F['wx'] = '=' + mt(c['姓名'], jc('员工')); w = c['wx']; ag = lambda k: f'IF({w}=0,0,N({at(w, k)}))'; auto = WAGE['auto']
        YT_ = chain([(f'{at(m1(w), "员用途")}="{k}"', str(v)) for k, v in YT_YG.items()], '0')
        F['日期'] = f'=IF(AND({n("月份")}>=202001,{n("月份")}<=209912,MOD({n("月份")},100)>=1,MOD({n("月份")},100)<=12),DATE(INT({n("月份")}/100),MOD({n("月份")},100)+1,0),0)'; F['ym'] = f'=IF(OR({w}=0,{c["日期"]}<{pm("启用")}),0,{n("月份")})'
        if c.has('ox'):
            F['ox'] = f'=IF({c["对象"]}<>"",{mt(c["对象"], jc("对象"))},IF({w}=0,0,{mt(at(m1(w), "员对象"), jc("对象"))}))'; F['yt'] = f'=IF({w}=0,0,IF({NEEDOB("(" + YT_ + ")", c["ox"])},{C_ADM},{YT_}))'
        F['底'] = on(f'IF({c["改底"]}<>"",{n("改底")},{ag("底薪")})')
        if auto:
            F['自提'] = on(f'IF({c["ym"]}=0,0,ROUND({BIZ.wage_auto(c)},2))')
        F['应发'] = on(f'ROUND({n("底")}+{n("计件")}+{n("补贴")}-{n("扣款")}{"+" + n("自提") if auto else ""},2)')
        F['个'] = f'=IF({c["有"]}=0,0,IF({c["个社"]}<>"",{n("个社")},{ag("员个社")}))'; F['公'] = f'=IF({c["有"]}=0,0,IF({c["公社"]}<>"",{n("公社")},{ag("员公社")}))'
        F['实发'] = on(f'ROUND({c["应发"]}-{c["个"]}-{n("个税")},2)'); F['总额'] = on(f'ROUND({c["应发"]}+{c["公"]},2)')
        F['cy'] = f'=IF({w}=0,0,{at(m1(w), "员币键")})'; F['rt'] = f'=IF({c["ym"]}=0,0,IF({c["cy"]}=0,1,{bt_(c["cy"], c["日期"])}))'; F['币'] = c.ccy_text(); F['折'] = on(f'ROUND({n("总额")}*{c["rt"]},2)'); F['tu'] = f'=ROUND({n("个税")}*{c["rt"]},2)'; F['bu'] = f'=ROUND(({c["个"]}+{c["公"]})*{c["rt"]},2)'; F['su'] = f'=ROUND({n("折")}-{c["tu"]}-{c["bu"]},2)'
        return [(f'{c["月份"]}=""', '"※没填工资月份"'), (f'{c["日期"]}=0', '"※工资月份要写成 202701 这样"'), (f'{c["日期"]}<{pm("启用")}', '"※早于启用日期，不会算进报表"'), (f'{c["姓名"]}=""', '"※没填姓名"'), (f'{w}=0', '"※员工没登记，请加到【基础资料】"'), (f'{c["yt"]}=0', '"※这个员工没选工资算哪里（先算管理费用）"'), (f'AND({c["yt"]}={C_ADM},{c["ox"]}=0,OR({at(m1(w), "员用途")}="采矿",{at(m1(w), "员用途")}="选矿"))', '"※采矿、选矿的人要选矿山（先算管理费用）"'), (f'COUNTIFS({up("月份")},{c["月份"]},{up("wx")},{w})>1', '"※同一个月这个人录了两行"')] + c.obj() + [(f'{c["ym"]}=0', '""')] + c.norate() + [(f'{n("实发")}<0', '"△实发是负数"')]
    if sh == GD:
        F['y0'] = '=' + chain([(f'{c["用途"]}="{k}"', str(v)) for k, v in YT_GD.items()], str(C_ADM)); F['yt'] = f'=IF({NEEDOB(c["y0"], c["ox"])},{C_ADM},{c["y0"]})'; F['lx'] = '=' + chain([(f'{c["类别"]}="{k}"', str(v)) for k, v in ASSET.items()], str(FA)); d, st = c['日期'], pm('启用'); old = f'{d}<{st}'
        F['ly'] = f'=IF(AND({c["来源"]}="在建工程转入",NOT({old})),1,0)'; F['fa'] = f'=IF({c["方法"]}="按产量",1,0)'; F['cl'] = f'=IF({n("储量")}>0,{n("储量")},IF({c["ox"]}=0,0,N({at(m1(c["ox"]), "矿储量")})))'; F['cy'] = f'=IF(OR({c["ly"]}=1,{old},{c["dx"]}=0),0,{at(m1(c["dx"]), "单币键")})'
        F['ym'] = f'=IF(OR({c["有"]}=0,NOT(ISNUMBER({d})),{n("原值")}<=0),0,IF({d}>55153,0,IF({old},{OPEN},{ym_(d)})))'; F['rt'] = f'=IF({c["ym"]}=0,0,IF({c["cy"]}=0,1,{bt_(c["cy"], d)}))'; F['币'] = c.ccy_text(); F['折'] = on(f'ROUND({n("原值")}*{c["rt"]},2)')
        F['月折'] = on(f'IF(OR({c["fa"]}=1,{n("月数")}<=0),0,ROUND({n("折")}*(1-{n("残值")})/{n("月数")},2))')
        return [(f'{c["名称"]}=""', '"※没写资产名称"'), (f'{c["类别"]}=""', '"※没选类别"')] + c.day()[:2] + c.day()[3:] + [(f'{n("原值")}<=0', '"※没填原值，不会算"')] + [(f'AND(NOT({old}),{c["ly"]}=0,{c["供应商"]}="")', '"※启用后买的要选供应商，才能挂应付（在建工程转的，来源要选）"')] + c.party('供应商', t='供应商') + [(f'AND({old},{c["已提"]}="")', '"△启用前买的，已提的没填（没有就填 0）"'), (f'AND(NOT({old}),{n("已提")}<>0)', '"※启用后买的，不能有启用前已提"'),
                         (f'AND({c["fa"]}=1,OR({c["ox"]}=0,{c["cl"]}<=0))', f'"※按产量提的，要选{OBJ}，还要有可采储量（不然不提）"'), (f'AND({c["fa"]}=0,{n("月数")}<=0)', '"△没填月数，不提折旧"'), (f'{c["用途"]}=""', '"△没选算哪里，先算管理费用"'), (f'{c["yt"]}<>{c["y0"]}', '"※采矿、选矿用的要选矿山（先算管理费用）"'), (f'AND({c["处置"]}<>"",{n("处置")}<{d})', '"※处置日期早于购入日期"'), (f'AND({c["处置"]}<>"",{n("处置")}<{st})', '"※启用前就处置掉的不用录"')] + c.obj() + c.norate()
    if sh == FL:
        F['j0'], F['d0'] = '=' + km_code(c['借方']), '=' + km_code(c['贷方']); F['jm'], F['dm'] = (f'=IF({NEEDOB(c[x], c["ox"])},{C_ADM},{c[x]})' for x in ('j0', 'd0')); F['cy'] = f'=IF({c["dx"]}=0,0,{at(m1(c["dx"]), "单币键")})'; rx = rate(c['cy'], c['日期']); F['wy'] = f'=IF({c["ym"]}=0,0,IF({c["cy"]}=0,{n("金额")},IF({c["原币"]}<>"",{n("原币")},IF({rx}<=0,0,ROUND({n("金额")}/MAX(0.000001,{rx}),2)))))'; has = lambda k: f'OR({c["jm"]}={k},{c["dm"]}={k})'
        F['ym'] = c.ym(f'{c["jm"]}=0', f'{c["dm"]}=0', has(XFER))
        return c.day() + [(f'OR({c["借方"]}="",{c["贷方"]}="")', '"※借方、贷方科目都要选，不选不进报表"'), (f'OR({c["jm"]}=0,{c["dm"]}=0,{has(XFER)})', '"※科目不在下拉名单里，不进报表"'), (f'{c["jm"]}={c["dm"]}', '"△借方、贷方是同一个科目"'), (f'{n("金额")}=0', '"※没填金额"'), (f'AND(OR({",".join(has(x["k"]) for x in SIDES.values())}),{c["dx"]}=0)', '"※科目是应收、应付、借款，要选登记过的单位"'), (NEEDOB(c['j0'], c['ox']), '"※采矿、选矿成本要选矿山（先算管理费用）"'), (NEEDOB(c['d0'], c['ox']), '"※采矿、选矿成本要选矿山（先算管理费用）"'), (f'AND({c["cy"]}>0,{c["wy"]}=0)', '"※单位是外币，没有汇率：填原币多少"'), (f'AND({c["原币"]}<>"",{c["cy"]}=0)', '"△单位不是外币，原币不用填"')] + c.obj()
    if sh in (XP, JP):
        return f_fp(c, F, sh)


def f_stock(c, F):
    n, on, up = c.n, c.on, c.up; tp, N_, EX = c['tp'], JTN, EXTRA
    F['最晚'] = f'=MAX(IF(ISNUMBER({c["日期"]}),{c["日期"]},0),{c.above("最晚")})'
    F['tp'] = '=' + chain([(f'{c["类型"]}="{t}"', str(JTN[t])) for t in JTS], '0'); F['hx'] = '=' + mt(c['货品'], jc('货品')); F['计量'] = f'=IF({c["hx"]}=0,"",{at(m1(c["hx"]), "货单")}&"")'; F['d2'] = f'=IF({n("附加")}=0,0,IF({c["附单位"]}="",{c["dx"]},{mt(c["附单位"], jc("单位"))}))' if EX else 0
    F['w1'] = f'=IF({tp}=10,0,{mt(c["仓库"], jc("仓库"))})' if N_WH else f'=IF(OR({tp}=0,{tp}=10),0,1)'; F['w2'] = f'=IF({tp}<>6,0,{mt(c["调到"], jc("仓库"))})' if c.has('调到') else 0; d, s = c['日期'], pm('启用')
    bad = [f'{tp}=0', f'{c["hx"]}=0', f'AND({tp}<>10,{c["w1"]}=0)'] + ([f'AND({tp}=6,OR({c["w2"]}=0,{c["w2"]}={c["w1"]}))'] if c.has('调到') else [])
    F['cy'] = f'=IF(AND(OR({tp}=2,{tp}=3,{tp}=10),{c["dx"]}>0),{at(m1(c["dx"]), "单币键")},0)'; F['rt'] = f'=IF({c["ym"]}=0,0,IF({c["cy"]}=0,1,IF({c["汇率"]}<>"",{n("汇率")},{rate(c["cy"], c["日期"])})))'; F['币'] = c.ccy_text()
    F['yj'] = f'=IF(OR({tp}=1,{tp}=2,{tp}=3,{tp}=10),IF({tp}=3,-1,1)*ROUND(IF({c["实额"]}<>"",{n("实额")},{n("数量")}*{n("单价")}),2),0)'; no_ = f'OR({tp}=1,{tp}=4,{tp}=5,{tp}=7,{tp}=8)'
    c2 = f'IF({c["d2"]}=0,0,{at(m1(c["d2"]), "单币键")})'; F['fc'] = f'={c2}'; F['fz'] = f'=IF(OR({c["ym"]}=0,{n("附加")}=0,{no_}),0,ROUND({n("附加")}*IF({c["fc"]}=0,1,IF({c["fc"]}={c["cy"]},{c["rt"]},{rate(c["fc"], c["日期"])})),2))'
    k_ = f'IF({c["hx"]}=0,{C_ADM},{at(m1(c["hx"]), "货归键")})'; F['c0'] = f'=IF({c["环节"]}="",{k_},IF({hj_code(c["环节"])}=0,{C_ADM},{hj_code(c["环节"])}))'; F['cg'] = f'=IF({NEEDOB(c["c0"], c["ox"])},{C_ADM},{c["c0"]})'
    F['ym'] = f'=IF(OR({",".join(bad)}),0,IF({tp}=1,{OPEN},IF(NOT(ISNUMBER({d})),0,IF(OR({d}<{s},{d}>55153),0,{ym_(d)}))))'
    F['金额'] = on(f'ROUND({c["yj"]}*{c["rt"]},2)', '0')
    F['g'] = f'=IF(OR({c["ym"]}=0,{tp}=10),0,{SK(c["w1"], c["hx"])})'; F['g2'] = f'=IF(OR({c["ym"]}=0,{tp}<>6),0,{SK(c["w2"], c["hx"])})'; F['dq'] = f'=IF({c["g"]}=0,0,CHOOSE({tp},1,1,-1,-1,1,-1,0,-1,1,0)*{n("数量")})'
    F['am'] = f'=IF({c["g"]}=0,0,IF({tp}=7,ROUND({n("实额")},2),{n("金额")})' + (f'+{c["fz"]}' if EX else '') + ')'
    F['k0'] = f'=IF({c["g"]}=0,"",(IF({tp}=1,{s}-1,INT({d}))-40000)*10^8+CHOOSE({tp},0,1,1,2,2,2,2,2,3,2)*10^7+(ROW()-3)*10)'; F['k1'] = f'=IF({c["g2"]}=0,"",{c["k0"]}+1)'
    # 给库存计算表排日期用：照月份分组的名单（ByGroup）；调拨一行有两笔（调出、调进），笔＝从这一行往下同月的一共几笔
    L = ByGroup(lambda k: span(JH, k), '月头', '月尾', N_MON, 3, JH); dd = f'INT({c["k0"]}/10^8)+40000'; m, nx, ls = c.v('月'), c.v('下同'), c.v('列')
    F['格'] = f'={c.above("格")}+1'; F['月'] = f'=IF({c["k0"]}="",0,MAX(1,MIN({N_MON},(YEAR({dd})-YEAR({s}))*12+MONTH({dd})-MONTH({s})+2)))'; F['下同'] = L.follow('月', m); F['剩'] = L.left('剩', m, nx); F['笔'] = L.left('笔', m, nx, f'COUNT({c["k0"]}:{c["k1"]})')
    F['列'] = L.line('下同', c.above('列'), c.v('格')); F['列键'], F['列键2'] = (f'=IF({ls}=0,"",INDEX({span(JH, k)},{ls}))' for k in ('k0', 'k1'))
    F['ph'] = f'=IF({c["ym"]}=0,0,IF(AND(OR({tp}=1,{tp}=2,{tp}=10),{n("数量")}>0,{n("金额")}>0),{c["hx"]},0))'; F['uj'] = f'=IF({c["ph"]}=0,0,({n("金额")}{"+" + c["fz"] if EX else ""})/{n("数量")})'; F['wo'] = f'=IF(OR({tp}=8,{tp}=9),IF({c["单号"]}="",0,MATCH({c["单号"]},{up("单号")},0)),0)' if WIPS else 0
    if WIPS:                                                        # 同一张加工单：下一行在第几行；从这一行往下最大的「一共做几件」、一共入库几件（第一行就是整张加工单的）
        w, nx = c.v('wo'), c.v('同单'); nxt = lambda k: f'IF({nx}=0,0,INDEX({span(JH, k)},{nx}))'; F['同单'] = next_same(span(JH, 'wo'), w, 3); F['整大'] = f'=IF({w}=0,0,MAX({n("整单")},{nxt("整大")}))'; F['入总'] = f'=IF({w}=0,0,IF({tp}=9,{c["dq"]},0)+{nxt("入总")})'
    x = f'IFERROR(LOOKUP({c.v("k0")},{ku("kk")},{ku("号")}),0)'; F['gp'] = f'=IF({c["g"]}=0,0,IF({x}=0,0,IF(INDEX({ku("kk")},MAX(1,{x}))={c["k0"]},{x},0)))'; I = lambda k, p=0: f'INDEX({ku(k)},{c["gp"]}{"+1" if p else ""})'; got = lambda f, z='0': f'=IF({c["gp"]}=0,{z},{f})'
    wc = f'+{I("wc")}' if OUTS else ''; w2 = f'+{I("wc", 1)}' if OUTS else ''            # 尾差：业务表一行一行四舍五入，跟这里一次算的差几分钱，补在下一笔
    F['cx'] = got(f'ROUND(IF(OR({tp}=4,{tp}=5,{tp}=8),{I("uc")},IF({tp}=7,{I("dv")}-{c["am"]},' + (f'IF({tp}=6,{I("dv")}+{I("dv", 1)}{w2},{I("dv")})' if c.has('调到') else I('dv')) + f')){wc},2)'); F['lz'] = got(I('ws')) if WIPS else 0
    F['成本'] = got(f'IF({tp}=6,{I("uc")},{c["cx"]})', '""'); F['结数'], F['结价'], F['结额'] = got(I('q1'), '""'), got(I('pj'), '""'), got(I('v1'), '""'); buy = f'OR({tp}=2,{tp}=3,{tp}=10)'
    Z = [(f'{c["类型"]}=""', '"※没选类型"'), (f'{tp}=0', '"※类型请从下拉里选"')] + [(f'AND({tp}<>1,{a})', b) for a, b in c.day()] + [(f'{c["货品"]}=""', '"※没选货品"'), (f'{c["hx"]}=0', '"※货品没登记，请加到【基础资料】"')]
    if N_WH:
        Z += [(f'AND({tp}<>10,{c["w1"]}=0)', '"※没选仓库，或仓库没登记"')]
    if c.has('调到'):
        Z += [(f'AND({tp}=6,{c["w2"]}=0)', '"※没选调到哪个仓库"'), (f'AND({tp}=6,{c["w2"]}={c["w1"]})', '"※调出、调入是同一个仓库"')]
    Z += [(f'AND({tp}<>7,{n("数量")}=0)', '"※没填数量"'), (f'AND({tp}<>5,{tp}<>7,{tp}<>4,{n("数量")}<0)', '"※数量要填正数（退货选「采购退货」）"'), (f'AND({tp}=7,{n("实额")}=0)', '"※成本调整：在「实际金额」填加多少（减就填负数）"'), (f'AND({buy},{c["dx"]}=0)', '"※采购要选登记过的供应商"')] + c.party(t='供应商')
    if EX:
        Z += [(f'AND({n("附加")}<>0,{c["d2"]}=0)', '"※运费、加工费没写付给谁（要登记过）"'), (f'AND({n("附加")}<>0,OR({tp}=1,{tp}=4,{tp}=5,{tp}=7,{tp}=8))', '"※这个类型不能填运费、加工费，不会算"')]
    if WIPS:
        Z += [(f'AND(OR({tp}=8,{tp}=9),{c["单号"]}="")', '"※加工领料、入库都要填加工单号"')]
    if '直接用掉' in JTS and OBJ:
        Z += [(f'AND({tp}=10,{c["ox"]}=0)', f'"△没选{OBJ}，算公共的"')]
    Z += c.obj() + [(f'AND({tp}=4,{c["cg"]}<>{c["c0"]})', '"※采矿、选矿领用的要选矿山（先算管理费用）"'), (f'{c["ym"]}=0', '""'), (f'AND({c["fz"]}=0,{n("附加")}<>0,NOT({no_}))', '"※运费那一家的币种没有汇率，折出来是 0"')] + c.norate() + [(f'AND(OR({tp}=1,{tp}=2,{tp}=10),{n("金额")}=0)', '"△金额是 0，单价填了吗"'), (f'AND(OR({tp}=4,{tp}=5,{tp}=6,{tp}=8,{tp}=9),OR({c["单价"]}<>"",{c["实额"]}<>""))', '"△这个类型不用填单价、金额（成本自动算）"'), (f'IF({c["gp"]}=0,FALSE,{n("结数")}<0)', '"△库存不够：结存变成负数，进货漏录或日期晚了"'),
                    (f'AND(OR({tp}=2,{tp}=9,{tp}=1),ABS({n("cx")})>0.005)', '"△前面先用后进，差价 "&TEXT(' + c['cx'] + ',"#,##0.00")&" 补进成本"'), (f'IF({tp}=1,FALSE,{d}<{c["最晚"]}-31)', '"△日期比上面的早一个月以上，对一下（成本会按日期重算）"')]
    return Z


# ---------- 发票登记：贴进来的每一批带一行表头，在表头那一行找出各栏在第几栏，下面每一行照着取
def num_(x):
    """贴进来的数：数字、带逗号的文字、¥ 都认"""
    return f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE({x},",",""),"¥","")),0))'


def f_fp(c, F, sh):
    up, n = c.up, c.n; R = f'{c["p1"]}:{c[f"p{N_FP}"]}'; hr = c['hr']; keys = [(k, a or FP_HEAD[sh]) for k, a in FP_KEYS]; ix = {k: j for j, (k, _) in enumerate(keys, 1)}
    def find(al_):
        f = '0'
        for a in reversed(al_):
            f = f'IFERROR(MATCH("{a}",{R},0),{f})'
        return f
    F['k1'] = f'=IF({c["有"]}=0,0,{find(keys[0][1])})'
    for j in range(2, 11):
        F[f'k{j}'] = f'=IF({c["k1"]}=0,0,{find(keys[j - 1][1])})'
    F['ih'] = f'=IF({c["k1"]}=0,0,IF(AND({c["k5"]}>0,OR({c["k6"]}>0,{c["k8"]}>0)),ROWS({up("k1")}),0))'; F['hr'] = f'=IF({c["有"]}=0,0,IF({c["ih"]}>0,0,MAX({up("ih")})))'
    col = lambda k: f'N(INDEX({up(f"k{ix[k]}")},MAX(1,{hr})))'; raw = lambda k: f'INDEX({R},MAX(1,{col(k)}))'; val = lambda k: f'IF({col(k)}>0,{num_(raw(k))},0)'; txt = lambda k: f'IF({col(k)}>0,TRIM({raw(k)}&""),"")'
    F['fk'] = f'=IF({hr}=0,0,IF({col("明")}>0,2,1))'; q = f'IF({txt("数")}<>"",{txt("数")},IF({txt("号")}<>"",{txt("代")}&"-"&{txt("号")},""))'; F['no'] = f'=IF({hr}=0,"",IF({q}="","",{c["fk"]}&"#"&{q}))'; no = c['no']
    x = raw('日'); F['dt'] = f'=IF({hr}=0,"",IF(ISNUMBER({x}),INT({x}),TRIM({x}&"")))'; d = c['dt']; F['日期'] = f'=IF({d}="","",IF(ISNUMBER({d}),{d},IFERROR(DATEVALUE(SUBSTITUTE(LEFT({d},FIND(" ",{d}&" ")-1),"/","-")),"")))'
    F['对方'] = f'=IF({hr}=0,"",{txt("方")})'; F['dx'] = f'=IF({hr}=0,0,IF({c["对方"]}="",0,IFERROR(MATCH({c["对方"]},{jc("单位")},0),IFERROR(MATCH({c["对方"]},{jc("单票")},0),0))))'
    same = f'MATCH({no},{up("no")},0)'; void = f'ISNUMBER(FIND("作废",{txt("态")}))'
    F['zf'] = f'=IF({no}="","",IF({void},{no},""))'; F['hs'] = f'=IF({no}="",0,IF(ISNUMBER(MATCH({no},{span(sh, "zf")},0)),-1,IF({c["fk"]}=1,IF({same}=ROWS({up("no")}),1,-2),IF(ISNUMBER(MATCH("1"&MID({no},2,60),{span(sh, "no")},0)),-3,IF(INDEX({up("hr")},{same})={hr},1,-2)))))'
    F['计'] = f'=IF({hr}=0,"",ROUND(IF({col("计")}>0,{val("计")},{val("额")}+{val("税")}),2))'; F['税'] = f'=IF({hr}=0,"",ROUND({val("税")},2))'; F['额'] = f'=IF({hr}=0,"",ROUND(IF({col("额")}>0,{val("额")},{n("计")}-{val("税")}),2))'
    dd = c['日期']; F['ym'] = f'=IF({c["hs"]}<=0,0,IF(NOT(ISNUMBER({dd})),0,IF(OR({dd}<{pm("启用")},{dd}>55153),0,{ym_(dd)})))'
    seen = ''.join(f'&IF({c[f"k{ix[k]}"]}>0,"、{t}","")' for k, t in (('方', '对方'), ('额', '金额'), ('税', '税额'), ('计', '价税合计'), ('态', '状态')))
    return [(f'{c["ih"]}>0', f'IF({c["k10"]}>0,"表头（明细格式），认得：日期","表头，认得：日期"){seen}'), (f'{hr}=0', '"※上面没有认得的表头：要连表头一起贴"'), (f'IF({col("数")}=0,FALSE,IF(ISNUMBER({raw("数")}),{raw("数")}>10^15,FALSE))', '"※20 位的发票号变成数字了：重新导出，或把那一栏先设成文字再贴"'), (f'{no}=""', f'IF({d}="","没有发票号码，不算","※没有发票号码，不算")'), (f'{c["hs"]}=-1', '"作废的，不算"'), (f'{c["hs"]}=-2', '"上面贴过了，不重复算"'), (f'{c["hs"]}=-3', '"有基础信息了，明细不算"'),
            (f'NOT(ISNUMBER({dd}))', '"※开票日期认不出来，不算"'), (f'{c["ym"]}=0', '"△启用日期以前开的，不算"'), (f'{c["dx"]}=0', '"△单位没登记：加到【基础资料】，或在「发票上的名称」写上"'), (f'{n("计")}<0', '"红字发票"')]


def build_entry(wb, biz, laid=None):
    global BIZ
    BIZ = biz; laid = {**LAID, **(laid or {})}; ck = std_checks(); ck.update(biz.checks() if hook(biz, 'checks') else {})
    g = Guide(wb, f'{TITLE_}财务模板 · 录入本使用说明', f'两本放在同一个文件夹，文件名不要改。这一本只管录；报表都在【{REPORT_FILE[:-5]}】。'); guide_all(g, biz)
    base(wb, ck, '基础资料 · 公司、账户、往来单位、员工等都在这里维护', '淡黄色要填，灰色是公式。名称不能重复；中间可以留空行，不要在这张表插行、删行。名称改了，已经录过的行也要一起改。带「示例」的改成你们自己的。')
    opening(wb, '黄色要填，灰色自动。账户的期初在【基础资料】填；设备在【固定资产】填' + (f'；存货在【{JH}】填（类型选「期初库存」）' if STOCK else '') + '。没有旧账的可以全部空着。')
    def f_row(sh, r):
        c = Row(sh, r); F = {'有': c.have(), '累': f'={c.above("累")}+{c["有"]}', '序': c.on(c['累'])}; std = sh in (FY, ZJ, JH, GZ, GD, FL, XP, JP)
        Z = f_std(sh, c, F) if std else biz.rows(sh, c, F)
        if std and hook(biz, 'patch'):
            Z = biz.patch(sh, c, F, Z) or Z
        for i, o in enumerate(OUTS):
            o[0] == sh and sort_out(c, F, i, *o[1:])
        for i, (s, am, _, dy) in enumerate(CASHIN):                 # 这张表收付的钱：照账户、日期排好，给资金流水算余额
            s == sh and in_order(c, F, f'钱{i}', f'OR({c["ym"]}=0,{c["zx"]}=0)', f'({c["zx"]}*10^5+INT(N({c[dy]}))-40000)*10^5', 排额=pick_(c, am))
        F['核对'] = '=' + chain([(f'{c["有"]}=0', '""')] + Z); return F
    for sh in LEDGERS:
        ledger(wb, sh, laid[sh], f_row)
    for sh in (XP, JP) if INV else ():                              # 第一行先写好表头，手填也照这个
        for i, t in enumerate(['开票日期', '数电发票号码', FP_HEAD[sh][0], '金额', '税额', '价税合计', '发票状态'], 1):
            wb[sh][f'{C[sh][f"p{i}"]}{T0}'].value = t
    STOCK and stock_grid(wb); links(wb); hook(biz, 'entry_extra') and biz.entry_extra(wb)
    return wb


class Guide:
    def __init__(self, wb, title, note):
        self.ws = sheet(wb, SM, title, note, [17, 24, 74, 13, 13, 13, 13], '1F3864', home=False); self.r = 3; self.ws.row_dimensions[3].height = 6; self.k = 0

    def sec(self, t):
        """新的一段（自动编 一、二、三）"""
        self.r += 1; self.k += 1; ws = self.ws
        for c in range(1, 8):
            ws.cell(self.r, c).fill = BLUE
        put(ws, f'A{self.r}', f'{cn(self.k)}、{t}', bold=True, size=11, color='FFFFFF', bg=BLUE, box=False); ws.row_dimensions[self.r].height = 22; self.r += 1

    def row(self, a, b, c):
        ws, r = self.ws, self.r
        put(ws, f'A{r}', a, bold=True, wrap=True); put(ws, f'B{r}', b, wrap=True); put(ws, f'C{r}', c, wrap=True)
        for x in 'DEFG':
            ws[f'{x}{r}'].border = BOX
        ws.merge_cells(f'C{r}:G{r}'); ws.row_dimensions[r].height = 17 * max(1, -(-len(c) * 2 // 112), -(-len(b) * 2 // 23), -(-len(a) * 2 // 16)) + 5; self.r += 1

    def caps(self, notes):
        ws = self.ws
        for i, t in enumerate(['录入界面', '说明', '', '铺了公式', '已经用到', '报表取数上限', '还能录'], 1):
            head(ws, (self.r, i), t)
        ws.merge_cells(f'B{self.r}:C{self.r}'); self.r += 1
        for i, sh in enumerate(LEDGERS):
            k, r = 5 + i, self.r
            put(ws, f'A{r}', sh, bold=True); put(ws, f'B{r}', notes.get(sh, '铺的公式约两个月，上限一年以上')); put(ws, f'C{r}', None); ws.merge_cells(f'B{r}:C{r}')
            for a, f in (('D', f'={LK}!$F${k}'), ('E', f'={LK}!$B${k}'), ('F', f'={LK}!$H${k}'), ('G', f'={LK}!$H${k}-{LK}!$B${k}')):
                put(ws, f'{a}{r}', f, '#,##0;[Red]-#,##0;0', 'right')
            ws.conditional_formatting.add(f'G{r}', FormulaRule(formula=[f'G{r}<{max(30, CAP[sh] // 10)}'], font=Font(color='FFC00000', bold=True), fill=PatternFill(bgColor='FFFFD7D7'))); self.r += 1


def guide_all(g, biz):
    """使用说明：共用的几段＋行业自己的（biz.guide(g)，插在「第一次用」后面；biz.CAPS＝{表名: 说明}）"""
    s, w = g.sec, g.row; o = OBJ or ''; names = '、'.join(x['name_'] for x in SECTIONS if x['id'] != '科目')
    hook(biz, 'guide_top') and biz.guide_top(g)
    s('第一次用（只做一次）')
    w('1 基础资料', names, f'先填公司名称、启用日期，再往右边一块一块填。带「示例」的改成你们自己的。最右边的会计科目，编码和名称可以改成你们用的，行的次序不要动。')
    w('2 固定资产', '启用前就有的设备、井巷、采矿权', '填原值和「启用前已提」折旧，自动进期初。按年限的填月数；井巷、采矿权可以选「按产量」。')
    STOCK and w('3 进货领用', '启用时的库存', '类型选「期初库存」，一种货品一行，填数量和金额，日期可以空着。')
    w(('4' if STOCK else '3') + ' 期初数据', '其他期初', '客户欠我们的、我们欠别人的、借款、实收资本。未分配利润自动倒算，跟旧账核对一下。没有旧账的可以空着。')
    hook(biz, 'guide') and biz.guide(g)
    s('费用、资金、工资、设备')
    w(FY, '费用', '选费用项目、金额，电、油有度数、升数的填数量。付了的选付款账户；没付的账户空着、选欠谁，以后在【资金流水】付款。' + (f'跟哪个{o}有关就选{o}，空着算公共的。' if OBJ else ''))
    w(ZJ, '其他收钱付钱', '收客户的钱、付欠款、发工资、日常开支、借款。账户之间转钱只录一行：账户选转出的，填支出，再选转到哪个账户。' + '填的都是这个账户的币种，汇率自动带。换汇也是一行内部转账，再填「转进去多少」。用别的币还欠款，填「抵了多少」；不填就照当天汇率折。')
    if STOCK:
        T = dict(期初库存='启用时就有的', 采购入库='自动欠供应商', 采购退货='数量填正数，自动减掉欠供应商的', 领用='成本自动算' + (f'，选{o}就算到那个{o}' if OBJ else ''), 盘点='少了填负数、多了填正数', 调拨='从左边的仓库调到右边的仓库，成本跟着走', 成本调整='只改金额不改数量，填在「实际金额」', 加工领料='材料发给加工厂，填加工单号', 加工入库='做好的成品收回来，填同一个加工单号；成本＝用掉的材料＋加工费，按件数分', 直接用掉='买来直接用掉，不进库存' + (f'，选{o}' if OBJ else ''))
        w(JH, '、'.join(JTS), '；'.join(f'「{t}」{T[t]}' for t in JTS) + '。成本按移动加权平均，同一天先算进货再算领用。补录旧日期的，后面的成本会自动重新算。')
    w(GZ, '一人一个月一行', '填月份、姓名就行。' + (f'{WAGE["auto"].replace(chr(10), "")}自动算好。' if WAGE['auto'] else '')); w(GD, '以后新买的', '要选供应商，自动挂应付；付钱时在【资金流水】选「买设备付款」。在建工程完工的，来源选「在建工程转入」。')
    w(FL, '自己要补的凭证', '前面几张表录不到的才用，选借方、贷方科目。损益结转不要自己录，会重复。')
    if INV:
        s('发票'); w('销项发票、进项发票', '开票系统导出，贴进来', '照第一行的表头（开票日期、发票号码、对方、金额、税额、价税合计、状态）排好，连表头一起贴在 H 列空白的地方；下个月接着往下贴。重复的只算一次，作废的不算，红字的自动减掉。')
        w('', '对方名称', '发票上的名称要跟【基础资料】的单位名称一样；不一样的，在单位那一块「发票上的名称」写上。应开没开、应收没收看报表本【发票跟进】。')
    s('记账凭证、科目余额表'); w('不用另外录', '报表本自动出', '前面几张表录完，报表本【记账凭证】【科目余额表】就有了，每个月底自动结转损益，12 月自动结转本年利润。')
    s('行数、上限'); g.caps({GD: '不分月，够用就好', GZ: '约两个月，上限一年以上', **getattr(biz, 'CAPS', {})})
    s('颜色和符号'); w('淡黄色', '要填', '灰色是公式，不要在里面打字。'); w('※ 红字', '错了，要改', '日期不对、名称没登记……不改，这一行可能不进报表。'); w('△ 黄字', '提醒', '看一下，没问题就不用管。')
    s('怎么扩展、插行、删行')
    w('公式快用完', '复制最后一行', '选最后一整行（空白的那行），复制，往下选几百行，粘贴。公式、格式、下拉、隐藏的辅助栏都会带下去。最后留一行空白，下次再复制。')
    w('中间插行', '插入复制的单元格', '复制旁边一整行 → 右键「插入复制的单元格」→ 改内容。只插空白行会没有公式，第 3 行会提醒。')
    w('删行', '整行删', '右键整行删除就行，余额、序号、库存自动接上。')
    w('※ 插行、删行之前', '先关掉报表本', '两本同时开着的时候插行、删行，Excel 会把报表本的取数位置一起挪走，数就错位。首页「取数对不对得上」会变红；碰到了就关掉报表本不要存，再重新打开。')
    w('快到上限', '在报表本扩', '报表本首页会提醒。右键任意表名 → 取消隐藏「取_…」（提示里会写哪一张）→ 选最后一整行复制，往下粘贴几千行 → 再隐藏。然后把这一本隐藏的「_联动」H 栏的上限改成新的行数。' + (f'【{JH}】超过 {N_KU} 笔的，这一本隐藏的「{KU}」也一样往下复制。' if STOCK else ''))
    w('换年度', '不用重新建', '接着往下录。报表本首页选年份、月份就能看任何一个月。好几年放在同一本里就好，不用每年换新的。快到报表取数上限时首页会提醒，照提示扩展就能继续录。')
    s('注意')
    w('文件名和位置', '不要改', '两本要在同一个文件夹。整个文件夹可以搬到别的电脑、U 盘。改了文件名：在报表本点「数据 → 编辑链接 → 更改源」重新选。')
    w('不要做', '', '不要在表头上面插行、不要插删整列、不要改工作表名称。要排序，只排黄色的栏。')
    w('金额', '一律含税', '收入、成本、费用都按实际收付的含税金额，不拆税。增值税实际缴的时候录资金流水。'); hook(biz, 'guide_end') and biz.guide_end(g)
