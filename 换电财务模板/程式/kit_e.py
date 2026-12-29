"""录入本共用的画法（各套模板同一份）：基础资料、流水表、期初、_联动、使用说明。栏位在 lay.LED，公式在 entry.f_row。
公式的范围都从表头那行（第 4 行）开始，在第一行上面插行也不会漏；余额、重复检查用「从表头到这一行」，插行、删行、复制都接得上。"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from lay import *
from sty import *

BG = {'B': BLUE, 'P': PURPLE, 'G': GREEN}


def span(sh, k, top=4):
    c = C[sh].get(k, k)
    return f'{sh}!${c}${top}:${c}${EDGE}'


def jc(k):
    return f'{JC}!${B[k]}${T0}:${B[k]}${T0 + BN[k] - 1}'


pm = lambda k: f'{JC}!$C${P_[k][0]}'
mt = lambda x, rng: f'IF({x}="",0,IFERROR(MATCH({x},{rng},0),0))'
at = lambda i, k: f'INDEX({jc(k)},{i})'
Q1 = QC + '!'


class Row:
    """一行里各栏的写法：r['日期'] → $B7；r.up('日期') → $B$4:$B7；r.n('数量') → N($G7)"""
    def __init__(self, sh, r):
        self.sh, self.r = sh, r

    def __getitem__(self, k):
        return f'${C[self.sh][k]}{self.r}'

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

    def on(self, f, z='""'):
        return f'=IF({self["有"]}=0,{z},{f})'

    def day(self):
        return [(f'{self["日期"]}=""', '"※没填日期"'), (f'NOT(ISNUMBER({self["日期"]}))', '"※日期是文字，请按 2027-1-5 这样填"')]

    def start(self, k='日期'):
        return [(f'{self[k]}<{pm("启用")}', '"※早于启用日期，不会算进报表"'), (f'{self[k]}>55153', '"※日期的年份不对"')]

    def comp(self):
        return [(f'{self["公司"]}=""', '"※没选公司"'), (f'{self["co"]}=0', '"※公司名称不在【基础资料】里"')]


def left_note(sh, what=''):
    k = 5 + LEDGERS.index(sh)
    return (f'="已用 "&{LK}!$C${k}&" 行，带公式的还剩 "&MAX(0,{LK}!$F${k}-{LK}!$B${k})&" 行。"&IF({LK}!$G${k}>0,"※有 "&{LK}!$G${k}&" 行没有公式：把上面一整行复制下来再填。",'
            f'IF({LK}!$F${k}-{LK}!$B${k}<=20,"△快用完了：选最后一整行（空白的）复制，往下多选几百行粘贴。",IF({LK}!$D${k}>0,"※有 "&{LK}!$D${k}&" 行要改，看「核对」栏。","{what}")))')


SRC = {'录_科目': '录_科目'}


def _dv(ws, rng, src):
    if isinstance(src, (list, tuple)):
        dv(ws, rng, '"' + ','.join(src) + '"', True)
    elif src == '科目':
        dv(ws, rng, f'{LK}!$K$5:$K${4 + len(KM)}', True)
    else:
        dv(ws, rng, src.lstrip('~'), src[0] != '~')


def ledger(wb, sh, laid, f_row):
    spec = LED[sh]; t, note, frz = TITLE[sh]
    vis = [x for x in spec if x[3] in 'ia']
    ws = sheet(wb, sh, t, note, [x[2] for x in vis], '1F4E79', note_h=34)
    ws['A2'].alignment = al('left', True); ws.merge_cells(f'A2:{C[sh]["核对"]}2')
    for i, x in enumerate(spec, 1):
        if x[3] == 'h':
            head(ws, (4, i), x[1]); hide(ws, CL(i))
        elif x[3] != '-':
            head(ws, (4, i), x[1], GREEN if x[3] == 'a' and x[0] not in ('序', '核对') else BLUE)
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 24, 17 * max(x[1].count('\n') + 1 for x in vis) + 10
    put(ws, 'A3', left_note(sh), size=9, color='8B5E00', box=False)
    st = Stamp(ws)
    for r in range(T0, T0 + laid):
        F = f_row(sh, r)
        for i, x in enumerate(spec, 1):
            if x[3] == '-':
                continue
            f = x[4] if len(x) > 4 else None; h = x[5] if len(x) > 5 else ('right' if f in (M_, Q_F) or (f and f.startswith('#')) else 'center')
            v = F.get(x[0])
            assert (x[3] == 'i') == (v is None), (sh, x[0])
            st(r, i, v, i, fmt=f, h=h, bg=IN if x[3] == 'i' else AUTO, color=None if x[3] == 'i' or x[0] in ('核对', '应收', '收入', '应发', '实发', '余额', '金额', '到账') else '7F7F7F')
    for x in vis:
        if len(x) > 6:
            _dv(ws, f'{C[sh][x[0]]}{T0}:{C[sh][x[0]]}{EDGE}', x[6])
    k = C[sh]['核对']; marks(ws, f'{k}{T0}:{k}{EDGE}'); marks(ws, 'A3'); ws.freeze_panes = frz; ws.print_title_rows = '4:4'
    return ws


BAD = lambda x: f'ISNUMBER(FIND("*",{x}))+ISNUMBER(FIND("?",{x}))+ISNUMBER(FIND("~",{x}))>0'


def base(wb, checks, title, note, extra=None):
    """checks：{核对键: [(条件, 文字)]}，x('键')＝这一行那一栏"""
    n = max(s['z'] for s in SECTIONS); W = [2.5] * n
    for s in SECTIONS:
        for i, x in enumerate(s['cols']):
            W[s['a'] - 1 + i] = x[2]
    ws = sheet(wb, JC, title, note, W, '7030A0', home=False); st = Stamp(ws)
    for s in SECTIONS:
        bg = BG[s['c']]
        for i in range(s['a'], s['z'] + 1):
            head(ws, (3, i), None, bg)
        ws.merge_cells(start_row=3, end_row=3, start_column=s['a'], end_column=s['z']); head(ws, (3, s['a']), s['t'], bg, 11)
        for i, x in enumerate(s['cols']):
            c = s['a'] + i; head(ws, (4, c), x[1], bg); k, kind = x[0], x[3]; fmt = x[4] if len(x) > 4 else None; h = x[5] if len(x) > 5 else 'center'; d = 0
            pos = sum(1 for y in s['cols'][:i] if y[3] == 'i')
            for j in range(s['n']):
                r = T0 + j; v = None; lock = kind != 'i'
                if kind == 'n':
                    v = j + 1
                elif kind == 'a':
                    q = lambda y, r=r: f'${B[y]}{r}'
                    first = next(y[0] for y in s['cols'] if y[3] == 'i'); nm = s.get('name', first)
                    if callable(checks.get(k)):
                        v = '=' + checks[k](q)
                    elif k.endswith('核'):
                        nm = checks[k][0]; v = '=' + chain([(f'{q(nm)}=""', checks[k][1])] + [(f'COUNTIF({jc(nm).split("!")[1]},{q(nm)})>1', '"※名称重复了"'), (BAD(q(nm)), '"※名称里不要用 * ? ~"')] + [(a(q) if callable(a) else a, b) for a, b in checks[k][2]])
                elif s.get('data') and j < len(s['data']) and pos < len(s['data'][j]):
                    v = s['data'][j][pos]
                lk_ = s.get('lock', 0) > j and kind == 'i'
                if lk_:
                    v = s['lockf'](k, r)
                st(r, c, v, (k, lock or lk_), fmt=fmt, h=h, bg=AUTO if lock or lk_ else IN, color='7F7F7F' if kind == 'n' or lk_ else None)
            if len(x) > 6:
                _dv(ws, f'{CL(c)}{T0}:{CL(c)}{T0 + s["n"] - 1}', x[6])
            if k.endswith('核'):
                marks(ws, f'{CL(c)}{T0}:{CL(c)}{T0 + s["n"] - 1}')
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 24, 48
    z0 = SECTIONS[0]['z']
    for c in range(1, z0 + 1):
        head(ws, (P0, c), None, BLUE)
    ws.merge_cells(f'A{P0}:{CL(z0)}{P0}'); head(ws, f'A{P0}', '参数', BLUE, 11)
    for k, (r, t, v, f, d) in P_.items():
        put(ws, f'A{r}', t, bold=True, bg=AUTO); ws.merge_cells(f'A{r}:B{r}'); ws[f'B{r}'].border = BOX; put(ws, f'C{r}', v, f, 'center', True, IN, 'C00000'); put(ws, f'D{r}', d, size=9, color='8B5E00', box=False)
        if k in P_LIST:
            _dv(ws, f'C{r}', P_LIST[k])
    r = max(x[0] for x in P_.values()) + 2
    for t in P_NOTES:
        put(ws, f'A{r}', t, size=9, color='8B5E00', wrap=True, box=False); ws.merge_cells(f'A{r}:{CL(z0)}{r + 1}'); r += 2                      # 合并两行，不动行高（右边几块共用这些行）
    ws.freeze_panes = 'A5'
    nm = lambda n, ref: wb.defined_names.__setitem__(n, DefinedName(n, attr_text=ref))
    for n, k in LISTS.items():
        rg = f'{JC}!${B[k]}${T0}:${B[k]}${T0 + BN[k] - 1}'
        nm(n, f'{JC}!${B[k]}${T0}:INDEX({rg},IFERROR(LOOKUP(1,0/({rg}<>""),ROW({rg}))-{T0 - 1},1))')
    nm('录_公司', jc('简称')); nm('录_科目', f'{LK}!$K$5:$K${3 + len(KM)}')
    extra and extra(ws, nm)
    return ws


LISTS = {'录_账户': '账户', '录_类别': '类别', '录_单位': '单位'}


def opening(wb, auto, note, side_note):
    """auto(科目, 第几家) → 公式。往来期初、存货期初两块在右边。"""
    nw = len(QW); W = [22] + [15] * NC + [46, 2.5] + [12, 24] + [14] * nw + [28, 2.5] + [12, 20, 12, 15, 26]
    ws = sheet(wb, QC, '期初数据 · 启用日期那天开始时的数，只填一次', note, W, '7030A0'); st = Stamp(ws)
    c1 = NC + 2; w = c1 + 2; o = w + nw + 4
    blocks = [(1, c1, '一、科目期初'), (w, w + nw + 2, f'二、往来期初（{N_WQ} 行）：{side_note}'), (o, o + 4, f'三、存货期初（{N_HQ} 行）')]
    for a, b, t in blocks:
        for i in range(a, b + 1):
            head(ws, (3, i), None)
        ws.merge_cells(start_row=3, end_row=3, start_column=a, end_column=b); head(ws, (3, a), t, BLUE, 11)
    head(ws, 'A4', '科目'); head(ws, (4, c1), '说明')
    for i in range(NC):
        head(ws, (4, 2 + i), f'={JC}!$B${T0 + i}&""')
    hs = ['公司 ★', '往来单位 ★'] + [t + '期初' for t in QW] + ['核对', None, '公司 ★', '货品 ★', '数量 ★', '金额 ★', '核对']
    for i, t in enumerate(hs):
        t and head(ws, (4, w + i), t)
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 24, 32
    for k, kind, d, code in QKM:
        r = QR[k]; put(ws, f'A{r}', k, bold=kind == 'sum', bg=SUB if kind == 'sum' else AUTO); put(ws, (r, c1), d, size=9, color='8B5E00', box=False)
        for i in range(NC):
            L_ = CL(2 + i); z = lambda x: f'{L_}{QR[x]}'
            ks = [x[0] for x in QKM]; ia, il, ie = ks.index('资产总计'), ks.index('负债合计'), ks.index('实收资本')
            if k == '资产总计':
                f = f'=ROUND(SUM({L_}{T0}:{L_}{QR[k] - 1})-2*{z("减：累计折旧")},2)'
            elif k == '负债合计':
                f = f'=ROUND(SUM({L_}{QR["资产总计"] + 1}:{L_}{QR[k] - 1}),2)'
            elif k == '未分配利润':
                f = f'=ROUND({z("资产总计")}-{z("负债合计")}-{z("实收资本")},2)'
            else:
                f = f'=ROUND({auto(k, i + 1)},2)' if kind == 'auto' else None
            put(ws, f'{L_}{r}', f, '#,##0.00;[Red]-#,##0.00', 'right', kind == 'sum', {'in': IN, 'auto': AUTO, 'sum': SUB}[kind], None if kind != 'auto' else '7F7F7F')
    X = opening_cols()
    for i in range(N_WQ):
        r = T0 + i; x = {k: f'${v}{r}' for k, v in X.items()}
        st(r, CI(X['往公司']), None, 'c', bg=IN, h='center'); st(r, CI(X['往单位']), None, 'l', bg=IN)
        for t in QW:
            st(r, CI(X[t]), None, 'm', bg=IN, h='right', fmt='#,##0.00;[Red]-#,##0.00')
        st(r, CI(X['往序']), '=' + mt(x['往公司'], jc('简称')), 's'); st(r, CI(X['单序']), '=' + mt(x['往单位'], jc('单位')), 's')
        rg = lambda k: f'${X[k]}${T0}:${X[k]}${T0 + N_WQ - 1}'
        st(r, CI(X['往核']), f'=IF(COUNTA({x["往公司"]}:{x[QW[-1]]})=0,"",IF({x["往序"]}=0,"※没选公司，不会算",IF({x["单序"]}=0,"※单位没登记，请加到【基础资料】",IF(COUNTIFS({rg("往序")},{x["往序"]},{rg("单序")},{x["单序"]})>1,"△这个单位有两行",""))))', 'k', bg=AUTO, h='left')
    for i in range(N_HQ):
        r = T0 + i; x = {k: f'${v}{r}' for k, v in X.items()}
        st(r, CI(X['存公司']), None, 'c', bg=IN, h='center'); st(r, CI(X['存货品']), None, 'l', bg=IN); st(r, CI(X['存数']), None, 'q', bg=IN, h='right', fmt=Q_F); st(r, CI(X['存额']), None, 'm', bg=IN, h='right', fmt='#,##0.00;[Red]-#,##0.00')
        st(r, CI(X['存序']), '=' + mt(x['存公司'], jc('简称')), 's'); st(r, CI(X['货序']), f'=IF({x["存序"]}=0,0,{mt(x["存货品"], jc("货品"))})', 's')
        st(r, CI(X['存核']), f'=IF(COUNTA({x["存公司"]}:{x["存额"]})=0,"",IF({x["存序"]}=0,"※没选公司，不会算",IF({x["货序"]}=0,"※货品没登记，不会算",IF(N({x["存数"]})<=0,"※没填数量，金额不会算",""))))', 'k', bg=AUTO, h='left')
    e1, e2 = T0 + N_WQ - 1, T0 + N_HQ - 1; y = X
    dv(ws, f'{y["往公司"]}{T0}:{y["往公司"]}{e1}', '录_公司', True); dv(ws, f'{y["往单位"]}{T0}:{y["往单位"]}{e1}', '录_单位'); dv(ws, f'{y["存公司"]}{T0}:{y["存公司"]}{e2}', '录_公司', True); dv(ws, f'{y["存货品"]}{T0}:{y["存货品"]}{e2}', '录_项目')
    marks(ws, f'{y["往核"]}{T0}:{y["往核"]}{e1}'); marks(ws, f'{y["存核"]}{T0}:{y["存核"]}{e2}'); hide(ws, y['往序'], y['单序'], y['存序'], y['货序']); ws.freeze_panes = 'B5'
    return ws


def opening_cols():
    nw = len(QW); w = NC + 4; o = w + nw + 4; X = {'往公司': CL(w), '往单位': CL(w + 1), '往核': CL(w + nw + 2)}
    X.update({t: CL(w + 2 + i) for i, t in enumerate(QW)}); X.update({k: CL(o + i) for i, k in enumerate(('存公司', '存货品', '存数', '存额', '存核'))})
    X.update({k: CL(o + 6 + i) for i, k in enumerate(('往序', '单序', '存序', '货序'))})
    return X


def oq(k):
    X = opening_cols(); n = N_WQ if k in ('往序', '单序') + tuple(QW) else N_HQ
    return f'{QC}!${X[k]}${T0}:${X[k]}${T0 + n - 1}'


def f_opening(k, i):
    """科目期初里各套一样的那几行"""
    g = lambda c: span(GD, c); old = f'{g("co")},{i},{g("日期")},"<"&{pm("启用")}'
    return {'货币资金': f'SUMIF({jc("账公司")},{JC}!$B${T0 + i - 1},{jc("账期初")})-SUMIFS({jc("账期初")},{jc("账公司")},{JC}!$B${T0 + i - 1},{jc("账型")},"平台")', '平台待结算': f'SUMIFS({jc("账期初")},{jc("账公司")},{JC}!$B${T0 + i - 1},{jc("账型")},"平台")',
            '应付账款': f'SUMIFS({oq("应付")},{oq("往序")},{i},{oq("应付")},">0",{oq("单序")},">0")', '预付账款': f'-SUMIFS({oq("应付")},{oq("往序")},{i},{oq("应付")},"<0",{oq("单序")},">0")',
            '存货': f'SUMIFS({oq("存额")},{oq("存序")},{i},{oq("货序")},">0",{oq("存数")},">0")', '固定资产原价': f'SUMIFS({g("原值")},{old},{g("lx")},{FA})', '减：累计折旧': f'SUMIFS({g("已提")},{old},{g("lx")},{FA})', '长期待摊费用': f'SUMIFS({g("原值")},{old},{g("lx")},{LT})-SUMIFS({g("已提")},{old},{g("lx")},{LT})'}.get(k)


def links(wb, extra=None):
    ws = wb.create_sheet(LK); ws.sheet_state = 'hidden'; ws['A1'].value = '报表本来这里看录入本用到第几行；归到哪里的名单和码也在这里。不要改。'
    for i, t in enumerate(['表', '用到第几行', '有资料的行', '※ 行', '△ 行', '铺了公式的行', '没有公式的行', '报表取数上限'], 1):
        ws.cell(4, i).value = t
    for i, sh in enumerate(LEDGERS):
        r = 5 + i; h, k, c = span(sh, '有'), span(sh, '核对'), span(sh, KEYCOL[sh])
        ws[f'A{r}'].value = sh; ws[f'B{r}'].value = f'=IFERROR(LOOKUP(1,0/(ISNUMBER({h})*({h}<>0)),ROW({h}))-4,0)'; ws[f'C{r}'].value = f'=COUNTIF({h},">0")'
        ws[f'D{r}'].value = f'=COUNTIF({k},"※*")'; ws[f'E{r}'].value = f'=COUNTIF({k},"△*")'; ws[f'F{r}'].value = f'=MAX(0,IFERROR(MATCH(9E+15,{h}),1)-1)'
        ws[f'G{r}'].value = f'=MAX(0,SUMPRODUCT(({c}<>"")*NOT(ISNUMBER({h})))-1)'; ws[f'H{r}'].value = CAP[sh]
    ws['K4'].value, ws['L4'].value, ws['M4'].value = '归到哪里', '码', '属性'
    for i, (g, k) in enumerate(KM):
        ws.cell(5 + i, 11).value, ws.cell(5 + i, 12).value = g, k
    for i, g in enumerate(SXS):
        ws.cell(5 + i, 13).value = g
    X = opening_cols(); ks = [k for k in B if k.endswith('核')]
    ws['A15'].value, ws['B15'].value = '基础资料、期初 ※', '=' + '+'.join(f'COUNTIF({jc(k)},"※*")' for k in ks) + f'+COUNTIF({QC}!${X["往核"]}${T0}:${X["往核"]}${T0 + N_WQ - 1},"※*")+COUNTIF({QC}!${X["存核"]}${T0}:${X["存核"]}${T0 + N_HQ - 1},"※*")'
    extra and extra(ws)
    return ws


def km_code(x):
    """归到哪里（文字）→ 码；没有＝0"""
    return f'IFERROR(INDEX({LK}!$L$5:$L${4 + len(KM)},MATCH({x},{LK}!$K$5:$K${4 + len(KM)},0)),0)'


class Guide:
    def __init__(self, wb, title, note):
        self.ws = sheet(wb, SM, title, note, [17, 24, 74, 13, 13, 13, 13], '1F3864', home=False); self.r = 3; self.ws.row_dimensions[3].height = 6

    def sec(self, t):
        self.r += 1; ws = self.ws
        for c in range(1, 8):
            ws.cell(self.r, c).fill = BLUE
        put(ws, f'A{self.r}', t, bold=True, size=11, color='FFFFFF', bg=BLUE, box=False); ws.row_dimensions[self.r].height = 22; self.r += 1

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

    def common(self, sort_note):
        s, w = self.sec, self.row
        s('颜色和符号'); w('淡黄色', '要填', '灰色是公式，不要在里面打字。'); w('※ 红字', '错了，要改', '没选公司、日期不对、名称没登记……不改，这一行可能不进报表。'); w('△ 黄字', '提醒', '看一下，没问题就不用管。')
        return self

    def tail(self, more=()):
        s, w = self.sec, self.row
        s('怎么扩展、插行、删行')
        w('公式快用完', '复制最后一行', '选最后一整行（空白的那行），复制，往下选几百行，粘贴。公式、格式、下拉、隐藏的辅助栏都会带下去。最后留一行空白，下次再复制。')
        w('中间插行', '插入复制的单元格', '复制旁边一整行 → 右键「插入复制的单元格」→ 改内容。只插空白行会没有公式，第 3 行会提醒。')
        w('删行', '整行删', '右键整行删除就行，余额、序号自动接上。')
        w('※ 插行、删行之前', '先关掉报表本', '两本同时开着的时候插行、删行，Excel 会把报表本的取数位置一起挪走，数就错位。首页「取数对不对得上」会变红；碰到了就关掉报表本不要存，再重新打开。')
        w('快到上限', '在报表本扩', '报表本首页会提醒。右键任意表名 → 取消隐藏「取_…」（提示里会写哪一张）→ 选最后一整行复制，往下粘贴几千行 → 再隐藏。然后把这一本隐藏的「_联动」H 栏的上限改成新的行数。')
        w('换年度', '不用重新建', '接着往下录。报表本首页选年份、月份就能看任何一个月。录了好几年觉得慢，就把两本一起复制存档，再把旧年份的行删掉，期初改成新的。')
        s('注意')
        w('文件名和位置', '不要改', '两本要在同一个文件夹。整个文件夹可以搬到别的电脑、U 盘。改了文件名：在报表本点「数据 → 编辑链接 → 更改源」重新选。')
        w('不要做', '', '不要在表头上面插行、不要插删整列、不要改工作表名称。要排序，只排黄色的栏。')
        w('金额', '一律含税', '收入、成本、费用都按实际收付的含税金额，不拆税。增值税实际缴的时候录资金流水。')
        for x in more:
            w(*x)
