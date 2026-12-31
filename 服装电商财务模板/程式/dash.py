"""首页＝经营看板：大数字、原生图表、检查、取数容量。图用的数在隐藏表 _看板。"""
from openpyxl.chart import BarChart, DoughnutChart, Series
from openpyxl.chart.data_source import AxDataSource, StrRef
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText, Text
from openpyxl.chart.title import Title
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.drawing.text import CharacterProperties, Font as DFont, Paragraph, ParagraphProperties, RegularTextRun
from kit_v import *
from lay import *
from view import S_, near, shop_sums
PAGE, WHITE, INK, SOFT = 'EEF2F8', 'FFFFFF', '1F2A44', '6B7690'
C1, C2, C3, C4_, C5_ = '257DE0', '00B894', '6A4CE2', 'F2A600', 'EE7FAC'     # 收入、利润、扣完费用；仓库三种＝C1 C4 C3
N_TS, N_TG = 8, 10                                                  # 店铺、商品排名各列几个
WAN = '0\\.0,"万";[Red]\\-0\\.0,"万";0'                               # 12,3456 → 12.3万
INT_ = '#,##0;-#,##0;""'; BIG = '[>=4]0;[<=-4]-0;""'                    # 图上的数字：0 不显示；太窄的一段不写数字
Z = 'M'


def _linked(old):
    """数字标签用自己的格式，不跟着格子走"""
    def go(self, *a, **k):
        t = old(self, *a, **k); [e.set('sourceLinked', '0') for e in t.iter() if e.tag.endswith('numFmt')]; return t
    return go


DataLabelList.to_tree = _linked(DataLabelList.to_tree)


def _run(size, bold=False, color=SOFT):
    return CharacterProperties(sz=size * 100, b=bold, solidFill=color, latin=DFont(typeface=FN), ea=DFont(typeface=FN))


def _txt(size=9, bold=False, color=SOFT):
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=_run(size, bold, color)), endParaRPr=_run(size, bold, color))])


def _title(t):
    r = RegularTextRun(rPr=_run(12, True, INK), t=t); x = Title(tx=Text(rich=RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=_run(12, True, INK)), r=[r])])), overlay=False); return x


def _ser(name, cats, vals, color, lbl=None, size=8, inside=False):
    s = Series(vals, title=name); s.cat = AxDataSource(strRef=StrRef(cats)); s.graphicalProperties = GraphicalProperties(solidFill=color); s.invertIfNegative = False
    if inside:
        s.graphicalProperties.line.solidFill = WHITE; s.graphicalProperties.line.width = 9525
    else:
        s.graphicalProperties.line.noFill = True
    if lbl:
        s.dLbls = DataLabelList(numFmt=lbl, showVal=True, showSerName=False, showCatName=False, showLegendKey=False, showPercent=False); s.dLbls.txPr = _txt(size, inside, WHITE if inside else INK); s.dLbls.position = 'ctr' if inside else 'outEnd'
    return s


def _finish(ws, c, box, title, legend=True, grid_=True, vfmt='#,##0'):
    c.title = _title(title); c.visible_cells_only = False; c.graphical_properties = GraphicalProperties(solidFill=WHITE); c.graphical_properties.line = LineProperties(solidFill='DDE3EE', w=9525); c.roundedCorners = False
    if legend:
        c.legend.position = 'b'; c.legend.txPr = _txt(9)
    else:
        c.legend = None
    if hasattr(c, 'x_axis'):
        for a in (c.x_axis, c.y_axis):
            a.delete = False; a.title = None; a.txPr = _txt(9); a.spPr = GraphicalProperties(); a.spPr.line = LineProperties(noFill=True) if a is c.y_axis else LineProperties(solidFill='C8D0DE', w=9525); a.majorTickMark = a.minorTickMark = 'none'
        c.x_axis.tickLblPos = 'low'; c.y_axis.numFmt = None; c.y_axis.number_format = vfmt; c.y_axis.scaling.min = None
        if grid_:
            c.y_axis.majorGridlines.spPr = GraphicalProperties(); c.y_axis.majorGridlines.spPr.line = LineProperties(solidFill='E8ECF3', w=6350)
        else:
            c.y_axis.majorGridlines = None; c.y_axis.delete = True
    (a, r), (b, q) = box; m = lambda col, row, x, y: AnchorMarker(col=CI(col) - 1, row=row - 1, colOff=x * 9525, rowOff=y * 9525); c.anchor = TwoCellAnchor(editAs='oneCell', _from=m(a, r, 3, 2), to=m(CL(CI(b) + 1), q + 1, 0, 0)); ws.add_chart(c)


def bars(ws, box, title, cats, series, horiz=False, stacked=False, lbl=None, legend=True, gap=60, vfmt='#,##0', inside=False):
    c = BarChart(); c.varyColors = False; c.type = 'bar' if horiz else 'col'; c.grouping = 'percentStacked' if stacked else 'clustered'; c.gapWidth = gap; c.overlap = 100 if stacked else (0 if horiz else -4)
    for n, v, k in series:
        c.series.append(_ser(n, cats, v, k, lbl, inside=inside))
    if horiz:
        c.x_axis.scaling.orientation = 'maxMin'
    _finish(ws, c, box, title, legend, not horiz, vfmt); return c


def ring(ws, box, title, cats, vals, colors):
    c = DoughnutChart(holeSize=58); c.varyColors = True; s = _ser(None, cats, vals, C1); s.tx = None; s.graphicalProperties = None
    for i, k in enumerate(colors):
        p = DataPoint(idx=i); p.graphicalProperties = GraphicalProperties(solidFill=k); p.graphicalProperties.line.solidFill = WHITE; p.graphicalProperties.line.width = 19050; s.dPt.append(p)
    s.dLbls = DataLabelList(showPercent=True, showVal=False, showSerName=False, showCatName=False, showLegendKey=False, numFmt='[>=0.03]0%;""'); s.dLbls.txPr = _txt(10, True, WHITE); c.series.append(s); _finish(ws, c, box, title); return c


def feed(bk, per):
    """_看板：图用的数。per＝期间的格子（本月／本年累计）"""
    ws = bk.hidden('_看板', '首页图表用的数，全部自动。金额：元'); P = bk.pl_row; lo = '板_起'; I = IN_('单', lo); bk.name('板_上', '_看板!$B$2'); bk.name(lo, '_看板!$D$2'); ws['A2'].value, ws['C2'].value = '上个月', '图表从哪个月'; ws['B2'].value = '=IF(看月=1,年零-88,看年月-1)'; ws['D2'].value = LOW(per)
    for i, t in enumerate(['月份', '实际收入', '订单利润', '净利润', '平台、客户该付', '已经到账'], 1):
        head(ws, (4, i), t)
    M = lambda m, f: f'=IF({m}>看月,0,{f})'; paid = '-(' + ''.join(('+' if g > 0 else '-') + f'SUMIFS({p}_{am},{p}_{k},">={i}000000",{p}_{k},"<{i + 1}000000",{{0}})' for i in (1, 3) for p, k, am, g, _ in bk.pty[i] if p == '资').lstrip('+') + ')'
    for m in range(1, 13):
        r = 4 + m; ws[f'A{r}'].value = f'{m}月'; at_ = AT('单', m); ws[f'B{r}'].value = M(m, f'ROUND({S_("sr", at_)},2)'); ws[f'C{r}'].value = M(m, f'ROUND({S_("lr", at_)},2)'); ws[f'D{r}'].value = M(m, f'利润表!${CL(4 + m)}${P["四、净利润"]}'); ws[f'E{r}'].value = M(m, f'ROUND({S_("ys", at_)},2)'); ws[f'F{r}'].value = M(m, f'ROUND({paid.format(AT("资", m))},2)')
    # 平台：照实际收入排前 5 名，第 6 行是其他；每 100 元花在哪
    PART = [('商品成本', ('cb',)), ('平台扣点、手续费、罚款', ('kd', 'sx', 'fa')), ('国际、快递运费', ('gj', 'yf')), ('操作、包装', ('cz', 'bz')), ('剩下的利润', ('lr',))]; [head(ws, (19, i), t) for i, t in enumerate(['平台', '实际收入'] + [t for t, _ in PART], 1)]
    KS = [('sr',)] + [k for _, k in PART]; mine = shop_sums(bk, ws, '首页', lo, 37, 27, [k for ks in KS for k in ks]); one = lambda k, i: f'${CL(28 + [x for ks in KS for x in ks].index(k))}${36 + i}'
    J, V, n = ranked(ws, N_PF, 20, N_PF, 'J', [lambda i, r, V, ks=ks: 'ROUND(' + '+'.join(mine(k, i) for k in ks) + ',2)' for ks in KS], lambda v: v[0], lambda i: f'INDEX(平台表,{i})=""'); ALL = ['+'.join(S_(k, I) for k in ks) for ks in KS]
    for q in range(7):
        r = 20 + q; j = f'${J}{19 + q}'; g = (lambda c: f'ROUND({ALL[c]},2)') if q == 0 else (lambda c: f'IF({j}=0,0,INDEX({V[c]},{j}))') if q < 6 else None
        ws[f'A{r}'].value = '全部' if q == 0 else f'=IF({j}=0,"",INDEX(平台表,{j}))' if q < 6 else '=IF(ABS(B26)>0.004,"其他","")'
        ws[f'B{r}'].value = f'=ROUND(MAX(0,B20-SUM(B21:B25)),2)' if q == 6 else '=' + g(0)
        for c in range(1, 6):
            ws[f'{CL(2 + c)}{r}'].value = 0 if q == 6 else f'=IF($B{r}<=0,0,ROUND({g(c)}/$B{r}*100,1))'; ws[f'{CL(2 + c)}{r}'].number_format = BIG
    # 店铺排名
    dj = lambda D_: f'+IF({lo}=看年月,{D_("j1")},{D_("j2")})'; adv = lambda i: f'ROUND({obj_sum(bk, i, C_SELL, lambda p: IN_(p, lo), dj)},2)'
    J, V, n = ranked(ws, N_OB, 37, N_OB, 'J', [lambda i, r, V: f'ROUND({one("lr", i)},2)', lambda i, r, V: adv(i), lambda i, r, V: f'ROUND({one("sr", i)},2)'], lambda v: v[0], lambda i: f'INDEX(对象表,{i})=""'); [head(ws, (36, i), t) for i, t in enumerate(['店铺', '订单利润', '扣掉广告、会员费以后'], 1)]
    for k in range(1, N_TS + 1):
        r = 36 + k; j = f'${J}{r}'; ws[f'A{r}'].value = f'=IF({j}=0,"",INDEX(对象表,{j}))'; ws[f'B{r}'].value = f'=IF({j}=0,0,INDEX({V[0]},{j}))'; ws[f'C{r}'].value = f'=IF({j}=0,0,ROUND(INDEX({V[0]},{j})-INDEX({V[1]},{j}),2))'; ws[f'B{r}'].number_format = ws[f'C{r}'].number_format = INT_
    # 款式：排名用利润；滞销＝有库存，30 天没卖出去或照现在的速度要卖太久（全部店铺）
    id_ = lambda i: f'款式分析!{bk.ks["id"]}${5 + i}'; at1 = lambda i: f'INDEX(款_单首,{i})'; q1 = bk.total('单', 'ks', '板润', '图表期间的利润', lambda v, r: f'IF(AND({v["ym"]}>=板_起,{v["ym"]}<=看年月),{v["lr"]},0)'); q2 = bk.total('单', 'ks', '板三十', '最近30天卖出(全部店铺)', lambda v, r: f'IF(AND({v["rq"]}>月末-30,{v["rq"]}<=月末),{v["jl"]},0)'); J, V, n = ranked(ws, N_TG, 70, N_KS, 'J', [lambda i, r, V: f'ROUND({got(q1, at1(i))},2)', lambda i, r, V: f'ROUND(SUMIF(货品款,{id_(i)},存_量),4)', lambda i, r, V: f'ROUND({got(q2, at1(i))},4)'], lambda v: v[0], lambda i: f'{id_(i)}=0'); [head(ws, (69, i), t) for i, t in enumerate(['款号', '订单利润'], 1)]
    for k in range(1, N_TG + 1):
        r = 69 + k; j = f'${J}{r}'; ws[f'A{r}'].value = f'=IF({j}=0,"",INDEX(货品款号,INDEX(款式分析!{bk.ks["id"]}$6:{bk.ks["id"]}${5 + N_KS},{j})))'; ws[f'B{r}'].value = f'=IF({j}=0,0,INDEX({V[0]},{j}))'; ws[f'B{r}'].number_format = INT_
    ws['D69'].value, ws['D70'].value = '滞销的款', f'=SUMPRODUCT(({V[1]}>0)*(({V[2]}<=0)+({V[1]}*30>参_滞销*{V[2]})>0))'; ws['E69'].value, ws['E70'].value = '滞销的件数', f'=SUMPRODUCT(({V[1]}>0)*(({V[2]}<=0)+({V[1]}*30>参_滞销*{V[2]})>0)*{V[1]})'
    bk.db = dict(mon=5, wh=20, st=37, gd=70)


def home(bk, kpi=(), cards=(), checks=(), note='', extra=None, years=None):
    ws = sheet(bk.wb, '首页', None, None, [2.2] + [14.2] * 12 + [2.2], '1F3864', home=False); W = CI(Z); P = bk.pl_row; y0 = P_['启用'][2].year; page, white = fill(PAGE), fill(WHITE); navy = fill('16213E')
    for r in range(1, 92):
        for c in range(1, W + 2):
            ws.cell(r, c).fill = navy if r < 3 else page
    put(ws, 'B1', '=公司名&"　经营看板"', bold=True, size=20, color='FFFFFF', box=False); put(ws, 'B2', '单位：元。录入本存好盘之后，点「数据 → 编辑链接 → 更新值」就是最新的数。', size=9, color='A9B8D6', box=False); put(ws, 'K1', '=年度&" 年 "&看月&" 月"', bold=True, size=18, color='FFD166', box=False, h='right'); ws.merge_cells(f'K1:{Z}1'); ws.merge_cells('B1:J1'); ws.row_dimensions[1].height, ws.row_dimensions[2].height, ws.row_dimensions[3].height = 40, 20, 7
    lab(ws, 'B4', '看哪一年'); choose(ws, 'C4', None, '"' + ','.join(map(str, years or range(y0, y0 + 12))) + '"', '0'); lab(ws, 'B5', '看哪个月'); choose(ws, 'C5', None, '"1,2,3,4,5,6,7,8,9,10,11,12"', '0'); lab(ws, 'D4', '图表看 →'); choose(ws, 'E4', '本月', PERIOD); ws['B4'].fill = ws['B5'].fill = ws['D4'].fill = fill('DDE6F5')
    put(ws, 'D5', '=IF(末录日<=启用日,"录入本还没有资料（或只录到启用那一天）","年份、月份空着＝最近一次录的月份；录入本最后一笔是 "&TEXT(末录日,"yyyy年m月d日"))', size=9, color=SOFT, box=False); put(ws, 'F4', '下面的平台、店铺、款式排名，看这个月还是今年到现在', size=9, color=SOFT, box=False)
    ws.row_dimensions[6].height = 6; v = [t for t in VIEWS if t != '首页']; r = 7
    for i, t in enumerate(v):
        c = link(ws, f'{CL(2 + i % 12)}{r + i // 12}', t, t); c.fill = fill('DDE6F5'); c.border = Border(left=Side(style='medium', color='FF' + PAGE), right=Side(style='medium', color='FF' + PAGE), top=Side(style='medium', color='FF' + PAGE), bottom=Side(style='medium', color='FF' + PAGE)); c.alignment = al('center'); c.font = ft(9.5, True, '1F4E79')
    for q in range(-(-len(v) // 12)):
        ws.row_dimensions[r + q].height = 21
    r += -(-len(v) // 12); ws.row_dimensions[r].height = 7; r += 1; feed(bk, '首页!$E$4')
    # 大数字
    M_1, UP = '单_ym,看年月', '单_ym,板_上'; YR = IN_('单', '(年零+1)'); two = lambda k: tuple(S_(k, x) for x in (M_1, UP, YR)); sr, lr, jl, cj, tk = map(two, ('sr', 'lr', 'jl', 'cj', 'tk')); div = lambda a, b: tuple(f'IF({y}<=0,0,{x}/{y})' for x, y in zip(a, b)); rate, back = div(lr, sr), div(tk, cj)
    q = P['四、净利润']; net = (f'利润表!$B${q}', f'IF(看月=1,0,INDEX(利润表!$E${q}:$P${q},MAX(1,看月-1)))', f'利润表!$C${q}'); bs = lambda t: (f'_资负!$C${bk.bs[t]}', f'_资负!$B${bk.bs[t]}'); IT_ = '#,##0;[Red]-#,##0;"—"'; PC = '0.0%;[Red]-0.0%;"—"'
    grow = lambda t: f'"比上月 "&IF({t[1]}<=0,"—",IF({t[0]}>={t[1]},"▲ ","▼ ")&TEXT(ABS({t[0]}/{t[1]}-1),"0%"))&"　本年 "&TEXT({t[2]},"#,##0;-#,##0;""—""")'; pct = lambda t: f'"上月 "&TEXT({t[1]},"0.0%;-0.0%;""—""")&"　本年 "&TEXT({t[2]},"0.0%;-0.0%;""—""")'; was = lambda t: f'"年初 "&TEXT({t},"#,##0;-#,##0;""—""")'
    owe = f'({bs("平台未结货款")[0]}+{bs("应收账款")[0]})'
    A = [('实际收入（扣掉退款）', sr[0], IT_, grow(sr), '1D5FB4'), ('订单利润', lr[0], IT_, grow(lr), '0A7F68'), ('订单利润率', rate[0], PC, pct(rate), '0A7F68'), ('净利润（所有费用扣完）', net[0], IT_, f'IF(看月=1,"本年 ","上月 "&TEXT({net[1]},"#,##0;-#,##0;""—""")&"　本年 ")&TEXT({net[2]},"#,##0;-#,##0;""—""")', '5538C4'), ('卖出件数（减退回）', jl[0], IT_, grow(jl), 'B4530F'), ('平台、客户还没付我们的', owe, IT_, f'"平台 "&TEXT({bs("平台未结货款")[0]},"#,##0;-#,##0;""—""")&"　客户 "&TEXT({bs("应收账款")[0]},"#,##0;-#,##0;""—""")', '8A5A00')]
    B2 = [('银行、现金、平台钱包', bs('货币资金')[0], IT_, was(bs('货币资金')[1])), ('库存（照成本）', bs('存货')[0], IT_, was(bs('存货')[1])), ('还在加工厂的面料', bs('在产品（加工中）')[0], IT_, was(bs('在产品（加工中）')[1])), ('欠供应商、加工厂、快递', bs('应付账款')[0], IT_, was(bs('应付账款')[1])), ('退款率', back[0], PC, pct(back)), ('滞销的款', '_看板!$D$70', IT_, '"一共压着 "&TEXT(_看板!$E$70,"#,##0")&" 件"')]
    edge = Side(style='thick', color='FF' + PAGE)
    def tiles(r, L, solid):
        ws.row_dimensions[r].height, ws.row_dimensions[r + 1].height, ws.row_dimensions[r + 2].height = (22, 36, 20) if solid else (20, 28, 18)
        for j, x in enumerate(L):
            a, b = CL(2 + 2 * j), CL(3 + 2 * j); bg = x[4] if solid else WHITE; top = Side(style='thick', color='FF' + ('1D5FB4', '0A7F68', '5538C4', '0A7F68', 'B4530F', 'C0392B')[j]) if not solid else None
            for q, (val, fm, size, bold, col) in enumerate([(x[0], None, 10.5 if solid else 9.5, True, 'E6EEFB' if solid else SOFT), ('=' + x[1], x[2], 22 if solid else 15, True, 'FFFFFF' if solid else INK), ('=' + x[3], None, 9, False, 'E6EEFB' if solid else SOFT)]):
                for c in (a, b):
                    ws[f'{c}{r + q}'].fill = fill(bg); ws[f'{c}{r + q}'].border = Border(left=edge if c == a else None, right=edge if c == b else None, top=top if q == 0 else None)
                c = ws[f'{a}{r + q}']; c.value = val; c.font = ft(size, bold, col); c.alignment = al('center'); ws.merge_cells(f'{a}{r + q}:{b}{r + q}')
                if fm:
                    c.number_format = fm.replace('[Red]', '') if solid else fm
    tiles(r, A, True); bk.tl = (r + 1, r + 5); ws.row_dimensions[r + 3].height = 7; tiles(r + 4, B2, False); r += 7; ws.row_dimensions[r].height = 8; r += 1
    # 图
    D = '_看板!'; R = lambda c, a, n: f"{D}${c}${a}:${c}${a + n - 1}"; b = bk.db; H_ = 11
    def rows(r):
        for q in range(r, r + H_):
            ws.row_dimensions[q].height = 23
        ws.row_dimensions[r + H_].height = 9; return r + H_ + 1
    t = r; r = rows(r); bars(ws, (('B', t), ('I', t + H_ - 1)), '每个月卖多少、赚多少', R('A', 5, 12), [('实际收入', R('B', 5, 12), C1), ('订单利润', R('C', 5, 12), C2), ('净利润（所有费用扣完）', R('D', 5, 12), C3)], vfmt=WAN); ring(ws, (('J', t), (Z, t + H_ - 1)), '各平台卖多少', R('A', b['wh'] + 1, 6), R('B', b['wh'] + 1, 6), (C1, C4_, C3, C2, C5_, '9AA5BD'))
    t = r; r = rows(r); bars(ws, (('B', t), ('G', t + H_ - 1)), f'店铺排名（前 {N_TS} 名）', R('A', b['st'], N_TS), [('订单利润', R('B', b['st'], N_TS), C2), ('扣掉广告、会员费以后', R('C', b['st'], N_TS), C3)], True, lbl=INT_, gap=45); bars(ws, (('H', t), (Z, t + H_ - 1)), f'最赚钱的 {N_TG} 个款（订单利润）', R('A', b['gd'], N_TG), [('订单利润', R('B', b['gd'], N_TG), C2)], True, lbl=INT_, legend=False, gap=40)
    t = r; r = rows(r); bars(ws, (('B', t), ('I', t + H_ - 1)), '每卖 100 元，钱花在哪里', R('A', b['wh'], 6), [(n, R(c, b['wh'], 6), k) for n, c, k in (('商品成本', 'C', C1), ('平台扣点、手续费、罚款', 'D', C5_), ('国际、快递运费', 'E', C4_), ('操作、包装', 'F', C3), ('剩下的利润', 'G', C2))], True, True, lbl=BIG, gap=45, inside=True); bars(ws, (('J', t), (Z, t + H_ - 1)), '平台、客户该付多少、到账多少', R('A', 5, 12), [('该付我们', R('E', 5, 12), C1), ('已经到账', R('F', 5, 12), C2)], vfmt=WAN, gap=50)
    r = _checks(bk, ws, r, checks); ws.freeze_panes = 'A6'; a, z = bk.chk; n = f'SUMPRODUCT(--(LEFT($D${a}:$D${z},1)="※"))'
    put(ws, 'J4', f'=IF({n}=0,"✔ 检查全部通过","※ 有 "&{n}&" 项检查要看，在这页最下面")', bold=True, h='center', color='0A7F68', bg=fill(WHITE)); ws.merge_cells(f'J4:{Z}5'); marks(ws, 'J4')
    for q in ('J4', 'K4', 'L4', 'M4', 'J5', 'K5', 'L5', 'M5'):
        ws[q].border = BOX; ws[q].fill = white
    ws.sheet_view.zoomScale = 100; ws.sheet_view.showRowColHeaders = False
    return f'$A$1:$N${r}'


def _checks(bk, ws, r, checks):
    """检查、取数容量：跟底子的首页一样的内容"""
    W = CI(Z); bar(ws, r, 'B', Z, '检查（全部是 ✔ 就可以放心用）'); r += 1; full = lambda q, L: [ws.merge_cells(f'{a}{q}:{b}{q}') for a, b in L]; M3 = lambda q: full(q, (('B', 'C'), ('D', 'F'), ('G', Z)))
    def cells(q, a=2):
        for c in range(a, W + 1):
            ws.cell(q, c).border = BOX; ws.cell(q, c).fill = fill(WHITE)
    [head(ws, (r, c), {2: '检查什么', 4: '结果', 7: '不对的话怎么办'}.get(c)) for c in range(2, W + 1)]; M3(r)
    miss = '+'.join(f'ABS({m}!$E$2-{m}!$E$3)' for m in bk.mir.values()); K = range(len(LEDGERS)); lft = '+'.join(f'N({bk.src(LK, f"$D${5 + k}")})' for k in K) + f'+N({bk.src(LK, "$B$30")})'; nof = '+'.join(f'N({bk.src(LK, f"$G${5 + k}")})' for k in K); fx = lambda c: f'ABS(_资负!${c}${bk.bs[ASSETS_[-1]]}-_资负!${c}${bk.bs[LIABS[-1]]})'; neg = f'(SUMIFS(进_qx,{END("进")})+{bk.stk["neg"]})'
    L = [('取数对不对得上', f'=IF({miss}=0,"✔ 对得上","※ 差 "&({miss})&" 行")', '录入本插行、删行时报表本开着，就会错位：关掉报表本不要存，重新打开再更新链接。也可能是超过取数上限，看下面一段。'), ('录入本有没有要改的行', f'=IF({nof}>0,"※ 有 "&({nof})&" 行没公式",IF({lft}=0,"✔ 没有","※ 有 "&({lft})&" 行"))', '到录入本各表看「核对」栏的 ※ 红字，照写的改。「没公式」的行没进报表：把上面带公式的一整行复制下来，再填内容。'),
         ('资产负债表平不平', f'=IF({fx("B")}+{fx("C")}<0.01,"✔ 年初、期末都平","※ 不平")', '公式是自动配平的，出现不平多半是取数错位，先看第一条；期初数据也要看有没有 ※。'), ('十二个月加起来等于本年', f'={bk.pl_ok}', '重新打开再更新一次链接。'), (f'每个{OBJ}加起来等于公司', f'={bk.obj_ok}', f'看【{OBJV}】公共的那一行。'), ('库存金额跟总账', f'=IF({bk.stk_ok}<0.01,"✔ 一致","※ 差 "&TEXT({bk.stk_ok},"#,##0.00"))', '多半是订单里有 SKU、仓库没登记的行，看录入本的「核对」栏。'),
         ('库存够不够', f'=IF({neg}=0,"✔ 够","※ 有 "&{neg}&" 处变负数")', '到【进销存】看期末数量是红字的：多半是进货漏录、日期晚了，或发货仓选错。补录以后成本自动重算。'), ('要不要补货', f'=IF({bk.stk["low"]}=0,"✔ 不用","△ 有 "&{bk.stk["low"]}&" 种低于最低库存")', '到【进销存】看「该补货了」的。最低库存在录入本【基础资料】填。')] + list(checks) + [('账户余额有没有负数', '=IF(COUNTIF(账_末,"<-0.004")=0,"✔ 没有","※ 有 "&COUNTIF(账_末,"<-0.004")&" 个账户是负数")', '到【资金汇总】看是哪个账户，多半是漏录收款、期初没填，或选错账户。')]; f0 = r + 1
    for t, f, h in L:
        r += 1; cells(r); put(ws, f'B{r}', t, bold=True, bg=fill(WHITE)); put(ws, f'D{r}', f, bold=True, color='0A7F68', bg=fill(WHITE)); put(ws, f'G{r}', h, size=9, wrap=True, color='8B5E00', bg=fill(WHITE)); M3(r); ws.row_dimensions[r].height = 24
    marks(ws, f'D{f0}:D{r}'); bk.chk = (f0, r); b = bk.wb['取_基础']; c = CL(bk.next); bk.next += 1; head(b, f'{c}4', '账户期末')
    for q in range(T0, T0 + N_ACC):
        i = q - T0 + 1; b[f'{c}{q}'].value = f'=IF({bk.base["账户表"]}{q}="",0,ROUND({bk.base["账户期初"]}{q}+SUMIFS(资_je,资_zx,{i},{END("资")})+SUMIFS(资_dj,资_dh,{i},{END("资")})' + ''.join(f'+SUMIFS({x[0]}_{x[1]},{x[0]}_zx,{i},{END(x[0])})' for x in bk.biz) + ',2))'
    bk.name('账_末', f'取_基础!${c}${T0}:${c}${T0 + N_ACC - 1}'); r += 2; bar(ws, r, 'B', Z, '取数还能放几行'); r += 1; [head(ws, (r, c), {2: '录入界面', 3: '已用到', 4: '取数上限', 5: '还能录', 6: '提示'}.get(c)) for c in range(2, W + 1)]; ws.merge_cells(f'F{r}:{Z}{r}'); bk.caprow = r + 1
    for t, m in list(bk.mir.items()) + [('库存计算', (31, KU, '几千')), ('外币计算', (32, WB, '几百'))]:
        mir = isinstance(m, str); r += 1; cells(r); put(ws, f'B{r}', t, bold=True, bg=fill(WHITE)); num(ws, f'C{r}', f'={m}!$B$2' if mir else f'=N({bk.src(LK, f"$B${m[0]}")})', '#,##0', bg=fill(WHITE)); num(ws, f'D{r}', f'={m}!$B$3' if mir else f'=N({bk.src(LK, f"$H${m[0]}")})', '#,##0', bg=fill(WHITE)); num(ws, f'E{r}', f'=D{r}-C{r}', '#,##0;[Red]-#,##0;0', True, fill(WHITE))
        how = f'取消隐藏【{m}】，选最后一整行复制，往下粘贴几千行；再把录入本隐藏的【_联动】H 栏改成新的行数，然后隐藏。' if mir else f'在录入本取消隐藏【{m[1]}】，选最后一整行复制，往下粘贴{m[2]}行，再隐藏。'
        put(ws, f'F{r}', f'=IF(E{r}<0,"※ 超过了，有 "&-E{r}&" 行没算到！",IF(E{r}<D{r}*0.1,"△ 快满了：",""))&IF(E{r}<D{r}*0.1,"{how}","够用")', size=9, bg=fill(WHITE)); ws.merge_cells(f'F{r}:{Z}{r}'); marks(ws, f'F{r}')
    assert r <= 90, ('首页太长', r); return r
