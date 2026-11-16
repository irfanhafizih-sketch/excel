"""A110 report book, part 2: 存栏统计, 物料进销存, 折旧摊销, 工资汇总, 销售汇总, 往来余额, 资金汇总, 使用说明."""
from openpyxl.formatting.rule import FormulaRule
from rbase110 import *
import guide110


def _lined(ws, rng_, flag):
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[flag], border=BORDER))


def _top(ws, text, last, note_text=None, note_h=40):
    title(ws, f'=公司名&" · {text}（"&期间&"）"', last)
    if note_text:
        note(ws, note_text, last, height=note_h)


def _ym(i):
    return f'(年初月序+{i - 1})'


def _at_m(name, i):
    return f'IF(AND({_ym(i)}>=1,{_ym(i)}<={N_MON}),INDEX({name},{_ym(i)}),0)'


def _now(name):
    return f'IF(本月序<1,0,INDEX({name},本月序))'


def _year(name):
    return f'SUMIFS({name},ydd_m,">="&年起序,ydd_m,"<="&末序)'


def _yfirst(name):
    return f'IF(年起序>{N_MON},0,INDEX({name},年起序))'


def _yend(name):
    return f'IF(末序<1,0,INDEX({name},末序))'


def _jump(ws, row, col_, target, text):
    """a link to a part of the same sheet far below (the lists above it have a fixed number of rows)"""
    c_ = ws.cell(row, CI(col_), f'=HYPERLINK("#\'{ws.title}\'!A{target}","→ {text}（第 {target} 行）")')
    c_.font = F_LINK


def _months(ws, row, col0):
    for i in range(12):
        head(ws, row, col0 + i, f'{i + 1}月')


def _listing(ws, r0, n, kk, cols, hc, fmts, idx_name=None):
    """rows r0.. of a list: row i shows the i-th item whose cumulative count (kk) reaches i; cols = [(header-less) formula builder]"""
    for i in range(n):
        rr = r0 + i
        helper(ws, rr, hc, f'=IFERROR(MATCH({i + 1},{kk},0),0)', INT)
        idx_ = f'${hc}{rr}'
        for j, fb in enumerate(cols):
            c = ws.cell(rr, 1 + j, f'=IF({idx_}=0,"",{fb(idx_)})')
            c.font, c.number_format = F_AUTO, fmts[j] or 'General'
    ws.column_dimensions[hc].hidden = True
    _lined(ws, f'A{r0}:{CL(len(cols))}{r0 + n - 1}', f'${hc}{r0}>0')


# ===================================================================== 存栏统计
CL_ROWS = [('h_s', '种猪', None, None), ('sh0', '月初（头）', 'sh0', 'first'), ('sin', '增加（外购、自留）', 'sin', 'sum'),
           ('chs', '淘汰：卖掉', 'chs', 'sum'), ('ch8', '淘汰：自宰、送人', 'ch8', 'sum'), ('ch9', '死亡', 'ch9', 'sum'), ('sh1', '月末（头）', 'sh1', 'end'),
           ('shd', '种猪头日数', 'shd', 'sum'), ('W', '断奶仔猪（头）', 'W', 'sum'),
           ('h_b', '商品猪（所有批次）', None, None), ('bH0', '月初（头）', 'bH0', 'first'), ('bwh', '断奶转入', 'bwh', 'sum'), ('bbh', '外购', 'bbh', 'sum'),
           ('bgh', '盘盈', 'bgh', 'sum'), ('bdead', '死亡', 'bdead', 'sum'), ('bloss', '盘亏', 'bloss', 'sum'), ('bsold', '出售', 'bsold', 'sum'),
           ('bsl', '屠宰', 'bsl', 'sum'), ('bself', '自用', 'bself', 'sum'), ('bgilt', '转种猪', 'bgilt', 'sum'), ('bH1', '月末（头）', 'bH1', 'end'),
           ('bhd', '商品猪头日数', 'bhd', 'sum'), ('binkg', '进栏重量（公斤）', 'binkg', 'sum'), ('boutkg', '出栏重量（出售、屠宰、自用，公斤）', 'boutkg', 'sum'),
           ('rate', '死亡率（死亡＋盘亏）÷（月初＋转入）', None, 'rate')]


def build_clt(ws, r):
    last = 'N'
    _top(ws, '存栏统计', last, '每个月的头数变动：种猪（种猪台账、淘汰、死亡）和商品猪（所有批次加起来：断奶转入、外购、盘盈、死亡、盘亏、出售、屠宰、自用、转种猪）。'
                             '出栏重量＝销售出库的重量（填了批次的）＋猪只变动的屠宰、自用重量。', note_h=32)
    widths(ws, {'A': 36, 'B': 13})
    for i in range(12):
        ws.column_dimensions[CL(3 + i)].width = 11
    heads(ws, 4, 'A', ['项目', '本年'], height=26)
    _months(ws, 4, 3)
    for i, (k, lab, col_, how) in enumerate(CL_ROWS):
        rr = 5 + i
        if col_ is None and how is None:
            section(ws, rr, lab)
            continue
        plain(ws, rr, 'A', lab)
        if how == 'rate':
            den = lambda f_: '+'.join(f_(f'ydd_{x}') for x in ('bwh', 'bbh', 'bgh'))
            yv = f'IF({_yfirst("ydd_bH0")}+{den(_year)}>0,({_year("ydd_bdead")}+{_year("ydd_bloss")})/({_yfirst("ydd_bH0")}+{den(_year)}),"")'
            auto(ws, rr, 'B', '=' + yv, RATE)
            for j in range(12):
                mf = lambda nme: _at_m(nme, j + 1)
                v = f'IF({mf("ydd_bH0")}+{den(mf)}>0,({mf("ydd_bdead")}+{mf("ydd_bloss")})/({mf("ydd_bH0")}+{den(mf)}),"")'
                auto(ws, rr, CL(3 + j), '=' + v, RATE)
        else:
            nmk = f'ydd_{col_}'
            yv = {'first': _yfirst(nmk), 'end': _yend(nmk), 'sum': _year(nmk)}[how]
            fmt = NUM if 'kg' in k else HEADS
            (total if how in ('first', 'end') else auto)(ws, rr, 'B', '=' + yv, fmt)
            for j in range(12):
                (total if how in ('first', 'end') else auto)(ws, rr, CL(3 + j), '=' + _at_m(nmk, j + 1), fmt)
        ROWS[f'cl_{k}'] = rr
    ws.freeze_panes = 'B5'
    landscape(ws)
    ws.print_area = f'A1:{last}{4 + len(CL_ROWS)}'


# ===================================================================== 物料进销存
WZ_COLS = [('name', '物料', None), ('unit', '单位', None), ('qb', '月初数量', QTY), ('ab', '月初金额', MONEY), ('pq', '本月采购数量', QTY),
           ('pa', '本月采购金额', MONEY), ('lq', '本月领用数量', QTY), ('lc', '本月领用成本', MONEY), ('dq', '本月盘点差额', QTY), ('dc', '差额成本', MONEY),
           ('qe', '月末数量', QTY), ('ae', '月末金额', MONEY), ('ue', '月末单价', '#,##0.0000'), ('qs', '年初数量', QTY), ('as', '年初金额', MONEY),
           ('pqy', '本年采购数量', QTY), ('pay', '本年采购金额', MONEY), ('lqy', '本年领用数量', QTY), ('lcy', '本年领用成本', MONEY),
           ('dqy', '本年盘点差额', QTY), ('dcy', '本年差额成本', MONEY)]


def build_wzb(ws, r):
    last = CL(len(WZ_COLS))
    _top(ws, '物料进销存', last, '饲料、兽药疫苗、其他物料每个品种：月初＋采购（进仓库的）－领用－盘点差额＝月末。单价按每个品种每月一次加权平均（月初金额＋本月采购）÷'
                               '（月初数量＋本月采购）；领用、差额的成本＝数量×单价。买来直接用掉的（采购入库「用在」填了的）不进这里。月末数量是负数的（红字）要查：漏记采购？',
         note_h=44)
    heads(ws, 4, 'A', [h for _, h, _ in WZ_COLS], height=36)
    tr_ = 5
    for j, (k, _, fmt) in enumerate(WZ_COLS):
        if j < 2:
            total(ws, tr_, CL(1 + j), '合计' if j == 0 else '')
        elif fmt == MONEY:
            total(ws, tr_, CL(1 + j), f'=SUM(wld_{k})', MONEY)
        else:
            total(ws, tr_, CL(1 + j), '')
    ROWS['wz_list'] = tr_ + 1
    cols = [(lambda k: (lambda i: f'INDEX(wld_{k},{i})'))(k) for k, _, _ in WZ_COLS]
    _listing(ws, tr_ + 1, N_ML, 'wld_kk', cols, CL(len(WZ_COLS) + 2), [f for _, _, f in WZ_COLS])
    qe = CL(1 + [k for k, _, _ in WZ_COLS].index('qe'))
    cf_bad(ws, f'{qe}{tr_ + 1}:{qe}{tr_ + N_ML}', f'AND(ISNUMBER({qe}{tr_ + 1}),{qe}{tr_ + 1}<-0.000001)')
    widths(ws, {CL(1 + j): (18 if j == 0 else 7 if j == 1 else 13) for j in range(len(WZ_COLS))})
    ws.freeze_panes = 'C6'
    landscape(ws)
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${tr_ + N_ML},{tr_}+MAX(wld_kk))"


# ===================================================================== 折旧摊销
def build_zjt(ws, r):
    last = 'I'
    _top(ws, '折旧摊销', last, '① 按用途汇总：种猪折旧都算种猪群（再进自繁仔猪成本）；固定资产、长期待摊按用途记（种猪群、商品猪（共同）、制造费用是猪的成本，管理费用、'
                             '销售费用进利润表）。② 种猪、③ 固定资产、④ 长期待摊每一项。折旧、摊销只算到最后记录的那个月。', note_h=32)
    widths(ws, {'A': 22, 'B': 14, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14})
    section(ws, 3, '① 按用途汇总', 'A')
    heads(ws, 4, 'A', ['用途', '本月 种猪', '本月 固定资产', '本月 长期待摊', '本月 合计', '本年 种猪', '本年 固定资产', '本年 长期待摊', '本年 合计'],
          height=30)
    for u in range(1, 6):
        rr = 4 + u
        plain(ws, rr, 'A', USES[u - 1])
        sow_m = _now('ydd_sdep') if u == 1 else '0'
        sow_y = _year('ydd_sdep') if u == 1 else '0'
        auto(ws, rr, 'B', '=' + sow_m, MONEY)
        auto(ws, rr, 'C', f'=SUMIFS(gdd_dm,gdd_use,{u})', MONEY)
        auto(ws, rr, 'D', f'=SUMIFS(txd_dm,txd_use,{u})', MONEY)
        auto(ws, rr, 'E', f'=B{rr}+C{rr}+D{rr}', MONEY)
        auto(ws, rr, 'F', '=' + sow_y, MONEY)
        auto(ws, rr, 'G', f'=SUMIFS(gdd_dy,gdd_use,{u})', MONEY)
        auto(ws, rr, 'H', f'=SUMIFS(txd_dy,txd_use,{u})', MONEY)
        auto(ws, rr, 'I', f'=F{rr}+G{rr}+H{rr}', MONEY)
    total(ws, 10, 'A', '合计')
    for c_ in 'BCDEFGHI':
        total(ws, 10, c_, f'=SUM({c_}5:{c_}9)', MONEY)
    ROWS['zjt_sum'] = 10
    # ② 种猪
    r2 = 12
    section(ws, r2, '② 种猪（种猪台账）', 'A')
    heads(ws, r2 + 1, 'A', ['编号', '类型', '月末头数', '原值', '累计折旧', '净值', '本月折旧', '本月淘汰死亡（头）', '本月淘汰死亡净值'], height=30)
    cols = [lambda i: f'INDEX(zzd_no,{i})', lambda i: f'INDEX(zzd_typ,{i})', lambda i: f'INDEX(zzd_re,{i})', lambda i: f'INDEX(zzd_ce,{i})',
            lambda i: f'INDEX(zzd_ae,{i})', lambda i: f'INDEX(zzd_ce,{i})-INDEX(zzd_ae,{i})', lambda i: f'INDEX(zzd_dm,{i})',
            lambda i: f'INDEX(zzd_chm,{i})', lambda i: f'INDEX(zzd_cnm,{i})']
    _listing(ws, r2 + 2, N_ZZ, 'zzd_kk', cols, 'K', [None, None, HEADS, MONEY, MONEY, MONEY, MONEY, HEADS, MONEY])
    ROWS['zjt_sow'] = r2 + 2
    # ③ 固定资产
    r3 = r2 + 2 + N_ZZ + 1
    section(ws, r3, '③ 固定资产', 'A')
    heads(ws, r3 + 1, 'A', ['编号', '名称', '用途', '原值（月末在用）', '累计折旧', '净值', '本月折旧', '本年折旧', '处置月份'], height=30)
    use_txt = lambda i: f'IF(INDEX(gdd_use,{i})=0,"",CHOOSE(INDEX(gdd_use,{i}),{",".join(chr(34) + u + chr(34) for u in USES)}))'
    cols = [lambda i: f'INDEX(gdd_no,{i})', lambda i: f'INDEX(gdd_name,{i})', use_txt, lambda i: f'INDEX(gdd_ke,{i})',
            lambda i: f'INDEX(gdd_ae,{i})', lambda i: f'INDEX(gdd_ke,{i})-INDEX(gdd_ae,{i})', lambda i: f'INDEX(gdd_dm,{i})',
            lambda i: f'INDEX(gdd_dy,{i})',
            lambda i: f'IF(INDEX(gdd_di,{i})>={FAR},"",TEXT(DATE(YEAR(开账日期),MONTH(开账日期)+INDEX(gdd_di,{i})-1,1),"yyyy-mm"))']
    _listing(ws, r3 + 2, N_GZC, 'gdd_kk', cols, 'L', [None, None, None, MONEY, MONEY, MONEY, MONEY, MONEY, None])
    ROWS['zjt_fa'] = r3 + 2
    # ④ 长期待摊
    r4 = r3 + 2 + N_GZC + 1
    section(ws, r4, '④ 长期待摊', 'A')
    heads(ws, r4 + 1, 'A', ['编号', '名称', '用途', '金额', '月末未摊', '本月摊销', '本年摊销'], height=30)
    use_t = lambda i: f'IF(INDEX(txd_use,{i})=0,"",CHOOSE(INDEX(txd_use,{i}),{",".join(chr(34) + u + chr(34) for u in USES)}))'
    cols = [lambda i: f'INDEX(txd_no,{i})', lambda i: f'INDEX(txd_name,{i})', use_t, lambda i: f'INDEX(txd_cost,{i})',
            lambda i: f'INDEX(txd_le,{i})', lambda i: f'INDEX(txd_dm,{i})', lambda i: f'INDEX(txd_dy,{i})']
    _listing(ws, r4 + 2, N_TX, 'txd_kk', cols, 'M', [None, None, None, MONEY, MONEY, MONEY, MONEY])
    ROWS['zjt_tx'] = r4 + 2
    _jump(ws, 3, 'D', r3, '③ 固定资产')
    _jump(ws, 3, 'G', r4, '④ 长期待摊')
    ws.freeze_panes = 'A5'
    landscape(ws)
    ws.print_area = f'A1:{last}{r4 + 1 + N_TX}'


# ===================================================================== 工资汇总
def build_gzh(ws, r):
    last = 'N'
    _top(ws, '工资汇总', last, '① 选的月份每个人（有工资表的）：应发、个人社保、个税、实发、公司社保、人工成本（应发＋公司社保）。② 每个月按归属的人工成本'
                             '（种猪群、商品猪（共同）、制造费用进猪的成本；管理费用、销售费用进利润表）。', note_h=32)
    widths(ws, {'A': 14, 'B': 15})
    for i in range(12):
        ws.column_dimensions[CL(3 + i)].width = 12
    section(ws, 3, '① 选的月份每个人', 'A')
    heads(ws, 4, 'A', ['姓名', '归属', '应发工资', '个人社保', '个税', '实发工资', '公司社保', '人工成本', '本年人工成本', '本年实发'], height=30)
    # hidden per-employee block (column R..)
    hb = {'e': 'R', 'cm': 'S', 'cy': 'T', 'act': 'U', 'kk': 'V'}
    for k, c_ in hb.items():
        head(ws, 4, c_, k, helper=True)
    ym_ = lambda: f'{r.gz("mi")},">="&年起序,{r.gz("mi")},"<="&末序'
    for e in range(1, N_YG + 1):
        rr = 4 + e
        helper(ws, rr, hb['e'], e, INT)
        helper(ws, rr, hb['cm'], f'=SUMIFS({r.gz("cost")},{r.gz("emp_i")},{e},{r.gz("mi")},本月序)', MONEY)
        helper(ws, rr, hb['cy'], f'=SUMIFS({r.gz("cost")},{r.gz("emp_i")},{e},{ym_()})', MONEY)
        helper(ws, rr, hb['act'], f'=IF(OR({hb["cm"]}{rr}<>0,{hb["cy"]}{rr}<>0),1,0)', INT)
        helper(ws, rr, hb['kk'], f'={"0" if e == 1 else hb["kk"] + str(rr - 1)}+{hb["act"]}{rr}', INT)
    for c_ in hb.values():
        ws.column_dimensions[c_].hidden = True
    kk = f"'{ws.title}'!${hb['kk']}$5:${hb['kk']}${4 + N_YG}"
    m_ = lambda col_: (lambda i: f'SUMIFS({r.gz(col_)},{r.gz("emp_i")},{i},{r.gz("mi")},本月序)')
    cols = [lambda i: f'INDEX({r.yg("name")},{i})&""', lambda i: f'INDEX({r.yg("use")},{i})&""', m_('gross'), m_('soc_p'), m_('tax'),
            m_('net'), m_('soc_c'), m_('cost'), lambda i: f'SUMIFS({r.gz("cost")},{r.gz("emp_i")},{i},{ym_()})',
            lambda i: f'SUMIFS({r.gz("net")},{r.gz("emp_i")},{i},{ym_()})']
    _listing(ws, 5, N_YG, kk, cols, 'W', [None, None] + [MONEY] * 8)
    ROWS['gzh_list'] = 5
    r2 = 5 + N_YG + 1
    section(ws, r2, '② 每个月按归属的人工成本（应发＋公司社保）', 'A')
    heads(ws, r2 + 1, 'A', ['归属', '本年'], height=26)
    _months(ws, r2 + 1, 3)
    for u in range(1, 7):
        rr = r2 + 1 + u
        if u == 6:
            total(ws, rr, 'A', '合计')
            for c_ in ['B'] + [CL(3 + j) for j in range(12)]:
                total(ws, rr, c_, f'=SUM({c_}{rr - 5}:{c_}{rr - 1})', MONEY)
            continue
        plain(ws, rr, 'A', USES[u - 1])
        auto(ws, rr, 'B', f'=SUMIFS({r.gz("cost")},{r.gz("use_i")},{u},{ym_()})', MONEY)
        for j in range(12):
            auto(ws, rr, CL(3 + j), f'=IF(AND({_ym(j + 1)}>=1,{_ym(j + 1)}<={N_MON}),SUMIFS({r.gz("cost")},{r.gz("use_i")},{u},'
                                    f'{r.gz("mi")},{_ym(j + 1)}),0)', MONEY)
    ROWS['gzh_use'] = r2 + 2
    _jump(ws, 3, 'D', r2, '② 每个月按归属的人工成本')
    ws.freeze_panes = 'A5'
    landscape(ws)
    ws.print_area = f'A1:{last}{r2 + 7}'


# ===================================================================== 销售汇总
def build_xsh(ws, r):
    last = 'N'
    _top(ws, '销售汇总', last, '① 按销售类型：头数、重量、金额、成本、毛利（成本＝填了批次的按批次单位成本；猪肉含屠宰的猪的成本；淘汰种猪＝净值）。'
                             '② 按客户。③ 每个月的销售额。', note_h=32)
    widths(ws, {'A': 16, 'B': 11, 'C': 12, 'D': 14, 'E': 11, 'F': 14, 'G': 14})
    for i in range(7, 15):
        ws.column_dimensions[CL(i)].width = 13
    section(ws, 3, '① 按销售类型', 'A')
    heads(ws, 4, 'A', ['销售类型', '本月头数', '本月重量（公斤）', '本月金额', '本月每公斤', '本月成本', '本月毛利', '本年头数', '本年重量（公斤）',
                       '本年金额', '本年每公斤', '本年成本', '本年毛利'], height=36)
    for t in range(1, 8):
        rr = 4 + t
        if t == 7:
            total(ws, rr, 'A', '合计')
            for c_ in 'BCDFGHIJLM':
                total(ws, rr, c_, f'=SUM({c_}5:{c_}10)', HEADS if c_ in 'BH' else NUM if c_ in 'CI' else MONEY)
            for c_, a, b in (('E', 'D', 'C'), ('K', 'J', 'I')):
                total(ws, rr, c_, f'=IF({b}{rr}>0,{a}{rr}/{b}{rr},"")', UNIT)
            continue
        plain(ws, rr, 'A', SALE_TYPES[t - 1])
        for blk, f_ in ((0, _now), (1, _year)):
            base = 1 + blk * 6
            heads_ = f_(f'ydd_hs{t}') + (f'+{f_("ydd_bsl")}' if t == 2 else '')
            cost_ = f_(f'ydd_cs{t}') + (f'+{f_("ydd_bslc")}' if t == 2 else f'+{f_("ydd_cvs")}' if t == 5 else '')
            ccol = lambda d: CL(base + d)
            auto(ws, rr, ccol(1), '=' + heads_, HEADS)
            auto(ws, rr, ccol(2), '=' + f_(f'ydd_ks{t}'), NUM)
            auto(ws, rr, ccol(3), '=' + f_(f'ydd_rv{t}'), MONEY)
            auto(ws, rr, ccol(4), f'=IF({ccol(2)}{rr}>0,{ccol(3)}{rr}/{ccol(2)}{rr},"")', UNIT)
            auto(ws, rr, ccol(5), '=' + cost_, MONEY)
            auto(ws, rr, ccol(6), f'={ccol(3)}{rr}-{ccol(5)}{rr}', MONEY)
    ROWS['xsh_type'] = 5
    # ② 按客户
    r2 = 13
    section(ws, r2, '② 按客户（本年有销售的）', 'A')
    heads(ws, r2 + 1, 'A', ['客户', '本月金额', '本年金额', '本年头数', '本年重量（公斤）', '月末货款余额'], height=30)
    hb = {'p': 'R', 'sy': 'S', 'act': 'T', 'kk': 'U'}
    for k, c_ in hb.items():
        head(ws, r2 + 1, c_, k, helper=True)
    for p in range(1, N_DW + 1):
        rr = r2 + 1 + p
        helper(ws, rr, hb['p'], p, INT)
        helper(ws, rr, hb['sy'], f'=INDEX(wlg_sy,{p})', MONEY)
        helper(ws, rr, hb['act'], f'=IF(OR({hb["sy"]}{rr}<>0,INDEX(wlg_sm,{p})<>0),1,0)', INT)
        helper(ws, rr, hb['kk'], f'={"0" if p == 1 else hb["kk"] + str(rr - 1)}+{hb["act"]}{rr}', INT)
    for c_ in hb.values():
        ws.column_dimensions[c_].hidden = True
    kk = f"'{ws.title}'!${hb['kk']}${r2 + 2}:${hb['kk']}${r2 + 1 + N_DW}"
    yy = 'xsd_m,">="&年起序,xsd_m,"<="&末序'
    cols = [lambda i: f'INDEX(wlg_name,{i})', lambda i: f'INDEX(wlg_sm,{i})', lambda i: f'INDEX(wlg_sy,{i})',
            lambda i: f'SUMIFS(xsd_h,xsd_cp,{i},{yy})', lambda i: f'SUMIFS(xsd_kg,xsd_cp,{i},{yy})', lambda i: f'INDEX(wlg_he,{i})']
    _listing(ws, r2 + 2, N_DW, kk, cols, 'V', [None, MONEY, MONEY, HEADS, NUM, MONEY])
    ROWS['xsh_cust'] = r2 + 2
    # ③ 每个月
    r3 = r2 + 2 + N_DW + 1
    section(ws, r3, '③ 每个月的销售额', 'A')
    heads(ws, r3 + 1, 'A', ['销售类型', '本年'], height=26)
    _months(ws, r3 + 1, 3)
    for t in range(1, 8):
        rr = r3 + 1 + t
        if t == 7:
            total(ws, rr, 'A', '合计')
            for c_ in ['B'] + [CL(3 + j) for j in range(12)]:
                total(ws, rr, c_, f'=SUM({c_}{rr - 6}:{c_}{rr - 1})', MONEY)
            continue
        plain(ws, rr, 'A', SALE_TYPES[t - 1])
        auto(ws, rr, 'B', '=' + _year(f'ydd_rv{t}'), MONEY)
        for j in range(12):
            auto(ws, rr, CL(3 + j), '=' + _at_m(f'ydd_rv{t}', j + 1), MONEY)
    ROWS['xsh_month'] = r3 + 2
    _jump(ws, 3, 'D', r3, '③ 每个月的销售额')
    ws.freeze_panes = 'A5'
    landscape(ws)
    ws.print_area = f'A1:{last}{r3 + 8}'


# ===================================================================== 往来余额
WL_COLS = [('name', '单位', None), ('type', '类型', None), ('hs', '年初货款余额', MONEY), ('sy', '本年销售', MONEY), ('pfy', '本年采购、费用登记', MONEY),
           ('ry', '本年收款', MONEY), ('qy', '本年付款', MONEY), ('he', '月末货款余额', MONEY), ('side', '月末是', None), ('os', '年初其他往来', MONEY),
           ('oe', '月末其他往来', MONEY)]


def build_wly(ws, r):
    last = CL(len(WL_COLS))
    _top(ws, '往来余额', last, '每个往来单位：货款余额（正＝对方欠我们，负＝我们欠对方）＝期初＋销售－采购－费用登记－收款＋付款；押金、借支这种在其他往来（正＝对方欠我们）。'
                             '资产负债表按单位的类型分：客户的正数＝应收、负数＝预收；供应商的正数＝预付、负数＝应付；员工、个人、其他＝其他应收应付。', note_h=44)
    heads(ws, 4, 'A', [h for _, h, _ in WL_COLS], height=36)
    tr_ = 5
    for j, (k, _, fmt) in enumerate(WL_COLS):
        if j == 0:
            total(ws, tr_, 'A', '合计')
        elif fmt == MONEY:
            src = {'pfy': 'wlg_py)+SUM(wlg_fy'}.get(k, f'wlg_{k}')
            total(ws, tr_, CL(1 + j), f'=SUM({src})', MONEY)
        else:
            total(ws, tr_, CL(1 + j), '')
    types = ','.join(chr(34) + t + chr(34) for t in DW_TYPES)
    side = (lambda i: f'IF(INDEX(wlg_he,{i})>0.005,IF(INDEX(wlg_type,{i})=1,"应收",IF(INDEX(wlg_type,{i})=2,"预付","其他应收")),'
                      f'IF(INDEX(wlg_he,{i})<-0.005,IF(INDEX(wlg_type,{i})=1,"预收",IF(INDEX(wlg_type,{i})=2,"应付","其他应付")),""))')
    cols = [lambda i: f'INDEX(wlg_name,{i})', lambda i: f'IF(INDEX(wlg_type,{i})=0,"",CHOOSE(INDEX(wlg_type,{i}),{types}))',
            lambda i: f'INDEX(wlg_hs,{i})', lambda i: f'INDEX(wlg_sy,{i})', lambda i: f'INDEX(wlg_py,{i})+INDEX(wlg_fy,{i})',
            lambda i: f'INDEX(wlg_ry,{i})', lambda i: f'INDEX(wlg_qy,{i})', lambda i: f'INDEX(wlg_he,{i})', side,
            lambda i: f'INDEX(wlg_os,{i})', lambda i: f'INDEX(wlg_oe,{i})']
    _listing(ws, tr_ + 1, N_DW, 'wlg_kk', cols, CL(len(WL_COLS) + 2), [f for _, _, f in WL_COLS])
    ROWS['wly_list'] = tr_ + 1
    widths(ws, {CL(1 + j): (20 if j == 0 else 8 if j in (1, 8) else 14) for j in range(len(WL_COLS))})
    ws.freeze_panes = 'B6'
    landscape(ws)
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${tr_ + N_DW},{tr_}+MAX(wlg_kk))"


# ===================================================================== 资金汇总
def build_zjh(ws, r):
    last = 'I'
    _top(ws, '资金汇总', last, '① 每个资金账户：年初、月初、本月收入（含转进来的）、本月支出（含转出去的）、月末，本年收入、支出。个人卡余额是负数＝欠个人（资产负债表算其他应付）。'
                             '② 按收支类别（这个月、今年记了多少；内部转账只算转出那个账户那一行）。', note_h=44)
    widths(ws, {'A': 22, 'B': 9, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14})
    section(ws, 3, '① 资金账户', 'A')
    heads(ws, 4, 'A', ['账户', '类型', '年初余额', '月初余额', '本月收入', '本月支出', '月末余额', '本年收入', '本年支出'], height=30)
    types = ','.join(chr(34) + t + chr(34) for t in ACC_TYPES)
    for a in range(1, N_ACC + 1):
        rr = 4 + a
        X = lambda k: f'INDEX(zhd_{k},{a})'
        ok = X('ok')
        auto(ws, rr, 'A', f'=IF({ok}=0,"",{X("name")})')
        auto(ws, rr, 'B', f'=IF(OR({ok}=0,{X("type")}=0),"",CHOOSE({X("type")},{types}))')
        for c_, k in (('C', 'bs'), ('D', 'bb'), ('E', 'im'), ('F', 'om'), ('G', 'be'), ('H', 'iy'), ('I', 'oy')):
            auto(ws, rr, c_, f'=IF({ok}=0,"",{X(k)})', MONEY)
    tr_ = 5 + N_ACC
    total(ws, tr_, 'A', '合计')
    total(ws, tr_, 'B', '')
    for c_ in 'CDEFGHI':
        total(ws, tr_, c_, f'=SUM({c_}5:{c_}{tr_ - 1})', MONEY)
    ROWS['zjh_acc'] = 5
    ROWS['zjh_tot'] = tr_
    r2 = tr_ + 2
    section(ws, r2, '② 按收支类别', 'A')
    heads(ws, r2 + 1, 'A', ['收支类别', '类型', '本月收入', '本月支出', '本年收入', '本年支出'], height=30)
    ctypes = ','.join(chr(34) + t + chr(34) for t in CAT_TYPES)
    for i in range(1, N_CAT + 1):
        rr = r2 + 1 + i
        nm_ = f'INDEX({r.cat("name")},{i})'
        ty = f'INDEX({r.cat("type_i")},{i})'
        auto(ws, rr, 'A', f'=IF(TRIM({nm_}&"")="","",{nm_}&"")')
        auto(ws, rr, 'B', f'=IF(N({ty})=0,"",CHOOSE({ty},{ctypes}))')
        z = lambda sign, lo, hi: (f'SUMIFS({r.zj("net")},{r.zj("cat_i")},{i},{r.zj("net")},"{sign}0",{r.zj("mi")},">="&{lo},'
                                  f'{r.zj("mi")},"<="&{hi})')
        auto(ws, rr, 'C', f'=IF(A{rr}="","",{z(">", "本月序", "本月序")})', MONEY)
        auto(ws, rr, 'D', f'=IF(A{rr}="","",-{z("<", "本月序", "本月序")})', MONEY)
        auto(ws, rr, 'E', f'=IF(A{rr}="","",{z(">", "年起序", "末序")})', MONEY)
        auto(ws, rr, 'F', f'=IF(A{rr}="","",-{z("<", "年起序", "末序")})', MONEY)
    ROWS['zjh_cat'] = r2 + 2
    ws.freeze_panes = 'A5'
    landscape(ws)
    ws.print_area = f'A1:{last}{r2 + 1 + N_CAT}'


# ===================================================================== 使用说明
def build_sm(ws, r):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 使用说明（报表本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide110.REPORT_GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            units = sum(2 if ord(ch) > 255 else 1 for ch in line)      # column B is 120 wide: about 108 units a line in LibreOffice
            ws.row_dimensions[x].height = 16 * (-(-units // 100)) + 4
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
