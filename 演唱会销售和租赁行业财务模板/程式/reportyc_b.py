"""Report book, part B: 经营分析, 员工业绩, 工资汇总, 进销存, 租赁汇总, 往来余额, 资金汇总, 费用明细.
Lists: a hidden block on the right (one row per item: the values, a flag, a sort key), the visible rows take the k-th item
(MATCH(LARGE(sort key, k), sort key, 0)); detail lists (每一笔) find the next mirror row with MINIFS over the mirror's row numbers."""
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from rbaseyc import *
from ledgeryc import slot_sum
from ledgeryc2 import ycol
from reportyc_a import bsc

N_DET = 60 if SMALL else 300          # 明细清单最多列几行


# ===================================================================== helpers
class Block:
    """hidden helper block: item i (1..n) on row row0+i-1, columns from c0; flag (列不列) and sort key (大的在前)"""
    def __init__(self, ws, row0, n, c0):
        self.ws, self.row0, self.n = ws, row0, n
        self.ci = CI(c0)
        self.cols = {}

    def add(self, key, fn, fmt=MONEY):
        L_ = CL(self.ci)
        self.ci += 1
        self.cols[key] = L_
        head(self.ws, self.row0 - 1, L_, key, helper=True)
        for i in range(1, self.n + 1):
            x = self.row0 + i - 1
            helper(self.ws, x, L_, fn(i, x), fmt)
        self.ws.column_dimensions[L_].hidden = True
        return L_

    def c(self, key, x):
        return f'{self.cols[key]}{x}'

    def rng(self, key):
        L_ = self.cols[key]
        return f'${L_}${self.row0}:${L_}${self.row0 + self.n - 1}'

    def finish(self, flag_fn, sort_fn=None, show=None):
        """flag, sort key and the index column for the visible rows (show rows)"""
        self.add('flag', flag_fn, INT)
        if sort_fn:
            self.add('sk', lambda i, x: f'=IF({self.c("flag", x)}=1,ROUND({sort_fn(i, x)},2)+{i}/1000000,"")', '0.000000')
        else:
            self.add('sk', lambda i, x: f'=IF({self.c("flag", x)}=1,{self.n + 1 - i},"")', INT)
        show = show or self.n
        L_ = CL(self.ci)
        self.ci += 1
        self.cols['idx'] = L_
        head(self.ws, self.row0 - 1, L_, 'idx', helper=True)
        for k in range(1, show + 1):
            x = self.row0 + k - 1
            helper(self.ws, x, L_, f'=IFERROR(MATCH(LARGE({self.rng("sk")},{k}),{self.rng("sk")},0),0)', INT)
        self.ws.column_dimensions[L_].hidden = True
        self.show = show

    def idx(self, x):
        return f'${self.cols["idx"]}{x}'

    def val(self, key, x):
        return f'INDEX({self.rng(key)},{self.idx(x)})'

    def total(self, key):
        return f'SUMIFS({self.rng(key)},{self.rng("flag")},1)'


def vis(ws, blk, r0, specs, last_col):
    """visible list rows r0..r0+show-1: specs = [(column, key or formula fn(x), fmt)]"""
    for k in range(1, blk.show + 1):
        x = r0 + k - 1
        for col_, what, fmt in specs:
            if callable(what):
                f = f'=IF({blk.idx(x)}=0,"",{what(x)})'
            else:
                f = f'=IF({blk.idx(x)}=0,"",{blk.val(what, x)})'
            c = auto(ws, x, col_, f, fmt)
            c.fill = PatternFill(fill_type=None)
            c.border = NO_BORDER
    lined(ws, 'A', r0, r0 + blk.show - 1, 'A', last_col)


def year_crit(rng):
    return f'{rng},">="&年起序,{rng},"<="&末序'


def name_of(rng, i):
    return f'IF({i}<1,"",INDEX({rng},{i})&"")'


def tot_row(ws, x, label_text, cols_fmt):
    plain(ws, x, 'A', label_text)
    ws.cell(x, 1).font = F_TOTAL
    for col_, f, fmt in cols_fmt:
        total(ws, x, col_, f, fmt)


# ===================================================================== 经营分析
def build_jy(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'L'
    top(ws, '经营分析', last, '首页选的那一年：① 每个月的收入、毛利、净利润（下面两张图）；② 商品、③ 客户、④ 员工本年（1 月到选的月份）的排名。'
                            '销售收入＝销售单；租赁收入＝租金＋赔偿；毛利＝营业收入－营业成本（销售成本、租赁用品折旧、租赁直接费用）。', note_h=40)
    ws['A3'] = '=报账套名&"　"&选年&"年（本年累计到"&选月&"月）"'
    ws['A3'].font = F_TOTAL
    # ---------------------------------------------------------------- ① 每个月
    x = 4
    section(ws, x, '① 每个月')
    x += 1
    hdr = ['月份', '销售收入', '租赁收入', '营业收入合计', '营业成本', '毛利', '毛利率', '期间费用', '净利润', '销售件数', '出租件数', '提成']
    heads(ws, x, 'A', hdr, height=30)
    r1 = x + 1
    costk = [ycol(kd, pk, s) for kd in ('b', 's') for pk in ('cogs', 'ocost') for s in (1, 2, 3)]
    feek = [ycol(kd, pk, s) for kd in ('b', 's') for pk in ('taxs', 'sell', 'adm', 'fin') for s in (1, 2, 3)]
    for k in range(1, 13):
        y = r1 + k - 1
        plain(ws, y, 'A', f'{k}月')
        iv = lambda col_: f'INDEX(ydd_{col_},{k + 1})'
        auto(ws, y, 'B', f'=ROUND({iv("rv1")},2)', MONEY)
        auto(ws, y, 'C', f'=ROUND({iv("rv2")},2)', MONEY)
        auto(ws, y, 'D', f'=ROUND({iv("rv1")}+{iv("rv2")}+{iv("rv3")},2)', MONEY)
        auto(ws, y, 'E', '=ROUND(' + '+'.join(iv(z) for z in costk) + ',2)', MONEY)
        auto(ws, y, 'F', f'=D{y}-E{y}', MONEY)
        auto(ws, y, 'G', f'={div(f"F{y}", f"D{y}")}', PCTZ)
        auto(ws, y, 'H', '=ROUND(' + '+'.join(iv(z) for z in feek) + ',2)', MONEY)
        auto(ws, y, 'I', f'=ROUND({iv("np")},2)', MONEY)
        mm = f'(年基序+{k})'
        auto(ws, y, 'J', f'=SUMIFS(xs_qty,xs_mi,{mm},xs_ok,1)', QTYZ)
        auto(ws, y, 'K', f'=SUMIFS(zl_qty,zl_mi,{mm},zl_ok,1)', QTYZ)
        auto(ws, y, 'L', f'=SUMIFS(ygd_ct,ygd_m,{mm})', MONEY)
    yt = r1 + 12
    plain(ws, yt, 'A', '本年累计')
    ws.cell(yt, 1).font = F_TOTAL
    for col_ in 'BCDEFHIJKL':
        total(ws, yt, col_, f'=SUMPRODUCT((ROW({col_}{r1}:{col_}{r1 + 11})-{r1 - 1}<=选月)*{col_}{r1}:{col_}{r1 + 11})',
              QTYZ if col_ in 'JK' else MONEY)
    total(ws, yt, 'G', f'={div(f"F{yt}", f"D{yt}")}', PCTZ)
    ROWS['jy_m'] = (r1, yt)
    # charts
    ch = BarChart()
    ch.type = 'col'
    ch.title = '每个月的收入（销售、租赁）'
    ch.y_axis.title = '元'
    ch.height, ch.width = 7.5, 16
    data = Reference(ws, min_col=2, max_col=3, min_row=x, max_row=r1 + 11)
    cats = Reference(ws, min_col=1, min_row=r1, max_row=r1 + 11)
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(cats)
    ws.add_chart(ch, f'N{4}')
    ln = BarChart()           # 柱状图：还没到的月份没有柱子（折线图会画成掉到 0）
    ln.type = 'col'
    ln.title = '每个月的毛利、净利润'
    ln.y_axis.title = '元'
    ln.height, ln.width = 7.5, 16
    ln.add_data(Reference(ws, min_col=6, max_col=6, min_row=x, max_row=r1 + 11), titles_from_data=True)
    ln.add_data(Reference(ws, min_col=9, max_col=9, min_row=x, max_row=r1 + 11), titles_from_data=True)
    ln.set_categories(cats)
    ws.add_chart(ln, 'N20')
    x = yt + 2
    # ---------------------------------------------------------------- ② 商品
    section(ws, x, '② 商品（本年，按销售额＋租金排）')
    x += 1
    heads(ws, x, 'A', ['商品', '单位', '销售数量', '销售额', '销售成本', '毛利', '毛利率', '出租件数', '租金', '赔偿', '收入合计', '排名'],
          height=30)
    tr_ = x + 1
    r0 = tr_ + 1
    b = Block(ws, r0, N_SP, 'AA')
    g = lambda i: i
    b.add('name', lambda i, x_: f'=INDEX(sp_name,{i})&""', GEN)
    b.add('unit', lambda i, x_: f'=INDEX(sp_unit,{i})&""', GEN)
    b.add('sq', lambda i, x_: f'=SUMIFS(xs_qty,xs_g,{i},{year_crit("xs_mi")},xs_ok,1)', QTYZ)
    b.add('sa', lambda i, x_: f'=SUMIFS(xs_amtu,xs_g,{i},{year_crit("xs_mi")},xs_ok,1)')
    b.add('sc', lambda i, x_: f'=SUMIFS(xs_cost,xs_g,{i},{year_crit("xs_mi")},xs_ok,1)')
    b.add('rq', lambda i, x_: f'=SUMIFS(zl_qty,zl_g,{i},{year_crit("zl_mi")},zl_ok,1)', QTYZ)
    b.add('ra', lambda i, x_: f'=SUMIFS(zl_amtu,zl_g,{i},{year_crit("zl_mi")},zl_ok,1)')
    b.add('rc', lambda i, x_: f'=SUMIFS(zl_compu,zl_g,{i},{year_crit("zl_mr")},zl_ok,1)')
    b.finish(lambda i, x_: (f'=IF(AND(INDEX(sp_ok,{i})=1,OR({b.c("sq", x_)}<>0,{b.c("sa", x_)}<>0,{b.c("rq", x_)}<>0,'
                            f'{b.c("ra", x_)}<>0,{b.c("rc", x_)}<>0)),1,0)'),
             lambda i, x_: f'{b.c("sa", x_)}+{b.c("ra", x_)}+{b.c("rc", x_)}')
    vis(ws, b, r0, [('A', 'name', GEN), ('B', 'unit', GEN), ('C', 'sq', QTYZ), ('D', 'sa', MONEY), ('E', 'sc', MONEY),
                    ('F', lambda y: f'D{y}-E{y}', MONEY), ('G', lambda y: div(f'D{y}-E{y}', f'D{y}'), PCTZ), ('H', 'rq', QTYZ),
                    ('I', 'ra', MONEY), ('J', 'rc', MONEY), ('K', lambda y: f'D{y}+I{y}+J{y}', MONEY),
                    ('L', lambda y: f'{y - r0 + 1}', INT)], 'L')
    ROWS['jy_sp'] = dict(tot=tr_, r0=r0, show=b.show)
    tot_row(ws, tr_, '合计', [('C', f'={b.total("sq")}', QTYZ), ('D', f'={b.total("sa")}', MONEY), ('E', f'={b.total("sc")}', MONEY),
                              ('F', f'=D{tr_}-E{tr_}', MONEY), ('G', f'={div(f"F{tr_}", f"D{tr_}")}', PCTZ),
                              ('H', f'={b.total("rq")}', QTYZ), ('I', f'={b.total("ra")}', MONEY), ('J', f'={b.total("rc")}', MONEY),
                              ('K', f'=D{tr_}+I{tr_}+J{tr_}', MONEY)])
    x = r0 + N_SP + 1
    # ---------------------------------------------------------------- ③ 客户
    n_c = 30 if not SMALL else 15
    section(ws, x, f'③ 客户（本年，按销售额＋租金排，列前 {n_c} 个）')
    x += 1
    heads(ws, x, 'A', ['客户', '销售额', '租金和赔偿', '合计', '月末应收', '月末预收', '押金（他交的）', '排名'], height=30)
    tr_ = x + 1
    r0 = tr_ + 1
    b2 = Block(ws, r0, N_DW, CL(b.ci + 1))
    b2.add('name', lambda i, x_: f'=INDEX(dw_name,{i})&""', GEN)
    b2.add('sy', lambda i, x_: f'=INDEX(wl_sy,{i + 1})')
    b2.add('ry', lambda i, x_: f'=INDEX(wl_ry,{i + 1})')
    b2.add('ar', lambda i, x_: f'=INDEX(wl_ar_m1,{i + 1})')
    b2.add('adv', lambda i, x_: f'=INDEX(wl_adv_m1,{i + 1})')
    b2.add('dep', lambda i, x_: f'=-INDEX(wl_d_m1,{i + 1})')
    b2.finish(lambda i, x_: f'=IF(AND(INDEX(dw_ok,{i})=1,INDEX(dw_type_i,{i})=1,OR({b2.c("sy", x_)}<>0,{b2.c("ry", x_)}<>0)),1,0)',
              lambda i, x_: f'{b2.c("sy", x_)}+{b2.c("ry", x_)}', show=n_c)
    vis(ws, b2, r0, [('A', 'name', GEN), ('B', 'sy', MONEY), ('C', 'ry', MONEY), ('D', lambda y: f'B{y}+C{y}', MONEY), ('E', 'ar', MONEY),
                     ('F', 'adv', MONEY), ('G', 'dep', MONEY), ('H', lambda y: f'{y - r0 + 1}', INT)], 'H')
    ROWS['jy_cu'] = dict(tot=tr_, r0=r0, show=b2.show)
    tot_row(ws, tr_, '全部客户合计', [('B', f'={b2.total("sy")}', MONEY), ('C', f'={b2.total("ry")}', MONEY),
                                    ('D', f'=B{tr_}+C{tr_}', MONEY)])
    x = r0 + n_c + 1
    # ---------------------------------------------------------------- ④ 员工
    section(ws, x, '④ 员工（本年，按业绩排）')
    x += 1
    heads(ws, x, 'A', ['员工', '板块', '销售额', '租金', '业绩合计', '提成', '提成占业绩', '排名'], height=30)
    tr_ = x + 1
    r0 = tr_ + 1
    b3 = Block(ws, r0, N_YG, CL(b2.ci + 1))
    ys = lambda col_, i: f'SUMIFS({col_},ygd_e,{i},{year_crit("ygd_m")})'
    b3.add('name', lambda i, x_: f'=INDEX(yg_name,{i})&""', GEN)
    b3.add('seg', lambda i, x_: f'={chooser(SEGS, f"MAX(1,INDEX(yg_seg_i,{i}))")}', GEN)
    b3.add('sp', lambda i, x_: '=' + ys('ygd_sp', i))
    b3.add('rp', lambda i, x_: '=' + ys('ygd_rp', i))
    b3.add('ct', lambda i, x_: '=' + ys('ygd_ct', i))
    b3.finish(lambda i, x_: f'=IF(AND(INDEX(yg_ok,{i})=1,OR({b3.c("sp", x_)}<>0,{b3.c("rp", x_)}<>0,{b3.c("ct", x_)}<>0)),1,0)',
              lambda i, x_: f'{b3.c("sp", x_)}+{b3.c("rp", x_)}')
    vis(ws, b3, r0, [('A', 'name', GEN), ('B', 'seg', GEN), ('C', 'sp', MONEY), ('D', 'rp', MONEY), ('E', lambda y: f'C{y}+D{y}', MONEY),
                     ('F', 'ct', MONEY), ('G', lambda y: div(f'F{y}', f'E{y}'), PCTZ), ('H', lambda y: f'{y - r0 + 1}', INT)], 'H')
    tot_row(ws, tr_, '合计', [('C', f'={b3.total("sp")}', MONEY), ('D', f'={b3.total("rp")}', MONEY), ('E', f'=C{tr_}+D{tr_}', MONEY),
                              ('F', f'={b3.total("ct")}', MONEY), ('G', f'={div(f"F{tr_}", f"E{tr_}")}', PCTZ)])
    end = r0 + N_YG
    widths(ws, {'A': 22, **{c_: 13 for c_ in 'BCDEFGHIJKL'}})
    ws.freeze_panes = 'B4'
    page(ws, True, None, f"'{ws.title}'!$A$1:${last}${end},'{ws.title}'!$N$1:$X$36")      # 第二页：两张图
    ROWS['jy_yg'] = dict(tot=tr_, r0=r0, show=b3.show)


# ===================================================================== 员工业绩
def build_yj(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'L'
    top(ws, '员工业绩和提成', last,
        '提成按每个业务员每个月算：销售业绩＝他销售单的金额（退货扣掉），租赁业绩＝他租出去的租金；按【录入本】基础资料③的规则'
        '（员工表填了个人比例的按个人比例）算出本月提成，月底自动计提到销售费用—提成。② 选一个员工，列出他每一笔销售、出租和这一笔分到的提成'
        '（这一笔的提成＝那个月的提成×这一笔的基数÷那个月的基数合计；阶梯是按整个月的业绩算的）。', note_h=58)
    ws['A3'] = '=报账套名&"　"&期间名'
    ws['A3'].font = F_TOTAL
    x = 4
    section(ws, x, '① 每个员工')
    x += 1
    heads(ws, x, 'A', ['员工', '板块', '本月销售额', '本月销售提成基数', '本月租金', '本月销售提成', '本月租赁提成', '本月提成合计',
                       '本年销售额', '本年租金', '本年提成合计', '提成规则（阶梯见录入本基础资料③）'], height=36)
    tr_ = x + 1
    r0 = tr_ + 1
    b = Block(ws, r0, N_YG, 'AA')
    mi_ = lambda col_, i: f'IF(凭月=0,0,INDEX({col_},({i}-1)*{N_MON}+凭月))'
    ys = lambda col_, i: f'SUMIFS({col_},ygd_e,{i},{year_crit("ygd_m")})'
    b.add('name', lambda i, x_: f'=INDEX(yg_name,{i})&""', GEN)
    b.add('seg', lambda i, x_: f'={chooser(SEGS, f"MAX(1,INDEX(yg_seg_i,{i}))")}', GEN)
    for k_, col_ in (('sp', 'ygd_sp'), ('sb', 'ygd_sb'), ('rp', 'ygd_rp'), ('cs', 'ygd_cs'), ('cr', 'ygd_cr'), ('ct', 'ygd_ct')):
        b.add(k_, lambda i, x_, col_=col_: '=' + mi_(col_, i))
    for k_, col_ in (('ysp', 'ygd_sp'), ('yrp', 'ygd_rp'), ('yct', 'ygd_ct')):
        b.add(k_, lambda i, x_, col_=col_: '=' + ys(col_, i))
    def rule(s_, label_, bases, ucol):
        how = (f'IF(报方式{s_}=1,{chooser(bases, "报基数" + s_)}&"×"&TEXT(报比例{s_},"0.0%"),'
               f'{chooser(bases, "报基数" + s_)}&"·"&{chooser(COMM_MODES, "报方式" + s_)})')
        return (f'IF(INDEX({ucol},{{i}})>=0,"{label_} "&{chooser(bases, "报基数" + s_)}&"×"&TEXT(INDEX({ucol},{{i}}),"0.0%")&"（个人比例）",'
                f'"{label_} "&{how})')
    rule_s = rule('s', '销售', COMM_BASE_S, 'yg_rs_u')
    rule_r = rule('r', '租赁', COMM_BASE_R, 'yg_rr_u')
    b.add('rule', lambda i, x_: '=' + rule_s.format(i=i) + '&"；"&' + rule_r.format(i=i), GEN)
    b.finish(lambda i, x_: f'=IF(INDEX(yg_ok,{i})=1,1,0)')
    vis(ws, b, r0, [('A', 'name', GEN), ('B', 'seg', GEN), ('C', 'sp', MONEY), ('D', 'sb', MONEY), ('E', 'rp', MONEY), ('F', 'cs', MONEY),
                    ('G', 'cr', MONEY), ('H', 'ct', MONEY), ('I', 'ysp', MONEY), ('J', 'yrp', MONEY), ('K', 'yct', MONEY),
                    ('L', 'rule', GEN)], 'L')
    tot_row(ws, tr_, '合计', [(c_, f'={b.total(k_)}', MONEY) for c_, k_ in zip('CDEFGHIJK', ['sp', 'sb', 'rp', 'cs', 'cr', 'ct', 'ysp',
                                                                                            'yrp', 'yct'])])
    ROWS['yj_tot'] = tr_
    x = r0 + N_YG + 1
    # ---------------------------------------------------------------- ② 选一个员工
    section(ws, x, '② 选一个员工看每一笔（黄格空着＝第一个员工）')
    x += 1
    label(ws, f'A{x}', '员工')
    sel(ws, f'B{x}')
    label(ws, f'C{x}', '期间')
    sel(ws, f'D{x}')
    dv = DataValidation(type='list', formula1='"本月,本年"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f'D{x}')
    dvy = DataValidation(type='list', formula1=f'=$AA${r0}:$AA${r0 + N_YG - 1}', allow_blank=True)
    ws.add_data_validation(dvy)
    dvy.add(f'B{x}')
    sel_row = x
    # 选的员工、期间
    E_ = f'$P${x}'
    helper(ws, x, 'O', '员工序')
    helper(ws, x, 'P', (f'=IF(TRIM(B{x}&"")="",IFERROR(INDEX({b.rng("idx")},1),0),'
                        f'IFERROR(MATCH(TRIM(B{x}&""),yg_name,0),0))'), INT)
    helper(ws, x, 'Q', '期间起')
    helper(ws, x, 'R', f'=IF(D{x}="本年",年起序,凭月)', INT)
    helper(ws, x, 'S', '期间止')
    helper(ws, x, 'T', '=IF(D{0}="本年",末序,凭月)'.format(x), INT)
    lo, hi = f'$R${x}', f'$T${x}'
    ws[f'E{x}'] = (f'=IF({E_}=0,"没有这个员工",INDEX(yg_name,{E_})&"　"&IF(D{x}="本年","本年（1～"&选月&"月）",期间名)'
                   f'&"　提成规则："&IF({E_}=0,"",INDEX({b.rng("rule")},{E_})))')
    ws[f'E{x}'].font = F_TOTAL
    for c_ in 'OPQRST':
        ws.column_dimensions[c_].hidden = True
    x += 2
    # 销售明细
    ka, kb_ = f'{E_}*1000+{lo}', f'{E_}*1000+{hi}'
    for blk, (title_, pre, extra_hdr) in enumerate((('销售', 'xs', '金额'), ('出租', 'zl', '租金'))):
        section(ws, x, f'②-{blk + 1} {title_}（最多列 {N_DET} 笔）')
        x += 1
        hdr = ['日期', '单号', '客户', '演出场次', '商品', '数量', extra_hdr, '提成基数', '这一笔的提成']
        heads(ws, x, 'A', hdr, height=30)
        tr2 = x + 1
        d0 = tr2 + 1
        rn = f'{pre}_rn'
        for k in range(1, N_DET + 1):
            y = d0 + k - 1
            prev = '1' if k == 1 else f'$N{y - 1}'
            helper(ws, y, 'N', (f'=IF(OR({E_}=0,{lo}<1),0,IF(AND({k}>1,{prev}=0),0,_xlfn.MINIFS({rn},{pre}_ek,">="&{ka},'
                                f'{pre}_ek,"<="&{kb_},{rn},">"&{prev})))'), INT)
            j = f'MAX(1,$N{y}-1)'
            iv = lambda col_: f'INDEX({pre}_{col_},{j})'
            on = f'$N{y}=0'
            base = iv('cb') if pre == 'xs' else iv('amtu')
            mon = iv('mi')
            sb = f'INDEX(ygd_{"sb" if pre == "xs" else "rp"},({E_}-1)*{N_MON}+{mon})'
            cm = f'INDEX(ygd_{"cs" if pre == "xs" else "cr"},({E_}-1)*{N_MON}+{mon})'
            row_ = [('A', f'=IF({on},"",{iv("du")})', DATE), ('B', f'=IF({on},"",{iv("no")}&"")', GEN),
                    ('C', f'=IF({on},"",IF({iv("p")}>0,INDEX(dw_name,{iv("p")})&"",""))', GEN), ('D', f'=IF({on},"",{iv("event")}&"")', GEN),
                    ('E', f'=IF({on},"",INDEX(sp_name,MAX(1,{iv("g")}))&"")', GEN), ('F', f'=IF({on},"",{iv("qty")})', QTYZ),
                    ('G', f'=IF({on},"",{iv("amtu")})', MONEY), ('H', f'=IF({on},"",{base})', MONEY),
                    ('I', f'=IF({on},"",IF(ABS({sb})<0.005,0,ROUND({cm}*{base}/{sb},2)))', MONEY)]
            for col_, f, fmt in row_:
                c = auto(ws, y, col_, f, fmt)
                c.fill = PatternFill(fill_type=None)
                c.border = NO_BORDER
        ws.column_dimensions['N'].hidden = True
        lined(ws, 'A', d0, d0 + N_DET - 1, 'A', 'I')
        rr = f'{d0}:{d0 + N_DET - 1}'
        tot_row(ws, tr2, '合计（列出的）', [('F', f'=SUM(F{d0}:F{d0 + N_DET - 1})', QTYZ), ('G', f'=SUM(G{d0}:G{d0 + N_DET - 1})', MONEY),
                                          ('H', f'=SUM(H{d0}:H{d0 + N_DET - 1})', MONEY), ('I', f'=SUM(I{d0}:I{d0 + N_DET - 1})', MONEY)])
        cnt = f'COUNTIFS({pre}_ek,">="&{ka},{pre}_ek,"<="&{kb_})'
        ws[f'K{tr2}'] = f'=IF(AND({E_}>0,{lo}>=1,{cnt}>{N_DET}),"一共 "&{cnt}&" 笔，只列了前 {N_DET} 笔（合计按全部算在上面①）","")'
        ws[f'K{tr2}'].font = F_WARN
        ROWS[f'yj_{pre}'] = (tr2, d0)
        x = d0 + N_DET + 1
    ROWS['yj_sel'] = sel_row
    widths(ws, {'A': 14, 'B': 16, 'C': 16, 'D': 22, 'E': 16, 'F': 11, 'G': 13, 'H': 13, 'I': 13, 'J': 13, 'K': 13, 'L': 46})
    ws.freeze_panes = 'C4'
    page(ws, True, None, f"'{ws.title}'!$A$1:${last}${x}")
    ROWS['yj'] = dict(tot=tr_, r0=r0, show=b.show)


# ===================================================================== 工资汇总
def build_gzh(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'Q'
    top(ws, '工资汇总', last, '首页选的月份：每个员工工资表的工资、报表本自动算的提成、本月已发（资金台账「发工资」）和月末还欠他的（应付职工薪酬）。'
                           '实发合计＝工资表的实发＋提成；人工成本＝应发合计＋社保公司。', note_h=40)
    ws['A3'] = '=报账套名&"　"&期间名'
    ws['A3'].font = F_TOTAL
    x = 4
    hdr = ['员工', '板块', '基本工资', '补贴加班', '奖金', '提成调整', '扣款', '工资表应发', '自动提成', '应发合计', '社保个人', '个税',
           '实发合计', '社保公司', '人工成本', '本月已发', '月末还欠']
    heads(ws, x, 'A', hdr, height=36)
    tr_ = x + 1
    r0 = tr_ + 1
    b = Block(ws, r0, N_YG, 'AA')
    key = lambda i: f'{i}*1000+凭月'
    gs = lambda col_, i: f'IF(凭月=0,0,SUMIF(gz_ek,{key(i)},{col_}))'
    b.add('name', lambda i, x_: f'=INDEX(yg_name,{i})&""', GEN)
    b.add('seg', lambda i, x_: f'={chooser(SEGS, f"MAX(1,INDEX(yg_seg_i,{i}))")}', GEN)
    for k_ in ('base', 'allow', 'bonus', 'cadj', 'ded', 'gross', 'ssp', 'tax', 'net', 'ssc'):
        b.add(k_, lambda i, x_, k_=k_: '=' + gs(f'gz_{k_}', i))
    b.add('ct', lambda i, x_: f'=IF(凭月=0,0,INDEX(ygd_ct,({i}-1)*{N_MON}+凭月))')
    b.add('paid', lambda i, x_: f'=IF(凭月=0,0,SUMIFS(zj_aB,zj_kB,{K["pay"] * E4}+{i},zj_mi,凭月))')
    pay_slots = [('zj', 'B', 'mi'), ('gz', 'B', 'mi')]
    upto_m1 = ['">=1"', '"<="&末序']

    def owe(i, x_):
        paid_sum = slot_sum([f'{K["pay"] * E4 + i}'], upto_m1, slots=pay_slots)
        return f'=N(INDEX(yg_w0,{i}))-IF(末序<1,0,{paid_sum}-SUMIFS(ygd_ct,ygd_e,{i},ygd_m,">=1",ygd_m,"<="&末序))'
    b.add('owe', owe)
    b.finish(lambda i, x_: (f'=IF(AND(INDEX(yg_ok,{i})=1,OR({b.c("gross", x_)}<>0,{b.c("ct", x_)}<>0,{b.c("paid", x_)}<>0,'
                            f'ABS({b.c("owe", x_)})>0.005)),1,0)'))
    specs = [('A', 'name', GEN), ('B', 'seg', GEN), ('C', 'base', MONEY), ('D', 'allow', MONEY), ('E', 'bonus', MONEY), ('F', 'cadj', MONEY),
             ('G', 'ded', MONEY), ('H', 'gross', MONEY), ('I', 'ct', MONEY), ('J', lambda y: f'H{y}+I{y}', MONEY), ('K', 'ssp', MONEY),
             ('L', 'tax', MONEY), ('M', lambda y: f'{b.val("net", y)}+I{y}', MONEY), ('N', 'ssc', MONEY),
             ('O', lambda y: f'J{y}+N{y}', MONEY), ('P', 'paid', MONEY), ('Q', 'owe', MONEY)]
    vis(ws, b, r0, specs, 'Q')
    tl = []
    for col_, what, fmt in specs[2:]:
        if callable(what):
            tl.append((col_, f'=SUM({col_}{r0}:{col_}{r0 + N_YG - 1})', fmt))
        else:
            tl.append((col_, f'={b.total(what)}', fmt))
    tot_row(ws, tr_, '合计', tl)
    x = r0 + N_YG + 1
    plain(ws, x, 'A', '核对：月末还欠合计－资产负债表应付职工薪酬（0 才对）')
    auto(ws, x, 'Q', f"=ROUND(Q{tr_}-{bsc('pay')},2)", MONEY)
    ROWS['gzh_chk'] = x
    widths(ws, {'A': 14, 'B': 8, **{c_: 12 for c_ in 'CDEFGHIJKLMNOPQ'}})
    ws.freeze_panes = 'B5'
    page(ws, True, '4:4', f"'{ws.title}'!$A$1:${last}${x}")
    ROWS['gzh'] = dict(tot=tr_, r0=r0, show=b.show)


# ===================================================================== 进销存
def build_jxc(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'Q'
    top(ws, '进销存（每个商品，月末一次加权平均）', last,
        '首页选的月份：每个商品月初、本月进货、销售、调整（盘盈盘亏、报损、赠送、领用）、转资产（拿去出租的转租赁用品）、月末。加权平均单价＝'
        '(月初金额＋本月进货金额)÷(月初数量＋本月进货数量)，销售成本、调整、转资产都按这个单价；每一行的成本四舍五入，跟按月算的差几分记存货尾差。',
        note_h=48)
    ws['A3'] = '=报账套名&"　"&期间名'
    ws['A3'].font = F_TOTAL
    x = 4
    hdr = ['商品', '单位', '月初数量', '月初金额', '进货数量', '进货金额', '销售数量', '销售成本', '调整数量', '调整金额', '转资产数量',
           '转资产金额', '月末数量', '月末金额', '加权平均单价', '本年销售数量', '本年销售成本']
    heads(ws, x, 'A', hdr, height=36)
    tr_ = x + 1
    r0 = tr_ + 1
    b = Block(ws, r0, N_SP, 'AA')
    ix = lambda i: f'({i}-1)*{N_MON}+凭月'
    cv = lambda col_, i: f'IF(凭月=0,0,INDEX(chd_{col_},{ix(i)}))'
    b.add('name', lambda i, x_: f'=INDEX(sp_name,{i})&""', GEN)
    b.add('unit', lambda i, x_: f'=INDEX(sp_unit,{i})&""', GEN)
    for k_, f in (('oq', 'oq'), ('ov', 'ov'), ('pq', 'pq'), ('pv', 'pv'), ('sq', 'sq'), ('sva', 'sva'), ('zq', 'zq'), ('zv', 'zv'),
                  ('cq', 'cq'), ('cv', 'cv'), ('u', 'u')):
        b.add(k_, lambda i, x_, f=f: '=' + cv(f, i), '0.0000' if f == 'u' else (QTYZ if f.endswith('q') else MONEY))
    b.add('aq', lambda i, x_: f'=IF(凭月=0,0,INDEX(chd_qU,{ix(i)})+INDEX(chd_qT,{ix(i)}))', QTYZ)
    b.add('av', lambda i, x_: f'=IF(凭月=0,0,INDEX(chd_tva,{ix(i)})+INDEX(chd_vT,{ix(i)}))')
    b.add('ysq', lambda i, x_: f'=SUMIFS(chd_sq,chd_g,{i},{year_crit("chd_m")})', QTYZ)
    b.add('ysv', lambda i, x_: f'=SUMIFS(chd_sva,chd_g,{i},{year_crit("chd_m")})')
    b.finish(lambda i, x_: (f'=IF(AND(INDEX(sp_ok,{i})=1,OR({b.c("oq", x_)}<>0,{b.c("ov", x_)}<>0,{b.c("pq", x_)}<>0,{b.c("sq", x_)}<>0,'
                            f'{b.c("aq", x_)}<>0,{b.c("zq", x_)}<>0,{b.c("cq", x_)}<>0,{b.c("cv", x_)}<>0,{b.c("ysq", x_)}<>0)),1,0)'))
    specs = [('A', 'name', GEN), ('B', 'unit', GEN), ('C', 'oq', QTYZ), ('D', 'ov', MONEY), ('E', 'pq', QTYZ), ('F', 'pv', MONEY),
             ('G', 'sq', QTYZ), ('H', 'sva', MONEY), ('I', 'aq', QTYZ), ('J', 'av', MONEY), ('K', 'zq', QTYZ), ('L', 'zv', MONEY),
             ('M', 'cq', QTYZ), ('N', 'cv', MONEY), ('O', 'u', '#,##0.0000'), ('P', 'ysq', QTYZ), ('Q', 'ysv', MONEY)]
    vis(ws, b, r0, specs, 'Q')
    tot_row(ws, tr_, '合计', [(col_, f'={b.total(k_)}', fmt) for col_, k_, fmt in specs[2:] if k_ != 'u'])
    x = r0 + N_SP + 1
    plain(ws, x, 'A', '本月存货尾差（每一行成本四舍五入的差，记主营业务成本—销售）')
    auto(ws, x, 'N', '=IF(凭月=0,0,ROUND(SUMIFS(chd_td,chd_m,凭月),2))', MONEY)
    x += 1
    plain(ws, x, 'A', '核对：月末金额合计－资产负债表存货（0 才对）')
    auto(ws, x, 'N', f"=IF(凭月=0,0,ROUND(N{tr_}-{bsc('inv')},2))", MONEY)
    ROWS['jxc_chk'] = x
    widths(ws, {'A': 18, 'B': 6, **{c_: 12 for c_ in 'CDEFGHIJKLMNOPQ'}})
    ws.freeze_panes = 'C5'
    page(ws, True, '4:4', f"'{ws.title}'!$A$1:${last}${x}")
    ROWS['jxc'] = dict(tot=tr_, r0=r0, show=b.show)


# ===================================================================== 租赁汇总
def build_zlh(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'L'
    top(ws, '租赁汇总', last, '① 每个商品：月末的租赁用品数量（【资产登记】类别＝租赁用品、填了租赁品种的，处置的扣掉），本月、本年的出租件数、租金、'
                            '归还、损坏丢失、赔偿，月末还在外面没还的件数；② 月末还没还的租赁单。', note_h=40)
    ws['A3'] = '=报账套名&"　"&期间名'
    ws['A3'].font = F_TOTAL
    x = 4
    section(ws, x, '① 每个商品')
    x += 1
    hdr = ['商品', '租赁用品数量（月末）', '本月出租件数', '本月租金', '本月归还件数', '本月损坏丢失', '本月赔偿', '月末没还的件数',
           '在外比例', '本年出租件数', '本年租金', '本年赔偿']
    heads(ws, x, 'A', hdr, height=36)
    tr_ = x + 1
    r0 = tr_ + 1
    b = Block(ws, r0, N_SP, 'AA')
    m_ = lambda col_, mcol, i: f'IF(凭月=0,0,SUMIFS(zl_{col_},zl_g,{i},zl_{mcol},凭月,zl_ok,1))'
    y_ = lambda col_, mcol, i: f'SUMIFS(zl_{col_},zl_g,{i},{year_crit("zl_" + mcol)},zl_ok,1)'
    b.add('name', lambda i, x_: f'=INDEX(sp_name,{i})&""', GEN)
    b.add('pool', lambda i, x_: f'=SUMIFS(zc_pool,zc_g,{i})', QTYZ)
    b.add('q', lambda i, x_: '=' + m_('qty', 'mi', i), QTYZ)
    b.add('a', lambda i, x_: '=' + m_('amtu', 'mi', i))
    b.add('rq', lambda i, x_: '=' + m_('rq', 'mr', i), QTYZ)
    b.add('lq', lambda i, x_: '=' + m_('lq', 'mr', i), QTYZ)
    b.add('cp', lambda i, x_: '=' + m_('compu', 'mr', i))
    b.add('out', lambda i, x_: f'=SUMIFS(zl_out,zl_g,{i})', QTYZ)
    b.add('yq', lambda i, x_: '=' + y_('qty', 'mi', i), QTYZ)
    b.add('ya', lambda i, x_: '=' + y_('amtu', 'mi', i))
    b.add('yc', lambda i, x_: '=' + y_('compu', 'mr', i))
    b.finish(lambda i, x_: (f'=IF(AND(INDEX(sp_ok,{i})=1,OR({b.c("pool", x_)}<>0,{b.c("q", x_)}<>0,{b.c("rq", x_)}<>0,'
                            f'{b.c("out", x_)}<>0,{b.c("yq", x_)}<>0)),1,0)'))
    specs = [('A', 'name', GEN), ('B', 'pool', QTYZ), ('C', 'q', QTYZ), ('D', 'a', MONEY), ('E', 'rq', QTYZ), ('F', 'lq', QTYZ),
             ('G', 'cp', MONEY), ('H', 'out', QTYZ), ('I', lambda y: div(f'H{y}', f'B{y}'), PCTZ), ('J', 'yq', QTYZ), ('K', 'ya', MONEY),
             ('L', 'yc', MONEY)]
    vis(ws, b, r0, specs, 'L')
    tl = [(col_, f'={b.total(k_)}', fmt) for col_, k_, fmt in specs[1:] if not callable(k_)]
    tl.append(('I', f'={div(f"H{tr_}", f"B{tr_}")}', PCTZ))
    tot_row(ws, tr_, '合计', tl)
    x = r0 + N_SP + 1
    # ---------------------------------------------------------------- ② 没还的
    section(ws, x, f'② 月末还没还的租赁单（最多列 {N_DET} 笔）')
    x += 1
    heads(ws, x, 'A', ['出租日期', '单号', '客户', '演出场次', '商品', '没还件数', '租金', '已经租出天数', '他的押金余额', '业务员'], height=30)
    d0 = x + 1
    for k in range(1, N_DET + 1):
        y = d0 + k - 1
        prev = '1' if k == 1 else f'$N{y - 1}'
        helper(ws, y, 'N', (f'=IF(末序<1,0,IF(AND({k}>1,{prev}=0),0,_xlfn.MINIFS(zl_rn,zl_out,">0",zl_rn,">"&{prev})))'), INT)
        j = f'MAX(1,$N{y}-1)'
        iv = lambda col_: f'INDEX(zl_{col_},{j})'
        on = f'$N{y}=0'
        row_ = [('A', f'=IF({on},"",{iv("du")})', DATE), ('B', f'=IF({on},"",{iv("no")}&"")', GEN),
                ('C', f'=IF({on},"",IF({iv("p")}>0,INDEX(dw_name,{iv("p")})&"",""))', GEN), ('D', f'=IF({on},"",{iv("event")}&"")', GEN),
                ('E', f'=IF({on},"",INDEX(sp_name,MAX(1,{iv("g")}))&"")', GEN), ('F', f'=IF({on},"",{iv("out")})', QTYZ),
                ('G', f'=IF({on},"",{iv("amtu")})', MONEY), ('H', f'=IF({on},"",月末日-{iv("du")})', INT),
                ('I', f'=IF({on},"",IF({iv("p")}>0,-INDEX(wl_d_m1,{iv("p")}+1),0))', MONEY),
                ('J', f'=IF({on},"",IF({iv("e")}>0,INDEX(yg_name,{iv("e")})&"",""))', GEN)]
        for col_, f, fmt in row_:
            c = auto(ws, y, col_, f, fmt)
            c.fill = PatternFill(fill_type=None)
            c.border = NO_BORDER
    ws.column_dimensions['N'].hidden = True
    lined(ws, 'A', d0, d0 + N_DET - 1, 'A', 'J')
    ROWS['zlh_list'] = d0
    widths(ws, {'A': 16, 'B': 13, 'C': 16, 'D': 14, 'E': 16, 'F': 12, 'G': 12, 'H': 12, 'I': 12, 'J': 12, 'K': 12, 'L': 12})
    page(ws, True, None, f"'{ws.title}'!$A$1:${last}${d0 + N_DET - 1}")
    ROWS['zlh'] = dict(tot=tr_, r0=r0, show=b.show)


# ===================================================================== 往来余额
def build_wl(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'O'
    top(ws, '往来余额', last, '首页选的月份月底：每个往来单位的货款余额（客户正＝应收、负＝预收；供应商正＝预付、负＝应付）、他交的租赁押金、'
                            '其他往来（正＝他欠我们）、借款（我们欠他的）。逾期＝应收里超过账期（往来单位的账期，空＝基础资料的默认账期）还没收的部分。',
        note_h=48)
    ws['A3'] = '=报账套名&"　"&TEXT(月末日,"yyyy年m月d日")'
    ws['A3'].font = F_TOTAL
    x = 4
    hdr = ['往来单位', '类型', '年初货款余额', '本年销售和租金', '本月收(+)付(−)款', '应收', '预收', '应付', '预付', '押金（他交的）',
           '其他往来', '借款（欠他的）', '账期天数', '逾期', '最后一笔业务']
    heads(ws, x, 'A', hdr, height=36)
    tr_ = x + 1
    r0 = tr_ + 1
    n = N_DW + 1
    b = Block(ws, r0, n, 'AA')
    w = lambda col_, i: f'INDEX(wl_{col_},{i})'          # i 是往来底稿的行（1＝没有往来单位的，往来单位 p 是 p+1）
    b.add('name', lambda i, x_: '="（没有往来单位的）"' if i == 1 else f'=INDEX(dw_name,{i - 1})&""', GEN)
    b.add('type', lambda i, x_: '=""' if i == 1 else f'={chooser(DW_TYPES, f"MAX(1,INDEX(dw_type_i,{i - 1}))")}', GEN)
    b.add('hy0', lambda i, x_: '=' + w('h_y0', i))
    b.add('biz', lambda i, x_: f'={w("sy", i)}+{w("ry", i)}')
    b.add('cm', lambda i, x_: f'=-{w("cm", i)}')
    for k_ in ('ar', 'adv', 'ap', 'pre'):
        b.add(k_, lambda i, x_, k_=k_: '=' + w(f'{k_}_m1', i))
    b.add('dep', lambda i, x_: f'=-{w("d_m1", i)}')
    b.add('o', lambda i, x_: '=' + w('o_m1', i))
    b.add('ln', lambda i, x_: f'=-{w("l_m1", i)}')
    b.add('days', lambda i, x_: '=0' if i == 1 else f'=IF(N(INDEX(dw_days,{i - 1}))>0,N(INDEX(dw_days,{i - 1})),报默认账期)', INT)
    recent = lambda i, x_: (f'SUMIFS(xs_amtu,xs_p,{i - 1},xs_du,">"&(月末日-{b.c("days", x_)}),xs_du,"<="&月末日,xs_ok,1)'
                            f'+SUMIFS(zl_amtu,zl_p,{i - 1},zl_du,">"&(月末日-{b.c("days", x_)}),zl_du,"<="&月末日,zl_ok,1)'
                            f'+SUMIFS(zl_compu,zl_p,{i - 1},zl_rdu,">"&(月末日-{b.c("days", x_)}),zl_rdu,"<="&月末日,zl_ok,1)')
    b.add('od', lambda i, x_: '=0' if i == 1 else f'=IF({b.c("ar", x_)}<=0,0,MAX(0,{b.c("ar", x_)}-({recent(i, x_)})))')
    b.add('last', lambda i, x_: ('=0' if i == 1 else
                                 f'=MAX(_xlfn.MAXIFS(xs_du,xs_p,{i - 1},xs_ok,1,xs_du,"<="&月末日),'
                                 f'_xlfn.MAXIFS(zl_du,zl_p,{i - 1},zl_ok,1,zl_du,"<="&月末日))'), DATE)
    nz = lambda x_: ','.join(f'ABS({b.c(k_, x_)})>0.005' for k_ in ('hy0', 'biz', 'cm', 'ar', 'adv', 'ap', 'pre', 'dep', 'o', 'ln'))
    b.finish(lambda i, x_: (f'=IF(OR({nz(x_)}),1,0)' if i == 1 else f'=IF(AND(INDEX(dw_ok,{i - 1})=1,OR({nz(x_)})),1,0)'))
    specs = [('A', 'name', GEN), ('B', 'type', GEN), ('C', 'hy0', MONEY), ('D', 'biz', MONEY), ('E', 'cm', MONEY), ('F', 'ar', MONEY),
             ('G', 'adv', MONEY), ('H', 'ap', MONEY), ('I', 'pre', MONEY), ('J', 'dep', MONEY), ('K', 'o', MONEY), ('L', 'ln', MONEY),
             ('M', 'days', INT), ('N', 'od', MONEY), ('O', lambda y: f'IF({b.val("last", y)}=0,"",{b.val("last", y)})', DATE)]
    vis(ws, b, r0, specs, 'O')
    tot_row(ws, tr_, '合计', [(col_, f'={b.total(k_)}', MONEY) for col_, k_, fmt in specs[2:] if not callable(k_) and k_ != 'days'])
    x = r0 + n + 1
    plain(ws, x, 'A', '核对：应收－预收－应付＋预付合计（货款）－资产负债表（0 才对）')
    auto(ws, x, 'F', f"=ROUND(F{tr_}-G{tr_}-H{tr_}+I{tr_}-({bsc('ar')}+{bsc('pre')}-{bsc('ap')}-{bsc('adv')}),2)", MONEY)
    ROWS['wl_chk'] = x
    cf_bad(ws, f'N{r0}:N{r0 + n - 1}', f'N(N{r0})>0.005')
    widths(ws, {'A': 22, 'B': 8, **{c_: 13 for c_ in 'CDEFGHIJKLN'}, 'M': 9, 'O': 13})
    ws.freeze_panes = 'B5'
    page(ws, True, '4:4', f"'{ws.title}'!$A$1:${last}${x}")
    ROWS['wl'] = dict(tot=tr_, r0=r0, show=b.show)


# ===================================================================== 资金汇总
def build_zjh(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'I'
    top(ws, '资金汇总', last, '① 每个资金账户：年初、月初、本月收入、支出（内部转账也算）、月末、本年收入支出；② 选一个账户看这个月每一笔和余额。'
                            '老板个人卡是负数＝公司欠他的（资产负债表算其他应付）。', note_h=40)
    ws['A3'] = '=报账套名&"　"&期间名'
    ws['A3'].font = F_TOTAL
    x = 4
    section(ws, x, '① 每个账户')
    x += 1
    heads(ws, x, 'A', ['账户', '类型', '年初余额', '月初余额', '本月收入', '本月支出', '月末余额', '本年收入', '本年支出'], height=30)
    tr_ = x + 1
    r0 = tr_ + 1
    b = Block(ws, r0, N_ACC, 'AA')
    z = lambda col_, i: f'INDEX(zh_{col_},{i})'
    b.add('name', lambda i, x_: f'=INDEX(ac_name,{i})&""', GEN)
    b.add('type', lambda i, x_: f'={chooser(ACC_TYPES, f"MAX(1,INDEX(ac_t,{i}))")}', GEN)
    for k_, col_ in (('y0', 'b_y0'), ('m0', 'b_m0'), ('im', 'im'), ('om', 'om'), ('m1', 'b_m1'), ('iy', 'iy'), ('oy', 'oy')):
        b.add(k_, lambda i, x_, col_=col_: '=' + z(col_, i))
    b.finish(lambda i, x_: f'=IF(INDEX(ac_ok,{i})=1,1,0)')
    specs = [('A', 'name', GEN), ('B', 'type', GEN), ('C', 'y0', MONEY), ('D', 'm0', MONEY), ('E', 'im', MONEY), ('F', 'om', MONEY),
             ('G', 'm1', MONEY), ('H', 'iy', MONEY), ('I', 'oy', MONEY)]
    vis(ws, b, r0, specs, 'I')
    tot_row(ws, tr_, '合计', [(col_, f'={b.total(k_)}', MONEY) for col_, k_, fmt in specs[2:]])
    ROWS['zjh_tot'] = tr_
    x = r0 + N_ACC + 1
    plain(ws, x, 'A', '核对：月末余额合计－现金流量表期末现金（0 才对）')
    auto(ws, x, 'G', f"=ROUND(G{tr_}-'{XL}'!B{ROWS['xl']['end']},2)", MONEY)
    ROWS['zjh_chk'] = x
    x += 2
    # ---------------------------------------------------------------- ② 选一个账户
    section(ws, x, f'② 选一个账户看这个月每一笔（黄格空着＝第一个账户；最多列 {N_DET} 笔）')
    x += 1
    label(ws, f'A{x}', '账户')
    sel(ws, f'B{x}')
    dva = DataValidation(type='list', formula1=f'=$AA${r0}:$AA${r0 + N_ACC - 1}', allow_blank=True)
    ws.add_data_validation(dva)
    dva.add(f'B{x}')
    A_ = f'$L${x}'
    helper(ws, x, 'K', '账户序')
    helper(ws, x, 'L', f'=IF(TRIM(B{x}&"")="",IFERROR(INDEX({b.rng("idx")},1),0),IFERROR(MATCH(TRIM(B{x}&""),ac_name,0),0))', INT)
    ws[f'C{x}'] = f'=IF({A_}=0,"没有这个账户",INDEX(ac_name,{A_})&"　"&期间名&"　月初余额 "&TEXT(INDEX(zh_b_m0,{A_}),"#,##0.00"))'
    ws[f'C{x}'].font = F_TOTAL
    x += 1
    heads(ws, x, 'A', ['日期', '凭证号', '摘要', '收支类别', '往来单位、员工、对方账户', '收入', '支出', '余额'], height=30)
    d0 = x + 1
    for k in range(1, N_DET + 1):
        y = d0 + k - 1
        prev = '1' if k == 1 else f'$N{y - 1}'
        cond = f'_xlfn.MINIFS(zj_rn,zj_acc_i,{A_},zj_mi,凭月,zj_ok,1,zj_rn,">"&{prev})'
        cond2 = f'_xlfn.MINIFS(zj_rn,zj_pe,{A_},zj_mi,凭月,zj_ok,1,zj_rn,">"&{prev})'
        helper(ws, y, 'M', f'=IF(OR({A_}=0,凭月=0),0,IF(AND({k}>1,{prev}=0),0,{cond}))', INT)
        helper(ws, y, 'N', (f'=IF(OR({A_}=0,凭月=0),0,IF(AND({k}>1,{prev}=0),0,IF($M{y}=0,{cond2},IF({cond2}=0,$M{y},'
                            f'MIN($M{y},{cond2})))))'), INT)
        j = f'MAX(1,$N{y}-1)'
        iv = lambda col_: f'INDEX(zj_{col_},{j})'
        on = f'$N{y}=0'
        amt = f'IF({iv("acc_i")}={A_},{iv("net")},-{iv("net")})'
        who = (f'IF({iv("p")}>0,INDEX(dw_name,{iv("p")})&"",IF({iv("e")}>0,INDEX(yg_name,{iv("e")})&"",'
               f'IF({iv("pe")}>0,"转"&IF({iv("acc_i")}={A_},"出到 "&INDEX(ac_name,{iv("pe")}),"入自 "&INDEX(ac_name,{iv("acc_i")})),"")))')
        row_ = [('A', f'=IF({on},"",{iv("du")})', DATE), ('B', f'=IF({on},"","记-"&TEXT({iv("vr")},"000"))', GEN),
                ('C', f'=IF({on},"",{iv("memo")}&"")', GEN), ('D', f'=IF({on},"",IF({iv("cat_i")}>0,INDEX(lb_name,{iv("cat_i")})&"",""))', GEN),
                ('E', f'=IF({on},"",{who})', GEN), ('F', f'=IF({on},"",MAX(0,{amt}))', MONEY), ('G', f'=IF({on},"",MAX(0,-{amt}))', MONEY),
                ('H', (f'=IF({on},"",{"INDEX(zh_b_m0," + A_ + ")" if k == 1 else f"H{y - 1}"}+F{y}-G{y})'), MONEY)]
        for col_, f, fmt in row_:
            c = auto(ws, y, col_, f, fmt)
            c.fill = PatternFill(fill_type=None)
            c.border = NO_BORDER
    for c_ in 'KLMN':
        ws.column_dimensions[c_].hidden = True
    lined(ws, 'A', d0, d0 + N_DET - 1, 'A', 'H')
    ROWS['zjh_list'] = d0
    widths(ws, {'A': 13, 'B': 9, 'C': 30, 'D': 16, 'E': 24, 'F': 13, 'G': 13, 'H': 14, 'I': 13})
    page(ws, True, None, f"'{ws.title}'!$A$1:${last}${d0 + N_DET - 1}")
    ROWS['zjh'] = dict(tot=tr_, r0=r0, show=b.show)


# ===================================================================== 费用明细
def build_fym(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'R'
    top(ws, '费用明细（按收支类别，每个月）', last, '首页选的那一年每个月：资金台账直接收付的费用、收入（按付款日期），费用登记的（分摊的按每个月摊到的）。'
                                             '收入类别也是正数。下面另列工资表、提成、折旧（不在收支类别里）。本年累计＝1 月到选的月份。', note_h=40)
    ws['A3'] = '=报账套名&"　"&选年&"年"'
    ws['A3'].font = F_TOTAL
    x = 4
    heads(ws, x, 'A', ['收支类别', '类型', '利润表项目'] + [f'{k}月' for k in range(1, 13)] + ['本年累计', '全年'], height=30)
    tr_ = x + 1
    r0 = tr_ + 1
    b = Block(ws, r0, N_CAT, 'AA')
    b.add('name', lambda i, x_: f'=INDEX(lb_name,{i})&""', GEN)
    b.add('ct', lambda i, x_: f'=INDEX(lb_ct,{i})', INT)
    b.add('pl', lambda i, x_: f'=IF(INDEX(lb_plc,{i})>0,{chooser(PL_ITEMS, f"INDEX(lb_plc,{i})")},"")', GEN)

    def mv(i, x_, k):
        m = f'(年基序+{k})'
        return (f'=IF(OR({m}<1,{m}>{N_MON}),0,IF({b.c("ct", x_)}={CT["收入"]},-1,1)*(SUMIF(zj_fk,{i}*1000+{m},zj_fa)'
                f'+SUMIF(fy_nm1,{i}*1000+{m},fy_amt)+SUMIFS(fy_am{k},fy_cat_i,{i},fy_ok,1)))')
    for k in range(1, 13):
        b.add(f'm{k}', lambda i, x_, k=k: mv(i, x_, k))
    b.finish(lambda i, x_: (f'=IF(AND(INDEX(lb_ok,{i})=1,OR({b.c("ct", x_)}={CT["费用"]},{b.c("ct", x_)}={CT["收入"]})),1,0)'))
    specs = [('A', 'name', GEN), ('B', lambda y: chooser(CAT_TYPES, f'MAX(1,{b.val("ct", y)})'), GEN), ('C', 'pl', GEN)]
    for k in range(1, 13):
        specs.append((CL(3 + k), f'm{k}', MONEY))
    specs.append(('P', lambda y: f'SUMPRODUCT((COLUMN(D{y}:O{y})-3<=选月)*D{y}:O{y})', MONEY))
    specs.append(('Q', lambda y: f'SUM(D{y}:O{y})', MONEY))
    vis(ws, b, r0, specs, 'Q')
    tl = [(CL(3 + k), f'=SUMIFS({b.rng(f"m{k}")},{b.rng("flag")},1,{b.rng("ct")},{CT["费用"]})', MONEY) for k in range(1, 13)]
    tl += [('P', f'=SUMPRODUCT((COLUMN(D{tr_}:O{tr_})-3<=选月)*D{tr_}:O{tr_})', MONEY), ('Q', f'=SUM(D{tr_}:O{tr_})', MONEY)]
    tot_row(ws, tr_, '费用类别合计', tl)
    x = r0 + N_CAT + 1
    section(ws, x, '不在收支类别里的（工资表、提成、折旧）')
    x += 1
    fixed = [('工资（工资表应发＋社保公司）', lambda k: f'SUMIFS(gz_aA,gz_mi,年基序+{k})'),
             ('提成（自动计提）', lambda k: f'SUMIFS(ygd_ct,ygd_m,年基序+{k})'),
             ('折旧（资产登记）', lambda k: f'SUM(zc_dp{k})')]
    for lab, fn in fixed:
        plain(ws, x, 'A', lab)
        ws.merge_cells(f'A{x}:C{x}')
        for k in range(1, 13):
            auto(ws, x, CL(3 + k), f'=IF(OR(年基序+{k}<1,年基序+{k}>{N_MON}),0,ROUND({fn(k)},2))', MONEY)
        auto(ws, x, 'P', f'=SUMPRODUCT((COLUMN(D{x}:O{x})-3<=选月)*D{x}:O{x})', MONEY)
        auto(ws, x, 'Q', f'=SUM(D{x}:O{x})', MONEY)
        x += 1
    widths(ws, {'A': 20, 'B': 6, 'C': 12, **{CL(3 + k): 11 for k in range(1, 13)}, 'P': 13, 'Q': 13})
    ws.freeze_panes = 'D5'
    page(ws, True, '4:4', f"'{ws.title}'!$A$1:$Q${x - 1}")
    ROWS['fym'] = dict(tot=tr_, r0=r0, show=b.show)
