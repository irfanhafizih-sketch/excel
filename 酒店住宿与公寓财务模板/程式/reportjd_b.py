"""Report book, part B (酒店公寓): 经营分析, 房间收益, 渠道分析, 住宿订单, 公寓租金, 押金台账, 往来余额, 资金汇总, 费用明细, 工资汇总.
Lists: a hidden block on the right (one row per item: the values, a flag, a sort key), the visible rows take the k-th item
(MATCH(LARGE(sort key, k), sort key, 0)); the order lists (住宿订单、公寓租金、押金) take the k-th mirror row through a running count
in the mirror (MATCH(k, running count, 0)); detail lists (每一笔) find the next mirror row with MINIFS over the mirror's row numbers."""
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from rbasejd import *
from ledgerjd import slot_sum
from ledgerjd2 import ycol
from reportjd_a import bsc, ydv, item, cols, ALL

N_DET = 60 if SMALL else 300          # 资金汇总：一个账户一个月最多列几笔
N_DD = 60 if SMALL else 800           # 住宿订单：一个月最多列几个订单
N_DEPO = 30 if SMALL else 200         # 押金台账：最多列几个押金没退的订单
N_TYPE = 10 if SMALL else 20          # 经营分析：最多几种房型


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

    def above(self, key, x):
        """this column from the first item down to the row above x"""
        L_ = self.cols[key]
        return f'${L_}${self.row0}:{L_}{x - 1}'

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


def mlist(ws, r0, n, lc, specs, last_col, jcol):
    """visible rows r0..r0+n-1 of a mirror list: row k shows the mirror row whose running count (lc) is k; jcol = a hidden
    column holding that mirror position; specs = [(column, fn(j) formula, fmt)]"""
    for k in range(1, n + 1):
        x = r0 + k - 1
        helper(ws, x, jcol, f'=IFERROR(MATCH({k},{lc},0),0)', INT)
        j = f'${jcol}{x}'
        for col_, fn, fmt in specs:
            c = auto(ws, x, col_, f'=IF({j}=0,"",{fn(j)})', fmt)
            c.fill = PatternFill(fill_type=None)
            c.border = NO_BORDER
    ws.column_dimensions[jcol].hidden = True
    lined(ws, 'A', r0, r0 + n - 1, 'A', last_col)


def year_crit(rng):
    return f'{rng},">="&年起序,{rng},"<="&末序'


def name_of(rng, i):
    return f'IF({i}<1,"",INDEX({rng},{i})&"")'


def tot_row(ws, x, label_text, cols_fmt):
    plain(ws, x, 'A', label_text)
    ws.cell(x, 1).font = F_TOTAL
    for col_, f, fmt in cols_fmt:
        total(ws, x, col_, f, fmt)


def room_of(r):
    return f'IF({r}>0,INDEX(fj_no,{r})&"","")'


def unit_of(p):
    return f'IF({p}>0,INDEX(dw_name,{p})&"","")'


def seg_of(s):
    return f'IF({s}>0,{chooser(SEGS, f"MIN(3,{s})")},"")'


def lease_state(j):
    A = '报看到期日'
    s, t, o, e = (f'INDEX(gy_{k},{j})' for k in ('s', 't', 'o', 'e'))
    return (f'IF({A}<{s},"未开始",IF({A}>{e},IF(AND({o}>0,{o}<{t}),"已退租","已到期"),'
            f'IF({e}-{A}<{SOON},"快到期（还有"&({e}-{A})&"天）","在租")))')


# ===================================================================== 经营分析
def build_jy(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'M'
    top(ws, '经营分析', last, '首页选的那一年：① 每个月的收入、利润、入住率（右边两张图）；② 每种房型本月、本年的入住率和收入。'
                            '入住率（酒店）＝已售间夜÷可售间夜；出租率（公寓）＝(按天住的间夜＋租约在租的天数)÷可售间夜；平均房价＝房费÷已售间夜。'
                            '口径见【使用说明】。', note_h=40)
    ws['A3'] = '=报账套名&"　"&选年&"年（本年累计到"&选月&"月）"'
    ws['A3'].font = F_TOTAL
    x = 4
    section(ws, x, '① 每个月')
    x += 1
    hdr = ['月份', '酒店客房收入', '公寓收入（日租＋长租）', '其他收入', '营业收入合计', '营业成本', '毛利', '期间费用', '净利润',
           '酒店入住率', '公寓出租率', '酒店平均房价', '订单数']
    heads(ws, x, 'A', hdr, height=36)
    r1 = x + 1
    costk = [ycol(kd, pk, s) for kd in ('b', 's') for pk in ('cogs', 'ocost') for s in (1, 2, 3)]
    feek = [ycol(kd, pk, s) for kd in ('b', 's') for pk in ('taxs', 'sell', 'adm', 'fin') for s in (1, 2, 3)]
    for k in range(1, 13):
        y = r1 + k - 1
        plain(ws, y, 'A', f'{k}月')
        iv = lambda col_: f'INDEX(ydd_{col_},{k + 1})'
        auto(ws, y, 'B', f'=ROUND({iv("fee1")},2)', MONEY)
        auto(ws, y, 'C', f'=ROUND({iv("fee2")}+{iv("rent1")}+{iv("rent2")},2)', MONEY)
        auto(ws, y, 'E', f'=ROUND({iv("rv1")}+{iv("rv2")}+{iv("rv3")},2)', MONEY)
        auto(ws, y, 'D', f'=E{y}-B{y}-C{y}', MONEY)
        auto(ws, y, 'F', '=ROUND(' + '+'.join(iv(z) for z in costk) + ',2)', MONEY)
        auto(ws, y, 'G', f'=E{y}-F{y}', MONEY)
        auto(ws, y, 'H', '=ROUND(' + '+'.join(iv(z) for z in feek) + ',2)', MONEY)
        auto(ws, y, 'I', f'=ROUND({iv("np")},2)', MONEY)
        auto(ws, y, 'J', f'={div(iv("sn1"), iv("av1"))}', PCTZ)
        auto(ws, y, 'K', f'={div(iv("sn2") + "+" + iv("ld2"), iv("av2"))}', PCTZ)
        auto(ws, y, 'L', f'={div(iv("fee1"), iv("sn1"))}', MONEY)
        auto(ws, y, 'M', f'={iv("oc1")}+{iv("oc2")}', CNT)
    yt = r1 + 12
    plain(ws, yt, 'A', '本年累计')
    ws.cell(yt, 1).font = F_TOTAL
    upto = lambda col_: f'SUMPRODUCT((ROW({col_}{r1}:{col_}{r1 + 11})-{r1 - 1}<=选月)*{col_}{r1}:{col_}{r1 + 11})'
    for col_ in 'BCDEFGHIM':
        total(ws, yt, col_, '=' + upto(col_), CNT if col_ == 'M' else MONEY)
    yy = lambda key: f'SUMPRODUCT((ydd_r>=1)*(ydd_r<=选月)*ydd_{key})'
    total(ws, yt, 'J', f'={div(yy("sn1"), yy("av1"))}', PCTZ)
    total(ws, yt, 'K', f'={div(yy("sn2") + "+" + yy("ld2"), yy("av2"))}', PCTZ)
    total(ws, yt, 'L', f'={div(yy("fee1"), yy("sn1"))}', MONEY)
    ROWS['jy_m'] = (r1, yt)
    ch = BarChart()
    ch.type = 'col'
    ch.title = '每个月的收入（酒店、公寓）'
    ch.y_axis.title = '元'
    ch.height, ch.width = 7.5, 16
    cats = Reference(ws, min_col=1, min_row=r1, max_row=r1 + 11)
    ch.add_data(Reference(ws, min_col=2, max_col=3, min_row=x, max_row=r1 + 11), titles_from_data=True)
    ch.set_categories(cats)
    ws.add_chart(ch, 'O4')
    oc = BarChart()           # 柱状图：还没到的月份没有柱子
    oc.type = 'col'
    oc.title = '每个月的入住率、出租率'
    oc.height, oc.width = 7.5, 16
    oc.y_axis.number_format = '0%'
    oc.add_data(Reference(ws, min_col=10, max_col=11, min_row=x, max_row=r1 + 11), titles_from_data=True)
    oc.set_categories(cats)
    ws.add_chart(oc, 'O20')
    x = yt + 2
    # ---------------------------------------------------------------- ② 房型
    section(ws, x, f'② 房型（【房间】的房型；本月、本年；最多列 {N_TYPE} 种）')
    x += 1
    heads(ws, x, 'A', ['房型', '业态', '房间数', '本月可售间夜', '本月住了的间夜', '本月入住率', '本月房费＋租金', '本月平均房价',
                       '本月每间可售房收入', '本年可售间夜', '本年住了的间夜', '本年入住率', '本年房费＋租金'], height=36)
    tr_ = x + 1
    r0 = tr_ + 1
    b = Block(ws, r0, N_FJ, 'AA')
    b.add('tp', lambda i, x_: f'=TRIM(INDEX(fj_type,{i})&"")', GEN)
    b.add('ok', lambda i, x_: f'=IF(AND(INDEX(fj_ok,{i})=1,{b.c("tp", x_)}<>""),1,0)', INT)
    b.add('seg', lambda i, x_: f'={seg_of(f"INDEX(fj_seg_i,{i})")}', GEN)
    crit = lambda x_: f'fj_type,{esc(b.c("tp", x_))},fj_ok,1'
    b.add('n', lambda i, x_: f'=IF({b.c("ok", x_)}=0,0,COUNTIFS({crit(x_)}))', INT)
    for k_, src in (('avm', 'fjd_avm'), ('nm', 'fjd_nm'), ('ldm', 'fjd_ldm'), ('fm', 'fjd_fm'), ('lrm', 'fjd_lrm'), ('avy', 'fjd_avy'),
                    ('ny', 'fjd_ny'), ('ldy', 'fjd_ldy'), ('fy', 'fjd_fy'), ('lry', 'fjd_lry')):
        b.add(k_, lambda i, x_, src=src: f'=IF({b.c("ok", x_)}=0,0,SUMIFS({src},{crit(x_)}))')
    first = lambda i, x_: ('1' if i == 1 else
                           f'IF(COUNTIFS({b.above("tp", x_)},{esc(b.c("tp", x_))},{b.above("ok", x_)},1)=0,1,0)')
    b.finish(lambda i, x_: f'=IF({b.c("ok", x_)}=0,0,{first(i, x_)})',
             lambda i, x_: f'{b.c("fy", x_)}+{b.c("lry", x_)}', show=N_TYPE)
    specs = [('A', 'tp', GEN), ('B', 'seg', GEN), ('C', 'n', CNT), ('D', 'avm', CNT),
             ('E', lambda y: f'{b.val("nm", y)}+{b.val("ldm", y)}', QTYZ), ('F', lambda y: div(f'E{y}', f'D{y}'), PCTZ),
             ('G', lambda y: f'{b.val("fm", y)}+{b.val("lrm", y)}', MONEY), ('H', lambda y: div(b.val('fm', y), b.val('nm', y)), MONEY),
             ('I', lambda y: div(f'G{y}', f'D{y}'), MONEY), ('J', 'avy', CNT),
             ('K', lambda y: f'{b.val("ny", y)}+{b.val("ldy", y)}', QTYZ), ('L', lambda y: div(f'K{y}', f'J{y}'), PCTZ),
             ('M', lambda y: f'{b.val("fy", y)}+{b.val("lry", y)}', MONEY)]
    vis(ws, b, r0, specs, 'M')
    tot_row(ws, tr_, '有房型的房间合计', [('C', f'={b.total("n")}', CNT), ('D', f'={b.total("avm")}', CNT),
                                       ('E', f'={b.total("nm")}+{b.total("ldm")}', QTYZ), ('F', f'={div(f"E{tr_}", f"D{tr_}")}', PCTZ),
                                       ('G', f'={b.total("fm")}+{b.total("lrm")}', MONEY),
                                       ('H', f'={div(b.total("fm"), b.total("nm"))}', MONEY), ('I', f'={div(f"G{tr_}", f"D{tr_}")}', MONEY),
                                       ('J', f'={b.total("avy")}', CNT), ('K', f'={b.total("ny")}+{b.total("ldy")}', QTYZ),
                                       ('L', f'={div(f"K{tr_}", f"J{tr_}")}', PCTZ), ('M', f'={b.total("fy")}+{b.total("lry")}', MONEY)])
    ws[f'N{x}'] = f'=IF(SUM({b.rng("flag")})>{N_TYPE},"房型超过 {N_TYPE} 种，只列了收入最多的 {N_TYPE} 种","")'
    ws[f'N{x}'].font = F_WARN
    end = r0 + N_TYPE
    widths(ws, {'A': 14, **{c_: 13 for c_ in 'BCDEFGHIJKLM'}})
    ws.freeze_panes = 'B4'
    page(ws, True, None, f"'{ws.title}'!$A$1:${last}${end},'{ws.title}'!$O$1:$Y$36")      # 第二页：两张图
    ROWS['jy_tp'] = dict(tot=tr_, r0=r0, show=b.show)


# ===================================================================== 房间收益
def build_fs(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'P'
    top(ws, '房间收益（每个房间）', last, '首页选的月份：每个房间可售的天数（启用日期起、停用日期前一天止）、住了的间夜（按天住的订单）、'
                                     '租约在租的天数、入住率、房费、租金、每间可售房收入；右边是本年。没填房号的订单（团队、一天一个渠道记一行的）'
                                     '只算进下面「没填房号的」那一行和业态合计。', note_h=44)
    ws['A3'] = '=报账套名&"　"&期间名'
    ws['A3'].font = F_TOTAL
    x = 4
    heads(ws, x, 'A', ['房号', '业态', '房型', '本月可售天数', '本月住了的间夜', '本月租约天数', '本月入住率', '本月房费', '本月租金',
                       '本月收入合计', '平均房价', '每间可售房收入', '本年可售天数', '本年住了的（间夜＋租约天数）', '本年入住率',
                       '本年收入合计'], height=44)
    tr_ = x + 1
    r0 = tr_ + 1
    b = Block(ws, r0, N_FJ, 'AA')
    f_ = lambda k_, i: f'INDEX(fjd_{k_},{i})'
    b.add('no', lambda i, x_: f'=INDEX(fj_no,{i})&""', GEN)
    b.add('seg', lambda i, x_: f'={seg_of(f"INDEX(fj_seg_i,{i})")}', GEN)
    b.add('tp', lambda i, x_: f'=INDEX(fj_type,{i})&""', GEN)
    for k_ in ('avm', 'nm', 'ldm', 'fm', 'lrm', 'avy', 'ny', 'ldy', 'fy', 'lry'):
        b.add(k_, lambda i, x_, k_=k_: '=' + f_(k_, i))
    b.finish(lambda i, x_: f'=IF(INDEX(fj_ok,{i})=1,1,0)')
    specs = [('A', 'no', GEN), ('B', 'seg', GEN), ('C', 'tp', GEN), ('D', 'avm', CNT), ('E', 'nm', QTYZ), ('F', 'ldm', CNT),
             ('G', lambda y: div(f'E{y}+F{y}', f'D{y}'), PCTZ), ('H', 'fm', MONEY), ('I', 'lrm', MONEY), ('J', lambda y: f'H{y}+I{y}', MONEY),
             ('K', lambda y: div(f'H{y}', f'E{y}'), MONEY), ('L', lambda y: div(f'J{y}', f'D{y}'), MONEY), ('M', 'avy', CNT),
             ('N', lambda y: f'{b.val("ny", y)}+{b.val("ldy", y)}', QTYZ), ('O', lambda y: div(f'N{y}', f'M{y}'), PCTZ),
             ('P', lambda y: f'{b.val("fy", y)}+{b.val("lry", y)}', MONEY)]
    vis(ws, b, r0, specs, 'P')
    tot_row(ws, tr_, '所有房间合计', [('D', f'={b.total("avm")}', CNT), ('E', f'={b.total("nm")}', QTYZ), ('F', f'={b.total("ldm")}', CNT),
                                    ('G', f'={div(f"E{tr_}+F{tr_}", f"D{tr_}")}', PCTZ), ('H', f'={b.total("fm")}', MONEY),
                                    ('I', f'={b.total("lrm")}', MONEY), ('J', f'=H{tr_}+I{tr_}', MONEY),
                                    ('K', f'={div(f"H{tr_}", f"E{tr_}")}', MONEY), ('L', f'={div(f"J{tr_}", f"D{tr_}")}', MONEY),
                                    ('M', f'={b.total("avy")}', CNT), ('N', f'={b.total("ny")}+{b.total("ldy")}', QTYZ),
                                    ('O', f'={div(f"N{tr_}", f"M{tr_}")}', PCTZ), ('P', f'={b.total("fy")}+{b.total("lry")}', MONEY)])
    x = r0 + N_FJ + 1
    plain(ws, x, 'A', '没填房号的订单（只算进业态合计）')
    ws.merge_cells(f'A{x}:C{x}')
    auto(ws, x, 'E', '=SUMIFS(zs_ntm,zs_r,0,zs_ok,1)', QTYZ)
    auto(ws, x, 'H', '=SUMIFS(zs_rvm,zs_r,0,zs_ok,1)', MONEY)
    auto(ws, x, 'J', f'=H{x}', MONEY)
    auto(ws, x, 'N', '=SUMIFS(zs_nty,zs_r,0,zs_ok,1)', QTYZ)
    auto(ws, x, 'P', '=SUMIFS(zs_rvy,zs_r,0,zs_ok,1)', MONEY)
    x += 1
    plain(ws, x, 'A', '核对：房费、租金（含没填房号的）－利润表客房收入、公寓租金（0 才对）')
    ws.merge_cells(f'A{x}:G{x}')
    lr = ROWS['lr']
    auto(ws, x, 'J', f"=ROUND(J{tr_}+J{x - 1}-('{LR}'!C{lr[2]}+'{LR}'!C{lr[3]}+'{LR}'!C{lr[4]}),2)", MONEY)
    auto(ws, x, 'P', f"=ROUND(P{tr_}+P{x - 1}-('{LR}'!D{lr[2]}+'{LR}'!D{lr[3]}+'{LR}'!D{lr[4]}),2)", MONEY)
    ROWS['fs'] = dict(tot=tr_, r0=r0, show=b.show, none=x - 1, chk=x)
    widths(ws, {'A': 10, 'B': 7, 'C': 12, **{c_: 12 for c_ in 'DEFGHIJKLMNOP'}})
    ws.freeze_panes = 'B5'
    page(ws, True, '4:4', f"'{ws.title}'!$A$1:${last}${x}")


# ===================================================================== 渠道分析
def build_qd(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'P'
    top(ws, '渠道分析（渠道、协议单位、散客）', last, '首页选的月份和本年：每个渠道、客户的订单数（这个月入住的）、住了的间夜、房费（按晚分到月份）、'
                                                 '其他消费和佣金（离店月份）、净收入（房费＋其他消费－佣金）、佣金占房费的比例，月末应收（渠道是负数'
                                                 '＝欠渠道的佣金）和本月收到的钱。按本年净收入排。', note_h=44)
    ws['A3'] = '=报账套名&"　"&期间名'
    ws['A3'].font = F_TOTAL
    x = 4
    heads(ws, x, 'A', ['渠道、客户', '类型', '本月订单数', '本月间夜', '本月房费', '本月其他消费', '本月佣金', '本月净收入', '佣金率',
                       '本年订单数', '本年间夜', '本年房费', '本年佣金', '本年净收入', '月末应收（负数＝欠他）', '本月收到的钱'], height=44)
    tr_ = x + 1
    r0 = tr_ + 1
    b = Block(ws, r0, N_DW, 'AA')
    s_ = lambda col_, i: f'SUMIF(zs_p,{i},zs_{col_})'
    b.add('name', lambda i, x_: f'=INDEX(dw_name,{i})&""', GEN)
    b.add('type', lambda i, x_: f'={chooser(DW_TYPES, f"MAX(1,INDEX(dw_type_i,{i}))")}', GEN)
    b.add('ocm', lambda i, x_: f'=IF(本月序<1,0,COUNTIFS(zs_p,{i},zs_ok,1,zs_mi1,本月序))', INT)
    b.add('nm', lambda i, x_: '=' + s_('ntm', i), QTYZ)
    b.add('fm', lambda i, x_: '=' + s_('rvm', i))
    b.add('om', lambda i, x_: '=' + s_('othm', i))
    b.add('cm', lambda i, x_: '=' + s_('commm', i))
    b.add('ocy', lambda i, x_: f'=IF(末序<1,0,COUNTIFS(zs_p,{i},zs_ok,1,{year_crit("zs_mi1")}))', INT)
    b.add('ny', lambda i, x_: '=' + s_('nty', i), QTYZ)
    b.add('fy', lambda i, x_: '=' + s_('rvy', i))
    b.add('oy', lambda i, x_: '=' + s_('othy', i))
    b.add('cy', lambda i, x_: '=' + s_('commy', i))
    b.add('h', lambda i, x_: f'=INDEX(wl_h_m1,{i + 1})')
    b.add('rc', lambda i, x_: f'=-INDEX(wl_cm,{i + 1})')
    nz = lambda x_: ','.join(f'ABS({b.c(k_, x_)})>0.005' for k_ in ('ocm', 'nm', 'fm', 'om', 'cm', 'ocy', 'fy', 'oy', 'cy', 'h', 'rc'))
    b.finish(lambda i, x_: f'=IF(AND(INDEX(dw_ok,{i})=1,INDEX(dw_type_i,{i})<=2,OR({nz(x_)})),1,0)',
             lambda i, x_: f'{b.c("fy", x_)}+{b.c("oy", x_)}-{b.c("cy", x_)}')
    specs = [('A', 'name', GEN), ('B', 'type', GEN), ('C', 'ocm', CNT), ('D', 'nm', QTYZ), ('E', 'fm', MONEY), ('F', 'om', MONEY),
             ('G', 'cm', MONEY), ('H', lambda y: f'E{y}+F{y}-G{y}', MONEY), ('I', lambda y: div(f'G{y}', f'E{y}'), PCTZ),
             ('J', 'ocy', CNT), ('K', 'ny', QTYZ), ('L', 'fy', MONEY), ('M', 'cy', MONEY),
             ('N', lambda y: f'L{y}+{b.val("oy", y)}-M{y}', MONEY), ('O', 'h', MONEY), ('P', 'rc', MONEY)]
    vis(ws, b, r0, specs, 'P')
    tot_row(ws, tr_, '合计（客户、渠道）', [('C', f'={b.total("ocm")}', CNT), ('D', f'={b.total("nm")}', QTYZ),
                                         ('E', f'={b.total("fm")}', MONEY), ('F', f'={b.total("om")}', MONEY),
                                         ('G', f'={b.total("cm")}', MONEY), ('H', f'=E{tr_}+F{tr_}-G{tr_}', MONEY),
                                         ('I', f'={div(f"G{tr_}", f"E{tr_}")}', PCTZ), ('J', f'={b.total("ocy")}', CNT),
                                         ('K', f'={b.total("ny")}', QTYZ), ('L', f'={b.total("fy")}', MONEY), ('M', f'={b.total("cy")}', MONEY),
                                         ('N', f'=L{tr_}+{b.total("oy")}-M{tr_}', MONEY), ('O', f'={b.total("h")}', MONEY),
                                         ('P', f'={b.total("rc")}', MONEY)])
    ROWS['qd'] = dict(tot=tr_, r0=r0, show=b.show)
    widths(ws, {'A': 18, 'B': 7, **{c_: 12 for c_ in 'CDEFGHIJKLMNOP'}})
    ws.freeze_panes = 'B5'
    page(ws, True, '4:4', f"'{ws.title}'!$A$1:${last}${r0 + N_DW - 1}")


# ===================================================================== 住宿订单
def build_dd(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'R'
    top(ws, '住宿订单（这个月住过的）', last, '首页选的月份：入住、离店跟这个月有重叠的订单（钟点房按入住那天），按登记的先后。本月房费＝按晚分到'
                                         '这个月的；应收合计＝房费＋其他消费－佣金；已收、未收、押金按资金台账、往来调整记到的全部算：填了'
                                         '订单号的先算这一单，没填的按这个单位离店的先后分。', note_h=44)
    ws['A3'] = '=报账套名&"　"&期间名&"　订单 "&IF(本月序<1,0,MAX(zs_lc))&" 个"'
    ws['A3'].font = F_TOTAL
    ws['H3'] = f'=IF(IF(本月序<1,0,MAX(zs_lc))>{N_DD},"这个月有 "&MAX(zs_lc)&" 个订单，只列了前 {N_DD} 个（上面合计是全部的）","")'
    ws['H3'].font = F_WARN
    x = 4
    heads(ws, x, 'A', ['订单号', '入住日期', '离店日期', '房号', '业态', '间数', '晚数', '渠道、客户', '客人', '房费', '其他消费', '佣金',
                       '本月确认的房费', '应收合计', '已收', '未收', '押金余额', '状态'], height=36)
    tr_ = x + 1
    r0 = tr_ + 1
    z = lambda k_, j: f'INDEX(zs_{k_},{j})'
    A = '报看到期日'
    state = lambda j: (f'IF({z("d1", j)}>{A},"预订",IF({z("d2", j)}>{A},"在住",IF({z("od", j)}=1,"已离店，超过账期没收清",'
                       f'IF({z("unpaid", j)}>0.005,"已离店，没收清",IF({z("dep", j)}>0.005,"已离店，押金没退","已离店")))))')
    specs = [('A', lambda j: z('no', j) + '&""', GEN), ('B', lambda j: z('d1', j), DATE), ('C', lambda j: z('d2', j), DATE),
             ('D', lambda j: room_of(z('r', j)), GEN), ('E', lambda j: seg_of(z('seg_i', j)), GEN), ('F', lambda j: z('q', j), QTYZ),
             ('G', lambda j: z('n', j), CNT), ('H', lambda j: unit_of(z('p', j)), GEN), ('I', lambda j: z('guest', j) + '&""', GEN),
             ('J', lambda j: z('feeu', j), MONEY), ('K', lambda j: z('othu', j), MONEY), ('L', lambda j: z('commu', j), MONEY),
             ('M', lambda j: z('rvm', j), MONEY), ('N', lambda j: z('due', j), MONEY), ('O', lambda j: z('paid', j), MONEY),
             ('P', lambda j: z('unpaid', j), MONEY), ('Q', lambda j: z('dep', j), MONEY), ('R', state, GEN)]
    mlist(ws, r0, N_DD, 'zs_lc', specs, last, 'T')
    sf = lambda k_: f'=SUMIFS(zs_{k_},zs_lf,1)'
    tot_row(ws, tr_, '合计', [('F', sf('q'), QTYZ), ('J', sf('feeu'), MONEY), ('K', sf('othu'), MONEY), ('L', sf('commu'), MONEY),
                              ('M', sf('rvm'), MONEY), ('N', sf('due'), MONEY), ('O', sf('paid'), MONEY), ('P', sf('unpaid'), MONEY),
                              ('Q', sf('dep'), MONEY)])
    cf_remind(ws, f'R{r0}:R{r0 + N_DD - 1}', f'OR(R{r0}="已离店，超过账期没收清",R{r0}="已离店，押金没退")')
    ROWS['dd'] = dict(tot=tr_, r0=r0, n=N_DD)
    widths(ws, {'A': 18, 'B': 11, 'C': 11, 'D': 8, 'E': 6, 'F': 6, 'G': 6, 'H': 18, 'I': 10, 'J': 11, 'K': 11, 'L': 10, 'M': 12,
                'N': 12, 'O': 12, 'P': 11, 'Q': 11, 'R': 16})
    ws.freeze_panes = 'B5'
    page(ws, True, '4:4', f"'{ws.title}'!$A$1:${last}${r0 + N_DD - 1}")


# ===================================================================== 公寓租金
def build_gyz(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'R'
    top(ws, '公寓租金（每份合同）', last, '本月、本年租金是首页选的月份按天分到的；到那天已确认、该收（按付款周期，每期开始那天该交那一期）、'
                                      '欠租、预收、下次收租日、状态按【录入本】基础资料①「看欠租、到期的日期」算（空＝最后记账那天）。'
                                      '已收、押金按资金台账、往来调整记到的全部算：填了合同号的先算这一份，没填的按这个租客登记的先后分。', note_h=44)
    ws['A3'] = '=报账套名&"　"&期间名&"　看到："&TEXT(报看到期日,"yyyy-mm-dd")'
    ws['A3'].font = F_TOTAL
    x = 4
    heads(ws, x, 'A', ['合同号', '租客', '房号', '起租日', '到期日', '退租日', '月租', '付款周期', '本月租金', '本年租金', '到那天已确认',
                       '该收（按付款周期）', '已收', '欠租', '预收', '下次收租日', '押金余额', '状态'], height=44)
    tr_ = x + 1
    r0 = tr_ + 1
    n = CAP[GY]
    g = lambda k_, j: f'INDEX(gy_{k_},{j})'
    specs = [('A', lambda j: g('no', j) + '&""', GEN), ('B', lambda j: unit_of(g('p', j)), GEN), ('C', lambda j: room_of(g('r', j)), GEN),
             ('D', lambda j: g('s', j), DATE), ('E', lambda j: g('t', j), DATE),
             ('F', lambda j: f'IF({g("o", j)}>0,{g("o", j)},"")', DATE), ('G', lambda j: g('rentu', j), MONEY),
             ('H', lambda j: chooser(CYCLES, f'MAX(1,MATCH({g("k", j)},{{{",".join(map(str, CYCLE_M))}}},0))'), GEN),
             ('I', lambda j: g('rvm', j), MONEY), ('J', lambda j: g('rvy', j), MONEY), ('K', lambda j: g('rec', j), MONEY),
             ('L', lambda j: g('due', j), MONEY), ('M', lambda j: g('paid', j), MONEY), ('N', lambda j: g('owe', j), MONEY),
             ('O', lambda j: g('adv', j), MONEY), ('P', lambda j: f'IF({g("nx", j)}>0,{g("nx", j)},"")', DATE),
             ('Q', lambda j: g('dep', j), MONEY), ('R', lease_state, GEN)]
    mlist(ws, r0, n, 'gy_lc', specs, last, 'T')
    sf = lambda k_: f'=SUMIFS(gy_{k_},gy_lf,1)'
    tot_row(ws, tr_, '合计', [('G', sf('rentu'), MONEY), ('I', sf('rvm'), MONEY), ('J', sf('rvy'), MONEY), ('K', sf('rec'), MONEY),
                              ('L', sf('due'), MONEY), ('M', sf('paid'), MONEY), ('N', sf('owe'), MONEY), ('O', sf('adv'), MONEY),
                              ('Q', sf('dep'), MONEY)])
    cf_bad(ws, f'N{r0}:N{r0 + n - 1}', f'N(N{r0})>0.005')
    cf_remind(ws, f'R{r0}:R{r0 + n - 1}', f'LEFT(R{r0},3)="快到期"')
    ROWS['gyz'] = dict(tot=tr_, r0=r0, n=n)
    widths(ws, {'A': 18, 'B': 12, 'C': 8, 'D': 11, 'E': 11, 'F': 11, 'G': 10, 'H': 8, **{c_: 12 for c_ in 'IJKLMNOPQ'}, 'R': 16})
    ws.freeze_panes = 'B5'
    page(ws, True, '4:4', f"'{ws.title}'!$A$1:${last}${r0 + n - 1}")


# ===================================================================== 押金台账
def build_yjt(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'I'
    top(ws, '押金台账', last, '① 每个单位（客人、渠道、租客）在首页选的月份：月初押金、本月收、退、抵扣或没收（往来调整）、月末押金（我们拿着的）；'
                            '② 押金还没退完的订单、③ 押金还没退完的公寓合同（现在的，按【录入本】基础资料①「看欠租、到期的日期」看状态）。'
                            '②③ 算资金台账收押金、退押金填了订单号、合同号的，往来调整押金抵扣、没收填了订单号、合同号的；开账时租客交的押金'
                            '（往来单位期初押金）分到开账以前起租的合同（按登记的先后，每份最多到约定押金，最后一份拿剩下的）。', note_h=58)
    ws['A3'] = '=报账套名&"　"&期间名'
    ws['A3'].font = F_TOTAL
    x = 4
    section(ws, x, '① 每个单位')
    x += 1
    heads(ws, x, 'A', ['单位', '类型', '年初押金', '月初押金', '本月收', '本月退', '本月抵扣、没收', '月末押金', '本年收'], height=30)
    tr_ = x + 1
    r0 = tr_ + 1
    b = Block(ws, r0, N_DW, 'AA')
    key = lambda i: f'{K["dep"] * E4}+{i}'
    b.add('name', lambda i, x_: f'=INDEX(dw_name,{i})&""', GEN)
    b.add('type', lambda i, x_: f'={chooser(DW_TYPES, f"MAX(1,INDEX(dw_type_i,{i}))")}', GEN)
    b.add('y0', lambda i, x_: f'=-INDEX(wl_d_y0,{i + 1})')
    b.add('m0', lambda i, x_: f'=-INDEX(wl_d_m0,{i + 1})')
    b.add('rc', lambda i, x_: f'=IF(凭月=0,0,-SUMIFS(zj_aB,zj_kB,{key(i)},zj_mi,凭月,zj_aB,"<0"))')
    b.add('rf', lambda i, x_: f'=IF(凭月=0,0,SUMIFS(zj_aB,zj_kB,{key(i)},zj_mi,凭月,zj_aB,">0"))')
    b.add('wt', lambda i, x_: f'=IF(凭月=0,0,SUMIFS(wt_aA,wt_kA,{key(i)},wt_mi,凭月))')
    b.add('m1', lambda i, x_: f'=-INDEX(wl_d_m1,{i + 1})')
    b.add('ry', lambda i, x_: f'=IF(末序<1,0,-SUMIFS(zj_aB,zj_kB,{key(i)},{year_crit("zj_mi")},zj_aB,"<0"))')
    nz = lambda x_: ','.join(f'ABS({b.c(k_, x_)})>0.005' for k_ in ('y0', 'm0', 'rc', 'rf', 'wt', 'm1', 'ry'))
    b.finish(lambda i, x_: f'=IF(AND(INDEX(dw_ok,{i})=1,OR({nz(x_)})),1,0)')
    specs = [('A', 'name', GEN), ('B', 'type', GEN), ('C', 'y0', MONEY), ('D', 'm0', MONEY), ('E', 'rc', MONEY), ('F', 'rf', MONEY),
             ('G', 'wt', MONEY), ('H', 'm1', MONEY), ('I', 'ry', MONEY)]
    vis(ws, b, r0, specs, 'I')
    tot_row(ws, tr_, '合计', [(col_, f'={b.total(k_)}', MONEY) for col_, k_, fmt in specs[2:]])
    x = r0 + N_DW
    plain(ws, x, 'A', '核对：月末押金（正数的）合计－资产负债表押金（0 才对）')
    ws.merge_cells(f'A{x}:G{x}')
    auto(ws, x, 'H', f"=ROUND(SUMIFS({b.rng('m1')},{b.rng('flag')},1,{b.rng('m1')},\">0\")-{bsc('dep')},2)", MONEY)
    ROWS['yjt_chk'] = x
    x += 2
    # ---------------------------------------------------------------- ② 订单
    section(ws, x, f'② 押金还没退完的订单（最多列 {N_DEPO} 个）')
    x += 1
    heads(ws, x, 'A', ['订单号', '渠道、客户', '客人', '房号', '入住日期', '离店日期', '押金余额', '状态'], height=30)
    d0 = x + 1
    A = '报看到期日'
    z = lambda k_, j: f'INDEX(zs_{k_},{j})'
    specs = [('A', lambda j: z('no', j) + '&""', GEN), ('B', lambda j: unit_of(z('p', j)), GEN), ('C', lambda j: z('guest', j) + '&""', GEN),
             ('D', lambda j: room_of(z('r', j)), GEN), ('E', lambda j: z('d1', j), DATE), ('F', lambda j: z('d2', j), DATE),
             ('G', lambda j: z('dep', j), MONEY),
             ('H', lambda j: f'IF({z("dep", j)}<0,"退多了",IF({z("d2", j)}<={A},"已离店，押金没退","在住、预订"))', GEN)]
    mlist(ws, d0, N_DEPO, 'zs_dc', specs, 'H', 'K')
    cf_remind(ws, f'H{d0}:H{d0 + N_DEPO - 1}', f'OR(H{d0}="已离店，押金没退",H{d0}="退多了")')
    ws[f'C{x - 1}'] = f'=IF(MAX(zs_dc)>{N_DEPO},"有 "&MAX(zs_dc)&" 个，只列了前 {N_DEPO} 个","")'
    ws[f'C{x - 1}'].font = F_WARN
    x = d0 + N_DEPO + 1
    # ---------------------------------------------------------------- ③ 合同
    n = CAP[GY]
    section(ws, x, '③ 押金还没退完的公寓合同')
    x += 1
    heads(ws, x, 'A', ['合同号', '租客', '房号', '起租日', '到期或退租', '押金余额', '状态'], height=30)
    e0 = x + 1
    g = lambda k_, j: f'INDEX(gy_{k_},{j})'
    specs = [('A', lambda j: g('no', j) + '&""', GEN), ('B', lambda j: unit_of(g('p', j)), GEN), ('C', lambda j: room_of(g('r', j)), GEN),
             ('D', lambda j: g('s', j), DATE), ('E', lambda j: g('e', j), DATE), ('F', lambda j: g('dep', j), MONEY),
             ('G', lambda j: f'IF({g("dep", j)}<0,"退多了",IF({g("e", j)}<{A},"已退租或到期，押金没退",{lease_state(j)}))', GEN)]
    mlist(ws, e0, n, 'gy_dc', specs, 'G', 'K')
    cf_remind(ws, f'G{e0}:G{e0 + n - 1}', f'OR(G{e0}="已退租或到期，押金没退",G{e0}="退多了")')
    ROWS['yjt'] = dict(tot=tr_, r0=r0, show=b.show, d0=d0, e0=e0)
    widths(ws, {'A': 18, 'B': 14, 'C': 13, 'D': 12, 'E': 12, 'F': 12, 'G': 16, 'H': 16, 'I': 12})
    page(ws, True, None, f"'{ws.title}'!$A$1:${last}${e0 + n - 1}")


# ===================================================================== 往来余额
def build_wl(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'O'
    top(ws, '往来余额', last, '首页选的月份月底：每个往来单位的货款余额（客人、渠道、协议单位、租客正＝应收、负＝预收，渠道负数＝欠渠道的佣金算应付；'
                            '供应商正＝预付、负＝应付）、他交的押金、其他往来（正＝他欠我们）、借款（我们欠他的）。逾期＝客户、渠道的应收里'
                            '超过账期（往来单位的账期，空＝基础资料的默认账期）离店的订单还没收的部分；租客的欠租看【公寓租金】。', note_h=48)
    ws['A3'] = '=报账套名&"　"&TEXT(月末日,"yyyy年m月d日")'
    ws['A3'].font = F_TOTAL
    x = 4
    hdr = ['往来单位', '类型', '年初货款余额', '本年房费租金等', '本月收(+)付(−)款', '应收', '预收', '应付', '预付', '押金（他交的）',
           '其他往来', '借款（欠他的）', '账期天数', '逾期', '最后离店、起租']
    heads(ws, x, 'A', hdr, height=36)
    tr_ = x + 1
    r0 = tr_ + 1
    n = N_DW + 1
    b = Block(ws, r0, n, 'AA')
    w = lambda col_, i: f'INDEX(wl_{col_},{i})'          # i 是往来底稿的行（1＝没有往来单位的，往来单位 p 是 p+1）
    b.add('name', lambda i, x_: '="（没有往来单位的）"' if i == 1 else f'=INDEX(dw_name,{i - 1})&""', GEN)
    b.add('type', lambda i, x_: '=""' if i == 1 else f'={chooser(DW_TYPES, f"MAX(1,INDEX(dw_type_i,{i - 1}))")}', GEN)
    b.add('hy0', lambda i, x_: '=' + w('h_y0', i))
    b.add('biz', lambda i, x_: '=' + w('by', i))
    b.add('cm', lambda i, x_: f'=-{w("cm", i)}')
    for k_ in ('ar', 'adv', 'ap', 'pre'):
        b.add(k_, lambda i, x_, k_=k_: '=' + w(f'{k_}_m1', i))
    b.add('dep', lambda i, x_: f'=-{w("d_m1", i)}')
    b.add('o', lambda i, x_: '=' + w('o_m1', i))
    b.add('ln', lambda i, x_: f'=-{w("l_m1", i)}')
    b.add('days', lambda i, x_: '=0' if i == 1 else f'=IF(N(INDEX(dw_days,{i - 1}))>0,N(INDEX(dw_days,{i - 1})),报默认账期)', INT)
    recent = lambda i, x_: f'SUMIFS(zs_due,zs_p,{i - 1},zs_d2,">"&(月末日-{b.c("days", x_)}),zs_d2,"<="&月末日,zs_ok,1)'
    b.add('od', lambda i, x_: ('=0' if i == 1 else
                               f'=IF(OR({w("ti", i)}>2,{b.c("ar", x_)}<=0),0,MAX(0,{b.c("ar", x_)}-({recent(i, x_)})))'))
    b.add('last', lambda i, x_: ('=0' if i == 1 else
                                 f'=MAX(_xlfn.MAXIFS(zs_d2,zs_p,{i - 1},zs_ok,1,zs_d2,"<="&月末日),'
                                 f'_xlfn.MAXIFS(gy_s,gy_p,{i - 1},gy_ok,1,gy_s,"<="&月末日))'), DATE)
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
    widths(ws, {'A': 22, 'B': 7, **{c_: 13 for c_ in 'CDEFGHIJKLN'}, 'M': 9, 'O': 13})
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
    ROWS['zjh_sel'] = x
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
                                             '收入类别也是正数。下面另列工资表、渠道佣金、折旧（不在收支类别里）。本年累计＝1 月到选的月份。', note_h=40)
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
    section(ws, x, '不在收支类别里的（工资表、渠道佣金、折旧）')
    x += 1
    fixed = [('工资（工资表应发＋社保公司）', lambda k: f'SUMIFS(gz_aA,gz_mi,年基序+{k})'),
             ('渠道佣金（住宿登记，离店月份）', lambda k: f'SUMIFS(zs_commu,zs_mo,年基序+{k})'),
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
    ROWS['fym'] = dict(tot=tr_, r0=r0, show=b.show, fixed=x - len(fixed))


# ===================================================================== 工资汇总
def build_gzh(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    last = 'N'
    top(ws, '工资汇总', last, '首页选的月份：每个员工工资表的工资、本月已发（资金台账「发工资」）和月末还欠他的（应付职工薪酬）。'
                           '人工成本＝应发＋社保公司，按员工的业态、工资计入（主营业务成本、销售费用、管理费用）记账。', note_h=40)
    ws['A3'] = '=报账套名&"　"&期间名'
    ws['A3'].font = F_TOTAL
    x = 4
    hdr = ['员工', '业态', '基本工资', '补贴加班', '奖金', '扣款', '应发', '社保个人', '个税', '实发', '社保公司', '人工成本', '本月已发', '月末还欠']
    heads(ws, x, 'A', hdr, height=36)
    tr_ = x + 1
    r0 = tr_ + 1
    b = Block(ws, r0, N_YG, 'AA')
    key = lambda i: f'{i}*1000+凭月'
    gs = lambda col_, i: f'IF(凭月=0,0,SUMIF(gz_ek,{key(i)},{col_}))'
    b.add('name', lambda i, x_: f'=INDEX(yg_name,{i})&""', GEN)
    b.add('seg', lambda i, x_: f'={seg_of(f"INDEX(yg_seg_i,{i})")}', GEN)
    for k_ in ('base', 'allow', 'bonus', 'ded', 'gross', 'ssp', 'tax', 'net', 'ssc'):
        b.add(k_, lambda i, x_, k_=k_: '=' + gs(f'gz_{k_}', i))
    b.add('paid', lambda i, x_: f'=IF(凭月=0,0,SUMIFS(zj_aB,zj_kB,{K["pay"] * E4}+{i},zj_mi,凭月))')
    pay_slots = [('zj', 'B', 'mi'), ('gz', 'B', 'mi')]
    upto_m1 = ['">=1"', '"<="&末序']

    def owe(i, x_):
        paid_sum = slot_sum([f'{K["pay"] * E4 + i}'], upto_m1, slots=pay_slots)
        return f'=N(INDEX(yg_w0,{i}))-IF(末序<1,0,{paid_sum})'
    b.add('owe', owe)
    b.finish(lambda i, x_: (f'=IF(AND(INDEX(yg_ok,{i})=1,OR({b.c("gross", x_)}<>0,{b.c("paid", x_)}<>0,'
                            f'ABS({b.c("owe", x_)})>0.005)),1,0)'))
    specs = [('A', 'name', GEN), ('B', 'seg', GEN), ('C', 'base', MONEY), ('D', 'allow', MONEY), ('E', 'bonus', MONEY), ('F', 'ded', MONEY),
             ('G', 'gross', MONEY), ('H', 'ssp', MONEY), ('I', 'tax', MONEY), ('J', 'net', MONEY), ('K', 'ssc', MONEY),
             ('L', lambda y: f'G{y}+K{y}', MONEY), ('M', 'paid', MONEY), ('N', 'owe', MONEY)]
    vis(ws, b, r0, specs, 'N')
    tl = []
    for col_, what, fmt in specs[2:]:
        if callable(what):
            tl.append((col_, f'=SUM({col_}{r0}:{col_}{r0 + N_YG - 1})', fmt))
        else:
            tl.append((col_, f'={b.total(what)}', fmt))
    tot_row(ws, tr_, '合计', tl)
    x = r0 + N_YG + 1
    plain(ws, x, 'A', '核对：月末还欠合计－资产负债表应付职工薪酬（0 才对）')
    auto(ws, x, 'N', f"=ROUND(N{tr_}-{bsc('pay')},2)", MONEY)
    ROWS['gzh_chk'] = x
    widths(ws, {'A': 14, 'B': 7, **{c_: 12 for c_ in 'CDEFGHIJKLMN'}})
    ws.freeze_panes = 'B5'
    page(ws, True, '4:4', f"'{ws.title}'!$A$1:${last}${x}")
    ROWS['gzh'] = dict(tot=tr_, r0=r0, show=b.show)
